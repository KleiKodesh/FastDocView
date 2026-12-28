using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// A paragraph's text straight from its bytes, for a find that goes through the whole document: the same text as
/// <see cref="DocxParagraphEditor.Text"/> without the tags and runs made on the way. It answers only for the plain case; anything else
/// (a note reference, comments, CDATA, markup it does not expect) is left to the full reader. And changes of that text, made in the bytes.
/// </summary>
internal static class DocxParagraphText
{
    /// <summary>False: not read here. True with a null <paramref name="text"/>: a paragraph the editor does not model (field codes, tracked deletions).</summary>
    /// <param name="marks">Its page and column breaks, as <see cref="DocxParagraphFind.MarkPlaces"/> gives them; null: none (what else it gives is not read here).</param>
    public static bool TryRead(ReadOnlySpan<byte> xml, out string? text, out int[]? marks)
    {
        text = null;
        marks = null;
        if (xml.IndexOf("noteReference"u8) >= 0) return false;
        string? only = null;             // most paragraphs: one piece of text
        StringBuilder? several = null;
        List<int>? breaks = null;
        for (var reader = new Reader(xml); ;)
        {
            string piece;
            switch (reader.Next())
            {
                case Part.Unknown: return false;
                case Part.NotModelled: return true;
                case Part.End:
                    text = several?.ToString() ?? only ?? "";
                    marks = breaks?.ToArray();
                    return true;
                case Part.Tab: piece = "\t"; break;
                case Part.Break:
                    if (reader.IsPageBreak) (breaks ??= []).AddRange([several?.Length ?? only?.Length ?? 0, DocxParagraphFind.BreakMark]);
                    piece = "\n";
                    break;
                default:
                    ReadOnlySpan<byte> raw = xml.Slice(reader.TextStart, reader.TextLength);
                    if (raw.IsEmpty) continue;
                    piece = raw.IndexOf((byte)'&') < 0 ? TextOf(raw) : DocxEditXmlText.Unescape(TextOf(raw));
                    break;
            }
            if (several is not null) several.Append(piece);
            else if (only is null) only = piece;
            else several = new StringBuilder(only, Math.Max(256, only.Length * 2)).Append(piece);
        }
    }

    /// <summary>
    /// <see cref="TryRead"/> into <paramref name="chars"/> (rented from <see cref="System.Buffers.ArrayPool{T}.Shared"/>; grown there as needed, used again for the next paragraph) instead of a new string:
    /// for a find over the whole document, which needs only where the matches start. <paramref name="length"/> -1: a paragraph the
    /// editor does not model. The paragraph is <paramref name="count"/> bytes of <paramref name="bytes"/> from <paramref name="start"/>.
    /// </summary>
    /// <param name="pieces">Receives where each piece of the text stands in the bytes, for <see cref="TryReplaceEach(ReadOnlySpan{byte}, char[], Pieces, ReadOnlySpan{DocxTextChange}, DocxDirectionCutter, DocxByteWriter, out int)"/>.</param>
    /// <param name="marks">As <see cref="TryRead"/>'s.</param>
    public static bool TryReadChars(byte[] bytes, int start, int count, ref char[] chars, out int length, out int[]? marks, Pieces? pieces = null) =>
        TryReadChars(bytes, start, count, ref chars, out length, out marks, out _, pieces);

    /// <param name="textBytes">The bytes between its w:t tags, as the index counts them (<see cref="DocxBodyBlockScanner.BlockTextLengths"/>), -1: not told (<see cref="TextBytesOf"/> tells).</param>
    public static bool TryReadChars(byte[] bytes, int start, int count, ref char[] chars, out int length, out int[]? marks, out int textBytes, Pieces? pieces = null)
    {
        int texts = 0;
        textBytes = -1;
        length = -1;
        marks = null;
        pieces?.Clear();
        ReadOnlySpan<byte> xml = bytes.AsSpan(start, count);
        if (xml.IndexOf("noteReference"u8) >= 0) return false;
        int written = 0;
        List<int>? breaks = null;
        for (var reader = new Reader(xml); ;)
        {
            switch (reader.Next())
            {
                case Part.Unknown: return false;
                case Part.NotModelled: return true;
                case Part.End:
                    length = written;
                    marks = breaks?.ToArray();
                    if (!reader.HasOthers) textBytes = texts;
                    return true;
                case Part.Tab:
                    pieces?.Add(new Piece(-1, 0, 0, written, 1, reader.RunStart, reader.IsRightToLeft));
                    Put(ref chars, ref written, '\t');
                    break;
                case Part.Break:
                    if (reader.IsPageBreak) (breaks ??= []).AddRange([written, DocxParagraphFind.BreakMark]);
                    pieces?.Add(new Piece(-1, 0, 0, written, 1, reader.RunStart, reader.IsRightToLeft));
                    Put(ref chars, ref written, '\n');
                    break;
                default:
                    int before = written;
                    if (reader.TextLength == 0) { pieces?.Add(new Piece(reader.TagStart, reader.TextStart, 0, before, 0, reader.RunStart, reader.IsRightToLeft)); continue; }
                    ReadOnlySpan<byte> raw = xml.Slice(reader.TextStart, reader.TextLength);
                    texts += raw.Length;
                    if (raw.IndexOf((byte)'&') >= 0)
                    {
                        string piece = DocxEditXmlText.Unescape(TextOf(raw));
                        Reserve(ref chars, written + piece.Length);
                        piece.CopyTo(0, chars, written, piece.Length);
                        written += piece.Length;
                    }
                    else
                    {
                        Reserve(ref chars, written + reader.TextLength);      // UTF-8 never makes more UTF-16 units than bytes
                        written += Encoding.UTF8.GetChars(bytes, start + reader.TextStart, reader.TextLength, chars, written);
                    }
                    pieces?.Add(new Piece(reader.TagStart, reader.TextStart, reader.TextLength, before, written - before, reader.RunStart, reader.IsRightToLeft));
                    break;
            }
        }
    }

    /// <summary>The bytes between all w:t tags of a block, whatever it is, as the index counts them (<see cref="DocxBodyBlockScanner.BlockTextLengths"/>); -1: written in a way only its scan tells.</summary>
    public static int TextBytesOf(ReadOnlySpan<byte> xml)
    {
        if (xml.IndexOf("<!"u8) >= 0) return -1;
        int bytes = 0;
        for (int found; (found = xml.IndexOf("<w:t"u8)) >= 0;)
        {
            xml = xml.Slice(found);
            if (xml.Length < 5 || xml[4] is not ((byte)'>' or (byte)' ' or (byte)'/')) { xml = xml.Slice(4); continue; }
            int tag = TagEnd(xml, 0);
            if (tag < 0) return -1;
            bool isEmpty = xml[tag - 1] == '/';
            xml = xml.Slice(tag + 1);
            if (isEmpty) continue;
            int end = xml.IndexOf((byte)'<');
            if (end < 0 || !xml.Slice(end).StartsWith("</w:t>"u8)) return -1;
            bytes += end;
            xml = xml.Slice(end);
        }
        return bytes;
    }

    private static void Put(ref char[] chars, ref int written, char c)
    {
        Reserve(ref chars, written + 1);
        chars[written++] = c;
    }

    private static void Reserve(ref char[] chars, int size)
    {
        if (size <= chars.Length) return;
        // from the shared pool, the old one returned to it: callers MUST rent the first buffer from ArrayPool<char>.Shared
        // (never pass a new char[]) and return the last one
        int doubled = chars.Length > 0x3FFFFFE3 ? 0x7FFFFFC7 : chars.Length * 2;      // capped at the largest char[] .NET allows
        char[] grown = System.Buffers.ArrayPool<char>.Shared.Rent(Math.Max(size, doubled));
        chars.AsSpan().CopyTo(grown);
        System.Buffers.ArrayPool<char>.Shared.Return(chars);
        chars = grown;
    }

    /// <summary>
    /// Replaces places of the paragraph's text in its bytes: what <see cref="DocxParagraphEditor.ReplaceEach"/> makes, without the
    /// paragraph read into runs and written again. As VS Code's edits (pieceTreeTextBuffer.ts <c>applyEdits</c>: a place in the text is made an
    /// offset by <c>getOffsetAt</c>, <c>_doApplyEdits</c> changes only the text at it), so all the other bytes stay. Only for changes each inside one w:t that keeps some text, with
    /// plain text put in; false otherwise (nothing written), and for what <see cref="TryRead"/> leaves to the full reader.
    /// </summary>
    /// <param name="changes">Ascending, not overlapping, all in this paragraph.</param>
    /// <param name="cutter">Puts new text of the other direction than its run's in runs of its own (<see cref="DocxTextDirection"/>).</param>
    /// <param name="made">Receives the paragraph's new bytes.</param>
    /// <param name="textDelta">By how much the bytes between the w:t tags grew.</param>
    public static bool TryReplaceEach(byte[] xml, ReadOnlySpan<DocxTextChange> changes, DocxDirectionCutter cutter, DocxByteWriter made, out int textDelta)
    {
        char[] chars = System.Buffers.ArrayPool<char>.Shared.Rent(4096);
        try
        {
            var pieces = new Pieces();
            textDelta = 0;
            return TryReadChars(xml, 0, xml.Length, ref chars, out int length, out _, pieces) && length >= 0 && TryReplaceEach(xml, chars, pieces, changes, cutter, made, out textDelta);
        }
        finally { System.Buffers.ArrayPool<char>.Shared.Return(chars); }
    }

    /// <summary>The paragraph's last run ends in letters: new text at its end goes on in it. Any other end: DocxParagraphEditor.RunAtEnd says where.</summary>
    public static bool EndsInText(ReadOnlySpan<byte> xml)
    {
        while (xml.Length > 0 && xml[xml.Length - 1] is (byte)' ' or (byte)'\n' or (byte)'\r' or (byte)'\t') xml = xml.Slice(0, xml.Length - 1);
        if (!xml.EndsWith("</w:p>"u8)) return false;
        xml = xml.Slice(0, xml.Length - "</w:p>".Length);
        // (a spelling check's mark: Word leaves one behind many a last word)
        while (xml.EndsWith("/>"u8) && xml.LastIndexOf((byte)'<') is >= 0 and int mark && xml.Slice(mark).StartsWith("<w:proofErr "u8)) xml = xml.Slice(0, mark);
        return xml.EndsWith("</w:t></w:r>"u8) && xml[xml.Length - "</w:t></w:r>".Length - 1] != '>';
    }

    /// <summary>The paragraph may hold what stands in its text without a place there: a note's mark, a tracked insertion or deletion, a content control.</summary>
    public static bool MayHoldUnplaced(ReadOnlySpan<byte> xml) =>
        xml.IndexOf("noteReference"u8) >= 0 || xml.IndexOf(":ins "u8) >= 0 || xml.IndexOf(":del "u8) >= 0 || xml.IndexOf(":move"u8) >= 0 || xml.IndexOf(":sdt"u8) >= 0;

    /// <summary><inheritdoc cref="TryReplaceEach(byte[], ReadOnlySpan{DocxTextChange}, DocxDirectionCutter, DocxByteWriter, out int)"/> The paragraph as
    /// <see cref="TryReadChars"/> just read it (<paramref name="chars"/>, <paramref name="pieces"/>): its tags are not gone through again. Without a <paramref name="cutter"/> the directions are left to the caller.</summary>
    /// <param name="isLastPutIn">The last change is a text put in after the one character it takes, which is the paragraph's own: only what follows it is new text.</param>
    public static bool TryReplaceEach(ReadOnlySpan<byte> xml, char[] chars, Pieces pieces, ReadOnlySpan<DocxTextChange> changes, DocxDirectionCutter? cutter, DocxByteWriter made, out int textDelta, bool isLastPutIn = false)
    {
        textDelta = 0;
        made.Clear();
        if (!xml.StartsWith("<w:p"u8)) return false;
        int copied = 0, next = 0;      // bytes copied, the next change
        bool? ofStyle = null;      // the direction of the runs that say none
        int moved = 0;
        cutter?.Clear();
        int textLength = pieces.Count == 0 ? 0 : pieces[pieces.Count - 1].CharStart + pieces[pieces.Count - 1].CharCount;
        for (int k = 0; k < pieces.Count && next < changes.Length; k++)      // the pieces after the last change stay as they are
        {
            Piece piece = pieces[k];
            int end = piece.CharStart + piece.CharCount;
            if (piece.TagStart < 0)
            {
                // a tab or a break: a change may end before it or start after it, not take it
                if (changes[next].Offset < end) return false;
                continue;
            }
            ReadOnlySpan<byte> raw = xml.Slice(piece.TextStart, piece.TextLength);
            if (!xml.Slice(piece.TagStart).StartsWith("<w:t"u8)) return false;
            // escaped characters are not their own length, and a bare '>' is written escaped by the full editor
            if (raw.IndexOfAny((byte)'&', (byte)'>') >= 0) return false;
            int at = 0, atChar = piece.CharStart, textStart = made.Length;
            bool isTouched = false;
            if (changes[next].Offset >= end) continue;
            while (next < changes.Length)
            {
                DocxTextChange change = changes[next];
                if (change.Offset >= end) break;      // at the element's end: the next one's first character
                if (change.Offset < atChar || change.EndOffset <= change.Offset || change.EndOffset > end || !IsPlain(change.Text)) return false;
                if (DocxRunEditor.SplitsPair(chars.AsSpan(piece.CharStart, piece.CharCount), change.Offset - piece.CharStart) || DocxRunEditor.SplitsPair(chars.AsSpan(piece.CharStart, piece.CharCount), change.EndOffset - piece.CharStart)) return false;      // refused there
                int own = isLastPutIn && next == changes.Length - 1 ? 1 : 0;
                if (cutter is not null && !DocxTextDirection.IsOfRun(chars.AsSpan(0, textLength), piece.CharStart, end, change.Offset + own, change.EndOffset, change.Text.Substring(own), piece.IsRightToLeft ?? (ofStyle ??= cutter.DirectionOf(xml).AreRunsRightToLeft), cutter.Letters))
                    cutter.Places.Add((change.Offset + own + moved, change.Text.Length - own));
                moved += change.Text.Length - (change.EndOffset - change.Offset);
                int from = at + Encoding.UTF8.GetByteCount(chars, atChar, change.Offset - atChar);
                int to = from + Encoding.UTF8.GetByteCount(chars, change.Offset, change.EndOffset - change.Offset);
                if (to > raw.Length) return false;      // bytes that are no UTF-8 (read as U+FFFD): the characters do not tell the places
                if (!isTouched)
                {
                    made.Write(xml.Slice(copied, piece.TextStart - copied));
                    textStart = made.Length;
                    isTouched = true;
                }
                made.Write(raw.Slice(at, from - at));
                made.WriteEscaped(change.Text);
                at = to;
                atChar = change.EndOffset;
                next++;
            }
            if (!isTouched) continue;
            if (at + Encoding.UTF8.GetByteCount(chars, atChar, end - atChar) != raw.Length) return false;      // no UTF-8, as above
            made.Write(raw.Slice(at));
            copied = piece.TextStart + piece.TextLength;
            ReadOnlySpan<byte> text = made.Written(textStart);
            if (text.IsEmpty) return false;          // an element left empty goes
            textDelta += text.Length - raw.Length;
            cutter?.Touched.Add((k, text.Length - raw.Length));
            // white space at an end needs xml:space="preserve" (ECMA-376 Part 1 17.3.3.31): the tag changes (as DocxRunEditor writes it), which with a cutter, and for a change of the text alone, is the full editor's
            if ((IsWhiteSpace(FirstCharacter(text)) || IsWhiteSpace(LastCharacter(text))) && xml.Slice(piece.TagStart, piece.TextStart - piece.TagStart).IndexOf("xml:space"u8) < 0)
            {
                if (cutter is not null) return false;
                made.Insert(textStart - 1, " xml:space=\"preserve\""u8);
            }
        }
        if (next < changes.Length) return false;
        made.Write(xml.Slice(copied));
        return cutter is null || cutter.Places.Count == 0 || cutter.TryCut(made, chars.AsSpan(0, textLength), pieces, changes);
    }

    /// <summary>One piece of a paragraph's text: a w:t (its tag, its text's bytes, its characters in the text), or a tab or break (<see cref="TagStart"/> -1). <see cref="RunStart"/>, <see cref="IsRightToLeft"/>:
    /// its own run's, not of one inside it (a text box's); null: the run says none (<see cref="DocxTextDirection.IsRightToLeft"/>).</summary>
    internal readonly record struct Piece(int TagStart, int TextStart, int TextLength, int CharStart, int CharCount, int RunStart, bool? IsRightToLeft);

    /// <summary>The pieces of the paragraph read last, in one list used again for the next.</summary>
    internal sealed class Pieces
    {
        private Piece[] _items = new Piece[16];
        public int Count { get; private set; }
        /// <summary>The length of the paragraph's text.</summary>
        public int TextLength => Count == 0 ? 0 : _items[Count - 1].CharStart + _items[Count - 1].CharCount;
        public Piece this[int index] => _items[index];
        public void Clear() => Count = 0;
        public void Add(in Piece piece)
        {
            if (Count == _items.Length) Array.Resize(ref _items, 2 * Count);
            _items[Count++] = piece;
        }
    }

    /// <summary>Text that goes into a w:t as it is (escaped): no tab, line end or line break U+2028 (elements of their own), no unpaired or forbidden character.</summary>
    private static bool IsPlain(string text)
    {
        foreach (char c in text)
            if (c < 0x20 || c == '\u2028' || c is >= '\uD800' and <= '\uDFFF' or >= '\uFFFE') return false;
        return true;
    }

    private static ReadOnlySpan<byte> FirstCharacter(ReadOnlySpan<byte> utf8) => utf8.Slice(0, Math.Max(1, Math.Min(utf8.Length, utf8[0] < 0x80 ? 1 : utf8[0] < 0xE0 ? 2 : utf8[0] < 0xF0 ? 3 : 4)));

    private static ReadOnlySpan<byte> LastCharacter(ReadOnlySpan<byte> utf8)
    {
        int start = utf8.Length - 1;
        while (start > 0 && (utf8[start] & 0xC0) == 0x80) start--;
        return utf8.Slice(start);
    }

    /// <summary><see cref="char.IsWhiteSpace(char)"/> of one character's UTF-8 bytes (no white space has four).</summary>
    private static bool IsWhiteSpace(ReadOnlySpan<byte> character) => character.Length switch
    {
        1 => char.IsWhiteSpace((char)character[0]),
        2 => char.IsWhiteSpace((char)((character[0] & 0x1F) << 6 | character[1] & 0x3F)),
        3 => char.IsWhiteSpace((char)((character[0] & 0x0F) << 12 | (character[1] & 0x3F) << 6 | character[2] & 0x3F)),
        _ => false,
    };

    private enum Part : byte { Text, Tab, Break, End, NotModelled, Unknown }

    /// <summary>A paragraph's text, part by part, from its bytes: its runs' w:t, w:tab, w:br and w:cr, those in its w:hyperlinks in their place (<see cref="DocxLinks"/>).</summary>
    private ref struct Reader(ReadOnlySpan<byte> xml)
    {
        private readonly ReadOnlySpan<byte> _xml = xml;
        private ReadOnlySpan<byte> _prefix = default;
        private int _depth = 0, _at = 0;
        private bool _isInRun = false;
        private int _links = 0;      // the w:hyperlinks open here: the runs' depth is one more
        private bool _isInLook = false, _hasLook = false;      // in the run's own w:rPr, read tag by tag; it had one
        private int _until = 0;      // looking ahead in a link: the end of the one that made _links this many ends the reading

        /// <summary>Of a <see cref="Part.Text"/> (a tab, a break): where its tag starts; where its text starts, and the text's length.</summary>
        public int TagStart { get; private set; } = 0;
        public int TextStart { get; private set; } = 0;
        public int TextLength { get; private set; } = 0;
        /// <summary>The <see cref="Part.Break"/> just read is a page's or a column's (<see cref="DocxParagraphFind.BreakMark"/>).</summary>
        public bool IsPageBreak { get; private set; } = false;
        /// <summary>Where the run it stands in starts, and whether that run's own w:rPr makes it right-to-left; null: it does not say.</summary>
        public int RunStart { get; private set; } = 0;
        public bool? IsRightToLeft { get; private set; } = null;
        /// <summary>An element with something in it was gone through whose text, if it has any, is not the paragraph's own (a tracked insertion, a drawing).</summary>
        public bool HasOthers { get; private set; } = false;

        public Part Next()
        {
            while (true)
            {
                int open = _xml.Slice(_at).IndexOf((byte)'<');
                if (open < 0) return Part.Unknown;
                int tagStart = _at + open;
                _at = tagStart + 1;
                if (_at >= _xml.Length) return Part.Unknown;
                byte first = _xml[_at];
                if (first is (byte)'!' or (byte)'?') return Part.Unknown;
                bool isClose = first == '/';
                if (isClose) _at++;
                int end = TagEnd(_xml, _at);
                if (end < 0) return Part.Unknown;
                ReadOnlySpan<byte> tag = _xml.Slice(_at, end - _at);
                _at = end + 1;
                if (isClose)
                {
                    _depth--;
                    if (_links > 0 && _depth == _links && _links-- == _until) return Part.End;
                    if (_depth <= 2 + _links) _isInLook = false;
                    if (_depth == 1 + _links) _isInRun = false;
                    if (_depth > 0) continue;
                    return _depth < 0 ? Part.Unknown : Part.End;
                }
                bool isEmpty = tag.Length > 0 && tag[tag.Length - 1] == '/';
                if (isEmpty) tag = tag.Slice(0, tag.Length - 1);
                ReadOnlySpan<byte> whole = tag;
                int nameEnd = tag.IndexOfAny((byte)' ', (byte)'\t', (byte)'\n');
                if (nameEnd >= 0) tag = tag.Slice(0, nameEnd);
                if (tag.IndexOf((byte)'\r') >= 0) return Part.Unknown;
                int colon = tag.IndexOf((byte)':');
                ReadOnlySpan<byte> name = tag.Slice(colon + 1);
                Part? found = null;
                if (_depth == 0)
                {
                    if (!name.SequenceEqual("p"u8)) return Part.Unknown;
                    _prefix = tag.Slice(0, colon + 1);
                    if (isEmpty) return Part.End;
                }
                else if (_depth == 1 + _links)
                {
                    bool isOwn = tag.Slice(0, colon + 1).SequenceEqual(_prefix);
                    _isInRun = !isEmpty && isOwn && name.SequenceEqual("r"u8);
                    if (_isInRun) (RunStart, IsRightToLeft, _hasLook) = (tagStart, null, false);
                    if (!isEmpty && isOwn && name.SequenceEqual("hyperlink"u8))
                    {
                        // its children are one deeper: _depth goes up below. One holding a code is no text of the paragraph (DocxLinks.IsLink)
                        switch (!MayHoldCode() ? Part.End : _links > 0 ? Part.Unknown : Ahead())
                        {
                            case Part.Unknown: return Part.Unknown;
                            case Part.End: _links++; break;
                        }
                    }
                    else if (!isEmpty && !_isInRun && !name.SequenceEqual("pPr"u8)) HasOthers = true;
                    if (isOwn && name.SequenceEqual("fldSimple"u8)) return Part.Unknown;      // a link, or a field: DocxNoteFields decides
                }
                else if (_depth == 2 + _links && _isInRun)
                {
                    if (name.SequenceEqual("t"u8))
                    {
                        if (!isEmpty)
                        {
                            int length = _xml.Slice(_at).IndexOf((byte)'<');
                            if (length < 0 || _at + length + 1 >= _xml.Length || _xml[_at + length + 1] != '/') return Part.Unknown;
                            TagStart = tagStart;
                            TextStart = _at;
                            TextLength = length;
                            _at += length;
                            found = Part.Text;
                        }
                    }
                    else if (name.SequenceEqual("rPr"u8) && tag.Slice(0, colon + 1).SequenceEqual(_prefix))
                    {
                        if (_hasLook) return Part.Unknown;
                        (_hasLook, _isInLook) = (true, !isEmpty);
                    }
                    else if (name.SequenceEqual("tab"u8)) (TagStart, found) = (tagStart, Part.Tab);
                    else if (name.SequenceEqual("br"u8) || name.SequenceEqual("cr"u8))
                    {
                        // most have no attribute; the others by the full reader's one rule
                        IsPageBreak = nameEnd >= 0 && (whole.IndexOf("page"u8) >= 0 || whole.IndexOf("column"u8) >= 0) && DocxRunEditor.IsPageBreak("<" + TextOf(whole) + ">");
                        (TagStart, found) = (tagStart, Part.Break);
                    }
                    else if (name.SequenceEqual("fldChar"u8) || name.SequenceEqual("instrText"u8)) return Part.Unknown;
                    else if (name.SequenceEqual("delText"u8) || name.SequenceEqual("delInstrText"u8)) return Part.NotModelled;
                    else if (!isEmpty) HasOthers = true;
                }
                else if (_isInLook && _depth == 3 + _links && name.SequenceEqual("rtl"u8) && tag.Slice(0, colon + 1).SequenceEqual(_prefix))
                {
                    if (IsRightToLeft is not null) return Part.Unknown;      // two of them: the full reader says which counts
                    IsRightToLeft = IsOn(whole);
                }
                // the properties hold no text of the paragraph: gone past in one search, not tag by tag (most of a paragraph's bytes)
                if (!isEmpty && PassedOver(tag)) continue;
                if (!isEmpty) _depth++;
                if (found is { } part) return part;
            }
        }

        /// <summary>False: the w:hyperlink just opened surely holds no field's code or tracked deletion (most links; a search up to its end tag).</summary>
        private readonly bool MayHoldCode()
        {
            ReadOnlySpan<byte> rest = _xml.Slice(_at);
            int end = rest.IndexOf("hyperlink"u8);
            if (end < 1 + _prefix.Length || rest[end - 1 - _prefix.Length] != '/') return true;      // a link in it, or the word in its text
            rest = rest.Slice(0, end);
            return rest.IndexOf("fldChar"u8) >= 0 || rest.IndexOf("nstrText"u8) >= 0 || rest.IndexOf("delText"u8) >= 0 || rest.IndexOf("<!"u8) >= 0;
        }

        /// <summary>The w:hyperlink just opened read to its end: <see cref="Part.NotModelled"/> when a run of its own holds a code, else <see cref="Part.End"/>, or <see cref="Part.Unknown"/>.</summary>
        private readonly Part Ahead()
        {
            Reader ahead = this;
            ahead._depth++;
            ahead._until = ++ahead._links;
            while (true)
            {
                Part part = ahead.Next();
                if (part is Part.End or Part.Unknown or Part.NotModelled) return part;
            }
        }

        /// <summary>
        /// True: a paragraph's w:pPr or a run's w:rPr just opened, and the place is past its end tag now. False (read on tag by tag): another
        /// element, or one that holds its like (a tracked change's old properties), a comment, CDATA or an instruction. An attribute's
        /// value holds no '&lt;' (XML 1.0, 3.1), so an end tag found is one.
        /// </summary>
        private bool PassedOver(ReadOnlySpan<byte> tag)
        {
            ReadOnlySpan<byte> opening, closing;
            if (_depth == 1 && tag.SequenceEqual("w:pPr"u8)) { opening = "<w:pPr"u8; closing = "</w:pPr>"u8; }
            else if (_depth == 2 + _links && tag.SequenceEqual("w:rPr"u8)) { opening = "<w:rPr"u8; closing = "</w:rPr>"u8; }
            else return false;
            ReadOnlySpan<byte> rest = _xml.Slice(_at);
            int end = rest.IndexOf(closing);
            if (end < 0) return false;
            ReadOnlySpan<byte> inside = rest.Slice(0, end);
            if (inside.IndexOf(opening) >= 0 || inside.IndexOf("<!"u8) >= 0 || inside.IndexOf("<?"u8) >= 0) return false;
            if (_depth > 1)
            {
                _isInLook = false;
                int flag = inside.IndexOf("<w:rtl"u8);
                if (flag >= 0)
                {
                    ReadOnlySpan<byte> rtl = inside.Slice(flag + 1);
                    if (inside.LastIndexOf("<w:rtl"u8) != flag || rtl[5] is not ((byte)'/' or (byte)'>' or (byte)' ')) { _isInLook = true; return false; }
                    IsRightToLeft = IsOn(rtl.Slice(0, TagEnd(rtl, 0)));
                }
            }
            _at += end + closing.Length;
            return true;
        }

        /// <summary>Whether a property that is on or off (ECMA-376 Part 1, 17.17.4) is on, by its tag.</summary>
        private static bool IsOn(ReadOnlySpan<byte> tag)
        {
            if (tag.IndexOf((byte)'=') < 0) return true;
            string xml = "<" + TextOf(tag).TrimEnd('/') + "/>";
            return DocxParagraphPropertyXml.Attribute(xml, xml.Substring(1, xml.IndexOf(':')) + "val") is not ("0" or "false" or "off");
        }
    }

    /// <summary>Where the tag's '>' is, a '>' inside an attribute's value passed over; -1: none.</summary>
    internal static int TagEnd(ReadOnlySpan<byte> xml, int from)
    {
        while (from < xml.Length)
        {
            int stop = xml.Slice(from).IndexOfAny((byte)'>', (byte)'"', (byte)'\'');
            if (stop < 0) return -1;
            from += stop;
            if (xml[from] == '>') return from;
            int close = xml.Slice(from + 1).IndexOf(xml[from]);
            if (close < 0) return -1;
            from += close + 2;
        }
        return -1;
    }

    private static string TextOf(ReadOnlySpan<byte> bytes)
    {
#if NET
        return Encoding.UTF8.GetString(bytes);
#else
        return Encoding.UTF8.GetString(bytes.ToArray());
#endif
    }
}
