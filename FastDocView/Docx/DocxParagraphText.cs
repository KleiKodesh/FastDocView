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
    public static bool TryRead(ReadOnlySpan<byte> xml, out string? text)
    {
        text = null;
        if (xml.IndexOf("noteReference"u8) >= 0) return false;
        string? only = null;             // most paragraphs: one piece of text
        StringBuilder? several = null;
        for (var reader = new Reader(xml); ;)
        {
            string piece;
            switch (reader.Next())
            {
                case Part.Unknown: return false;
                case Part.NotModelled: return true;
                case Part.End:
                    text = several?.ToString() ?? only ?? "";
                    return true;
                case Part.Tab: piece = "\t"; break;
                case Part.Break: piece = "\n"; break;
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
    public static bool TryReadChars(byte[] bytes, int start, int count, ref char[] chars, out int length)
    {
        length = -1;
        ReadOnlySpan<byte> xml = bytes.AsSpan(start, count);
        if (xml.IndexOf("noteReference"u8) >= 0) return false;
        int written = 0;
        for (var reader = new Reader(xml); ;)
        {
            switch (reader.Next())
            {
                case Part.Unknown: return false;
                case Part.NotModelled: return true;
                case Part.End:
                    length = written;
                    return true;
                case Part.Tab: Put(ref chars, ref written, '\t'); break;
                case Part.Break: Put(ref chars, ref written, '\n'); break;
                default:
                    if (reader.TextLength == 0) continue;
                    ReadOnlySpan<byte> raw = xml.Slice(reader.TextStart, reader.TextLength);
                    if (raw.IndexOf((byte)'&') >= 0)
                    {
                        string piece = DocxEditXmlText.Unescape(TextOf(raw));
                        Reserve(ref chars, written + piece.Length);
                        piece.CopyTo(0, chars, written, piece.Length);
                        written += piece.Length;
                        break;
                    }
                    Reserve(ref chars, written + reader.TextLength);      // UTF-8 never makes more UTF-16 units than bytes
                    written += Encoding.UTF8.GetChars(bytes, start + reader.TextStart, reader.TextLength, chars, written);
                    break;
            }
        }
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
    /// paragraph read into runs and written again. As VS Code's edits (pieceTreeTextBuffer.ts <c>_toOffset</c>: a place in the text is an
    /// offset, only the text at it changes), so all the other bytes stay. Only for changes each inside one w:t that keeps some text, with
    /// plain text put in; false otherwise (nothing written), and for what <see cref="TryRead"/> leaves to the full reader.
    /// </summary>
    /// <param name="changes">Ascending, not overlapping, all in this paragraph.</param>
    /// <param name="made">Receives the paragraph's new bytes.</param>
    /// <param name="textDelta">By how much the bytes between the w:t tags grew.</param>
    public static bool TryReplaceEach(ReadOnlySpan<byte> xml, ReadOnlySpan<DocxTextChange> changes, DocxByteWriter made, out int textDelta)
    {
        textDelta = 0;
        made.Clear();
        if (!xml.StartsWith("<w:p"u8) || xml.IndexOf("noteReference"u8) >= 0) return false;
        int copied = 0, position = 0, next = 0;      // bytes copied, the place in the text (UTF-16 units), the next change
        for (var reader = new Reader(xml); ;)
        {
            Part part = reader.Next();
            if (part == Part.End) break;
            if (part is Part.Unknown or Part.NotModelled) return false;
            if (part != Part.Text)
            {
                position++;      // a tab or a break: a change may end before it or start after it, not take it
                if (next < changes.Length && changes[next].Offset < position) return false;
                continue;
            }
            if (next == changes.Length) continue;      // the rest is only read on, for what is not edited here
            ReadOnlySpan<byte> raw = xml.Slice(reader.TextStart, reader.TextLength);
            if (!xml.Slice(reader.TagStart).StartsWith("<w:t"u8)) return false;
            // escaped characters are not their own length, and a bare '>' is written escaped by the full editor
            if (raw.IndexOfAny((byte)'&', (byte)'>') >= 0) return false;
            int at = 0, textStart = made.Length;
            bool isTouched = false;
            while (next < changes.Length)
            {
                DocxTextChange change = changes[next];
                int from = Advance(raw, at, change.Offset - position);
                if (from == BeyondEnd || from == raw.Length) break;      // at the element's end: the next one's first character
                if (from == SplitsCharacter || change.EndOffset <= change.Offset || !IsPlain(change.Text)) return false;
                int to = Advance(raw, from, change.EndOffset - change.Offset);
                if (to < 0) return false;
                if (!isTouched)
                {
                    made.Write(xml.Slice(copied, reader.TextStart - copied));
                    textStart = made.Length;
                    isTouched = true;
                }
                made.Write(raw.Slice(at, from - at));
                made.WriteEscaped(change.Text);
                at = to;
                position = change.EndOffset;
                next++;
            }
            position += LengthOf(raw.Slice(at));
            if (!isTouched) continue;
            made.Write(raw.Slice(at));
            copied = reader.TextStart + reader.TextLength;
            ReadOnlySpan<byte> text = made.Written(textStart);
            if (text.IsEmpty) return false;          // an element left empty goes
            textDelta += text.Length - raw.Length;
            // white space at an end needs xml:space="preserve" (ECMA-376 Part 1 17.3.3.31): the tag changes
            if ((IsWhiteSpace(FirstCharacter(text)) || IsWhiteSpace(LastCharacter(text))) && xml.Slice(reader.TagStart, reader.TextStart - reader.TagStart).IndexOf("xml:space"u8) < 0) return false;
        }
        if (next < changes.Length) return false;
        made.Write(xml.Slice(copied));
        return true;
    }

    private const int BeyondEnd = -1, SplitsCharacter = -2;

    /// <summary>The byte <paramref name="units"/> UTF-16 units after byte <paramref name="at"/>; <see cref="BeyondEnd"/>, or <see cref="SplitsCharacter"/> inside a character of two.</summary>
    private static int Advance(ReadOnlySpan<byte> utf8, int at, int units)
    {
        if (units < 0) return SplitsCharacter;
        while (units > 0)
        {
            if (at >= utf8.Length) return BeyondEnd;
            byte lead = utf8[at];
            if (lead >= 0xF0)
            {
                if (units == 1) return SplitsCharacter;
                units -= 2;
                at += 4;
            }
            else
            {
                units--;
                at += lead < 0x80 ? 1 : lead < 0xE0 ? 2 : 3;
            }
        }
        return at > utf8.Length ? SplitsCharacter : at;
    }

    /// <summary>The UTF-16 units of <paramref name="utf8"/>: one per character, two for one of four bytes.</summary>
    private static int LengthOf(ReadOnlySpan<byte> utf8)
    {
        int units = 0;
        foreach (byte b in utf8)
        {
            if ((b & 0xC0) != 0x80) units++;
            if (b >= 0xF0) units++;
        }
        return units;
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

    /// <summary>A paragraph's text, part by part, from its bytes: its direct runs' w:t, w:tab, w:br and w:cr.</summary>
    private ref struct Reader(ReadOnlySpan<byte> xml)
    {
        private readonly ReadOnlySpan<byte> _xml = xml;
        private ReadOnlySpan<byte> _prefix = default;
        private int _depth = 0, _at = 0;
        private bool _isInRun = false;

        /// <summary>Of a <see cref="Part.Text"/>: where its tag starts, where its text starts, and the text's length.</summary>
        public int TagStart { get; private set; } = 0;
        public int TextStart { get; private set; } = 0;
        public int TextLength { get; private set; } = 0;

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
                    if (_depth == 1) _isInRun = false;
                    if (_depth > 0) continue;
                    return _depth < 0 ? Part.Unknown : Part.End;
                }
                bool isEmpty = tag.Length > 0 && tag[tag.Length - 1] == '/';
                if (isEmpty) tag = tag.Slice(0, tag.Length - 1);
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
                else if (_depth == 1) _isInRun = !isEmpty && name.SequenceEqual("r"u8) && tag.Slice(0, colon + 1).SequenceEqual(_prefix);
                else if (_depth == 2 && _isInRun)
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
                    else if (name.SequenceEqual("tab"u8)) found = Part.Tab;
                    else if (name.SequenceEqual("br"u8) || name.SequenceEqual("cr"u8)) found = Part.Break;
                    else if (name.SequenceEqual("fldChar"u8) || name.SequenceEqual("instrText"u8) || name.SequenceEqual("delText"u8) || name.SequenceEqual("delInstrText"u8)) return Part.NotModelled;
                }
                if (!isEmpty) _depth++;
                if (found is { } part) return part;
            }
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
