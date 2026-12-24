using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// What the paragraphs strictly inside a deleted range leave behind. Such a paragraph goes as a whole: LibreOffice reads none of its text
/// (sw/source/core/undo/undel.cxx SwUndoDelete::SwUndoDelete moves the nodes between the two ends out in one MoveNodes, nodes.cxx
/// SwNodes::Delete drops them), only the marks standing in the range are looked for, in a list of their own (docbm.cxx MarkManager::deleteMarks);
/// VS Code drops the pieces between (pieceTreeBase.ts delete, deleteNodes). Our marks stand in the text, so the range's bytes
/// are gone through once, tag by tag, for them: a paragraph of ordinary runs is never made a string nor edited. One that holds
/// anything else (a content control, a link, a field, a section break) is read and edited on its own, <see cref="WhatStays(string)"/>.
/// </summary>
internal sealed class DocxTakenOutParagraphs
{
    /// <summary>Told by <see cref="Pass"/>: the paragraph is not one of ordinary runs and marks only.</summary>
    public const int IsOther = -1;
    /// <summary>Told by <see cref="Pass"/>: the bytes end inside the paragraph.</summary>
    public const int IsCut = -2;
    /// <summary>The longest name looked for, with its bracket: a name cut by the end of the bytes is no other name.</summary>
    private const int LongestName = 32;

    private byte[] _marks = new byte[256];
    private int _length;
    /// <summary>The marks in <see cref="_marks"/>, and the place among them of each start whose end was not met yet. A bookmark with both ends here goes (<see cref="DocxRangeContent.Paired"/>).</summary>
    private readonly List<(int Start, int Length, long Key, bool IsStart)> _held = [];
    private readonly Dictionary<long, int> _open = [];
    private int _paired;
    /// <summary>What stays, in order: marks as they are, or a paragraph still to be edited.</summary>
    private readonly List<(string Xml, bool IsParagraph)> _parts = [];

    /// <summary>For tests: paragraphs inside deleted ranges that were read and edited on their own.</summary>
    internal static long EditedForTest;

    /// <summary>A paragraph inside the range that <see cref="Pass"/> does not know.</summary>
    public void Add(string paragraphXml)
    {
        Flush();
        _parts.Add((paragraphXml, true));
    }

    /// <summary>Marks left by something else that goes whole (a table, a content control over paragraphs).</summary>
    public void AddMarks(string marks)
    {
        if (marks.Length == 0) return;
        Flush();
        _parts.Add((marks, false));
    }

    private void Flush()
    {
        if (_held.Count > _paired)
        {
            int length = 0;
            foreach ((int start, int count, _, _) in _held)
            {
                Buffer.BlockCopy(_marks, start, _marks, length, count);
                length += count;
            }
            _parts.Add((Encoding.UTF8.GetString(_marks, 0, length), false));
        }
        Forget();
    }

    private void Forget()
    {
        _held.Clear();
        _open.Clear();
        _length = _paired = 0;
    }

    /// <summary>The marks of a paragraph just passed, from <paramref name="first"/> of <see cref="_held"/> on: each end whose start is held goes with it.</summary>
    private void TakeOutPaired(int first)
    {
        for (int i = first; i < _held.Count; i++)
        {
            (int at, _, long key, bool isStart) = _held[i];
            if (key < 0) continue;
            if (isStart) { _open[key] = i; continue; }
            if (!_open.TryGetValue(key, out int start)) continue;
            _open.Remove(key);
            _held[start] = (_held[start].Start, 0, -1, true);
            _held[i] = (at, 0, -1, false);
            _paired += 2;
        }
        if (_held.Count == _paired) Forget();
    }

    /// <summary>What stays of the paragraphs, in order (a paragraph's own refusal is thrown when it is reached).</summary>
    public IEnumerable<string> WhatStays()
    {
        Flush();
        foreach ((string xml, bool isParagraph) in _parts) yield return isParagraph ? WhatStays(xml) : xml;
    }

    /// <summary>
    /// What a paragraph the range runs through brings to the paragraph that is left: all its text, note references and whole links gone, and the
    /// runs that then hold nothing - LibreOffice's node is gone with its attributes - what is left is marks, and content the editor keeps.
    /// </summary>
    public static string WhatStays(string paragraphXml) => WhatStays(paragraphXml, keepsObjects: false);

    internal static string WhatStays(string paragraphXml, bool keepsObjects)
    {
        Interlocked.Increment(ref EditedForTest);
        return DocxParagraphEditor.JoinedContent(DocxParagraphEditor.ReplaceText(paragraphXml, 0, DocxParagraphEditor.Text(paragraphXml).Length, "", DocxRangePart.Whole with { KeepsObjects = keepsObjects }), withoutEmptyRuns: true);
    }

    /// <summary>
    /// Goes past the paragraph <paramref name="xml"/> starts with when it is one of ordinary runs and marks, and keeps its marks: how long it is, else
    /// <see cref="IsOther"/> or <see cref="IsCut"/> (nothing kept then).
    /// </summary>
    public int Pass(ReadOnlySpan<byte> xml)
    {
        int length = _length, held = _held.Count, end = PassParagraph(xml);
        if (end < 0)
        {
            _length = length;
            _held.RemoveRange(held, _held.Count - held);
        }
        else if (_held.Count > held) TakeOutPaired(held);
        return end;
    }

    private int PassParagraph(ReadOnlySpan<byte> xml)
    {
        int at = 0, found = Tag(xml, ref at, "<w:p"u8, out bool isEmpty);
        return found == 0 ? Unknown(xml) : found < 0 ? found : isEmpty ? at : PassContent(xml, at);
    }

    private int PassContent(ReadOnlySpan<byte> xml, int at)
    {
        while (true)
        {
            int open = xml.Slice(at).IndexOf((byte)'<');
            if (open < 0) return IsCut;
            at += open;
            ReadOnlySpan<byte> rest = xml.Slice(at);
            if (rest.StartsWith("</w:p>"u8)) return at + 6;
            int start = at, found;
            if ((found = Tag(xml, ref at, "<w:r"u8, out bool isEmpty)) != 0)
            {
                if (found < 0) return found;
                if (!isEmpty && (at = PassRun(xml, at)) < 0) return at;
            }
            else if (rest.StartsWith("<w:pPr/>"u8)) at += 8;
            else if (rest.StartsWith("<w:pPr>"u8))
            {
                int length = rest.IndexOf("</w:pPr>"u8);
                if (length < 0) return IsCut;
                // (the properties before a tracked change hold their own w:pPr: what follows it is then no name known here)
                if (rest.Slice(0, length).IndexOf("sectPr"u8) >= 0) return IsOther;
                // an end tag may hold white space: then these are not this paragraph's
                if (rest.Slice(0, length).IndexOf("</w:pPr"u8) >= 0) return IsOther;
                at += length + 8;
            }
            else if ((found = Tag(xml, ref at, "<w:proofErr"u8, out isEmpty)) != 0)
            {
                if (found < 0 || !isEmpty) return found < 0 ? found : IsOther;
            }
            else if ((found = Mark(xml, ref at)) != 0)
            {
                if (found < 0) return found;
                Keep(xml.Slice(start, at - start));
            }
            else return Unknown(rest);
        }
    }

    /// <summary>The marks LibreOffice holds beside the text: bookmarks, comment ranges, permission ranges.</summary>
    private static int Mark(ReadOnlySpan<byte> xml, ref int at)
    {
        int found;
        if ((found = Tag(xml, ref at, "<w:bookmarkStart"u8, out bool isEmpty)) == 0 && (found = Tag(xml, ref at, "<w:bookmarkEnd"u8, out isEmpty)) == 0
            && (found = Tag(xml, ref at, "<w:commentRangeStart"u8, out isEmpty)) == 0 && (found = Tag(xml, ref at, "<w:commentRangeEnd"u8, out isEmpty)) == 0
            && (found = Tag(xml, ref at, "<w:permStart"u8, out isEmpty)) == 0 && (found = Tag(xml, ref at, "<w:permEnd"u8, out isEmpty)) == 0) return 0;
        return found < 0 ? found : isEmpty ? found : IsOther;
    }

    /// <summary>The run's content from <paramref name="at"/>: the place after the run, else <see cref="IsOther"/> or <see cref="IsCut"/>.</summary>
    private static int PassRun(ReadOnlySpan<byte> xml, int at)
    {
        while (true)
        {
            int open = xml.Slice(at).IndexOf((byte)'<');
            if (open < 0) return IsCut;
            at += open;
            ReadOnlySpan<byte> rest = xml.Slice(at);
            if (rest.StartsWith("</w:r>"u8)) return at + 6;
            int found;
            if ((found = Tag(xml, ref at, "<w:t"u8, out bool isEmpty)) != 0)
            {
                if (found < 0) return found;
                if (isEmpty) continue;
                int close = xml.Slice(at).IndexOf((byte)'<');
                if (close < 0) return IsCut;
                at += close;
                if (!xml.Slice(at).StartsWith("</w:t>"u8)) return Unknown(xml.Slice(at));
                at += 6;
            }
            else if (rest.StartsWith("<w:rPr/>"u8)) at += 8;
            else if (rest.StartsWith("<w:rPr>"u8))
            {
                int length = rest.IndexOf("</w:rPr>"u8);
                if (length < 0) return IsCut;
                if (rest.Slice(0, length).IndexOf("</w:rPr"u8) >= 0) return IsOther;
                at += length + 8;
            }
            else if ((found = Tag(xml, ref at, "<w:tab"u8, out isEmpty)) != 0 || (found = Tag(xml, ref at, "<w:br"u8, out isEmpty)) != 0 || (found = Tag(xml, ref at, "<w:cr"u8, out isEmpty)) != 0)
            {
                if (found < 0 || !isEmpty) return found < 0 ? found : IsOther;
            }
            else if ((found = Tag(xml, ref at, "<w:footnoteReference"u8, out isEmpty)) != 0 || (found = Tag(xml, ref at, "<w:endnoteReference"u8, out isEmpty)) != 0)
            {
                if (found < 0 || !isEmpty) return found < 0 ? found : IsOther;
            }
            else if (rest.StartsWith("<w:lastRenderedPageBreak/>"u8)) at += 26;
            // what is a character of the text in LibreOffice goes with it (DocxRangeContent)
            else if ((found = Tag(xml, ref at, "<w:sym"u8, out isEmpty)) != 0 || (found = Tag(xml, ref at, "<w:noBreakHyphen"u8, out isEmpty)) != 0
                     || (found = Tag(xml, ref at, "<w:softHyphen"u8, out isEmpty)) != 0 || (found = Tag(xml, ref at, "<w:ptab"u8, out isEmpty)) != 0)
            {
                if (found < 0 || !isEmpty) return found < 0 ? found : IsOther;
            }
            else if ((found = Element(xml, ref at, "<w:drawing"u8, "</w:drawing>"u8)) != 0 || (found = Element(xml, ref at, "<w:pict"u8, "</w:pict>"u8)) != 0
                     || (found = Element(xml, ref at, "<w:object"u8, "</w:object>"u8)) != 0 || (found = Element(xml, ref at, "<mc:AlternateContent"u8, "</mc:AlternateContent>"u8)) != 0)
            {
                if (found < 0) return found;
            }
            else return Unknown(rest);
        }
    }

    /// <summary>As <see cref="Tag"/>, past the whole element (one of the same name may stand in it, in a text box).</summary>
    private static int Element(ReadOnlySpan<byte> xml, ref int at, ReadOnlySpan<byte> open, ReadOnlySpan<byte> close)
    {
        int found = Tag(xml, ref at, open, out bool isEmpty);
        if (found <= 0 || isEmpty) return found;
        for (int depth = 1; ;)
        {
            int end = xml.Slice(at).IndexOf(close);
            if (end < 0) return IsCut;
            for (int next = at, stop = at + end; (next = xml.Slice(at, stop - at).IndexOf(open)) >= 0;)
            {
                at += next;
                int inner = Tag(xml, ref at, open, out isEmpty);
                if (inner < 0) return inner;
                if (inner == 0) at += open.Length;       // a longer name
                else if (!isEmpty) depth++;
            }
            at += xml.Slice(at).IndexOf(close) + close.Length;
            if (--depth == 0) return 1;
        }
    }

    /// <summary>1: the tag <paramref name="name"/> (with its bracket) is at <paramref name="at"/>, which is then the place after it; 0: another one; <see cref="IsCut"/>: it does not end in the bytes.</summary>
    private static int Tag(ReadOnlySpan<byte> xml, ref int at, ReadOnlySpan<byte> name, out bool isEmpty)
    {
        isEmpty = false;
        ReadOnlySpan<byte> rest = xml.Slice(at);
        if (!rest.StartsWith(name) || rest.Length == name.Length) return 0;
        byte next = rest[name.Length];
        if (next == (byte)'>') { at += name.Length + 1; return 1; }
        if (next is not ((byte)' ' or (byte)'/' or (byte)'\t' or (byte)'\r' or (byte)'\n')) return 0;
        for (int from = name.Length; ;)
        {
            int stop = rest.Slice(from).IndexOfAny((byte)'>', (byte)'"', (byte)'\'');
            if (stop < 0) return IsCut;
            from += stop;
            if (rest[from] == (byte)'>') { isEmpty = rest[from - 1] == (byte)'/'; at += from + 1; return 1; }
            int close = rest.Slice(from + 1).IndexOf(rest[from]);       // a value: it may hold '>'
            if (close < 0) return IsCut;
            from += close + 2;
        }
    }

    private static int Unknown(ReadOnlySpan<byte> rest) => rest.Length < LongestName ? IsCut : IsOther;

    private void Keep(ReadOnlySpan<byte> mark)
    {
        if (_length + mark.Length > _marks.Length) Array.Resize(ref _marks, Math.Max(_marks.Length * 2, _length + mark.Length));
        mark.CopyTo(_marks.AsSpan(_length));
        bool isPermission = mark.StartsWith("<w:perm"u8);
        long id = isPermission || mark.StartsWith("<w:bookmark"u8) ? IdOf(mark) : -1;
        _held.Add((_length, mark.Length, id < 0 ? -1 : id * 2 + (isPermission ? 1 : 0), mark.StartsWith("<w:permStart"u8) || mark.StartsWith("<w:bookmarkStart"u8)));
        _length += mark.Length;
    }

    /// <summary>The number that is the mark's w:id; -1: not found as one (the mark is then paired where all that stays is looked at).</summary>
    private static long IdOf(ReadOnlySpan<byte> mark)
    {
        for (int at = 0; ;)
        {
            int quote = mark.Slice(at).IndexOfAny((byte)'"', (byte)'\'');
            if (quote < 0) return -1;
            quote += at;
            int close = mark.Slice(quote + 1).IndexOf(mark[quote]);
            if (close < 0) return -1;
            if (quote > 5 && mark.Slice(quote - 5, 5).SequenceEqual("w:id="u8) && mark[quote - 6] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n')
            {
                if (close is 0 or > 17) return -1;
                long id = 0;
                foreach (byte digit in mark.Slice(quote + 1, close))
                {
                    if (digit is < (byte)'0' or > (byte)'9') return -1;
                    id = id * 10 + (digit - '0');
                }
                return id;
            }
            at = quote + close + 2;
        }
    }
}
