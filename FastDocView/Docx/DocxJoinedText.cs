using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// What stands at a block's ends, for a match over the end of a paragraph (the page: vsCodeFindPlaces.ts). LibreOffice finds that end only where the next paragraph is the node after it
/// (sw/source/core/crsr/findtxt.cxx DoSearch), so not a cell's, nor one before a table; Word neither (word-replace-over-ends-probe.ps1, 2026-12-27).
/// </summary>
[Flags]
public enum DocxFindEdges : byte
{
    None = 0,
    /// <summary>It begins, or ends, with a paragraph: one beside it is that one's neighbour.</summary>
    Start = 1, End = 2, Paragraph = Start | End,
    /// <summary>Only markup without content between two blocks (the end of a bookmark or a comment's range): what stands on its two sides are neighbours.</summary>
    Markup = 4,
    /// <summary>Its text holds the ends of paragraphs and cells (<see cref="DocxTableText.ParagraphMark"/>, <see cref="DocxTableText.CellMark"/>).</summary>
    Marks = 8,
}

/// <summary>A block as a find reads it: its text as the edit offsets count it (null: none to edit), its marks (<see cref="DocxParagraphFind.MarkPlaces"/>), and what stands at its ends.</summary>
internal readonly record struct DocxFindBlock(string? Text, int[]? Marks, DocxFindEdges Edges)
{
    public bool IsMarkup => Edges == DocxFindEdges.Markup;
    /// <summary>No match goes from the paragraph before it into it; nor over a cell's end in it.</summary>
    public bool IsApart => !IsMarkup && (Text is null || (Edges & DocxFindEdges.Start) == 0);
    public bool HasCellEnd => (Edges & DocxFindEdges.Marks) != 0 && Text is not null && Text.IndexOf(DocxTableText.CellMark) >= 0;
    /// <summary>No match goes from it into the paragraph after it.</summary>
    public bool EndsApart => !IsMarkup && (Text is null || (Edges & DocxFindEdges.End) == 0);
}

/// <summary>A match over joined paragraphs, or in one of them; <paramref name="Text"/>: what it becomes, when that is made from the match.</summary>
internal readonly record struct DocxJoinedMatch(int Block, int Offset, int EndBlock, int EndOffset, string? Text);

/// <summary>
/// The searched text of a block: a soft hyphen is not in it (unless the find names one), a numbered note's mark and a field are one character each (<see cref="DocxTextFind.Matches"/>).
/// The page's own is vsCodeFindPlaces.ts searchedText.
/// </summary>
internal sealed class DocxSearchedText
{
    private const char SoftHyphen = '\u00AD';
    private readonly int[] _places, _ends;
    private readonly int _wholeLength;
    private readonly char[] _characters;

    public int Length { get; }
    public ReadOnlySpan<char> Characters => _characters.AsSpan(0, Length);
    /// <summary>The custom marks and the page and column breaks, in the searched text; null: none.</summary>
    public int[]? Custom { get; }

    /// <summary>Null: the searched text is the block's own, character for character.</summary>
    public static DocxSearchedText? Of(ReadOnlySpan<char> text, int[]? marks, bool dropsHyphens)
    {
        dropsHyphens = dropsHyphens && text.IndexOf(SoftHyphen) >= 0;
        int numbered = 0, fields = 0;
        for (int i = 0; marks is not null && i + 1 < marks.Length; i += 2)
            if (marks[i + 1] == DocxParagraphFind.FieldMark) fields++; else if (marks[i] == marks[i + 1]) numbered++;
        return dropsHyphens || numbered > 0 || fields > 0 ? new DocxSearchedText(text, marks, dropsHyphens, numbered, fields) : null;
    }

    private DocxSearchedText(ReadOnlySpan<char> text, int[]? marks, bool dropsHyphens, int numbered, int fields)
    {
        _wholeLength = text.Length;
        // the searched text, and where each of its characters stands in the block's and ends there
        _characters = new char[text.Length + numbered];
        _places = new int[_characters.Length];
        _ends = new int[_characters.Length];
        int length = 0;
        for (int i = 0, mark = 0; i <= text.Length; i++)
        {
            bool isField = false;
            for (; marks is not null && mark + 1 < marks.Length && marks[mark] <= i; mark += 2)
                if (marks[mark + 1] == DocxParagraphFind.FieldMark) isField = true;
                else if (marks[mark] == marks[mark + 1]) { _characters[length] = DocxTextFind.Mark; _places[length] = _ends[length] = i; length++; }
            if (i == text.Length || (dropsHyphens && text[i] == SoftHyphen)) continue;
            _characters[length] = isField ? DocxTextFind.Mark : text[i];
            _places[length] = i;
            _ends[length++] = i + 1;
        }
        Length = length;
        Custom = marks is null || 2 * (numbered + fields) == marks.Length ? null
            : marks.Where((_, i) => marks[i | 1] > marks[i & ~1] || marks[i | 1] == DocxParagraphFind.BreakMark).Select(place => place < 0 ? place : FirstAt(place, takesMarks: false)).ToArray();
    }

    /// <summary>The first searched character at or after a place, a mark at the place too or not.</summary>
    private int FirstAt(int place, bool takesMarks)
    {
        int low = 0, high = Length;
        while (low < high)
        {
            int middle = (low + high) / 2;
            if (_places[middle] < place || (!takesMarks && _places[middle] == place && _ends[middle] == place)) low = middle + 1; else high = middle;
        }
        return low;
    }

    /// <summary>Where a search from a place begins: from the start of a line (<paramref name="isLineStart"/>) the marks there are taken; from inside one, a mark at the place is behind it, as the match that ended there.</summary>
    public int StartIn(int place, bool isLineStart) => FirstAt(place, isLineStart);
    public int EndIn(int place) => place >= _wholeLength ? Length : FirstAt(place, takesMarks: true);

    /// <summary>Where a searched character stands in the block's text, and where what is searched ends there.</summary>
    public int PlaceOf(int searched) => searched < Length ? _places[searched] : _wholeLength;
    public int EndOf(int searched) => _ends[searched];
}

/// <summary>
/// Some paragraphs' searched texts joined with line ends, for an expression with a line end in it: a part of what VS Code matches on, the whole range's lines joined
/// (textModelSearch.ts _doFindMatchesMultiline). Wide enough by <see cref="DocxScriptExpression.LineReach"/>, a match that begins in its middle is the whole text's.
/// It is one of several texts where paragraphs are no neighbours (<see cref="DocxFindEdges"/>), each searched by itself (<see cref="StretchAt"/>).
/// </summary>
/// <param name="hasBefore">There is text before it that is not in it, but for the line end between.</param>
/// <param name="isEnd">The range's text ends where it ends.</param>
/// <param name="from">The range begins at this place of the first block; what stands before it there is no part of it.</param>
/// <param name="to">And ends at this one of the last.</param>
internal sealed class DocxJoinedText
{
    private readonly int[] _starts, _from;
    private readonly DocxSearchedText?[] _searched;
    private readonly IReadOnlyList<DocxFindBlock> _blocks;
    private readonly int _firstBlock;

    public string Text { get; }
    public bool IsEnd { get; }
    public bool HasPairs { get; }
    /// <summary>Where one of its texts ends and the next begins after one character.</summary>
    private readonly List<int> _cuts = [];

    public DocxJoinedText(IReadOnlyList<DocxFindBlock> blocks, int firstBlock, bool dropsHyphens, bool hasBefore, bool isEnd, int from = 0, int to = int.MaxValue)
    {
        (_blocks, _firstBlock, IsEnd) = (blocks, firstBlock, isEnd);
        _starts = new int[blocks.Count];
        _from = new int[blocks.Count];
        _searched = new DocxSearchedText?[blocks.Count];
        int length = blocks.Count;
        for (int i = 0; i < blocks.Count; i++) length += (_searched[i] = DocxSearchedText.Of(blocks[i].Text.AsSpan(), blocks[i].Marks, dropsHyphens))?.Length ?? blocks[i].Text?.Length ?? 0;
        char[] text = System.Buffers.ArrayPool<char>.Shared.Rent(length);
        try { Text = new string(text, 0, Join(text, hasBefore, from, to)); }
        finally { System.Buffers.ArrayPool<char>.Shared.Return(text); }
#if NETFRAMEWORK
        foreach (char c in Text) if (char.IsSurrogate(c)) { HasPairs = true; break; }
#else
        HasPairs = Text.AsSpan().IndexOfAnyInRange('\uD800', '\uDFFF') >= 0;
#endif
    }

    /// <summary>The blocks' texts written one after another, and where each begins; how many characters.</summary>
    private int Join(char[] text, bool hasBefore, int from, int to)
    {
        IReadOnlyList<DocxFindBlock> blocks = _blocks;
        int length = 0;
        bool hasText = hasBefore, goesOn = hasBefore;
        int markup = 0;      // the blocks before this one that are only markup: they stand where the next text begins
        for (int i = 0; i < blocks.Count; i++)
        {
            if (blocks[i].IsMarkup) { markup++; continue; }
            if (hasText)
            {
                if (!goesOn || blocks[i].IsApart) _cuts.Add(length);
                text[length++] = '\n';
            }
            (hasText, goesOn) = (true, !blocks[i].EndsApart);
            for (; markup >= 0; markup--) _starts[i - markup] = length;
            markup = 0;
            DocxSearchedText? searched = _searched[i];
            ReadOnlySpan<char> own = blocks[i].Text.AsSpan();
            int start = i > 0 ? 0 : InSearched(0, from), end = i < blocks.Count - 1 || to == int.MaxValue ? searched?.Length ?? own.Length : searched?.EndIn(to) ?? Math.Min(to, own.Length);
            _from[i] = start;
            Span<char> part = text.AsSpan(length, Math.Max(0, end - start));
            (searched is null ? own : searched.Characters).Slice(start, part.Length).CopyTo(part);
            if ((blocks[i].Edges & DocxFindEdges.Marks) != 0)
                for (int k = 0; k < part.Length; k++)
                {
                    if (part[k] == DocxTableText.CellMark) _cuts.Add(length + k);
                    if (part[k] is DocxTableText.ParagraphMark or DocxTableText.CellMark) part[k] = '\n';
                }
            length += part.Length;
        }
        for (; markup > 0; markup--) _starts[blocks.Count - markup] = length + 1;
        return length;
    }

    /// <summary>The text of its own that holds a place, from its start to its end; <paramref name="isEnd"/>: nothing of the range's text goes on after it.</summary>
    public (int Start, int End) StretchAt(int index, out bool isEnd)
    {
        int cut = _cuts.BinarySearch(index);
        if (cut < 0) cut = ~cut;
        isEnd = cut < _cuts.Count || IsEnd;
        return (cut > 0 ? _cuts[cut - 1] + 1 : 0, cut < _cuts.Count ? _cuts[cut] : Text.Length);
    }

    /// <summary>The first of the blocks begins with an empty paragraph that nothing goes on after.</summary>
    public static bool EndsAtStart(IReadOnlyList<DocxFindBlock> blocks, int index, bool isRangeEnd)
    {
        if (blocks[index].IsMarkup) return false;
        if (blocks[index].Text is not { } text) return true;
        if (text.Length > 0) return text[0] == DocxTableText.CellMark && blocks[index].HasCellEnd;
        if (blocks[index].EndsApart) return true;
        for (index++; index < blocks.Count && blocks[index].IsMarkup;) index++;
        return index < blocks.Count ? blocks[index].IsApart : isRangeEnd;
    }

    private int InSearched(int index, int place)
    {
        string text = _blocks[index].Text ?? "";
        place = Math.Min(place, text.Length);
        return _searched[index]?.StartIn(place, place == 0 || text[place - 1] is '\n' or '\r' or '\x07') ?? place;
    }

    /// <summary>A place of a block, in the joined text.</summary>
    public int IndexOf(int block, int offset)
    {
        int index = block - _firstBlock;
        return _starts[index] + Math.Max(0, InSearched(index, offset) - _from[index]);
    }

    /// <summary>The last place of a block's own: before the line end after it.</summary>
    public int EndOf(int block) => block - _firstBlock + 1 < _starts.Length ? _starts[block - _firstBlock + 1] - 1 : Text.Length;

    private int BlockAt(int index)
    {
        int low = 0, high = _starts.Length - 1;      // the last one that begins there: markup stands where the block after it does
        while (low < high)
        {
            int middle = (low + high + 1) / 2;
            if (_starts[middle] <= index) low = middle; else high = middle - 1;
        }
        return low;
    }

    /// <summary>The place in its block where a match ends: after its last character there, not past a mark or a hyphen behind that.</summary>
    public (int Block, int Offset) PlaceAfter(int index)
    {
        int block = BlockAt(index), at = index - _starts[block] + (index == _starts[block] ? 0 : _from[block]);
        if (index <= _starts[block]) return (_firstBlock + block, _from[block] == 0 ? 0 : PlaceOf(block, _from[block]));
        return (_firstBlock + block, _searched[block]?.EndOf(at - 1) ?? at);
    }

    private int PlaceOf(int block, int searched) => _searched[block]?.PlaceOf(searched) ?? searched;

    /// <summary>
    /// The places of a match; null: one no replace can make, in what is no text, over a part of a custom mark, a note's mark alone (vsCodeFindPlaces.ts JoinedBlocks.rangeOf).
    /// It is passed over, the search goes on after it.
    /// </summary>
    public DocxJoinedMatch? RangeOf(int start, int length)
    {
        int first = BlockAt(start), last = BlockAt(start + length);
        int startIn = start - _starts[first] + _from[first], endIn = start + length - _starts[last] + _from[last];
        for (int i = first; i <= last; i++)
        {
            if (_blocks[i].IsMarkup) continue;
            if (_blocks[i].Text is null) return null;
            int[]? custom = _searched[i] is { } searched ? searched.Custom : _blocks[i].Marks;
            int from = i == first ? startIn : -1, to = i == last ? endIn : int.MaxValue / 2;
            if (custom is not null && DocxParagraphFind.SpansMark(custom, from, to - from)) return null;
        }
        int offset = PlaceOf(first, startIn);
        if (first == last)
        {
            int end = length == 0 ? offset : _searched[first]?.EndOf(endIn - 1) ?? endIn;
            return end == offset && length > 0 ? null : new DocxJoinedMatch(_firstBlock + first, offset, _firstBlock + first, end, null);
        }
        return new DocxJoinedMatch(_firstBlock + first, offset, _firstBlock + last, endIn == 0 ? 0 : _searched[last]?.EndOf(endIn - 1) ?? endIn, null);
    }

    /// <summary>A part of a match for the new text: without marks and fields, and a paragraph's own line break as one (U+2028; a line end makes a new paragraph).</summary>
    public string PartOf(int start, int length)
    {
        if (Text.AsSpan(start, length).IndexOfAny('\n', DocxTextFind.Mark) < 0) return Text.Substring(start, length);
        var part = new StringBuilder(length);
        for (int i = start; i < start + length; i++)
            if (Text[i] == '\n') part.Append(IsBreakAt(i) ? '\u2028' : '\n');
            else if (Text[i] != DocxTextFind.Mark) part.Append(Text[i]);
        return part.ToString();
    }

    private bool IsBreakAt(int index)
    {
        int block = BlockAt(index);
        if (index < _starts[block] || index >= EndOf(_firstBlock + block)) return false;      // between two blocks
        return _blocks[block].Text![PlaceOf(block, index - _starts[block] + _from[block])] == '\n';
    }
}
