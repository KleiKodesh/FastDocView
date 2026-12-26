using System.Text;

namespace FastDocView.Docx;

/// <summary>A block as a find reads it: its text as the edit offsets count it (null: none to edit), its marks (<see cref="DocxParagraphFind.MarkPlaces"/>), and whether it is one of cells or of a content control.</summary>
internal readonly record struct DocxFindBlock(string? Text, int[]? Marks, bool IsTable);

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
    /// <summary>The custom marks, in the searched text; null: none.</summary>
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
            : marks.Where((_, i) => marks[i | 1] > marks[i & ~1]).Select(place => FirstAt(place, takesMarks: false)).ToArray();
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

    public DocxJoinedText(IReadOnlyList<DocxFindBlock> blocks, int firstBlock, bool dropsHyphens, bool hasBefore, bool isEnd, int from = 0, int to = int.MaxValue)
    {
        (_blocks, _firstBlock, IsEnd) = (blocks, firstBlock, isEnd);
        _starts = new int[blocks.Count];
        _from = new int[blocks.Count];
        _searched = new DocxSearchedText?[blocks.Count];
        int length = blocks.Count;
        for (int i = 0; i < blocks.Count; i++) length += (_searched[i] = DocxSearchedText.Of(blocks[i].Text.AsSpan(), blocks[i].Marks, dropsHyphens))?.Length ?? blocks[i].Text?.Length ?? 0;
        var text = new char[length];
        length = 0;
        for (int i = 0; i < blocks.Count; i++)
        {
            if (i > 0 || hasBefore) text[length++] = '\n';
            _starts[i] = length;
            DocxSearchedText? searched = _searched[i];
            ReadOnlySpan<char> own = blocks[i].Text.AsSpan();
            int start = i > 0 ? 0 : InSearched(0, from), end = i < blocks.Count - 1 || to == int.MaxValue ? searched?.Length ?? own.Length : searched?.EndIn(to) ?? Math.Min(to, own.Length);
            _from[i] = start;
            Span<char> part = text.AsSpan(length, Math.Max(0, end - start));
            (searched is null ? own : searched.Characters).Slice(start, part.Length).CopyTo(part);
            length += part.Length;
            if (blocks[i].IsTable)
                for (int k = 0; k < part.Length; k++) if (part[k] is '\r' or '\x07') part[k] = '\n';
        }
        Text = new string(text, 0, length);
#if NETFRAMEWORK
        foreach (char c in Text) if (char.IsSurrogate(c)) { HasPairs = true; break; }
#else
        HasPairs = Text.AsSpan().IndexOfAnyInRange('\uD800', '\uDFFF') >= 0;
#endif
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
        int found = Array.BinarySearch(_starts, index);
        return found >= 0 ? found : Math.Max(0, ~found - 1);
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
    /// The places of a match; null: one no replace can make, paragraphs joined with a table, a content control or what is no text, a part of a custom mark, a note's mark
    /// alone (vsCodeFindPlaces.ts JoinedBlocks.rangeOf). It is passed over, the search goes on after it.
    /// </summary>
    public DocxJoinedMatch? RangeOf(int start, int length)
    {
        int first = BlockAt(start), last = BlockAt(start + length);
        int startIn = start - _starts[first] + _from[first], endIn = start + length - _starts[last] + _from[last];
        for (int i = first; i <= last; i++)
        {
            if (_blocks[i].Text is null || (first != last && _blocks[i].IsTable)) return null;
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
