namespace FastDocView.Docx;

/// <summary>
/// A plain text looked for line by line, as VS Code finds one that is no regular expression (textModelSearch.ts: indexOf when the
/// letter case is settled, else an expression with the flags "iu"; isValidMatch for whole words). Only for a text both read alike:
/// <see cref="Reads"/>. An expression: <see cref="DocxExpressionFind"/>. The page keeps its own for everything else (useVsCodeFind.ts).
/// </summary>
public sealed class DocxPlainFind : DocxTextFind
{
    private readonly string _query;
    private readonly bool _foldsCase, _wholeWord;
    private readonly char[] _firstForms;

    public DocxPlainFind(string query, bool matchCase, bool wholeWord)
    {
        if (!Reads(query, matchCase)) throw new ArgumentException("The text is not one found here.", nameof(query));
        _query = query;
        Key = $"text {matchCase} {wholeWord} {query}";
        _wholeWord = wholeWord;
        _foldsCase = !matchCase && query.Any(IsAsciiLetter);
        _firstForms = _foldsCase ? FormsOf(query[0]) : [query[0]];
    }

    internal override string Key { get; }

    /// <summary>
    /// Not empty, inside one line, no half of a surrogate pair (an expression with "u" passes over pairs whole), and with the case
    /// aside no letter whose forms are not known here: ASCII's are (<see cref="FormsOf"/>), a text of one case has none.
    /// </summary>
    public static bool Reads(string query, bool matchCase)
    {
        if (query.Length == 0) return false;
        foreach (char c in query)
            if (c is '\n' or '\r' or '\x07' || char.IsSurrogate(c) || (!matchCase && c >= 0x80 && char.ToLowerInvariant(c) != char.ToUpperInvariant(c))) return false;
        return true;
    }

    internal override int Length => _query.Length;
    private protected override bool NamesSoftHyphen => _query.IndexOf('\u00AD') >= 0;

    private protected override DocxBlockMatches MatchesIn(ReadOnlySpan<char> text, int[]? marks, int from, int to, bool seesLines, DocxReplaceText? replace, CancellationToken stop)
    {
        List<int>? starts = StartsIn(text, marks, from, to, seesLines);
        if (starts is null || replace is not { Fixed: null }) return new DocxBlockMatches(starts);
        var texts = new List<string>(starts.Count);
        foreach (int start in starts) texts.Add(replace.For([text.Slice(start, _query.Length).ToString()]));
        return new DocxBlockMatches(starts, null, texts);
    }

    private static bool IsAsciiLetter(char c) => (uint)((c | 0x20) - 'a') < 26;

    /// <summary>What a letter matches with the flags "iu" (ECMA-262 Canonicalize, simple case folding): k also the Kelvin sign, s also the long s.</summary>
    private static char[] FormsOf(char c)
    {
        if (!IsAsciiLetter(c)) return [c];
        char lower = (char)(c | 0x20), upper = (char)(c & ~0x20);
        return lower switch { 'k' => [lower, upper, 'K'], 's' => [lower, upper, 'ſ'], _ => [lower, upper] };
    }

    private static bool Same(char asked, char found) =>
        asked == found || (IsAsciiLetter(asked) && ((asked ^ found) == 0x20 || (found == 'K' && (asked | 0x20) == 'k') || (found == 'ſ' && (asked | 0x20) == 's')));

    /// <summary>The starts of the matches inside [<paramref name="from"/>, <paramref name="to"/>) of a block's text, none overlapping; a match across a note's mark is passed over (<see cref="DocxParagraphFind.SpansMark"/>). Null: none.</summary>
    internal List<int>? StartsIn(ReadOnlySpan<char> text, int[]? marks, int from, int to, bool seesLines = false)
    {
        List<int>? starts = null;
        to = Math.Min(to, text.Length);
        for (int at = Next(text, from, to); at >= 0; at = Next(text, at + _query.Length, to))
            if ((!_wholeWord || IsWholeWord(text, at, at + _query.Length, seesLines ? 0 : from, seesLines ? text.Length : to)) && !DocxParagraphFind.SpansMark(marks, at, _query.Length)) (starts ??= []).Add(at);
        return starts;
    }

    private int Next(ReadOnlySpan<char> text, int from, int to)
    {
        if (to - from < _query.Length) return -1;
        if (!_foldsCase)
        {
            int found = text.Slice(from, to - from).IndexOf(_query.AsSpan(), StringComparison.Ordinal);
            return found < 0 ? -1 : from + found;
        }
        for (int last = to - _query.Length; from <= last; from++)
        {
            int found = text.Slice(from, last - from + 1).IndexOfAny(_firstForms);
            if (found < 0) return -1;
            from += found;
            int same = 1;
            while (same < _query.Length && Same(_query[same], text[from + same])) same++;
            if (same == _query.Length) return from;
        }
        return -1;
    }
}

/// <summary>Where the first step of a find began (<see cref="DocxWindowedDocument.FindPlain"/>), and whether a match ended where this one begins.</summary>
public readonly record struct DocxFindStart(int Block, int Offset, bool IsGoingOn);

/// <summary>The matches of one bounded step: block and start for each, ascending. <see cref="NextBlock"/>: where the next step goes on; -1 at the end.</summary>
public sealed record DocxPlainMatches(int[] Places, int NextBlock)
{
    /// <summary>Each match's length; null: all as long as the plain text looked for (none has a soft hyphen in it).</summary>
    public int[]? Lengths { get; init; }
    /// <summary>For an expression with a line end in it, where each match ends: block and offset for each (<see cref="Lengths"/> is not told then).</summary>
    public int[]? Ends { get; init; }
    /// <summary>For one with a line end: a match ended at this offset of <see cref="NextBlock"/>, the next step begins there; -1: at the block's start.</summary>
    public int NextOffset { get; init; } = -1;
    /// <summary>What each match becomes, when it was asked and is made from the match.</summary>
    public string[]? Texts { get; init; }
}

/// <summary>The cells a search stays in, by the two places of a selection of cells in one table block; <paramref name="IsCell"/>: one cell, selected as a cell.</summary>
public readonly record struct DocxFindCells(int Offset, int EndOffset, bool IsCell);

/// <summary>
/// Replace All in one step (VS Code findModel.ts _largeReplaceAll: past the matches it lists, the search and the edit
/// are one): every match from the edit's block and <paramref name="Offset"/> to <paramref name="EndOffset"/> of
/// <paramref name="EndBlock"/> becomes its text of <paramref name="With"/>. Journaled as the changes it made.
/// </summary>
public sealed record DocxParagraphReplacePlain(int Offset, int EndBlock, int EndOffset, DocxTextFind Find, DocxReplaceText With) : DocxParagraphEdit
{
    /// <summary>Asked to stop (another thread's), before the new text takes the old one's place: nothing is changed (<see cref="DocxEditRefusal.Stopped"/>). It has no limit of its own.</summary>
    public System.Threading.CancellationToken Stop { get; init; }
    /// <summary>Places told moved by the edit (<see cref="DocxEditOutcome.Kept"/>): block and offset for each, as the ends of a selection.</summary>
    public int[]? Keep { get; init; }
    /// <summary>Only the matches in these cells of the edit's block.</summary>
    public DocxFindCells? Cells { get; init; }
}
