namespace FastDocView.Docx;

/// <summary>
/// A plain text looked for line by line, as VS Code finds one that is no regular expression (textModelSearch.ts: indexOf when the
/// letter case is settled, else an expression with the flags "iu"; isValidMatch for whole words). Only for a text both read alike:
/// <see cref="Reads"/>. The page keeps its own for everything else (useVsCodeFind.ts).
/// </summary>
public sealed class DocxPlainFind
{
    private readonly string _query;
    private readonly bool _foldsCase, _wholeWord;
    private readonly char[] _firstForms;

    public DocxPlainFind(string query, bool matchCase, bool wholeWord)
    {
        if (!Reads(query, matchCase)) throw new ArgumentException("The text is not one found here.", nameof(query));
        _query = query;
        _wholeWord = wholeWord;
        _foldsCase = !matchCase && query.Any(IsAsciiLetter);
        _firstForms = _foldsCase ? FormsOf(query[0]) : [query[0]];
    }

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
    public List<int>? StartsIn(string text, int[]? marks, int from, int to) => StartsIn(text.AsSpan(), marks, from, to);

    /// <inheritdoc cref="StartsIn(string, int[], int, int)"/>
    internal List<int>? StartsIn(ReadOnlySpan<char> text, int[]? marks, int from, int to)
    {
        List<int>? starts = null;
        to = Math.Min(to, text.Length);
        for (int at = Next(text, from, to); at >= 0; at = Next(text, at + _query.Length, to))
            if ((!_wholeWord || IsWholeWord(text, at, from, to)) && !DocxParagraphFind.SpansMark(marks, at, _query.Length)) (starts ??= []).Add(at);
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

    /// <summary>textModelSearch.ts isValidMatch, with the default word separators; the ends of the line and of the part searched part words too.</summary>
    private bool IsWholeWord(ReadOnlySpan<char> text, int start, int from, int to)
    {
        int end = start + _query.Length;
        return (start == from || IsSeparator(text[start - 1]) || IsSeparator(text[start])) && (end == to || IsSeparator(text[end]) || IsSeparator(text[end - 1]));
    }

    private static bool IsSeparator(char c) => c is ' ' or '\t' or '\n' or '\r' or '\x07' || (c < 0x80 && "`~!@#$%^&*()-=+[{]}\\|;:'\",.<>/?".IndexOf(c) >= 0);
}

/// <summary>The matches of one bounded step: block and start for each, ascending. <see cref="NextBlock"/>: where the next step goes on; -1 at the end.</summary>
public sealed record DocxPlainMatches(int[] Places, int NextBlock);

/// <summary>
/// Replace All of a plain text in one step (VS Code findModel.ts _largeReplaceAll: past the matches it lists, the search and the edit
/// are one): every match from the edit's block and <paramref name="Offset"/> to <paramref name="EndOffset"/> of
/// <paramref name="EndBlock"/> becomes <paramref name="Text"/>. Journaled as the changes it made.
/// </summary>
public sealed record DocxParagraphReplacePlain(int Offset, int EndBlock, int EndOffset, DocxPlainFind Find, int Length, string Text) : DocxParagraphEdit;
