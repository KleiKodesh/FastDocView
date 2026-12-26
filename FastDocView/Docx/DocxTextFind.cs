using System.Collections.Concurrent;
using System.Globalization;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>What the notebook's find looks for, matched line by line in a block's text: a plain text (<see cref="DocxPlainFind"/>) or an expression (<see cref="DocxExpressionFind"/>).</summary>
public abstract class DocxTextFind
{
    private const char SoftHyphen = '\u00AD';
    /// <summary>A numbered note's mark, or a field that is one character, in the searched text: no character a document can hold.</summary>
    private protected const char Mark = '\u0001';

    /// <summary>The length of every match (but one with soft hyphens in it); -1: each has its own.</summary>
    internal abstract int Length { get; }

    /// <summary>The soft hyphens of a text count: what is looked for names one.</summary>
    private protected abstract bool NamesSoftHyphen { get; }

    /// <summary>
    /// The matches inside [<paramref name="from"/>, <paramref name="to"/>) of a block's text, in order, none overlapping; one that takes a part
    /// of a note's own (custom) mark is passed over (<see cref="DocxParagraphFind.SpansMark"/>).
    /// </summary>
    /// <param name="seesLines">What stands before <paramref name="from"/> and past <paramref name="to"/> on their lines is seen (VS Code's findNextMatch);
    /// else that part of the text is all there is (its _findMatchesInLine, on the line's substring).</param>
    /// <param name="replace">Each match's new text is made too, unless it is one for all.</param>
    /// <remarks>
    /// As LibreOffice (findtxt.cxx lcl_CleanStr, DoSearch's aFltArr): a soft hyphen is passed over unless it is asked for, and goes with the match it is
    /// inside; a numbered note's mark is one character of the searched text (a footnote is no case there), and so is a field that is one character (0x7F there), so <c>.*</c> runs over it and <c>ab</c> does not match across it.
    /// The new text has none of them: a group's mark or field goes with the match. A field that shows nothing is a character too (there it is taken off the ends of the paragraph).
    /// Unlike there, a match of nothing but the mark is none: it has no text here to select. A comment's anchor, passed over there too, has no text here to begin with.
    /// </remarks>
    internal DocxBlockMatches Matches(ReadOnlySpan<char> text, int[]? marks, int from, int to, bool seesLines, DocxReplaceText? replace)
    {
        bool dropsHyphens = !NamesSoftHyphen && text.IndexOf(SoftHyphen) >= 0;
        int numbered = 0, fields = 0;
        for (int i = 0; marks is not null && i + 1 < marks.Length; i += 2)
            if (marks[i + 1] == DocxParagraphFind.FieldMark) fields++; else if (marks[i] == marks[i + 1]) numbered++;
        if (!dropsHyphens && numbered == 0 && fields == 0) return MatchesIn(text, marks, from, to, seesLines, replace);
        to = Math.Min(to, text.Length);
        if (from > to) return default;
        // the searched text, and where each of its characters stands in the block's and ends there
        var clean = new char[text.Length + numbered];
        int[] places = new int[clean.Length], ends = new int[clean.Length];
        int length = 0;
        for (int i = 0, mark = 0; i <= text.Length; i++)
        {
            bool isField = false;
            for (; marks is not null && mark + 1 < marks.Length && marks[mark] <= i; mark += 2)
                if (marks[mark + 1] == DocxParagraphFind.FieldMark) isField = true;
                else if (marks[mark] == marks[mark + 1]) { clean[length] = Mark; places[length] = ends[length] = i; length++; }
            if (i == text.Length || (dropsHyphens && text[i] == SoftHyphen)) continue;
            clean[length] = isField ? Mark : text[i];
            places[length] = i;
            ends[length++] = i + 1;
        }
        // the first of them at or after a place, a mark at the place too or not
        int FirstAt(int place, bool takesMarks)
        {
            int low = 0, high = length;
            while (low < high)
            {
                int middle = (low + high) / 2;
                if (places[middle] < place || (!takesMarks && places[middle] == place && ends[middle] == place)) low = middle + 1; else high = middle;
            }
            return low;
        }
        int[]? custom = marks is null || 2 * (numbered + fields) == marks.Length ? null
            : marks.Where((_, i) => marks[i | 1] > marks[i & ~1]).Select(place => FirstAt(place, takesMarks: false)).ToArray();
        // from the start of a line the marks there are taken; from inside one, a mark at the place is behind it, as the match that ended there
        int first = FirstAt(from, takesMarks: from == 0 || text[from - 1] is '\n' or '\r' or '\x07'), last = to == text.Length ? length : FirstAt(to, takesMarks: true);
        DocxBlockMatches found = MatchesIn(clean.AsSpan(0, length), custom, first, last, seesLines, replace);
        if (found.Count == 0) return default;
        var starts = new List<int>(found.Count);
        var lengths = new List<int>(found.Count);
        List<string>? texts = found.Texts is null ? null : new List<string>(found.Count);
        for (int i = 0; i < found.Count; i++)
        {
            int matched = found.Lengths?[i] ?? Length, start = found.Starts![i] < length ? places[found.Starts[i]] : text.Length;
            int end = matched == 0 ? start : ends[found.Starts[i] + matched - 1];
            // a mark alone; or the empty match just found, again on the mark's other side
            if (end == start && (matched > 0 || (starts.Count > 0 && starts[starts.Count - 1] == start && lengths[lengths.Count - 1] == 0))) continue;
            starts.Add(start);
            lengths.Add(end - start);
            texts?.Add(found.Texts![i]);
        }
        return new DocxBlockMatches(starts, lengths, texts);
    }

    private protected abstract DocxBlockMatches MatchesIn(ReadOnlySpan<char> text, int[]? marks, int from, int to, bool seesLines, DocxReplaceText? replace);

    /// <summary>
    /// A whole word: at each end the line [<paramref name="from"/>, <paramref name="to"/>) ends too, or a character that parts words stands there.
    /// LibreOffice's Whole words only (i18npool textsearch.cxx TextSearch::IsDelimiter, cclass_unicode.cxx getCharType): all but letters and digits
    /// part words, a maqaf, a curly quote and a note's mark too. Unlike there a combining mark, a Hebrew point, goes with its letter; and an expression takes it too.
    /// </summary>
    private protected static bool IsWholeWord(ReadOnlySpan<char> text, int start, int end, int from, int to) =>
        (start == from || PartsWords(text[start - 1])) && (end == to || PartsWords(text[end]));

    /// <summary>The page's own is vsCodeFind.ts partsWords. A character beyond the first plane parts words, its halves being no letters.</summary>
    internal static bool PartsWords(char c) => !DocxScriptExpression.IsNewLetterOrMark(c) && char.GetUnicodeCategory(c) is not (UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter or UnicodeCategory.TitlecaseLetter
        or UnicodeCategory.ModifierLetter or UnicodeCategory.OtherLetter or UnicodeCategory.DecimalDigitNumber or UnicodeCategory.LetterNumber or UnicodeCategory.OtherNumber
        or UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark);
}

/// <summary>The matches of one block: where each starts, how long it is (null: all as long as the find's <see cref="DocxTextFind.Length"/>), what it becomes (null: the one text of the replace).</summary>
internal readonly record struct DocxBlockMatches(List<int>? Starts, List<int>? Lengths = null, List<string>? Texts = null)
{
    public int Count => Starts?.Count ?? 0;
}

/// <summary>
/// An expression looked for line by line, as VS Code finds one (textModelSearch.ts Searcher.next), on .NET's own engine
/// (<see cref="DocxScriptExpression"/>). A paragraph's own line break ends a line, as a line's end does there: an expression with a line end in
/// it is the page's. One that takes too long for one match, as an expression that never ends, is given up, with nothing changed
/// (<see cref="DocxEditRefusal.FindTooSlow"/>), as LibreOffice's search has a limit for each call that looks for the next match, 23,000 of ICU's steps
/// (i18npool textsearch.cxx TextSearch::RESrchPrepare, setTimeLimit). The search as a whole has none, as VS Code's.
/// </summary>
public sealed class DocxExpressionFind : DocxTextFind
{
    /// <summary>One search from one place may take this long.</summary>
    private static readonly TimeSpan MatchLimit = TimeSpan.FromSeconds(2);

    private readonly string _expression, _pairsExpression;
    private readonly DocxScriptExpression.Landmark? _landmark, _pairsLandmark;
    private readonly bool _wholeWord, _matchesEmptyParagraph;
    // a Regex keeps one runner: each worker takes a searcher of its own, and puts it back
    private readonly ConcurrentBag<Searcher> _free = [], _freeForPairs = [];

    /// <exception cref="DocxEditRefusedException"><see cref="DocxEditRefusal.FindNotRead"/>: the page searches this one itself.</exception>
    public DocxExpressionFind(string source, bool matchCase, bool wholeWord)
    {
        if (source.Length == 0 || source.IndexOfAny(['\n', '\r', '\x07']) >= 0 || HasLineEnd(source)) throw new DocxEditRefusedException("An expression with a line end is not read here.", DocxEditRefusal.FindNotRead);
        try
        {
            _expression = DocxScriptExpression.Translate(source, !matchCase, readsPairs: false, out _landmark);
            _pairsExpression = DocxScriptExpression.Translate(source, !matchCase, readsPairs: true, out _pairsLandmark);
            _free.Add(new Searcher(_expression, _landmark));
            _freeForPairs.Add(new Searcher(_pairsExpression, _pairsLandmark));
        }
        catch (Exception exception) when (exception is NotSupportedException or ArgumentException) { throw new DocxEditRefusedException(exception.Message, DocxEditRefusal.FindNotRead); }
        _wholeWord = wholeWord;
        _matchesEmptyParagraph = source is "^" or "$" or "^$" or "$^";
        NamesSoftHyphen = source.IndexOf('\u00AD') >= 0 || new[] { "\\xAD", "\\u00AD", "\\u{AD}", "\\u{00AD}" }.Any(name => source.IndexOf(name, StringComparison.OrdinalIgnoreCase) >= 0);
    }

    internal override int Length => -1;
    private protected override bool NamesSoftHyphen { get; }

    /// <summary>
    /// .NET's engine, told where no match can begin. V8 makes machine code of an expression (irregexp); .NET's engine interprets it in the service, which has no code
    /// made while it runs (native AOT), and one that may begin at every letter, <c>([a-z]*)word</c>, is tried whole at each letter of the document. What every match
    /// holds (<see cref="DocxScriptExpression.Landmark"/>) is looked for first, a plain look for a few characters: a line without it holds no match, and before it only
    /// the places it can be reached from are tried. The matches are the same.
    /// </summary>
    private sealed class Searcher(string expression, DocxScriptExpression.Landmark? landmark)
    {
        /// <summary>At most this many places before the landmark are tried one by one; more are left to the engine, from the first of them on.</summary>
        private const int PlacesTried = 32;

        public readonly Regex Expression = Made(expression);
        public readonly Regex? Landmark = landmark is { } looked ? Made(looked.Text) : null;
        private readonly Regex? _before = landmark is { } reached ? Made($"(?>{reached.Before}*)", RegexOptions.RightToLeft) : null, _here = landmark is null ? null : Made($@"\G(?:{expression})");

        private static Regex Made(string expression, RegexOptions options = RegexOptions.None) => new(expression, options | RegexOptions.CultureInvariant, MatchLimit);

        /// <summary>The first match at or after <paramref name="at"/>.</summary>
        public Match Next(string text, int at)
        {
            if (Landmark is null) return Expression.Match(text, at);
            while (true)
            {
                Match landmark = Landmark.Match(text, at);
                if (!landmark.Success) return landmark;
                int first = landmark.Index == at ? at : _before!.Match(text, at, landmark.Index - at).Index;
                if (landmark.Index - first > PlacesTried) return Expression.Match(text, first);
                for (; first <= landmark.Index; first++)
                    if (_here!.Match(text, first) is { Success: true } match) return match;
                at = first;
            }
        }
    }

    /// <summary>isMultilineRegexSource, but for \W: one that takes a line end only by the way stays inside its line, as \s and [^a] do there.</summary>
    private static bool HasLineEnd(string source)
    {
        for (int i = 0; i + 1 < source.Length; i++)
            if (source[i] == '\\' && source[++i] is 'n' or 'r') return true;
        return false;
    }

    private protected override DocxBlockMatches MatchesIn(ReadOnlySpan<char> text, int[]? marks, int from, int to, bool seesLines, DocxReplaceText? replace)
    {
        to = Math.Min(to, text.Length);
        if (from > to) return default;
#if NETFRAMEWORK
        bool hasPairs = false;
        foreach (char c in text) if (char.IsSurrogate(c)) { hasPairs = true; break; }
#else
        bool hasPairs = text.IndexOfAnyInRange('\uD800', '\uDFFF') >= 0;
#endif
        ConcurrentBag<Searcher> free = hasPairs ? _freeForPairs : _free;
        if (!free.TryTake(out Searcher? searcher)) searcher = hasPairs ? new Searcher(_pairsExpression, _pairsLandmark) : new Searcher(_expression, _landmark);
        var found = new Found(marks, replace is { Fixed: null } ? replace : null);
        try
        {
            int at = from;
            if (seesLines) while (at > 0 && !IsLineEnd(text[at - 1])) at--;      // the line's start
            while (at <= to)
            {
                int end = at;
                while (end < text.Length && !IsLineEnd(text[end])) end++;
                // an empty paragraph is found by its own expressions only (LibreOffice findtxt.cxx DoSearch): not by \s* or a|
                if (!_matchesEmptyParagraph && at == end && (at == 0 || text[at - 1] is '\r' or '\x07') && (end == text.Length || text[end] is '\r' or '\x07')) { at++; continue; }
                if (!seesLines) end = Math.Min(end, to);
                if (!InLine(searcher, text.Slice(at, end - at), at, Math.Max(from, at), to, hasPairs, ref found)) break;
                at = end + 1;
            }
        }
        catch (RegexMatchTimeoutException) { throw TooSlow(); }
        free.Add(searcher);
        return new DocxBlockMatches(found.Starts, found.Lengths, found.Texts);
    }

    internal static DocxEditRefusedException TooSlow() => new("The expression takes too long.", DocxEditRefusal.FindTooSlow);

    private static bool IsLineEnd(char c) => c is '\n' or '\r' or '\x07';

    private struct Found(int[]? marks, DocxReplaceText? replace)
    {
        public readonly DocxReplaceText? Replace = replace;
        public List<int>? Starts, Lengths;
        public List<string>? Texts;

        public void Add(int start, int length, string? text)
        {
            (Starts ??= []).Add(start);
            (Lengths ??= []).Add(length);
            if (text is not null) (Texts ??= []).Add(text);
        }

        public readonly bool Spans(int start, int length) => DocxParagraphFind.SpansMark(marks, start, length);
    }

    /// <summary>
    /// Searcher.next over one line that starts at <paramref name="lineStart"/> of the text, from <paramref name="from"/> on: it ends with a match that reaches
    /// the line's end, and an empty match just found moves on by one character. False: a match goes on past <paramref name="to"/>, nothing after it counts.
    /// </summary>
    private bool InLine(Searcher searcher, ReadOnlySpan<char> line, int lineStart, int from, int to, bool hasPairs, ref Found found)
    {
#if !NETFRAMEWORK
        if (searcher.Landmark?.IsMatch(line, from - lineStart) == false) return true;
        if (!hasPairs && found.Replace is null && searcher.Landmark is null)
        {
            // no string made: most paragraphs hold no match, and the places are all that is asked
            foreach (ValueMatch match in searcher.Expression.EnumerateMatches(line, from - lineStart))
            {
                int start = lineStart + match.Index, end = start + match.Length;
                if (end > to) return false;
                if ((!_wholeWord || IsWholeWord(line, match.Index, match.Index + match.Length, 0, line.Length)) && !found.Spans(start, match.Length)) found.Add(start, match.Length, null);
                if (match.Index + match.Length == line.Length) break;
            }
            return true;
        }
        if (!hasPairs && searcher.Landmark is null && !searcher.Expression.IsMatch(line, from - lineStart)) return true;
#endif
        string text = line.ToString();
        int lastStart = -1, lastLength = 0;
        for (int at = from - lineStart; at <= text.Length && lastStart + lastLength != text.Length;)
        {
            Match match = searcher.Next(text, at);
            if (!match.Success) break;
            int start = match.Index, length = match.Length;
            at = start + length;
            if (length == 0 && hasPairs && start > 0 && start < text.Length && char.IsSurrogatePair(text[start - 1], text[start])) { at = start + 1; continue; }      // no place inside a pair
            if (start == lastStart && length == lastLength)
            {
                at += start + 1 < text.Length && char.IsSurrogatePair(text[start], text[start + 1]) ? 2 : 1;
                continue;
            }
            (lastStart, lastLength) = (start, length);
            if (lineStart + start + length > to) return false;
            if ((_wholeWord && !IsWholeWord(text.AsSpan(), start, start + length, 0, text.Length)) || found.Spans(lineStart + start, length)) continue;
            string? made = null;
            if (found.Replace is not null)
            {
                var groups = new string?[match.Groups.Count];
                for (int i = 0; i < groups.Length; i++) groups[i] = match.Groups[i].Success ? match.Groups[i].Value.Replace(Mark.ToString(), "") : null;      // a mark or field goes with the match
                made = found.Replace.For(groups);
            }
            found.Add(lineStart + start, length, made);
        }
        return true;
    }
}
