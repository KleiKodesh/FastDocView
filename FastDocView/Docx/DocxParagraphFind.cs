using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// What find / replace looks for: <paramref name="Query"/> as typed (or a .NET regular expression when
/// <paramref name="IsRegex"/>), case-sensitive when <paramref name="MatchCase"/>, and with <paramref name="WholeWord"/> only
/// matches bounded as VS Code bounds them (<see cref="DocxParagraphFind.IsWholeWord"/>) - VS Code's find widget options. Matched against a paragraph's text as
/// the edit offsets count it (<see cref="DocxParagraphEditor.Text"/>), one paragraph at a time: a match never spans paragraphs.
/// </summary>
public sealed record DocxFindOptions(string Query, bool MatchCase = false, bool WholeWord = false, bool IsRegex = false);

/// <summary>
/// Replace (<see cref="DocxFindOptions"/>): every match in paragraphs <c>blockIndex</c>..<paramref name="EndBlock"/>
/// (<paramref name="Occurrence"/> -1), or only match number <paramref name="Occurrence"/> of paragraph <c>blockIndex</c>
/// (Replace one), becomes <paramref name="Replacement"/> (a regex's <c>$1</c>... expanded). One change of the body: one
/// undo step, one journal record, one index update. Paragraphs without a match are left byte for byte.
/// </summary>
public sealed record DocxParagraphReplaceMatches(int EndBlock, DocxFindOptions Find, string Replacement, int Occurrence = -1) : DocxParagraphEdit;

/// <summary>One bounded find step over paragraphs: hit blocks (ascending) and their match counts; where to go on.</summary>
public sealed record DocxFindStep(int[] HitBlocks, int[] HitCounts, int NextBlock, bool ReachedEnd);

/// <summary>
/// Finds and replaces matches in one paragraph's text or XML, as VS Code's editor does in one line
/// (src/vs/editor/common/model/textModelSearch.ts: <c>Searcher.next</c>, <c>isValidMatch</c>; replace strings:
/// src/vs/editor/contrib/find/browser/replacePattern.ts <c>parseReplaceString</c>, ported in <see cref="DocxReplacePattern"/>).
/// The regex dialect is .NET's (VS Code's is JavaScript's): the same for the usual constructs.
/// </summary>
public static class DocxParagraphFind
{
    /// <summary>A pathological regular expression stops a FIND here (per paragraph) instead of hanging the service (the page
    /// says "invalid or too slow"); a replace runs without a limit, so the journal's replay of one that was made never fails on time.</summary>
    private static readonly TimeSpan MatchTimeout = TimeSpan.FromSeconds(2);

    /// <summary>VS Code's default <c>editor.wordSeparators</c> (src/vs/editor/common/core/wordHelper.ts USUAL_WORD_SEPARATORS);
    /// space and tab are whitespace (wordCharacterClassifier.ts) - both end a word.</summary>
    private const string WordSeparators = "`~!@#$%^&*()-=+[{]}\\|;:'\",.<>/? \t";

    /// <summary>
    /// The pattern for <paramref name="options"/> (whole word is a filter on the matches, as VS Code's, not part of the
    /// pattern). Throws <see cref="ArgumentException"/> for a regular expression .NET does not parse (the page shows it as invalid).
    /// </summary>
    public static Regex Pattern(DocxFindOptions options, bool timeLimited = true)
    {
        if (string.IsNullOrEmpty(options.Query)) throw new ArgumentException("The find text is empty.", nameof(options));
        string pattern = options.IsRegex ? options.Query : Regex.Escape(options.Query);
        RegexOptions flags = RegexOptions.CultureInvariant | (options.MatchCase ? RegexOptions.None : RegexOptions.IgnoreCase);
        return new Regex(pattern, flags, timeLimited ? MatchTimeout : Regex.InfiniteMatchTimeout);
    }

    private static bool IsSeparator(char c) => WordSeparators.IndexOf(c) >= 0 || c is '\r' or '\n';

    /// <summary>
    /// VS Code's whole-word test (textModelSearch.ts <c>isValidMatch</c>): each end of the match is at the text's edge, next to
    /// a separator, or the match's own first / last character is one.
    /// </summary>
    public static bool IsWholeWord(string text, int start, int length)
    {
        bool left = start == 0 || IsSeparator(text[start - 1]) || (length > 0 && IsSeparator(text[start]));
        int end = start + length;
        bool right = end == text.Length || IsSeparator(text[end]) || (length > 0 && IsSeparator(text[end - 1]));
        return left && right;
    }

    /// <summary>
    /// The spans of the paragraph's note reference marks in its text, as pairs [start0, end0, start1, end1, ...]: a numbered
    /// mark has no length (start == end), a custom mark (w:customMarkFollows) is its own text. Word counts a reference mark
    /// as a character of the text (its find code ^2 / ^f matches it), so a plain match never runs across one, nor takes
    /// part of a custom mark: such a match is passed over (<see cref="Matches"/>); one taking a whole custom mark is a
    /// match (its replace deletes the note with its mark, as a deletion over it does). VS Code's injected text is
    /// different - not content, searched through - but here the mark is the note's place in the text, and a replace
    /// across it would have to move or drop the note.
    /// </summary>
    public static int[] MarkPlaces(string paragraphXml)
    {
        // most paragraphs hold no note: no run parse for them (find goes through the whole document)
        if (paragraphXml.IndexOf("noteReference", StringComparison.Ordinal) < 0) return [];
        List<(int start, int end, int position, int length)> references = DocxNoteEditor.ReferenceRuns(paragraphXml, DocxRunEditor.Runs(paragraphXml));
        if (references.Count == 0) return [];
        var places = new int[references.Count * 2];
        for (int i = 0; i < references.Count; i++)
        {
            places[2 * i] = references[i].position;
            places[2 * i + 1] = references[i].position + references[i].length;
        }
        return places;
    }

    /// <summary>
    /// A match [start, start + length) runs across a note mark of <paramref name="marks"/> (<see cref="MarkPlaces"/>): a
    /// numbered mark strictly inside it, or part of a custom mark's text (overlapping it without taking all of it).
    /// </summary>
    private static bool SpansMark(int[]? marks, int start, int length)
    {
        if (marks is null) return false;
        int end = start + length;
        for (int i = 0; i + 1 < marks.Length; i += 2)
        {
            int from = marks[i], to = marks[i + 1];
            if (from == to) { if (from > start && from < end) return true; }
            else if (start < to && end > from && !(start <= from && end >= to)) return true;
        }
        return false;
    }

    /// <summary>The matches in <paramref name="text"/>, in order (VS Code's <c>Searcher.next</c>: empty matches count; a match that is not a whole word, or that runs across a note mark of <paramref name="marks"/>, is passed over).</summary>
    public static List<Match> Matches(Regex pattern, string text, bool wholeWord, int[]? marks = null)
    {
        var found = new List<Match>();
        for (Match match = pattern.Match(text); match.Success; match = match.NextMatch())
        {
            if ((!wholeWord || IsWholeWord(text, match.Index, match.Length)) && !SpansMark(marks, match.Index, match.Length)) found.Add(match);
            if (match.Index + match.Length == text.Length) break;       // Searcher.next: the end of the line reached
        }
        return found;
    }

    /// <summary>How many matches <paramref name="text"/> holds (as <see cref="Matches"/> counts them).</summary>
    public static int Count(Regex pattern, string text, bool wholeWord, int[]? marks = null)
    {
        int count = 0;
        for (Match match = pattern.Match(text); match.Success; match = match.NextMatch())
        {
            if ((!wholeWord || IsWholeWord(text, match.Index, match.Length)) && !SpansMark(marks, match.Index, match.Length)) count++;
            if (match.Index + match.Length == text.Length) break;
        }
        return count;
    }

    /// <summary>
    /// The paragraph with its matches (all, or only number <paramref name="occurrence"/>) replaced, from the last to the
    /// first so the earlier offsets hold; the new text joins the run the match started in (<see cref="DocxParagraphEditor.ReplaceText"/>).
    /// The replace string is read as VS Code reads it: literally, or in regex mode with $n, $&amp;, \n, \t, \u \U \l \L
    /// (<see cref="DocxReplacePattern"/>). Returns the XML unchanged (the same string) when nothing matched. Refused: a
    /// replacement holding a line end (VS Code would split the line; here one paragraph stays one paragraph).
    /// </summary>
    public static (string Xml, int Replaced) Replace(string paragraphXml, Regex pattern, DocxFindOptions options, string replacement, int occurrence = -1)
    {
        string text;
        try { text = DocxParagraphEditor.Text(paragraphXml); }
        catch (DocxEditRefusedException) { return (paragraphXml, 0); }     // a paragraph the editor does not model: not found (FindInParagraphs skips it), not replaced
        List<Match> matches = Matches(pattern, text, options.WholeWord, MarkPlaces(paragraphXml));
        if (matches.Count == 0) return (paragraphXml, 0);
        if (occurrence >= 0)
        {
            if (occurrence >= matches.Count) return (paragraphXml, 0);
            matches = [matches[occurrence]];
        }
        DocxReplacePattern built = options.IsRegex ? DocxReplacePattern.Parse(replacement) : DocxReplacePattern.Static(replacement);
        string xml = paragraphXml;
        for (int i = matches.Count - 1; i >= 0; i--)
        {
            Match match = matches[i];
            string with = built.Build(match);
            if (with.IndexOfAny(['\r', '\n']) >= 0)
                throw new DocxEditRefusedException("A replacement holding a line end is not made: find / replace keeps one paragraph one paragraph.");
            // as typing over the match (Word): a custom mark the match covers whole goes with its note reference - its
            // text alone replaced would leave an empty mark. A numbered reference is never strictly inside a match (SpansMark).
            xml = DocxParagraphEditor.ReplaceTextDeletingNotes(xml, match.Index, match.Length, with);
        }
        return (xml, matches.Count);
    }
}

/// <summary>
/// VS Code's replace string (src/vs/editor/contrib/find/browser/replacePattern.ts, MIT): <c>parseReplaceString</c> and
/// <c>ReplacePattern.buildReplaceString</c> ported as they are (preserve case left out: the widget here has no such toggle).
/// Regex mode: <c>$$</c>, <c>$0</c> / <c>$&amp;</c>, <c>$1</c>..<c>$99</c>, <c>\\</c>, <c>\n</c>, <c>\t</c>, and the case
/// operators <c>\u \U \l \L</c> applied to the next group.
/// </summary>
public sealed class DocxReplacePattern
{
    private readonly List<(string? Static, int Index, string[]? CaseOps)> _pieces;

    private DocxReplacePattern(List<(string?, int, string[]?)> pieces) => _pieces = pieces;

    public static DocxReplacePattern Static(string value) => new([(value, -1, null)]);

    public static DocxReplacePattern Parse(string source)
    {
        var pieces = new List<(string?, int, string[]?)>();
        if (string.IsNullOrEmpty(source)) return new DocxReplacePattern(pieces);
        var caseOps = new List<string>();
        var current = new StringBuilder();
        int last = 0;
        void EmitUnchanged(int to) { current.Append(source, last, to - last); last = to; }
        void EmitStatic(string value, int to) { current.Append(value); last = to; }
        void EmitMatch(int index, int to)
        {
            if (current.Length > 0) { pieces.Add((current.ToString(), -1, null)); current.Clear(); }
            pieces.Add((null, index, caseOps.Count > 0 ? caseOps.ToArray() : null));
            last = to;
        }
        for (int i = 0, length = source.Length; i < length; i++)
        {
            char c = source[i];
            if (c == '\\')
            {
                i++;
                if (i >= length) break;
                switch (source[i])
                {
                    case '\\': EmitUnchanged(i - 1); EmitStatic("\\", i + 1); break;
                    case 'n': EmitUnchanged(i - 1); EmitStatic("\n", i + 1); break;
                    case 't': EmitUnchanged(i - 1); EmitStatic("\t", i + 1); break;
                    case 'u' or 'U' or 'l' or 'L': EmitUnchanged(i - 1); EmitStatic("", i + 1); caseOps.Add(source[i].ToString()); break;
                }
                continue;
            }
            if (c == '$')
            {
                i++;
                if (i >= length) break;
                char next = source[i];
                if (next == '$') { EmitUnchanged(i - 1); EmitStatic("$", i + 1); continue; }
                if (next is '0' or '&') { EmitUnchanged(i - 1); EmitMatch(0, i + 1); caseOps.Clear(); continue; }
                if (next is >= '1' and <= '9')
                {
                    int index = next - '0';
                    if (i + 1 < length && source[i + 1] is >= '0' and <= '9')
                    {
                        i++;
                        index = index * 10 + (source[i] - '0');
                        EmitUnchanged(i - 2);
                        EmitMatch(index, i + 1);
                        caseOps.Clear();
                        continue;
                    }
                    EmitUnchanged(i - 1);
                    EmitMatch(index, i + 1);
                    caseOps.Clear();
                    continue;
                }
            }
        }
        EmitUnchanged(source.Length);
        if (current.Length > 0) pieces.Add((current.ToString(), -1, null));
        return new DocxReplacePattern(pieces);
    }

    /// <summary>The replace string for one match (VS Code's buildReplaceString, matches = the match's groups).</summary>
    public string Build(Match match)
    {
        var result = new StringBuilder();
        foreach ((string? value, int index, string[]? caseOps) in _pieces)
        {
            if (value is not null) { result.Append(value); continue; }
            string text = Substitute(index, match);
            if (caseOps is { Length: > 0 })
            {
                var changed = new StringBuilder();
                int op = 0;
                for (int i = 0; i < text.Length; i++)
                {
                    if (op >= caseOps.Length) { changed.Append(text, i, text.Length - i); break; }
                    switch (caseOps[op])
                    {
                        case "U": changed.Append(char.ToUpperInvariant(text[i])); break;
                        case "u": changed.Append(char.ToUpperInvariant(text[i])); op++; break;
                        case "L": changed.Append(char.ToLowerInvariant(text[i])); break;
                        case "l": changed.Append(char.ToLowerInvariant(text[i])); op++; break;
                        default: changed.Append(text[i]); break;
                    }
                }
                text = changed.ToString();
            }
            result.Append(text);
        }
        return result.ToString();
    }

    /// <summary>VS Code's _substitute: $12 with one group reads as group 1 and "2"; a group past the last reads as "$n".</summary>
    private static string Substitute(int index, Match match)
    {
        if (index == 0) return match.Value;
        string remainder = "";
        while (index > 0)
        {
            if (index < match.Groups.Count) return (match.Groups[index].Success ? match.Groups[index].Value : "") + remainder;
            remainder = (index % 10) + remainder;
            index /= 10;
        }
        return "$" + remainder;
    }
}
