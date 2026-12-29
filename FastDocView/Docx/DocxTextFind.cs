using System.Collections.Concurrent;
using System.Globalization;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>What the notebook's find looks for, matched line by line in a block's text: a plain text (<see cref="DocxPlainFind"/>) or an expression (<see cref="DocxExpressionFind"/>).</summary>
public abstract class DocxTextFind
{
    /// <summary>A numbered note's mark, or a field that is one character, in the searched text: no character a document can hold.</summary>
    internal const char Mark = '\u0001';

    /// <summary>What is looked for and how: two with the same key find the same.</summary>
    internal abstract string Key { get; }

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
    /// <param name="stop">A match may take any time: this ends the search (<see cref="OperationCanceledException"/>), one match under way at its next look (<see cref="DocxExpressionFind"/>).</param>
    /// <remarks>
    /// As LibreOffice (findtxt.cxx lcl_CleanStr, DoSearch's aFltArr): a soft hyphen is passed over unless it is asked for, and goes with the match it is
    /// inside; a numbered note's mark is one character of the searched text (a footnote is no case there), and so is a field that is one character (0x7F there), so <c>.*</c> runs over it and <c>ab</c> does not match across it.
    /// The new text has none of them: a group's mark or field goes with the match. A field that shows nothing is a character too (there it is taken off the ends of the paragraph).
    /// Unlike there, a match of nothing but the mark is none: it has no text here to select. A comment's anchor, passed over there too, has no text here to begin with.
    /// </remarks>
    internal DocxBlockMatches Matches(ReadOnlySpan<char> text, int[]? marks, int from, int to, bool seesLines, DocxReplaceText? replace, CancellationToken stop = default)
    {
        if (DocxSearchedText.Of(text, marks, !NamesSoftHyphen) is not { } searched) return MatchesIn(text, marks, from, to, seesLines, replace, stop);
        to = Math.Min(to, text.Length);
        if (from > to) return default;
        int first = searched.StartIn(from, isLineStart: from == 0 || text[from - 1] is '\n' or '\r' or '\x07'), last = searched.EndIn(to);
        DocxBlockMatches found = MatchesIn(searched.Characters, searched.Custom, first, last, seesLines, replace, stop);
        if (found.Count == 0) return default;
        var starts = new List<int>(found.Count);
        var lengths = new List<int>(found.Count);
        List<string>? texts = found.Texts is null ? null : new List<string>(found.Count);
        for (int i = 0; i < found.Count; i++)
        {
            int matched = found.Lengths?[i] ?? Length, start = searched.PlaceOf(found.Starts![i]);
            int end = matched == 0 ? start : searched.EndOf(found.Starts[i] + matched - 1);
            // a mark alone; or the empty match just found, again on the mark's other side
            if (end == start && (matched > 0 || (starts.Count > 0 && starts[starts.Count - 1] == start && lengths[lengths.Count - 1] == 0))) continue;
            starts.Add(start);
            lengths.Add(end - start);
            texts?.Add(found.Texts![i]);
        }
        return new DocxBlockMatches(starts, lengths, texts);
    }

    /// <summary>
    /// The same in some cells of a table alone, each looked through by itself: no other text is searched (LibreOffice: swcrsr.cxx SwTableCursor::MakeBoxSels, lcl_FindSelection, a cursor a box).
    /// </summary>
    /// <param name="cells">Start and end of each stretch, ascending, whole paragraphs (<see cref="DocxWindowedDocument.CellPlaces"/>).</param>
    internal DocxBlockMatches MatchesInCells(ReadOnlySpan<char> text, int[]? marks, int[] cells, int from, int to, bool seesLines, DocxReplaceText? replace, CancellationToken stop)
    {
        DocxBlockMatches found = default;
        int mark = 0;
        for (int i = 0; i < cells.Length && cells[i] <= to; i += 2)
        {
            int start = cells[i], end = Math.Min(cells[i + 1], text.Length);
            if (end < from) continue;
            int[]? marksHere = null;
            if (marks is not null)
            {
                while (mark < marks.Length && marks[mark] < start) mark += 2;
                int last = mark;
                while (last < marks.Length && marks[last] <= end) last += 2;
                if (last > mark) marksHere = [.. marks.Skip(mark).Take(last - mark).Select(place => place < 0 ? place : place - start)];
            }
            found = found.And(Matches(text.Slice(start, end - start), marksHere, Math.Max(0, from - start), to - start, seesLines, replace, stop), start, Length);
        }
        return found;
    }

    private protected abstract DocxBlockMatches MatchesIn(ReadOnlySpan<char> text, int[]? marks, int from, int to, bool seesLines, DocxReplaceText? replace, CancellationToken stop);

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

    /// <summary>What one more part of the text holds, that part beginning at <paramref name="at"/>.</summary>
    /// <param name="length">The find's <see cref="DocxTextFind.Length"/>: a part without a soft hyphen or a mark tells no lengths of its own.</param>
    public DocxBlockMatches And(DocxBlockMatches more, int at, int length)
    {
        if (more.Count == 0) return this;
        for (int i = 0; i < more.Starts!.Count; i++) more.Starts[i] += at;
        if (Count == 0) return more;
        List<int>? lengths = Lengths ?? (more.Lengths is null ? null : [.. Enumerable.Repeat(length, Count)]);
        lengths?.AddRange(more.Lengths ?? Enumerable.Repeat(length, more.Count));
        Starts!.AddRange(more.Starts);
        Texts?.AddRange(more.Texts!);
        return this with { Lengths = lengths };
    }
}

/// <summary>
/// An expression looked for line by line, as VS Code finds one (textModelSearch.ts Searcher.next), on .NET's own engine
/// (<see cref="DocxScriptExpression"/>). A paragraph's own line break ends a line, as a line's end does there: an expression with a line end in
/// it is the page's. Neither a match nor the search has a limit, as in VS Code (Searcher.next; LibreOffice has one for each call that looks for the
/// next match, 23,000 of ICU's steps, i18npool textsearch.cxx TextSearch::RESrchPrepare, setTimeLimit): one that never ends is stopped by whoever asked.
/// </summary>
/// <remarks>
/// .NET's engine cannot be stopped inside a match: all it asks as it goes is whether its time is up (RegexRunner.CheckTimeout, neither virtual nor told of a
/// token). So it looks for a while, <see cref="FirstLook"/>; when that is up and no stop was asked, the line is gone through a place at a time, and at each a match that
/// begins there is looked for, again from its start for twice as long when its time is up, and so on: the looks cut short at one place take together less than twice the last of
/// them. A stop is seen between two places, and at the end of a look. One line at a time in a search is looked at for so long, so one thread at most is left at it after a stop.
/// </remarks>
public sealed class DocxExpressionFind : DocxTextFind
{
    /// <summary>How long one match is looked for before it is asked whether to stop.</summary>
    private static readonly TimeSpan FirstLook = TimeSpan.FromSeconds(2);

    private readonly string _expression, _pairsExpression;
    private readonly DocxScriptExpression.Landmark? _landmark, _pairsLandmark;
    private readonly bool _wholeWord, _matchesEmptyParagraph;
    // a Regex keeps one runner: each worker takes a searcher of its own, and puts it back
    private readonly ConcurrentBag<Searcher> _free = [], _freeForPairs = [];
    private readonly SemaphoreSlim _longLooks = new(1, 1);

    /// <param name="properties">What each <c>\p{...}</c> and <c>\P{...}</c> of the expression, as written there, stands for, the case aside taken in: first and last character of
    /// each range, ascending. The page asks its own engine (its Unicode tables); without them such an expression is not read here.</param>
    /// <exception cref="DocxEditRefusedException"><see cref="DocxEditRefusal.FindNotRead"/>: the page searches this one itself.</exception>
    public DocxExpressionFind(string source, bool matchCase, bool wholeWord, IReadOnlyDictionary<string, int[]>? properties = null)
    {
        if (source.Length == 0 || source.IndexOf('\x07') >= 0) throw new DocxEditRefusedException("An expression with a cell's end is not read here.", DocxEditRefusal.FindNotRead);
        try
        {
            if (HasLineEnd(source))
            {
                _expression = DocxScriptExpression.TranslateJoined(source, !matchCase, readsPairs: false, out _landmark, properties, out _);
                _pairsExpression = DocxScriptExpression.TranslateJoined(source, !matchCase, readsPairs: true, out _pairsLandmark, properties, out DocxScriptExpression.LineReach reach);
                Reach = reach;
                _growing = reach.Growing is null ? null : new Regex(reach.Growing, RegexOptions.CultureInvariant);
            }
            else
            {
                _expression = DocxScriptExpression.Translate(source, !matchCase, readsPairs: false, out _landmark, properties);
                _pairsExpression = DocxScriptExpression.Translate(source, !matchCase, readsPairs: true, out _pairsLandmark, properties);
            }
            _free.Add(new Searcher(_expression, _landmark, _longLooks));
            _freeForPairs.Add(new Searcher(_pairsExpression, _pairsLandmark, _longLooks));
        }
        catch (Exception exception) when (exception is NotSupportedException or ArgumentException) { throw new DocxEditRefusedException(exception.Message, DocxEditRefusal.FindNotRead); }
        _wholeWord = wholeWord;
        Key = $"expression {matchCase} {wholeWord} {source}\n{_expression}";      // (as translated: the properties are in it)
        _matchesEmptyParagraph = source is "^" or "$" or "^$" or "$^";
        NamesSoftHyphen = source.IndexOf('\u00AD') >= 0 || Regex.IsMatch(source, @"\\(xAD|u00AD|u\{0*AD\})", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);      // vsCodeFind.ts parseSearch
    }

    internal override string Key { get; }
    internal override int Length => -1;

    /// <summary>It has a line end in it: matched over the paragraphs joined (<see cref="MatchesIn(DocxJoinedText, int, int, bool, DocxReplaceText?, int, CancellationToken, out int)"/>), a match sees this far. Null: line by line.</summary>
    internal DocxScriptExpression.LineReach? Reach { get; }
    private readonly Regex? _growing;

    /// <summary>The runs of paragraphs a set that grows may take whole, as far as they are known: many margins that end behind one run go over it once.</summary>
    internal sealed class GrownRuns
    {
        private readonly List<(int First, int End)> _runs = [];

        /// <summary>The first run that ends after <paramref name="block"/>.</summary>
        private int IndexAfter(int block)
        {
            int low = 0, high = _runs.Count;
            while (low < high)
            {
                int middle = (low + high) / 2;
                if (_runs[middle].End <= block) low = middle + 1; else high = middle;
            }
            return low;
        }

        /// <summary>The run that holds a block; (0, 0): none is known to.</summary>
        public (int First, int End) At(int block) => IndexAfter(block) is var at && at < _runs.Count && _runs[at].First <= block ? _runs[at] : default;

        /// <summary>A block none of the runs holds.</summary>
        public void Add(int block)
        {
            int at = IndexAfter(block);
            bool goesOn = at > 0 && _runs[at - 1].End == block, leadsOn = at < _runs.Count && _runs[at].First == block + 1;
            if (goesOn && leadsOn) { _runs[at - 1] = (_runs[at - 1].First, _runs[at].End); _runs.RemoveAt(at); }
            else if (goesOn) _runs[at - 1] = (_runs[at - 1].First, block + 1);
            else if (leadsOn) _runs[at] = (block, _runs[at].End);
            else _runs.Insert(at, (block, block + 1));
        }

        /// <summary>The runs that end before <paramref name="block"/> are not asked for any more.</summary>
        public void Forget(int block) => _runs.RemoveRange(0, IndexAfter(block));
    }

    /// <summary>Up to where paragraphs are needed after the one before <paramref name="from"/>, for the matches that begin there or before (exclusive, at most <paramref name="end"/>).</summary>
    internal int MarginAfter(Func<int, DocxFindBlock> blockAt, int from, int end, GrownRuns runs)
    {
        for (int left = Reach!.Value.Ahead + 1; from < end;)
            if (runs.At(from).End is var after and > 0) from = Math.Min(after, end);
            else if (blockAt(from) is var block && IsGrown(block)) runs.Add(from);
            else { from++; if (--left == 0 || block.IsApart || block.HasCellEnd) return from; }
        return end;
    }

    /// <summary>From where paragraphs are needed before <paramref name="from"/>, at least <paramref name="start"/>.</summary>
    internal int MarginBefore(Func<int, DocxFindBlock> blockAt, int from, int start, GrownRuns runs)
    {
        if (Reach!.Value.Behind == 0) return from;      // the line end before it is known without them
        for (int left = Reach!.Value.Behind + 1; from > start;)
            if (runs.At(from - 1) is { End: > 0 } run) from = Math.Max(run.First, start);
            else if (blockAt(from - 1) is var block && IsGrown(block)) runs.Add(from - 1);
            else { from--; if (--left == 0 || block.EndsApart || block.HasCellEnd) return from; }
        return start;
    }

    private bool IsGrown(DocxFindBlock block)
    {
        if (block.IsMarkup) return true;
        if (_growing is null || block.IsApart || block.EndsApart || block.HasCellEnd) return false;
        if (block.Text!.Length == 0) return true;
        DocxSearchedText? searched = DocxSearchedText.Of(block.Text.AsSpan(), block.Marks, !NamesSoftHyphen);
        return _growing.IsMatch((searched is null ? block.Text : searched.Characters.ToString()).Replace(DocxTableText.ParagraphMark, '\n'));
    }

    internal bool DropsHyphens => !NamesSoftHyphen;

    /// <summary>What a search over joined paragraphs goes through: from <paramref name="Offset"/> of <paramref name="Block"/> up to <paramref name="EndOffset"/> of the one before <paramref name="End"/>; what stands outside is not seen.</summary>
    internal readonly record struct JoinedRange(int Block, int Offset, int End, int EndOffset);

    /// <summary>
    /// The matches that begin in the paragraphs <paramref name="first"/> to <paramref name="last"/> (exclusive), those of the whole range joined: these alone are joined, with the
    /// margins a match can see (<see cref="Reach"/>). <paramref name="ended"/>: where the last one ended (null: none was found), also in the paragraphs after them; the next ones are searched from there.
    /// </summary>
    /// <param name="blockAt">A paragraph of the range, asked for the ones between <see cref="MarginBefore"/> and <see cref="MarginAfter"/>.</param>
    /// <param name="from">Where the search begins; null: at their start.</param>
    /// <param name="isGoingOn">A match before them ended at <paramref name="from"/>.</param>
    internal List<DocxJoinedMatch> MatchesIn(Func<int, DocxFindBlock> blockAt, JoinedRange range, int first, int last, (int Block, int Offset)? from, bool isGoingOn, DocxReplaceText? replace, int limit, CancellationToken stop,
                                             out (int Block, int Offset)? ended)
    {
        var runs = new GrownRuns();
        int before = MarginBefore(blockAt, first, range.Block, runs), after = MarginAfter(blockAt, last, range.End, runs);
        var blocks = new DocxFindBlock[after - before];
        for (int i = 0; i < blocks.Length; i++) blocks[i] = blockAt(before + i);
        JoinedMatches found = MatchesIn(Joined(blocks, before, range), range, first, last, from, isGoingOn, replace, limit, stop);
        ended = found.Ended;
        return found.Matches;
    }

    /// <summary>What a search over joined paragraphs found.</summary>
    internal sealed class JoinedMatches
    {
        public readonly List<DocxJoinedMatch> Matches = [];
        /// <summary>Where each one stands in the joined text.</summary>
        public readonly List<(int Start, int Length)> At = [];
        /// <summary>Where the last one ended (null: none was found).</summary>
        public (int Block, int Offset)? Ended;
        /// <summary>Searched again, from inside: the first of <see cref="Matches"/> that the search before had found too, as all after it (-1: none).</summary>
        public int Known = -1;
    }

    /// <summary>Paragraphs with their margins, from <paramref name="before"/> on, as the text they are searched in.</summary>
    internal DocxJoinedText Joined(DocxFindBlock[] blocks, int before, JoinedRange range)
    {
        int after = before + blocks.Length;
        return new DocxJoinedText(blocks, before, DropsHyphens, hasBefore: before > range.Block, isEnd: after == range.End,
                                  before == range.Block ? range.Offset : 0, after == range.End ? range.EndOffset : int.MaxValue);
    }

    /// <inheritdoc cref="MatchesIn(Func{int, DocxFindBlock}, JoinedRange, int, int, ValueTuple{int, int}?, bool, DocxReplaceText?, int, CancellationToken, out ValueTuple{int, int}?)"/>
    /// <param name="known">
    /// All that was found in the same text from an earlier place. The search ends at the first match that was found then too: what comes after one is told by the text and by that match alone
    /// (textModelSearch.ts Searcher.next: lastIndex, and the match before), so the rest is the same.
    /// </param>
    internal JoinedMatches MatchesIn(DocxJoinedText joined, JoinedRange range, int first, int last, (int Block, int Offset)? from, bool isGoingOn, DocxReplaceText? replace, int limit, CancellationToken stop, JoinedMatches? known = null, int[]? cells = null)
    {
        var found = new JoinedMatches { Ended = from };
        if (from is { } past && past.Block >= last) return found;      // one match went over all of them
        (int Block, int Offset) begin = from ?? (first, first == range.Block ? range.Offset : 0);
        int end = -1;
        if (cells is null) MatchesIn(joined, joined.IndexOf(begin.Block, begin.Offset), joined.EndOf(last - 1), isGoingOn, replace, limit, stop, found, known, out end);
        // cells of one block: each by itself, as MatchesInCells
        else for (int i = 0; i < cells.Length && found.Matches.Count < limit; i += 2)
        {
            if (cells[i + 1] < begin.Offset) continue;
            MatchesIn(joined, joined.IndexOf(first, Math.Max(cells[i], begin.Offset)), joined.IndexOf(first, cells[i + 1]), isGoingOn && cells[i] <= begin.Offset, replace, limit, stop, found, known, out int here);
            if (here >= 0) end = here;
        }
        if (found.Known < 0) found.Ended = end >= 0 ? joined.PlaceAfter(end) : null;
        return found;
    }

    /// <summary>
    /// Searcher.next over joined paragraphs, from <paramref name="at"/> on: the matches that begin at <paramref name="until"/> or before, at most <paramref name="limit"/>.
    /// <paramref name="end"/>: where the last one ends, one that is passed over too, and the search goes on (-1: none was found).
    /// </summary>
    /// <param name="isGoingOn">A match ended at <paramref name="at"/>: when that is the end of all the text, nothing follows, not even an empty one.</param>
    private void MatchesIn(DocxJoinedText joined, int at, int until, bool isGoingOn, DocxReplaceText? replace, int limit, CancellationToken stop, JoinedMatches into, JoinedMatches? known, out int end)
    {
        List<DocxJoinedMatch> found = into.Matches;
        int next = 0;      // of the known ones
        end = -1;
        bool hasPairs = joined.HasPairs;
        ConcurrentBag<Searcher> free = hasPairs ? _freeForPairs : _free;
        if (!free.TryTake(out Searcher? searcher)) searcher = hasPairs ? new Searcher(_pairsExpression, _pairsLandmark, _longLooks) : new Searcher(_expression, _landmark, _longLooks);
        searcher.BeginLine();
        try
        {
            // each of its texts by itself: a match sees nothing of the ones beside it
            for (int first = at; first <= until && found.Count < limit;)
            {
                (int from, int to) = joined.StretchAt(first, out bool isEnd);
                string text = to - from == joined.Text.Length ? joined.Text : joined.Text.Substring(from, to - from);
                int lastStart = -1, lastLength = 0;
                bool isOver = isGoingOn && isEnd && first == to;
                isGoingOn = false;
                at = first - from;
                first = to + 1;
                while (!isOver && at <= until - from && at <= text.Length && found.Count < limit)
                {
                    Match match = searcher.Next(text, at, stop);
                    if (!match.Success || match.Index > until - from) break;
                    int start = match.Index, length = match.Length;
                    at = start + length;
                    if (length == 0 && hasPairs && start > 0 && start < text.Length && char.IsSurrogatePair(text[start - 1], text[start])) { at = start + 1; continue; }
                    if (start == lastStart && length == lastLength)
                    {
                        at += start + 1 < text.Length && char.IsSurrogatePair(text[start], text[start + 1]) ? 2 : 1;
                        continue;
                    }
                    (lastStart, lastLength, end) = (start, length, from + at);
                    isOver = isEnd && at == text.Length;
                    if ((_wholeWord && !IsWholeWord(text.AsSpan(), start, at, 0, text.Length)) || joined.RangeOf(from + start, length) is not { } range) continue;
                    if (range.Block == range.EndBlock && range.Offset == range.EndOffset && found.Count > 0 && found[found.Count - 1] is var before
                        && (before.Block, before.Offset, before.EndBlock, before.EndOffset) == (range.Block, range.Offset, range.EndBlock, range.EndOffset)) continue;
                    if (known is not null)
                    {
                        while (next < known.At.Count && known.At[next].CompareTo((from + start, length)) < 0) next++;
                        if (next < known.At.Count && known.At[next] == (from + start, length) && found.Count + known.At.Count - next <= limit)
                        {
                            (into.Known, into.Ended) = (found.Count, known.Ended);
                            found.AddRange(known.Matches.GetRange(next, known.Matches.Count - next));
                            into.At.AddRange(known.At.GetRange(next, known.At.Count - next));
                            free.Add(searcher);
                            return;
                        }
                    }
                    if (replace is { Fixed: null })
                    {
                        var groups = new string?[match.Groups.Count];
                        for (int i = 0; i < groups.Length; i++) groups[i] = match.Groups[i].Success ? joined.PartOf(from + match.Groups[i].Index, match.Groups[i].Length) : null;
                        range = range with { Text = replace.For(groups) };
                    }
                    found.Add(range);
                    into.At.Add((from + start, length));
                }
            }
        }
        finally { searcher.EndLine(); }
        free.Add(searcher);
    }
    private protected override bool NamesSoftHyphen { get; }

    /// <summary>
    /// .NET's engine, told where no match can begin. V8 makes machine code of an expression (irregexp); .NET's engine interprets it in the service, which has no code
    /// made while it runs (native AOT), and one that may begin at every letter, <c>([a-z]*)word</c>, is tried whole at each letter of the document. What every match
    /// holds (<see cref="DocxScriptExpression.Landmark"/>) is looked for first, a plain look for a few characters: a line without it holds no match, and before it only
    /// the places it can be reached from are tried. The matches are the same.
    /// </summary>
    private sealed class Searcher(string expression, DocxScriptExpression.Landmark? landmark, SemaphoreSlim longLooks)
    {
        /// <summary>At most this many places before the landmark are tried one by one; more are left to the engine, from the first of them on.</summary>
        private const int PlacesTried = 32;

        /// <summary>The expression with a time for each call: as it is, only at the very place asked, its landmark, and from where that can be reached.</summary>
        private sealed class Looks(string expression, DocxScriptExpression.Landmark? landmark, TimeSpan time)
        {
            public readonly TimeSpan Time = time;
            public readonly Regex Expression = Made(expression, time), Here = Made($@"\G(?:{expression})", time);
            public readonly int Most = landmark?.Most ?? 0;
            public readonly Regex? Landmark = landmark is { } looked ? Made(looked.Text, time) : null, Before = landmark is { } reached ? Made($"(?>{reached.Before}*)", time, RegexOptions.RightToLeft) : null;

            private static Regex Made(string expression, TimeSpan time, RegexOptions options = RegexOptions.None) => new(expression, options | RegexOptions.CultureInvariant, time);
        }

        private readonly Looks _first = new(expression, landmark, FirstLook);
        /// <summary>The first look at a place of a slow line; and the one now, longer when that was not enough at this very place.</summary>
        private Looks? _second, _longer;
        private bool _isSlow, _wasSlow;
        private long _began;

        public Regex Expression => _first.Expression;
        public Regex? Landmark => _first.Landmark;
        /// <summary>This line has a match that took more than the first look, or the line before it had: matched place by place, one such line at a time in a search.</summary>
        public bool IsSlow => _isSlow;

        /// <summary>After a slow line this one is taken for slow at once, unless another thread is at one: a quick line does not wait for that.</summary>
        public void BeginLine()
        {
            if (_wasSlow && longLooks.Wait(0)) BeSlow();
        }

        /// <summary>A line that was quick after a slow one: the next is taken for quick again.</summary>
        public void EndLine()
        {
            _wasSlow = _isSlow && System.Diagnostics.Stopwatch.GetTimestamp() - _began >= FirstLook.TotalSeconds * System.Diagnostics.Stopwatch.Frequency;
            if (!_isSlow) return;
            _isSlow = false;
            longLooks.Release();
        }

        /// <summary>The search's one long look is this thread's now.</summary>
        private void BeSlow()
        {
            _isSlow = true;
            _began = System.Diagnostics.Stopwatch.GetTimestamp();
            _longer = _second ??= new Looks(expression, landmark, FirstLook + FirstLook);
        }

        /// <summary>A look's time was up (<see cref="RegexMatchTimeoutException"/>): the next ones take twice as long, unless a stop was asked.</summary>
        public void LookLonger(CancellationToken stop)
        {
            stop.ThrowIfCancellationRequested();
            if (!_isSlow)
            {
                longLooks.Wait(stop);
                BeSlow();
            }
            else if (_longer!.Time < TimeSpan.FromDays(10)) _longer = new Looks(expression, landmark, _longer.Time + _longer.Time);      // .NET takes 24 days at most
        }

        /// <summary>The first match at or after <paramref name="at"/>, however long it takes.</summary>
        public Match Next(string text, int at, CancellationToken stop)
        {
            while (true)
            {
                stop.ThrowIfCancellationRequested();
                try
                {
                    Match? match = _isSlow ? NextHere(_longer!, text, ref at) : Next(_first, text, ref at);
                    if (_isSlow) _longer = _second;      // the next place is looked at anew
                    if (match is not null) return match;
                }
                catch (RegexMatchTimeoutException) { LookLonger(stop); }
            }
        }

        /// <summary>The first match, or that there is none; null: none begins before <paramref name="at"/>, moved on past the places tried, also when the time was up.</summary>
        private static Match? Next(Looks looks, string text, ref int at)
        {
            if (looks.Landmark is null) return looks.Expression.Match(text, at);
            Match landmark = looks.Landmark.Match(text, at);
            if (!landmark.Success) return landmark;
            int first = FirstReaching(looks, text, at, landmark);
            if (landmark.Index - first > PlacesTried) return looks.Expression.Match(text, first);
            for (at = first; at <= landmark.Index; at++)
                if (looks.Here.Match(text, at) is { Success: true } match) return match;
            return null;
        }

        /// <summary>The same for a slow one, a place at a time: what is looked for again when a look's time is up, and what a stop waits for, is one place and not the line.</summary>
        private static Match? NextHere(Looks looks, string text, ref int at)
        {
            if (looks.Landmark is not null)
            {
                Match landmark = looks.Landmark.Match(text, at);
                if (!landmark.Success) return landmark;
                at = FirstReaching(looks, text, at, landmark);
            }
            Match match = looks.Here.Match(text, at);
            if (match.Success || at >= text.Length) return match;
            at++;
            return null;
        }

        private static int FirstReaching(Looks looks, string text, int at, Match landmark)
        {
            at = Math.Max(at, landmark.Index - looks.Most);
            return landmark.Index == at ? at : looks.Before!.Match(text, at, landmark.Index - at).Index;
        }
    }

    /// <summary>isMultilineRegexSource, but for \W: one that takes a line end only by the way stays inside its line, as \s and [^a] do there.</summary>
    private static bool HasLineEnd(string source)
    {
        if (source.IndexOf('\n') >= 0) return true;
        for (int i = 0; i + 1 < source.Length; i++)
            if (source[i] == '\\' && source[++i] is 'n' or 'r') return true;
        return false;
    }

    private protected override DocxBlockMatches MatchesIn(ReadOnlySpan<char> text, int[]? marks, int from, int to, bool seesLines, DocxReplaceText? replace, CancellationToken stop)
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
        if (!free.TryTake(out Searcher? searcher)) searcher = hasPairs ? new Searcher(_pairsExpression, _pairsLandmark, _longLooks) : new Searcher(_expression, _landmark, _longLooks);
        var found = new Found(marks, replace is { Fixed: null } ? replace : null);
        int at = from;
        if (seesLines) while (at > 0 && !IsLineEnd(text[at - 1])) at--;      // the line's start
        while (at <= to)
        {
            int end = at;
            while (end < text.Length && !IsLineEnd(text[end])) end++;
            // an empty paragraph is found by its own expressions only (LibreOffice findtxt.cxx DoSearch): not by \s* or a|
            if (!_matchesEmptyParagraph && at == end && (at == 0 || text[at - 1] is '\r' or '\x07') && (end == text.Length || text[end] is '\r' or '\x07')) { at++; continue; }
            if (!seesLines) end = Math.Min(end, to);
            bool goesOn;
            searcher.BeginLine();
            try { goesOn = InLine(searcher, text.Slice(at, end - at), at, Math.Max(from, at), to, hasPairs, ref found, stop); }
            finally { searcher.EndLine(); }
            if (!goesOn) break;
            at = end + 1;
        }
        free.Add(searcher);
        return new DocxBlockMatches(found.Starts, found.Lengths, found.Texts);
    }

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

        public readonly int Count => Starts?.Count ?? 0;

        /// <summary>Only the first <paramref name="count"/> are kept, places alone (no new texts).</summary>
        public readonly void KeepFirst(int count)
        {
            Starts?.RemoveRange(count, Starts.Count - count);
            Lengths?.RemoveRange(count, Lengths.Count - count);
        }

        public readonly bool Spans(int start, int length) => DocxParagraphFind.SpansMark(marks, start, length);
    }

    /// <summary>
    /// Searcher.next over one line that starts at <paramref name="lineStart"/> of the text, from <paramref name="from"/> on: it ends with a match that reaches
    /// the line's end, and an empty match just found moves on by one character. False: a match goes on past <paramref name="to"/>, nothing after it counts.
    /// </summary>
    private bool InLine(Searcher searcher, ReadOnlySpan<char> line, int lineStart, int from, int to, bool hasPairs, ref Found found, CancellationToken stop)
    {
#if !NETFRAMEWORK
        // no string made: most paragraphs hold no match, and the places are often all that is asked
        int before = found.Count;
        if (!searcher.IsSlow) try
        {
            if (searcher.Landmark?.IsMatch(line, from - lineStart) == false) return true;
            if (!hasPairs && found.Replace is null && searcher.Landmark is null)
            {
                foreach (ValueMatch match in searcher.Expression.EnumerateMatches(line, from - lineStart))
                {
                    stop.ThrowIfCancellationRequested();
                    int start = lineStart + match.Index, end = start + match.Length;
                    if (end > to) return false;
                    if ((!_wholeWord || IsWholeWord(line, match.Index, match.Index + match.Length, 0, line.Length)) && !found.Spans(start, match.Length)) found.Add(start, match.Length, null);
                    if (match.Index + match.Length == line.Length) break;
                }
                return true;
            }
            if (!hasPairs && searcher.Landmark is null && !searcher.Expression.IsMatch(line, from - lineStart)) return true;
        }
        catch (RegexMatchTimeoutException)
        {
            // a slow one: this line is searched below, a match at a time, each looked for as long as it takes
            found.KeepFirst(before);
            searcher.LookLonger(stop);
        }
#endif
        string text = line.ToString();
        int lastStart = -1, lastLength = 0;
        for (int at = from - lineStart; at <= text.Length && lastStart + lastLength != text.Length;)
        {
            Match match = searcher.Next(text, at, stop);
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
