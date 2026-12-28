using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>A paragraph's direction (its own w:bidi, else its style's), and that of its runs that have no w:rtl of their own: its style's.</summary>
internal readonly record struct DocxParagraphDirection(bool IsRightToLeft, bool AreRunsRightToLeft);

/// <summary>
/// The direction of text put into a run: letters of the other direction than the run's get a run of their own, as in the file Word writes and in LibreOffice's (writerwordglue.cxx
/// GetPseudoCharRuns cuts the text by direction, docxattributeoutput.cxx RTLAndCJKState writes w:rtl); in the run they would be drawn with its other font and size. What is no letter (a digit, a stop,
/// a space, a bracket, an accent) goes as Word puts it (<see cref="Sides"/>): measured, docs/EDIT-FIDELITY.md has the table. Text that stood there is never turned or cut otherwise.
/// </summary>
internal static class DocxTextDirection
{
    /// <summary>
    /// Whether the run is right-to-left by its own properties; without a w:rtl there, as <paramref name="ofStyle"/>, its paragraph's style, says. A w:rtl of its character style counts for nothing: Word takes such a run for
    /// left-to-right, and writes w:rtl w:val="0" on it (word-digits-in-hebrew-probe.ps1, ask-style-*), and one that says w:val="0" leaves its paragraph's right-to-left (ask-character-off-style-*).
    /// </summary>
    public static bool IsRightToLeft(string run, bool ofStyle) => Direct(run, DocxEditXmlTags.Read(run)) is { } tag ? tag.IsOn : ofStyle;

    /// <summary>
    /// The paragraph with new text at <paramref name="places"/> of its text (ascending, taken into the runs beside them as any text is), that text in runs of its own directions. The same string when all of it
    /// is of its run's. <paramref name="isWhole"/>: pasted or a replacement; typed text (false) with letters of both directions is taken so too: a line pasted alone comes as typed text does.
    /// <paramref name="typedBefore"/>: so many characters at the start of the place were there already, typed since the caret was put there: what is no letter among them may still turn. Typed text that
    /// goes over joins the run it comes beside, one of the same look: typed key by key it is in the runs it would be in typed at once, not in one for each word.
    /// </summary>
    public static string Directed(string paragraphXml, IReadOnlyList<(int From, int Length)> places, DocxParagraphDirection paragraph, bool isWhole, int typedBefore = 0)
    {
        if (paragraph is { IsRightToLeft: false, AreRunsRightToLeft: false } && paragraphXml.IndexOf("rtl", StringComparison.Ordinal) < 0 && !HasRightToLeft(paragraphXml)) return paragraphXml;
        string stands = paragraphXml;
        if (DocxNoteFields.TakenFrom(ref stands) is { } fields) return fields.Edited(paragraphXml, stands, xml => Directed(xml, places, paragraph, isWhole, typedBefore));
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        string text = string.Concat(runs.Select(run => run.text));
        var ends = new int[runs.Count];
        for (int i = 0, end = 0; i < ends.Length; i++) ends[i] = end += runs[i].text.Length;
        string Run(int run) => paragraphXml.Substring(runs[run].start, runs[run].end - runs[run].start);
        StringBuilder? made = null;
        int copied = 0, cutRun = -1;
        string lastPiece = "";
        // a picture, a note's mark or a symbol has no text, and stands behind the caret all the same
        bool isLast = !isWhole && places[0].From + places[0].Length == text.Length && DocxRangeContent.PlacesAt(paragraphXml, text.Length).Count == 0;
        new Cutting().Each(text.AsMemory(), ends, ends.Length, places, paragraph.IsRightToLeft, isWhole, isLast, typedBefore, run => IsRightToLeft(Run(run), paragraph.AreRunsRightToLeft), (run, isRightToLeft, cuts, isFirstOther) =>
        {
            List<string> kept = DocxRunEditor.SplitAtEach(Run(run), cuts), turned = DocxRunEditor.SplitAtEach(Turned(Run(run), !isRightToLeft, paragraph.AreRunsRightToLeft), cuts);
            (made ??= new StringBuilder(paragraphXml.Length + 64)).Append(paragraphXml, copied, runs[run].start - copied);
            for (int i = 0; i < kept.Count; i++)
            {
                string piece = isFirstOther ^ (i & 1) != 0 ? turned[i] : kept[i];
                if (i == 0 && !isWhole && run > 0 && runs[run - 1].end == runs[run].start)
                {
                    string before = cutRun == run - 1 ? lastPiece : Run(run - 1);
                    if (DocxRunEditor.Joined(before, piece) is { } joined) (made.Length, piece) = (made.Length - before.Length, joined);
                }
                made.Append(piece);
                lastPiece = piece;
            }
            (copied, cutRun) = (runs[run].end, run);
            // (and what goes over to the text behind the caret goes into the run there)
            if (!isWhole && ends[run] == places[0].From + places[0].Length && run + 1 < runs.Count && runs[run + 1].start == copied && DocxRunEditor.Joined(lastPiece, Run(run + 1)) is { } both)
            {
                made.Length -= lastPiece.Length;
                made.Append(both);
                copied = runs[run + 1].end;
            }
        });
        return made is null ? paragraphXml : made.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString();
    }

    /// <summary><see cref="Directed"/> for paragraph <paramref name="old"/> after replacements (places before them, ascending): only those that may need a run of their own are looked at.</summary>
    public static string Replaced(string made, string old, IReadOnlyList<(int From, int To, string Text)> changes, Func<string, DocxParagraphDirection> directionOf)
    {
        string stands = old;
        DocxNoteFields.TakenFrom(ref stands);
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(stands);
        string text = string.Concat(runs.Select(run => run.text));
        var places = new List<(int From, int Length)>();
        int run = 0, runStart = 0, moved = 0, known = -1;
        bool isRightToLeft = false;
        DocxParagraphDirection paragraph = directionOf(old);
        var letters = new Nearest(countsDigits: false);
        foreach ((int from, int to, string with) in changes)
        {
            while (run < runs.Count - 1 && from >= runStart + runs[run].text.Length) runStart += runs[run++].text.Length;
            if (runs.Count > 0 && known != run) (known, isRightToLeft) = (run, IsRightToLeft(stands.Substring(runs[run].start, runs[run].end - runs[run].start), paragraph.AreRunsRightToLeft));
            if (with.Length > 0 && (runs.Count == 0 || from == to || !IsOfRun(text.AsSpan(), runStart, runStart + runs[run].text.Length, from, to, with, isRightToLeft, letters))) places.Add((from + moved, with.Length));
            moved += with.Length - (to - from);
        }
        return places.Count == 0 ? made : Directed(made, places, paragraph, isWhole: true);
    }

    /// <summary>A run to cut at <paramref name="cuts"/> of its text (none: all of it turns): every second part turns, the first one when <paramref name="isFirstOther"/>.</summary>
    public delegate void RunCut(int run, bool isRightToLeft, List<int> cuts, bool isFirstOther);

    /// <summary>
    /// The runs new text is to be cut in, in order, for whoever holds them (<see cref="Directed"/>: as XML; <see cref="DocxDirectionCutter"/>: as bytes). One is used again for the next paragraph: what it works
    /// in is kept, so a Replace All in every paragraph leaves nothing to collect for each.
    /// </summary>
    internal sealed class Cutting
    {
        private readonly List<int> _cuts = [];
        private readonly Nearest _beside = new(countsDigits: true);
        private readonly Func<int, bool> _runSide;
        private Func<int, bool> _isRunRightToLeft = _ => false;
        private bool?[] _known = [];
        private bool[] _sides = [], _decided = [];
        private int[] _ends = [];
        private int _count;

        public Cutting() => _runSide = RunSide;

        // the direction of the run a character stands in: many places ask, each run is read once
        private bool SideOf(int run) => _known[run] ??= _isRunRightToLeft(run);
        private bool RunSide(int place)
        {
            int run = Array.BinarySearch(_ends, 0, _count, place + 1);
            if (run < 0) return SideOf(~run);
            while (run > 0 && _ends[run - 1] > place) run--;      // (runs of no text end where the one before does)
            return SideOf(run);
        }

        /// <summary>
        /// The direction of the run the caret was put in, where text was typed on in one place: a digit typed first is still in it; before one, what is no letter may have gone over, and the run is the one
        /// before the place (text goes into the run before the caret), in front of all text the one behind it.
        /// </summary>
        private bool SideAtCaret(ReadOnlySpan<char> text, int from, int length, int typedBefore)
        {
            for (int i = from; i < from + typedBefore; i++) if (LetterOf(text[i]) is not null || IsDigit(text[i])) return RunSide(i);
            return RunSide(from > 0 ? from - 1 : length);
        }

        /// <param name="ends">Where each run's text ends: of <paramref name="count"/> runs.</param>
        /// <param name="isLast">Nothing stands behind the text typed in its paragraph.</param>
        public void Each(ReadOnlyMemory<char> text, int[] ends, int count, IReadOnlyList<(int From, int Length)> places, bool isParagraphRightToLeft, bool isWhole, bool isLast, int typedBefore, Func<int, bool> isRunRightToLeft, RunCut cut)
        {
            (_ends, _count, _isRunRightToLeft) = (ends, count, isRunRightToLeft);
            if (_known.Length < count) _known = new bool?[Math.Max(count, 2 * _known.Length)];
            Array.Clear(_known, 0, count);
            _beside.Begin();
            int next = 0;
            bool hasSides = false;      // of the place that goes on into this run (a formatted paste's is in several)
            for (int run = 0, runStart = 0; run < count; runStart = ends[run++])
            {
                int runEnd = ends[run];
                while (next < places.Count && places[next].From + places[next].Length <= runStart) (next, hasSides) = (next + 1, false);
                if (next == places.Count) break;
                if (runEnd == runStart || places[next].From >= runEnd) continue;
                ReadOnlySpan<char> characters = text.Span;
                bool isRightToLeft = SideOf(run), isFirstOther = false, wasOther = false;
                _cuts.Clear();
                void At(int place, bool isOther)
                {
                    if (place > 0 && isOther != wasOther) _cuts.Add(place);
                    if (place == 0) isFirstOther = isOther;
                    wasOther = isOther;
                }
                int at = 0, held = runEnd - runStart;
                for (; next < places.Count && places[next].From < runEnd; (next, hasSides) = (next + 1, false))
                {
                    (int from, int length) = places[next];
                    int put = Math.Min(length, characters.Length - from);
                    if (!hasSides)
                    {
                        if (_sides.Length < put) (_sides, _decided) = (new bool[Math.Max(put, 2 * _sides.Length)], new bool[Math.Max(put, 2 * _sides.Length)]);
                        // text alone in its paragraph begins as the paragraph does, not as the emptied run it is in
                        Sides(_sides.AsSpan(0, put), _decided.AsSpan(0, put), characters, from, length >= characters.Length ? isParagraphRightToLeft : typedBefore > 0 ? SideAtCaret(characters, from, length, typedBefore) : isRightToLeft, isParagraphRightToLeft, isWhole, isLast, typedBefore, _runSide, _beside);
                        hasSides = true;
                    }
                    if (from - runStart > at) At(at, false);
                    for (at = Math.Max(0, from - runStart); at < held && runStart + at < from + put; at++) At(at, _sides[runStart + at - from] != isRightToLeft);
                    if (from + length > runEnd) break;
                }
                if (at < held) At(at, false);
                if (_cuts.Count > 0 || isFirstOther) cut(run, isRightToLeft, _cuts, isFirstOther);
            }
        }
    }

    /// <summary>The directions of a line that is all its paragraph's text, put in whole into one run; null: all of it the run's.</summary>
    public static bool[]? SidesOfLine(string line, bool isRunRightToLeft, bool isParagraphRightToLeft)
    {
        if (isRunRightToLeft == isParagraphRightToLeft)
        {
            bool hasOther = false;
            foreach (char c in line) if (LetterOf(c) == !isRunRightToLeft) { hasOther = true; break; }
            if (!hasOther) return null;
        }
        var sides = new bool[line.Length];
        Sides(sides, new bool[line.Length], line.AsSpan(), 0, isParagraphRightToLeft, isParagraphRightToLeft, isWhole: true, isLast: true, typedBefore: 0, _ => isRunRightToLeft, new Nearest(countsDigits: true));
        return Array.IndexOf(sides, !isRunRightToLeft) < 0 ? null : sides;
    }

    /// <summary>
    /// The direction (true: right to left) of each character put in at <paramref name="from"/> of the paragraph's text. THE ONE PLACE FOR WHAT IS NO LETTER.
    /// Typed text is cut as Word cuts the same text put in whole, though Word's TypeText leaves each sign in the run at the caret and then draws "(abc)" in Hebrew with its last bracket on the wrong side.
    /// Only at the end of the text (or of its line) does what follows the last letter or bracket wait in the run at the caret, for the letter to come. Where something stands behind the caret it is decided at
    /// once, by the same rule: its user may stop there, and Word would draw the space on the wrong side of the word for good. What comes to stand behind it turns it: a letter typed on, a paste, a note's mark, the next paragraph joined (typedBefore).
    /// Whole: a digit goes with the letter before it, right before a number of the other direction too (Word cuts the number so); brackets round a letter of the paragraph's direction with the
    /// paragraph, round others only with them when the letter before the brackets is of their direction too; a space or a stop between two of one direction with them, between two directions with the paragraph
    /// (UAX #9 N0-N2, but for the digits), the runs of what stands beside the place taken in. An accent goes with its letter. What stands before the first letter is the run's.
    /// </summary>
    private static void Sides(Span<bool> sides, Span<bool> isDecided, ReadOnlySpan<char> text, int from, bool isRunRightToLeft, bool isParagraphRightToLeft, bool isWhole, bool isLast, int typedBefore, Func<int, bool> runSide, Nearest beside)
    {
        int length = sides.Length;
        bool last = isRunRightToLeft, hasLeft = false, hasRight = false;
        for (int i = 0; i < length; i++)
        {
            char c = text[from + i];
            bool? letter = LetterOf(c);
            if (letter is { } own) { last = own; hasRight |= own && i >= typedBefore; hasLeft |= !own && i >= typedBefore; }
            sides[i] = last;
            isDecided[i] = letter is not null || IsDigit(c) || i > 0 && (isDecided[i - 1] && IsMark(c) || c == '%' && IsDigit(text[from + i - 1])) || c is '\t' or '\n' or DocxNoteFields.FieldCharacter;
        }
        ReadOnlySpan<char> put = text.Slice(from, length);
        List<(int Open, int Close)>? pairs = put.IndexOfAny('(', '[', '{') >= 0 || !isWhole && put.IndexOfAny(')', ']', '}') >= 0 ? Brackets(text, isWhole ? from : text.Slice(0, from).LastIndexOf('\n') + 1, from, length) : null;
        // a bracket that closes one typed before the caret was put here, or the file's, goes to that one's run
        if (pairs is not null) foreach ((int open, int close) in pairs) if (open < 0) { sides[close] = runSide(from + open); isDecided[close] = true; }
        isWhole |= hasLeft && hasRight;
        // the letter or digit beside the place, by the run it stands in
        int before = beside.Before(text, from), after = beside.After(text, from + length);
        bool waits = !isWhole && (from + length == text.Length ? isLast : text[from + length] == '\n');
        bool left = before >= 0 && text[before] != '\n' ? runSide(before) : isParagraphRightToLeft;
        bool right = after < text.Length && text[after] != '\n' ? runSide(after) : isParagraphRightToLeft;
        // of each direction, how much is decided before each place: a pair's content is asked for in one step, however deep the pairs stand in each other (their own brackets, decided below, are never inside one that comes later)
        var decided = pairs is { Count: > 0 } ? new (int Paragraphs, int Other)[length + 1] : [];
        for (int i = 0; i < decided.Length - 1; i++)
            decided[i + 1] = !isDecided[i] ? decided[i] : sides[i] == isParagraphRightToLeft ? (decided[i].Paragraphs + 1, decided[i].Other) : (decided[i].Paragraphs, decided[i].Other + 1);
        bool context = left;      // the last one decided before the pair
        int seen = 0;
        if (pairs is not null) foreach ((int open, int close) in pairs)
        {
            if (open < 0) continue;
            for (; seen < open; seen++) if (isDecided[seen]) context = sides[seen];
            bool hasParagraphs = decided[close].Paragraphs > decided[open + 1].Paragraphs, hasOther = decided[close].Other > decided[open + 1].Other;
            if (!hasParagraphs && !hasOther) continue;
            sides[open] = sides[close] = hasParagraphs || context == isParagraphRightToLeft ? isParagraphRightToLeft : !isParagraphRightToLeft;
            isDecided[open] = isDecided[close] = true;
        }
        for (int i = 0, side = left ? 1 : 0; i < length;)
        {
            if (isDecided[i]) { side = sides[i++] ? 1 : 0; continue; }
            int end = i;
            while (end < length && !isDecided[end]) end++;
            bool isAtCaret = waits && end == length;
            bool next = end < length ? sides[end] : right, made = isAtCaret ? (i > 0 ? sides[i - 1] : sides[i]) : next == (side == 1) ? next : isParagraphRightToLeft;
            for (; i < end; i++) sides[i] = made;
        }
    }

    /// <summary>The pairs of brackets that close in the new text, by their opening ones, their places counted from <paramref name="from"/>: from <paramref name="start"/> of the text on (UAX #9 BD16, any depth).</summary>
    private static List<(int Open, int Close)> Brackets(ReadOnlySpan<char> text, int start, int from, int length)
    {
        var pairs = new List<(int Open, int Close)>();
        var open = new List<(int Place, int Kind)>();
        var opened = new int[Opening.Length];      // of each kind in `open`
        for (int i = start - from; i < length; i++)
        {
            char c = text[from + i];
            if (Opening.IndexOf(c) is >= 0 and var opens) { open.Add((i, opens)); opened[opens]++; continue; }
            if (Closing.IndexOf(c) is not (>= 0 and var kind) || opened[kind] == 0) continue;
            int at = open.Count;
            do opened[open[--at].Kind]--; while (open[at].Kind != kind);
            if (i >= 0) pairs.Add((open[at].Place, i));
            open.RemoveRange(at, open.Count - at);
        }
        pairs.Sort();
        return pairs;
    }
    private const string Opening = "([{", Closing = ")]}";

    /// <summary>A letter's direction (true: right to left; a symbol font's codes are no letters); null: no letter.</summary>
    private static bool? LetterOf(char c) => WordTextScript.IsComplexScript(c) ? true : WordTextScript.IsStrongLeftToRight(c) && c is (< '\uE000' or > '\uF8FF') ? false : null;

    private static bool IsDigit(char c) => c is >= '0' and <= '9';
    private static bool IsMark(char c) => char.GetUnicodeCategory(c) is System.Globalization.UnicodeCategory.NonSpacingMark or System.Globalization.UnicodeCategory.EnclosingMark;

    private static bool HasRightToLeft(string text)
    {
        foreach (char c in text) if (WordTextScript.IsComplexScript(c)) return true;
        return false;
    }

    /// <summary>The letters nearest to places of one text that are asked about in their order: each character is looked at once, however many the places are. <paramref name="countsDigits"/>: a digit and a line's end too.</summary>
    internal sealed class Nearest(bool countsDigits)
    {
        private int _lookedTo = 0, _before = -1, _after = -1;
        /// <summary>For the next text.</summary>
        public void Begin() => (_lookedTo, _before, _after) = (0, -1, -1);

        private bool IsOne(char c) => LetterOf(c) is not null || countsDigits && (IsDigit(c) || c == '\n');

        /// <summary>The last one before <paramref name="place"/>, or -1.</summary>
        public int Before(ReadOnlySpan<char> text, int place)
        {
            for (; _lookedTo < place; _lookedTo++) if (IsOne(text[_lookedTo])) _before = _lookedTo;
            return _before;
        }

        /// <summary>The first one from <paramref name="place"/> on, or the text's end.</summary>
        public int After(ReadOnlySpan<char> text, int place)
        {
            if (_after < place) for (_after = place; _after < text.Length && !IsOne(text[_after]); _after++) { }
            return _after;
        }
    }

    /// <summary>
    /// Whether a replacement in one run surely is all of the run's direction, told without the paragraph's: its letters are, and what is at its two ends is a letter or a digit, or stands between two letters of
    /// that direction. <paramref name="runFrom"/>, <paramref name="runTo"/>: the run's text in <paramref name="text"/>, the paragraph's before the change.
    /// </summary>
    public static bool IsOfRun(ReadOnlySpan<char> text, int runFrom, int runTo, int from, int to, string with, bool isRunRightToLeft, Nearest letters)
    {
        if (from < runFrom || to > runTo) return false;
        foreach (char c in with) if (LetterOf(c) == !isRunRightToLeft || Opening.IndexOf(c) >= 0 || Closing.IndexOf(c) >= 0) return false;
        if (with.Length == 0) return true;
        static bool IsFirm(char c) => LetterOf(c) is not null || IsDigit(c);
        if (!IsFirm(with[0]))
        {
            int before = letters.Before(text, from);
            if (before < runFrom || LetterOf(text[before]) != isRunRightToLeft) return false;
        }
        if (!IsFirm(with[with.Length - 1]))
        {
            int after = letters.After(text, to);
            if (after >= runTo || LetterOf(text[after]) != isRunRightToLeft) return false;
        }
        return true;
    }

    private static (int Start, int End, bool IsOn)? Direct(string run, List<DocxEditXmlTag> tags)
    {
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return null;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != "rPr" || tags[child].Prefix != tags[0].Prefix || tags[child].Kind == DocxEditXmlTagKind.Empty) continue;
            foreach (int property in DocxEditXmlTags.ChildrenOf(tags, child))
                if (tags[property].LocalName == "rtl" && tags[property].Prefix == tags[0].Prefix)
                {
                    (int start, int end) = (tags[property].Start, tags[DocxEditXmlTags.CloseOf(tags, property)].End);
                    return (start, end, DocxParagraphPropertyXml.Attribute(run.Substring(start, end - start), tags[0].Prefix + "val") is not ("0" or "false" or "off"));
                }
        }
        return null;
    }

    /// <summary>The run in the direction asked for, as Word writes it: with no w:rtl where its paragraph's style (<paramref name="ofStyle"/>) has that direction, else with one that says it (w:val="0" for left to right).</summary>
    internal static string Turned(string run, bool isRightToLeft, bool ofStyle)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
        if (Direct(run, tags) is { } direct)
        {
            run = run.Remove(direct.Start, direct.End - direct.Start);
            tags = DocxEditXmlTags.Read(run);
        }
        string prefix = tags[0].Prefix, flag = isRightToLeft ? $"<{prefix}rtl/>" : $"<{prefix}rtl {prefix}val=\"0\"/>";
        bool isSaid = isRightToLeft != ofStyle;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != "rPr" || tags[child].Prefix != prefix) continue;
            (int start, int end) = (tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End);
            List<int> properties = tags[child].Kind == DocxEditXmlTagKind.Empty ? [] : DocxEditXmlTags.ChildrenOf(tags, child);
            if (!isSaid) return properties.Count > 0 ? run : run.Remove(start, end - start);
            if (properties.Count == 0) return run.Substring(0, start) + $"<{prefix}rPr>{flag}</{prefix}rPr>" + run.Substring(end);
            int rank = Array.IndexOf(DocxParagraphFormatter.RunPropertyOrder, "rtl"), at = tags[DocxEditXmlTags.CloseOf(tags, child)].Start;
            foreach (int property in properties)
                if (tags[property].Prefix != prefix || Array.IndexOf(DocxParagraphFormatter.RunPropertyOrder, tags[property].LocalName) > rank) { at = tags[property].Start; break; }
            return run.Insert(at, flag);
        }
        return isSaid ? run.Insert(tags[0].End, $"<{prefix}rPr>{flag}</{prefix}rPr>") : run;
    }
}
