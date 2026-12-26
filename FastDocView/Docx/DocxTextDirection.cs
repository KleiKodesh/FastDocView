using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>
/// The direction of text put into a run: letters of the other direction than the run's get a run of their own, as in the file Word writes and in LibreOffice's (writerwordglue.cxx
/// GetPseudoCharRuns cuts the text by direction, docxattributeoutput.cxx RTLAndCJKState writes w:rtl); in the run they would be drawn with its other font and size. What is no letter (a digit, a stop,
/// a space, a bracket, an accent) goes as Word puts it (<see cref="Sides"/>): measured, docs/EDIT-FIDELITY.md has the table. Text that stood there is never turned or cut otherwise.
/// </summary>
internal static class DocxTextDirection
{
    /// <summary>Whether the run's own properties make it right-to-left.</summary>
    public static bool IsRightToLeft(string run) => Direct(run, DocxEditXmlTags.Read(run)) is { } tag && tag.IsOn;

    /// <summary>
    /// The paragraph with new text at <paramref name="places"/> of its text (ascending, taken into the runs beside them as any text is), that text in runs of its own directions. The same string when all of it
    /// is of its run's. <paramref name="isWhole"/>: pasted or a replacement; typed text (false) with letters of both directions is taken so too: a line pasted alone comes as typed text does.
    /// <paramref name="typedBefore"/>: so many characters at the start of the place were there already, typed since the caret was put there: what is no letter among them may still turn.
    /// </summary>
    public static string Directed(string paragraphXml, IReadOnlyList<(int From, int Length)> places, bool isParagraphRightToLeft, bool isWhole, int typedBefore = 0)
    {
        if (!isParagraphRightToLeft && paragraphXml.IndexOf("rtl", StringComparison.Ordinal) < 0 && !HasRightToLeft(paragraphXml)) return paragraphXml;
        string stands = paragraphXml;
        if (DocxNoteFields.TakenFrom(ref stands) is { } fields) return fields.Edited(paragraphXml, stands, xml => Directed(xml, places, isParagraphRightToLeft, isWhole, typedBefore));
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        string text = string.Concat(runs.Select(run => run.text));
        var ends = new int[runs.Count];
        for (int i = 0, end = 0; i < ends.Length; i++) ends[i] = end += runs[i].text.Length;
        string Run(int run) => paragraphXml.Substring(runs[run].start, runs[run].end - runs[run].start);
        StringBuilder? made = null;
        int copied = 0;
        EachCut(text.AsMemory(), ends, places, isParagraphRightToLeft, isWhole, typedBefore, run => IsRightToLeft(Run(run)), (run, isRightToLeft, cuts, isFirstOther) =>
        {
            List<string> kept = DocxRunEditor.SplitAtEach(Run(run), cuts), turned = DocxRunEditor.SplitAtEach(Turned(Run(run), !isRightToLeft), cuts);
            (made ??= new StringBuilder(paragraphXml.Length + 64)).Append(paragraphXml, copied, runs[run].start - copied);
            for (int i = 0; i < kept.Count; i++) made.Append(isFirstOther ^ (i & 1) != 0 ? turned[i] : kept[i]);
            copied = runs[run].end;
        });
        return made is null ? paragraphXml : made.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString();
    }

    /// <summary><see cref="Directed"/> for paragraph <paramref name="old"/> after replacements (places before them, ascending): only those that may need a run of their own are looked at.</summary>
    public static string Replaced(string made, string old, IReadOnlyList<(int From, int To, string Text)> changes, Func<string, bool> isParagraphRightToLeft)
    {
        string stands = old;
        DocxNoteFields.TakenFrom(ref stands);
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(stands);
        string text = string.Concat(runs.Select(run => run.text));
        var places = new List<(int From, int Length)>();
        int run = 0, runStart = 0, moved = 0, directionOf = -1;
        bool isRightToLeft = false;
        foreach ((int from, int to, string with) in changes)
        {
            while (run < runs.Count - 1 && from >= runStart + runs[run].text.Length) runStart += runs[run++].text.Length;
            if (runs.Count > 0 && directionOf != run) (directionOf, isRightToLeft) = (run, IsRightToLeft(stands.Substring(runs[run].start, runs[run].end - runs[run].start)));
            if (with.Length > 0 && (runs.Count == 0 || from == to || !IsOfRun(text.AsSpan(), runStart, runStart + runs[run].text.Length, from, to, with, isRightToLeft))) places.Add((from + moved, with.Length));
            moved += with.Length - (to - from);
        }
        return places.Count == 0 ? made : Directed(made, places, isParagraphRightToLeft(old), isWhole: true);
    }

    /// <summary>A run to cut at <paramref name="cuts"/> of its text (none: all of it turns): every second part turns, the first one when <paramref name="isFirstOther"/>.</summary>
    public delegate void RunCut(int run, bool isRightToLeft, List<int> cuts, bool isFirstOther);

    /// <summary>The runs new text is to be cut in, in order, for whoever holds them (<see cref="Directed"/>: as XML; <see cref="DocxDirectionCutter"/>: as bytes). <paramref name="ends"/>: where each run's text ends.</summary>
    public static void EachCut(ReadOnlyMemory<char> text, int[] ends, IReadOnlyList<(int From, int Length)> places, bool isParagraphRightToLeft, bool isWhole, int typedBefore, Func<int, bool> isRunRightToLeft, RunCut cut)
    {
        // the direction of the run a character stands in: many places ask, each run is read once
        var known = new bool?[ends.Length];
        bool SideOf(int run) => known[run] ??= isRunRightToLeft(run);
        bool RunSide(int place)
        {
            int run = Array.BinarySearch(ends, place + 1);
            if (run < 0) return SideOf(~run);
            while (run > 0 && ends[run - 1] > place) run--;      // (runs of no text end where the one before does)
            return SideOf(run);
        }
        int next = 0;
        bool[]? sides = null;      // of the place that goes on into this run (a formatted paste's is in several)
        for (int run = 0, runStart = 0; run < ends.Length; runStart = ends[run++])
        {
            int runEnd = ends[run];
            while (next < places.Count && places[next].From + places[next].Length <= runStart) (next, sides) = (next + 1, null);
            if (next == places.Count) break;
            if (runEnd == runStart || places[next].From >= runEnd) continue;
            ReadOnlySpan<char> characters = text.Span;
            bool isRightToLeft = SideOf(run), isFirstOther = false, wasOther = false;
            var cuts = new List<int>();
            void At(int place, bool isOther)
            {
                if (place > 0 && isOther != wasOther) cuts.Add(place);
                if (place == 0) isFirstOther = isOther;
                wasOther = isOther;
            }
            int at = 0, held = runEnd - runStart;
            for (; next < places.Count && places[next].From < runEnd; (next, sides) = (next + 1, null))
            {
                (int from, int length) = places[next];
                // text alone in its paragraph begins as the paragraph does, not as the emptied run it is in
                sides ??= Sides(characters, from, Math.Min(length, characters.Length - from), length >= characters.Length ? isParagraphRightToLeft : isRightToLeft, isParagraphRightToLeft, isWhole, typedBefore, RunSide);
                // digits put in right before a number go in its run: LibreOffice writes one after Hebrew in a run of its own
                int end = from + length;
                if (end <= runEnd && end < characters.Length && IsDigit(characters[end]) && IsDigit(characters[end - 1]))
                {
                    bool side = RunSide(end);
                    for (int i = sides.Length - 1; i >= 0 && IsDigit(characters[from + i]); i--) sides[i] = side;
                }
                if (from - runStart > at) At(at, false);
                for (at = Math.Max(0, from - runStart); at < held && runStart + at < from + sides.Length; at++) At(at, sides[runStart + at - from] != isRightToLeft);
                if (from + length > runEnd) break;
            }
            if (at < held) At(at, false);
            if (cuts.Count > 0 || isFirstOther) cut(run, isRightToLeft, cuts, isFirstOther);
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
        bool[] sides = Sides(line.AsSpan(), 0, line.Length, isParagraphRightToLeft, isParagraphRightToLeft, isWhole: true, typedBefore: 0, _ => isRunRightToLeft);
        return Array.IndexOf(sides, !isRunRightToLeft) < 0 ? null : sides;
    }

    /// <summary>
    /// The direction (true: right to left) of each character put in at <paramref name="from"/> of the paragraph's text. THE ONE PLACE FOR WHAT IS NO LETTER.
    /// Typed text is cut as Word cuts the same text put in whole, though Word's TypeText leaves each sign in the run at the caret and then draws "(abc)" in Hebrew with its last bracket on the wrong side.
    /// Only what follows the last letter or bracket waits in the run at the caret, and in a left-to-right paragraph what was not measured (a stop between the two directions) stays there.
    /// Whole: a digit goes with the letter before it in the new text; brackets round a letter of the paragraph's direction with the
    /// paragraph, round others only with them when the letter before the brackets is of their direction too; a space or a stop between two of one direction with them, between two directions with the paragraph
    /// (UAX #9 N0-N2, but for the digits), the runs of what stands beside the place taken in. An accent goes with its letter. What stands before the first letter is the run's.
    /// </summary>
    private static bool[] Sides(ReadOnlySpan<char> text, int from, int length, bool isRunRightToLeft, bool isParagraphRightToLeft, bool isWhole, int typedBefore, Func<int, bool> runSide)
    {
        var sides = new bool[length];
        var isDecided = new bool[length];
        bool last = isRunRightToLeft, hasLeft = false, hasRight = false;
        for (int i = 0; i < length; i++)
        {
            char c = text[from + i];
            bool? letter = LetterOf(c);
            if (letter is { } own) { last = own; hasRight |= own && i >= typedBefore; hasLeft |= !own && i >= typedBefore; }
            sides[i] = last;
            isDecided[i] = letter is not null || IsDigit(c) || i > 0 && (isDecided[i - 1] && IsMark(c) || c == '%' && IsDigit(text[from + i - 1])) || c is '\t' or '\n' or DocxNoteFields.FieldCharacter;
        }
        // a bracket that closes one typed before the caret was put here, or the file's, goes to that one's run
        if (!isWhole) CloseEarlier(text, from, length, sides, isDecided, runSide);
        isWhole |= hasLeft && hasRight;
        // the letter or digit beside the place, by the run it stands in
        int before = from - 1, after = from + length;
        while (before >= 0 && text[before] != '\n' && LetterOf(text[before]) is null && !IsDigit(text[before])) before--;
        while (after < text.Length && text[after] != '\n' && LetterOf(text[after]) is null && !IsDigit(text[after])) after++;
        bool left = before >= 0 && text[before] != '\n' ? runSide(before) : isParagraphRightToLeft;
        bool right = after < text.Length && text[after] != '\n' ? runSide(after) : isParagraphRightToLeft;
        if (text.Slice(from, length).IndexOfAny('(', '[', '{') >= 0) foreach ((int open, int close) in Brackets(text, from, length))
        {
            bool hasParagraphs = false, hasOther = false;
            for (int i = open + 1; i < close; i++) if (isDecided[i]) { if (sides[i] == isParagraphRightToLeft) hasParagraphs = true; else hasOther = true; }
            if (!hasParagraphs && !hasOther) continue;
            bool context = left;
            for (int i = open - 1; i >= 0; i--) if (isDecided[i]) { context = sides[i]; break; }
            sides[open] = sides[close] = hasParagraphs || context == isParagraphRightToLeft ? isParagraphRightToLeft : !isParagraphRightToLeft;
            isDecided[open] = isDecided[close] = true;
        }
        for (int i = 0, side = left ? 1 : 0; i < length;)
        {
            if (isDecided[i]) { side = sides[i++] ? 1 : 0; continue; }
            int end = i;
            while (end < length && !isDecided[end]) end++;
            bool isAtCaret = !isWhole && (end == length || !isParagraphRightToLeft && sides[end] != (side == 1) && !IsSpace(text, from + i, from + end));
            bool next = end < length ? sides[end] : right, made = isAtCaret ? (i > 0 ? sides[i - 1] : sides[i]) : next == (side == 1) ? next : isParagraphRightToLeft;
            for (; i < end; i++) sides[i] = made;
        }
        return sides;
    }

    /// <summary>Each bracket in the new text that closes one standing before it in the paragraph takes that one's direction.</summary>
    private static void CloseEarlier(ReadOnlySpan<char> text, int from, int length, bool[] sides, bool[] isDecided, Func<int, bool> runSide)
    {
        var open = new int[Opening.Length];      // opened in the new text and not closed yet, of each kind
        int before = from - 1;
        for (int i = 0; i < length; i++)
        {
            if (Opening.IndexOf(text[from + i]) is >= 0 and var opened) { open[opened]++; continue; }
            if (Closing.IndexOf(text[from + i]) is not (>= 0 and var kind)) continue;
            if (open[kind] > 0) { open[kind]--; continue; }
            for (int depth = 0; before >= 0 && text[before] != '\n'; before--)
            {
                if (text[before] == Closing[kind]) depth++;
                else if (text[before] == Opening[kind] && depth-- == 0) break;
            }
            if (before < 0 || text[before] == '\n') return;
            sides[i] = runSide(before--);
            isDecided[i] = true;
        }
    }

    /// <summary>The pairs of brackets in the new text, by their opening ones.</summary>
    private static List<(int Open, int Close)> Brackets(ReadOnlySpan<char> text, int from, int length)
    {
        var pairs = new List<(int Open, int Close)>();
        var open = new List<int>();
        for (int i = 0; i < length; i++)
        {
            if (Opening.IndexOf(text[from + i]) >= 0) { open.Add(i); continue; }
            if (Closing.IndexOf(text[from + i]) is not (>= 0 and var kind)) continue;
            int at = open.Count - 1;
            while (at >= 0 && text[from + open[at]] != Opening[kind]) at--;
            if (at < 0) continue;
            pairs.Add((open[at], i));
            open.RemoveRange(at, open.Count - at);
        }
        pairs.Sort();
        return pairs;
    }
    private const string Opening = "([{", Closing = ")]}";

    /// <summary>A letter's direction (true: right to left; a symbol font's codes are no letters); null: no letter.</summary>
    private static bool? LetterOf(char c) => WordTextScript.IsComplexScript(c) ? true : WordTextScript.IsStrongLeftToRight(c) && c is (< '\uE000' or > '\uF8FF') ? false : null;
    private static bool IsSpace(ReadOnlySpan<char> text, int from, int to)
    {
        for (; from < to; from++) if (text[from] != ' ') return false;
        return true;
    }

    /// <summary>Whether typing <paramref name="text"/> may turn what was typed right before it: it has a letter or a bracket that closes.</summary>
    public static bool MayTurn(string text)
    {
        foreach (char c in text) if (LetterOf(c) is not null || Closing.IndexOf(c) >= 0) return true;
        return false;
    }
    private static bool IsDigit(char c) => c is >= '0' and <= '9';
    private static bool IsMark(char c) => char.GetUnicodeCategory(c) is System.Globalization.UnicodeCategory.NonSpacingMark or System.Globalization.UnicodeCategory.EnclosingMark;

    private static bool HasRightToLeft(string text)
    {
        foreach (char c in text) if (WordTextScript.IsComplexScript(c)) return true;
        return false;
    }

    /// <summary>
    /// Whether a replacement in one run surely is all of the run's direction, told without the paragraph's: its letters are, and what is at its two ends is a letter or a digit, or stands between two letters of
    /// that direction. <paramref name="runFrom"/>, <paramref name="runTo"/>: the run's text in <paramref name="text"/>, the paragraph's before the change.
    /// </summary>
    public static bool IsOfRun(ReadOnlySpan<char> text, int runFrom, int runTo, int from, int to, string with, bool isRunRightToLeft)
    {
        if (from < runFrom || to > runTo) return false;
        foreach (char c in with) if (LetterOf(c) == !isRunRightToLeft || Opening.IndexOf(c) >= 0 || Closing.IndexOf(c) >= 0) return false;
        if (with.Length == 0) return true;
        static bool IsFirm(char c) => LetterOf(c) is not null || IsDigit(c);
        if (!IsFirm(with[0]))
        {
            int before = from - 1;
            while (before >= runFrom && LetterOf(text[before]) is null) before--;
            if (before < runFrom || LetterOf(text[before]) != isRunRightToLeft) return false;
        }
        if (!IsFirm(with[with.Length - 1]))
        {
            int after = to;
            while (after < runTo && LetterOf(text[after]) is null) after++;
            if (after == runTo || LetterOf(text[after]) != isRunRightToLeft) return false;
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

    /// <summary>The run with its w:rtl put in or taken out.</summary>
    internal static string Turned(string run, bool isRightToLeft)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
        if (Direct(run, tags) is { } direct)
        {
            run = run.Remove(direct.Start, direct.End - direct.Start);
            tags = DocxEditXmlTags.Read(run);
        }
        string prefix = tags[0].Prefix, flag = $"<{prefix}rtl/>";
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != "rPr" || tags[child].Prefix != prefix) continue;
            (int start, int end) = (tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End);
            List<int> properties = tags[child].Kind == DocxEditXmlTagKind.Empty ? [] : DocxEditXmlTags.ChildrenOf(tags, child);
            if (!isRightToLeft) return properties.Count > 0 ? run : run.Remove(start, end - start);
            if (properties.Count == 0) return run.Substring(0, start) + $"<{prefix}rPr>{flag}</{prefix}rPr>" + run.Substring(end);
            int rank = Array.IndexOf(DocxParagraphFormatter.RunPropertyOrder, "rtl"), at = tags[DocxEditXmlTags.CloseOf(tags, child)].Start;
            foreach (int property in properties)
                if (tags[property].Prefix != prefix || Array.IndexOf(DocxParagraphFormatter.RunPropertyOrder, tags[property].LocalName) > rank) { at = tags[property].Start; break; }
            return run.Insert(at, flag);
        }
        return isRightToLeft ? run.Insert(tags[0].End, $"<{prefix}rPr>{flag}</{prefix}rPr>") : run;
    }
}
