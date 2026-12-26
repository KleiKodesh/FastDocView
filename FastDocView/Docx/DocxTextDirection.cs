using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>
/// The direction of the runs around an edit. Word draws a run by its own w:rtl: a space or a stop in a right-to-left run between two Latin words changes their places (run 51984210485:
/// "abc", " ", "def" are drawn def, abc). LibreOffice decides on the paragraph's whole text, with the paragraph's direction, when it writes the file (sw/source/filter/ww8/writerwordglue.cxx
/// GetPseudoCharRuns: ubidi_setPara over rTextNd.GetText(); docxattributeoutput.cxx DocxAttributeOutput::RTLAndCJKState writes w:rtl). Ours writes the edit as it is made: the text is
/// decided so before the edit and after it (<see cref="UnicodeBidi"/>, ICU's rules), and what is new, what came out otherwise and the spaces beside the place get their direction. So
/// the runs are the same however the text came there, and what the edit did not reach stays as the file has it. Side by side: docs/EDIT-FIDELITY.md.
/// </summary>
internal static class DocxTextDirection
{
    /// <summary>Whether the run's own properties make it right-to-left.</summary>
    public static bool IsRightToLeft(string run) => Direct(run, DocxEditXmlTags.Read(run)) is { } tag && tag.IsOn;

    /// <summary>The direction of each letter of a paragraph's text (<see cref="DocxParagraphEditor.Text(string)"/>), decided on all of it: true right-to-left.</summary>
    public static bool[] Of(string paragraphXml, bool isParagraphRightToLeft)
    {
        DocxNoteFields.TakenFrom(ref paragraphXml);
        return Of(paragraphXml, DocxRunEditor.Runs(paragraphXml), isParagraphRightToLeft);
    }
    /// <summary>The same of a paragraph whose fields are out and whose runs are read.</summary>
    public static bool[] Of(string stands, List<(int start, int end, string text)> runs, bool isParagraphRightToLeft) => Decided(stands, runs, isParagraphRightToLeft, out _);

    /// <summary>
    /// The paragraph after an edit with the directions the edit decides. <paramref name="before"/>: the direction each letter had before it (null: a new letter);
    /// <paramref name="places"/>: where text was put in or taken out (ascending). The same string when nothing turns. The work is the paragraph's, as the edit's was.
    /// </summary>
    public static string Settled(string paragraphXml, bool?[] before, IReadOnlyList<(int From, int To)> places, bool isParagraphRightToLeft)
    {
        if (!isParagraphRightToLeft && paragraphXml.IndexOf("rtl", StringComparison.Ordinal) < 0 && IsAllLeftToRight(paragraphXml)) return paragraphXml;
        string stands = paragraphXml;
        if (DocxNoteFields.TakenFrom(ref stands) is { } fields) return fields.Edited(paragraphXml, stands, xml => Settled(xml, before, places, isParagraphRightToLeft));
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        bool[] now = Decided(paragraphXml, runs, isParagraphRightToLeft, out string text);
        var wanted = new bool?[now.Length];
        for (int i = 0; i < now.Length; i++) if (i >= before.Length || before[i] != now[i]) wanted[i] = now[i];
        int healed = 0;
        foreach ((int from, int to) in places)
        {
            // the spaces and stops beside the place, up to a letter or a digit: a file saved with its words cut is put right there
            for (int i = Math.Min(from, now.Length) - 1; i >= healed && IsBetween(text[i]); i--) wanted[i] = now[i];
            for (healed = Math.Max(healed, to); healed < now.Length && IsBetween(text[healed]); healed++) wanted[healed] = now[healed];
        }
        KeepOthers(paragraphXml, runs, text, before, places, wanted);
        return WithDirections(paragraphXml, runs, text, wanted);
    }

    /// <summary>
    /// Takes out of <paramref name="wanted"/> what the edit may not write to. The whole paragraph decides, but what stood there is turned only in the element the edit was made in (not over the edge of
    /// a link, a field or a tracked change), and what is no letter only where the letters beside it stand in runs of their own direction: Word reads a Hebrew run without w:rtl by its
    /// letters, and such a run's spaces go on as it does.
    /// </summary>
    private static void KeepOthers(string paragraphXml, List<(int start, int end, string text)> runs, string text, bool?[] before, IReadOnlyList<(int From, int To)> places, bool?[] wanted)
    {
        int first = 0;
        while (first < wanted.Length && wanted[first] is null) first++;
        if (first == wanted.Length) return;
        bool IsNew(int at) => at >= before.Length || before[at] is null;
        // each letter's run, and its element: a number that changes at every edge, and whether it is the paragraph itself
        var runOf = new int[text.Length];
        var elementOf = new int[text.Length];
        var isInParagraph = new bool[runs.Count];
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        for (int run = 0, tag = 1, element = 0, depth = 0, at = 0; run < runs.Count; run++)
        {
            for (; tag < tags.Count && tags[tag].Start < runs[run].start; tag++)
                if (tags[tag].Kind != DocxEditXmlTagKind.Empty) { element++; depth += tags[tag].Kind == DocxEditXmlTagKind.Open ? 1 : -1; }
            isInParagraph[run] = depth == 0;
            while (tag < tags.Count && tags[tag].Start < runs[run].end) tag++;
            for (int i = 0; i < runs[run].text.Length; i++, at++)
            {
                if (text[at] == DocxNoteFields.FieldCharacter) element++;
                (runOf[at], elementOf[at]) = (run, element);
                if (text[at] == DocxNoteFields.FieldCharacter) element++;
            }
        }
        var edited = new HashSet<int>();
        for (int i = 0; i < text.Length; i++) if (IsNew(i)) edited.Add(elementOf[i]);
        foreach ((int from, int to) in places)
        {
            int left = Math.Min(from, text.Length) - 1, right = to;
            if (to > from) continue;
            // text taken out where two elements meet: it was the paragraph's own
            bool isOne = left >= 0 && right < text.Length && elementOf[left] == elementOf[right];
            if (left >= 0 && (isOne || isInParagraph[runOf[left]])) edited.Add(elementOf[left]);
            if (right < text.Length && (isOne || isInParagraph[runOf[right]])) edited.Add(elementOf[right]);
        }
        var directions = new bool?[runs.Count];
        bool IsOfItsRun(int letter) => IsNew(letter)
            || (directions[runOf[letter]] ??= IsRightToLeft(paragraphXml.Substring(runs[runOf[letter]].start, runs[runOf[letter]].end - runs[runOf[letter]].start))) == (UnicodeBidi.ClassAt(text.AsSpan(), letter) != UnicodeBidiClass.L);
        // the letter after each place, then the one before it
        bool IsLetter(int at) => UnicodeBidi.ClassAt(text.AsSpan(), at) is UnicodeBidiClass.L or UnicodeBidiClass.R or UnicodeBidiClass.AL;
        var after = new int[text.Length];
        for (int i = text.Length - 1, next = -1; i >= 0; i--)
        {
            if (text[i] == '\n') next = -1;
            after[i] = next;
            if (IsLetter(i)) next = i;
        }
        for (int i = 0, last = -1; i < text.Length; i++)
        {
            if (text[i] == '\n') last = -1;
            bool isLetter = IsLetter(i);
            if (wanted[i] is not null && (text[i] is '\t' or '\n' or DocxNoteFields.FieldCharacter      // drawn by no direction of a run
                    || !IsNew(i) && (isLetter || !edited.Contains(elementOf[i])) || !isLetter && (last >= 0 && !IsOfItsRun(last) || after[i] >= 0 && !IsOfItsRun(after[i])))) wanted[i] = null;
            if (isLetter) last = i;
        }
    }

    /// <summary>Whether no letter is of a right-to-left script, or decides like one (explicit marks).</summary>
    public static bool IsAllLeftToRight(string text)
    {
        foreach (char c in text)
        {
            if (c < '\u0590') continue;
            if (char.IsSurrogate(c) || UnicodeBidi.ClassOf(c) is not (UnicodeBidiClass.L or UnicodeBidiClass.EN or UnicodeBidiClass.ES or UnicodeBidiClass.ET or UnicodeBidiClass.CS or UnicodeBidiClass.B
                or UnicodeBidiClass.S or UnicodeBidiClass.WS or UnicodeBidiClass.ON or UnicodeBidiClass.NSM or UnicodeBidiClass.BN)) return false;
        }
        return true;
    }

    private static bool IsBetween(char c) => c != DocxNoteFields.FieldCharacter
        && UnicodeBidi.ClassOf(c) is UnicodeBidiClass.WS or UnicodeBidiClass.ON or UnicodeBidiClass.CS or UnicodeBidiClass.ES or UnicodeBidiClass.ET;

    /// <summary>The direction of each letter of the runs' text; the text of tracked changes between them is part of what is decided on, as in LibreOffice's paragraph.</summary>
    private static bool[] Decided(string paragraphXml, List<(int start, int end, string text)> runs, bool isParagraphRightToLeft, out string text)
    {
        var whole = new StringBuilder();
        List<(int At, int Length)>? others = null;
        for (int run = 0, end = -1; run < runs.Count; end = runs[run++].end)
        {
            if (end >= 0 && runs[run].start > end && paragraphXml.IndexOf("</", end, runs[run].start - end, StringComparison.Ordinal) >= 0)
                foreach (Match other in OtherText.Matches(paragraphXml.Substring(end, runs[run].start - end)))
                {
                    string held = System.Net.WebUtility.HtmlDecode(other.Groups[1].Value);
                    (others ??= []).Add((whole.Length, held.Length));
                    whole.Append(held);
                }
            whole.Append(runs[run].text);
        }
        // a field is a character of the text there too, one the rules pass over (hintids.hxx CH_TXTATR_BREAKWORD, U+0001)
        string all = whole.ToString();
        byte[] levels = UnicodeBidi.Levels(all.Replace(DocxNoteFields.FieldCharacter, '\u0001').AsSpan(), isParagraphRightToLeft);
        text = others is null ? all : string.Concat(runs.Select(run => run.text));
        // a number after Hebrew in a left-to-right paragraph (level 2) is drawn before it, as part of its text: in a left-to-right run Word would draw it after. LibreOffice writes it so
        // all the same, by its level alone (nCurrDir & 0x1): EDIT-FIDELITY.md
        bool isNumberOfHebrew = !isParagraphRightToLeft && !all.Any(c => UnicodeBidi.IsExplicit(UnicodeBidi.ClassOf(c)));
        var made = new bool[text.Length];
        for (int i = 0, at = 0, other = 0; i < made.Length; i++, at++)
        {
            for (; others is not null && other < others.Count && others[other].At == at; other++) at += others[other].Length;
            made[i] = (levels[at] & 1) != 0 || isNumberOfHebrew && levels[at] == 2;
        }
        return made;
    }

    /// <summary>
    /// Whether a replacement in one run surely leaves every direction as it was, told without the paragraph's: words of the run's direction for words of it, or spaces and stops between such.
    /// <paramref name="runFrom"/>, <paramref name="runTo"/>: the run's text in <paramref name="text"/>, the paragraph's before the change. So Replace All settles only what may differ.
    /// </summary>
    public static bool IsKeptBy(ReadOnlySpan<char> text, int runFrom, int runTo, int from, int to, string with, bool isRunRightToLeft)
    {
        UnicodeBidiClass own = isRunRightToLeft ? UnicodeBidiClass.R : UnicodeBidiClass.L;
        if (from < runFrom || to > runTo) return false;
        // (digits go with Latin letters, so inside a Latin word they change nothing; brackets may pair with others far off)
        bool IsPlain(char c) => UnicodeBidi.ClassOf(c) is var kind && (kind == own || IsBetween(c) && !UnicodeBidi.IsBracket(c) || kind == UnicodeBidiClass.EN && !isRunRightToLeft);
        foreach (char c in with) if (!IsPlain(c)) return false;
        for (int i = from; i < to; i++) if (!IsPlain(text[i])) return false;
        if (to > from && with.Length > 0 && UnicodeBidi.ClassOf(text[from]) == own && UnicodeBidi.ClassOf(text[to - 1]) == own
            && UnicodeBidi.ClassOf(with[0]) == own && UnicodeBidi.ClassOf(with[with.Length - 1]) == own) return true;
        int before = from - 1, after = to;
        while (before >= runFrom && IsBetween(text[before]) && !UnicodeBidi.IsBracket(text[before])) before--;
        while (after < runTo && IsBetween(text[after]) && !UnicodeBidi.IsBracket(text[after])) after++;
        return before >= runFrom && after < runTo && UnicodeBidi.ClassOf(text[before]) == own && UnicodeBidi.ClassOf(text[after]) == own;
    }

    /// <summary>The runs cut and turned where <paramref name="wanted"/> says another direction than theirs; a part turned joins the run beside it when the two have one look.</summary>
    private static string WithDirections(string paragraphXml, List<(int start, int end, string text)> runs, string text, bool?[] wanted)
    {
        var parts = new List<(string Xml, int GapStart, int GapEnd, bool IsTurned, bool IsFirst)>(runs.Count + 4);
        bool isAnyTurned = false, isLast = false;
        int copied = 0, at = 0;
        foreach ((int start, int end, string held) in runs)
        {
            int gapStart = copied;
            copied = end;
            string run = paragraphXml.Substring(start, end - start);
            if (held.Length == 0) { parts.Add((run, gapStart, start, false, true)); continue; }
            bool own = IsRightToLeft(run);
            // where the direction changes in the run
            var cuts = new List<int>();
            bool isFirstOther = false, wasOther = false;
            for (int i = 0; i < held.Length; i++)
            {
                bool? side = wanted[at + i];
                // a mark goes with its letter, wherever that stands (as it is, or turned)
                if (side is not null && at + i > 0 && text[at + i - 1] is not ('\t' or '\n') && UnicodeBidi.ClassAt(text.AsSpan(), at + i) is UnicodeBidiClass.NSM or UnicodeBidiClass.BN) side = isLast;
                bool isOther = side is { } asked && asked != own;
                if (i == 0) isFirstOther = isOther;
                else if (isOther != wasOther) cuts.Add(i);
                wasOther = isOther;
                isLast = isOther ? !own : own;
            }
            at += held.Length;
            if (cuts.Count == 0 && !isFirstOther) { parts.Add((run, gapStart, start, false, true)); continue; }
            List<string> kept = DocxRunEditor.SplitAtEach(run, cuts), turned = DocxRunEditor.SplitAtEach(Turned(run, !own), cuts);
            for (int i = 0; i < kept.Count; i++)
            {
                bool isOther = isFirstOther ^ (i & 1) != 0;
                parts.Add((isOther ? turned[i] : kept[i], i == 0 ? gapStart : end, i == 0 ? start : end, isOther, i == 0));
                isAnyTurned |= isOther;
            }
        }
        if (!isAnyTurned) return paragraphXml;
        var made = new StringBuilder(paragraphXml.Length + 64);
        // the run the next parts may join, with the text of those that did
        string? open = null, look = null;
        var joined = new StringBuilder();
        bool isTextLast = false, isOpenTurned = false;
        void Close()
        {
            if (open is not null) made.Append(joined.Length == 0 ? open : DocxRunEditor.InsertText(open, DocxRunEditor.RunText(open).Length, joined.ToString()));
            joined.Clear();
        }
        foreach ((string xml, int gapStart, int gapEnd, bool isTurned, bool isFirst) in parts)
        {
            // joined when they stand together, have one look (two parts of one run differ), and nothing (a picture, a note's mark) stands between their texts
            bool isJoined = false;
            if (open is not null && isFirst && gapStart == gapEnd && (isOpenTurned || isTurned) && TextOnly.IsMatch(xml))
            {
                look ??= DocxParagraphEditor.RunPropertiesOf(open) ?? "";
                if ((isTextLast || TextLast.IsMatch(open)) && look == (DocxParagraphEditor.RunPropertiesOf(xml) ?? "") && DocxRunEditor.RunText(xml) is var more && more.All(c => c >= ' '))
                {
                    joined.Append(more);
                    isJoined = isTextLast = true;
                }
            }
            if (!isJoined)
            {
                Close();
                made.Append(paragraphXml, gapStart, gapEnd - gapStart);
                (open, look, isTextLast) = (xml, null, false);
            }
            isOpenTurned = isTurned;
        }
        Close();
        return made.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString();
    }

    private static readonly Regex TextOnly = new(@"^<(?:\w+:)?r\b[^>]*>\s*(?:<(?:\w+:)?rPr\b.*?</(?:\w+:)?rPr>\s*)?(?:<(?:\w+:)?t\b[^>]*>[^<]*</(?:\w+:)?t>\s*)+</(?:\w+:)?r>$",
        RegexOptions.Singleline | RegexOptions.CultureInvariant);
    private static readonly Regex TextLast = new(@"[^<>]</(?:\w+:)?t>\s*</(?:\w+:)?r>$", RegexOptions.CultureInvariant);
    private static readonly Regex OtherText = new(@"<(?:\w+:)?(?:t|delText)(?:\s[^>]*)?>([^<]*)</", RegexOptions.CultureInvariant);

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
    private static string Turned(string run, bool isRightToLeft)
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
