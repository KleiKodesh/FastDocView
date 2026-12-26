using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>
/// The direction of the runs around an edit. Word draws a run by its own w:rtl: a space or a stop in a right-to-left run between two Latin words changes their places (run 51984210485:
/// "abc", " ", "def" are drawn def, abc), and letters in a run of the other direction get its other font. LibreOffice decides on the paragraph's whole text, with the paragraph's direction,
/// when it writes the file (sw/source/filter/ww8/writerwordglue.cxx GetPseudoCharRuns: ubidi_setPara over rTextNd.GetText(); docxattributeoutput.cxx DocxAttributeOutput::RTLAndCJKState writes
/// w:rtl). Ours writes the edit as it is made, so what the edit can have changed is decided again after it, by the same rules (UAX #9 as ICU runs it): the new letters, and the spaces, stops
/// and digits from the letter before the place to the letter after it. So the runs are the same however the text came there. Side by side: docs/EDIT-FIDELITY.md.
/// </summary>
internal static class DocxTextDirection
{
    private enum Kind : byte { Neutral, LeftToRight, RightToLeft, Digit, NumberSign, End }

    private static Kind KindOf(char c) => c switch
    {
        '\n' => Kind.End,        // a line break: UAX #9 class B, each line on its own
        >= '\uE000' and <= '\uF8FF' => Kind.Neutral,      // a symbol font's codes
        '\u200E' => Kind.LeftToRight,
        '\u200F' => Kind.RightToLeft,
        _ when WordTextScript.IsComplexScript(c) => Kind.RightToLeft,
        _ when WordTextScript.IsStrongLeftToRight(c) => Kind.LeftToRight,
        _ when WordTextScript.IsEuropeanDigit(c) => Kind.Digit,
        (>= '#' and <= '%') or (>= '\u00A2' and <= '\u00A5') or '\u00B0' or '\u00B1' or (>= '\u2030' and <= '\u2034') or (>= '\u20A0' and <= '\u20CF') => Kind.NumberSign,      // class ET: with the digits it touches
        _ => Kind.Neutral,
    };

    private static bool IsStrong(Kind kind) => kind is Kind.LeftToRight or Kind.RightToLeft;

    /// <summary>Whether no letter of the other direction stands in the text (line breaks aside).</summary>
    public static bool IsAllOf(string text, bool isRightToLeft)
    {
        foreach (char c in text)
            if (isRightToLeft ? KindOf(c) == Kind.LeftToRight : c >= '\u0590' && KindOf(c) == Kind.RightToLeft) return false;
        return true;
    }

    /// <summary>Whether the run's own properties make it right-to-left.</summary>
    public static bool IsRightToLeft(string run) => Direct(run, DocxEditXmlTags.Read(run)) is { } tag && tag.IsOn;

    /// <summary>
    /// The paragraph after an edit, <paramref name="places"/> the new text in it (ascending; empty where text was only taken out, or two parts were joined), the runs there in the directions
    /// of their text. The same string when they are so already. The work is the paragraph's, as the edit's was.
    /// </summary>
    public static string Settled(string paragraphXml, IReadOnlyList<(int From, int To)> places, bool isParagraphRightToLeft)
    {
        if (places.Count == 0 || !isParagraphRightToLeft && paragraphXml.IndexOf("rtl", StringComparison.Ordinal) < 0 && IsAllOf(paragraphXml, isRightToLeft: false)) return paragraphXml;
        string stands = paragraphXml;
        if (DocxNoteFields.TakenFrom(ref stands) is { } fields) return fields.Edited(paragraphXml, stands, xml => Settled(xml, places, isParagraphRightToLeft));
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        string text = string.Concat(runs.Select(run => run.text));
        // places in the text with content between them that is not in it (a tracked change): what stands there is not known, nothing is decided over it
        var gaps = new HashSet<int>();
        for (int run = 0, at = 0, end = -1; run < runs.Count; at += runs[run++].text.Length)
        {
            if (end >= 0 && AnyRun.IsMatch(paragraphXml.Substring(end, runs[run].start - end))) gaps.Add(at);
            end = runs[run].end;
        }
        var wanted = new bool?[text.Length];
        foreach ((int from, int to) in places) Decide(text, from, to, isParagraphRightToLeft, gaps, wanted);
        return WithDirections(paragraphXml, runs, wanted);
    }

    /// <summary>The directions wanted around [<paramref name="from"/>, <paramref name="to"/>): true right-to-left; left null: as it is.</summary>
    private static void Decide(string text, int from, int to, bool isParagraphRightToLeft, HashSet<int> gaps, bool?[] wanted)
    {
        int start = from, end = to;
        while (start > 0 && !gaps.Contains(start) && KindOf(text[start - 1]) is var before && !IsStrong(before) && before != Kind.End) start--;
        while (end < text.Length && !gaps.Contains(end) && KindOf(text[end]) is var after && !IsStrong(after) && after != Kind.End) end++;
        // the direction at an edge: its letter's, the paragraph's where the line begins or ends (sos / eos), null: not known
        bool? Edge(int place, int next) => place > 0 && place < text.Length && gaps.Contains(place) ? null
            : next >= 0 && next < text.Length && KindOf(text[next]) is var kind && IsStrong(kind) ? kind == Kind.RightToLeft : isParagraphRightToLeft;
        var decided = new bool?[end - start];
        bool? strong = Edge(start, start - 1), last = strong;
        int open = start;      // the neutrals from here on wait for what comes after them
        void Close(int at, bool? next)
        {
            bool? side = last is null || next is null ? null : last == next ? last : isParagraphRightToLeft;      // N1, N2
            for (; open < at; open++) decided[open - start] = side;
        }
        for (int i = start; i < end; i++)
        {
            Kind kind = KindOf(text[i]);
            if (gaps.Contains(i) && i > start) { Close(i, null); strong = last = null; }
            if (kind == Kind.End) { Close(i, isParagraphRightToLeft); strong = last = isParagraphRightToLeft; open = i + 1; continue; }
            if (kind == Kind.NumberSign && IsBesideDigit(text, i, start, end)) kind = Kind.Digit;      // W5
            if (kind is Kind.Neutral or Kind.NumberSign) continue;
            if (IsStrong(kind)) strong = kind == Kind.RightToLeft;      // digits go with the letter before them: after a Latin one W7; after a Hebrew one, see EDIT-FIDELITY.md
            Close(i, strong);
            decided[i - start] = last = strong;
            open = i + 1;
        }
        Close(end, Edge(end, end));
        for (int i = start; i < end; i++)
        {
            if (text[i] is '\n' or '\t' or >= '\uE000' and <= '\uF8FF') continue;      // drawn by no direction of its own (a tab goes with the paragraph)
            if (decided[i - start] is { } side && (!IsStrong(KindOf(text[i])) || i >= from && i < to)) wanted[i] = side;      // letters that were there keep their run
        }
    }

    private static bool IsBesideDigit(string text, int at, int start, int end)
    {
        int i = at, j = at;
        while (i > start && KindOf(text[i]) == Kind.NumberSign) i--;
        while (j < end - 1 && KindOf(text[j]) == Kind.NumberSign) j++;
        return KindOf(text[i]) == Kind.Digit || KindOf(text[j]) == Kind.Digit;
    }

    /// <summary>
    /// Whether a replacement in a run leaves every direction as it was: new text all of the run's direction, that begins and ends as what it replaces does, or stands between letters of
    /// that direction. Asked of the paragraph's text before the change, a few characters of it; so Replace All settles only what may differ.
    /// </summary>
    public static bool IsKeptBy(ReadOnlySpan<char> text, int from, int to, string with, bool isRunRightToLeft)
    {
        Kind own = isRunRightToLeft ? Kind.RightToLeft : Kind.LeftToRight, other = isRunRightToLeft ? Kind.LeftToRight : Kind.RightToLeft;
        foreach (char c in with) if (KindOf(c) is var kind && (kind == other || kind == Kind.End)) return false;
        bool HasOwnEnds(ReadOnlySpan<char> part) => part.Length > 0 && KindOf(part[0]) == own && KindOf(part[part.Length - 1]) == own;
        if (HasOwnEnds(text.Slice(from, to - from)) && HasOwnEnds(with.AsSpan())) return true;
        int before = from - 1, after = to;
        while (before >= 0 && KindOf(text[before]) is var kind && !IsStrong(kind) && kind != Kind.End) before--;
        while (after < text.Length && KindOf(text[after]) is var kind && !IsStrong(kind) && kind != Kind.End) after++;
        return before >= 0 && after < text.Length && KindOf(text[before]) == own && KindOf(text[after]) == own;
    }

    /// <summary>The runs cut and turned where <paramref name="wanted"/> says another direction than theirs; a part turned joins the run beside it when the two have one look.</summary>
    private static string WithDirections(string paragraphXml, List<(int start, int end, string text)> runs, bool?[] wanted)
    {
        var parts = new List<(string Xml, int GapStart, int GapEnd, bool IsTurned)>(runs.Count + 4);
        bool isAnyTurned = false;
        int copied = 0, at = 0;
        foreach ((int start, int end, string text) in runs)
        {
            string run = paragraphXml.Substring(start, end - start);
            int gapStart = copied, gapEnd = start;
            copied = end;
            bool isAsked = false;
            for (int i = 0; i < text.Length && !isAsked; i++) isAsked = wanted[at + i] is not null;
            if (!isAsked) { parts.Add((run, gapStart, gapEnd, false)); at += text.Length; continue; }
            bool own = IsRightToLeft(run);
            string rest = run;
            for (int from = 0; from < text.Length;)
            {
                bool isOther = wanted[at + from] is { } first && first != own;
                int to = from + 1;
                while (to < text.Length && (wanted[at + to] is { } next && next != own) == isOther) to++;
                string part = rest;
                if (to < text.Length) (part, rest) = DocxRunEditor.SplitRun(rest, to - from);
                parts.Add((isOther ? Turned(part, !own) : part, gapStart, gapEnd, isOther));
                isAnyTurned |= isOther;
                (gapStart, gapEnd, from) = (end, end, to);
            }
            at += text.Length;
        }
        if (!isAnyTurned) return paragraphXml;
        var made = new StringBuilder(paragraphXml.Length + 64);
        string? held = null;
        bool isHeldTurned = false;
        foreach ((string xml, int gapStart, int gapEnd, bool isTurned) in parts)
        {
            if (held is not null && gapStart == gapEnd && (isHeldTurned || isTurned) && Joined(held, xml) is { } joined) held = joined;
            else
            {
                made.Append(held).Append(paragraphXml, gapStart, gapEnd - gapStart);
                held = xml;
            }
            isHeldTurned = isTurned;
        }
        return made.Append(held).Append(paragraphXml, copied, paragraphXml.Length - copied).ToString();
    }

    /// <summary>The second run's text at the end of the first, when they have one look, the second holds nothing else and nothing (a picture, a note's mark) stands after the first's text; else null.</summary>
    private static string? Joined(string first, string second)
    {
        if (!TextLast.IsMatch(first) || !TextOnly.IsMatch(second) || (DocxParagraphEditor.RunPropertiesOf(first) ?? "") != (DocxParagraphEditor.RunPropertiesOf(second) ?? "")) return null;
        string text = DocxRunEditor.RunText(second);
        return text.Any(c => c < ' ') ? null : DocxRunEditor.InsertText(first, DocxRunEditor.RunText(first).Length, text);
    }

    private static readonly Regex TextOnly = new(@"^<(?:\w+:)?r\b[^>]*>\s*(?:<(?:\w+:)?rPr\b.*?</(?:\w+:)?rPr>\s*)?(?:<(?:\w+:)?t\b[^>]*>[^<]*</(?:\w+:)?t>\s*)+</(?:\w+:)?r>$",
        RegexOptions.Singleline | RegexOptions.CultureInvariant);
    private static readonly Regex TextLast = new(@"[^<>]</(?:\w+:)?t>\s*</(?:\w+:)?r>$", RegexOptions.CultureInvariant);
    private static readonly Regex AnyRun = new(@"<(?:\w+:)?r[\s/>]", RegexOptions.CultureInvariant);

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
