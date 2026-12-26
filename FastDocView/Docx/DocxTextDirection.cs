using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>
/// The direction of text put into a run: Latin letters in a right-to-left run (w:rtl) would be drawn with its complex-script font and size, and the other way round, so they get a run
/// of their own, as in the file Word writes (word-edit-fidelity: type-hebrew.trip) and in LibreOffice's (sw/source/filter/ww8/writerwordglue.cxx GetPseudoCharRuns cuts the text by
/// direction and script, docxattributeoutput.cxx DocxAttributeOutput::RTLAndCJKState writes w:rtl). The cut is <see cref="WordTextScript.PieceEnd"/>,
/// the run's direction in place of the paragraph's: a space or a stop between letters of the other direction goes with them, at their end with the run, a digit after them with them.
/// </summary>
internal static class DocxTextDirection
{
    /// <summary>Whether <paramref name="text"/> has letters of the other direction than a run's (a symbol font's codes are none).</summary>
    public static bool Differs(string text, bool isRightToLeft)
    {
        foreach (char c in text)
            if (isRightToLeft ? WordTextScript.IsStrongLeftToRight(c) && c is (< '\uE000' or > '\uF8FF') : WordTextScript.IsComplexScript(c)) return true;
        return false;
    }

    /// <summary>Whether the run's own properties make it right-to-left.</summary>
    public static bool IsRightToLeft(string run) => Direct(run, DocxEditXmlTags.Read(run)) is { } tag && tag.IsOn;

    /// <summary>The paragraph with the text at <paramref name="from"/> of run <paramref name="runIndex"/>, <paramref name="length"/> long, in runs of its letters' directions.</summary>
    public static string Directed(string paragraphXml, int runIndex, int from, int length)
    {
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        (int start, int end, string whole) = runs[runIndex];
        if (from + length > whole.Length) return paragraphXml;
        string text = whole.Substring(from, length);
        bool isRightToLeft = IsRightToLeft(paragraphXml.Substring(start, end - start));
        string before = Before(paragraphXml, runs, runIndex, from, isRightToLeft);
        if (!Differs(text, isRightToLeft) && !(before.Length > 0 && text.Any(WordTextScript.IsEuropeanDigit))) return paragraphXml;
        List<(int From, int To)> others = Others(before + (before.Length > 0 ? whole.Substring(0, from) : "") + text, isRightToLeft);
        // their places in the run; what was there already is turned only with new text after it
        int lead = before.Length > 0 ? before.Length : -from;
        others = [.. others.Select(part => (From: Math.Max(0, part.From - lead), To: part.To - lead)).Where(part => part.To > from)];
        // from the end: the places before stay
        for (int i = others.Count - 1; i >= 0; i--)
        {
            (int first, int last) = others[i];
            int at = runIndex;
            if (last < DocxRunEditor.RunTexts(paragraphXml)[at].Length) paragraphXml = DocxRunEditor.Apply(paragraphXml, new DocxRunSplit(at, last));
            if (first > 0) paragraphXml = DocxRunEditor.Apply(paragraphXml, new DocxRunSplit(at++, first));
            (int runStart, int runEnd, _) = DocxRunEditor.Runs(paragraphXml)[at];
            paragraphXml = paragraphXml.Substring(0, runStart) + Turned(paragraphXml.Substring(runStart, runEnd - runStart), !isRightToLeft) + paragraphXml.Substring(runEnd);
        }
        return others.Count > 0 && others[0].From == 0 && before.Length > 0 ? JoinedToRunBefore(paragraphXml, runIndex) : paragraphXml;
    }

    /// <summary>
    /// The text of the run before, when it is of the other direction and nothing but spaces, stops and digits stand between it and <paramref name="from"/>: LibreOffice cuts the paragraph's
    /// whole text (GetPseudoCharRuns: ubidi_setPara over rTextNd.GetText()), so a space typed after "abc" goes with the letters once "def" follows it, however the keys were sent; "" otherwise.
    /// </summary>
    private static string Before(string paragraphXml, List<(int start, int end, string text)> runs, int runIndex, int from, bool isRightToLeft)
    {
        if (runIndex == 0 || from == 0) return "";
        (int start, int end, string text) = runs[runIndex - 1];
        if (text.Length == 0 || IsRightToLeft(paragraphXml.Substring(start, end - start)) == isRightToLeft) return "";
        for (int i = 0; i < from; i++)
            if (WordTextScript.IsComplexScript(runs[runIndex].text[i]) || WordTextScript.IsStrongLeftToRight(runs[runIndex].text[i])) return "";
        return text;
    }

    /// <summary>The run's text put at the end of the run before it, when they stand together and have one look, as text typed on in that run.</summary>
    private static string JoinedToRunBefore(string paragraphXml, int runIndex)
    {
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        (int start, int end, string text) = runs[runIndex];
        (int startBefore, int endBefore, string textBefore) = runs[runIndex - 1];
        string run = paragraphXml.Substring(start, end - start);
        if (endBefore != start || !TextOnly.IsMatch(run)
            || DocxParagraphEditor.RunPropertiesOf(run) != DocxParagraphEditor.RunPropertiesOf(paragraphXml.Substring(startBefore, endBefore - startBefore))) return paragraphXml;
        return DocxRunEditor.Apply(paragraphXml.Remove(start, end - start), new DocxRunInsertText(runIndex - 1, textBefore.Length, text));
    }

    private static readonly Regex TextOnly = new(@"^<(?:\w+:)?r\b[^>]*>\s*(?:<(?:\w+:)?rPr\b.*?</(?:\w+:)?rPr>\s*)?(?:<(?:\w+:)?t\b[^>]*>[^<]*</(?:\w+:)?t>\s*)+</(?:\w+:)?r>$",
        RegexOptions.Singleline | RegexOptions.CultureInvariant);

    /// <summary>The parts of the text of the other direction than the run's.</summary>
    private static List<(int From, int To)> Others(string text, bool isRightToLeft)
    {
        var parts = new List<(int From, int To)>();
        for (int at = 0; at < text.Length;)
        {
            int end = WordTextScript.PieceEnd(text, at, isRightToLeft, out bool isComplex);
            if (isComplex != isRightToLeft) parts.Add((at, end));
            at = end;
        }
        return parts;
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
