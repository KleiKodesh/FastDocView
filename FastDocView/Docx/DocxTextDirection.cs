using System;
using System.Collections.Generic;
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
        if (!Differs(text, isRightToLeft)) return paragraphXml;
        // from the end: the places before stay
        List<(int From, int To)> others = Others(text, isRightToLeft);
        for (int i = others.Count - 1; i >= 0; i--)
        {
            int first = from + others[i].From, last = from + others[i].To, at = runIndex;
            if (last < DocxRunEditor.RunTexts(paragraphXml)[at].Length) paragraphXml = DocxRunEditor.Apply(paragraphXml, new DocxRunSplit(at, last));
            if (first > 0) paragraphXml = DocxRunEditor.Apply(paragraphXml, new DocxRunSplit(at++, first));
            (int runStart, int runEnd, _) = DocxRunEditor.Runs(paragraphXml)[at];
            paragraphXml = paragraphXml.Substring(0, runStart) + Turned(paragraphXml.Substring(runStart, runEnd - runStart), !isRightToLeft) + paragraphXml.Substring(runEnd);
        }
        return paragraphXml;
    }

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
