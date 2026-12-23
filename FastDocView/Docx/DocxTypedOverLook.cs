using System;
using System.Collections.Generic;
using System.Linq;

namespace FastDocView.Docx;

/// <summary>
/// The run formatting of text typed over a selection, as LibreOffice has it (tried there with 54 selections, <c>.uno:InsertText</c>): the look of
/// the character before the selection, and over it every attribute whose text was selected to its end. SwWrtShell::Insert (sw/source/uibase/wrtsh/wrtsh1.cxx)
/// deletes the selection and inserts with FORCEHINTEXPAND (editsh.cxx Insert2); SwTextNode::EraseText (ndtxt.cxx) keeps an attribute that ends with the
/// deleted range, empty, and InsertText lengthens it over the new text. At a paragraph's start there is no character before: the one after the selection
/// lends its look (InsertText, "at paragraph start, HintExpand").
/// Runs stand for the attributes here: a run is one automatic style there, and two neighbours of one look are one.
/// </summary>
internal static class DocxTypedOverLook
{
    /// <summary>
    /// The paragraph with the formatting of the text put in at [offset, offset + length) set. The selection it took the place of went from
    /// <paramref name="offset"/> of <paramref name="first"/> to <paramref name="endOffset"/> of <paramref name="last"/>, both as they were before (the same string: one paragraph).
    /// </summary>
    public static string Apply(string paragraphXml, int offset, int length, string first, string last, int endOffset, bool isOneParagraph)
    {
        List<Run> lastRuns = Read(last);
        var over = new List<string>();
        if (isOneParagraph) { if (EndingAt(lastRuns, offset, endOffset) is { } one) over.Add(one); }
        else
        {
            // from a paragraph's start nothing of the first is left but its place, and the last one's look counts alone
            if (offset > 0 && Read(first) is var firstRuns && EndingAt(firstRuns, offset, firstRuns.Count == 0 ? 0 : firstRuns[^1].To) is { } tail) over.Add(tail);
            if (EndingAt(lastRuns, 0, endOffset) is { } ending) over.Add(ending);
        }
        Run? after = offset == 0 ? lastRuns.Where(run => run.To > endOffset).Select(run => (Run?)run).FirstOrDefault() : null;
        if (over.Count == 0 && after is null && offset == 0) return paragraphXml;

        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        int index = 0, start = 0;
        while (index < runs.Count && start + runs[index].text.Length <= offset) start += runs[index++].text.Length;
        if (index == runs.Count || start + runs[index].text.Length < offset + length) return paragraphXml;
        string prefix = DocxEditXmlTags.Read(paragraphXml)[0].Prefix, own = PropertiesOf(paragraphXml.Substring(runs[index].start, runs[index].end - runs[index].start));
        string look = offset > 0 ? BaseOf(first, offset, own) : after is { } next ? next.Properties : "";
        foreach (string properties in over) look = Merged(look, properties, prefix);
        // in a link the text has the link's own style, whatever stood beside it
        if (DocxLinks.MayHold(paragraphXml) && DocxLinks.Of(paragraphXml, runs).Any(link => index >= link.FirstRun && index < link.EndRun))
            look = Merged(look, string.Concat(Elements(own).Where(element => element.Name == prefix + "rStyle").Select(element => element.Xml)), prefix);
        if (string.Equals(look, own, StringComparison.Ordinal)) return paragraphXml;

        int before = offset - start, behind = start + runs[index].text.Length - offset - length;
        if (behind > 0) paragraphXml = DocxRunEditor.Apply(paragraphXml, new DocxRunSplit(index, before + length));
        if (before > 0) paragraphXml = DocxRunEditor.Apply(paragraphXml, new DocxRunSplit(index++, before));
        return DocxRunEditor.Apply(paragraphXml, new DocxRunSetProperties(index, look.Length == 0 ? null : look));
    }

    /// <summary>The link the new text goes on in: one whose whole text was selected and which ends where the selection does.</summary>
    public static bool EndsWithLink(string paragraphXml, int from, int to) => to > from && DocxLinks.MayHold(paragraphXml)
        && DocxLinks.Of(paragraphXml, DocxRunEditor.Runs(paragraphXml)).Any(link => link.TextStart >= from && link.TextEnd == to && link.TextEnd > link.TextStart);

    /// <summary>A run with text: its place in the paragraph's text and what its w:rPr holds (without the link's own style in a link, which is the link's).</summary>
    private readonly record struct Run(int From, int To, string Properties, bool IsMark);

    private static List<Run> Read(string xml)
    {
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        List<DocxLinks.Link> links = DocxLinks.MayHold(xml) ? DocxLinks.Of(xml, runs) : [];
        HashSet<int> marks = [.. DocxNoteEditor.ReferenceRuns(xml, runs).Select(mark => mark.start)];
        var read = new List<Run>(runs.Count);
        int from = 0;
        for (int i = 0; i < runs.Count; i++)
        {
            (int start, int end, string text) = runs[i];
            if (text.Length == 0) continue;
            string properties = PropertiesOf(xml.Substring(start, end - start));
            if (links.Any(link => i >= link.FirstRun && i < link.EndRun))
                properties = string.Concat(Elements(properties).Where(element => !element.Name.EndsWith("rStyle", StringComparison.Ordinal)).Select(element => element.Xml));
            read.Add(new Run(from, from += text.Length, properties, marks.Contains(start)));
        }
        return read;
    }

    /// <summary>The look of the last run selected, when it is selected to its end; null when its look goes on after the selection, or it began before it (then it is the base's).</summary>
    private static string? EndingAt(List<Run> runs, int from, int to)
    {
        if (to <= from) return null;
        int last = runs.FindIndex(run => run.To >= to);
        if (last < 0 || runs[last].To != to || runs[last].IsMark || runs[last].From < from) return null;
        return last + 1 < runs.Count && string.Equals(runs[last + 1].Properties, runs[last].Properties, StringComparison.Ordinal) ? null : runs[last].Properties;
    }

    /// <summary>The look of the character before the selection; beside a note's mark, what the text got already.</summary>
    private static string BaseOf(string first, int offset, string own) =>
        Read(first).FirstOrDefault(run => run.To >= offset) is { IsMark: false, To: > 0 } before ? before.Properties : own;

    private static string PropertiesOf(string runXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(runXml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return "";
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (tags[child].LocalName == "rPr" && tags[child].Kind != DocxEditXmlTagKind.Empty)
                return runXml.Substring(tags[child].End, tags[DocxEditXmlTags.CloseOf(tags, child)].Start - tags[child].End);
        return "";
    }

    /// <summary>What the file says of a run's direction, its script and its tracked changes is not a look: it stays the run's own.</summary>
    private static readonly HashSet<string> NotALook = ["rtl", "cs", "ins", "del", "moveFrom", "moveTo", "rPrChange"];

    private static string Merged(string under, string over, string prefix)
    {
        List<(string Name, string Xml)> added = [.. Elements(over).Where(element => !(element.Name.StartsWith(prefix, StringComparison.Ordinal) && NotALook.Contains(element.Name.Substring(prefix.Length))))];
        // the schema's order; an element of another namespace (w14) after them, a tracked change last of all
        int Rank(string name)
        {
            int rank = name.StartsWith(prefix, StringComparison.Ordinal) ? Array.IndexOf(DocxParagraphFormatter.RunPropertyOrder, name.Substring(prefix.Length)) : -1;
            return name == prefix + "rPrChange" ? int.MaxValue : rank >= 0 ? rank : name == prefix + "ins" || name == prefix + "del" || name == prefix + "moveFrom" || name == prefix + "moveTo" ? -1 : int.MaxValue - 1;
        }
        return string.Concat(Elements(under).Where(element => added.All(other => other.Name != element.Name)).Concat(added).OrderBy(element => Rank(element.Name)).Select(element => element.Xml));
    }

    /// <summary>The elements of a w:rPr's inside, by their names as written (<c>w:b</c>).</summary>
    private static List<(string Name, string Xml)> Elements(string properties)
    {
        var found = new List<(string, string)>();
        if (properties.Length == 0) return found;
        string wrapped = "<r>" + properties + "</r>";
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(wrapped);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            found.Add((tags[child].Name, wrapped.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start)));
        return found;
    }
}
