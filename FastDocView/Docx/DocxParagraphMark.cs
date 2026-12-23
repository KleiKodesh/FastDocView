using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The look of a paragraph's mark (<c>w:pPr/w:rPr</c>, ECMA-376 Part 1 §17.3.1.29): the height of an empty line, a list label's look,
/// and what is typed into an empty paragraph. The mark is a character to Word: a range that goes on past the paragraph
/// formats it with the text, as one over all of a single paragraph's text or on to the document's end (<see cref="DocxParagraphFormatRange.ToDocumentEnd"/>) does; Enter gives the new one the look of the place (measured: docs/EDIT-FIDELITY.md, "Paragraph marks").
/// </summary>
internal static class DocxParagraphMark
{
    /// <summary>A mark's revisions (CT_ParaRPr): not its look. The first four come before the look, the change after it.</summary>
    internal static bool IsRevision(string localName) => localName is "ins" or "del" or "moveFrom" or "moveTo" or "rPrChange";

    /// <summary>Whether a range inside one paragraph takes its mark too: when it is all of the paragraph, as in Word; Word's Grow Font leaves it.</summary>
    public static bool IsTakenBy(string paragraphXml, int from, int to, DocxRunFormat format) =>
        format.GrowSteps is null && from == 0 && to > 0 && to != int.MaxValue && IsAllUpTo(paragraphXml, to);

    /// <summary>
    /// Whether the text up to <paramref name="to"/> is all there is in the paragraph. Content the offsets do not count (a link that holds a field, a tracked change, a note's
    /// mark, a picture) before the first or after the last character may be outside the range, its offset cannot say: then not.
    /// </summary>
    private static bool IsAllUpTo(string paragraphXml, int to)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return to == 0;
        int length = 0, first = -1, last = -1;
        foreach (DocxRunEditor.RunRead run in DocxRunEditor.ReadRuns(paragraphXml, tags, keepsCodes: true))
        {
            // a field's marks and code, a tracked deletion's run: formatted with the range
            if (run.Text.Length == 0 && run.Code == DocxRunEditor.RunCode.None) continue;
            length += run.Text.Length;
            if (first < 0) first = run.Start;
            last = run.Start;
        }
        if (to != length) return false;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if ((tags[child].Start > last || tags[DocxEditXmlTags.CloseOf(tags, child)].End <= first) && tags[child].LocalName != "pPr" && !DocxParagraphEditor.HoldsNothing(tags, child)) return false;
        return true;
    }

    /// <summary>The run properties text typed into the empty paragraph gets (a whole w:rPr); "" for none.</summary>
    public static string LookOf(string paragraphXml, List<DocxEditXmlTag> tags)
    {
        if (PropertiesOf(tags) is not (>= 0 and int pPr)) return "";
        string prefix = tags[0].Prefix;
        string look = Parts(paragraphXml, tags, pPr).look;
        return look.Length == 0 ? "" : $"<{prefix}rPr>{look}</{prefix}rPr>";
    }

    /// <summary>The same of a whole w:pPr ("" for none); null for none.</summary>
    public static string? LookOf(string properties)
    {
        if (properties.Length == 0) return null;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(properties);
        string look = Parts(properties, tags, 0).look;
        return look.Length == 0 ? null : $"<{tags[0].Prefix}rPr>{look}</{tags[0].Prefix}rPr>";
    }

    /// <summary>
    /// The paragraph with its mark formatted. <paramref name="tags"/>: read from the paragraph before its runs changed - what is up
    /// to the end of its properties must be as it was then.
    /// </summary>
    public static string WithFormat(string paragraphXml, List<DocxEditXmlTag> tags, DocxParagraphFormatter.RunLooks looks)
    {
        string prefix = tags[0].Prefix;
        int pPr = PropertiesOf(tags);
        if (pPr < 0)
        {
            string made = looks.Formatted(prefix, "");
            if (made.Length == 0) return paragraphXml;
            string properties = $"<{prefix}pPr>{made}</{prefix}pPr>";
            if (tags[0].Kind != DocxEditXmlTagKind.Empty) return paragraphXml.Insert(tags[0].End, properties);
            int slash = paragraphXml.LastIndexOf('/', tags[0].End - 1);
            return paragraphXml.Substring(0, slash).TrimEnd() + ">" + properties + $"</{tags[0].Name}>" + paragraphXml.Substring(tags[0].End);
        }
        (string before, string look, string after, _, _) = Parts(paragraphXml, tags, pPr);
        string formatted = looks.Formatted(prefix, look);      // a whole w:rPr
        if (formatted.Length > 0) formatted = formatted.Substring(prefix.Length + 5, formatted.Length - 2 * prefix.Length - 11);
        return string.Equals(formatted, look, StringComparison.Ordinal) ? paragraphXml : Put(paragraphXml, tags, pPr, before + formatted + after);
    }

    /// <summary>
    /// The <paramref name="properties"/> (a whole w:pPr, "" for none) for a new mark with the look <paramref name="runProperties"/> (a
    /// whole w:rPr, null for none) and none of the old mark's revisions; "" when nothing is left.
    /// </summary>
    public static string SetLook(string properties, string prefix, string? runProperties)
    {
        string look = "";
        if (runProperties is not null)
        {
            List<DocxEditXmlTag> own = DocxEditXmlTags.Read(runProperties);
            var kept = new StringBuilder();
            if (own[0].Kind != DocxEditXmlTagKind.Empty)
                foreach (int child in DocxEditXmlTags.ChildrenOf(own, 0))
                    if (!IsRevision(own[child].LocalName) || own[child].Prefix != prefix)
                        kept.Append(runProperties, own[child].Start, own[DocxEditXmlTags.CloseOf(own, child)].End - own[child].Start);
            look = kept.ToString();
        }
        if (properties.Length == 0) return look.Length == 0 ? "" : $"<{prefix}pPr><{prefix}rPr>{look}</{prefix}rPr></{prefix}pPr>";
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(properties);
        (_, _, _, bool hasOthers, bool hasMark) = Parts(properties, tags, 0);
        if (!hasMark && look.Length == 0) return properties;
        return !hasOthers && look.Length == 0 ? "" : Put(properties, tags, 0, look);
    }

    /// <summary>The <paramref name="properties"/> (a whole w:pPr, "" for none) without the mark's revisions: a new paragraph made like another is nobody's change.</summary>
    public static string WithoutRevisions(string properties, string prefix) => SetLook(properties, prefix, LookOf(properties));

    /// <summary>
    /// The paragraph <paramref name="xml"/> with the mark of <paramref name="lastXml"/>, the last paragraph joined into it, in place of its own: the mark between
    /// them is the one that goes, the last one's stays, with its look and its authors' changes. The paragraph's own properties stay, without the tracked change of them, as
    /// Word leaves them (docs/EDIT-FIDELITY.md, "Paragraph marks").
    /// </summary>
    public static string WithMarkOf(string xml, string lastXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml), lastTags = DocxEditXmlTags.Read(lastXml);
        int pPr = PropertiesOf(tags), lastPPr = PropertiesOf(lastTags);
        string mark = lastPPr < 0 ? "" : InnerMark(lastXml, lastTags, lastPPr);
        if (pPr < 0)
        {
            if (mark.Length == 0) return xml;
            string prefix = tags[0].Prefix, made = $"<{prefix}pPr><{prefix}rPr>{mark}</{prefix}rPr></{prefix}pPr>";
            return tags[0].Kind != DocxEditXmlTagKind.Empty ? xml.Insert(tags[0].End, made)
                : xml.Substring(0, xml.LastIndexOf('/', tags[0].End - 1)).TrimEnd() + ">" + made + $"</{tags[0].Name}>" + xml.Substring(tags[0].End);
        }
        int end = tags[DocxEditXmlTags.CloseOf(tags, pPr)].End;
        string properties = xml.Substring(tags[pPr].Start, end - tags[pPr].Start), kept = WithoutChange(properties);
        if (kept.Length > 0)
        {
            List<DocxEditXmlTag> own = DocxEditXmlTags.Read(kept);
            if (!string.Equals(InnerMark(kept, own, 0), mark, StringComparison.Ordinal))
                kept = mark.Length == 0 && !Parts(kept, own, 0).hasOthers ? "" : Put(kept, own, 0, mark);
        }
        else if (mark.Length > 0) kept = $"<{tags[0].Prefix}pPr><{tags[0].Prefix}rPr>{mark}</{tags[0].Prefix}rPr></{tags[0].Prefix}pPr>";
        return string.Equals(kept, properties, StringComparison.Ordinal) ? xml : xml.Substring(0, tags[pPr].Start) + kept + xml.Substring(end);
    }

    /// <summary>What the mark's w:rPr of the w:pPr tags[<paramref name="pPr"/>] holds; "" for none.</summary>
    private static string InnerMark(string xml, List<DocxEditXmlTag> tags, int pPr)
    {
        int mark = MarkOf(tags, pPr);
        return mark < 0 || tags[mark].Kind == DocxEditXmlTagKind.Empty ? "" : xml.Substring(tags[mark].End, tags[DocxEditXmlTags.CloseOf(tags, mark)].Start - tags[mark].End);
    }

    /// <summary>The <paramref name="properties"/> (a whole w:pPr) without the tracked change of them; "" when nothing is left.</summary>
    public static string WithoutChange(string properties)
    {
        if (!properties.Contains("pPrChange", StringComparison.Ordinal)) return properties;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(properties);
        List<int> children = tags[0].Kind == DocxEditXmlTagKind.Empty ? [] : DocxEditXmlTags.ChildrenOf(tags, 0).ToList();
        int change = children.FindIndex(child => tags[child].LocalName == "pPrChange" && tags[child].Prefix == tags[0].Prefix);
        if (change < 0) return properties;
        return children.Count == 1 ? "" : properties.Remove(tags[children[change]].Start, tags[DocxEditXmlTags.CloseOf(tags, children[change])].End - tags[children[change]].Start);
    }

    /// <summary>The tag of the paragraph's w:pPr, -1 for none.</summary>
    private static int PropertiesOf(List<DocxEditXmlTag> tags)
    {
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return -1;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (tags[child].LocalName == "pPr" && tags[child].Prefix == tags[0].Prefix) return child;
        return -1;
    }

    private static int MarkOf(List<DocxEditXmlTag> tags, int pPr)
    {
        if (tags[pPr].Kind == DocxEditXmlTagKind.Empty) return -1;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, pPr))
            if (tags[child].LocalName == "rPr" && tags[child].Prefix == tags[pPr].Prefix) return child;
        return -1;
    }

    /// <summary>What the mark's w:rPr holds: the revisions before the look, the look, the change after it; whether the w:pPr holds more than the mark.</summary>
    private static (string before, string look, string after, bool hasOthers, bool hasMark) Parts(string xml, List<DocxEditXmlTag> tags, int pPr)
    {
        if (tags[pPr].Kind == DocxEditXmlTagKind.Empty) return ("", "", "", false, false);
        int mark = MarkOf(tags, pPr);
        bool hasOthers = false;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, pPr)) hasOthers |= child != mark;
        if (mark < 0 || tags[mark].Kind == DocxEditXmlTagKind.Empty) return ("", "", "", hasOthers, mark >= 0);
        string before = "", after = "";
        var look = new StringBuilder();
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, mark))
        {
            string element = xml.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
            if (!IsRevision(tags[child].LocalName) || tags[child].Prefix != tags[mark].Prefix) look.Append(element);
            else if (tags[child].LocalName == "rPrChange") after += element;
            else before += element;
        }
        return (before, look.ToString(), after, hasOthers, true);
    }

    /// <summary>The w:pPr tags[<paramref name="pPr"/>] with the mark's w:rPr holding <paramref name="inner"/> ("" takes it away): before w:sectPr and w:pPrChange (CT_PPr's order).</summary>
    private static string Put(string xml, List<DocxEditXmlTag> tags, int pPr, string inner)
    {
        string prefix = tags[pPr].Prefix;
        string element = inner.Length == 0 ? "" : $"<{prefix}rPr>{inner}</{prefix}rPr>";
        if (tags[pPr].Kind == DocxEditXmlTagKind.Empty)
            return xml.Substring(0, tags[pPr].Start) + $"<{prefix}pPr>{element}</{prefix}pPr>" + xml.Substring(tags[pPr].End);
        int mark = MarkOf(tags, pPr);
        if (mark >= 0) return xml.Substring(0, tags[mark].Start) + element + xml.Substring(tags[DocxEditXmlTags.CloseOf(tags, mark)].End);
        int at = tags[DocxEditXmlTags.CloseOf(tags, pPr)].Start;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, pPr))
            if (tags[child].Prefix == prefix && tags[child].LocalName is ("sectPr" or "pPrChange")) { at = tags[child].Start; break; }
        return xml.Insert(at, element);
    }
}
