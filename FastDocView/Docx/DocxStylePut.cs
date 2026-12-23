using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// A paragraph style put on paragraphs as LibreOffice does it (sw/source/core/edit/edfcol.cxx SwEditShell::SetTextFormatColl; docs/EDIT-FIDELITY.md, "Paragraph styles"), each by itself:
/// <list type="bullet">
/// <item>its direct properties go but the list, a page break before it and the writing direction (docfmt.cxx lcl_RstAttr); its mark's look with them (RES_PARATR_LIST_AUTOFMT is not among those saved);</item>
/// <item>the list goes too when the style names one of its own and is another than the paragraph had (docst.cxx SwDocShell::ApplyStyles, bResetListAttrs; docfmt.cxx
/// lcl_SetTextFormatColl: the same list takes the style's level, which the style then gives);</item>
/// <item>of its text's direct look what spans exactly all of the paragraph goes, highlight and language too; a part's look and a character style stay (RstTextAttrs with
/// bExactRange, txtedt.cxx SwTextNode::RstTextAttr). LibreOffice holds each stretch of one look as one attribute (RES_TXTATR_AUTOFMT), so that is a look all of the text has alike.</item>
/// </list>
/// </summary>
internal sealed class DocxStylePut(string? styleId, bool hasList, string? defaultStyleId)
{
    /// <summary>Of a w:pPr: what the style takes the place of not. The section's end, a frame, the tracked change and a table's conditions are not the paragraph's look.</summary>
    private static readonly HashSet<string> Kept = new(StringComparer.Ordinal) { "bidi", "textDirection", "sectPr", "framePr", "pPrChange", "cnfStyle", "divId" };
    /// <summary>Of a w:rPr: a character style, which script's font the run takes (no attribute in LibreOffice, whose text says it itself), its revisions, a style separator's mark.</summary>
    private static bool IsNoLook(string localName) => localName is "rStyle" or "rtl" or "cs" or "oMath" or "specVanish" || DocxParagraphMark.IsRevision(localName);

    private readonly DocxParagraphShapeMemo _memo = new(xml => (Put(xml, styleId, hasList, defaultStyleId), 0));

    /// <summary>The paragraph with the style; paragraphs of one shape are made once.</summary>
    public string Apply(string paragraphXml) => _memo.Apply(paragraphXml).xml;

    private static string Put(string xml, string? styleId, bool hasList, string? defaultStyleId)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return DocxParagraphFormatter.SetStyle(xml, styleId);
        bool isListGone = hasList && (DocxParagraphStyles.StyleIdOf(xml) ?? defaultStyleId) != (styleId ?? defaultStyleId);
        var made = new StringBuilder(xml.Length);
        int copied = 0;
        void Replace(int tag, string with)
        {
            made.Append(xml, copied, tags[tag].Start - copied).Append(with);
            copied = tags[DocxEditXmlTags.CloseOf(tags, tag)].End;
        }
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != "pPr" || tags[child].Prefix != tags[0].Prefix) continue;
            Replace(child, ParagraphProperties(xml, tags, child, isListGone));
            break;
        }
        List<(int Run, int Properties)> runs = RunsOf(tags);
        if (IsOneLook(xml, tags, runs))
            foreach ((int run, int properties) in runs)
                if (properties >= 0) Replace(properties, WithoutLook(xml, tags, properties, IsNoteMark(tags, run)));
        return DocxParagraphFormatter.SetStyle(made.Append(xml, copied, xml.Length - copied).ToString(), styleId);
    }

    /// <summary>The paragraph's own runs (a link's, a tracked change's, a content control's too; not a text box's): the run's tag and its w:rPr's, -1 for none.</summary>
    private static List<(int Run, int Properties)> RunsOf(List<DocxEditXmlTag> tags)
    {
        var runs = new List<(int, int)>();
        string prefix = tags[0].Prefix;
        for (int i = 1; i < tags.Count; i++)
        {
            if (tags[i].LocalName != "r" || tags[i].Prefix != prefix || tags[i].Kind != DocxEditXmlTagKind.Open) continue;
            int properties = -1;
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, i)) if (tags[child].LocalName == "rPr" && tags[child].Prefix == prefix) { properties = child; break; }
            runs.Add((i, properties));
            i = DocxEditXmlTags.CloseOf(tags, i);
        }
        return runs;
    }

    /// <summary>Whether all runs with something in them have the same direct look (its properties in any order); a paragraph with nothing in it: yes.</summary>
    private static bool IsOneLook(string xml, List<DocxEditXmlTag> tags, List<(int Run, int Properties)> runs)
    {
        string? look = null;
        foreach ((int run, int properties) in runs)
        {
            if (!HasLength(tags, run)) continue;
            bool isNote = IsNoteMark(tags, run);
            string own = properties < 0 || tags[properties].Kind == DocxEditXmlTagKind.Empty ? ""
                : string.Concat(DocxEditXmlTags.ChildrenOf(tags, properties).Where(child => !IsNoLook(tags[child].LocalName) && !(isNote && tags[child].LocalName == "vertAlign")).Select(child => Whole(xml, tags, child)).OrderBy(one => one, StringComparer.Ordinal));
            if (look is not null && look != own) return false;
            look = own;
        }
        return true;
    }

    /// <summary>A note's mark in the text: that it is raised is of the mark, no attribute of the text (LibreOffice draws it so whatever the text's look: the notes' own character style, sw/source/core/text/txtftn.cxx SwFootnoteSave).</summary>
    private static bool IsNoteMark(List<DocxEditXmlTag> tags, int run) => DocxEditXmlTags.ChildrenOf(tags, run).Any(child => tags[child].LocalName is "footnoteReference" or "endnoteReference");

    /// <summary>Whether the run is any character to LibreOffice: text, a tab, a break, a note's mark, a picture; not a field's marks and code.</summary>
    private static bool HasLength(List<DocxEditXmlTag> tags, int run)
    {
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, run))
        {
            if (tags[child].LocalName is "rPr" or "lastRenderedPageBreak" or "fldChar" or "instrText" or "delInstrText") continue;
            if (tags[child].LocalName is not ("t" or "delText")) return true;
            if (tags[child].Kind != DocxEditXmlTagKind.Empty && tags[DocxEditXmlTags.CloseOf(tags, child)].Start > tags[child].End) return true;
        }
        return false;
    }

    private static string ParagraphProperties(string xml, List<DocxEditXmlTag> tags, int pPr, bool isListGone)
    {
        if (tags[pPr].Kind == DocxEditXmlTagKind.Empty) return "";
        var kept = new StringBuilder();
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, pPr))
        {
            string name = tags[child].LocalName;
            if (tags[child].Prefix == tags[pPr].Prefix && name == "rPr") kept.Append(WithoutLook(xml, tags, child));
            else if (tags[child].Prefix != tags[pPr].Prefix || Kept.Contains(name) || name == "pageBreakBefore" && IsOn(xml, tags, child) || name == "numPr" && !isListGone && !IsNoList(xml, tags, child))
                kept.Append(Whole(xml, tags, child));
        }
        return kept.Length == 0 ? "" : $"<{tags[pPr].Name}>{kept}</{tags[pPr].Name}>";
    }

    /// <summary>"No list" said by the paragraph itself (w:numId 0): not saved (lcl_RstAttr saves a RES_PARATR_NUMRULE that names a list alone), so the style's list shows.</summary>
    private static bool IsNoList(string xml, List<DocxEditXmlTag> tags, int numPr) =>
        tags[numPr].Kind == DocxEditXmlTagKind.Open && DocxEditXmlTags.ChildrenOf(tags, numPr).Any(child => tags[child].LocalName == "numId" && ValueOf(xml, tags, child) == "0");

    /// <summary>A break written as off (w:val 0) is none: not saved either.</summary>
    internal static bool IsOn(string xml, List<DocxEditXmlTag> tags, int tag) => ValueOf(xml, tags, tag) is not { } value || DocxOnOff.IsOn(value);

    private static string? ValueOf(string xml, List<DocxEditXmlTag> tags, int tag) => DocxParagraphPropertyXml.Attribute(Whole(xml, tags, tag), tags[tag].Prefix + "val");
    private static string Whole(string xml, List<DocxEditXmlTag> tags, int tag) => xml.Substring(tags[tag].Start, tags[DocxEditXmlTags.CloseOf(tags, tag)].End - tags[tag].Start);

    /// <summary>The w:rPr tags[<paramref name="properties"/>] without its direct look; "" when nothing is left. A mark that separates two styles in one line (w:specVanish) stays hidden.</summary>
    private static string WithoutLook(string xml, List<DocxEditXmlTag> tags, int properties, bool isNote = false)
    {
        if (tags[properties].Kind == DocxEditXmlTagKind.Empty) return "";
        List<int> children = DocxEditXmlTags.ChildrenOf(tags, properties);
        bool isSeparator = children.Any(child => tags[child].LocalName == "specVanish");
        string kept = string.Concat(children.Where(child => IsNoLook(tags[child].LocalName) || isNote && tags[child].LocalName == "vertAlign" || isSeparator && tags[child].LocalName == "vanish").Select(child => Whole(xml, tags, child)));
        return kept.Length == 0 ? "" : $"<{tags[properties].Name}>{kept}</{tags[properties].Name}>";
    }
}
