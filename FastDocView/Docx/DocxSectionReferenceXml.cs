using System.Text;

namespace FastDocView.Docx;

/// <summary>Reads and writes a section's header and footer references and its w:titlePg inside the block holding its w:sectPr (text edits, any prefix).</summary>
internal static class DocxSectionReferenceXml
{
    public const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly string[] Types = ["default", "first", "even"];

    /// <summary>The children of CT_SectPr after w:titlePg (ECMA-376 Part 1 17.6.17).</summary>
    private static readonly string[] AfterTitlePage = ["textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"];

    /// <summary>The section's own references (null: it has none of that kind) and w:titlePg; null when the block holds no w:sectPr.</summary>
    public static (string?[] References, bool HasTitlePage)? Read(string blockXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        int section = SectionOf(tags);
        if (section < 0) return null;
        var references = new string?[DocxSectionReferences.Slots];
        bool hasTitlePage = false;
        if (tags[section].Kind == DocxEditXmlTagKind.Open)
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
            {
                if (SlotOf(blockXml, tags[child]) is >= 0 and int slot) references[slot] = Attribute(blockXml, tags[child], "id") ?? "";
                else if (tags[child].LocalName == "titlePg") hasTitlePage = Attribute(blockXml, tags[child], "val") is not { } value || DocxOnOff.IsOn(value);
            }
        return (references, hasTitlePage);
    }

    /// <summary>
    /// The block with the section's references and w:titlePg as given: only what differs is taken out or put in. References come first in a w:sectPr,
    /// in any order (17.6.17); a new one goes after those there.
    /// </summary>
    /// <param name="relationshipPrefix">The prefix the document's root gives the relationships' namespace; null: the new element declares its own.</param>
    public static string With(string blockXml, string?[] references, bool hasTitlePage, string? relationshipPrefix)
    {
        (string?[] had, bool hadTitlePage) = Read(blockXml) ?? throw new DocxEditRefusedException("The block holds no section properties.");
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        DocxEditXmlTag sectPr = tags[SectionOf(tags)];
        if (sectPr.Kind == DocxEditXmlTagKind.Empty)
        {
            int slash = blockXml.LastIndexOf('/', sectPr.End - 1);
            blockXml = blockXml.Substring(0, slash) + ">" + $"</{sectPr.Name}>" + blockXml.Substring(sectPr.End);
            tags = DocxEditXmlTags.Read(blockXml);
        }
        int section = SectionOf(tags), referencesEnd = tags[section].End, titleAt = tags[DocxEditXmlTags.CloseOf(tags, section)].Start;
        bool isTitleAtSet = false;
        var changes = new List<(int Start, int End, string Text)>();
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
        {
            int end = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
            int slot = SlotOf(blockXml, tags[child]);
            if (tags[child].LocalName is "headerReference" or "footerReference") referencesEnd = end;
            if (slot >= 0 && had[slot] != references[slot] || tags[child].LocalName == "titlePg" && hadTitlePage != hasTitlePage) changes.Add((tags[child].Start, end, ""));
            if (!isTitleAtSet && AfterTitlePage.Contains(tags[child].LocalName)) { titleAt = tags[child].Start; isTitleAtSet = true; }
        }
        string p = sectPr.Prefix;
        var added = new StringBuilder();
        for (int slot = 0; slot < references.Length; slot++)
            if (references[slot] is { } id && id != had[slot])
                added.Append($"<{p}{(slot < 3 ? "headerReference" : "footerReference")} {p}type=\"{Types[slot % 3]}\" {(relationshipPrefix is null ? $"xmlns:r=\"{RelationshipNamespace}\" r" : relationshipPrefix)}:id=\"{DocxEditXmlText.EscapeAttribute(id)}\"/>");
        if (hasTitlePage && !hadTitlePage) changes.Add((titleAt, titleAt, $"<{p}titlePg/>"));
        if (added.Length > 0) changes.Add((referencesEnd, referencesEnd, added.ToString()));
        var result = new StringBuilder(blockXml);
        foreach ((int start, int end, string text) in changes.OrderByDescending(change => change.Start).ThenByDescending(change => change.End)) result.Remove(start, end - start).Insert(start, text);
        return result.ToString();
    }

    /// <summary>A w:sectPr's XML without its references and w:titlePg: two sections that differ only there compare equal.</summary>
    public static string Without(string sectPrXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(sectPrXml);
        int section = SectionOf(tags);
        if (section < 0 || tags[section].Kind == DocxEditXmlTagKind.Empty) return sectPrXml;
        var result = new StringBuilder(sectPrXml);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section).AsEnumerable().Reverse())
            if (tags[child].LocalName is "headerReference" or "footerReference" or "titlePg")
                result.Remove(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
        string close = $"></{tags[section].Name}>", rest = result.ToString();
        return rest.EndsWith(close, StringComparison.Ordinal) && rest.IndexOf('>') == rest.Length - close.Length ? rest.Substring(0, rest.Length - close.Length) + "/>" : rest;
    }

    /// <summary>The prefix a root's start tag gives the relationships' namespace; null: none.</summary>
    public static string? RelationshipPrefix(string rootOpenTag) =>
        DocxPartElements.Tag.Of(rootOpenTag).Namespaces().Where(one => one.Uri == RelationshipNamespace && one.Prefix.Length > 0).Select(one => one.Prefix).FirstOrDefault();

    private static int SectionOf(List<DocxEditXmlTag> tags) => tags.FindIndex(tag => tag.LocalName == "sectPr" && tag.Kind != DocxEditXmlTagKind.Close);

    /// <summary>A reference's slot; -1 for another element and for a type Word does not know (the index leaves it out too).</summary>
    private static int SlotOf(string xml, DocxEditXmlTag tag)
    {
        if (tag.LocalName is not ("headerReference" or "footerReference")) return -1;
        int type = Array.IndexOf(Types, Attribute(xml, tag, "type"));
        return type < 0 ? -1 : type + (tag.LocalName == "footerReference" ? 3 : 0);
    }

    private static string? Attribute(string xml, DocxEditXmlTag tag, string localName) =>
        DocxPartElements.Tag.Of(xml.Substring(tag.Start, tag.End - tag.Start)).Attribute(localName) is { } value ? System.Net.WebUtility.HtmlDecode(value) : null;
}
