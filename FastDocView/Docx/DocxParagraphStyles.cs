using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>Paragraph styles in a paragraph's XML beyond setting the style's id (<see cref="DocxParagraphFormatter.SetStyle"/>).</summary>
internal static class DocxParagraphStyles
{
    /// <summary>What a paragraph keeps when it is begun anew in another style: its section's end (structure), its writing direction (its mark's w:ins / w:del too, below).</summary>
    private static bool IsKeptByNew(string localName) => localName is "sectPr" or "bidi";

    private static readonly Regex Value = new(@"[\s:]val\s*=\s*([""'])(.*?)\1", RegexOptions.CultureInvariant);

    /// <summary>The w:rStyle among a run's properties (inner XML), null for none.</summary>
    public static string? CharacterStyleIdOf(string runProperties, string prefix)
    {
        int at = runProperties.IndexOf($"<{prefix}rStyle", StringComparison.Ordinal);
        return at >= 0 && Value.Match(runProperties, at, runProperties.IndexOf('>', at) - at) is { Success: true } value ? DocxEditXmlText.Unescape(value.Groups[2].Value) : null;
    }

    /// <summary>The paragraph's own w:pStyle, null for none.</summary>
    public static string? StyleIdOf(string paragraphXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return null;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != "pPr" || tags[child].Prefix != tags[0].Prefix) continue;
            if (tags[child].Kind == DocxEditXmlTagKind.Empty) return null;
            foreach (int property in DocxEditXmlTags.ChildrenOf(tags, child))
                if (tags[property].LocalName == "pStyle"
                    && Value.Match(paragraphXml, tags[property].Start, tags[property].End - tags[property].Start) is { Success: true } value)
                    return DocxEditXmlText.Unescape(value.Groups[2].Value);
        }
        return null;
    }

    /// <summary>
    /// The empty paragraph begun anew in style <paramref name="styleId"/> (null: the default one): no direct properties but those
    /// <see cref="IsKeptByNew"/>, no look of its mark or its empty runs. That the mark is inserted or deleted (tracked) stays, as in Word.
    /// </summary>
    public static string AsNewWithStyle(string paragraphXml, string? styleId)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return DocxParagraphFormatter.SetStyle(paragraphXml, styleId);
        string prefix = tags[0].Prefix;
        string XmlOf(int tag) => paragraphXml.Substring(tags[tag].Start, tags[DocxEditXmlTags.CloseOf(tags, tag)].End - tags[tag].Start);
        var made = new StringBuilder(paragraphXml.Substring(0, tags[0].End));
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            int end = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
            if (tags[child].Prefix == prefix && tags[child].LocalName == "pPr")
            {
                var kept = new StringBuilder();
                if (tags[child].Kind != DocxEditXmlTagKind.Empty)
                    foreach (int property in DocxEditXmlTags.ChildrenOf(tags, child))
                    {
                        if (tags[property].Prefix != prefix) continue;
                        if (IsKeptByNew(tags[property].LocalName)) kept.Append(XmlOf(property));
                        else if (tags[property].LocalName == "rPr" && tags[property].Kind != DocxEditXmlTagKind.Empty)
                        {
                            string revisions = string.Concat(DocxEditXmlTags.ChildrenOf(tags, property)
                                .Where(own => tags[own].Prefix == prefix && tags[own].LocalName != "rPrChange" && DocxParagraphMark.IsRevision(tags[own].LocalName)).Select(XmlOf));
                            if (revisions.Length > 0) kept.Append($"<{prefix}rPr>{revisions}</{prefix}rPr>");
                        }
                    }
                if (kept.Length > 0) made.Append($"<{prefix}pPr>").Append(kept).Append($"</{prefix}pPr>");
            }
            else if (tags[child].Prefix == prefix && tags[child].LocalName == "r") made.Append($"<{prefix}r></{prefix}r>");
            else made.Append(paragraphXml, tags[child].Start, end - tags[child].Start);
        }
        return DocxParagraphFormatter.SetStyle(made.Append($"</{tags[0].Name}>").ToString(), styleId);
    }
}
