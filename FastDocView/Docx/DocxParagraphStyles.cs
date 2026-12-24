using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>Paragraph styles in a paragraph's XML beyond setting the style's id (<see cref="DocxParagraphFormatter.SetStyle"/>).</summary>
internal static class DocxParagraphStyles
{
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
}
