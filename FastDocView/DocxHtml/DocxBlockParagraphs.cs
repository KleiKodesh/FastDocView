using System.Xml.Linq;

namespace FastDocView.DocxHtml;

/// <summary>The paragraphs of a body block or a header's block, as <see cref="Docx.DocxBodyBlockScanner"/> numbers them.</summary>
internal static class DocxBlockParagraphs
{
    /// <summary>
    /// The block's paragraphs in document order: those in cells and content controls, not those in text boxes or in an mc:Fallback beside its
    /// mc:Choice. <c>IsMergedAway</c>: in a cell merged away (w:vMerge without "restart"), out of its list's count.
    /// </summary>
    public static IEnumerable<(XElement Paragraph, bool IsMergedAway)> In(XElement block)
    {
        XNamespace w = DocxStyleCascade.W;
        XElement? mergedAway = null;
        for (XElement? at = block; at is not null;)
        {
            bool entered = false;
            if (at.Name == w + "p") yield return (at, mergedAway is not null);
            else if (at.Name != w + "txbxContent" && !(at.Name.LocalName == "Fallback" && at.ElementsBeforeSelf().Any(before => before.Name.LocalName == "Choice")))
            {
                if (mergedAway is null && at.Name == w + "tc" && at.Element(w + "tcPr")?.Element(w + "vMerge") is { } merge && ((string?)merge.Attribute(w + "val") ?? "continue") == "continue")
                    mergedAway = at;
                if (at.Elements().FirstOrDefault() is { } child) { at = child; entered = true; }
            }
            while (!entered)
            {
                if (at == mergedAway) mergedAway = null;
                if (at == block) yield break;
                if (at!.ElementsAfterSelf().FirstOrDefault() is { } next) { at = next; break; }
                at = at.Parent!;
            }
        }
    }
}
