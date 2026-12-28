using System.Xml.Linq;

namespace FastDocView.DocxHtml;

/// <summary>The paragraphs of a body block or a header's block, as <see cref="Docx.DocxBodyBlockScanner"/> numbers them.</summary>
internal static class DocxBlockParagraphs
{
    /// <summary>Which of a table's or a content control's paragraphs holds <paramref name="node"/> (one in a text box: the paragraph the box is in); null: the block is a paragraph, or none does.</summary>
    public static int? Of(XElement block, XElement? node)
    {
        if (node is null || block.Name == DocxStyleCascade.W + "p") return null;
        var around = new HashSet<XElement>(node.AncestorsAndSelf());
        int at = 0;
        foreach ((XElement paragraph, _) in In(block))
        {
            if (around.Contains(paragraph)) return at;
            at++;
        }
        return null;
    }

    /// <summary>Which paragraph the bookmark starts in; one that starts between paragraphs is the next one's.</summary>
    public static int? OfBookmark(XElement block, string name)
    {
        if (block.Name == DocxStyleCascade.W + "p" || block.Descendants(DocxStyleCascade.W + "bookmarkStart").FirstOrDefault(one => (string?)one.Attribute(DocxStyleCascade.W + "name") == name) is not { } start) return null;
        if (Of(block, start) is { } inside) return inside;
        int at = 0;
        foreach ((XElement paragraph, _) in In(block))
        {
            if (paragraph.IsAfter(start)) return at;
            at++;
        }
        return null;
    }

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
