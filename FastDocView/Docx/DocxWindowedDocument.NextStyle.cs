using FastDocView.DocxHtml;

namespace FastDocView.Docx;

public sealed partial class DocxWindowedDocument
{
    /// <summary>
    /// What a split at the end of a paragraph (an empty one too) puts after it, when its style names another for what follows (w:next, ECMA-376 Part 1 §17.7.4.10: a heading's text):
    /// the new empty paragraph gets that style and keeps the direct properties and the look of the one before, as in LibreOffice (sw/source/core/txtnode/ndtxt.cxx
    /// SwTextNode::MakeNewTextNode, ChgFormatColl(pNextColl)), but those that stay with the first half at every split (<see cref="DocxParagraphEditor.Split"/>) and an outline
    /// paragraph's own list. Word drops them all. Enter, and each line of a plain paste; a rich paste's paragraphs bring their styles.
    /// </summary>
    /// <param name="rest">The new paragraph, holding nothing yet, with the style of the one before.</param>
    private string WithNextStyleLocked(string rest)
    {
        string? styleId = DocxParagraphStyles.StyleIdOf(rest) ?? _styles.DefaultParagraphStyleId;
        if (styleId is null || _styles.StyleTypeOf(styleId) != "paragraph") return rest;
        // the chain's last is the style itself; the ones it is based on do not hand their next style down
        string? next = (string?)_styles.ChainOf(styleId).Last().Style.Element(DocxStyleCascade.W + "next")?.Attribute(DocxStyleCascade.W + "val");
        if (next is null || next == styleId || _styles.StyleTypeOf(next) != "paragraph") return rest;
        // an outline paragraph (SwTextNode::IsOutline: an outline level): its own list goes (bClearHardSetNumRuleWhenFormatCollChanges, #i75353#), one it says it has not (0) stays
        string prefix = DocxParagraphPropertyXml.PrefixOf(rest);
        int outline = int.TryParse(DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(rest, "outlineLvl"), prefix + "val"), out int own) ? own : _styles.ResolveParagraphStyle(styleId).OutlineLevel;
        int list = DocxParagraphPropertyXml.DirectNumbering(rest, prefix).NumId;
        // (a level alone stays when the next style is an outline one too: SplitContentNode, parentIsOutline && !IsOutline())
        if (outline is >= 0 and <= 8 && (list > 0 || list < 0 && _styles.ResolveParagraphStyle(next).OutlineLevel is not (>= 0 and <= 8))) rest = DocxParagraphPropertyXml.SetChild(rest, "numPr", null);
        return DocxParagraphFormatter.SetStyle(rest, next == _styles.DefaultParagraphStyleId ? null : next);
    }
}
