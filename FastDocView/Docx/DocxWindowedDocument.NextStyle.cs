using FastDocView.DocxHtml;

namespace FastDocView.Docx;

public sealed partial class DocxWindowedDocument
{
    /// <summary>
    /// What a split at the end of a paragraph (an empty one too) puts after it, when its style names another for what follows (w:next, ECMA-376 Part 1 §17.7.4.10: a heading's text):
    /// the new empty paragraph gets that style and keeps the direct properties and the look of the one before, as in LibreOffice (sw/source/core/txtnode/ndtxt.cxx
    /// SwTextNode::MakeNewTextNode, ChgFormatColl(pNextColl)), but those that stay with the first half at every split (<see cref="DocxParagraphEditor.Split"/>) and an outline
    /// paragraph's own list. Word drops them all. Enter, and each line of a plain paste, in the body, a header or a note
    /// (SwTextNode::SplitContentNode does not ask where the paragraph is); a rich paste's paragraphs bring their styles.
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

    /// <summary>Enter with a look chosen at the caret, in a paragraph or a cell (of a table its row is read).</summary>
    private DocxEditOutcome EnterLocked(DocxLiveBody live, int blockIndex, DocxParagraphEnter enter)
    {
        enter.Format.Validate();
        string[] lines = ["", ""];
        void Look(List<string> made, string? tableXml)
        {
            DocxParagraphFormatter.RunLooks looks = LooksLocked(enter.Format, tableXml);
            made[0] = DocxParagraphFormatter.FormatTyped(made[0], DocxParagraphEditor.Text(made[0]).Length, int.MaxValue, looks);
            if (DocxParagraphEditor.Text(made[1]).Length == 0 && DocxRangeContent.PlacesAt(made[1], 0).Count == 0) made[1] = DocxParagraphFormatter.FormatTyped(made[1], 0, int.MaxValue, looks);
        }
        if (IsTableLocked(blockIndex))
        {
            TableRowsRead read = RowsOfRangeLocked(live, blockIndex, enter.Offset, enter.Offset, keepsCodes: false) ?? throw new DocxEditRefusedException("The table has no text to edit.");
            int at = enter.Offset - read.TextStart;
            return new DocxEditOutcome(PutRowsLocked(live, blockIndex, read,
                DocxTableEditor.ReplaceRange(read.Table.Xml, at, at, lines, (made, _) => Look(made, read.Table.Xml), afterEnd: WithNextStyleLocked, places: DocxRangePlaces.Of(enter))));
        }
        List<string> halves = DocxParagraphEditor.ReplaceRange([CurrentBlockXmlLocked(blockIndex)], enter.Offset, enter.Offset, lines, afterEnd: WithNextStyleLocked, places: DocxRangePlaces.Of(enter));
        Look(halves, null);
        SpliceBlocksLocked(live, blockIndex, blockIndex, string.Concat(halves));
        return new DocxEditOutcome(true);
    }
}
