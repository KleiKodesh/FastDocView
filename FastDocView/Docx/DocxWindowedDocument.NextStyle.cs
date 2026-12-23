using FastDocView.DocxHtml;

namespace FastDocView.Docx;

public sealed partial class DocxWindowedDocument
{
    /// <summary>
    /// Enter at the end of a paragraph (an empty one too) whose style names another for what follows (w:next, ECMA-376 Part 1 §17.7.4.10: a heading's text):
    /// the new empty paragraph gets that style, without the direct properties (but its writing direction) and look of the one before, as in Word
    /// (docs/EDIT-FIDELITY.md). LibreOffice follows the style too (sw/source/core/txtnode/ndtxt.cxx SwTextNode::MakeNewTextNode,
    /// ChgFormatColl(pNextColl)), and keeps the direct properties but page breaks, keep with next, no split and an outline paragraph's numbering. <paramref name="made"/>: the paragraphs the edit made of <paramref name="lines"/>.
    /// </summary>
    private void PutNextStyleLocked(List<string> made, IReadOnlyList<string> lines)
    {
        if (lines.Count != 2 || lines[0].Length > 0 || lines[1].Length > 0 || made.Count != 2) return;
        if (!DocxParagraphEditor.HoldsNothing(made[1])) return;
        string? styleId = DocxParagraphStyles.StyleIdOf(made[1]) ?? _styles.DefaultParagraphStyleId;
        if (styleId is null || _styles.StyleTypeOf(styleId) != "paragraph") return;
        // the chain's last is the style itself; the ones it is based on do not hand their next style down
        string? next = (string?)_styles.ChainOf(styleId).Last().Style.Element(DocxStyleCascade.W + "next")?.Attribute(DocxStyleCascade.W + "val");
        if (next is null || next == styleId || _styles.StyleTypeOf(next) != "paragraph") return;
        made[1] = DocxParagraphStyles.AsNewWithStyle(made[1], next == _styles.DefaultParagraphStyleId ? null : next);
    }

    /// <summary>Enter with a look chosen at the caret, in a paragraph or a cell.</summary>
    private DocxEditOutcome EnterLocked(DocxLiveBody live, int blockIndex, DocxParagraphEnter enter)
    {
        enter.Format.Validate();
        string[] lines = ["", ""];
        string current = CurrentBlockXmlLocked(blockIndex);
        DocxParagraphFormatter.RunLooks looks = LooksLocked(enter.Format, IsTableLocked(blockIndex) ? current : null);
        void Look(List<string> made)
        {
            made[0] = DocxParagraphFormatter.FormatRange(made[0], DocxParagraphEditor.Text(made[0]).Length, int.MaxValue, looks, out _);
            if (DocxParagraphEditor.Text(made[1]).Length == 0) made[1] = DocxParagraphFormatter.FormatRange(made[1], 0, int.MaxValue, looks, out _);
            PutNextStyleLocked(made, lines);
        }
        string edited;
        if (IsTableLocked(blockIndex)) edited = DocxTableEditor.ReplaceRange(current, enter.Offset, enter.Offset, lines, (made, _) => Look(made));
        else
        {
            List<string> halves = DocxParagraphEditor.ReplaceRange([current], enter.Offset, enter.Offset, lines);
            Look(halves);
            edited = string.Concat(halves);
        }
        SpliceBlocksLocked(live, blockIndex, blockIndex, edited);
        return new DocxEditOutcome(true);
    }
}
