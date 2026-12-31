namespace FastDocView.Docx;

/// <summary>
/// A caret's place: an offset in the text of a block (<see cref="DocxWindowedDocument.ParagraphText(int)"/>), and how many of the things without length there are before it
/// (<see cref="DocxParagraphEdit.PlacesBefore"/>; null: the edit was not told).
/// </summary>
public readonly record struct DocxCaret(int Block, int Offset, int? PlacesBefore = null);

/// <summary>
/// Where an undo step leaves the caret: <paramref name="Undone"/> when it is taken back, <paramref name="Redone"/> when it is made
/// again. The step keeps them, as both sources' do: VS Code editStack.ts <c>SingleModelEditStackElement</c> (beforeCursorState /
/// afterCursorState), LibreOffice the node and content index of the action itself (undobj.hxx <c>SwUndRng</c>, unspnd.cxx
/// <c>SwUndoSplitNode</c>, unins.cxx <c>SwUndoInsert</c>). Here they are read from the edit, so a journal's replay gives the same.
/// <paramref name="SelectedFrom"/>: a selection's text was taken out, and its undo selects it again, from here to <paramref name="Undone"/>
/// (undobj.cxx <c>SwUndRng::SetPaM</c>; textModel.ts <c>_applyUndo(..., beforeCursorState)</c>); null: a bare caret.
/// A format, a style or a list given on a selection selects its range again both ways: <paramref name="RedoneFrom"/> to
/// <paramref name="Redone"/> (unattr.cxx <c>SwUndoAttr::UndoImpl</c> / <c>RedoImpl</c>, unfmco.cxx <c>SwUndoFormatColl</c>, unnum.cxx
/// <c>SwUndoInsNum</c>, each <c>AddUndoRedoPaM</c>).
/// <paramref name="InStory"/>: the places are a header's or footer's own (Block: its paragraph), not the body's.
/// </summary>
internal readonly record struct DocxStepCarets(DocxCaret Undone, DocxCaret Redone, DocxCaret? SelectedFrom = null, DocxCaret? RedoneFrom = null, bool InStory = false)
{
    /// <summary>The place in the body; null: it names none there.</summary>
    public DocxCaret? InBody(bool undo) => InStory ? null : undo ? Undone : Redone;

    /// <summary>
    /// What <paramref name="edit"/> of block <paramref name="block"/> gives; null: it names no place in the text (Replace All, a sort,
    /// styles by name, a note's own text), the caret then goes to the end of what changed.
    /// </summary>
    /// <param name="made">What the edit did, for the place a table command leaves the caret at.</param>
    /// <param name="isTable">The text went into a table: lines in a cell stay in its block.</param>
    public static DocxStepCarets? Of(int block, DocxParagraphEdit edit, DocxEditOutcome made, bool isTable) =>
        edit is DocxEditHeaderFooter story ? OfStory(story.Steps, made) :
        PlacesOf(block, edit, made, isTable) is not { } known ? null : Selected(block, edit, made.IsOfCells ? known with { Redone = new(made.CaretBlock, made.CaretOffset) } : known);

    private static DocxStepCarets Selected(int block, DocxParagraphEdit edit, DocxStepCarets places) =>
        !edit.OfSelection || SelectionStartOf(block, edit) is not { } from ? places
        // what took the selected text out leaves nothing selected when it is made again
        : (edit is DocxParagraphReplaceText or DocxParagraphReplaceRange or DocxParagraphReplaceRangeFormatted or DocxTableEdit, edit.PointIsStart) switch
        {
            (true, false) => places with { SelectedFrom = from },
            (true, true) => places with { Undone = from, SelectedFrom = places.Undone },
            (false, false) => places with { SelectedFrom = from, RedoneFrom = from },
            (false, true) => new(from, from, places.Undone, places.Redone),
        };

    /// <summary>
    /// A header's or footer's own places, its steps' one after another: undone, where the first one was; made again, where the last one leaves it. (LibreOffice: a header's
    /// nodes are the document's own, the actions the body's.) One look given over a range selects it again.
    /// </summary>
    private static DocxStepCarets? OfStory(DocxNoteStep[] steps, DocxEditOutcome made)
    {
        DocxStepCarets? all = null;
        foreach (DocxNoteStep step in steps)
        {
            DocxStepCarets? places = step.Edit is DocxInsertField field
                ? new(field.EndBlock >= 0 ? new(field.EndBlock, field.EndOffset) : new(step.Paragraph, field.Offset), new(step.Paragraph, field.Offset + 1))
                : PlacesOf(step.Paragraph, step.Edit, made, isTable: false);
            if (places is not { } next) continue;
            all = all is { } before ? before with { Redone = next.Redone } : next with { InStory = true };
        }
        return all is { } only && steps.Length == 1 && steps[0] is { Edit: DocxParagraphFormatRange or DocxParagraphSetStyle or DocxParagraphSetFormat { Format.DeleteTextStart: 0 } } look && SelectionStartOf(look.Paragraph, look.Edit) is { } from
            ? only with { SelectedFrom = from, RedoneFrom = from } : all;
    }

    private static DocxStepCarets? PlacesOf(int block, DocxParagraphEdit edit, DocxEditOutcome made, bool isTable) => edit switch
    {
        // unins.cxx SwUndoInsert::UndoImpl: where the text began; undel.cxx SwUndoDelete::UndoImpl -> SwUndRng::SetPaM: the end of what came back
        DocxParagraphReplaceText typed => new(new(block, typed.Offset + typed.Length, EndPlacesOf(typed, typed.Length == 0)), AfterLines(block, typed.Offset, [typed.Text], isTable, typed.PlacesBefore)),
        // unspnd.cxx SwUndoSplitNode, as an Enter without a look: where the paragraphs meet, the new one's start (in a cell past the mark between them)
        DocxParagraphEnter enter => new(new(block, enter.Offset, enter.PlacesBefore), AfterLines(block, enter.Offset, ["", ""], isTable, enter.PlacesBefore)),
        // the field's two marks have no length here, its text stays: the place of the key, both ways
        DocxParagraphRemoveField field => Both(block, field.Offset),
        DocxParagraphReplaceRange range => new(new(range.EndBlock, EndOf(range.EndOffset), EndPlacesOf(range, range.EndBlock == block && range.EndOffset == range.Offset)),
            AfterLines(block, StartOf(range.Offset), range.Lines, isTable, range.PlacesBefore)),
        DocxParagraphReplaceRangeFormatted range => new(new(range.EndBlock, EndOf(range.EndOffset), EndPlacesOf(range, range.EndBlock == block && range.EndOffset == range.Offset)),
            AfterLines(block, StartOf(range.Offset), range.Lines, isTable, range.PlacesBefore)),
        // a look over a range: its end, where the caret of the selection was
        DocxParagraphFormatRange format => EndOfLook(block, format.Offset, format.EndBlock, format.EndOffset, format),
        DocxParagraphSetStyle style => EndOfLook(block, style.Offset, style.EndBlock, style.EndOffset, style),
        DocxParagraphCreateStyle style => EndOfLook(block, style.Offset, style.EndBlock, style.EndOffset, style),
        DocxParagraphUpdateStyle style => EndOfLook(block, style.Offset, style.EndBlock, style.EndOffset, style),
        // a typed list marker became the list: it comes back, the caret after it
        DocxParagraphSetFormat { Format.DeleteTextStart: > 0 } marker => new(new(block, marker.Format.DeleteTextStart), new(block, 0)),
        DocxParagraphSetFormat format => EndOfLook(block, format.Offset, format.EndBlock, format.EndOffset, format),
        DocxParagraphInsertNote note => new(new(block, note.Offset, note.PlacesBefore), new(block, note.Offset, note.PlacesBefore)),
        DocxInsertTable table => new(new(block, table.Offset, table.PlacesBefore), new(made.CaretBlock, made.CaretOffset)),
        DocxTableEdit table => new(new(block, table.EndOffset), new(made.CaretBlock, made.CaretOffset)),
        DocxSplitCell cell => new(new(block, cell.EndOffset), new(made.CaretBlock, made.CaretOffset)),
        _ => null,
    };

    private static DocxCaret? SelectionStartOf(int block, DocxParagraphEdit edit) => edit switch
    {
        DocxParagraphReplaceText typed => StartOf(block, typed.Offset, block, typed.Offset + typed.Length, typed),
        DocxParagraphReplaceRange range => StartOf(block, StartOf(range.Offset), range.EndBlock, EndOf(range.EndOffset), range),
        DocxParagraphReplaceRangeFormatted range => StartOf(block, StartOf(range.Offset), range.EndBlock, EndOf(range.EndOffset), range),
        DocxParagraphFormatRange format => StartOf(block, format.Offset, format.EndBlock, format.EndOffset, format),
        DocxParagraphSetStyle style => StartOf(block, style.Offset, style.EndBlock, style.EndOffset, style),
        DocxParagraphCreateStyle style => StartOf(block, style.Offset, style.EndBlock, style.EndOffset, style),
        DocxParagraphUpdateStyle style => StartOf(block, style.Offset, style.EndBlock, style.EndOffset, style),
        DocxParagraphSetFormat format => StartOf(block, format.Offset, format.EndBlock, format.EndOffset, format),
        // a cut of all its cells
        DocxTableEdit { Command: DocxTableCommand.DeleteTable } table => StartOf(block, table.Offset, block, table.EndOffset),
        _ => null,
    };

    /// <summary>A range's own places in the text: <see cref="DocxParagraphReplaceRange.DocumentEdge"/> is its block's start or (int.MaxValue) its text's end.</summary>
    private static int StartOf(int offset) => offset == DocxParagraphReplaceRange.DocumentEdge ? 0 : offset;
    private static int EndOf(int offset) => offset == DocxParagraphReplaceRange.DocumentEdge ? int.MaxValue : offset;

    /// <summary>The range's start; null: it holds nothing.</summary>
    private static DocxCaret? StartOf(int block, int offset, int endBlock, int endOffset, DocxParagraphEdit? edit = null) =>
        endBlock > block || endOffset > offset || edit?.EndPlacesBefore > (edit?.PlacesBefore ?? 0) ? new DocxCaret(block, offset, edit?.PlacesBefore) : null;

    /// <summary>The count at the end of what an edit takes out; <paramref name="isOnePlace"/>: its two ends are at one offset, and with no end told they are one place.</summary>
    private static int? EndPlacesOf(DocxParagraphEdit edit, bool isOnePlace) => edit.EndPlacesBefore ?? (isOnePlace ? edit.PlacesBefore : edit.PlacesBefore is null ? null : 0);

    /// <summary>A look over a range, undone and made again: at its end, on that end's side of what stands there (a whole paragraph's end is past all of it).</summary>
    private static DocxStepCarets EndOfLook(int block, int offset, int endBlock, int endOffset, DocxParagraphEdit edit)
    {
        var end = new DocxCaret(endBlock, endOffset, endOffset == int.MaxValue ? null : EndPlacesOf(edit, endBlock == block && endOffset == offset));
        return new(end, end);
    }

    private static DocxStepCarets Both(int block, int offset) => new(new(block, offset), new(block, offset));

    private static DocxCaret AfterLines(int block, int offset, string[] lines, bool isTable, int? places)
    {
        // past text or a paragraph's end what stands there comes after the caret
        if (lines.Length > 1 || (lines.Length == 1 && lines[0].Length > 0)) places = places is null ? null : 0;
        if (lines.Length <= 1) return new(block, offset + (lines.Length == 0 ? 0 : lines[0].Length), places);
        // in a cell: every line's text, and a mark between two paragraphs (DocxTableText)
        return isTable ? new(block, offset + lines.Sum(line => line.Length) + lines.Length - 1, places) : new(block + lines.Length - 1, lines[lines.Length - 1].Length, places);
    }

    /// <summary>
    /// This step with the typing that went on in it (<paramref name="next"/>, one undo takes both back): undone, the caret goes where
    /// this one's did - past what <paramref name="next"/> took out after this one's text (a Delete key held down); a selection is the first one's.
    /// </summary>
    public DocxStepCarets Continued(DocxStepCarets next) => SelectedFrom is not null ? this with { Redone = next.Redone } :
        this with
        {
            Undone = next.Undone.Offset > Redone.Offset ? Undone with { Offset = Undone.Offset + next.Undone.Offset - Redone.Offset, PlacesBefore = next.Undone.PlacesBefore }
                : next.Undone.Offset == Redone.Offset ? Undone with { PlacesBefore = Undone.PlacesBefore + Math.Max(0, next.Undone.PlacesBefore - Redone.PlacesBefore ?? 0) } : Undone,
            Redone = next.Redone,
        };
}
