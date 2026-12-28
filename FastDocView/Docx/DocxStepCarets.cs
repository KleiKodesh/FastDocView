namespace FastDocView.Docx;

/// <summary>A caret's place: an offset in the text of a block (<see cref="DocxWindowedDocument.ParagraphText(int)"/>).</summary>
public readonly record struct DocxCaret(int Block, int Offset);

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
/// </summary>
internal readonly record struct DocxStepCarets(DocxCaret Undone, DocxCaret Redone, DocxCaret? SelectedFrom = null, DocxCaret? RedoneFrom = null)
{
    /// <summary>
    /// What <paramref name="edit"/> of block <paramref name="block"/> gives; null: it names no place in the text (Replace All, a sort,
    /// styles by name, a note's own text), the caret then goes to the end of what changed.
    /// </summary>
    /// <param name="made">What the edit did, for the place a table command leaves the caret at.</param>
    /// <param name="isTable">The text went into a table: lines in a cell stay in its block.</param>
    public static DocxStepCarets? Of(int block, DocxParagraphEdit edit, DocxEditOutcome made, bool isTable) =>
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

    private static DocxStepCarets? PlacesOf(int block, DocxParagraphEdit edit, DocxEditOutcome made, bool isTable) => edit switch
    {
        // unins.cxx SwUndoInsert::UndoImpl: where the text began; undel.cxx SwUndoDelete::UndoImpl -> SwUndRng::SetPaM: the end of what came back
        DocxParagraphReplaceText typed => new(new(block, typed.Offset + typed.Length), new(block, typed.Offset + typed.Text.Length)),
        // unspnd.cxx SwUndoSplitNode, as an Enter without a look: where the paragraphs meet, the new one's start (in a cell past the mark between them)
        DocxParagraphEnter enter => new(new(block, enter.Offset), AfterLines(block, enter.Offset, ["", ""], isTable)),
        // the field's two marks have no length here, its text stays: the place of the key, both ways
        DocxParagraphRemoveField field => Both(block, field.Offset),
        DocxParagraphReplaceRange range => new(new(range.EndBlock, EndOf(range.EndOffset)), AfterLines(block, StartOf(range.Offset), range.Lines, isTable)),
        DocxParagraphReplaceRangeFormatted range => new(new(range.EndBlock, EndOf(range.EndOffset)), AfterLines(block, StartOf(range.Offset), range.Lines, isTable)),
        // a look over a range: its end, where the caret of the selection was
        DocxParagraphFormatRange format => Both(format.EndBlock, format.EndOffset),
        DocxParagraphSetStyle style => Both(style.EndBlock, style.EndOffset),
        DocxParagraphCreateStyle style => Both(style.EndBlock, style.EndOffset),
        DocxParagraphUpdateStyle style => Both(style.EndBlock, style.EndOffset),
        // a typed list marker became the list: it comes back, the caret after it
        DocxParagraphSetFormat { Format.DeleteTextStart: > 0 } marker => new(new(block, marker.Format.DeleteTextStart), new(block, 0)),
        DocxParagraphSetFormat format => Both(format.EndBlock, format.EndOffset),
        DocxParagraphInsertNote note => Both(block, note.Offset),
        DocxInsertTable table => new(new(block, table.Offset), new(made.CaretBlock, made.CaretOffset)),
        DocxTableEdit table => new(new(block, table.EndOffset), new(made.CaretBlock, made.CaretOffset)),
        DocxSplitCell cell => new(new(block, cell.EndOffset), new(made.CaretBlock, made.CaretOffset)),
        _ => null,
    };

    private static DocxCaret? SelectionStartOf(int block, DocxParagraphEdit edit) => edit switch
    {
        DocxParagraphReplaceText { Length: > 0 } typed => new(block, typed.Offset),
        DocxParagraphReplaceRange range => StartOf(block, StartOf(range.Offset), range.EndBlock, EndOf(range.EndOffset)),
        DocxParagraphReplaceRangeFormatted range => StartOf(block, StartOf(range.Offset), range.EndBlock, EndOf(range.EndOffset)),
        DocxParagraphFormatRange format => StartOf(block, format.Offset, format.EndBlock, format.EndOffset),
        DocxParagraphSetStyle style => StartOf(block, style.Offset, style.EndBlock, style.EndOffset),
        DocxParagraphCreateStyle style => StartOf(block, style.Offset, style.EndBlock, style.EndOffset),
        DocxParagraphUpdateStyle style => StartOf(block, style.Offset, style.EndBlock, style.EndOffset),
        DocxParagraphSetFormat format => StartOf(block, format.Offset, format.EndBlock, format.EndOffset),
        // a cut of all its cells
        DocxTableEdit { Command: DocxTableCommand.DeleteTable } table => StartOf(block, table.Offset, block, table.EndOffset),
        _ => null,
    };

    /// <summary>A range's own places in the text: <see cref="DocxParagraphReplaceRange.DocumentEdge"/> is its block's start or (int.MaxValue) its text's end.</summary>
    private static int StartOf(int offset) => offset == DocxParagraphReplaceRange.DocumentEdge ? 0 : offset;
    private static int EndOf(int offset) => offset == DocxParagraphReplaceRange.DocumentEdge ? int.MaxValue : offset;

    /// <summary>The range's start; null: it holds nothing.</summary>
    private static DocxCaret? StartOf(int block, int offset, int endBlock, int endOffset) => endBlock > block || endOffset > offset ? new DocxCaret(block, offset) : null;

    private static DocxStepCarets Both(int block, int offset) => new(new(block, offset), new(block, offset));

    private static DocxCaret AfterLines(int block, int offset, string[] lines, bool isTable)
    {
        if (lines.Length <= 1) return new(block, offset + (lines.Length == 0 ? 0 : lines[0].Length));
        // in a cell: every line's text, and a mark between two paragraphs (DocxTableText)
        return isTable ? new(block, offset + lines.Sum(line => line.Length) + lines.Length - 1) : new(block + lines.Length - 1, lines[lines.Length - 1].Length);
    }

    /// <summary>
    /// This step with the typing that went on in it (<paramref name="next"/>, one undo takes both back): undone, the caret goes where
    /// this one's did - past what <paramref name="next"/> took out after this one's text (a Delete key held down); a selection is the first one's.
    /// </summary>
    public DocxStepCarets Continued(DocxStepCarets next) => SelectedFrom is not null ? this with { Redone = next.Redone } :
        new(Undone with { Offset = Undone.Offset + Math.Max(0, next.Undone.Offset - Redone.Offset) }, next.Redone);
}
