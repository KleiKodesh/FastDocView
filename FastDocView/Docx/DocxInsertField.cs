namespace FastDocView.Docx;

/// <summary>
/// A field put in at <paramref name="Offset"/> of the block's text, in place of the text up to <paramref name="EndOffset"/> of
/// <paramref name="EndBlock"/> (-1: nothing is replaced), with the look of the text there: one undo step (LibreOffice: SwWrtShell::InsertField2Impl
/// deletes the selection inside the same undo, sw/source/uibase/wrtsh/wrtsh2.cxx). <paramref name="Code"/>: the field's code ("PAGE  \\* MERGEFORMAT").
/// <paramref name="Result"/>: what it shows, saved with it. In headers, footers and notes here (a step of <see cref="DocxEditHeaderFooter"/> or
/// <see cref="DocxParagraphEditNote"/>); in the body, and null for a field counted where it stands, on branch wip/fields, which holds the same record.
/// </summary>
public sealed record DocxInsertField(int Offset, string Code, string? Result = null, int EndBlock = -1, int EndOffset = 0) : DocxParagraphEdit;
