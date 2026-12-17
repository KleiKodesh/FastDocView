namespace FastDocView.Docx;

/// <summary>What an undo step did, as the host names it in its undo list (Word's Undo drop-down).</summary>
public enum DocxEditStepKind
{
    /// <summary>Not known (a change replayed from the journal as bytes).</summary>
    Other,
    Typing, Delete, NewParagraph, Paste, Replace, Format, Style, Paragraph, List, Sort, InsertNote, Note, DeleteNote, InsertTable, Table,
}

/// <summary>One step of the undo or redo stack: its kind, and for typing the text typed (its first <see cref="MaxText"/> characters).</summary>
public readonly record struct DocxEditStep(DocxEditStepKind Kind, string Text = "")
{
    /// <summary>Characters of typed text a step keeps: what a list row shows.</summary>
    public const int MaxText = 40;

    internal static DocxEditStep Of(DocxParagraphEdit edit) => edit switch
    {
        DocxParagraphReplaceText { Text.Length: 0 } => new(DocxEditStepKind.Delete),
        DocxParagraphReplaceText typed => new(DocxEditStepKind.Typing, Short(typed.Text)),
        DocxParagraphSplit => new(DocxEditStepKind.NewParagraph),
        DocxParagraphJoinNext => new(DocxEditStepKind.Delete),
        DocxParagraphReplaceRange { Lines: [] or [""] } => new(DocxEditStepKind.Delete),
        DocxParagraphReplaceRange { Lines: ["", ""] } => new(DocxEditStepKind.NewParagraph),      // Enter over a selection, or in a cell
        DocxParagraphReplaceRange { Lines: [var line] } => new(DocxEditStepKind.Typing, Short(line)),
        DocxParagraphReplaceRange or DocxParagraphReplaceRangeFormatted => new(DocxEditStepKind.Paste),
        DocxParagraphReplaceMatches or DocxParagraphReplaceFound or DocxParagraphReplaceSpans or DocxParagraphReplaceEach => new(DocxEditStepKind.Replace),
        DocxParagraphFormatRange => new(DocxEditStepKind.Format),
        DocxParagraphSetStyle or DocxParagraphCreateStyle or DocxParagraphUpdateStyle or DocxRenameStyle or DocxDeleteStyle => new(DocxEditStepKind.Style),
        DocxParagraphSetFormat { Format.List: not null } => new(DocxEditStepKind.List),
        DocxParagraphSetFormat => new(DocxEditStepKind.Paragraph),
        DocxParagraphSort => new(DocxEditStepKind.Sort),
        DocxParagraphInsertNote => new(DocxEditStepKind.InsertNote),
        DocxParagraphDeleteNote => new(DocxEditStepKind.DeleteNote),
        DocxParagraphSetNoteText or DocxParagraphEditNote or DocxSetNoteProperties => new(DocxEditStepKind.Note),
        DocxInsertTable => new(DocxEditStepKind.InsertTable),
        DocxSplitCell or DocxTableEdit => new(DocxEditStepKind.Table),
        _ => default,
    };

    /// <summary>This step with the typing that went on in it: one step, its text typed on.</summary>
    internal DocxEditStep Continued(DocxEditStep next) =>
        Kind == DocxEditStepKind.Typing && next.Kind == DocxEditStepKind.Typing ? this with { Text = Short(Text + next.Text) } : next;

    private static string Short(string text)
    {
        if (text.Length <= MaxText) return text;
        return text[..(char.IsHighSurrogate(text[MaxText - 1]) ? MaxText - 1 : MaxText)];
    }
}
