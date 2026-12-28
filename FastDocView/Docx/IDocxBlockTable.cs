namespace FastDocView.Docx;

/// <summary>
/// What the block reader and the renderer need per body block: its byte range, kind, style, list
/// label, text length and note references. Served by the finished <see cref="DocxRandomAccessIndex"/>
/// or, while the first open is still scanning, by <see cref="DocxIncrementalIndexBuilder"/> over the
/// blocks known so far.
/// </summary>
internal interface IDocxBlockTable
{
    /// <summary>Blocks whose byte range and metadata are final.</summary>
    int BlockCount { get; }
    string RootOpenTag { get; }
    long BlockStartOffset(int blockIndex);
    long BlockEndOffset(int blockIndex);
    WordDocumentBlockKind BlockKindOf(int blockIndex);
    int BlockTextLengthOf(int blockIndex);
    string? StyleIdOf(int blockIndex);
    /// <summary>The labels of the block's list items: its own, a table's or content control's those in it.</summary>
    /// <param name="firstParagraph">Only those from this paragraph of the block to before <paramref name="endParagraph"/>.</param>
    DocxBlockListLabel[] ListLabelsOf(int blockIndex, int firstParagraph = 0, int endParagraph = int.MaxValue);
    /// <summary>The complex fields open where the block starts (a link that runs across paragraphs), or null.</summary>
    string? OpenFieldsAt(int blockIndex);
    ReadOnlySpan<DocxNoteReference> NoteReferencesInBlocks(int firstBlockIndex, int lastBlockIndex);
    /// <summary>
    /// The bytes of blocks [first, last] (from the first's start to the last's end) — the compact table collects them
    /// while its scan locates the blocks (one inflate pass), the builder reads them from <paramref name="view"/>.
    /// </summary>
    byte[] ReadBlockBytes(Stream view, int firstBlockIndex, int lastBlockIndex);
}

internal static class DocxBlockTableLabels
{
    /// <summary>The label of a block that is a paragraph; null: none, or not a paragraph.</summary>
    public static DocxListLabel? ParagraphLabelOf(this IDocxBlockTable table, int block) =>
        table.BlockKindOf(block) == WordDocumentBlockKind.Paragraph && table.ListLabelsOf(block) is { Length: > 0 } labels ? labels[0].Label : null;
}
