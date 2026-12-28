namespace FastDocView.Docx;

/// <summary>
/// One edit to a paragraph's runs (docs/EDITING-PLAN.md). A run is addressed by its position among the
/// paragraph's direct <c>w:r</c> children; offsets count the run's text as <see cref="DocxRunEditor.RunTexts"/>
/// gives it (<c>w:t</c> characters, a tab as '\t', a break as '\n').
/// </summary>
public abstract record DocxRunEdit(int RunIndex);

/// <summary>Inserts <paramref name="Text"/> at <paramref name="Offset"/>; '\t' becomes a tab, '\n' a line break.</summary>
public sealed record DocxRunInsertText(int RunIndex, int Offset, string Text) : DocxRunEdit(RunIndex);

/// <summary>Deletes <paramref name="Length"/> characters from <paramref name="Offset"/> (tabs and breaks included).</summary>
public sealed record DocxRunDeleteText(int RunIndex, int Offset, int Length) : DocxRunEdit(RunIndex);

/// <summary>Splits the run at <paramref name="Offset"/> into two runs with the same properties.</summary>
public sealed record DocxRunSplit(int RunIndex, int Offset) : DocxRunEdit(RunIndex);

/// <summary>
/// Replaces the run's properties with <paramref name="PropertiesXml"/>: the inner XML of its <c>w:rPr</c>
/// (same namespace prefix as the document), or null to remove them.
/// </summary>
public sealed record DocxRunSetProperties(int RunIndex, string? PropertiesXml) : DocxRunEdit(RunIndex);

/// <summary>Why an edit was refused, for the host to tell the user.</summary>
public enum DocxEditRefusal
{
    /// <summary>Anything else (a block that is not a paragraph, a section break in a join, a document state, ...).</summary>
    Other,
    /// <summary>The place holds a field's code (<c>w:fldChar</c>, <c>w:instrText</c>): not edited yet.</summary>
    Field,
    /// <summary>The place holds a tracked deletion (<c>w:delText</c>, <c>w:delInstrText</c>): not edited yet.</summary>
    TrackedChange,
    /// <summary>A paragraph style the document lacks (and no definition came), or whose id another kind of style holds.</summary>
    Style,
    /// <summary>A new style's name that a style of the document has, or that is not one Word takes.</summary>
    StyleName,
    /// <summary>
    /// A big document's file changed outside while it was edited: its unedited text is read from the file, so nothing more is
    /// edited, read from it or saved over it. The edits are kept in the edit journal (<see cref="DocxWindowedDocument.EditJournalPath"/>,
    /// replayed when the file is back as it was), and <see cref="DocxWindowedDocument.SaveEditedTextAsCopy"/> writes their text to a new file.
    /// </summary>
    ChangedOutside,
    /// <summary>Table cells that do not make a rectangle (columns a row skips among them, a merged cell of uneven width): not merged or split.</summary>
    NotRectangle,
    /// <summary>More columns than the cell's width, or a table (63), takes.</summary>
    TooManyColumns,
    /// <summary>A new list in a document whose list definitions (numbering.xml) are too damaged to take one, or in the Strict namespace.</summary>
    Lists,
    /// <summary>The document is still being indexed: nothing is edited until it is.</summary>
    Indexing,
    /// <summary>Unsaved edits of another version of the document wait for the host's answer: recovered or discarded first.</summary>
    WaitingEdits,
    /// <summary>The body, or a change of it, would be over 2 GiB.</summary>
    TooBig,
    /// <summary>No refusal of the place: what an edit made could not be read back, or its blocks were not where they were expected. A fault of this library; the edit was taken back.</summary>
    Inconsistent,
    /// <summary>A Replace All the user stopped (<see cref="DocxParagraphReplacePlain.Stop"/>): nothing changed.</summary>
    Stopped,
    /// <summary>An expression .NET cannot be made to read as the page does (<see cref="DocxExpressionFind"/>): the page searches it itself.</summary>
    FindNotRead,
    /// <summary>A selection that starts in one table and ends in another, one inside the other's cell included: a host does not make one.</summary>
    TwoTables,
    /// <summary>Text of several lines over table cells, into each of which it goes, that would be more than <see cref="DocxTableEditor.MostParagraphsIntoCells"/> paragraphs.</summary>
    TooMuchPasted,
}

/// <summary>An edit the editor does not make, because the place holds structure it does not model yet (fields, tracked changes, ...).</summary>
public sealed class DocxEditRefusedException(string message, DocxEditRefusal reason = DocxEditRefusal.Other, int block = -1) : InvalidOperationException(message)
{
    public DocxEditRefusal Reason { get; } = reason;
    /// <summary>The block that refused an edit of many (a Replace All), so the user can be shown it; -1: not told.</summary>
    public int Block { get; } = block;

    /// <summary><see cref="DocxEditRefusal.ChangedOutside"/>: the edit journal the unsaved edits are kept in; null: none is.</summary>
    public string? KeptAt { get; init; }

    /// <summary>The same refusal, told with its block.</summary>
    internal DocxEditRefusedException AtBlock(int blockIndex) => new(Message, Reason, blockIndex) { KeptAt = KeptAt };
}

/// <summary>
/// An edit place past the paragraph's text or runs: the page's place and the file disagree (nothing changed). The message
/// starts with <see cref="Marker"/>, so the page knows it by a code, not by its wording, and draws the block from the file.
/// </summary>
/// <remarks>
/// <see cref="Block"/>: the document block the place was in, once the document knows it (-1 before); the message is then
/// "<see cref="Marker"/>:&lt;block&gt;: detail". <see cref="Paragraph"/>: the paragraph's index among the paragraphs one edit
/// was given (a range's), so the document can tell its block.
/// </remarks>
public sealed class DocxPlaceOutsideParagraphException(string paramName, string detail, int paragraph = 0, int block = -1)
    : ArgumentOutOfRangeException(paramName, block >= 0 ? $"{Marker}:{block}: {detail}" : $"{Marker}: {detail}")
{
    public const string Marker = "FastDocViewPlaceOutsideParagraph";

    public string Detail { get; } = detail;
    public int Paragraph { get; } = paragraph;
    public int Block { get; } = block;

    /// <summary>The same refusal, told with the document block it was in.</summary>
    public DocxPlaceOutsideParagraphException AtBlock(int blockIndex) => new(ParamName ?? "", Detail, Paragraph, blockIndex);
}

/// <summary>Keeping this version over a changed file was refused: its other parts changed too, or it is a big document.</summary>
public sealed class DocxOverwriteRefusedException(string message) : InvalidOperationException(message);
