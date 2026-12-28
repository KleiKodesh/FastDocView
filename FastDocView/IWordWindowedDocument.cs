namespace FastDocView;

/// <summary>
/// One body-level block of a Word document rendered to HTML. A block is a paragraph, a table
/// (.docx) or a table row (.doc), or another body child; it is the unit the windowed viewer asks
/// for. <see cref="Notes"/> holds the footnotes/endnotes this block references, already rendered,
/// so a notes pane can follow the visible text without a second round trip (Word's draft view).
/// <see cref="IsProvisional"/>: drawn before the index was final with something only the final index knows (an .odt connector glued
/// to shapes whose geometry is recorded when the index completes) - the host fetches the block again once the index is complete.
/// </summary>
public sealed record WordDocumentBlockHtml(int BlockIndex, WordDocumentBlockKind Kind, string Html, IReadOnlyList<WordDocumentNoteHtml> Notes,
                                           bool IsProvisional = false)
{
    // What in it stands on the blocks before it or elsewhere, for a host that keeps drawn blocks while the document is edited: an edit names what
    // moved (Docx.DocxBlocksChange), and only the kept blocks that show it are read again (DocxBlocksChange.Reaches). Told by the edited format, .docx.

    /// <summary>The list the numbers of its labels are counted in; null: no number (<see cref="ListLevels"/> 0; a bullet is none), or numbers of several lists (a table).</summary>
    public int? ListId { get; init; }

    /// <summary>The levels (a bit each) whose numbers the labels show.</summary>
    public int ListLevels { get; init; }

    /// <summary>A field in it or in its notes read other blocks: another one's number or text, the headings, or the place of a block (a page reference's
    /// target, written into the HTML by its number), or a note's number is in the text of the paragraph before it that it draws.</summary>
    public bool ReadsOtherBlocks { get; init; }

    /// <summary>A counted field (SEQ, AUTONUM, LISTNUM) in it: its number stands on those before it.</summary>
    public bool ShowsCounter { get; init; }
}

public enum WordDocumentBlockKind : byte
{
    Paragraph = 0,
    Table = 1,
    /// <summary>Where a content control round paragraphs of the body begins: no text and nothing drawn. What it holds are blocks of their own, up to its <see cref="ContentControlEnd"/>.</summary>
    ContentControlStart = 2,
    Other = 3,
    TableRow = 4,
    ContentControlEnd = 5,
}

internal static class WordDocumentBlockKinds
{
    /// <summary>One of the two ends of a content control round blocks of the body.</summary>
    public static bool IsControlEdge(this WordDocumentBlockKind kind) => kind is WordDocumentBlockKind.ContentControlStart or WordDocumentBlockKind.ContentControlEnd;

    /// <summary>A block that draws nothing: what stands on its two sides is drawn one under the other.</summary>
    public static bool DrawsNothing(this WordDocumentBlockKind kind) => kind == WordDocumentBlockKind.Other || kind.IsControlEdge();
}

public enum WordDocumentNoteKind : byte
{
    Footnote = 0,
    Endnote = 1,
}

/// <summary>
/// A footnote or endnote body. <see cref="Label"/> is what the reference shows ("3", "iv", or a
/// custom mark); <see cref="Number"/> is its position among the auto-numbered notes of its kind
/// (0 for a custom mark). References in block HTML carry data-note-kind / data-note-number.
/// <see cref="IsProvisional"/>: drawn while the index was still building with something only the final index knows (a field
/// reading a bookmark / heading / note not reached yet, a numbering format stored at a section's end not reached yet) - the
/// same facts that make a block provisional. The host fetches the note again, and searches it again
/// (<see cref="WordDocumentSearchBatch.ProvisionalBlocks"/> of <see cref="IWordWindowedDocument.SearchNotes"/>), once the
/// index is complete. Always false on a complete index.
/// </summary>
public sealed record WordDocumentNoteHtml(WordDocumentNoteKind Kind, int Number, string Label, string Html, bool IsProvisional = false)
{
    /// <summary>A field in its text read the body (REF, a counter at a bookmark ...): a host that keeps it reads it again after an edit that tells
    /// something elsewhere, by the rule for a block that does (<see cref="WordDocumentBlockHtml.ReadsOtherBlocks"/>). Told by the edited format, .docx.</summary>
    public bool ReadsOtherBlocks { get; init; }
}

/// <summary>
/// A Word document opened for random access. Implemented by <see cref="Docx.DocxWindowedDocument"/>
/// (.docx) and <see cref="DocBinary.DocBinaryWindowedDocument"/> (.doc). Both share the same
/// contract so the viewer and, later, the book-view lines adapter need no format branch.
/// </summary>
public interface IWordWindowedDocument : IDisposable
{
    string FilePath { get; }

    /// <summary>
    /// Blocks in the document. While the index is still being built on demand (<see cref="IsIndexComplete"/>
    /// false: a first open of a big .docx / .odt) these are the blocks known so far — never an estimate;
    /// the count only grows as the scan advances (<see cref="ScanAhead"/>, or windows past the known blocks).
    /// </summary>
    int BlockCount { get; }

    /// <summary>
    /// Extends an on-demand index by at least <paramref name="blocks"/> more blocks (or to the end) without
    /// rendering anything, and returns the new <see cref="BlockCount"/>; the host calls it repeatedly so the
    /// index keeps building while the reader reads windows from the partial index. Nothing but block
    /// positions is produced. A complete index returns its count at once. Synchronous, in the caller's thread.
    /// </summary>
    int ScanAhead(int blocks);

    /// <summary>False while a .docx first open is still extending its index on demand; .doc and cached/in-memory opens are always complete.</summary>
    bool IsIndexComplete { get; }

    /// <summary>Blocks whose position is known for sure (equals <see cref="BlockCount"/> once the index is complete).</summary>
    int KnownBlockCount { get; }

    /// <summary>True when the document reads right-to-left by default (Hebrew documents).</summary>
    bool IsRightToLeft { get; }

    /// <summary>CSS the rendered block HTML relies on (fonts, paragraph spacing, table borders).</summary>
    string Stylesheet { get; }

    /// <summary>
    /// Approximate text length per block — only for the viewer's scroll-height estimate before a
    /// block has been rendered. Index-time data; no file access.
    /// </summary>
    int EstimatedTextLength(int blockIndex);

    /// <summary>Renders blocks [firstBlockIndex, firstBlockIndex + count) — clamped to the document.</summary>
    IReadOnlyList<WordDocumentBlockHtml> RenderBlocks(int firstBlockIndex, int count);

    /// <summary>Heading blocks for a table of contents: (blockIndex, level 1-9, text). Index-time data; no file access.</summary>
    IReadOnlyList<WordDocumentHeading> Headings { get; }

    /// <summary>How many footnotes and endnotes the main text references (index-time counts).</summary>
    (int footnotes, int endnotes) NoteCounts { get; }

    /// <summary>
    /// True when the file on disk changed since it was opened (Word saved it): the host should
    /// reopen it, which re-indexes. The document never holds the file open between windows, so
    /// Word can always open and save it.
    /// </summary>
    bool HasSourceChanged { get; }

    /// <summary>
    /// The page text width per section (<see cref="WordDocumentSection"/>), in block order, the first starting
    /// at block 0. While the index builds, the blocks past the known sections belong to the last listed one.
    /// A Word-family document without page setup reports Word's default width; a format that has no page at all
    /// (.txt, web archives) reports none, and the host picks the column width.
    /// Index-time data; no file access.
    /// </summary>
    IReadOnlyList<WordDocumentSection> Sections { get; }

    /// <summary>
    /// The block a bookmark marks (in-document links, table-of-contents entries and REF fields point at bookmarks), or null
    /// when the document has no such bookmark. Index-time data: a lookup in the index; while an on-demand index is still
    /// building, the scan goes on only until the bookmark is found (or the index completes). Readers without bookmark
    /// support yet return null.
    /// </summary>
    int? FindBookmark(string name);

    /// <summary>Every note reference in body order with the block it sits in — for "next footnote" navigation. No file access.</summary>
    IReadOnlyList<WordDocumentNoteReference> NoteReferences { get; }

    /// <summary>
    /// Renders notes [firstNoteIndex, firstNoteIndex + count) of <see cref="NoteReferences"/> (body order) - clamped to the
    /// notes known so far - for a notes pane that scrolls on its own over every note. Only those notes are read (their own
    /// bodies, or the blocks that hold them where notes are inline), never the whole notes part. Nothing extends the index.
    /// </summary>
    IReadOnlyList<WordDocumentNoteHtml> RenderNotes(int firstNoteIndex, int count);

    /// <summary>
    /// One bounded step of an in-document search: scans the plain text of blocks [fromBlock, fromBlock +
    /// maxBlocksToScan) - read through the same windowed path as <see cref="RenderBlocks"/>, never rendered, nothing kept
    /// but the hit indexes and their match counts - with the app's book-view search normalisation (<see cref="WordDocumentSearchMatcher"/>).
    /// While an on-demand index is building the scan extends it as far as asked (as <see cref="RenderBlocks"/> does), so
    /// the caller just continues from <see cref="WordDocumentSearchBatch.NextBlock"/> until
    /// <see cref="WordDocumentSearchBatch.ReachedEnd"/>. A match never spans two paragraphs, cells or blocks. A block's
    /// count is its OWN text only - exactly what its HTML shows: a footnote / endnote body is never counted with the block
    /// that references it (search notes with <see cref="SearchNotes"/>, as the app's book view keeps its lines search and
    /// its commentary search apart).
    /// </summary>
    WordDocumentSearchBatch Search(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan);

    /// <summary>
    /// One bounded step of the notes search, separate from <see cref="Search"/>: scans notes [fromNote, fromNote +
    /// maxNotesToScan) of <see cref="NoteReferences"/> (body order - the index the notes pane rows use), each counted in
    /// exactly the text the notes pane shows (its <see cref="WordWindowedDocumentHostExtensions.RenderNotesForDisplay"/>
    /// HTML: tags skipped, an entity one character, the same normalisation and non-overlapping count as
    /// <see cref="Search"/>, paragraphs separated). <see cref="WordDocumentSearchBatch.HitBlocks"/> = matching note
    /// indexes, <see cref="WordDocumentSearchBatch.HitCounts"/> = occurrences in each note,
    /// <see cref="WordDocumentSearchBatch.NextBlock"/> = the note to continue from; -1 with
    /// <see cref="WordDocumentSearchBatch.ReachedEnd"/> once the index is complete and every note was scanned (while an
    /// on-demand index builds: the notes known so far). Only the scanned notes are read.
    /// </summary>
    WordDocumentSearchBatch SearchNotes(string query, WordDocumentSearchOptions options, int fromNote, int maxNotesToScan);

    /// <summary>
    /// One picture's bytes by the id a rendered block carries (<c>data-word-picture</c> on its &lt;img&gt;): a windowed read
    /// of that picture alone (a package entry, one block re-read, or one record in the .doc Data stream) - never the block
    /// HTML, never the document. Null for an unknown or malformed id, a picture that is gone, or a format a browser cannot
    /// show. Ids are opaque and only valid for this open document.
    /// </summary>
    WordDocumentPicture? ReadPicture(string pictureId);

    /// <summary>
    /// The properties the file stores about itself (<see cref="WordDocumentProperties"/>: title, author, dates, saved
    /// statistics) - read when asked, from the format's small property part only (docProps/core.xml + app.xml, the .doc
    /// property set streams, meta.xml / office:meta, the RTF header's info group), never from the body. A format that
    /// stores none returns <see cref="WordDocumentProperties.None"/>.
    /// </summary>
    WordDocumentProperties ReadProperties();
}

/// <summary>A picture's bytes and media type (image/png, image/jpeg ...), as the host serves them.</summary>
public sealed record WordDocumentPicture(string ContentType, byte[] Bytes);

public sealed record WordDocumentNoteReference(WordDocumentNoteKind Kind, int Number, int BlockIndex);

public sealed record WordDocumentHeading(int BlockIndex, int Level, string Text);
