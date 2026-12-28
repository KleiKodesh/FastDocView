using System.Text;
using System.Xml.Linq;
using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// Reads the XML of a run of body-level blocks out of a seekable view of document.xml using the
/// index: one seek to the first block, one contiguous read to the last block's end, then each
/// block's bytes are wrapped in the root element (for its namespace declarations) and parsed.
/// The view is a <see cref="DeflateRandomAccessStream"/> over the compressed entry (sidecar mode),
/// a <see cref="ZipStoredEntryStream"/> (stored entry) or a <see cref="MemoryStream"/> (in-memory mode).
/// </summary>
public sealed class DocxBlockXmlReader : IDisposable
{
    private readonly Stream _documentXml;
    private IDisposable? _owned;
    private byte[]? _rootOpenTagBytes;            // resolved on first read: an incremental table knows it only after a block
    private string? _rootElementName;

    /// <summary>Where block ranges come from: the finished index, or the incremental builder's known blocks (swapped for the index when it completes).</summary>
    internal IDocxBlockTable Table { get; set; }

    /// <summary>Blocks edited in this session (docs/EDITING-PLAN.md): read in place of the file's bytes. Null until the first edit.</summary>
    internal DocxBodyEdits? Edits { get; set; }

    /// <summary>The inflated view of document.xml (the original part; edits are not in it).</summary>
    internal Stream DocumentXmlView => _documentXml;

    /// <summary>The package stream in sidecar mode (the note reader shares it), null in in-memory mode.</summary>
    public Stream? Package => _owned as Stream;

    /// <summary>Hands the package stream to the caller (the document keeps it while an edited body reads the file through it): not disposed with this reader.</summary>
    internal Stream? DetachPackage()
    {
        Stream? package = _owned as Stream;
        if (package is not null) _owned = null;
        return package;
    }

    /// <summary>Sidecar mode over the package stream (which this reader then owns): blocks located by rescanning spans (<see cref="DocxCompactBlockTable"/>).</summary>
    public static DocxBlockXmlReader OverPackage(Stream package, DocxRandomAccessIndex index, DocxDocumentParts parts)
    {
        ZipEntryLocation entry = index.DocumentEntry;
        Stream view = DocxEntryInflation.OpenView(package, entry, index.Checkpoints);
        return new DocxBlockXmlReader(view, new DocxCompactBlockTable(index, view, parts.CreateListLabeller), package);
    }

    /// <summary>Swaps an incremental build's table for the finished index: the compact table over the same view.</summary>
    internal void CompleteWith(DocxRandomAccessIndex index, DocxDocumentParts parts)
        => Table = new DocxCompactBlockTable(index, _documentXml, parts.CreateListLabeller);

    /// <summary>
    /// Incremental first open over the package stream (owned): the view seeks through the builder's
    /// checkpoint list, which grows as the scan advances.
    /// </summary>
    internal static DocxBlockXmlReader OverIncrementalBuild(Stream package, DocxIncrementalIndexBuilder builder)
        => new(DocxEntryInflation.OpenView(package, builder.BodyEntry, builder.BodyCheckpoints), builder, package);

    /// <summary>In-memory mode over the already-inflated body.</summary>
    public static DocxBlockXmlReader OverBody(byte[] body, DocxRandomAccessIndex index, DocxDocumentParts parts)
    {
        var view = new MemoryStream(body, writable: false);
        return new DocxBlockXmlReader(view, new DocxCompactBlockTable(index, view, parts.CreateListLabeller), null) { Body = body };
    }

    /// <summary>
    /// An edited body (<see cref="DocxLiveBody"/>) read through its live piece tree (no snapshot, no
    /// copy of the body). <see cref="Body"/> is null: the file's body is not what it reads.
    /// </summary>
    /// <param name="before">The reader this one takes the place of: its buffers go over (<see cref="DocxCompactBlockTable.TakeBuffersOf"/>).</param>
    internal static DocxBlockXmlReader OverLiveBody(DocxLiveBody live, DocxRandomAccessIndex index, DocxDocumentParts parts, DocxBlockXmlReader before)
    {
        var view = new DocxPieceTreeStream(live.Tree);
        var table = new DocxCompactBlockTable(index, view, parts.CreateListLabeller);
        if (before is { _documentXml: DocxPieceTreeStream old, Table: DocxCompactBlockTable oldTable } && old.IsOver(live.Tree)) table.TakeBuffersOf(oldTable, live.Tree.ChangeSince(old.Version));
        return new DocxBlockXmlReader(view, table, null);
    }

    /// <summary>In-memory mode: the whole inflated body (a small document; what <see cref="DocxLiveBody"/> edits). Null in sidecar mode.</summary>
    internal byte[]? Body { get; private init; }

    private DocxBlockXmlReader(Stream documentXml, IDocxBlockTable table, IDisposable? owned)
    {
        _documentXml = documentXml;
        Table = table;
        _owned = owned;
    }

    /// <summary>Parsed body children for blocks [first, first + count), clamped to the blocks the table knows.</summary>
    public List<(int blockIndex, XElement element)> ReadBlocks(int firstBlockIndex, int count)
    {
        var result = new List<(int, XElement)>();
        IDocxBlockTable table = Table;
        int last = Math.Min(table.BlockCount, firstBlockIndex + count) - 1;
        if (firstBlockIndex < 0 || firstBlockIndex > last) return result;
        ReadRootTag(table);
        (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) = ReadBlockBytes(firstBlockIndex, count);
        foreach ((int blockIndex, int start, int length) in blocks)
        {
            (byte[] Bytes, int Start, int Length) drawn = (bytes, start, length);
            // a block with a field, a picture, a control, an insertion...: marked for the renderer, so that the page counts them as an edit does
            if (DocxRangeContent.MayBeMarkedForDrawing(bytes.AsSpan(start, length)) && table.BlockKindOf(blockIndex) is WordDocumentBlockKind.Paragraph or WordDocumentBlockKind.Table)
            {
                string xml = Encoding.UTF8.GetString(bytes, start, length), marked = xml;
                try { marked = DocxNoteFields.ForDrawing(xml, table.BlockKindOf(blockIndex) == WordDocumentBlockKind.Table); }
                catch (Exception exception) when (exception is DocxEditRefusedException or InvalidDataException) { }      // not edited: drawn as it is
                if (!ReferenceEquals(marked, xml)) drawn = (Encoding.UTF8.GetBytes(marked), 0, Encoding.UTF8.GetByteCount(marked));
            }
            result.Add((blockIndex, DocxXmlFragment.Parse(_rootOpenTagBytes, _rootElementName!, drawn.Bytes, drawn.Start, drawn.Length, $"Body block {blockIndex}")));
        }
        return result;
    }

    /// <summary>A paragraph given as XML (of a block, a table's cell), with the document's namespaces.</summary>
    internal XElement Parsed(string paragraphXml)
    {
        ReadRootTag(Table);
        byte[] bytes = Encoding.UTF8.GetBytes(paragraphXml);
        return DocxXmlFragment.Parse(_rootOpenTagBytes!, _rootElementName!, bytes, 0, bytes.Length, "A paragraph");
    }

    private void ReadRootTag(IDocxBlockTable table)
    {
        if (_rootOpenTagBytes is not null) return;
        _rootOpenTagBytes = Encoding.UTF8.GetBytes(table.RootOpenTag);
        _rootElementName = DocxXmlFragment.RootElementName(table.RootOpenTag);
    }

    /// <summary>The first or last paragraph of a content control, its properties alone (<see cref="DocxContentControlEdge"/>): the rest of the control is not read.</summary>
    public XElement? ReadEdgeParagraph(int blockIndex, bool ofLast)
    {
        IDocxBlockTable table = Table;
        ReadRootTag(table);
        long start = table.BlockStartOffset(blockIndex), length = table.BlockEndOffset(blockIndex) - start;
        byte[]? edited = Edits?.EditedBlock(blockIndex);
        byte[]? paragraph = DocxContentControlEdge.Read((from, count) => edited is null ? DocxXmlFragment.ReadRange(_documentXml, start + from, start + from + count) : edited.AsSpan((int)from, count).ToArray(),
                                                        edited?.Length ?? length, ofLast);
        return paragraph is null ? null : DocxXmlFragment.Parse(_rootOpenTagBytes!, _rootElementName!, paragraph, 0, paragraph.Length, $"Body block {blockIndex}");
    }

    /// <summary>
    /// The raw bytes of blocks [first, first + count) (clamped to the known blocks) in one contiguous read, and each
    /// block's (start, length) inside them - for the search, which reads text straight from the bytes.
    /// </summary>
    public (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) ReadBlockBytes(int firstBlockIndex, int count)
    {
        var blocks = new List<(int, int, int)>();
        IDocxBlockTable table = Table;
        int last = Math.Min(table.BlockCount, firstBlockIndex + count) - 1;
        if (firstBlockIndex < 0 || firstBlockIndex > last) return ([], blocks);
        byte[] bytes = table.ReadBlockBytes(_documentXml, firstBlockIndex, last);
        long rangeStart = table.BlockStartOffset(firstBlockIndex);
        for (int blockIndex = firstBlockIndex; blockIndex <= last; blockIndex++)
        {
            int start = (int)(table.BlockStartOffset(blockIndex) - rangeStart);
            blocks.Add((blockIndex, start, (int)(table.BlockEndOffset(blockIndex) - rangeStart) - start));
        }
        return Edits is { HasEdits: true } edits ? WithEdits(bytes, blocks, edits) : (bytes, blocks);
    }

    /// <summary>The read range with each edited block's bytes in place of the file's (one new buffer; only when the range holds an edit).</summary>
    private static (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) WithEdits(
        byte[] bytes, List<(int blockIndex, int start, int length)> blocks, DocxBodyEdits edits)
    {
        if (!blocks.Any(b => edits.EditedBlock(b.blockIndex) is not null)) return (bytes, blocks);
        using var combined = new MemoryStream(bytes.Length);
        var placed = new List<(int blockIndex, int start, int length)>(blocks.Count);
        foreach ((int blockIndex, int start, int length) in blocks)
        {
            byte[]? edited = edits.EditedBlock(blockIndex);
            placed.Add((blockIndex, (int)combined.Position, edited?.Length ?? length));
            if (edited is not null) combined.Write(edited, 0, edited.Length);
            else combined.Write(bytes, start, length);
        }
        return (combined.ToArray(), placed);
    }

    public void Dispose()
    {
        _documentXml.Dispose();
        _owned?.Dispose();
    }
}