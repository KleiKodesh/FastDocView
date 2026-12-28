using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// The one sequential pass over a .docx's text parts: the main document part (word/document.xml) through
/// <see cref="DocxBodyBlockScanner"/>, then footnotes.xml and endnotes.xml through
/// <see cref="DocxNotesPartScanner"/>. In sidecar mode each part gets deflate checkpoints roughly
/// every <see cref="DefaultCheckpointSpanBytes"/> (snapped to the thriftiest block boundary of each
/// region, <see cref="DeflateCheckpointSelector"/>) and nothing is kept (memory stays at a few MB
/// whatever the size); in in-memory mode — small documents, where checkpoints would cost more
/// than they save (<see cref="WordIndexPolicy"/>) — the inflated parts are returned instead.
/// The body's per-block findings are folded into span anchors (<see cref="DocxIndexAnchorRecorder"/>);
/// the finished index holds no per-block table but the block starts.
/// </summary>
public static class DocxRandomAccessIndexBuilder
{
    public const long DefaultCheckpointSpanBytes = 2L << 20;

    /// <summary>The inflated text parts of a small document, kept for its session (in-memory mode).</summary>
    public sealed record InMemoryParts(byte[] Body, byte[]? Footnotes, byte[]? Endnotes);

    /// <summary>Sidecar mode: checkpoints, no copies.</summary>
    public static DocxRandomAccessIndex Build(Stream package, DocxDocumentParts parts, long sourceLength, long sourceLastWriteTicksUtc,
                                              IProgress<WordDocumentIndexProgress>? progress = null,
                                              long checkpointSpanBytes = DefaultCheckpointSpanBytes,
                                              CancellationToken cancellation = default)
        => Scan(package, parts, sourceLength, sourceLastWriteTicksUtc, progress, checkpointSpanBytes, copies: null, cancellation);

    /// <summary>In-memory mode: no checkpoints; the inflated parts are returned alongside the index.</summary>
    public static (DocxRandomAccessIndex index, InMemoryParts parts) BuildInMemory(Stream package, DocxDocumentParts parts, long sourceLength,
                                                                                    long sourceLastWriteTicksUtc,
                                                                                    IProgress<WordDocumentIndexProgress>? progress = null,
                                                                                    CancellationToken cancellation = default)
    {
        var copies = new MemoryStream?[3];
        DocxRandomAccessIndex index = Scan(package, parts, sourceLength, sourceLastWriteTicksUtc, progress, long.MaxValue, copies, cancellation);
        return (index, new InMemoryParts(copies[0]!.ToArray(), copies[1]?.ToArray(), copies[2]?.ToArray()));
    }

    /// <summary>
    /// In-memory mode after an edit (docs/EDITING-PLAN.md, step 2b): the index of an edited body, scanned from the
    /// bytes held. The notes parts, the document entry and the source stamp are the open's (<paramref name="opened"/>):
    /// the edits are not in the file yet, and the notes parts are not edited.
    /// </summary>
    /// <param name="stories">The header and footer parts known so far: each keeps its id.</param>
    /// <param name="headerFooterPartOf">The part a reference's id names, parts made by edits too.</param>
    internal static DocxRandomAccessIndex ReindexBody(Stream body, DocxDocumentParts parts, DocxRandomAccessIndex opened, IReadOnlyList<string> stories, Func<string, string?> headerFooterPartOf)
    {
        DocxDocumentParts.DocxListLabeller labeller = parts.CreateListLabeller();
        var scanner = new DocxBodyBlockScanner(labeller, parts.Styles.HeadingLevelOf, parts.Compatibility, headerFooterPartOf);
        scanner.SeedStories(stories);
        var anchors = new DocxIndexAnchorRecorder(scanner);
        // read in chunks from the edited body's view (its piece tree): no flattened copy of the body
        var chunk = new byte[1 << 16];
        for (int read; (read = body.Read(chunk, 0, chunk.Length)) > 0;) scanner.Feed(chunk, read);
        scanner.Finish();
        if (scanner.BodyEndOffset < 0) throw new InvalidDataException($"{parts.PartNames.Document} has no closing <w:body>.");
        return CreateIndex(opened.SourceFileLength, opened.SourceLastWriteTicksUtc, opened.DocumentEntry, scanner, [], anchors,
                           opened.FootnotesPart, opened.EndnotesPart).WithBlockTextLengths(scanner.BlockTextLengths.ToArray(), scanner.BlockStartOffsets.ToArray());
    }

    public static ZipEntryLocation LocateDocumentEntry(Stream package) => LocateDocumentEntry(package, DocxPackagePartNames.Resolve(package));

    public static ZipEntryLocation LocateDocumentEntry(Stream package, DocxPackagePartNames names)
        => LocateTextEntry(package, names.Document) ?? throw new InvalidDataException($"Not a Word document (no main document part {names.Document}).");

    /// <summary>The uncompressed size of everything a reader inflates: body + footnotes + endnotes — what the index policy weighs.</summary>
    public static long TextPartsBytes(Stream package)
    {
        DocxPackagePartNames names = DocxPackagePartNames.Resolve(package);
        return LocateDocumentEntry(package, names).UncompressedSize
             + (LocateTextEntry(package, names.Footnotes)?.UncompressedSize ?? 0)
             + (LocateTextEntry(package, names.Endnotes)?.UncompressedSize ?? 0);
    }

    internal static ZipEntryLocation? LocateTextEntry(Stream package, string? name)
    {
        if (name is null) return null;
        ZipEntryLocation? entry = ZipEntryLocator.Locate(package, name);
        if (entry is not null && !entry.IsDeflate && !entry.IsStored && entry.CompressionMethod != DocxVirtualPackageStream.DerivedPartMethod)
            throw new InvalidDataException($"Unsupported zip compression method {entry.CompressionMethod} for {name}.");
        return entry;
    }

    /// <param name="copies">In-memory mode: receives the inflated body, footnotes, endnotes (indexes 0, 1, 2).</param>
    private static DocxRandomAccessIndex Scan(Stream package, DocxDocumentParts parts, long sourceLength, long sourceLastWriteTicksUtc,
                                              IProgress<WordDocumentIndexProgress>? progress, long checkpointSpanBytes,
                                              MemoryStream?[]? copies, CancellationToken cancellation)
    {
        ZipEntryLocation body = LocateDocumentEntry(package, parts.PartNames);
        ZipEntryLocation? footnotes = LocateTextEntry(package, parts.PartNames.Footnotes);
        ZipEntryLocation? endnotes = LocateTextEntry(package, parts.PartNames.Endnotes);
        long totalBytes = body.UncompressedSize + (footnotes?.UncompressedSize ?? 0) + (endnotes?.UncompressedSize ?? 0);
        long done = 0;

        DocxDocumentParts.DocxListLabeller labeller = parts.CreateListLabeller();
        var scanner = new DocxBodyBlockScanner(labeller, parts.Styles.HeadingLevelOf, parts.Compatibility, parts.HeaderFooterPartOf);
        var cursor = new DocxEntryInflationCursor(package, body, checkpointSpanBytes, snapToSparseBoundaries: true);
        var anchors = new DocxIndexAnchorRecorder(scanner);
        if (copies is not null) copies[0] = new MemoryStream();
        while (true)
        {
            cancellation.ThrowIfCancellationRequested();
            int read = cursor.ReadNextChunk();
            if (read == 0) break;
            scanner.Feed(cursor.Chunk, read);
            copies?[0]!.Write(cursor.Chunk, 0, read);
            done += read;
            progress?.Report(new WordDocumentIndexProgress(done, totalBytes, scanner.BlockStartOffsets.Count));
        }
        scanner.Finish();
        if (scanner.BodyEndOffset < 0) throw new InvalidDataException($"{parts.PartNames.Document} has no closing <w:body>.");

        DocxNotesPartIndex? ScanNotes(ZipEntryLocation? entry, int copyIndex)
        {
            if (entry is null) return null;
            var notesScanner = new DocxNotesPartScanner();
            if (copies is not null) copies[copyIndex] = new MemoryStream();
            var notesCursor = new DocxEntryInflationCursor(package, entry, checkpointSpanBytes, snapToSparseBoundaries: true);
            while (true)
            {
                cancellation.ThrowIfCancellationRequested();
                int read = notesCursor.ReadNextChunk();
                if (read == 0) break;
                notesScanner.Feed(notesCursor.Chunk, read);
                copies?[copyIndex]!.Write(notesCursor.Chunk, 0, read);
                done += read;
                progress?.Report(new WordDocumentIndexProgress(done, totalBytes, scanner.BlockStartOffsets.Count));
            }
            return CreateNotesPartIndex(entry, notesScanner, notesCursor.Checkpoints);
        }

        DocxNotesPartIndex? footnotesPart = ScanNotes(footnotes, 1);
        DocxNotesPartIndex? endnotesPart = ScanNotes(endnotes, 2);

        DocxRandomAccessIndex index = CreateIndex(sourceLength, sourceLastWriteTicksUtc, body, scanner, cursor.Checkpoints, anchors, footnotesPart, endnotesPart)
            .WithNamed(NamedWithoutDefinition(parts, scanner, footnotesPart, endnotesPart));
        // in-memory mode: the block text lengths stay with the index (edits regroup the totals from them)
        return copies is null ? index : index.WithBlockTextLengths(scanner.BlockTextLengths.ToArray(), scanner.BlockStartOffsets.ToArray());
    }

    /// <summary>The finished notes-part index from its scanner — shared with <see cref="DocxIncrementalIndexBuilder"/> so both passes save the same sidecar.</summary>
    internal static DocxNotesPartIndex CreateNotesPartIndex(ZipEntryLocation entry, DocxNotesPartScanner notesScanner, List<DeflateCheckpoint> checkpoints)
        => new(entry, notesScanner.RootOpenTag, checkpoints,
               notesScanner.NoteIds.ToArray(), notesScanner.NoteStarts.ToArray(), notesScanner.NoteEnds.ToArray()) { SeparatorNoteId = notesScanner.SeparatorNoteId, Named = notesScanner.Named };

    /// <summary>What the body and the notes name of lists and styles the document has not.</summary>
    internal static DocxNamedIds NamedWithoutDefinition(DocxDocumentParts parts, DocxBodyBlockScanner scanner, DocxNotesPartIndex? footnotesPart, DocxNotesPartIndex? endnotesPart)
    {
        var named = new DocxNamedIds(scanner.NamedLists, scanner.StyleIdTable);
        if (footnotesPart?.Named is { } inFootnotes) named.Add(inFootnotes);
        if (endnotesPart?.Named is { } inEndnotes) named.Add(inEndnotes);
        return named.IsEmpty ? named : named.Without(parts.Styles, parts.Numbering);
    }

    /// <summary>The finished index from a body scanner that has seen the whole part — shared with <see cref="DocxIncrementalIndexBuilder"/>.</summary>
    internal static DocxRandomAccessIndex CreateIndex(long sourceLength, long sourceLastWriteTicksUtc, ZipEntryLocation body,
                                                      DocxBodyBlockScanner scanner, List<DeflateCheckpoint> bodyCheckpoints, DocxIndexAnchorRecorder anchors,
                                                      DocxNotesPartIndex? footnotesPart, DocxNotesPartIndex? endnotesPart)
    {
        int blockCount = scanner.BlockStartOffsets.Count;
        var groupTotals = new int[(blockCount + DocxRandomAccessIndex.TextLengthGroupSize - 1) / DocxRandomAccessIndex.TextLengthGroupSize];
        for (int i = 0; i < blockCount; i++) groupTotals[i / DocxRandomAccessIndex.TextLengthGroupSize] += scanner.BlockTextLengths[i];
        return new DocxRandomAccessIndex(
            sourceLength, sourceLastWriteTicksUtc, body, scanner.RootOpenTag, scanner.BodyEndOffset, bodyCheckpoints,
            blockCount, anchors.Build(), groupTotals,
            scanner.Headings.ToArray(), scanner.NoteReferences.ToArray(),
            footnotesPart, endnotesPart).WithOpenFields(scanner.BlockOpenFieldIds, scanner.OpenFieldStacks.ToArray())
                                        .WithSections(scanner.SectionLastBlocks.ToArray(), scanner.SectionLayouts.ToArray(),
                                                      scanner.SectionFootnoteRules.ToArray(), scanner.SectionEndnoteRules.ToArray())
                                        .WithHeaderFooterParts(scanner.HeaderFooterParts.ToArray())
                                        .WithPageAnchors(scanner.PageAnchors.ToArray())
                                        .WithBookmarks(scanner.BookmarkNames.ToArray(), scanner.BookmarkBlocks.ToArray())
                                        .WithIndexEntries(scanner.IndexEntries.ToArray())
                                        .WithCounts(scanner.CountBlocks.ToArray(), scanner.Counts.ToArray())
                                        .WithControlEdges(scanner.ControlEdges.ToArray())
                                        .WithBlockStarts(new DocxChunkedBlockStarts(scanner.BlockStartOffsets.ToArray()));
    }
}
