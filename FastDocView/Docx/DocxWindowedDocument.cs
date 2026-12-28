using System.Xml.Linq;
using FastDocView.DocxHtml;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>
/// A .docx opened for windowed rendering. Two ways in:
///   \u2022 <see cref="Open"/> — file-system hosts: the policy picks in-memory vs sidecar, the sidecar
///     is cached next to the other indexes;
///   \u2022 <see cref="OpenFromStream"/> — any host (WASM): the caller supplies the package stream and
///     an optional previously saved index; nothing touches a file system.
/// A sidecar first open with <see cref="WordIndexPolicy.IndexesOnDemand"/> returns after the first
/// blocks are scanned: <see cref="RenderBlocks"/> extends the index as far as it is asked
/// (<see cref="DocxIncrementalIndexBuilder"/>), and when the scan reaches the end the finished index
/// replaces the builder (and is saved as the sidecar by <see cref="Open"/>).
/// </summary>
public sealed partial class DocxWindowedDocument : IWordWindowedDocument, IWordDocumentSearchScan, IWordDocumentRendersNoteKeys, IWordDocumentListsTextLengths, IWordDocumentNoteTextScan, IWordDocumentWithPageAnchors, IWordDocumentWithSectionReach, IWordDocumentWithHeadersFooters, IWordDocumentWithPageSides, IWordDocumentWithParagraphSpacing, IWordDocumentWithNoteSeparator,
                                           IWordDocumentWithNoteNumbering
{
    /// <summary>Blocks scanned before an on-demand open returns — more than a first screen.</summary>
    public const int OnDemandFirstBlockCount = 100;

    private DocxRandomAccessIndex? _index;                  // null while the on-demand scan is running
    private DocxIncrementalIndexBuilder? _builder;          // null once the index is complete
    private IDocxBlockTable _blocks;
    private readonly string? _sidecarPathToSave;
    private DocxBlockXmlReader _blockReader;            // replaced when a small document's edited body is indexed again (DocxLiveBody)
    private readonly DocxDocumentParts _parts;
    private readonly DocxStyleCascade _styles;
    private readonly DocxBlockHtmlRenderer _renderer;
    private DocxNoteXmlReader _noteReader;
    private WordDocumentFileStream? _releasableFile;   // set by Open(path): released after every window
    private bool _isReadingFromFile;                    // false when the whole text was inflated in memory (small .docx)
    private WordDocumentBlockRenderGuard? _blockRenderGuardField;
    private WordDocumentBlockRenderGuard _blockRenderGuard => _blockRenderGuardField ??= new WordDocumentBlockRenderGuard(FilePath);
    private readonly object _readLock = new();          // one package stream is shared by the block and note readers (and the on-demand scan)
    private readonly Dictionary<(WordDocumentNoteKind kind, int id), DrawnStory> _noteHtmlCache = new();
    private long _noteHtmlCacheCharacters;
    private const long NoteHtmlCacheCharacterLimit = 2_000_000;   // bounded: a few MB of rendered notes, never the part
    private readonly Dictionary<(WordDocumentNoteKind kind, int id), DocxNoteReference> _noteNumbers = new();
    private int _noteReferencesRecorded;                // references already counted into _noteNumbers / the counts
    private int _footnoteCount;
    private int _endnoteCount;

    public string FilePath { get; }
    public bool IsRightToLeft { get; }
    /// <summary>Built on first use (embedded font faces + document defaults): a search or text-only pass never asks for it.</summary>
    public string Stylesheet => _stylesheet ??= _parts.EmbeddedFonts.StylesheetRules() + WordDocumentHtmlStylesheet.Build(_styles.ResolveParagraphStyle(null).RunFormatting, IsRightToLeft);
    private string? _stylesheet;
    public WordIndexDecision Decision { get; }

    /// <summary>The finished index. Throws while an on-demand open is still scanning (see <see cref="CompleteIndex"/>).
    /// Internal: edits read and replace it under the document read lock; a caller outside the library reads it through
    /// <see cref="ReadIndex{T}"/>, which holds that lock.</summary>
    internal DocxRandomAccessIndex Index => _index ?? throw new InvalidOperationException("The index is still being built on demand; call CompleteIndex() first.");

    /// <summary>Reads the finished index under the document read lock (no edit changes it meanwhile). Keep <paramref name="read"/> short and do not keep the index.</summary>
    public T ReadIndex<T>(Func<DocxRandomAccessIndex, T> read) { lock (_readLock) return read(Index); }

    public bool IsIndexComplete => _index is not null;

    /// <summary>Blocks whose position is final.</summary>
    public int KnownBlockCount
    {
        get { lock (_readLock) return _builder?.KnownBlockCount ?? _index!.BlockCount; }
    }

    /// <summary>The block count the reader should lay out: exact when complete, the builder's estimate before.</summary>
    public int ScanAhead(int blocks)
    {
        lock (_readLock)
        {
            if (_builder is not { } builder) return _index!.BlockCount;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                builder.AdvanceUntilKnown((int)Math.Min(int.MaxValue, (long)builder.KnownBlockCount + Math.Max(1, blocks)));
                if (builder.IsBodyScanned) CompleteIndexLocked();
                else RecordNewNoteReferences();
                return _builder?.KnownBlockCount ?? _index!.BlockCount;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The blocks known so far while an on-demand index is scanning (only grows), exact once complete.</summary>
    public int BlockCount => KnownBlockCount;

    public static WordIndexDecision Decide(string filePath, WordIndexPolicy policy) => Decide(filePath, policy, DocxPackageForm.Zip);

    /// <summary>How a .docx-model file is stored: a zip package, a Flat OPC XML file read through <see cref="DocxFlatPackageStream"/>, or a Word 2003 XML file read through <see cref="Word2003PackageStream"/>.</summary>
    internal enum DocxPackageForm { Zip, FlatXml, Word2003Xml }

    /// <summary>The package the .docx reader reads: the zip itself, or a one-file XML format presented as one.</summary>
    private static Stream PackageOver(Stream file, DocxPackageForm form, string filePath) => form switch
    {
        DocxPackageForm.FlatXml => new DocxFlatPackageStream(file, filePath),
        DocxPackageForm.Word2003Xml => new Word2003PackageStream(file, filePath),
        _ => file,
    };

    internal static WordIndexDecision Decide(string filePath, WordIndexPolicy policy, DocxPackageForm form)
    {
        FileStream shared = WordDocumentFileStream.OpenShared(filePath);
        Stream file;
        try { file = PackageOver(shared, form, filePath); }
        catch { shared.Dispose(); throw; }
        using Stream disposed = file;
        long textBytes = DocxRandomAccessIndexBuilder.TextPartsBytes(file);       // body + footnotes + endnotes
        bool hasCachedIndex = DocxRandomAccessIndex.TryLoad(policy.IndexPathFor(filePath), filePath) is not null;
        return policy.Decide(filePath, textBytes, hasCachedIndex);
    }

    public static DocxWindowedDocument Open(string filePath, WordIndexPolicy? policy = null,
                                            IProgress<WordDocumentIndexProgress>? progress = null,
                                            CancellationToken cancellation = default)
        => Open(filePath, DocxPackageForm.Zip, packagePath: filePath, policy, progress, cancellation);

    /// <summary>
    /// The file-system open for every .docx-model file. <paramref name="packagePath"/> is the file read (today always
    /// <paramref name="filePath"/> itself); the index is keyed by, and checked against,
    /// <paramref name="filePath"/>, the document the reader opened, and a change to it is what <see cref="HasSourceChanged"/> reports.
    /// </summary>
    internal static DocxWindowedDocument Open(string filePath, DocxPackageForm form, string packagePath, WordIndexPolicy? policy,
                                              IProgress<WordDocumentIndexProgress>? progress, CancellationToken cancellation)
    {
        Html.WindowsFontFamilies.Begin();
        policy ??= WordIndexPolicy.Default;
        DocxSetAside.PutBack(filePath);
        var info = new FileInfo(filePath);
        string indexPath = policy.IndexPathFor(filePath);
        DocxRandomAccessIndex? cached = DocxRandomAccessIndex.TryLoad(indexPath, filePath);
        var file = new WordDocumentFileStream(packagePath, watchedPath: filePath);
        Stream package = file;
        try
        {
            package = PackageOver(file, form, packagePath);
            // a sidecar made over another reading of this file (an older version's translated package) does not fit this one
            if (form == DocxPackageForm.Word2003Xml && cached is not null && cached.DocumentEntry.CompressionMethod != DocxVirtualPackageStream.DerivedPartMethod) cached = null;
            long textBytes = DocxRandomAccessIndexBuilder.TextPartsBytes(package);
            WordIndexDecision decision = policy.Decide(filePath, textBytes, cached is not null);
            DocxWindowedDocument document;
            if (decision.Mode == WordIndexMode.Sidecar && cached is null && policy.IndexesOnDemand)
                document = OpenOnDemand(package, filePath, decision, info.Length, info.LastWriteTimeUtc.Ticks, progress, indexPath);
            else
            {
                document = OpenFromStream(package, filePath, decision, cached, info.Length, info.LastWriteTimeUtc.Ticks, progress, cancellation);
                if (decision.Mode == WordIndexMode.Sidecar && cached is null) document.Index.Save(indexPath);
            }
            document._releasableFile = file;
            document._isReadingFromFile = decision.Mode == WordIndexMode.Sidecar || cached is not null;
            if (form == DocxPackageForm.Zip && decision.Mode == WordIndexMode.Sidecar) document._sidecarIndexPath = indexPath;
            file.Release();                                   // no handle on the file between windows (Word must be able to save it)
            return document;
        }
        catch
        {
            package.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Host-agnostic entry. <paramref name="package"/> must be seekable and stays open for the
    /// document's lifetime in sidecar mode (it is disposed with the document); in in-memory mode
    /// it is only read during this call. <paramref name="cachedIndex"/> is used when it matches.
    /// <paramref name="indexOnDemand"/>: sidecar mode without a matching cached index returns after
    /// the first blocks and extends the index as blocks are asked for; the host saves
    /// <see cref="Index"/> once <see cref="IsIndexComplete"/>.
    /// </summary>
    public static DocxWindowedDocument OpenFromStream(Stream package, string displayPath, WordIndexDecision decision,
                                                      DocxRandomAccessIndex? cachedIndex, long sourceLength, long sourceLastWriteTicksUtc,
                                                      IProgress<WordDocumentIndexProgress>? progress = null,
                                                      CancellationToken cancellation = default, bool indexOnDemand = false)
    {
        if (cachedIndex is not null && cachedIndex.MatchesSource(sourceLength, sourceLastWriteTicksUtc))
            return OverPackage(displayPath, package, cachedIndex, new DocxDocumentParts(package), decision);
        if (decision.Mode == WordIndexMode.Sidecar && indexOnDemand)
            return OpenOnDemand(package, displayPath, decision, sourceLength, sourceLastWriteTicksUtc, progress, sidecarPathToSave: null);

        var parts = new DocxDocumentParts(package);
        if (decision.Mode == WordIndexMode.InMemory)
        {
            (DocxRandomAccessIndex index, DocxRandomAccessIndexBuilder.InMemoryParts inflated) =
                DocxRandomAccessIndexBuilder.BuildInMemory(package, parts, sourceLength, sourceLastWriteTicksUtc, progress, cancellation);
            if (package is not WordDocumentFileStream) parts.LoadDeferredNow();   // a file stream reopens for a later read; any other stream is read now
            package.Dispose();
            return new DocxWindowedDocument(displayPath, index, null, DocxBlockXmlReader.OverBody(inflated.Body, index, parts),
                                            DocxNoteXmlReader.OverBytes(inflated.Footnotes, index.FootnotesPart, inflated.Endnotes, index.EndnotesPart),
                                            parts, decision, sidecarPathToSave: null);
        }

        DocxRandomAccessIndex built = DocxRandomAccessIndexBuilder.Build(package, parts, sourceLength, sourceLastWriteTicksUtc, progress, cancellation: cancellation);
        return OverPackage(displayPath, package, built, parts, decision);
    }

    private static DocxWindowedDocument OverPackage(string displayPath, Stream package, DocxRandomAccessIndex index, DocxDocumentParts parts, WordIndexDecision decision)
        => new(displayPath, index, null, DocxBlockXmlReader.OverPackage(package, index, parts),
               DocxNoteXmlReader.OverPackage(package, index.FootnotesPart, index.EndnotesPart), parts, decision, sidecarPathToSave: null);

    private static DocxWindowedDocument OpenOnDemand(Stream package, string displayPath, WordIndexDecision decision, long sourceLength,
                                                     long sourceLastWriteTicksUtc, IProgress<WordDocumentIndexProgress>? progress, string? sidecarPathToSave)
    {
        var parts = new DocxDocumentParts(package);
        var builder = new DocxIncrementalIndexBuilder(package, parts, sourceLength, sourceLastWriteTicksUtc, progress);
        builder.AdvanceUntilKnown(OnDemandFirstBlockCount);
        var document = new DocxWindowedDocument(displayPath, null, builder, DocxBlockXmlReader.OverIncrementalBuild(package, builder),
                                                DocxNoteXmlReader.OverIncrementalParts(package, builder.Footnotes, builder.Endnotes),
                                                parts, decision, sidecarPathToSave);
        document._isBuiltThisOpen = true;
        if (builder.IsBodyScanned) document.CompleteIndexLocked();      // a short body: done already
        return document;
    }

    private DocxWindowedDocument(string filePath, DocxRandomAccessIndex? index, DocxIncrementalIndexBuilder? builder,
                                 DocxBlockXmlReader blockReader, DocxNoteXmlReader noteReader,
                                 DocxDocumentParts parts, WordIndexDecision decision, string? sidecarPathToSave)
    {
        FilePath = filePath;
        _index = index;
        _builder = builder;
        _blocks = index is not null ? blockReader.Table : builder!;
        _sidecarPathToSave = sidecarPathToSave;
        _blockReader = blockReader;
        _parts = parts;
        parts.ReadLock = _readLock;                     // the deferred parts read the shared package stream under the document's lock
        _noteReader = noteReader;
        _styles = parts.Styles;
        RecordNewNoteReferences();
        _renderer = new DocxBlockHtmlRenderer(_styles, ResolveNoteLabel, parts.HyperlinkTargets, parts.FootnoteHyperlinkTargets, parts.EndnoteHyperlinkTargets, PictureId)
        {
            RelatedPart = ReadRelatedPart, PictureSize = ReadPictureSize, PartPictureId = PartPictureId,
            FieldContext = DocxFieldProperties.Context(() => new DocxFieldProperties(parts.ReadPartXml, parts.PartNames.Settings), filePath, name => OfOtherBlocks(BookmarkText(name)),
                                                       new FieldLookups(name => OfOtherBlocks(KnownBookmark(name)), () => _index is not null, (block, paragraph) => OfOtherBlocks(_blocks.ParagraphLabelOf(block, paragraph)?.Text is { } text ? WordListLabelHtml.PictureOf(text) is not null ? "\u2022" : text : null), name => OfOtherBlocks(NoteMarkOfBookmark(name)),
                                                                        (style, from, forward) => OfOtherBlocks(StyledParagraph(style, from, forward)), () => OfOtherBlocks(Headings), () => OfOtherBlocks(IndexEntries()), (block, paragraph) => OfOtherBlocks(_blocks.ParagraphLabelOf(block, paragraph)?.Context), name => OfOtherBlocks(ParagraphOfBookmark(name)),
                                                                        (item, itemParagraph, block, paragraph) => OfOtherBlocks(_blocks.ListContextBefore(item, itemParagraph, block, paragraph)))),
        };
        Decision = decision;
        IsRightToLeft = _styles.IsDocumentRightToLeft;
        if (_renderer.FieldContext is { } fieldContext) (fieldContext.IsRightToLeftText, fieldContext.CounterAtBookmark) = (IsRightToLeft, CounterAtBookmark);
        if (WordWindowedDocumentOpener.LoadsEverythingAtOpen) { parts.LoadDeferredNow(); _ = Stylesheet; }
    }

    /// <summary>A field of the block being drawn read other blocks (<see cref="WordDocumentBlockHtml.ReadsOtherBlocks"/>).</summary>
    private bool _readsOtherBlocks;

    private T OfOtherBlocks<T>(T value)
    {
        _readsOtherBlocks = true;
        return value;
    }

    /// <summary>
    /// A note, a header or a footer as it was drawn. It stands through an edit of the body until what it was drawn from is another: LibreOffice, a text
    /// frame is told of a change of its own text node alone (sw/source/core/text/txtfrm.cxx <c>SwTextFrame::SwClientNotify</c>: InvalidateRange_ of the
    /// text put in), and of its note's number when that changes (RES_TXTATR_FTN, sent by ftnidx.cxx UpdateFootnote from the note that moved on).
    /// </summary>
    /// <param name="BodyVersion">The body its fields read (REF, STYLEREF, a list number ...); null: none read it, so no edit of the body changes it.</param>
    /// <param name="Name">The note's number as shown; the story's part.</param>
    /// <param name="Held">The note's XML when this session made or changed it (<see cref="DocxLiveBody.Notes"/>).</param>
    private sealed record DrawnStory(string Html, bool IsProvisional, long? BodyVersion, int StylesVersion, double ColumnWidthPt, double ColumnLeftPt, Html.WordPageBox PageBox, string Name, string? Held);

    private bool Stands(DrawnStory drawn, double columnWidthPt, double columnLeftPt, Html.WordPageBox pageBox, string name, string? held = null) =>
        (drawn.BodyVersion ?? _bodyVersion) == _bodyVersion && drawn.StylesVersion == _styles.Version && drawn.ColumnWidthPt == columnWidthPt && drawn.ColumnLeftPt == columnLeftPt
        && drawn.PageBox == pageBox && drawn.Name == name && ReferenceEquals(drawn.Held, held);

    /// <summary>Counts the index's changes: every edit, undo and redo of the body.</summary>
    private long _bodyVersion;

    /// <summary>For tests: the notes, headers and footers drawn so far.</summary>
    internal int StoriesDrawnForTest { get; private set; }

    /// <summary>The note numbers by id are out of date (an edit moved references): made again at the next ask.</summary>
    private bool _noteNumbersStale;
    /// <summary>The block being drawn (its note references resolve from the index directly), or -1.</summary>
    private int _drawingBlock = -1;

    /// <summary>Makes the note numbers by id again when an edit made them stale (from the index's references).</summary>
    private void EnsureNoteNumbersLocked()
    {
        if (!_noteNumbersStale) return;
        _noteNumbersStale = false;
        _noteNumbers.Clear();
        _noteReferencesRecorded = 0;
        _footnoteCount = 0;
        _endnoteCount = 0;
        RecordNewNoteReferences();
    }

    /// <summary>Counts the note references found since the last call into the number lookup and the per-kind counts.</summary>
    private void RecordNewNoteReferences()
    {
        IReadOnlyList<DocxNoteReference> references = (IReadOnlyList<DocxNoteReference>?)_index?.NoteReferences ?? _builder!.KnownNoteReferences;
        for (; _noteReferencesRecorded < references.Count; _noteReferencesRecorded++)
        {
            DocxNoteReference reference = references[_noteReferencesRecorded];
            _noteNumbers[(reference.Kind, reference.NoteId)] = reference;
            if (reference.Kind == WordDocumentNoteKind.Footnote) _footnoteCount++; else _endnoteCount++;
        }
    }

    /// <summary>
    /// Finishes an on-demand index now (scans the rest of the body and the notes parts) and saves
    /// the sidecar when the document was opened from a path. No-op when already complete.
    /// </summary>
    public DocxRandomAccessIndex CompleteIndex()
    {
        lock (_readLock) return CompleteIndexLocked();
    }

    private DocxRandomAccessIndex CompleteIndexLocked()
    {
        if (_index is not null) return _index;
        DocxIncrementalIndexBuilder builder = _builder!;
        DocxRandomAccessIndex index = builder.Complete();
        // Swap the scan's live tables for the compact table over the finished index (same offsets, recovered per span), and free the scanner.
        _index = index;
        // notes rendered over the partial index may hold fields that read it (REF / NOTEREF): render them again
        _noteHtmlCache.Clear();
        _noteHtmlCacheCharacters = 0;
        _headerFooterHtmlCache.Clear();
        _headerFooterHtmlCacheCharacters = 0;
        _blockReader.CompleteWith(index, _parts);
        _blocks = _blockReader.Table;
        Stream package = _blockReader.Package!;
        _noteReader.Dispose();
        _noteReader = DocxNoteXmlReader.OverPackage(package, index.FootnotesPart, index.EndnotesPart);
        RecordNewNoteReferences();
        _builder = null;
        _headingsSnapshot = null;
        _noteReferences = null;
        if (_sidecarPathToSave is not null)
        {
            try { index.Save(_sidecarPathToSave); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { /* reading goes on; the next open rebuilds */ }
        }
        return index;
    }

    /// <summary>Past the end (a count read before the index completed) it answers 0 instead of throwing.</summary>
    public int EstimatedTextLength(int blockIndex)
    {
        lock (_readLock)
        {
            if (_builder is { } builder) return blockIndex < builder.KnownBlockCount ? builder.BlockTextLengthOf(blockIndex) : builder.AverageTextLength;
            // exact for the blocks whose span was scanned (around the windows read so far), the 64-block group average elsewhere
            return (_blocks as DocxCompactBlockTable)?.KnownTextLength(blockIndex) ?? _index!.EstimatedTextLength(blockIndex);
        }
    }

    /// <summary>
    /// <see cref="EstimatedTextLength"/> of every block at once. The host asks for all of them after an edit, so an edit made meanwhile
    /// waits for this: a sum a 64-block group and the spans held, not a search of the index a block.
    /// </summary>
    int[] IWordDocumentListsTextLengths.EstimatedTextLengths()
    {
        lock (_readLock)
        {
            var lengths = new int[BlockCount];
            if (_builder is not null || _index is not { } index)
            {
                for (int block = 0; block < lengths.Length; block++) lengths[block] = EstimatedTextLength(block);
                return lengths;
            }
            index.EstimatedTextLengths(lengths);
            (_blocks as DocxCompactBlockTable)?.KnownTextLengths(lengths);
            return lengths;
        }
    }

    /// <summary>
    /// The list numbers of a block's paragraphs [<paramref name="firstParagraph"/>, <paramref name="endParagraph"/>) as they are now, for a page that keeps the block drawn when only the
    /// numbers before it changed: a table's rows ask for theirs when they are shown, no row is drawn again. Each is the text of the "list-marker" span with that
    /// <see cref="Html.WordListLabelHtml.ParagraphAttribute"/>. LibreOffice does: a number is told to each text node (SwNumberTree.cxx SwNumberTreeNode::NotifyInvalidChildren),
    /// its text made when the frame that shows it is formatted (ndtxt.cxx SwTextNode::GetNumString). A picture bullet is left out: it is the same at every number.
    /// </summary>
    public IReadOnlyList<(int Paragraph, string Text)> ListNumbers(int blockIndex, int firstParagraph, int endParagraph)
    {
        lock (_readLock)
        {
            if (_index is null || blockIndex < 0 || blockIndex >= _blocks.BlockCount) return [];
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try { return _blocks.ListLabelsOf(blockIndex, firstParagraph, endParagraph).Where(one => Html.WordListLabelHtml.PictureOf(one.Label.Text) is null).Select(one => (one.Paragraph, one.Label.Text)).ToArray(); }
            finally { _releasableFile?.Release(); }
        }
    }

    public IReadOnlyList<WordDocumentBlockHtml> RenderBlocks(int firstBlockIndex, int count)
    {
        lock (_readLock)
        {
            // Only documents that still read the file (index mode) are at risk; a stale in-memory body is still consistent.
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                if (_builder is { } builder)
                {
                    long from = System.Diagnostics.Stopwatch.GetTimestamp();
                    builder.AdvanceUntilKnown(firstBlockIndex + count);     // the on-demand scan reopens the released file like any read
                    if (builder.IsBodyScanned) CompleteIndexLocked();
                    else RecordNewNoteReferences();
                    WordDrawTimes.Add(WordDrawTimes.Step.Scan, from);
                }
                return _blockRenderGuard.Render(firstBlockIndex, count, _blocks.BlockCount, RenderBlocksLocked, _blocks.BlockKindOf);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private List<WordDocumentBlockHtml> RenderBlocksLocked(int firstBlockIndex, int count)
    {
        var result = new List<WordDocumentBlockHtml>(count);
        // The window plus its adjacent paragraphs: border groups and deleted paragraph marks reach one block across the edge
        // (and a chain of joined paragraphs back as far as it goes) — still only blocks next to the window are read.
        var elements = new Dictionary<int, XElement>();
        bool IsParagraphBlock(int blockIndex) => blockIndex >= 0 && blockIndex < _blocks.BlockCount && _blocks.BlockKindOf(blockIndex) == WordDocumentBlockKind.Paragraph;
        int readFirst = IsParagraphBlock(firstBlockIndex - 1) ? firstBlockIndex - 1 : firstBlockIndex;      // one read, one inflate pass
        int readEnd = IsParagraphBlock(firstBlockIndex + count) ? firstBlockIndex + count + 1 : firstBlockIndex + count;
        long readingFrom = System.Diagnostics.Stopwatch.GetTimestamp();
        foreach ((int blockIndex, XElement element) in _blockReader.ReadBlocks(readFirst, readEnd - readFirst)) elements[blockIndex] = element;
        WordDrawTimes.Add(WordDrawTimes.Step.Read, readingFrom);
        XElement? ParagraphAt(int blockIndex)
        {
            if (blockIndex < 0 || blockIndex >= _blocks.BlockCount || _blocks.BlockKindOf(blockIndex) != WordDocumentBlockKind.Paragraph) return null;
            if (!elements.TryGetValue(blockIndex, out XElement? element))
                foreach ((int index, XElement read) in _blockReader.ReadBlocks(blockIndex, 1)) elements[index] = element = read;
            return element is not null && element.Name == DocxStyleCascade.W + "p" ? element : null;
        }
        // the block above (-1) or below (1), past the ends of content controls
        int Over(int blockIndex, int direction)
        {
            do blockIndex += direction; while (blockIndex >= 0 && blockIndex < _blocks.BlockCount && _blocks.BlockKindOf(blockIndex).IsControlEdge());
            return blockIndex;
        }
        // While the index is built: the block drawn goes by the one after it, not read yet. It is told provisional, so the host draws it again once the index is complete.
        bool awaitsNext = false;
        IReadOnlyList<WordDocumentSection>? sections = null;                                    // (a list made anew by each call while the index is built)
        // the paragraph drawn above or below that contextual spacing goes by: a bookmark or an end of a content control between the two draws nothing
        XElement? BlockBeside(int blockIndex, int direction)
        {
            for (blockIndex += direction; blockIndex >= 0 && blockIndex < _blocks.BlockCount; blockIndex += direction)
            {
                int lower = direction < 0 ? blockIndex + 1 : blockIndex;
                // how a section starts stands at its end
                _usedUnknownSection |= _builder is { } builder && IsSectionKnown(builder, lower - 1) && !IsSectionKnown(builder, lower);
                if (WordDocumentPageSetup.StartsOnSamePage(sections ??= Sections, lower)) return null;
                if (_blocks.BlockKindOf(blockIndex).DrawsNothing()) continue;
                if (elements.TryGetValue(blockIndex, out XElement? element) || _blocks.BlockKindOf(blockIndex) == WordDocumentBlockKind.Table) return element;
                foreach ((int index, XElement read) in _blockReader.ReadBlocks(blockIndex, 1)) elements[index] = element = read;
                return element;
            }
            awaitsNext |= _builder is not null && direction > 0;
            return null;
        }
        for (int blockIndex = firstBlockIndex; blockIndex < firstBlockIndex + count && elements.TryGetValue(blockIndex, out XElement? element); blockIndex++)
        {
            // (a control's ends are none for its paragraphs' drawing: LibreOffice reads them as any others, DomainMapper.cxx LN_CT_SdtBlock_sdtContent)
            int groupStart = blockIndex, above = Over(blockIndex, -1);
            while (ParagraphAt(above) is { } joined && DocxBlockHtmlRenderer.HasDeletedParagraphMark(joined)) (groupStart, above) = (above, Over(above, -1));
            XElement[]? mergedBefore = groupStart < blockIndex && element.Name == DocxStyleCascade.W + "p"
                ? Enumerable.Range(groupStart, blockIndex - groupStart).Where(index => !_blocks.BlockKindOf(index).IsControlEdge()).Select(index => elements[index]).ToArray() : null;
            var neighbours = new DocxBlockNeighbours(ParagraphAt(above), ParagraphAt(Over(blockIndex, 1)), mergedBefore, IsFirstInContainer: above < 0);
            int drawnBlock = blockIndex;                                  // the closure's own: the loop's moves on
            Func<int, XElement?> beside = direction => BlockBeside(direction < 0 ? groupStart : drawnBlock, direction);
            if (_renderer.FieldContext is { } fieldContext) (fieldContext.UsedIncompleteIndex, fieldContext.HasCounted) = (false, false);
            _usedUnknownSection = false;
            _readsOtherBlocks = false;
            awaitsNext = _builder is not null && blockIndex == _blocks.BlockCount - 1;         // borders joined below, as .doc
            DrawAtBlockLocked(blockIndex);
            string html;
            _drawingBlock = blockIndex;
            DocxBlockListLabel[] labels = _blocks.ListLabelsOf(blockIndex);
            try { html = _renderer.Render(element, labels, neighbours with { OpenFields = _blocks.OpenFieldsAt(groupStart), Beside = beside }); }
            finally { _drawingBlock = -1; }
            _usedUnknownSection |= _isSectionUnknown && (_renderer.UsedSection || WordWholeWords.HasObject(html));       // (its words go by the column's width)
            bool showsCounter = _renderer.FieldContext?.HasCounted == true;
            IReadOnlyList<WordDocumentNoteHtml> notes = RenderNotesOf(blockIndex);
            result.Add(new WordDocumentBlockHtml(blockIndex, _blocks.BlockKindOf(blockIndex), Html.WordParagraphFloats.Finish(html, WordDocumentPageSetup.OneColumnWidthPointsAt(sections ??= Sections, blockIndex), _styles.ResolveParagraphStyle(null).RunFormatting), notes, _renderer.FieldContext?.UsedIncompleteIndex == true || _usedUnknownSection || awaitsNext)
            {
                ListId = OneListOf(labels),
                ListLevels = labels.Aggregate(0, (levels, one) => levels | one.Label.CountedLevels),
                ReadsOtherBlocks = _readsOtherBlocks || HoldsNoteDrawnFrom(groupStart, above, blockIndex),
                ShowsCounter = showsCounter,
            });
        }
        return result;
    }

    /// <summary>A note's reference stands in the text of a paragraph before <paramref name="block"/> that is drawn in it (its mark deleted: from <paramref name="groupStart"/> on; a drop cap: <paramref name="above"/>): its number is not among the block's own notes.</summary>
    private bool HoldsNoteDrawnFrom(int groupStart, int above, int block) =>
        groupStart < block && !_blocks.NoteReferencesInBlocks(groupStart, block - 1).IsEmpty || above >= 0 && !_blocks.NoteReferencesInBlocks(above, above).IsEmpty && DrawsInNextLocked(above);

    /// <summary>The list all the numbers in <paramref name="labels"/> are counted in; null: none has a number, or they are of several lists.</summary>
    private static int? OneListOf(DocxBlockListLabel[] labels)
    {
        int? list = null;
        foreach (DocxBlockListLabel one in labels)
        {
            if (one.Label.CountedLevels == 0) continue;
            if (list is not null && list != one.Label.ListId) return null;
            list = one.Label.ListId;
        }
        return list;
    }

    /// <summary>What is drawn next stands at block <paramref name="blockIndex"/> (a note: its reference does): in its section's text column, its fields read from there.</summary>
    private void DrawAtBlockLocked(int blockIndex)
    {
        if (_renderer.FieldContext is { } fieldContext) (fieldContext.CurrentBlock, fieldContext.CurrentParagraph) = (blockIndex, null);
        IReadOnlyList<WordDocumentSection> sections = Sections;
        _renderer.ColumnWidthPt = WordDocumentPageSetup.TextWidthPointsAt(sections, blockIndex);
        _renderer.ColumnLeftPt = WordDocumentPageSetup.ColumnLeftPointsAt(sections, blockIndex);
        // a section's page setup comes at its end: until the index is there, a size in percent stays the saved one and what was drawn is fetched again
        _isSectionUnknown = _builder is { } builder && !IsSectionKnown(builder, blockIndex);
        _renderer.PageBox = _isSectionUnknown ? default : WordDocumentPageSetup.PageBoxAt(sections, blockIndex);
        _renderer.UsedSection = false;
    }

    /// <summary>Notes [firstNoteIndex, +count) of the known references, each read on demand from its part (the same bounded cache as the blocks' notes).</summary>
    public IReadOnlyList<WordDocumentNoteHtml> RenderNotes(int firstNoteIndex, int count)
    {
        lock (_readLock)
        {
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                IReadOnlyList<DocxNoteReference> references = (IReadOnlyList<DocxNoteReference>?)_index?.NoteReferences ?? _builder!.KnownNoteReferences;
                (int first, int end) = WordDocumentNoteWindow.Clamp(firstNoteIndex, count, references.Count);
                var notes = new List<WordDocumentNoteHtml>(end - first);
                for (int i = first; i < end; i++)
                {
                    DocxNoteReference reference = references[i];
                    DrawAtBlockLocked(reference.BlockIndex);
                    notes.Add(RenderNote(reference));
                }
                return notes;
            }
            finally { _releasableFile?.Release(); }
        }
    }


    /// <summary><see cref="WordWindowedDocumentHostExtensions.RenderBlocks(IWordWindowedDocument, int, int, bool)"/> without the note
    /// bodies: each block's notes carry their keys (kind, number, label) and an empty body - nothing of a note is rendered.</summary>
    IReadOnlyList<WordDocumentBlockHtml> IWordDocumentRendersNoteKeys.RenderBlocksWithNoteKeys(int firstBlockIndex, int count)
    {
        lock (_readLock)
        {
            _rendersNoteBodies = false;
            try { return RenderBlocks(firstBlockIndex, count); }
            finally { _rendersNoteBodies = true; }
        }
    }

    private bool _rendersNoteBodies = true;

    /// <summary>The notes a block references, rendered — what a Word-style notes pane shows for the visible text.</summary>
    private IReadOnlyList<WordDocumentNoteHtml> RenderNotesOf(int blockIndex)
    {
        ReadOnlySpan<DocxNoteReference> references = _blocks.NoteReferencesInBlocks(blockIndex, blockIndex);
        if (references.IsEmpty) return [];
        var notes = new List<WordDocumentNoteHtml>(references.Length);
        foreach (DocxNoteReference reference in references) notes.Add(RenderNote(reference));
        return notes;
    }

    /// <summary>
    /// One note as the notes pane shows it. Provisional (<see cref="WordDocumentNoteHtml.IsProvisional"/>) when its label or
    /// its fields read what the partial index does not know yet: the note's own flags, merged back into the block's.
    /// </summary>
    private WordDocumentNoteHtml RenderNote(DocxNoteReference reference)
    {
        bool outerSection = _usedUnknownSection, outerFields = _renderer.FieldContext?.UsedIncompleteIndex == true;
        _usedUnknownSection = false;
        if (_renderer.FieldContext is { } context) context.UsedIncompleteIndex = false;
        string label = NoteLabel(reference);
        bool blockReadsOthers = _readsOtherBlocks;
        _readsOtherBlocks = false;
        (string html, bool bodyProvisional) = _rendersNoteBodies ? RenderNoteBody(reference, label) : ("", false);
        bool isProvisional = _usedUnknownSection || bodyProvisional, readsOthers = _readsOtherBlocks;
        _readsOtherBlocks |= blockReadsOthers;
        _usedUnknownSection = outerSection || _usedUnknownSection;
        if (_renderer.FieldContext is { } after) after.UsedIncompleteIndex = outerFields || after.UsedIncompleteIndex || bodyProvisional;
        return new WordDocumentNoteHtml(reference.Kind, reference.Number, label, html, isProvisional) { ReadsOtherBlocks = readsOthers };
    }

    /// <summary>One note read on demand from its part (never the whole part), rendered, kept in a size-bounded cache with its provisional flag
    /// (a cached body drawn over the partial index stays provisional; the cache is dropped once the index completes).</summary>
    private (string html, bool isProvisional) RenderNoteBody(DocxNoteReference reference, string label)
    {
        // a note made or edited in this session is held by the live body (its part does not have it yet)
        string? held = _live is { } live && live.Notes.TryGetValue((reference.Kind, reference.NoteId), out string? xml) ? xml : null;
        bool isCached = _noteHtmlCache.TryGetValue((reference.Kind, reference.NoteId), out DrawnStory? cached);
        if (isCached && Stands(cached!, _renderer.ColumnWidthPt, _renderer.ColumnLeftPt, _renderer.PageBox, label, held))
        {
            _readsOtherBlocks = cached!.BodyVersion is not null;
            return (cached.Html, cached.IsProvisional);
        }
        StoriesDrawnForTest++;
        XElement? body = held is not null ? XElement.Parse(held) : _noteReader.Read(reference.Kind, reference.NoteId);
        bool outerSection = _renderer.UsedSection;
        _renderer.UsedSection = false;
        string html = body is null ? "" : _renderer.RenderNote(body, reference.Kind, label);
        bool usedUnknown = _isSectionUnknown && _renderer.UsedSection, isProvisional = usedUnknown || _renderer.FieldContext?.UsedIncompleteIndex == true;
        _renderer.UsedSection |= outerSection;
        _usedUnknownSection |= usedUnknown;
        if (_noteHtmlCacheCharacters + html.Length > NoteHtmlCacheCharacterLimit) { _noteHtmlCache.Clear(); _noteHtmlCacheCharacters = 0; }
        else if (isCached) _noteHtmlCacheCharacters -= cached!.Html.Length;
        _noteHtmlCache[(reference.Kind, reference.NoteId)] = new DrawnStory(html, isProvisional, _readsOtherBlocks ? _bodyVersion : null, _styles.Version,
                                                                            _renderer.ColumnWidthPt, _renderer.ColumnLeftPt, _renderer.PageBox, label, held);
        _noteHtmlCacheCharacters += html.Length;
        return (html, isProvisional);
    }

    /// <summary>
    /// The id of a picture in a rendered block: its part's letter (m main, f footnotes, e endnotes) and its r:embed - only for
    /// a picture relationship whose part a browser can show. Nothing is read here; <see cref="ReadPicture"/> reads the bytes.
    /// </summary>
    private string? PictureId(WordDocumentNoteKind? part, string relationshipId)
        => PicturePartsOf(part).TryGetValue(relationshipId, out string? partName) && WordPictureHtml.ContentTypeOf(partName) is not null
            ? (part switch { null => "m", WordDocumentNoteKind.Footnote => "f", _ => "e" }) + ":" + relationshipId
            : null;

    private IReadOnlyDictionary<string, string> PicturePartsOf(WordDocumentNoteKind? part) => part switch
    {
        null => _parts.ImageParts,
        WordDocumentNoteKind.Footnote => _parts.FootnoteImageParts,
        _ => _parts.EndnoteImageParts,
    };

    /// <inheritdoc/>
    /// <remarks>Only a picture relationship of the document or its notes resolves (never an arbitrary package entry); the one
    /// entry is read from the package on a short shared open.</remarks>
    public WordDocumentPicture? ReadPicture(string pictureId)
    {
        if (pictureId is not { Length: > 2 } || pictureId[1] != ':') return null;
        if (pictureId.StartsWith(DocxEmbeddedFonts.FontIdPrefix, StringComparison.Ordinal))
        {
            // an embedded font face (only a part the font table names resolves), de-obfuscated
            lock (_readLock)
            {
                if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
                try { return _parts.EmbeddedFonts.Read(pictureId, _parts.ReadPartBytes); }
                finally { _releasableFile?.Release(); }
            }
        }
        if (pictureId[0] == 'x')
        {
            // a picture of a diagram drawing part: only an image relationship of that part resolves
            int hash = pictureId.LastIndexOf('#');
            if (hash < 3) return null;
            string sourcePart = pictureId.Substring(2, hash - 2), relationshipId = pictureId.Substring(hash + 1);
            if (!RelatedPartsOf(null).Values.Any(p => p.PartName == sourcePart) && !IsHeaderFooterMadeByEdit(sourcePart)
                || !RelationshipsOf(sourcePart).TryGetValue(relationshipId, out var target) || !target.Type.EndsWith("/image", StringComparison.OrdinalIgnoreCase)) return null;
            lock (_readLock)
            {
                if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
                try { return WordPictureHtml.Picture(target.PartName, _parts.ReadPartBytes(target.PartName)); }
                finally { _releasableFile?.Release(); }
            }
        }
        WordDocumentNoteKind? part = pictureId[0] switch { 'm' => null, 'f' => WordDocumentNoteKind.Footnote, 'e' => WordDocumentNoteKind.Endnote, _ => (WordDocumentNoteKind?)255 };
        if (part == (WordDocumentNoteKind)255) return null;
        if (!PicturePartsOf(part).TryGetValue(pictureId.Substring(2), out string? partName)) return null;
        lock (_readLock)
        {
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try { return WordPictureHtml.Picture(partName, _parts.ReadPartBytes(partName)); }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <inheritdoc/>
    /// <remarks>docProps/core.xml and docProps/app.xml only, on a short shared open (a Flat OPC file's virtual package carries
    /// them too; a Word 2003 XML file's translated package has none).</remarks>
    public WordDocumentProperties ReadProperties()
    {
        lock (_readLock)
        {
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try { return DocxDocumentProperties.Read(_parts.ReadPartXml); }
            finally { _releasableFile?.Release(); }
        }
    }

    // ── drawing text for search: what a SmartArt drawing or chart shows, fed after its block's own text ──

    private readonly List<string> _referenceDrawingIds = new();

    private void FeedDrawing(WordDocumentNoteKind? part, string relationshipId, WordDocumentSearchMatcher matcher)
    {
        if (DocxDrawingParts.SearchText(id => ReadRelatedPart(part, id), relationshipId, _styles.Theme) is not { Length: > 0 } text) return;
        foreach (string line in text.Split('\n'))
        {
            matcher.Separator();
            matcher.Feed(line.AsSpan());
        }
    }


    // ── drawing parts (charts, diagrams) and their pictures, read when a block that names them is rendered ──

    private readonly Dictionary<string, XDocument?> _relatedPartCache = new(StringComparer.Ordinal);   // bounded: a few drawings' parts
    private readonly Dictionary<string, Dictionary<string, (string Type, string PartName)>> _partRelationshipsCache = new(StringComparer.Ordinal);
    private const int RelatedPartCacheLimit = 16;

    private IReadOnlyDictionary<string, (string Type, string PartName)> RelatedPartsOf(WordDocumentNoteKind? part) => part switch
    {
        null => _parts.RelatedParts,
        WordDocumentNoteKind.Footnote => _parts.FootnoteRelatedParts,
        _ => _parts.EndnoteRelatedParts,
    };

    /// <summary>A part a drawing in <paramref name="part"/> names by r:id (chart, diagram data / drawing), parsed; read on demand, a few kept.</summary>
    private (string Type, string PartName, XDocument Xml)? ReadRelatedPart(WordDocumentNoteKind? part, string relationshipId)
    {
        if (!RelatedPartsOf(part).TryGetValue(relationshipId, out var related)) return null;
        lock (_readLock)
        {
            if (!_relatedPartCache.TryGetValue(related.PartName, out XDocument? xml))
            {
                if (_relatedPartCache.Count >= RelatedPartCacheLimit) _relatedPartCache.Clear();
                xml = _parts.ReadPartXml(related.PartName);
                _relatedPartCache[related.PartName] = xml;
            }
            return xml is null ? null : (related.Type, related.PartName, xml);
        }
    }

    /// <summary>The relationships of any part (a diagram drawing's pictures), read once each, a few kept.</summary>
    private Dictionary<string, (string Type, string PartName)> RelationshipsOf(string partName)
    {
        lock (_readLock)
        {
            if (IsRelationshipsHeldLocked(partName, out System.Xml.Linq.XElement? held)) return DocxDocumentParts.RelatedPartsIn(held, partName);
            if (_partRelationshipsCache.TryGetValue(partName, out var relationships)) return relationships;
            if (_partRelationshipsCache.Count >= RelatedPartCacheLimit) _partRelationshipsCache.Clear();
            return _partRelationshipsCache[partName] = _parts.ReadRelationshipsOf(partName);
        }
    }

    private bool IsHeaderFooterMadeByEdit(string partName)
    {
        lock (_readLock) return _live is not null && _index is { } index && Array.IndexOf(index.HeaderFooterParts, partName) >= 0;
    }

    /// <summary>Whether an edit made or changed the part's relationships (a header copied for the first page): those then stand, not the file's.</summary>
    private bool IsRelationshipsHeldLocked(string partName, out System.Xml.Linq.XElement? root)
    {
        root = null;
        if (_live is not { } live || !live.Parts.TryGetValue(new DocxPartKey(DocxPackagePartNames.RelationshipsPartName(partName)), out DocxLiveBody.HeldPart? held)) return false;
        if (held.Now is { } text) root = System.Xml.Linq.XElement.Parse(text);
        return true;
    }

    /// <summary>A picture's id when it is named by another part (a diagram drawing): "x:" part name "#" r:id; null unless a browser can show it.</summary>
    private string? PartPictureId(string partName, string relationshipId)
        => RelationshipsOf(partName).TryGetValue(relationshipId, out var target) && target.Type.EndsWith("/image", StringComparison.OrdinalIgnoreCase)
           && WordPictureHtml.ContentTypeOf(target.PartName) is not null ? "x:" + partName + "#" + relationshipId : null;

    /// <summary>A picture's original size in points (for tiled fills): its pixels at its resolution (WordPictureSize).</summary>
    private (double WidthPt, double HeightPt)? ReadPictureSize(WordDocumentNoteKind? part, string relationshipId)
    {
        if (!PicturePartsOf(part).TryGetValue(relationshipId, out string? partName)) return null;
        lock (_readLock) return WordPictureSize.Read(_parts.ReadPartBytes(partName));
    }

    private (int number, string label)? ResolveNoteLabel(WordDocumentNoteKind kind, int noteId)
    {
        // a reference in the block being drawn: its number and block straight from the index (O(log n) over an edited body)
        if (_drawingBlock >= 0 && _index is not null)
            foreach (DocxNoteReference own in _blocks.NoteReferencesInBlocks(_drawingBlock, _drawingBlock))
                if (own.Kind == kind && own.NoteId == noteId) return (own.Number, NoteLabel(own));
        EnsureNoteNumbersLocked();
        return _noteNumbers.TryGetValue((kind, noteId), out DocxNoteReference reference) ? (reference.Number, NoteLabel(reference)) : null;
    }

    /// <summary>The number Word prints for a note: its section's w:footnotePr / w:endnotePr (<see cref="WordDocumentNoteNumbering"/>).</summary>
    private string NoteLabel(DocxNoteReference reference)
    {
        // A section's w:footnotePr / w:endnotePr come at its END: while the index has not reached the note's section, the
        // label uses the defaults and the block is drawn provisionally, so the host fetches it again once the index is final
        // (WordDocumentBlockHtml.IsProvisional - the same refresh as fields that need the whole index). No second pass over
        // the body on the open path (a pre-pass cost the 87 MB sample 0.6-0.9 s of its first open).
        if (_builder is { } builder && !IsSectionKnown(builder, reference.BlockIndex)) _usedUnknownSection = true;
        return NoteNumbering().Label(reference.Kind, reference.Number, reference.BlockIndex, NotesBefore);
    }

    /// <summary>Set when something was drawn that goes by a section's properties the index has not read yet (a note's label, a drawing's size in percent or side, whether a paragraph stands right below the one before it); reset per block.</summary>
    private bool _usedUnknownSection;
    /// <summary>The section of the block being drawn is one the index has not reached the end of.</summary>
    private bool _isSectionUnknown;

    private static bool IsSectionKnown(DocxIncrementalIndexBuilder builder, int blockIndex)
    {
        IReadOnlyList<int> lastBlocks = builder.KnownSectionLastBlocks;
        return lastBlocks.Count > 0 && blockIndex <= lastBlocks[lastBlocks.Count - 1];
    }

    /// <summary>The sections' note numbering; while the index is building, blocks past the last section read so far take the
    /// defaults until their w:sectPr is reached (a section's properties come at its end in document.xml).</summary>
    private WordDocumentNoteNumbering NoteNumbering()
    {
        if (_noteNumbering is { } cached) return cached;
        bool isFinal = _builder is null;
        IReadOnlyList<int> lastBlocks = isFinal ? _index!.SectionLastBlocks : _builder!.KnownSectionLastBlocks;
        var footnotes = new List<WordDocumentNoteNumberRule>(isFinal ? _index!.SectionFootnoteRules : _builder!.KnownSectionFootnoteRules);
        var endnotes = new List<WordDocumentNoteNumberRule>(isFinal ? _index!.SectionEndnoteRules : _builder!.KnownSectionEndnoteRules);
        var firstBlocks = new List<int>(lastBlocks.Count + 1);
        for (int i = 0; i < lastBlocks.Count; i++) firstBlocks.Add(i == 0 ? 0 : lastBlocks[i - 1] + 1);
        if (!isFinal)
        {
            firstBlocks.Add(lastBlocks.Count == 0 ? 0 : lastBlocks[lastBlocks.Count - 1] + 1);
            footnotes.Add(WordDocumentNoteNumberRule.FootnoteDefault);
            endnotes.Add(WordDocumentNoteNumberRule.EndnoteDefault);
        }
        var numbering = new WordDocumentNoteNumbering(firstBlocks, footnotes, endnotes);
        if (isFinal) _noteNumbering = numbering;
        return numbering;
    }
    private WordDocumentNoteNumbering? _noteNumbering;

    /// <inheritdoc/>
    public WordDocumentNoteNumberRule FootnoteRuleAt(int blockIndex)
    {
        lock (_readLock) return NoteNumbering().SectionOf(WordDocumentNoteKind.Footnote, blockIndex).rule;
    }

    /// <summary>Auto-numbered notes of a kind in the blocks before <paramref name="blockIndex"/>: the last such reference's running number.</summary>
    private int NotesBefore(WordDocumentNoteKind kind, int blockIndex)
    {
        if (_index?.NumberedNotesBefore(kind, blockIndex) is { } counted) return counted;
        IReadOnlyList<DocxNoteReference> references = (IReadOnlyList<DocxNoteReference>?)_index?.NoteReferences ?? _builder!.KnownNoteReferences;
        int low = 0, high = references.Count;
        while (low < high) { int middle = (low + high) >> 1; if (references[middle].BlockIndex < blockIndex) low = middle + 1; else high = middle; }
        for (int i = low - 1; i >= 0; i--)
            if (references[i].Kind == kind && references[i].Number > 0) return references[i].Number;
        return 0;
    }

    /// <summary>
    /// From the index — captured during the scan, so a reopen reads no blocks for the TOC. While an
    /// on-demand open is scanning: the headings of the blocks known so far.
    /// </summary>
    public IReadOnlyList<WordDocumentHeading> Headings
    {
        get
        {
            // under the lock: the index lists them at the first ask, from the block-record tree an edit may be changing
            lock (_readLock)
            {
                if (_index is { } index) return index.Headings;
                if (_builder is not { } builder) return _index!.Headings;
                IReadOnlyList<WordDocumentHeading> known = builder.KnownHeadings;
                if (_headingsSnapshot is null || _headingsSnapshot.Length != known.Count) _headingsSnapshot = known.ToArray();
                return _headingsSnapshot;
            }
        }
    }
    private WordDocumentHeading[]? _headingsSnapshot;

    /// <summary>
    /// The text a bookmark marks, for a REF field Word saved without a result: from w:bookmarkStart to its w:bookmarkEnd (same
    /// w:id) within the block that holds the start, or to the block's end; null when the bookmark does not exist.
    /// </summary>
    private IReadOnlyList<(int block, string code)> IndexEntries()
        => ((IReadOnlyList<string>?)_index?.IndexEntries ?? _builder!.KnownIndexEntries).Select(FieldLookups.ParseEntry).ToList();

    /// <summary>A bookmark's block from what the index knows now - never scanning on (a lookup during a render).</summary>
    private int? KnownBookmark(string name) => _index is { } index ? index.BlockOfBookmark(name) : _builder!.FindKnownBookmark(name);

    /// <summary>Which paragraph of its block the bookmark starts in (the block is read for it, as for its text); null: the block is a paragraph.</summary>
    private int? ParagraphOfBookmark(string name)
    {
        if (KnownBookmark(name) is not { } block || _blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph) return null;
        foreach ((int _, XElement read) in _blockReader.ReadBlocks(block, 1)) return DocxBlockParagraphs.OfBookmark(read, name);
        return null;
    }

    /// <summary>NOTEREF: the label of the first note referenced in the bookmark's block.</summary>
    private string? NoteMarkOfBookmark(string name)
    {
        if (KnownBookmark(name) is not { } block) return null;
        // the reference straight from its block (numbered by the records), no lookup by id
        foreach (DocxNoteReference reference in _blocks.NoteReferencesInBlocks(block, block)) return NoteLabel(reference);
        return null;
    }

    /// <summary>STYLEREF: the nearest paragraph in the style (by the index's per-block style ids), backward from a block or forward after it.</summary>
    private (int block, string text)? StyledParagraph(string styleName, int from, bool forward)
    {
        if (_styles.StyleIdByName(styleName) is not { } styleId) return null;
        int count = _blocks.BlockCount;
        for (int block = forward ? from + 1 : Math.Min(from, count - 1); forward ? block < count : block >= 0; block += forward ? 1 : -1)
        {
            if (_blocks.StyleIdOf(block) != styleId) continue;
            foreach ((int _, XElement read) in _blockReader.ReadBlocks(block, 1)) return (block, DocxBlockHtmlRenderer.PlainText(read));
        }
        return null;
    }

    private string? BookmarkText(string name) => ReadBookmark(name, out _);

    private int? CounterAtBookmark(string counter, string bookmark) => ReadBookmark(bookmark, out var counters) is null ? null : counters?.ValueOf(counter);

    private string? ReadBookmark(string name, out Fields.WordFieldSequenceCounters? counters)
    {
        counters = null;
        if (KnownBookmark(name) is not { } block) return null;
        XElement? element = null;
        string? openFields;
        lock (_readLock)
        {
            foreach ((int _, XElement read) in _blockReader.ReadBlocks(block, 1)) element = read;
            openFields = _blocks.OpenFieldsAt(block);
        }
        return element is null ? null : ReadBookmark(element, name, block, openFields, _renderer.FieldContext, out counters);
    }

    /// <summary>REF's text of bookmark <paramref name="name"/> inside its block (<paramref name="block"/>, <paramref name="openFields"/>: the
    /// fields open and the counters where it starts): what shows between its start and its end - a caption's number counted, not the saved one
    /// (LibreOffice updates the number fields before the references that copy their text: DocumentTimerManager.cxx DoIdleJobs, UpdateExpFields
    /// then UpdateRefFields). Deleted runs are left out; "" when the block has no start of that name. Shared with the quick search's read.</summary>
    internal static string BookmarkTextIn(XElement element, string name, int block, string? openFields, Fields.WordFieldContext? context)
        => ReadBookmark(element, name, block, openFields, context, out _);

    /// <summary>As BookmarkTextIn; <paramref name="counters"/>: as they stand at the bookmark's end (or its block's), null when not read.</summary>
    internal static string ReadBookmark(XElement element, string name, int block, string? openFields, Fields.WordFieldContext? context, out Fields.WordFieldSequenceCounters? counters)
    {
        counters = null;
        XNamespace w = element.Name.Namespace;
        XElement? start = element.Descendants(w + "bookmarkStart").FirstOrDefault(b => (string?)b.Attribute(w + "name") == name);
        if (start is null) return "";
        string? id = (string?)start.Attribute(w + "id");
        var text = new System.Text.StringBuilder();
        // a bookmark around a reference to itself, or to one around this: the saved text ends the round
        bool isMetAgain = context is null || context.BookmarksRead.Contains(name);
        var fields = isMetAgain ? null : new Fields.WordFieldStack(context) { Counters = new Fields.WordFieldSequenceCounters() };
        fields?.Restore(openFields);
        bool isInside = false;
        int? drawnBlock = context?.CurrentBlock;
        Func<int?>? drawnParagraph = context?.CurrentParagraph;
        XElement? reading = null;                                  // where the field being ended stands
        context?.BookmarksRead.Add(name);
        if (context is not null) (context.CurrentBlock, context.CurrentParagraph) = (block, () => DocxBlockParagraphs.Of(element, reading));
        try { Read(element); }
        finally
        {
            context?.BookmarksRead.RemoveAt(context.BookmarksRead.Count - 1);
            if (context is not null) (context.CurrentBlock, context.CurrentParagraph) = (drawnBlock, drawnParagraph);
        }
        counters = fields?.Counters;
        return text.ToString();

        void Show(string shown) { if (isInside && (fields is null || fields.Route(shown) == Fields.WordFieldTextRoute.Visible)) text.Append(shown); }
        void ShowOutput(Fields.WordFieldOutput output, bool shows) { if (isInside && shows && output.Text is { } computed) text.Append(computed); }
        void SeparateField() { if (fields!.Separate() is { } output) ShowOutput(output, fields.OutputShows); }
        void EndField() { if (fields!.End(out _) is { } output) ShowOutput(output, fields.Route() == Fields.WordFieldTextRoute.Visible); }

        // false: the bookmark's end was met
        bool Read(XElement parent)
        {
            foreach (XElement node in parent.Elements())
            {
                if (node == start) { isInside = true; continue; }
                if (isInside && node.Name == w + "bookmarkEnd" && (string?)node.Attribute(w + "id") == id) return false;
                reading = node;
                bool isWord = node.Name.Namespace == w;
                switch (isWord ? node.Name.LocalName : "")
                {
                    case "del": case "moveFrom": case "pPr": case "rPr": break;
                    case "t": Show(node.Value); break;
                    case "tab": Show("\t"); break;
                    case "instrText": fields?.AppendInstruction(node.Value); break;
                    case "fldChar" when fields is not null:
                        switch ((string?)node.Attribute(w + "fldCharType"))
                        {
                            case "begin": fields.Begin(DocxBlockHtmlRenderer.IsOn(node.Attribute(w + "dirty")), DocxBlockHtmlRenderer.IsOn(node.Attribute(w + "fldLock")), DocxBlockHtmlRenderer.FormFieldState(node)); break;
                            case "separate": SeparateField(); break;
                            case "end": EndField(); break;
                        }
                        break;
                    case "fldSimple" when fields is not null:
                        fields.Begin(DocxBlockHtmlRenderer.IsOn(node.Attribute(w + "dirty")), DocxBlockHtmlRenderer.IsOn(node.Attribute(w + "fldLock")));
                        fields.AppendInstruction((string?)node.Attribute(w + "instr") ?? "");
                        if (DocxBlockHtmlRenderer.HasSimpleFieldResult(node))
                        {
                            SeparateField();
                            if (!Read(node)) return false;
                        }
                        EndField();
                        break;
                    default:
                        if (!Read(node)) return false;
                        break;
                }
            }
            return true;
        }
    }

    /// <summary>Page text width per section from the index; while scanning, the sections ended so far.</summary>
    public int? FindBookmark(string name)
    {
        lock (_readLock)
        {
            if (_index is { } index) return index.BlockOfBookmark(name);
            DocxIncrementalIndexBuilder builder = _builder!;
            try
            {
                // scan on only until the bookmark turns up (a target near the start costs nothing more)
                while (true)
                {
                    if (builder.FindKnownBookmark(name) is { } block) return block;
                    if (!builder.AdvanceOneChunk()) break;
                }
                CompleteIndexLocked();
                return _index!.BlockOfBookmark(name);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    public IReadOnlyList<WordDocumentSection> Sections
    {
        get
        {
            if (_index is { } index) return _sections ??= WordDocumentPageSetup.FromSectionEnds(index.SectionLastBlocks, index.SectionLayouts, index.SectionFootnoteRules);
            lock (_readLock)
            {
                if (_builder is not { } builder) return _sections ??= WordDocumentPageSetup.FromSectionEnds(_index!.SectionLastBlocks, _index.SectionLayouts, _index.SectionFootnoteRules);
                return WordDocumentPageSetup.FromSectionEnds(builder.KnownSectionLastBlocks.ToArray(), builder.KnownSectionLayouts.ToArray(), builder.KnownSectionFootnoteRules.ToArray());
            }
        }
    }
    private IReadOnlyList<WordDocumentSection>? _sections;

    /// <inheritdoc/>
    /// <remarks>The block after the last w:sectPr the index has read (<see cref="IsSectionKnown"/>).</remarks>
    public int SettledBlockCount
    {
        get
        {
            lock (_readLock)
            {
                if (_builder is not { } builder) return _index!.BlockCount;
                if (!builder.IsSectionPrescanned)
                {
                    if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
                    try { builder.PrescanSections(); }
                    finally { _releasableFile?.Release(); }
                }
                IReadOnlyList<int> lastBlocks = builder.KnownSectionLastBlocks;
                return lastBlocks.Count == 0 ? 0 : lastBlocks[lastBlocks.Count - 1] + 1;
            }
        }
    }

    // ── headers and footers (the paged view): one story read and rendered on its own when asked for ──

    /// <inheritdoc/>
    /// <remarks>settings.xml w:evenAndOddHeaders (<see cref="DocxCompatibilitySettings.HasEvenAndOddHeaders"/>), read at open, or as an edit set it.</remarks>
    public bool HasEvenAndOddHeaders { get { lock (_readLock) return HasEvenAndOddLocked(); } }

    /// <inheritdoc/>
    /// <remarks>settings.xml w:mirrorMargins (<see cref="DocxCompatibilitySettings.HasMirrorMargins"/>), read at open.</remarks>
    public bool HasMirrorMargins => _parts.Compatibility.HasMirrorMargins;

    private (bool isRead, string? html) _footnoteSeparator;

    /// <summary>The footnotes part's w:type="separator" note rendered once (<see cref="IWordDocumentWithNoteSeparator"/>).</summary>
    public string? RenderFootnoteSeparator()
    {
        lock (_readLock)
        {
            if (_footnoteSeparator.isRead) return _footnoteSeparator.html;
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                XElement? separator = _noteReader.ReadFootnoteSeparator();
                string? html = separator is null ? null : _renderer.RenderNote(separator, WordDocumentNoteKind.Footnote, "");
                _footnoteSeparator = (true, html is { Length: > 0 } ? html : null);
                return _footnoteSeparator.html;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>No w:doNotUseHTMLParagraphAutoSpacing (<see cref="IWordDocumentWithParagraphSpacing"/>).</summary>
    public bool UsesLargerParagraphSpacing => !_parts.Compatibility.DoesNotUseHtmlParagraphAutoSpacing;

    private readonly Dictionary<int, DrawnStory> _headerFooterHtmlCache = new();
    private long _headerFooterHtmlCacheCharacters;
    private const long HeaderFooterHtmlCacheCharacterLimit = 1_000_000;   // bounded: a document has a few stories, each small

    /// <summary>The package part of header / footer story <paramref name="id"/> (1-based), or null.</summary>
    private string? HeaderFooterPart(int id)
    {
        IReadOnlyList<string> parts = (IReadOnlyList<string>?)_index?.HeaderFooterParts ?? _builder!.KnownHeaderFooterParts;
        return id >= 1 && id <= parts.Count ? parts[id - 1] : null;
    }

    /// <inheritdoc/>
    /// <remarks>
    /// Reads only the story's own part (header1.xml …: a few KB) and renders its top-level paragraphs and tables with the body's
    /// renderer machinery: styles, list labels (counted within the story), fields (PAGE / NUMPAGES / SECTIONPAGES as page
    /// placeholders), links and pictures through the part's own relationships (word/_rels/header1.xml.rels: a picture's id is
    /// "x:" part "#" r:id, which <see cref="ReadPicture"/> resolves). Kept in a size-bounded cache.
    /// </remarks>
    public WordDocumentHeaderFooterHtml? RenderHeaderFooter(int id)
    {
        lock (_readLock)
        {
            if (HeaderFooterPart(id) is not { } partName) return null;
            WordDocumentSection section = StorySection(id);
            (double width, double left) = StoryColumn(section);
            bool isCached = _headerFooterHtmlCache.TryGetValue(id, out DrawnStory? cached);
            if (isCached && Stands(cached!, width, left, Html.WordPageBox.Of(section), partName)) return new WordDocumentHeaderFooterHtml(id, cached!.Html);
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                StoriesDrawnForTest++;
                _readsOtherBlocks = false;
                // drawings collapsed to their layout first, as a body block's or a note's bytes are (DocxXmlFragment.Parse); a malformed part keeps what precedes its first error
                XElement? root = null;
                if (HeaderFooterBytesNowLocked(partName) is { } bytes) root = StoryRoot(bytes);
                (string html, bool isProvisional) = root is null ? ("", false) : RenderStory(partName, root, section);
                if (!isProvisional)
                {
                    if (_headerFooterHtmlCacheCharacters + html.Length > HeaderFooterHtmlCacheCharacterLimit) { _headerFooterHtmlCache.Clear(); _headerFooterHtmlCacheCharacters = 0; }
                    else if (isCached) _headerFooterHtmlCacheCharacters -= cached!.Html.Length;
                    _headerFooterHtmlCache[id] = new DrawnStory(html, false, _readsOtherBlocks ? _bodyVersion : null, _styles.Version, width, left, Html.WordPageBox.Of(section), partName, null);
                    _headerFooterHtmlCacheCharacters += html.Length;
                }
                return new WordDocumentHeaderFooterHtml(id, html);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private static XElement? StoryRoot(byte[] bytes)
    {
        ArraySegment<byte> stripped = DocxDrawingStripper.Strip(bytes, 0, bytes.Length);
        return WordDocumentXml.LoadPartKeepingContentBeforeFirstError(() => new MemoryStream(stripped.Array!, stripped.Offset, stripped.Count, writable: false))?.Root;
    }

    /// <summary>The first section showing story <paramref name="id"/>: its text column is the one a floating object in the story is placed against.</summary>
    private WordDocumentSection StorySection(int id)
    {
        IReadOnlyList<WordDocumentSection> sections = Sections;
        foreach (WordDocumentSection section in sections)
        {
            WordDocumentHeaderFooterSet stories = section.Headers;
            if (stories.HeaderDefault == id || stories.HeaderFirst == id || stories.HeaderEven == id || stories.FooterDefault == id || stories.FooterFirst == id || stories.FooterEven == id) return section;
        }
        return sections[0];
    }

    private static (double WidthPt, double LeftPt) StoryColumn(WordDocumentSection section) =>
        (section.TextWidthTwips / 20.0, section.ColumnLeftTwips >= 0 ? section.ColumnLeftTwips / 20.0 : -1);

    /// <summary>A w:hdr / w:ftr's blocks rendered in order, as the body's are (border groups and deleted paragraph marks across its own paragraphs).</summary>
    /// <param name="section">The section whose text column the story is laid out in.</param>
    private (string html, bool isProvisional) RenderStory(string partName, XElement root, WordDocumentSection section)
    {
        IReadOnlyDictionary<string, string> hyperlinks = IsRelationshipsHeldLocked(partName, out XElement? held) ? DocxDocumentParts.HyperlinkTargetsIn(held) : _parts.ReadHyperlinkTargetsOf(partName);
        (double width, double left) = StoryColumn(section);
        var renderer = new DocxBlockHtmlRenderer(_styles, ResolveNoteLabel, hyperlinks, pictures: (_, relationshipId) => PartPictureId(partName, relationshipId))
        {
            RelatedPart = (_, relationshipId) => ReadRelatedPartOf(partName, relationshipId),
            PictureSize = (_, relationshipId) => RelationshipsOf(partName).TryGetValue(relationshipId, out var target) ? WordPictureSize.Read(_parts.ReadPartBytes(target.PartName)) : null,
            PartPictureId = PartPictureId,
            FieldContext = _renderer.FieldContext,
            ColumnWidthPt = width,
            ColumnLeftPt = left,
            PageBox = Html.WordPageBox.Of(section),
        };
        Fields.WordFieldContext? context = _renderer.FieldContext;
        int? savedBlock = context?.CurrentBlock;
        bool savedIncomplete = context?.UsedIncompleteIndex ?? false;
        if (context is not null) { context.CurrentBlock = null; context.UsedIncompleteIndex = false; }
        try
        {
            XElement[] blocks = root.Elements().ToArray();
            renderer.FindStoryFrames(blocks);
            DocxDocumentParts.DocxListLabeller labeller = _parts.CreateListLabeller();     // a story's lists count within the story
            XNamespace w = DocxStyleCascade.W;
            XElement? ParagraphAt(int index) => index >= 0 && index < blocks.Length && blocks[index].Name == w + "p" ? blocks[index] : null;
            var html = new System.Text.StringBuilder();
            for (int index = 0; index < blocks.Length; index++)
            {
                XElement block = blocks[index];
                var labels = new List<DocxBlockListLabel>();
                int paragraph = -1;
                foreach ((XElement element, bool isMergedAway) in DocxBlockParagraphs.In(block))
                {
                    paragraph++;
                    XElement? properties = element.Element(w + "pPr");
                    string? styleId = (string?)properties?.Element(w + "pStyle")?.Attribute(w + "val");
                    if (isMergedAway || properties is null) continue;
                    XElement? numbering = properties?.Element(w + "numPr");
                    int numId = int.TryParse((string?)numbering?.Element(w + "numId")?.Attribute(w + "val"), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int n) ? n : -1;
                    int level = int.TryParse((string?)numbering?.Element(w + "ilvl")?.Attribute(w + "val"), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int l) ? l : 0;
                    if (labeller.Resolve(styleId, numId, level) is { } label) labels.Add(new DocxBlockListLabel(paragraph, label));
                }
                int groupStart = index, drawnBlock = index;
                while (ParagraphAt(groupStart - 1) is { } joined && DocxBlockHtmlRenderer.HasDeletedParagraphMark(joined)) groupStart--;
                XElement[]? mergedBefore = groupStart < index && block.Name == w + "p" ? blocks.Skip(groupStart).Take(index - groupStart).ToArray() : null;
                var neighbours = new DocxBlockNeighbours(ParagraphAt(groupStart - 1), ParagraphAt(index + 1), mergedBefore, IsFirstInContainer: groupStart == 0,
                                                         Beside: direction => DocxBlockHtmlRenderer.BlockBeside(blocks, direction < 0 ? groupStart : drawnBlock, direction, null));
                html.Append(WordParagraphFloats.Hoist(renderer.Render(block, labels, neighbours)));
            }
            // (the whole story is one formatting context: an object of one paragraph stands beside the next one's text too)
            return (WordWholeWords.Mark(html.ToString(), width, _styles.ResolveParagraphStyle(null).RunFormatting), context?.UsedIncompleteIndex == true);
        }
        finally
        {
            if (context is not null) { context.CurrentBlock = savedBlock; context.UsedIncompleteIndex = savedIncomplete; }
        }
    }

    /// <summary>A part a drawing in another part (a header) names by r:id, parsed; through the same small cache as the body's.</summary>
    private (string Type, string PartName, XDocument Xml)? ReadRelatedPartOf(string sourcePartName, string relationshipId)
    {
        if (!RelationshipsOf(sourcePartName).TryGetValue(relationshipId, out var related)) return null;
        lock (_readLock)
        {
            if (!_relatedPartCache.TryGetValue(related.PartName, out XDocument? xml))
            {
                if (_relatedPartCache.Count >= RelatedPartCacheLimit) _relatedPartCache.Clear();
                xml = _parts.ReadPartXml(related.PartName);
                _relatedPartCache[related.PartName] = xml;
            }
            return xml is null ? null : (related.Type, related.PartName, xml);
        }
    }

    /// <summary>The page breaks Word saved (w:lastRenderedPageBreak) - while an on-demand open is scanning, those of the blocks known so far.</summary>
    public IReadOnlyList<WordDocumentPageAnchor> PageAnchors
    {
        get
        {
            lock (_readLock) return _index is { } index ? index.PageAnchors : _builder is { } builder ? builder.KnownPageAnchors.ToArray() : _index!.PageAnchors;
        }
    }

    public (int footnotes, int endnotes) NoteCounts
    {
        get { lock (_readLock) return NoteCountsLocked(); }
    }

    private (int footnotes, int endnotes) NoteCountsLocked()
    {
        if (_index?.NoteReferenceCounts is { } counted) return counted;     // edited records: the tree's totals, O(1)
        EnsureNoteNumbersLocked();
        return (_footnoteCount, _endnoteCount);
    }

    /// <summary>Every note reference in body order — while an on-demand open is scanning, those of the blocks known so far.</summary>
    public IReadOnlyList<WordDocumentNoteReference> NoteReferences
    {
        get
        {
            lock (_readLock)
            {
                if (_index is not null && _noteReferences is not null) return _noteReferences;      // an edit that moves them drops them
                IReadOnlyList<DocxNoteReference> references = (IReadOnlyList<DocxNoteReference>?)_index?.NoteReferences ?? _builder!.KnownNoteReferences;
                if (_noteReferences is null || _noteReferences.Length != references.Count)
                    _noteReferences = references.Select(r => new WordDocumentNoteReference(r.Kind, r.Number, r.BlockIndex)).ToArray();
                return _noteReferences;
            }
        }
    }
    private WordDocumentNoteReference[]? _noteReferences;

    /// <summary>
    /// Scans blocks [fromBlock, fromBlock + maxBlocksToScan) for the query: one contiguous read of their bytes from the
    /// index (one inflate pass), each block's w:t text fed to the matcher straight from the bytes - no XElement, no
    /// rendering. Note bodies are in their own parts and are not read: a block counts only its own text (its HTML shows just
    /// the note's reference mark; notes are searched apart, <see cref="SearchNotes"/>). While an on-demand index is building, the scan extends it as far as asked, exactly as
    /// <see cref="RenderBlocks"/> does; <see cref="WordDocumentSearchBatch.ReachedEnd"/> only once it is complete.
    /// </summary>
    public WordDocumentSearchBatch Search(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan)
        => ((IWordDocumentSearchScan)this).ScanBlocks(new WordDocumentSearchMatcher(query, options), fromBlock, maxBlocksToScan);

    /// <summary>The product block scan, shared with <see cref="WordDocumentText"/> (one text path, <see cref="IWordDocumentSearchScan"/>).</summary>
    WordDocumentSearchBatch IWordDocumentSearchScan.ScanBlocks(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan)
        => SearchWith(matcher, fromBlock, maxBlocksToScan, DocxSearchTextMode.Bytes);

    /// <summary>How a search batch reads block text: the byte scanner (the product), the XmlReader reference over the index ranges (golden checks), not at all (profiling the index-range read / the raw search read alone).</summary>
    internal enum DocxSearchTextMode { Bytes, ReferenceXmlReader, ReadBytesOnly, ReadSearchBytesOnly }

    /// <summary>Blocks per raw search read: bounds the bytes one read holds (~1 MB on the sample) whatever the batch size.</summary>
    private static int SearchPieceBlocks => SearchPieceBlocksForTest ?? 1000;
    /// <summary>For tests: batches this small, so that what a search does at their edges is met.</summary>
    internal static int? SearchPieceBlocksForTest;

    internal WordDocumentSearchBatch Search(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan, DocxSearchTextMode mode)
        => SearchWith(new WordDocumentSearchMatcher(query, options), fromBlock, maxBlocksToScan, mode);

    /// <summary>The same scan with a caller's matcher (<see cref="WordDocumentText"/> captures the text through it).</summary>
    internal WordDocumentSearchBatch SearchWith(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan, DocxSearchTextMode mode)
    {
        if (matcher.IsEmpty) return WordDocumentSearchBatch.Nothing;
        fromBlock = Math.Max(0, fromBlock);
        lock (_readLock)
        {
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                // the index was built by this open and is complete: these blocks are read again from it - a known re-read (IndexWithText counts it)
                using WordDocumentRereads.Scope reread = _isBuiltThisOpen && _builder is null ? WordDocumentRereads.Reread() : default;
                int wantedEnd = (int)Math.Min(int.MaxValue, (long)fromBlock + Math.Max(1, maxBlocksToScan));
                // the batch that ends the body scan still reads its blocks from the scan's held bytes; the index completes after it
                // (completed first, the finished table would inflate the batch again from a checkpoint)
                bool completesAfterBatch = false;
                if (_builder is { } builder)
                {
                    // the scan keeps this batch's bytes, however big its blocks, until the batch is read (then only its last 1 MB)
                    builder.HoldFrom(fromBlock < builder.KnownBlockCount ? builder.BlockStartOffset(fromBlock) : builder.ScannedBytes);
                    builder.AdvanceUntilKnown(wantedEnd);
                    RecordNewNoteReferences();
                    completesAfterBatch = builder.IsBodyScanned;
                }
                int known = _blocks.BlockCount;
                int end = Math.Min(known, wantedEnd);
                var hits = new List<int>();
                var counts = new List<int>();
                var provisional = new SortedSet<int>();   // a field read the partial index (RenderBlocks' IsProvisional)
                if (_renderer.FieldContext is { } startContext) startContext.UsedIncompleteIndex = false;
                if (fromBlock < end)
                {
                    _searchText ??= new DocxSearchTextScanner(_blocks.RootOpenTag);
                    _searchFields ??= new DocxSearchFields(_renderer.FieldContext);
                    _searchText.Fields = _searchFields;
                    long pieceStartOffset = -1;            // a byte piece's start in the part while it is scanned: hit block starts are recorded
                    var pieceHitStarts = new List<long>();  // to verify the scanner's numbering if the piece fails
                    IEnumerator<(int Block, int Level)>? headings = null;    // of the piece being fed: its counters run on over the blocks
                    void BlockEnded(int blockIndex)
                    {
                        if (headings?.Current.Block == blockIndex + 1)
                        {
                            _searchFields!.Heading(headings.Current.Level);
                            if (!headings.MoveNext()) headings = null;
                        }
                        List<string> drawings = mode == DocxSearchTextMode.ReferenceXmlReader ? _referenceDrawingIds : _searchText!.DrawingRelationshipIds;
                        foreach (string drawing in drawings) FeedDrawing(null, drawing, matcher);
                        drawings.Clear();
                        if (_renderer.FieldContext is { } fieldContext)
                        {
                            if (fieldContext.UsedIncompleteIndex) { provisional.Add(blockIndex); fieldContext.UsedIncompleteIndex = false; }
                            fieldContext.CurrentBlock = blockIndex + 1;   // REF \p reads the field's block
                        }
                        if (matcher.Count > 0)
                        {
                            hits.Add(blockIndex);
                            counts.Add(matcher.Count);
                            if (pieceStartOffset >= 0) pieceHitStarts.Add(pieceStartOffset + _searchText!.CurrentBlockStart);
                        }
                        matcher.Reset();
                    }
                    int scanFrom = fromBlock;
                    // the finished index: the scanner finds the block boundaries in raw reads (no span scan), a bounded
                    // piece at a time so a huge batch never holds more than a piece's bytes
                    if (_blocks is DocxCompactBlockTable compact && mode is DocxSearchTextMode.Bytes or DocxSearchTextMode.ReadSearchBytesOnly)
                    {
                        while (scanFrom < end)
                        {
                            int pieceEnd = Math.Min(end, scanFrom + SearchPieceBlocks);
                            (byte[] buffer, int start, int length) = compact.ReadSearchBytes(scanFrom, pieceEnd, out long startOffset, out bool isEndExact);
                            if (mode == DocxSearchTextMode.ReadSearchBytesOnly) { scanFrom = pieceEnd; continue; }
                            int hitsBefore = hits.Count;
                            pieceHitStarts.Clear();
                            pieceStartOffset = startOffset;
                            matcher.Reset();
                            _searchText.DrawingRelationshipIds.Clear();
                            _searchFields.Restore(_blocks.OpenFieldsAt(scanFrom));      // the fields open where the piece starts
                            headings = compact.HeadingsIn(scanFrom + 1, pieceEnd).GetEnumerator();
                            if (!headings.MoveNext()) headings = null;
                            if (_renderer.FieldContext is { } pieceContext) pieceContext.CurrentBlock = scanFrom;
                            WordSearchBlocksResult result = _searchText.FeedBlocks(buffer.AsSpan(start, length), scanFrom, pieceEnd, matcher, BlockEnded, out long stoppedAt);
                            pieceStartOffset = -1;
                            headings = null;
                            WordSearchPieceVerdict verdict = WordSearchPiece.Judge(result, isEndExact, stoppedAt, length);
                            if (verdict == WordSearchPieceVerdict.FallBackFromFailedBlock)
                            {
                                // the rest block by block, from the index's ranges; hits the scan reported from that block on are dropped.
                                // The hits before it stand only when the scanner's numbering agrees with the index there (the failing
                                // block and every hit block start where the index says); a drift redoes the whole piece.
                                scanFrom = WordSearchPiece.FallBackBlock(scanFrom, (int)stoppedAt, startOffset + _searchText.CurrentBlockStart,
                                                                         hits, pieceHitStarts, hitsBefore, compact.BlockStartOffset);
                                int keep = hits.FindIndex(hitsBefore, hit => hit >= scanFrom);
                                if (keep >= 0) { hits.RemoveRange(keep, hits.Count - keep); counts.RemoveRange(keep, counts.Count - keep); }
                                break;
                            }
                            if (verdict == WordSearchPieceVerdict.RedoPiece)
                            {
                                // the scanner's blocks are not the index's (Done on bytes that run on to the next anchor, Stopped
                                // inside bytes that end exactly at the piece's end): redo the piece the slow way, so no hit is mis-numbered
                                hits.RemoveRange(hitsBefore, hits.Count - hitsBefore);
                                counts.RemoveRange(hitsBefore, counts.Count - hitsBefore);
                                break;
                            }
                            if (result == WordSearchBlocksResult.Stopped) compact.RememberSearchResume(pieceEnd, startOffset + stoppedAt);
                            scanFrom = pieceEnd;
                        }
                    }
                    if (scanFrom < end)
                    {
                        (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) = _blockReader.ReadBlockBytes(scanFrom, end - scanFrom);
                        if (mode is DocxSearchTextMode.ReadBytesOnly or DocxSearchTextMode.ReadSearchBytesOnly) blocks.Clear();
                        if (mode == DocxSearchTextMode.ReferenceXmlReader) _referenceSearchText ??= new WordXmlSearchText(_blocks.RootOpenTag);
                        foreach ((int blockIndex, int start, int length) in blocks)
                        {
                            matcher.Reset();
                            _searchText.DrawingRelationshipIds.Clear();
                            _referenceDrawingIds.Clear();
                            _searchFields.Restore(_blocks.OpenFieldsAt(blockIndex));
                            if (_renderer.FieldContext is { } blockContext) blockContext.CurrentBlock = blockIndex;
                            if (mode == DocxSearchTextMode.ReferenceXmlReader) _referenceSearchText!.FeedOoxml(bytes, start, length, matcher, _referenceDrawingIds, _searchFields);
                            else _searchText.Feed(bytes, start, length, matcher);
                            BlockEnded(blockIndex);
                        }
                    }
                }
                if (completesAfterBatch && Math.Max(end, fromBlock) >= _blocks.BlockCount) CompleteIndexLocked();   // the last blocks read: complete (an earlier batch leaves the held bytes for the next)
                return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromBlock), _index is not null, _blocks.BlockCount, provisional);
            }
            finally
            {
                // a batch that needed an oversize buffer (a huge block) drops back to the normal size
                (_blocks as DocxCompactBlockTable)?.ShrinkSearchBuffer();
                _builder?.HoldFrom(-1);         // the batch is read: the scan keeps only its last bytes again
                _releasableFile?.Release();
            }
        }
    }

    /// <summary>The notes' direct text (<see cref="IWordDocumentNoteTextScan"/>): each note's bytes from its part, fed to the body's
    /// byte scanner with the note's label at its w:footnoteRef - no XElement, no HTML.</summary>
    WordDocumentSearchBatch IWordDocumentNoteTextScan.ScanNotes(WordDocumentSearchMatcher matcher, int fromNote, int maxNotes)
    {
        fromNote = Math.Max(0, fromNote);
        lock (_readLock)
        {
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                bool isComplete = _index is not null;
                IReadOnlyList<DocxNoteReference> references = (IReadOnlyList<DocxNoteReference>?)_index?.NoteReferences ?? _builder!.KnownNoteReferences;
                int end = (int)Math.Min(references.Count, (long)fromNote + Math.Max(1, maxNotes));
                var hits = new List<int>();
                var counts = new List<int>();
                var provisional = new SortedSet<int>();
                for (int i = fromNote; i < end; i++)
                {
                    DocxNoteReference reference = references[i];
                    if (_noteReader.ReadBytes(reference.Kind, reference.NoteId) is not { } note) continue;
                    if (FeedNoteText(reference, note.rootOpenTag, note.bytes, matcher)) provisional.Add(i);
                    if (matcher.Count > 0) { hits.Add(i); counts.Add(matcher.Count); }
                }
                return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromNote), isComplete, references.Count, provisional);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    bool IWordDocumentNoteTextScan.CaptureNotesDuringIndex(Action<int, string, bool>? onNote)
    {
        lock (_readLock)
        {
            if (_builder is not { } builder) return false;
            _capturedNoteText = onNote;
            Action<int, long, long>? footnotes = null, endnotes = null;
            if (onNote is not null)
            {
                footnotes = (id, start, end) => CaptureScannedNote(WordDocumentNoteKind.Footnote, id, start, end);
                endnotes = (id, start, end) => CaptureScannedNote(WordDocumentNoteKind.Endnote, id, start, end);
            }
            if (builder.Footnotes is { } footnotePart) footnotePart.NoteScanned = footnotes;
            if (builder.Endnotes is { } endnotePart) endnotePart.NoteScanned = endnotes;
            return true;
        }
    }

    private Action<int, string, bool>? _capturedNoteText;
    private Dictionary<long, int>? _firstNoteIndexById;     // (kind, note id) -> its first reference's index; a note referenced again is rare

    /// <summary>A note the index pass has just read from its part (<see cref="DocxIncrementalNotesPart.NoteScanned"/>, under the
    /// read lock): its text, from the bytes the pass still holds. Only once the body is scanned (every reference known, every
    /// label final); a note met before that is left to the caller's read after the pass.</summary>
    private void CaptureScannedNote(WordDocumentNoteKind kind, int noteId, long start, long end)
    {
        if (_capturedNoteText is not { } onNote || _builder is not { IsBodyScanned: true } builder) return;
        IReadOnlyList<DocxNoteReference> references = builder.KnownNoteReferences;
        if (_firstNoteIndexById is null)
        {
            _firstNoteIndexById = new Dictionary<long, int>(references.Count);
            for (int i = references.Count - 1; i >= 0; i--) _firstNoteIndexById[NoteKey(references[i].Kind, references[i].NoteId)] = i;
        }
        if (!_firstNoteIndexById.TryGetValue(NoteKey(kind, noteId), out int first)) return;      // no reference shows it
        if (_noteReader.ReadRange(kind, start, end) is not { } note) return;
        _noteReferenceCounts ??= CountReferences(references);
        bool isReferencedAgain = _noteReferenceCounts.ContainsKey(NoteKey(kind, noteId));
        for (int index = first; index >= 0; index = isReferencedAgain ? LaterIndex(references, index, kind, noteId) : -1)
        {
            WordDocumentSearchMatcher matcher = WordDocumentSearchMatcher.ForTextCapture();
            bool isProvisional = FeedNoteText(references[index], note.rootOpenTag, note.bytes, matcher);
            onNote(index, matcher.Count > 0 ? matcher.CapturedText(matcher.Count) : "", isProvisional);
        }
    }

    private static long NoteKey(WordDocumentNoteKind kind, int noteId) => (long)kind << 32 | (uint)noteId;

    private Dictionary<long, int>? _noteReferenceCounts;     // only notes referenced more than once

    private static Dictionary<long, int> CountReferences(IReadOnlyList<DocxNoteReference> references)
    {
        var seen = new HashSet<long>();
        var repeated = new Dictionary<long, int>();
        foreach (DocxNoteReference reference in references)
        {
            long key = NoteKey(reference.Kind, reference.NoteId);
            if (!seen.Add(key)) repeated[key] = repeated.TryGetValue(key, out int count) ? count + 1 : 2;
        }
        return repeated;
    }

    private static int LaterIndex(IReadOnlyList<DocxNoteReference> references, int index, WordDocumentNoteKind kind, int noteId)
    {
        for (int i = index + 1; i < references.Count; i++) if (references[i].Kind == kind && references[i].NoteId == noteId) return i;
        return -1;
    }

    /// <summary>One note's text into <paramref name="matcher"/> (reset first); true when it is provisional (its label's section or a
    /// field needed what the partial index does not know yet) - the flags <see cref="RenderNote"/> sets.</summary>
    private bool FeedNoteText(DocxNoteReference reference, string rootOpenTag, byte[] bytes, WordDocumentSearchMatcher matcher)
    {
        bool outerSection = _usedUnknownSection;
        _usedUnknownSection = false;
        if (_renderer.FieldContext is { } context) { context.UsedIncompleteIndex = false; context.CurrentBlock = reference.BlockIndex; }
        DocxSearchTextScanner scanner = reference.Kind == WordDocumentNoteKind.Footnote
            ? _footnoteText ??= new DocxSearchTextScanner(rootOpenTag)
            : _endnoteText ??= new DocxSearchTextScanner(rootOpenTag);
        _noteFields ??= new DocxSearchFields(_renderer.FieldContext, counts: false);
        _noteFields.Restore((string?)null);
        scanner.Fields = _noteFields;
        scanner.NoteMark = NoteLabel(reference);
        scanner.DrawingRelationshipIds.Clear();
        matcher.Reset();
        scanner.Feed(bytes, 0, bytes.Length, matcher);
        foreach (string drawing in scanner.DrawingRelationshipIds) FeedDrawing(reference.Kind, drawing, matcher);
        scanner.DrawingRelationshipIds.Clear();
        bool isProvisional = _usedUnknownSection || _renderer.FieldContext?.UsedIncompleteIndex == true;
        _usedUnknownSection = outerSection;
        if (_renderer.FieldContext is { } after) after.UsedIncompleteIndex = false;
        return isProvisional;
    }

    private DocxSearchTextScanner? _footnoteText, _endnoteText;
    private DocxSearchFields? _noteFields;

    /// <summary>The notes search, apart from the blocks' (see <see cref="IWordWindowedDocument.SearchNotes"/>).</summary>
    public WordDocumentSearchBatch SearchNotes(string query, WordDocumentSearchOptions options, int fromNote, int maxNotesToScan)
        => WordDocumentNoteSearch.Search(this, query, options, fromNote, maxNotesToScan);

    private DocxSearchTextScanner? _searchText;
    private bool _isBuiltThisOpen;     // the index was built by this open (not loaded from a sidecar)

    bool IWordDocumentNoteTextScan.NotesReadByIndexPass => _isBuiltThisOpen;
    private DocxSearchFields? _searchFields;
    private WordXmlSearchText? _referenceSearchText;

    public bool HasSourceChanged
    {
        get
        {
            if (_releasableFile is not { HasSourceChanged: true } file) return false;
            lock (_readLock) return file.HasSourceChanged;       // (a file written again as it was is known under the lock)
        }
    }

    public void Dispose()
    {
        EndHeldFinds();
        lock (_readLock)
        {
            _noteReader.Dispose();
            _blockReader.Dispose();
            _livePackage?.Dispose();
            _live?.DisposeHeld();
            _tableRows = null;
            _carried?.Dispose();
            _savedHistory?.Dispose();
            _journal?.Dispose();
        }
    }
}
