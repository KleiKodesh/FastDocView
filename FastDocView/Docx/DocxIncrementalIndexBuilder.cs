using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// The sidecar index pass of <see cref="DocxRandomAccessIndexBuilder.Build"/>, pulled by the reader
/// instead of run in one go: it owns the body's inflater + <see cref="DocxBodyBlockScanner"/> and is
/// advanced synchronously, in the caller's thread, one 256 KB chunk at a time, only as far as a
/// request needs ("until block N is known"). The first open of a big document therefore shows text
/// after a chunk or two; the full pass is paid only when the reader goes to the end (or the host
/// calls <see cref="Complete"/>). The notes parts are pulled the same way, as far as the notes
/// referenced so far (<see cref="DocxIncrementalNotesPart"/>).
///
/// While incomplete it serves <see cref="IDocxBlockTable"/> over the blocks known so far — a block
/// is known once the next one has started (or the body has ended): only then are its byte range,
/// text length and heading final. Same chunks, same checkpoints, same scanner as the one-go build,
/// so <see cref="Complete"/> returns an index identical to <see cref="DocxRandomAccessIndexBuilder.Build"/>.
/// </summary>
internal sealed class DocxIncrementalIndexBuilder : IDocxBlockTable
{
    private readonly long _sourceLength;
    private readonly long _sourceLastWriteTicksUtc;
    private readonly IProgress<WordDocumentIndexProgress>? _progress;
    private readonly long _totalBytes;
    private readonly DocxEntryInflationCursor _bodyCursor;
    private readonly DocxBodyBlockScanner _scanner;

    /// <summary>The XE / TA entries met so far ("block U+0001 code").</summary>
    public IReadOnlyList<string> KnownIndexEntries => _scanner.IndexEntries;
    private readonly DocxIndexAnchorRecorder _anchors;
    private readonly DocxIncrementalNotesPart? _footnotes;
    private readonly DocxIncrementalNotesPart? _endnotes;
    private bool _isBodyScanned;
    private readonly Func<DocxNotesPartIndex?, DocxNotesPartIndex?, DocxNamedIds> _namedWithoutDefinition;
    private string? _rootOpenTag;

    public ZipEntryLocation BodyEntry { get; }
    private readonly string _documentPartName;
    public IReadOnlyList<DeflateCheckpoint> BodyCheckpoints => _bodyCursor.Checkpoints;
    public DocxIncrementalNotesPart? Footnotes => _footnotes;
    public DocxIncrementalNotesPart? Endnotes => _endnotes;

    /// <summary>Set by <see cref="Complete"/>; identical to a one-go build.</summary>
    public DocxRandomAccessIndex? CompletedIndex { get; private set; }

    public DocxIncrementalIndexBuilder(Stream package, DocxDocumentParts parts, long sourceLength, long sourceLastWriteTicksUtc,
                                       IProgress<WordDocumentIndexProgress>? progress = null,
                                       long checkpointSpanBytes = DocxRandomAccessIndexBuilder.DefaultCheckpointSpanBytes)
    {
        _sourceLength = sourceLength;
        _sourceLastWriteTicksUtc = sourceLastWriteTicksUtc;
        _progress = progress;
        _documentPartName = parts.PartNames.Document;
        BodyEntry = DocxRandomAccessIndexBuilder.LocateDocumentEntry(package, parts.PartNames);
        ZipEntryLocation? footnotes = DocxRandomAccessIndexBuilder.LocateTextEntry(package, parts.PartNames.Footnotes);
        ZipEntryLocation? endnotes = DocxRandomAccessIndexBuilder.LocateTextEntry(package, parts.PartNames.Endnotes);
        _totalBytes = BodyEntry.UncompressedSize + (footnotes?.UncompressedSize ?? 0) + (endnotes?.UncompressedSize ?? 0);
        _bodyCursor = new DocxEntryInflationCursor(package, BodyEntry, checkpointSpanBytes, snapToSparseBoundaries: true);
        DocxDocumentParts.DocxListLabeller labeller = parts.CreateListLabeller();
        _scanner = new DocxBodyBlockScanner(labeller, parts.Styles.HeadingLevelOf, parts.Compatibility, parts.HeaderFooterPartOf);
        _anchors = new DocxIndexAnchorRecorder(_scanner);
        _package = package;
        _namedWithoutDefinition = (inFootnotes, inEndnotes) => DocxRandomAccessIndexBuilder.NamedWithoutDefinition(parts, _scanner, inFootnotes, inEndnotes);
        _createSectionScanner = () => new DocxBodyBlockScanner(parts.CreateListLabeller(), parts.Styles.HeadingLevelOf, parts.Compatibility, parts.HeaderFooterPartOf);
        _footnotes = footnotes is null ? null : new DocxIncrementalNotesPart(package, footnotes, checkpointSpanBytes);
        _endnotes = endnotes is null ? null : new DocxIncrementalNotesPart(package, endnotes, checkpointSpanBytes);
    }

    public bool IsComplete => CompletedIndex is not null;

    /// <summary>Blocks whose range and metadata are final: all but the one still being scanned.</summary>
    private readonly Dictionary<string, int> _knownBookmarks = new(StringComparer.Ordinal);
    private int _bookmarksSeen;

    /// <summary>A bookmark found so far (its block), or null: the scanner's list is folded into a lookup as it grows.</summary>
    public int? FindKnownBookmark(string name)
    {
        for (; _bookmarksSeen < _scanner.BookmarkNames.Count; _bookmarksSeen++)
        {
            string seen = _scanner.BookmarkNames[_bookmarksSeen];
            if (!_knownBookmarks.ContainsKey(seen)) _knownBookmarks[seen] = _scanner.BookmarkBlocks[_bookmarksSeen];
        }
        return _knownBookmarks.TryGetValue(name, out int block) && block < KnownBlockCount ? block : null;
    }

    /// <summary>Scans one more chunk of the body (false once the body is scanned) - lets a lookup advance only as far as it needs.</summary>
    public bool AdvanceOneChunk()
    {
        if (_isBodyScanned) return false;
        AdvanceBodyOneChunk();
        return true;
    }

    public int KnownBlockCount => _scanner.BodyEndOffset >= 0 ? _scanner.BlockStartOffsets.Count : Math.Max(0, _scanner.BlockStartOffsets.Count - 1);


    /// <summary>Average text length of the blocks known so far — the stand-in for blocks not reached yet.</summary>
    public int AverageTextLength
    {
        get
        {
            int known = KnownBlockCount;
            if (known == 0) return 0;
            for (; _textLengthSumBlocks < known; _textLengthSumBlocks++) _textLengthSum += _scanner.BlockTextLengths[_textLengthSumBlocks];
            return (int)(_textLengthSum / known);
        }
    }
    private long _textLengthSum;
    private int _textLengthSumBlocks;

    /// <summary>Scans on until at least <paramref name="blockCount"/> blocks are known or the body ends.</summary>
    public void AdvanceUntilKnown(int blockCount)
    {
        while (!_isBodyScanned && KnownBlockCount < blockCount) AdvanceBodyOneChunk();
    }

    /// <summary>Scans the rest of the body and the notes parts and builds the finished index (idempotent).</summary>
    public DocxRandomAccessIndex Complete()
    {
        if (CompletedIndex is not null) return CompletedIndex;
        while (!_isBodyScanned) AdvanceBodyOneChunk();
        (_held, _heldLength, _holdFrom) = ([], 0, -1);   // the body is read: its held bytes go before the notes parts are scanned
        DocxNotesPartIndex? footnotesPart = _footnotes?.Complete();
        DocxNotesPartIndex? endnotesPart = _endnotes?.Complete();
        _progress?.Report(new WordDocumentIndexProgress(_totalBytes, _totalBytes, _scanner.BlockStartOffsets.Count));
        CompletedIndex = DocxRandomAccessIndexBuilder.CreateIndex(_sourceLength, _sourceLastWriteTicksUtc, BodyEntry, _scanner,
                                                                  _bodyCursor.Checkpoints, _anchors, footnotesPart, endnotesPart)
            .WithNamed(_namedWithoutDefinition(footnotesPart, endnotesPart));
        return CompletedIndex;
    }

    public bool IsBodyScanned => _isBodyScanned;

    private void AdvanceBodyOneChunk()
    {
        int read = _bodyCursor.ReadNextChunk();
        if (read == 0)
        {
            _scanner.Finish();
            if (_scanner.BodyEndOffset < 0) throw new InvalidDataException($"{_documentPartName} has no closing <w:body>.");
            _isBodyScanned = true;
            return;
        }
        _scanner.Feed(_bodyCursor.Chunk, read);
        Hold(_bodyCursor.BytesInflated - read, _bodyCursor.Chunk, read);
        long done = _bodyCursor.BytesInflated + (_footnotes?.BytesInflated ?? 0) + (_endnotes?.BytesInflated ?? 0);
        _progress?.Report(new WordDocumentIndexProgress(done, _totalBytes, _scanner.BlockStartOffsets.Count));
    }

    /// <summary>Headings of the known blocks (body order).</summary>
    public IReadOnlyList<WordDocumentHeading> KnownHeadings => _scanner.Headings;

    private readonly Stream _package;
    private readonly Func<DocxBodyBlockScanner> _createSectionScanner;
    private bool _isSectionPrescanned;
    private DocxSingleSectionPrescan? _singleSection;

    /// <summary>
    /// A one-section body's section (<see cref="DocxSingleSectionPrescan"/>) while the scan has not read its w:sectPr yet; null
    /// otherwise, and before <see cref="PrescanSections"/>.
    /// </summary>
    private DocxSingleSectionPrescan? PredictedSection => _scanner.SectionLayouts.Count > 0 || _isBodyScanned ? null : _singleSection;

    /// <summary>
    /// Reads a one-section body's section ahead of the scan (one inflate of the body, <see cref="DocxSingleSectionPrescan"/>), once,
    /// and only while the scan has read no w:sectPr. Asked for by the paged view's settled count only: the text view's first
    /// window does not pay for it.
    /// </summary>
    public bool IsSectionPrescanned => _isSectionPrescanned;

    public void PrescanSections()
    {
        if (_isSectionPrescanned || _scanner.SectionLayouts.Count > 0 || _isBodyScanned) return;
        _isSectionPrescanned = true;
        _singleSection = DocxSingleSectionPrescan.Run(_package, BodyEntry, _createSectionScanner);
    }

    /// <summary>Sections whose w:sectPr has been read so far (last block inclusive, page layout); a one-section body's section
    /// over the known blocks before the scan reaches its w:sectPr (<see cref="PredictedSection"/>: the same values).</summary>
    public IReadOnlyList<int> KnownSectionLastBlocks
        => PredictedSection is not null && KnownBlockCount > 0 ? [KnownBlockCount - 1] : _scanner.SectionLastBlocks;
    public IReadOnlyList<WordDocumentSection> KnownSectionLayouts
        => PredictedSection is { } predicted && KnownBlockCount > 0 ? [predicted.Layout] : _scanner.SectionLayouts;
    /// <summary>The header / footer stories referenced so far (story id i + 1 is the part at i).</summary>
    public IReadOnlyList<string> KnownHeaderFooterParts
        => PredictedSection is { } predicted && KnownBlockCount > 0 ? predicted.HeaderFooterParts : _scanner.HeaderFooterParts;
    /// <summary>The saved page breaks of the known blocks (body order).</summary>
    public IReadOnlyList<WordDocumentPageAnchor> KnownPageAnchors => _scanner.PageAnchors;
    public IReadOnlyList<WordDocumentNoteNumberRule> KnownSectionFootnoteRules
        => PredictedSection is { } predicted && KnownBlockCount > 0 ? [predicted.FootnoteRule] : _scanner.SectionFootnoteRules;
    public IReadOnlyList<WordDocumentNoteNumberRule> KnownSectionEndnoteRules
        => PredictedSection is { } predicted && KnownBlockCount > 0 ? [predicted.EndnoteRule] : _scanner.SectionEndnoteRules;

    /// <summary>Note references of the known blocks (body order).</summary>
    public IReadOnlyList<DocxNoteReference> KnownNoteReferences => _scanner.NoteReferences;

    // ── IDocxBlockTable over the known blocks ────────────────────────────────────────

    int IDocxBlockTable.BlockCount => KnownBlockCount;

    public string RootOpenTag => _rootOpenTag ??= KnownBlockCount > 0 ? _scanner.RootOpenTag : throw new InvalidOperationException("No block scanned yet.");

    public long BlockStartOffset(int blockIndex) => _scanner.BlockStartOffsets[blockIndex];

    public long BlockEndOffset(int blockIndex)
        => blockIndex + 1 < _scanner.BlockStartOffsets.Count ? _scanner.BlockStartOffsets[blockIndex + 1] : _scanner.BodyEndOffset;

    public WordDocumentBlockKind BlockKindOf(int blockIndex) => _scanner.BlockKinds[blockIndex];

    public int BlockTextLengthOf(int blockIndex) => _scanner.BlockTextLengths[blockIndex];

    public string? StyleIdOf(int blockIndex)
    {
        short tableIndex = _scanner.BlockStyleIds[blockIndex];
        return tableIndex >= 0 ? _scanner.StyleIdTable[tableIndex] : null;
    }

    public string? OpenFieldsAt(int blockIndex) => _scanner.OpenFieldsAt(blockIndex);

    public DocxBlockListLabel[] ListLabelsOf(int blockIndex, int firstParagraph = 0, int endParagraph = int.MaxValue) => _scanner.ListLabels.LabelsOf(_scanner.BlockListStarts[blockIndex], _scanner.ListItemsEnd(blockIndex), firstParagraph, endParagraph);

    public string? ListContextBefore(int item, int? itemParagraph, int block, int? paragraph) => _scanner.ListContextBefore(item, itemParagraph, block, paragraph);

    public ReadOnlySpan<DocxNoteReference> NoteReferencesInBlocks(int firstBlockIndex, int lastBlockIndex)
    {
        List<DocxNoteReference> references = _scanner.NoteReferences;
        int start = LowerBound(references, firstBlockIndex), end = LowerBound(references, lastBlockIndex + 1);
        return end > start ? references.GetRange(start, end - start).ToArray() : ReadOnlySpan<DocxNoteReference>.Empty;
    }

    /// <summary>
    /// The bytes of blocks [first, last]: from the scan's own recent chunks when they are still held (a reader that follows
    /// the scan - <see cref="WordDocumentIndexing.IndexWithText"/>, the first windows - never inflates them a second time),
    /// else from <paramref name="view"/>.
    /// </summary>
    public byte[] ReadBlockBytes(Stream view, int firstBlockIndex, int lastBlockIndex)
    {
        long start = BlockStartOffset(firstBlockIndex), end = BlockEndOffset(lastBlockIndex);
        if (start >= _heldStart && end <= _heldStart + _heldLength)
        {
            var bytes = new byte[end - start];
            Buffer.BlockCopy(_held, (int)(start - _heldStart), bytes, 0, bytes.Length);
            return bytes;
        }
        Interlocked.Increment(ref _processHeldMisses);
        return DocxXmlFragment.ReadRange(view, start, end);
    }

    private static long _processHeldMisses;

    /// <summary>Block reads during a build that the held bytes did not cover (read again from the part) - the harness asserts none
    /// for IndexWithText (WordDocumentIndexing's one read).</summary>
    public static long ProcessHeldMisses => Interlocked.Read(ref _processHeldMisses);

    // The body bytes the scan inflated last, for ReadBlockBytes: from HoldFrom on while a search batch reads behind the scan (its
    // blocks, however big), else the last 1 MB (the first windows of a viewer).
    private byte[] _held = new byte[256 << 10];
    private long _heldStart, _holdFrom = -1;
    private int _heldLength;
    private const int RecentBytes = 1 << 20;

    /// <summary>A reader is about to read the blocks from <paramref name="offset"/> on (-1: none): the scan keeps every byte from there
    /// until it says otherwise, so a batch of big blocks is read from memory too.</summary>
    public void HoldFrom(long offset)
    {
        _holdFrom = offset;
        DropHeldBefore(offset >= 0 ? offset : _heldStart + _heldLength - RecentBytes);
    }

    /// <summary>Where the scan has inflated to (a reader's batch that starts at a block not known yet starts at or past it).</summary>
    public long ScannedBytes => _bodyCursor.BytesInflated;

    private void Hold(long offset, byte[] chunk, int count)
    {
        if (_heldLength == 0 || _heldStart + _heldLength != offset) { _heldStart = offset; _heldLength = 0; }
        if (_heldLength + count > _held.Length) Array.Resize(ref _held, Math.Max(_heldLength + count, _held.Length * 2));
        Buffer.BlockCopy(chunk, 0, _held, _heldLength, count);
        _heldLength += count;
        DropHeldBefore(_holdFrom >= 0 ? _holdFrom : _heldStart + _heldLength - RecentBytes);
    }

    private void DropHeldBefore(long offset)
    {
        int drop = (int)Math.Min(_heldLength, Math.Max(0, offset - _heldStart));
        if (drop == 0) return;
        Buffer.BlockCopy(_held, drop, _held, 0, _heldLength - drop);
        _heldLength -= drop;
        _heldStart += drop;
        if (_holdFrom < 0 && _held.Length > 2 * RecentBytes && _heldLength <= RecentBytes) Array.Resize(ref _held, RecentBytes);   // a big batch's buffer goes back
    }

    private static int LowerBound(List<DocxNoteReference> references, int blockIndex)
    {
        int low = 0, high = references.Count;
        while (low < high)
        {
            int middle = (low + high) / 2;
            if (references[middle].BlockIndex < blockIndex) low = middle + 1; else high = middle;
        }
        return low;
    }
}
