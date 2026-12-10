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
        _scanner = new DocxBodyBlockScanner(labeller.Resolve, parts.Styles.HeadingLevelOf, parts.Compatibility, parts.HeaderFooterPartOf);
        _anchors = new DocxIndexAnchorRecorder(_scanner, labeller);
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
        _recentBody = new WordIndexByteRing(1, 1);       // the body is read: its held bytes go before the notes parts are scanned
        DocxNotesPartIndex? footnotesPart = _footnotes?.Complete();
        DocxNotesPartIndex? endnotesPart = _endnotes?.Complete();
        _progress?.Report(new WordDocumentIndexProgress(_totalBytes, _totalBytes, _scanner.BlockStartOffsets.Count));
        CompletedIndex = DocxRandomAccessIndexBuilder.CreateIndex(_sourceLength, _sourceLastWriteTicksUtc, BodyEntry, _scanner,
                                                                  _bodyCursor.Checkpoints, _anchors, footnotesPart, endnotesPart);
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
        _recentBody.Retain(_bodyCursor.BytesInflated - read, _bodyCursor.Chunk, 0, read);
        long done = _bodyCursor.BytesInflated + (_footnotes?.BytesInflated ?? 0) + (_endnotes?.BytesInflated ?? 0);
        _progress?.Report(new WordDocumentIndexProgress(done, _totalBytes, _scanner.BlockStartOffsets.Count));
    }

    /// <summary>Headings of the known blocks (body order).</summary>
    public IReadOnlyList<WordDocumentHeading> KnownHeadings => _scanner.Headings;

    /// <summary>Sections whose w:sectPr has been read so far (last block inclusive, page layout).</summary>
    public IReadOnlyList<int> KnownSectionLastBlocks => _scanner.SectionLastBlocks;
    public IReadOnlyList<WordDocumentSection> KnownSectionLayouts => _scanner.SectionLayouts;
    /// <summary>The header / footer stories referenced so far (story id i + 1 is the part at i).</summary>
    public IReadOnlyList<string> KnownHeaderFooterParts => _scanner.HeaderFooterParts;
    /// <summary>The saved page breaks of the known blocks (body order).</summary>
    public IReadOnlyList<WordDocumentPageAnchor> KnownPageAnchors => _scanner.PageAnchors;
    public IReadOnlyList<WordDocumentNoteNumberRule> KnownSectionFootnoteRules => _scanner.SectionFootnoteRules;
    public IReadOnlyList<WordDocumentNoteNumberRule> KnownSectionEndnoteRules => _scanner.SectionEndnoteRules;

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

    public string? OpenFieldsAt(int blockIndex)
    {
        int id = _scanner.BlockOpenFieldIds[blockIndex];
        return id >= 0 ? _scanner.OpenFieldStacks[id] : null;
    }

    public DocxListLabel? ListLabelOf(int blockIndex)
    {
        int labelIndex = _scanner.BlockListLabelIds[blockIndex];
        return labelIndex >= 0 ? _scanner.ListLabels[labelIndex] : null;
    }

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
        if (_recentBody.Contains(start) && end <= _recentBody.End)
        {
            var bytes = new byte[end - start];
            _recentBody.CopyFrom(start, bytes, 0, bytes.Length);
            return bytes;
        }
        Interlocked.Increment(ref _processHeldMisses);
        return DocxXmlFragment.ReadRange(view, start, end);
    }

    private static long _processHeldMisses;

    /// <summary>Block reads during a build that the held bytes did not cover (read again from the part) - the harness asserts none
    /// for IndexWithText (WordDocumentIndexing's one read).</summary>
    public static long ProcessHeldMisses => Interlocked.Read(ref _processHeldMisses);

    /// <summary>The body bytes the scan inflated last (bounded: grows to 1 MB - a batch of 250 blocks and the 256 KB chunk past it -, then drops the oldest), for <see cref="ReadBlockBytes"/>.</summary>
    private WordIndexByteRing _recentBody = new(256 << 10, 1 << 20);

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
