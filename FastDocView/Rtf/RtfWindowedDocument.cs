using FastDocView.Html;

namespace FastDocView.Rtf;

/// <summary>
/// An RTF file opened for windowed rendering behind <see cref="IWordWindowedDocument"/>. RTF is plain bytes, so the
/// file itself is the random-access view (like a flat .fodt): the one index pass records each block's byte range and
/// the group state at its start; a window reads and parses only its blocks' bytes. Small files keep the index in
/// memory for the session; big ones (policy) save it as a sidecar so a reopen reads no RTF at all.
/// A first open with <see cref="WordIndexPolicy.IndexesOnDemand"/> (any size; only a sidecar-sized one saves its index) returns after the first
/// <see cref="OnDemandFirstBlockCount"/> blocks; <see cref="ScanAhead"/> parses on (the same one pass, paused between calls),
/// windows read the known blocks from the partial index, and the finished index is saved when the pass ends.
/// </summary>
public sealed class RtfWindowedDocument : IWordWindowedDocument, IWordDocumentSearchScan, IWordDocumentNoteTextScan, IWordDocumentFollowsIndexPass, IWordDocumentWithHeadersFooters, IWordDocumentWithPageSides, IWordDocumentWithParagraphSpacing, IWordDocumentWithNoteSeparator
{
    public const int OnDemandFirstBlockCount = RtfRandomAccessIndexBuilder.DirectionSampleBlocks;   // the direction is known by then

    private RtfRandomAccessIndex _indexField;
    private RtfCompactBlockTable _tableField;
    private RtfRandomAccessIndexBuilder? _builder;         // null once the index is complete
    private bool _isIndexStale;                            // the builder knows more blocks than _indexField
    private readonly string? _sidecarPathToSave;
    private readonly Stream _file;
    private readonly RtfBlockHtmlRenderer _renderer;
    private WordDocumentBlockRenderGuard? _blockRenderGuardField;
    private WordDocumentBlockRenderGuard _blockRenderGuard => _blockRenderGuardField ??= new WordDocumentBlockRenderGuard(FilePath);
    private readonly object _readLock = new();
    private int _footnoteCount, _endnoteCount;
    private WordDocumentFileStream? _releasableFile;

    public string FilePath { get; }
    /// <summary>The blocks known so far while an on-demand index is scanning (only grows), exact once complete.</summary>
    public int BlockCount => KnownBlockCount;

    /// <summary>The index of the blocks known so far (a partial index is re-made only after the scan moved on).</summary>
    private RtfRandomAccessIndex _index
    {
        get
        {
            if (_isIndexStale && IsRefreshDue()) RefreshIndex(_builder!.CreatePartialIndex());
            return _indexField;
        }
    }

    private RtfCompactBlockTable _table
    {
        get
        {
            if (_isIndexStale && IsRefreshDue()) RefreshIndex(_builder!.CreatePartialIndex());
            return _tableField;
        }
    }

    // Re-making the partial index copies its tables (O(known blocks)), so it is re-made only when the known blocks doubled or
    // half a second passed - a scan interleaved with window reads stays linear - and at once when a window or search needs blocks
    // past it (CoverKnownBlocks).
    private long _refreshedAtTicks = System.Diagnostics.Stopwatch.GetTimestamp();
    private bool IsRefreshDue() => _builder!.KnownBlockCount >= 2L * Math.Max(1, _indexField.BlockCount)
                                   || System.Diagnostics.Stopwatch.GetTimestamp() - _refreshedAtTicks > System.Diagnostics.Stopwatch.Frequency / 2;

    /// <summary>The partial index covers blocks before <paramref name="end"/> (or every known block).</summary>
    private void CoverKnownBlocks(long end)
    {
        if (_isIndexStale && end > _indexField.BlockCount) RefreshIndex(_builder!.CreatePartialIndex());
    }

    private void RefreshIndex(RtfRandomAccessIndex index)
    {
        _isIndexStale = false;
        _refreshedAtTicks = System.Diagnostics.Stopwatch.GetTimestamp();
        _indexField = index;
        _tableField = new RtfCompactBlockTable(index, _file) { FieldContext = _fieldContextField, NoteTextSink = _noteTextSink, PassValues = _passValues };
        _lookupTable = null;
        _sections = null;
        _noteReferences = null;
        _footnoteCount = _endnoteCount = 0;
        foreach (RtfNoteReference note in index.NoteReferences)
            if (note.Kind == WordDocumentNoteKind.Footnote) _footnoteCount++; else _endnoteCount++;
    }

    /// <summary>The block a bookmark marks; while the index is still building, the scan goes on only until it is found.</summary>
    public int? FindBookmark(string name)
    {
        lock (_readLock)      // Monitor is reentrant: ScanAhead and the field lookups mid-render take it again
            while (true)
            {
                if (KnownBookmark(name) is { } block) return block;
                if (IsIndexComplete) return null;
                ScanAhead(4096);
            }
    }

    /// <summary>A bookmark among the blocks known so far (no scanning: field lookups run mid-render).</summary>
    private int? KnownBookmark(string name) { lock (_readLock) return _index.Bookmarks.BlockOf(name); }

    /// <summary>The sections from the index: text width (\paperw / \margl / \margr / \gutter and their per-section forms), margins and the paged view's layout (<see cref="RtfRandomAccessIndex.Sections"/>).</summary>
    public IReadOnlyList<WordDocumentSection> Sections { get { lock (_readLock) return _sections ??= _index.Sections(); } }
    private IReadOnlyList<WordDocumentSection>? _sections;
    public bool IsIndexComplete { get { lock (_readLock) return _builder is null; } }
    public int KnownBlockCount { get { lock (_readLock) return _builder?.KnownBlockCount ?? _indexField.BlockCount; } }

    /// <summary>Parses on by up to <paramref name="blocks"/> blocks (index only, nothing rendered); saves the sidecar when the pass ends.</summary>
    public int ScanAhead(int blocks)
    {
        lock (_readLock)
        {
            if (_builder is not { } builder) return _indexField.BlockCount;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                builder.AdvanceUntilKnown((int)Math.Min(int.MaxValue, (long)builder.KnownBlockCount + Math.Max(1, blocks)));
                if (builder.IsEveryBlockKnown) CompleteIndexLocked();
                else _isIndexStale = true;
                return _builder?.KnownBlockCount ?? _indexField.BlockCount;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private void CompleteIndexLocked()
    {
        RtfRandomAccessIndex index = _builder!.Complete();
        _builder = null;
        RefreshIndex(index);
        if (_sidecarPathToSave is null) return;
        try { index.Save(_sidecarPathToSave); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }   // the sidecar is a cache
    }
    public bool HasSourceChanged => _releasableFile?.HasSourceChanged ?? false;
    public bool IsRightToLeft => _isRightToLeft ??= _indexField.IsRightToLeft;     // from the first blocks: the same on a first open and a reopen
    private bool? _isRightToLeft;
    public string Stylesheet { get; }
    public WordIndexDecision Decision { get; }

    public static WordIndexDecision Decide(string filePath, WordIndexPolicy policy)
    {
        bool hasCachedIndex = RtfRandomAccessIndex.TryLoad(policy.IndexPathFor(filePath), filePath) is not null;
        return policy.Decide(filePath, new FileInfo(filePath).Length, hasCachedIndex);
    }

    public static RtfWindowedDocument Open(string filePath, WordIndexPolicy? policy = null,
                                           IProgress<WordDocumentIndexProgress>? progress = null, CancellationToken cancellation = default)
    {
        policy ??= WordIndexPolicy.Default;
        var info = new FileInfo(filePath);
        string indexPath = policy.IndexPathFor(filePath);
        RtfRandomAccessIndex? cached = RtfRandomAccessIndex.TryLoad(indexPath, filePath);
        var file = new WordDocumentFileStream(filePath);
        try
        {
            WordIndexDecision decision = policy.Decide(filePath, file.Length, cached is not null);
            // on demand also below the sidecar size (RTF reads the file either way): only the sidecar is not saved then
            bool isOnDemand = cached is null && policy.IndexesOnDemand;
            RtfWindowedDocument document = isOnDemand
                ? OpenOnDemand(file, filePath, decision, info.Length, info.LastWriteTimeUtc.Ticks, progress, cancellation,
                               decision.Mode == WordIndexMode.Sidecar ? indexPath : null)
                : OpenFromStream(file, filePath, decision, cached, info.Length, info.LastWriteTimeUtc.Ticks, progress, cancellation);
            if (!isOnDemand && decision.Mode == WordIndexMode.Sidecar && cached is null)
            {
                try { document._index.Save(indexPath); }
                catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }   // the sidecar is a cache
            }
            document._releasableFile = file;
            file.Release();                                    // no handle between windows (Word must be able to save)
            return document;
        }
        catch
        {
            file.Dispose();
            throw;
        }
    }

    /// <summary>Host-agnostic entry: <paramref name="file"/> must be seekable; the document owns it.</summary>
    public static RtfWindowedDocument OpenFromStream(Stream file, string displayPath, WordIndexDecision decision, RtfRandomAccessIndex? cachedIndex,
                                                     long sourceLength, long sourceLastWriteTicksUtc,
                                                     IProgress<WordDocumentIndexProgress>? progress = null, CancellationToken cancellation = default)
    {
        RtfRandomAccessIndex index = cachedIndex is not null && cachedIndex.MatchesSource(sourceLength, sourceLastWriteTicksUtc)
            ? cachedIndex
            : RtfRandomAccessIndexBuilder.Build(file, sourceLength, sourceLastWriteTicksUtc, progress, cancellation);
        return new RtfWindowedDocument(displayPath, file, index, null, decision, sidecarPathToSave: null);
    }

    /// <summary>
    /// Returns once the first blocks are known (the header tables precede them, so they are complete); the rest of the index
    /// is parsed by <see cref="ScanAhead"/>. The document's direction and stylesheet come from what the first blocks show.
    /// </summary>
    private static RtfWindowedDocument OpenOnDemand(Stream file, string displayPath, WordIndexDecision decision, long sourceLength, long sourceLastWriteTicksUtc,
                                                    IProgress<WordDocumentIndexProgress>? progress, CancellationToken cancellation, string? sidecarPathToSave)
    {
        // the cancellation stops the open only: later steps run under the host's own calls
        RtfRandomAccessIndexBuilder builder = RtfRandomAccessIndexBuilder.Incremental(file, sourceLength, sourceLastWriteTicksUtc, progress, cancellation);
        builder.AdvanceUntilKnown(OnDemandFirstBlockCount);
        if (builder.IsEveryBlockKnown)
        {
            RtfRandomAccessIndex whole = builder.Complete();
            try { if (sidecarPathToSave is not null) whole.Save(sidecarPathToSave); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }
            return new RtfWindowedDocument(displayPath, file, whole, null, decision, sidecarPathToSave: null) { _isBuiltThisOpen = true, _completedPass = builder };
        }
        builder.ClearCancellation();
        return new RtfWindowedDocument(displayPath, file, builder.CreatePartialIndex(), builder, decision, sidecarPathToSave) { _isBuiltThisOpen = true };
    }

    /// <summary>The finished index. Throws while an on-demand open is still scanning.</summary>
    public RtfRandomAccessIndex Index { get { lock (_readLock) return _builder is null ? _indexField : throw new InvalidOperationException("The index is still being built on demand."); } }

    private RtfWindowedDocument(string filePath, Stream file, RtfRandomAccessIndex index, RtfRandomAccessIndexBuilder? builder, WordIndexDecision decision,
                                string? sidecarPathToSave)
    {
        FilePath = filePath;
        _file = file;
        _builder = builder;
        _sidecarPathToSave = sidecarPathToSave;
        Decision = decision;
        _renderer = new RtfBlockHtmlRenderer(index.Tables);
        _indexField = index;
        _fieldContextField = FieldContextFor(filePath);
        _tableField = null!;
        RefreshIndex(index);
        _renderer.FieldContext = _fieldContext;
        Stylesheet = WordDocumentHtmlStylesheet.Build(WordDocumentHtmlStylesheet.WithWordShaping(RtfBlockHtmlRenderer.DocumentRunFormatting(index.Tables)), IsRightToLeft);
    }

    /// <summary>Exact once the block's span has been rescanned (a window near it was read), else its 64-block group's average.</summary>
    public int EstimatedTextLength(int blockIndex)
    {
        lock (_readLock) return _table.KnownTextLength(blockIndex) ?? _index.EstimatedTextLength(blockIndex);
    }

    /// <summary>The block's list label as the index pass counted it, or null - rescanned from its span.</summary>
    public string? ListLabelOf(int blockIndex) => WithTable(() => _table.ListLabelOf(blockIndex));
    public WordDocumentBlockKind BlockKindOf(int blockIndex) => WithTable(() => _table.BlockKindOf(blockIndex));

    private T WithTable<T>(Func<T> lookup)
    {
        lock (_readLock)
        {
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try { return lookup(); }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// Scans blocks [fromBlock, fromBlock + maxBlocksToScan) in one parse: the span rescan that finds the block bounds feeds
    /// their text to the matcher as it goes (<see cref="RtfCompactBlockTable.Search"/>) - no HTML, no second parse.
    /// Footnotes are groups inside the block and are skipped: the block's HTML shows only their reference mark.
    /// </summary>
    public WordDocumentSearchBatch Search(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan)
        => ((IWordDocumentSearchScan)this).ScanBlocks(new WordDocumentSearchMatcher(query, options), fromBlock, maxBlocksToScan);

    /// <summary>The product block scan, shared with <see cref="WordDocumentText"/> (one text path, <see cref="IWordDocumentSearchScan"/>).</summary>
    WordDocumentSearchBatch IWordDocumentSearchScan.ScanBlocks(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan)
        => SearchWith(matcher, fromBlock, maxBlocksToScan);

    /// <summary>The same scan with a caller's matcher (<see cref="WordDocumentText"/> captures the text through it).</summary>
    internal WordDocumentSearchBatch SearchWith(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan)
    {
        if (matcher.IsEmpty) return WordDocumentSearchBatch.Nothing;
        fromBlock = Math.Max(0, fromBlock);
        lock (_readLock)
        {
            long wantedEnd = fromBlock + (long)Math.Max(1, maxBlocksToScan);
            // the pass is paused right where this batch starts: the batch's text comes from the pass itself (one parse for the
            // index and the text - IndexWithText), no span rescan, no partial index re-made. The pass stays context-free (the index
            // must not depend on who opened the file): each block that holds a field is read again alone with the field context.
            // While IndexWithText reads (_passValues), blocks the pass read before it was followed (the open's first window, or a
            // short text the open read whole) are read alone from the pass's own values - only their bytes
            if (_builder is { IsEveryBlockKnown: false } following
                && (following.KnownBlockCount == fromBlock || _passValues is not null && fromBlock < following.KnownBlockCount)
                || _builder is null && _passValues is { } done && fromBlock < done.KnownBlockCount)
            {
                if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
                try
                {
                    RtfRandomAccessIndexBuilder pass = _builder ?? _passValues!;
                    var hits = new List<int>();
                    var counts = new List<int>();
                    var provisional = new SortedSet<int>();
                    int known = pass.KnownBlockCount, end = (int)Math.Min(known, wantedEnd);
                    for (int block = fromBlock; block < end; block++)
                        using (WordDocumentRereads.Reread()) ReadBlockFromPass(pass, block, matcher, hits, counts, provisional, readsNotes: true);
                    int reached = Math.Max(end, fromBlock);
                    if (_builder is { } building && known < wantedEnd && !building.IsEveryBlockKnown)
                    {
                        var followed = new RtfSpanSearch(matcher) { FieldContext = _fieldContext };
                        _fieldContext.CurrentBlock = known;
                        _fieldContext.UsedIncompleteIndex = false;
                        building.FieldBlocks.Clear();
                        building.SearchAhead(followed, (int)Math.Min(int.MaxValue, wantedEnd));
                        reached = building.KnownBlockCount;
                        // the blocks that hold a field: read again alone, with the field context, from the pass's own values (only their bytes)
                        foreach (int block in building.FieldBlocks)
                        {
                            if (block < known || block >= reached) continue;
                            int at = followed.Hits.IndexOf(block);
                            if (at >= 0) { followed.Hits.RemoveAt(at); followed.Counts.RemoveAt(at); }
                            followed.Provisional.Remove(block);
                            var blockHits = new List<int>();
                            var blockCounts = new List<int>();
                            using (WordDocumentRereads.Reread()) ReadBlockFromPass(building, block, matcher, blockHits, blockCounts, followed.Provisional, readsNotes: false);
                            if (blockHits.Count == 1)
                            {
                                int place = followed.Hits.BinarySearch(block);
                                followed.Hits.Insert(~place, block);
                                followed.Counts.Insert(~place, blockCounts[0]);
                            }
                            BlocksReadAgainForFields++;
                        }
                        building.FieldBlocks.Clear();
                        hits.AddRange(followed.Hits);
                        counts.AddRange(followed.Counts);
                        provisional.UnionWith(followed.Provisional);
                    }
                    if (_builder is { IsEveryBlockKnown: true }) CompleteIndexLocked();
                    else if (_builder is not null) _isIndexStale = true;
                    int total = _builder?.KnownBlockCount ?? _index.BlockCount;
                    return WordDocumentSearchBatch.Finish(hits, counts, reached, isIndexComplete: _builder is null, total, provisional);
                }
                finally { _releasableFile?.Release(); }
            }
            // the scan extends the index as far as asked (IWordWindowedDocument): without it a batch past the known blocks
            // returns no progress and GetText loops forever on a document still indexing
            if (_builder is { } builder && builder.KnownBlockCount < wantedEnd)
                ScanAhead((int)Math.Min(int.MaxValue, wantedEnd - builder.KnownBlockCount));
            CoverKnownBlocks(wantedEnd);
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                int end = (int)Math.Min(_index.BlockCount, (long)fromBlock + Math.Max(1, maxBlocksToScan));
                var search = new RtfSpanSearch(matcher) { FieldContext = _fieldContext };
                _fieldContext.CurrentBlock = fromBlock;
                _fieldContext.UsedIncompleteIndex = false;
                // the index was built by this open: its pass read these blocks already - a known re-read (IndexWithText counts it)
                using (_isBuiltThisOpen ? WordDocumentRereads.Reread() : WordDocumentRereads.Pass())     // a kept index: this is the one read
                    if (fromBlock < end) _table.Search(fromBlock, end, search);
                return WordDocumentSearchBatch.Finish(search.Hits, search.Counts, Math.Max(end, fromBlock), isIndexComplete: _builder is null, _index.BlockCount, search.Provisional);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The per-block reference the one-pass search must equal: each block's range re-parsed from its snapshot (<see cref="RtfSearchTextSink"/>).</summary>
    internal WordDocumentSearchBatch SearchByBlockReparse(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan)
    {
        var matcher = new WordDocumentSearchMatcher(query, options);
        if (matcher.IsEmpty) return WordDocumentSearchBatch.Nothing;
        fromBlock = Math.Max(0, fromBlock);
        lock (_readLock)
        {
            CoverKnownBlocks(fromBlock + (long)Math.Max(1, maxBlocksToScan));
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                int end = (int)Math.Min(_index.BlockCount, (long)fromBlock + Math.Max(1, maxBlocksToScan));
                var hits = new List<int>();
                var counts = new List<int>();
                _searchSink ??= new RtfSearchTextSink(_index.Tables, _fieldContext);
                for (int blockIndex = fromBlock; blockIndex < end; blockIndex++)
                {
                    matcher.Reset();
                    _fieldContext.CurrentBlock = blockIndex;
                    _searchSink.Feed(_file, _table, blockIndex, matcher);
                    if (matcher.Count > 0) { hits.Add(blockIndex); counts.Add(matcher.Count); }
                }
                return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromBlock), isIndexComplete: _builder is null, _index.BlockCount);
            }
            finally { _releasableFile?.Release(); }
        }
    }
    private RtfSearchTextSink? _searchSink;

    /// <summary>The notes' direct text (<see cref="IWordDocumentNoteTextScan"/>): the blocks holding them parsed again with their
    /// footnote groups read as text (<see cref="RtfNoteText"/>), the label at each note's own mark - no HTML.</summary>
    WordDocumentSearchBatch IWordDocumentNoteTextScan.ScanNotes(WordDocumentSearchMatcher matcher, int fromNote, int maxNotes)
    {
        fromNote = Math.Max(0, fromNote);
        lock (_readLock)
        {
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                RtfNoteReference[] references = _index.NoteReferences;
                int end = (int)Math.Min(references.Length, (long)fromNote + Math.Max(1, maxNotes));
                var hits = new List<int>();
                var counts = new List<int>();
                var provisional = new SortedSet<int>();
                if (fromNote < end)
                {
                    var firstNoteOfBlock = new Dictionary<int, int>();
                    for (int i = end - 1; i >= 0 && (i >= fromNote || references[i].BlockIndex == references[fromNote].BlockIndex); i--) firstNoteOfBlock[references[i].BlockIndex] = i;
                    var texts = new Dictionary<int, (string text, bool isProvisional)>();
                    _table.FieldContext = _fieldContext;
                    _table.ReadNotes(references[fromNote].BlockIndex, references[end - 1].BlockIndex, (block, place, read, isPlaceSure) =>
                    {
                        if (!isPlaceSure || read.TouchesField || !firstNoteOfBlock.TryGetValue(block, out int first)) return;   // rendered below
                        int note = first + place;
                        if (note >= fromNote && note < end) texts[note] = (read.Text(references[note].Label), read.IsProvisional);
                    });
                    for (int note = fromNote; note < end; note++)
                    {
                        matcher.Reset();
                        if (!texts.TryGetValue(note, out (string text, bool isProvisional) read))
                        {
                            // a note that touches a field: its text from the rendered note (the field context's results, the index's numbering)
                            IReadOnlyList<WordDocumentNoteHtml> rendered = this.RenderNotesForDisplay(note, 1);
                            read = rendered.Count == 1 ? (WordDocumentText.NoteText(rendered[0]), rendered[0].IsProvisional) : ("", false);
                            NotesReadRendered++;
                        }
                        WordDocumentText.FeedLines(matcher, read.text);
                        if (read.isProvisional) provisional.Add(note);     // the one rule: its fields read the partial index
                        if (matcher.Count > 0) { hits.Add(note); counts.Add(matcher.Count); }
                    }
                }
                return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromNote), _builder is null, references.Length, provisional);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The parses that read the blocks also read their footnote groups: the main pass while the index builds, the span rescans
    /// of the block reads (a kept index, or blocks read before the pass was followed) - each note's text is handed as its group ends.</summary>
    bool IWordDocumentNoteTextScan.CaptureNotesDuringIndex(Action<int, string, bool>? onNote)
    {
        lock (_readLock)
        {
            // a note is handed final only when it is read directly as ScanNotes would read it: not touching a field (those are read
            // after the pass, from their rendered form) and with its fields reading the final index - the same rule as ScanNotes
            _noteTextSink = onNote is null ? null : (block, place, read, isPlaceSure) =>
            {
                RtfNoteReference[] references = _indexField.NoteReferences;
                int first = FirstNoteOf(references, block), note = first + place;
                if (!isPlaceSure || first < 0 || note >= references.Length || references[note].BlockIndex != block) return;    // read after the pass
                onNote(note, read.Text(references[note].Label), read.IsProvisional || read.TouchesField);
            };
            _tableField.NoteTextSink = _noteTextSink;
            _lookupTable = null;
            // the main pass stays context-free (the index never depends on who opened the file): its notes come with its own labels
            if (_builder is { } builder)
                builder.NoteText = onNote is null ? null : new RtfNoteText(read => { if (read.Note >= 0) onNote(read.Note, read.Text(read.Label), read.IsProvisional || read.TouchesField); });
            return true;
        }
    }

    private Action<int, int, RtfNoteRead, bool>? _noteTextSink;

    /// <summary>The index was built by this open (not loaded from a sidecar): a block read from the table reads again what the pass read.</summary>
    private bool _isBuiltThisOpen;

    bool IWordDocumentNoteTextScan.NotesReadByIndexPass => true;     // notes are inline: the block reads read them first

    /// <summary>Harness counters: follow batches read again because they met a field; notes read from their rendered form.</summary>
    internal static int BlocksReadAgainForFields, NotesReadRendered;
    private RtfSearchTextSink? _fieldBlockSink;

    /// <summary>One block read alone from the pass's values with the field context (only its bytes): its search text into
    /// <paramref name="matcher"/>, and - <paramref name="readsNotes"/> - its notes as text to the capture, by their place in the block.</summary>
    private void ReadBlockFromPass(RtfRandomAccessIndexBuilder pass, int block, WordDocumentSearchMatcher matcher, List<int> hits, List<int> counts,
                                   SortedSet<int> provisional, bool readsNotes)
    {
        _fieldBlockSink ??= new RtfSearchTextSink(_index.Tables, _fieldContext);
        bool isUnsure = false;
        _fieldBlockSink.NoteText = readsNotes && _noteTextSink is { } sink
            ? new RtfNoteText(read =>
            {
                if (read.Note < 0) { isUnsure = true; return; }
                if (read.TouchesField) isUnsure = true;
                sink(block, read.Note, read, !isUnsure);
            }) { FieldContext = _fieldContext }
            : null;
        (long start, long end, byte[] snapshot, string fieldState) = pass.BlockValues(block);
        _fieldContext.CurrentBlock = block;
        _fieldContext.UsedIncompleteIndex = false;
        matcher.Reset();
        try { _fieldBlockSink.Feed(_file, snapshot, fieldState, start, end, matcher); }
        finally { _fieldBlockSink.NoteText = null; }
        if (_fieldContext.UsedIncompleteIndex) provisional.Add(block);
        if (matcher.Count > 0) { hits.Add(block); counts.Add(matcher.Count); }
        matcher.Reset();
    }

    private RtfRandomAccessIndexBuilder? _passValues;       // the index pass of this open, kept while IndexWithText reads
    private RtfRandomAccessIndexBuilder? _completedPass;    // a short file's pass, complete at the open

    /// <summary>While IndexWithText reads, the pass's own per-block values serve every block lookup (fields' targets, notes, blocks read
    /// again): only a block's own bytes are read, never a span from its anchor. Cleared after it (the pass's lists go).</summary>
    bool IWordDocumentFollowsIndexPass.FollowsIndexPass
    {
        get { lock (_readLock) return _passValues is not null; }
        set
        {
            lock (_readLock)
            {
                _passValues = value ? _builder ?? _completedPass : null;
                if (!value) _completedPass = null;
                _tableField.PassValues = _passValues;
                _lookupTable = null;
            }
        }
    }

    private static int FirstNoteOf(RtfNoteReference[] references, int block)
    {
        int low = 0, high = references.Length;
        while (low < high) { int middle = (low + high) / 2; if (references[middle].BlockIndex < block) low = middle + 1; else high = middle; }
        return low < references.Length && references[low].BlockIndex == block ? low : -1;
    }

    /// <summary>The notes search, apart from the blocks' (see <see cref="IWordWindowedDocument.SearchNotes"/>).</summary>
    public WordDocumentSearchBatch SearchNotes(string query, WordDocumentSearchOptions options, int fromNote, int maxNotesToScan)
        => WordDocumentNoteSearch.Search(this, query, options, fromNote, maxNotesToScan);

    /// <summary>
    /// The block table field lookups read (REF, STYLEREF, NOTEREF, list numbers): its own span cache, whose rescans compute
    /// no fields - a lookup runs while the document's own table is mid-rescan, and must not re-enter that rescan.
    /// </summary>
    private RtfCompactBlockTable LookupTable => _lookupTable ??= new RtfCompactBlockTable(_index, _file) { PassValues = _passValues };
    private RtfCompactBlockTable? _lookupTable;

    private static string PlainHtmlText(string html) => System.Net.WebUtility.HtmlDecode(System.Text.RegularExpressions.Regex.Replace(html, "<[^>]+>", ""));
    private readonly Fields.WordFieldContext _fieldContextField;
    private Fields.WordFieldContext _fieldContext => _fieldContextField;
    private bool _isReadingBookmarkText;

    private Fields.WordFieldContext FieldContextFor(string path)
    {
        RtfFieldProperties? properties = null;
        RtfFieldProperties Properties()
        {
            if (properties is not null) return properties;
            long position = _file.Position;
            try { return properties = new RtfFieldProperties(_file); }
            finally { _file.Position = position; }
        }
        long? size = null;
        try { size = File.Exists(path) ? new FileInfo(path).Length : null; } catch (IOException) { } catch (UnauthorizedAccessException) { }
        return new Fields.WordFieldContext
        {
            DocumentProperty = name => Properties().Property(name),
            DocumentDate = name => Properties().Date(name),
            DocumentVariable = name => Properties().Variable(name),
            FileName = Path.GetFileName(path), FilePath = path, FileSize = size,
            IsBookmarkListComplete = () => _builder is null,
            BookmarkText = BookmarkText,
            BookmarkBlock = KnownBookmark,
            ListLabelOfBlock = block => block >= 0 && block < _index.BlockCount ? FieldListLabelOf(block) : null,
            ListContextOfBlock = ListContext,
            IsRightToLeftText = IsRightToLeft,
            NoteMarkOfBookmark = name => KnownBookmark(name) is { } block && _index.NoteReferencesInBlock(block) is { Length: > 0 } notes ? notes[0].Label : null,
            StyledParagraph = StyledParagraph,
            Headings = () => _index.Headings,
            IndexEntries = () => _index.IndexEntries.Select(Docx.FieldLookups.ParseEntry).ToList(),
        };
    }

    /// <summary>
    /// A REF Word saved without a result: the text after the bookmark's start in the block that holds it (the parser reads
    /// {\*kmkstart} only - RTF 1.5 "Bookmarks" - so the paragraph's rest stands for the bookmarked text); null when there
    /// is no such bookmark.
    /// </summary>
    /// <summary>
    /// A block's number in full context (REF \w \r): its label, then for each upper level the nearest earlier list paragraph
    /// of that level (the RTF index keeps a level per block, not the list's counters).
    /// </summary>
    private string? ListContext(int block)
    {
        using WordDocumentRereads.Scope reread = WordDocumentRereads.Reread();     // a field reads another block: a known re-read
        if (block < 0 || block >= _index.BlockCount || FieldListLabelOf(block) is not { } own) return null;
        int need = LookupTable.ListLevelOf(block);
        if (need < 0) return null;
        int list = LookupTable.ListOf(block);
        var labels = new List<string> { need.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\u0002" + own };
        need--;
        // back to the nearest paragraph of each upper level in the same list (\ls); another list's paragraph ends the walk, and
        // so does ListWalkLimit blocks - a list that starts below level 1 has no upper paragraph to find
        for (int earlier = block - 1; earlier >= 0 && earlier >= block - ListWalkLimit && need >= 0; earlier--)
        {
            int level = LookupTable.ListLevelOf(earlier);
            if (level < 0) continue;
            if (LookupTable.ListOf(earlier) != list) break;
            if (level > need || FieldListLabelOf(earlier) is not { } label) continue;
            labels.Insert(0, level.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\u0002" + label);
            need = level - 1;
        }
        labels.Insert(0, "#ls" + list.ToString(System.Globalization.CultureInfo.InvariantCulture));
        return string.Join("\u0001", labels);
    }

    /// <summary>STYLEREF: the nearest block whose first paragraph has the named style (\sN from the span scans, the name from \stylesheet).</summary>
    /// <summary>
    /// How far REF \r \w and STYLEREF look from a block (each block read is a span rescan of the RTF, whose index keeps no
    /// per-style or per-list table): a paragraph further away counts as not found.
    /// </summary>
    private const int ListWalkLimit = 4096, StyleSearchLimit = 4096;

    private (int block, string text)? StyledParagraph(string styleName, int from, bool forward)
    {
        using WordDocumentRereads.Scope reread = WordDocumentRereads.Reread();     // a field reads another block: a known re-read
        var numbers = new HashSet<int>(_index.Tables.Styles.Where(style => string.Equals(style.Value.Name.Trim(), styleName.Trim(), StringComparison.OrdinalIgnoreCase)).Select(style => style.Key));
        if (numbers.Count == 0) return HeadingParagraph(styleName, from, forward);
        int limit = forward ? Math.Min(_index.BlockCount, from + 1 + StyleSearchLimit) : Math.Max(-1, from - StyleSearchLimit);
        for (int block = forward ? from + 1 : Math.Min(from, _index.BlockCount - 1); forward ? block < limit : block > limit; block += forward ? 1 : -1)
        {
            if (!numbers.Contains(LookupTable.StyleOf(block))) continue;
            var renderer = new RtfBlockHtmlRenderer(_index.Tables) { FieldContext = null, ColumnWidthPt = WordDocumentPageSetup.TextWidthPointsAt(Sections, block), ColumnLeftPt = WordDocumentPageSetup.ColumnLeftPointsAt(Sections, block) };
            long position = _file.Position;
            try { return (block, PlainHtmlText(renderer.Render(_file, _index, LookupTable, block).html).Trim()); }
            finally { _file.Position = position; }
        }
        return null;
    }

    private (int block, string text)? HeadingParagraph(string style, int from, bool forward)
    {
        using WordDocumentRereads.Scope reread = WordDocumentRereads.Reread();     // a field reads another block: a known re-read
        string lower = style.Trim().ToLowerInvariant();
        if (!lower.StartsWith("heading ", StringComparison.Ordinal) || !int.TryParse(lower.Substring(8), out int level)) return null;
        WordDocumentHeading? found = null;
        foreach (WordDocumentHeading heading in _index.Headings)
        {
            if (heading.Level != level) continue;
            if (!forward && heading.BlockIndex <= from) found = heading;
            if (forward && heading.BlockIndex > from) { found = heading; break; }
        }
        return found is { } h ? (h.BlockIndex, h.Text) : null;
    }

    private string? BookmarkText(string name)
    {
        using WordDocumentRereads.Scope reread = WordDocumentRereads.Reread();     // a field reads another block: a known re-read
        if (_isReadingBookmarkText || KnownBookmark(name) is not { } block) return null;
        _isReadingBookmarkText = true;
        try
        {
            // its own renderer: this runs while the document's renderer is mid-block
            var renderer = new RtfBlockHtmlRenderer(_index.Tables) { FieldContext = _fieldContext, ColumnWidthPt = WordDocumentPageSetup.TextWidthPointsAt(Sections, block), ColumnLeftPt = WordDocumentPageSetup.ColumnLeftPointsAt(Sections, block) };
            long position = _file.Position;
            string html;
            try { html = renderer.Render(_file, _index, LookupTable, block).html; }
            finally { _file.Position = position; }
            string marker = "id=\"" + Html.WordHtmlText.Encode(DocxHtml.DocxBlockHtmlRenderer.BookmarkElementId(name)) + "\"></span>";
            string endMarker = "<span class=\"bookmark-end\" data-bookmark=\"" + Html.WordHtmlText.Encode(name) + "\"></span>";
            int at = html.IndexOf(marker, StringComparison.Ordinal);
            string after = at < 0 ? html : html.Substring(at + marker.Length);
            // the text up to {\*\bkmkend}: in this block, else on through the next blocks (a bookmark over paragraphs)
            var text = new System.Text.StringBuilder();
            for (int next = block + 1; ; next++)
            {
                int end = after.IndexOf(endMarker, StringComparison.Ordinal);
                if (end >= 0) { text.Append(PlainHtmlText(after.Substring(0, end))); break; }
                text.Append(PlainHtmlText(after));
                if (next >= _index.BlockCount || text.Length > 64 * 1024) break;
                long nextPosition = _file.Position;
                try { after = renderer.Render(_file, _index, LookupTable, next).html; }
                finally { _file.Position = nextPosition; }
                text.Append(' ');
            }
            return text.ToString().Trim();
        }
        finally { _isReadingBookmarkText = false; }
    }

    public IReadOnlyList<WordDocumentBlockHtml> RenderBlocks(int firstBlockIndex, int count)
    {
        lock (_readLock)
        {
            if (_passValues is null) _completedPass = null;     // a viewer: the short file's finished pass is not needed
            CoverKnownBlocks(firstBlockIndex + (long)Math.Max(0, count));
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try { return _blockRenderGuard.Render(firstBlockIndex, count, _index.BlockCount, RenderBlocksLocked, _table.BlockKindOf); }
            finally { _releasableFile?.Release(); }
        }
    }

    private List<WordDocumentBlockHtml> RenderBlocksLocked(int firstBlockIndex, int count) => RenderBlocksLocked(firstBlockIndex, count, isNotesOnly: false);

    /// <param name="isNotesOnly">For the notes pane: the blocks are parsed only for their notes, so the drop cap carried in from
    /// the block before (one more block parsed per run) and the body HTML's float hoisting are skipped - both shape only the
    /// body HTML, which the caller drops (a note's HTML is built in its own flow, never from the body's).</param>
    private List<WordDocumentBlockHtml> RenderBlocksLocked(int firstBlockIndex, int count, bool isNotesOnly)
    {
        int first = Math.Max(0, firstBlockIndex);
        int end = (int)Math.Min(_index.BlockCount, (long)firstBlockIndex + Math.Max(0, count));
        var result = new List<WordDocumentBlockHtml>(Math.Max(0, end - first));
        // A drop-cap frame paragraph at the end of the block before the window is drawn in the window's first paragraph.
        (WordParagraphFormatting format, string html)? carried = null;
        if (!isNotesOnly && first > 0 && first < end && _table.BlockKindOf(first - 1) == WordDocumentBlockKind.Paragraph)   // a table row never ends in a drop cap
        {
            _fieldContext.CurrentBlock = first - 1;
            _renderer.IncomingDropCap = null;
            _renderer.Render(_file, _index, _table, first - 1);
            carried = _renderer.PendingDropCap;
        }
        for (int blockIndex = first; blockIndex < end; blockIndex++)
        {
            _renderer.IncomingDropCap = carried;
            _fieldContext.CurrentBlock = blockIndex;
            _fieldContext.UsedIncompleteIndex = false;
            _renderer.ColumnWidthPt = WordDocumentPageSetup.TextWidthPointsAt(Sections, blockIndex);
            _renderer.ColumnLeftPt = WordDocumentPageSetup.ColumnLeftPointsAt(Sections, blockIndex);
            (string html, IReadOnlyList<WordDocumentNoteHtml> notes) = _renderer.Render(_file, _index, _table, blockIndex);
            carried = _renderer.PendingDropCap ?? _renderer.IncomingDropCap;     // an initial before a table runs on to the next paragraph
            if (carried is { } last && blockIndex == _index.BlockCount - 1)
                html += "<p>" + last.html + "</p>";                                   // nothing follows: the initial stays a paragraph
            WordDocumentBlockKind kind = _table.BlockKindOf(blockIndex);
            // the last row known while the index builds: whether the next row continues its cells (no bottom line there) is noted
            // when that row is indexed, so it is drawn again once the index is complete
            bool isRowAwaitingNext = kind == WordDocumentBlockKind.TableRow && _builder is not null && blockIndex == _index.BlockCount - 1;
            result.Add(new WordDocumentBlockHtml(blockIndex, kind, isNotesOnly ? html : Html.WordParagraphFloats.Hoist(html), notes, _fieldContext.UsedIncompleteIndex || isRowAwaitingNext));
        }
        return result;
    }

    /// <inheritdoc/>
    /// <remarks>Id "block:ordinal": that block is parsed again (one block's bytes) keeping only that picture's data.</remarks>
    /// <inheritdoc/>
    /// <remarks>The header's {\info} group: a forward scan of the file's start that stops at the body's first paragraph.</remarks>
    public WordDocumentProperties ReadProperties()
    {
        lock (_readLock)
        {
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            long position = _file.Position;
            try { return new RtfFieldProperties(_file).Document; }
            finally
            {
                _file.Position = position;
                _releasableFile?.Release();
            }
        }
    }

    /// <summary>A block's list label as fields read it: a picture bullet reads as a bullet (as .docx does).</summary>
    private string? FieldListLabelOf(int block)
    {
        using WordDocumentRereads.Scope reread = WordDocumentRereads.Reread();     // a field reads another block: a known re-read
        return LookupTable.ListLabelOf(block) is { } label && Html.WordListLabelHtml.PictureOf(label) is not null ? "•" : LookupTable.ListLabelOf(block);
    }

    /// <summary>\facingp (RTF 1.5 spec, Document Formatting Properties: "Facing pages (activates odd/even headers and gutters)").</summary>
    public bool HasEvenAndOddHeaders { get { lock (_readLock) return _index.HeadersFooters.HasFacingPages; } }

    /// <inheritdoc/>
    /// <remarks>\margmirror (LibreOffice rtfdispatchflag.cxx:1294-1296: settings mirrorMargins), kept in the index.</remarks>
    public bool HasMirrorMargins { get { lock (_readLock) return _index.HasMirrorMargins; } }

    /// <inheritdoc cref="IWordDocumentWithParagraphSpacing.UsesLargerParagraphSpacing"/>
    public bool UsesLargerParagraphSpacing { get { lock (_readLock) return _index.UsesLargerParagraphSpacing; } }

    /// <summary>The {\*\ftnsep} group rendered as a story (<see cref="IWordDocumentWithNoteSeparator"/>); null when the file has none.</summary>
    public string? RenderFootnoteSeparator()
    {
        int id;
        lock (_readLock) id = _index.HeadersFooters.FootnoteSeparatorId;
        return id > 0 && RenderHeaderFooter(id) is { Html.Length: > 0 } story ? story.Html : null;
    }

    /// <summary>
    /// Header / footer story <paramref name="id"/>: its {\header*} / {\footer*} group alone is parsed, from the snapshot the index kept
    /// (<see cref="RtfHeaderFooterTable"/>) - never the body. Kept in a small cache (ids are stable while the document is open).
    /// </summary>
    public WordDocumentHeaderFooterHtml? RenderHeaderFooter(int id)
    {
        lock (_readLock)
        {
            if (_storyCache.TryGetValue(id, out WordDocumentHeaderFooterHtml? cached)) return cached;
            RtfHeaderFooterTable stories = _index.HeadersFooters;
            if (!stories.Contains(id)) return null;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                _storyRenderer ??= new RtfBlockHtmlRenderer(_index.Tables) { FieldContext = _fieldContext };
                IReadOnlyList<WordDocumentSection> sections = Sections;
                _storyRenderer.ColumnWidthPt = sections.Count > 0 ? sections[0].TextWidthTwips / 20.0 : WordDocumentPageSetup.DefaultTextWidthTwips / 20.0;
                _storyRenderer.ColumnLeftPt = sections.Count > 0 && sections[0].ColumnLeftTwips >= 0 ? sections[0].ColumnLeftTwips / 20.0 : -1;
                long position = _file.Position;
                string html;
                try { html = _storyRenderer.RenderStory(_file, stories, id); }
                finally { _file.Position = position; }
                var story = new WordDocumentHeaderFooterHtml(id, Html.WordParagraphFloats.Hoist(html));
                if (_storyCache.Count >= StoryCacheLimit) _storyCache.Clear();
                if (_builder is null || id < stories.Count) _storyCache[id] = story;   // the last story of a partial index may still grow
                return story;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>Stories kept rendered: a document's sections share a few (Word repeats one set per section).</summary>
    private const int StoryCacheLimit = 32;
    private readonly Dictionary<int, WordDocumentHeaderFooterHtml> _storyCache = new();
    private RtfBlockHtmlRenderer? _storyRenderer;

    public WordDocumentPicture? ReadPicture(string pictureId)
    {
        if (pictureId is not null && pictureId.StartsWith(RtfBlockHtmlRenderer.StoryPicturePrefix, StringComparison.Ordinal))
            return ReadStoryPicture(pictureId.Substring(RtfBlockHtmlRenderer.StoryPicturePrefix.Length));
        if (pictureId is not null && pictureId.StartsWith(RtfListNumbering.ListPicturePrefix, StringComparison.Ordinal))
            return ReadListPicture(pictureId.Substring(RtfListNumbering.ListPicturePrefix.Length));
        string[] parts = (pictureId ?? "").Split(':');
        if (parts.Length != 2 || !int.TryParse(parts[0], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int blockIndex)
            || !int.TryParse(parts[1], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int ordinal))
            return null;
        lock (_readLock)
        {
            if (blockIndex >= _index.BlockCount) return null;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                return _renderer.ReadPicture(_file, _index, _table, blockIndex, ordinal) is { Data: { } data } picture
                    ? WordPictureHtml.Picture(picture.Extension, data) : null;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>A header / footer picture "hf{id}:{ordinal}": that story is parsed again keeping only that picture's data.</summary>
    private WordDocumentPicture? ReadStoryPicture(string idAndOrdinal)
    {
        string[] parts = idAndOrdinal.Split(':');
        if (parts.Length != 2 || !int.TryParse(parts[0], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int id)
            || !int.TryParse(parts[1], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int ordinal))
            return null;
        lock (_readLock)
        {
            RtfHeaderFooterTable stories = _index.HeadersFooters;
            if (!stories.Contains(id)) return null;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            long position = _file.Position;
            try
            {
                var renderer = new RtfBlockHtmlRenderer(_index.Tables) { FieldContext = _fieldContext };
                return renderer.ReadStoryPicture(_file, stories, id, ordinal) is { Data: { } data } picture ? WordPictureHtml.Picture(picture.Extension, data) : null;
            }
            finally
            {
                _file.Position = position;
                _releasableFile?.Release();
            }
        }
    }

    /// <summary>List picture N ({\*\listpicture}): its {\pict} body is read from the offset the index kept.</summary>
    private WordDocumentPicture? ReadListPicture(string number)
    {
        if (!int.TryParse(number, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int index)) return null;
        lock (_readLock)
        {
            if (index >= _index.Tables.ListPictures.Count) return null;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                RtfPicture picture = new RtfParser(_renderer, _index.Tables, readsHeaderTables: false).ReadPictureAt(_file, _index.Tables.ListPictures[index].Offset);
                return picture.Data is { } data ? WordPictureHtml.Picture(picture.Extension, data) : null;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// Notes are inline in RTF (footnote groups): only the blocks holding the window's notes are rendered - all of the
    /// window's runs under one lock, one source check and one file open.
    /// </summary>
    public IReadOnlyList<WordDocumentNoteHtml> RenderNotes(int firstNoteIndex, int count)
    {
        lock (_readLock)
        {
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            _renderer.IsNotesOnly = true;
            try { return WordDocumentNoteWindow.RenderFromBlocks(NoteReferences, firstNoteIndex, count, (first, blocks) => RenderBlocksLocked(first, blocks, isNotesOnly: true)); }
            finally
            {
                _renderer.IsNotesOnly = false;
                _releasableFile?.Release();
            }
        }
    }

    public IReadOnlyList<WordDocumentHeading> Headings { get { lock (_readLock) return _index.Headings; } }

    public (int footnotes, int endnotes) NoteCounts { get { lock (_readLock) return (_footnoteCount, _endnoteCount); } }

    public IReadOnlyList<WordDocumentNoteReference> NoteReferences
    {
        get { lock (_readLock) return _noteReferences ??= _index.NoteReferences.Select(r => new WordDocumentNoteReference(r.Kind, r.Number, r.BlockIndex)).ToArray(); }
    }
    private WordDocumentNoteReference[]? _noteReferences;

    public void Dispose() => _file.Dispose();
}
