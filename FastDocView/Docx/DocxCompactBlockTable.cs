namespace FastDocView.Docx;

/// <summary>
/// Serves <see cref="IDocxBlockTable"/> from a compact <see cref="DocxRandomAccessIndex"/>: a block's position,
/// kind, style, list label and text length are recovered by rescanning its span — from the span's anchor
/// (a block start at or after a deflate checkpoint) forward, with the same <see cref="DocxBodyBlockScanner"/>
/// and list counter the index pass ran (seeded with the anchor's numbering state), so every value equals
/// the one the pass found. A span is scanned only as far as asked and kept scanning on later requests;
/// a handful of spans stay cached (the ones around the window). The bytes inflated while scanning are kept
/// in a bounded ring (<see cref="RetainedBytes"/>, a <see cref="WordIndexByteRing"/>), and so are the bytes a window
/// reads past the scan: a window that was just located, or is shown again (forward or paged back), is rendered from
/// them without inflating again, and a longer read (<see cref="ReadBlockBytes"/>: a window, a search batch of
/// thousands of blocks) collects the bytes as the scan passes them, whatever its length — one inflate pass,
/// never a seek back to a checkpoint for bytes that were just inflated.
/// </summary>
internal sealed partial class DocxCompactBlockTable : IDocxBlockTable
{
    private const int MaxCachedSpans = 8;
    private const int ChunkSize = 1 << 16;
    private const int RetainedBytes = 1 << 19;          // holds a whole anchor span + a chunk, so a located window is always still in the ring

    private sealed class Span
    {
        public int Anchor;
        public DocxBodyBlockScanner Scanner = null!;
        public DocxDocumentParts.DocxListLabeller Labeller = null!;
        public long ScannedTo;
        public bool IsComplete;
        public long LastUse;
        /// <summary>Scanned from a guessed list state (VS Code tokenizeHeuristically): its labels may be wrong until folded.</summary>
        public bool Heuristic;
    }

    private readonly DocxRandomAccessIndex _index;
    private readonly Stream _view;
    private readonly Func<DocxDocumentParts.DocxListLabeller> _labellerFactory;
    private readonly Dictionary<int, Span> _spans = new();
    private readonly byte[] _chunk = new byte[ChunkSize];
    private long _useCounter;

    // the last bytes read from the view (by the scan or by a read past it), one contiguous range extended at either end
    private readonly WordIndexByteRing _ring = new(RetainedBytes, RetainedBytes);

    // a read in progress (ReadBlockBytes): every scanned chunk that continues it is appended as it passes. The buffer is
    // reused across reads, bounded by the largest read so far (a search batch's few MB): growing a fresh one per batch
    // was a large-object allocation per chunk
    private byte[] _collected = new byte[ChunkSize];
    private int _collectedLength;
    private bool _isCollecting;
    private long _collectorEnd;

    public DocxCompactBlockTable(DocxRandomAccessIndex index, Stream view, Func<DocxDocumentParts.DocxListLabeller> labellerFactory)
    {
        _index = index;
        _view = view;
        _labellerFactory = labellerFactory;
    }

    public int BlockCount => _index.BlockCount;
    public string RootOpenTag => _index.RootOpenTag;

    /// <summary>Span anchor <paramref name="anchor"/> (over an edited body's records: O(log n), nothing listed).</summary>
    private DocxIndexAnchor AnchorAt(int anchor) => _index.AnchorAt(anchor);
    private int AnchorCount => _index.AnchorCount;

    private long SpanEnd(int anchor) => anchor + 1 < AnchorCount ? AnchorAt(anchor + 1).Offset : _index.BodyEndOffset;
    private int SpanBlockCount(int anchor) => (anchor + 1 < AnchorCount ? AnchorAt(anchor + 1).FirstBlock : BlockCount) - AnchorAt(anchor).FirstBlock;

    /// <summary>True when the block is the one just before an anchor and its span is not scanned up to it: the anchor's record answers.</summary>
    private bool IsAnchorPredecessor(int blockIndex, out DocxIndexAnchor anchor)
    {
        int next = _index.AnchorIndexOf(blockIndex) + 1;
        if (next < AnchorCount && AnchorAt(next).FirstBlock == blockIndex + 1
            && !(_spans.TryGetValue(next - 1, out Span? span) && span.Scanner.BlockStartOffsets.Count > blockIndex - AnchorAt(next - 1).FirstBlock))
        {
            anchor = AnchorAt(next);
            return true;
        }
        anchor = null!;
        return false;
    }

    private Span NewSpan(int anchorIndex, bool heuristic = false)
    {
        byte[] state = heuristic ? GuessListState(anchorIndex) ?? ListStateAt(anchorIndex) : ListStateAt(anchorIndex);
        DocxIndexAnchor anchor = AnchorAt(anchorIndex);
        DocxDocumentParts.DocxListLabeller labeller = _labellerFactory();
        labeller.ImportState(state);
        var scanner = new DocxBodyBlockScanner(labeller, headingLevelOfStyle: null);
        scanner.ReserveBlocks(SpanBlockCount(anchorIndex));
        scanner.SeedAtBodyLevel(anchor.Offset);
        return new Span { Anchor = anchorIndex, Scanner = scanner, Labeller = labeller, ScannedTo = anchor.Offset, IsComplete = anchor.Offset >= SpanEnd(anchorIndex),
                          Heuristic = heuristic && _index.FirstInvalidListAnchor(anchorIndex) is not null };
    }

    /// <param name="needsNumbers">
    /// The right list numbers are read from the span, so every state before it is folded first (unless drawing). A block's place, kind, style and
    /// text length do not hang on them. LibreOffice does: counts an item's number when that is asked for (SwNumberTree.cxx Validate), nothing else waits.
    /// </param>
    private Span GetSpan(int anchorIndex, bool needsNumbers = true)
    {
        bool mayGuess = DrawsHeuristically || !needsNumbers;
        // a span scanned from a guessed state is used only where the numbers may be guessed, and only while its state still waits to be folded
        if (_spans.TryGetValue(anchorIndex, out Span? cached) && cached.Heuristic
            && (!mayGuess || _index.FirstInvalidListAnchor(anchorIndex) is not { } stillInvalid || stillInvalid >= anchorIndex))
            _spans.Remove(anchorIndex);
        if (!_spans.TryGetValue(anchorIndex, out Span? span))
        {
            if (_spans.Count >= MaxCachedSpans)
            {
                int oldest = _spans.OrderBy(pair => pair.Value.LastUse).First().Key;
                _spans.Remove(oldest);
            }
            // VS Code tokenizeHeuristically: while drawing, a span past the first state still to fold (the viewport does
            // not reach it) is scanned from a guessed state instead of folding every span before it synchronously
            bool guess = mayGuess && _index.FirstInvalidListAnchor(anchorIndex) is { } invalid && invalid < anchorIndex;
            span = NewSpan(anchorIndex, guess);
            _spans[anchorIndex] = span;
        }
        span.LastUse = ++_useCounter;
        return span;
    }

    /// <summary>
    /// The list state at anchor <paramref name="anchorIndex"/>, after folding again the states an edit invalidated before it
    /// (VS Code <c>TokenizerWithStateStoreAndTextModel.updateTokensUntilLine</c>, as <c>forceTokenization</c> asks it for a
    /// line: from the first invalid state on, each span scanned from the state before it, until the anchor asked for or a
    /// state equal to its old one). O(spans folded); <see cref="FoldListStatesFor"/> folds the rest in bounded steps.
    /// </summary>
    private byte[] ListStateAt(int anchorIndex)
    {
        while (_index.FirstInvalidListAnchor(anchorIndex) is { } invalid) FoldListState(invalid, GetSpan(invalid - 1));
        return _index.ListStateOf(anchorIndex);
    }

    /// <summary>For tests: spans scanned to fold a list state again.</summary>
    internal static int ListSpansFoldedForTest;

    // the block ranges whose labels a fold changed and no FoldListStatesFor call has handed out yet: every fold adds to it,
    // the one a read or a save forces as much as the idle steps' (VS Code: forceTokenization -> updateTokensUntilLine ->
    // setTokens fires onDidChangeTokens like the background tokenizer does)
    private readonly List<(int FirstBlock, int BlockCount)> _pendingChanged = [];

    private void FoldListState(int invalid, Span before)
    {
        while (!before.IsComplete) ScanMore(before);
        ListSpansFoldedForTest++;
        bool differs = _index.SetRefoldedListState(invalid, before.Labeller.ExportState());
        if (!differs) return;
        // the span starting at this anchor counts from a new state: its labels change (VS Code onDidChangeTokens ranges)
        AddChanged(_pendingChanged, AnchorAt(invalid).FirstBlock, SpanBlockCount(invalid));
    }

    private static void AddChanged(List<(int FirstBlock, int BlockCount)> ranges, int first, int count)
    {
        if (count <= 0) return;
        if (ranges.Count > 0 && ranges[ranges.Count - 1] is var last && last.FirstBlock + last.BlockCount == first)
            ranges[ranges.Count - 1] = (last.FirstBlock, last.BlockCount + count);
        else ranges.Add((first, count));
    }

    /// <summary>The ranges no step has handed out yet, taken (a new table after an edit carries them on, shifted by the edit).</summary>
    internal List<(int FirstBlock, int BlockCount)> TakePendingChanged()
    {
        var taken = new List<(int, int)>(_pendingChanged);
        _pendingChanged.Clear();
        _foldSpan = null;
        return taken;
    }

    /// <summary>Whether a fold changed labels no <see cref="FoldListStatesFor"/> call has handed out yet.</summary>
    internal bool HasPendingChanged => _pendingChanged.Count > 0;

    internal List<(int FirstBlock, int BlockCount)> PendingChangedCopy() => new(_pendingChanged);

    /// <summary>Ranges carried over from the table before an edit (blocks of this table).</summary>
    internal void AddPendingChanged(IEnumerable<(int FirstBlock, int BlockCount)> ranges)
    {
        foreach (var (first, count) in ranges)
        {
            int from = Math.Max(0, first), to = Math.Min(BlockCount, first + count);
            AddChanged(_pendingChanged, from, to - from);
        }
    }

    /// <summary>
    /// The guessed list state at anchor <paramref name="anchorIndex"/> (VS Code <c>guessStartState</c>): the state it had
    /// before the edits not yet folded - folding stops where a state equals that old one, so a guess the fold confirms needs
    /// no redraw, and one it changes lies in the ranges the fold reports. Null when unknown (a new anchor).
    /// </summary>
    private byte[]? GuessListState(int anchorIndex) => _index.ListStateBeforeEdit(anchorIndex);

    /// <summary>Set while blocks are drawn: spans past the first state still to fold use a guessed state (VS Code viewport heuristic).</summary>
    internal bool DrawsHeuristically { get; set; }

    /// <summary>
    /// Folds list states still to fold for about <paramref name="milliseconds"/>: VS Code
    /// <c>DefaultBackgroundTokenizer._backgroundTokenizeForAtLeast1ms</c> (<c>_tokenizeOneInvalidLine</c> while
    /// <c>sw.elapsed() &lt;= 1</c>), the host calling it when idle as VS Code's <c>runWhenGlobalIdle</c> does. VS Code checks
    /// the time per line; a span is many blocks, so the time is checked per <see cref="FoldStepBytes"/> scanned and a
    /// half-scanned span is kept (<c>_foldSpan</c>) and resumed by the next call: a step is about one chunk at least, never
    /// a whole span. The spans are scanned outside the span cache (the viewport's spans stay cached). Hands out into
    /// <paramref name="changed"/> every range a fold changed since the last call that took them, the folds that reads,
    /// draws and saves forced included (VS Code onDidChangeTokens); with null they stay pending. Returns whether states remain.
    /// </summary>
    internal bool FoldListStatesFor(double milliseconds, List<(int FirstBlock, int BlockCount)>? changed = null)
    {
        long began = System.Diagnostics.Stopwatch.GetTimestamp();
        double[]? parts = FoldStepPartsForTest is null ? null : new double[5];
#if !NETFRAMEWORK
        TimeSpan pausedBefore = parts is null ? default : GC.GetTotalPauseDuration();
#endif
        long mark = began;
        void Spent(int part)
        {
            if (parts is null) return;
            long now = System.Diagnostics.Stopwatch.GetTimestamp();
            parts[part] += (now - mark) * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
            mark = now;
        }
        double Elapsed() => (System.Diagnostics.Stopwatch.GetTimestamp() - began) * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
        bool worked = false;
        // VS Code _backgroundTokenizeForAtLeast1ms: `do { if (sw.elapsed() > 1) break; _tokenizeOneInvalidLine(); } while
        // (_hasLinesToTokenize())` - the time checked before each unit of work, the first unit always done. A unit here is
        // one chunk scanned, or one state stored once its span is scanned.
        while (true)
        {
            if (worked && Elapsed() > milliseconds) break;
            int? first = _index.FirstInvalidListAnchor(int.MaxValue);
            Spent(3);
            if (first is not { } invalid) break;
            // the span before the first invalid state; its own state is valid, so a half-scanned one stays right until that
            // anchor is folded (by a read in between, say) - then it is dropped
            if (_foldSpan is not null && _foldSpan.Anchor != invalid - 1) { _foldSpan = null; FoldSpansDroppedForTest++; }
            if (_foldSpan is null)
            {
                _foldSpan = _spans.TryGetValue(invalid - 1, out Span? cached) && !cached.Heuristic ? cached : NewSpan(invalid - 1);
                Spent(0);
            }
            Span before = _foldSpan;
            worked = true;
            if (!before.IsComplete)
            {
                ScanMore(before, FoldStepBytes);
                Spent(1);
                continue;
            }
            _foldSpan = null;
            FoldListState(invalid, before);
            if (_spans.TryGetValue(invalid, out Span? guessed) && guessed.Heuristic) _spans.Remove(invalid);
            Spent(2);
        }
        if (changed is not null)
        {
            foreach (var (from, count) in _pendingChanged) AddChanged(changed, from, count);
            _pendingChanged.Clear();
        }
        bool more = _index.FirstInvalidListAnchor(int.MaxValue) is not null;
        Spent(3);
#if !NETFRAMEWORK
        if (parts is not null) parts[4] = (GC.GetTotalPauseDuration() - pausedBefore).TotalMilliseconds;
#endif
        FoldStepPartsForTest?.Add(parts!);
        return more;
    }

    /// <summary>For tests: per FoldListStatesFor call, ms spent in [opening the span, scanning chunks, storing states, finding the first invalid anchor, garbage-collection pauses (net only; they overlap the other parts, which include them)].</summary>
    internal static List<double[]>? FoldStepPartsForTest;

    /// <summary>For tests: half-scanned fold spans dropped because a read folded their anchor between two steps.</summary>
    internal static int FoldSpansDroppedForTest;

    /// <summary>For tests (net only, with DocxBodyBlockScanner.MeasuresAllocationForTest): bytes allocated by Feed, and bytes fed.</summary>
    internal static long FeedAllocatedForTest, FedBytesForTest;

    private Span? _foldSpan;

    /// <summary>For tests: a fold step stopped inside a span and keeps it to resume.</summary>
    internal bool HasHalfScannedFoldSpan => _foldSpan is { IsComplete: false };

    /// <summary>
    /// Before drawing blocks [<paramref name="firstBlock"/>, + <paramref name="count"/>): VS Code
    /// <c>TokenizerWithStateStoreAndTextModel.tokenizeHeuristically</c> - when the first state still to fold is at or past
    /// the viewport's first anchor ("tokenization has reached the viewport start"), the states are folded synchronously up
    /// to the viewport's last anchor (<c>updateTokensUntilLine</c>); only a viewport wholly past it draws from guessed
    /// states (<see cref="GuessListState"/>).
    /// </summary>
    internal void FoldForDraw(int firstBlock, int count)
    {
        if (count <= 0 || BlockCount == 0) return;
        int firstAnchor = _index.AnchorIndexOf(Math.Max(0, Math.Min(firstBlock, BlockCount - 1)));
        int lastAnchor = _index.AnchorIndexOf(Math.Max(0, Math.Min(firstBlock + count - 1, BlockCount - 1)));
        if (_index.FirstInvalidListAnchor(lastAnchor) is { } invalid && invalid >= firstAnchor)
            ListStateAt(lastAnchor);
    }

    /// <summary>How far <see cref="ItemsOfListsFrom"/> scans: 128 KB of the body, the blocks near the edit.</summary>
    private const int ItemScanBytes = 2 * ChunkSize;

    /// <summary>
    /// The blocks from <paramref name="block"/> on whose labels show a number of these lists (abstract ids), [first, last] pairs, and from which
    /// block on others may (null: none). LibreOffice tells an item's later siblings and what is under them (SwNumberTree.cxx NotifyInvalidChildren), kept
    /// in a tree of its items; here the blocks near are scanned for them, and a span farther off is passed over when the counters kept at
    /// the anchor after it say that it counts none of these lists.
    /// </summary>
    internal (List<int> Pairs, int? From) ItemsOfListsFrom(int block, HashSet<int> lists)
    {
        var pairs = new List<int>();
        int left = ItemScanBytes;
        DocxDocumentParts.DocxListLabeller? labeller = null;
        for (int anchor = block < BlockCount ? _index.AnchorIndexOf(block) : AnchorCount, first = anchor; anchor < AnchorCount; anchor++)
        {
            if (anchor > first && anchor + 1 < AnchorCount && _index.FirstInvalidListAnchor(anchor + 1) is null
                && !DocxHtml.DocxListCounter.Counts(AnchorAt(anchor + 1).ListStateDelta, lists, (labeller ??= _labellerFactory()).ListOf)) continue;
            Span span = GetSpan(anchor, needsNumbers: false);      // which list an item is in does not hang on the counters before it
            int spanFirst = AnchorAt(anchor).FirstBlock;
            for (int local = Math.Max(0, block - spanFirst); ; local++)
            {
                // the last block started is known whole only once the next one starts or the span ends
                while (!span.IsComplete && span.Scanner.BlockStartOffsets.Count <= local + 1)
                {
                    if (left <= 0) return (pairs, spanFirst + local);
                    long scanned = span.ScannedTo;
                    ScanMore(span);
                    left -= (int)(span.ScannedTo - scanned);
                }
                if (local >= span.Scanner.BlockStartOffsets.Count) break;
                if (span.Scanner.BlockListLabelIds[local] is var id && (id < 0 || span.Scanner.ListLabels.NumberedListOf(id) is not { } list || !lists.Contains(list))) continue;
                int item = spanFirst + local;
                if (pairs.Count > 0 && pairs[pairs.Count - 1] == item - 1) pairs[pairs.Count - 1] = item;
                else if (pairs.Count >= 2 * DocxEditOutcome.MaxChangedBlockRanges) return (pairs, item);
                else pairs.AddRange([item, item]);
            }
        }
        return (pairs, null);
    }

    /// <summary>Scans the span until block <paramref name="localIndex"/> has started (its offset and kind are known).</summary>
    private Span EnsureStarted(int blockIndex, out int localIndex, bool needsNumbers = false)
    {
        if ((uint)blockIndex >= (uint)BlockCount) throw new ArgumentOutOfRangeException(nameof(blockIndex));
        int anchorIndex = _index.AnchorIndexOf(blockIndex);
        localIndex = blockIndex - AnchorAt(anchorIndex).FirstBlock;
        Span span = GetSpan(anchorIndex, needsNumbers);
        while (span.Scanner.BlockStartOffsets.Count <= localIndex)
        {
            if (span.IsComplete) throw new InvalidDataException($"Word index: block {blockIndex} not found in its span (the document changed?).");
            ScanMore(span);
        }
        return span;
    }

    /// <summary>Scans until the block's own content is complete (the next block started, or the span ended): style, label and text length are final.</summary>
    private Span EnsureFinished(int blockIndex, out int localIndex, bool needsNumbers = false)
    {
        Span span = EnsureStarted(blockIndex, out localIndex, needsNumbers);
        if (localIndex + 1 < SpanBlockCount(span.Anchor))
            while (span.Scanner.BlockStartOffsets.Count <= localIndex + 1) { if (span.IsComplete) throw new InvalidDataException("Word index: span shorter than its block count."); ScanMore(span); }
        else
            while (!span.IsComplete) ScanMore(span);
        return span;
    }

    /// <summary>The bytes a fold step scans between two time checks: a quarter chunk (~0.5 ms), as VS Code checks per line.</summary>
    private const int FoldStepBytes = ChunkSize / 4;

    private void ScanMore(Span span, int maxBytes = ChunkSize)
    {
        long end = SpanEnd(span.Anchor);
        int toRead = (int)Math.Min(maxBytes, end - span.ScannedTo);
        if (toRead <= 0) { span.IsComplete = true; return; }
        _ring.CloseGapTo(_view, span.ScannedTo);   // the next span's anchor, just past the bytes the previous scan reached: the ring stays one piece
        if (_view.Position != span.ScannedTo) _view.Position = span.ScannedTo;
        int read = _view.Read(_chunk, 0, toRead);
        if (read <= 0) throw new EndOfStreamException("Part ended inside a span.");
        Retain(span.ScannedTo, _chunk, read);
#if !NETFRAMEWORK
        long allocatedBefore = DocxBodyBlockScanner.MeasuresAllocationForTest ? GC.GetAllocatedBytesForCurrentThread() : 0;
#endif
        span.Scanner.Feed(_chunk, read);
#if !NETFRAMEWORK
        if (DocxBodyBlockScanner.MeasuresAllocationForTest) { FeedAllocatedForTest += GC.GetAllocatedBytesForCurrentThread() - allocatedBefore; FedBytesForTest += read; }
#endif
        span.ScannedTo += read;
        if (span.ScannedTo >= end) span.IsComplete = true;
    }

    /// <summary>Keeps a scanned chunk: in the ring, and in the read in progress when it continues that.</summary>
    private void Retain(long offset, byte[] bytes, int count)
    {
        if (_isCollecting && offset == _collectorEnd) Collect(bytes, 0, count);
        _ring.Retain(offset, bytes, 0, count);
    }

    private void Collect(byte[] bytes, int from, int count)
    {
        if (_collectedLength + count > _collected.Length)
        {
            var bigger = new byte[Math.Max(_collectedLength + count, _collected.Length * 2)];
            Buffer.BlockCopy(_collected, 0, bigger, 0, _collectedLength);
            _collected = bigger;
        }
        Buffer.BlockCopy(bytes, from, _collected, _collectedLength, count);
        _collectedLength += count;
        _collectorEnd += count;
    }

    public byte[] ReadBlockBytes(Stream view, int firstBlockIndex, int lastBlockIndex)
    {
        long start = BlockStartOffset(firstBlockIndex);
        // what the scan already passed: the ring's bytes from the start on; then every chunk the scan reads while locating the end
        _collectedLength = 0;
        _collectorEnd = start;
        _isCollecting = true;
        if (_ring.Contains(start))
        {
            int held = (int)(_ring.End - start);
            if (held > _collected.Length) _collected = new byte[held];
            _collectedLength = _ring.CopyFrom(start, _collected, 0, held);
            _collectorEnd = start + _collectedLength;
        }
        long end;
        try { end = BlockEndOffset(lastBlockIndex); }
        finally { _isCollecting = false; }
        var bytes = new byte[end - start];
        int filled = (int)Math.Min(bytes.Length, _collectorEnd - start);
        Buffer.BlockCopy(_collected, 0, bytes, 0, filled);
        if (filled == bytes.Length) return bytes;
        // the rest (a block before an anchor answered without a scan, the body's tail, a span scanned earlier): from the ring
        // where it holds them, else from the view — retained, so the next window, which overlaps this one, starts inside the ring
        _ring.Fill(view, start, bytes, filled);
        return bytes;
    }

    public long BlockStartOffset(int blockIndex)
    {
        if ((uint)blockIndex < (uint)BlockCount && _index.HeldBlockStart(blockIndex) is { } held) return held;
        if (IsAnchorPredecessor(blockIndex, out DocxIndexAnchor anchor)) return anchor.PreviousBlockOffset;
        Span span = EnsureStarted(blockIndex, out int local);
        return span.Scanner.BlockStartOffsets[local];
    }

    /// <summary>
    /// How many blocks start before <paramref name="offset"/>: the anchors (in memory) narrow it to one span, so only that
    /// span is scanned (a binary search over every block would scan a span per probe).
    /// </summary>
    internal int BlocksStartingBefore(long offset)
    {
        int low = 0, high = AnchorCount;     // the first anchor at or after offset
        while (low < high)
        {
            int middle = (low + high) >>> 1;
            if (AnchorAt(middle).Offset < offset) low = middle + 1; else high = middle;
        }
        // blocks from anchor low on start at or after offset; those before anchor low - 1 start before it. No anchor
        // before offset (low 0): the blocks before the first anchor, if it is not block 0, are searched.
        int first = low == 0 ? 0 : AnchorAt(low - 1).FirstBlock, last = low < AnchorCount ? AnchorAt(low).FirstBlock : BlockCount;
        while (first < last)
        {
            int middle = (first + last) >>> 1;
            if (BlockStartOffset(middle) < offset) first = middle + 1; else last = middle;
        }
        return first;
    }

    public long BlockEndOffset(int blockIndex)
    {
        if (blockIndex + 1 >= BlockCount) return _index.BodyEndOffset;
        int next = _index.AnchorIndexOf(blockIndex + 1);
        if (AnchorAt(next).FirstBlock == blockIndex + 1) return AnchorAt(next).Offset;
        return BlockStartOffset(blockIndex + 1);
    }

    public WordDocumentBlockKind BlockKindOf(int blockIndex)
    {
        if (IsAnchorPredecessor(blockIndex, out DocxIndexAnchor anchor)) return anchor.PreviousBlockKind;
        Span span = EnsureStarted(blockIndex, out int local);
        return span.Scanner.BlockKinds[local];
    }

    public int BlockTextLengthOf(int blockIndex)
    {
        Span span = EnsureFinished(blockIndex, out int local);
        return span.Scanner.BlockTextLengths[local];
    }

    /// <summary>The exact text length when the block's span has been scanned past it, else null (the index's group average stands in).</summary>
    public int? KnownTextLength(int blockIndex)
    {
        if ((uint)blockIndex >= (uint)BlockCount) return null;
        int anchorIndex = _index.AnchorIndexOf(blockIndex);
        if (!_spans.TryGetValue(anchorIndex, out Span? span)) return null;
        int local = blockIndex - AnchorAt(anchorIndex).FirstBlock;
        bool finished = local + 1 < SpanBlockCount(anchorIndex) ? span.Scanner.BlockStartOffsets.Count > local + 1 : span.IsComplete;
        return finished ? span.Scanner.BlockTextLengths[local] : null;
    }

    /// <summary>Puts the exact lengths over the estimates in <paramref name="lengths"/>, for the blocks <see cref="KnownTextLength"/> knows: only the spans held are walked.</summary>
    public void KnownTextLengths(int[] lengths)
    {
        foreach (int anchorIndex in _spans.Keys)
        {
            int first = AnchorAt(anchorIndex).FirstBlock, end = Math.Min(lengths.Length, first + SpanBlockCount(anchorIndex));
            for (int block = first; block < end; block++) if (KnownTextLength(block) is { } length) lengths[block] = length;
        }
    }

    public string? StyleIdOf(int blockIndex)
    {
        if (IsAnchorPredecessor(blockIndex, out DocxIndexAnchor anchor)) return anchor.PreviousStyleId;
        Span span = EnsureFinished(blockIndex, out int local);
        short styleIndex = span.Scanner.BlockStyleIds[local];
        return styleIndex >= 0 ? span.Scanner.StyleIdTable[styleIndex] : null;
    }

    public DocxListLabel? ListLabelOf(int blockIndex)
    {
        Span span = EnsureFinished(blockIndex, out int local, needsNumbers: true);
        int labelIndex = span.Scanner.BlockListLabelIds[local];
        return labelIndex >= 0 ? span.Scanner.ListLabels[labelIndex] : null;
    }

    public string? OpenFieldsAt(int blockIndex) => _index.OpenFieldsAt(blockIndex);

    public ReadOnlySpan<DocxNoteReference> NoteReferencesInBlocks(int firstBlockIndex, int lastBlockIndex)
        => _index.NoteReferencesInBlocks(firstBlockIndex, lastBlockIndex);
}
