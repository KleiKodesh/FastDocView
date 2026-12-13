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
        var scanner = new DocxBodyBlockScanner(labeller.Resolve, headingLevelOfStyle: null);
        scanner.SeedAtBodyLevel(anchor.Offset);
        return new Span { Anchor = anchorIndex, Scanner = scanner, Labeller = labeller, ScannedTo = anchor.Offset, IsComplete = anchor.Offset >= SpanEnd(anchorIndex),
                          Heuristic = heuristic && _index.FirstInvalidListAnchor(anchorIndex) is not null };
    }

    private Span GetSpan(int anchorIndex)
    {
        // a span scanned from a guessed state is used only while drawing and only while its state still waits to be folded
        if (_spans.TryGetValue(anchorIndex, out Span? cached) && cached.Heuristic
            && (!DrawsHeuristically || _index.FirstInvalidListAnchor(anchorIndex) is not { } stillInvalid || stillInvalid >= anchorIndex))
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
            bool guess = DrawsHeuristically && _index.FirstInvalidListAnchor(anchorIndex) is { } invalid && invalid < anchorIndex;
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

    private void FoldListState(int invalid, Span before, List<(int FirstBlock, int BlockCount)>? changed = null)
    {
        while (!before.IsComplete) ScanMore(before);
        ListSpansFoldedForTest++;
        bool differs = _index.SetRefoldedListState(invalid, before.Labeller.ExportState());
        if (!differs) return;
        // the span starting at this anchor counts from a new state: its labels change (VS Code onDidChangeTokens ranges)
        int first = AnchorAt(invalid).FirstBlock, count = SpanBlockCount(invalid);
        if (changed is null) return;
        if (changed.Count > 0 && changed[changed.Count - 1] is var last && last.FirstBlock + last.BlockCount == first)
            changed[changed.Count - 1] = (last.FirstBlock, last.BlockCount + count);
        else changed.Add((first, count));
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
    /// Folds list states still to fold for about <paramref name="milliseconds"/> (at least one span): VS Code
    /// <c>DefaultBackgroundTokenizer._backgroundTokenizeForAtLeast1ms</c> (<c>_tokenizeOneInvalidLine</c> until the time is
    /// spent or every state is valid), the host calling it when idle as VS Code's <c>runWhenGlobalIdle</c> does. The spans
    /// are scanned outside the span cache (the viewport's spans stay cached). Returns whether states remain to fold.
    /// </summary>
    internal bool FoldListStatesFor(double milliseconds, List<(int FirstBlock, int BlockCount)>? changed = null)
    {
        long began = System.Diagnostics.Stopwatch.GetTimestamp();
        while (_index.FirstInvalidListAnchor(int.MaxValue) is { } invalid)
        {
            Span before = _spans.TryGetValue(invalid - 1, out Span? cached) && !cached.Heuristic ? cached : NewSpan(invalid - 1);
            FoldListState(invalid, before, changed);
            if (_spans.TryGetValue(invalid, out Span? guessed) && guessed.Heuristic) _spans.Remove(invalid);
            if ((System.Diagnostics.Stopwatch.GetTimestamp() - began) * 1000.0 / System.Diagnostics.Stopwatch.Frequency > milliseconds) break;
        }
        return _index.FirstInvalidListAnchor(int.MaxValue) is not null;
    }

    /// <summary>Scans the span until block <paramref name="localIndex"/> has started (its offset and kind are known).</summary>
    private Span EnsureStarted(int blockIndex, out int localIndex)
    {
        if ((uint)blockIndex >= (uint)BlockCount) throw new ArgumentOutOfRangeException(nameof(blockIndex));
        int anchorIndex = _index.AnchorIndexOf(blockIndex);
        localIndex = blockIndex - AnchorAt(anchorIndex).FirstBlock;
        Span span = GetSpan(anchorIndex);
        while (span.Scanner.BlockStartOffsets.Count <= localIndex)
        {
            if (span.IsComplete) throw new InvalidDataException($"Word index: block {blockIndex} not found in its span (the document changed?).");
            ScanMore(span);
        }
        return span;
    }

    /// <summary>Scans until the block's own content is complete (the next block started, or the span ended): style, label and text length are final.</summary>
    private Span EnsureFinished(int blockIndex, out int localIndex)
    {
        Span span = EnsureStarted(blockIndex, out localIndex);
        if (localIndex + 1 < SpanBlockCount(span.Anchor))
            while (span.Scanner.BlockStartOffsets.Count <= localIndex + 1) { if (span.IsComplete) throw new InvalidDataException("Word index: span shorter than its block count."); ScanMore(span); }
        else
            while (!span.IsComplete) ScanMore(span);
        return span;
    }

    private void ScanMore(Span span)
    {
        long end = SpanEnd(span.Anchor);
        int toRead = (int)Math.Min(ChunkSize, end - span.ScannedTo);
        if (toRead <= 0) { span.IsComplete = true; return; }
        _ring.CloseGapTo(_view, span.ScannedTo);   // the next span's anchor, just past the bytes the previous scan reached: the ring stays one piece
        if (_view.Position != span.ScannedTo) _view.Position = span.ScannedTo;
        int read = _view.Read(_chunk, 0, toRead);
        if (read <= 0) throw new EndOfStreamException("Part ended inside a span.");
        Retain(span.ScannedTo, _chunk, read);
        span.Scanner.Feed(_chunk, read);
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

    public string? StyleIdOf(int blockIndex)
    {
        if (IsAnchorPredecessor(blockIndex, out DocxIndexAnchor anchor)) return anchor.PreviousStyleId;
        Span span = EnsureFinished(blockIndex, out int local);
        short styleIndex = span.Scanner.BlockStyleIds[local];
        return styleIndex >= 0 ? span.Scanner.StyleIdTable[styleIndex] : null;
    }

    public DocxListLabel? ListLabelOf(int blockIndex)
    {
        Span span = EnsureFinished(blockIndex, out int local);
        int labelIndex = span.Scanner.BlockListLabelIds[local];
        return labelIndex >= 0 ? span.Scanner.ListLabels[labelIndex] : null;
    }

    public string? OpenFieldsAt(int blockIndex) => _index.OpenFieldsAt(blockIndex);

    public ReadOnlySpan<DocxNoteReference> NoteReferencesInBlocks(int firstBlockIndex, int lastBlockIndex)
        => _index.NoteReferencesInBlocks(firstBlockIndex, lastBlockIndex);
}
