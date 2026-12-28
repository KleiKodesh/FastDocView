namespace FastDocView.Docx;

/// <summary>
/// Serves <see cref="IDocxBlockTable"/> from a compact <see cref="DocxRandomAccessIndex"/>: a block's position,
/// kind, style, list label and text length are recovered by rescanning its span — from the span's anchor
/// (a block start at or after a deflate checkpoint) forward, with the same <see cref="DocxBodyBlockScanner"/>
/// and list counter the index pass ran (counting on from what stands before the span), so every value equals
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
        public long ScannedTo;
        public bool IsComplete;
        public long LastUse;
    }

    private readonly DocxRandomAccessIndex _index;
    private readonly Stream _view;
    private readonly Func<DocxDocumentParts.DocxListLabeller> _labellerFactory;
    private readonly Dictionary<int, Span> _spans = new();
    private byte[]? _chunk;
    private long _useCounter;

    // the last bytes read from the view (by the scan or by a read past it), one contiguous range extended at either end
    private WordIndexByteRing? _heldRing;
    private WordIndexByteRing Ring => _heldRing ??= new WordIndexByteRing(RetainedBytes, RetainedBytes);

    // a read in progress (ReadBlockBytes): every scanned chunk that continues it is appended as it passes. The buffer is
    // reused across reads, bounded by the largest read so far (a search batch's few MB): growing a fresh one per batch
    // was a large-object allocation per chunk
    private byte[] _collected = [];
    private int _collectedLength;
    private bool _isCollecting;
    private long _collectorEnd;

    public DocxCompactBlockTable(DocxRandomAccessIndex index, Stream view, Func<DocxDocumentParts.DocxListLabeller> labellerFactory)
    {
        _index = index;
        _view = view;
        _labellerFactory = labellerFactory;
    }

    /// <summary>
    /// Takes over the buffers of the table of the same body before a change, and what it held of the body's bytes, moved by the change: a key then reads the paragraph it
    /// changed and nothing of the file (VS Code: the buffers and the pieces stay, pieceTreeBase.ts <c>insert</c>). The other table is as good as a new one after it: it makes its own again.
    /// </summary>
    /// <param name="change">What changed between the two; null: not known, or not one change. Then only the buffers are taken.</param>
    internal void TakeBuffersOf(DocxCompactBlockTable before, (long At, long Removed, long Added)? change)
    {
        (_chunk, before._chunk) = (before._chunk, null);
        (_heldRing, before._heldRing) = (before._heldRing, null);
        if (before._collected.Length <= RetainedBytes) _collected = before._collected;      // (a long read's goes)
        before._collected = [];
        if (_heldRing is not { } ring) return;
        if (change is { } made) ring.Follow(made.At, made.Removed, made.Added, _view);
        else ring.Clear();
        if (DocxWindowedDocument.VerifiesTreeBoundsForTest && !ring.IsEmpty)
        {
            var held = new byte[ring.End - ring.Start];
            var fresh = new byte[held.Length];
            ring.CopyFrom(ring.Start, held, 0, held.Length);
            _view.Position = ring.Start;
            for (int filled = 0; filled < fresh.Length;)
                filled += _view.Read(fresh, filled, fresh.Length - filled) is var read and > 0 ? read : throw new EndOfStreamException("What the table holds ends past the body.");
            if (!held.AsSpan().SequenceEqual(fresh)) throw new DocxTreeBoundsException("What the table kept over an edit is not what the body holds.");
        }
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

    private Span NewSpan(int anchorIndex)
    {
        ReadListRunsBefore(anchorIndex);
        DocxIndexAnchor anchor = AnchorAt(anchorIndex);
        DocxDocumentParts.DocxListLabeller labeller = _labellerFactory();
        labeller.StartAt(_index.ListStartOf(anchorIndex));
        var scanner = new DocxBodyBlockScanner(labeller, headingLevelOfStyle: null);
        scanner.ReserveBlocks(SpanBlockCount(anchorIndex));
        scanner.SeedAtBodyLevel(anchor.Offset);
        return new Span { Anchor = anchorIndex, Scanner = scanner, ScannedTo = anchor.Offset, IsComplete = anchor.Offset >= SpanEnd(anchorIndex) };
    }

    private Span GetSpan(int anchorIndex)
    {
        if (!_spans.TryGetValue(anchorIndex, out Span? span))
        {
            span = NewSpan(anchorIndex);
            if (_spans.Count >= MaxCachedSpans)
            {
                int oldest = _spans.OrderBy(pair => pair.Value.LastUse).First().Key;
                _spans.Remove(oldest);
            }
            _spans[anchorIndex] = span;
        }
        span.LastUse = ++_useCounter;
        return span;
    }

    /// <summary>
    /// The spans before <paramref name="anchorIndex"/> whose list items an edit changed (two an edit of one range at most, whatever its size; a Replace All that takes list items out in many places: each of those spans) are read again: what
    /// they do to their lists now. The numbers after them follow (<see cref="DocxListSpans"/>): no other span is read for them.
    /// </summary>
    /// <param name="anchorIndex">Null: all such spans.</param>
    private void ReadListRunsBefore(int? anchorIndex)
    {
        while (_index.FirstUnreadListSpan(anchorIndex) is { } unread)
        {
            Span span = GetSpan(unread);
            while (!span.IsComplete) ScanMore(span);
            ListSpansReadForTest++;
            _index.SetListRun(unread, span.Scanner.ListLabels.RunOf(0, span.Scanner.ListLabels.End));
        }
    }

    /// <summary>
    /// Where a list whose counters differ at <paramref name="levels"/> (a bit each) before block <paramref name="blockIndex"/> counts alike again: the block
    /// after the item that gave the last of them a number of its own; <see cref="BlockCount"/>: nowhere. Read: the rest of the block's span and the one span
    /// where it happens, found from what the spans between do to the list (O(log spans)).
    /// </summary>
    internal int EndOfListDifference(int blockIndex, int listId, int levels)
    {
        if (blockIndex >= BlockCount) return BlockCount;
        int anchor = _index.AnchorIndexOf(blockIndex);
        if (EndIn(anchor, blockIndex - AnchorAt(anchor).FirstBlock) is { } near) return near;
        ReadListRunsBefore(null);
        if (_index.FirstListSpanSetting(anchor, listId, levels) is not { } far) return BlockCount;
        // (an override at its first use sets its level too, which the items alone do not tell: then the span's end)
        return EndIn(far, 0) ?? (far + 1 < AnchorCount ? AnchorAt(far + 1).FirstBlock : BlockCount);

        int? EndIn(int anchorIndex, int local)
        {
            Span span = GetSpan(anchorIndex);
            for (int blocks = SpanBlockCount(anchorIndex); local < blocks; local++)
            {
                while (span.Scanner.BlockStartOffsets.Count <= local + 1 && !span.IsComplete) ScanMore(span);
                int id = span.Scanner.BlockListLabelIds[local];
                if (id < 0) continue;
                levels &= ~span.Scanner.ListLabels.LevelsSetBy(id, listId);
                if (levels == 0) return AnchorAt(anchorIndex).FirstBlock + local + 1;
            }
            return null;
        }
    }

    /// <summary>Whether an item before block <paramref name="blockIndex"/> is in this list.</summary>
    internal bool IsListUsedBefore(int blockIndex, int listId)
    {
        int anchor = _index.AnchorIndexOf(blockIndex);
        ReadListRunsBefore(anchor);
        if (_index.ListStartOf(anchor).CountersOf(listId) is not null) return true;
        Span span = GetSpan(anchor);
        for (int local = 0; local < blockIndex - AnchorAt(anchor).FirstBlock; local++)
        {
            while (span.Scanner.BlockStartOffsets.Count <= local + 1 && !span.IsComplete) ScanMore(span);
            if (span.Scanner.BlockListLabelIds[local] is var id and >= 0 && span.Scanner.ListLabels.ListOf(id) == listId) return true;
        }
        return false;
    }

    /// <summary>For tests: spans read again for what they do to their lists.</summary>
    internal static int ListSpansReadForTest;

    /// <summary>For tests: bytes of the body scanned for spans.</summary>
    internal static long FedBytesForTest;

    /// <summary>For tests: how many of them were read from the body, not held.</summary>
    internal static long ReadBytesForTest;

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
        _chunk ??= new byte[ChunkSize];
        int read = Ring.CopyFrom(span.ScannedTo, _chunk, 0, toRead);     // what is held of it (kept over an edit, or read for a window) is not read again
        if (read == 0)
        {
            Ring.CloseGapTo(_view, span.ScannedTo);   // the next span's anchor, just past the bytes the previous scan reached: the ring stays one piece
            if (_view.Position != span.ScannedTo) _view.Position = span.ScannedTo;
            read = _view.Read(_chunk, 0, toRead);
            if (read <= 0) throw new EndOfStreamException("Part ended inside a span.");
            ReadBytesForTest += read;
        }
        Retain(span.ScannedTo, _chunk, read);
        span.Scanner.Feed(_chunk, read);
        FedBytesForTest += read;
        span.ScannedTo += read;
        if (span.ScannedTo >= end) span.IsComplete = true;
    }

    /// <summary>Keeps a scanned chunk: in the ring, and in the read in progress when it continues that.</summary>
    private void Retain(long offset, byte[] bytes, int count)
    {
        if (_isCollecting && offset == _collectorEnd) Collect(bytes, 0, count);
        Ring.Retain(offset, bytes, 0, count);
    }

    private void Collect(byte[] bytes, int from, int count)
    {
        if (_collectedLength + count > _collected.Length)
        {
            var bigger = new byte[Math.Max(ChunkSize, Math.Max(_collectedLength + count, _collected.Length * 2))];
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
        if (Ring.Contains(start))
        {
            int held = (int)(Ring.End - start);
            if (held > _collected.Length) _collected = new byte[held];
            _collectedLength = Ring.CopyFrom(start, _collected, 0, held);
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
        Ring.Fill(view, start, bytes, filled);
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
        Span span = EnsureFinished(blockIndex, out int local);
        int labelIndex = span.Scanner.BlockListLabelIds[local];
        return labelIndex >= 0 ? span.Scanner.ListLabels[labelIndex] : null;
    }

    public string? OpenFieldsAt(int blockIndex) => _index.OpenFieldsAt(blockIndex);
    public IEnumerable<(int Block, int Level)> HeadingsIn(int first, int end) => _index.HeadingsIn(first, end);

    public ReadOnlySpan<DocxNoteReference> NoteReferencesInBlocks(int firstBlockIndex, int lastBlockIndex)
        => _index.NoteReferencesInBlocks(firstBlockIndex, lastBlockIndex);
}
