namespace FastDocView.Docx;

/// <summary>
/// One buffer of a <see cref="DocxPieceTree"/> (VS Code <c>StringBuffer</c>, pieceTreeBase.ts): bytes of w:body XML and the
/// block starts / ends inside them, in order (VS Code keeps <c>lineStarts</c> per buffer; we keep block starts and ends).
/// A block start is the offset of its first byte; a block end the offset just past its last byte.
/// </summary>
internal abstract class DocxPieceBuffer
{
    public abstract long Length { get; }
    public abstract int BlockStartCount { get; }
    /// <summary>Block ends in the buffer: equal to the starts in the original body, not always in a chunk of a large insert
    /// (a block may start in one chunk and end in the next).</summary>
    public abstract int BlockEndCount { get; }
    public abstract long BlockStart(int ordinal);
    public abstract long BlockEnd(int ordinal);

    /// <summary>Copies <paramref name="destination"/>.Length bytes from <paramref name="offset"/>.</summary>
    public abstract void Read(long offset, Span<byte> destination);

    /// <summary>How many block starts lie before <paramref name="offset"/> (s &lt; offset).</summary>
    public virtual int StartsBefore(long offset) => LowerBound(BlockStart, BlockStartCount, offset);

    /// <summary>How many block ends lie at or before <paramref name="offset"/> (e &lt;= offset).</summary>
    public virtual int EndsAtOrBefore(long offset) => LowerBound(BlockEnd, BlockEndCount, offset + 1);

    protected static int LowerBound(Func<int, long> at, int count, long value)
    {
        int low = 0, high = count;
        while (low < high)
        {
            int mid = (low + high) >>> 1;
            if (at(mid) < value) low = mid + 1; else high = mid;
        }
        return low;
    }
}

/// <summary>
/// The original body (VS Code's original chunks, buffers 1..n): never copied. Block offsets come from the block table
/// (the index on disk); bytes from the inflated body in memory or the checkpointed inflation view of document.xml.
/// </summary>
internal sealed class DocxOriginalBodyBuffer : DocxPieceBuffer
{
    private readonly IDocxBlockTable _table;
    private readonly byte[]? _body;
    private readonly Stream? _view;
    private readonly long _length;
    /// <summary>
    /// The block starts, when the open's in-memory pass found them: per 64 KB chunk of the body, each start relative to its
    /// chunk as a ushort (VS Code pieceTreeBase.ts: the original text in chunks of AverageBufferSize = 65535, each a
    /// StringBuffer with its own lineStarts, a Uint16Array when they fit - createUintArray). Read from here, not found again
    /// by scanning the block table's spans; the pass's whole long[] is not kept.
    /// </summary>
    private readonly DocxChunkedBlockStarts? _starts;

    private DocxOriginalBodyBuffer(IDocxBlockTable table, byte[]? body, Stream? view, long length, DocxChunkedBlockStarts? starts = null)
    {
        if (starts is not null && starts.Count != table.BlockCount) throw new ArgumentException("The block starts are not the table's blocks.", nameof(starts));
        _table = table;
        _starts = starts;
        _body = body;
        _view = view;
        _length = length;
    }

    /// <summary>An in-memory body (small documents): the bytes the open already inflated.</summary>
    /// <param name="starts">The table's block starts as the open's pass found them, when it kept them (in-memory mode).</param>
    public static DocxOriginalBodyBuffer OverBytes(byte[] body, IDocxBlockTable table, DocxChunkedBlockStarts? starts = null) => new(table, body, null, body.Length, starts);

    /// <summary>A body read in windows through a seekable view (the checkpointed inflation of document.xml).</summary>
    public static DocxOriginalBodyBuffer OverView(Stream view, long length, IDocxBlockTable table) => new(table, null, view, length);

    public override long Length => _length;
    public override int BlockStartCount => _table.BlockCount;
    public override int BlockEndCount => _table.BlockCount;
    public override long BlockStart(int ordinal) => _starts is { } starts ? starts.Start(ordinal) : _table.BlockStartOffset(ordinal);

    /// <summary>A compact table answers through its anchors (one span scanned), not by a binary search over every block.</summary>
    public override int StartsBefore(long offset) =>
        _starts is not null ? base.StartsBefore(offset)
        : _table is DocxCompactBlockTable compact ? compact.BlocksStartingBefore(offset) : base.StartsBefore(offset);

    /// <summary>
    /// The index's blocks touch: block i ends where block i + 1 starts, the last at the body's end. So the ends at or before
    /// an offset are the starts at or before it past block 0's, plus the last block's end when it is there too.
    /// </summary>
    public override int EndsAtOrBefore(long offset)
    {
        if (_starts is not null || _table is not DocxCompactBlockTable compact) return base.EndsAtOrBefore(offset);
        int count = compact.BlockCount;
        if (count == 0) return 0;
        int startsAtOrBefore = compact.BlocksStartingBefore(offset + 1);
        int ends = Math.Max(0, startsAtOrBefore - 1);
        if (compact.BlockEndOffset(count - 1) <= offset) ends++;
        return ends;
    }
    public override long BlockEnd(int ordinal) =>
        _starts is { } starts && ordinal + 1 < starts.Count ? starts.Start(ordinal + 1) : _table.BlockEndOffset(ordinal);

    public override void Read(long offset, Span<byte> destination)
    {
        if (_body is not null)
        {
            _body.AsSpan((int)offset, destination.Length).CopyTo(destination);
            return;
        }
        // a big document's checked view: one operation under the view's lock, after the outside-change check
        if (_view is DocxCheckedView checkedView)
        {
            checkedView.ReadAt(offset, destination);
            return;
        }
        // One position per view: reads of one buffer are serialised (a piece tree is edited and read under its
        // document's lock, but the lock here keeps the view's position safe whoever calls).
        Stream view = _view!;
        lock (view)
        {
            view.Position = offset;
#if NETFRAMEWORK
            byte[] chunk = System.Buffers.ArrayPool<byte>.Shared.Rent(Math.Min(destination.Length, 1 << 16));
            try
            {
                int done = 0;
                while (done < destination.Length)
                {
                    int read = view.Read(chunk, 0, Math.Min(chunk.Length, destination.Length - done));
                    if (read <= 0) throw new EndOfStreamException("The document body ended before the range read.");
                    chunk.AsSpan(0, read).CopyTo(destination.Slice(done));
                    done += read;
                }
            }
            finally { System.Buffers.ArrayPool<byte>.Shared.Return(chunk); }
#else
            view.ReadExactly(destination);
#endif
        }
    }
}

/// <summary>
/// An added buffer (VS Code buffer 0, the change buffer, and the own buffers <c>createNewPieces</c> makes for large
/// inserts): append-only bytes and the block starts / ends found in them when appended.
/// </summary>
internal sealed class DocxAddedBuffer : DocxPieceBuffer
{
    private byte[] _bytes;
    private long _length;
    private long[] _starts = new long[4], _ends = new long[4];
    private int _startCount, _endCount;

    public DocxAddedBuffer(int capacity = 256) => _bytes = new byte[Math.Max(16, capacity)];

    public override long Length => _length;
    public override int BlockStartCount => _startCount;
    public override int BlockEndCount => _endCount;
    public override long BlockStart(int ordinal) => _starts[ordinal];
    public override long BlockEnd(int ordinal) => _ends[ordinal];
    public override void Read(long offset, Span<byte> destination) => _bytes.AsSpan((int)offset, destination.Length).CopyTo(destination);

    /// <summary>
    /// Appends bytes and their blocks (offsets relative to <paramref name="bytes"/>); returns where they start. All or nothing:
    /// every array is grown first, so nothing that can throw runs after the first write.
    /// </summary>
    public long Append(ReadOnlySpan<byte> bytes, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds)
    {
        long at = _length;
        if (_length + bytes.Length > _bytes.Length)
            Array.Resize(ref _bytes, (int)Math.Max(_length + bytes.Length, Math.Min((long)_bytes.Length * 2, int.MaxValue - 64)));
        Reserve(ref _starts, _startCount, blockStarts.Length);
        Reserve(ref _ends, _endCount, blockEnds.Length);
        bytes.CopyTo(_bytes.AsSpan((int)_length));
        _length += bytes.Length;
        foreach (int offset in blockStarts) _starts[_startCount++] = at + offset;
        foreach (int offset in blockEnds) _ends[_endCount++] = at + offset;
        return at;
    }

    /// <summary>Block starts / ends (offsets in this buffer, ascending, after any held) of bytes appended without them.</summary>
    public void AddBlocks(IReadOnlyList<long> blockStarts, IReadOnlyList<long> blockEnds)
    {
        Reserve(ref _starts, _startCount, blockStarts.Count);
        Reserve(ref _ends, _endCount, blockEnds.Count);
        foreach (long offset in blockStarts) _starts[_startCount++] = offset;
        foreach (long offset in blockEnds) _ends[_endCount++] = offset;
    }

    private static void Reserve(ref long[] offsets, int count, int added)
    {
        if (count + added > offsets.Length) Array.Resize(ref offsets, Math.Max(count + added, offsets.Length * 2));
    }
}

/// <summary>
/// Block starts of an original body kept as VS Code keeps a buffer's lineStarts (pieceTreeBase.ts createUintArray): the body
/// cut in chunks of <see cref="ChunkBytes"/>, each start stored relative to its chunk in 16 bits, plus each chunk's first
/// block. 2 bytes a block instead of 8; a start is found in O(log chunks).
/// </summary>
internal sealed class DocxChunkedBlockStarts
{
    public const int ChunkBytes = 1 << 16;
    private readonly ushort[] _relative;
    private readonly int[] _chunkFirstBlock;    // blocks starting before each chunk

    public DocxChunkedBlockStarts(long[] starts)
    {
        _relative = new ushort[starts.Length];
        int chunks = starts.Length == 0 ? 0 : (int)(starts[starts.Length - 1] / ChunkBytes) + 1;
        _chunkFirstBlock = new int[chunks];
        int block = 0;
        for (int chunk = 0; chunk < chunks; chunk++)
        {
            _chunkFirstBlock[chunk] = block;
            long chunkEnd = (long)(chunk + 1) * ChunkBytes;
            for (; block < starts.Length && starts[block] < chunkEnd; block++)
            {
                if (block > 0 && starts[block] < starts[block - 1]) throw new ArgumentException("The block starts are not in order.", nameof(starts));
                _relative[block] = (ushort)(starts[block] - (long)chunk * ChunkBytes);
            }
        }
    }

    public int Count => _relative.Length;

    public long Start(int block)
    {
        if ((uint)block >= (uint)_relative.Length) throw new ArgumentOutOfRangeException(nameof(block));
        // the last chunk whose first block is at or before this one
        int low = 0, high = _chunkFirstBlock.Length - 1;
        while (low < high)
        {
            int middle = (low + high + 1) >>> 1;
            if (_chunkFirstBlock[middle] <= block) low = middle; else high = middle - 1;
        }
        return (long)low * ChunkBytes + _relative[block];
    }
}
