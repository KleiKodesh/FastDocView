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
    public abstract long BlockStart(int ordinal);
    public abstract long BlockEnd(int ordinal);

    /// <summary>Copies <paramref name="destination"/>.Length bytes from <paramref name="offset"/>.</summary>
    public abstract void Read(long offset, Span<byte> destination);

    /// <summary>How many block starts lie before <paramref name="offset"/> (s &lt; offset).</summary>
    public int StartsBefore(long offset) => LowerBound(BlockStart, offset);

    /// <summary>How many block ends lie at or before <paramref name="offset"/> (e &lt;= offset).</summary>
    public int EndsAtOrBefore(long offset) => LowerBound(BlockEnd, offset + 1);

    private int LowerBound(Func<int, long> at, long value)
    {
        int low = 0, high = BlockStartCount;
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

    private DocxOriginalBodyBuffer(IDocxBlockTable table, byte[]? body, Stream? view, long length)
    {
        _table = table;
        _body = body;
        _view = view;
        _length = length;
    }

    /// <summary>An in-memory body (small documents): the bytes the open already inflated.</summary>
    public static DocxOriginalBodyBuffer OverBytes(byte[] body, IDocxBlockTable table) => new(table, body, null, body.Length);

    /// <summary>A body read in windows through a seekable view (the checkpointed inflation of document.xml).</summary>
    public static DocxOriginalBodyBuffer OverView(Stream view, long length, IDocxBlockTable table) => new(table, null, view, length);

    public override long Length => _length;
    public override int BlockStartCount => _table.BlockCount;
    public override long BlockStart(int ordinal) => _table.BlockStartOffset(ordinal);
    public override long BlockEnd(int ordinal) => _table.BlockEndOffset(ordinal);

    public override void Read(long offset, Span<byte> destination)
    {
        if (_body is not null)
        {
            _body.AsSpan((int)offset, destination.Length).CopyTo(destination);
            return;
        }
        Stream view = _view!;
        view.Position = offset;
        byte[] chunk = new byte[Math.Min(destination.Length, 1 << 16)];
        int done = 0;
        while (done < destination.Length)
        {
            int read = view.Read(chunk, 0, Math.Min(chunk.Length, destination.Length - done));
            if (read <= 0) throw new EndOfStreamException("The document body ended before the range read.");
            chunk.AsSpan(0, read).CopyTo(destination.Slice(done));
            done += read;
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
    private int _blockCount;

    public DocxAddedBuffer(int capacity = 256) => _bytes = new byte[Math.Max(16, capacity)];

    public override long Length => _length;
    public override int BlockStartCount => _blockCount;
    public override long BlockStart(int ordinal) => _starts[ordinal];
    public override long BlockEnd(int ordinal) => _ends[ordinal];
    public override void Read(long offset, Span<byte> destination) => _bytes.AsSpan((int)offset, destination.Length).CopyTo(destination);

    /// <summary>Appends bytes and their blocks (offsets relative to <paramref name="bytes"/>); returns where they start.</summary>
    public long Append(ReadOnlySpan<byte> bytes, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds)
    {
        if (blockStarts.Length != blockEnds.Length) throw new ArgumentException("Every block needs a start and an end.");
        long at = _length;
        if (_length + bytes.Length > _bytes.Length)
            Array.Resize(ref _bytes, (int)Math.Max(_length + bytes.Length, Math.Min((long)_bytes.Length * 2, int.MaxValue - 64)));
        bytes.CopyTo(_bytes.AsSpan((int)_length));
        _length += bytes.Length;
        if (_blockCount + blockStarts.Length > _starts.Length)
        {
            int size = Math.Max(_blockCount + blockStarts.Length, _starts.Length * 2);
            Array.Resize(ref _starts, size);
            Array.Resize(ref _ends, size);
        }
        for (int i = 0; i < blockStarts.Length; i++)
        {
            _starts[_blockCount] = at + blockStarts[i];
            _ends[_blockCount] = at + blockEnds[i];
            _blockCount++;
        }
        return at;
    }
}
