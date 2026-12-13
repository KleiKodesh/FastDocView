namespace FastDocView.Docx;

/// <summary>
/// A read-only, seekable view of a <see cref="DocxPieceTree"/> as it stood when made: VS Code's <c>PieceTreeSnapshot</c>
/// (pieceTreeBase.ts: the piece list copied, the bytes read from the buffers on demand - buffers are never rewritten, so
/// later edits do not change what it reads). Seekable where VS Code's snapshot is read once front to back: the block
/// reader reads windows anywhere, so each piece's start offset is kept for a binary search.
/// </summary>
internal sealed class DocxPieceTreeSnapshotStream : Stream
{
    private readonly DocxPieceTree.Piece[] _pieces;
    private readonly DocxPieceBuffer[] _buffers;
    private readonly long[] _pieceStarts;
    private readonly long _length;
    private long _position;

    public DocxPieceTreeSnapshotStream(DocxPieceTree tree)
    {
        _pieces = tree.Snapshot();
        _buffers = new DocxPieceBuffer[_pieces.Length];
        _pieceStarts = new long[_pieces.Length];
        long at = 0;
        for (int i = 0; i < _pieces.Length; i++)
        {
            _buffers[i] = tree.BufferOf(_pieces[i]);
            _pieceStarts[i] = at;
            at += _pieces[i].Length;
        }
        _length = at;
    }

    public override bool CanRead => true;
    public override bool CanSeek => true;
    public override bool CanWrite => false;
    public override long Length => _length;

    public override long Position
    {
        get => _position;
        set => _position = value >= 0 ? value : throw new ArgumentOutOfRangeException(nameof(value));
    }

    public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

#if NETFRAMEWORK
    public int Read(Span<byte> destination)
#else
    public override int Read(Span<byte> destination)
#endif
    {
        int count = (int)Math.Min(destination.Length, Math.Max(0, _length - _position));
        if (count == 0) return 0;
        int piece = Array.BinarySearch(_pieceStarts, _position);
        if (piece < 0) piece = ~piece - 1;
        int done = 0;
        while (done < count)
        {
            long inPiece = _position + done - _pieceStarts[piece];
            int take = (int)Math.Min(_pieces[piece].Length - inPiece, count - done);
            _buffers[piece].Read(_pieces[piece].Start + inPiece, destination.Slice(done, take));
            done += take;
            piece++;
        }
        _position += count;
        return count;
    }

    public override long Seek(long offset, SeekOrigin origin)
    {
        Position = origin switch
        {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => _position + offset,
            _ => _length + offset,
        };
        return _position;
    }

    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
