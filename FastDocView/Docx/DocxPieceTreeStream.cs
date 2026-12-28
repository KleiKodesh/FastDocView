namespace FastDocView.Docx;

/// <summary>
/// A read-only, seekable view of a <see cref="DocxPieceTree"/> as it stands: each read goes through the live tree
/// (<see cref="DocxPieceTree.Read(long, Span{byte})"/>: <c>nodeAt</c>, then the pieces in order), as VS Code's model
/// reads (<c>getValueInRange</c>) - VS Code copies the piece list (<c>PieceTreeSnapshot</c>) only for a whole-content
/// read such as a save, never per edit. Made under the document's lock and read under it; a view made before a change
/// refuses to read after it (<see cref="DocxPieceTree.Version"/>) instead of reading shifted bytes.
/// </summary>
internal sealed class DocxPieceTreeStream(DocxPieceTree tree) : Stream
{
    private readonly long _version = tree.Version;
    private readonly long _length = tree.Length;
    private long _position;

    /// <summary>The tree's version this is a view of.</summary>
    internal long Version => _version;
    internal bool IsOver(DocxPieceTree other) => ReferenceEquals(tree, other);

    public override bool CanRead => true;
    public override bool CanSeek => true;
    public override bool CanWrite => false;
    public override long Length => _length;

    public override long Position
    {
        get => _position;
        set => _position = value >= 0 ? value : throw new ArgumentOutOfRangeException(nameof(value), "A position before the start of the body.");
    }

    public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

#if NETFRAMEWORK
    public int Read(Span<byte> destination)
#else
    public override int Read(Span<byte> destination)
#endif
    {
        if (tree.Version != _version) throw new InvalidOperationException("The edited body changed since this view of it was made.");
        int count = (int)Math.Min(destination.Length, Math.Max(0, _length - _position));
        if (count == 0) return 0;
        tree.Read(_position, destination.Slice(0, count));
        _position += count;
        return count;
    }

    public override long Seek(long offset, SeekOrigin origin)
    {
        long target = origin switch
        {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => _position + offset,
            _ => _length + offset,
        };
        // as FileStream / MemoryStream: a seek before the start is an IOException
        if (target < 0) throw new IOException("An attempt was made to move the position before the beginning of the stream.");
        _position = target;
        return _position;
    }

    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
