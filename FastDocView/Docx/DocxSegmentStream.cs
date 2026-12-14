namespace FastDocView.Docx;

/// <summary>A read-only stream over ranges of buffers (and small arrays) one after another, read where asked: nothing gathered.</summary>
internal sealed class DocxSegmentStream(List<(DocxPieceBuffer? Buffer, long Start, long Length, byte[]? Bytes)> segments) : Stream
{
    private int _segment;
    private long _inSegment;

    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }

    public override int Read(byte[] buffer, int offset, int count)
    {
        while (_segment < segments.Count && _inSegment >= segments[_segment].Length) { _segment++; _inSegment = 0; }
        if (_segment >= segments.Count || count == 0) return 0;
        var (source, start, length, bytes) = segments[_segment];
        int n = (int)Math.Min(count, length - _inSegment);
        if (bytes is not null) Buffer.BlockCopy(bytes, (int)(start + _inSegment), buffer, offset, n);
        else source!.Read(start + _inSegment, buffer.AsSpan(offset, n));
        _inSegment += n;
        return n;
    }

    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
