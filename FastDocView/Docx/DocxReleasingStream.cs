namespace FastDocView.Docx;

/// <summary>A read-only stream over another that calls <c>atEnd</c> once, when a read first reaches the end (a save's part read whole).</summary>
internal sealed class DocxReleasingStream(Stream inner, Action atEnd) : Stream
{
    private bool _released;

    public override bool CanRead => true;
    public override bool CanSeek => inner.CanSeek;
    public override bool CanWrite => false;
    public override long Length => inner.Length;
    public override long Position { get => inner.Position; set => inner.Position = value; }

    public override int Read(byte[] buffer, int offset, int count)
    {
        int read = inner.Read(buffer, offset, count);
        if (!_released && (read == 0 || inner.Position >= inner.Length))
        {
            _released = true;
            atEnd();
        }
        return read;
    }

    public override long Seek(long offset, SeekOrigin origin) => inner.Seek(offset, origin);
    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    protected override void Dispose(bool disposing)
    {
        if (disposing) inner.Dispose();
        base.Dispose(disposing);
    }
}
