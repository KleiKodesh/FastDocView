namespace FastDocView.Docx;

/// <summary>
/// A big document's view of its body while it is edited: every read and every move of the position runs under one lock (the
/// view itself: the block table and the edited body's original buffer share it) and first checks that the file did not
/// change outside (<c>throwIfSourceChanged</c>), so nothing is ever read from a file other than the one the edits were made on.
/// </summary>
internal sealed class DocxCheckedView(Stream inner, Action throwIfSourceChanged) : Stream
{
    /// <summary>For tests: how many file checks ran, and their time in Stopwatch ticks.</summary>
    internal static long ChecksForTest, CheckTicksForTest;

    private void Check()
    {
        long began = System.Diagnostics.Stopwatch.GetTimestamp();
        try { throwIfSourceChanged(); }
        finally
        {
            ChecksForTest++;
            CheckTicksForTest += System.Diagnostics.Stopwatch.GetTimestamp() - began;
        }
    }

    public override bool CanRead => true;
    public override bool CanSeek => true;
    public override bool CanWrite => false;
    public override long Length => inner.Length;

    public override long Position
    {
        get { lock (this) return inner.Position; }
        set { lock (this) inner.Position = value; }
    }

    public override int Read(byte[] buffer, int offset, int count)
    {
        lock (this)
        {
            Check();
            return inner.Read(buffer, offset, count);
        }
    }

    /// <summary>Reads exactly <paramref name="destination"/>.Length bytes at <paramref name="offset"/>, as one operation (one check).</summary>
    public void ReadAt(long offset, Span<byte> destination)
    {
        lock (this)
        {
            Check();
            inner.Position = offset;
            byte[] chunk = System.Buffers.ArrayPool<byte>.Shared.Rent(Math.Min(Math.Max(destination.Length, 1), 1 << 16));
            try
            {
                for (int done = 0; done < destination.Length;)
                {
                    int read = inner.Read(chunk, 0, Math.Min(chunk.Length, destination.Length - done));
                    if (read <= 0) throw new EndOfStreamException("The document body ended before the range read.");
                    chunk.AsSpan(0, read).CopyTo(destination.Slice(done));
                    done += read;
                }
            }
            finally { System.Buffers.ArrayPool<byte>.Shared.Return(chunk); }
        }
    }

    public override long Seek(long offset, SeekOrigin origin) { lock (this) return inner.Seek(offset, origin); }
    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    protected override void Dispose(bool disposing)
    {
        if (disposing) inner.Dispose();
        base.Dispose(disposing);
    }
}
