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

    /// <summary>The view under the checks (its own calls run under this view's lock).</summary>
    internal Stream Inner => inner;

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

    /// <summary>What a read that goes on from the one before it takes in at once: a range edit reads the body block by block, and each read costs a check of the file.</summary>
    private const int ReadAheadBytes = 1 << 18;
    /// <summary>What still goes on from the read before: a gap is read too and thrown away, so it stays a small part of what is read ahead.</summary>
    private const int NearBytes = ReadAheadBytes / 4;
    private byte[] _ahead = [];
    private long _aheadStart;
    private int _aheadLength;
    private long _lastEnd = -1;

    /// <summary>
    /// Reads exactly <paramref name="destination"/>.Length bytes at <paramref name="offset"/>, as one operation (one check). Short reads
    /// one after another are answered from one longer read (checked as any other; the file's body never changes while it is the file edited).
    /// </summary>
    public void ReadAt(long offset, Span<byte> destination)
    {
        lock (this)
        {
            int length = destination.Length;
            bool goesOn = _lastEnd >= 0 && offset >= _lastEnd && offset - _lastEnd < NearBytes;      // past a changed block too: its old bytes are skipped
            _lastEnd = offset + length;
            if (offset >= _aheadStart && offset + length <= _aheadStart + _aheadLength)
            {
                _ahead.AsSpan((int)(offset - _aheadStart), length).CopyTo(destination);
                return;
            }
            Check();
            if (goesOn && length < NearBytes && offset + length <= inner.Length)
            {
                if (_ahead.Length == 0) _ahead = new byte[ReadAheadBytes];
                _aheadLength = 0;
                _aheadStart = offset;
                int wanted = (int)Math.Min(ReadAheadBytes, inner.Length - offset), filled = 0;
                inner.Position = offset;
                while (filled < wanted)
                {
                    int read = inner.Read(_ahead, filled, wanted - filled);
                    if (read <= 0) break;
                    filled += read;
                }
                if (filled < length) throw new EndOfStreamException("The document body ended before the range read.");
                _aheadLength = filled;
                _ahead.AsSpan(0, length).CopyTo(destination);
                return;
            }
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
