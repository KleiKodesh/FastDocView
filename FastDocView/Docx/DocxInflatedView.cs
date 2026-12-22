using System.Buffers;
using System.IO.Compression;
using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// The seekable view of a zip entry's uncompressed bytes (<see cref="DeflateRandomAccessStream"/>), which one long read
/// through the body can have inflated ahead of it (<see cref="BeginReadAhead"/>): every checkpoint is a place the
/// deflate stream can be resumed at (zlib examples/zran.c), so the spans between checkpoints are independent of each other and
/// several are inflated at once. A resumed span goes to .NET's own inflater, faster than the checkpointing one, as a deflate stream of
/// its own: the checkpoint's window as a stored block, then the compressed bytes from the checkpoint on (<see cref="ReadAhead"/>.HeadOf).
/// At most <see cref="SpansAhead"/> spans are held, and none after <see cref="EndReadAhead"/>.
/// </summary>
/// <param name="path">The file the entry lies in, to read it through more handles; null (no read ahead) when the package is not a file as it is.</param>
internal sealed class DocxInflatedView(DeflateRandomAccessStream inner, ZipEntryLocation entry, IReadOnlyList<DeflateCheckpoint> checkpoints, string? path) : Stream
{
    /// <summary>Spans inflated or being inflated at once (each about 2 MB, the checkpoints' distance).</summary>
    private static readonly int SpansAhead = Math.Max(2, Math.Min(4, Environment.ProcessorCount));
    /// <summary>A longer span (one huge deflate block) is not held whole: the checkpointing inflater reads it.</summary>
    private const long MaxSpanBytes = 16L << 20;

    private ReadAhead? _ahead;

    /// <summary>Until <see cref="EndReadAhead"/>, reads that go forward are answered from spans inflated ahead, read through file handles of their own.</summary>
    public void BeginReadAhead()
    {
        EndReadAhead();
        if (path is not null && checkpoints.Count > 1) _ahead = new ReadAhead(path, entry, checkpoints);
    }

    /// <summary>Waits for the spans being inflated; their buffers and file handles are given back.</summary>
    public void EndReadAhead()
    {
        _ahead?.Dispose();
        _ahead = null;
    }

    public override int Read(byte[] buffer, int offset, int count)
    {
        if (_ahead is null) return inner.Read(buffer, offset, count);
        int read = _ahead.Read(inner.Position, buffer, offset, count);
        if (read <= 0) return inner.Read(buffer, offset, count);
        inner.Position += read;
        return read;
    }

    public override bool CanRead => true;
    public override bool CanSeek => true;
    public override bool CanWrite => false;
    public override long Length => inner.Length;
    public override long Position { get => inner.Position; set => inner.Position = value; }
    public override long Seek(long offset, SeekOrigin origin) => inner.Seek(offset, origin);
    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing)
    {
        if (disposing) { EndReadAhead(); inner.Dispose(); }
        base.Dispose(disposing);
    }

    private sealed class ReadAhead(string path, ZipEntryLocation entry, IReadOnlyList<DeflateCheckpoint> checkpoints) : IDisposable
    {
        private readonly int _count = checkpoints.Count;
        private readonly Queue<(int Index, Task<byte[]> Bytes)> _spans = new();      // consecutive, the one being read first
        private readonly System.Collections.Concurrent.ConcurrentBag<FileStream> _files = [];
        private volatile bool _isEnded;

        private long StartOf(int index) => index < _count ? checkpoints[index].UncompressedOffset : entry.UncompressedSize;

        /// <summary>Bytes from <paramref name="position"/> out of the span it lies in (waited for); 0: not held here (a step back, a huge span, a span that failed).</summary>
        public int Read(long position, byte[] buffer, int offset, int count)
        {
            if (_isEnded || position >= entry.UncompressedSize) return 0;
            int index = IndexAt(position);
            if (_spans.Count > 0 && index < _spans.Peek().Index) return 0;
            while (_spans.Count > 0 && _spans.Peek().Index < index) GiveBack(_spans.Dequeue().Bytes);
            for (int next = index + _spans.Count; next < _count && _spans.Count < SpansAhead && StartOf(next + 1) - StartOf(next) <= MaxSpanBytes; next++)
            {
                int span = next;
                byte[] head = HeadOf(checkpoints[span]);      // here, not in the task: the checkpoints' window store serves one caller at a time
                _spans.Enqueue((span, Task.Run(() => Inflate(span, head))));
            }
            if (_spans.Count == 0) return 0;
            byte[] bytes;
            // a span that cannot be read here: the view's own inflater reads it, and says what is wrong with it
            try { bytes = _spans.Peek().Bytes.GetAwaiter().GetResult(); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or InvalidDataException) { _isEnded = true; return 0; }
            count = (int)Math.Min(count, StartOf(index + 1) - position);
            Buffer.BlockCopy(bytes, checkpoints[index].WindowLength + (int)(position - StartOf(index)), buffer, offset, count);
            return count;
        }

        private int IndexAt(long position)
        {
            int low = 0, high = _count - 1;
            while (low < high)
            {
                int middle = (low + high + 1) >>> 1;
                if (checkpoints[middle].UncompressedOffset <= position) low = middle; else high = middle - 1;
            }
            return low;
        }

        /// <summary>The checkpoint's window, then the bytes up to the next checkpoint, in a pooled array.</summary>
        private byte[] Inflate(int index, byte[] head)
        {
            DeflateCheckpoint checkpoint = checkpoints[index];
            int length = checkpoint.WindowLength + (int)(StartOf(index + 1) - checkpoint.UncompressedOffset);
            if (!_files.TryTake(out FileStream? file)) file = WordDocumentFileStream.OpenShared(path);
            byte[] bytes = ArrayPool<byte>.Shared.Rent(length);
            bool isDone = false;
            try
            {
                using var deflate = new DeflateStream(new ResumedDeflate(file, entry, checkpoint, head), CompressionMode.Decompress);
                for (int filled = 0; filled < length;)
                {
                    int read = _isEnded ? 0 : deflate.Read(bytes, filled, length - filled);
                    if (read <= 0) throw new EndOfStreamException("The deflate stream ended inside a span between checkpoints.");
                    filled += read;
                }
                isDone = true;
                return bytes;
            }
            finally
            {
                _files.Add(file);
                if (!isDone) ArrayPool<byte>.Shared.Return(bytes);
            }
        }

        /// <summary>
        /// What stands before the compressed bytes from the checkpoint on, so that they are a deflate stream of their own: the window as a stored
        /// block (RFC 1951, 3.2.4), then empty blocks up to the bit the checkpoint is at inside its byte, then that byte's bits left. Every bit
        /// after it keeps its place in its byte (a stored block further on starts at a byte's start). Empty at the stream's start.
        /// </summary>
        private static byte[] HeadOf(DeflateCheckpoint checkpoint)
        {
            int window = checkpoint.WindowLength;
            if (window == 0 && checkpoint.LeftoverBitCount == 0) return [];
            var bytes = new byte[DeflateCheckpoint.WindowSize];
            checkpoint.InflateWindowInto(bytes);
            var head = new byte[5 + window + 16];
            // BFINAL 0, BTYPE 00, padding; LEN; NLEN
            head[1] = (byte)window;
            head[2] = (byte)(window >> 8);
            head[3] = (byte)~window;
            head[4] = (byte)(~window >> 8);
            Buffer.BlockCopy(bytes, 0, head, 5, window);
            int at = (5 + window) * 8;
            void Bits(int value, int count)
            {
                for (int k = 0; k < count; k++, at++) head[at >> 3] |= (byte)((value >> k & 1) << (at & 7));
            }
            if (checkpoint.LeftoverBitCount > 0)
            {
                int wanted = 8 - checkpoint.LeftoverBitCount;
                if ((wanted & 1) != 0)
                {
                    // an empty block of 93 bits, dynamic codes (3.2.7): 257 lengths and one distance length, HCLEN 18; the code lengths 1 (one
                    // bit), 0 and 18 (two bits each); 138 + 118 zeros, end-of-block's length 1, no distance code; end of block
                    Bits(0b100, 3); Bits(0, 5); Bits(0, 5); Bits(14, 4);
                    for (int k = 0; k < 18; k++) Bits(k is 2 or 3 ? 2 : k == 17 ? 1 : 0, 3);
                    Bits(0b11, 2); Bits(138 - 11, 7); Bits(0b11, 2); Bits(118 - 11, 7);
                    Bits(0, 1); Bits(0b01, 2);
                    Bits(0, 1);
                }
                while ((at & 7) != wanted) Bits(0b010, 10);      // an empty block of fixed codes (3.2.6): 10 bits
                Bits(checkpoint.LeftoverBits, checkpoint.LeftoverBitCount);
            }
            Array.Resize(ref head, at >> 3);
            return head;
        }

        private static void GiveBack(Task<byte[]> span)
        {
            try { ArrayPool<byte>.Shared.Return(span.GetAwaiter().GetResult()); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or InvalidDataException) { }      // gave its array back itself
        }

        public void Dispose()
        {
            _isEnded = true;
            while (_spans.Count > 0) GiveBack(_spans.Dequeue().Bytes);
            while (_files.TryTake(out FileStream? file)) file.Dispose();
        }
    }

    /// <summary>The compressed bytes from a checkpoint on after what makes them a deflate stream of its own (HeadOf).</summary>
    private sealed class ResumedDeflate : Stream
    {
        private readonly FileStream _file;
        private readonly byte[] _head;
        private int _headRead;
        private long _left;

        public ResumedDeflate(FileStream file, ZipEntryLocation entry, DeflateCheckpoint checkpoint, byte[] head)
        {
            _head = head;
            _file = file;
            _file.Position = entry.DataOffset + checkpoint.CompressedBytePosition;
            _left = entry.CompressedSize - checkpoint.CompressedBytePosition;
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            if (count == 0) return 0;
            if (_headRead < _head.Length)
            {
                int copied = Math.Min(count, _head.Length - _headRead);
                Buffer.BlockCopy(_head, _headRead, buffer, offset, copied);
                _headRead += copied;
                return copied;
            }
            int read = _left > 0 ? _file.Read(buffer, offset, (int)Math.Min(count, _left)) : 0;
            _left -= read;
            return read;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
