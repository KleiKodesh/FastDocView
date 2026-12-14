using System.Buffers;

namespace FastDocView.Docx;

/// <summary>
/// A range of bytes held as piece references into append-only buffers, never as a copy: what an undo step keeps of the
/// bytes a change took out and put in. VS Code keeps a change's old and new text as strings (core/textChange.ts
/// <c>TextChange.oldText</c> / <c>newText</c>, held by model/editStack.ts <c>SingleModelEditStackElement</c>); ours keeps
/// the pieces instead, the way VS Code's <c>PieceTreeSnapshot</c> (pieceTreeBase.ts) holds a version as its piece list:
/// the buffers are never rewritten (<c>_buffers</c> only grows, the change buffer only appends), so a piece reads the same
/// bytes for good. An undo of select-all bold then holds a list of pieces, not a second copy of the body (rule 4: windowed
/// all the way down). Reads go through the buffers in windows (<see cref="ForEachChunk"/>).
/// </summary>
internal sealed class DocxPieceRun
{
    private readonly Func<DocxPieceTree.Piece, DocxPieceBuffer> _bufferOf;

    /// <summary>The tree whose buffers the pieces read (null: a standalone run, <see cref="OfBytes"/>, never put into a tree).</summary>
    public DocxPieceTree? Owner { get; }

    public DocxPieceTree.Piece[] Pieces { get; }

    public long Length { get; }

    public static DocxPieceRun Empty { get; } = new(null, [], _ => throw new InvalidOperationException("An empty run has no buffer."));

    internal DocxPieceRun(DocxPieceTree? owner, DocxPieceTree.Piece[] pieces, Func<DocxPieceTree.Piece, DocxPieceBuffer> bufferOf)
    {
        Owner = owner;
        Pieces = pieces;
        _bufferOf = bufferOf;
        long length = 0;
        foreach (DocxPieceTree.Piece piece in pieces) length += piece.Length;
        Length = length;
    }

    /// <summary>Bytes held as a run of their own (a journal's bytes, scanned like a change's): one buffer, never put into a tree.</summary>
    public static DocxPieceRun OfBytes(byte[] bytes)
    {
        if (bytes.Length == 0) return Empty;
        var buffer = new DocxAddedBuffer(bytes.Length);
        buffer.Append(bytes, [], []);
        return new DocxPieceRun(null, [new DocxPieceTree.Piece(0, 0, bytes.Length, 0, 0, 0, 0)], _ => buffer);
    }

    /// <summary>The chunk size reads go by (VS Code <c>AverageBufferSize</c>).</summary>
    internal const int ChunkSize = DocxPieceTree.AverageBufferSize;

    /// <summary>
    /// Hands the bytes [<paramref name="from"/>, <paramref name="to"/>) to <paramref name="chunk"/> in order, at most
    /// <see cref="ChunkSize"/> at a time, through one pooled array (nothing of the range held whole). False from
    /// <paramref name="chunk"/> stops.
    /// </summary>
    public void ForEachChunk(long from, long to, Func<byte[], int, bool> chunk)
    {
        if (from < 0 || to > Length || to < from) throw new ArgumentOutOfRangeException(nameof(from));
        if (to == from) return;
        byte[] array = ArrayPool<byte>.Shared.Rent((int)Math.Min(ChunkSize, to - from));
        try
        {
            long pieceStart = 0;
            foreach (DocxPieceTree.Piece piece in Pieces)
            {
                long pieceEnd = pieceStart + piece.Length;
                if (pieceEnd > from && pieceStart < to)
                {
                    DocxPieceBuffer buffer = _bufferOf(piece);
                    for (long at = Math.Max(from, pieceStart), end = Math.Min(to, pieceEnd); at < end;)
                    {
                        int count = (int)Math.Min(Math.Min(array.Length, ChunkSize), end - at);
                        buffer.Read(piece.Start + (at - pieceStart), array.AsSpan(0, count));
                        if (!chunk(array, count)) return;
                        at += count;
                    }
                }
                if (pieceEnd >= to) break;
                pieceStart = pieceEnd;
            }
        }
        finally { ArrayPool<byte>.Shared.Return(array); }
    }

    public void ForEachChunk(Func<byte[], int, bool> chunk) => ForEachChunk(0, Length, chunk);

    /// <summary>The bytes [<paramref name="from"/>, from + length) copied out (for small reads only).</summary>
    public byte[] Read(long from, int length)
    {
        var bytes = new byte[length];
        int at = 0;
        ForEachChunk(from, from + length, (chunk, count) => { Buffer.BlockCopy(chunk, 0, bytes, at, count); at += count; return true; });
        return bytes;
    }

    /// <summary>The whole run copied out: only where a byte array is the API (a journal record, a test observer).</summary>
    public byte[] ToArray()
    {
        if (Length > int.MaxValue) throw new DocxEditRefusedException("A change over 2 GiB is not held as one array.");
        return Read(0, (int)Length);
    }

    /// <summary>The first offset at or after <paramref name="from"/> where <paramref name="pattern"/> starts, or -1; read in chunks (a match across two is found).</summary>
    public long IndexOf(ReadOnlySpan<byte> pattern, long from = 0)
    {
        if (pattern.IsEmpty) return from;
        byte[] needle = pattern.ToArray();
        int keep = needle.Length - 1;
        byte[] window = new byte[keep + ChunkSize];
        int held = 0;           // bytes of the previous chunk's tail at the window's start
        long windowStart = from, found = -1;
        ForEachChunk(from, Length, (chunk, count) =>
        {
            Buffer.BlockCopy(chunk, 0, window, held, count);
            int length = held + count;
            int at = window.AsSpan(0, length).IndexOf(needle);
            if (at >= 0) { found = windowStart + at; return false; }
            int tail = Math.Min(keep, length);
            Buffer.BlockCopy(window, length - tail, window, 0, tail);
            windowStart += length - tail;
            held = tail;
            return true;
        });
        return found;
    }

    public bool Contains(ReadOnlySpan<byte> pattern) => IndexOf(pattern) >= 0;
}

/// <summary>
/// Builds a <see cref="DocxPieceRun"/> from whole blocks handed in one after another (a range edit's new blocks), writing
/// them into buffers of at most <see cref="DocxPieceTree.AverageBufferSize"/> bytes each as they come (VS Code
/// <c>createNewPieces</c>: a large insert gets buffers of its own, one per chunk), so the range is never held as one string
/// or array. A run that stays under one chunk goes into the change buffer instead (VS Code's small inserts).
/// </summary>
internal sealed class DocxPieceRunBuilder
{
    private readonly DocxPieceTree _tree;
    private readonly List<DocxAddedBuffer> _full = [];
    private DocxAddedBuffer? _current;
    private readonly List<int> _starts = [], _ends = [];
    private long _length;
    private bool _finished;

    internal DocxPieceRunBuilder(DocxPieceTree tree) => _tree = tree;

    public long Length => _length;

    /// <summary>
    /// Appends whole blocks: <paramref name="blockStarts"/> are where each starts in <paramref name="bytes"/> (the first at 0);
    /// each ends where the next starts, the last at the end of the bytes.
    /// </summary>
    public void Add(ReadOnlySpan<byte> bytes, ReadOnlySpan<int> blockStarts)
    {
        if (_finished) throw new InvalidOperationException("The run is already finished.");
        if (bytes.IsEmpty) return;
        if (blockStarts.Length == 0 || blockStarts[0] != 0)
            throw new DocxEditRefusedException("The edit does not start at a block: it is not made.");
        int capacity = DocxPieceTree.AverageBufferSize;
        int startAt = 0;
        int at = 0;
        while (at < bytes.Length)
        {
            _current ??= new DocxAddedBuffer(capacity);
            int room = capacity - (int)_current.Length;
            if (room <= 0 || (room < bytes.Length - at && _current.Length > 0 && bytes.Length - at <= capacity))
            {
                // full, or the rest fits a fresh buffer whole: this one is closed
                _full.Add(_current);
                _current = new DocxAddedBuffer(capacity);
                room = capacity;
            }
            int length = Math.Min(room, bytes.Length - at);
            if (at + length < bytes.Length) length = Utf8CharBoundaryBefore(bytes, at + length) - at;
            int end = at + length;
            _starts.Clear();
            _ends.Clear();
            while (startAt < blockStarts.Length && blockStarts[startAt] < end) { if (blockStarts[startAt] >= at) _starts.Add(blockStarts[startAt] - at); startAt++; }
            // block ends: each next start, and the end of the bytes
            for (int k = 1; k < blockStarts.Length; k++)
                if (blockStarts[k] > at && blockStarts[k] <= end) _ends.Add(blockStarts[k] - at);
            if (end == bytes.Length) _ends.Add(length);
            _current.Append(bytes.Slice(at, length), _starts.ToArray(), _ends.ToArray());
            _length += length;
            at = end;
        }
    }

    private static int Utf8CharBoundaryBefore(ReadOnlySpan<byte> text, int index)
    {
        int at = index;
        while (at > 0 && (text[at] & 0xC0) == 0x80) at--;
        return at > 0 ? at : index;
    }

    /// <summary>The run: its buffers registered with the tree (append-only; called under the tree's change lock).</summary>
    public DocxPieceRun Finish()
    {
        if (_finished) throw new InvalidOperationException("The run is already finished.");
        _finished = true;
        if (_current is { Length: > 0 }) _full.Add(_current);
        _current = null;
        return _tree.RegisterRun(_full);
    }
}
