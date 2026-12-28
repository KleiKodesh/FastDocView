using System.Buffers;
using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// A range of bytes held as piece references into append-only buffers, never as a copy: what an undo step keeps of the
/// bytes a change took out and put in. VS Code keeps a change's old and new text as strings (core/textChange.ts
/// <c>TextChange.oldText</c> / <c>newText</c>, held by model/editStack.ts <c>SingleModelEditStackElement</c>); ours keeps
/// the pieces instead, the way VS Code's <c>PieceTreeSnapshot</c> (pieceTreeBase.ts) holds a version as its piece list:
/// the buffers are never rewritten (the change buffer only appends), and a piece keeps its own from being freed, so it reads the same
/// bytes for good. An undo of select-all bold then holds a list of pieces, not a second copy of the body (rule 4: windowed
/// all the way down). Reads go through the buffers in windows (<see cref="ForEachChunk"/>).
/// </summary>
internal sealed class DocxPieceRun
{
    /// <summary>The tree whose buffers the pieces read (null: a standalone run, <see cref="OfBytes"/>, never put into a tree).</summary>
    public DocxPieceTree? Owner { get; }

    public DocxPieceTree.Piece[] Pieces { get; }

    public long Length { get; }

    public static DocxPieceRun Empty { get; } = new(null, []);

    internal DocxPieceRun(DocxPieceTree? owner, DocxPieceTree.Piece[] pieces)
    {
        Owner = owner;
        Pieces = pieces;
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
        return new DocxPieceRun(null, [new DocxPieceTree.Piece(buffer, 0, bytes.Length, 0, 0, 0, 0)]);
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
                    DocxPieceBuffer buffer = piece.Buffer;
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
        if (Length > int.MaxValue) throw new DocxEditRefusedException("A change over 2 GiB is not held as one array.", DocxEditRefusal.TooBig);
        return Read(0, (int)Length);
    }

    /// <summary>The first offset at or after <paramref name="from"/> where <paramref name="pattern"/> starts, or -1; read in chunks (a match across two is found).</summary>
    public long IndexOf(ReadOnlySpan<byte> pattern, long from = 0)
    {
        if (pattern.IsEmpty) return from;
        byte[] needle = pattern.ToArray();
        int keep = needle.Length - 1;
        // (most runs asked are an edit's few blocks: a window of their size)
        byte[] window = ArrayPool<byte>.Shared.Rent(keep + (int)Math.Min(ChunkSize, Math.Max(0, Length - from)));
        int held = 0;           // bytes of the previous chunk's tail at the window's start
        long windowStart = from, found = -1;
        try
        {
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
        }
        finally { ArrayPool<byte>.Shared.Return(window); }
        return found;
    }

    public bool Contains(ReadOnlySpan<byte> pattern) => IndexOf(pattern) >= 0;
}

/// <summary>The blocks of a run of whole blocks, each read when it is asked for.</summary>
internal sealed class DocxRunBlocks
{
    private readonly DocxPieceRun _run;
    /// <summary>Before each piece: the bytes, the block starts and the block ends.</summary>
    private readonly long[] _bytes;
    private readonly int[] _starts, _ends;

    public DocxRunBlocks(DocxPieceRun run)
    {
        _run = run;
        int count = run.Pieces.Length;
        (_bytes, _starts, _ends) = (new long[count + 1], new int[count + 1], new int[count + 1]);
        for (int i = 0; i < count; i++)
            (_bytes[i + 1], _starts[i + 1], _ends[i + 1]) = (_bytes[i] + run.Pieces[i].Length, _starts[i] + run.Pieces[i].StartCount, _ends[i] + run.Pieces[i].EndCount);
    }

    public int Count => _starts[_starts.Length - 1];

    public string Xml(int block)
    {
        long from = At(block, ends: false), to = At(block, ends: true);
        return Encoding.UTF8.GetString(_run.Read(from, checked((int)(to - from))));
    }

    private long At(int block, bool ends)
    {
        int[] before = ends ? _ends : _starts;
        int low = 0, high = _run.Pieces.Length - 1;
        while (low < high)
        {
            int middle = (low + high + 1) / 2;
            if (before[middle] <= block) low = middle; else high = middle - 1;
        }
        DocxPieceTree.Piece piece = _run.Pieces[low];
        int ordinal = (ends ? piece.FirstEnd : piece.FirstStart) + block - before[low];
        return _bytes[low] + (ends ? piece.Buffer.BlockEnd(ordinal) : piece.Buffer.BlockStart(ordinal)) - piece.Start;
    }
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
    /// <summary>
    /// Stretches of the tree taken over as they are, each with the place in the written buffers where it stands. The buffer being
    /// written goes on after it: many short stretches (a Replace All) cost a piece each, not a buffer.
    /// </summary>
    private readonly List<(int Buffer, long At, DocxPieceRun Existing)> _existing = [];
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
        if (bytes.IsEmpty) return;
        if (blockStarts.Length == 0 || blockStarts[0] != 0)
            throw new DocxEditRefusedException("The edit does not start at a block: it is not made.", DocxEditRefusal.Inconsistent);
        // block ends: each next start, and the end of the bytes
        var ends = new int[blockStarts.Length];
        for (int k = 0; k < blockStarts.Length; k++) ends[k] = k + 1 < blockStarts.Length ? blockStarts[k + 1] : bytes.Length;
        AddRaw(bytes, blockStarts, ends);
    }

    /// <summary>
    /// Appends bytes that need not start or end at a block (a journal's change read in parts): <paramref name="blockStarts"/> /
    /// <paramref name="blockEnds"/> are the block starts and ends inside them (relative, ascending), each kept in the buffer
    /// that holds its position, as <see cref="DocxPieceTree"/>'s createNewPieces splits them.
    /// </summary>
    public void AddRaw(ReadOnlySpan<byte> bytes, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds)
    {
        if (_finished) throw new InvalidOperationException("The run is already finished.");
        if (bytes.IsEmpty) return;
        int capacity = DocxPieceTree.AverageBufferSize;
        int startAt = 0, endAt = 0;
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
            if (length <= 0)
            {
                // the room left ends inside a character: the buffer is closed and the character goes to a fresh one, as
                // VS Code createNewPieces keeps a high surrogate back for the next chunk (pieceTreeBase.ts); a fresh buffer
                // always takes at least one whole character, so the loop moves on
                _full.Add(_current);
                _current = new DocxAddedBuffer(capacity);
                continue;
            }
            int end = at + length;
            int startTo = startAt, endTo = endAt;
            while (startTo < blockStarts.Length && blockStarts[startTo] < end) startTo++;
            while (endTo < blockEnds.Length && blockEnds[endTo] <= end) endTo++;
            _current.Append(bytes.Slice(at, length), blockStarts.Slice(startAt, startTo - startAt), blockEnds.Slice(endAt, endTo - endAt), from: at);
            startAt = startTo;
            endAt = endTo;
            _length += length;
            at = end;
        }
    }

    /// <summary>Appends whole blocks the tree holds now, [<paramref name="start"/>, <paramref name="end"/>), by reference: nothing is copied.</summary>
    public void AddExisting(long start, long end)
    {
        if (_finished) throw new InvalidOperationException("The run is already finished.");
        if (end <= start) return;
        _existing.Add((_full.Count, _current?.Length ?? 0, _tree.Slice(start, end)));
        _length += end - start;
    }

    private static int Utf8CharBoundaryBefore(ReadOnlySpan<byte> text, int index)
    {
        int at = index;
        while (at > 0 && (text[at] & 0xC0) == 0x80) at--;
        return at > 0 ? at : index;
    }

    /// <summary>
    /// The bytes added so far, as a run of their own over the builder's buffers (no copy), to be scanned for their blocks
    /// before <see cref="SetBlocks"/> and <see cref="Finish"/> (a journal's change read in parts: added raw, part by part).
    /// </summary>
    public DocxPieceRun Unfinished()
    {
        if (_finished) throw new InvalidOperationException("The run is already finished.");
        var buffers = new List<DocxAddedBuffer>(_full);
        if (_current is { Length: > 0 }) buffers.Add(_current);
        if (buffers.Count == 0) return DocxPieceRun.Empty;
        var pieces = new DocxPieceTree.Piece[buffers.Count];
        for (int i = 0; i < buffers.Count; i++) pieces[i] = new DocxPieceTree.Piece(buffers[i], 0, buffers[i].Length, 0, 0, 0, 0);
        return new DocxPieceRun(null, pieces);
    }

    /// <summary>
    /// The blocks of bytes added raw with none (<see cref="AddRaw"/> with no starts or ends): <paramref name="starts"/> are the
    /// block starts (ascending, the first at 0), each block ending where the next starts and the last at <see cref="Length"/>;
    /// each start / end kept in the buffer that holds it, as <see cref="AddRaw"/> keeps them.
    /// </summary>
    public void SetBlocks(IReadOnlyList<long> starts)
    {
        if (_finished) throw new InvalidOperationException("The run is already finished.");
        var buffers = new List<DocxAddedBuffer>(_full);
        if (_current is { Length: > 0 }) buffers.Add(_current);
        foreach (DocxAddedBuffer buffer in buffers)
            if (buffer.BlockStartCount > 0 || buffer.BlockEndCount > 0) throw new InvalidOperationException("The run's blocks are already set.");
        long bufferStart = 0;
        int nextStart = 0, nextEnd = 1;     // ends: every start but the first, then the length
        foreach (DocxAddedBuffer buffer in buffers)
        {
            long bufferEnd = bufferStart + buffer.Length;
            var relativeStarts = new List<long>();
            while (nextStart < starts.Count && starts[nextStart] < bufferEnd) relativeStarts.Add(starts[nextStart++] - bufferStart);
            var relativeEnds = new List<long>();
            while (nextEnd <= starts.Count)
            {
                long end = nextEnd < starts.Count ? starts[nextEnd] : _length;
                if (end > bufferEnd) break;
                relativeEnds.Add(end - bufferStart);
                nextEnd++;
            }
            buffer.AddBlocks(relativeStarts, relativeEnds);
            bufferStart = bufferEnd;
        }
    }

    /// <summary>The run, one of the tree's (called under the tree's change lock).</summary>
    public DocxPieceRun Finish()
    {
        if (_finished) throw new InvalidOperationException("The run is already finished.");
        _finished = true;
        if (_current is { Length: > 0 }) _full.Add(_current);
        _current = null;
        DocxPieceRun written = _tree.RegisterRun(_full);
        if (_existing.Count == 0) return written;
        // the buffers' pieces, cut where a taken over stretch stands
        var pieces = new List<DocxPieceTree.Piece>(_existing.Count * 2 + written.Pieces.Length);
        int buffer = 0;
        long at = 0;
        void AddWritten(long to)
        {
            if (to <= at) return;
            DocxPieceTree.Piece whole = written.Pieces[buffer];
            pieces.Add(at == 0 && to == whole.Length ? whole : DocxPieceTree.PieceOf(whole.Buffer, whole.Start + at, to - at));
            at = to;
        }
        void AddWrittenUpTo(int toBuffer, long to)
        {
            for (; buffer < toBuffer; buffer++, at = 0) AddWritten(written.Pieces[buffer].Length);
            AddWritten(to);
        }
        foreach ((int toBuffer, long to, DocxPieceRun existing) in _existing)
        {
            AddWrittenUpTo(toBuffer, to);
            pieces.AddRange(existing.Pieces);
        }
        AddWrittenUpTo(written.Pieces.Length, 0);
        return _tree.RunOf(pieces.ToArray());
    }
}
