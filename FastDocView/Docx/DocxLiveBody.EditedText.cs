namespace FastDocView.Docx;

/// <summary>
/// The edited blocks readable without the file, for <see cref="DocxWindowedDocument.SaveEditedTextAsCopy"/>: a big document's edit writes only the changed bytes, the rest
/// of its paragraph (or table row) stays in the file, which another program may change. What the file has of a block is held here from the block's first edit on, once: a
/// paragraph's few hundred bytes, of a table the rows an edit was about.
/// </summary>
internal sealed partial class DocxLiveBody
{
    /// <summary>Stretches of the file's body, in order, none over another.</summary>
    private readonly List<(long Start, byte[] Bytes)> _held = new();

    /// <summary>For tests: the file's bytes held.</summary>
    internal long HeldOfFileBytesForTest => _held.Sum(one => one.Bytes.LongLength);

    private bool IsOfFile(DocxPieceTree.Piece piece) => IsOverFile && _tree.BufferOf(piece) is DocxOriginalBodyBuffer;

    /// <summary>What the file has of the body's bytes [<paramref name="start"/>, <paramref name="end"/>), whole blocks or whole table rows about to be edited, is held.</summary>
    public void HoldOfFile(long start, long end)
    {
        if (!IsOverFile) return;
        foreach (DocxPieceTree.Piece piece in _tree.Slice(start, end).Pieces)
            if (IsOfFile(piece)) Hold(_tree.BufferOf(piece), piece.Start, piece.End);
    }

    /// <summary>
    /// Before bytes [<paramref name="from"/>, <paramref name="to"/>) inside the block [<paramref name="start"/>, <paramref name="end"/>) change: the block is held, unless the bytes
    /// on both sides are already (the rows typed in, held by the one who knows them; an undo of a change made in this body).
    /// </summary>
    private void HoldAround(long start, long end, long from, long to)
    {
        if (IsOverFile && !(IsHeld(from - 1) && IsHeld(to))) HoldOfFile(start, end);

        bool IsHeld(long at) => _tree.Slice(at, at + 1).Pieces[0] is var piece && (!IsOfFile(piece) || HeldAt(piece.Start) >= 0);
    }

    private void HoldAround(Splice step)
    {
        if (step.KeptFirst > 0) HoldAround(step.BlockStart, step.Start + step.Removed.Length + step.KeptLast, step.Start, step.Start + step.Removed.Length);
    }

    /// <summary>The stretch held that has the file's byte <paramref name="at"/>; else ~ the first one after it.</summary>
    private int HeldAt(long at)
    {
        int low = 0, high = _held.Count;
        while (low < high)
        {
            int mid = (low + high) >>> 1;
            if (_held[mid].Start + _held[mid].Bytes.Length <= at) low = mid + 1; else high = mid;
        }
        return low < _held.Count && _held[low].Start <= at ? low : ~low;
    }

    private void Hold(DocxPieceBuffer file, long start, long end)
    {
        int first = HeldAt(start);
        if (first >= 0 && _held[first].Start + _held[first].Bytes.Length >= end) return;
        if (first < 0) first = ~first;
        // the ones it meets become one with it
        int next = first;
        for (; next < _held.Count && _held[next].Start < end; next++)
        {
            start = Math.Min(start, _held[next].Start);
            end = Math.Max(end, _held[next].Start + _held[next].Bytes.Length);
        }
        var bytes = new byte[checked((int)(end - start))];
        file.Read(start, bytes);
        _held.RemoveRange(first, next - first);
        _held.Insert(first, (start, bytes));
    }

    /// <summary>
    /// The blocks an edit changed, in order, whole; of a table, the rows changed. Changed: bytes an edit wrote stand in it, or two stretches of the file that did not follow
    /// on do (<see cref="FollowsOn"/>: something between them was deleted, which writes no bytes). Nothing is read from the file: its part of them is what is held.
    /// </summary>
    public IEnumerable<(DocxPieceBuffer? Buffer, long Start, long Length, byte[]? Bytes)> EditedText()
    {
        long offset = 0;
        int next = 0;
        DocxPieceTree.Piece? before = null;
        foreach (DocxPieceTree.Piece piece in _tree.Snapshot())
        {
            long end = offset + piece.Length;
            bool isWritten = _tree.BufferOf(piece) is not DocxOriginalBodyBuffer;
            int first = isWritten || !FollowsOn(before, piece) ? _tree.BlocksBefore(offset + 1) - 1 : -1;
            // (two stretches of the file that meet where a block starts: whole blocks between them went, nothing of this one)
            if (first >= 0 && (isWritten || _tree.BlockStartOffset(first) < offset))
            {
                next = Math.Max(next, first);
                for (int last = isWritten ? _tree.BlocksBefore(end) - 1 : first; next <= last; next++)
                    foreach (var part in EditedTextOf(_tree.Slice(_tree.BlockStartOffset(next), _tree.BlockEndOffset(next)))) yield return part;
            }
            offset = end;
            before = piece;
        }
    }

    /// <summary>False: between two pieces of the body as it was, one after the other now, something stood then.</summary>
    private bool FollowsOn(DocxPieceTree.Piece? before, DocxPieceTree.Piece piece) =>
        before is not { } first || _tree.BufferOf(first) is not DocxOriginalBodyBuffer || _tree.BufferOf(piece) is not DocxOriginalBodyBuffer || first.End == piece.Start;

    private List<(DocxPieceBuffer? Buffer, long Start, long Length, byte[]? Bytes)> EditedTextOf(DocxPieceRun block)
    {
        var edited = new List<(DocxPieceBuffer? Buffer, long Start, long Length, byte[]? Bytes)>();
        int from = 0;           // where the stretch without a gap begins: whole rows, or the whole block
        bool isEdited = false;
        DocxPieceTree.Piece? before = null;
        foreach (DocxPieceTree.Piece piece in block.Pieces)
        {
            DocxPieceBuffer buffer = _tree.BufferOf(piece);
            isEdited |= buffer is not DocxOriginalBodyBuffer || !FollowsOn(before, piece);
            before = piece;
            if (!IsOfFile(piece)) { edited.Add((buffer, piece.Start, piece.Length, null)); continue; }
            for (long at = piece.Start; at < piece.End;)
            {
                int held = HeldAt(at);
                if (held >= 0)
                {
                    (long start, byte[] bytes) = _held[held];
                    long until = Math.Min(piece.End, start + bytes.Length);
                    edited.Add((null, at - start, until - at, bytes));
                    at = until;
                    continue;
                }
                // rows not changed: those before are edited ones or go out again
                if (!isEdited) edited.RemoveRange(from, edited.Count - from);
                from = edited.Count;
                isEdited = false;
                at = ~held < _held.Count ? Math.Min(piece.End, _held[~held].Start) : piece.End;
            }
        }
        if (!isEdited) edited.RemoveRange(from, edited.Count - from);
        return edited;
    }
}
