namespace FastDocView.Docx;

/// <summary>
/// An undo history on its way from the copy that saved a document to the copy opened on the saved file. In VS Code a save does not
/// touch the undo stack: it belongs to the model, which stays (textFileEditorModel.ts <c>doSave</c> only calls
/// <c>pushStackElement</c>, <c>handleSaveSuccess</c> only clears the dirty flag; undoRedoService.ts keeps the elements). LibreOffice
/// the same: <c>SwDocShell::SaveCompleted</c> (docsh.cxx) resets the modified flag, and sw::UndoManager (docundo.cxx) only marks the
/// saved position (<c>SetUndoNoModifiedPosition</c>). Both hold the text a step took out in memory (<c>SingleModelEditStackData.changes</c>, editStack.ts;
/// <c>SwUndoSaveContent::MoveToUndoNds</c>, the undo nodes array). Ours cannot stay as it is: a big document's steps are pieces of the
/// file, and the save replaces the file. So each step's bytes are found again:
/// - bytes the saved body holds are read from the saved file (a paste that was just saved costs no memory any more);
/// - bytes it does not hold (a deleted chapter, an undone paste) are written out before the save (<see cref="DocxHeldTextBuffer"/>):
///   up to <see cref="HeldInMemoryBytes"/> in memory, more in the document's one file beside the edit journal. The next save writes out
///   again what is in memory, with its own, and adds to the file only what is new; a file mostly out of use is written anew. So a
///   history holds one short text in memory, over any number of saves. Past <see cref="HeldInFileBytes"/>, or on a full disk, the save
///   goes on and the history is dropped (<see cref="DocxWindowedDocument.TakeEditHistory"/>: null, which the host tells the user).
/// Pieces here name the buffers of <see cref="Held"/>, and for the saved body, which no document has opened yet, <see cref="DocxSavedBodyMark"/>. Their block
/// counts are looked up, and the mark exchanged for the body, when the step is next (<see cref="DocxLiveBody.NextUndo"/>): a save costs little for a step that is only kept.
/// </summary>
/// <param name="undo">The steps, the next one first (and <paramref name="redo"/>).</param>
/// <param name="held">What the steps' pieces read, but the saved body.</param>
/// <param name="written">The buffer among the held ones this carrying wrote (the others were held before).</param>
/// <param name="bodyLength">The saved body's length.</param>
internal sealed class DocxCarriedHistory(DocxLiveBody.Splice[] undo, DocxLiveBody.Splice[] redo, List<DocxPieceBuffer> held, DocxHeldTextBuffer? written, long bodyLength) : IDisposable
{
    /// <summary>Text the saved body lacks kept in memory up to this size, in a file above it.</summary>
    internal static int HeldInMemoryBytes = 1 << 20;
    /// <summary>The most a document's history file holds.</summary>
    internal static long HeldInFileBytes = 1L << 30;

    public DocxLiveBody.Splice[] Undo { get; } = undo;
    public DocxLiveBody.Splice[] Redo { get; } = redo;
    public List<DocxPieceBuffer> Held { get; } = held;
    public DocxHeldTextBuffer? Written { get; } = written;
    public long BodyLength { get; } = bodyLength;
    /// <summary>The rest of the history as it stood after the save (<see cref="DocxLiveBody.CompleteCarried"/>).</summary>
    public DocxLiveBody.CarriedState State { get; set; }

    public void Dispose()
    {
        foreach (DocxPieceBuffer buffer in Held) (buffer as DocxHeldTextBuffer)?.Dispose();
    }
}

/// <summary>
/// Stands in a carried step's pieces for the saved body, until a document has the step next and puts its own body there (<see cref="DocxLiveBody.NextUndo"/>). So a step
/// that is only kept knows nothing of the body it comes from: through that, each saved document of a long history would stay in memory.
/// Nothing is read through it: a step read before it is next is an error, and says so.
/// </summary>
internal sealed class DocxSavedBodyMark : DocxPieceBuffer
{
    public static DocxSavedBodyMark Instance { get; } = new();
    private DocxSavedBodyMark() { }

    private static InvalidOperationException Error() => new("A carried step is read before it is the next one of a document.");
    public override long Length => throw Error();
    public override int BlockStartCount => throw Error();
    public override int BlockEndCount => throw Error();
    public override long BlockStart(int ordinal) => throw Error();
    public override long BlockEnd(int ordinal) => throw Error();
    public override void Read(long offset, Span<byte> destination) => throw Error();
}

/// <summary>The file one document's history holds old text in, shared by its buffers; deleted when the last one closes (the program's end included).</summary>
internal sealed class DocxHeldTextFile(Stream stream)
{
    private int _users;

    public long Length { get { lock (this) return stream.Length; } }
    public void Use() { lock (this) _users++; }

    /// <summary>A part no longer used: the end of the file is given back at once, the rest when the file is written anew.</summary>
    public void Release(long offset, long length)
    {
        lock (this)
        {
            if (--_users == 0) stream.Dispose();
            else if (offset + length == stream.Length) stream.SetLength(offset);
        }
    }

    public void Write(long offset, byte[] bytes, int count) { lock (this) { stream.Position = offset; stream.Write(bytes, 0, count); } }
    public void Flush() { lock (this) stream.Flush(); }

    public void Read(long offset, Span<byte> destination)
    {
        byte[] chunk = System.Buffers.ArrayPool<byte>.Shared.Rent(Math.Min(destination.Length, 1 << 16));
        try
        {
            lock (this)
            {
                stream.Position = offset;
                while (destination.Length > 0)
                {
                    int read = stream.Read(chunk, 0, Math.Min(chunk.Length, destination.Length));
                    if (read <= 0) throw new EndOfStreamException("The undo history's file ended before the range read.");
                    chunk.AsSpan(0, read).CopyTo(destination);
                    destination = destination.Slice(read);
                }
            }
        }
        finally { System.Buffers.ArrayPool<byte>.Shared.Return(chunk); }
    }
}

/// <summary>Bytes undo steps need that the saved file no longer has, with their blocks: in memory, or a part of the history's file.</summary>
internal sealed class DocxHeldTextBuffer : DocxPieceBuffer, IDisposable
{
    private readonly byte[]? _bytes;
    private readonly long _offset;
    private readonly DocxChunkedBlockStarts _starts, _ends;
    private bool _disposed;

    public DocxHeldTextBuffer(byte[]? bytes, DocxHeldTextFile? file, long offset, long length, DocxChunkedBlockStarts starts, DocxChunkedBlockStarts ends)
    {
        (_bytes, File, _offset, Length, _starts, _ends) = (bytes, file, offset, length, starts, ends);
        file?.Use();
    }

    public DocxHeldTextFile? File { get; }
    public override long Length { get; }
    public override int BlockStartCount => _starts.Count;
    public override int BlockEndCount => _ends.Count;
    public override long BlockStart(int ordinal) => _starts.Start(ordinal);
    public override long BlockEnd(int ordinal) => _ends.Start(ordinal);
    public override int StartsBefore(long offset) => _starts.StartingBefore(offset);
    public override int EndsAtOrBefore(long offset) => _ends.StartingBefore(offset + 1);

    public override void Read(long offset, Span<byte> destination)
    {
        if (_bytes is not null) _bytes.AsSpan((int)offset, destination.Length).CopyTo(destination);
        else File!.Read(_offset + offset, destination);
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        File?.Release(_offset, Length);
    }
}

internal sealed partial class DocxLiveBody
{
    /// <summary>Everything of a history but its steps.</summary>
    internal readonly record struct CarriedState(long NextId, long SavedId, Dictionary<(WordDocumentNoteKind, int), string> Notes, Dictionary<string, string?> Styles,
                                                 Dictionary<string, string?> StylesAtStart, Dictionary<string, string?> StylesInFile, int[] MaxNoteIdSeen,
                                                 Dictionary<DocxPartKey, HeldPart> Parts, DocxNamedIds NamedIds, bool AreNamedIdsWhole);

    /// <summary>The next step of <paramref name="steps"/>, its pieces this tree's (a carried step's get their block counts here); null when none.</summary>
    private Splice? Next(Stack<Splice> steps)
    {
        if (steps.Count == 0) return null;
        Splice top = steps.Peek();
        if (IsMine(top.Removed) && IsMine(top.Inserted)) return top;
        steps.Pop();
        steps.Push(top = top with { Removed = Mine(top.Removed), Inserted = Mine(top.Inserted) });
        return top;

        static bool IsMine(DocxPieceRun run) => run.Owner is not null || run.Length == 0;
        DocxPieceRun Mine(DocxPieceRun run) => IsMine(run) ? run : _tree.RunOf(Array.ConvertAll(run.Pieces, piece => DocxPieceTree.PieceOf(InTree(piece.Buffer), piece.Start, piece.Length)));
    }

    /// <summary>The buffer a step's piece reads: the body as opened where a carried step has its mark.</summary>
    private DocxPieceBuffer InTree(DocxPieceBuffer buffer) => buffer is DocxSavedBodyMark ? _tree.Original : buffer;

    /// <summary>Buffers a carried history brought (<see cref="TakeCarried"/>).</summary>
    private IReadOnlyList<DocxPieceBuffer> _heldBuffers = [];

    /// <summary>For tests: the bytes of old text the history holds, and how many of them are in a file.</summary>
    internal (long Bytes, long InFile) HeldBytesForTest =>
        (_heldBuffers.OfType<DocxHeldTextBuffer>().Sum(buffer => buffer.Length), _heldBuffers.OfType<DocxHeldTextBuffer>().Where(buffer => buffer.File is not null).Sum(buffer => buffer.Length));

    /// <summary>Closes the buffers a carried history brought, but those <paramref name="next"/> goes on with.</summary>
    public void DisposeHeld(DocxCarriedHistory? next = null)
    {
        foreach (DocxPieceBuffer buffer in _heldBuffers)
            if (next is null || !next.Held.Contains(buffer)) (buffer as DocxHeldTextBuffer)?.Dispose();
        _heldBuffers = [];
    }

    /// <summary>
    /// The steps made ready for the copy of the saved file, before the save (the old file is read here for the last time). Nothing of
    /// this body changes. <paramref name="openFile"/>: a new file for text too long for memory (null: none, memory).
    /// O(pieces of the body and the steps · log), plus one read of the text no longer in the body. <paramref name="isCopy"/>: this
    /// document goes on too (Save As), so the history made shares nothing with it: held text is written out again, into a file of its own.
    /// </summary>
    public DocxCarriedHistory Carry(Func<Stream?> openFile, bool isCopy = false)
    {
        Splice[] undo = _undo.ToArray(), redo = _redo.ToArray();
        // where each buffer's bytes stand in the body being saved: ranges in buffer order, none over another
        var inBody = new Dictionary<DocxPieceBuffer, List<(long Start, long End, long At)>>();
        long at = 0;
        foreach (DocxPieceTree.Piece piece in _tree.Snapshot())
        {
            if (!inBody.TryGetValue(piece.Buffer, out var ranges)) inBody[piece.Buffer] = ranges = [];
            ranges.Add((piece.Start, piece.End, at));
            at += piece.Length;
        }
        foreach (List<(long Start, long End, long At)> ranges in inBody.Values)
        {
            ranges.Sort((a, b) => a.Start.CompareTo(b.Start));
            long end = 0;
            int kept = 0;
            foreach ((long Start, long End, long At) range in ranges.ToArray())
            {
                if (range.End <= end) continue;
                long from = Math.Max(range.Start, end);
                ranges[kept++] = (from, range.End, range.At + (from - range.Start));
                end = range.End;
            }
            ranges.RemoveRange(kept, ranges.Count - kept);
        }
        // a piece cut into parts the body holds (At >= 0: where) and parts it does not (-1); the one list used again
        var parts = new List<(long Start, long End, long At)>();
        List<(long Start, long End, long At)> PartsOf(DocxPieceTree.Piece piece)
        {
            parts.Clear();
            long from = piece.Start;
            if (inBody.TryGetValue(InTree(piece.Buffer), out var ranges))
            {
                int low = 0, high = ranges.Count;
                while (low < high)
                {
                    int middle = (low + high) >>> 1;
                    if (ranges[middle].End <= from) low = middle + 1; else high = middle;
                }
                for (; low < ranges.Count && ranges[low].Start < piece.End; low++)
                {
                    (long start, long end, long place) = ranges[low];
                    if (start > from) parts.Add((from, start, -1));
                    long first = Math.Max(from, start), last = Math.Min(end, piece.End);
                    parts.Add((first, last, place + (first - start)));
                    from = last;
                }
            }
            if (from < piece.End) parts.Add((from, piece.End, -1));
            return parts;
        }

        // the bytes no step finds in the saved body, each once, in their buffer's order
        var gone = new Dictionary<DocxPieceBuffer, List<(long Start, long End, long At)>>();
        void FindGone(DocxPieceRun run)
        {
            foreach (DocxPieceTree.Piece piece in run.Pieces)
                foreach ((long start, long end, long place) in PartsOf(piece))
                    if (place < 0)
                    {
                        DocxPieceBuffer buffer = InTree(piece.Buffer);
                        if (!gone.TryGetValue(buffer, out var ranges)) gone[buffer] = ranges = [];
                        ranges.Add((start, end, 0));
                    }
        }
        foreach (Splice[] steps in new[] { undo, redo })
            foreach (Splice splice in steps) { FindGone(splice.Removed); FindGone(splice.Inserted); }
        foreach (List<(long Start, long End, long At)> ranges in gone.Values)
        {
            ranges.Sort((a, b) => a.Start.CompareTo(b.Start));
            int kept = 0;
            foreach ((long Start, long End, long At) range in ranges.ToArray())
            {
                if (kept > 0 && range.Start <= ranges[kept - 1].End) { ranges[kept - 1] = ranges[kept - 1] with { End = Math.Max(range.End, ranges[kept - 1].End) }; continue; }
                ranges[kept++] = range;
            }
            ranges.RemoveRange(kept, ranges.Count - kept);
        }
        // parts of the history's file stay as they are, but one mostly out of use, and all of them once the file is mostly out of use
        List<DocxHeldTextBuffer> stay = gone.Where(old => old.Key is DocxHeldTextBuffer { File: not null } && old.Value.Sum(range => range.End - range.Start) >= old.Key.Length / 2)
                                            .Select(old => (DocxHeldTextBuffer)old.Key).ToList();
        DocxHeldTextFile? file = stay.FirstOrDefault()?.File;
        if (file is not null && file.Length / 2 > stay.Sum(part => part.Length) + 32L * DocxCarriedHistory.HeldInMemoryBytes) (file, stay) = (null, []);
        if (isCopy) (file, stay) = (null, []);
        foreach (DocxHeldTextBuffer part in stay) gone.Remove(part);
        long total = 0;
        foreach (List<(long Start, long End, long At)> ranges in gone.Values)
            for (int i = 0; i < ranges.Count; i++)
            {
                ranges[i] = ranges[i] with { At = total };
                total += ranges[i].End - ranges[i].Start;
            }
        DocxHeldTextBuffer? written = total > 0 ? HoldText(gone, total, file, openFile) : null;

        var held = new List<DocxPieceBuffer>();
        var isHeld = new HashSet<DocxPieceBuffer>();
        DocxPieceBuffer Holding(DocxPieceBuffer buffer)
        {
            if (isHeld.Add(buffer)) held.Add(buffer);
            return buffer;
        }
        var pieces = new List<DocxPieceTree.Piece>();
        DocxPieceRun Carried(DocxPieceRun run)
        {
            if (run.Length == 0) return DocxPieceRun.Empty;
            pieces.Clear();
            void Add(DocxPieceBuffer buffer, long start, long length)
            {
                if (pieces.Count > 0 && pieces[pieces.Count - 1] is var last && last.Buffer == buffer && last.End == start)
                    pieces[pieces.Count - 1] = last with { Length = last.Length + length };
                else pieces.Add(new DocxPieceTree.Piece(buffer, start, length, 0, 0, 0, 0));
            }
            foreach (DocxPieceTree.Piece piece in run.Pieces)
            {
                DocxPieceBuffer buffer = InTree(piece.Buffer);
                foreach ((long start, long end, long place) in PartsOf(piece))
                {
                    if (place >= 0) Add(DocxSavedBodyMark.Instance, place, end - start);
                    else if (gone.TryGetValue(buffer, out var ranges))
                    {
                        int low = 0, high = ranges.Count - 1;       // the one range that holds it: the last that starts at or before it
                        while (low < high)
                        {
                            int middle = (low + high + 1) >>> 1;
                            if (ranges[middle].Start <= start) low = middle; else high = middle - 1;
                        }
                        Add(Holding(written!), ranges[low].At + (start - ranges[low].Start), end - start);
                    }
                    else Add(Holding(buffer), start, end - start);
                }
            }
            return new DocxPieceRun(null, pieces.ToArray());
        }
        Splice Step(Splice splice) => splice with { Removed = Carried(splice.Removed), Inserted = Carried(splice.Inserted), Taken = null };
        return new DocxCarriedHistory(Array.ConvertAll(undo, Step), Array.ConvertAll(redo, Step), held, written, _tree.Length);
    }

    /// <summary>The bytes written one after another: in memory when short, else at the end of <paramref name="file"/> (a new one when none).</summary>
    private static DocxHeldTextBuffer HoldText(Dictionary<DocxPieceBuffer, List<(long Start, long End, long At)>> gone, long total, DocxHeldTextFile? file, Func<Stream?> openFile)
    {
        Stream? opened = null;
        if (total <= DocxCarriedHistory.HeldInMemoryBytes) file = null;
        else if (file is null && (opened = openFile()) is not null) file = new DocxHeldTextFile(opened);
        long offset = file?.Length ?? 0;
        byte[]? bytes = file is null ? new byte[total] : null;
        byte[] chunk = System.Buffers.ArrayPool<byte>.Shared.Rent(DocxPieceRun.ChunkSize);
        file?.Use();        // while written: given back below, whatever happens
        bool done = false;
        try
        {
            if (offset + total > DocxCarriedHistory.HeldInFileBytes) throw new IOException("The undo history holds more old text than its file may.");
            var starts = new List<long>();
            var ends = new List<long>();
            foreach (KeyValuePair<DocxPieceBuffer, List<(long Start, long End, long At)>> old in gone)
                foreach ((long start, long end, long place) in old.Value)
                {
                    for (int block = old.Key.StartsBefore(start), last = old.Key.StartsBefore(end); block < last; block++) starts.Add(old.Key.BlockStart(block) - start + place);
                    for (int block = old.Key.EndsAtOrBefore(start), last = old.Key.EndsAtOrBefore(end); block < last; block++) ends.Add(old.Key.BlockEnd(block) - start + place);
                    for (long from = start; from < end;)
                    {
                        int count = (int)Math.Min(chunk.Length, end - from);
                        old.Key.Read(from, chunk.AsSpan(0, count));
                        if (file is not null) file.Write(offset + place + (from - start), chunk, count);
                        else Buffer.BlockCopy(chunk, 0, bytes!, (int)(place + (from - start)), count);
                        from += count;
                    }
                }
            file?.Flush();
            var held = new DocxHeldTextBuffer(bytes, file, offset, total, new DocxChunkedBlockStarts(starts.ToArray()), new DocxChunkedBlockStarts(ends.ToArray()));
            done = true;
            return held;
        }
        finally
        {
            if (file is not null) file.Release(offset, done ? -1 : file.Length - offset);      // a write cut short: the file as it was
            System.Buffers.ArrayPool<byte>.Shared.Return(chunk);
        }
    }

    /// <summary>The rest of the history put with its steps, once the save is done (<see cref="MarkSaved"/>).</summary>
    public void CompleteCarried(DocxCarriedHistory carried) => CompleteCarried(carried, _savedId, new(_stylesInFile, StringComparer.Ordinal), new(_parts));

    /// <summary><see cref="CompleteCarried(DocxCarriedHistory)"/> for a copy written of this body as it stands: the copy is saved at this step (as <see cref="MarkSaved"/>), this document is not.</summary>
    public void CompleteCopied(DocxCarriedHistory carried)
    {
        var inFile = new Dictionary<string, string?>(_stylesInFile, StringComparer.Ordinal);
        foreach (KeyValuePair<string, string?> style in _styles) inFile[style.Key] = style.Value;
        CompleteCarried(carried, TopId, inFile, PartsAsSaved());
    }

    private void CompleteCarried(DocxCarriedHistory carried, long savedId, Dictionary<string, string?> stylesInFile, Dictionary<DocxPartKey, HeldPart> parts) =>
        carried.State = new CarriedState(_nextId, savedId, new(_notes), new(_styles, StringComparer.Ordinal), new(_stylesAtStart, StringComparer.Ordinal),
                                         stylesInFile, (int[])_maxNoteIdSeen.Clone(), parts, NamedIds.Copy(), AreNamedIdsWhole);

    /// <summary>
    /// Takes over a history (this body: the saved one, no change made yet): its steps read this body and the buffers it brought. All its
    /// changes are from before the journal (<see cref="JournalFromId"/>).
    /// </summary>
    public void TakeCarried(DocxCarriedHistory carried)
    {
        if (_undo.Count > 0 || _redo.Count > 0) throw new InvalidOperationException("The document is already being edited.");
        if (_tree.Length != carried.BodyLength) throw new DocxEditRefusedException("The file is not the one the history was saved to.");
        _heldBuffers = carried.Held;
        for (int i = carried.Undo.Length - 1; i >= 0; i--) _undo.Push(carried.Undo[i]);
        for (int i = carried.Redo.Length - 1; i >= 0; i--) _redo.Push(carried.Redo[i]);
        CarriedState state = carried.State;
        _nextId = state.NextId;
        _savedId = state.SavedId;
        _notes = new(state.Notes);
        _parts = new(state.Parts);
        _partOfRelationship = null;
        _styles = new(state.Styles, StringComparer.Ordinal);
        foreach (KeyValuePair<string, string?> style in state.StylesAtStart) _stylesAtStart[style.Key] = style.Value;
        foreach (KeyValuePair<string, string?> style in state.StylesInFile) _stylesInFile[style.Key] = style.Value;
        for (int kind = 0; kind < _maxNoteIdSeen.Length; kind++) _maxNoteIdSeen[kind] = Math.Max(_maxNoteIdSeen[kind], state.MaxNoteIdSeen[kind]);
        NamedIds.Add(state.NamedIds);
        AreNamedIdsWhole = state.AreNamedIdsWhole;
        MarkJournalStart();
    }
}
