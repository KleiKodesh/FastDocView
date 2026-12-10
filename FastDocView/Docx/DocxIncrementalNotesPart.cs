using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// footnotes.xml or endnotes.xml scanned only as far as a reader has asked: <see cref="RangeOf"/>
/// pulls chunks through <see cref="DocxNotesPartScanner"/> until the note's byte range is known (or
/// the part ends). Word writes notes in reference order, so the early blocks' notes sit near the
/// start of the part and each lookup continues where the last stopped — the part is still inflated
/// once in total, never held. <see cref="Complete"/> scans the rest and yields the same
/// <see cref="DocxNotesPartIndex"/> a one-go build produces (same chunks, same checkpoints).
/// </summary>
internal sealed class DocxIncrementalNotesPart
{
    private readonly ZipEntryLocation _entry;
    private readonly DocxEntryInflationCursor _cursor;
    private readonly DocxNotesPartScanner _scanner = new();
    private readonly Dictionary<int, (long start, long end)> _rangeById = new();
    private int _notesRecorded;                      // scanner notes already copied into _rangeById
    private readonly WordIndexByteRing _recent = new(64 << 10, 512 << 10);   // the part bytes this scan inflated last

    /// <summary>Called for every note as soon as the scan has passed its end (id, byte range): its bytes are then still
    /// held (<see cref="ReadRecent"/>) unless the note is bigger than the bounded hold - <see cref="WordDocumentIndexing.IndexWithText"/>
    /// reads the note's text here, in the index pass.</summary>
    public Action<int, long, long>? NoteScanned { get; set; }

    /// <summary>Bytes [start, end) of the part if this scan still holds them (it inflated them last), else null.</summary>
    public byte[]? ReadRecent(long start, long end)
    {
        if (!_recent.Contains(start) || end > _recent.End) return null;
        var bytes = new byte[end - start];
        _recent.CopyFrom(start, bytes, 0, bytes.Length);
        return bytes;
    }

    public DocxIncrementalNotesPart(Stream package, ZipEntryLocation entry, long checkpointSpanBytes)
    {
        _entry = entry;
        _cursor = new DocxEntryInflationCursor(package, entry, checkpointSpanBytes, snapToSparseBoundaries: true);
    }

    public ZipEntryLocation Entry => _entry;
    public IReadOnlyList<DeflateCheckpoint> Checkpoints => _cursor.Checkpoints;
    public string RootOpenTag => _scanner.RootOpenTag;
    public long BytesInflated => _cursor.BytesInflated;

    /// <summary>The separator note's id, scanning on until it is met or a real note is (Word writes the separators first).</summary>
    public int? SeparatorNoteId()
    {
        while (_scanner.SeparatorNoteId is null && _scanner.NoteIds.Count == 0 && AdvanceOneChunk()) { }
        return _scanner.SeparatorNoteId;
    }

    public (long start, long end)? RangeOf(int noteId)
    {
        while (true)
        {
            if (_rangeById.TryGetValue(noteId, out (long, long) range)) return range;
            if (!AdvanceOneChunk()) return null;
        }
    }

    public DocxNotesPartIndex Complete()
    {
        while (AdvanceOneChunk()) { }
        return DocxRandomAccessIndexBuilder.CreateNotesPartIndex(_entry, _scanner, _cursor.Checkpoints);
    }

    private bool AdvanceOneChunk()
    {
        int read = _cursor.ReadNextChunk();
        if (read == 0) return false;
        _scanner.Feed(_cursor.Chunk, read);
        _recent.Retain(_cursor.BytesInflated - read, _cursor.Chunk, 0, read);
        for (; _notesRecorded < _scanner.NoteIds.Count; _notesRecorded++)
        {
            int id = _scanner.NoteIds[_notesRecorded];
            long start = _scanner.NoteStarts[_notesRecorded], end = _scanner.NoteEnds[_notesRecorded];
            if (NoteScanned is { } scanned) scanned(id, start, end);     // read as it is passed: no later lookup needs its range
            else _rangeById[id] = (start, end);
        }
        return true;
    }
}
