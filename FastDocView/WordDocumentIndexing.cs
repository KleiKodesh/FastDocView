namespace FastDocView;

/// <summary>
/// Opens a document for a host that indexes its text (a full-text index over many files): the FastDocView index is built and
/// the text handed over in the SAME pass, so the file is read once. Blocks are read through the search's own scan
/// (<see cref="IWordDocumentSearchScan"/>, the one text path of <see cref="WordDocumentText"/>) while the on-demand index
/// extends under it; notes through <see cref="WordDocumentText.ReadNotes"/>'s note text path once the index is complete.
/// </summary>
public static class WordDocumentIndexing
{
    private const int BlocksPerBatch = 250;     // with the scan's held bytes (docx and odt: up to 1 MB) a batch is read from memory
    private const int NotesPerBatch = 200;

    /// <summary>
    /// Counts the changes of this library after which a file no longer gives the blocks and texts it gave before. A host that keeps text
    /// or places by block number (a full-text index, a search's results) stores this number with them; with an older one stored, it
    /// reads again the files whose <see cref="TextVersionOf"/> is larger, and only those. Unlike an index's own format version it does
    /// not move when an index only holds more than before, which would send a host through every file for nothing.
    /// 1: the title of a table of contents or index in an OpenDocument file is a block. 2: the paragraphs and tables in a content control of a Word document's body are blocks of their own, between two empty ones for its ends.
    /// </summary>
    public const int TextVersion = 2;

    /// <summary>The last of those changes (<see cref="TextVersion"/>) for files named like this one; 0 = none.</summary>
    public static int TextVersionOf(string filePath) =>
        Path.GetExtension(filePath).ToLowerInvariant() switch
        {
            ".odt" or ".ott" or ".fodt" => 1,
            ".docx" or ".docm" or ".dotx" or ".dotm" => 2,
            _ => 0,
        };

    /// <summary>Harness: what the last run on this thread read after its pass - provisional blocks, notes captured in the pass, notes read after it.</summary>
    [ThreadStatic] internal static (int provisionalBlocks, int capturedNotes, int notesReadAfter, long passFileBytes, long rereadFileBytes, long rereadInflatedBytes, long structureFileBytes) LastRun;

    /// <summary>
    /// Opens <paramref name="filePath"/> with its index complete (kept as a sidecar when <paramref name="policy"/> says so -
    /// the same file and rules as <see cref="WordWindowedDocumentOpener.Open"/>), handing every non-empty block and note text to
    /// <paramref name="onText"/> in bounded batches: blocks in block order, then notes in <see cref="IWordWindowedDocument.NoteReferences"/>
    /// order. Text is final (<see cref="WordDocumentText.ToIndexLine"/>: one line, paragraph breaks as spaces). Blocks whose
    /// field text needs the finished index come once more at the end of the body, with their final text, read by random
    /// access (only those). A valid kept sidecar is reused: the blocks are then one plain sequential read.
    /// The caller disposes the returned document.
    /// </summary>
    public static IWordWindowedDocument IndexWithText(string filePath, WordIndexPolicy policy, Action<WordDocumentIndexTextBatch> onText,
                                                      CancellationToken cancellation = default)
    {
        var onDemand = new WordIndexPolicy
        {
            SidecarThresholdBytes = policy.SidecarThresholdBytes, ForcedMode = policy.ForcedMode, CacheDirectory = policy.CacheDirectory,
            IndexesOnDemand = true,
        };
        WordDocumentRereads.Start();
        IWordWindowedDocument document;
        try { document = WordWindowedDocumentOpener.Open(filePath, onDemand, progress: null, cancellation); }
        catch { WordDocumentRereads.Stop(); throw; }
        var noteCapture = document as IWordDocumentNoteTextScan;
        try
        {
            if (document is IWordDocumentFollowsIndexPass follows) follows.FollowsIndexPass = true;
            if (document is not IWordDocumentSearchScan scanner) throw new NotSupportedException($"No text reader for {document.GetType().Name}.");
            // notes the index pass reads while it scans their part, never read again. The capture runs under the document's read
            // lock (inside ScanBlocks / ScanAhead): it only buffers; the buffer goes to onText after the call returns, outside the lock
            // (bounded by the notes the call passed: .docx reads its notes parts in the call that completes the index)
            var capturedNotes = new WordDocumentIndexing.NoteSet();
            var noteEntries = new List<WordDocumentIndexTextEntry>();
            bool capturesNotes = noteCapture?.CaptureNotesDuringIndex((note, text, isProvisional) =>
            {
                if (isProvisional || !capturedNotes.Add(note)) return;     // read again after the pass / handed already (a rescan met it again)
                AddLine(noteEntries, WordDocumentIndexTextKind.Note, note, text);
            }) == true;
            void FlushNotes()
            {
                for (int at = 0; at < noteEntries.Count; at += NotesPerBatch)
                    onText(new WordDocumentIndexTextBatch(noteEntries.GetRange(at, Math.Min(NotesPerBatch, noteEntries.Count - at)).ToArray()));
                noteEntries.Clear();
            }
            var provisionalBlocks = new List<int>();
            try
            {
                for (int from = 0; ;)
                {
                    cancellation.ThrowIfCancellationRequested();
                    WordDocumentSearchMatcher matcher = WordDocumentSearchMatcher.ForTextCapture();
                    WordDocumentSearchBatch batch = scanner.ScanBlocks(matcher, from, BlocksPerBatch);
                    if (!batch.ReachedEnd && batch.NextBlock <= from)
                    {
                        // no progress (a reader that followed the pass let go of it): once more the usual way, else a clear error -
                        // never a quiet stop with blocks left out
                        FlushNotes();
                        matcher = WordDocumentSearchMatcher.ForTextCapture();
                        batch = scanner.ScanBlocks(matcher, from, BlocksPerBatch);
                        if (!batch.ReachedEnd && batch.NextBlock <= from)
                            throw new InvalidDataException($"{Path.GetFileName(filePath)}: the text read made no progress at block {from} (the document changed?).");
                    }
                    FlushNotes();
                    var entries = new List<WordDocumentIndexTextEntry>(batch.HitBlocks.Length);
                    int provisionalAt = 0;
                    for (int i = 0; i < batch.HitBlocks.Length; i++)
                    {
                        int block = batch.HitBlocks[i];
                        string text = matcher.CapturedText(batch.HitCounts[i]);
                        while (provisionalAt < batch.ProvisionalBlocks.Length && batch.ProvisionalBlocks[provisionalAt] < block) provisionalAt++;
                        if (provisionalAt < batch.ProvisionalBlocks.Length && batch.ProvisionalBlocks[provisionalAt] == block) continue;   // its final text comes after the pass
                        AddLine(entries, WordDocumentIndexTextKind.Block, block, text);
                    }
                    provisionalBlocks.AddRange(batch.ProvisionalBlocks);
                    if (entries.Count > 0) onText(new WordDocumentIndexTextBatch(entries));
                    if (batch.ReachedEnd) break;
                    from = batch.NextBlock;
                }
                while (!document.IsIndexComplete)
                {
                    cancellation.ThrowIfCancellationRequested();
                    document.ScanAhead(BlocksPerBatch);
                    FlushNotes();
                }
            }
            finally
            {
                if (capturesNotes) noteCapture!.CaptureNotesDuringIndex(null);
            }
            FlushNotes();
            // the blocks whose fields read the partial index: their final text, by random access (only those)
            for (int at = 0; at < provisionalBlocks.Count; at += BlocksPerBatch)
            {
                using WordDocumentRereads.Scope reread = WordDocumentRereads.Reread();
                cancellation.ThrowIfCancellationRequested();
                var entries = new List<WordDocumentIndexTextEntry>();
                for (int i = at; i < Math.Min(provisionalBlocks.Count, at + BlocksPerBatch); i++)
                    AddLine(entries, WordDocumentIndexTextKind.Block, provisionalBlocks[i], WordDocumentText.ReadBlockText(document, provisionalBlocks[i]));
                if (entries.Count > 0) onText(new WordDocumentIndexTextBatch(entries));
            }
            // the notes the pass did not hand over (all of them for a format that reads notes after the pass, a complete index,
            // or notes drawn over the partial index): read once now, in runs, in note order
            int noteCount = document.NoteReferences.Count;
            for (int first = 0; first < noteCount;)
            {
                cancellation.ThrowIfCancellationRequested();
                if (capturedNotes.Contains(first)) { first++; continue; }
                int end = first + 1;
                while (end < noteCount && end - first < NotesPerBatch && !capturedNotes.Contains(end)) end++;
                // notes the index pass of this open read are read a second time; otherwise (.doc, a kept index) this is their one read
                using (noteCapture?.NotesReadByIndexPass == true ? WordDocumentRereads.Reread() : WordDocumentRereads.Pass())   // else: their one read
                    foreach (WordDocumentEntryText note in WordDocumentText.ReadNoteTexts(document, first, end - first).Entries)
                        AddLine(noteEntries, WordDocumentIndexTextKind.Note, note.Index, note.Text);
                if (noteEntries.Count > 0) { onText(new WordDocumentIndexTextBatch(noteEntries.ToArray())); noteEntries.Clear(); }
                first = end;
            }
            // the pass's values served the reads after it too (provisional blocks, notes): released now
            if (document is IWordDocumentFollowsIndexPass followed) followed.FollowsIndexPass = false;
            (long passFile, long rereadFile, long rereadInflated, long structureFile) = WordDocumentRereads.Stop();
            LastRun = (provisionalBlocks.Count, capturedNotes.Count, noteCount - capturedNotes.Count, passFile, rereadFile, rereadInflated, structureFile);
            return document;
        }
        catch
        {
            WordDocumentRereads.Stop();
            if (document is IWordDocumentFollowsIndexPass following) following.FollowsIndexPass = false;
            document.Dispose();
            throw;
        }
    }

    /// <summary>The notes handed so far, one bit per note index (a set of ints held a hash entry per note).</summary>
    internal sealed class NoteSet
    {
        private ulong[] _bits = new ulong[4];
        public int Count { get; private set; }

        public bool Add(int note)
        {
            if (note >> 6 >= _bits.Length) Array.Resize(ref _bits, Math.Max(_bits.Length * 2, (note >> 6) + 1));
            ulong mask = 1UL << (note & 63);
            if ((_bits[note >> 6] & mask) != 0) return false;
            _bits[note >> 6] |= mask;
            Count++;
            return true;
        }

        public bool Contains(int note) => note >> 6 < _bits.Length && (_bits[note >> 6] & 1UL << (note & 63)) != 0;
    }

    private static void AddLine(List<WordDocumentIndexTextEntry> entries, WordDocumentIndexTextKind kind, int index, string text)
    {
        string line = WordDocumentText.ToIndexLine(text);
        if (line.Length > 0) entries.Add(new WordDocumentIndexTextEntry(kind, index, line));
    }
}

/// <summary>What a <see cref="WordDocumentIndexTextEntry"/> is: a body block (by block index) or a note (by note index).</summary>
public enum WordDocumentIndexTextKind { Block, Note }

/// <summary>One block's or note's final text for an index: one line, never empty.</summary>
public readonly record struct WordDocumentIndexTextEntry(WordDocumentIndexTextKind Kind, int Index, string Text);

/// <summary>A bounded batch of <see cref="WordDocumentIndexing.IndexWithText"/>'s text (at most 250 blocks or 200 notes).</summary>
public sealed record WordDocumentIndexTextBatch(IReadOnlyList<WordDocumentIndexTextEntry> Entries);

/// <summary>
/// A format's direct note text (no HTML render): the note's own content fed to the format's search scanner, with the label
/// the notes pane draws, so the text equals what <see cref="WordDocumentText.ReadNotes"/> reads from the rendered note
/// (IndexWithTextTest compares them note by note).
/// </summary>
internal interface IWordDocumentNoteTextScan
{
    /// <summary>Notes [fromNote, fromNote + maxNotes) of <see cref="IWordWindowedDocument.NoteReferences"/>, each fed to the matcher;
    /// the batch's hits / counts name each note's captured text, its provisional indexes the notes whose fields read the partial index.</summary>
    WordDocumentSearchBatch ScanNotes(WordDocumentSearchMatcher matcher, int fromNote, int maxNotes);

    /// <summary>
    /// While the index is still building: hands every note's text (note index, text, provisional) as the index pass reads its
    /// part, until the index completes - the notes are then never read again. False: the format does not (the index is complete
    /// already, or its notes are read after the pass with <see cref="ScanNotes"/>).
    /// </summary>
    bool CaptureNotesDuringIndex(Action<int, string, bool>? onNote);

    /// <summary>The notes were read already by the time they are read after the pass: inline .rtf / .odt notes (the block reads read
    /// them), .docx notes parts the index pass of this open scanned - reading them then is a re-read. False for a .doc (its notes
    /// subdocument is read by nothing else) and a .docx whose index came from a sidecar.</summary>
    bool NotesReadByIndexPass { get; }
}

/// <summary>
/// A format whose search batches can read through the index pass itself while it builds - only when the caller reads the whole
/// text in order (<see cref="WordDocumentIndexing.IndexWithText"/>): the pass then holds the batch's bytes, which a viewer's search
/// must not make it do.
/// </summary>
internal interface IWordDocumentFollowsIndexPass
{
    bool FollowsIndexPass { get; set; }
}

/// <summary>
/// What <see cref="WordDocumentIndexing.IndexWithText"/> reads, by kind, counted where the code reads it: the index pass's own reads of
/// a file it reads directly (<see cref="Pass"/>), known re-reads (<see cref="Reread"/>: provisional blocks and notes, notes read after
/// the pass that were read already, .rtf field blocks read again, text read back after an open that completed the index at once) and
/// structure (<see cref="Structure"/>: styles, settings, a .doc's FIB / tables / formatting pages - what is not the text). A harness
/// holds a run to "every byte read = pass + re-reads + structure": a read outside every scope shows.
/// <para>
/// Scopes nest: an inner scope's bytes go to its own kind and are taken out of the enclosing scope's, so an outer scope can never
/// hide a read of another kind. The byte sources are the process-wide counters of <see cref="WordDocumentFileStream"/> and
/// <see cref="SeekableDeflate.DeflateRandomAccessStream"/>: the counts are right only while nothing else reads on another thread
/// (the harness runs one file at a time and checks the sum). Counts only while an IndexWithText run is active on this thread.
/// </para>
/// </summary>
internal static class WordDocumentRereads
{
    internal enum Kind { Pass, Reread, Structure }

    [ThreadStatic] private static bool _isCounting;
    [ThreadStatic] private static long _passFile, _rereadFile, _rereadInflated, _structureFile;
    [ThreadStatic] private static List<(long file, long inflated)>? _innerBytes;   // per open scope: bytes its inner scopes counted

    /// <summary>A run begins: the counts and the scope stack start empty (a scope left open by an earlier, failed run is forgotten).</summary>
    public static void Start()
    {
        _isCounting = true;
        _passFile = _rereadFile = _rereadInflated = _structureFile = 0;
        (_innerBytes ??= new()).Clear();
    }

    public static (long passFileBytes, long rereadFileBytes, long rereadInflatedBytes, long structureFileBytes) Stop()
    {
        _isCounting = false;
        return (_passFile, _rereadFile, _rereadInflated, _structureFile);
    }

    /// <summary>The index pass reading the file itself (a format read directly: .rtf, .txt, .mht, .fodt, .doc).</summary>
    public static Scope Pass() => Open(Kind.Pass);

    /// <summary>A known re-read.</summary>
    public static Scope Reread() => Open(Kind.Reread);

    /// <summary>A read of what is not the text (styles, settings, binary tables).</summary>
    public static Scope Structure() => Open(Kind.Structure);

    private static Scope Open(Kind kind)
    {
        if (!_isCounting) return default;
        _innerBytes!.Add((0, 0));
        return new Scope(kind, _innerBytes.Count);
    }

    public struct Scope : IDisposable
    {
        private readonly Kind _kind;
        private readonly int _level;          // 0: not counting
        private readonly long _fileAtStart, _inflatedAtStart;

        public Scope(Kind kind, int level)
        {
            _kind = kind;
            _level = level;
            _fileAtStart = WordDocumentFileStream.ProcessBytesRead;
            _inflatedAtStart = SeekableDeflate.DeflateRandomAccessStream.ProcessBytesInflated;
        }

        public void Dispose()
        {
            if (_level == 0 || !_isCounting || _innerBytes is not { } stack || stack.Count != _level) return;   // closed already / out of order
            (long innerFile, long innerInflated) = stack[_level - 1];
            stack.RemoveAt(_level - 1);
            long file = WordDocumentFileStream.ProcessBytesRead - _fileAtStart;
            long inflated = SeekableDeflate.DeflateRandomAccessStream.ProcessBytesInflated - _inflatedAtStart;
            if (stack.Count > 0) stack[stack.Count - 1] = (stack[stack.Count - 1].file + file, stack[stack.Count - 1].inflated + inflated);   // the enclosing scope leaves these out
            file -= innerFile;
            inflated -= innerInflated;
            switch (_kind)
            {
                case Kind.Pass: _passFile += file; break;
                case Kind.Reread: _rereadFile += file; _rereadInflated += inflated; break;
                default: _structureFile += file; break;
            }
        }
    }
}
