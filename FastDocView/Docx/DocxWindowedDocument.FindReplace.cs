using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The texts of blocks [from, from + <see cref="Texts"/>.Length) for a find that runs in the caller (the page searches with
/// VS Code's own matching, on JavaScript's regular expressions). <see cref="Texts"/>: each block's text as the edit offsets
/// count it (<see cref="DocxWindowedDocument.ParagraphText"/>: a paragraph's, or a table's cells'), null for a block without
/// text to edit. <see cref="Marks"/>: the spans of its note marks (<see cref="DocxParagraphFind.MarkPlaces"/>), null for none.
/// </summary>
public sealed record DocxFindTexts(string?[] Texts, int[]?[] Marks, int NextBlock, bool ReachedEnd);

/// <summary>[<paramref name="Offset"/> of <paramref name="Block"/>, <paramref name="EndOffset"/> of <paramref name="EndBlock"/>) becomes <paramref name="Text"/>; each '\n' in it starts a new paragraph.</summary>
public readonly record struct DocxTextChange(int Block, int Offset, int EndBlock, int EndOffset, string Text);

/// <summary>
/// Replace / Replace All: every change of <paramref name="Changes"/> (ascending, not overlapping, all from the edit's block to
/// <paramref name="EndBlock"/>), as the text was before any of them. One splice: one undo step, one journal record, one index
/// update; blocks without a change are left byte for byte.
/// </summary>
public sealed record DocxParagraphReplaceEach(int EndBlock, DocxTextChange[] Changes) : DocxParagraphEdit;

public sealed partial class DocxWindowedDocument
{
    /// <summary>A step of <see cref="FindTexts"/> reads no further once it holds this many characters.</summary>
    private const int FindTextsCharacters = 1_000_000;

    /// <summary>
    /// The texts of up to <paramref name="maxBlocks"/> blocks from <paramref name="fromBlock"/>. With <paramref name="containing"/> a block
    /// whose text has it nowhere (case aside) is null too: no match is there, so its text is not handed over.
    /// Read in batches, one lock and one raw read each (no index scan: <see cref="DocxBlockSpans"/> finds the blocks in the bytes, and
    /// leaves what it does not know to the index); the texts are taken outside the lock, on several cores.
    /// </summary>
    public DocxFindTexts FindTexts(int fromBlock, int maxBlocks, string? containing = null) => FindTexts(fromBlock, maxBlocks, containing, fromIndex: false);

    /// <param name="fromIndex">For tests: every block's place from the index, none from the raw bytes.</param>
    internal DocxFindTexts FindTexts(int fromBlock, int maxBlocks, string? containing, bool fromIndex)
    {
        var texts = new List<string?>();
        var marks = new List<int[]?>();
        int from = Math.Max(0, fromBlock), end, next = from;
        long characters = 0;
        bool reachedEnd;
        lock (_readLock) end = Math.Min(BlockCount, from + Math.Max(0, maxBlocks));
        while (next < end && characters < FindTextsCharacters)
        {
            int count = ReadFindBatch(next, end, fromIndex, out byte[] bytes, out List<(int blockIndex, int start, int length)> blocks, out WordDocumentBlockKind[] kinds);
            if (count == 0) break;
            var read = new (string? Text, int[]? Marks)[count];      // a block the reader passed over stays null
            int first = next;
            Parallel.For(0, kinds.Length, i =>
            {
                (string? Text, int[]? Marks) found = FindTextOf(kinds[i], bytes, blocks[i].start, blocks[i].length);
                if (containing is null || found.Text is null || found.Text.IndexOf(containing, StringComparison.OrdinalIgnoreCase) >= 0) read[blocks[i].blockIndex - first] = found;
            });
            foreach ((string? text, int[]? places) in read)
            {
                texts.Add(text);
                marks.Add(places);
                next++;
                if ((characters += text?.Length ?? 0) >= FindTextsCharacters) break;
            }
        }
        lock (_readLock) reachedEnd = next >= BlockCount;
        return new DocxFindTexts(texts.ToArray(), marks.ToArray(), reachedEnd ? -1 : next, reachedEnd);
    }

    /// <summary>The raw bytes of the next blocks up to <paramref name="end"/> (one lock, one read), where each block is in them, and their kinds; 0: none left.</summary>
    private int ReadFindBatch(int next, int end, bool fromIndex, out byte[] bytes, out List<(int blockIndex, int start, int length)> blocks, out WordDocumentBlockKind[] kinds)
    {
        bytes = [];
        blocks = null!;
        kinds = [];
        int count = 0;
        for (bool isRaw = !fromIndex; blocks is null; isRaw = false) lock (_readLock)
        {
            ThrowIfSavedOver();
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                int stop = Math.Min(Math.Min(end, BlockCount), next + SearchPieceBlocks);
                if (stop <= next) { blocks = []; break; }
                if (isRaw)
                {
                    if (_blocks is not DocxCompactBlockTable compact || _blockReader.Edits is { HasEdits: true }) continue;
                    stop = compact.LastKnownStart(next, stop);
                    long t0 = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
                    (byte[] buffer, int start, int length) = compact.ReadSearchBytes(next, stop, out _, out bool isEndExact);
                    long t1 = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
                    count = stop - next;
                    blocks = DocxBlockSpans.Find(buffer.AsSpan(start, length), next, count, isEndExact, out kinds)!;      // null: what the bytes do not tell, the loop asks the index
                    long t2 = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
                    if (blocks is not null) bytes = buffer.AsSpan(start, length).ToArray();      // the buffer is the next read's
                    if (FineTimings) { _findInflateTicks += t1 - t0; Interlocked.Add(ref _findSpansTicks, t2 - t1); _findCopyTicks += System.Diagnostics.Stopwatch.GetTimestamp() - t2; }
                    continue;
                }
                count = stop - next;
                (bytes, blocks) = _blockReader.ReadBlockBytes(next, count);
                kinds = new WordDocumentBlockKind[blocks.Count];
                for (int i = 0; i < kinds.Length; i++) kinds[i] = _blocks.BlockKindOf(blocks[i].blockIndex);
            }
            finally
            {
                (_blocks as DocxCompactBlockTable)?.ShrinkSearchBuffer();
                _releasableFile?.Release();
            }
        }
        return count;
    }

    /// <summary>
    /// The matches of <paramref name="find"/> from <paramref name="fromBlock"/> (its <paramref name="fromOffset"/>) to
    /// <paramref name="endOffset"/> of <paramref name="endBlock"/>: searched where the text is, only the places handed over. A step ends
    /// at <paramref name="limit"/> matches (at the end of the block that reached it), after <paramref name="milliseconds"/>, or after the
    /// batch under way when another request waits for the document (<see cref="IsWaitedFor"/>), so what the user does next never waits
    /// for a search of the whole document.
    /// </summary>
    public DocxPlainMatches FindPlain(DocxPlainFind find, int fromBlock, int fromOffset, int endBlock, int endOffset, int limit, int milliseconds)
        => FindPlain(find, fromBlock, fromOffset, endBlock, endOffset, limit, milliseconds, null, null, out _);

    /// <summary>
    /// A paragraph's new bytes, made while it was searched (<see cref="ReplacePlainLocked"/>). Only the new bytes are kept - they are the
    /// edit's own text, which the piece run takes over by reference - never the old ones (but <paramref name="Left"/>: the bytes as read of a
    /// block with matches that the build itself replaces, a match over several runs or a table), and the build does not read those again: it
    /// takes the premade bytes when the live body's tree is still at the version the find read (find and build run under the one edit
    /// lock) and the block's length in the tree is <paramref name="BeforeLength"/>. <paramref name="BeforeHash"/>: the old bytes' 64-bit
    /// hash, made and compared only under <see cref="VerifiesTreeBounds"/> (0 otherwise). <paramref name="Differs"/>: the new bytes are not
    /// the old ones (a block left as it was is neither touched nor listed). <paramref name="BeforeMayBeBlank"/>: what
    /// <see cref="DocxTextOnlyChanges.MayBeBlank"/> said of the old bytes, for the texts-only index update without them.
    /// </summary>
    private readonly record struct ReplacedBlock(ReadOnlyMemory<byte> After, int TextDelta, int BeforeLength, ulong BeforeHash, bool Differs, bool BeforeMayBeBlank, byte[]? Left = null);

    /// <summary>FNV-1a over the bytes: under <see cref="VerifiesTreeBounds"/>, the check that a premade block was made from the live bytes.</summary>
    private static ulong HashOf(ReadOnlySpan<byte> bytes)
    {
        ulong hash = 14695981039346656037UL;
        foreach (byte b in bytes) hash = (hash ^ b) * 1099511628211UL;
        return hash;
    }

    /// <param name="replace">Replace All's replacement (<see cref="ReplacePlainLocked"/>): each paragraph with matches is also replaced
    /// in the same parallel pass, from the bytes just read, into <paramref name="replaced"/> - VS Code's _largeReplaceAll makes the new
    /// text in the same pass over the text that finds the matches (one String.replace over the model's value); the bytes are not read
    /// a second time to make the new text. A paragraph the fast path does not take (a note mark, a table) is left to the edit.</param>
    /// <param name="readTicks">The time spent reading (Stopwatch ticks), counted by this call alone.</param>
    private DocxPlainMatches FindPlain(DocxPlainFind find, int fromBlock, int fromOffset, int endBlock, int endOffset, int limit, int milliseconds,
                                       DocxParagraphReplacePlain? replace, Dictionary<int, ReplacedBlock>? replaced, out long readTicks, KeptStretches? kept = null,
                                       PremadeArena? arena = null)
    {
        readTicks = 0;
        var places = new List<int>();
        int next = Math.Max(0, fromBlock), end;
        lock (_readLock) end = Math.Min(BlockCount, endBlock == int.MaxValue ? int.MaxValue : endBlock + 1);
        var watch = System.Diagnostics.Stopwatch.StartNew();
        int stoppedAt = 0;
        // block i of a batch searched (and, for Replace All, replaced), with one worker's own characters, writer and chunk
        void SearchBlock(int i, byte[] bytes, List<(int blockIndex, int start, int length)> blocks, WordDocumentBlockKind[] kinds, List<int>?[] found, ReplacedBlock?[]? made,
                         ref char[] chars, DocxParagraphText.Pieces? pieces, DocxByteWriter? writer, ref (byte[]? Bytes, int Used) chunk)
        {
            int block = blocks[i].blockIndex, from = block == fromBlock ? fromOffset : 0, to = block == endBlock ? endOffset : int.MaxValue;
            bool isRead = false;
            // a plain paragraph read into the thread's own characters, no string made (VS Code searches its buffer in place)
            if (kinds[i] == WordDocumentBlockKind.Paragraph && DocxParagraphText.TryReadChars(bytes, blocks[i].start, blocks[i].length, ref chars, out int length, pieces))
            {
                isRead = length >= 0;
                if (length >= 0) found[i] = find.StartsIn(chars.AsSpan(0, length), null, from, to);
            }
            else
            {
                (string? text, int[]? marks) = FindTextOf(kinds[i], bytes, blocks[i].start, blocks[i].length);
                if (text is not null) found[i] = find.StartsIn(text, marks, from, to);
            }
            if (writer is null || found[i] is not { Count: > 0 } starts) return;
            var here = new DocxTextChange[starts.Count];
            for (int k = 0; k < here.Length; k++) here[k] = new DocxTextChange(block, starts[k], block, starts[k] + replace!.Length, replace.Text);
            ReadOnlySpan<byte> before = bytes.AsSpan(blocks[i].start, blocks[i].length);
            if (!isRead || !DocxParagraphText.TryReplaceEach(before, chars, pieces!, here, writer, out int textDelta))
            {
                // left to the build, with the bytes read here: it does not inflate a stretch of the body for one block
                made![i] = new ReplacedBlock(default, 0, before.Length, VerifiesTreeBounds ? HashOf(before) : 0, false, false, before.ToArray());
                return;
            }
            ReadOnlySpan<byte> after = writer.Written();
            // what the build needs of the old bytes, found here: it does not read them again (VS Code findModel._regularReplaceAll
            // finds and replaces in one synchronous call on the one buffer); the hash only for the checks that verify it
            made![i] = new ReplacedBlock(arena is not null ? arena.Keep(ref chunk, after) : after.ToArray(), textDelta, before.Length, VerifiesTreeBounds ? HashOf(before) : 0,
                                         !after.SequenceEqual(before), DocxTextOnlyChanges.MayBeBlank(before));
        }
        // a searched batch's matches gathered in block order (on this thread); false: the limit is reached at stoppedAt
        bool Collect(byte[] bytes, List<(int blockIndex, int start, int length)> blocks, List<int>?[] found, ReplacedBlock?[]? made)
        {
            long collectStart = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
            for (int i = 0; i < found.Length; i++)
            {
                if (made?[i] is { } one) replaced![blocks[i].blockIndex] = one;
                if (found[i] is not { Count: > 0 } starts)
                {
                    kept?.Unmatched(blocks[i].blockIndex, bytes.AsSpan(blocks[i].start, blocks[i].length));
                    continue;
                }
                kept?.Matched();
                foreach (int start in starts) { places.Add(blocks[i].blockIndex); places.Add(start); }
                if (places.Count / 2 >= limit) { stoppedAt = blocks[i].blockIndex + 1 < end ? blocks[i].blockIndex + 1 : -1; return false; }
            }
            if (FineTimings) _findCollectTicks += System.Diagnostics.Stopwatch.GetTimestamp() - collectStart;
            return true;
        }
        if (replace is not null)
        {
            // Replace All (under the edit lock, no limit), as a pipeline: this thread inflates the next batches while each batch read is
            // searched whole - its blocks found, each searched and replaced - by one worker, and gathers them in block order. A batch keeps
            // its buffer until it is gathered, so at most ReplaceBatches of them are held, whatever the document's size
            int slots = Math.Max(2, Math.Min(ReplaceBatches, Environment.ProcessorCount));
            var free = new Stack<ReplaceSlot>(slots);
            for (int k = 0; k < slots; k++) free.Push(new ReplaceSlot());
            var searching = new Queue<ReplaceSlot>(slots);
            void SearchSlot(ReplaceSlot slot)
            {
                long t = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
                slot.Blocks = DocxBlockSpans.Find(slot.Bytes.AsSpan(0, slot.Length), slot.First, slot.Count, slot.IsEndExact, out slot.Kinds);
                if (FineTimings) Interlocked.Add(ref _findSpansTicks, System.Diagnostics.Stopwatch.GetTimestamp() - t);
                if (slot.Blocks is not null) SearchBlocksOf(slot, slot.Bytes);      // null: what the bytes do not tell, the index is asked (GatherOldest)
            }
            void SearchBlocksOf(ReplaceSlot slot, byte[] bytes)
            {
                slot.Found = new List<int>?[slot.Kinds.Length];
                slot.Made = new ReplacedBlock?[slot.Kinds.Length];
                for (int i = 0; i < slot.Kinds.Length; i++) SearchBlock(i, bytes, slot.Blocks!, slot.Kinds, slot.Found, slot.Made, ref slot.Chars, slot.Pieces, slot.Writer, ref slot.Chunk);
            }
            void GatherOldest()
            {
                long w = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
                ReplaceSlot slot = searching.Dequeue();
                free.Push(slot);
                slot.Search!.GetAwaiter().GetResult();
                if (FineTimings) _findWaitTicks += System.Diagnostics.Stopwatch.GetTimestamp() - w;
                byte[] bytes = slot.Bytes;
                if (slot.Blocks is null)
                {
                    ReadFindBatch(slot.First, slot.First + slot.Count, fromIndex: true, out bytes, out slot.Blocks, out slot.Kinds);
                    SearchBlocksOf(slot, bytes);
                }
                Collect(bytes, slot.Blocks, slot.Found, slot.Made);
            }
            // the file is held open for the whole find (one request, under the one lock), not opened and looked at again for each batch
            _releasableFile?.BeginHold();
            // the body is read once from the first block to the last: inflated ahead of this thread (DocxInflatedView)
            DocxInflatedView? inflated = InflatedBodyView();
            try
            {
                ThrowIfSourceChanged();
                inflated?.BeginReadAhead();
                while (next < end)
                {
                    if (free.Count == 0) GatherOldest();
                    ReplaceSlot slot = free.Pop();
                    long readStart = System.Diagnostics.Stopwatch.GetTimestamp();
                    slot.First = next;
                    slot.Count = ReadRawBatch(next, end, slot);
                    readTicks += System.Diagnostics.Stopwatch.GetTimestamp() - readStart;
                    if (slot.Count == 0) { free.Push(slot); break; }
                    next += slot.Count;
                    slot.Search = slot.Length < 0 ? Task.CompletedTask : Task.Run(() => SearchSlot(slot));
                    searching.Enqueue(slot);
                }
                while (searching.Count > 0) GatherOldest();
                ThrowIfSourceChanged();      // saved by another program meanwhile: the edit is not made from a mix of two files
            }
            finally
            {
                // a read that failed: the workers finish before the find's chunks and buffers are given back
                foreach (ReplaceSlot running in searching)
                {
                    try { running.Search!.Wait(); } catch (AggregateException) { }
                    free.Push(running);
                }
                foreach (ReplaceSlot slot in free)
                {
                    System.Buffers.ArrayPool<char>.Shared.Return(slot.Chars);
                    arena?.GiveBack(slot.Chunk);
                }
                inflated?.EndReadAhead();
                _releasableFile?.EndHold();
            }
            return new DocxPlainMatches(places.ToArray(), -1);
        }
        while (next < end)
        {
            long readStart = System.Diagnostics.Stopwatch.GetTimestamp();
            int count = ReadFindBatch(next, end, fromIndex: false, out byte[] bytes, out List<(int blockIndex, int start, int length)> blocks, out WordDocumentBlockKind[] kinds);
            readTicks += System.Diagnostics.Stopwatch.GetTimestamp() - readStart;
            if (count == 0) break;
            var found = new List<int>?[kinds.Length];
            Parallel.For(0, kinds.Length, () => System.Buffers.ArrayPool<char>.Shared.Rent(4096), (i, _, chars) =>
            {
                (byte[]? Bytes, int Used) none = default;
                SearchBlock(i, bytes, blocks, kinds, found, null, ref chars, null, null, ref none);
                return chars;
            }, chars => System.Buffers.ArrayPool<char>.Shared.Return(chars));
            next += count;
            if (!Collect(bytes, blocks, found, null)) return new DocxPlainMatches(places.ToArray(), stoppedAt);
            if (watch.ElapsedMilliseconds >= milliseconds || IsWaitedFor?.Invoke() == true) break;
        }
        return new DocxPlainMatches(places.ToArray(), next < end ? next : -1);
    }

    /// <summary>
    /// Whether another request waits for this document (<see cref="WordWindowedDocumentSet"/> sets it; null: not known). The find run again
    /// after a Replace All ends its step then: the blocks the reader looks at are drawn first, not after the step's whole time.
    /// </summary>
    internal Func<bool>? IsWaitedFor { get; set; }

    /// <summary>The batches Replace All holds at once, read or being searched (each about 0.75 MB of the body).</summary>
    private const int ReplaceBatches = 6;

    /// <summary>One batch of Replace All's find: its bytes, where its blocks are, what was found and made, and the worker's own buffers (kept from batch to batch).</summary>
    private sealed class ReplaceSlot
    {
        public byte[] Bytes = [];
        public int First, Count, Length;      // Length -1: not readable raw, the index is asked for it
        public bool IsEndExact;
        public Task? Search;
        public List<(int blockIndex, int start, int length)>? Blocks;
        public WordDocumentBlockKind[] Kinds = [];
        public List<int>?[] Found = [];
        public ReplacedBlock?[] Made = [];
        public readonly DocxByteWriter Writer = new();
        public readonly DocxParagraphText.Pieces Pieces = new();
        public char[] Chars = System.Buffers.ArrayPool<char>.Shared.Rent(4096);
        public (byte[]? Bytes, int Used) Chunk;
    }

    /// <summary>The raw bytes of the next blocks, up to a block start the index knows, into the slot's own buffer (under the edit lock); how many blocks, 0 at the end.</summary>
    private int ReadRawBatch(int next, int end, ReplaceSlot slot)
    {
        int stop = Math.Min(Math.Min(end, BlockCount), next + SearchPieceBlocks);
        slot.Blocks = null;
        slot.Length = -1;
        if (stop <= next) return 0;
        if (_blocks is not DocxCompactBlockTable compact || _blockReader.Edits is { HasEdits: true }) return stop - next;
        stop = compact.LastKnownStart(next, stop);
        long t0 = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
        (byte[] buffer, int start, int length) = compact.ReadSearchBytes(next, stop, out _, out slot.IsEndExact);
        long t1 = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
        if (slot.Bytes.Length < length) slot.Bytes = new byte[Math.Max(length, slot.Bytes.Length * 2)];
        buffer.AsSpan(start, length).CopyTo(slot.Bytes);      // the table's buffer is the next read's
        slot.Length = length;
        compact.ShrinkSearchBuffer();
        if (FineTimings) { _findInflateTicks += t1 - t0; _findCopyTicks += System.Diagnostics.Stopwatch.GetTimestamp() - t1; }
        return stop - next;
    }

    /// <summary>The inflated view the block table reads: the file's body, or the edited body's original text; null when the body is in memory or not deflated in the file itself.</summary>
    private DocxInflatedView? InflatedBodyView() =>
        (_blockReader.DocumentXmlView is DocxPieceTreeStream ? _live?.OriginalView : _blockReader.DocumentXmlView) as DocxInflatedView;

    private void ThrowIfSourceChanged()
    {
        ThrowIfSavedOver();
        if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
    }

    private DocxEditOutcome ReplacePlainLocked(DocxLiveBody live, int firstBlock, DocxParagraphReplacePlain edit)
    {
        if (firstBlock < 0 || edit.EndBlock >= BlockCount || edit.EndBlock < firstBlock) throw new ArgumentOutOfRangeException(nameof(edit), "The range is outside the document.");
        var replaced = new Dictionary<int, ReplacedBlock>();
        var kept = new KeptStretches();
        using var arena = new PremadeArena();
        _findInflateTicks = _findSpansTicks = _findCopyTicks = _findCollectTicks = _findWaitTicks = 0;
        GcMark gcBefore = FineTimings ? GcMark.Now() : default;
        // the find and the build below run under this one edit lock: no change comes between them, and the build checks the version it read
        long foundAt = live.Tree.Version;
        int[] places = FindPlain(edit.Find, firstBlock, edit.Offset, edit.EndBlock, edit.EndOffset, int.MaxValue, int.MaxValue, edit, replaced, out long readTicks, kept, arena).Places;
        _stages.Append(FormattableString.Invariant($"(read={readTicks * 1000.0 / System.Diagnostics.Stopwatch.Frequency:0.0} raw={_blockReader.Edits is not { HasEdits: true }}) "));
        if (FineTimings)
        {
            static double Ms(long ticks) => ticks * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
            _stages.Append(FormattableString.Invariant($"[find: inflate={Ms(_findInflateTicks):0.0} spans={Ms(_findSpansTicks):0.0} copy={Ms(_findCopyTicks):0.0} waitForWorkers={Ms(_findWaitTicks):0.0} collect={Ms(_findCollectTicks):0.0} {gcBefore.Since()}] "));
        }
        Stage("find");
        if (places.Length == 0) return new DocxEditOutcome(false);
        var changes = new DocxTextChange[places.Length / 2];
        for (int i = 0; i < changes.Length; i++) changes[i] = new DocxTextChange(places[2 * i], places[2 * i + 1], places[2 * i], places[2 * i + 1] + edit.Length, edit.Text);
        // the blocks before the first match are not in the edit: made and journaled from the first one to the last
        var each = new DocxParagraphReplaceEach(changes[changes.Length - 1].EndBlock, changes);
        return ReplaceEachLocked(live, changes[0].Block, each, replaced, foundAt, kept) with { JournalAs = each, JournalBlock = changes[0].Block };
    }

    private static (string? Text, int[]? Marks) FindTextOf(WordDocumentBlockKind kind, byte[] bytes, int start, int length)
    {
        if (kind is not (WordDocumentBlockKind.Paragraph or WordDocumentBlockKind.Table)) return (null, null);
        try
        {
            if (kind == WordDocumentBlockKind.Paragraph && DocxParagraphText.TryRead(bytes.AsSpan(start, length), out string? plain)) return (plain, null);
            string xml = Encoding.UTF8.GetString(bytes, start, length);
            if (kind == WordDocumentBlockKind.Paragraph)
                return (DocxParagraphEditor.Text(xml), DocxParagraphFind.MarkPlaces(xml) is { Length: > 0 } places ? places : null);
            DocxTableText table = DocxTableText.Read(xml);
            if (table.Paragraphs.Count == 0) return (null, null);
            string text = table.Text;
            var marks = new List<int>();
            if (xml.Contains("noteReference", StringComparison.Ordinal))
                foreach (DocxTableText.Paragraph paragraph in table.Paragraphs)
                    foreach (int place in DocxParagraphFind.MarkPlaces(table.XmlOf(paragraph))) marks.Add(paragraph.TextStart + place);
            return (text, marks.Count > 0 ? marks.ToArray() : null);
        }
        // text the editor does not model, or cannot read: not found, as it could not be replaced
        catch (Exception exception) when (exception is DocxEditRefusedException or InvalidDataException) { return (null, null); }
    }

    /// <summary>
    /// A stretch of unchanged blocks this long is taken over by reference, a shorter one copied with the changed blocks around it: a
    /// reference costs two pieces in the tree and in the undo step (some hundred bytes), a copy its bytes.
    /// </summary>
    private const int KeptByReferenceBytes = 1024;

    /// <summary>The find's stages for the timing log (<see cref="FineTimings"/>; under the edit lock, one Replace All at a time).</summary>
    private long _findInflateTicks, _findSpansTicks, _findCopyTicks, _findCollectTicks, _findWaitTicks;

    /// <summary>Garbage collections and their pause so far, for the timing log: a stage's time may be a collection's.</summary>
    private readonly record struct GcMark(int Gen0, int Gen1, int Gen2, double PauseMs)
    {
        public static GcMark Now() => new(GC.CollectionCount(0), GC.CollectionCount(1), GC.CollectionCount(2),
#if NETFRAMEWORK
                                          0);
#else
                                          GC.GetTotalPauseDuration().TotalMilliseconds);
#endif

        public string Since()
        {
            GcMark now = Now();
            return FormattableString.Invariant($"gc={now.Gen0 - Gen0}/{now.Gen1 - Gen1}/{now.Gen2 - Gen2} pause={now.PauseMs - PauseMs:0.0}");
        }
    }

    /// <summary>The edit-timing log is on (KH_EDIT_TIMINGS=1, as the host's): the build times each premade block's steps.</summary>
    private static readonly bool FineTimings = Environment.GetEnvironmentVariable("KH_EDIT_TIMINGS") == "1";

    /// <param name="premadeBlocks">Paragraphs already replaced while their matches were found (<see cref="FindPlain(DocxPlainFind, int, int, int, int, int, int, DocxParagraphReplacePlain?, Dictionary{int, ReplacedBlock}?, out long)"/>):
    /// taken as made only while the tree is at <paramref name="premadeVersion"/> (the version the find read) and the block's tree length is
    /// the one the find read; under <see cref="VerifiesTreeBounds"/> the live bytes are read again and their hash compared too.</param>
    /// <param name="premadeVersion">The live tree's <see cref="DocxPieceTree.Version"/> when the find read the premade blocks.</param>
    private DocxEditOutcome ReplaceEachLocked(DocxLiveBody live, int firstBlock, DocxParagraphReplaceEach edit, Dictionary<int, ReplacedBlock>? premadeBlocks = null, long premadeVersion = -1, KeptStretches? keptStretches = null)
    {
        // nothing changes the tree between the find and here (both under the one edit lock): another version means the find's match
        // offsets name other bytes - a bug, never quietly built from fresh reads that would look right
        if (premadeBlocks is not null && live.Tree.Version != premadeVersion)
            throw new InvalidOperationException($"Replace All: the body changed between the find (version {premadeVersion}) and the build (version {live.Tree.Version}).");
        DocxTextChange[] changes = edit.Changes;
        if (changes.Length == 0) return new DocxEditOutcome(false);
        if (firstBlock < 0 || edit.EndBlock >= BlockCount) throw new ArgumentOutOfRangeException(nameof(edit), "The changes are outside the document.");
        for (int i = 0; i < changes.Length; i++)
        {
            DocxTextChange change = changes[i], before = i > 0 ? changes[i - 1] : new DocxTextChange(firstBlock, 0, firstBlock, 0, "");
            if ((change.Block, change.Offset).CompareTo((before.EndBlock, before.EndOffset)) < 0
                || (change.EndBlock, change.EndOffset).CompareTo((change.Block, change.Offset)) < 0 || change.EndBlock > edit.EndBlock)
                throw new ArgumentException("The changes are not in order, or overlap.", nameof(edit));
        }
        GcMark buildGc = FineTimings ? GcMark.Now() : default;
        DocxPieceRunBuilder builder = live.NewRunBuilder();
        DocxPieceTree tree = live.Tree;
        long readTicks = 0, replaceTicks = 0, textsTicks = 0, keptTicks = 0, addTextTicks = 0, pieceAddTicks = 0, mark;
        byte[] BytesOf(int block) { long t = System.Diagnostics.Stopwatch.GetTimestamp(); long start = tree.BlockStartOffset(block); byte[] read = live.Read(start, tree.BlockEndOffset(block) - start); readTicks += System.Diagnostics.Stopwatch.GetTimestamp() - t; return read; }
        bool changed = false;
        int at = 0;
        var written = new DocxByteWriter();
        int blocksWithChanges = 0;
        for (int i = 0; i < changes.Length; i++) if (i == 0 || changes[i].Block != changes[i - 1].Block) blocksWithChanges++;
        var texts = new TextOnlyChangesFound(this, blocksWithChanges);
        // the blocks really changed, [first, last] pairs (the count kept: old and new numbers are the same); null once past the bound
        List<int>? changedRanges = new(Math.Min(2 * DocxEditOutcome.MaxChangedBlockRanges, 2 * blocksWithChanges));
        void Touched(int block)
        {
            if (changedRanges is null) return;
            if (changedRanges.Count > 0 && changedRanges[changedRanges.Count - 1] >= block - 1) { changedRanges[changedRanges.Count - 1] = Math.Max(changedRanges[changedRanges.Count - 1], block); return; }
            if (changedRanges.Count >= 2 * DocxEditOutcome.MaxChangedBlockRanges) { changedRanges = null; return; }
            changedRanges.Add(block);
            changedRanges.Add(block);
        }
        for (int block = firstBlock; block <= edit.EndBlock; block++)
        {
            if (at == changes.Length || changes[at].Block != block)
            {
                // blocks without a change, up to the next one: taken over by reference when they are worth a piece of their own
                int lastKept = at == changes.Length ? edit.EndBlock : changes[at].Block - 1;
                mark = System.Diagnostics.Stopwatch.GetTimestamp();
                long start = tree.BlockStartOffset(block), end = tree.BlockEndOffset(lastKept);
                if (block > firstBlock && end - start >= KeptByReferenceBytes) builder.AddExisting(start, end);
                else
                {
                    // the short stretch as the find read it, under this lock at this tree version (not read and inflated a second
                    // time; VS Code's _largeReplaceAll builds the new text from the one value it searched); else read once here,
                    // its blocks' starts told (not a read and a piece per block)
                    if (block > firstBlock && keptStretches?.Take(block) is { } read && read.Bytes.Length == end - start && read.Starts.Length == lastKept - block + 1
                        && (!VerifiesTreeBounds || KeptStretchIsLive(live, tree, block, start, read)))
                        builder.Add(read.Bytes, read.Starts);
                    else
                    {
                        var starts = new int[lastKept - block + 1];
                        for (int kept = block + 1; kept <= lastKept; kept++) starts[kept - block] = checked((int)(tree.BlockStartOffset(kept) - start));
                        builder.Add(live.Read(start, end - start), starts);
                    }
                }
                keptTicks += System.Diagnostics.Stopwatch.GetTimestamp() - mark;
                block = lastKept;
                continue;
            }
            // the changes of this block, and of every block they run on into
            int first = at, lastBlock = block;
            for (; at < changes.Length && changes[at].Block <= lastBlock; at++) lastBlock = Math.Max(lastBlock, changes[at].EndBlock);
            ReadOnlySpan<DocxTextChange> here = changes.AsSpan(first, at - first);
            mark = System.Diagnostics.Stopwatch.GetTimestamp();
            // a paragraph replaced while it was searched: find and build run under this one edit lock, on the live body the find read
            // (its block table reads the live body), so the bytes are the ones it was made from - taken without reading them again;
            // the block's length in the tree must be the length the find read (the block spans the find parsed are the tree's).
            // The find's raw read (ReadFindBatch, isRaw) reads the same bytes: it runs only without block overlays, and its table is the
            // live body's own - DocxBlockXmlReader.OverLiveBody (a DocxPieceTreeStream over live.Tree) after any edit, since every index
            // update swaps in a new reader (UseLiveIndexLocked); before the first edit the tree's one piece is the file view the table
            // reads (DocxOriginalBodyBuffer.OverView). A journal replay goes through the same edits. Under VerifiesTreeBounds the hash checks it.
            // The edit's first block too: its new bytes start with "<w:p" (DocxParagraphText.TryReplaceEach), no white space to trim before it.
            ReplacedBlock premade = default;
            bool isPremade = lastBlock == block && premadeBlocks is not null && premadeBlocks.TryGetValue(block, out premade)
                && tree.BlockEndOffset(block) - tree.BlockStartOffset(block) == premade.BeforeLength
                && (!VerifiesTreeBounds || HashOf(BytesOf(block)) == premade.BeforeHash
                    || PremadeNotLive(block));
            if (isPremade && premade.Left is null)
            {
                changed |= premade.Differs;
                if (premade.Differs)
                {
                    Touched(block);
                    long u = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
                    // a block the replacement left as it was is not listed (its undo would tell it as changed)
                    if (texts.IsTextsOnly) texts.AddTextOnly(block, premade.BeforeLength, premade.BeforeMayBeBlank, premade.After.Span, premade.TextDelta);
                    if (FineTimings) addTextTicks += System.Diagnostics.Stopwatch.GetTimestamp() - u;
                }
                long v = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
                builder.Add(premade.After.Span, OneBlock);
                if (FineTimings) pieceAddTicks += System.Diagnostics.Stopwatch.GetTimestamp() - v;
                textsTicks += System.Diagnostics.Stopwatch.GetTimestamp() - mark;
                continue;
            }
            byte[] bytes = isPremade ? premade.Left! : BytesOf(block);
            if (lastBlock == block && block > firstBlock && DocxParagraphText.TryReplaceEach(bytes, here, written, out int textDelta))
            {
                bool differs = !written.Written().SequenceEqual(bytes);
                changed |= differs;
                if (differs) Touched(block);
                long replaced = System.Diagnostics.Stopwatch.GetTimestamp();
                replaceTicks += replaced - mark;
                if (differs && texts.IsTextsOnly) texts.AddTextOnly(block, bytes, written.Written(), textDelta);
                builder.Add(written.Written(), OneBlock);
                textsTicks += System.Diagnostics.Stopwatch.GetTimestamp() - replaced;
                continue;
            }
            var held = new List<string> { Encoding.UTF8.GetString(bytes) };
            var heldBytes = new List<byte[]> { bytes };
            List<string> made;
            if (IsTableBlock(bytes))
            {
                if (lastBlock != block) throw new DocxEditRefusedException("A match running from a table into the text after it is not replaced.");
                try { made = [ReplaceInTable(held[0], here)]; }
                catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(block); }
            }
            else
            {
                if (!IsParagraphBlock(bytes)) throw new DocxEditRefusedException("Content that is not a paragraph lies in the range: it is not replaced.");
                for (int next = block + 1; next <= lastBlock; next++)
                {
                    byte[] more = BytesOf(next);
                    if (!IsParagraphBlock(more)) throw new DocxEditRefusedException("Content that is not a paragraph lies in the range: it is not replaced.");
                    held.Add(Encoding.UTF8.GetString(more));
                    heldBytes.Add(more);
                }
                try { made = ReplaceInParagraphs(held, here, block); }
                catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(block + Math.Max(0, exception.Paragraph)); }
            }
            changed |= !made.SequenceEqual(held, StringComparer.Ordinal);
            if (made.Count != held.Count) { texts.IsTextsOnly = false; changedRanges = null; }
            else for (int i = 0; i < made.Count; i++) if (!string.Equals(made[i], held[i], StringComparison.Ordinal)) Touched(block + i);
            for (int i = 0; i < made.Count; i++)
            {
                byte[] now = Encoding.UTF8.GetBytes(block == firstBlock && i == 0 ? DocxLiveBody.TrimLeadingBodyWhitespace(made[i]) : made[i]);
                if (texts.IsTextsOnly) texts.Add(block + i, heldBytes[i], now);
                builder.Add(now, OneBlock);
            }
            block = lastBlock;
        }
        double Ms(long ticks) => ticks * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
        _stages.Append(FormattableString.Invariant($"(read={Ms(readTicks):0.0} replace={Ms(replaceTicks):0.0} textsAndAdd={Ms(textsTicks):0.0} [premade: addTextOnly={Ms(addTextTicks):0.0} pieceAdd={Ms(pieceAddTicks):0.0}] kept={Ms(keptTicks):0.0} changes={changes.Length}{(FineTimings ? " " + buildGc.Since() : "")}) "));
        Stage("build");
        int[]? changedBlocks = changed ? changedRanges?.ToArray() : null;
        if (changed) SpliceRunLocked(live, firstBlock, edit.EndBlock, builder, texts.Found());
        if (changedBlocks is not null && live.CanUndo) live.MarkLastChangedBlocks(changedBlocks);
        return new DocxEditOutcome(changed, Replaced: changes.Length) { ChangedBlocks = changedBlocks };
    }

    /// <summary>
    /// The new bytes of the paragraphs Replace All makes while it searches, in pooled chunks (one being filled per worker, handed on
    /// between batches) instead of an array each: 52,879 small arrays that lived until the build were promoted and collected in full
    /// (run 50631850056: 2-3 full collections in the find). The build copies each into the edit's buffer; the chunks go back to the
    /// pool when the edit is made (<see cref="Dispose"/>), so nothing points into them after.
    /// </summary>
    private sealed class PremadeArena : IDisposable
    {
        private const int ChunkBytes = 1 << 20;
        private readonly System.Collections.Concurrent.ConcurrentBag<byte[]> _rented = [];
        private readonly System.Collections.Concurrent.ConcurrentStack<(byte[]? Bytes, int Used)> _partial = new();

        public (byte[]? Bytes, int Used) TakeChunk() => _partial.TryPop(out var chunk) ? chunk : default;

        public void GiveBack((byte[]? Bytes, int Used) chunk) { if (chunk.Bytes is not null) _partial.Push(chunk); }

        public ReadOnlyMemory<byte> Keep(ref (byte[]? Bytes, int Used) chunk, ReadOnlySpan<byte> bytes)
        {
            if (bytes.Length > ChunkBytes / 4) return bytes.ToArray();      // a very long paragraph: its own array
            if (chunk.Bytes is null || chunk.Used + bytes.Length > chunk.Bytes.Length)
            {
                chunk = (System.Buffers.ArrayPool<byte>.Shared.Rent(ChunkBytes), 0);
                _rented.Add(chunk.Bytes);
            }
            bytes.CopyTo(chunk.Bytes.AsSpan(chunk.Used));
            var kept = new ReadOnlyMemory<byte>(chunk.Bytes, chunk.Used, bytes.Length);
            chunk.Used += bytes.Length;
            return kept;
        }

        public void Dispose()
        {
            while (_rented.TryTake(out byte[]? bytes)) System.Buffers.ArrayPool<byte>.Shared.Return(bytes);
            _partial.Clear();
        }
    }

    /// <summary>Under <see cref="VerifiesTreeBounds"/>: a short stretch the find kept is the live bytes, its starts the tree's; else a bug.</summary>
    private static bool KeptStretchIsLive(DocxLiveBody live, DocxPieceTree tree, int block, long start, (byte[] Bytes, int[] Starts) read)
    {
        bool same = live.Read(start, read.Bytes.Length).AsSpan().SequenceEqual(read.Bytes);
        for (int k = 1; same && k < read.Starts.Length; k++) same = tree.BlockStartOffset(block + k) - start == read.Starts[k];
        if (!same) throw new InvalidOperationException($"Replace All: the stretch from block {block} the find kept is not the live body's.");
        return true;
    }

    /// <summary>
    /// The short stretches of blocks without a match between matched ones, as the find read them (Replace All), and spares the
    /// build reading (in a big document, inflating) them again. Each is one right-sized array (gathered in one reused scratch
    /// writer, at most <see cref="KeptByReferenceBytes"/>); the build copies it into the edit's buffer and drops it from here
    /// (<see cref="Take"/>), so this list shrinks as the edit's buffer grows: the peak is about one copy of the short stretches
    /// (the bytes the edit itself holds), plus the one stretch being copied. Longer stretches
    /// are not kept (the build takes those by reference), nor the stretch before the first match (not in the edit).
    /// </summary>
    private sealed class KeptStretches
    {
        private readonly Dictionary<int, (byte[] Bytes, int[] Starts)> _short = [];
        private readonly DocxByteWriter _bytes = new();
        private readonly List<int> _starts = [];
        private int _first = -1;
        private bool _tooLong, _matched;

        /// <summary>A block without a match, its bytes as read, in block order.</summary>
        public void Unmatched(int block, ReadOnlySpan<byte> bytes)
        {
            if (!_matched) return;      // before the first match: not in the edit
            if (_first < 0) { _first = block; _tooLong = false; _bytes.Clear(); _starts.Clear(); }
            if (_tooLong) return;
            if (_bytes.Length + bytes.Length >= KeptByReferenceBytes) { _tooLong = true; return; }
            _starts.Add(_bytes.Length);
            _bytes.Write(bytes);
        }

        /// <summary>A block with a match: the stretch before it ends.</summary>
        public void Matched()
        {
            if (_first >= 0 && !_tooLong) _short[_first] = (_bytes.Written().ToArray(), _starts.ToArray());
            _first = -1;
            _matched = true;
        }

        /// <summary>The stretch starting at <paramref name="block"/>, handed over and dropped from here.</summary>
        public (byte[] Bytes, int[] Starts)? Take(int block)
        {
            if (!_short.TryGetValue(block, out var stretch)) return null;
            _short.Remove(block);
            return stretch;
        }
    }

    /// <summary>Under <see cref="VerifiesTreeBounds"/>: a premade block whose live bytes differ from the ones the find replaced is a bug.</summary>
    private static bool PremadeNotLive(int block) =>
        throw new InvalidOperationException($"Replace All: block {block}'s live bytes are not the ones the find replaced.");

    /// <summary>Gathers <see cref="DocxTextOnlyChanges"/> block by block, while every changed block keeps all its facts but its text.</summary>
    /// <param name="capacity">How many blocks the edit changes at most (its distinct change blocks): the lists are made that size once,
    /// not grown by doubling (Replace All over 52,879 places: each doubling a large array, collected in full).</param>
    private sealed class TextOnlyChangesFound(DocxWindowedDocument document, int capacity = 0)
    {
        private int[] _blocks = new int[capacity], _bytes = new int[capacity], _texts = new int[capacity];
        private int _count;
        private readonly List<DocxTextOnlyChanges.HeadingChange> _headings = [];
        private readonly List<DocxTextOnlyChanges.PageChange> _pages = [];
        private readonly DocxBlockRecordTree? _records = document._index!.RecordsForEdit();
        /// <summary>The changed blocks come in ascending order: their headings and page breaks read by a cursor that moves forward.</summary>
        private DocxBlockRecordTree.HeadingsAndPagesCursor? _recordsAt;
        private bool _isTextsOnly = true;

        /// <summary>False: a block came, went or changed in more than its text; the index is brought up to date as after any other edit.</summary>
        public bool IsTextsOnly { get => _isTextsOnly && _records is not null; set => _isTextsOnly = value; }

        private DocxBodyBlockScanner Scanned(byte[] bytes) => document.ScanBlocksAlone(bytes, 0, bytes.Length)!;

        public void Add(int block, byte[] before, byte[] after)
        {
            if (before.AsSpan().SequenceEqual(after)) return;
            DocxBodyBlockScanner? scanned = null;
            if (!DocxTextOnlyChanges.OnlyTextsDiffer(before, after, out int textDelta))
            {
                // runs came or went (a match over several runs): the same facts all the same, when both scan alike
                DocxBodyBlockScanner was = Scanned(before);
                scanned = Scanned(after);
                if (!HaveSameFacts(was, scanned)) { IsTextsOnly = false; return; }
                textDelta = scanned.BlockTextLengths[0] - was.BlockTextLengths[0];
            }
            AddTextOnly(block, before, after, textDelta, scanned);
        }

        /// <summary>A block known to have changed in its text only (<paramref name="scanned"/>: its new bytes' scan, when one was made).</summary>
        public void AddTextOnly(int block, ReadOnlySpan<byte> before, ReadOnlySpan<byte> after, int textDelta, DocxBodyBlockScanner? scanned = null) =>
            AddTextOnly(block, before.Length, DocxTextOnlyChanges.MayBeBlank(before), after, textDelta, scanned);

        /// <summary><see cref="AddTextOnly(int, ReadOnlySpan{byte}, ReadOnlySpan{byte}, int, DocxBodyBlockScanner?)"/> with what it needs of the old bytes, found before.</summary>
        public void AddTextOnly(int block, int beforeLength, bool beforeMayBeBlank, ReadOnlySpan<byte> after, int textDelta, DocxBodyBlockScanner? scanned = null)
        {
            (string? heading, bool[] pages) = (_recordsAt ??= new DocxBlockRecordTree.HeadingsAndPagesCursor(_records!)).At(block);
            bool isHeading = heading is not null;
            if (isHeading || beforeMayBeBlank)
            {
                scanned ??= Scanned(after.ToArray());
                // a heading that lost all its text is not listed, one that got its first is: the list itself changes
                if (scanned.Headings.Count != (isHeading ? 1 : 0)) { IsTextsOnly = false; return; }
                if (isHeading && scanned.Headings[0].Text != heading) _headings.Add(new(block, heading!, scanned.Headings[0].Text));
            }
            if (pages.Length > 0)
            {
                scanned ??= Scanned(after.ToArray());
                if (scanned.PageAnchors.Count != pages.Length) { IsTextsOnly = false; return; }
                for (int i = 0; i < pages.Length; i++)
                    if (scanned.PageAnchors[i].IsAtBlockStart != pages[i]) _pages.Add(new(block, i, !pages[i]));
            }
            if (_count == _blocks.Length)
            {
                int size = Math.Max(16, 2 * _count);      // only past the capacity told (an edit whose blocks were not counted)
                Array.Resize(ref _blocks, size);
                Array.Resize(ref _bytes, size);
                Array.Resize(ref _texts, size);
            }
            _blocks[_count] = block;
            _bytes[_count] = after.Length - beforeLength;
            _texts[_count] = textDelta;
            _count++;
        }

        private static bool HaveSameFacts(DocxBodyBlockScanner a, DocxBodyBlockScanner b)
        {
            static string? StyleOf(DocxBodyBlockScanner scanner) => scanner.BlockStyleIds[0] is var style and >= 0 ? scanner.StyleIdTable[style] : null;
            static DocxListLabel? LabelOf(DocxBodyBlockScanner scanner) => scanner.BlockListLabelIds[0] is var label and >= 0 ? scanner.ListLabels[label] : null;
            return a.BlockStartOffsets.Count == 1 && b.BlockStartOffsets.Count == 1 && a.BlockStartOffsets[0] == b.BlockStartOffsets[0] && a.BlockKinds[0] == b.BlockKinds[0]
                   && !ReachesOtherBlocks(a) && !ReachesOtherBlocks(b) && StyleOf(a) == StyleOf(b) && Equals(LabelOf(a), LabelOf(b)) && a.LastListPlace == b.LastListPlace
                   && a.SectionLastBlocks.Count == 0 && b.SectionLastBlocks.Count == 0
                   && a.NoteReferences.SequenceEqual(b.NoteReferences) && a.BookmarkNames.SequenceEqual(b.BookmarkNames) && a.IndexEntries.SequenceEqual(b.IndexEntries)
                   && a.PageAnchors.Count == b.PageAnchors.Count;
        }

        public DocxTextOnlyChanges? Found() => IsTextsOnly
            ? new DocxTextOnlyChanges(Exact(_blocks), Exact(_bytes), Exact(_texts), _headings.ToArray(), _pages.ToArray()) : null;

        /// <summary>The array itself when it is exactly full (the usual case: every counted block changed), else its used part.</summary>
        private int[] Exact(int[] values) => values.Length == _count ? values : values.AsSpan(0, _count).ToArray();
    }

    /// <summary>A line end starts a new paragraph; U+2028 (a line break a match took with it, put back) stays a break inside one.</summary>
    private static string[] LinesOf(string text) => text.Replace("\r\n", "\n").Split('\n', '\r').Select(WithBreaks).ToArray();
    private static string WithBreaks(string text) => text.Replace('\u2028', '\n');

    /// <summary>The changes of one paragraph, their places counted from <paramref name="start"/>: one pass, then split at the line ends put in.</summary>
    private static List<string> ReplaceInParagraph(string xml, IReadOnlyList<DocxTextChange> changes, int start = 0)
    {
        var places = new (int, int, string)[changes.Count];
        var splits = new List<int>();
        int moved = -start;      // how far the text put in before has moved the next change
        for (int i = 0; i < places.Length; i++)
        {
            DocxTextChange change = changes[i];
            string[] lines = LinesOf(change.Text);
            for (int line = 0, at = change.Offset + moved; line < lines.Length - 1; line++) splits.Add(at += lines[line].Length);
            string text = lines.Length == 1 ? lines[0] : string.Concat(lines);
            places[i] = (change.Offset - start, change.EndOffset - start, text);
            moved += text.Length - (change.EndOffset - change.Offset);
        }
        string replaced = DocxParagraphEditor.ReplaceEach(xml, places);
        return splits.Count == 0 ? [replaced] : DocxParagraphEditor.SplitAtEach(replaced, splits);
    }

    /// <summary>From the last change to the first, so the places before hold; those of one paragraph together.</summary>
    private static List<string> ReplaceInParagraphs(List<string> paragraphs, ReadOnlySpan<DocxTextChange> changes, int firstBlock)
    {
        var made = new List<string>(paragraphs);
        for (int i = changes.Length - 1; i >= 0;)
        {
            DocxTextChange change = changes[i];
            int from = change.Block - firstBlock, count = change.EndBlock - change.Block + 1;
            if (count == 1)
            {
                int first = i;
                while (first > 0 && changes[first - 1].Block == change.Block && changes[first - 1].EndBlock == change.Block) first--;
                List<string> parts;
                try { parts = ReplaceInParagraph(made[from], changes.Slice(first, i - first + 1).ToArray()); }
                catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(change.Block); }
                made.RemoveAt(from);
                made.InsertRange(from, parts);
                i = first - 1;
                continue;
            }
            // Across paragraphs: the new text takes the place of the first paragraph's part (its formatting), then the rest goes and
            // the text is split at its line ends.
            int length = DocxParagraphEditor.Text(made[from]).Length;
            string[] lines = LinesOf(change.Text);
            string text = string.Concat(lines), joined;
            if (change.Offset < length)
            {
                made[from] = DocxParagraphEditor.ReplaceEach(made[from], [(change.Offset, length, text)]);
                joined = DocxParagraphEditor.ReplaceRange(made.GetRange(from, count), change.Offset + text.Length, change.EndOffset, [""])[0];
            }
            else
            {
                joined = DocxParagraphEditor.ReplaceRange(made.GetRange(from, count), change.Offset, change.EndOffset, [""])[0];
                if (text.Length > 0) joined = DocxParagraphEditor.ReplaceEach(joined, [(change.Offset, change.Offset, text)]);
            }
            var splits = new List<int>();
            for (int line = 0, at = change.Offset; line < lines.Length - 1; line++) splits.Add(at += lines[line].Length);
            made.RemoveRange(from, count);
            made.InsertRange(from, DocxParagraphEditor.SplitAtEach(joined, splits));
            i--;
        }
        return made;
    }

    private static string ReplaceInTable(string tableXml, ReadOnlySpan<DocxTextChange> changes)
    {
        // The changes inside one cell paragraph are made together, the table read once for them all; one over several paragraphs of a
        // cell is made on its own after those behind it (from the end, so the places before hold).
        for (int end = changes.Length; end > 0;)
        {
            DocxTableText table = DocxTableText.Read(tableXml);
            var byParagraph = new Dictionary<int, List<DocxTextChange>>();
            int at = end - 1;
            for (; at >= 0; at--)
            {
                int paragraph = table.ParagraphAt(changes[at].Offset);
                if (table.ParagraphAt(changes[at].EndOffset) != paragraph) break;
                if (!byParagraph.TryGetValue(paragraph, out List<DocxTextChange>? list)) byParagraph[paragraph] = list = [];
                list.Add(changes[at]);
            }
            if (byParagraph.Count > 0)
            {
                foreach (List<DocxTextChange> list in byParagraph.Values) list.Reverse();
                int index = 0;
                tableXml = DocxTableEditor.EditParagraphs(tableXml, 0, int.MaxValue, (xml, _, _, _) =>
                {
                    int paragraph = index++;
                    return byParagraph.TryGetValue(paragraph, out List<DocxTextChange>? list) ? string.Concat(ReplaceInParagraph(xml, list, table.Paragraphs[paragraph].TextStart)) : xml;
                });
            }
            if (at >= 0) tableXml = DocxTableEditor.ReplaceRange(tableXml, changes[at].Offset, changes[at].EndOffset, LinesOf(changes[at].Text));
            end = at;
        }
        return tableXml;
    }
}

public sealed partial class DocxEditJournal
{
    private static void WriteReplaceEach(BinaryWriter writer, DocxParagraphReplaceEach edit)
    {
        writer.Write(edit.EndBlock);
        writer.Write(edit.Changes.Length);
        string? before = null;
        foreach (DocxTextChange change in edit.Changes)
        {
            writer.Write(change.Block); writer.Write(change.Offset); writer.Write(change.EndBlock); writer.Write(change.EndOffset);
            bool isSame = change.Text == before;      // a plain Replace All: the one text written once
            writer.Write(isSame);
            if (!isSame) writer.Write(before = change.Text);
        }
    }

    private static DocxParagraphReplaceEach ReadReplaceEach(BinaryReader reader)
    {
        int endBlock = reader.ReadInt32();
        int count = reader.ReadInt32();
        if (count < 0 || count > MaxRecordLength) throw new InvalidDataException($"Bad change count {count}.");
        var changes = new DocxTextChange[count];
        string text = "";
        for (int i = 0; i < changes.Length; i++)
        {
            int block = reader.ReadInt32(), offset = reader.ReadInt32(), changeEnd = reader.ReadInt32(), endOffset = reader.ReadInt32();
            if (!reader.ReadBoolean()) text = reader.ReadString();
            changes[i] = new DocxTextChange(block, offset, changeEnd, endOffset, text);
        }
        return new DocxParagraphReplaceEach(endBlock, changes);
    }
}
