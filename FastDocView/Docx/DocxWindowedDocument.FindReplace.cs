using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The texts of blocks [from, from + <see cref="Texts"/>.Length) for a find that runs in the caller (the page searches with
/// VS Code's own matching, on JavaScript's regular expressions). <see cref="Texts"/>: each block's text as the edit offsets
/// count it (<see cref="DocxWindowedDocument.ParagraphText"/>: a paragraph's, or a table's cells'), null for a block without
/// text to edit. <see cref="Marks"/>: the spans of its note marks (<see cref="DocxParagraphFind.MarkPlaces"/>), null for none.
/// <see cref="Edges"/>: which paragraphs' ends a match may go over (<see cref="DocxFindEdges"/>).
/// </summary>
public sealed record DocxFindTexts(string?[] Texts, int[]?[] Marks, DocxFindEdges[] Edges, int NextBlock, bool ReachedEnd);

/// <summary>[<paramref name="Offset"/> of <paramref name="Block"/>, <paramref name="EndOffset"/> of <paramref name="EndBlock"/>) becomes <paramref name="Text"/>; each '\n' in it starts a new paragraph.</summary>
public readonly record struct DocxTextChange(int Block, int Offset, int EndBlock, int EndOffset, string Text);

/// <summary>
/// Replace / Replace All: every change of <paramref name="Changes"/> (ascending, not overlapping, all from the edit's block to
/// <paramref name="EndBlock"/>), as the text was before any of them. One splice: one undo step, one journal record, one index
/// update; blocks without a change are left byte for byte.
/// </summary>
public sealed record DocxParagraphReplaceEach(int EndBlock, DocxTextChange[] Changes) : DocxParagraphEdit
{
    /// <summary><inheritdoc cref="DocxParagraphReplacePlain.Keep"/></summary>
    public int[]? Keep { get; init; }
}

public sealed partial class DocxWindowedDocument
{
    /// <summary>A step of <see cref="FindTexts"/> reads no further once it holds this many characters.</summary>
    private const int FindTextsCharacters = 1_000_000;

    /// <summary>
    /// The texts of up to <paramref name="maxBlocks"/> blocks from <paramref name="fromBlock"/>. With <paramref name="containing"/> a block
    /// whose text has it nowhere (case aside) and no soft hyphen, which a match may pass over, is null too: no match is there, so its text is not handed over.
    /// Read in batches, one lock and one raw read each (no index scan: <see cref="DocxBlockSpans"/> finds the blocks in the bytes, and
    /// leaves what it does not know to the index); the texts are taken outside the lock, on several cores.
    /// </summary>
    public DocxFindTexts FindTexts(int fromBlock, int maxBlocks, string? containing = null) => FindTexts(fromBlock, maxBlocks, containing, fromIndex: false);

    /// <param name="fromIndex">For tests: every block's place from the index, none from the raw bytes.</param>
    internal DocxFindTexts FindTexts(int fromBlock, int maxBlocks, string? containing, bool fromIndex)
    {
        var texts = new List<string?>();
        var marks = new List<int[]?>();
        var edges = new List<DocxFindEdges>();
        int from = Math.Max(0, fromBlock), end, next = from;
        long characters = 0;
        bool reachedEnd;
        lock (_readLock) end = Math.Min(BlockCount, from + Math.Max(0, maxBlocks));
        byte[] buffer = [];
        while (next < end && characters < FindTextsCharacters)
        {
            int count = ReadFindBatch(next, end, fromIndex, ref buffer, out List<(int blockIndex, int start, int length)> blocks, out WordDocumentBlockKind[] kinds);
            if (count == 0) break;
            var read = new DocxFindBlock[count];      // a block the reader passed over stays null
            int first = next;
            byte[] bytes = buffer;
            Parallel.For(0, kinds.Length, i =>
            {
                DocxFindBlock found = FindTextOf(kinds[i], bytes, blocks[i].start, blocks[i].length);
                bool isHeld = containing is null || found.Text is null || found.Text.IndexOf(containing, StringComparison.OrdinalIgnoreCase) >= 0 || found.Text.IndexOf('\u00AD') >= 0;
                read[blocks[i].blockIndex - first] = isHeld ? found : new DocxFindBlock(null, null, found.Edges);
            });
            foreach ((string? text, int[]? places, DocxFindEdges edge) in read)
            {
                texts.Add(text);
                marks.Add(places);
                edges.Add(edge);
                next++;
                if ((characters += text?.Length ?? 0) >= FindTextsCharacters) break;
            }
        }
        lock (_readLock) reachedEnd = next >= BlockCount;
        return new DocxFindTexts(texts.ToArray(), marks.ToArray(), edges.ToArray(), reachedEnd ? -1 : next, reachedEnd);
    }

    /// <summary>For tests: how many blocks a find asked the index about, their bytes not telling where they are.</summary>
    internal static int AskedOfIndexForTest;

    /// <summary>The raw bytes of the next blocks up to <paramref name="end"/> (one lock, one read), where each block is in them, and their kinds; 0: none left.</summary>
    /// <param name="bytes">The caller's buffer, written over when it is long enough: nobody may be reading the batch before in it.</param>
    private int ReadFindBatch(int next, int end, bool fromIndex, ref byte[] bytes, out List<(int blockIndex, int start, int length)> blocks, out WordDocumentBlockKind[] kinds)
    {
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
                    (byte[] buffer, int start, int length) = compact.ReadSearchBytes(next, stop, out _, out _);
                    long t1 = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
                    count = stop - next;
                    blocks = DocxBlockSpans.Find(buffer.AsSpan(start, length), next, count, compact.BlocksInSearchBytes(next, stop), out kinds)!;      // null: what the bytes do not tell, the loop asks the index
                    long t2 = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
                    if (blocks is not null)
                    {
                        if (bytes.Length < length) bytes = new byte[Math.Max(length, bytes.Length * 2)];
                        buffer.AsSpan(start, length).CopyTo(bytes);      // the table's buffer is the next read's
                    }
                    if (FineTimings) { _findInflateTicks += t1 - t0; Interlocked.Add(ref _findSpansTicks, t2 - t1); _findCopyTicks += System.Diagnostics.Stopwatch.GetTimestamp() - t2; }
                    continue;
                }
                count = stop - next;
                (bytes, blocks) = _blockReader.ReadBlockBytes(next, count);
                kinds = new WordDocumentBlockKind[blocks.Count];
                for (int i = 0; i < kinds.Length; i++) kinds[i] = _blocks.BlockKindOf(blocks[i].blockIndex);
                Interlocked.Add(ref AskedOfIndexForTest, count);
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
    /// at <paramref name="limit"/> matches (at the end of the block that reached it), after <paramref name="milliseconds"/>, or as soon as another
    /// request waits for the document (<see cref="IsWaitedFor"/>), so what the user does next never waits for a search of the whole document, nor for one
    /// match of an expression, which may take any time. The search a step ends in goes on without it (<see cref="HeldFind"/>), and the next step takes it up.
    /// </summary>
    /// <param name="with">Each match's new text is handed over too, when it is made from the match.</param>
    /// <param name="seesLines">For an expression: the text before the first place, and past the last, on their lines is seen (<see cref="DocxTextFind.Matches"/>).</param>
    /// <param name="finder">Who asks, step after step (one view's find): each has one search that goes on between its steps.</param>
    /// <param name="start">Of a step after the first, for an expression with a line end in it: where the first one began, as a match sees the paragraphs before it.</param>
    /// <returns><see cref="DocxPlainMatches.NextBlock"/> (and <see cref="DocxPlainMatches.NextOffset"/>): where the next step begins, the first block again when this one got no further.</returns>
    public DocxPlainMatches FindPlain(DocxTextFind find, int fromBlock, int fromOffset, int endBlock, int endOffset, int limit, int milliseconds,
                                      DocxReplaceText? with = null, bool seesLines = false, string finder = "", DocxFindStart? start = null)
        => find is DocxExpressionFind { Reach: not null } joined
            ? FindJoined(joined, start ?? new(fromBlock, seesLines ? 0 : fromOffset, false), fromBlock, fromOffset, endBlock, endOffset, limit, milliseconds, with, seesLines, finder)
            : FindPlain(find, fromBlock, fromOffset, endBlock, endOffset, limit, milliseconds, with, seesLines, null, default, out _, finder: finder);

    /// <summary>A find step's batch, once read, is searched for this long at least before the step's time ends it.</summary>
    private const int BatchMilliseconds = 50;
    /// <summary>While a batch is searched, how often it is asked whether the step is to end without it.</summary>
    private const int LookMilliseconds = 20;
    /// <summary>How long a search goes on for a next step that does not come.</summary>
    private const int HeldMilliseconds = 2000;

    /// <summary>What a find step is asked: <paramref name="What"/> to look for, in the text as it is now (<paramref name="Text"/>, <paramref name="Version"/>), from where to where.</summary>
    private readonly record struct AskedFind(string What, object Text, long Version, int EndBlock, int EndOffset, int Block, int Offset);

    /// <summary>A search that goes on between the steps of a find.</summary>
    private abstract class HeldSearch
    {
        /// <summary>The step that goes on with it; null: not held yet.</summary>
        public AskedFind? Next;
        /// <summary>When it was held last (Environment.TickCount), and what ends it then.</summary>
        public int HeldFrom;
        public Timer? Timer;
        private protected abstract void End();

        /// <summary>Not wanted any more: it ends at its look's end (<see cref="WaitFor"/>).</summary>
        public void Stop() { Timer?.Dispose(); End(); }
    }

    /// <summary>
    /// The batch a find step ended in, searched on by its own threads over bytes copied out of the document: the finder's next step takes it up when it asks for the
    /// same thing of the same text, so a slow match goes on however often the document is asked for something else meanwhile. Else it is stopped: something
    /// else is looked for, the text is another one, the document is closed, or nobody asked for <see cref="HeldMilliseconds"/>.
    /// </summary>
    private sealed class HeldFind(List<(int blockIndex, int start, int length)> blocks, int after) : HeldSearch
    {
        public Task Search = null!;
        public readonly CancellationTokenSource Left = new();
        public readonly List<(int blockIndex, int start, int length)> Blocks = blocks;
        public readonly DocxBlockMatches[] Found = new DocxBlockMatches[blocks.Count];
        public readonly bool[] IsSearched = new bool[blocks.Count];
        /// <summary>The block after the batch.</summary>
        public readonly int After = after;
        /// <summary>The batch's blocks told already.</summary>
        public int Told;
        private protected override void End() { Left.Cancel(); LeaveBehind(Search); }
    }
    private readonly Dictionary<string, HeldSearch> _heldFinds = new(StringComparer.Ordinal);

    private AskedFind Asked(string what, int block, int offset, int endBlock, int endOffset)
    {
        lock (_readLock)
        {
            ThrowIfSourceChanged();      // (a search that goes on reads nothing, so would not see it)
            return new(what, _live?.Tree ?? (object)_blocks, _live?.Tree.Version ?? _edits.Version, endBlock, endOffset, block, offset);
        }
    }
    /// <summary>
    /// One thread at a batch. Its characters are given back as they are then: a paragraph read may have taken a longer array for them, and a search that is stopped ends in an exception;
    /// the first array, back in the pool already, would go to two readers.
    /// </summary>
    private sealed class SearchWorker(CancellationToken left) : IDisposable
    {
        public char[] Chars = System.Buffers.ArrayPool<char>.Shared.Rent(4096);
        private readonly DocxSearchThreads.LowOnceStopped _low = new(left);
        public void Dispose() { _low.Dispose(); System.Buffers.ArrayPool<char>.Shared.Return(Chars); }
    }

    /// <summary>The finder's search that goes on, when it is the one asked for now; another one of its is stopped.</summary>
    private HeldSearch? TakeHeldFind(string finder, AskedFind asked)
    {
        lock (_heldFinds)
        {
            if (!_heldFinds.TryGetValue(finder, out HeldSearch? held)) return null;
            _heldFinds.Remove(finder);
            if (held.Next == asked) return held;
            held.Stop();
            return null;
        }
    }
    private void HoldFind(string finder, HeldSearch held, AskedFind next)
    {
        lock (_heldFinds)
        {
            held.Next = next;
            held.HeldFrom = Environment.TickCount;
            _heldFinds[finder] = held;
            held.Timer ??= new Timer(_ => EndHeldFind(finder, held));
            held.Timer.Change(HeldMilliseconds, Timeout.Infinite);
        }
    }
    /// <summary>Its time is up, unless it was taken up meanwhile: whoever takes it out of the list has it.</summary>
    private void EndHeldFind(string finder, HeldSearch held)
    {
        lock (_heldFinds)
        {
            if (!_heldFinds.TryGetValue(finder, out HeldSearch? now) || now != held || unchecked(Environment.TickCount - held.HeldFrom) < HeldMilliseconds / 2) return;
            _heldFinds.Remove(finder);
            held.Stop();
        }
    }
    internal int HeldFindsForTest { get { lock (_heldFinds) return _heldFinds.Count; } }
    /// <summary>The document is closed, or its text is about to be another one: nobody asks for these any more, and their threads let the edit go first (<see cref="DocxSearchThreads.LowOnceStopped"/>).</summary>
    private void EndHeldFinds()
    {
        lock (_heldFinds)
        {
            foreach (HeldSearch held in _heldFinds.Values) held.Stop();
            _heldFinds.Clear();
        }
    }

    /// <summary>
    /// Waits for work given to another thread, or no longer once a stop is asked (<see cref="OperationCanceledException"/>): .NET's engine cannot be stopped inside a match
    /// (<see cref="DocxExpressionFind"/>), so the thread is left to end by itself, at its look's end. What it holds is its own: bytes copied out of the document, its buffers.
    /// </summary>
    private static void WaitFor(Task work, CancellationToken stop)
    {
        try { Task.WaitAny([work], Timeout.Infinite, stop); }
        catch (OperationCanceledException) { LeaveBehind(work); throw; }
        work.GetAwaiter().GetResult();
    }

    /// <summary>Nobody waits for this work any more: how it ends, by its stop as a rule, is looked at here, so it is not told as an error nobody saw.</summary>
    private static void LeaveBehind(Task work) =>
        work.ContinueWith(ended => _ = ended.Exception, CancellationToken.None, TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default);

    /// <summary>
    /// A paragraph's new bytes, made while it was searched (<see cref="ReplacePlainLocked"/>): <paramref name="Length"/> bytes from
    /// <paramref name="Start"/> on in its batch's own buffer (<see cref="ReplaceSlot.New"/>), copied into the edit when the batch is gathered.
    /// The build does not read the old bytes again: find and build run under the one edit lock, and the block's length in the tree must be
    /// <paramref name="BeforeLength"/>. <paramref name="Left"/>: the bytes as read of a block with matches that the build itself replaces (a match over
    /// several runs, a table). <paramref name="BeforeHash"/>: the old bytes' 64-bit hash, made and compared only under
    /// <see cref="VerifiesTreeBounds"/> (0 otherwise). <paramref name="Differs"/>: the new bytes are not the old ones (a block left as it was
    /// is neither touched nor listed). <paramref name="BeforeMayBeBlank"/>: what <see cref="DocxTextOnlyChanges.MayBeBlank"/> said of the old
    /// bytes, for the texts-only index update without them. <paramref name="Here"/>: the block's changes; <paramref name="LastBlock"/>: they run on up to that block (-1: no); with <paramref name="TakesOthers"/> its new bytes are those of all of them: the others hold nothing and go.
    /// </summary>
    private readonly record struct ReplacedBlock(DocxTextChange[] Here, int BeforeLength, ulong BeforeHash, byte[]? Left = null, int LastBlock = -1,
                                                 int Start = 0, int Length = 0, int TextDelta = 0, bool Differs = false, bool BeforeMayBeBlank = false, bool TakesOthers = false, int GoneAt = 0);

    /// <summary>FNV-1a over the bytes: under <see cref="VerifiesTreeBounds"/>, the check that a premade block was made from the live bytes.</summary>
    private static ulong HashOf(ReadOnlySpan<byte> bytes)
    {
        ulong hash = 14695981039346656037UL;
        foreach (byte b in bytes) hash = (hash ^ b) * 1099511628211UL;
        return hash;
    }

    /// <param name="run">Replace All (<see cref="ReplacePlainLocked"/>), each match becoming <paramref name="with"/>: each paragraph with matches is also replaced
    /// by the worker that searches it, from the bytes just read, and each batch gathered goes into the run at once - VS Code's
    /// _largeReplaceAll makes the new text in the same pass over the text that finds the matches (one String.replace over the model's
    /// value). A block the fast path does not take (a match over several runs, a table) is replaced by the run.</param>
    /// <param name="given">With <paramref name="run"/>: the changes are known (<see cref="ReplaceEachLocked"/>), nothing is searched (no <paramref name="find"/>) or answered.</param>
    /// <param name="readTicks">With <paramref name="run"/>: the time spent reading (Stopwatch ticks).</param>
    private DocxPlainMatches FindPlain(DocxTextFind? find, int fromBlock, int fromOffset, int endBlock, int endOffset, int limit, int milliseconds,
                                       DocxReplaceText? with, bool seesLines, ReplaceRun? run, CancellationToken stop, out long readTicks, GivenChanges? given = null, string finder = "")
    {
        readTicks = 0;
        var places = new List<int>();
        List<int>? lengths = null;
        List<string>? texts = null;
        DocxPlainMatches Answer(int nextBlock) => new(places.ToArray(), nextBlock) { Lengths = lengths?.ToArray() ?? (find is { Length: < 0 } ? [] : null), Texts = texts?.ToArray() };
        int next = Math.Max(0, fromBlock), end;
        lock (_readLock) end = Math.Min(BlockCount, endBlock == int.MaxValue ? int.MaxValue : endBlock + 1);
        var watch = System.Diagnostics.Stopwatch.StartNew();
        int stoppedAt = 0;
        var search = new BlockSearch(find, with, given, run?.Again, fromBlock, fromOffset, endBlock, endOffset, seesLines);
        // a searched batch's matches gathered in block order (on this thread); false: the limit is reached at stoppedAt
        bool Collect(byte[] bytes, List<(int blockIndex, int start, int length)> blocks, DocxBlockMatches[] found, ReplaceSlot? slot, int from = 0)
        {
            long collectStart = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
            for (int i = from; i < found.Length; i++)
            {
                (int block, int start, int length) = blocks[i];
                if (run is not null)
                {
                    if (slot!.Made[i] is { } replaced) run.Matched(block, replaced, slot.New); else run.Unmatched(block, bytes.AsSpan(start, length));
                }
                if (found[i] is not { Count: > 0 } matches) continue;
                if (matches.Lengths is not null || lengths is not null)
                {
                    lengths ??= [.. Enumerable.Repeat(find!.Length, places.Count / 2)];
                    lengths.AddRange(matches.Lengths ?? Enumerable.Repeat(find!.Length, matches.Count));
                }
                foreach (int place in matches.Starts!) { places.Add(block); places.Add(place); }
                if (matches.Texts is not null) (texts ??= []).AddRange(matches.Texts);
                if (places.Count / 2 >= limit) { stoppedAt = block + 1 < end ? block + 1 : -1; return false; }
            }
            if (FineTimings) _findCollectTicks += System.Diagnostics.Stopwatch.GetTimestamp() - collectStart;
            return true;
        }
        if (run is not null)
        {
            // Replace All (under the edit lock, no limit), as a pipeline: this thread inflates the next batches while each batch read is
            // searched whole - its blocks found, each searched and replaced - by one worker, and gathers them in block order into the edit's new
            // pieces (ReplaceRun), in the time it would wait for the workers. A batch keeps its buffers until it is gathered, so at most
            // ReplaceBatches of them are held, whatever the document's size
            int slots = Math.Max(2, Math.Min(ReplaceBatches, Environment.ProcessorCount));
            var free = new Stack<ReplaceSlot>(slots);
            for (int k = 0; k < slots; k++) free.Push(new ReplaceSlot(new DocxDirectionCutter(run!.DirectionOf)));
            var searching = new Queue<ReplaceSlot>(slots);
            using var workers = CancellationTokenSource.CreateLinkedTokenSource(stop);      // stopped by a failure of the edit too
            void GatherOldest()
            {
                long w = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
                ReplaceSlot slot = searching.Peek();
                WaitFor(slot.Search!, stop);
                if (FineTimings) _findWaitTicks += System.Diagnostics.Stopwatch.GetTimestamp() - w;
                byte[] bytes = slot.Bytes;
                if (slot.Blocks is null)
                {
                    ReadFindBatch(slot.First, slot.First + slot.Count, fromIndex: true, ref bytes, out slot.Blocks, out slot.Kinds);
                    WaitFor(slot.Search = search.Blocks(slot, bytes, workers.Token), stop);
                }
                Collect(bytes, slot.Blocks, slot.Found, slot);
                free.Push(searching.Dequeue());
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
                    slot.Search = slot.Length < 0 ? Task.CompletedTask : search.Slot(slot, workers.Token);
                    searching.Enqueue(slot);
                }
                while (searching.Count > 0) GatherOldest();
                ThrowIfSourceChanged();      // saved by another program meanwhile: the edit is not made from a mix of two files
            }
            finally
            {
                // stopped, or a read or a replacement that failed: the workers left are not waited for, one may be at a match without an end; their buffers stay with them
                if (searching.Count > 0) workers.Cancel();
                foreach (ReplaceSlot running in searching)
                {
                    LeaveBehind(running.Search!);
                    if (running.Search!.IsCompleted) free.Push(running);
                }
                foreach (ReplaceSlot slot in free) System.Buffers.ArrayPool<char>.Shared.Return(slot.Chars);
                inflated?.EndReadAhead();
                _releasableFile?.EndHold();
            }
            return Answer(-1);
        }
        AskedFind asked = Asked($"{find!.Key}\n{with?.Key}\n{seesLines}", fromBlock, fromOffset, endBlock, endOffset);
        var batch = (HeldFind?)TakeHeldFind(finder, asked);
        byte[] buffer = [];      // of the batches read here: the next one is read when the one before is searched whole, else the step ends
        for (; batch is not null || next < end; batch = null)
        {
            batch ??= Begin();
            if (batch is null) break;
            // the blocks searched up to the first one that is not yet, and their matches
            int searched = batch.Told, matched = places.Count / 2;
            void CountSearched() { for (; searched < batch.Found.Length && Volatile.Read(ref batch.IsSearched[searched]); searched++) matched += batch.Found[searched].Count; }
            // one match may take any time: the step does not wait for it when enough are found before it, when its time is up, or when the document is asked for something else
            long began = watch.ElapsedMilliseconds;
            bool isLeft = false, isHeld = false;
            while (!isLeft && !isHeld && Task.WaitAny([batch.Search], LookMilliseconds) < 0)
            {
                CountSearched();
                isLeft = matched >= limit;
                isHeld = !isLeft && searched < batch.Found.Length && (watch.ElapsedMilliseconds - began >= Math.Max(milliseconds, BatchMilliseconds) || IsWaitedFor?.Invoke() == true);
            }
            if (isLeft) batch.Stop();
            if (!isLeft && !isHeld)
            {
                batch.Search.GetAwaiter().GetResult();
                CountSearched();
            }
            next = searched < batch.Found.Length ? batch.Blocks[searched].blockIndex : batch.After;
            int told = batch.Told;
            batch.Told = searched;
            DocxBlockMatches[] found = batch.Found.AsSpan(0, searched).ToArray();      // (a list of its own: the threads still at work write in the other)
            if (isHeld) HoldFind(finder, batch, asked with { Block = next, Offset = next == fromBlock ? fromOffset : 0 });
            if (!Collect([], batch.Blocks, found, null, told)) return Answer(stoppedAt);
            if (isLeft || isHeld || watch.ElapsedMilliseconds >= milliseconds || IsWaitedFor?.Invoke() == true) break;
        }
        return Answer(next < end ? next : -1);

        // the next batch read, and its search begun; null: nothing is left to read
        HeldFind? Begin()
        {
            int count = ReadFindBatch(next, end, fromIndex: false, ref buffer, out List<(int blockIndex, int start, int length)> blocks, out WordDocumentBlockKind[] kinds);
            if (count == 0) return null;
            byte[] bytes = buffer;
            var begun = new HeldFind(blocks, next + count);
            begun.Search = search.Batch(begun, bytes, kinds, Math.Max(milliseconds, BatchMilliseconds));
            return begun;
        }
    }

    /// <summary>A replaced block may hold a match of the find still or again (only ever set to true: by the search's workers, or by the run).</summary>
    private sealed class MatchAgain { public volatile bool IsSeen; }

    /// <summary>
    /// What the threads of a search do. They work without the document: one at a match without an end stays at it until its look is over, though the search was stopped and the document closed, and holds
    /// no more than its batch.
    /// </summary>
    private sealed class BlockSearch(DocxTextFind? find, DocxReplaceText? with, GivenChanges? given, MatchAgain? again, int fromBlock, int fromOffset, int endBlock, int endOffset, bool seesLines)
    {
        /// <summary>Block <paramref name="i"/> of a batch searched (and, for Replace All, replaced), with one worker's own characters, writer and chunk.</summary>
        public void Block(int i, byte[] bytes, List<(int blockIndex, int start, int length)> blocks, WordDocumentBlockKind[] kinds, DocxBlockMatches[] found, ReplacedBlock?[]? made,
                         ref char[] chars, CancellationToken cancel, ReplaceSlot? slot = null)
        {
            int block = blocks[i].blockIndex, from = block == fromBlock ? fromOffset : 0, to = block == endBlock ? endOffset : int.MaxValue;
            cancel.ThrowIfCancellationRequested();
            bool isRead = false;
            ReadOnlySpan<char> blockText = default;
            DocxTextChange[] here;
            ReadOnlySpan<byte> before = bytes.AsSpan(blocks[i].start, blocks[i].length);
            if (given is not null)
            {
                if ((here = given.At(block, out int lastBlock)).Length == 0) return;
                if (lastBlock > block) { made![i] = new ReplacedBlock(here, before.Length, VerifiesTreeBounds ? HashOf(before) : 0, LastBlock: lastBlock); return; }
                isRead = kinds[i] == WordDocumentBlockKind.Paragraph && DocxParagraphText.TryReadChars(bytes, blocks[i].start, blocks[i].length, ref chars, out int read, out _, slot!.Pieces) && read >= 0;
                Make(slot!);
                return;
            }
            // (its page and column breaks do not matter: what is looked for here stays inside a line, FindJoined does the rest)
            // a plain paragraph read into the thread's own characters, no string made (VS Code searches its buffer in place)
            if (kinds[i] == WordDocumentBlockKind.Paragraph && DocxParagraphText.TryReadChars(bytes, blocks[i].start, blocks[i].length, ref chars, out int length, out _, slot?.Pieces))
            {
                isRead = length >= 0;
                blockText = chars.AsSpan(0, Math.Max(0, length));
                if (isRead) found[i] = find!.Matches(blockText, null, from, to, seesLines, with, cancel);
            }
            else
            {
                (string? text, int[]? marks, _) = FindTextOf(kinds[i], bytes, blocks[i].start, blocks[i].length);
                if (text is not null) found[i] = find!.Matches(text.AsSpan(), marks, from, to, seesLines, with, cancel);
            }
            if (slot is null || found[i] is not { Count: > 0 } matches) return;
            here = ChangesAt(block, matches, find!, with!);
            // the new text searched here, by the worker that has it: the document is not searched again after the edit (one match is enough to know).
            // A block with marks or cells: the run searches it when it is made (ReplaceRun.Replace)
            if (isRead && !again!.IsSeen && find!.Matches(TextWith(blockText, here, ref slot.NewChars), null, 0, int.MaxValue, false, null, cancel).Count > 0) again.IsSeen = true;
            Make(slot);

            void Make(ReplaceSlot slot) => made![i] = Replaced(blocks[i].blockIndex, bytes.AsSpan(blocks[i].start, blocks[i].length), here, isRead, slot);
        }

        /// <summary>A batch of Replace All, its blocks found (<see cref="ReplaceSlot.Blocks"/> null: what the bytes do not tell, the index is asked, and then <see cref="Blocks"/>).</summary>
        public Task Slot(ReplaceSlot slot, CancellationToken stop) => DocxSearchThreads.Run(() =>
        {
            using var low = new DocxSearchThreads.LowOnceStopped(stop);
            slot.Blocks = DocxBlockSpans.Find(slot.Bytes.AsSpan(0, slot.Length), slot.First, slot.Count, slot.InBytes, out slot.Kinds);
            if (slot.Blocks is not null) BlocksOf(slot, slot.Bytes, stop);
        });
        public Task Blocks(ReplaceSlot slot, byte[] bytes, CancellationToken stop) => DocxSearchThreads.Run(() =>
        {
            using var low = new DocxSearchThreads.LowOnceStopped(stop);
            BlocksOf(slot, bytes, stop);
        });
        private void BlocksOf(ReplaceSlot slot, byte[] bytes, CancellationToken stop)
        {
            slot.Found = new DocxBlockMatches[slot.Kinds.Length];
            slot.Made = new ReplacedBlock?[slot.Kinds.Length];
            slot.New.Clear();
            for (int i = 0; i < slot.Kinds.Length; i++) Block(i, bytes, slot.Blocks!, slot.Kinds, slot.Found, slot.Made, ref slot.Chars, stop, slot);
        }

        /// <summary>The batch of a find step.</summary>
        public Task Batch(HeldFind batch, byte[] bytes, WordDocumentBlockKind[] kinds, int milliseconds)
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            CancellationToken left = batch.Left.Token;
            return DocxSearchThreads.Run(() => Parallel.For(0, kinds.Length, DocxSearchThreads.Loop, () => new SearchWorker(left), (i, loop, worker) =>
            {
                // a slow expression: the batch ends after a step's time, the blocks before that are searched all the same (Break)
                if (i > 0 && watch.ElapsedMilliseconds >= milliseconds) { loop.Break(); return worker; }
                Block(i, bytes, batch.Blocks, kinds, batch.Found, null, ref worker.Chars, left);
                Volatile.Write(ref batch.IsSearched[i], true);
                return worker;
            }, worker => worker.Dispose()));
        }

        /// <summary>Whether a replaced block's text holds a match again.</summary>
        public static Task Again(DocxTextFind find, string text, int[]? marks, MatchAgain again, CancellationToken stop) => DocxSearchThreads.Run(() =>
        {
            using var low = new DocxSearchThreads.LowOnceStopped(stop);
            if (find.Matches(text.AsSpan(), marks, 0, int.MaxValue, false, null, stop).Count > 0) again.IsSeen = true;
        });
    }

    /// <summary>
    /// Whether another request waits for this document (<see cref="WordWindowedDocumentSet"/> sets it; null: not known). The find run again
    /// after a Replace All ends its step then: the blocks the reader looks at are drawn first, not after the step's whole time.
    /// </summary>
    internal Func<bool>? IsWaitedFor { get; set; }

    /// <summary>The batches Replace All holds at once, read or being searched (each about 0.75 MB of the body).</summary>
    private const int ReplaceBatches = 6;

    /// <summary>One batch of Replace All's find: its bytes, where its blocks are, what was found and made, and the worker's own buffers (kept from batch to batch).</summary>
    private class ReplaceSlot(DocxDirectionCutter cutter)
    {
        public DocxDirectionCutter Cutter { get; } = cutter;
        public byte[] Bytes = [];
        public int First, Count, Length;      // Length -1: not readable raw, the index is asked for it
        public int InBytes;
        public Task? Search;
        public List<(int blockIndex, int start, int length)>? Blocks;
        public WordDocumentBlockKind[] Kinds = [];
        public DocxBlockMatches[] Found = [];
        public ReplacedBlock?[] Made = [];
        public readonly DocxByteWriter Writer = new();
        public readonly DocxParagraphText.Pieces Pieces = new();
        public char[] Chars = System.Buffers.ArrayPool<char>.Shared.Rent(4096);
        /// <summary>The new text of the block just replaced (<see cref="TextWith"/>).</summary>
        public char[] NewChars = [];
        /// <summary>The new bytes of the batch's replaced paragraphs, one after the other (<see cref="ReplacedBlock"/>).</summary>
        public readonly DocxByteWriter New = new();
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
        (byte[] buffer, int start, int length) = compact.ReadSearchBytes(next, stop, out _, out _);
        slot.InBytes = compact.BlocksInSearchBytes(next, stop);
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
        try { return FindAndReplaceLocked(live, firstBlock, edit); }
        catch (OperationCanceledException) when (edit.Stop.IsCancellationRequested) { throw new DocxEditRefusedException("The Replace All was stopped.", DocxEditRefusal.Stopped); }
    }

    private DocxEditOutcome FindAndReplaceLocked(DocxLiveBody live, int firstBlock, DocxParagraphReplacePlain edit)
    {
        if (firstBlock < 0 || edit.EndBlock >= BlockCount || edit.EndBlock < firstBlock) throw new ArgumentOutOfRangeException(nameof(edit), "The range is outside the document.");
        _findInflateTicks = _findSpansTicks = _findCopyTicks = _findCollectTicks = _findWaitTicks = 0;
        GcMark gcBefore = FineTimings ? GcMark.Now() : default;
        if (edit.Find is DocxExpressionFind { Reach: not null } joined) return ReplaceJoinedLocked(live, joined, firstBlock, edit);
        // found and built in one pass under this one edit lock: nothing in the document changes before the splice at its end
        var run = new ReplaceRun(this, live) { Find = edit.Find, Stop = edit.Stop };
        DocxPlainMatches found = FindPlain(edit.Find, firstBlock, edit.Offset, edit.EndBlock, edit.EndOffset, int.MaxValue, int.MaxValue, edit.With, false, run, edit.Stop, out long readTicks);
        int[] places = found.Places;
        _stages.Append(FormattableString.Invariant($"(read={readTicks * 1000.0 / System.Diagnostics.Stopwatch.Frequency:0.0} raw={_blockReader.Edits is not { HasEdits: true }}) "));
        if (FineTimings)
        {
            static double Ms(long ticks) => ticks * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
            _stages.Append(FormattableString.Invariant($"[find: inflate={Ms(_findInflateTicks):0.0} spans={Ms(_findSpansTicks):0.0} copy={Ms(_findCopyTicks):0.0} waitForWorkers={Ms(_findWaitTicks):0.0} collect={Ms(_findCollectTicks):0.0} {gcBefore.Since()}] "));
        }
        Stage("find");
        edit.Stop.ThrowIfCancellationRequested();      // from here on it is made
        if (places.Length == 0) return new DocxEditOutcome(false) { Kept = edit.Keep };
        var changes = new DocxTextChange[places.Length / 2];
        for (int i = 0; i < changes.Length; i++) changes[i] = new DocxTextChange(places[2 * i], places[2 * i + 1], places[2 * i], places[2 * i + 1] + (found.Lengths?[i] ?? edit.Find.Length), found.Texts?[i] ?? edit.With.Fixed!);
        // the blocks before the first match are not in the edit: made and journaled from the first one to the last
        var each = new DocxParagraphReplaceEach(changes[changes.Length - 1].EndBlock, changes);
        run.KeepUpTo(each.EndBlock + 1);      // (the last ones left out)
        int[]? kept = KeptPlaces(edit.Keep, changes, run.LeftOutChanges, run.InText, run.Gone);
        return run.Splice(each) with { Kept = kept, JournalAs = each, JournalBlock = changes[0].Block, HasNoMatchLeft = !run.MayMatchAgain && run.LeftOut == 0 };
    }

    /// <summary>
    /// The places once the changes are made (before the splice: the blocks are asked for as they were), as VS Code's _largeReplaceAll keeps the selection by the matches before it
    /// (replaceCommand.ts ReplaceCommandThatPreservesSelection, a tracked selection), the ones left out moving nothing. A cost by the changes up to the place.
    /// </summary>
    /// <param name="inText">The texts, as they were, of the content controls that are ones in a paragraph's text now (<see cref="ReplaceOverControls"/>): no text of the document's any more, a place in one is where it stands.</param>
    /// <param name="gone">The blocks that are none any more besides those the changes run over, in order: the ends of these controls, and markup beside them.</param>
    private int[]? KeptPlaces(int[]? places, IReadOnlyList<DocxTextChange> changes, HashSet<(int Block, int Offset)> leftOut, List<(int Block, int From, int To)> inText, List<int>? gone = null)
    {
        if (places is null) return null;
        // counted without the ends of content controls, which stay between two paragraphs that a line end parts, and go only with their control
        int EndsBefore(int block) => _index?.ControlEdgesBefore(block) ?? 0;
        int EndsLeft(int block) => EndsBefore(block) - (gone is null || gone.Count == 0 ? 0 : ~gone.BinarySearch(block, Comparer<int>.Create((one, place) => one < place ? -1 : 1)));
        // (in order, none over another) of each: how much of its block's text is in those before it
        var before = new int[inText.Count];
        for (int i = 1; i < before.Length; i++) before[i] = inText[i].Block == inText[i - 1].Block ? before[i - 1] + inText[i - 1].To - inText[i - 1].From : 0;
        // the last one that begins at a place of a block or before it; -1: none
        int ControlAt(int block, int offset)
        {
            int low = 0;
            for (int high = inText.Count; low < high;) { int middle = (low + high) / 2; if ((inText[middle].Block, inText[middle].From).CompareTo((block, offset)) <= 0) low = middle + 1; else high = middle; }
            return low > 0 && inText[low - 1].Block == block ? low - 1 : -1;
        }
        // the length of a block's text up to a place, and between two, without theirs
        int UpTo(int block, int offset) => ControlAt(block, offset) is >= 0 and int i ? offset - before[i] - (Math.Min(offset, inText[i].To) - inText[i].From) : offset;
        int Length(int block, int from, int to) => inText.Count == 0 ? to - from : UpTo(block, to) - UpTo(block, from);
        var kept = new int[places.Length];
        for (int i = 0; i < places.Length; i += 2)
        {
            (int Block, int Offset) place = (places[i], places[i + 1]);
            // the end of the last change passed: where it was, and where it is now
            (int Block, int Offset) old = (0, 0), now = (0, 0);
            int oldOwn = 0;      // its block counted so
            (int Block, int Offset) Moved((int Block, int Offset) from) =>
                from.Block == old.Block ? (now.Block, now.Offset + Length(from.Block, old.Offset, from.Offset)) : (from.Block - EndsBefore(from.Block) + now.Block - oldOwn, Length(from.Block, 0, from.Offset));
            bool isInside = false;
            int beside = place.Block;      // the block it stands behind the same ends as
            foreach (DocxTextChange change in changes)
            {
                int order = (change.Block, change.Offset).CompareTo(place);
                if (order > 0 || (order == 0 && (change.Offset, change.Block) != (change.EndOffset, change.EndBlock))) break;
                if (leftOut.Contains((change.Block, change.Offset))) continue;
                now = Moved((change.Block, change.Offset));
                int lines = 0, last = 0;
                for (int at = 0; at < change.Text.Length; at++)
                {
                    if (change.Text[at] is not ('\n' or '\r')) continue;
                    if (change.Text[at] == '\r' && at + 1 < change.Text.Length && change.Text[at + 1] == '\n') at++;
                    lines++;
                    last = at + 1;
                }
                // a line end put in a table's cell makes no new block
                bool isParagraph = _blocks.BlockKindOf(change.Block) == WordDocumentBlockKind.Paragraph;
                // but in a content control that is in the text now, none in the document's
                bool isInText = inText.Count > 0 && ControlAt(change.Block, change.Offset) is >= 0 and int control
                    && (change.Offset < inText[control].To || (change.Offset == inText[control].To && change.EndBlock == change.Block && change.EndOffset == change.Offset));
                now = lines == 0 || (!isParagraph && change.EndBlock == change.Block) ? (now.Block, now.Offset + (isInText ? 0 : change.Text.Length)) : (now.Block + (isParagraph ? lines : 1), change.Text.Length - last);
                old = (change.EndBlock, change.EndOffset);
                oldOwn = change.EndBlock - EndsBefore(change.EndBlock);
                if (isInside = place.CompareTo(old) < 0) { beside = lines == 0 ? change.Block : change.EndBlock; break; }
            }
            (kept[i], kept[i + 1]) = isInside ? now : Moved(place);
            kept[i] += EndsLeft(beside);
        }
        return kept;
    }

    private static DocxFindBlock FindTextOf(WordDocumentBlockKind kind, byte[] bytes, int start, int length)
    {
        // (the end of a content control: LibreOffice makes the control one in the text of each of its paragraphs, which are neighbours of those around it, DomainMapper.cxx lcl_utext, createPlainTextControl)
        if (kind is not (WordDocumentBlockKind.Paragraph or WordDocumentBlockKind.Table)) return new(null, null, kind.IsControlEdge() || IsMarkupBlock(bytes.AsSpan(start, length)) || IsEmptyControlBlock(bytes.AsSpan(start, length)) ? DocxFindEdges.Markup : DocxFindEdges.None);
        try
        {
            if (kind == WordDocumentBlockKind.Paragraph && DocxParagraphText.TryRead(bytes.AsSpan(start, length), out string? plain, out int[]? breaks)) return new(plain, breaks, DocxFindEdges.Paragraph);
            return FindTextOf(kind, Encoding.UTF8.GetString(bytes, start, length));
        }
        // text the editor does not model, or cannot read: not found, as it could not be replaced
        catch (Exception exception) when (exception is DocxEditRefusedException or InvalidDataException) { return default; }
    }

    /// <summary>A block that is markup without content (<see cref="DocxTableText.IsEmptyMarkup"/>): the paragraphs on its two sides are neighbours.</summary>
    private static bool IsMarkupBlock(ReadOnlySpan<byte> block)
    {
        int end = block.IndexOfAny(" />"u8);
        if (end < 2 || block[0] != '<') return false;
        int colon = block.Slice(0, end).IndexOf((byte)':');
#if NETFRAMEWORK
        return DocxTableText.IsEmptyMarkup(Encoding.UTF8.GetString(block.Slice(Math.Max(0, colon) + 1, end - Math.Max(0, colon) - 1).ToArray()));
#else
        return DocxTableText.IsEmptyMarkup(Encoding.UTF8.GetString(block.Slice(Math.Max(0, colon) + 1, end - Math.Max(0, colon) - 1)));
#endif
    }

    /// <summary>A content control with nothing in it: the paragraphs on its two sides are neighbours too, as in a cell (<see cref="DocxTableText.Paragraph.IsNextToPrevious"/>).</summary>
    private static bool IsEmptyControlBlock(ReadOnlySpan<byte> block) => IsContentControlBlock(block) && (block.EndsWith("<w:sdtContent/></w:sdt>"u8) || block.SequenceEqual("<w:sdt/>"u8));

    private static DocxFindBlock FindTextOf(WordDocumentBlockKind kind, string xml)
    {
        try
        {
            if (kind == WordDocumentBlockKind.Paragraph)
                return new(DocxParagraphEditor.Text(xml), DocxParagraphFind.MarkPlaces(xml) is { Length: > 0 } places ? places : null, DocxFindEdges.Paragraph);
            DocxTableText table = DocxTableText.Read(xml);
            if (table.Paragraphs.Count == 0) return default;
            string text = table.Text;
            var marks = new List<int>();
            if (xml.Contains("noteReference", StringComparison.Ordinal) || DocxNoteFields.MayHold(xml) || DocxParagraphFind.MayHoldBreak(xml))
                foreach (DocxTableText.Paragraph paragraph in table.Paragraphs)
                    foreach (int place in DocxParagraphFind.MarkPlaces(table.XmlOf(paragraph))) marks.Add(place < 0 ? place : paragraph.TextStart + place);
            return new(text, marks.Count > 0 ? marks.ToArray() : null, DocxFindEdges.Marks);
        }
        // text the editor does not model, or cannot read: not found, as it could not be replaced
        catch (Exception exception) when (exception is DocxEditRefusedException or InvalidDataException) { return default; }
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

    private DocxEditOutcome ReplaceEachLocked(DocxLiveBody live, int firstBlock, DocxParagraphReplaceEach edit)
    {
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
        if (changes[0].Block == firstBlock && edit.EndBlock == firstBlock && IsTableLocked(firstBlock) && !new ControlWalk(this).IsLocked(firstBlock))
        {
            // in one table: its rows from the first change to the last
            try
            {
                TableRowsRead read = RowsOfRangeLocked(live, firstBlock, changes[0].Offset, changes[changes.Length - 1].EndOffset, keepsCodes: false) ?? throw new DocxEditRefusedException("The table has no text to edit.");
                var leftOut = new List<DocxTextChange>();
                var inText = new List<(int From, int To)>();
                string edited = ReplaceInTable(read.Table.Xml, Array.ConvertAll(changes, change => change with { Offset = change.Offset - read.TextStart, EndOffset = change.EndOffset - read.TextStart }), leftOut,
                                               read.Table.Root.RowsBefore, read.Table.Root.RowsAfter, inText);
                int[]? keptInRows = KeptPlaces(edit.Keep, changes, [.. leftOut.Select(change => (firstBlock, change.Offset + read.TextStart))], inText.ConvertAll(control => (firstBlock, control.From + read.TextStart, control.To + read.TextStart)));
                return new DocxEditOutcome(PutRowsLocked(live, firstBlock, read, edited, joinable: false), Replaced: changes.Length - leftOut.Count) { LeftOutMatches = leftOut.Count, Kept = keptInRows };
            }
            catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(firstBlock); }
            catch (DocxEditRefusedException exception) when (exception.Block < 0) { throw exception.AtBlock(firstBlock); }
        }
        var run = new ReplaceRun(this, live, firstBlock);
        var given = new GivenChanges(changes);
        foreach ((int block, int lastBlock, int first, int count) in given.Groups) if (lastBlock > block) run.Expect(block, lastBlock, changes.AsSpan(first, count).ToArray());
        if (given.Groups.Count >= ManyChanges && (long)given.Groups.Count * DenseChanges >= edit.EndBlock - firstBlock + 1)
        {
            FindPlain(null, firstBlock, 0, edit.EndBlock, int.MaxValue, int.MaxValue, int.MaxValue, null, false, run, default, out _, given);
            // a block that cannot be read has no text to replace
            if (run.ReplacedGroups != given.Groups.Count) throw new DocxEditRefusedException("Content that is not a paragraph lies in the range: it is not replaced.");
        }
        else foreach ((int block, int lastBlock, int first, int count) in given.Groups)
        {
            run.Replace(block, lastBlock, changes.AsSpan(first, count));
        }
        run.KeepUpTo(edit.EndBlock + 1);
        int[]? kept = KeptPlaces(edit.Keep, changes, run.LeftOutChanges, run.InText, run.Gone);
        return run.Splice(edit) with { Kept = kept };
    }

    /// <summary>A block's text with <paramref name="changes"/> (in order, all inside it) made, in <paramref name="made"/> (a longer one when it is too short).</summary>
    private static ReadOnlySpan<char> TextWith(ReadOnlySpan<char> text, DocxTextChange[] changes, ref char[] made)
    {
        int length = text.Length;
        foreach (DocxTextChange change in changes) length += change.Text.Length - (change.EndOffset - change.Offset);
        if (made.Length < length) made = new char[Math.Max(length, 2 * made.Length)];
        int at = 0, to = 0;
        foreach (DocxTextChange change in changes)
        {
            text.Slice(at, change.Offset - at).CopyTo(made.AsSpan(to));
            to += change.Offset - at;
            change.Text.AsSpan().CopyTo(made.AsSpan(to));
            to += change.Text.Length;
            at = change.EndOffset;
        }
        text.Slice(at).CopyTo(made.AsSpan(to));
        return made.AsSpan(0, length);
    }

    /// <summary>
    /// A paragraph with its changes (<paramref name="here"/>) made by the worker that read it (<paramref name="isRead"/>: its characters and pieces are the slot's), its new
    /// bytes in <see cref="ReplaceSlot.New"/>; else left to the build, with the bytes read here: it does not inflate a stretch of the body for one block.
    /// </summary>
    private static ReplacedBlock Replaced(int block, ReadOnlySpan<byte> before, DocxTextChange[] here, bool isRead, ReplaceSlot slot)
    {
        ulong hash = VerifiesTreeBounds ? HashOf(before) : 0;
        ReadOnlySpan<char> text = isRead ? slot.Chars.AsSpan(0, slot.Pieces.TextLength) : default;
        if (!isRead || InsideParagraph(block, here, text, before, out bool isPutIn) is not { } inside || !DocxParagraphText.TryReplaceEach(before, slot.Chars, slot.Pieces, inside, slot.Cutter, slot.Writer, out int textDelta, isPutIn)) return new ReplacedBlock(here, before.Length, hash, before.ToArray());
        ReadOnlySpan<byte> after = slot.Writer.Written();
        // what the build needs of the old bytes, found here: it does not read them again (VS Code findModel._regularReplaceAll
        // finds and replaces in one synchronous call on the one buffer); the hash only for the checks that verify it
        int at = slot.New.Length;
        slot.New.Write(after);
        return new ReplacedBlock(here, before.Length, hash, null, -1, at, after.Length, textDelta, !after.SequenceEqual(before), DocxTextOnlyChanges.MayBeBlank(before));
    }

    /// <summary>
    /// The last block a change reads and writes: the one it ends in, but the one before that when nothing of it goes and nothing comes in: the new text ends with a line end, which is the end of the
    /// paragraph before (<see cref="ReplaceInParagraphs"/>). So paragraphs each with a change at its end are each made by itself.
    /// </summary>
    private static int LastChangedBlock(DocxTextChange change) =>
        change.EndBlock > change.Block && change.EndOffset == 0 && change.Text.Length > 0 && change.Text[change.Text.Length - 1] is '\n' or '\r' ? change.EndBlock - 1 : change.EndBlock;

    /// <summary>
    /// A change into another paragraph whose new text ends with just what it takes there: that stays as it is, with its look (LibreOffice leaves each character what stood at its place,
    /// ndtxt.cxx SwTextNode::ReplaceText), and the paragraph is not written. No match takes a page or column break, so those stand behind it.
    /// </summary>
    internal static DocxTextChange WithoutSameEnd(DocxTextChange change, DocxFindBlock last)
    {
        int line = change.EndBlock > change.Block && change.EndOffset > 0 && (last.Marks is null || last.Marks.Where((_, i) => i % 2 == 1).All(to => to == DocxParagraphFind.BreakMark)) ? change.Text.LastIndexOfAny(['\n', '\r']) + 1 : 0;
        return line > 0 && change.Text.Length - line == change.EndOffset && string.CompareOrdinal(change.Text, line, last.Text, 0, change.EndOffset) == 0 ? change with { EndOffset = 0, Text = change.Text.Substring(0, line) } : change;
    }

    /// <summary>
    /// The change at a paragraph's end that puts one line end in, the last paragraph as it is (<see cref="LastChangedBlock"/>), as a change inside it: its last character taken along for a text put after it.
    /// Null: it needs more than its text changed.
    /// </summary>
    /// <param name="isPutIn">That last character was taken along: it is not new text.</param>
    private static DocxTextChange[]? InsideParagraph(int block, DocxTextChange[] here, ReadOnlySpan<char> text, ReadOnlySpan<byte> bytes, out bool isPutIn)
    {
        isPutIn = false;
        DocxTextChange end = here[here.Length - 1];
        if (end.EndBlock == block) return here;
        if (LastChangedBlock(end) == end.EndBlock || end.Text.IndexOfAny(['\n', '\r']) != end.Text.Length - 1 || bytes.IndexOf("sectPr"u8) >= 0) return null;
        DocxTextChange inside = new(block, end.Offset, block, text.Length, end.Text.Substring(0, end.Text.Length - 1));
        if (inside.Offset == text.Length)
        {
            if (inside.Text.Length == 0) return here.AsSpan(0, here.Length - 1).ToArray();
            if (text.Length == 0 || !DocxParagraphText.EndsInText(bytes) || here.Length > 1 && here[here.Length - 2].EndOffset == text.Length) return null;
            inside = inside with { Offset = text.Length - 1, Text = text[text.Length - 1] + inside.Text };
            isPutIn = true;
        }
        return [.. here.AsSpan(0, here.Length - 1), inside];
    }

    /// <summary>A paragraph with nothing in it but its properties, the end of a section not among them: nothing stays of it when it goes.</summary>
    private static bool LeavesNothing(ReadOnlySpan<byte> paragraph)
    {
        if (!paragraph.StartsWith("<w:p"u8) || paragraph.Length < 5 || paragraph[4] is not ((byte)' ' or (byte)'>' or (byte)'/') || paragraph.IndexOf("sectPr"u8) >= 0) return false;
        int start = DocxParagraphText.TagEnd(paragraph, 0);
        if (start < 0) return false;
        if (paragraph[start - 1] == '/') return start == paragraph.Length - 1;
        ReadOnlySpan<byte> content = paragraph.Slice(start + 1);
        if (content.StartsWith("<w:pPr>"u8))
        {
            int end = content.IndexOf("</w:pPr>"u8);
            if (end < 0) return false;
            content = content.Slice(end + "</w:pPr>".Length);
        }
        return content.SequenceEqual("</w:p>"u8);
    }

    /// <summary>The changes of an edit at known places, in order, by the block they begin in; those that run on into other blocks, and the ones that begin there, are one group.</summary>
    private sealed class GivenChanges
    {
        private readonly DocxTextChange[] _changes;
        private readonly List<(int Block, int LastBlock, int First, int Count)> _groups = [];

        public GivenChanges(DocxTextChange[] changes)
        {
            _changes = changes;
            for (int at = 0; at < changes.Length;)
            {
                int first = at, block = changes[at].Block, lastBlock = block;
                for (; at < changes.Length && changes[at].Block <= lastBlock; at++) lastBlock = Math.Max(lastBlock, LastChangedBlock(changes[at]));
                _groups.Add((block, lastBlock, first, at - first));
            }
        }

        public IReadOnlyList<(int Block, int LastBlock, int First, int Count)> Groups => _groups;

        /// <summary>The changes that begin in <paramref name="block"/>, up to <paramref name="lastBlock"/>; none for a block inside a group that began before it.</summary>
        public DocxTextChange[] At(int block, out int lastBlock)
        {
            int low = 0, high = _groups.Count;
            while (low < high)
            {
                int middle = (low + high) / 2;
                if (_groups[middle].Block < block) low = middle + 1; else high = middle;
            }
            lastBlock = block;
            if (low == _groups.Count || _groups[low].Block != block) return [];
            (_, lastBlock, int first, int count) = _groups[low];
            return _changes.AsSpan(first, count).ToArray();
        }
    }

    /// <summary>
    /// Known places, <see cref="ManyChanges"/> or more: made as Replace All makes its own, every block of the range read in one pass and replaced on several cores (about 3 microseconds a block, app run
    /// 52013261308), when one block in this many, or more, is changed; else block by block (25 microseconds for each changed one there), the text between them not read.
    /// </summary>
    private const int DenseChanges = 8;
    /// <summary>See <see cref="DenseChanges"/>; the tests make small edits either way.</summary>
    internal static int ManyChanges { get; set; } = 1000;

    private static DocxTextChange[] ChangesAt(int block, in DocxBlockMatches matches, DocxTextFind find, DocxReplaceText with)
    {
        var changes = new DocxTextChange[matches.Count];
        for (int i = 0; i < changes.Length; i++)
        {
            int start = matches.Starts![i];
            changes[i] = new DocxTextChange(block, start, block, start + (matches.Lengths?[i] ?? find.Length), matches.Texts?[i] ?? with.Fixed!);
        }
        return changes;
    }

    /// <summary>
    /// The new pieces of a run of blocks in which matches are replaced, made from its first block to its last (under the edit lock) and
    /// put in the live body in one step (<see cref="Splice"/>): until then nothing in the document has changed. Replace All hands over each
    /// batch as it is gathered (<see cref="Unmatched"/>, <see cref="Matched"/>), the other edits block by block (<see cref="KeepUpTo"/>, <see cref="Replace"/>).
    /// </summary>
    /// <param name="firstBlock">The run's first block; -1: the first one with a match.</param>
    private sealed class ReplaceRun(DocxWindowedDocument document, DocxLiveBody live, int firstBlock = -1)
    {
        /// <summary>Replace All's find: a block replaced here is searched again as it is made. Null: nobody asks.</summary>
        public DocxTextFind? Find { get; init; }
        /// <summary>Asked to stop: that search is not waited for.</summary>
        public CancellationToken Stop { get; init; }
        public readonly MatchAgain Again = new();
        /// <summary>A replaced block may hold a match of the find still or again.</summary>
        public bool MayMatchAgain { get => Again.IsSeen; init => Again.IsSeen = value; }
        private readonly DocxPieceTree _tree = live.Tree;
        private readonly long _version = live.Tree.Version;
        private readonly DocxPieceRunBuilder _builder = live.NewRunBuilder();
        private readonly TextOnlyChangesFound _texts = new(document);
        private readonly DocxByteWriter _written = new();
        /// <summary>A paragraph's direction, for any thread.</summary>
        public Func<string, DocxParagraphDirection> DirectionOf { get; } = document.ParagraphDirectionsLocked();
        private DocxDirectionCutter? _cutter;
        private readonly GcMark _gc = FineTimings ? GcMark.Now() : default;
        private int _firstBlock = firstBlock, _next = firstBlock;      // the blocks before _next are in the run
        private bool _changed;
        /// <summary>How often <see cref="Matched"/> was told: a block's changes, or a group's.</summary>
        public int ReplacedGroups { get; private set; }
        /// <summary>Changes not made, in content controls whose text stays as it is.</summary>
        public int LeftOut => LeftOutChanges.Count;
        public HashSet<(int Block, int Offset)> LeftOutChanges { get; } = [];
        /// <summary>The texts of the content controls that became ones in the text (<see cref="KeptPlaces"/>).</summary>
        public List<(int Block, int From, int To)> InText { get; } = [];
        /// <summary>The ends of these, and markup beside them, that are no blocks any more (<see cref="KeptPlaces"/>).</summary>
        public List<int> Gone { get; } = [];
        // the content controls round the blocks replaced, and round those read ahead for it
        private readonly ControlWalk _controls = new(document), _controlsRead = new(document);
        // (the count kept: old and new numbers are the same)
        private readonly ChangedBlockRanges _changedRanges = new(document);
        private long _readTicks, _keptTicks, _addTicks;

        // the blocks without a match since the last one, as the find read them, while they are short: not read (in a big document,
        // inflated) a second time (VS Code's _largeReplaceAll builds the new text from the one value it searched). Longer ones are taken by reference
        private readonly DocxByteWriter _short = new();
        private int[] _shortStarts = new int[16];
        private int _shortCount;
        private bool _isLong;

        /// <summary>A block without a match, its bytes as the find read them, in block order.</summary>
        public void Unmatched(int block, ReadOnlySpan<byte> bytes)
        {
            if (_firstBlock < 0 || _isLong || block < _next) return;      // before the first match: not in the edit; or replaced with the one before it
            if (_short.Length + bytes.Length >= KeptByReferenceBytes) { _isLong = true; return; }
            if (_shortCount == _shortStarts.Length) Array.Resize(ref _shortStarts, 2 * _shortCount);
            _shortStarts[_shortCount++] = _short.Length;
            _short.Write(bytes);
        }

        /// <summary>A block with changes, replaced while it was searched (its new bytes in <paramref name="news"/>) or left to the run.</summary>
        /// <param name="read">The batch it was read in, with the blank paragraphs it takes (<see cref="ReplacedBlock.TakesOthers"/>) from <see cref="ReplacedBlock.GoneAt"/> on.</param>
        public void Matched(int block, in ReplacedBlock made, DocxByteWriter news, JoinedSlot? read = null)
        {
            ReplacedGroups++;
            if (_firstBlock < 0) _firstBlock = _next = block;
            if ((made.LastBlock <= block || made.TakesOthers) && made.Here[made.Here.Length - 1].EndBlock == block && _controls.IsLocked(block)) { LeaveOut(made.Here); return; }
            long mark = FineTimings ? System.Diagnostics.Stopwatch.GetTimestamp() : 0;
            // the bytes the find read are the live body's: find and run are under one edit lock, and the find's table reads the live body.
            // The block's length in the tree must be the length the find read (white space after a block is not in the spans the find parsed)
            bool isMade = _tree.BlockEndOffset(made.TakesOthers ? made.LastBlock : block) - _tree.BlockStartOffset(block) == made.BeforeLength
                && (!VerifiesTreeBounds || made.TakesOthers || HashOf(BytesOf(block)) == made.BeforeHash || MadeNotLive(block));
            if (!isMade) Again.IsSeen = true;
            if (!isMade || made.Left is not null || made.LastBlock > block && !made.TakesOthers) { Replace(block, Math.Max(block, made.LastBlock), made.Here, isMade ? made.Left : null, read); return; }
            KeepUpTo(block);
            ReadOnlySpan<byte> after = news.Written(made.Start).Slice(0, made.Length);
            if (made.TakesOthers)
            {
                _changed = true;
                _changedRanges.Drop();
                if (_texts.IsKnown)
                {
                    int next = made.LastBlock + 1, count = made.LastBlock - block;
                    if (next < _tree.BlockCount && _texts.AreBlank(block + 1, count))
                    {
                        // what the records hold of the blank ones' bytes goes with them, the rest is the block's own
                        long goneStart = _tree.BlockStartOffset(block + 1);
                        int gone = checked((int)(_tree.BlockStartOffset(next) - goneStart)), length = made.BeforeLength - gone;
                        if (DocxTextOnlyChanges.MayChangeSectionEndItem(made.BeforeMayBeBlank, after)) Renumbers(block, BytesOf(block), after);
                        if (made.Differs || after.Length != length) _texts.AddTextOnly(block, length, made.BeforeMayBeBlank, after, made.TextDelta);
                        _texts.AddBlank(block + 1, count, read!.Bytes.AsSpan(made.GoneAt, (int)(_tree.BlockEndOffset(made.LastBlock) - goneStart)), TextBefore(block + 1, read), goneStart, gone);
                    }
                    else
                    {
                        int length = checked((int)(_tree.BlockStartOffset(block + 1) - _tree.BlockStartOffset(block)));
                        _texts.AddGroup(block, count + 1, 1, made.BeforeLength + after.Length, KnownOf(block, count + 1, TextBefore(block, read!), read!.Bytes.AsSpan(made.GoneAt - length, made.BeforeLength).ToArray()));
                    }
                }
            }
            else if (made.Differs)
            {
                _changed = true;
                _changedRanges.Add(block, after);
                // only a paragraph left without text, or that had none but white space, may change its place in a list: its old bytes are read for that one alone
                if (DocxTextOnlyChanges.MayChangeSectionEndItem(made.BeforeMayBeBlank, after)) Renumbers(block, BytesOf(block), after);
                // a block the replacement left as it was is not listed (its undo would tell it as changed)
                if (_texts.IsKnown) _texts.AddTextOnly(block, made.BeforeLength, made.BeforeMayBeBlank, after, made.TextDelta);
            }
            _builder.Add(after, OneBlock);
            _next = Math.Max(block, made.LastBlock) + 1;
            if (FineTimings) _addTicks += System.Diagnostics.Stopwatch.GetTimestamp() - mark;
        }

        /// <summary>The first block of the search whose batches are told (<see cref="SumTexts"/>).</summary>
        public int SearchedFrom { get; init; }
        /// <summary>The blocks passed whose texts' bytes the find does not know (a table, a paragraph it reads in full), and how many of them are summed up.</summary>
        public readonly List<int> AskedFor = [];
        private int _asked;
        private long? _textAsked;

        /// <summary>Fills a batch's <see cref="JoinedSlot.TextBefore"/>, the batches told in order; returns the next one's start.</summary>
        public long SumTexts(JoinedSlot slot, long before)
        {
            if (slot.TextBefore.Length < slot.Count) slot.TextBefore = new long[slot.Count];
            for (int i = 0; i < slot.Count; i++)
            {
                slot.TextBefore[i] = before;
                if (slot.TextBytes[i] >= 0) before += slot.TextBytes[i]; else AskedFor.Add(slot.First + i);
            }
            return before;
        }

        /// <summary>The text of all blocks before a searched one, as the index counts it, asked in block order: the find has read them, so the file's own are not scanned for it.</summary>
        private long TextBefore(int block, JoinedSlot read)
        {
            _textAsked ??= _texts.TextBefore(SearchedFrom);
            for (; _asked < AskedFor.Count && AskedFor[_asked] < block; _asked++) _textAsked += _texts.TextLengthOf(AskedFor[_asked]);
            return _textAsked.Value + read.TextBefore[block - read.First];
        }

        /// <summary>The blocks before <paramref name="block"/> not in the run yet, unchanged: taken over by reference when they are worth a piece of their own.</summary>
        public void KeepUpTo(int block)
        {
            if (block > _next)
            {
                long mark = System.Diagnostics.Stopwatch.GetTimestamp();
                long start = _tree.BlockStartOffset(_next), end = _tree.BlockEndOffset(block - 1);
                if (_next > _firstBlock && end - start >= KeptByReferenceBytes) _builder.AddExisting(start, end);
                else if (!_isLong && _shortCount == block - _next && _short.Length == end - start && (!VerifiesTreeBounds || IsShortLive(start)))
                    _builder.Add(_short.Written(), _shortStarts.AsSpan(0, _shortCount));
                else
                {
                    // read once here, its blocks' starts told (not a read and a piece per block)
                    var starts = new int[block - _next];
                    for (int i = 1; i < starts.Length; i++) starts[i] = checked((int)(_tree.BlockStartOffset(_next + i) - start));
                    _builder.Add(live.Read(start, end - start), starts);
                }
                _next = block;
                _keptTicks += System.Diagnostics.Stopwatch.GetTimestamp() - mark;
            }
            _short.Clear();
            _shortCount = 0;
            _isLong = false;
        }

        /// <summary>Blocks <paramref name="block"/> to <paramref name="lastBlock"/> with their changes made; <paramref name="read"/>: the one block's bytes, when the find handed them on.</summary>
        public void Replace(int block, int lastBlock, ReadOnlySpan<DocxTextChange> here, byte[]? read = null, JoinedSlot? batch = null)
        {
            bool isAlone = lastBlock == block && here[here.Length - 1].EndBlock == block;
            if (isAlone && _controls.IsLocked(block)) { LeaveOut(here); return; }
            Paragraphs? taken = null;
            if (!isAlone && !IsTableBlock(read ?? TakenOf(block) ?? BytesOf(block)))
            {
                taken = Take(block, lastBlock, here, read);
                foreach (DocxTextChange change in taken.LeftOut) LeftOutChanges.Add((change.Block, change.Offset));
                if (taken.IsLeft) return;
                if (taken.First < _next && _next == _firstBlock) _firstBlock = _next = taken.First;      // (the first of the run: nothing is in it yet)
                InText.AddRange(taken.InText);
                Gone.AddRange(taken.Gone);
                if (taken.HasControl) batch = null;
                (block, lastBlock) = (taken.First, taken.LastBlock);
            }
            KeepUpTo(block);
            _next = lastBlock + 1;
            byte[] bytes = taken?.Held[0] ?? read ?? BytesOf(block);
            if (isAlone && block > _firstBlock && DocxParagraphText.TryReplaceEach(bytes, here, _cutter ??= new(DirectionOf), _written, out int textDelta))
            {
                if (!_written.Written().SequenceEqual(bytes))
                {
                    _changed = true;
                    _changedRanges.Add(block, _written.Written());
                    Renumbers(block, bytes, _written.Written());
                    if (_texts.IsKnown) _texts.AddTextOnly(block, bytes, _written.Written(), textDelta);
                }
                _builder.Add(_written.Written(), OneBlock);
                return;
            }
            var heldBytes = new List<byte[]> { bytes };
            List<string> made;
            if (IsTableBlock(bytes))
            {
                if (lastBlock != block) throw new DocxEditRefusedException("A match running from a table into the text after it is not replaced.", block: block);
                try
                {
                    var leftOut = new List<DocxTextChange>();
                    var inText = new List<(int From, int To)>();
                    made = [document.ReplaceInTable(Encoding.UTF8.GetString(bytes), here, leftOut, inText: inText)];
                    InText.AddRange(inText.Select(control => (block, control.From, control.To)));
                    foreach (DocxTextChange change in leftOut) LeftOutChanges.Add((block, change.Offset));
                }
                catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(block); }
                catch (DocxEditRefusedException exception) when (exception.Block < 0) { throw exception.AtBlock(block); }
            }
            else
            {
                if (taken is null) { taken = Read(block, lastBlock, here.ToArray(), bytes); taken.Make(); }
                (heldBytes, made) = (taken.Held, taken.Made);
            }
            var madeBytes = new byte[made.Count][];
            for (int i = 0; i < madeBytes.Length; i++) madeBytes[i] = Encoding.UTF8.GetBytes(block == _firstBlock && i == 0 ? DocxLiveBody.TrimLeadingBodyWhitespace(made[i]) : made[i]);
            if (made.Count != heldBytes.Count) { _changed = true; _changedRanges.Drop(); if (_texts.IsKnown) AddOtherCount(block, heldBytes, madeBytes, batch); }
            for (int i = 0; i < made.Count; i++)
            {
                byte[] now = madeBytes[i];
                if (made.Count == heldBytes.Count)
                {
                    if (!now.AsSpan().SequenceEqual(heldBytes[i]))
                    {
                        _changed = true;
                        _changedRanges.Add(block + i, now);
                        Renumbers(block + i, heldBytes[i], now);
                        if (_texts.IsKnown) _texts.Add(block + i, heldBytes[i], now);
                    }
                }
                _builder.Add(now, OneBlock);
                if (Find is not null && !MayMatchAgain)
                {
                    // its notes, fields and cells as they are now, which the worker's new text did not have
                    (string? text, int[]? marks, _) = FindTextOf(IsTableBlock(now) ? WordDocumentBlockKind.Table : WordDocumentBlockKind.Paragraph, made[i]);
                    if (text is not null) WaitFor(BlockSearch.Again(Find, text, marks, Again, Stop), Stop);
                }
            }
        }

        /// <summary>Changes in a content control whose text stays as it is: its blocks are kept as any without a change.</summary>
        private void LeaveOut(ReadOnlySpan<DocxTextChange> here) { foreach (DocxTextChange change in here) LeftOutChanges.Add((change.Block, change.Offset)); }

        /// <summary>Blocks that became more, or fewer: those at either end that differ in their text only, and the ones between.</summary>
        private void AddOtherCount(int block, List<byte[]> held, byte[][] made, JoinedSlot? batch)
        {
            int most = Math.Min(held.Count, made.Length), first = 0, last = 0;
            while (first < most && _texts.IsTextChange(held[first], made[first])) first++;
            while (last < most - first && _texts.IsTextChange(held[held.Count - 1 - last], made[made.Length - 1 - last])) last++;
            // blank paragraphs that go after one that stays
            int gone = held.Count - first - last;
            if (first > 0 && first + last == made.Length && block + first + gone < _tree.BlockCount && held.Skip(first).Take(gone).All(paragraph => LeavesNothing(paragraph)) && _texts.AreBlank(block + first, gone))
            {
                for (int i = 0; i < first; i++) AddText(block + i, held[i], made[i]);
                long start = _tree.BlockStartOffset(block + first), before = -1;
                if (batch is not null)
                {
                    before = TextBefore(block, batch);
                    for (int i = 0; i < first && before >= 0; i++) before = DocxParagraphText.TextBytesOf(held[i]) is var text and >= 0 ? before + text : -1;
                }
                if (before < 0) before = _texts.TextBefore(block + first);
                _texts.AddBlank(block + first, gone, held.Skip(first).Take(gone).SelectMany(paragraph => paragraph).ToArray(), before, start, checked((int)(_tree.BlockStartOffset(block + first + gone) - start)));
                for (int i = last; i > 0; i--) AddText(block + held.Count - i, held[held.Count - i], made[made.Length - i]);
                return;
            }
            // a group has one block at least before and after
            if (first + last == most) { if (first > 0) first--; else if (last > 0) last--; }
            for (int i = 0; i < first; i++) AddText(block + i, held[i], made[i]);
            long bytes = 0;
            for (int i = first; i < held.Count - last; i++) bytes += held[i].Length;
            for (int i = first; i < made.Length - last; i++) bytes += made[i].Length;
            DocxReplacedRun.KnownGroup? known = null;
            if (batch is not null)
            {
                long before = TextBefore(block, batch);
                for (int i = 0; i < first && before >= 0; i++) before = DocxParagraphText.TextBytesOf(held[i]) is var text and >= 0 ? before + text : -1;
                if (before >= 0) known = KnownOf(block + first, held.Count - first - last, before, held.Skip(first).Take(held.Count - first - last).SelectMany(each => each).ToArray());
            }
            _texts.AddGroup(block + first, held.Count - first - last, made.Length - first - last, bytes, known);
            for (int i = last; i > 0; i--) AddText(block + held.Count - i, held[held.Count - i], made[made.Length - i]);

            void AddText(int at, byte[] before, byte[] after)
            {
                Renumbers(at, before, after);
                if (_texts.IsKnown) _texts.Add(at, before, after);
            }
        }

        /// <summary>What <see cref="DocxReplacedRun.Known"/> tells of blocks with these bytes that become others; null: a field or a section's end is in them.</summary>
        private DocxReplacedRun.KnownGroup? KnownOf(int first, int count, long textBefore, byte[] bytes) =>
            first + count < _tree.BlockCount && document.HoldsListItemsOnly(DocxPieceRun.OfBytes(bytes)) is { } listItems && DocxParagraphText.TextBytesOf(bytes) is var text and >= 0
                ? new(textBefore, text, _tree.BlockStartOffset(first + count) - _tree.BlockStartOffset(first), listItems) : null;

        /// <summary>Paragraphs replaced together, changes over their ends in them: read here, made on any thread.</summary>
        private sealed class Paragraphs(DocxWindowedDocument document, int block, DocxTextChange[] here, Func<string, DocxParagraphDirection> directionOf)
        {
            /// <summary>The end of a content control is among them: made on the thread that holds the document, whose styles that reads.</summary>
            public bool HasControl;
            /// <summary>All in one whose text stays as it is.</summary>
            public bool IsLeft;
            public readonly int Block = block;
            /// <summary>What is read: also the ends beside them of controls that have nothing else in them.</summary>
            public int First = block, LastBlock;
            /// <summary>The other controls round the first of them, opened, a paragraph standing for what is in them before it; and those round the last one closed.</summary>
            public string Before = "", After = "";
            public readonly List<int> Gone = [];
            public readonly List<byte[]> Held = [];
            public readonly List<DocxTextChange> LeftOut = [];
            public readonly List<(int Block, int From, int To)> InText = [];
            public List<string> Made = [];
            public Task? Making;
            /// <summary>The bytes of <see cref="Held"/> while they are being made.</summary>
            public long Size;

            public void Make()
            {
                // a match over the end of a paragraph that ends a section: left, as in Word, where that end is the break and no ^p finds it (asked 2026-12-27: Replace All of ^p, ^13)
                var made = new List<DocxTextChange>(here.Length);
                if (HasControl) { Made = document.ReplaceOverBlocks(Held, here, First, Before, After, LeftOut, InText, Gone); return; }
                foreach (DocxTextChange change in here)
                    if (Enumerable.Range(change.Block - Block, change.EndBlock - change.Block).Any(i => SectionBreakOf(Held[i]) is not null)) LeftOut.Add(change); else made.Add(change);
                try { Made = ReplaceInParagraphs(Held, made.ToArray(), Block, directionOf); }
                catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(Block + Math.Max(0, exception.Paragraph)); }
                catch (DocxEditRefusedException exception) when (exception.Block < 0) { throw exception.AtBlock(Block); }
            }
        }

        /// <summary>The next changes over paragraphs' ends, in order; the first of them being made on other threads (<see cref="MadeAhead"/>).</summary>
        private readonly Queue<(int Block, int LastBlock, DocxTextChange[] Here, byte[]?[]? Read)> _expected = new();
        private readonly Queue<Paragraphs> _making = new();
        private const int MadeAhead = 32;
        /// <summary>No more is begun while the paragraphs being made are this big together: a section of a book may be one group.</summary>
        private const long MadeAheadBytes = 32 << 20;
        private long _makingBytes;

        /// <summary>Told before <see cref="Replace"/> asks for them, in order: changes over the ends of paragraphs, made on several threads while the run is built (a paragraph's XML is read and written several times for one).</summary>
        /// <param name="read">Their bytes, those the find has.</param>
        public void Expect(int block, int lastBlock, DocxTextChange[] here, byte[]?[]? read = null) => _expected.Enqueue((block, lastBlock, here, read));

        private Paragraphs Read(int block, int lastBlock, DocxTextChange[] here, byte[]? first, byte[]?[]? found = null)
        {
            // a change up to a paragraph's own end (LastChangedBlock) leaves a control's end behind it, and what follows that, to the paragraph there
            int edge = -1;
            for (int last = lastBlock; last > block && document._blocks.BlockKindOf(last) is var kind && kind != WordDocumentBlockKind.Paragraph; last--) if (kind.IsControlEdge()) edge = last;
            if (edge > 0)
            {
                (lastBlock, int end) = (edge - 1, edge);
                here = Array.ConvertAll(here, change => change.EndBlock > end ? change with { EndBlock = end } : change);
            }
            var read = new Paragraphs(document, block, here, DirectionOf) { LastBlock = lastBlock };
            if (_controlsRead.HasEnds(block, lastBlock)) (read.HasControl, block) = (true, WithControls(read));
            else if (_controlsRead.IsLocked(block)) { read.IsLeft = true; read.LeftOut.AddRange(here); return read; }
            lastBlock = read.LastBlock;
            for (int next = block; next <= lastBlock; next++)
            {
                byte[]? told = found is not null && next >= read.Block && next - read.Block < found.Length ? found[next - read.Block] : null;
                byte[] bytes = told is not null && _tree.BlockEndOffset(next) - _tree.BlockStartOffset(next) == told.Length ? told : (next == read.Block ? first : null) ?? BytesOf(next);
                if (!IsParagraphBlock(bytes) && !document.IsControlEdgeLocked(next) && !(next > block && (IsMarkupBlock(bytes) || IsEmptyControlBlock(bytes)))) throw new DocxEditRefusedException("Content that is not a paragraph lies in the range: it is not replaced.", block: next);
                read.Held.Add(bytes);
            }
            return read;
        }

        /// <summary>
        /// The controls that <paramref name="read"/> takes one end of: one with nothing else in it goes with them whole, its other end taken too; the others stand round them as they are, so that what is decided of
        /// a control (<see cref="CellChanges"/>) sees that there is more in it, and its lock.
        /// </summary>
        /// <returns><see cref="Paragraphs.First"/>.</returns>
        private int WithControls(Paragraphs read)
        {
            List<int> around = [.. _controlsRead.Around(read.Block)];
            int starts = 0, ends = 0;      // begun and not ended among them; ended and not begun
            foreach (int block in document.UnpairedControlEndsLocked(read.Block, read.LastBlock)) if (document._blocks.BlockKindOf(block) == WordDocumentBlockKind.ContentControlStart) starts++; else ends++;
            for (; ends > 0 && Beside(read.First, -1, WordDocumentBlockKind.ContentControlStart) is >= 0 and int start; ends--) { read.First = start; around.RemoveAt(around.Count - 1); }
            for (; starts > 0 && Beside(read.LastBlock, 1, WordDocumentBlockKind.ContentControlEnd) is >= 0 and int end; starts--) read.LastBlock = end;
            const string Other = "<w:p/>", Close = "</w:sdtContent></w:sdt>";
            if (around.Count > 0) read.Before = string.Concat(around.Select(start => document.LiveBlockLocked(live, start).Trim())) + Other;
            if (around.Count - ends + starts is > 0 and int open) read.After = Other + string.Concat(Enumerable.Repeat(Close, open));
            return read.First;

            // that end beside a block, nothing but markup between; -1: something else is there
            int Beside(int block, int step, WordDocumentBlockKind end)
            {
                do block += step; while (block >= 0 && block < _tree.BlockCount && document._blocks.BlockKindOf(block) == WordDocumentBlockKind.Other && IsMarkupBlock(BytesOf(block)));
                return block >= 0 && block < _tree.BlockCount && document._blocks.BlockKindOf(block) == end ? block : -1;
            }
        }

        /// <summary>The bytes of the first block of the next ones being made; null: it is not that.</summary>
        private byte[]? TakenOf(int block)
        {
            MakeAhead();
            return _making.Count > 0 && _making.Peek() is var next && next.Block == block && next.Held.Count > 0 ? next.Held[block - next.First] : null;
        }

        private Paragraphs Take(int block, int lastBlock, ReadOnlySpan<DocxTextChange> here, byte[]? bytes)
        {
            bool isExpected = _making.Count > 0 ? _making.Peek().Block == block : _expected.Count > 0 && _expected.Peek().Block == block;
            if (!isExpected)
            {
                Paragraphs alone = Read(block, lastBlock, here.ToArray(), bytes);
                if (!alone.IsLeft) alone.Make();
                return alone;
            }
            MakeAhead(block, bytes);
            Paragraphs taken = _making.Dequeue();
            _makingBytes -= taken.Size;
            if (taken.HasControl) taken.Make();
            else if (!taken.IsLeft) WaitFor(taken.Making!, Stop);
            return taken;
        }

        /// <summary>Whether the paragraphs from this block on, told (<see cref="Expect"/>), are not made yet: what comes after them can be found meanwhile.</summary>
        public bool IsBeingMade(int block) => _making.Count > 0 && _making.Peek() is var next && next.Block == block && !next.Making!.IsCompleted;

        /// <summary>The next ones told are read and their making begun, as many as <see cref="MadeAhead"/> and <see cref="MadeAheadBytes"/> let.</summary>
        /// <param name="block">The one wanted now, its bytes read (-1: none is).</param>
        public void MakeAhead(int block = -1, byte[]? bytes = null)
        {
            while (_making.Count < MadeAhead && (_making.Count == 0 || _makingBytes < MadeAheadBytes) && _expected.Count > 0)
            {
                (int first, int last, DocxTextChange[] changes, byte[]?[]? found) = _expected.Peek();
                Paragraphs read;
                try { read = Read(first, last, changes, first == block ? bytes : null, found); }
                catch (DocxEditRefusedException) when (first != block) { break; }      // told when its turn comes
                _expected.Dequeue();
                if (read.HasControl || read.IsLeft) read.Making = Task.CompletedTask;      // when its turn comes (Take)
                else LeaveBehind(read.Making = DocxSearchThreads.Run(read.Make));
                _making.Enqueue(read);
                _makingBytes += read.Size = read.Held.Sum(held => (long)held.Length);
            }
        }

        /// <summary>The run takes the place of its blocks in the live body (<paramref name="edit"/>: the same changes, its last block the run's).</summary>
        public DocxEditOutcome Splice(DocxParagraphReplaceEach edit)
        {
            // nothing changes the tree while the run is made (the edit lock): another version means its bytes were made from another text
            if (_tree.Version != _version || !ReferenceEquals(live.Tree, _tree) || _next <= edit.EndBlock)
                throw new InvalidOperationException($"Replace: the body changed while the new text was made (version {_version}, now {live.Tree.Version}; up to block {_next}, not {edit.EndBlock + 1}).");
            static double Ms(long ticks) => ticks * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
            document._stages.Append(FormattableString.Invariant($"(run: read={Ms(_readTicks):0.0} add={Ms(_addTicks):0.0} kept={Ms(_keptTicks):0.0} changes={edit.Changes.Length}{(FineTimings ? " " + _gc.Since() : "")}) "));
            document.Stage("build");
            DocxTextOnlyChanges? texts = _texts.Found(out DocxReplacedRun? run);
            // items came to count and others not, and the index is not brought up to date by the texts: the ones between them have other numbers too
            int[]? changedBlocks = _changed && (texts is not null || _texts.Recounted.Count == 0) ? _changedRanges.Found() : null;
            if (_changed) document.SpliceRunLocked(live, _firstBlock, _next - 1, _builder, texts, changedBlocks, keepsSections: true, run, run is null ? null : _texts.Known);
            return new DocxEditOutcome(_changed, Replaced: edit.Changes.Length - LeftOut) { ChangedBlocks = changedBlocks, LeftOutMatches = LeftOut };
        }

        /// <summary>
        /// Notes a block whose change made it an item of its list or none (<see cref="DocxWindowedDocument.ChangesSectionEndItem(ReadOnlySpan{byte}, ReadOnlySpan{byte})"/>):
        /// the list numbers after it change (<see cref="DocxTextOnlyChanges.Recounted"/>).
        /// </summary>
        private void Renumbers(int block, ReadOnlySpan<byte> before, ReadOnlySpan<byte> after)
        {
            if (document.ChangesSectionEndItem(before, after)) _texts.Recounted.Add(block);
        }

        private byte[] BytesOf(int block)
        {
            long mark = System.Diagnostics.Stopwatch.GetTimestamp(), start = _tree.BlockStartOffset(block);
            byte[] read = live.Read(start, _tree.BlockEndOffset(block) - start);
            _readTicks += System.Diagnostics.Stopwatch.GetTimestamp() - mark;
            return read;
        }

        /// <summary>Under <see cref="VerifiesTreeBounds"/>: the short stretch the find read is the live bytes, its starts the tree's; else a bug.</summary>
        private bool IsShortLive(long start)
        {
            bool same = live.Read(start, _short.Length).AsSpan().SequenceEqual(_short.Written());
            for (int i = 1; same && i < _shortCount; i++) same = _tree.BlockStartOffset(_next + i) - start == _shortStarts[i];
            if (!same) throw new InvalidOperationException($"Replace All: the stretch from block {_next} the find read is not the live body's.");
            return true;
        }

        /// <summary>Under <see cref="VerifiesTreeBounds"/>: a block replaced from other bytes than the live ones is a bug.</summary>
        private static bool MadeNotLive(int block) =>
            throw new InvalidOperationException($"Replace All: block {block}'s live bytes are not the ones the find replaced.");
    }

    /// <summary>Gathers <see cref="DocxTextOnlyChanges"/> block by block, while every changed block keeps all its facts but its text.</summary>
    private sealed class TextOnlyChangesFound(DocxWindowedDocument document)
    {
        // pooled while they grow: how many blocks change is known only at the end
        private int[] _blocks = Rented(256), _bytes = Rented(256), _texts = Rented(256);
        private int _count;
        private readonly List<DocxTextOnlyChanges.HeadingChange> _headings = [];
        private readonly List<DocxTextOnlyChanges.PageChange> _pages = [];
        /// <summary><see cref="DocxTextOnlyChanges.Recounted"/>: told before the block is added.</summary>
        public readonly List<int> Recounted = [];
        private readonly DocxBlockRecordTree? _records = document._index!.RecordsForEdit();
        /// <summary>The changed blocks come in ascending order: their headings and page breaks read by a cursor that moves forward.</summary>
        private DocxBlockRecordTree.HeadingsAndPagesCursor? _recordsAt;
        /// <summary>The blocks that came, went or changed in more than their text; null: too many to follow one by one.</summary>
        private List<DocxReplacedRun.Group>? _groups = [];
        private long _groupBytes;
        private readonly List<DocxReplacedRun.BlankOnes> _blank = [];
        private byte[] _blankStyle = [];

        public bool AreBlank(int first, int count) => _records!.AreBlank(first, count);

        /// <summary>Blank paragraphs that go (<see cref="AreBlank"/>), their bytes in <paramref name="bytes"/>.</summary>
        /// <param name="textBefore">The text of all blocks before them, and <paramref name="start"/> where they start, before the change; <paramref name="length"/>: their bytes in the records.</param>
        public void AddBlank(int first, int count, ReadOnlySpan<byte> bytes, long textBefore, long start, int length)
        {
            _blank.Add(new(first, count, document.MayHoldListItems(bytes, bytes.Length, ref _blankStyle)));
            _blankSums.Add(new(textBefore + _textGrown, start + _bytesGrown, length));
        }

        /// <summary>By how much the texts and bytes of the blocks told so far grew.</summary>
        private long _textGrown, _bytesGrown;
        private readonly List<DocxBlockRecordTree.SumsBefore> _blankSums = [];
        private readonly List<DocxReplacedRun.KnownGroup?> _groupsKnown = [];
        public DocxReplacedRun.Known Known => new(_blankSums.ToArray(), _groupsKnown.ToArray());
        public long TextBefore(int block) => _records!.TextBefore(block);
        public int TextLengthOf(int block) => _records!.TextLengthOf(block);

        /// <summary>False: the index is brought up to date as after any other edit, and nothing more is told.</summary>
        public bool IsKnown => _groups is not null && _records is not null;
        /// <summary>No block came, went or changed in more than its text.</summary>
        public bool IsTextsOnly => IsKnown && _groups!.Count == 0 && _blank.Count == 0;

        /// <summary>Blocks, in order as all of them, that became <paramref name="added"/> others; <paramref name="bytes"/>: theirs, before and after.</summary>
        public void AddGroup(int first, int removed, int added, long bytes, DocxReplacedRun.KnownGroup? known = null)
        {
            if (!IsKnown) return;
            _groupBytes += bytes;
            if (known is { } sums) known = sums with { TextBefore = sums.TextBefore + _textGrown };
            if (_groups!.Count > 0 && _groups[_groups.Count - 1] is var before && before.First + before.Removed == first)
            {
                _groups[_groups.Count - 1] = before with { Removed = before.Removed + removed, Added = before.Added + added };
                _groupsKnown[_groups.Count - 1] = _groupsKnown[_groups.Count - 1] is { } one && known is { } other
                    ? one with { Text = one.Text + other.Text, Length = one.Length + other.Length, ListItems = one.ListItems || other.ListItems } : null;
            }
            else
            {
                _groups.Add(new(first, removed, added));
                _groupsKnown.Add(known);
            }
            // a group taken back is read where it stands, up to a span of the file's body each: with more of them than spans the body would be read more than once, and one scan of it is less
            if (_groups[_groups.Count - 1] is { Removed: 0 } or { Added: 0 } || _groups.Count > Math.Max(LeastGroups, document._live!.Length / DocxRandomAccessIndex.AnchorSpanBytes) || !IsWorthLocal(document._live!.Length, _groupBytes, 0)) _groups = null;
        }

        private DocxBodyBlockScanner Scanned(byte[] bytes) => document.ScanBlocksAlone(bytes, 0, bytes.Length)!;

        /// <summary>
        /// Whether <see cref="Add"/> tells the block by its text alone: also when runs came or went, as with new text behind a bookmark's end that stands last (a book has hundreds of
        /// those, and each told as a block that became another one made the index be read anew from the body, a scan of all of it).
        /// </summary>
        public bool IsTextChange(byte[] before, byte[] after) =>
            DocxTextOnlyChanges.OnlyTextsDiffer(before, after, out _) || HaveSameFacts(Scanned(before), Scanned(after), isRecounted: false) && HaveSameSection(before, after);

        public void Add(int block, byte[] before, byte[] after)
        {
            if (before.AsSpan().SequenceEqual(after)) return;
            DocxBodyBlockScanner? scanned = null;
            if (!DocxTextOnlyChanges.OnlyTextsDiffer(before, after, out int textDelta))
            {
                // runs came or went (a match over several runs): the same facts all the same, when both scan alike
                DocxBodyBlockScanner was = Scanned(before);
                scanned = Scanned(after);
                if (!HaveSameFacts(was, scanned, isRecounted: Recounted.Count > 0 && Recounted[Recounted.Count - 1] == block) || !HaveSameSection(before, after)) { AddGroup(block, 1, 1, before.Length + after.Length); return; }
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
                if (scanned.Headings.Count != (isHeading ? 1 : 0)) { AddGroup(block, 1, 1, beforeLength + after.Length); return; }
            }
            if (pages.Length > 0)
            {
                scanned ??= Scanned(after.ToArray());
                if (scanned.PageAnchors.Count != pages.Length) { AddGroup(block, 1, 1, beforeLength + after.Length); return; }
                for (int i = 0; i < pages.Length; i++)
                    if (scanned.PageAnchors[i].IsAtBlockStart != pages[i]) _pages.Add(new(block, i, !pages[i]));
            }
            if (isHeading && scanned!.Headings[0].Text is var text && text != heading) _headings.Add(new(block, heading!, text));
            if (_count == _blocks.Length || _count == _bytes.Length || _count == _texts.Length)
            {
                Grow(ref _blocks);
                Grow(ref _bytes);
                Grow(ref _texts);
            }
            _blocks[_count] = block;
            _bytes[_count] = after.Length - beforeLength;
            _texts[_count] = textDelta;
            _textGrown += textDelta;
            _bytesGrown += after.Length - beforeLength;
            _count++;
        }

        private static bool HaveSameFacts(DocxBodyBlockScanner a, DocxBodyBlockScanner b, bool isRecounted)
        {
            static string? StyleOf(DocxBodyBlockScanner scanner) => scanner.BlockStyleIds[0] is var style and >= 0 ? scanner.StyleIdTable[style] : null;
            return a.BlockStartOffsets.Count == 1 && b.BlockStartOffsets.Count == 1 && a.BlockStartOffsets[0] == b.BlockStartOffsets[0] && a.BlockKinds[0] == b.BlockKinds[0]
                   && !ReachesOtherBlocks(a) && !ReachesOtherBlocks(b) && StyleOf(a) == StyleOf(b) && (isRecounted || a.ListLabels.CountsAs(b.ListLabels)) && a.LastListPlace == b.LastListPlace
                   && a.SectionLastBlocks.SequenceEqual(b.SectionLastBlocks)
                   && a.NoteReferences.SequenceEqual(b.NoteReferences) && a.BookmarkNames.SequenceEqual(b.BookmarkNames) && a.IndexEntries.SequenceEqual(b.IndexEntries)
                   && a.Counts.SequenceEqual(b.Counts)
                   && a.PageAnchors.Count == b.PageAnchors.Count;
        }

        /// <summary>Whether two versions of a block end the same section, or none: their w:sectPr is the same, byte for byte.</summary>
        private static bool HaveSameSection(byte[] before, byte[] after)
        {
            byte[]? was = SectionPropertiesOf(before, out int count), now = SectionPropertiesOf(after, out int countNow);
            return count == countNow && count <= 1 && (count == 0 || was is not null && now is not null && was.AsSpan().SequenceEqual(now));
        }

        /// <summary>The changes gathered, once; the buffers go back to the pool.</summary>
        /// <param name="run">The same with the blocks that changed in more than their text; null: none did, or too many.</param>
        public DocxTextOnlyChanges? Found(out DocxReplacedRun? run)
        {
            DocxTextOnlyChanges? found = IsKnown ? new DocxTextOnlyChanges(Part(_blocks), Part(_bytes), Part(_texts), _headings.ToArray(), _pages.ToArray(), Recounted.ToArray()) : null;
            foreach (int[] buffer in new[] { _blocks, _bytes, _texts }) System.Buffers.ArrayPool<int>.Shared.Return(buffer);
            _blocks = _bytes = _texts = [];
            run = found is null || IsTextsOnly ? null : new DocxReplacedRun(found, _blank.ToArray(), _groups!.ToArray());
            return run is null ? found : null;
        }

        private int[] Part(int[] values) => values.AsSpan(0, _count).ToArray();

        /// <summary>So many groups are followed in a small document too.</summary>
        private const int LeastGroups = 64;

        private static int[] Rented(int size) => System.Buffers.ArrayPool<int>.Shared.Rent(size);

        private void Grow(ref int[] values)
        {
            int[] grown = Rented(2 * Math.Max(1, _count));
            values.AsSpan(0, _count).CopyTo(grown);
            System.Buffers.ArrayPool<int>.Shared.Return(values);
            values = grown;
        }
    }

    /// <summary>A line end starts a new paragraph; U+2028 (a line break a match took with it, put back) stays a break inside one.</summary>
    private static string[] LinesOf(string text) => text.Replace("\r\n", "\n").Split('\n', '\r').Select(WithBreaks).ToArray();
    private static string WithBreaks(string text) => text.Replace('\u2028', '\n');

    /// <summary>The changes of one paragraph, their places counted from <paramref name="start"/>: one pass, then split at the line ends put in.</summary>
    private static List<string> ReplaceInParagraph(string xml, IReadOnlyList<DocxTextChange> changes, int start, Func<string, DocxParagraphDirection> directionOf)
    {
        if (changes[changes.Count - 1] is { Text.Length: > 0 } end && end.EndOffset == end.Offset && DocxParagraphEditor.RunAtEnd(xml, "") is not null && end.Offset - start == DocxParagraphEditor.Text(xml).Length)
        {
            List<string> made = changes.Count == 1 ? [xml] : ReplaceInParagraph(xml, changes.Take(changes.Count - 1).ToArray(), start, directionOf);
            string own = made[made.Count - 1];
            string[] lines = LinesOf(end.Text);
            made[made.Count - 1] = Directed(WithTextAtEnd(own, lines, out List<string> more), DocxParagraphEditor.Text(own).Length, lines[0].Length);
            for (int line = 1; line < lines.Length; line++) made.Add(Directed(more[line - 1], 0, lines[line].Length));
            return made;

            string Directed(string paragraph, int from, int length) => length == 0 ? paragraph : DocxTextDirection.Directed(paragraph, [(from, length)], directionOf(paragraph), isWhole: true);
        }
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
        string replaced = DocxTextDirection.Replaced(DocxParagraphEditor.ReplaceEach(xml, places), xml, places, directionOf);
        return splits.Count == 0 ? [replaced] : DocxParagraphEditor.SplitAtEach(replaced, splits);
    }

    /// <summary>
    /// The paragraph with new text at its very end, behind what stands there without a place in the text (<see cref="DocxParagraphEditor.RunAtEnd"/>), as in Word (word-replace-over-ends-probe.ps1,
    /// 2026-12-27); <paramref name="more"/>: the paragraphs of the lines after the first.
    /// </summary>
    private static string WithTextAtEnd(string xml, string[] lines, out List<string> more)
    {
        more = [];
        string first = xml;
        if (lines.Length > 1)
        {
            // like it, as an Enter there makes them: split off behind one character, which stays in the first and goes with it
            var places = new List<int> { 1 };
            for (int line = 1; line < lines.Length - 1; line++) places.Add(places[places.Count - 1] + lines[line].Length);
            more = DocxParagraphEditor.SplitAtEach(DocxParagraphEditor.WithContent(xml, _ => DocxParagraphEditor.RunAtEnd(xml, "x" + string.Concat(lines.Skip(1)))!), places);
            // (the last one has the end that was there, with its tracked mark)
            first = more[0];
            more.RemoveAt(0);
        }
        string all = "";
        DocxParagraphEditor.WithContent(xml, content => all = content);
        return DocxParagraphEditor.WithContent(first, _ => all + DocxParagraphEditor.RunAtEnd(xml, lines[0]));
    }

    // ---- The directions of the runs an edit made (DocxTextDirection) ----

    /// <summary>The direction a paragraph style (null: the default one) gives where a paragraph stands: in a table under it that of the table's style (<see cref="CellDirections"/>).</summary>
    private delegate DocxParagraphDirection StyleDirection(string? style);

    /// <summary>The paragraph's direction, and its style's for its runs (<paramref name="ofStyle"/> null: in no table).</summary>
    private DocxParagraphDirection ParagraphDirectionLocked(string paragraphXml, StyleDirection? ofStyle = null) => ParagraphDirection(paragraphXml, ofStyle ?? StyleDirectionLocked);
    private DocxParagraphDirection ParagraphDirectionLocked(string paragraphXml) => ParagraphDirectionLocked(paragraphXml, null);

    /// <summary>
    /// The directions the paragraph styles give in the cells of a table read: under them stands the table's style, its parts for the cell's row and column too, as Word has it
    /// (word-digits-in-hebrew-probe.ps1, ask-table-style-*, ask-first-row-style-*; a numbering style's w:rtl and a character style's count for nothing there: ask-list-style-*, ask-character-off-style-*).
    /// </summary>
    private sealed class CellDirections(DocxWindowedDocument document, DocxTableText text)
    {
        private readonly Dictionary<DocxTableText.Table, DocxTableCellConditions?> _tables = [];

        /// <summary>Null: the table's style has nothing to say of directions (nearly every one).</summary>
        public StyleDirection? Of(DocxTableText.Paragraph paragraph)
        {
            DocxTableText.Table table = paragraph.Cell.Row.Table;
            if (!_tables.TryGetValue(table, out DocxTableCellConditions? conditions))
            {
                if (table.PropertiesStart >= 0) conditions = new DocxTableCellConditions(text, table, document._styles);
                _tables[table] = conditions = conditions is { StyleId: { } styleId } && document._styles.TurnsText(styleId) ? conditions : null;
            }
            if (conditions is null) return null;
            DocxHtml.DocxTableConditions here = conditions.Of(paragraph.Cell);
            return style => document._styles.ResolveParagraphStyleInTable(conditions.StyleId, style, here) is var of ? new(of.IsRightToLeft, of.RunFormatting.IsRightToLeft) : default;
        }
    }

    private DocxParagraphDirection StyleDirectionLocked(string? style) => new(_styles.ResolveParagraphStyle(style).IsRightToLeft, _styles.ResolveParagraphStyle(style).RunFormatting.IsRightToLeft);

    /// <summary>The same for the workers of a Replace All, which the styles' own memory is not for: each style's direction worked out now.</summary>
    private Func<string, DocxParagraphDirection> ParagraphDirectionsLocked()
    {
        var styles = new Dictionary<string, DocxParagraphDirection>(StringComparer.Ordinal);
        foreach ((string id, _) in _styles.AllStyles()) styles[id] = StyleDirectionLocked(id);
        DocxParagraphDirection ofNone = StyleDirectionLocked(null), ofUnknown = new(_styles.DocumentDefaults.IsRightToLeft, _styles.DocumentDefaults.RunFormatting.IsRightToLeft);
        return paragraph => ParagraphDirection(paragraph, style => style is null ? ofNone : styles.TryGetValue(style, out DocxParagraphDirection direction) ? direction : ofUnknown);
    }

    private static DocxParagraphDirection ParagraphDirection(string paragraphXml, StyleDirection ofStyle)
    {
        if (paragraphXml.IndexOf("pPr", StringComparison.Ordinal) < 0) return ofStyle(null);
        string prefix = DocxParagraphPropertyXml.PrefixOf(paragraphXml);
        DocxParagraphDirection direction = ofStyle(DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(paragraphXml, "pStyle"), prefix + "val"));
        return DocxParagraphPropertyXml.Child(paragraphXml, "bidi") is { } bidi ? direction with { IsRightToLeft = DocxParagraphPropertyXml.Attribute(bidi, prefix + "val") is not ("0" or "false" or "off") } : direction;
    }

    /// <summary>The paragraphs an edit made, with the directions of the runs of the <paramref name="lines"/> put in at <paramref name="offset"/> of the first (<see cref="DocxTextDirection"/>).</summary>
    private void DirectLinesLocked(List<string> made, int offset, IReadOnlyList<string> lines, int typedBefore = 0, StyleDirection? ofStyle = null)
    {
        DocxDirectionCutter? cutter = null;
        for (int i = 0; i < made.Count && i < lines.Count; i++)
        {
            // (what was typed before an Enter ends its paragraph: nothing comes behind it)
            if (lines[i].Length == 0 && (i > 0 || typedBefore == 0 || lines.Count > 1)) continue;
            if (i > 0 && (cutter ??= new DocxDirectionCutter(paragraph => ParagraphDirectionLocked(paragraph, ofStyle))).CutLine(made[i], lines[i]) is { } cut) { made[i] = cut; continue; }
            made[i] = DocxTextDirection.Directed(made[i], [i == 0 ? (offset - typedBefore, typedBefore + lines[i].Length) : (0, lines[i].Length)], ParagraphDirectionLocked(made[i], ofStyle), isWhole: lines.Count > 1, i == 0 ? typedBefore : 0);
        }
    }

    /// <summary>The same for text typed in one paragraph.</summary>
    private string DirectedLocked(string made, int offset, string text, int typedBefore, StyleDirection? ofStyle = null) =>
        text.Length + typedBefore == 0 ? made : DocxTextDirection.Directed(made, [(offset - typedBefore, typedBefore + text.Length)], ParagraphDirectionLocked(made, ofStyle), isWhole: false, typedBefore);

    /// <summary>Text typed on in one place, up to where the last key left the caret: a paragraph of the body (or a table's text), of a note (its ordinal), or of a header or footer (its part). <c>Step</c>: the undo step it left.</summary>
    internal readonly record struct TypedOn(int Block, int Note, string? Part, int Paragraph, int From, int To, long Step);
    private TypedOn? _typedOn;

    /// <summary>The last undo step: this document's own, or the one a history taken over across a save ends with.</summary>
    private long? LastStepLocked() => _live is { } live ? live.NextUndo?.Id : _carried is { Undo: { Length: > 0 } undo } ? undo[0].Id : null;

    /// <summary>
    /// The edit with what was typed right before it since the caret was put there (<see cref="DocxParagraphEdit.TypedBefore"/>), and that place moved on with it. Any other edit, and an undo or a redo, ends it:
    /// the last undo step is another then. A save does not: the notebook saves by itself while its user types, and the copy opened after it takes this over with the history (<see cref="DocxEditHistory"/>). The page's continuesUndoStep does not tell this: a letter after a space is a step of its own (VS Code's), and so is a key after a Backspace.
    /// </summary>
    private DocxParagraphEdit TypedOnLocked(int block, DocxParagraphEdit edit)
    {
        TypedOn? on = _typedOn is { } last && LastStepLocked() == last.Step ? last : null;
        _typedOn = null;
        bool IsIn(string? part, int note, int paragraph) => on is { } at && (at.Part, at.Note, at.Paragraph) == (part, note, paragraph) && (part is not null || at.Block == block);
        int Typed(string? part, int note, int paragraph, int offset, int length, string text)
        {
            // (what is deleted behind the caret changes what stands there)
            bool goesOn = IsIn(part, note, paragraph) && offset >= on!.Value.From && (on.Value.To == offset + length && (length == 0 || text.Length == 0) || on.Value.To == offset && text.Length == 0);
            int from = goesOn ? on!.Value.From : offset;
            on = new(block, note, part, paragraph, from, offset + text.Length, 0);
            // (a digit turns the space before it too, and a Backspace leaves a space last again: all typed since the caret was put there is decided anew)
            return goesOn ? offset - from : 0;
        }
        // what any other edit puts at the caret, or joins there, comes to stand behind what was typed: that is decided with it, and the typing is over
        DocxParagraphEdit Behind(string? part, int note, int paragraph, DocxParagraphEdit other)
        {
            int before = 0;
            if (IsIn(part, note, paragraph))
            {
                int? at = other switch
                {
                    DocxParagraphReplaceRange range => range.Offset,
                    DocxParagraphReplaceRangeFormatted range => range.Offset,
                    DocxParagraphInsertNote insert => insert.Offset,
                    DocxInsertField insert => insert.Offset,
                    DocxParagraphJoinNext => DocxParagraphEditor.Text(CurrentBlockXmlLocked(block), keepsCodes: true).Length,
                    _ => null,
                };
                if (at == on!.Value.To) before = on.Value.To - on.Value.From;
            }
            on = null;
            return other.TypedBefore == before ? other : other with { TypedBefore = before };
        }
        DocxNoteStep[] Steps(string? part, int note, DocxNoteStep[] steps) => Array.ConvertAll(steps, step => step with
        {
            Edit = step.Edit is DocxParagraphReplaceRange { Lines: { Length: 1 } lines } range && range.EndBlock == step.Paragraph
                ? range with { TypedBefore = Typed(part, note, range.EndBlock, range.Offset, range.EndOffset - range.Offset, lines[0]) } : Behind(part, note, step.Paragraph, step.Edit),
        });
        edit = edit switch
        {
            DocxParagraphReplaceText replace => replace with { TypedBefore = Typed(null, -1, 0, replace.Offset, replace.Length, replace.Text) },
            DocxParagraphEditNote note => note with { Steps = Steps(null, note.Ordinal, note.Steps) },
            DocxEditHeaderFooter header => header with { Steps = Steps(header.PartName, -1, header.Steps) },
            _ => Behind(null, -1, 0, edit),
        };
        _typedOn = on;
        return edit;
    }

    /// <summary>The typing was made: what is typed next goes on from it while its undo step is the last.</summary>
    private void TypedLocked(bool isMade) => _typedOn = isMade && _typedOn is { } on && LastStepLocked() is { } step ? on with { Step = step } : null;

    /// <summary>So many paragraphs are worth a thread of their own.</summary>
    private static int ParagraphsOfOneThread => ParagraphsOfOneThreadForTest ?? 64;
    internal static int? ParagraphsOfOneThreadForTest;

    /// <summary>A paragraph's part in the paragraphs made: what the changes leave of it, its text's length, and the new texts in it. <paramref name="IsContent"/>: no paragraph, only what a removed one leaves. <paramref name="After"/>: new text for its end, nothing of its own
    /// text being left: it goes on from the text before it.</summary>
    private readonly record struct ParagraphPart(string Xml, int Length, (int From, int Length)[] New, bool IsContent = false, string? After = null);

    /// <summary>
    /// The paragraphs with the changes made, a cost by their size: each is read and written by itself, several at once, and those that become one are joined in one go (one join after the other would
    /// read and write again what is joined so far).
    /// <para>A line end in the new text is the end of a paragraph like the one the match begins in, and what comes after the match stays in its own paragraph, with its properties, as Word has it
    /// (word-replace-paragraph-ends-probe.ps1, 2026-12-27). Of paragraphs joined the first one's properties stay, or the last one's when the match begins where that paragraph does and something of
    /// the last is behind it, whatever the new text is, one match after the other: LibreOffice, sw/source/core/doc/docedt.cxx sw_GetJoinFlags, asked by DocumentContentOperationsManager.cxx ReplaceRangeImpl before
    /// the new text goes in, and sw_JoinText. Word gave the last one's wherever it was asked (NOTES.md).</para>
    /// </summary>
    private static List<string> ReplaceInParagraphs(List<byte[]> paragraphs, DocxTextChange[] changes, int firstBlock, Func<string, DocxParagraphDirection> directionOf)
    {
        int count = paragraphs.Count;
        var own = new List<DocxTextChange>?[count];      // of each: the changes that begin in it
        var starts = new int[count];      // from where on it is left, by a change that began before it; -1: none goes into it, -2: one goes over all of it
        for (int i = 0; i < count; i++) starts[i] = -1;
        foreach (DocxTextChange change in changes)
        {
            (own[change.Block - firstBlock] ??= []).Add(change);
            for (int i = change.Block + 1; i < change.EndBlock; i++) starts[i - firstBlock] = -2;
            if (change.EndBlock > change.Block && change.EndBlock - firstBlock < count) starts[change.EndBlock - firstBlock] = change.EndOffset;      // (else it is as it is: LastChangedBlock)
        }
        // one that is joined ends a section: so does what is made of them, at its end (Word: "two^p" replaced where the next paragraph is the break alone); no change goes over its own end (Paragraphs.Make)
        var sectionBreaks = new string?[count];
        // of each: the paragraphs it becomes; the last of them goes on into the next one when a change goes over its end (that of a line end put in there: its new text after it, if any)
        var parts = new List<ParagraphPart>[count];
        bool GoesOver(int i) => own[i] is { } here && here[here.Count - 1] is var change && change.EndBlock > change.Block;
        bool IsEnded(int i) => GoesOver(i) && HasLineEnd(own[i]![own[i]!.Count - 1].Text);
        void Part(int i)
        {
            bool goesOver = GoesOver(i);
            if (starts[i] != -2 && goesOver && !IsEnded(i) && QuickPart(paragraphs[i], own[i]!, Math.Max(0, starts[i])) is { } quick) { parts[i] = [quick]; return; }
            string xml = Encoding.UTF8.GetString(paragraphs[i]);
            // the end of a bookmark or a comment's range between two of them: in the paragraph made, where their end was; between them as it is when that stays
            if (IsMarkupBlock(paragraphs[i]) || IsEmptyControlBlock(paragraphs[i])) { parts[i] = [starts[i] == -2 ? new(xml.TrimEnd(), 0, [], IsContent: true) : new(xml, 0, [])]; return; }
            if (starts[i] == -2) { parts[i] = [new(DocxTakenOutParagraphs.WhatStays(xml, keepsObjects: true), 0, [], IsContent: true)]; return; }
            if (own[i] is null && starts[i] < 0) { parts[i] = [new(xml, 0, [])]; return; }
            if (starts[i] >= 0 && SectionBreakOf(xml) is { } sectionBreak) (sectionBreaks[i], xml) = (sectionBreak, DocxParagraphPropertyXml.SetChild(xml, "sectPr", null));
            int start = Math.Max(0, starts[i]), length = DocxParagraphEditor.Text(xml).Length, now = length;
            var made = new List<(int From, int Length)>();
            var splits = new List<int>();
            // new text at the end or where that was, and something without a place in the text before it (a note's mark, an insertion, a control in the text): behind that, as in Word
            string[]? atEnd = own[i] is { } begun && begun[begun.Count - 1] is { Text.Length: > 0 } over && over.Offset == length && DocxParagraphEditor.RunAtEnd(xml, "") is not null ? LinesOf(over.Text) : null;
            List<string>? endPieces = null;
            // (a line end put in last is the paragraph's own)
            if (atEnd is { Length: > 1 } && goesOver && atEnd[atEnd.Length - 1].Length == 0) atEnd = atEnd.Take(atEnd.Length - 1).ToArray();
            if (atEnd is not null) xml = WithTextAtEnd(xml, atEnd, out endPieces);
            // nothing of its text left before the new one: that goes on from the text of the paragraph before (below); two of them in one without a text, behind a control (CellChanges.Cut)
            string? after = goesOver && atEnd is null && start == length && own[i]![0].Offset == length && !DocxParagraphEditor.HasOtherAtEdge(xml, isEnd: true) && string.Concat(own[i]!.Select(change => change.Text)) is { Length: > 0 } alone ? alone : null;
            if (after is null && own[i] is { } here)
            {
                var places = new List<(int From, int To, string Text)>(here.Count);
                for (int k = 0; k < here.Count; k++)
                {
                    DocxTextChange change = here[k];
                    int to = change.EndBlock > change.Block ? length : change.EndOffset, at = change.Offset + now - length;
                    string[] lines = LinesOf(change.Text);
                    for (int line = 0, end = at; line < lines.Length - 1; line++) splits.Add(end += lines[line].Length);
                    string text = lines.Length == 1 ? lines[0] : string.Concat(lines);
                    if (to == change.Offset && text.Length == 0) continue;
                    // (only the last one can be the text at the end: in a paragraph without text the one before it is at the same place)
                    if (atEnd is null || k < here.Count - 1) places.Add((change.Offset, to, text));
                    if (text.Length > 0) made.Add((at - start, text.Length));
                    now += text.Length - (to - change.Offset);
                }
                if (places.Count > 0) xml = DocxParagraphEditor.ReplaceEach(xml, places);
            }
            int ownLength = now - (atEnd is null ? 0 : atEnd.Skip(1).Sum(line => line.Length));
            if (goesOver) xml = DocxParagraphEditor.TrimmedForJoin(xml, ownLength, ownLength, ownLength, isFirst: true);
            if (starts[i] >= 0) xml = DocxParagraphEditor.TrimmedForJoin(xml, 0, start, ownLength, isFirst: false);
            now -= start;
            // nothing after the last line end: the next paragraph is as it is
            bool isEndedHere = goesOver && splits.Count > 0 && splits[splits.Count - 1] - start == now && IsEnded(i);
            if (isEndedHere) splits.RemoveAt(splits.Count - 1);
            if (splits.Count == 0) parts[i] = [new(xml, now, made.ToArray(), After: after)];
            else
            {
                int inText = atEnd is null ? splits.Count : splits.Count - (atEnd.Length - 1);
                List<string> pieces = DocxParagraphEditor.SplitAtEach(xml, splits.GetRange(0, inText).ConvertAll(split => split - start));
                if (endPieces is not null) pieces.AddRange(endPieces.Take(splits.Count - inText));
                parts[i] = new(pieces.Count + 1);
                for (int k = 0, from = 0; k < pieces.Count; k++)
                {
                    int to = k < splits.Count ? splits[k] - start : now;
                    parts[i].Add(new(pieces[k], to - from, made.Where(place => place.From < to && place.From + place.Length > from).Select(place => (Math.Max(place.From, from) - from, Math.Min(place.From + place.Length, to) - Math.Max(place.From, from))).ToArray()));
                    from = to;
                }
            }
            if (isEndedHere) parts[i].Add(default);
        }
        if (count < 2 * ParagraphsOfOneThread) for (int i = 0; i < count; i++) Part(i);
        else
        {
            var threads = new Task[(count + ParagraphsOfOneThread - 1) / ParagraphsOfOneThread];
            for (int k = 0; k < threads.Length; k++)
            {
                int first = k * ParagraphsOfOneThread;
                LeaveBehind(threads[k] = DocxSearchThreads.Run(() => { for (int i = first; i < Math.Min(count, first + ParagraphsOfOneThread); i++) Part(i); }));
            }
            foreach (Task thread in threads) thread.GetAwaiter().GetResult();
        }
        var result = new List<string>(count);
        var joined = new List<ParagraphPart>();      // those that become one paragraph
        // the last of them with a text, and new text to go on from it, nothing being between the two (one insertion for many: a cost by their size)
        int lastText = -1;
        var onFromLast = new StringBuilder();
        bool isBetween = false;
        // whose properties the paragraph being joined has (its place in them), or the next one's; and whether something stands in it before the next match
        int holder = -1;
        bool isNextHolder = false, hasBefore = false;
        for (int i = 0; i < count; i++)
        {
            if (parts[i][0].After is { } ended && HasLineEnd(ended)) parts[i] = WithLines(parts[i][0], LinesOf(ended));
            for (int k = 0; k < parts[i].Count; k++)
            {
                if (k > 0) End();
                ParagraphPart part = parts[i][k];
                if (part.Xml is null) continue;
                bool isAfterEnd = k > 0 && k == parts[i].Count - 1 && IsEnded(i);
                if (part.After is { } text) part = GoesOn(part, WithBreaks(text));
                else isBetween |= lastText >= 0 && part.Length == 0 && (starts[i] == -2 || GoesOver(i)) && !HoldsNothing(part);
                if (part.Length > 0) (_, lastText, isBetween) = (PutOn(), joined.Count, false);
                joined.Add(isAfterEnd ? part with { Xml = DocxParagraphEditor.JoinedContent(part.Xml), IsContent = true } : part);
                if (!joined[joined.Count - 1].IsContent && (holder < 0 || isNextHolder)) (holder, isNextHolder) = (joined.Count - 1, false);
                if (k == parts[i].Count - 1 && GoesOver(i) && !IsEnded(i)) JoinsOn(i, part.Length);
                else hasBefore |= part.Length > 0;
            }
            if (starts[i] == -2 || GoesOver(i)) continue;
            End();
            if (sectionBreaks[i] is { } sectionBreak) result[result.Count - 1] = DocxParagraphPropertyXml.SetChild(result[result.Count - 1], "sectPr", sectionBreak);
        }
        // what a removed paragraph leaves, the one after it not among these: at the end of the one before
        if (joined.Count > 0 && joined.Exists(part => part.Xml.Length > 0)) result[result.Count - 1] = DocxParagraphEditor.JoinContents(result[result.Count - 1], joined.Select(part => part.Xml), result[result.Count - 1]);
        return result;

        // the match that joins paragraph i with the one it ends in (sw_GetJoinFlags)
        void JoinsOn(int i, int length)
        {
            DocxTextChange change = own[i]![own[i]!.Count - 1];
            hasBefore |= length > change.Text.Length;
            if (!hasBefore)
            {
                // (what has no place in the text and stays, before the match or in it)
                string first = Encoding.UTF8.GetString(paragraphs[i]);
                hasBefore = DocxParagraphEditor.HasOtherAtEdge(first, isEnd: false) || DocxParagraphEditor.HasOtherAtEdge(first, isEnd: true);
            }
            if (!hasBefore)
            {
                string next = Encoding.UTF8.GetString(paragraphs[change.EndBlock - firstBlock]);
                isNextHolder = change.EndOffset < DocxParagraphEditor.Text(next).Length || DocxParagraphEditor.HasOtherAtEdge(next, isEnd: true);
            }
            hasBefore |= change.Text.Length > 0;
        }
        // Text put in at the end of what is joined so far looks as the last text there, as if typed on; with none before it, as its own paragraph's mark (LibreOffice: InsertString at the end of the joined
        // paragraph, whose attributes end there and grow, ndtxt.cxx SwTextNode::InsertText; measured, NOTES.md)
        ParagraphPart GoesOn(ParagraphPart part, string text)
        {
            if (lastText < 0)
            {
                // (behind a bookmark there)
                string typed = DocxRunEditor.HasRuns(part.Xml) ? DocxParagraphEditor.ReplaceEach(part.Xml, [(0, 0, text)]) : DocxParagraphEditor.WithContent(part.Xml, content => content + DocxParagraphEditor.RunLikeLast(part.Xml, text));
                return part with { Xml = typed, Length = text.Length, New = [(0, text.Length)], After = null };
            }
            isBetween |= !HoldsNothing(part);
            if (!isBetween) { onFromLast.Append(text); return part with { After = null }; }
            // (behind a bookmark's end between them)
            string run = DocxParagraphEditor.RunLikeLast(ParagraphOf(joined[lastText]), text);
            return part with { Xml = DocxParagraphEditor.WithContent(part.Xml, content => content + run), Length = text.Length, New = [(0, text.Length)], After = null };
        }
        bool PutOn()
        {
            if (onFromLast.Length == 0) return false;
            ParagraphPart last = joined[lastText];
            string text = onFromLast.ToString();
            onFromLast.Clear();
            string xml = ParagraphOf(last);
            xml = DocxParagraphEditor.RunAtEnd(xml, "") is null ? DocxParagraphEditor.ReplaceEach(xml, [(last.Length, last.Length, text)]) : WithTextAtEnd(xml, [text], out _);
            if (last.IsContent) xml = DocxParagraphEditor.JoinedContent(xml);
            (int from, int length) = last.New.Length > 0 ? last.New[last.New.Length - 1] : (0, 0);
            (int, int)[] places = length > 0 && from + length == last.Length ? [.. last.New.Take(last.New.Length - 1), (from, length + text.Length)] : [.. last.New, (last.Length, text.Length)];
            joined[lastText] = last with { Xml = xml, Length = last.Length + text.Length, New = places };
            return true;
        }
        // new text with line ends in it: its first line goes on from the text before, the others look the same, in paragraphs like the part's own; the last goes into the paragraph after it
        List<ParagraphPart> WithLines(ParagraphPart part, string[] lines)
        {
            string like = lastText < 0 ? part.Xml : ParagraphOf(joined[lastText]);
            bool isEndedHere = lines[lines.Length - 1].Length == 0;
            if (isEndedHere) lines = lines.Take(lines.Length - 1).ToArray();
            var made = new List<ParagraphPart> { part with { After = lines[0].Length > 0 ? lines[0] : null } };
            if (lines.Length > 1)
            {
                // (split off behind one character, as WithTextAtEnd does)
                var places = new List<int> { 1 };
                for (int line = 1; line < lines.Length - 1; line++) places.Add(places[places.Count - 1] + lines[line].Length);
                List<string> pieces = DocxParagraphEditor.SplitAtEach(DocxParagraphEditor.WithContent(part.Xml, _ => DocxParagraphEditor.RunLikeLast(like, "x" + string.Concat(lines.Skip(1)))), places);
                // (the end that was there, with its tracked mark, is the last one's)
                string own = "";
                DocxParagraphEditor.WithContent(part.Xml, content => own = content);
                made[0] = made[0] with { Xml = DocxParagraphEditor.WithContent(pieces[0], _ => own) };
                for (int line = 1; line < lines.Length; line++) made.Add(new(pieces[line], lines[line].Length, lines[line].Length > 0 ? [(0, lines[line].Length)] : []));
            }
            if (isEndedHere) made.Add(default);
            return made;
        }
        static string ParagraphOf(ParagraphPart part) => part.IsContent ? "<w:p>" + part.Xml + "</w:p>" : part.Xml;
        // (an empty run is nothing)
        static bool HoldsNothing(ParagraphPart part) => part.Xml.Length == 0 || DocxParagraphEditor.JoinedContent(ParagraphOf(part), withoutEmptyRuns: true).Length == 0;
        static string Joined(List<ParagraphPart> joined, int holder)
        {
            if (joined.Count == 1 && !joined[0].IsContent) return joined[0].Xml;
            int first = joined.FindIndex(part => !part.IsContent);
            string made = DocxParagraphEditor.JoinContents(joined[first].Xml, joined.Skip(first + 1).Select(part => part.IsContent ? part.Xml : DocxParagraphEditor.JoinedContent(part.Xml)), joined[Math.Max(first, holder)].Xml,
                string.Concat(joined.Take(first).Select(part => part.Xml)), takesLast: holder > first);
            // its end is the last one's
            return joined[joined.Count - 1].IsContent ? made : DocxParagraphEditor.WithMarkOf(made, joined[joined.Count - 1].Xml);
        }
        void End()
        {
            PutOn();
            string made = Joined(joined, holder);
            (holder, isNextHolder, hasBefore, lastText, isBetween) = (-1, false, false, -1, false);
            var places = new List<(int From, int Length)>();
            int start = 0;
            foreach (ParagraphPart part in joined)
            {
                foreach ((int from, int length) in part.New) places.Add((start + from, length));
                start += part.Length;
            }
            result.Add(places.Count == 0 ? made : DocxTextDirection.Directed(made, places, directionOf(made), isWhole: true));
            joined.Clear();
        }
    }

    /// <summary>One thread's own, for <see cref="QuickPart"/>.</summary>
    private sealed class PartReader
    {
        [ThreadStatic] private static PartReader? _own;
        public static PartReader Own => _own ??= new();
        public char[] Chars = System.Buffers.ArrayPool<char>.Shared.Rent(4096);
        public readonly DocxParagraphText.Pieces Pieces = new();
        public readonly DocxByteWriter Writer = new();
    }

    /// <summary>
    /// The part of a paragraph whose end goes, its changes made in its bytes (most paragraphs), from <paramref name="start"/> of its text on; the directions of the new text are for the joined paragraph.
    /// Null: it is read whole.
    /// </summary>
    private static ParagraphPart? QuickPart(byte[] paragraph, List<DocxTextChange> here, int start)
    {
        ReadOnlySpan<byte> bytes = paragraph;
        // what goes without a text of its own (DocxParagraphEditor.TrimmedForJoin), and the end of a section
        if (bytes.IndexOf("eference"u8) >= 0 || bytes.IndexOf("hyperlink"u8) >= 0 || bytes.IndexOf("fld"u8) >= 0 || bytes.IndexOf("sectPr"u8) >= 0) return null;
        if (DocxParagraphText.MayHoldUnplaced(bytes)) return null;
        if (here[here.Count - 1].Text.Length > 0 && !DocxParagraphText.EndsInText(bytes)) return null;
        PartReader reader = PartReader.Own;
        reader.Pieces.Clear();
        if (!DocxParagraphText.TryReadChars(paragraph, 0, paragraph.Length, ref reader.Chars, out int length, out _, reader.Pieces) || length <= 0) return null;
        var places = new List<DocxTextChange>(here.Count + 1);
        var made = new List<(int From, int Length)>(here.Count);
        int block = here[0].Block, moved = -start;
        if (start > 0) places.Add(new DocxTextChange(block, 0, block, start, ""));
        foreach (DocxTextChange change in here)
        {
            int to = change.EndBlock > block ? length : change.EndOffset;
            if (change.Text.Length > 0) made.Add((change.Offset + moved, change.Text.Length));
            moved += change.Text.Length - (to - change.Offset);
            if (to > change.Offset) places.Add(change with { EndBlock = block, EndOffset = to });
            else if (change.Text.Length == 0) continue;
            // put in at the end: with the last character, in its run
            else if (change.Offset < length || (places.Count > 0 && places[places.Count - 1].EndOffset == length)) return null;
            else places.Add(new DocxTextChange(block, length - 1, block, length, reader.Chars[length - 1] + change.Text));
        }
        if (places.Count == 0) return new(Encoding.UTF8.GetString(paragraph), length, []);
        if (!DocxParagraphText.TryReplaceEach(bytes, reader.Chars, reader.Pieces, places.ToArray(), null, reader.Writer, out _)) return null;
        ReadOnlySpan<byte> written = reader.Writer.Written();
#if NETFRAMEWORK
        return new(Encoding.UTF8.GetString(written.ToArray()), length + moved, made.ToArray());
#else
        return new(Encoding.UTF8.GetString(written), length + moved, made.ToArray());
#endif
    }

    private static string? SectionBreakOf(byte[] paragraph) => paragraph.AsSpan().IndexOf("sectPr"u8) < 0 ? null : SectionBreakOf(Encoding.UTF8.GetString(paragraph));
    private static string? SectionBreakOf(string paragraph) => paragraph.IndexOf("sectPr", StringComparison.Ordinal) < 0 ? null : DocxParagraphPropertyXml.Child(paragraph, "sectPr");
    private static bool HasLineEnd(string text) => text.IndexOfAny(['\n', '\r']) >= 0;

    /// <summary>
    /// The changes of a table, or a content control, made: it is read once and written once, so the cost goes by its size, not by its size for every change. The paragraphs of one cell that changes run over
    /// are made as the body's are (<see cref="ReplaceInParagraphs"/>), those of the content controls among them too (<see cref="ReplaceOverControls"/>). <paramref name="leftOut"/> takes the changes that
    /// cannot be made (<see cref="CellChanges"/>); null: that was decided, for these are parts of changes that are made.
    /// </summary>
    private string ReplaceInTable(string tableXml, ReadOnlySpan<DocxTextChange> changes, List<DocxTextChange> leftOut, int rowsBefore = 0, int rowsAfter = 0, List<(int From, int To)>? inText = null) =>
        ReplaceInTable(DocxTableText.Read(tableXml), changes, leftOut, rowsBefore, rowsAfter, inText);

    private string ReplaceInTable(DocxTableText table, ReadOnlySpan<DocxTextChange> changes, List<DocxTextChange>? leftOut, int rowsBefore = 0, int rowsAfter = 0, List<(int From, int To)>? inText = null, List<(int Start, int End)>? gone = null)
    {
        string tableXml = table.Xml;
        (table.Root.RowsBefore, table.Root.RowsAfter) = (rowsBefore, rowsAfter);
        var directions = new CellDirections(this, table);
        var replacements = new List<(int start, int end, string xml)>();
        // the changes, by paragraph, of the paragraphs from groupFirst to groupLast: one, or those of a cell that changes join
        var group = new List<DocxTextChange>();
        int groupFirst = 0, groupLast = -1;
        foreach (DocxTextChange own in CellChanges.Of(table, changes, leftOut))
        {
            if (own.Block > groupLast) { MakeGroup(); groupFirst = own.Block; }
            groupLast = own.EndBlock;
            group.Add(own);
        }
        MakeGroup();
        return DocxTableEditor.Splice(tableXml, replacements);

        void MakeGroup()
        {
            if (group.Count == 0) return;
            DocxTableText.Paragraph first = table.Paragraphs[groupFirst];
            StyleDirection? ofStyle = directions.Of(first);
            Func<string, DocxParagraphDirection> directionOf = made => ParagraphDirectionLocked(made, ofStyle);
            if (groupLast == groupFirst) replacements.Add((first.Start, first.End, string.Concat(ReplaceInParagraph(table.XmlOf(first), group, 0, directionOf))));
            else
            {
                // the paragraphs that go together, and the content controls that go with them whole: each of these is one of them
                DocxTableText.Control? around = first.Control;
                while (around is not null && around.LastParagraph < groupLast) around = around.Parent;
                var parts = new List<(int Start, int End, int First, int Last, bool IsControl)>();
                for (int i = groupFirst; i <= groupLast; i = parts[parts.Count - 1].Last + 1)
                {
                    DocxTableText.Control? inner = table.Paragraphs[i].Control;
                    while (inner is not null && !ReferenceEquals(inner, around) && !ReferenceEquals(inner.Parent, around)) inner = inner.Parent;
                    parts.Add(inner is null || ReferenceEquals(inner, around) ? (table.Paragraphs[i].Start, table.Paragraphs[i].End, i, i, false) : (inner.Start, inner.End, inner.FirstParagraph, inner.LastParagraph, true));
                }
                List<DocxTextChange> made = group;
                var held = new List<string>(parts.Count);
                if (!parts.Exists(part => part.IsControl)) held.AddRange(parts.Select(part => table.XmlOf(table.Paragraphs[part.First])));
                else
                {
                    made = ReplaceOverControls(table, parts, group, held, inText);
                    gone?.AddRange(parts.Where(part => part.IsControl).Select(part => (part.Start, part.End)));
                }
                // what lies between two of them (the ends of bookmarks and the like) goes where the second one begins, inside the paragraph made, behind new text for the end before it: so Word saves it
                // (word-replace-over-ends-probe.ps1, "bookmark's end between the paragraphs")
                for (int i = 0; i < parts.Count - 1; i++)
                {
                    int gap = parts[i].End, length = parts[i + 1].Start - gap;
                    if (length > 0 && tableXml.AsSpan(gap, length).IndexOf('<') >= 0) held[i + 1] = DocxParagraphEditor.WithContent(held[i + 1], content => tableXml.Substring(gap, length) + content);
                }
                int at = parts[0].IsControl || parts.Exists(part => part.IsControl) ? 0 : groupFirst;
                replacements.Add((parts[0].Start, parts[parts.Count - 1].End, string.Concat(ReplaceInParagraphs(held.ConvertAll(Encoding.UTF8.GetBytes), made.ToArray(), at, directionOf))));
            }
            group.Clear();
        }
    }

    /// <summary>
    /// Blocks of the body that changes run over, an end of a content control among them: as the paragraphs of one that would hold them all (<see cref="ReplaceInTable(string, ReadOnlySpan{DocxTextChange}, List{DocxTextChange}, int, int)"/>).
    /// <paramref name="before"/>, <paramref name="after"/>: the controls round them that have more in them (<c>Paragraphs.Before</c>). <paramref name="gone"/> takes the blocks that are none any more (<see cref="KeptPlaces"/>).
    /// </summary>
    private List<string> ReplaceOverBlocks(List<byte[]> blocks, DocxTextChange[] changes, int firstBlock, string before, string after, List<DocxTextChange> leftOut, List<(int Block, int From, int To)> inText, List<int> gone)
    {
        const string Close = "</w:sdtContent></w:sdt>";
        string open = "<w:sdt><w:sdtContent>" + before;
        int count = blocks.Count;
        DocxTextChange end = changes[changes.Length - 1];
        // over the last one's end (bookmarks may stand between it and the next), and it ends a section: left (Paragraphs.Make; the ends between them: ReplaceInTable)
        if (end.EndBlock == firstBlock + count && SectionBreakOf(blocks.FindLast(block => IsParagraphBlock(block))!) is not null)
        {
            leftOut.Add(end);
            return changes.Length == 1 ? blocks.ConvertAll(Encoding.UTF8.GetString) : ReplaceOverBlocks(blocks, changes.AsSpan(0, changes.Length - 1).ToArray(), firstBlock, before, after, leftOut, inText, gone);
        }
        // only empty paragraphs go, and their own ends, behind a line end that stays
        if (end.EndBlock == firstBlock + count && before.Length + after.Length == 0 && end.Text is "\n" or "\r" && end.Block < firstBlock + count - 1 && end.Offset == LengthOf(end.Block)
            && blocks.Skip(end.Block - firstBlock + 1).All(block => LeavesNothing(block) || IsMarkupBlock(block)))
        {
            List<byte[]> blank = blocks.GetRange(end.Block - firstBlock + 1, firstBlock + count - 1 - end.Block);
            DocxTextChange[] others = changes.AsSpan(0, changes.Length - 1).ToArray();
            List<byte[]> stay = blocks.GetRange(0, end.Block - firstBlock + 1);
            List<string> made = others.Length == 0 ? stay.ConvertAll(Encoding.UTF8.GetString) : ReplaceOverBlocks(stay, others, firstBlock, before, after, leftOut, inText, gone);
            made.AddRange(blank.Where(block => IsMarkupBlock(block)).Select(Encoding.UTF8.GetString));
            return made;
        }
        var xml = new StringBuilder(open);
        var starts = new int[count];
        for (int i = 0; i < count; i++)
        {
            starts[i] = xml.Length;
            xml.Append(Encoding.UTF8.GetString(blocks[i]));
        }
        DocxTableText table = DocxTableText.Read(xml.Append(after).Append(Close).ToString(), takesAnyParagraph: true);
        int length = table.Text.Length, ended = xml.Length - Close.Length - after.Length;
        if (table.Paragraphs.FindLast(paragraph => paragraph.Start < ended) is { } lastOwn) length = lastOwn.TextEnd;
        var texts = new int[count];      // where each one's text begins
        for (int i = 0, paragraph = 0; i < count; i++)
        {
            while (paragraph < table.Paragraphs.Count && table.Paragraphs[paragraph].Start < starts[i]) paragraph++;
            texts[i] = paragraph < table.Paragraphs.Count ? table.Paragraphs[paragraph].TextStart : length;
        }
        var own = new DocxTextChange[changes.Length];
        for (int i = 0; i < own.Length; i++)
        {
            DocxTextChange change = changes[i];
            // the last one's text ends with the line end that is there (LastChangedBlock)
            bool isEnd = change.EndBlock >= firstBlock + count;
            string text = !isEnd ? change.Text : change.Text.Substring(0, change.Text.Length - (change.Text.EndsWith("\r\n", StringComparison.Ordinal) ? 2 : 1));
            own[i] = new DocxTextChange(0, texts[change.Block - firstBlock] + change.Offset, 0, isEnd ? length : texts[change.EndBlock - firstBlock] + change.EndOffset, text);
        }
        var left = new List<DocxTextChange>();
        var controls = new List<(int From, int To)>();
        var goneOnes = new List<(int Start, int End)>();
        string whole = ReplaceInTable(table, own, left, inText: controls, gone: goneOnes);
        int upTo = -1;
        foreach ((int from, int to) in controls)
        {
            for (int next = upTo + 1; next < count && texts[next] <= from; next++) if (IsParagraphBlock(blocks[next])) upTo = next;
            // (one of several paragraphs, made one inside it too: each one's own part, and its end)
            int begin = from;
            for (int next = upTo + 1; next < count && texts[next] <= to; next++)
            {
                if (!IsParagraphBlock(blocks[next])) continue;
                inText.Add((firstBlock + upTo, begin - texts[upTo], texts[next] - texts[upTo]));
                (upTo, begin) = (next, texts[next]);
            }
            inText.Add((firstBlock + upTo, begin - texts[upTo], to - texts[upTo]));
        }
        foreach (DocxTextChange change in left) leftOut.Add(changes[Array.IndexOf(own, change)]);
        foreach ((int start, int until) in goneOnes)
            for (int i = 0; i < count; i++)
            {
                if (starts[i] < start || starts[i] >= until || IsParagraphBlock(blocks[i])) continue;
                // (markup a change runs over goes with it)
                if (!IsMarkupBlock(blocks[i]) || !changes.Any(change => change.Block < firstBlock + i && change.EndBlock > firstBlock + i && !leftOut.Contains(change))) gone.Add(firstBlock + i);
            }
        byte[] bytes = Encoding.UTF8.GetBytes(whole.Substring(open.Length, whole.Length - open.Length - after.Length - Close.Length));
        int[] parts = BlockStartsOfInserted(bytes);
        return [.. parts.Select((start, i) => Encoding.UTF8.GetString(bytes, start, (i + 1 < parts.Length ? parts[i + 1] : bytes.Length) - start))];

        int LengthOf(int block) => FindTextOf(IsParagraphBlock(blocks[block - firstBlock]) ? WordDocumentBlockKind.Paragraph : WordDocumentBlockKind.Table, blocks[block - firstBlock], 0, blocks[block - firstBlock].Length).Text?.Length ?? -1;
    }

    /// <summary>
    /// The content controls among paragraphs that become one made ones in its text, their own changes made, each a paragraph in <paramref name="held"/>: that is what a control of whole paragraphs is in
    /// LibreOffice (sw/source/writerfilter/dmapper/DomainMapper.cxx, createPlainTextControl), and what Word makes of it (word-replace-over-ends-probe.ps1 -ControlsOnly, 2026-12-27: "a control in a control, both ends").
    /// </summary>
    /// <remarks>New text stands where the match begins: in the control when that is in its text, behind it when the match begins with its end (Word: the same). A control whose whole text goes in a change
    /// that goes on outside it goes with that text.</remarks>
    /// <returns>The changes by those parts, the ones over a control's edge up to it.</returns>
    private List<DocxTextChange> ReplaceOverControls(DocxTableText table, List<(int Start, int End, int First, int Last, bool IsControl)> parts, List<DocxTextChange> changes, List<string> held, List<(int From, int To)>? inText)
    {
        var made = new List<DocxTextChange>();
        var lengths = new int[parts.Count];
        var isGone = new bool[parts.Count];
        int begun = 0;      // (parts and changes are in order: each is gone through once)
        for (int k = 0; k < parts.Count; k++)
        {
            (int start, int end, int first, int last, bool isControl) = parts[k];
            if (!isControl) { held.Add(table.XmlOf(table.Paragraphs[first])); continue; }
            int from = table.Paragraphs[first].TextStart, to = table.Paragraphs[last].TextEnd;
            var inside = new List<DocxTextChange>();
            while (begun < changes.Count && changes[begun].EndBlock < first) begun++;
            for (int i = begun; i < changes.Count && changes[i].Block <= last; i++)
            {
                DocxTextChange change = changes[i];
                bool isFrom = change.Block < first, isOn = change.EndBlock > last;
                int own = isFrom ? 0 : table.Paragraphs[change.Block].TextStart + change.Offset - from, ownEnd = isOn ? to - from : table.Paragraphs[change.EndBlock].TextStart + change.EndOffset - from;
                bool isWhole = own == 0 && ownEnd == to - from && !table.Paragraphs[first].IsLocked && (isFrom && isOn || (isFrom || isOn) && ownEnd > own);
                isGone[k] |= isWhole;
                string text = isFrom || isWhole || (isOn && own == to - from) ? "" : isOn ? UpToLineEnd(change.Text) : change.Text;
                if (ownEnd > own || text.Length > 0) inside.Add(new DocxTextChange(0, own, 0, ownEnd, text));
            }
            string xml = InText(ReplaceInTable(DocxTableText.Read(table.Xml.Substring(start, end - start), takesAnyParagraph: true), inside.ToArray(), leftOut: null), isGone[k]);
            held.Add(xml);
            if (!isGone[k]) inText?.Add((from, to));
            lengths[k] = DocxParagraphEditor.Text(xml).Length;
        }
        int at = 0;
        foreach (DocxTextChange change in changes)
        {
            while (parts[at].Last < change.Block) at++;
            int k = at, end = k;
            while (parts[end].Last < change.EndBlock) end++;
            if (k == end && parts[k].IsControl) continue;      // made in it
            // what goes, and comes, in a control is made there: here the change is at its edge
            bool isInside = parts[k].IsControl && !isGone[k] && (change.Block < parts[k].Last || change.Offset < table.Paragraphs[parts[k].Last].TextLength);
            made.Add(new DocxTextChange(k, parts[k].IsControl ? lengths[k] : change.Offset, end, parts[end].IsControl ? 0 : change.EndOffset, isInside ? change.Text.Substring(UpToLineEnd(change.Text).Length) : change.Text));
        }
        return made;

        // a control in the text ends before a line end put in
        static string UpToLineEnd(string text) => text.IndexOfAny(['\n', '\r']) is >= 0 and int at ? text.Substring(0, at) : text;
    }

    /// <summary>A content control of one paragraph, or of one such control, as that paragraph with the control in its text (<paramref name="isGone"/>: without the control, nor those in it).</summary>
    private static string InText(string control, bool isGone)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(control);
        int content = DocxEditXmlTags.ChildrenOf(tags, 0).Find(child => tags[child].LocalName == "sdtContent");
        // the one: a control is taken here only with all its paragraphs joined and nothing else in it (CellChanges.LeaveAtEdges)
        int block = DocxEditXmlTags.ChildrenOf(tags, content).Single(child => tags[child].LocalName is "p" or "sdt");
        (int start, int end) = (tags[block].Start, tags[DocxEditXmlTags.CloseOf(tags, block)].End);
        string paragraph = control.Substring(start, end - start);
        if (tags[block].LocalName == "sdt") paragraph = InText(paragraph, isGone);
        if (isGone) return paragraph;
        return DocxParagraphEditor.WithContent(paragraph, inside => control.Substring(0, start) + inside + control.Substring(end));
    }

    /// <summary>
    /// The changes of a table, or a content control, by its paragraphs (their number, and the offsets in them). Not made, and told: those in a control whose text stays as it is
    /// (<see cref="DocxTableText.Paragraph.IsLocked"/>), those over the end of a section, as in the body (<c>Paragraphs.Make</c>), those over the end of a paragraph that is no other's neighbour
    /// (<see cref="DocxFindEdges"/>), and those that join a paragraph with a part of a content control: a file holds a control around whole paragraphs, or in one, and Word leaves the end there too
    /// (word-replace-over-ends-probe.ps1 -ControlsOnly, 2026-12-27: "two in a control, joined before").
    /// </summary>
    private static class CellChanges
    {
        private readonly record struct Own(int Block, int Offset, int EndBlock, int EndOffset, string Text, int Of);

        public static List<DocxTextChange> Of(DocxTableText table, ReadOnlySpan<DocxTextChange> changes, List<DocxTextChange>? leftOut)
        {
            List<DocxTableText.Paragraph> paragraphs = table.Paragraphs;
            // (a control need have no w:sdtPr, and is then not locked: ECMA-376 CT_SdtBlock)
            bool decides = leftOut is not null, maySkip = decides && table.Xml.Contains("sdtPr", StringComparison.Ordinal), mayEndSection = decides && table.Xml.Contains("sectPr", StringComparison.Ordinal);
            bool hasControls = decides && table.Xml.Contains("sdtContent", StringComparison.Ordinal);
            var isLeft = new bool[changes.Length];
            var made = new List<Own>(changes.Length);
            bool goesOver = false;
            for (int k = 0; k < changes.Length; k++)
            {
                DocxTextChange change = changes[k];
                int first = table.ParagraphAt(change.Offset), last = table.ParagraphAt(change.EndOffset);
                for (int i = first; decides && i <= last && !isLeft[k]; i++)
                    isLeft[k] = (maySkip && paragraphs[i].IsLocked && Touches(paragraphs, change, i, first, last)) || (i > first && !paragraphs[i].IsNextToPrevious) || (mayEndSection && i < last && SectionBreakOf(table.XmlOf(paragraphs[i])) is not null);
                if (isLeft[k]) continue;
                goesOver |= last > first && hasControls;
                made.Add(new Own(first, change.Offset - paragraphs[first].TextStart, last, change.EndOffset - paragraphs[last].TextStart, change.Text, k));
            }
            if (goesOver)
            {
                made = made.SelectMany(own => Cut(table, own, isLeft)).ToList();
                while (LeaveAtEdges(table, made, isLeft)) { }
                made.RemoveAll(own => isLeft[own.Of]);
            }
            for (int k = 0; k < changes.Length; k++) if (isLeft[k]) leftOut!.Add(changes[k]);
            return made.ConvertAll(own => new DocxTextChange(own.Block, own.Offset, own.EndBlock, own.EndOffset, own.Text));
        }

        /// <summary>The change is in the text of a paragraph that stays as it is, not only at its control's edge: the control goes with it as it is, and Word joins there too ("a locked control").</summary>
        private static bool Touches(List<DocxTableText.Paragraph> paragraphs, DocxTextChange change, int i, int first, int last)
        {
            DocxTableText.Paragraph paragraph = paragraphs[i];
            int from = i == first ? change.Offset : paragraph.TextStart, to = i == last ? change.EndOffset : paragraph.TextEnd;
            if (to > from || (i < last && ReferenceEquals(LockOf(paragraph), LockOf(paragraphs[i + 1])))) return true;
            return i == first && change.Text.Length > 0 && (last == first || from < paragraph.TextEnd);
        }

        private static DocxTableText.Control? LockOf(DocxTableText.Paragraph paragraph)
        {
            DocxTableText.Control? locked = null;
            for (DocxTableText.Control? control = paragraph.Control; control is not null; control = control.Parent) if (control.IsLocked) locked = control;
            return locked;
        }

        private static bool IsEdge(DocxTableText table, int end) => !ReferenceEquals(table.Paragraphs[end].Control, table.Paragraphs[end + 1].Control);

        /// <summary>A change over a control's edge with a line end in its text joins nothing there: each side has its own part of it.</summary>
        private static IEnumerable<Own> Cut(DocxTableText table, Own own, bool[] isLeft)
        {
            int line = own.Text.LastIndexOfAny(['\n', '\r']);
            if (line < 0 || !Enumerable.Range(own.Block, own.EndBlock - own.Block).Any(end => IsEdge(table, end))) return [own];
            string before = own.Text.Substring(0, line > 0 && own.Text[line] == '\n' && own.Text[line - 1] == '\r' ? line - 1 : line), after = own.Text.Substring(line + 1);
            int length = table.Paragraphs[own.Block].TextLength;
            Own first = own with { EndBlock = own.Block, EndOffset = length, Text = before }, last = own with { Block = own.EndBlock, Offset = 0, Text = after };
            if (own.EndBlock == own.Block + 1) return new[] { first, last }.Where(part => part.EndOffset > part.Offset || part.Text.Length > 0);
            // paragraphs between them go: into the one of the two that no edge parts them from
            if (!Enumerable.Range(own.Block, own.EndBlock - 1 - own.Block).Any(end => IsEdge(table, end)))
                return new[] { first with { EndBlock = own.EndBlock - 1, EndOffset = table.Paragraphs[own.EndBlock - 1].TextLength }, last }.Where(part => part.EndBlock > part.Block || part.EndOffset > part.Offset || part.Text.Length > 0);
            if (!Enumerable.Range(own.Block + 1, own.EndBlock - 1 - own.Block).Any(end => IsEdge(table, end)))
                return new[] { first, last with { Block = own.Block + 1 } }.Where(part => part.EndBlock > part.Block || part.EndOffset > part.Offset || part.Text.Length > 0);
            isLeft[own.Of] = true;
            return [];
        }

        /// <summary>The changes that would join a part of a content control with what is outside it; true: there were some, and others may now do so.</summary>
        private static bool LeaveAtEdges(DocxTableText table, List<Own> made, bool[] isLeft)
        {
            bool isAny = false;
            for (int k = 0; k < made.Count;)
            {
                int from = k, first = made[k].Block, last = first;
                // the paragraphs that become one: a line end in the new text parts them
                for (; k < made.Count && (k == from || made[k].Block <= last); k++)
                    if (!isLeft[made[k].Of] && made[k].EndBlock > last)
                    {
                        if (made[k].Text.IndexOfAny(['\n', '\r']) < 0) last = made[k].EndBlock;
                        else { k++; break; }
                    }
                if (last == first) continue;
                for (int i = from; i < k; i++)
                {
                    if (isLeft[made[i].Of]) continue;
                    for (int end = made[i].Block; end < made[i].EndBlock && !isLeft[made[i].Of]; end++)
                        if (IsEdge(table, end) && (IsParted(table.Paragraphs[end], table.Paragraphs[end + 1]) || IsParted(table.Paragraphs[end + 1], table.Paragraphs[end]))) isLeft[made[i].Of] = isAny = true;
                }

                // a control around the one paragraph and not the other goes whole into the paragraph made, or not at all
                bool IsParted(DocxTableText.Paragraph inside, DocxTableText.Paragraph outside)
                {
                    for (DocxTableText.Control? control = inside.Control; control is not null && !Holds(control, outside); control = control.Parent)
                        if (control.HasOthers || control.FirstParagraph < first || control.LastParagraph > last || IsPartedInside(control)) return true;
                    return false;
                }
                // a line end put in in it
                bool IsPartedInside(DocxTableText.Control control)
                {
                    int low = from;
                    for (int high = k; low < high;) { int middle = (low + high) / 2; if (made[middle].Block < control.FirstParagraph) low = middle + 1; else high = middle; }
                    for (int i = low; i < k && made[i].Block <= control.LastParagraph; i++)
                        if (!isLeft[made[i].Of] && made[i].EndBlock <= control.LastParagraph && made[i].Text.IndexOfAny(['\n', '\r']) >= 0) return true;
                    return false;
                }
                static bool Holds(DocxTableText.Control control, DocxTableText.Paragraph paragraph)
                {
                    for (DocxTableText.Control? around = paragraph.Control; around is not null; around = around.Parent) if (ReferenceEquals(around, control)) return true;
                    return false;
                }
            }
            return isAny;
        }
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
