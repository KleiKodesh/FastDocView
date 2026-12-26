namespace FastDocView.Docx;

/// <summary>
/// Find and Replace All by an expression with a line end in it. VS Code matches it on the lines of the whole range joined into one text (textModelSearch.ts _doFindMatchesMultiline, and
/// _largeReplaceAll on model.getValue()); LibreOffice searches a paragraph at a time and has no such search (findtxt.cxx DoSearch). Here a batch of paragraphs is joined at a time, with as many
/// on each side as a match that begins in it can see (<see cref="DocxExpressionFind.Reach"/>), each batch by a worker of its own; one that a match of the batch before ran on into is
/// searched again from where that ended. The matches are the whole text's. At most <see cref="ReplaceBatches"/> batches are held, and more only over a long run of empty paragraphs.
/// </summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>One batch: its bytes and buffers as in Replace All (<see cref="ReplaceSlot"/>), the texts of its blocks, and what was found.</summary>
    private sealed class JoinedSlot : ReplaceSlot
    {
        /// <summary>Its blocks' texts, by their number from <see cref="ReplaceSlot.First"/> on; a block the reader passed over has none.</summary>
        public DocxFindBlock[] Read = [];
        public Task? Reading;
        public List<DocxJoinedMatch> Matches = [];
        public (int Block, int Offset)? Ended;
        public int Last => First + Count;
    }

    /// <summary>Goes through the batches of a range in order.</summary>
    private sealed class JoinedSearch(DocxWindowedDocument document, DocxExpressionFind find, DocxExpressionFind.JoinedRange range, DocxReplaceText? with, bool makes, int limit)
    {
        private readonly List<JoinedSlot> _live = [];
        private readonly Stack<JoinedSlot> _free = new();
        private readonly CancellationTokenSource _workers = new();
        /// <summary>The blocks before the oldest batch that a match in it can see, from <see cref="_keptFirst"/> on.</summary>
        private DocxFindBlock[] _kept = [];
        private int _keptFirst;
        private int _next;

        public int Next => _live.Count > 0 ? _live[0].First : _next;
        public bool IsAtEnd => _live.Count == 0 && _next >= range.End;
        public JoinedSlot Oldest => _live[0];
        public bool IsLast => _live.Count == 1 && _next >= range.End;

        /// <summary>Begins at a block of the range: what a match there sees before it is read, a few blocks at a time.</summary>
        public void Begin(int block)
        {
            _next = _keptFirst = block;
            for (int size = 64; find.Reach!.Value.Behind > 0 && _keptFirst > range.Block && find.MarginBefore(Kept, block, _keptFirst) == _keptFirst; size *= 2)
            {
                int first = Math.Max(range.Block, _keptFirst - size);
                var more = new List<DocxFindBlock>();
                while (first + more.Count < _keptFirst)
                {
                    int from = first + more.Count, count = document.ReadFindBatch(from, _keptFirst, fromIndex: false, out byte[] bytes, out List<(int blockIndex, int start, int length)> blocks, out WordDocumentBlockKind[] kinds);
                    if (count == 0) break;
                    more.AddRange(TextsOf(from, count, bytes, blocks, kinds));
                }
                _kept = [.. more, .. _kept];
                _keptFirst = first;
            }
        }

        private DocxFindBlock Kept(int block) => _kept[block - _keptFirst];

        private static DocxFindBlock[] TextsOf(int first, int count, byte[] bytes, List<(int blockIndex, int start, int length)> blocks, WordDocumentBlockKind[] kinds)
        {
            var read = new DocxFindBlock[count];
            char[] chars = System.Buffers.ArrayPool<char>.Shared.Rent(4096);
            try
            {
                for (int i = 0; i < kinds.Length; i++)
                {
                    bool isParagraph = kinds[i] == WordDocumentBlockKind.Paragraph;
                    // most paragraphs, as FindPlain reads them
                    if (isParagraph && DocxParagraphText.TryReadChars(bytes, blocks[i].start, blocks[i].length, ref chars, out int length))
                    {
                        if (length >= 0) read[blocks[i].blockIndex - first] = new DocxFindBlock(new string(chars, 0, length), null, false);
                        continue;
                    }
                    (string? text, int[]? marks) = FindTextOf(kinds[i], bytes, blocks[i].start, blocks[i].length);
                    read[blocks[i].blockIndex - first] = new DocxFindBlock(text, marks, !isParagraph);
                }
            }
            finally { System.Buffers.ArrayPool<char>.Shared.Return(chars); }
            return read;
        }

        /// <summary>The next batch read (on this thread, which holds the document) and its texts taken by a worker; false: none is left.</summary>
        private bool ReadNext()
        {
            if (_next >= range.End) return false;
            JoinedSlot slot = _free.Count > 0 ? _free.Pop() : new JoinedSlot();
            slot.First = _next;
            slot.Search = null;
            slot.Blocks = null;
            // a Replace All holds the document until it is made; a find step reads under the lock of each read (as FindPlain)
            slot.Length = 0;
            slot.Count = makes ? document.ReadRawBatch(_next, range.End, slot) : document.ReadFindBatch(_next, range.End, fromIndex: false, out slot.Bytes, out slot.Blocks, out slot.Kinds);
            if (slot.Count == 0) { _free.Push(slot); return false; }
            if (slot.Length < 0) document.ReadFindBatch(slot.First, slot.Last, fromIndex: true, out slot.Bytes, out slot.Blocks, out slot.Kinds);
            _next += slot.Count;
            slot.Reading = Task.Run(() =>
            {
                slot.Blocks ??= DocxBlockSpans.Find(slot.Bytes.AsSpan(0, slot.Length), slot.First, slot.Count, slot.IsEndExact, out slot.Kinds);
                if (slot.Blocks is not null) slot.Read = TextsOf(slot.First, slot.Count, slot.Bytes, slot.Blocks, slot.Kinds);      // null: what the bytes do not tell, the index is asked (Read)
            });
            _live.Add(slot);
            return true;
        }

        private DocxFindBlock[] Read(JoinedSlot slot, CancellationToken stop)
        {
            WaitFor(slot.Reading!, stop);
            if (slot.Blocks is null)
            {
                document.ReadFindBatch(slot.First, slot.Last, fromIndex: true, out slot.Bytes, out slot.Blocks, out slot.Kinds);
                WaitFor(slot.Reading = Task.Run(() => slot.Read = TextsOf(slot.First, slot.Count, slot.Bytes, slot.Blocks, slot.Kinds)), stop);
            }
            return slot.Read;
        }

        /// <summary>The oldest batch's search begun, and those of the ones after it whose margins are read; <paramref name="readsAhead"/>: up to <see cref="ReplaceBatches"/> of them are read for it.</summary>
        /// <param name="from">Where the first batch's search begins (null: at its start).</param>
        public bool Start(bool readsAhead, (int Block, int Offset)? from, bool isGoingOn, CancellationToken stop)
        {
            if (_live.Count == 0 && !ReadNext()) return false;
            while (readsAhead && _live.Count < ReplaceBatches && ReadNext()) { }
            for (int i = 0; i < _live.Count; i++)
            {
                JoinedSlot slot = _live[i];
                if (slot.Search is not null) continue;
                int after;
                while ((after = find.MarginAfter(block => BlockAt(block, stop), slot.Last, Math.Min(_next, range.End))) == _next && _next < range.End)
                    if (i > 0) return true;      // its margin is not read yet: it begins once the ones before it are done
                    else if (!ReadNext()) break;
                Search(slot, after, i == 0 ? from : null, i == 0 && isGoingOn, stop);
            }
            return true;
        }

        /// <summary>The oldest batch searched again, a match before it having ended inside it.</summary>
        public void StartAgain((int Block, int Offset) from, CancellationToken stop) =>
            Search(_live[0], find.MarginAfter(block => BlockAt(block, stop), _live[0].Last, Math.Min(_next, range.End)), from, isGoingOn: true, stop);

        private DocxFindBlock BlockAt(int block, CancellationToken stop)
        {
            if (block < _live[0].First) return Kept(block);
            foreach (JoinedSlot slot in _live)
                if (block < slot.Last) return Read(slot, stop)[block - slot.First];
            throw new InvalidOperationException($"Find: block {block} is not read.");
        }

        private void Search(JoinedSlot slot, int after, (int Block, int Offset)? from, bool isGoingOn, CancellationToken stop)
        {
            Read(slot, stop);
            // the worker's own list: this thread's changes under it
            int before = find.MarginBefore(block => BlockAt(block, stop), slot.First, slot.First == _live[0].First && _kept.Length > 0 ? _keptFirst : range.Block);
            var blocks = new DocxFindBlock[after - before];
            for (int i = 0; i < blocks.Length; i++) blocks[i] = BlockAt(before + i, stop);
            CancellationToken cancel = _workers.Token;
            slot.Search = Task.Run(() =>
            {
                slot.Matches = find.MatchesIn(block => blocks[block - before], range, slot.First, slot.Last, from, isGoingOn, with, limit, cancel, out slot.Ended);
                if (makes) Make(slot, cancel);
            });
        }

        /// <summary>The paragraphs of a batch with changes of their own replaced (as <see cref="FindPlain(DocxTextFind, int, int, int, int, int, int, DocxReplaceText?, bool, CancellationToken)"/>'s workers do); what goes over a paragraph's end is left to the build.</summary>
        private void Make(JoinedSlot slot, CancellationToken cancel)
        {
            slot.Made = new ReplacedBlock?[slot.Kinds.Length];
            slot.New.Clear();
            for (int i = 0, at = 0; i < slot.Kinds.Length && at < slot.Matches.Count; i++)
            {
                cancel.ThrowIfCancellationRequested();
                (int block, int start, int length) = slot.Blocks![i];
                int first = at, last = block;
                for (; at < slot.Matches.Count && slot.Matches[at].Block == block; at++) last = Math.Max(last, slot.Matches[at].EndBlock);
                if (at == first) continue;
                var here = new DocxTextChange[at - first];
                for (int k = 0; k < here.Length; k++)
                {
                    DocxJoinedMatch match = slot.Matches[first + k];
                    here[k] = new DocxTextChange(block, match.Offset, match.EndBlock, match.EndOffset, match.Text ?? with!.Fixed!);
                }
                ReadOnlySpan<byte> before = slot.Bytes.AsSpan(start, length);
                if (last > block) { slot.Made[i] = new ReplacedBlock(here, length, VerifiesTreeBounds ? HashOf(before) : 0, LastBlock: last); continue; }
                bool isRead = slot.Kinds[i] == WordDocumentBlockKind.Paragraph && DocxParagraphText.TryReadChars(slot.Bytes, start, length, ref slot.Chars, out int read, slot.Pieces) && read >= 0;
                slot.Made[i] = Replaced(before, here, isRead, slot);
            }
        }

        /// <summary>The oldest batch is done with: what a match in the next one can see of it is kept.</summary>
        public void Drop(CancellationToken stop)
        {
            JoinedSlot slot = _live[0];
            if (find.Reach!.Value.Behind > 0)
            {
                int first = find.MarginBefore(block => BlockAt(block, stop), slot.Last, _kept.Length > 0 ? _keptFirst : slot.First);
                _kept = Enumerable.Range(first, slot.Last - first).Select(block => BlockAt(block, stop)).ToArray();
                _keptFirst = first;
            }
            _live.RemoveAt(0);
            _free.Push(slot);
        }

        /// <summary>The search ends, before its range does or not: workers still at it are left behind (<see cref="WaitFor"/>), their buffers with them.</summary>
        public void End()
        {
            _workers.Cancel();
            foreach (JoinedSlot slot in _live)
            {
                bool isOver = true;
                foreach (Task? task in new[] { slot.Reading, slot.Search })
                    if (task is not null) { LeaveBehind(task); isOver &= task.IsCompleted; }
                if (isOver) _free.Push(slot);
            }
            foreach (JoinedSlot slot in _free) System.Buffers.ArrayPool<char>.Shared.Return(slot.Chars);
        }
    }

    /// <summary>
    /// The matches of an expression with a line end in it, a step as <see cref="FindPlain(DocxTextFind, int, int, int, int, int, int, DocxReplaceText?, bool, CancellationToken)"/>'s: it ends at
    /// <paramref name="limit"/>, after <paramref name="milliseconds"/> at the end of a batch, or, a match taking long, when it is stopped or the document is asked for something else.
    /// </summary>
    /// <param name="range">What is searched, joined; what stands outside is not seen.</param>
    /// <param name="from">Where in it this step begins; null: at its start.</param>
    /// <param name="isGoingOn">A match of the step before ended at <paramref name="from"/>.</param>
    /// <param name="staysInside">Find next: the paragraphs are seen to their end, and a match that ends past the range's is none.</param>
    public DocxPlainMatches FindJoined(DocxTextFind find, int rangeBlock, int rangeOffset, int endBlock, int endOffset, int fromBlock, int fromOffset, int limit, int milliseconds, DocxReplaceText? with = null, CancellationToken stop = default) =>
        FindJoined((DocxExpressionFind)find, new(rangeBlock, rangeOffset, endBlock == int.MaxValue ? int.MaxValue : endBlock + 1, endOffset), (fromBlock, Math.Max(0, fromOffset)), fromOffset >= 0, false, limit, milliseconds, with, stop);

    private DocxPlainMatches FindJoined(DocxExpressionFind find, DocxExpressionFind.JoinedRange range, (int Block, int Offset)? from, bool isGoingOn, bool staysInside, int limit, int milliseconds, DocxReplaceText? with, CancellationToken stop)
    {
        lock (_readLock) range = range with { End = Math.Min(BlockCount, range.End) };
        int endOffset = range.EndOffset;
        if (staysInside) range = range with { EndOffset = int.MaxValue };
        var places = new List<int>();
        var ends = new List<int>();
        List<string>? texts = with is { Fixed: null } ? [] : null;
        DocxPlainMatches Answer(int nextBlock, int nextOffset = -1) => new(places.ToArray(), nextBlock) { Ends = ends.ToArray(), NextOffset = nextOffset, Texts = texts?.ToArray() };
        if (range.Block >= range.End || from?.Block >= range.End) return Answer(-1);
        var watch = System.Diagnostics.Stopwatch.StartNew();
        bool IsUp(int time) => watch.ElapsedMilliseconds >= time;
        var search = new JoinedSearch(this, find, range, with, makes: false, limit);
        try
        {
            search.Begin(from?.Block ?? range.Block);
            (int Block, int Offset)? ended = isGoingOn ? from : null;
            if (!isGoingOn && from is { Offset: 0 } && from.Value.Block > range.Block) from = null;
            while (true)
            {
                if (!search.Start(readsAhead: !IsUp(milliseconds), from, isGoingOn, stop)) return Answer(-1);
                while (true)
                {
                    Task work = search.Oldest.Search!;
                    while (Task.WaitAny([work], LookMilliseconds) < 0)
                        if ((stop.IsCancellationRequested && IsUp(BatchMilliseconds)) || (IsWaitedFor?.Invoke() == true && IsUp(Math.Max(milliseconds, BatchMilliseconds))))
                            return Answer(search.Next, ended?.Block == search.Next ? ended.Value.Offset : -1);
                    work.GetAwaiter().GetResult();
                    if (from is not null || ended is not { } place || !GoesInto(place, search.Oldest, range)) break;
                    from = place;      // searched again, from there
                    search.StartAgain(place, stop);
                }
                JoinedSlot slot = search.Oldest;
                foreach (DocxJoinedMatch match in slot.Matches)
                {
                    if (staysInside && (match.EndBlock, match.EndOffset).CompareTo((range.End - 1, endOffset)) > 0) return Answer(-1);
                    places.Add(match.Block);
                    places.Add(match.Offset);
                    ends.Add(match.EndBlock);
                    ends.Add(match.EndOffset);
                    texts?.Add(match.Text!);
                    if (ends.Count / 2 >= limit) return Answer(match.EndBlock, match.EndOffset);
                }
                ended = slot.Ended ?? ended;
                (from, isGoingOn) = (null, false);
                search.Drop(stop);
                if (search.IsAtEnd) return Answer(-1);
                if (IsUp(milliseconds) || IsWaitedFor?.Invoke() == true || stop.IsCancellationRequested)
                    return ended is { } last && last.Block >= search.Next ? Answer(last.Block, last.Offset) : Answer(search.Next);
            }
        }
        catch (OperationCanceledException) when (stop.IsCancellationRequested) { return Answer(search.Next); }
        finally { search.End(); }
    }

    /// <summary>A match ended inside a batch, or where the text ends: what was found from the batch's start does not hold.</summary>
    private static bool GoesInto((int Block, int Offset) ended, JoinedSlot slot, DocxExpressionFind.JoinedRange range) =>
        ended.Block > slot.First || (ended.Block == slot.First && (ended.Offset > 0 || slot.First == range.End - 1));

    /// <summary>Replace All of an expression with a line end in it: found, replaced and built in one pass, as <see cref="FindAndReplaceLocked"/>.</summary>
    private DocxEditOutcome ReplaceJoinedLocked(DocxLiveBody live, DocxExpressionFind find, int firstBlock, DocxParagraphReplacePlain edit)
    {
        // whether a match is left is known only of the new paragraphs joined: the page searches again (as findModel.ts replaceAll -> research)
        var run = new ReplaceRun(this, live) { MayMatchAgain = true, Stop = edit.Stop };
        var range = new DocxExpressionFind.JoinedRange(firstBlock, edit.Offset, edit.EndBlock + 1, edit.EndOffset);
        var changes = new List<DocxTextChange>();
        var search = new JoinedSearch(this, find, range, edit.With, makes: true, int.MaxValue);
        // a match over a paragraph's end, with the ones that begin where it goes: one replacement, made once the first block after them is reached
        (int Block, int LastBlock, ReplacedBlock Made, List<DocxTextChange> Here)? pending = null;
        void Flush(int block)
        {
            if (pending is not { } group || block <= group.LastBlock) return;
            run.Matched(group.Block, group.Made with { Here = group.Here.ToArray(), LastBlock = group.LastBlock }, search.Oldest.New);
            pending = null;
        }
        _releasableFile?.BeginHold();
        DocxInflatedView? inflated = InflatedBodyView();
        try
        {
            ThrowIfSourceChanged();
            inflated?.BeginReadAhead();
            search.Begin(firstBlock);
            (int Block, int Offset)? ended = null;
            while (!search.IsAtEnd && search.Start(readsAhead: true, null, false, edit.Stop))
            {
                WaitFor(search.Oldest.Search!, edit.Stop);
                if (ended is { } place && GoesInto(place, search.Oldest, range))
                {
                    search.StartAgain(place, edit.Stop);
                    WaitFor(search.Oldest.Search!, edit.Stop);
                }
                JoinedSlot slot = search.Oldest;
                ended = slot.Ended ?? ended;
                for (int i = 0; i < slot.Kinds.Length; i++)
                {
                    (int block, int start, int length) = slot.Blocks![i];
                    Flush(block);
                    ReplacedBlock? made = i < slot.Made.Length ? slot.Made[i] : null;
                    if (made is { } own) changes.AddRange(own.Here);
                    if (pending is { } group)
                    {
                        if (made is not { } inside) continue;
                        group.Here.AddRange(inside.Here);
                        pending = group with { LastBlock = Math.Max(group.LastBlock, inside.LastBlock) };
                    }
                    else if (made is { } alone && alone.LastBlock > block) pending = (block, alone.LastBlock, alone, [.. alone.Here]);
                    else if (made is { } replaced) run.Matched(block, replaced, slot.New);
                    else run.Unmatched(block, slot.Bytes.AsSpan(start, length));
                }
                if (search.IsLast) Flush(int.MaxValue);
                search.Drop(edit.Stop);
            }
            ThrowIfSourceChanged();
        }
        finally
        {
            search.End();
            inflated?.EndReadAhead();
            _releasableFile?.EndHold();
        }
        Stage("find");
        edit.Stop.ThrowIfCancellationRequested();      // from here on it is made
        if (changes.Count == 0) return new DocxEditOutcome(false);
        var each = new DocxParagraphReplaceEach(changes[changes.Count - 1].EndBlock, changes.ToArray());
        return run.Splice(each) with { JournalAs = each, JournalBlock = changes[0].Block };
    }
}
