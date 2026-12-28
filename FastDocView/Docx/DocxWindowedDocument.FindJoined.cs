namespace FastDocView.Docx;

/// <summary>
/// Find and Replace All by an expression with a line end in it. VS Code matches it on the lines of the whole range joined into one text (textModelSearch.ts _doFindMatchesMultiline, and
/// _largeReplaceAll on model.getValue()); LibreOffice searches a paragraph at a time and has no such search (findtxt.cxx DoSearch). Here a batch of paragraphs is joined at a time, with as many
/// on each side as a match that begins in it can see (<see cref="DocxExpressionFind.Reach"/>), each batch by a worker of its own; one that a match of the batch before ran on into is
/// searched again from where that ended. The matches are the whole text's. At most <see cref="ReplaceBatches"/> batches are held, and more only over a long run of paragraphs that a
/// repeated set can take whole (empty ones for <c>\n+</c>; one that takes letters is not read here, DocxScriptExpression): a match may go over all of the run, so its text is held while it is searched, as VS Code holds all of the
/// range's; the batches in it are searched as one, the text joined once.
/// </summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>One batch: its bytes and buffers as in Replace All (<see cref="ReplaceSlot"/>), the texts of its blocks, and what was found.</summary>
    private sealed class JoinedSlot(DocxDirectionCutter? cutter) : ReplaceSlot(cutter!)
    {
        /// <summary>Its blocks' texts, by their number from <see cref="ReplaceSlot.First"/> on; a block the reader passed over has none.</summary>
        public DocxFindBlock[] Read = [];
        /// <summary>The bytes of their texts as the index counts them; -1: the index is to be asked.</summary>
        public int[] TextBytes = [];
        /// <summary>By block from the first on, a Replace All's: such bytes from the search's first block on up to it, but of those the index is to be asked for (<see cref="ReplaceRun.AskedFor"/>).</summary>
        public long[] TextBefore = [];
        public Task? Reading;
        public JoinedGroup? Group;
        /// <summary>How much of it a Replace All has not put in its run yet: its buffers are not used again before, also when the search is done with it (<see cref="IsDropped"/>).</summary>
        public int Steps;
        public bool IsDropped;
        public int Last => First + Count;

        /// <summary>A copy of a block's bytes; null: it has none of it.</summary>
        public byte[]? BytesOf(int block)
        {
            if (block < First || block >= Last || Blocks is null) return null;
            int low = 0, high = Blocks.Count - 1;
            while (low < high)
            {
                int middle = (low + high) / 2;
                if (Blocks[middle].blockIndex < block) low = middle + 1; else high = middle;
            }
            return low <= high && Blocks[low].blockIndex == block ? Bytes.AsSpan(Blocks[low].start, Blocks[low].length).ToArray() : null;
        }
    }

    /// <summary>For tests: how many blocks were looked at a second time because a match of the batch before ended among them.</summary>
    internal static int MadeAgainForTest;

    /// <summary>The batches searched in one: a batch alone, or a run of them (<see cref="DocxExpressionFind.GrownRuns"/>).</summary>
    private sealed class JoinedGroup(JoinedSlot[] slots)
    {
        public readonly JoinedSlot[] Slots = slots;
        public Task Search = Task.CompletedTask;
        /// <summary>Its blocks with their margins, from <see cref="Before"/> on, and the text they make, once it was searched: searched again, they are not read and joined again.</summary>
        public DocxFindBlock[] Blocks = [];
        public int Before;
        public DocxJoinedText? Joined;
        public DocxExpressionFind.JoinedMatches Found = new();
        public List<DocxJoinedMatch> Matches => Found.Matches;
        /// <summary>Where the last match ended; null: none was found.</summary>
        public (int Block, int Offset)? Ended => Found.Ended;
        /// <summary>It begins with an empty paragraph that nothing goes on after: a match that ended there leaves nothing to find in it (<see cref="GoesInto"/>).</summary>
        public bool EndsAtStart;
        public int First => Slots[0].First;
        public int Last => Slots[Slots.Length - 1].Last;
    }

    /// <summary>Goes through the batches of a range in order.</summary>
    private sealed class JoinedSearch(DocxWindowedDocument document, DocxExpressionFind find, DocxExpressionFind.JoinedRange range, DocxReplaceText? with, ReplaceRun? run, int limit, int[]? cells = null)
    {
        private readonly List<JoinedSlot> _live = [];
        private readonly Stack<JoinedSlot> _free = new();
        private readonly CancellationTokenSource _workers = new();
        /// <summary>The blocks before the oldest batch that a match in it can see, from <see cref="_keptFirst"/> on.</summary>
        private DocxFindBlock[] _kept = [];
        private int _keptFirst;
        private readonly DocxExpressionFind.GrownRuns _grown = new();
        private int _next;

        public int Next => _live.Count > 0 ? _live[0].First : _next;
        public bool IsAtEnd => _live.Count == 0 && _next >= range.End;
        public JoinedGroup Oldest => _live[0].Group!;
        public bool IsLast => _live.Count == Oldest.Slots.Length && _next >= range.End;

        /// <summary><see cref="JoinedSlot.BytesOf"/> of the batches just searched.</summary>
        public byte[]? BytesOf(int block)
        {
            foreach (JoinedSlot slot in Oldest.Slots) if (block < slot.Last) return slot.BytesOf(block);
            return null;
        }

        /// <summary>Begins at a block of the range: what a match there sees before it is read, a few blocks at a time.</summary>
        public void Begin(int block)
        {
            _next = _keptFirst = block;
            for (int size = 64; find.Reach!.Value.Behind > 0 && _keptFirst > range.Block && find.MarginBefore(Kept, block, _keptFirst, _grown) == _keptFirst; size *= 2)
            {
                int first = Math.Max(range.Block, _keptFirst - size);
                var more = new List<DocxFindBlock>();
                byte[] bytes = [];
                while (first + more.Count < _keptFirst)
                {
                    int from = first + more.Count, count = document.ReadFindBatch(from, _keptFirst, fromIndex: false, ref bytes, out List<(int blockIndex, int start, int length)> blocks, out WordDocumentBlockKind[] kinds);
                    if (count == 0) break;
                    more.AddRange(TextsOf(from, count, bytes, blocks, kinds));
                }
                _kept = [.. more, .. _kept];
                _keptFirst = first;
            }
        }

        private DocxFindBlock Kept(int block) => _kept[block - _keptFirst];

        /// <param name="textBytes">Receives <see cref="JoinedSlot.TextBytes"/>.</param>
        private static DocxFindBlock[] TextsOf(int first, int count, byte[] bytes, List<(int blockIndex, int start, int length)> blocks, WordDocumentBlockKind[] kinds, int[]? textBytes = null)
        {
            if (textBytes is not null) for (int i = 0; i < count; i++) textBytes[i] = -1;
            var read = new DocxFindBlock[count];
            char[] chars = System.Buffers.ArrayPool<char>.Shared.Rent(4096);
            try
            {
                for (int i = 0; i < kinds.Length; i++)
                {
                    bool isParagraph = kinds[i] == WordDocumentBlockKind.Paragraph;
                    // most paragraphs, as FindPlain reads them
                    if (isParagraph && DocxParagraphText.TryReadChars(bytes, blocks[i].start, blocks[i].length, ref chars, out int length, out int[]? marks, out int ofText))
                    {
                        if (textBytes is not null) textBytes[blocks[i].blockIndex - first] = ofText >= 0 ? ofText : DocxParagraphText.TextBytesOf(bytes.AsSpan(blocks[i].start, blocks[i].length));
                        if (length < 0) continue;
                        read[blocks[i].blockIndex - first] = new DocxFindBlock(new string(chars, 0, length), marks, DocxFindEdges.Paragraph);
                        continue;
                    }
                    if (textBytes is not null) textBytes[blocks[i].blockIndex - first] = DocxParagraphText.TextBytesOf(bytes.AsSpan(blocks[i].start, blocks[i].length));
                    read[blocks[i].blockIndex - first] = FindTextOf(kinds[i], bytes, blocks[i].start, blocks[i].length);
                }
            }
            finally { System.Buffers.ArrayPool<char>.Shared.Return(chars); }
            return read;
        }

        /// <summary>The next batch read (on this thread, which holds the document) and its texts taken by a worker; false: none is left.</summary>
        private bool ReadNext()
        {
            if (_next >= range.End) return false;
            JoinedSlot slot = _free.Count > 0 ? _free.Pop() : new JoinedSlot(run is null ? null : new DocxDirectionCutter(run.DirectionOf));
            slot.First = _next;
            slot.Group = null;
            slot.IsDropped = false;
            slot.Blocks = null;
            // a Replace All holds the document until it is made; a find step reads under the lock of each read (as FindPlain)
            slot.Length = 0;
            slot.Count = run is not null ? document.ReadRawBatch(_next, range.End, slot) : document.ReadFindBatch(_next, range.End, fromIndex: false, ref slot.Bytes, out slot.Blocks, out slot.Kinds);
            if (slot.Count == 0) { _free.Push(slot); return false; }
            if (slot.Length < 0) document.ReadFindBatch(slot.First, slot.Last, fromIndex: true, ref slot.Bytes, out slot.Blocks, out slot.Kinds);
            _next += slot.Count;
            if (run is not null && slot.TextBytes.Length < slot.Count) slot.TextBytes = new int[slot.Count];
            slot.Reading = DocxSearchThreads.Run(() =>
            {
                slot.Blocks ??= DocxBlockSpans.Find(slot.Bytes.AsSpan(0, slot.Length), slot.First, slot.Count, slot.InBytes, out slot.Kinds);
                if (slot.Blocks is not null) slot.Read = TextsOf(slot.First, slot.Count, slot.Bytes, slot.Blocks, slot.Kinds, run is null ? null : slot.TextBytes);      // null: what the bytes do not tell, the index is asked (Read)
            });
            _live.Add(slot);
            return true;
        }

        private DocxFindBlock[] Read(JoinedSlot slot, CancellationToken stop)
        {
            WaitFor(slot.Reading!, stop);
            if (slot.Blocks is null)
            {
                document.ReadFindBatch(slot.First, slot.Last, fromIndex: true, ref slot.Bytes, out slot.Blocks, out slot.Kinds);
                WaitFor(slot.Reading = DocxSearchThreads.Run(() => slot.Read = TextsOf(slot.First, slot.Count, slot.Bytes, slot.Blocks, slot.Kinds, run is null ? null : slot.TextBytes)), stop);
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
                if (slot.Group is not null) continue;
                int after, taken;
                while ((after = MarginAfter(slot.Last, taken = TakenFrom(i), stop)) == taken && taken < range.End)
                    if (i > 0) return true;      // its margin's texts are not taken yet: it begins once the ones before it are done, and only the oldest is waited for
                    else if (taken < _next) BlockAt(taken, stop);
                    else if (!ReadNext()) break;
                // the batches after it that a match beginning in it may take whole
                int count = 1;
                while (i + count < _live.Count && _live[i + count].Last <= _grown.At(_live[i + count].First).End) count++;
                var group = new JoinedGroup(_live.GetRange(i, count).ToArray());
                foreach (JoinedSlot own in group.Slots) own.Group = group;
                Search(group, count > 1 ? MarginAfter(group.Last, taken, stop) : after, i == 0 ? from : null, i == 0 && isGoingOn, stop);
            }
            return true;
        }

        /// <summary>
        /// The oldest batches searched again, a match before them having ended inside: only up to the first match that was found before too, and only the paragraphs up to there are made again.
        /// VS Code searches the whole range's one text once (textModelSearch.ts _doFindMatchesMultiline).
        /// </summary>
        public void StartAgain((int Block, int Offset) from)
        {
            JoinedGroup group = Oldest;
            // a search that ended at its limit does not know what comes after
            DocxExpressionFind.JoinedMatches? known = group.Matches.Count < limit ? group.Found : null;
            group.Search = Searched(group, find, range, from, isGoingOn: true, with, limit, replaces: run is not null, isAgain: true, known, _workers.Token);
        }

        /// <summary>Up to where the texts of the batches are taken, from this one on without a gap.</summary>
        private int TakenFrom(int index)
        {
            int taken = _live[index].First;
            for (; index < _live.Count && _live[index].Reading!.IsCompleted; index++) taken = _live[index].Last;
            return Math.Min(taken, range.End);
        }

        /// <summary>Up to where a match that begins before <paramref name="last"/> sees, at most <paramref name="end"/>.</summary>
        private int MarginAfter(int last, int end, CancellationToken stop) => find.MarginAfter(block => BlockAt(block, stop), last, end, _grown);

        private DocxFindBlock BlockAt(int block, CancellationToken stop)
        {
            if (block < _live[0].First) return Kept(block);
            int low = 0, high = _live.Count - 1;
            while (low < high)
            {
                int middle = (low + high) / 2;
                if (_live[middle].Last <= block) low = middle + 1; else high = middle;
            }
            return Read(_live[low], stop)[block - _live[low].First];
        }

        private void Search(JoinedGroup group, int after, (int Block, int Offset)? from, bool isGoingOn, CancellationToken stop)
        {
            foreach (JoinedSlot slot in group.Slots) Read(slot, stop);
            // the worker's own list: this thread's changes under it
            int before = find.MarginBefore(block => BlockAt(block, stop), group.First, group.First == _live[0].First && _kept.Length > 0 ? _keptFirst : range.Block, _grown);
            var blocks = new DocxFindBlock[after - before];
            for (int i = 0; i < blocks.Length; i++) blocks[i] = BlockAt(before + i, stop);
            (group.Blocks, group.Before) = (blocks, before);
            group.EndsAtStart = DocxJoinedText.EndsAtStart(blocks, group.First - before, after == range.End);
            group.Search = Searched(group, find, range, from, isGoingOn, with, limit, replaces: run is not null, isAgain: false, null, _workers.Token);
        }

        /// <summary>The thread's work, without the document (<see cref="BlockSearch"/>).</summary>
        private Task Searched(JoinedGroup group, DocxExpressionFind find, DocxExpressionFind.JoinedRange range, (int Block, int Offset)? from, bool isGoingOn, DocxReplaceText? with, int limit, bool replaces, bool isAgain,
                                     DocxExpressionFind.JoinedMatches? known, CancellationToken stop) => DocxSearchThreads.Run(() =>
        {
            using var low = new DocxSearchThreads.LowOnceStopped(stop);
            DocxExpressionFind.JoinedMatches found = find.MatchesIn(group.Joined ??= find.Joined(group.Blocks, group.Before, range), range, group.First, group.Last, from, isGoingOn, with, cells is null ? limit : int.MaxValue, stop, known);
            // (one block, so never searched again from inside: At and Known are not read)
            if (cells is not null) found.Matches.RemoveAll(match => !StandsIn(cells, match.Offset, match.EndOffset));
            group.Found = found;
            if (!replaces) return;
            // what the first search made stays from the first match on that both found; with none, behind the last one of either
            int at = 0, last = found.Known >= 0 ? found.Matches[found.Known].Block : known is null ? int.MaxValue : Math.Max(LastOf(found), LastOf(known));
            foreach (JoinedSlot slot in group.Slots)
            {
                if (slot.First > last) break;
                at = Make(slot, found.Matches, at, with!, block => group.Blocks[block - group.Before], isAgain, last, stop);
            }

            static int LastOf(DocxExpressionFind.JoinedMatches of) => of.Matches.Count > 0 ? of.Matches[of.Matches.Count - 1].EndBlock : -1;
        });

        /// <summary>The paragraphs of a batch with changes of their own replaced (as <see cref="FindPlain(DocxTextFind, int, int, int, int, int, int, DocxReplaceText?, bool, string, DocxFindStart?)"/>'s workers do); what goes over a paragraph's end is left to the build.</summary>
        /// <param name="at">The first match of <paramref name="matches"/> that begins in it.</param>
        /// <param name="isAgain">They were made before: those up to <paramref name="lastBlock"/> are made again, the ones after it stay.</param>
        /// <returns>The first of the next batch.</returns>
        private static int Make(JoinedSlot slot, List<DocxJoinedMatch> matches, int at, DocxReplaceText with, Func<int, DocxFindBlock> blockAt, bool isAgain, int lastBlock, CancellationToken cancel)
        {
            if (!isAgain)
            {
                slot.Made = new ReplacedBlock?[slot.Kinds.Length];
                slot.New.Clear();
            }
            for (int i = 0; i < slot.Kinds.Length && (isAgain || at < matches.Count); i++)
            {
                cancel.ThrowIfCancellationRequested();
                (int block, int start, int length) = slot.Blocks![i];
                if (block > lastBlock) break;
                slot.Made[i] = null;
                if (isAgain) Interlocked.Increment(ref MadeAgainForTest);
                int first = at, last = block;
                while (at < matches.Count && matches[at].Block == block) at++;
                if (at == first) continue;
                var here = new DocxTextChange[at - first];
                for (int k = 0; k < here.Length; k++)
                {
                    DocxJoinedMatch match = matches[first + k];
                    var change = new DocxTextChange(block, match.Offset, match.EndBlock, match.EndOffset, match.Text ?? with.Fixed!);
                    here[k] = change.EndBlock > block ? WithoutSameEnd(change, blockAt(change.EndBlock)) : change;
                    last = Math.Max(last, LastChangedBlock(here[k]));
                }
                ReadOnlySpan<byte> before = slot.Bytes.AsSpan(start, length);
                // the paragraphs after it that go, all in this batch and empty: made here too
                bool takesOthers = last > block && last < slot.Last && LastChangedBlock(here[here.Length - 1]) == last;
                for (int k = i + 1; takesOthers && k <= i + last - block; k++) takesOthers = k < slot.Kinds.Length && slot.Blocks[k].blockIndex == block + k - i && LeavesNothing(slot.Bytes.AsSpan(slot.Blocks[k].start, slot.Blocks[k].length));
                if (last > block && !takesOthers) { slot.Made[i] = new ReplacedBlock(here, length, VerifiesTreeBounds ? HashOf(before) : 0, LastBlock: last); continue; }
                bool isRead = slot.Kinds[i] == WordDocumentBlockKind.Paragraph && DocxParagraphText.TryReadChars(slot.Bytes, start, length, ref slot.Chars, out int read, out _, slot.Pieces) && read >= 0;
                ReplacedBlock replaced = Replaced(block, before, here, isRead, slot);
                slot.Made[i] = !takesOthers ? replaced : replaced.Left is null ? replaced with { LastBlock = last, TakesOthers = true, GoneAt = slot.Blocks[i + 1].start, BeforeLength = slot.Blocks[i + last - block].start + slot.Blocks[i + last - block].length - start } : replaced with { Left = null, LastBlock = last };
            }
            return at;
        }

        /// <summary>The oldest batches are done with: what a match in the next one can see of it is kept.</summary>
        public void Drop(CancellationToken stop)
        {
            JoinedGroup group = Oldest;
            if (find.Reach!.Value.Behind > 0)
            {
                int first = find.MarginBefore(block => BlockAt(block, stop), group.Last, _kept.Length > 0 ? _keptFirst : group.First, _grown);
                _kept = Enumerable.Range(first, group.Last - first).Select(block => BlockAt(block, stop)).ToArray();
                _keptFirst = first;
            }
            _grown.Forget(_kept.Length > 0 ? _keptFirst : group.Last);
            _live.RemoveRange(0, group.Slots.Length);
            foreach (JoinedSlot slot in group.Slots) if (!(slot.IsDropped = slot.Steps > 0)) _free.Push(slot);
        }

        /// <summary>One of a batch's <see cref="JoinedSlot.Steps"/> is made.</summary>
        /// <returns>The last one was.</returns>
        public bool Release(JoinedSlot slot)
        {
            if (--slot.Steps > 0) return false;
            if (slot.IsDropped) _free.Push(slot);
            return true;
        }

        /// <summary>The search ends, before its range does or not: workers still at it are left behind (<see cref="WaitFor"/>), their buffers with them.</summary>
        public void End()
        {
            _workers.Cancel();
            foreach (JoinedSlot slot in _live)
            {
                bool isOver = true;
                foreach (Task? task in new[] { slot.Reading, slot.Group?.Search })
                    if (task is not null) { LeaveBehind(task); isOver &= task.IsCompleted; }
                if (isOver) _free.Push(slot);
            }
            foreach (JoinedSlot slot in _free) System.Buffers.ArrayPool<char>.Shared.Return(slot.Chars);
        }
    }

    /// <summary>The search a step ended in (<see cref="HeldSearch"/>), its batches read or being searched, and where it stands.</summary>
    private sealed class HeldJoined(JoinedSearch search, int limit) : HeldSearch
    {
        public readonly JoinedSearch Search = search;
        /// <summary>The most matches it looks for in a batch: a step that wants more is not gone on with.</summary>
        public readonly int Limit = limit;
        /// <summary>Where the last match ended.</summary>
        public (int Block, int Offset)? Ended;
        /// <summary>Where the oldest batch's search begins, when not at its start; and whether a match ended there.</summary>
        public (int Block, int Offset)? From;
        public bool IsGoingOn;
        private protected override void End() => Search.End();
    }

    /// <summary>
    /// The matches of an expression with a line end in it, a step as <see cref="FindPlain(DocxTextFind, int, int, int, int, int, int, DocxReplaceText?, bool, string, DocxFindStart?)"/>'s: it ends at
    /// <paramref name="limit"/>, after <paramref name="milliseconds"/>, or when the document is asked for something else; its search goes on for the finder's next step.
    /// </summary>
    /// <param name="start">Where the range searched begins; what stands before it is not seen.</param>
    /// <param name="seesLines">Find next: the paragraphs are seen to their end, and a match that ends past the range's is none.</param>
    private DocxPlainMatches FindJoined(DocxExpressionFind find, DocxFindStart start, int fromBlock, int fromOffset, int endBlock, int endOffset, int limit, int milliseconds, DocxReplaceText? with, bool seesLines, string finder, DocxFindCells? cells)
    {
        var range = new DocxExpressionFind.JoinedRange(start.Block, start.Offset, endBlock == int.MaxValue ? int.MaxValue : endBlock + 1, seesLines ? int.MaxValue : endOffset);
        lock (_readLock) range = range with { End = Math.Min(BlockCount, range.End) };
        var places = new List<int>();
        var ends = new List<int>();
        List<string>? texts = with is { Fixed: null } ? [] : null;
        DocxPlainMatches Answer(int nextBlock, int nextOffset = -1) => new(places.ToArray(), nextBlock) { Ends = ends.ToArray(), NextOffset = nextOffset, Texts = texts?.ToArray() };
        if (range.Block >= range.End || fromBlock >= range.End) return Answer(-1);
        string What(bool isGoingOn) => $"{find.Key}\n{with?.Key}\n{seesLines} {start.Block} {start.Offset} {isGoingOn} {cells}";
        AskedFind asked = Asked(What(start.IsGoingOn), fromBlock, fromOffset, endBlock, endOffset);
        var watch = System.Diagnostics.Stopwatch.StartNew();
        bool IsOver(int time) => watch.ElapsedMilliseconds >= time || IsWaitedFor?.Invoke() == true;
        var held = (HeldJoined?)TakeHeldFind(finder, asked);
        if (held?.Limit < limit)
        {
            held.Stop();
            held = null;
        }
        bool isHeld = false;
        if (held is null)
        {
            held = new HeldJoined(new JoinedSearch(this, find, range, with, null, limit, cells is { } selected ? CellPlaces(fromBlock, selected) : null), limit) { IsGoingOn = start.IsGoingOn };
            // from the start of a block the search goes by whole batches
            if (start.IsGoingOn || (fromBlock, fromOffset) != (range.Block, range.Offset) && (fromOffset > 0 || fromBlock == range.Block)) held.From = (fromBlock, fromOffset);
            if (start.IsGoingOn) held.Ended = held.From;
            held.Search.Begin(fromBlock);
        }
        JoinedSearch search = held.Search;
        // the step is over: the next one goes on here
        DocxPlainMatches Hold()
        {
            (int Block, int Offset)? on = held.Ended is { } last && last.Block >= search.Next ? last : null;
            int block = on?.Block ?? search.Next, offset = on?.Offset ?? (block == fromBlock ? fromOffset : 0);
            isHeld = true;
            HoldFind(finder, held, asked with { What = What(on is not null || (block == fromBlock && start.IsGoingOn)), Block = block, Offset = offset });
            return Answer(block, on?.Offset ?? -1);
        }
        try
        {
            while (true)
            {
                if (!search.Start(readsAhead: watch.ElapsedMilliseconds < milliseconds, held.From, held.IsGoingOn, default)) return Answer(-1);
                while (true)
                {
                    while (Task.WaitAny([search.Oldest.Search], LookMilliseconds) < 0)
                        if (IsOver(Math.Max(milliseconds, BatchMilliseconds))) return Hold();
                    search.Oldest.Search.GetAwaiter().GetResult();
                    if (held.From is not null || held.Ended is not { } place || !GoesInto(place, search.Oldest)) break;
                    held.From = place;      // searched again, from there
                    search.StartAgain(place);
                }
                JoinedGroup oldest = search.Oldest;
                foreach (DocxJoinedMatch match in oldest.Matches)
                {
                    if (seesLines && (match.EndBlock, match.EndOffset).CompareTo((range.End - 1, endOffset)) > 0) return Answer(-1);
                    places.Add(match.Block);
                    places.Add(match.Offset);
                    ends.Add(match.EndBlock);
                    ends.Add(match.EndOffset);
                    texts?.Add(match.Text!);
                    if (ends.Count / 2 >= limit) return Answer(match.EndBlock, match.EndOffset);
                }
                held.Ended = oldest.Ended ?? held.Ended;
                (held.From, held.IsGoingOn) = (null, false);
                search.Drop(default);
                if (search.IsAtEnd) return Answer(-1);
                if (IsOver(milliseconds)) return Hold();
            }
        }
        finally { if (!isHeld) held.Stop(); }
    }

    /// <summary>A match ended inside the batches, or where the text ends: what was found from the batch's start does not hold.</summary>
    private static bool GoesInto((int Block, int Offset) ended, JoinedGroup group) =>
        ended.Block > group.First || (ended.Block == group.First && (ended.Offset > 0 || group.EndsAtStart));

    /// <summary>Replace All of an expression with a line end in it: found, replaced and built in one pass, as <see cref="FindAndReplaceLocked"/>.</summary>
    private DocxEditOutcome ReplaceJoinedLocked(DocxLiveBody live, DocxExpressionFind find, int firstBlock, DocxParagraphReplacePlain edit)
    {
        // whether a match is left is known only of the new paragraphs joined: the page searches again (as findModel.ts replaceAll -> research)
        var run = new ReplaceRun(this, live) { MayMatchAgain = true, Stop = edit.Stop, SearchedFrom = firstBlock };
        var range = new DocxExpressionFind.JoinedRange(firstBlock, edit.Offset, edit.EndBlock + 1, edit.EndOffset);
        var changes = new List<DocxTextChange>();
        var search = new JoinedSearch(this, find, range, edit.With, run, int.MaxValue, edit.Cells is { } selected ? CellPlaces(firstBlock, selected) : null);
        // what the batches searched become, in order: a block as it is or replaced, or a match over a paragraph's end with the ones that begin where it goes: one replacement, made once the first block
        // after them is reached. While paragraphs are being made the batches after them are searched, and their own groups begun: the steps wait, of so many batches at most (and see ReplaceRun.MadeAheadBytes)
        const int HeldBatches = 16;
        int held = 0;
        var steps = new Queue<(JoinedSlot Slot, int Index, (int Block, int LastBlock, ReplacedBlock Made, List<DocxTextChange> Here)? Group)>();
        (int Block, int LastBlock, ReplacedBlock Made, List<DocxTextChange> Here)? pending = null;
        JoinedSlot? pendingSlot = null;
        void Add(JoinedSlot slot, int index, (int Block, int LastBlock, ReplacedBlock Made, List<DocxTextChange> Here)? group)
        {
            steps.Enqueue((slot, index, group));
            Hold(slot);
            if (group is { } own) { if (!own.Made.TakesOthers) run.Expect(own.Block, own.LastBlock, own.Here.ToArray(), BytesOf(slot, own.Block, own.LastBlock, search)); }
            else if (index < slot.Made.Length && slot.Made[index] is { Left: not null } left && left.Here[left.Here.Length - 1].EndBlock is var end && end > slot.Blocks![index].blockIndex)
                run.Expect(slot.Blocks[index].blockIndex, slot.Blocks[index].blockIndex, left.Here, [left.Left]);
        }
        void Hold(JoinedSlot slot) { if (slot.Steps++ == 0) held++; }
        void Release(JoinedSlot slot) { if (search.Release(slot)) held--; }
        void Flush(int block)
        {
            if (pending is not { } group || block <= group.LastBlock) return;
            Add(pendingSlot!, 0, group);
            Release(pendingSlot!);
            pending = null;
        }
        // the blocks of a group as the batch it begins in has them, and the ones searched now; one of a batch between them, let go of by then, is read again
        static byte[]?[] BytesOf(JoinedSlot slot, int first, int last, JoinedSearch search)
        {
            var read = new byte[]?[last - first + 1];
            for (int i = 0; i < read.Length; i++) read[i] = slot.BytesOf(first + i) ?? search.BytesOf(first + i);
            return read;
        }
        _releasableFile?.BeginHold();
        DocxInflatedView? inflated = InflatedBodyView();
        try
        {
            ThrowIfSourceChanged();
            inflated?.BeginReadAhead();
            search.Begin(firstBlock);
            (int Block, int Offset)? ended = null;
            long textBefore = 0;
            while (!search.IsAtEnd && search.Start(readsAhead: true, null, false, edit.Stop))
            {
                WaitFor(search.Oldest.Search, edit.Stop);
                if (ended is { } place && GoesInto(place, search.Oldest))
                {
                    search.StartAgain(place);
                    WaitFor(search.Oldest.Search, edit.Stop);
                }
                ended = search.Oldest.Ended ?? ended;
                foreach (JoinedSlot slot in search.Oldest.Slots) textBefore = run.SumTexts(slot, textBefore);
                foreach (JoinedSlot slot in search.Oldest.Slots)
                for (int i = 0; i < slot.Kinds.Length; i++)
                {
                    int block = slot.Blocks![i].blockIndex;
                    Flush(block);
                    ReplacedBlock? made = i < slot.Made.Length ? slot.Made[i] : null;
                    if (made is { } own) changes.AddRange(own.Here);
                    if (pending is { } group)
                    {
                        if (made is not { } inside) continue;
                        group.Here.AddRange(inside.Here);
                        pending = group with { Made = group.Made with { TakesOthers = false }, LastBlock = Math.Max(group.LastBlock, LastChangedBlock(inside.Here[inside.Here.Length - 1])) };
                    }
                    else if (made is { } alone && alone.LastBlock > block)
                    {
                        (pending, pendingSlot) = ((block, alone.LastBlock, alone, [.. alone.Here]), slot);
                        Hold(slot);
                    }
                    else Add(slot, i, null);
                }
                Flush(search.IsLast ? int.MaxValue : search.Oldest.Last);      // what was made of it is the batch's
                run.MakeAhead();
                while (steps.Count > 0)
                {
                    (JoinedSlot slot, int i, var step) = steps.Peek();
                    if (!search.IsLast && held < HeldBatches && run.IsBeingMade(step?.Block ?? slot.Blocks![i].blockIndex)) break;
                    steps.Dequeue();
                    if (step is { } group) run.Matched(group.Block, group.Made with { Here = group.Here.ToArray(), LastBlock = group.LastBlock }, slot.New, slot);
                    else if (i < slot.Made.Length && slot.Made[i] is { } replaced) run.Matched(slot.Blocks![i].blockIndex, replaced, slot.New, slot);
                    else run.Unmatched(slot.Blocks![i].blockIndex, slot.Bytes.AsSpan(slot.Blocks[i].start, slot.Blocks[i].length));
                    Release(slot);
                }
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
        if (changes.Count == 0) return new DocxEditOutcome(false) { Kept = edit.Keep };
        var each = new DocxParagraphReplaceEach(changes[changes.Count - 1].EndBlock, changes.ToArray());
        run.KeepUpTo(each.EndBlock + 1);
        int[]? kept = KeptPlaces(edit.Keep, changes, run.LeftOutChanges, run.InText);
        return run.Splice(each) with { Kept = kept, JournalAs = each, JournalBlock = changes[0].Block };
    }
}
