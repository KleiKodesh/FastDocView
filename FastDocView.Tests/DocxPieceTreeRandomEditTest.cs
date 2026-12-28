using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The piece tree's red-black layer (DocxPieceTree.RedBlack.cs, a port of VS Code rbTreeBase.ts) against a plain byte-array
/// model: random inserts and deletes with a fixed seed; after each one the content, Length / BlockCount, every block
/// boundary, every node's size_left / block-count metadata and the red-black invariants are checked.
/// The model keeps per byte whether a block starts at it and whether a block ends just past it (a delete may cut a block's
/// start without its end, so the two are counted apart, as the tree does).
/// </summary>
public static class DocxPieceTreeRandomEditTest
{
    private struct ModelByte(byte value, bool start, bool end)
    {
        public byte Value = value;
        public bool Start = start, End = end;
    }

    /// <param name="largeEvery">About one insert in this many is over <see cref="DocxPieceTree.AverageBufferSize"/> bytes.</param>
    public static void Run(int edits = 5000, int seed = 20261213, int largeEvery = 400)
    {
        // the original body (buffer 1): over bytes for an even seed, read through a seekable view for an odd one,
        // with its blocks from a block table (whole, ordered blocks, as the index gives them)
        bool overView = seed % 2 != 0;
        TestReport.Step($"Docx piece tree: {edits} random inserts / deletes (seed {seed}, a large insert in ~{largeEvery}, original {(overView ? "through a view" : "over bytes")}) against a byte-array model");
        var random = new Random(seed);
        var model = new List<ModelByte>();
        long lastInsertEnd = -1;

        byte[] originalBytes = RandomText(random, 20000, out _, out _);
        var table = new BlockTable(random, originalBytes.Length);
        DocxPieceBuffer original = overView
            ? DocxOriginalBodyBuffer.OverView(new MemoryStream(originalBytes, writable: false), originalBytes.Length, table)
            : DocxOriginalBodyBuffer.OverBytes(originalBytes, table);
        AddToModel(model, 0, originalBytes, table.Starts.Select(x => (int)x).ToArray(), table.Ends.Select(x => (int)x).ToArray());
        var tree = new DocxPieceTree(original);

        int failures = 0, inserts = 0, deletes = 0, big = 0, appends = 0, restores = 0;
        long maxNodes = 0;
        DocxPieceTree.Piece[]? snapshot = null;
        List<ModelByte>? snapshotModel = null;
        for (int edit = 0; edit < edits && failures == 0; edit++)
        {
            int kind = random.Next(100);
            if (kind < 50 || model.Count == 0)
            {
                bool large = random.Next(largeEvery) == 0;
                int length = large ? DocxPieceTree.AverageBufferSize + random.Next(1, 3 * DocxPieceTree.AverageBufferSize) : random.Next(1, 40);
                byte[] value = RandomText(random, length, out int[] starts, out int[] ends);
                // typing at the end of the last insert in ~15% of edits (the appendToNode fast path)
                bool append = kind < 15 && lastInsertEnd >= 0 && lastInsertEnd <= model.Count;
                long offset = append ? lastInsertEnd : random.Next(model.Count + 1);
                if (append) appends++;
                tree.Insert(offset, value, starts, ends);
                AddToModel(model, (int)offset, value, starts, ends);
                lastInsertEnd = offset + length;
                inserts++;
                if (large) big++;
            }
            else if (kind < 95)
            {
                int start = random.Next(model.Count);
                int count = Math.Min(model.Count - start, random.Next(20) == 0 ? random.Next(1, 5000) : random.Next(1, 30));
                tree.Delete(start, count);
                model.RemoveRange(start, count);
                lastInsertEnd = -1;
                deletes++;
            }
            else if (snapshot is null || random.Next(2) == 0)
            {
                snapshot = tree.Snapshot();
                snapshotModel = new List<ModelByte>(model);
            }
            else
            {
                tree.Restore(snapshot);
                model = new List<ModelByte>(snapshotModel!);
                lastInsertEnd = -1;
                restores++;
            }
            string? problem = Verify(tree, model, out int nodes);
            maxNodes = Math.Max(maxNodes, nodes);
            if (problem is not null)
            {
                failures++;
                TestReport.Check(false, $"edit {edit}: {problem}");
            }
        }
        Console.WriteLine($"  {inserts} inserts ({appends} at the last insert's end, {big} over {DocxPieceTree.AverageBufferSize} bytes), {deletes} deletes, {restores} snapshot restores; up to {maxNodes} nodes; final {model.Count} bytes, {tree.BlockCount} blocks");
        TestReport.Check(failures == 0, "piece tree matches the byte-array model after every edit (content, block boundaries, size_left / block counts per node, red-black invariants)");
    }

    private static byte[] RandomText(Random random, int length, out int[] starts, out int[] ends)
    {
        var bytes = new byte[length];
        for (int i = 0; i < length; i++) bytes[i] = (byte)('a' + random.Next(26));
        int blocks = random.Next(Math.Min(length, 8) + 1);
        if (length > 1000) blocks = length / 200;
        starts = Pick(random, blocks, 0, length);      // a start is a byte offset in [0, length)
        ends = Pick(random, blocks, 1, length + 1);    // an end is an offset just past a byte, in (0, length]
        return bytes;
    }

    private static int[] Pick(Random random, int count, int from, int to)
    {
        var set = new SortedSet<int>();
        while (set.Count < count) set.Add(random.Next(from, to));
        return set.ToArray();
    }

    private static void AddToModel(List<ModelByte> model, int at, byte[] bytes, int[] starts, int[] ends)
    {
        var added = new ModelByte[bytes.Length];
        for (int i = 0; i < bytes.Length; i++) added[i] = new ModelByte(bytes[i], false, false);
        foreach (int s in starts) added[s].Start = true;
        foreach (int e in ends) added[e - 1].End = true;
        model.InsertRange(at, added);
    }

    private static string? Verify(DocxPieceTree tree, List<ModelByte> model, out int nodes)
    {
        nodes = 0;
        if (tree.Length != model.Count) return $"Length {tree.Length}, model {model.Count}";
        byte[] content = tree.Read(0, tree.Length);
        for (int i = 0; i < content.Length; i++)
            if (content[i] != model[i].Value) return $"byte {i} differs";

        var startOffsets = new List<long>();
        var endOffsets = new List<long>();
        for (int i = 0; i < model.Count; i++)
        {
            if (model[i].Start) startOffsets.Add(i);
            if (model[i].End) endOffsets.Add(i + 1);
        }
        if (tree.BlockCount != startOffsets.Count) return $"BlockCount {tree.BlockCount}, model {startOffsets.Count}";
        if (tree.BlockEndCount != endOffsets.Count) return $"BlockEndCount {tree.BlockEndCount}, model {endOffsets.Count}";
        for (int b = 0; b < startOffsets.Count; b++)
            if (tree.BlockStartOffset(b) != startOffsets[b]) return $"block {b} start {tree.BlockStartOffset(b)}, model {startOffsets[b]}";
        for (int b = 0; b < endOffsets.Count; b++)
            if (tree.BlockEndOffset(b) != endOffsets[b]) return $"block end {b} at {tree.BlockEndOffset(b)}, model {endOffsets[b]}";

        // BlocksBefore at both ends and on both sides of every block start
        var probes = new List<long> { 0, model.Count };
        foreach (long start in startOffsets) { probes.Add(start); probes.Add(start + 1); }
        foreach (long probe in probes)
        {
            int before = LowerBound(startOffsets, probe);
            if (tree.BlocksBefore(probe) != before) return $"BlocksBefore({probe}) {tree.BlocksBefore(probe)}, model {before}";
        }

        // red-black invariants and per-node metadata (VS Code size_left / lf_left), recomputed from scratch
        DocxPieceTree.Node sentinel = tree.Sentinel, root = tree.Root;
        if (sentinel.Color != DocxPieceTree.NodeColor.Black) return "sentinel not black";
        if (sentinel.Parent != sentinel) return "sentinel parent not reset (resetSentinel)";
        if (sentinel.Left != sentinel || sentinel.Right != sentinel) return "sentinel children changed";
        if (!sentinel.LeftMetrics.IsZero) return "sentinel metadata not zero";
        if (root != sentinel && root.Color != DocxPieceTree.NodeColor.Black) return "root not black";
        if (root != sentinel && root.Parent != sentinel) return "root parent not the sentinel";
        int count = 0;
        string? error = null;
        Walk(tree, root, sentinel, ref count, ref error);
        nodes = count;
        return error;
    }

    /// <summary>Returns (size, starts, ends, black height) of the subtree, checking each node on the way.</summary>
    private static (long Size, int Starts, int Ends, int BlackHeight) Walk(DocxPieceTree tree, DocxPieceTree.Node node, DocxPieceTree.Node sentinel, ref int count, ref string? error)
    {
        if (node == sentinel) return (0, 0, 0, 1);
        count++;
        if (error is not null) return default;
        if (node.Left != sentinel && node.Left.Parent != node) error = "left child's parent link broken";
        if (node.Right != sentinel && node.Right.Parent != node) error = "right child's parent link broken";
        if (node.Piece.Length <= 0) error ??= "empty piece left in the tree";
        // the piece's cached block counts against its buffer (VS Code: lineFeedCnt against getLineFeedCnt)
        DocxPieceTree.Piece piece = node.Piece;
        DocxPieceBuffer buffer = piece.Buffer;
        int firstStart = buffer.StartsBefore(piece.Start), firstEnd = buffer.EndsAtOrBefore(piece.Start);
        if (piece.FirstStart != firstStart || piece.StartCount != buffer.StartsBefore(piece.End) - firstStart
            || piece.FirstEnd != firstEnd || piece.EndCount != buffer.EndsAtOrBefore(piece.End) - firstEnd)
            error ??= $"piece block counts stale ({buffer.GetType().Name}, {piece.Start}..{piece.End})";
        if (node.Color == DocxPieceTree.NodeColor.Red
            && (node.Left.Color == DocxPieceTree.NodeColor.Red || node.Right.Color == DocxPieceTree.NodeColor.Red))
            error ??= "red node with a red child";
        var left = Walk(tree, node.Left, sentinel, ref count, ref error);
        var right = Walk(tree, node.Right, sentinel, ref count, ref error);
        if (error is not null) return default;
        if (node.LeftMetrics.Size != left.Size) error = $"size_left {node.LeftMetrics.Size}, left subtree {left.Size}";
        else if (node.LeftMetrics.Starts != left.Starts) error = $"starts_left {node.LeftMetrics.Starts}, left subtree {left.Starts}";
        else if (node.LeftMetrics.Ends != left.Ends) error = $"ends_left {node.LeftMetrics.Ends}, left subtree {left.Ends}";
        else if (left.BlackHeight != right.BlackHeight) error = $"black heights {left.BlackHeight} / {right.BlackHeight}";
        return (left.Size + node.Piece.Length + right.Size, left.Starts + node.Piece.StartCount + right.Starts,
                left.Ends + node.Piece.EndCount + right.Ends,
                left.BlackHeight + (node.Color == DocxPieceTree.NodeColor.Black ? 1 : 0));
    }

    /// <summary>
    /// DocxLiveBody's whole-block rule: inserted XML with body-level whitespace before its first block is taken (the whitespace
    /// left out); XML that starts with anything else is refused and leaves the body, the notes and the undo history as they were.
    /// </summary>
    public static void RunLiveBodyInserts()
    {
        TestReport.Step("Docx live body: leading whitespace before inserted blocks, a refused insert changes nothing");
        byte[] body = System.Text.Encoding.UTF8.GetBytes("<w:p>one</w:p><w:p>two</w:p><w:p>three</w:p>");
        var table = new FixedBlocks([0, 14, 28], [14, 28, body.Length]);
        static int[] StartsOf(byte[] xml)
        {
            var starts = new List<int>();
            for (int at = 0; (at = xml.AsSpan(at).IndexOf("<w:p>"u8) is var i and >= 0 ? at + i : -1) >= 0; at++) starts.Add(at);
            return starts.ToArray();
        }
        var live = new DocxLiveBody(body, table, StartsOf);
        live.Replace(14, 28, DocxLiveBody.TrimLeadingBodyWhitespace("\r\n  <w:p>TWO</w:p>"), 1);
        string text = live.ReadString(0, live.Length);
        TestReport.Check(text == "<w:p>one</w:p><w:p>TWO</w:p><w:p>three</w:p>" && live.Tree.BlockCount == 3 && live.Tree.BlockStartOffset(1) == 14
                         && live.Tree.BlockEndOffset(1) == 28, $"leading whitespace trimmed by the caller, the block counted where it starts ({text})");
        string history = live.HistoryFingerprint();
        bool refused = false;
        try { live.Replace(14, 28, "text<w:p>2</w:p>", 1, WordDocumentNoteKind.Footnote, 5, "<w:footnote/>"); }
        catch (DocxEditRefusedException) { refused = true; }
        TestReport.Check(refused && live.ReadString(0, live.Length) == text && live.HistoryFingerprint() == history && live.Notes.Count == 0,
                         "an insert not starting at a block is refused: body, notes and history unchanged");
        live.Undo();
        TestReport.Check(live.ReadString(0, live.Length) == System.Text.Encoding.UTF8.GetString(body) && live.Tree.BlockCount == 3, "undo after the refusal takes back the earlier edit");
    }

    /// <summary>
    /// A change that fails after appending to the change buffer, then typing at the end of the piece before it: the orphaned
    /// bytes must not be taken into that piece (appendToNode runs only when the piece ends where the buffer ends).
    /// </summary>
    public static void RunFailureThenAppend()
    {
        TestReport.Step("Docx piece tree: a change failing after its append, then typing after the last insert");
        byte[] body = System.Text.Encoding.UTF8.GetBytes("<w:p>one</w:p>");
        var tree = new DocxPieceTree(DocxOriginalBodyBuffer.OverBytes(body, new FixedBlocks([0], [body.Length])));
        tree.Insert(5, "ab"u8, [], []);                   // the change piece ends at the change buffer's end
        tree.FailAfterAppendForTest = () => throw new InvalidOperationException("test failure");
        bool failed = false;
        try { tree.Replace(0, 0, "XYZ"u8, [], []); }
        catch (InvalidOperationException) { failed = true; }
        tree.FailAfterAppendForTest = null;
        string afterFailure = System.Text.Encoding.UTF8.GetString(tree.Read(0, tree.Length));
        tree.Insert(7, "c"u8, [], []);
        string text = System.Text.Encoding.UTF8.GetString(tree.Read(0, tree.Length));
        TestReport.Check(failed && afterFailure == "<w:p>abone</w:p>" && text == "<w:p>abcone</w:p>",
                         $"the failed change is undone and the next append reads only its own bytes ({text})");
    }

    /// <summary>
    /// What a change wrote lives as long as something can read it: it goes once its step was dropped, but not while a state to go back to holds the step
    /// (a replay that takes a half made step back), nor while the body shows it though a failed undo dropped the history.
    /// </summary>
    public static void RunFreedBuffers()
    {
        TestReport.Step("Docx live body: what a dropped step wrote is freed, and only then");
        const string body = "<w:p>one</w:p><w:p>two</w:p><w:p>three</w:p>";
        static DocxLiveBody NewBody()
        {
            byte[] bytes = System.Text.Encoding.UTF8.GetBytes(body);
            return new DocxLiveBody(bytes, new FixedBlocks([0, 14, 28], [14, 28, bytes.Length]), _ => [0]);
        }
        static string Big(char letter) => "<w:p>" + new string(letter, 3 * DocxPieceTree.AverageBufferSize) + "</w:p>";
        static string Text(DocxLiveBody live) => live.ReadString(0, live.Length);
        // the buffers of the step just made, not held by the caller's frame
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        static WeakReference[] Replace(DocxLiveBody live, char letter)
        {
            live.Replace(14, 28, Big(letter), 1);
            return live.NextUndo!.Value.Inserted.Pieces.Select(piece => new WeakReference(piece.Buffer)).ToArray();
        }
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        static void Small(DocxLiveBody live, string text) => live.Replace(0, 14, $"<w:p>{text}</w:p>", 0);
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        static void Undo(DocxLiveBody live) => live.Undo();
        static int Alive(WeakReference[] buffers)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            return buffers.Count(buffer => buffer.IsAlive);
        }

        DocxLiveBody live = NewBody();
        WeakReference[] written = Replace(live, 'a');
        int all = written.Length, made = Alive(written);
        Undo(live);
        int undone = Alive(written);
        Small(live, "x");
        int cleared = Alive(written);       // (the redo comes back when the change's journal record cannot be written)
        Small(live, "y");
        int dropped = Alive(written);
        TestReport.Check(all >= 3 && made == all && undone == all && cleared == all && dropped == 0,
                         $"of {all} buffers there are {made} after the change, {undone} after its undo, {cleared} after the next change, {dropped} after the one after it");
        GC.KeepAlive(live);

        // a step of the journal whose second change does not apply: its first dropped the redo, the state before it brings it back
        live = NewBody();
        written = Replace(live, 'b');
        Undo(live);
        DocxLiveBody.State before = live.Snapshot();
        live.BeginStep();
        live.DropRedo();
        Small(live, "half");
        int held = Alive(written);
        live.Restore(before);
        live.Redo();
        TestReport.Check(held == all && Text(live) == $"<w:p>one</w:p>{Big('b')}<w:p>three</w:p>", "a step taken back brings the redo it dropped back whole");

        // an undo that fails drops the history (VS Code _onError); the body still shows what those steps wrote
        live = NewBody();
        Replace(live, 'c');
        Small(live, "last");
        string shown = Text(live);
        live.Tree.FailAfterDeleteForTest = () => throw new InvalidOperationException("test failure");
        bool failed = false;
        try { live.Undo(); } catch (InvalidOperationException) { failed = true; }
        live.Tree.FailAfterDeleteForTest = null;
        Alive([]);
        TestReport.Check(failed && !live.CanUndo && !live.CanRedo && Text(live) == shown, "a failed undo drops the history, and the body reads as before it");
    }

    /// <summary>
    /// The range-edit builder: a block of 2-byte characters (Hebrew) over two buffers' worth, after a block that leaves one byte of
    /// room in the first buffer (the split would fall inside a character: the buffer is closed and the character goes on, as
    /// VS Code createNewPieces keeps a surrogate back). It finishes (no endless loop), reads back the same bytes with two
    /// blocks, and goes into a tree. A standalone run (OfBytes) is refused by a tree with a clear error.
    /// </summary>
    /// <summary>The original buffer's chunked block starts (16-bit per 64 KB chunk) give back every start, gaps of empty chunks included.</summary>
    public static void RunChunkedBlockStarts()
    {
        var random = new Random(20261214);
        int wrong = 0, total = 0;
        // starts exactly at chunk edges: 0, the last byte of chunk 0, the first of chunk 1, the first of chunk 2
        long[][] edges = [[0], [0, 65535, 65536, 131072], [65535], [65536], [131072], [0, 131072], [65535, 65536, 65537, 131071, 131072, 196608]];
        foreach (long[] edge in edges)
        {
            var chunked = new FastDocView.Docx.DocxChunkedBlockStarts(edge);
            for (int i = 0; i < edge.Length; i++, total++) if (chunked.Start(i) != edge[i]) wrong++;
        }
        foreach (int count in new[] { 0, 1, 2, 1000, 50000 })
        {
            var starts = new long[count];
            long at = random.Next(0, 300);
            for (int i = 0; i < count; i++)
            {
                starts[i] = at;
                // mostly small blocks, sometimes one bigger than a chunk (empty chunks between starts)
                at += random.Next(10) == 0 ? random.Next(1, 400000) : random.Next(1, 300);
            }
            var chunked = new FastDocView.Docx.DocxChunkedBlockStarts(starts);
            if (chunked.Count != count) wrong++;
            for (int i = 0; i < count; i++, total++) if (chunked.Start(i) != starts[i]) wrong++;
        }
        TestReport.Check(wrong == 0, $"chunked block starts give back every start ({total} starts, {wrong} wrong)");
    }

    public static void RunRunBuilder()
    {
        TestReport.Step("Docx piece run builder: a >128 KB Hebrew block after a buffer left with one byte of room");
        byte[] body = System.Text.Encoding.UTF8.GetBytes("<w:p>one</w:p>");
        var tree = new DocxPieceTree(DocxOriginalBodyBuffer.OverBytes(body, new FixedBlocks([0], [body.Length])));
        string ascii = "<w:p><w:r><w:t>" + new string('a', DocxPieceTree.AverageBufferSize - 1 - 33) + "</w:t></w:r></w:p>";
        var hebrew = new System.Text.StringBuilder("<w:p><w:r><w:t>");
        while (hebrew.Length < 80000) hebrew.Append("שלום עולם ");
        hebrew.Append("</w:t></w:r></w:p>");
        byte[] first = System.Text.Encoding.UTF8.GetBytes(ascii), second = System.Text.Encoding.UTF8.GetBytes(hebrew.ToString());
        DocxPieceRun? run = null;
        var builder = new DocxPieceRunBuilder(tree);
        var worker = new System.Threading.Thread(() =>
        {
            builder.Add(first, [0]);
            builder.Add(second, [0]);
            run = builder.Finish();
        }) { IsBackground = true };      // a builder that loops forever fails the check, not the whole run
        worker.Start();
        bool finished = worker.Join(TimeSpan.FromSeconds(20));
        TestReport.Check(finished && first.Length == DocxPieceTree.AverageBufferSize - 1 && second.Length > 128 * 1024,
                         $"the builder finishes ({first.Length} + {second.Length} bytes, one byte of room before a 2-byte character)");
        if (!finished || run is null) return;
        TestReport.Check(run.ToArray().AsSpan().SequenceEqual([.. first, .. second]), "the run reads back the same bytes");
        tree.ReplaceWithRun(body.Length, body.Length, run);
        TestReport.Check(tree.BlockCount == 3 && tree.BlockStartOffset(2) == body.Length + first.Length && tree.BlockEndOffset(2) == tree.Length,
                         $"in the tree: 3 blocks, the Hebrew one where it starts ({tree.BlockCount})");
        string? message = null;
        try { tree.ReplaceWithRun(0, 0, DocxPieceRun.OfBytes(body)); }
        catch (ArgumentException refused) { message = refused.Message; }
        TestReport.Check(message is not null && message.Contains("standalone", StringComparison.Ordinal), $"a standalone run is refused by a tree ({message})");
    }

    private sealed class FixedBlocks(long[] starts, long[] ends) : IDocxBlockTable
    {
        public int BlockCount => starts.Length;
        public string RootOpenTag => "<w:body>";
        public long BlockStartOffset(int blockIndex) => starts[blockIndex];
        public long BlockEndOffset(int blockIndex) => ends[blockIndex];
        public WordDocumentBlockKind BlockKindOf(int blockIndex) => throw new NotSupportedException();
        public int BlockTextLengthOf(int blockIndex) => throw new NotSupportedException();
        public string? StyleIdOf(int blockIndex) => throw new NotSupportedException();
        public DocxBlockListLabel[] ListLabelsOf(int blockIndex, int firstParagraph, int endParagraph) => throw new NotSupportedException();
        public string? ListContextBefore(int item, int? itemParagraph, int block, int? paragraph) => null;
        public string? OpenFieldsAt(int blockIndex) => throw new NotSupportedException();
        public ReadOnlySpan<DocxNoteReference> NoteReferencesInBlocks(int firstBlockIndex, int lastBlockIndex) => throw new NotSupportedException();
        public byte[] ReadBlockBytes(Stream view, int firstBlockIndex, int lastBlockIndex) => throw new NotSupportedException();
    }

    private static int LowerBound(List<long> sorted, long value)
    {
        int low = 0, high = sorted.Count;
        while (low < high)
        {
            int mid = (low + high) >>> 1;
            if (sorted[mid] < value) low = mid + 1; else high = mid;
        }
        return low;
    }

    /// <summary>A block table over the original body: offsets only (what <see cref="DocxOriginalBodyBuffer"/> reads).</summary>
    private sealed class BlockTable : IDocxBlockTable
    {
        public readonly List<long> Starts = new(), Ends = new();

        public BlockTable(Random random, int length)
        {
            for (int at = random.Next(1, 50); at < length - 1;)
            {
                int end = Math.Min(length, at + random.Next(1, 300));
                Starts.Add(at);
                Ends.Add(end);
                at = end + random.Next(0, 3);   // touching or a small gap (w:sectPr and the like between blocks)
            }
        }

        public int BlockCount => Starts.Count;
        public string RootOpenTag => "<w:body>";
        public long BlockStartOffset(int blockIndex) => Starts[blockIndex];
        public long BlockEndOffset(int blockIndex) => Ends[blockIndex];
        public WordDocumentBlockKind BlockKindOf(int blockIndex) => throw new NotSupportedException();
        public int BlockTextLengthOf(int blockIndex) => throw new NotSupportedException();
        public string? StyleIdOf(int blockIndex) => throw new NotSupportedException();
        public DocxBlockListLabel[] ListLabelsOf(int blockIndex, int firstParagraph, int endParagraph) => throw new NotSupportedException();
        public string? ListContextBefore(int item, int? itemParagraph, int block, int? paragraph) => null;
        public string? OpenFieldsAt(int blockIndex) => throw new NotSupportedException();
        public ReadOnlySpan<DocxNoteReference> NoteReferencesInBlocks(int firstBlockIndex, int lastBlockIndex) => throw new NotSupportedException();
        public byte[] ReadBlockBytes(Stream view, int firstBlockIndex, int lastBlockIndex) => throw new NotSupportedException();
    }
}
