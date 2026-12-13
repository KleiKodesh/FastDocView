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

    public static void Run(int edits = 5000, int seed = 20261213)
    {
        TestReport.Step($"Docx piece tree: {edits} random inserts / deletes (seed {seed}) against a byte-array model");
        var random = new Random(seed);
        var model = new List<ModelByte>();

        // original body (buffer 1): an added buffer stands in for it; only the tree is under test here
        byte[] originalBytes = RandomText(random, 4000, out int[] originalStarts, out int[] originalEnds);
        var original = new DocxAddedBuffer(originalBytes.Length);
        original.Append(originalBytes, originalStarts, originalEnds);
        AddToModel(model, 0, originalBytes, originalStarts, originalEnds);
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
                bool large = random.Next(400) == 0;
                int length = large ? DocxPieceTree.AverageBufferSize + random.Next(1, 3 * DocxPieceTree.AverageBufferSize) : random.Next(1, 40);
                byte[] value = RandomText(random, length, out int[] starts, out int[] ends);
                // typing at the end of the last insert half the time (the appendToNode fast path)
                long offset = kind < 15 && _lastInsertEnd >= 0 && _lastInsertEnd <= model.Count ? _lastInsertEnd : random.Next(model.Count + 1);
                if (offset == _lastInsertEnd) appends++;
                tree.Insert(offset, value, starts, ends);
                AddToModel(model, (int)offset, value, starts, ends);
                _lastInsertEnd = offset + length;
                inserts++;
                if (large) big++;
            }
            else if (kind < 95)
            {
                int start = random.Next(model.Count);
                int count = Math.Min(model.Count - start, random.Next(20) == 0 ? random.Next(1, 5000) : random.Next(1, 30));
                tree.Delete(start, count);
                model.RemoveRange(start, count);
                _lastInsertEnd = -1;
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
                _lastInsertEnd = -1;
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

    private static long _lastInsertEnd = -1;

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
        for (int b = 0; b < startOffsets.Count; b++)
        {
            if (tree.BlockStartOffset(b) != startOffsets[b]) return $"block {b} start {tree.BlockStartOffset(b)}, model {startOffsets[b]}";
            if (b < endOffsets.Count && tree.BlockEndOffset(b) != endOffsets[b]) return $"block {b} end {tree.BlockEndOffset(b)}, model {endOffsets[b]}";
        }
        int probe = model.Count == 0 ? 0 : model.Count / 3;
        int before = startOffsets.Count(s => s < probe);
        if (tree.BlocksBefore(probe) != before) return $"BlocksBefore({probe}) {tree.BlocksBefore(probe)}, model {before}";

        // red-black invariants and per-node metadata (VS Code size_left / lf_left), recomputed from scratch
        DocxPieceTree.Node sentinel = tree.Sentinel, root = tree.Root;
        if (sentinel.Color != DocxPieceTree.NodeColor.Black) return "sentinel not black";
        if (sentinel.Parent != sentinel) return "sentinel parent not reset (resetSentinel)";
        if (root != sentinel && root.Color != DocxPieceTree.NodeColor.Black) return "root not black";
        if (root != sentinel && root.Parent != sentinel) return "root parent not the sentinel";
        int count = 0;
        string? error = null;
        Walk(root, sentinel, ref count, ref error);
        nodes = count;
        return error;
    }

    /// <summary>Returns (size, starts, ends, black height) of the subtree, checking each node on the way.</summary>
    private static (long Size, int Starts, int Ends, int BlackHeight) Walk(DocxPieceTree.Node node, DocxPieceTree.Node sentinel, ref int count, ref string? error)
    {
        if (node == sentinel) return (0, 0, 0, 1);
        count++;
        if (error is not null) return default;
        if (node.Left != sentinel && node.Left.Parent != node) error = "left child's parent link broken";
        if (node.Right != sentinel && node.Right.Parent != node) error = "right child's parent link broken";
        if (node.Piece.Length <= 0) error ??= "empty piece left in the tree";
        if (node.Color == DocxPieceTree.NodeColor.Red
            && (node.Left.Color == DocxPieceTree.NodeColor.Red || node.Right.Color == DocxPieceTree.NodeColor.Red))
            error ??= "red node with a red child";
        var left = Walk(node.Left, sentinel, ref count, ref error);
        var right = Walk(node.Right, sentinel, ref count, ref error);
        if (error is not null) return default;
        if (node.SizeLeft != left.Size) error = $"size_left {node.SizeLeft}, left subtree {left.Size}";
        else if (node.StartsLeft != left.Starts) error = $"starts_left {node.StartsLeft}, left subtree {left.Starts}";
        else if (node.EndsLeft != left.Ends) error = $"ends_left {node.EndsLeft}, left subtree {left.Ends}";
        else if (left.BlackHeight != right.BlackHeight) error = $"black heights {left.BlackHeight} / {right.BlackHeight}";
        return (left.Size + node.Piece.Length + right.Size, left.Starts + node.Piece.StartCount + right.Starts,
                left.Ends + node.Piece.EndCount + right.Ends,
                left.BlackHeight + (node.Color == DocxPieceTree.NodeColor.Black ? 1 : 0));
    }
}
