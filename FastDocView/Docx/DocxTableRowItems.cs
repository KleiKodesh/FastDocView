using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// What the rows of one table do to their lists (<see cref="DocxListRun"/>), so an item that comes, goes or changes in a cell reads its row and not the table. Only
/// rows with items are held; the others are a number in between. The rows stand in parts of up to <see cref="MostItems"/> rows with items, the parts in a balanced tree
/// (a treap) whose nodes hold their subtree's runs composed into one, as <see cref="DocxListSpans"/> does for the body's spans and VS Code's piece tree for lengths
/// (pieceTreeBase.ts <c>size_left</c>): a changed row makes its part and the nodes above it anew, what the rows before a row do is read on the way down to it.
/// A composed run keeps its start overrides open (which were used before the table is not known here), so its length follows the overrides used in the rows it is of.
/// </summary>
internal sealed class DocxTableRowItems
{
    internal const int MostItems = 32;

    private sealed class Part(uint priority, int rows, int[] at, byte[][] runs)
    {
        public readonly uint Priority = priority;
        public int Rows = rows;
        /// <summary>The rows with items, counted from the part's first, and what each does.</summary>
        public int[] At = at;
        public byte[][] Runs = runs;
        public byte[] Own = Joined(runs, runs.Length), All = DocxListRun.Empty;
        public int AllRows;
        public Part? Left, Right;

        public Part Sum()
        {
            AllRows = Rows + (Left?.AllRows ?? 0) + (Right?.AllRows ?? 0);
            byte[] all = Left is null ? Own : Composed(Left.All, Own);
            All = Right is null ? all : Composed(all, Right.All);
            return this;
        }
    }

    private Part? _root;
    private uint _random = 2463534242;

    /// <summary>For tests: runs composed.</summary>
    internal static long ComposedForTest;

    /// <summary>What all the rows do.</summary>
    public byte[] Run => _root?.All ?? DocxListRun.Empty;

    private static byte[] Composed(byte[] first, byte[] next)
    {
        if (first.Length > 0 && next.Length > 0) ComposedForTest++;
        return DocxListRun.Compose(first, next);
    }

    private static byte[] Joined(byte[][] runs, int count)
    {
        byte[] all = DocxListRun.Empty;
        for (int i = 0; i < count; i++) all = Composed(all, runs[i]);
        return all;
    }

    /// <summary><paramref name="count"/> rows from <paramref name="first"/> on become <paramref name="rows"/>: what each does, null for a row without items.</summary>
    public void Replace(int first, int count, IReadOnlyList<byte[]?> rows)
    {
        if (count == rows.Count)
        {
            bool isSetInPlace = true;
            for (int i = 0; i < count && isSetInPlace; i++) isSetInPlace = SetInPlace(_root, first + i, rows[i]);
            if (isSetInPlace) return;
        }
        (Part? before, Part? rest) = Split(_root, first);
        (_, Part? after) = Split(rest, count);
        // the parts beside the change are made anew with it: parts stay filled however many edits come at one place
        var at = new List<int>();
        var runs = new List<byte[]>();
        int length = 0;
        void Add(Part? part)
        {
            if (part is null) return;
            for (int i = 0; i < part.At.Length; i++) { at.Add(length + part.At[i]); runs.Add(part.Runs[i]); }
            length += part.Rows;
        }
        before = WithoutLast(before, out Part? last);
        after = WithoutFirst(after, out Part? next);
        Add(last);
        foreach (byte[]? run in rows)
        {
            if (run is not null) { at.Add(length); runs.Add(Shared(runs, run)); }
            length++;
        }
        Add(next);
        int parts = Math.Max(1, (at.Count + MostItems - 1) / MostItems), from = 0;
        for (int i = 0, item = 0; i < parts && length > 0; i++)
        {
            int end = (int)((long)at.Count * (i + 1) / parts), to = i + 1 == parts ? length : at[end];
            var made = new Part(NextRandom(), to - from, new int[end - item], runs.GetRange(item, end - item).ToArray());
            for (int k = item; k < end; k++) made.At[k - item] = at[k] - from;
            before = Join(before, made.Sum());
            (from, item) = (to, end);
        }
        _root = Join(before, after);
    }

    /// <summary>Most rows of a table do the same: one array for equal neighbours.</summary>
    private static byte[] Shared(List<byte[]> runs, byte[] run) => runs.Count > 0 && runs[runs.Count - 1].AsSpan().SequenceEqual(run) ? runs[runs.Count - 1] : run;

    /// <summary>A row that holds items before and after; false, and nothing done, when its part's rows with items become others.</summary>
    private static bool SetInPlace(Part? part, int row, byte[]? run)
    {
        if (part is null) return false;
        int left = part.Left?.AllRows ?? 0;
        if (row < left) { if (!SetInPlace(part.Left, row, run)) return false; }
        else if (row >= left + part.Rows) { if (!SetInPlace(part.Right, row - left - part.Rows, run)) return false; }
        else
        {
            int item = Array.BinarySearch(part.At, row - left);
            if (item < 0) return run is null;
            if (run is null) return false;
            if (part.Runs[item].AsSpan().SequenceEqual(run)) return true;
            part.Runs[item] = run;
            part.Own = Joined(part.Runs, part.Runs.Length);
        }
        part.Sum();
        return true;
    }

    /// <summary>What the rows before <paramref name="row"/> do.</summary>
    public byte[] RunBefore(int row)
    {
        byte[] run = DocxListRun.Empty;
        for (Part? part = _root; part is not null;)
        {
            int left = part.Left?.AllRows ?? 0;
            if (row < left) { part = part.Left; continue; }
            if (part.Left is { } before) run = Composed(run, before.All);
            if (row < left + part.Rows)
            {
                int items = Array.BinarySearch(part.At, row - left);
                return Composed(run, Joined(part.Runs, items < 0 ? ~items : items));
            }
            run = Composed(run, part.Own);
            row -= left + part.Rows;
            part = part.Right;
        }
        return run;
    }

    /// <summary>The first row from <paramref name="row"/> on that holds an item; -1: none.</summary>
    public int NextWithItem(int row) => Next(_root, row);

    private static int Next(Part? part, int row)
    {
        if (part is null || part.All.Length == 0) return -1;
        int left = part.Left?.AllRows ?? 0;
        if (row < left && Next(part.Left, row) is var found and >= 0) return found;
        int item = Array.BinarySearch(part.At, Math.Max(0, row - left));
        if (item < 0) item = ~item;
        if (item < part.At.Length) return left + part.At[item];
        return Next(part.Right, Math.Max(0, row - left - part.Rows)) is var after and >= 0 ? left + part.Rows + after : -1;
    }

    // xorshift32 (Marsaglia): the shape of the tree only
    private uint NextRandom()
    {
        _random ^= _random << 13; _random ^= _random >> 17; _random ^= _random << 5;
        return _random;
    }

    private (Part? Before, Part? After) Split(Part? part, int row)
    {
        if (part is null) return (null, null);
        int left = part.Left?.AllRows ?? 0;
        if (row <= left)
        {
            (Part? before, part.Left) = Split(part.Left, row);
            return (before, part.Sum());
        }
        if (row >= left + part.Rows)
        {
            (part.Right, Part? after) = Split(part.Right, row - left - part.Rows);
            return (part.Sum(), after);
        }
        int cut = row - left, items = Array.BinarySearch(part.At, cut);
        if (items < 0) items = ~items;
        Part first = new(NextRandom(), cut, part.At.AsSpan(0, items).ToArray(), part.Runs.AsSpan(0, items).ToArray());
        Part second = new(NextRandom(), part.Rows - cut, Array.ConvertAll(part.At.AsSpan(items).ToArray(), at => at - cut), part.Runs.AsSpan(items).ToArray());
        return (Join(part.Left, first.Sum()), Join(second.Sum(), part.Right));
    }

    private static Part? Join(Part? left, Part? right)
    {
        if (left is null) return right;
        if (right is null) return left;
        if (left.Priority >= right.Priority) { left.Right = Join(left.Right, right); return left.Sum(); }
        right.Left = Join(left, right.Left);
        return right.Sum();
    }

    private static Part? WithoutLast(Part? part, out Part? last)
    {
        last = part;
        if (part is null) return null;
        if (part.Right is null) return part.Left;
        part.Right = WithoutLast(part.Right, out last);
        return part.Sum();
    }

    private static Part? WithoutFirst(Part? part, out Part? first)
    {
        first = part;
        if (part is null) return null;
        if (part.Left is null) return part.Right;
        part.Left = WithoutFirst(part.Left, out first);
        return part.Sum();
    }

    /// <summary>For tests: the bytes held.</summary>
    internal long BytesForTest()
    {
        var counted = new HashSet<byte[]>(ReferenceComparer.Instance);
        long bytes = 0;
        void Count(byte[] run) { if (run.Length > 0 && counted.Add(run)) bytes += 24 + (run.Length + 7) / 8 * 8; }
        void Walk(Part? part)
        {
            if (part is null) return;
            bytes += 16 + 7 * 8 + 24 + part.At.Length * 4 + 24 + part.Runs.Length * 8;
            Count(part.Own);
            Count(part.All);
            foreach (byte[] run in part.Runs) Count(run);
            Walk(part.Left);
            Walk(part.Right);
        }
        Walk(_root);
        return bytes;
    }

    private sealed class ReferenceComparer : IEqualityComparer<byte[]>
    {
        public static readonly ReferenceComparer Instance = new();
        public bool Equals(byte[]? x, byte[]? y) => ReferenceEquals(x, y);
        public int GetHashCode(byte[] run) => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(run);
    }

    /// <summary>For tests: every row's run (null: no items), and whether each node's sums are what its rows make.</summary>
    internal List<byte[]?> RowsForTest(out bool isSummed)
    {
        var rows = new List<byte[]?>();
        bool summed = true;
        void Walk(Part? part)
        {
            if (part is null) return;
            int start = rows.Count;
            Walk(part.Left);
            int from = rows.Count;
            for (int i = 0; i < part.Rows; i++) rows.Add(null);
            for (int i = 0; i < part.At.Length; i++) rows[from + part.At[i]] = part.Runs[i];
            Walk(part.Right);
            byte[] all = DocxListRun.Empty;
            for (int i = start; i < rows.Count; i++) if (rows[i] is { } run) all = DocxListRun.Compose(all, run);
            summed &= part.AllRows == rows.Count - start && part.All.AsSpan().SequenceEqual(all) && part.At.Length <= 2 * MostItems
                      && (part.Left is null || part.Left.Priority <= part.Priority) && (part.Right is null || part.Right.Priority <= part.Priority);
        }
        Walk(_root);
        isSummed = summed;
        return rows;
    }
}
