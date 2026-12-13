namespace FastDocView.Docx;

/// <summary>
/// Counts per item of an append-only list (a record buffer's anchors) with O(log n) prefix sums, point changes, appends and
/// "the item holding the k-th count" (a Fenwick / binary indexed tree). <see cref="DocxBlockRecordTree"/> keeps one per buffer
/// for the anchors whose list state waits to be folded again: a piece's count is two prefix sums, so the count rides the
/// tree's left sums and the first invalid anchor is an O(log n) descent - nothing is shifted when blocks come and go.
/// </summary>
internal sealed class DocxFenwickCounts
{
    private readonly List<int> _tree = [0];     // 1-based: _tree[i] = sum of items (i - lowbit(i), i]

    public int Count => _tree.Count - 1;

    /// <summary>Grows to <paramref name="count"/> items, the new ones 0 (an append is O(log n): its node sums the items under it).</summary>
    public void GrowTo(int count)
    {
        while (_tree.Count - 1 < count)
        {
            int i = _tree.Count;
            _tree.Add(PrefixInternal(i - 1) - PrefixInternal(i - (i & -i)));
        }
    }

    /// <summary>The sum of items [0, <paramref name="count"/>); items not grown yet count 0.</summary>
    public int Prefix(int count) => PrefixInternal(Math.Min(count, _tree.Count - 1));

    private int PrefixInternal(int count)
    {
        int sum = 0;
        for (int i = count; i > 0; i -= i & -i) sum += _tree[i];
        return sum;
    }

    /// <summary>Adds <paramref name="delta"/> to item <paramref name="index"/>.</summary>
    public void Add(int index, int delta)
    {
        GrowTo(index + 1);
        for (int i = index + 1; i < _tree.Count; i += i & -i) _tree[i] += delta;
    }

    /// <summary>The item at which the prefix sum first exceeds <paramref name="before"/> (counts are 0 or more); -1 when none.</summary>
    public int IndexOfNext(int before)
    {
        int position = 0, step = 1;
        while (step * 2 < _tree.Count) step *= 2;
        for (; step > 0; step >>= 1)
        {
            int next = position + step;
            if (next < _tree.Count && _tree[next] <= before)
            {
                position = next;
                before -= _tree[next];
            }
        }
        return position < _tree.Count - 1 ? position : -1;
    }
}
