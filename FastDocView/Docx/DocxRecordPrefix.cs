namespace FastDocView.Docx;

/// <summary>
/// A record buffer's prefix sums (VS Code <c>StringBuffer.lineStarts</c>): the text or bytes before each record, Count =
/// records + 1. <see cref="Listed"/> holds them (the change buffer, appended to; an in-memory original, one pass at open);
/// <see cref="OverSpans"/> reads a sidecar original's from the index per group of blocks, never the whole list;
/// <see cref="Changed"/> lays the changed lengths of some records over another prefix.
/// </summary>
internal abstract class DocxRecordPrefix
{
    public abstract long this[int record] { get; }
    /// <summary>The same without a read of the file: inside a group of blocks whose lengths are not held here, the record's share of the group's total.</summary>
    public virtual long Estimated(int record) => this[record];
    public abstract int Count { get; }
    public virtual int Capacity { set { } }
    public virtual void Add(long value) => throw new InvalidOperationException("An original buffer is never written.");
    /// <summary>The last record grew by <paramref name="delta"/>.</summary>
    public virtual void GrowLast(long delta) => throw new InvalidOperationException("An original buffer is never written.");

    /// <summary>Held in a list (append-only).</summary>
    internal sealed class Listed : DocxRecordPrefix
    {
        private readonly List<long> _values = [0];
        public override long this[int record] => _values[record];
        public override int Count => _values.Count;
        public override int Capacity { set => _values.Capacity = value; }
        public override void Add(long value) => _values.Add(value);
        public override void GrowLast(long delta) => _values[_values.Count - 1] += delta;
    }

    /// <summary>
    /// Another prefix with the lengths of some records changed (a Replace All's blocks): the records, and how much they grew up to
    /// each. The prefix under it is not copied, and stands again when the changes are taken back.
    /// </summary>
    internal sealed class Changed : DocxRecordPrefix
    {
        private readonly DocxRecordPrefix _under;
        private readonly int[] _records;      // ascending
        private readonly long[] _grown;       // by how much the records up to and with this one grew

        private Changed(DocxRecordPrefix under, int[] records, long[] grown) { _under = under; _records = records; _grown = grown; }

        /// <param name="deltas">Per record (ascending, each once) by how much it grew.</param>
        public static DocxRecordPrefix Of(DocxRecordPrefix prefix, List<(int Record, int Delta)> deltas)
        {
            var under = prefix as Changed;
            var records = new List<int>(deltas.Count);
            var grown = new List<long>(deltas.Count);
            long sum = 0;
            for (int old = 0, at = 0, olds = under?._records.Length ?? 0; old < olds || at < deltas.Count;)
            {
                int record = Math.Min(old < olds ? under!._records[old] : int.MaxValue, at < deltas.Count ? deltas[at].Record : int.MaxValue);
                long delta = 0;
                if (old < olds && under!._records[old] == record) { delta += under._grown[old] - (old > 0 ? under._grown[old - 1] : 0); old++; }
                if (at < deltas.Count && deltas[at].Record == record) delta += deltas[at++].Delta;
                if (delta == 0) continue;
                records.Add(record);
                grown.Add(sum += delta);
            }
            DocxRecordPrefix below = under?._under ?? prefix;
            return records.Count == 0 ? below : new Changed(below, records.ToArray(), grown.ToArray());
        }

        private long GrownBefore(int record)
        {
            int at = Array.BinarySearch(_records, record);
            if (at < 0) at = ~at;
            return at == 0 ? 0 : _grown[at - 1];
        }

        public override long this[int record] => _under[record] + GrownBefore(record);
        public override long Estimated(int record) => _under.Estimated(record) + GrownBefore(record);
        public override int Count => _under.Count;
        public override int Capacity { set => _under.Capacity = value; }
        public override void Add(long value) => _under.Add(value - _grown[_grown.Length - 1]);
        public override void GrowLast(long delta) => _under.GrowLast(delta);
    }

    /// <summary>
    /// A sidecar original's prefix, read where asked, per group of <c>groupSize</c> blocks (VS Code keeps <c>lineStarts</c> per
    /// buffer chunk; ours are read from the block table a group at a time): text uses the group totals the index keeps (summed
    /// once into a prefix of groups - index metadata, n / 64 values) plus the group's own block lengths; bytes use the group's
    /// block starts. At most <see cref="CachedGroups"/> groups are held; the least recently used one is evicted, one at a time.
    /// Read under the document's read lock: every document member that reads the records takes it (the block table this
    /// reads is not safe from two threads; its view takes its own lock per read, DocxCheckedView). The cache's own lock only
    /// keeps the group list whole.
    /// </summary>
    internal sealed class OverSpans : DocxRecordPrefix
    {
        private readonly int _count;
        private readonly Func<int, long> _valueOfBlock;      // a block's own length (text) or its start (bytes)
        private readonly bool _isStarts;
        private readonly long _origin, _end;
        private readonly long[]? _groupBefore;
        private readonly int _groupSize;
        private readonly Dictionary<int, LinkedListNode<(int Group, long[] Values)>> _groups = new();
        private readonly LinkedList<(int Group, long[] Values)> _recent = new();     // most recently used first
        private readonly object _lock = new();
        internal const int CachedGroups = 32;

        /// <summary>For tests: groups read from the block table (cache misses), of all documents.</summary>
        internal static long GroupReadsForTest;

        private OverSpans(int count, Func<int, long> valueOfBlock, bool isStarts, long origin, long end, long[]? groupBefore, int groupSize)
        {
            _count = count;
            _valueOfBlock = valueOfBlock;
            _isStarts = isStarts;
            _origin = origin;
            _end = end;
            _groupBefore = groupBefore;
            _groupSize = groupSize;
        }

        /// <summary>Text before each block, from the group totals and the blocks' text lengths.</summary>
        public static OverSpans Text(int count, int[] groupTotals, int groupSize, Func<int, int> textLengthOf)
        {
            var before = new long[groupTotals.Length + 1];
            for (int group = 0; group < groupTotals.Length; group++) before[group + 1] = before[group] + groupTotals[group];
            return new OverSpans(count, block => textLengthOf(block), false, 0, before[groupTotals.Length], before, groupSize);
        }

        /// <summary>Bytes before each block: its start offset less the first block's (the last ends at <paramref name="bodyEnd"/>).</summary>
        public static OverSpans Bytes(int count, Func<int, long> startOffsetOf, long bodyEnd, int groupSize) =>
            new(count, startOffsetOf, true, count > 0 ? startOffsetOf(0) : bodyEnd, bodyEnd, null, groupSize);

        public override int Count => _count + 1;

        /// <summary>For tests: how many groups are held.</summary>
        internal int CachedGroupCount { get { lock (_lock) return _groups.Count; } }

        public override long this[int record]
        {
            get
            {
                if ((uint)record > (uint)_count) throw new ArgumentOutOfRangeException(nameof(record));
                if (record == _count) return _isStarts ? _end - _origin : _end;
                int group = record / _groupSize, first = group * _groupSize;
                if (!_isStarts && record == first) return _groupBefore![group];
                long[] local = GroupValues(group, first);
                return _isStarts ? local[record - first] - _origin : _groupBefore![group] + local[record - first];
            }
        }

        public override long Estimated(int record)
        {
            if (_groupBefore is null || record == _count) return this[record];
            int group = record / _groupSize, first = group * _groupSize;
            return _groupBefore[group] + (_groupBefore[group + 1] - _groupBefore[group]) * (record - first) / Math.Min(_groupSize, _count - first);
        }

        /// <summary>A group's values (starts, or the text before each block from the group's first), read once and kept (LRU).</summary>
        private long[] GroupValues(int group, int first)
        {
            lock (_lock)
            {
                if (_groups.TryGetValue(group, out var node))
                {
                    if (node != _recent.First) { _recent.Remove(node); _recent.AddFirst(node); }
                    return node.Value.Values;
                }
                int blocks = Math.Min(_groupSize, _count - first);
                long[] values;
                if (_isStarts)
                {
                    values = new long[blocks];
                    for (int i = 0; i < blocks; i++) values[i] = _valueOfBlock(first + i);
                }
                else
                {
                    values = new long[blocks + 1];
                    for (int i = 0; i < blocks; i++) values[i + 1] = values[i] + _valueOfBlock(first + i);
                }
                GroupReadsForTest++;
                if (_groups.Count >= CachedGroups)
                {
                    var oldest = _recent.Last!;
                    _recent.RemoveLast();
                    _groups.Remove(oldest.Value.Group);
                }
                _groups[group] = _recent.AddFirst((group, values));
                return values;
            }
        }
    }
}
