namespace FastDocView.Docx;

/// <summary>
/// A record buffer's prefix sums (VS Code <c>StringBuffer.lineStarts</c>): the text or bytes before each record, Count =
/// records + 1. <see cref="Listed"/> holds them (the change buffer, appended to; an in-memory original, one pass at open);
/// <see cref="OverSpans"/> reads a sidecar original's from the index per group of blocks, never the whole list.
/// </summary>
internal abstract class DocxRecordPrefix
{
    public abstract long this[int record] { get; }
    public abstract int Count { get; }
    public virtual int Capacity { set { } }
    public virtual void Add(long value) => throw new InvalidOperationException("An original buffer is never written.");

    /// <summary>Held in a list (append-only).</summary>
    internal sealed class Listed : DocxRecordPrefix
    {
        private readonly List<long> _values = [0];
        public override long this[int record] => _values[record];
        public override int Count => _values.Count;
        public override int Capacity { set => _values.Capacity = value; }
        public override void Add(long value) => _values.Add(value);
    }

    /// <summary>
    /// A sidecar original's prefix, read where asked: the group totals the index keeps (<paramref name="groupTotals"/>, one per
    /// <paramref name="groupSize"/> blocks, summed once into a prefix of groups - index metadata, n / 64 values) plus the
    /// blocks of one group read from the block table (one span scanned, windowed), kept for a few groups. Bytes: the block's
    /// start offset from the table.
    /// </summary>
    internal sealed class OverSpans : DocxRecordPrefix
    {
        private readonly int _count;
        private readonly Func<int, long> _valueOfBlock;      // a block's own length (text) or its start (bytes)
        private readonly bool _isStarts;
        private readonly long _origin, _end;
        private readonly long[]? _groupBefore;
        private readonly int _groupSize;
        private readonly Dictionary<int, long[]> _groups = new();
        private const int CachedGroups = 32;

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
        public static OverSpans Bytes(int count, Func<int, long> startOffsetOf, long bodyEnd) =>
            new(count, startOffsetOf, true, count > 0 ? startOffsetOf(0) : bodyEnd, bodyEnd, null, 0);

        public override int Count => _count + 1;

        public override long this[int record]
        {
            get
            {
                if ((uint)record > (uint)_count) throw new ArgumentOutOfRangeException(nameof(record));
                if (_isStarts) return (record < _count ? _valueOfBlock(record) : _end) - _origin;
                if (record == _count) return _end;
                int group = record / _groupSize, first = group * _groupSize;
                if (record == first) return _groupBefore![group];
                if (!_groups.TryGetValue(group, out long[]? local))
                {
                    if (_groups.Count >= CachedGroups) _groups.Clear();
                    int blocks = Math.Min(_groupSize, _count - first);
                    local = new long[blocks + 1];
                    for (int i = 0; i < blocks; i++) local[i + 1] = local[i] + _valueOfBlock(first + i);
                    _groups[group] = local;
                }
                return _groupBefore![group] + local[record - first];
            }
        }
    }
}
