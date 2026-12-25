using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// The body's spans in order, each with what its paragraphs do to their lists (<see cref="DocxListRun"/>), and the counters of any list where any span
/// starts, asked for one list at a time. Nothing after a changed span is touched or read again: only its own functions change, and the counters after it
/// follow from them when they are asked for.
/// <para>Per list, the spans that use it are a balanced tree (a treap) whose nodes hold their subtree's functions composed into one step, as a piece tree's
/// nodes hold sums (VS Code pieceTreeBase.ts <c>size_left</c>): the counters before a span are O(log spans) steps, a changed span O(log spans) compositions
/// per list it uses. A step is only right where it is known which start overrides were used before the span, so per override the spans using it are kept in
/// order: the first is the one that applies it. A span is resolved again only when it becomes, or stops being, that first one.</para>
/// <para>The overrides the document defines cost nothing: a change costs the lists and overrides used in the changed span (at most what a span's bytes hold,
/// <see cref="DocxRandomAccessIndex.AnchorSpanBytes"/>), and those of the spans that become the first to use one of them.</para>
/// </summary>
internal sealed class DocxListSpans
{
    /// <summary>One span's place in the order, and its functions.</summary>
    internal sealed class Span
    {
        /// <summary>The order among the linked spans (gaps between, as an order-maintenance list: a span put in between takes the middle).</summary>
        internal long Order;
        internal uint Priority;
        internal Span? Previous, Next;
        internal bool IsLinked;
        /// <summary>What its paragraphs do to their lists; while <see cref="IsUnread"/>, what they did before the edit.</summary>
        internal byte[] Run = DocxListRun.Empty;
        /// <summary>An edit changed what it counts: its paragraphs are read before the counters after it are asked for.</summary>
        internal bool IsUnread;
    }

    private sealed class Node(Span span, DocxListStep own, int[] starts)
    {
        public readonly Span Span = span;
        public DocxListStep Own = own, All = own;
        public int[] Starts = starts;
        public Node? Left, Right;

        public void Compose()
        {
            ComposedForTest++;
            DocxListStep all = Left is null ? Own : Left.All.Then(Own);
            All = Right is null ? all : all.Then(Right.All);
        }
    }

    private sealed class InOrder : IComparer<Span>
    {
        public static readonly InOrder Instance = new();
        public int Compare(Span? a, Span? b) => a!.Order.CompareTo(b!.Order);
    }

    private const long Gap = 1L << 40;

    private readonly Dictionary<int, Node> _lists = new();
    private readonly Dictionary<(int NumId, int Level), SortedSet<Span>> _uses = new();
    private readonly SortedSet<Span> _unread = new(InOrder.Instance);
    private Span? _first;
    private uint _random = 2463534242;

    /// <summary>For tests: subtree compositions made, overrides looked at while spans were set.</summary>
    internal static long ComposedForTest, OverridesForTest;

    /// <summary>Puts a new span after <paramref name="previous"/> (null: first), with its run, or unread (null).</summary>
    public Span Add(Span? previous, byte[]? run)
    {
        // xorshift32 (Marsaglia): the shape of the trees only
        _random ^= _random << 13; _random ^= _random >> 17; _random ^= _random << 5;
        var span = new Span { Priority = _random, IsUnread = run is null };
        Link(span, previous);
        if (run is not null) Use(span, run);
        return span;
    }

    /// <summary>Puts a span taken out (<see cref="Remove"/>) back after <paramref name="previous"/>, as it was.</summary>
    public void PutBack(Span span, Span? previous)
    {
        byte[] run = span.Run;
        span.Run = DocxListRun.Empty;
        Link(span, previous);
        Use(span, run);
    }

    /// <summary>Takes a span out; it keeps its run.</summary>
    public void Remove(Span span)
    {
        byte[] run = span.Run;
        Use(span, DocxListRun.Empty);
        if (span.IsUnread) _unread.Remove(span);
        if (span.Previous is { } previous) previous.Next = span.Next; else _first = span.Next;
        if (span.Next is { } next) next.Previous = span.Previous;
        span.Previous = span.Next = null;
        span.IsLinked = false;
        span.Run = run;
    }

    public void SetRun(Span span, byte[] run)
    {
        if (span.IsUnread) { _unread.Remove(span); span.IsUnread = false; }
        Use(span, run);
    }

    public void SetUnread(Span span)
    {
        if (span.IsUnread) return;
        span.IsUnread = true;
        _unread.Add(span);
    }

    /// <summary>The first span to read before anything is asked about <paramref name="span"/>; null: none.</summary>
    public Span? FirstUnreadBefore(Span span) => _unread.Count > 0 && _unread.Min is { } first && first.Order < span.Order ? first : null;

    /// <summary>What stands before a span, for a counter that starts there.</summary>
    public IDocxListStart StartOf(Span span) => new Start(this, span);

    private sealed class Start(DocxListSpans spans, Span span) : IDocxListStart
    {
        public int[]? CountersOf(int listId) => spans.CountersBefore(span, listId);
        public bool IsUsed(int numId, int level) => spans._uses.TryGetValue((numId, level), out SortedSet<Span>? using_) && using_.Min!.Order < span.Order;
    }

    private int[]? CountersBefore(Span span, int listId)
    {
        if (FirstUnreadBefore(span) is not null) throw new InvalidOperationException("A span before this one is read first.");
        if (!_lists.TryGetValue(listId, out Node? node)) return null;
        Node first = node;
        while (first.Left is { } left) first = left;
        if (first.Span.Order >= span.Order) return null;
        var counters = (int[])first.Starts.Clone();
        for (Node? at = node; at is not null;)
        {
            if (at.Span.Order >= span.Order) { at = at.Left; continue; }
            at.Left?.All.ApplyTo(counters);
            at.Own.ApplyTo(counters);
            at = at.Right;
        }
        return counters;
    }

    /// <summary>
    /// The first span after <paramref name="after"/> by whose end every one of <paramref name="levels"/> (a bit each) of a list was given a number of its own,
    /// whatever it was before: O(log spans), a subtree's composed step tells whether it is in it. Null: no such span. Unread spans are read first.
    /// </summary>
    public Span? FirstSetting(Span after, int listId, int levels)
    {
        if (_unread.Count > 0) throw new InvalidOperationException("The unread spans are read first.");
        return _lists.TryGetValue(listId, out Node? root) ? FirstSetting(root, after.Order, ref levels) : null;
    }

    private static Span? FirstSetting(Node? at, long after, ref int levels)
    {
        if (at is null) return null;
        if (at.Span.Order <= after) return FirstSetting(at.Right, after, ref levels);
        if (FirstSetting(at.Left, after, ref levels) is { } found) return found;
        levels &= ~at.Own.SetLevels;
        if (levels == 0) return at.Span;
        // all of the right subtree is after: gone into only when it sets the rest
        if (at.Right is not { } right) return null;
        if ((levels & ~right.All.SetLevels) != 0) { levels &= ~right.All.SetLevels; return null; }
        return FirstSetting(right, after, ref levels);
    }

    /// <summary>The first span to read, wherever it is; null: none.</summary>
    public Span? FirstUnread => _unread.Count > 0 ? _unread.Min : null;

    private void Link(Span span, Span? previous)
    {
        Span? next = previous is null ? _first : previous.Next;
        long? Between()
        {
            if (previous is null && next is null) return 0;
            if (previous is null) return next!.Order - Gap;
            if (next is null) return previous.Order + Gap;
            long middle = previous.Order + (next.Order - previous.Order) / 2;
            return middle > previous.Order ? middle : null;
        }
        if (Between() is { } order) span.Order = order;
        else
        {
            // no gap left here (forty spans put in at one place, a quarter of a megabyte each): the orders are dealt again, and every
            // ordered set stays as it is, since none changes places
            long dealt = 0;
            for (Span? each = _first; each is not null; each = each.Next) each.Order = dealt += Gap;
            span.Order = Between()!.Value;
        }
        span.Previous = previous;
        span.Next = next;
        if (previous is null) _first = span; else previous.Next = span;
        if (next is not null) next.Previous = span;
        span.IsLinked = true;
        if (span.IsUnread) _unread.Add(span);
    }

    /// <summary>The span's functions become <paramref name="run"/>'s.</summary>
    private void Use(Span span, byte[] run)
    {
        if (span.Run.AsSpan().SequenceEqual(run)) return;
        DocxListFunction[] before = DocxListRun.Read(span.Run), after = DocxListRun.Read(run);
        span.Run = run;
        // the overrides it uses now and did not, or did and does not: who is the first to use one may change
        var added = new HashSet<(int, int)>();
        var moved = new HashSet<Span>();
        foreach (DocxListFunction list in after) foreach (DocxListFunction.Override o in list.Overrides) added.Add((o.NumId, o.Level));
        foreach (DocxListFunction list in before)
            foreach (DocxListFunction.Override o in list.Overrides)
            {
                OverridesForTest++;
                if (added.Remove((o.NumId, o.Level))) continue;
                SortedSet<Span> uses = _uses[(o.NumId, o.Level)];
                bool wasFirst = ReferenceEquals(uses.Min, span);
                uses.Remove(span);
                if (uses.Count == 0) _uses.Remove((o.NumId, o.Level));
                else if (wasFirst) moved.Add(uses.Min!);
            }
        foreach ((int, int) key in added)
        {
            OverridesForTest++;
            if (!_uses.TryGetValue(key, out SortedSet<Span>? uses)) _uses[key] = uses = new SortedSet<Span>(InOrder.Instance);
            Span? first = uses.Min;
            uses.Add(span);
            if (first is not null && ReferenceEquals(uses.Min, span)) moved.Add(first);
        }
        var kept = new HashSet<int>();
        foreach (DocxListFunction list in after) kept.Add(list.ListId);
        foreach (DocxListFunction list in before)
            if (!kept.Contains(list.ListId))
            {
                if (Without(_lists[list.ListId], span) is { } left) _lists[list.ListId] = left; else _lists.Remove(list.ListId);
            }
        foreach (DocxListFunction list in after) Put(span, list);
        foreach (Span other in moved)
            foreach (DocxListFunction list in DocxListRun.Read(other.Run))
                if (list.Overrides.Length > 0) Put(other, list);
    }

    private void Put(Span span, DocxListFunction list)
    {
        OverridesForTest += list.Overrides.Length;
        DocxListStep step = list.Resolve((numId, level) => !ReferenceEquals(_uses[(numId, level)].Min, span));
        _lists[list.ListId] = With(_lists.TryGetValue(list.ListId, out Node? root) ? root : null, new Node(span, step, list.Starts));
    }

    // The trees: by span order, and no node's span has a higher priority than its parent's.

    private static Node With(Node? at, Node node)
    {
        if (at is null) return node;
        if (ReferenceEquals(at.Span, node.Span)) { at.Own = node.Own; at.Starts = node.Starts; }
        else if (node.Span.Priority > at.Span.Priority)
        {
            (node.Left, node.Right) = Split(at, node.Span.Order);
            at = node;
        }
        else if (node.Span.Order < at.Span.Order) at.Left = With(at.Left, node);
        else at.Right = With(at.Right, node);
        at.Compose();
        return at;
    }

    private static Node? Without(Node at, Span span)
    {
        if (ReferenceEquals(at.Span, span)) return Joined(at.Left, at.Right);
        if (span.Order < at.Span.Order) at.Left = Without(at.Left!, span); else at.Right = Without(at.Right!, span);
        at.Compose();
        return at;
    }

    private static (Node? Before, Node? After) Split(Node? at, long order)
    {
        if (at is null) return (null, null);
        if (at.Span.Order < order)
        {
            (at.Right, Node? after) = Split(at.Right, order);
            at.Compose();
            return (at, after);
        }
        (Node? before, at.Left) = Split(at.Left, order);
        at.Compose();
        return (before, at);
    }

    private static Node? Joined(Node? left, Node? right)
    {
        if (left is null) return right;
        if (right is null) return left;
        if (left.Span.Priority >= right.Span.Priority) left.Right = Joined(left.Right, right); else { right.Left = Joined(left, right.Left); left = right; }
        left.Compose();
        return left;
    }

    /// <summary>For tests: what differs from the same spans put in one after the other anew (null: nothing).</summary>
    internal string? Check()
    {
        var fresh = new DocxListSpans();
        var pairs = new List<(Span Mine, Span Fresh)>();
        long? order = null;
        int unread = 0;
        for (Span? at = _first, last = null; at is not null; last = at, at = at.Next)
        {
            if (!at.IsLinked || !ReferenceEquals(at.Previous, last) || at.Order <= order || at.IsUnread != _unread.Contains(at)) return "a list span out of place";
            order = at.Order;
            if (at.IsUnread) unread++;
            pairs.Add((at, fresh.Add(pairs.Count == 0 ? null : pairs[pairs.Count - 1].Fresh, at.Run)));
        }
        if (unread != _unread.Count) return "an unread list span that is not there";
        if (!_lists.Keys.OrderBy(k => k).SequenceEqual(fresh._lists.Keys.OrderBy(k => k)) || !_uses.Keys.OrderBy(k => k).SequenceEqual(fresh._uses.Keys.OrderBy(k => k)))
            return "lists or overrides no span uses";
        foreach ((int, int) key in _uses.Keys)
            if (!ReferenceEquals(pairs.First(pair => ReferenceEquals(pair.Fresh, fresh._uses[key].Min)).Mine, _uses[key].Min)) return $"override {key}: the first span to use it";
        foreach (int list in _lists.Keys)
        {
            string Steps(Node? node) => node is null ? "" : $"{Steps(node.Left)}{Text(node.Own)} {Steps(node.Right)}";
            string Text(DocxListStep step) { var bytes = new List<byte>(); step.AppendTo(bytes); return Convert.ToBase64String(bytes.ToArray()); }
            if (Steps(_lists[list]) != Steps(fresh._lists[list]) || Text(_lists[list].All) != Text(fresh._lists[list].All)) return $"list {list}: its spans' steps";
        }
        return null;
    }
}
