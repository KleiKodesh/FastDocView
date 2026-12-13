namespace FastDocView.Docx;

/// <summary>
/// The held body's per-block facts the index sums or lists - text length (scroll weights), headings, saved page breaks -
/// as a second red-black tree beside <see cref="DocxPieceTree"/>, over block records instead of bytes. It is VS Code's piece
/// tree again (src/vs/editor/common/model/pieceTreeTextBuffer/pieceTreeBase.ts, rbTreeBase.ts; github.com/microsoft/vscode,
/// main, read 2026-12-13) with a block as the unit: buffers of records (buffer 1 = the opened index's blocks, read-only;
/// buffer 0 = the change buffer, append-only, VS Code <c>_buffers[0]</c>), pieces = record ranges of one buffer, every node
/// caches its left subtree's blocks, text length, headings and page breaks (VS Code <c>size_left</c> / <c>lf_left</c>).
/// Per buffer, the text length before each record (VS Code <c>lineStarts</c>: a prefix array, so a piece's sums and a split
/// cost O(1) / O(log n)). A block-changing edit is VS Code's delete + insert over block positions: O((changed blocks + pieces
/// touched) · log n), the rest of the document is never copied. Headings and page breaks are listed (with their block
/// numbers) only when asked, by walking the subtrees that hold any: O(k log n) for k of them.
/// </summary>
internal sealed class DocxBlockRecordTree : DocxRedBlackTree<DocxBlockRecordTree.Piece, DocxBlockRecordTree.Metrics>
{
    /// <summary>A subtree's blocks, text length, headings and page breaks (VS Code <c>size_left</c> + <c>lf_left</c>).</summary>
    internal readonly record struct Metrics(int Blocks, long Text, int Headings, int Pages) : IDocxTreeMetrics<Metrics>
    {
        public Metrics Plus(Metrics other) => new(Blocks + other.Blocks, Text + other.Text, Headings + other.Headings, Pages + other.Pages);
        public Metrics Minus(Metrics other) => new(Blocks - other.Blocks, Text - other.Text, Headings - other.Headings, Pages - other.Pages);
        public bool IsZero => Blocks == 0 && Text == 0 && Headings == 0 && Pages == 0;
    }

    /// <summary>A piece (VS Code <c>Piece</c>): records [Start, Start + Count) of one buffer, with their sums.</summary>
    internal readonly record struct Piece(int Buffer, int Start, int Count, long Text, int FirstHeading, int HeadingCount, int FirstPage, int PageCount);

    /// <summary>
    /// A record buffer (VS Code <c>StringBuffer</c>): the text length before each record (count + 1 entries, from 0), and the
    /// headings / page breaks in record order, each with its record ordinal as <c>BlockIndex</c>.
    /// </summary>
    private sealed class RecordBuffer
    {
        public readonly List<long> TextBefore = [0];
        public readonly List<WordDocumentHeading> Headings = [];
        public readonly List<WordDocumentPageAnchor> Pages = [];
        public int Count => TextBefore.Count - 1;

        public int HeadingsBefore(int record) => LowerBound(Headings, record, static h => h.BlockIndex);
        public int PagesBefore(int record) => LowerBound(Pages, record, static p => p.BlockIndex);

        private static int LowerBound<T>(List<T> items, int record, Func<T, int> block)
        {
            int low = 0, high = items.Count;
            while (low < high)
            {
                int middle = (low + high) >> 1;
                if (block(items[middle]) < record) low = middle + 1; else high = middle;
            }
            return low;
        }
    }

    private readonly RecordBuffer[] _buffers = [new RecordBuffer(), new RecordBuffer()];

    /// <summary>Goes up on every change (VS Code's version id): an index made at another version refuses to read the tree.</summary>
    public long Version { get; private set; }

    /// <summary>VS Code <c>_lastChangeBufferPos</c>: where the change buffer ended after the last records put into it.</summary>
    private int _lastChangeBufferPos;

    /// <summary>The whole tree's sums (VS Code <c>computeBufferMetadata</c>, after every change).</summary>
    public Metrics Total { get; private set; }

    public int BlockCount => Total.Blocks;

    /// <summary>
    /// The tree over the opened body's blocks: their text lengths, headings and page breaks (block order). One pass over
    /// <paramref name="textLengths"/> for the prefix (VS Code <c>createLineStarts</c> on an original chunk).
    /// </summary>
    public DocxBlockRecordTree(IReadOnlyList<int> textLengths, IReadOnlyList<WordDocumentHeading> headings, IReadOnlyList<WordDocumentPageAnchor> pages)
    {
        RecordBuffer original = _buffers[1];
        original.TextBefore.Capacity = textLengths.Count + 1;
        long sum = 0;
        for (int i = 0; i < textLengths.Count; i++) original.TextBefore.Add(sum += textLengths[i]);
        original.Headings.AddRange(headings);
        original.Pages.AddRange(pages);
        if (textLengths.Count > 0) RbInsertRight(null, CreatePiece(1, 0, textLengths.Count));
        ComputeTotal();
    }

    protected override Metrics MetricsOf(in Piece piece) => new(piece.Count, piece.Text, piece.HeadingCount, piece.PageCount);

    private Piece CreatePiece(int bufferIndex, int start, int count)
    {
        RecordBuffer buffer = _buffers[bufferIndex];
        int firstHeading = buffer.HeadingsBefore(start), firstPage = buffer.PagesBefore(start);
        return new Piece(bufferIndex, start, count, buffer.TextBefore[start + count] - buffer.TextBefore[start],
                         firstHeading, buffer.HeadingsBefore(start + count) - firstHeading, firstPage, buffer.PagesBefore(start + count) - firstPage);
    }

    /// <summary>VS Code <c>computeBufferMetadata</c>: the totals down the right spine.</summary>
    private void ComputeTotal()
    {
        Metrics total = default;
        for (Node x = _root; x != _sentinel; x = x.Right) total = total.Plus(x.LeftMetrics).Plus(MetricsOf(x.Piece));
        Total = total;
    }

    /// <summary>VS Code <c>nodeAt2</c> by block: the node holding <paramref name="block"/>, its ordinal in the piece, and the sums before the node.</summary>
    private (Node Node, int Remainder, Metrics Before) NodeAtBlock(int block)
    {
        Node x = _root;
        Metrics before = default;
        while (x != _sentinel)
        {
            if (x.LeftMetrics.Blocks > block) x = x.Left;
            else if (x.LeftMetrics.Blocks + x.Piece.Count > block) return (x, block - x.LeftMetrics.Blocks, before.Plus(x.LeftMetrics));
            else
            {
                block -= x.LeftMetrics.Blocks + x.Piece.Count;
                before = before.Plus(x.LeftMetrics).Plus(MetricsOf(x.Piece));
                x = x.Right;
            }
        }
        throw new ArgumentOutOfRangeException(nameof(block));
    }

    /// <summary>The text length of one block.</summary>
    public int TextLengthOf(int block)
    {
        var (node, remainder, _) = NodeAtBlock(block);
        List<long> before = _buffers[node.Piece.Buffer].TextBefore;
        int at = node.Piece.Start + remainder;
        return (int)(before[at + 1] - before[at]);
    }

    /// <summary>The text length of blocks [0, <paramref name="block"/>) (VS Code <c>getAccumulatedValue</c>).</summary>
    public long TextBefore(int block)
    {
        if (block <= 0) return 0;
        if (block >= BlockCount) return Total.Text;
        var (node, remainder, before) = NodeAtBlock(block);
        List<long> starts = _buffers[node.Piece.Buffer].TextBefore;
        return before.Text + starts[node.Piece.Start + remainder] - starts[node.Piece.Start];
    }

    /// <summary>Text-length totals of every <paramref name="groupSize"/> blocks (what the index file stores): two sums a group, O(groups · log n).</summary>
    public int[] GroupTotals(int groupSize)
    {
        var totals = new int[(BlockCount + groupSize - 1) / groupSize];
        long before = 0;
        for (int group = 0; group < totals.Length; group++)
        {
            long through = TextBefore(Math.Min(BlockCount, (group + 1) * groupSize));
            totals[group] = (int)(through - before);
            before = through;
        }
        return totals;
    }

    /// <summary>
    /// Blocks [<paramref name="first"/>, first + <paramref name="removed"/>) become records of <paramref name="textLengths"/>,
    /// with <paramref name="headings"/> / <paramref name="pages"/> (block indexes from 0 = <paramref name="first"/>, block
    /// order): VS Code <c>_doApplyEdits</c> for one operation - the new records appended to the change buffer
    /// (<c>appendToChangeBuffer</c>), the range deleted (split at both ends, <c>deleteNodes</c>), one piece inserted.
    /// </summary>
    public void Replace(int first, int removed, IReadOnlyList<int> textLengths, IEnumerable<WordDocumentHeading> headings, IEnumerable<WordDocumentPageAnchor> pages)
    {
        if (first < 0 || removed < 0 || first + removed > BlockCount) throw new ArgumentOutOfRangeException(nameof(first));
        // validate and append first: a bad record leaves the tree as it was
        RecordBuffer change = _buffers[0];
        int start = change.Count;
        var newHeadings = headings.Select(h => h with { BlockIndex = h.BlockIndex + start }).ToList();
        var newPages = pages.Select(p => p with { BlockIndex = p.BlockIndex + start }).ToList();
        if (newHeadings.Any(h => h.BlockIndex < start || h.BlockIndex >= start + textLengths.Count)
            || newPages.Any(p => p.BlockIndex < start || p.BlockIndex >= start + textLengths.Count))
            throw new ArgumentException("A heading or page break lies outside the new blocks.");
        long sum = change.TextBefore[start];
        for (int i = 0; i < textLengths.Count; i++) change.TextBefore.Add(sum += textLengths[i]);
        change.Headings.AddRange(newHeadings.OrderBy(h => h.BlockIndex));
        change.Pages.AddRange(newPages.OrderBy(p => p.BlockIndex));

        Version++;
        if (removed > 0)
        {
            Node? end = SplitBefore(first + removed);
            Node from = SplitBefore(first)!;
            var nodesToDel = new List<Node>();
            for (Node node = from; node != _sentinel && node != end; node = node.Next(_sentinel)) nodesToDel.Add(node);
            foreach (Node node in nodesToDel) RbDelete(node);
        }
        if (textLengths.Count > 0)
        {
            // VS Code insert: the node ending where the records go in, holding the end of the change buffer, grows
            // (appendToNode, the "changed buffer" branch); otherwise a new piece, left of the node starting there
            Node? before = first > 0 ? NodeEndingAt(first) : null;
            if (before is { } node && node.Piece.Buffer == 0 && node.Piece.Start + node.Piece.Count == _lastChangeBufferPos && _lastChangeBufferPos == start)
            {
                Piece old = node.Piece;
                node.Piece = CreatePiece(0, old.Start, old.Count + textLengths.Count);
                UpdateTreeMetadata(node, MetricsOf(node.Piece).Minus(MetricsOf(old)));
            }
            else
            {
                Piece piece = CreatePiece(0, start, textLengths.Count);
                if (first >= BlockCountNow()) RbInsertRight(_root == _sentinel ? null : Righttest(_root), piece);
                else RbInsertLeft(SplitBefore(first), piece);
            }
            _lastChangeBufferPos = start + textLengths.Count;
        }
        ComputeTotal();
    }

    /// <summary>The node whose last block is block <paramref name="block"/> - 1, or null when that block is inside a node.</summary>
    private Node? NodeEndingAt(int block)
    {
        var (node, remainder, _) = NodeAtBlock(block - 1);
        return remainder == node.Piece.Count - 1 ? node : null;
    }

    private int BlockCountNow()
    {
        int blocks = 0;
        for (Node x = _root; x != _sentinel; x = x.Right) blocks += x.LeftMetrics.Blocks + x.Piece.Count;
        return blocks;
    }

    /// <summary>
    /// The node that starts at <paramref name="block"/>, splitting the piece that holds it when the block lies inside it
    /// (VS Code <c>deleteNodeTail</c> + <c>rbInsertRight</c> of the rest); null past the last block.
    /// </summary>
    private Node? SplitBefore(int block)
    {
        if (block >= BlockCountNow()) return null;
        var (node, remainder, _) = NodeAtBlock(block);
        if (remainder == 0) return node;
        Piece old = node.Piece;
        Piece head = CreatePiece(old.Buffer, old.Start, remainder), tail = CreatePiece(old.Buffer, old.Start + remainder, old.Count - remainder);
        node.Piece = head;
        UpdateTreeMetadata(node, MetricsOf(head).Minus(MetricsOf(old)));
        return RbInsertRight(node, tail);
    }

    /// <summary>The headings in block order, with their block indexes: only subtrees holding any are walked.</summary>
    public WordDocumentHeading[] Headings()
    {
        var result = new List<WordDocumentHeading>(Total.Headings);
        Walk(_root, Total.Headings, 0, static m => m.Headings, (piece, blockBase) =>
        {
            List<WordDocumentHeading> source = _buffers[piece.Buffer].Headings;
            for (int i = piece.FirstHeading; i < piece.FirstHeading + piece.HeadingCount; i++)
                result.Add(source[i] with { BlockIndex = blockBase + source[i].BlockIndex - piece.Start });
        });
        return result.ToArray();
    }

    /// <summary>The saved page breaks in body order, with their block indexes and page numbers (position + 1).</summary>
    public WordDocumentPageAnchor[] PageAnchors()
    {
        var result = new List<WordDocumentPageAnchor>(Total.Pages);
        Walk(_root, Total.Pages, 0, static m => m.Pages, (piece, blockBase) =>
        {
            List<WordDocumentPageAnchor> source = _buffers[piece.Buffer].Pages;
            for (int i = piece.FirstPage; i < piece.FirstPage + piece.PageCount; i++)
                result.Add(source[i] with { BlockIndex = blockBase + source[i].BlockIndex - piece.Start, PageIndex = result.Count + 1 });
        });
        return result.ToArray();
    }

    /// <summary>In order over the subtree at <paramref name="node"/> holding <paramref name="total"/> items; empty subtrees skipped.</summary>
    private void Walk(Node node, int total, int blockBase, Func<Metrics, int> count, Action<Piece, int> visit)
    {
        while (node != _sentinel && total > 0)
        {
            int left = count(node.LeftMetrics), own = count(MetricsOf(node.Piece));
            Walk(node.Left, left, blockBase, count, visit);
            blockBase += node.LeftMetrics.Blocks;
            if (own > 0) visit(node.Piece, blockBase);
            blockBase += node.Piece.Count;
            total -= left + own;
            node = node.Right;
        }
    }

    /// <summary>For tests: the pieces in the tree.</summary>
    internal int PieceCount
    {
        get
        {
            int count = 0;
            for (Node x = _root == _sentinel ? _sentinel : Leftest(_root); x != _sentinel; x = x.Next(_sentinel)) count++;
            return count;
        }
    }

    /// <summary>For tests: every node's cached left sums equal its left subtree's, and the red-black rules hold.</summary>
    internal string? Check()
    {
        if (_sentinel.Color != NodeColor.Black || !_sentinel.LeftMetrics.IsZero) return "sentinel";
        if (_root != _sentinel && _root.Color != NodeColor.Black) return "root not black";
        string? error = null;
        Metrics total = CheckNode(_root, ref error, out _);
        if (error is null && total != Total) error = $"total {Total}, tree {total}";
        return error;
    }

    private Metrics CheckNode(Node node, ref string? error, out int blackHeight)
    {
        blackHeight = 1;
        if (node == _sentinel) return default;
        Metrics left = CheckNode(node.Left, ref error, out int leftHeight), right = CheckNode(node.Right, ref error, out int rightHeight);
        if (error is null && node.LeftMetrics != left) error = $"left metrics {node.LeftMetrics}, subtree {left}";
        if (error is null && leftHeight != rightHeight) error = "black heights differ";
        if (error is null && node.Color == NodeColor.Red && (node.Left.Color == NodeColor.Red || node.Right.Color == NodeColor.Red)) error = "red node with a red child";
        blackHeight = leftHeight + (node.Color == NodeColor.Black ? 1 : 0);
        return left.Plus(MetricsOf(node.Piece)).Plus(right);
    }
}
