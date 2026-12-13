namespace FastDocView.Docx;

/// <summary>
/// The edited w:body as a piece tree, ported from VS Code (github.com/microsoft/vscode,
/// src/vs/editor/common/model/pieceTreeTextBuffer/pieceTreeBase.ts and rbTreeBase.ts): a red-black tree of pieces over
/// read-only original bytes and append-only added bytes. Each node caches the size of its left subtree and - instead of
/// VS Code's line feeds (<c>lf_left</c>) - the block starts and ends in it, so offset -> node and block -> offset are
/// O(log n) and no edit rescans the body. VS Code's CRLF handling has no counterpart: a block boundary is one position.
/// Buffer 0 is the change buffer (VS Code <c>_buffers[0]</c>); the original body is buffer 1.
/// </summary>
internal sealed class DocxPieceTree : DocxRedBlackTree<DocxPieceTree.Piece, DocxPieceTree.PieceMetrics>
{
    /// <summary>VS Code <c>size_left</c> + <c>lf_left</c>: bytes, block starts and block ends of a subtree.</summary>
    internal readonly record struct PieceMetrics(long Size, int Starts, int Ends) : IDocxTreeMetrics<PieceMetrics>
    {
        public PieceMetrics Plus(PieceMetrics other) => new(Size + other.Size, Starts + other.Starts, Ends + other.Ends);
        public PieceMetrics Minus(PieceMetrics other) => new(Size - other.Size, Starts - other.Starts, Ends - other.Ends);
        public bool IsZero => Size == 0 && Starts == 0 && Ends == 0;
    }

    protected override PieceMetrics MetricsOf(in Piece piece) => new(piece.Length, piece.StartCount, piece.EndCount);

    /// <summary>VS Code <c>AverageBufferSize</c>: an insert longer than this gets buffers of its own (<c>createNewPieces</c>).</summary>
    internal const int AverageBufferSize = 65535;

    /// <summary>A piece (VS Code <c>Piece</c>): a range of one buffer, with the block starts / ends inside it.</summary>
    /// <param name="FirstStart">Buffer ordinal of the first block start at or after <paramref name="Start"/>.</param>
    /// <param name="FirstEnd">Buffer ordinal of the first block end after <paramref name="Start"/>.</param>
    internal readonly record struct Piece(int BufferIndex, long Start, long Length, int FirstStart, int StartCount, int FirstEnd, int EndCount)
    {
        public long End => Start + Length;
    }

    private readonly List<DocxPieceBuffer> _buffers = new();
    private DocxAddedBuffer ChangeBuffer => (DocxAddedBuffer)_buffers[0];
    /// <summary>VS Code <c>_lastChangeBufferPos</c>: where the change buffer ended after the last insert into it.</summary>
    private long _lastChangeBufferPos;
    private (Node Node, long NodeStartOffset)? _searchCache;   // PieceTreeSearchCache(1)

    public DocxPieceTree(DocxPieceBuffer original)
    {
        _buffers.Add(new DocxAddedBuffer());
        _buffers.Add(original);
        if (original.Length > 0) RbInsertRight(null, CreatePiece(1, 0, original.Length));
        ComputeBufferMetadata();
    }

    public long Length { get; private set; }

    /// <summary>The blocks of the body as it stands (VS Code <c>getLineCount</c>).</summary>
    public int BlockCount { get; private set; }

    /// <summary>Block ends in the body: equal to <see cref="BlockCount"/> whenever every edit replaces whole blocks.</summary>
    public int BlockEndCount { get; private set; }

    /// <summary>Goes up on every change (VS Code's version id): a view made at one version refuses to read at another.</summary>
    public long Version { get; private set; }

    #region pieces

    private Piece CreatePiece(int bufferIndex, long start, long length)
    {
        DocxPieceBuffer buffer = _buffers[bufferIndex];
        int firstStart = buffer.StartsBefore(start), firstEnd = buffer.EndsAtOrBefore(start);
        return new Piece(bufferIndex, start, length, firstStart, buffer.StartsBefore(start + length) - firstStart,
                         firstEnd, buffer.EndsAtOrBefore(start + length) - firstEnd);
    }

    /// <summary>VS Code <c>computeBufferMetadata</c>.</summary>
    private void ComputeBufferMetadata()
    {
        long length = 0;
        int blocks = 0, ends = 0;
        for (Node x = _root; x != _sentinel; x = x.Right)
        {
            length += x.LeftMetrics.Size + x.Piece.Length;
            blocks += x.LeftMetrics.Starts + x.Piece.StartCount;
            ends += x.LeftMetrics.Ends + x.Piece.EndCount;
        }
        Version++;
        Length = length;
        BlockCount = blocks;
        BlockEndCount = ends;
        ValidateSearchCache(Length);
    }

    #endregion

    #region reading

    /// <summary>VS Code <c>nodeAt</c>: the node holding <paramref name="offset"/> (a node's end counts as in it).</summary>
    private (Node Node, long Remainder, long NodeStartOffset) NodeAt(long offset)
    {
        if (_searchCache is { } cache && cache.NodeStartOffset <= offset && cache.NodeStartOffset + cache.Node.Piece.Length >= offset)
            return (cache.Node, offset - cache.NodeStartOffset, cache.NodeStartOffset);
        Node x = _root;
        long nodeStartOffset = 0;
        while (x != _sentinel)
        {
            if (x.LeftMetrics.Size > offset) x = x.Left;
            else if (x.LeftMetrics.Size + x.Piece.Length >= offset)
            {
                nodeStartOffset += x.LeftMetrics.Size;
                _searchCache = (x, nodeStartOffset);
                return (x, offset - x.LeftMetrics.Size, nodeStartOffset);
            }
            else
            {
                offset -= x.LeftMetrics.Size + x.Piece.Length;
                nodeStartOffset += x.LeftMetrics.Size + x.Piece.Length;
                x = x.Right;
            }
        }
        throw new ArgumentOutOfRangeException(nameof(offset));
    }

    /// <summary>The offset of block <paramref name="block"/>'s first byte (VS Code <c>nodeAt2</c> by line).</summary>
    public long BlockStartOffset(int block) => BlockBoundary(block, ends: false);

    /// <summary>The offset just past block <paramref name="block"/>'s last byte.</summary>
    public long BlockEndOffset(int block) => BlockBoundary(block, ends: true);

    private long BlockBoundary(int block, bool ends)
    {
        if ((uint)block >= (uint)(ends ? BlockEndCount : BlockCount)) throw new ArgumentOutOfRangeException(nameof(block));
        Node x = _root;
        long offset = 0;
        while (x != _sentinel)
        {
            int left = ends ? x.LeftMetrics.Ends : x.LeftMetrics.Starts, inPiece = ends ? x.Piece.EndCount : x.Piece.StartCount;
            if (left > block) x = x.Left;
            else if (left + inPiece > block)
            {
                DocxPieceBuffer buffer = _buffers[x.Piece.BufferIndex];
                int ordinal = (ends ? x.Piece.FirstEnd : x.Piece.FirstStart) + block - left;
                return offset + x.LeftMetrics.Size + (ends ? buffer.BlockEnd(ordinal) : buffer.BlockStart(ordinal)) - x.Piece.Start;
            }
            else
            {
                block -= left + inPiece;
                offset += x.LeftMetrics.Size + x.Piece.Length;
                x = x.Right;
            }
        }
        throw new InvalidOperationException("The piece tree's block counts are out of step.");
    }

    /// <summary>How many blocks start before <paramref name="offset"/>: the index of the block starting at or after it.</summary>
    public int BlocksBefore(long offset)
    {
        if (offset <= 0) return 0;
        if (offset >= Length) return BlockCount;
        Node x = _root;
        int blocks = 0;
        while (x != _sentinel)
        {
            if (x.LeftMetrics.Size >= offset) x = x.Left;
            else if (x.LeftMetrics.Size + x.Piece.Length >= offset)
            {
                long remainder = offset - x.LeftMetrics.Size;
                Piece piece = x.Piece;
                return blocks + x.LeftMetrics.Starts + _buffers[piece.BufferIndex].StartsBefore(piece.Start + remainder) - piece.FirstStart;
            }
            else
            {
                blocks += x.LeftMetrics.Starts + x.Piece.StartCount;
                offset -= x.LeftMetrics.Size + x.Piece.Length;
                x = x.Right;
            }
        }
        return blocks;
    }

    /// <summary>Copies the bytes [<paramref name="start"/>, start + destination.Length) (VS Code <c>getValueInRange</c>).</summary>
    public void Read(long start, Span<byte> destination)
    {
        if (start < 0 || start + destination.Length > Length) throw new ArgumentOutOfRangeException(nameof(start));
        if (destination.IsEmpty) return;
        var (node, remainder, _) = NodeAt(start);
        if (remainder == node.Piece.Length) { node = node.Next(_sentinel); remainder = 0; }
        int done = 0;
        while (done < destination.Length && node != _sentinel)
        {
            Piece piece = node.Piece;
            int count = (int)Math.Min(piece.Length - remainder, destination.Length - done);
            _buffers[piece.BufferIndex].Read(piece.Start + remainder, destination.Slice(done, count));
            done += count;
            remainder = 0;
            node = node.Next(_sentinel);
        }
    }

    public byte[] Read(long start, long length)
    {
        var bytes = new byte[length];
        Read(start, bytes);
        return bytes;
    }

    /// <summary>The pieces in document order (VS Code <c>PieceTreeSnapshot</c>): valid for good, buffers are never rewritten.</summary>
    public Piece[] Snapshot()
    {
        var pieces = new List<Piece>();
        for (Node x = _root == _sentinel ? _sentinel : Leftest(_root); x != _sentinel; x = x.Next(_sentinel)) pieces.Add(x.Piece);
        return pieces.ToArray();
    }

    /// <summary>
    /// Puts the tree back to a <see cref="Snapshot"/> (VS Code <c>create</c> from pieces). <paramref name="version"/>: the
    /// <see cref="Version"/> the snapshot was taken at, when nothing read the tree in between (a change failed halfway and is
    /// taken back): the same pieces read the same bytes, so views made at that version stay valid.
    /// </summary>
    public void Restore(Piece[] pieces, long? version = null)
    {
        _root = _sentinel;
        _searchCache = null;    // not in VS Code (its snapshots are read-only): every node is new here
        Node? last = null;
        foreach (Piece piece in pieces) last = RbInsertRight(last, piece);
        _lastChangeBufferPos = -1;    // no append-to-node until the next insert sets it
        ComputeBufferMetadata();
        if (version is { } same) Version = same;
    }

    /// <summary>The buffer a snapshot's piece reads from (for writers streaming the pieces).</summary>
    public DocxPieceBuffer BufferOf(Piece piece) => _buffers[piece.BufferIndex];

    #endregion

    #region editing

    /// <summary>
    /// Replaces bytes [<paramref name="start"/>, <paramref name="end"/>) with <paramref name="bytes"/>, whose blocks start / end
    /// at <paramref name="blockStarts"/> / <paramref name="blockEnds"/> (relative to <paramref name="bytes"/>): VS Code
    /// <c>_doApplyEdits</c> for one operation, a delete then an insert.
    /// </summary>
    /// <summary>For tests: run between the delete and the insert of <see cref="Replace"/> (throws there to fail a change halfway).</summary>
    internal Action? FailAfterDeleteForTest { get; set; }

    public void Replace(long start, long end, ReadOnlySpan<byte> bytes, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds)
    {
        if (start < 0 || end < start || end > Length) throw new ArgumentOutOfRangeException(nameof(start));
        if (end > start) Delete(start, end - start);
        FailAfterDeleteForTest?.Invoke();
        if (!bytes.IsEmpty) Insert(start, bytes, blockStarts, blockEnds);
    }

    /// <summary>VS Code <c>PieceTreeBase.insert</c> without its CRLF checks.</summary>
    public void Insert(long offset, ReadOnlySpan<byte> value, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds)
    {
        if (value.IsEmpty) return;
        if (_root != _sentinel)
        {
            var (node, remainder, nodeStartOffset) = NodeAt(offset);
            Piece piece = node.Piece;
            if (piece.BufferIndex == 0 && piece.End == _lastChangeBufferPos && nodeStartOffset + piece.Length == offset
                && value.Length < AverageBufferSize)
            {
                // changed buffer
                AppendToNode(node, value, blockStarts, blockEnds);
                ComputeBufferMetadata();
                return;
            }
            if (nodeStartOffset == offset)
            {
                InsertContentToNodeLeft(value, blockStarts, blockEnds, node);
                ValidateSearchCache(offset);
            }
            else if (nodeStartOffset + piece.Length > offset)
            {
                // inserting into the middle of a node
                long insertPosInBuffer = piece.Start + remainder;
                Piece newRightPiece = CreatePiece(piece.BufferIndex, insertPosInBuffer, piece.End - insertPosInBuffer);
                DeleteNodeTail(node, insertPosInBuffer);
                List<Piece> newPieces = CreateNewPieces(value, blockStarts, blockEnds);
                if (newRightPiece.Length > 0) RbInsertRight(node, newRightPiece);
                Node tmpNode = node;
                foreach (Piece newPiece in newPieces) tmpNode = RbInsertRight(tmpNode, newPiece);
            }
            else InsertContentToNodeRight(value, blockStarts, blockEnds, node);
        }
        else
        {
            List<Piece> pieces = CreateNewPieces(value, blockStarts, blockEnds);
            Node node = RbInsertLeft(null, pieces[0]);
            for (int k = 1; k < pieces.Count; k++) node = RbInsertRight(node, pieces[k]);
        }
        ComputeBufferMetadata();
    }

    /// <summary>VS Code <c>PieceTreeBase.delete</c> without its CRLF checks.</summary>
    public void Delete(long offset, long count)
    {
        if (count <= 0 || _root == _sentinel) return;
        var startPosition = NodeAt(offset);
        var endPosition = NodeAt(offset + count);
        Node startNode = startPosition.Node, endNode = endPosition.Node;

        if (startNode == endNode)
        {
            long startSplitPosInBuffer = startNode.Piece.Start + startPosition.Remainder;
            long endSplitPosInBuffer = startNode.Piece.Start + endPosition.Remainder;
            if (startPosition.NodeStartOffset == offset)
            {
                if (count == startNode.Piece.Length)
                {
                    RbDelete(startNode);    // delete node
                    ComputeBufferMetadata();
                    return;
                }
                DeleteNodeHead(startNode, endSplitPosInBuffer);
                ValidateSearchCache(offset);
                ComputeBufferMetadata();
                return;
            }
            if (startPosition.NodeStartOffset + startNode.Piece.Length == offset + count)
            {
                DeleteNodeTail(startNode, startSplitPosInBuffer);
                ComputeBufferMetadata();
                return;
            }
            // delete content in the middle: this node is split
            ShrinkNode(startNode, startSplitPosInBuffer, endSplitPosInBuffer);
            ComputeBufferMetadata();
            return;
        }

        var nodesToDel = new List<Node>();
        DeleteNodeTail(startNode, startNode.Piece.Start + startPosition.Remainder);
        ValidateSearchCache(offset);
        if (startNode.Piece.Length == 0) nodesToDel.Add(startNode);

        // update last touched node
        DeleteNodeHead(endNode, endNode.Piece.Start + endPosition.Remainder);
        if (endNode.Piece.Length == 0) nodesToDel.Add(endNode);

        // delete nodes in between
        for (Node node = startNode.Next(_sentinel); node != _sentinel && node != endNode; node = node.Next(_sentinel)) nodesToDel.Add(node);
        DeleteNodes(nodesToDel);
        ComputeBufferMetadata();
    }

    private void InsertContentToNodeLeft(ReadOnlySpan<byte> value, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds, Node node)
    {
        List<Piece> newPieces = CreateNewPieces(value, blockStarts, blockEnds);
        Node newNode = RbInsertLeft(node, newPieces[newPieces.Count - 1]);
        for (int k = newPieces.Count - 2; k >= 0; k--) newNode = RbInsertLeft(newNode, newPieces[k]);
    }

    private void InsertContentToNodeRight(ReadOnlySpan<byte> value, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds, Node node)
    {
        List<Piece> newPieces = CreateNewPieces(value, blockStarts, blockEnds);
        Node tmpNode = RbInsertRight(node, newPieces[0]);
        for (int k = 1; k < newPieces.Count; k++) tmpNode = RbInsertRight(tmpNode, newPieces[k]);
    }

    private void DeleteNodes(List<Node> nodes)
    {
        foreach (Node node in nodes) RbDelete(node);
    }

    /// <summary>
    /// VS Code <c>createNewPieces</c>: content over <see cref="AverageBufferSize"/> gets buffers of its own, cut into
    /// chunks of about that size; anything smaller is appended to the change buffer.
    /// </summary>
    private List<Piece> CreateNewPieces(ReadOnlySpan<byte> text, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds)
    {
        var pieces = new List<Piece>();
        if (text.Length > AverageBufferSize)
        {
            int at = 0, startAt = 0, endAt = 0;
            while (at < text.Length)
            {
                int length = Math.Min(AverageBufferSize, text.Length - at);
                if (at + length < text.Length) length = Utf8CharBoundaryBefore(text, at + length) - at;
                int startTo = startAt, endTo = endAt;
                while (startTo < blockStarts.Length && blockStarts[startTo] < at + length) startTo++;
                while (endTo < blockEnds.Length && blockEnds[endTo] <= at + length) endTo++;
                var buffer = new DocxAddedBuffer(length);
                buffer.Append(text.Slice(at, length), Relative(blockStarts.Slice(startAt, startTo - startAt), at),
                              Relative(blockEnds.Slice(endAt, endTo - endAt), at));
                _buffers.Add(buffer);
                pieces.Add(CreatePiece(_buffers.Count - 1, 0, length));
                at += length;
                startAt = startTo;
                endAt = endTo;
            }
            return pieces;
        }
        long startOffset = ChangeBuffer.Append(text, blockStarts, blockEnds);
        _lastChangeBufferPos = ChangeBuffer.Length;
        pieces.Add(CreatePiece(0, startOffset, text.Length));
        return pieces;
    }

    /// <summary>A chunk ends on a character boundary (VS Code keeps a high surrogate back).</summary>
    private static int Utf8CharBoundaryBefore(ReadOnlySpan<byte> text, int index)
    {
        int at = index;
        while (at > 0 && (text[at] & 0xC0) == 0x80) at--;
        return at > 0 ? at : index;
    }

    /// <summary>
    /// A chunk's own block lists: a block's start and end may fall in different chunks (unlike VS Code's line starts, our
    /// starts and ends are two lists, each kept in the chunk holding that position).
    /// </summary>
    private static int[] Relative(ReadOnlySpan<int> offsets, int at)
    {
        var relative = new int[offsets.Length];
        for (int i = 0; i < offsets.Length; i++) relative[i] = offsets[i] - at;
        return relative;
    }

    /// <summary>
    /// VS Code <c>appendToNode</c>: typing at the end of the last insert grows that piece in place. Unlike VS Code's lines,
    /// a block may start or end at the appended bytes; the change buffer records them, the piece recounts them.
    /// </summary>
    private void AppendToNode(Node node, ReadOnlySpan<byte> value, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds)
    {
        ChangeBuffer.Append(value, blockStarts, blockEnds);
        Piece old = node.Piece;
        node.Piece = CreatePiece(0, old.Start, old.Length + value.Length);
        _lastChangeBufferPos = ChangeBuffer.Length;
        UpdateTreeMetadata(node, new PieceMetrics(value.Length, node.Piece.StartCount - old.StartCount, node.Piece.EndCount - old.EndCount));
    }

    private void DeleteNodeTail(Node node, long newEnd)
    {
        Piece old = node.Piece;
        node.Piece = CreatePiece(old.BufferIndex, old.Start, newEnd - old.Start);
        UpdateTreeMetadata(node, new PieceMetrics(node.Piece.Length - old.Length, node.Piece.StartCount - old.StartCount, node.Piece.EndCount - old.EndCount));
    }

    private void DeleteNodeHead(Node node, long newStart)
    {
        Piece old = node.Piece;
        node.Piece = CreatePiece(old.BufferIndex, newStart, old.End - newStart);
        UpdateTreeMetadata(node, new PieceMetrics(node.Piece.Length - old.Length, node.Piece.StartCount - old.StartCount, node.Piece.EndCount - old.EndCount));
    }

    private void ShrinkNode(Node node, long start, long end)
    {
        Piece old = node.Piece;
        node.Piece = CreatePiece(old.BufferIndex, old.Start, start - old.Start);
        UpdateTreeMetadata(node, new PieceMetrics(node.Piece.Length - old.Length, node.Piece.StartCount - old.StartCount, node.Piece.EndCount - old.EndCount));
        RbInsertRight(node, CreatePiece(old.BufferIndex, end, old.End - end));
    }

    /// <summary>VS Code <c>PieceTreeSearchCache.validate</c> (limit 1).</summary>
    private void ValidateSearchCache(long offset)
    {
        if (_searchCache is { } cache && (cache.Node.Parent is null || cache.NodeStartOffset >= offset)) _searchCache = null;
    }

    #endregion
}
