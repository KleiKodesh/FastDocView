namespace FastDocView.Docx;

/// <summary>
/// The edited w:body as a piece tree, ported from VS Code (github.com/microsoft/vscode,
/// src/vs/editor/common/model/pieceTreeTextBuffer/pieceTreeBase.ts and rbTreeBase.ts): a red-black tree of pieces over
/// read-only original bytes and append-only added bytes. Each node caches the size of its left subtree and - instead of
/// VS Code's line feeds (<c>lf_left</c>) - the block starts and ends in it, so offset -> node and block -> offset are
/// O(log n) and no edit rescans the body. VS Code's CRLF handling has no counterpart: a block boundary is one position.
/// VS Code's pieces name their buffer by number, and its list of buffers (<c>_buffers</c>) keeps each one for good. Ours name the buffer itself and
/// there is no list: a buffer lives as long as something can read it (this tree, an undo step, a snapshot), so what a step wrote goes when
/// the step is dropped. The change buffer is one, and stays.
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
    internal readonly record struct Piece(DocxPieceBuffer Buffer, long Start, long Length, int FirstStart, int StartCount, int FirstEnd, int EndCount)
    {
        public long End => Start + Length;
    }

    /// <summary>VS Code <c>_buffers[0]</c>: what is typed, and every small insert.</summary>
    private readonly DocxAddedBuffer _changeBuffer = new();
    /// <summary>The body as opened.</summary>
    internal DocxPieceBuffer Original { get; }
    /// <summary>VS Code <c>_lastChangeBufferPos</c>: where the change buffer ended after the last insert into it.</summary>
    private long _lastChangeBufferPos;
    private (Node Node, long NodeStartOffset)? _searchCache;   // PieceTreeSearchCache(1)

    public DocxPieceTree(DocxPieceBuffer original)
    {
        Original = original;
        if (original.Length > 0) RbInsertRight(null, PieceOf(original, 0, original.Length));
        ComputeBufferMetadata();
    }

    public long Length { get; private set; }

    /// <summary>The blocks of the body as it stands (VS Code <c>getLineCount</c>).</summary>
    public int BlockCount { get; private set; }

    /// <summary>Block ends in the body: equal to <see cref="BlockCount"/> whenever every edit replaces whole blocks.</summary>
    public int BlockEndCount { get; private set; }

    /// <summary>Goes up on every change (VS Code's version id): a view made at one version refuses to read at another.</summary>
    public long Version { get; private set; }

    /// <summary>The last <see cref="Replace"/> or <see cref="ReplaceWithRun"/>: the versions before and after it, and the bytes that went and came.</summary>
    private (long From, long To, long At, long Removed, long Added)? _lastChange;

    /// <summary>What changed since version <paramref name="version"/>, when that was one change (nothing changed: an empty one); null: more, or not known.</summary>
    internal (long At, long Removed, long Added)? ChangeSince(long version) =>
        version == Version ? (Length, 0, 0) : _lastChange is { } last && last.From == version && last.To == Version ? (last.At, last.Removed, last.Added) : null;

    #region pieces

    /// <summary>A piece over [<paramref name="start"/>, start + <paramref name="length"/>) of <paramref name="buffer"/>, its blocks counted.</summary>
    internal static Piece PieceOf(DocxPieceBuffer buffer, long start, long length)
    {
        int firstStart = buffer.StartsBefore(start), firstEnd = buffer.EndsAtOrBefore(start);
        return new Piece(buffer, start, length, firstStart, buffer.StartsBefore(start + length) - firstStart,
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
                DocxPieceBuffer buffer = x.Piece.Buffer;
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
                return blocks + x.LeftMetrics.Starts + piece.Buffer.StartsBefore(piece.Start + remainder) - piece.FirstStart;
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
            piece.Buffer.Read(piece.Start + remainder, destination.Slice(done, count));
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

    /// <summary>Puts the tree back to a <see cref="Snapshot"/> (VS Code <c>create</c> from pieces).</summary>
    public void Restore(Piece[] pieces)
    {
        _root = _sentinel;
        _searchCache = null;    // not in VS Code (its snapshots are read-only): every node is new here
        Node? last = null;
        foreach (Piece piece in pieces) last = RbInsertRight(last, piece);
        _lastChangeBufferPos = -1;    // no append-to-node until the next insert sets it
        ComputeBufferMetadata();
    }

    /// <summary>
    /// The bytes [<paramref name="start"/>, <paramref name="end"/>) as piece references (VS Code <c>PieceTreeSnapshot</c> over a
    /// range): the nodes' pieces cut at the two ends, nothing copied. O(log n + pieces in the range).
    /// </summary>
    public DocxPieceRun Slice(long start, long end)
    {
        if (start < 0 || end < start || end > Length) throw new ArgumentOutOfRangeException(nameof(start));
        if (end == start) return DocxPieceRun.Empty;
        var pieces = new List<Piece>();
        var (node, remainder, _) = NodeAt(start);
        if (remainder == node.Piece.Length) { node = node.Next(_sentinel); remainder = 0; }
        long left = end - start;
        while (left > 0 && node != _sentinel)
        {
            Piece piece = node.Piece;
            long length = Math.Min(piece.Length - remainder, left);
            pieces.Add(remainder == 0 && length == piece.Length ? piece : PieceOf(piece.Buffer, piece.Start + remainder, length));
            left -= length;
            remainder = 0;
            node = node.Next(_sentinel);
        }
        return NewRun(pieces.ToArray());
    }

    private DocxPieceRun NewRun(Piece[] pieces) => new(this, pieces);

    /// <summary>Where every block starts, in order (one walk over the pieces).</summary>
    internal IEnumerable<long> BlockStarts()
    {
        long before = 0;
        for (Node x = _root == _sentinel ? _sentinel : Leftest(_root); x != _sentinel; x = x.Next(_sentinel))
        {
            Piece piece = x.Piece;
            DocxPieceBuffer buffer = piece.Buffer;
            for (int i = 0; i < piece.StartCount; i++) yield return before + buffer.BlockStart(piece.FirstStart + i) - piece.Start;
            before += piece.Length;
        }
    }

    /// <summary>Runs of this tree one after another as one; pieces that go on in the same buffer are one piece again.</summary>
    internal DocxPieceRun Joined(DocxPieceRun first, DocxPieceRun second, DocxPieceRun third)
    {
        if (first.Length == 0 && third.Length == 0) return second;
        var pieces = new List<Piece>(first.Pieces.Length + second.Pieces.Length + third.Pieces.Length);
        foreach (DocxPieceRun run in new[] { first, second, third })
            foreach (Piece piece in run.Pieces)
                if (pieces.Count > 0 && pieces[pieces.Count - 1] is var last && last.Buffer == piece.Buffer && last.End == piece.Start)
                    pieces[pieces.Count - 1] = PieceOf(last.Buffer, last.Start, last.Length + piece.Length);
                else pieces.Add(piece);
        return NewRun(pieces.ToArray());
    }

    /// <summary>New bytes in which no block starts or ends, written into this tree's buffers.</summary>
    internal DocxPieceRun RunOfNew(byte[] bytes)
    {
        var builder = new DocxPieceRunBuilder(this);
        builder.AddRaw(bytes, [], []);
        return builder.Finish();
    }

    /// <summary>A run of pieces of this tree's own buffers, one after another.</summary>
    internal DocxPieceRun RunOf(Piece[] pieces) => NewRun(pieces);

    /// <summary>
    /// Buffers a <see cref="DocxPieceRunBuilder"/> filled, as a run of this tree (VS Code <c>createNewPieces</c> pushes its
    /// own buffers; ours are filled first): one piece each. A run of one small buffer goes into the change
    /// buffer instead (as a small insert does), so typing-sized runs add no buffer.
    /// </summary>
    internal DocxPieceRun RegisterRun(List<DocxAddedBuffer> buffers)
    {
        ThrowUnlessChangeLockHeld();
        if (buffers.Count == 0) return DocxPieceRun.Empty;
        if (buffers.Count == 1 && buffers[0].Length < AverageBufferSize / 4)
        {
            DocxAddedBuffer small = buffers[0];
            var bytes = new byte[small.Length];
            small.Read(0, bytes);
            var starts = new int[small.BlockStartCount];
            for (int i = 0; i < starts.Length; i++) starts[i] = (int)small.BlockStart(i);
            var ends = new int[small.BlockEndCount];
            for (int i = 0; i < ends.Length; i++) ends[i] = (int)small.BlockEnd(i);
            long at = _changeBuffer.Append(bytes, starts, ends);
            BytesWritten += bytes.Length;
            _lastChangeBufferPos = -1;      // no node grows over these bytes by appendToNode: a run's piece reads them
            return NewRun([PieceOf(_changeBuffer, at, bytes.Length)]);
        }
        var pieces = new Piece[buffers.Count];
        for (int i = 0; i < buffers.Count; i++)
        {
            pieces[i] = PieceOf(buffers[i], 0, buffers[i].Length);
            BytesWritten += buffers[i].Length;
        }
        return NewRun(pieces);
    }

    /// <summary>
    /// Replaces bytes [<paramref name="start"/>, <paramref name="end"/>) with the pieces of <paramref name="run"/> (an undo or redo
    /// puts back the pieces a change took out or put in; a range edit puts in the pieces it built): VS Code
    /// <c>_doApplyEdits</c>, the insert made of existing pieces instead of new text. All or nothing, as <see cref="Replace"/>.
    /// </summary>
    public void ReplaceWithRun(long start, long end, DocxPieceRun run)
    {
        if (run.Length > 0 && run.Owner is null)
            throw new ArgumentException("A standalone run (DocxPieceRun.OfBytes) reads a buffer of its own, not this tree's: it is only scanned, never put into a tree.", nameof(run));
        if (run.Length > 0 && !ReferenceEquals(run.Owner, this)) throw new ArgumentException("The run reads another tree's buffers.", nameof(run));
        if (start < 0 || end < start || end > Length) throw new ArgumentOutOfRangeException(nameof(start));
        ThrowUnlessChangeLockHeld();
        (List<Piece> touched, long regionStart, long regionLength) = TouchedPieces(start, end);
        long version = Version, lastChangeBufferPos = _lastChangeBufferPos, lengthBefore = Length;
        try
        {
            if (end > start) Delete(start, end - start);
            FailAfterDeleteForTest?.Invoke();
            if (run.Length > 0) InsertRun(start, run);
            _lastChange = (version, Version, start, end - start, run.Length);
        }
        catch
        {
            long regionNow = regionLength + (Length - lengthBefore);
            if (regionNow > 0) Delete(regionStart, regionNow);
            InsertPiecesAt(regionStart, touched);
            _searchCache = null;
            _lastChangeBufferPos = lastChangeBufferPos;
            ComputeBufferMetadata();
            ThrowUnlessChangeLockHeld();
            Version = version;
            throw;
        }
    }

    /// <summary>Puts a run's pieces in at <paramref name="offset"/>: the node there split first when the offset falls inside it.</summary>
    private void InsertRun(long offset, DocxPieceRun run)
    {
        var pieces = new List<Piece>(run.Pieces.Length);
        foreach (Piece piece in run.Pieces) if (piece.Length > 0) pieces.Add(piece);
        if (pieces.Count == 0) return;
        if (_root == _sentinel)
        {
            Node node = RbInsertLeft(null, pieces[0]);
            for (int k = 1; k < pieces.Count; k++) node = RbInsertRight(node, pieces[k]);
            _searchCache = null;
            ComputeBufferMetadata();
            return;
        }
        var (at, remainder, _) = NodeAt(offset);
        if (remainder > 0 && remainder < at.Piece.Length)
        {
            // inserting into the middle of a node (VS Code insert): the node keeps its head, its tail becomes a node of its own
            Piece piece = at.Piece;
            long splitInBuffer = piece.Start + remainder;
            Piece right = PieceOf(piece.Buffer, splitInBuffer, piece.End - splitInBuffer);
            DeleteNodeTail(at, splitInBuffer);
            RbInsertRight(at, right);
        }
        _searchCache = null;
        InsertPiecesAt(offset, pieces);
        _searchCache = null;
        ComputeBufferMetadata();
    }

    /// <summary>
    /// Puts back the version the tree had before a change that was then taken back (the same pieces read the same bytes):
    /// views made at it - the index's block reader - read again. Only for a change no view was made at.
    /// </summary>
    internal void RestoreVersion(long version)
    {
        ThrowUnlessChangeLockHeld();
        Version = version;
        _lastChange = null;
    }

    #endregion

    #region editing

    /// <summary>
    /// Replaces bytes [<paramref name="start"/>, <paramref name="end"/>) with <paramref name="bytes"/>, whose blocks start / end
    /// at <paramref name="blockStarts"/> / <paramref name="blockEnds"/> (relative to <paramref name="bytes"/>): VS Code
    /// <c>_doApplyEdits</c> for one operation, a delete then an insert.
    /// </summary>
    /// <summary>The bytes edits wrote so far, into the change buffer and into buffers of their own.</summary>
    internal long BytesWritten { get; private set; }

    /// <summary>For tests: run between the delete and the insert of <see cref="Replace"/> (throws there to fail a change halfway).</summary>
    internal Action? FailAfterDeleteForTest { get; set; }

    /// <summary>For tests: run after an insert appended its bytes to the change buffer, before any node reads them.</summary>
    internal Action? FailAfterAppendForTest { get; set; }

    /// <summary>
    /// The lock every change of this tree is made under (the document's read lock), when it has one: checked before a change
    /// and before a failed change puts the old <see cref="Version"/> back (views made at it read again).
    /// </summary>
    internal object? ChangeLock { get; set; }

    /// <remarks>
    /// All or nothing: when it fails halfway (the delete made, the insert not), the pieces it touched - the nodes holding
    /// <paramref name="start"/> through <paramref name="end"/> - go back as they were, and with them the version and the change
    /// buffer position: O(touched pieces · log n), the rest of the tree is not copied. (VS Code has no counterpart: its
    /// <c>_doApplyEdits</c> cannot fail halfway; ours can refuse a change in a check made inside the insert.)
    /// </remarks>
    public void Replace(long start, long end, ReadOnlySpan<byte> bytes, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds)
    {
        if (start < 0 || end < start || end > Length) throw new ArgumentOutOfRangeException(nameof(start));
        ThrowUnlessChangeLockHeld();
        (List<Piece> touched, long regionStart, long regionLength) = TouchedPieces(start, end);
        long version = Version, lastChangeBufferPos = _lastChangeBufferPos, lengthBefore = Length;
        long changeBufferBefore = _changeBuffer.Length;
        try
        {
            if (end > start) Delete(start, end - start);
            FailAfterDeleteForTest?.Invoke();
            if (!bytes.IsEmpty) Insert(start, bytes, blockStarts, blockEnds);
            _lastChange = (version, Version, start, end - start, bytes.Length);
        }
        catch
        {
            // the region now: its old bytes less the deleted ones plus whatever the insert put in before it failed
            long regionNow = regionLength + (Length - lengthBefore);
            if (regionNow > 0) Delete(regionStart, regionNow);
            InsertPiecesAt(regionStart, touched);
            _searchCache = null;
            // bytes the failed insert appended stay in the change buffer (it is append-only) but no piece reads them: the old
            // position is good only when nothing was appended, else no node may grow over them (VS Code appendToNode)
            _lastChangeBufferPos = _changeBuffer.Length == changeBufferBefore ? lastChangeBufferPos : -1;
            ComputeBufferMetadata();
            ThrowUnlessChangeLockHeld();
            Version = version;      // the same pieces read the same bytes: views made at this version stay valid
            throw;
        }
    }

    private void ThrowUnlessChangeLockHeld()
    {
        if (ChangeLock is { } held && !System.Threading.Monitor.IsEntered(held))
            throw new InvalidOperationException("The piece tree is changed only under the document's read lock.");
    }

    /// <summary>The pieces of the nodes holding [<paramref name="start"/>, <paramref name="end"/>], where they begin and their length.</summary>
    private (List<Piece> Pieces, long Start, long Length) TouchedPieces(long start, long end)
    {
        var pieces = new List<Piece>();
        if (_root == _sentinel) return (pieces, 0, 0);
        var (first, _, firstStart) = NodeAt(start);
        Node last = NodeAt(end).Node;
        long length = 0;
        for (Node node = first; ; node = node.Next(_sentinel))
        {
            pieces.Add(node.Piece);
            length += node.Piece.Length;
            if (node == last || node.Next(_sentinel) == _sentinel) break;
        }
        return (pieces, firstStart, length);
    }

    /// <summary>Puts <paramref name="pieces"/> in at <paramref name="offset"/>, a node boundary (VS Code <c>rbInsertRight</c> / <c>rbInsertLeft</c>).</summary>
    private void InsertPiecesAt(long offset, List<Piece> pieces)
    {
        if (pieces.Count == 0) return;
        Node node;
        if (offset == 0)
        {
            node = RbInsertLeft(_root == _sentinel ? null : Leftest(_root), pieces[0]);
        }
        else
        {
            _searchCache = null;
            var (at, remainder, _) = NodeAt(offset);
            if (remainder == 0)
            {
                // the node starting there (nodeAt may land on either side of a boundary): the pieces go in left of it
                Node left = RbInsertLeft(at, pieces[pieces.Count - 1]);
                for (int k = pieces.Count - 2; k >= 0; k--) left = RbInsertLeft(left, pieces[k]);
                return;
            }
            if (remainder != at.Piece.Length) throw new InvalidOperationException("The pieces go back only at a node boundary.");
            node = RbInsertRight(at, pieces[0]);
        }
        for (int k = 1; k < pieces.Count; k++) node = RbInsertRight(node, pieces[k]);
    }

    /// <summary>VS Code <c>PieceTreeBase.insert</c> without its CRLF checks.</summary>
    public void Insert(long offset, ReadOnlySpan<byte> value, ReadOnlySpan<int> blockStarts, ReadOnlySpan<int> blockEnds)
    {
        if (value.IsEmpty) return;
        if (_root != _sentinel)
        {
            var (node, remainder, nodeStartOffset) = NodeAt(offset);
            Piece piece = node.Piece;
            if (piece.Buffer == _changeBuffer && piece.End == _lastChangeBufferPos && nodeStartOffset + piece.Length == offset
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
                Piece newRightPiece = PieceOf(piece.Buffer, insertPosInBuffer, piece.End - insertPosInBuffer);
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
                pieces.Add(PieceOf(buffer, 0, length));
                BytesWritten += length;
                at += length;
                startAt = startTo;
                endAt = endTo;
            }
            return pieces;
        }
        long startOffset = _changeBuffer.Append(text, blockStarts, blockEnds);
        BytesWritten += text.Length;
        _lastChangeBufferPos = _changeBuffer.Length;
        FailAfterAppendForTest?.Invoke();
        pieces.Add(PieceOf(_changeBuffer, startOffset, text.Length));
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
        _changeBuffer.Append(value, blockStarts, blockEnds);
        BytesWritten += value.Length;
        Piece old = node.Piece;
        node.Piece = PieceOf(_changeBuffer, old.Start, old.Length + value.Length);
        _lastChangeBufferPos = _changeBuffer.Length;
        UpdateTreeMetadata(node, new PieceMetrics(value.Length, node.Piece.StartCount - old.StartCount, node.Piece.EndCount - old.EndCount));
    }

    private void DeleteNodeTail(Node node, long newEnd)
    {
        Piece old = node.Piece;
        node.Piece = PieceOf(old.Buffer, old.Start, newEnd - old.Start);
        UpdateTreeMetadata(node, new PieceMetrics(node.Piece.Length - old.Length, node.Piece.StartCount - old.StartCount, node.Piece.EndCount - old.EndCount));
    }

    private void DeleteNodeHead(Node node, long newStart)
    {
        Piece old = node.Piece;
        node.Piece = PieceOf(old.Buffer, newStart, old.End - newStart);
        UpdateTreeMetadata(node, new PieceMetrics(node.Piece.Length - old.Length, node.Piece.StartCount - old.StartCount, node.Piece.EndCount - old.EndCount));
    }

    private void ShrinkNode(Node node, long start, long end)
    {
        Piece old = node.Piece;
        node.Piece = PieceOf(old.Buffer, old.Start, start - old.Start);
        UpdateTreeMetadata(node, new PieceMetrics(node.Piece.Length - old.Length, node.Piece.StartCount - old.StartCount, node.Piece.EndCount - old.EndCount));
        RbInsertRight(node, PieceOf(old.Buffer, end, old.End - end));
    }

    /// <summary>VS Code <c>PieceTreeSearchCache.validate</c> (limit 1).</summary>
    private void ValidateSearchCache(long offset)
    {
        if (_searchCache is { } cache && (cache.Node.Parent is null || cache.NodeStartOffset >= offset)) _searchCache = null;
    }

    #endregion
}
