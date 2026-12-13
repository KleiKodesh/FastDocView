namespace FastDocView.Docx;

/// <summary>What a red-black node caches about its left subtree (VS Code <c>size_left</c> / <c>lf_left</c>), summed.</summary>
internal interface IDocxTreeMetrics<TMetrics> where TMetrics : struct
{
    TMetrics Plus(TMetrics other);
    TMetrics Minus(TMetrics other);
    bool IsZero { get; }
}

/// <summary>
/// The red-black layer of <see cref="DocxPieceTree"/> and <see cref="DocxBlockRecordTree"/>: a one-to-one port of VS Code's
/// src/vs/editor/common/model/pieceTreeTextBuffer/rbTreeBase.ts (github.com/microsoft/vscode, main, read 2026-12-13) -
/// <c>TreeNode</c>, <c>SENTINEL</c>, <c>leftest/righttest</c>, <c>calculateSize/calculateLF</c>, <c>resetSentinel</c>,
/// <c>leftRotate/rightRotate</c>, <c>rbDelete</c>, <c>fixInsert</c>, <c>updateTreeMetadata</c>,
/// <c>recomputeTreeMetadata</c> - plus <c>rbInsertRight/rbInsertLeft</c> from pieceTreeBase.ts.
/// Differences, and why:
/// - VS Code's two left-subtree fields (<c>size_left</c>, <c>lf_left</c>) are one <typeparamref name="TMetrics"/> value,
///   <see cref="Node.LeftMetrics"/>: the piece tree keeps size, block starts and block ends (a block's start and end may lie
///   in different pieces, so they are counted apart); the block-record tree keeps blocks, text length, headings and saved
///   page breaks. <c>calculateSize</c> + <c>calculateLF</c> are one <see cref="CalculateMetrics"/>; every
///   <c>delta</c> / <c>lf_delta</c> pair is one metrics delta. The code paths are VS Code's, field for field.
/// - <c>SENTINEL</c> is one per tree (<c>_sentinel</c>), not one per process: VS Code's is a module global it writes
///   to (<c>rbDelete</c> sets its parent) on a single thread; trees of different documents here may be edited on
///   different threads.
/// - Free functions taking <c>tree</c> are instance methods; <c>tree.root</c> is <c>_root</c>.
/// </summary>
internal abstract class DocxRedBlackTree<TPiece, TMetrics> where TMetrics : struct, IDocxTreeMetrics<TMetrics>
{
    protected readonly Node _sentinel;
    protected Node _root;

    protected DocxRedBlackTree()
    {
        _sentinel = new Node(default!, black: true);
        _sentinel.Parent = _sentinel.Left = _sentinel.Right = _sentinel;
        _root = _sentinel;
    }

    /// <summary>What one piece adds to the metrics (VS Code <c>piece.length</c> / <c>piece.lineFeedCnt</c>).</summary>
    protected abstract TMetrics MetricsOf(in TPiece piece);

    internal enum NodeColor : byte { Black = 0, Red = 1 }

    /// <summary>VS Code <c>TreeNode</c>.</summary>
    internal sealed class Node
    {
        public Node Parent = null!, Left = null!, Right = null!;
        public NodeColor Color;
        public TPiece Piece;
        /// <summary>VS Code <c>size_left</c> and <c>lf_left</c>: the metrics of the left subtree (not inorder).</summary>
        public TMetrics LeftMetrics;

        public Node(TPiece piece, bool black)
        {
            Piece = piece;
            Color = black ? NodeColor.Black : NodeColor.Red;
            Parent = this;
            Left = this;
            Right = this;
        }

        public Node Next(Node sentinel)
        {
            if (Right != sentinel) return Leftest(Right, sentinel);
            Node node = this;
            while (node.Parent != sentinel)
            {
                if (node.Parent.Left == node) break;
                node = node.Parent;
            }
            return node.Parent == sentinel ? sentinel : node.Parent;
        }

        public Node Prev(Node sentinel)
        {
            if (Left != sentinel) return Righttest(Left, sentinel);
            Node node = this;
            while (node.Parent != sentinel)
            {
                if (node.Parent.Right == node) break;
                node = node.Parent;
            }
            return node.Parent == sentinel ? sentinel : node.Parent;
        }

        public void Detach()
        {
            Parent = null!;
            Left = null!;
            Right = null!;
        }
    }

    internal Node Root => _root;
    internal Node Sentinel => _sentinel;

    protected Node Leftest(Node node) => Leftest(node, _sentinel);
    protected Node Righttest(Node node) => Righttest(node, _sentinel);

    protected static Node Leftest(Node node, Node sentinel)
    {
        while (node.Left != sentinel) node = node.Left;
        return node;
    }

    protected static Node Righttest(Node node, Node sentinel)
    {
        while (node.Right != sentinel) node = node.Right;
        return node;
    }

    /// <summary>VS Code <c>calculateSize</c> and <c>calculateLF</c>.</summary>
    protected TMetrics CalculateMetrics(Node node)
    {
        if (node == _sentinel) return default;
        return node.LeftMetrics.Plus(MetricsOf(node.Piece)).Plus(CalculateMetrics(node.Right));
    }

    protected void ResetSentinel() => _sentinel.Parent = _sentinel;

    protected void LeftRotate(Node x)
    {
        Node y = x.Right;

        // fix size_left
        y.LeftMetrics = y.LeftMetrics.Plus(x.LeftMetrics).Plus(MetricsOf(x.Piece));
        x.Right = y.Left;

        if (y.Left != _sentinel) y.Left.Parent = x;
        y.Parent = x.Parent;
        if (x.Parent == _sentinel) _root = y;
        else if (x.Parent.Left == x) x.Parent.Left = y;
        else x.Parent.Right = y;
        y.Left = x;
        x.Parent = y;
    }

    protected void RightRotate(Node y)
    {
        Node x = y.Left;
        y.Left = x.Right;
        if (x.Right != _sentinel) x.Right.Parent = y;
        x.Parent = y.Parent;

        // fix size_left
        y.LeftMetrics = y.LeftMetrics.Minus(x.LeftMetrics.Plus(MetricsOf(x.Piece)));

        if (y.Parent == _sentinel) _root = x;
        else if (y == y.Parent.Right) y.Parent.Right = x;
        else y.Parent.Left = x;

        x.Right = y;
        y.Parent = x;
    }

    protected void RbDelete(Node z)
    {
        Node x, y;

        if (z.Left == _sentinel)
        {
            y = z;
            x = y.Right;
        }
        else if (z.Right == _sentinel)
        {
            y = z;
            x = y.Left;
        }
        else
        {
            y = Leftest(z.Right);
            x = y.Right;
        }

        if (y == _root)
        {
            _root = x;

            // if x is null, we are removing the only node
            x.Color = NodeColor.Black;
            z.Detach();
            ResetSentinel();
            _root.Parent = _sentinel;
            return;
        }

        bool yWasRed = y.Color == NodeColor.Red;

        if (y == y.Parent.Left) y.Parent.Left = x;
        else y.Parent.Right = x;

        if (y == z)
        {
            x.Parent = y.Parent;
            RecomputeTreeMetadata(x);
        }
        else
        {
            x.Parent = y.Parent == z ? y : y.Parent;

            // as we make changes to x's hierarchy, update size_left of subtree first
            RecomputeTreeMetadata(x);

            y.Left = z.Left;
            y.Right = z.Right;
            y.Parent = z.Parent;
            y.Color = z.Color;

            if (z == _root) _root = y;
            else if (z == z.Parent.Left) z.Parent.Left = y;
            else z.Parent.Right = y;

            if (y.Left != _sentinel) y.Left.Parent = y;
            if (y.Right != _sentinel) y.Right.Parent = y;
            // update metadata
            // we replace z with y, so in this sub tree, the length change is z.item.length
            y.LeftMetrics = z.LeftMetrics;
            RecomputeTreeMetadata(y);
        }

        z.Detach();

        if (x.Parent.Left == x)
        {
            TMetrics newSizeLeft = CalculateMetrics(x);
            TMetrics delta = newSizeLeft.Minus(x.Parent.LeftMetrics);
            if (!delta.IsZero)
            {
                x.Parent.LeftMetrics = newSizeLeft;
                UpdateTreeMetadata(x.Parent, delta);
            }
        }

        RecomputeTreeMetadata(x.Parent);

        if (yWasRed)
        {
            ResetSentinel();
            return;
        }

        // RB-DELETE-FIXUP
        Node w;
        while (x != _root && x.Color == NodeColor.Black)
        {
            if (x == x.Parent.Left)
            {
                w = x.Parent.Right;

                if (w.Color == NodeColor.Red)
                {
                    w.Color = NodeColor.Black;
                    x.Parent.Color = NodeColor.Red;
                    LeftRotate(x.Parent);
                    w = x.Parent.Right;
                }

                if (w.Left.Color == NodeColor.Black && w.Right.Color == NodeColor.Black)
                {
                    w.Color = NodeColor.Red;
                    x = x.Parent;
                }
                else
                {
                    if (w.Right.Color == NodeColor.Black)
                    {
                        w.Left.Color = NodeColor.Black;
                        w.Color = NodeColor.Red;
                        RightRotate(w);
                        w = x.Parent.Right;
                    }

                    w.Color = x.Parent.Color;
                    x.Parent.Color = NodeColor.Black;
                    w.Right.Color = NodeColor.Black;
                    LeftRotate(x.Parent);
                    x = _root;
                }
            }
            else
            {
                w = x.Parent.Left;

                if (w.Color == NodeColor.Red)
                {
                    w.Color = NodeColor.Black;
                    x.Parent.Color = NodeColor.Red;
                    RightRotate(x.Parent);
                    w = x.Parent.Left;
                }

                if (w.Left.Color == NodeColor.Black && w.Right.Color == NodeColor.Black)
                {
                    w.Color = NodeColor.Red;
                    x = x.Parent;
                }
                else
                {
                    if (w.Left.Color == NodeColor.Black)
                    {
                        w.Right.Color = NodeColor.Black;
                        w.Color = NodeColor.Red;
                        LeftRotate(w);
                        w = x.Parent.Left;
                    }

                    w.Color = x.Parent.Color;
                    x.Parent.Color = NodeColor.Black;
                    w.Left.Color = NodeColor.Black;
                    RightRotate(x.Parent);
                    x = _root;
                }
            }
        }
        x.Color = NodeColor.Black;
        ResetSentinel();
    }

    protected void FixInsert(Node x)
    {
        RecomputeTreeMetadata(x);

        while (x != _root && x.Parent.Color == NodeColor.Red)
        {
            if (x.Parent == x.Parent.Parent.Left)
            {
                Node y = x.Parent.Parent.Right;

                if (y.Color == NodeColor.Red)
                {
                    x.Parent.Color = NodeColor.Black;
                    y.Color = NodeColor.Black;
                    x.Parent.Parent.Color = NodeColor.Red;
                    x = x.Parent.Parent;
                }
                else
                {
                    if (x == x.Parent.Right)
                    {
                        x = x.Parent;
                        LeftRotate(x);
                    }

                    x.Parent.Color = NodeColor.Black;
                    x.Parent.Parent.Color = NodeColor.Red;
                    RightRotate(x.Parent.Parent);
                }
            }
            else
            {
                Node y = x.Parent.Parent.Left;

                if (y.Color == NodeColor.Red)
                {
                    x.Parent.Color = NodeColor.Black;
                    y.Color = NodeColor.Black;
                    x.Parent.Parent.Color = NodeColor.Red;
                    x = x.Parent.Parent;
                }
                else
                {
                    if (x == x.Parent.Left)
                    {
                        x = x.Parent;
                        RightRotate(x);
                    }
                    x.Parent.Color = NodeColor.Black;
                    x.Parent.Parent.Color = NodeColor.Red;
                    LeftRotate(x.Parent.Parent);
                }
            }
        }

        _root.Color = NodeColor.Black;
    }

    /// <summary>VS Code <c>updateTreeMetadata</c>: node length change or block count change.</summary>
    protected void UpdateTreeMetadata(Node x, TMetrics delta)
    {
        while (x != _root && x != _sentinel)
        {
            if (x.Parent.Left == x) x.Parent.LeftMetrics = x.Parent.LeftMetrics.Plus(delta);
            x = x.Parent;
        }
    }

    protected void RecomputeTreeMetadata(Node x)
    {
        TMetrics delta;
        if (x == _root) return;

        // go upwards till the node whose left subtree is changed.
        while (x != _root && x == x.Parent.Right) x = x.Parent;

        if (x == _root) return;    // well, it means we add a node to the end (inorder)

        // x is the node whose right subtree is changed.
        x = x.Parent;

        delta = CalculateMetrics(x.Left).Minus(x.LeftMetrics);
        x.LeftMetrics = x.LeftMetrics.Plus(delta);

        // go upwards till root. O(logN)
        while (x != _root && !delta.IsZero)
        {
            if (x.Parent.Left == x) x.Parent.LeftMetrics = x.Parent.LeftMetrics.Plus(delta);
            x = x.Parent;
        }
    }

    /// <summary>VS Code <c>PieceTreeBase.rbInsertRight</c>: <paramref name="p"/> becomes the node right after <paramref name="node"/>.</summary>
    protected Node RbInsertRight(Node? node, TPiece p)
    {
        var z = new Node(p, black: false) { Left = _sentinel, Right = _sentinel, Parent = _sentinel };

        Node x = _root;
        if (x == _sentinel)
        {
            _root = z;
            z.Color = NodeColor.Black;
        }
        else if (node!.Right == _sentinel)
        {
            node.Right = z;
            z.Parent = node;
        }
        else
        {
            Node nextNode = Leftest(node.Right);
            nextNode.Left = z;
            z.Parent = nextNode;
        }

        FixInsert(z);
        return z;
    }

    /// <summary>VS Code <c>PieceTreeBase.rbInsertLeft</c>: <paramref name="p"/> becomes the node right before <paramref name="node"/>.</summary>
    protected Node RbInsertLeft(Node? node, TPiece p)
    {
        var z = new Node(p, black: false) { Left = _sentinel, Right = _sentinel, Parent = _sentinel };

        if (_root == _sentinel)
        {
            _root = z;
            z.Color = NodeColor.Black;
        }
        else if (node!.Left == _sentinel)
        {
            node.Left = z;
            z.Parent = node;
        }
        else
        {
            Node prevNode = Righttest(node.Left); // a
            prevNode.Right = z;
            z.Parent = prevNode;
        }

        FixInsert(z);
        return z;
    }
}
