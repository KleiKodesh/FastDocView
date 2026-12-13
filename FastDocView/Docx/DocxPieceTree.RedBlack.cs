namespace FastDocView.Docx;

/// <summary>
/// The red-black half of <see cref="DocxPieceTree"/>: a one-to-one port of VS Code's
/// src/vs/editor/common/model/pieceTreeTextBuffer/rbTreeBase.ts (github.com/microsoft/vscode, main, read 2026-12-13) -
/// <c>TreeNode</c>, <c>SENTINEL</c>, <c>leftest/righttest</c>, <c>calculateSize/calculateLF</c>, <c>resetSentinel</c>,
/// <c>leftRotate/rightRotate</c>, <c>rbDelete</c>, <c>fixInsert</c>, <c>updateTreeMetadata</c>,
/// <c>recomputeTreeMetadata</c> - plus <c>rbInsertRight/rbInsertLeft</c> from pieceTreeBase.ts.
/// Differences, and why:
/// - VS Code's <c>lf_left</c> (line feeds in the left subtree) is two counts here, <see cref="Node.StartsLeft"/> and
///   <see cref="Node.EndsLeft"/>: the block starts and the block ends in the left subtree (a block's start and end may
///   lie in different pieces, so they are counted apart); <c>calculateLF</c> is <see cref="CalculateStarts"/> +
///   <see cref="CalculateEnds"/>, every <c>lf_delta</c> is a starts delta and an ends delta.
/// - <c>SENTINEL</c> is one per tree (<c>_sentinel</c>), not one per process: VS Code's is a module global it writes
///   to (<c>rbDelete</c> sets its parent) on a single thread; trees of different documents here may be edited on
///   different threads.
/// - Free functions taking <c>tree</c> are instance methods; <c>tree.root</c> is <c>_root</c>.
/// </summary>
internal sealed partial class DocxPieceTree
{
    internal enum NodeColor : byte { Black = 0, Red = 1 }

    /// <summary>VS Code <c>TreeNode</c>.</summary>
    internal sealed class Node
    {
        public Node Parent = null!, Left = null!, Right = null!;
        public NodeColor Color;
        public Piece Piece;
        /// <summary>VS Code <c>size_left</c>: size of the left subtree (not inorder).</summary>
        public long SizeLeft;
        /// <summary>VS Code <c>lf_left</c>, first half: block starts in the left subtree.</summary>
        public int StartsLeft;
        /// <summary>VS Code <c>lf_left</c>, second half: block ends in the left subtree.</summary>
        public int EndsLeft;

        public Node(Piece piece, bool black)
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

    private Node Leftest(Node node) => Leftest(node, _sentinel);
    private Node Righttest(Node node) => Righttest(node, _sentinel);

    private static Node Leftest(Node node, Node sentinel)
    {
        while (node.Left != sentinel) node = node.Left;
        return node;
    }

    private static Node Righttest(Node node, Node sentinel)
    {
        while (node.Right != sentinel) node = node.Right;
        return node;
    }

    /// <summary>VS Code <c>calculateSize</c>.</summary>
    private long CalculateSize(Node node)
    {
        if (node == _sentinel) return 0;
        return node.SizeLeft + node.Piece.Length + CalculateSize(node.Right);
    }

    /// <summary>VS Code <c>calculateLF</c>, for block starts.</summary>
    private int CalculateStarts(Node node)
    {
        if (node == _sentinel) return 0;
        return node.StartsLeft + node.Piece.StartCount + CalculateStarts(node.Right);
    }

    /// <summary>VS Code <c>calculateLF</c>, for block ends.</summary>
    private int CalculateEnds(Node node)
    {
        if (node == _sentinel) return 0;
        return node.EndsLeft + node.Piece.EndCount + CalculateEnds(node.Right);
    }

    private void ResetSentinel() => _sentinel.Parent = _sentinel;

    private void LeftRotate(Node x)
    {
        Node y = x.Right;

        // fix size_left
        y.SizeLeft += x.SizeLeft + x.Piece.Length;
        y.StartsLeft += x.StartsLeft + x.Piece.StartCount;
        y.EndsLeft += x.EndsLeft + x.Piece.EndCount;
        x.Right = y.Left;

        if (y.Left != _sentinel) y.Left.Parent = x;
        y.Parent = x.Parent;
        if (x.Parent == _sentinel) _root = y;
        else if (x.Parent.Left == x) x.Parent.Left = y;
        else x.Parent.Right = y;
        y.Left = x;
        x.Parent = y;
    }

    private void RightRotate(Node y)
    {
        Node x = y.Left;
        y.Left = x.Right;
        if (x.Right != _sentinel) x.Right.Parent = y;
        x.Parent = y.Parent;

        // fix size_left
        y.SizeLeft -= x.SizeLeft + x.Piece.Length;
        y.StartsLeft -= x.StartsLeft + x.Piece.StartCount;
        y.EndsLeft -= x.EndsLeft + x.Piece.EndCount;

        if (y.Parent == _sentinel) _root = x;
        else if (y == y.Parent.Right) y.Parent.Right = x;
        else y.Parent.Left = x;

        x.Right = y;
        y.Parent = x;
    }

    private void RbDelete(Node z)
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
            y.SizeLeft = z.SizeLeft;
            y.StartsLeft = z.StartsLeft;
            y.EndsLeft = z.EndsLeft;
            RecomputeTreeMetadata(y);
        }

        z.Detach();

        if (x.Parent.Left == x)
        {
            long newSizeLeft = CalculateSize(x);
            int newStartsLeft = CalculateStarts(x), newEndsLeft = CalculateEnds(x);
            if (newSizeLeft != x.Parent.SizeLeft || newStartsLeft != x.Parent.StartsLeft || newEndsLeft != x.Parent.EndsLeft)
            {
                long delta = newSizeLeft - x.Parent.SizeLeft;
                int startsDelta = newStartsLeft - x.Parent.StartsLeft, endsDelta = newEndsLeft - x.Parent.EndsLeft;
                x.Parent.SizeLeft = newSizeLeft;
                x.Parent.StartsLeft = newStartsLeft;
                x.Parent.EndsLeft = newEndsLeft;
                UpdateTreeMetadata(x.Parent, delta, startsDelta, endsDelta);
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

    private void FixInsert(Node x)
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
    private void UpdateTreeMetadata(Node x, long delta, int startsDelta, int endsDelta)
    {
        while (x != _root && x != _sentinel)
        {
            if (x.Parent.Left == x)
            {
                x.Parent.SizeLeft += delta;
                x.Parent.StartsLeft += startsDelta;
                x.Parent.EndsLeft += endsDelta;
            }
            x = x.Parent;
        }
    }

    private void RecomputeTreeMetadata(Node x)
    {
        long delta;
        int startsDelta, endsDelta;
        if (x == _root) return;

        // go upwards till the node whose left subtree is changed.
        while (x != _root && x == x.Parent.Right) x = x.Parent;

        if (x == _root) return;    // well, it means we add a node to the end (inorder)

        // x is the node whose right subtree is changed.
        x = x.Parent;

        delta = CalculateSize(x.Left) - x.SizeLeft;
        startsDelta = CalculateStarts(x.Left) - x.StartsLeft;
        endsDelta = CalculateEnds(x.Left) - x.EndsLeft;
        x.SizeLeft += delta;
        x.StartsLeft += startsDelta;
        x.EndsLeft += endsDelta;

        // go upwards till root. O(logN)
        while (x != _root && (delta != 0 || startsDelta != 0 || endsDelta != 0))
        {
            if (x.Parent.Left == x)
            {
                x.Parent.SizeLeft += delta;
                x.Parent.StartsLeft += startsDelta;
                x.Parent.EndsLeft += endsDelta;
            }
            x = x.Parent;
        }
    }

    /// <summary>VS Code <c>PieceTreeBase.rbInsertRight</c>: <paramref name="p"/> becomes the node right after <paramref name="node"/>.</summary>
    private Node RbInsertRight(Node? node, Piece p)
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
    private Node RbInsertLeft(Node? node, Piece p)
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
