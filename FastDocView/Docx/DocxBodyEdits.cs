using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The body blocks edited in this session (docs/EDITING-PLAN.md): each edited block's whole new XML, keyed by
/// block index, over the unchanged original document.xml - a piece table at block granularity. Undo and redo
/// keep the block's XML before each edit (a snapshot of one block: exact, and small).
/// Only the blocks the user edited are ever held; the rest stay in the file.
/// </summary>
public sealed class DocxBodyEdits
{
    private readonly Dictionary<int, byte[]> _blocks = new();
    private readonly Stack<(int blockIndex, byte[]? before)> _undo = new();
    private readonly Stack<(int blockIndex, byte[]? before)> _redo = new();

    /// <summary>Counts the changes.</summary>
    public long Version { get; private set; }
    public bool HasEdits => _blocks.Count > 0;
    public bool CanUndo => _undo.Count > 0;
    public bool CanRedo => _redo.Count > 0;

    /// <summary>The edited blocks in body order.</summary>
    public IEnumerable<int> EditedBlocks => _blocks.Keys.OrderBy(k => k);

    /// <summary>The block's edited XML (UTF-8), or null when it is unchanged.</summary>
    public byte[]? EditedBlock(int blockIndex) => _blocks.TryGetValue(blockIndex, out byte[]? bytes) ? bytes : null;

    /// <summary>
    /// Applies <paramref name="edit"/> to block <paramref name="blockIndex"/>, whose current XML is
    /// <paramref name="currentXml"/>. Returns the new XML. A refused or invalid edit changes nothing.
    /// </summary>
    public string Apply(int blockIndex, string currentXml, DocxRunEdit edit)
    {
        string edited = DocxRunEditor.Apply(currentXml, edit);
        _undo.Push((blockIndex, EditedBlock(blockIndex)));
        _redo.Clear();
        _blocks[blockIndex] = Encoding.UTF8.GetBytes(edited);
        Version++;
        return edited;
    }

    /// <summary>The block the next <see cref="Undo"/> / <see cref="Redo"/> changes; null: none.</summary>
    public int? NextUndoBlock => _undo.Count > 0 ? _undo.Peek().blockIndex : null;
    public int? NextRedoBlock => _redo.Count > 0 ? _redo.Peek().blockIndex : null;

    /// <summary>Takes back the last edit; returns its block, or null when there is nothing to undo.</summary>
    public int? Undo() => Swap(_undo, _redo);

    /// <summary>Makes the last undone edit again; returns its block, or null.</summary>
    public int? Redo() => Swap(_redo, _undo);

    /// <summary>After a save the file holds the edits: the session starts over (the document is reopened on the saved file).</summary>
    public void Clear()
    {
        _blocks.Clear();
        _undo.Clear();
        _redo.Clear();
    }

    private int? Swap(Stack<(int blockIndex, byte[]? before)> from, Stack<(int blockIndex, byte[]? before)> to)
    {
        if (from.Count == 0) return null;
        (int blockIndex, byte[]? before) = from.Pop();
        to.Push((blockIndex, EditedBlock(blockIndex)));
        if (before is null) _blocks.Remove(blockIndex);
        else _blocks[blockIndex] = before;
        Version++;
        return blockIndex;
    }
}

/// <summary>
/// The edited document.xml as a read-only stream, composed on the fly: the original bytes between edited
/// blocks are read from the document's view of the part, each edited block's bytes from
/// <see cref="DocxBodyEdits"/>. Never holds the part; the package writer deflates it as it reads.
/// </summary>
internal sealed class DocxEditedPartStream : Stream
{
    private readonly Stream _original;
    private readonly List<(long sourceStart, long sourceEnd, byte[]? replacement)> _pieces = new();
    private readonly long _length;
    private int _piece;
    private long _withinPiece;
    private long _position;

    /// <param name="original">The original part, seekable (the document's inflated view).</param>
    /// <param name="partLength">The original part's length.</param>
    /// <param name="editedBlocks">Each edited block's original range and new bytes, in body order.</param>
    public DocxEditedPartStream(Stream original, long partLength, IEnumerable<(long start, long end, byte[] bytes)> editedBlocks)
    {
        _original = original;
        long at = 0;
        foreach ((long start, long end, byte[] bytes) in editedBlocks)
        {
            if (start < at) throw new ArgumentException("Edited blocks must be in body order.", nameof(editedBlocks));
            if (start > at) _pieces.Add((at, start, null));
            _pieces.Add((start, end, bytes));
            at = end;
        }
        if (at < partLength) _pieces.Add((at, partLength, null));
        _length = _pieces.Sum(p => p.replacement?.LongLength ?? p.sourceEnd - p.sourceStart);
    }

    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => _length;
    public override long Position { get => _position; set => throw new NotSupportedException(); }

    public override int Read(byte[] buffer, int offset, int count)
    {
        if (count == 0) return 0;
        while (_piece < _pieces.Count)
        {
            (long sourceStart, long sourceEnd, byte[]? replacement) = _pieces[_piece];
            long pieceLength = replacement?.LongLength ?? sourceEnd - sourceStart;
            long left = pieceLength - _withinPiece;
            if (left <= 0) { _piece++; _withinPiece = 0; continue; }
            int want = (int)Math.Min(count, left);
            int read;
            if (replacement is not null)
            {
                Buffer.BlockCopy(replacement, (int)_withinPiece, buffer, offset, want);
                read = want;
            }
            else
            {
                _original.Position = sourceStart + _withinPiece;
                read = _original.Read(buffer, offset, want);
                if (read <= 0) throw new EndOfStreamException("The original part ended early.");
            }
            _withinPiece += read;
            _position += read;
            return read;
        }
        return 0;
    }

    public override void Flush() { }
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
