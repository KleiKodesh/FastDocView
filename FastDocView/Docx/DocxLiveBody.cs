using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Editing a small document (in-memory mode, docs/EDITING-PLAN.md step 2b): its document.xml is already held whole
/// (<see cref="WordIndexMode.InMemory"/>), so every edit is a splice of that body - a run edit, a paragraph split or
/// join alike - and the index is scanned again from it, so headings, numbering, notes and search stay exact when
/// paragraphs come and go. Undo and redo keep each splice (its place, the bytes it took out and put in): one edit
/// is a few hundred bytes, never a copy of the body.
/// </summary>
internal sealed class DocxLiveBody(byte[] body)
{
    private readonly record struct Splice(int Start, byte[] Removed, byte[] Inserted, int CaretBlock);

    private readonly Stack<Splice> _undo = new();
    private readonly Stack<Splice> _redo = new();
    /// <summary>The undo step the last <see cref="Replace"/> joined into its own, so <see cref="TakeBackLast"/> can bring it back.</summary>
    private Splice? _joinedStep;

    /// <summary>The body as it stands (a new array after each change: readers hold the one they were given).</summary>
    public byte[] Body { get; private set; } = body;

    /// <summary>Whether the body differs from the file's: every change undone is none.</summary>
    public bool HasEdits => _undo.Count > 0;
    public bool CanUndo => _undo.Count > 0;
    public bool CanRedo => _redo.Count > 0;

    /// <summary>
    /// Replaces bytes [<paramref name="start"/>, <paramref name="end"/>) with <paramref name="xml"/>; <paramref name="caretBlock"/>
    /// is the block an undo or redo of it returns (where the change is). <paramref name="continuesStep"/>: it joins the
    /// last undo step when that step replaced exactly these bytes (the same block, nothing undone since), so one undo
    /// takes both back: the step keeps the bytes first taken out and now puts in the newest.
    /// </summary>
    public void Replace(long start, long end, string xml, int caretBlock, bool continuesStep = false)
    {
        var splice = new Splice((int)start, Body.AsSpan((int)start, (int)(end - start)).ToArray(), Encoding.UTF8.GetBytes(xml), caretBlock);
        Do(splice);
        _joinedStep = null;
        if (continuesStep && _redo.Count == 0 && _undo.TryPeek(out Splice last)
            && last.CaretBlock == caretBlock && last.Start == splice.Start && last.Inserted.Length == splice.Removed.Length)
        {
            _joinedStep = _undo.Pop();
            splice = splice with { Removed = last.Removed };
        }
        _undo.Push(splice);
        _redo.Clear();
    }

    /// <summary>Takes back the last change; returns its block, or null when there is nothing to undo.</summary>
    public int? Undo()
    {
        _joinedStep = null;
        if (_undo.Count == 0) return null;
        Splice splice = _undo.Pop();
        Do(new Splice(splice.Start, splice.Inserted, splice.Removed, splice.CaretBlock));
        _redo.Push(splice);
        return splice.CaretBlock;
    }

    /// <summary>Takes back the last change for good (its journal record could not be written): it is not offered as a redo.</summary>
    public void TakeBackLast()
    {
        Splice splice = _undo.Pop();
        Do(new Splice(splice.Start, splice.Inserted, splice.Removed, splice.CaretBlock));
        if (_joinedStep is { } joined)
        {
            // the step it joined stands again on its own (its edit is still logged)
            Do(joined);
            _undo.Push(joined);
            _joinedStep = null;
        }
    }

    /// <summary>Makes the last undone change again; returns its block, or null.</summary>
    public int? Redo()
    {
        _joinedStep = null;
        if (_redo.Count == 0) return null;
        Splice splice = _redo.Pop();
        Do(splice);
        _undo.Push(splice);
        return splice.CaretBlock;
    }

    private void Do(Splice splice)
    {
        var next = new byte[Body.Length - splice.Removed.Length + splice.Inserted.Length];
        Buffer.BlockCopy(Body, 0, next, 0, splice.Start);
        Buffer.BlockCopy(splice.Inserted, 0, next, splice.Start, splice.Inserted.Length);
        int tail = splice.Start + splice.Removed.Length;
        Buffer.BlockCopy(Body, tail, next, splice.Start + splice.Inserted.Length, Body.Length - tail);
        Body = next;
    }
}
