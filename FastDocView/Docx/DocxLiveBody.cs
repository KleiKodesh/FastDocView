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
    /// <param name="Id">Unique per change: the saved point is the id of the change on top of the undo stack when saved.</param>
    /// <param name="RemovedBlocks">The blocks the change took out (from <paramref name="CaretBlock"/> on), and
    /// <paramref name="InsertedBlocks"/> the blocks it put in, when the index was brought up to date locally: its undo and redo
    /// do the same. 0: not known (the body is scanned again).</param>
    internal readonly record struct Splice(int Start, byte[] Removed, byte[] Inserted, int CaretBlock, long Id, bool Joinable = true,
                                           int RemovedBlocks = 0, int InsertedBlocks = 0);

    /// <summary>A change as it was made to the body (an undo or redo applies one): for the journal, which replays it exactly.</summary>
    internal readonly record struct AppliedChange(int Start, int RemovedLength, byte[] Inserted, int CaretBlock, long Id);

    private long _nextId = 1;
    /// <summary>The id of the change on top of the undo stack when the file was last saved (0: the opened file, no change).</summary>
    private long _savedId;

    private readonly Stack<Splice> _undo = new();
    private readonly Stack<Splice> _redo = new();
    /// <summary>The undo step the last <see cref="Replace"/> joined into its own, so <see cref="TakeBackLast"/> can bring it back.</summary>
    private Splice? _joinedStep;

    /// <summary>The body as it stands (a new array after each change: readers hold the one they were given).</summary>
    public byte[] Body { get; private set; } = body;

    /// <summary>The change the next <see cref="Undo"/> takes back (null: none).</summary>
    public Splice? NextUndo => _undo.Count > 0 ? _undo.Peek() : null;

    /// <summary>The change the next <see cref="Redo"/> makes again (null: none).</summary>
    public Splice? NextRedo => _redo.Count > 0 ? _redo.Peek() : null;

    /// <summary>
    /// Records on the change on top of the undo stack (the last <see cref="Replace"/>) how many blocks it took out and put in.
    /// A step it joined (typing in one block) keeps the counts only when that step had them too.
    /// </summary>
    public void MarkLastBlocks(int removed, int inserted)
    {
        Splice top = _undo.Pop();
        bool known = _joinedStep is not { } joined || joined.InsertedBlocks > 0;
        _undo.Push(known ? top with { RemovedBlocks = _joinedStep?.RemovedBlocks ?? removed, InsertedBlocks = inserted }
                         : top with { RemovedBlocks = 0, InsertedBlocks = 0 });
    }

    private long TopId => _undo.Count > 0 ? _undo.Peek().Id : 0;

    /// <summary>
    /// Whether the body differs from the file's: the undo stack is not where it was at the last save (VS Code's
    /// alternative version id). Undo and redo go on across a save (<see cref="MarkSaved"/>).
    /// </summary>
    public bool HasEdits => TopId != _savedId;

    /// <summary>The body was written to the file: the changes up to here are the file's; undo can still go back past them.</summary>
    public void MarkSaved() => _savedId = TopId;

    /// <summary>The change the last <see cref="Undo"/> or <see cref="Redo"/> made, as the journal records it.</summary>
    public AppliedChange LastApplied { get; private set; }

    /// <summary>
    /// The first change id the attached journal knows (set when it is attached). An undo or redo of a change made
    /// before - one of the history taken over across a save - cannot be replayed as "undo" from the journal: the
    /// journal logs it as the body change it made.
    /// </summary>
    public long JournalFromId { get; private set; }
    public void MarkJournalStart() => JournalFromId = _nextId;
    public bool LastAppliedIsJournaled => LastApplied.Id >= JournalFromId;
    public bool CanUndo => _undo.Count > 0;
    public bool CanRedo => _redo.Count > 0;

    /// <summary>
    /// Replaces bytes [<paramref name="start"/>, <paramref name="end"/>) with <paramref name="xml"/>; <paramref name="caretBlock"/>
    /// is the block an undo or redo of it returns (where the change is). <paramref name="continuesStep"/>: it joins the
    /// last undo step when that step replaced exactly these bytes (the same block, nothing undone since), so one undo
    /// takes both back: the step keeps the bytes first taken out and now puts in the newest. <paramref name="joinable"/> false:
    /// no later change joins this step (a formatting command is an undo step of its own, typing after it never joins it).
    /// </summary>
    public void Replace(long start, long end, string xml, int caretBlock, bool continuesStep = false, bool joinable = true) =>
        Replace(start, end, xml, caretBlock, continuesStep, keepRedo: false, joinable);

    private void Replace(long start, long end, string xml, int caretBlock, bool continuesStep, bool keepRedo, bool joinable = true)
    {
        var splice = new Splice((int)start, Body.AsSpan((int)start, (int)(end - start)).ToArray(), Encoding.UTF8.GetBytes(xml), caretBlock, _nextId++, joinable);
        Do(splice);
        _joinedStep = null;
        if (continuesStep && _redo.Count == 0 && _undo.Count > 0 && _undo.Peek() is var last
            && last.Joinable && joinable && last.CaretBlock == caretBlock && last.Start == splice.Start && last.Inserted.Length == splice.Removed.Length)
        {
            _joinedStep = _undo.Pop();
            splice = splice with { Removed = last.Removed };
        }
        _undo.Push(splice);
        if (!keepRedo) _redo.Clear();
    }

    /// <summary>
    /// A journal's body change replayed (an undo or redo into the history before the journal): made as a new change,
    /// the redo stack kept - the changes the journal made are still on it, and its later "redo" records take them.
    /// </summary>
    public void ReplayChange(int start, int removedLength, byte[] inserted, int caretBlock)
    {
        if (start < 0 || removedLength < 0 || start + removedLength > Body.Length)
            throw new InvalidDataException("A journal body change lies outside the body.");
        Replace(start, start + removedLength, Encoding.UTF8.GetString(inserted), caretBlock, continuesStep: false, keepRedo: true, joinable: false);
    }

    /// <summary>Takes back the last change; returns its block, or null when there is nothing to undo.</summary>
    public int? Undo()
    {
        _joinedStep = null;
        if (_undo.Count == 0) return null;
        Splice splice = _undo.Pop();
        Do(splice with { Removed = splice.Inserted, Inserted = splice.Removed });
        LastApplied = new AppliedChange(splice.Start, splice.Inserted.Length, splice.Removed, splice.CaretBlock, splice.Id);
        _redo.Push(splice);
        return splice.CaretBlock;
    }

    /// <summary>Takes back the last change for good (its journal record could not be written): it is not offered as a redo.</summary>
    public void TakeBackLast()
    {
        Splice splice = _undo.Pop();
        Do(splice with { Removed = splice.Inserted, Inserted = splice.Removed });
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
        LastApplied = new AppliedChange(splice.Start, splice.Removed.Length, splice.Inserted, splice.CaretBlock, splice.Id);
        _undo.Push(splice);
        return splice.CaretBlock;
    }

    /// <summary>The body and its history as they stand, to go back to when a journal record fails halfway (<see cref="Restore"/>).</summary>
    internal readonly record struct State(byte[] Body, Splice[] Undo, Splice[] Redo, long NextId, long SavedId);

    public State Snapshot() => new(Body, _undo.ToArray(), _redo.ToArray(), _nextId, _savedId);

    public void Restore(State state)
    {
        Body = state.Body;
        _undo.Clear();
        for (int i = state.Undo.Length - 1; i >= 0; i--) _undo.Push(state.Undo[i]);     // ToArray lists the top first
        _redo.Clear();
        for (int i = state.Redo.Length - 1; i >= 0; i--) _redo.Push(state.Redo[i]);
        _nextId = state.NextId;
        _savedId = state.SavedId;
        _joinedStep = null;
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
