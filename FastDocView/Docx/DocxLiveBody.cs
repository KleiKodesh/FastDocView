using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Editing a small document (in-memory mode, docs/EDITING-PLAN.md step 2b): its document.xml is already held whole
/// (<see cref="WordIndexMode.InMemory"/>), so every edit is a splice of that body - a run edit, a paragraph split or
/// join alike - and the index is scanned again from it, so headings, numbering, notes and search stay exact when
/// paragraphs come and go. Undo and redo keep each splice (its place, the bytes it took out and put in): one edit
/// is a few hundred bytes, never a copy of the body.
/// The body is a <see cref="DocxPieceTree"/> (VS Code's PieceTreeTextBuffer: the original body read-only, edits in the
/// change buffer): a splice is VS Code's <c>TextChange</c>, its removed bytes read from the tree before the edit
/// (<c>_getInverseEditRanges</c>), and a snapshot is the piece list, not a copy of the body.
/// </summary>
internal sealed partial class DocxLiveBody
{
    private readonly DocxPieceTree _tree;
    private readonly Func<byte[], int[]> _blockStartsOf;
    /// <summary>The body flattened, for the readers not yet reading through the tree (piece tree step c); made on demand.</summary>
    private byte[]? _flattened;

    /// <summary>
    /// A big document's body (sidecar mode): the original buffer reads the file's body through <paramref name="original"/>
    /// (the checkpointed inflation view, windowed); nothing of it is held. <see cref="Body"/> is refused: the save streams
    /// the pieces (<see cref="DocxPieceTreeStream"/>).
    /// </summary>
    /// <param name="originalView">The view under <paramref name="original"/>'s checks.</param>
    public DocxLiveBody(DocxOriginalBodyBuffer original, Func<byte[], int[]> blockStartsOf, Stream? originalView = null)
    {
        OriginalView = originalView;
        _tree = new DocxPieceTree(original);
        _blockStartsOf = blockStartsOf;
        IsOverFile = true;
    }

    /// <summary>The original body is read from the file (sidecar mode), not held: the body is never flattened.</summary>
    public bool IsOverFile { get; }

    /// <summary>The inflated view of the file's body the original buffer reads (sidecar mode), else null.</summary>
    public Stream? OriginalView { get; }

    /// <param name="body">The file's body (in-memory mode), never copied: the original buffer reads it.</param>
    /// <param name="table">The file's block table (the blocks of <paramref name="body"/>).</param>
    /// <param name="blockStartsOf">The block starts in inserted whole-block XML (scanned as the index pass does); each
    /// block ends where the next starts, the last at the end of the bytes (as the index's block ends).</param>
    /// <param name="starts">The table's block starts as the open's pass kept them, if it did.</param>
    public DocxLiveBody(byte[] body, IDocxBlockTable table, Func<byte[], int[]> blockStartsOf, DocxChunkedBlockStarts? starts = null)
    {
        _tree = new DocxPieceTree(DocxOriginalBodyBuffer.OverBytes(body, table, starts));
        _blockStartsOf = blockStartsOf;
        _flattened = body;
    }
    /// <param name="Id">Unique per change: the saved point is the id of the change on top of the undo stack when saved.</param>
    /// <param name="RemovedBlocks">The blocks the change took out (from <paramref name="CaretBlock"/> on), and
    /// <paramref name="InsertedBlocks"/> the blocks it put in, when the index was brought up to date locally: its undo and redo
    /// do the same. 0: not known (the body is scanned again).</param>
    /// <param name="Texts">The change touched the texts of blocks only (Replace All), as it was made.</param>
    /// <param name="Run">A Replace All that put blocks in or took some out, as it was made.</param>
    /// <param name="ChangedBlocks">The change kept the block count and changed only these blocks ([first, last] pairs, as
    /// <see cref="DocxEditOutcome.ChangedBlocks"/>): its undo and redo change the same blocks and tell them (VS Code
    /// textModel._applyUndo / _applyRedo -> _doApplyEdits send the edit's own content changes).</param>
    /// <param name="Taken">What the index held of the blocks not in the body at present (an undo's: those the change took out; a redo's: those it put in), when many.</param>
    /// <param name="KeepsSections">The section breaks in it are the same before and after, as the edit knows: undone or redone, they are not compared.</param>
    /// <param name="Carets">Where the caret goes when it is undone or redone; null: the edit names no place (or the change was replayed as bytes).</param>
    /// <param name="Parts">The parts and elements outside the body it set; such a change has no body bytes (its step's other changes do).</param>
    /// <param name="Group">The step it belongs to with the changes beside it on the stack (<see cref="BeginStep"/>); 0: a step of its own.</param>
    /// <param name="Note">A note's content the change set too (a note made, its text edited): undone and redone with the body bytes.</param>
    /// <param name="Removed">The bytes the change took out, and <paramref name="Inserted"/> the bytes it put in, as piece references
    /// into the tree's append-only buffers (<see cref="DocxPieceRun"/>): an undo step never holds a copy of the bytes.</param>
    /// <param name="Cells">The table cells that came and went when it was made; null: not known.</param>
    /// <param name="KeptFirst">For a change inside one block: how many of the block's bytes stand before <paramref name="Start"/>, and
    /// <paramref name="KeptLast"/> how many after the change, the same in both versions. The step names the bytes between only (VS Code
    /// textChange.ts <c>TextChange</c>: the place and the old and new text of the change). 0 and 0: whole blocks, or none.</param>
    internal readonly record struct Splice(long Start, DocxPieceRun Removed, DocxPieceRun Inserted, int CaretBlock, long Id, bool Joinable = true,
                                           int RemovedBlocks = 0, int InsertedBlocks = 0, NoteChange? Note = null, StyleChange[]? Styles = null,
                                           DocxTextOnlyChanges? Texts = null, DocxEditStep Step = default, int[]? ChangedBlocks = null,
                                           DocxBlockRecordTree.TakenOut? Taken = null, long KeptFirst = 0, long KeptLast = 0, DocxStepCarets? Carets = null, PartChange[]? Parts = null, long Group = 0, bool KeepsSections = false, DocxReplacedRun? Run = null,
                                           DocxCellsMoved? Cells = null)
    {
        /// <summary>The table cells that come and go when it is taken back (<paramref name="undo"/>) or made again; null: not known.</summary>
        public DocxCellsMoved? CellsBy(bool undo) => undo ? Cells?.Inverted : Cells;

        /// <summary>Where the change starts, from the start of the block it is in (whole blocks: of the first).</summary>
        public long BlockStart => Start - KeptFirst;

        /// <summary>The change that takes this one back.</summary>
        public Splice Inverted => this with { Removed = Inserted, Inserted = Removed, Cells = Cells?.Inverted, Note = Note?.Inverted, Styles = InvertedStyles, Parts = InvertedParts };

        public StyleChange[]? InvertedStyles => Styles?.Select(style => style.Inverted).ToArray();

        public PartChange[]? InvertedParts => Parts?.Select(part => part.Inverted).ToArray();

        /// <summary>A change of a note or of parts only: no body byte changes (the blocks and their index stay as they are).</summary>
        public bool ChangesNoBlocks => Removed.Length == 0 && Inserted.Length == 0 && (Note is not null || Parts is not null) && Styles is null;

        /// <summary>A change of parts and nothing else.</summary>
        public bool ChangesPartsOnly => Parts is not null && ChangesNoBlocks && Note is null;

        /// <summary>A change of styles and nothing else (<see cref="PushStyles"/>).</summary>
        public bool ChangesStylesOnly => Styles is not null && Removed.Length == 0 && Inserted.Length == 0 && Note is null && Parts is null;
    }

    /// <summary>
    /// A note's content set by a change: <paramref name="Before"/> / <paramref name="After"/> are the note's whole XML
    /// (a w:footnote / w:endnote element with its namespace declared on it) in <see cref="Notes"/>; null: not held there
    /// (the note as the file's notes part has it, or none).
    /// </summary>
    internal readonly record struct NoteChange(WordDocumentNoteKind Kind, int Id, string? Before, string? After)
    {
        public NoteChange Inverted => this with { Before = After, After = Before };
    }

    /// <summary>A style set by a change: its whole w:style XML before and after (null: no such style).</summary>
    internal readonly record struct StyleChange(string Id, string? Before, string? After)
    {
        public StyleChange Inverted => this with { Before = After, After = Before };
    }

    /// <summary>
    /// The styles this history changed, by id, as they stand now (null: deleted, or its making undone). They outlive a save, as the
    /// undo steps that set them do.
    /// </summary>
    public IReadOnlyDictionary<string, string?> Styles => _styles;
    private Dictionary<string, string?> _styles = new(StringComparer.Ordinal);
    /// <summary>Each changed style as it was before its first change here.</summary>
    private readonly Dictionary<string, string?> _stylesAtStart = new(StringComparer.Ordinal);
    /// <summary>Each changed style as the file has it: before its first change, or as last saved.</summary>
    private readonly Dictionary<string, string?> _stylesInFile = new(StringComparer.Ordinal);

    /// <summary>The styles that are not as the file had them, for the save (null Xml: to be taken out; IsNew: the file had none of the id).</summary>
    public IEnumerable<(string Id, string? Xml, bool IsNew)> StylesToSave() =>
        _styles.Where(style => style.Value != _stylesInFile[style.Key]).Select(style => (style.Key, style.Value, _stylesInFile[style.Key] is null));

    /// <summary>Told each style this history sets (null: deleted): the document's cascade follows.</summary>
    public Action<string, string?>? StyleSetter { get; set; }

    /// <summary>The styles <paramref name="changes"/> set (already set in the cascade), recorded on the change on top of the undo stack.</summary>
    public void AddStylesToLast(StyleChange[] changes)
    {
        _undo.Push(_undo.Pop() with { Styles = changes });
        NoteStyles(changes);
    }

    /// <summary>A change of styles alone (no body byte): an undo step of its own.</summary>
    public void PushStyles(StyleChange[] changes, int caretBlock)
    {
        Pushed(new Splice(0, DocxPieceRun.Empty, DocxPieceRun.Empty, caretBlock, _nextId, Joinable: false, Styles: changes), keepRedo: false);
        NoteStyles(changes);
    }

    private void NoteStyles(StyleChange[] changes)
    {
        foreach (StyleChange change in changes)
        {
            if (!_stylesAtStart.ContainsKey(change.Id)) _stylesAtStart[change.Id] = _stylesInFile[change.Id] = change.Before;
            _styles[change.Id] = change.After;
        }
    }

    private void SetStyles(StyleChange[]? changes)
    {
        if (changes is null) return;
        NoteStyles(changes);
        foreach (StyleChange change in changes) StyleSetter?.Invoke(change.Id, change.After);
    }

    /// <summary>Every style back as <paramref name="styles"/> has it, one not in it as it was before this history.</summary>
    internal void RestoreStyles(Dictionary<string, string?> styles)
    {
        foreach (string id in _styles.Keys) StyleSetter?.Invoke(id, styles.TryGetValue(id, out string? held) ? held : _stylesAtStart[id]);
        _styles = new(styles, StringComparer.Ordinal);
    }

    /// <summary>A change as it was made to the body (an undo or redo applies one): for the journal, which replays it exactly.</summary>
    internal readonly record struct AppliedChange(long Start, long RemovedLength, DocxPieceRun Inserted, int CaretBlock, long Id, NoteChange? Note = null, StyleChange[]? Styles = null,
                                                  long KeptFirst = 0, long KeptLast = 0, PartChange[]? Parts = null);

    private long _nextId = 1;
    /// <summary>The id of the change on top of the undo stack when the file was last saved (0: the opened file, no change).</summary>
    private long _savedId;

    private readonly Stack<Splice> _undo = new();
    private Stack<Splice> _redo = new();
    /// <summary>The redo stack the last change cleared (put back when that change is taken back: <see cref="RestoreClearedRedo"/>).</summary>
    private Stack<Splice>? _clearedRedo;
    /// <summary>The undo step the last <see cref="Replace"/> joined into its own, so <see cref="TakeBackLast"/> can bring it back.</summary>
    private Splice? _joinedStep;

    /// <summary>
    /// The body as it stands, flattened (a new array after each change: readers hold the one they were given). A whole-body
    /// copy, made at the first ask after a change: only for the readers that do not read through the tree yet.
    /// </summary>
    public byte[] Body => _flattened ??= IsOverFile
        ? throw new DocxEditRefusedException("A big document's edited body is not held whole: it is read and saved in pieces.", DocxEditRefusal.Inconsistent)      // (each reader asks IsOverFile first)
        : _tree.Read(0, _tree.Length);

    /// <summary>The tree (tests compare its block metadata with the index).</summary>
    internal DocxPieceTree Tree => _tree;

    /// <summary>For tests: told every body change made (start, bytes removed, bytes put in), to keep a plain model of the body.</summary>
    internal Action<long, int, byte[]>? SpliceObserver { get; set; }

    /// <summary>For tests: the history as it stands (undo / redo ids, next id, saved id, held notes), to compare after a restore.</summary>
    internal string HistoryFingerprint() =>
        $"undo {string.Join(",", _undo.Select(x => x.Id))} redo {string.Join(",", _redo.Select(x => x.Id))} next {_nextId} saved {_savedId} notes "
        + string.Join(";", _notes.OrderBy(n => n.Key.Kind).ThenBy(n => n.Key.Id).Select(n => $"{n.Key.Kind}{n.Key.Id}={n.Value}"))
        + $" groups {string.Join(",", _undo.Concat(_redo).Select(x => x.Group))} parts {PartsFingerprint()}";

    /// <summary>The body's length in bytes.</summary>
    public long Length => _tree.Length;

    /// <summary>Bytes [<paramref name="start"/>, start + <paramref name="length"/>) of the body, read through the tree.</summary>
    public byte[] Read(long start, long length) => _tree.Read(start, length);

    /// <summary>The body's text [<paramref name="start"/>, start + <paramref name="length"/>) as UTF-8, read through the tree.</summary>
    public string ReadString(long start, long length) => Encoding.UTF8.GetString(_tree.Read(start, length));

    /// <summary>Bytes [<paramref name="start"/>, <paramref name="end"/>) as piece references (nothing copied).</summary>
    public DocxPieceRun Slice(long start, long end) => _tree.Slice(start, end);

    /// <summary>A builder for a range edit's new blocks, written into buffers a chunk at a time (<see cref="ReplaceRun"/>).</summary>
    public DocxPieceRunBuilder NewRunBuilder() => new(_tree);

    /// <summary>The largest body edited: offsets are kept as long, but the journal and the scanners' block offsets are 32-bit.</summary>
    internal const long MaxBodyLength = int.MaxValue;

    /// <summary>Takes the change on top of the redo stack off for good (a change refused after it was made, then undone).</summary>
    public void DropRedoTop()
    {
        if (_redo.Count > 0) _redo.Pop();
    }

    internal void ThrowIfTooLong(long length)
    {
        if (length > MaxBodyLength) throw new DocxEditRefusedException("A body over 2 GiB is not edited.", DocxEditRefusal.TooBig);
    }

    private Dictionary<(WordDocumentNoteKind Kind, int Id), string> _notes = new();

    /// <summary>
    /// The notes made or edited in this history, by kind and id: their XML as it stands now (a note not here is as the file's
    /// notes part has it). Undo and redo set them back with the body bytes; only the notes a change touched are held.
    /// </summary>
    public IReadOnlyDictionary<(WordDocumentNoteKind Kind, int Id), string> Notes => _notes;

    /// <summary>
    /// The highest note id of <paramref name="kind"/> this history has seen: a running maximum, raised by every note change
    /// pushed and by every index the document used over this body (<see cref="SeeNoteId"/>) - so an id a change took out of
    /// the body, which undo or redo can bring back, is never given out again, even after the body was indexed anew. O(1).
    /// </summary>
    public int MaxNoteIdInHistory(WordDocumentNoteKind kind) => _maxNoteIdSeen[(int)kind];

    /// <summary>Raises the running maximum of <paramref name="kind"/>'s note ids to <paramref name="id"/>.</summary>
    public void SeeNoteId(WordDocumentNoteKind kind, int id) => _maxNoteIdSeen[(int)kind] = Math.Max(_maxNoteIdSeen[(int)kind], id);

    private readonly int[] _maxNoteIdSeen = new int[2];

    /// <summary>The lists and styles the document names, or named at any time in this history, without having them.</summary>
    public DocxNamedIds NamedIds { get; } = new();

    /// <summary>Those of the headers, footers and comments are among <see cref="NamedIds"/>.</summary>
    public bool AreNamedIdsWhole { get; set; }

    /// <summary>The change the next <see cref="Undo"/> takes back (null: none).</summary>
    public Splice? NextUndo => Next(_undo);

    /// <summary>The change the next <see cref="Redo"/> makes again (null: none).</summary>
    public Splice? NextRedo => Next(_redo);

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

    /// <summary>
    /// Keeps on the change just made (<paramref name="undone"/>: just taken back) what the index held of the blocks it took out of the body, for the undo (the redo) that
    /// puts them back; null: nothing kept.
    /// </summary>
    public void KeepTaken(bool undone, DocxBlockRecordTree.TakenOut? taken)
    {
        Stack<Splice> steps = undone ? _redo : _undo;
        if (steps.Count > 0 && (undone || _joinedStep is null) && !ReferenceEquals(steps.Peek().Taken, taken)) steps.Push(steps.Pop() with { Taken = taken });
    }

    /// <summary>Lets go of what <see cref="KeepTaken"/> kept: the body goes on under another index, which knows none of it.</summary>
    public void ForgetTaken()
    {
        foreach (Stack<Splice> steps in new[] { _undo, _redo })
        {
            if (!steps.Any(step => step.Taken is not null)) continue;
            Splice[] all = steps.ToArray();
            steps.Clear();
            for (int i = all.Length - 1; i >= 0; i--) steps.Push(all[i] with { Taken = null });
        }
    }

    /// <summary>Records on the change on top of the undo stack that it changed texts only: its undo and redo bring the index along by the same numbers.</summary>
    public void MarkLastTexts(DocxTextOnlyChanges texts) => _undo.Push(_undo.Pop() with { Texts = texts });

    /// <summary>Records on the change on top of the undo stack the table cells that came and went by it, with those of the change it goes on in one step with.</summary>
    public void MarkLastCells(DocxCellsMoved? cells) =>
        _undo.Push(_undo.Pop() with { Cells = _joinedStep is { } joined ? DocxCellsMoved.Together(joined.Cells, cells) : cells });

    /// <summary>The edit that made the last step's changes after <paramref name="last"/> (null: of the ones that say nothing yet) moved no table cell.</summary>
    public void MarkLastStepKeepsCells(long? last)
    {
        var made = new Stack<Splice>();
        for (int left = NextUndoStep.Length; left > 0 && _undo.Peek() is { } step && !(step.Id <= last); left--) made.Push(_undo.Pop());
        while (made.Count > 0)
        {
            Splice step = made.Pop();
            _undo.Push(step with { Cells = step.Cells ?? (made.Count == 0 && _joinedStep is { } joined ? joined.Cells : DocxCellsMoved.None) });
        }
    }

    /// <summary>The same for <see cref="Splice.Run"/>.</summary>
    public void MarkLastRun(DocxReplacedRun run) => _undo.Push(_undo.Pop() with { Run = run });

    /// <summary>
    /// Records on the change on top of the undo stack the blocks it changed (<see cref="Splice.ChangedBlocks"/>). Only for an edit that
    /// kept the block count: its undo and redo tell these numbers as they are, so a step that adds or removes blocks never calls this.
    /// </summary>
    public void MarkLastChangedBlocks(int[] blocks) => _undo.Push(_undo.Pop() with { ChangedBlocks = blocks });

    /// <summary>Names the change on top of the undo stack for the host's undo list, with its caret's places; typing that joined the step before goes on in both.</summary>
    public void MarkLastStep(DocxEditStep step, DocxStepCarets? carets)
    {
        if (_undo.Count == 0) return;
        if (_joinedStep is { } joined)
        {
            step = joined.Step.Continued(step);
            carets = carets is { } next ? joined.Carets?.Continued(next) : null;
        }
        _undo.Push(_undo.Pop() with { Step = step, Carets = carets });
    }

    /// <summary>What the next undos take back and the next redos make again, the next one first, at most <paramref name="max"/> each.</summary>
    public (DocxEditStep[] Undo, DocxEditStep[] Redo) Steps(int max) =>
        (StepsOf(_undo).Take(max).ToArray(), StepsOf(_redo).Take(max).ToArray());

    private long TopId => _undo.Count > 0 ? _undo.Peek().Id : 0;

    /// <summary>
    /// Whether the body differs from the file's: the undo stack is not where it was at the last save (VS Code's
    /// alternative version id). Undo and redo go on across a save (<see cref="MarkSaved"/>).
    /// </summary>
    public bool HasEdits => TopId != _savedId || HasPartsToSaveOutsideUndo;

    /// <summary>The body was written to the file: the changes up to here are the file's; undo can still go back past them.</summary>
    public void MarkSaved()
    {
        _savedId = TopId;
        _parts = PartsAsSaved();
        _partOfRelationship = null;
        foreach (KeyValuePair<string, string?> style in _styles) _stylesInFile[style.Key] = style.Value;
    }

    /// <summary>The change the last <see cref="Undo"/> or <see cref="Redo"/> made, as the journal records it.</summary>
    public AppliedChange LastApplied { get; private set; }

    /// <summary>
    /// The first change id the attached journal knows (set when it is attached). An undo or redo of a change made
    /// before - one of the history taken over across a save - cannot be replayed as "undo" from the journal: the
    /// journal logs it as the body change it made.
    /// </summary>
    public long JournalFromId { get; private set; }
    public void MarkJournalStart()
    {
        JournalFromId = _nextId;
        // its ids given out and undone, and what no read of the file tells
        HeldAtJournalStart = _parts.Where(part => part.Value.InFile is null || _parts.TryGetValue(new DocxPartKey(part.Key.PartName), out HeldPart? whole) && whole.TextForElements is not null).Select(part => (part.Key, part.Value)).ToArray();
    }

    /// <summary>The held parts the journal has to hold before its first record; empty once written.</summary>
    public (DocxPartKey Key, HeldPart Part)[] HeldAtJournalStart { get; private set; } = [];
    public void MarkHeldJournaled() => HeldAtJournalStart = [];
    public bool CanUndo => _undo.Count > 0;
    public bool CanRedo => _redo.Count > 0;

    /// <summary>
    /// Replaces bytes [<paramref name="start"/>, <paramref name="end"/>) with <paramref name="xml"/>; <paramref name="caretBlock"/>
    /// is the block an undo or redo of it returns (where the change is). <paramref name="continuesStep"/>: it joins the
    /// last undo step when that step changed this same block alone (nothing undone or saved since), so one undo takes both back:
    /// the step then spans both changes, the bytes first taken out and the newest put in. <paramref name="joinable"/> false:
    /// no later change joins this step (a formatting command is an undo step of its own, typing after it never joins it).
    /// </summary>
    public void Replace(long start, long end, string xml, int caretBlock, bool continuesStep = false, bool joinable = true) =>
        Replace(start, end, xml, caretBlock, continuesStep, keepRedo: false, joinable);

    /// <summary>
    /// <see cref="Replace(long, long, string, int, bool, bool)"/> that also sets a note's XML (<paramref name="noteXml"/>; null: the
    /// note is no longer held, as the file has it): one undo step of its own. Bytes [start, start) with "" change only the note.
    /// </summary>
    /// <param name="noteBefore">The note's XML before the change when no edit holds it yet (read from its part): an undo puts
    /// it back held, so it holds even after a save wrote the change into the part.</param>
    public void Replace(long start, long end, string xml, int caretBlock, WordDocumentNoteKind noteKind, int noteId, string? noteXml, string? noteBefore = null)
    {
        if (!_notes.TryGetValue((noteKind, noteId), out string? before)) before = noteBefore;
        Replace(start, end, xml, caretBlock, continuesStep: false, keepRedo: false, joinable: false, new NoteChange(noteKind, noteId, before, noteXml));
    }

    /// <summary>
    /// Holds a note's XML as its part has it now, when no edit holds it (a save is about to drop it from the part: an undo
    /// bringing its reference back finds it here), or as a journal kept it for that undo. Not an undo step: the note's content does not change.
    /// </summary>
    public void Keep(WordDocumentNoteKind kind, int id, string xml)
    {
        if (!_notes.ContainsKey((kind, id))) _notes[(kind, id)] = xml;
    }

    private void Replace(long start, long end, string xml, int caretBlock, bool continuesStep, bool keepRedo, bool joinable = true, NoteChange? note = null)
    {
        byte[] bytes = Encoding.UTF8.GetBytes(xml);
        ThrowIfTooLong(_tree.Length - (end - start) + bytes.LongLength);
        int[] starts = bytes.Length == 0 ? [] : _blockStartsOf(bytes);
        // the bytes put in are whole blocks (callers replace from a block's start, leading whitespace trimmed): a block starts at
        // their first byte, so the block before keeps its end where the bytes begin, as the index has it
        if (bytes.Length > 0 && (starts.Length == 0 || starts[0] != 0))
            throw new DocxEditRefusedException("The edit does not start at a block: it is not made.", DocxEditRefusal.Inconsistent);
        Put(start, end, default, bytes, starts, caretBlock, continuesStep, keepRedo, joinable, note);
    }

    /// <summary>
    /// Bytes [<paramref name="from"/>, <paramref name="to"/>) inside the block [<paramref name="start"/>, <paramref name="end"/>) become <paramref name="bytes"/>, in which no
    /// block starts or ends (typing in a paragraph, a change of a table's rows): as <see cref="Replace(long, long, string, int, bool, bool)"/> of the whole block, which is not read.
    /// </summary>
    public void ReplaceInside(long start, long end, long from, long to, byte[] bytes, int caretBlock, bool continuesStep, bool joinable = true)
    {
        if (from <= start || to < from || to >= end) throw new ArgumentOutOfRangeException(nameof(from), "The change reaches the block's start or end.");
        ThrowIfTooLong(_tree.Length - (to - from) + bytes.LongLength);
        HoldAround(start, end, from, to);
        Put(start, end, (from - start, end - to), bytes, [], caretBlock, continuesStep, keepRedo: false, joinable, null);
    }

    /// <summary>
    /// Of bytes [<paramref name="start"/>, <paramref name="end"/>) the first and last <paramref name="kept"/> ones stay, <paramref name="changed"/> goes in the place of those
    /// between: only they are written, and only they are named by the undo step. VS Code: pieceTreeTextBuffer.ts <c>_doApplyEdits</c> deletes and inserts the
    /// operation's own range, and <c>applyEdits</c> keeps that range's old and new text (TextChange) for the undo.
    /// </summary>
    private void Put(long start, long end, (long First, long Last) kept, byte[] changed, int[] starts, int caretBlock, bool continuesStep, bool keepRedo, bool joinable, NoteChange? note)
    {
        if (note is { } seen) SeeNoteId(seen.Kind, seen.Id);
        Splice? joined = continuesStep && joinable ? StepJoined(start, end, caretBlock) : null;
        (long First, long Last) named = joined is { } step ? (Math.Min(kept.First, step.KeptFirst), Math.Min(kept.Last, step.KeptLast)) : kept;
        // the bytes taken out, as the pieces that held them, read before the edit (VS Code _getInverseEditRanges)
        DocxPieceRun removed = joined is { } before
            // both changes: what the first took out, and what stood between the two (VS Code textChange.ts compressConsecutiveTextChanges joins them in one step too)
            ? _tree.Joined(_tree.Slice(start + named.First, before.Start), before.Removed, _tree.Slice(before.Start + before.Inserted.Length, end - named.Last))
            : _tree.Slice(start + named.First, end - named.Last);
        long from = start + kept.First, to = end - kept.Last;
        bool changes = changed.Length > 0 || to > from;
        if (changes)
        {
            if (kept.First > 0) _tree.Replace(from, to, changed, [], []);
            else
            {
                // VS Code _doApplyEdits for one operation: delete, then insert (with the inserted blocks' starts and ends)
                var ends = new int[starts.Length];
                for (int i = 0; i < starts.Length; i++) ends[i] = i + 1 < starts.Length ? starts[i + 1] : changed.Length;
                _tree.Replace(start, end, changed, starts, ends);
            }
            _flattened = null;
        }
        // the bytes put in, as the pieces now holding them (the change buffer only appends: they read the same for good)
        DocxPieceRun inserted = _tree.Slice(start + named.First, from + changed.Length + kept.Last - named.Last);
        // the note last: a failure in the tree leaves it as it was
        if (note is { After: { } noteXml } set) _notes[(set.Kind, set.Id)] = noteXml;
        else if (note is { } cleared) _notes.Remove((cleared.Kind, cleared.Id));
        var splice = new Splice(start + named.First, removed, inserted, caretBlock, _nextId, joinable, Note: note, Styles: joined?.Styles, KeptFirst: named.First, KeptLast: named.Last);
        if (joined is not null) _undo.Pop();
        Pushed(splice, keepRedo);
        _joinedStep = joined;
        if (changes) SpliceObserver?.Invoke(from, (int)(to - from), changed);
    }

    /// <summary>How many bytes at the start and at the end of two versions are the same, whole characters; <paramref name="leaves"/> bytes at least are not counted at the start.</summary>
    public static (int First, int Last) SameEnds(byte[] old, byte[] bytes, int leaves = 0)
    {
        int shorter = Math.Min(old.Length, bytes.Length), first = 0, last = 0;
        while (first < shorter - leaves && old[first] == bytes[first]) first++;
        while (first > 0 && (IsInsideCharacter(old, first) || IsInsideCharacter(bytes, first))) first--;
        while (last < shorter - first && old[old.Length - 1 - last] == bytes[bytes.Length - 1 - last]) last++;
        while (last > 0 && IsInsideCharacter(bytes, bytes.Length - last)) last--;
        return (first, last);

        static bool IsInsideCharacter(byte[] text, int at) => at < text.Length && (text[at] & 0xC0) == 0x80;
    }

    /// <summary>The step a change of the block [<paramref name="start"/>, <paramref name="end"/>) joins: the last one, when it changed that same block alone; null: none.</summary>
    private Splice? StepJoined(long start, long end, int caretBlock) =>
        // never into the step the file was saved at (VS Code textFileEditorModel.ts doSave: pushStackElement, an undo comes back to the saved
        // text), nor into one from before the journal: its replay knows only the typing after it
        !_joinsNothing && _openStep == 0 && TopId != _savedId && TopId >= JournalFromId && _redo.Count == 0 && NextUndo is { Joinable: true, Group: 0, Parts: null } last
        && last.CaretBlock == caretBlock && last.BlockStart == start && last.KeptFirst + last.Inserted.Length + last.KeptLast == end - start ? last : null;

    /// <summary>
    /// <paramref name="step"/> as a change of the whole block it is in, for the index, which reads whole blocks: piece references, no byte read or copied.
    /// <paramref name="isDone"/>: the body holds the change (its undo is next), else it holds the bytes before it (its redo is).
    /// </summary>
    public Splice OfWholeBlocks(Splice step, bool isDone)
    {
        if (step.KeptFirst == 0 && step.KeptLast == 0) return step;
        long end = step.Start + (isDone ? step.Inserted : step.Removed).Length;
        DocxPieceRun before = _tree.Slice(step.BlockStart, step.Start), after = _tree.Slice(end, end + step.KeptLast);
        return step with { Start = step.BlockStart, Removed = _tree.Joined(before, step.Removed, after), Inserted = _tree.Joined(before, step.Inserted, after), KeptFirst = 0, KeptLast = 0 };
    }

    /// <summary>
    /// Replaces bytes [<paramref name="start"/>, <paramref name="end"/>) with a run a <see cref="NewRunBuilder"/> built (a range
    /// edit: select-all formatting, a paste): one undo step of its own; neither side is copied.
    /// </summary>
    /// <param name="keepsSections"><see cref="Splice.KeepsSections"/>.</param>
    public void ReplaceRun(long start, long end, DocxPieceRun inserted, int caretBlock, bool keepsSections)
    {
        ThrowIfTooLong(_tree.Length - (end - start) + inserted.Length);
        var splice = new Splice(start, _tree.Slice(start, end), inserted, caretBlock, _nextId, Joinable: false, KeepsSections: keepsSections);
        Do(splice);
        Pushed(splice, keepRedo: false);
    }

    /// <summary>A change made pushed on the undo stack.</summary>
    private void Pushed(Splice splice, bool keepRedo)
    {
        _nextId++;
        _joinedStep = null;
        (_joinedNothingBefore, _joinsNothing) = (_joinsNothing, false);
        if (_openStep != 0) splice = splice with { Group = _openStep };
        _undo.Push(splice);
        if (!keepRedo)
        {
            _clearedRedo = _redo.Count > 0 ? _redo : null;
            _redo = new Stack<Splice>();
        }
        else _clearedRedo = null;
    }

    /// <summary>Drops the redo stack: its steps do not fit the body (a journal's replay ended among changes from before the journal).</summary>
    public void DropRedo() => (_redo, _clearedRedo) = (new Stack<Splice>(), null);

    /// <summary>The redo stack as it was before the last change, after that change was taken back (O(1)).</summary>
    public void RestoreClearedRedo()
    {
        if (_clearedRedo is { } cleared && _redo.Count == 0) _redo = cleared;
        _clearedRedo = null;
    }

    /// <summary>
    /// A journal's body change replayed (an undo or redo into the history before the journal): made as a new change,
    /// the redo stack kept - the changes the journal made are still on it, and its later "redo" records take them.
    /// </summary>
    /// <summary>
    /// <see cref="ReplayChange"/> for a change read in parts: <paramref name="inserted"/> a
    /// run its builder wrote, put in as pieces (one undo step, the redo stack kept).
    /// </summary>
    /// <param name="kept">For a change inside one block: the block's bytes before and after it.</param>
    public void ReplayChangeRun(long start, long removedLength, DocxPieceRun inserted, int caretBlock, NoteChange? note = null, (long First, long Last) kept = default)
    {
        if (start < 0 || removedLength < 0 || start + removedLength > _tree.Length)
            throw new InvalidDataException("A journal body change lies outside the body.");
        ThrowIfTooLong(_tree.Length - removedLength + inserted.Length);
        NoteChange? held = note is { } given ? given with { Before = _notes.TryGetValue((given.Kind, given.Id), out string? now) ? now : null } : null;
        if (held is { } seen) SeeNoteId(seen.Kind, seen.Id);
        var splice = new Splice(start, _tree.Slice(start, start + removedLength), inserted, caretBlock, _nextId, Joinable: false, Note: held, KeptFirst: kept.First, KeptLast: kept.Last);
        HoldAround(splice);
        Do(splice);
        Pushed(splice, keepRedo: true);
    }

    public void ReplayChange(long start, long removedLength, byte[] inserted, int caretBlock, NoteChange? note = null, (long First, long Last) kept = default)
    {
        if (start < 0 || removedLength < 0 || start + removedLength > _tree.Length)
            throw new InvalidDataException("A journal body change lies outside the body.");
        // the note as it stands here is what the change takes back (the journal records only what it set)
        NoteChange? held = note is { } given ? given with { Before = _notes.TryGetValue((given.Kind, given.Id), out string? now) ? now : null } : null;
        if (kept.First == 0)
        {
            Replace(start, start + removedLength, Encoding.UTF8.GetString(inserted), caretBlock, continuesStep: false, keepRedo: true, joinable: false, held);
            return;
        }
        // inside one block: the bytes go in as they are, no block starts in them
        ReplayChangeRun(start, removedLength, _tree.RunOfNew(inserted), caretBlock, note, kept);
    }

    /// <summary>Takes back the last change; returns its block, or null when there is nothing to undo.</summary>
    public int? Undo()
    {
        _joinedStep = null;
        if (NextUndo is null) return null;      // _clearedRedo kept: a change refused after it was made is taken back as an undo
        // VS Code (undoRedoService.ts _undo): the element moves to the future stack (moveBackward), then its undo runs; an error
        // drops the resource's undo / redo stacks (_onError -> removeElements)
        HoldAround(_undo.Peek().Inverted);
        Splice splice = _undo.Pop();
        _redo.Push(splice);
        DoOrDropHistory(splice.Inverted, (_undo, _redo));
        LastApplied = new AppliedChange(splice.Start, splice.Inserted.Length, splice.Removed, splice.CaretBlock, splice.Id, splice.Note?.Inverted, splice.InvertedStyles, splice.KeptFirst, splice.KeptLast, splice.InvertedParts);
        return splice.CaretBlock;
    }

    /// <summary>Takes back the last change for good (its journal record could not be written): it is not offered as a redo.</summary>
    public void TakeBackLast()
    {
        _ = NextUndo;
        Splice splice = _undo.Pop();
        Do(splice.Inverted);
        _joinsNothing = _joinedNothingBefore;
        RestoreClearedRedo();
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
        _clearedRedo = null;
        if (NextRedo is null) return null;
        // VS Code (undoRedoService.ts _redo): moveForward, then redo; an error drops the stacks
        HoldAround(_redo.Peek());
        Splice splice = _redo.Pop();
        _undo.Push(splice);
        DoOrDropHistory(splice, (_redo, _undo));
        LastApplied = new AppliedChange(splice.Start, splice.Removed.Length, splice.Inserted, splice.CaretBlock, splice.Id, splice.Note, splice.Styles, splice.KeptFirst, splice.KeptLast, splice.Parts);
        return splice.CaretBlock;
    }

    /// <summary>The body and its history as they stand, to go back to when a journal record fails halfway (<see cref="Restore"/>).</summary>
    internal readonly record struct State(DocxPieceTree.Piece[] Pieces, Splice[] Undo, Splice[] Redo, long NextId, long SavedId,
                                          Dictionary<(WordDocumentNoteKind, int), string> Notes, Dictionary<string, string?> Styles,
                                          Dictionary<DocxPartKey, HeldPart> Parts, bool JoinsNothing);

    public State Snapshot() => new(_tree.Snapshot(), _undo.ToArray(), _redo.ToArray(), _nextId, _savedId, new(_notes), new(_styles, StringComparer.Ordinal),
                                     new(_parts), _joinsNothing);

    public void Restore(State state)
    {
        _tree.Restore(state.Pieces);
        _flattened = null;
        _notes = new(state.Notes);
        _parts = new(state.Parts);
        _partOfRelationship = null;
        _joinsNothing = state.JoinsNothing;
        _openStep = 0;
        RestoreStyles(state.Styles);
        _undo.Clear();
        for (int i = state.Undo.Length - 1; i >= 0; i--) _undo.Push(state.Undo[i]);     // ToArray lists the top first
        _redo.Clear();
        _clearedRedo = null;
        for (int i = state.Redo.Length - 1; i >= 0; i--) _redo.Push(state.Redo[i]);
        _nextId = state.NextId;
        _savedId = state.SavedId;
        _joinedStep = null;
    }

    /// <summary>
    /// VS Code undoRedoService <c>_onError</c>: a failed undo or redo drops the undo and redo stacks, then the error goes on.
    /// The body is as before the change (<see cref="DocxPieceTree.Replace"/> puts back the pieces it touched when it fails
    /// halfway), so the index and the notes still describe it.
    /// </summary>
    private void DoOrDropHistory(Splice splice, (Stack<Splice> From, Stack<Splice> To) stacks)
    {
        try { Do(splice); }
        catch
        {
            if (splice.Group != 0) stacks.From.Push(stacks.To.Pop());       // the step's other changes are taken back next (TakeBackHalfStep)
            else
            {
                _undo.Clear();
                _redo.Clear();
            }
            throw;
        }
    }

    private void Do(Splice splice)
    {
        // every check first: a refused change leaves the body, the notes and the stacks as they were
        bool bodyChanges = splice.Removed.Length > 0 || splice.Inserted.Length > 0;
        if (bodyChanges)
        {
            // VS Code _doApplyEdits for one operation: delete, then insert - here the pieces the step holds, not new text
            _tree.ReplaceWithRun(splice.Start, splice.Start + splice.Removed.Length, splice.Inserted);
            _flattened = null;
        }
        // the note last: a failure in the tree leaves it as it was
        if (splice.Note is { } note)
        {
            if (note.After is { } xml) _notes[(note.Kind, note.Id)] = xml;
            else _notes.Remove((note.Kind, note.Id));
        }
        SetParts(splice.Parts);
        SetStyles(splice.Styles);
        if (bodyChanges && SpliceObserver is { } observer) observer(splice.Start, (int)splice.Removed.Length, splice.Inserted.ToArray());
    }

    /// <summary>
    /// Body-level whitespace before the first block of inserted XML is not content (XML 1.0 2.10; Word drops it): it is left
    /// out, so the inserted bytes start with their first block as the index counts blocks. Callers trim once, before the body
    /// and the index see the bytes (both must count the same offsets).
    /// </summary>
    internal static string TrimLeadingBodyWhitespace(string xml)
    {
        int at = 0;
        while (at < xml.Length && xml[at] is ' ' or '\t' or '\r' or '\n') at++;
        return at == 0 ? xml : xml.Substring(at);
    }
}
