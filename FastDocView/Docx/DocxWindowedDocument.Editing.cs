using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FastDocView.DocxHtml;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>
/// Editing (docs/EDITING-PLAN.md, step 2): run edits on one paragraph at a time, held in
/// <see cref="DocxBodyEdits"/> over the unchanged file and drawn by <see cref="RenderBlocks"/> like any block;
/// undo / redo per edit; <see cref="SaveEdits"/> writes a new package through <see cref="DocxPackageSave"/>.
/// Only the edited paragraphs are ever read or held. Edits change no block's kind, style or count, so the
/// index stays valid until the save; after a save the host reopens the document on the saved file.
/// With <see cref="AttachJournal"/> every edit, undo and redo is also logged for crash recovery (step 3,
/// <see cref="DocxEditJournal"/>).
/// </summary>
public sealed partial class DocxWindowedDocument
{
    private readonly DocxBodyEdits _edits = new();
    /// <summary>A small document's edited body (in-memory mode, step 2b); null until its first edit, and always in sidecar mode.</summary>
    private DocxLiveBody? _live;
    /// <summary>The index made at open: its source stamp and notes parts stay until the save (a live body's index is scanned again after each edit).</summary>
    private DocxRandomAccessIndex? _openedIndex;
    private DocxEditJournal? _journal;
    /// <summary>Styles the edit being made brought (known to the cascade already): put on its undo step once it is made (<see cref="ApplyParagraphEditLocked"/>).</summary>
    private readonly List<XElement> _addedStyles = [];
    /// <summary>Set by a successful <see cref="SaveEdits"/>: the file is new and this document's index describes the old one.</summary>
    private bool _savedOver;
    /// <summary>The paragraphs' default direction when editing began: a text-only rescue copy uses it when the file is gone.</summary>
    private bool _defaultRightToLeft;

    private void ThrowIfSavedOver()
    {
        if (_savedOver) throw new InvalidOperationException("The document was saved; reopen it to read or edit the saved file.");
    }

    public bool HasEdits => _live?.HasEdits ?? _edits.HasEdits;
    /// <summary>A journal is attached: the host is editing this document (it is not closed for idling).</summary>
    public bool IsEditing => _journal is not null;
    /// <summary>The edit history after a save, for the copy the host opens on the saved file (<see cref="TakeEditHistory"/>).</summary>
    private DocxEditHistory? _savedHistory;
    /// <summary>A history taken over (<see cref="AdoptEditHistory"/>) that waits for the edited body it goes into: made at the first edit or undo, once the file is indexed.</summary>
    private DocxCarriedHistory? _carried;
    /// <summary>The main part's relationships when editing began (<see cref="AttachJournal"/>): an overwrite needs the ones the body uses unchanged.</summary>
    private Dictionary<string, (string Type, string Target, string Mode)>? _editedOverRelationships;
    public bool CanUndo => _live?.CanUndo ?? (_edits.CanUndo || _carried is { Undo.Length: > 0 });
    public bool CanRedo => _live?.CanRedo ?? (_edits.CanRedo || RedoesCarried);
    /// <summary>The next redo is the taken over history's: no edit was made since (one clears the redo steps).</summary>
    private bool RedoesCarried => _carried is { Redo.Length: > 0 } && !_edits.HasEdits && !_edits.CanRedo;

    /// <summary>The undo and redo steps for a list to go back to one of them (Word's Undo drop-down): the next one first, at most <paramref name="max"/> each.</summary>
    public (DocxEditStep[] Undo, DocxEditStep[] Redo) EditSteps(int max)
    {
        lock (_readLock) return _live?.Steps(max) ?? (_carried is { } carried
            ? (DocxLiveBody.StepsOf(carried.Undo).Take(max).ToArray(), DocxLiveBody.StepsOf(carried.Redo).Take(max).ToArray()) : ([], []));
    }

    /// <summary>
    /// Whether paragraphs can be split and joined (<see cref="ApplyParagraphEdit"/>): a small document whose body is held
    /// (in-memory mode). A big one takes run edits only for now: its index would need the block count changed in place.
    /// </summary>
    public bool EditsParagraphs => _live is not null || _blockReader.Body is not null || _blockReader.Package is not null;

    /// <summary>
    /// Starts logging this document's edits to its journal in <paramref name="journalFolder"/> (the host's folder for
    /// journals). Unsaved edits found there from an earlier session on this same version of the file are replayed
    /// first (<see cref="DocxEditJournalState.Recoverable"/>; the blocks to draw again are <see cref="EditedBlocks"/>).
    /// Edits made on another version of the document are not replayed (<see cref="DocxEditJournalState.ChangedOutside"/>): the host asks,
    /// then <see cref="DiscardJournal"/> - until then editing is refused, so the old records are not mixed with new ones. Those of an app
    /// version with another journal format are put beside, and editing goes on (<see cref="DocxEditJournalState.OtherVersionKept"/>).
    /// Idempotent: on a copy whose journal is already attached (the host starts editing again on a copy another view
    /// kept open) nothing is replayed; the edits held stay and <see cref="DocxEditJournalState.Empty"/> is returned.
    /// </summary>
    /// <param name="answeredTo">The <see cref="JournalPlace"/> a host that had this document open when the program ended was last told: the edits after it, which it makes again, are not replayed. Null: every edit is.</param>
    public DocxEditJournalState AttachJournal(string journalFolder, string? answeredTo = null)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                DocxRandomAccessIndex index = _index ?? throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
                if (_journal is not null) return DocxEditJournalState.Empty;
                DocxEditJournal journal = DocxEditJournal.Open(journalFolder, _originalOf?.Path ?? FilePath, index.SourceFileLength, _originalOf?.LastWriteTicksUtc ?? index.SourceLastWriteTicksUtc);
                _journal = journal;
                if (answeredTo is not null) journal.KeepUpTo(answeredTo);
                DeleteLeftHistoryFiles(journal.JournalPath);
                if (IsZipPackage(FilePath))
                {
                    _editedOverRelationships = DocxOverwriteReferences.Relationships(FilePath, index.DocumentEntry.Name);
                    if (_live is null) CaptureDefaultDirectionLocked();      // else taken when the editing began
                }
                _live?.MarkJournalStart();      // a history taken over across a save: its changes are not the journal's
                bool isMadeAgain = journal.State == DocxEditJournalState.Recoverable && !journal.KeptOtherVersions && !journal.IsCutShort;
                if (journal.State == DocxEditJournalState.Recoverable) isMadeAgain &= ReplayLocked(journal);
                KeepDirectoryLocked();
                if (_originalOf is null)
                {
                    DocxSetAside.EndDue(FilePath, isMadeAgain ? journal.NotedNewVersion() : null);      // a save cut short wrote a whole new version: needed only without these edits
                    journal.ForgetNewVersion();
                }
                return journal.State;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The file's directory as it was opened (<see cref="DocxPackageDirectory.Hash"/>); null: not known, any other write time is a change.</summary>
    private byte[]? _openedDirectory;
    /// <summary>The write time last found to be another file's, not compared again.</summary>
    private long _otherFileTicks;

    private void KeepDirectoryLocked()
    {
        if (_originalOf is not null || _index is not { } index || _releasableFile is null) return;
        try
        {
            byte[]? hash = DocxPackageDirectory.Hash(FilePath);
            if (CurrentStamp() != (index.SourceFileLength, index.SourceLastWriteTicksUtc)) return;       // written meanwhile
            _openedDirectory = hash;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { return; }       // told as a change then
        _releasableFile.IsWrittenAgainAsItWas = IsWrittenAgainAsItWas;
    }

    /// <summary>
    /// The file has its length and the write time <paramref name="lastWriteTicksUtc"/>, another than when it was opened: whether it is the same file all the same, written
    /// again by a sync or a backup. Then its new time is the document's, and nothing is opened again: undo stays. VS Code: modelService.ts <c>updateModel</c> returns early when the
    /// text is the model's (<c>equalsTextBuffer</c>); here the parts' CRC-32s are compared, not the text. Only with nothing unsaved: else the user is asked as for any change.
    /// </summary>
    private bool IsWrittenAgainAsItWas(long lastWriteTicksUtc)
    {
        // (asked under the document's lock; a caller without it is not made to wait for it: told as changed, and asks again under it)
        if (!Monitor.IsEntered(_readLock) || _openedDirectory is not { } opened || _otherFileTicks == lastWriteTicksUtc) return false;
        if (_savedOver || HasEdits || _edits.CanRedo || _index is not { } index || _journal is not { State: not DocxEditJournalState.ChangedOutside } journal) return false;
        try
        {
            if (DocxPackageDirectory.Hash(FilePath) is not { } now || !now.AsSpan().SequenceEqual(opened)) { _otherFileTicks = lastWriteTicksUtc; return false; }
            if (CurrentStamp() != (index.SourceFileLength, lastWriteTicksUtc)) return false;       // being written still
            // its records are of an edit taken back; they would be told as another version's. What is undone from here on is journaled as after a save
            journal.Reset(index.SourceFileLength, lastWriteTicksUtc);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { return false; }
        _live?.MarkJournalStart();
        index.FollowWriteTime(lastWriteTicksUtc);
        _openedIndex?.FollowWriteTime(lastWriteTicksUtc);
        _releasableFile?.FollowWriteTime(lastWriteTicksUtc);
        return true;
    }

    /// <summary>Drops the attached journal's records (the user chose not to recover them); editing goes on with an empty journal. <paramref name="withOtherVersions"/>: the document is deleted, those of other versions kept beside go too.</summary>
    public void DiscardJournal(bool withOtherVersions = false) { lock (_readLock) _journal?.Discard(withOtherVersions); }

    /// <summary>Where the journal ends now (<see cref="DocxEditJournal.Place"/>): told to the host with every edit's answer, for <see cref="AttachJournal"/>.</summary>
    public string JournalPlace { get { lock (_readLock) return _journal?.Place ?? ""; } }

    /// <summary>Whether the journal found unsaved edits of another version, now kept beside it (<see cref="DocxEditJournal.KeptOtherVersions"/>).</summary>
    public bool KeptOtherVersionsEdits { get { lock (_readLock) return _journal?.KeptOtherVersions ?? false; } }

    /// <summary>The index as it stands (harness checks: an edit's index against a fresh scan's).</summary>
    internal DocxRandomAccessIndex CurrentIndex { get { lock (_readLock) return _index!; } }

    /// <summary>
    /// Forces the journal to the disk (survives power loss): on return, every edit made before the call is on it. For idle moments: it costs a
    /// disk flush, seconds on a busy disk. On .NET (not .NET Framework) the document is not locked meanwhile - reads, edits and undo go on -
    /// so call it outside <see cref="WordWindowedDocumentSet.Use{T}"/> too.
    /// </summary>
    /// <exception cref="ObjectDisposedException">The document was closed before its last edits were flushed.</exception>
    public void FlushJournalToDisk()
    {
        DocxEditJournal? journal;
        lock (_readLock)
        {
            journal = _journal;
            journal?.OpenAgainIfLost();
            if (!DocxEditJournal.FlushesBesideAppends) { journal?.FlushToDisk(); return; }
        }
        journal?.FlushToDisk();
    }

    /// <summary>The attached journal (harness checks: a flush held open or failed).</summary>
    internal DocxEditJournal? JournalForTest { get { lock (_readLock) return _journal; } }

    /// <summary>
    /// The blocks that hold unsaved edits, in body order (after a recovery: the ones to draw again). Empty for a small
    /// document (<see cref="EditsParagraphs"/>): its blocks may have come and gone, so the host draws it all again.
    /// </summary>
    public IReadOnlyList<int> EditedBlocks { get { lock (_readLock) return _live is null ? _edits.EditedBlocks.ToList() : []; } }

    /// <summary>
    /// Replays the journal's records. A record that no longer applies (the document reader changed its rules) ends
    /// the replay: the journal is rewritten with the records that did apply, so it matches the edits held.
    /// </summary>
    /// <returns>Whether every record applied.</returns>
    private bool ReplayLocked(DocxEditJournal journal)
    {
        // a big document's run edits replay as block overlays, as they were made; its OverlaysTaken record takes them into the
        // edited body where the session did (inside the try below: a record that fails ends the replay, the document still opens)
        _replaying = true;
        _replayStopped = false;
        _stepsUndoneBeforeJournal = 0;
        try { ReplayRecordsLocked(journal); }
        finally { _replaying = false; }
        // steps from before the journal were undone and not redone when the program ended: they are lost, and the redo steps after them do not fit
        if (_stepsUndoneBeforeJournal != 0) _live?.DropRedo();
        return !_replayStopped;
    }

    /// <summary>The last replay ended at a record that did not apply.</summary>
    private bool _replayStopped;

    /// <summary>A replay runs: the edits it makes are already in the journal (nothing is appended).</summary>
    private bool _replaying;

    /// <summary>While replaying: how many steps from before the journal are undone, below the redo steps the journal holds.</summary>
    private int _stepsUndoneBeforeJournal;

    private void ReplayRecordsLocked(DocxEditJournal journal)
    {
        DocxEditJournalBodyChange? inParts = null;      // a change whose parts are being written into the tree's buffers
        DocxPieceRunBuilder? partsRun = null;            // its bytes, part by part as they are read (no part is kept)
        int partsRead = 0;
        DocxLiveBody? liveBefore = null;                 // the state to go back to when a record, or a change of a step, does not apply
        DocxLiveBody.State? stateBefore = null;
        byte[]? fileBody = null;
        int changesDue = 0;                              // changes to come of a step of several (DocxEditJournalStep)
        DocxEditJournalStepKind stepKind = default;
        int read = 0, applied = 0;                       // records read from the journal (one at a time), and the first ones that applied
        // the journal cut after the records that applied (a change's parts with it), so it matches the edits held
        using IEnumerator<DocxEditJournalRecord> reader = journal.FoundRecords.GetEnumerator();
        void KeepOnlyApplied()
        {
            _replayStopped = true;
            if (changesDue > 0) TakeBackHalfMade();     // a step is made whole or not at all
            reader.Dispose();       // the journal's read handle closed before the file is cut
            journal.KeepFound(applied);
        }
        void TakeBackHalfMade()
        {
            changesDue = 0;
            if (stateBefore is { } state)
            {
                _live = liveBefore;
                liveBefore!.Restore(state);
                PartsChangedLocked(null);
                ReindexLiveLocked();
            }
            else if (_live is not null && fileBody is not null)
            {
                // its first change made the live body: back to one with no change, indexed as the file
                _live.RestoreStyles([]);
                _live = NewLiveBodyLocked(fileBody, _openedIndex!);
                PartsChangedLocked(null);
                ReindexLiveLocked();
            }
        }
        while (reader.MoveNext())
        {
            read++;
            DocxEditJournalRecord record = reader.Current;
            if (inParts is { } gathering && record is DocxEditJournalBodyChangePart part)
            {
                try
                {
                    partsRun!.AddRaw(part.Bytes, [], []);
                    _live!.ThrowIfTooLong(_live.Length + partsRun.Length);
                }
                catch (Exception e) when (e is not OutOfMemoryException) { KeepOnlyApplied(); return; }
                if (++partsRead < gathering.Parts) continue;
                record = gathering;     // complete: replayed now
            }
            else if (record is DocxEditJournalBodyChange { Parts: > 0 } first)
            {
                if (inParts is not null) { KeepOnlyApplied(); return; }    // the change before lost its parts
                try
                {
                    partsRun = (LiveLocked() ?? throw new InvalidDataException("A body change of a document whose body is not held.")).NewRunBuilder();
                    partsRun.AddRaw(first.Inserted, [], []);
                }
                catch (Exception e) when (e is not OutOfMemoryException) { KeepOnlyApplied(); return; }
                inParts = first;
                partsRead = 0;
                continue;
            }
            else if (inParts is not null)
            {
                // a record where a part was due: the change was not written whole; the replay ends before it
                KeepOnlyApplied();
                return;
            }
            if (changesDue == 0) (liveBefore, stateBefore, fileBody) = (_live, _live?.Snapshot(), _live is null ? _blockReader.Body : null);
            try
            {
                if (FailNextReplayRecordForTest) { FailNextReplayRecordForTest = false; throw new InvalidDataException("Test: this record does not apply."); }
                if (FailNextReplayTreeBoundsForTest) { FailNextReplayTreeBoundsForTest = false; throw new DocxTreeBoundsException("Test: the tree's bounds disagree."); }
                switch (record)
                {
                    case DocxEditJournalEdit edit: ApplyEditLocked(edit.BlockIndex, edit.Edit); break;
                    case DocxEditJournalParagraph paragraph: ApplyNamedEditLocked(paragraph.BlockIndex, paragraph.Edit); break;
                    case DocxEditJournalUndo: UndoLocked(); break;
                    case DocxEditJournalRedo: RedoLocked(); break;
                    case DocxEditJournalOverlaysTaken:
                        if (_live is null) LiveLocked();
                        break;
                    case DocxEditJournalBodyChange change:
                        ReplayBodyChangeLocked(LiveLocked() ?? throw new InvalidDataException("A body change of a document whose body is not held."), change,
                                               change.Parts > 0 ? partsRun : null);
                        break;
                    case DocxEditJournalNotesHeld held:
                        DocxLiveBody notesHolder = LiveLocked() ?? throw new InvalidDataException("Notes of a document whose body is not held.");
                        foreach (DocxEditJournalNote note in held.Notes)
                        {
                            notesHolder.Keep(note.Kind, note.Id, note.Xml!);
                            SeeNoteIdLocked(notesHolder, note.Kind, note.Id);
                        }
                        break;
                    case DocxEditJournalPartsChange change:
                        ReplayPartsChangeLocked(LiveLocked() ?? throw new InvalidDataException("A change of parts of a document whose body is not held."), change);
                        break;
                    case DocxEditJournalPartsHeld held:
                    {
                        DocxLiveBody holder = LiveLocked() ?? throw new InvalidDataException("Held parts of a document whose body is not held.");
                        foreach ((DocxPartKey key, DocxLiveBody.HeldPart heldPart) in held.Parts) holder.Hold(key, heldPart);
                        break;
                    }
                    case DocxEditJournalSettingOutsideUndo setting: SetSettingOutsideUndoAloneLocked(setting.Name, setting.Xml); break;
                    case DocxEditJournalStep step:
                        liveBefore = LiveLocked() ?? throw new InvalidDataException("A step of a document whose body is not held.");
                        stateBefore = liveBefore.Snapshot();
                        liveBefore.BeginStep();
                        if (step.Kind == DocxEditJournalStepKind.Made) liveBefore.DropRedo();
                        (changesDue, stepKind) = (step.Changes, step.Kind);
                        continue;
                }
                if (changesDue > 0 && --changesDue == 0)
                {
                    _live!.EndStep();
                    _stepsUndoneBeforeJournal += stepKind switch { DocxEditJournalStepKind.Undone => 1, DocxEditJournalStepKind.Redone => -1, _ => 0 };
                }
                if (_live is null or { CanRedo: false }) _stepsUndoneBeforeJournal = 0;       // nothing to redo over them
                if (changesDue == 0) applied = read;
                inParts = null;
                partsRun = null;
            }
            catch (Exception e) when (e is not OutOfMemoryException && e is not DocxTreeBoundsException)
            {
                // a tree-bounds check that fails (tests, Debug) is a bug to see, never a record quietly dropped
                Interlocked.Increment(ref ReplayRecordsNotAppliedForTest);
                // Any record that does not apply (a rule of the reader changed, a bug) ends the replay: what applied is
                // kept, so the document always opens. A record that failed halfway (the body changed, the index not)
                // is taken back first, so the body held is exactly what the rewritten journal replays to.
                TakeBackHalfMade();
                KeepOnlyApplied();
                return;
            }
        }
        if (inParts is not null || applied < journal.FoundRecordCount) KeepOnlyApplied();     // the journal ended inside a change's parts, or a record could not be read
    }

    /// <summary>The block's XML as it stands (edited or as in the file), for the editor to address its runs.</summary>
    public string BlockXml(int blockIndex)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try { return CurrentBlockXmlLocked(blockIndex); }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// The block's text as <see cref="DocxParagraphReplaceText"/> counts it: a paragraph's (its runs' texts one after another), a
    /// table's cell paragraphs' with a mark between two (<see cref="DocxTableText"/>).
    /// </summary>
    public string ParagraphText(int blockIndex) => TextOfBlockRead(blockIndex);

    /// <summary>
    /// How much of the block's text the character before a place (<paramref name="backward"/>) or after it takes, for a key that deletes it: 2 for a surrogate pair, else 1 (LibreOffice's
    /// SwWrtShell::DelLeft / DelRight take what the cursor goes over, delete.cxx); 0 at the paragraph's own edge and at a cell's, cells are never joined. Of a table only the place's row is read.
    /// </summary>
    /// <exception cref="DocxPlaceOutsideParagraphException">The place is not in the text, or is inside a character.</exception>
    public int CharacterLengthBeside(int blockIndex, int offset, bool backward)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                string text;
                int at = offset;
                if (IsTableLocked(blockIndex))
                {
                    // the character before a row's first place is the mark that ends the row before
                    TableRowsRead read = RowsOfRangeLocked(LiveForEditLocked(), blockIndex, offset, offset, keepsCodes: false)
                        ?? throw new DocxEditRefusedException("The table has no text to edit.");
                    (text, at) = (read.Table.Text, offset - read.TextStart);
                    if (offset > 0 && at == 0 && backward) return 0;
                    // and the one after its last place the mark that ends it
                    if (at == text.Length && !backward && read.Last < read.Rows.RowCount - 1) return 0;
                }
                else text = DocxParagraphEditor.Text(CurrentBlockXmlLocked(blockIndex));
                if (at < 0 || at > text.Length || DocxRunEditor.SplitsPair(text.AsSpan(), at))
                    throw new DocxPlaceOutsideParagraphException(nameof(offset), $"No character stands {(backward ? "before" : "after")} place {offset}.");
                if (backward ? at == 0 : at == text.Length) return 0;
                if (text[backward ? at - 1 : at] == DocxTableText.CellMark) return 0;
                if (!backward) return DocxRunEditor.SplitsPair(text.AsSpan(), at + 1) ? 2 : 1;
                int length = DocxRunEditor.SplitsPair(text.AsSpan(), at - 1) ? 2 : 1;
                // a variation selector goes with the letter it is for (delete.cxx SwWrtShell::DelLeft: one more step to the left; DelRight has no such rule)
                if (at > length && IsVariationSelector(char.ConvertToUtf32(text, at - length)) && text[at - length - 1] != DocxTableText.CellMark)
                    length += at - length > 1 && DocxRunEditor.SplitsPair(text.AsSpan(), at - length - 1) ? 2 : 1;
                return length;
            }
            catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(blockIndex); }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// What without length stands right before (<paramref name="backward"/>) or behind a caret at <paramref name="offset"/> that has <paramref name="placesBefore"/> of those there before it
    /// (<see cref="DocxParagraphEdit.PlacesBefore"/>): asked by a key that deletes, before <see cref="CharacterLengthBeside"/>. The one there goes with a
    /// <see cref="DocxParagraphReplaceRange"/> from its place to the next. LibreOffice, delete.cxx SwWrtShell::DelLeft / DelRight: it is a character, one press takes it. Of a table only the place's row is read.
    /// </summary>
    /// <remarks>What draws nothing is no thing beside the caret: <paramref name="placesBefore"/> is moved over it, to where the key acts (each asked of is drawn by itself, to tell: never the paragraph, of which there may be thousands).</remarks>
    public DocxThingBeside ThingBeside(int blockIndex, int offset, ref int placesBefore, bool backward)
    {
        int places = placesBefore;
        DocxThingBeside thing = AtPlace(blockIndex, offset, (paragraph, at) =>
        {
            bool isPlaced = false;
            return DocxRangeContent.Beside(paragraph, at, ref places, backward, one =>
            {
                if (!isPlaced) DrawAtBlockLocked(blockIndex);
                isPlaced = true;
                return IsDrawnLocked(one);
            });
        });
        placesBefore = places;
        return thing;
    }

    /// <summary>Whether anything is drawn of the one thing in <paramref name="paragraphXml"/>, its paragraph's look on it (a table's style is not).</summary>
    private bool IsDrawnLocked(string paragraphXml)
    {
        ThingsDrawnForTest++;
        _renderer.DrawnPlaces = 0;
        try
        {
            _renderer.Render(_blockReader.Parsed(paragraphXml));
            return _renderer.DrawnPlaces > 0;
        }
        finally { _renderer.DrawnPlaces = null; }
    }
    /// <summary>For tests: how many things keys that delete had drawn.</summary>
    internal int ThingsDrawnForTest { get; private set; }

    /// <summary>How many of what counts no text and has a place stand at <paramref name="offset"/>: <see cref="DocxParagraphEdit.PlacesBefore"/> of a caret behind them all.</summary>
    public int ThingsAt(int blockIndex, int offset) => AtPlace(blockIndex, offset, DocxRangeContent.CountAt);

    /// <summary>What is read of the paragraph at a place, and of the offset in it. Of a table only the place's row is read.</summary>
    private T AtPlace<T>(int blockIndex, int offset, Func<string, int, T> read)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                if (!IsTableLocked(blockIndex)) return read(CurrentBlockXmlLocked(blockIndex), offset);
                TableRowsRead rows = RowsOfRangeLocked(LiveForEditLocked(), blockIndex, offset, offset, keepsCodes: false) ?? throw new DocxEditRefusedException("The table has no text to edit.");
                DocxTableText.Paragraph paragraph = rows.Table.Paragraphs[rows.Table.ParagraphAt(offset - rows.TextStart)];
                return read(rows.Table.XmlOf(paragraph), offset - rows.TextStart - paragraph.TextStart);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>Unicode's Variation_Selector property (LibreOffice: i18nutil unicode.hxx isVariationSelector, UCHAR_VARIATION_SELECTOR).</summary>
    private static bool IsVariationSelector(int character) => character is >= 0xFE00 and <= 0xFE0F or >= 0x180B and <= 0x180D or 0x180F or >= 0xE0100 and <= 0xE01EF;

    /// <summary>The same; <paramref name="keepsCodes"/> (for an edit of the look): a field's code and a tracked deletion count no text, instead of a refusal.</summary>
    public string ParagraphText(int blockIndex, bool keepsCodes) => keepsCodes ? TextOfBlock(BlockXml(blockIndex), keepsCodes) : TextOfBlockRead(blockIndex);

    /// <summary>
    /// The plain text from <paramref name="offset"/> of block <paramref name="block"/> to <paramref name="endOffset"/> of
    /// <paramref name="endBlock"/> (copy / cut of a selection, select-all included), shaped as the page's copy shapes the
    /// drawn blocks (useFastDocViewCopy -> htmlToPlainText): every paragraph ends with '\n' - a table's or text box's
    /// paragraphs one by one, cell after cell - and the trailing line ends are trimmed, so a select-all is exactly the
    /// document's text (no line for the body's closing section block). A paragraph counts as <see cref="ParagraphText"/>
    /// does (the edit offsets), with the text of nested runs (hyperlinks, content controls, tracked insertions) where they
    /// sit (<see cref="DocxParagraphFormatter.RangeText"/>); a block the editor does not model gives all its paragraphs,
    /// offsets not applied. Read in batches of blocks, one lock and one file read each: only the result is built. Out-of-range
    /// blocks are clamped; an empty range gives "".
    /// </summary>
    /// <param name="placesBefore">How many of what counts no text and stands at <paramref name="offset"/> (a content control, a link holding a field's code) are before the selection (<see cref="DocxParagraphEdit.PlacesBefore"/>); null: none.</param>
    /// <param name="endPlacesBefore">How many of those at <paramref name="endOffset"/> are before the selection's end, and so taken; null: not told, taken at the paragraph's end only.</param>
    /// <param name="isCell">The range is one cell of a table, selected as a cell and not as its text.</param>
    public string SelectionText(int block, int offset, int endBlock, int endOffset, int? placesBefore = null, int? endPlacesBefore = null, bool isCell = false) =>
        SelectionText(PartOfTable(block, offset, endBlock, endOffset, isCell), block, offset, endBlock, endOffset, placesBefore, endPlacesBefore);

    /// <summary>What a copy puts on the clipboard: <see cref="SelectionText"/> and <see cref="SelectionHtml"/> of one range; a table's rows are read once for both.</summary>
    public (string Text, string Html) SelectionCopy(int block, int offset, int endBlock, int endOffset, int? placesBefore = null, int? endPlacesBefore = null, bool isCell = false)
    {
        TablePart part = PartOfTable(block, offset, endBlock, endOffset, isCell);
        return (SelectionText(part, block, offset, endBlock, endOffset, placesBefore, endPlacesBefore), SelectionHtml(part, block, offset, endBlock, endOffset, placesBefore, endPlacesBefore));
    }

    private string SelectionText(TablePart part, int block, int offset, int endBlock, int endOffset, int? placesBefore, int? endPlacesBefore)
    {
        const int BlocksPerRead = 64;
        var text = new StringBuilder();
        if (block < 0) { block = 0; offset = 0; }
        if (part.Cells is var (table, cells)) return string.Join("\n", CellLines(table, cells)).TrimEnd('\n');
        // a collapsed selection takes nothing (not even a link or text box anchored at the caret)
        if (block == endBlock && (offset > endOffset || offset == endOffset && (endPlacesBefore ?? 0) <= (placesBefore ?? 0))) return "";
        if (part.Paragraph is var (inTable, paragraph, fromHere, toHere))
        {
            try { return DocxParagraphFormatter.RangeText(inTable.XmlOf(paragraph), fromHere, fromHere == 0 && toHere == paragraph.TextLength && placesBefore is null or 0 && endPlacesBefore is null ? int.MaxValue : toHere, placesBefore, endPlacesBefore); }
            catch (DocxEditRefusedException) { return string.Join("\n", DocxParagraphFormatter.PlainParagraphs(inTable.XmlOf(paragraph))); }
        }
        for (int first = block; ; first += BlocksPerRead)
        {
            lock (_readLock)
            {
                ThrowIfSavedOver();
                // as every read of a document that still reads its file: a changed file is the usual source-changed error
                if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                    throw new WordDocumentSourceChangedException(FilePath);
                try
                {
                    int last = Math.Min(endBlock, BlockCount - 1);
                    if (first > last) break;
                    // a small document's held body is taken whole under one lock: no edit shifts its blocks mid-copy
                    int count = _live is not null ? last - first + 1 : Math.Min(BlocksPerRead, last - first + 1);
                    // one read of the batch (the file opened once)
                    (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) = _blockReader.ReadBlockBytes(first, count);
                    foreach ((int current, int start, int length) in blocks)
                    {
                        string xml = WithShownFieldsLocked(current, Encoding.UTF8.GetString(bytes, start, length));
                        int from = current == block ? Math.Max(0, offset) : 0;
                        int to = current == endBlock ? Math.Max(from, endOffset) : int.MaxValue;
                        int? places = current == block ? placesBefore : null, endPlaces = current == endBlock ? endPlacesBefore : null;
                        try
                        {
                            if (!IsTableXml(xml)) text.Append(DocxParagraphFormatter.RangeText(xml, from, to, places, endPlaces)).Append('\n');
                            else foreach (string line in TableLines(xml, from, to, places, endPlaces)) text.Append(line).Append('\n');
                        }
                        catch (DocxEditRefusedException)
                        {
                            // a block the editor does not model (a field, a tracked deletion; nothing for a body-level
                            // bookmark or proofing mark): its paragraphs whole, offsets not applied, as the page copy shapes them
                            foreach (string line in DocxParagraphFormatter.PlainParagraphs(xml)) text.Append(line).Append('\n');
                        }
                    }
                    if (first + count > last) break;
                }
                finally { _releasableFile?.Release(); }
            }
        }
        int kept = text.Length;
        while (kept > 0 && text[kept - 1] == '\n') kept--;
        return text.ToString(0, kept);
    }

    /// <summary>
    /// What a copy takes of one table: the cells, when they are what is selected (LibreOffice fecopy.cxx SwFEShell::Copy -> CopySelToDoc: the selected boxes alone), and the rows they are in; else the one
    /// paragraph it is a part of, and the range in it. Neither: the selection is text over paragraphs.
    /// </summary>
    private readonly record struct TablePart((DocxTableText Table, DocxTableEditor.SelectedCells Cells)? Cells, (DocxTableText Table, DocxTableText.Paragraph Paragraph, int From, int To)? Paragraph);

    /// <summary>The same, from the rows the selection is in, read once, before the document's first change too; a table is read whole only with a field in those rows whose text is drawn anew, or while the document is still being indexed.</summary>
    private TablePart PartOfTable(int block, int offset, int endBlock, int endOffset, bool isCell)
    {
        lock (_readLock)
        {
            if (block < 0 || block != endBlock || endOffset < offset || endOffset == int.MaxValue || block >= BlockCount || !IsTableLocked(block)) return default;
            ThrowIfSavedOver();
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                DocxTableText table;
                int textStart = 0;
                DocxTableEditor.SelectedCells? cells = null;
                // (places past the table's text are at its end, as they are in the whole table below)
                if (LiveLocked() is { } live && (int)Math.Max(0, TableRowsLocked(live, block).TextTotal - 1) is var end && RowsOfSelectionLocked(live, block, Math.Min(Math.Max(0, offset), end), Math.Min(endOffset, end), keepsCodes: false, out cells) is { } read
                    && !DocxNoteFields.MayHold(read.Table.Xml))
                    (table, textStart) = (read.Table, read.TextStart);
                else
                {
                    table = DocxTableText.Read(WithShownFieldsLocked(block, CurrentBlockXmlLocked(block)));
                    cells = endOffset > offset ? DocxTableEditor.CellsOf(table, offset, Math.Min(endOffset, table.Text.Length)) : null;
                }
                if (endOffset > offset && (cells ?? (isCell ? DocxTableEditor.CellAt(table, offset - textStart) : null)) is { } selected) return new TablePart((table, selected), null);
                if (table.Paragraphs.Count == 0) return default;
                int to = Math.Min(endOffset - textStart, table.Text.Length), from = Math.Min(Math.Max(0, offset) - textStart, to), held = table.ParagraphAt(from);
                if (held != table.ParagraphAt(to)) return default;
                DocxTableText.Paragraph paragraph = table.Paragraphs[held];
                return new TablePart(null, (table, paragraph, Math.Max(0, from - paragraph.TextStart), Math.Min(paragraph.TextLength, to - paragraph.TextStart)));
            }
            catch (DocxEditRefusedException) { return default; }      // not edited, or places in two tables, which LibreOffice cannot select: copied as its paragraphs' plain text
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The cells a selection inside one table takes, for the find: the table's text is that of the edits.</summary>
    private (DocxTableText Table, int TextStart, DocxTableEditor.SelectedCells Cells)? CellsSelected(int block, int offset, int endOffset, bool isCell)
    {
        lock (_readLock)
        {
            if (endOffset <= offset || endOffset == int.MaxValue || block >= BlockCount || !IsTableLocked(block)) return null;
            ThrowIfSavedOver();
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                if (LiveLocked() is { } live && RowsOfSelectionLocked(live, block, offset, (int)Math.Min(endOffset, TableRowsLocked(live, block).TextTotal - 1), keepsCodes: false, out DocxTableEditor.SelectedCells? cells) is { } read)
                    return cells is not null ? (read.Table, read.TextStart, cells) : isCell ? (read.Table, read.TextStart, DocxTableEditor.CellAt(read.Table, offset - read.TextStart)) : null;
                DocxTableText table = DocxTableText.Read(CurrentBlockXmlLocked(block));
                return DocxTableEditor.CellsOf(table, offset, Math.Min(endOffset, table.Text.Length)) is { } whole ? (table, 0, whole) : isCell ? (table, 0, DocxTableEditor.CellAt(table, offset)) : null;
            }
            catch (DocxEditRefusedException) { return null; }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// Whether the places in table <paramref name="block"/> select every cell of the innermost table: a cut then takes the table (LibreOffice swdtflvr.cxx SwTransferable::DeleteSelection:
    /// HasWholeTabSelection, DeleteTable; run), as <see cref="DocxTableCommand.DeleteTable"/>.
    /// </summary>
    /// <param name="isCell">One cell is selected, as a cell.</param>
    public bool IsWholeTable(int block, int offset, int endOffset, bool isCell = false) =>
        PartOfTable(block, offset, block, endOffset, isCell).Cells is var (_, cells) && cells.Range.Table is { RowsBefore: 0, RowsAfter: 0 } && DocxTableEditor.IsWholeTable(cells);

    /// <summary>
    /// A block to copy, its fields that are one character with the text the page shows for each, which may not be the saved result (a caption's number counted anew): LibreOffice copies the shown
    /// text (ndtxt.cxx SwTextNode::GetExpandText, ExpandMode::ExpandFields). A block with such a field is drawn for it; any other costs one search.
    /// </summary>
    private string WithShownFieldsLocked(int block, string xml)
    {
        if (!DocxNoteFields.MayHold(xml)) return xml;
        try
        {
            return DocxNoteFields.WithShown(xml, IsTableXml(xml), () =>
            {
                _renderer.ShownFields = [];
                try
                {
                    _blockRenderGuard.Render(block, 1, _blocks.BlockCount, RenderBlocksLocked, _blocks.BlockKindOf);
                    return _renderer.ShownFields;
                }
                finally { _renderer.ShownFields = null; }
            });
        }
        catch (DocxEditRefusedException) { return xml; }      // not edited: copied as its paragraphs' plain text
    }

    /// <summary>
    /// The selection as clipboard HTML (<see cref="DocxClipboardHtml"/>): the same range and blocks as <see cref="SelectionText"/>,
    /// read the same way (batches of blocks, one lock and one file read each), each paragraph's own runs clipped at the range's
    /// ends; a block the editor does not model gives its paragraphs' plain text. A part of one paragraph is its letters alone (<see cref="DocxClipboardHtml.AddLetters"/>). Only the result is built.
    /// <see cref="DocxEditRefusedException"/>: such a part of a paragraph the editor does not model.
    /// </summary>
    public string SelectionHtml(int block, int offset, int endBlock, int endOffset, int? placesBefore = null, int? endPlacesBefore = null, bool isCell = false) =>
        SelectionHtml(PartOfTable(block, offset, endBlock, endOffset, isCell), block, offset, endBlock, endOffset, placesBefore, endPlacesBefore);

    private string SelectionHtml(TablePart part, int block, int offset, int endBlock, int endOffset, int? placesBefore, int? endPlacesBefore)
    {
        const int BlocksPerRead = 64;
        if (block < 0) { block = 0; offset = 0; }
        if (block == endBlock && (offset > endOffset || offset == endOffset && (endPlacesBefore ?? 0) <= (placesBefore ?? 0))) return "";
        DocxClipboardHtml html;
        lock (_readLock) html = ClipboardHtmlLocked(_parts.HyperlinkTargets);
        if (part.Cells is var (copied, cells))
            lock (_readLock) { html.AddCells(copied, cells); return html.ToString(); }
        if (part.Paragraph is var (inTable, paragraph, fromHere, toHere))
            lock (_readLock)
            {
                html.AddLetters(inTable.XmlOf(paragraph), fromHere, toHere, placesBefore, endPlacesBefore, new DocxTableCellConditions(inTable, paragraph.Cell.Row.Table, _styles).StyleId);
                return html.ToString();
            }
        for (int first = block; ; first += BlocksPerRead)
        {
            lock (_readLock)
            {
                ThrowIfSavedOver();
                if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                    throw new WordDocumentSourceChangedException(FilePath);
                try
                {
                    int last = Math.Min(endBlock, BlockCount - 1);
                    if (first > last) break;
                    int count = _live is not null ? last - first + 1 : Math.Min(BlocksPerRead, last - first + 1);
                    (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) = _blockReader.ReadBlockBytes(first, count);
                    foreach ((int current, int start, int length) in blocks)
                    {
                        string xml = WithShownFieldsLocked(current, Encoding.UTF8.GetString(bytes, start, length));
                        int from = current == block ? Math.Max(0, offset) : 0;
                        int to = current == endBlock ? Math.Max(from, endOffset) : int.MaxValue;
                        int? places = current == block ? placesBefore : null, endPlaces = current == endBlock ? endPlacesBefore : null;
                        try
                        {
                            // a table all of which is selected with what is beside it is copied as one; cells of it are no rectangle, and come as their text
                            if (!IsTableXml(xml)) { if (block == endBlock) html.AddLetters(xml, from, to, places, endPlaces); else html.AddParagraph(xml, from, to, places, endPlaces); }
                            else if (from == 0 && (places ?? 0) == 0 && DocxTableText.Read(xml) is var table && to >= table.Text.Length) html.AddTable(table);
                            else html.AddPlainParagraphs(TableLines(xml, from, to, places, endPlaces));
                        }
                        catch (DocxEditRefusedException) when (block != endBlock || IsTableXml(xml)) { html.AddPlainParagraphs(DocxParagraphFormatter.PlainParagraphs(xml)); }
                    }
                    if (first + count > last) break;
                }
                finally { _releasableFile?.Release(); }
            }
        }
        return html.ToString();
    }

    private DocxClipboardHtml ClipboardHtmlLocked(IReadOnlyDictionary<string, string> linkTargets) =>
        new(_styles.HeadingLevelOf, CopiedListOfLocked, styleId => _styles.ResolveParagraphStyle(styleId).IsRightToLeft, _styles.ParagraphStyleIdByName("Title"), _styles.ParagraphStyleIdByName("Subtitle"), _styles, linkTargets);

    /// <summary>
    /// A selection in the note <paramref name="ordinal"/> of block <paramref name="blockIndex"/> for the clipboard, as <see cref="SelectionText"/> and <see cref="SelectionHtml"/> give one of the body; refused when
    /// the reference names another note than <paramref name="expected"/> by now.
    /// </summary>
    public (string Text, string Html) NoteSelection(int blockIndex, int ordinal, (WordDocumentNoteKind Kind, int NoteId) expected, DocxStorySelection selection)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
                DocxNoteReference reference = NoteReferenceLocked(blockIndex, ordinal);
                if (expected != (reference.Kind, reference.NoteId)) throw new DocxEditRefusedException("The note moved since it was opened: nothing is copied from there.");
                string xml = NoteXmlLocked(reference) ?? throw new DocxEditRefusedException("The note is not in the document.");
                return StorySelectionLocked(xml, selection, reference.Kind == WordDocumentNoteKind.Footnote ? _parts.FootnoteHyperlinkTargets : _parts.EndnoteHyperlinkTargets);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The same in the header or footer part <paramref name="partName"/>.</summary>
    public (string Text, string Html) HeaderFooterSelection(string partName, DocxStorySelection selection)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try { return StorySelectionLocked(HeaderFooterTextLocked(partName), selection, HyperlinkTargetsOfLocked(partName)); }
            finally { _releasableFile?.Release(); }
        }
    }

    private (string Text, string Html) StorySelectionLocked(string storyXml, DocxStorySelection selection, IReadOnlyDictionary<string, string> linkTargets)
    {
        List<(int start, int end)> spans = DocxNoteEditor.ParagraphSpans(storyXml);
        int first = selection.Paragraph, last = Math.Min(selection.EndParagraph, spans.Count - 1);
        if (first < 0 || first > last) return ("", "");
        DocxClipboardHtml html = ClipboardHtmlLocked(linkTargets);
        var lines = new List<string>();
        for (int i = first; i <= last; i++)
        {
            string xml = DocxNoteFields.WithShown(storyXml.Substring(spans[i].start, spans[i].end - spans[i].start), isTable: false,
                () => selection.ShownFields is { } shown && i - first < shown.Count ? shown[i - first] : []);
            int from = i == first ? selection.Offset : 0, to = i == selection.EndParagraph ? selection.EndOffset : int.MaxValue;
            int? places = i == first ? selection.PlacesBefore : null, endPlaces = i == selection.EndParagraph ? selection.EndPlacesBefore : null;
            try
            {
                lines.Add(DocxParagraphFormatter.RangeText(xml, from, to, places, endPlaces));
                if (first == selection.EndParagraph) html.AddLetters(xml, from, to, places, endPlaces); else html.AddParagraph(xml, from, to, places, endPlaces);
            }
            catch (DocxEditRefusedException) when (first != selection.EndParagraph)
            {
                List<string> plain = DocxParagraphFormatter.PlainParagraphs(xml);
                if (lines.Count > i - first) lines.RemoveAt(lines.Count - 1);
                lines.Add(string.Join("\n", plain));
                html.AddPlainParagraphs(plain);
            }
        }
        return (string.Join("\n", lines).TrimEnd('\n'), html.ToString());
    }

    /// <summary>A paragraph's list from its direct w:numPr (numId / ilvl, -1 when not set) and its style's: whether a list item, a bullet one, at which level.</summary>
    private (bool IsList, bool IsBullet, int NumId, int Level) ListOfLocked(string? styleId, int numId, int level)
    {
        (int styleNumId, int styleLevel) = styleId is null ? (-1, -1) : _styles.NumberingOf(styleId);
        if (numId < 0) numId = styleNumId;
        if (level < 0) level = styleLevel < 0 ? 0 : styleLevel;
        if (numId <= 0) return (false, false, 0, 0);
        DocxNumberingDefinitions numbering = _parts.Numbering;
        if (numbering.AbstractIdOf(numId) is not { } abstractId) return (false, false, 0, 0);
        bool bullet = numbering.LevelOf(numId, abstractId, Math.Min(Math.Max(level, 0), 8)) is { Format: "bullet" or "none" };
        return (true, bullet, numId, level);
    }

    /// <summary>As <see cref="ListOfLocked"/>, with the w:pPr the list's level gives its items.</summary>
    private (bool IsList, bool IsBullet, int NumId, int Level, XElement? LevelProperties) CopiedListOfLocked(string? styleId, int numId, int level)
    {
        (bool isList, bool isBullet, int listNumId, int listLevel) = ListOfLocked(styleId, numId, level);
        return (isList, isBullet, listNumId, listLevel, isList && _parts.Numbering.AbstractIdOf(listNumId) is { } abstractId
            ? _parts.Numbering.LevelOf(listNumId, abstractId, Math.Min(Math.Max(listLevel, 0), 8))?.ParagraphProperties : null);
    }

    /// <summary>
    /// Find (find / replace): up to <paramref name="maxBlocks"/> blocks from <paramref name="fromBlock"/> searched for
    /// <paramref name="search"/> in each PARAGRAPH's text as the edit offsets count it (<see cref="ParagraphText"/>), so a
    /// match is exactly what a replace changes. Tables and blocks the editor does not model are not searched (they are not
    /// replaced either). Read in batches, one lock and one read each: only hit block numbers and counts come back.
    /// </summary>
    public DocxFindStep FindInParagraphs(int fromBlock, int maxBlocks, DocxParagraphSearch search)
    {
        const int BlocksPerRead = 64;
        var hits = new List<int>();
        var counts = new List<int>();
        int from = Math.Max(0, fromBlock), end;
        lock (_readLock) end = Math.Min(BlockCount, from + Math.Max(0, maxBlocks));
        for (int first = from; first < end; first += BlocksPerRead)
        {
            lock (_readLock)
            {
                ThrowIfSavedOver();
                if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                    throw new WordDocumentSourceChangedException(FilePath);
                try
                {
                    int count = Math.Min(BlocksPerRead, Math.Min(end, BlockCount) - first);
                    if (count <= 0) break;
                    (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) = _blockReader.ReadBlockBytes(first, count);
                    foreach ((int block, int start, int length) in blocks)
                    {
                        if (_blocks.BlockKindOf(block) != WordDocumentBlockKind.Paragraph) continue;
                        int found = search.SpansIn(Encoding.UTF8.GetString(bytes, start, length)).Count;
                        if (found == 0) continue;
                        hits.Add(block);
                        counts.Add(found);
                    }
                }
                finally { _releasableFile?.Release(); }
            }
        }
        bool reachedEnd;
        lock (_readLock) reachedEnd = end >= BlockCount;
        return new DocxFindStep(hits.ToArray(), counts.ToArray(), reachedEnd ? -1 : end, reachedEnd);
    }

    /// <summary>
    /// The matches of <paramref name="search"/> in each of <paramref name="blocks"/> (the blocks a page shows: the caller keeps
    /// the list short), each with the paragraph's text they are places in; a block that is no paragraph, or is past the end, has none.
    /// </summary>
    public DocxFoundPlaces[] FindPlacesInParagraphs(IReadOnlyList<int> blocks, DocxParagraphSearch search)
    {
        var found = new DocxFoundPlaces[blocks.Count];
        for (int i = 0; i < found.Length; i++)
        {
            lock (_readLock)
            {
                ThrowIfSavedOver();
                if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                    throw new WordDocumentSourceChangedException(FilePath);
                try
                {
                    int block = blocks[i];
                    found[i] = new DocxFoundPlaces("", []);
                    if (block < 0 || block >= BlockCount || _blocks.BlockKindOf(block) != WordDocumentBlockKind.Paragraph) continue;
                    List<WordSearchSpan> spans = search.SpansIn(CurrentBlockXmlLocked(block), out string text);
                    found[i] = new DocxFoundPlaces(text, spans);
                }
                finally { _releasableFile?.Release(); }
            }
        }
        return found;
    }

    /// <summary>The text of each addressable run of paragraph <paramref name="blockIndex"/> (see <see cref="DocxRunEditor"/>).</summary>
    public IReadOnlyList<string> RunTexts(int blockIndex) => DocxRunEditor.RunTexts(BlockXml(blockIndex));

    /// <summary>
    /// Applies <paramref name="edit"/> to paragraph <paramref name="blockIndex"/>. Throws
    /// <see cref="DocxEditRefusedException"/> for a place the editor does not model yet; nothing changes then.
    /// </summary>
    public void ApplyEdit(int blockIndex, DocxRunEdit edit)
    {
        EndHeldFinds();
        lock (_readLock)
        {
            ThrowIfSavedOver();
            ThrowIfBigBodyChangedOutside();
            try
            {
                ThrowIfJournalWaiting();
                try { ApplyEditLocked(blockIndex, edit); }
                catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(blockIndex); }
                JournalOrTakeBack(new DocxEditJournalEdit(blockIndex, edit), TakeBackLastLocked);
            }
            finally
            {
                _checkedDelete = null;
                _releasableFile?.Release();
            }
        }
    }

    /// <summary>The document's default paragraph style id (w:default="1"), null when it has none: a style a host adds is based on it.</summary>
    public string? DefaultParagraphStyleId => _styles.DefaultParagraphStyleId;

    /// <summary>
    /// Splits or joins paragraphs (Enter, Backspace at a paragraph's start): see <see cref="DocxParagraphEditor"/>. Small
    /// documents only (<see cref="EditsParagraphs"/>). The block count changes: the host lays the document out again from
    /// <see cref="BlockCount"/>. A split puts the new paragraph at <paramref name="blockIndex"/> + 1. An edit that changes
    /// nothing (a format the text already has) makes no undo step and no journal record.
    /// </summary>
    public DocxEditOutcome ApplyParagraphEdit(int blockIndex, DocxParagraphEdit edit)
    {
        EndHeldFinds();
        lock (_readLock)
        {
            ThrowIfSavedOver();
            ThrowIfBigBodyChangedOutside();
            try
            {
                ThrowIfJournalWaiting();
                StartStages();
                DocxEditOutcome outcome;
                int countBefore = _blocks.BlockCount;
                long? stepBefore = _live?.NextUndo?.Id;
                _told = [];
                edit = TypedOnLocked(blockIndex, edit);
                // a place past a paragraph: told with its block (a range's paragraphs and ReplaceParagraphsLocked tell their own)
                try { outcome = ApplyNamedEditLocked(blockIndex, edit); }
                catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(blockIndex + exception.Paragraph); }
                Stage("edit");
                outcome = outcome with { Told = ToldByEditLocked(outcome, blockIndex, countBefore, stepBefore) };
                Stage("told");
                if (outcome.Changed) JournalOrTakeBack(new DocxEditJournalParagraph(outcome.JournalBlock ?? blockIndex, outcome.JournalAs ?? edit), TakeBackLastLocked);
                TypedLocked(outcome.Changed);
                Stage("journal");
                LastEditStages = _stages.ToString();
                return outcome;
            }
            finally
            {
                _told = null;
                _checkedDelete = null;
                _releasableFile?.Release();
            }
        }
    }

    /// <summary>
    /// [<paramref name="offset"/> of <paramref name="blockIndex"/>, <paramref name="endOffset"/> of <paramref name="endBlock"/>) becomes
    /// <paramref name="lines"/>, one paragraph each, in one splice; with <paramref name="pastedParagraphs"/> (rich paste) their runs'
    /// formatting and styles are applied to the new paragraphs before the splice (still one change).
    /// </summary>
    private DocxEditOutcome ReplaceRangeLocked(DocxLiveBody live, int blockIndex, int offset, int endBlock, int endOffset, string[] lines, DocxPastedParagraph[]? pastedParagraphs, DocxRangePlaces places = default, int typedBefore = 0, bool pointIsStart = false, BlockPaste? blocks = null)
    {
        if (blockIndex == endBlock && IsTableLocked(blockIndex))
        {
            (TableRowsRead read, string edited, int caret, DocxTableText? after, (int From, int To)? place) = RangeInTableReplacedLocked(live, blockIndex, offset, endOffset, lines, pastedParagraphs, places, typedBefore, pointIsStart, blocks);
            Stage("range");
            bool changed = PutRowsLocked(live, blockIndex, read, edited);
            // (in one paragraph, lines alone put in: the edit itself says what it did)
            bool isPlain = blocks is null && place is var (from, to) && read.Table.ParagraphAt(from) == read.Table.ParagraphAt(Math.Min(to, read.Table.Text.Length));
            DocxCellsTextChange[]? changes = place is var (first, last) ? isPlain ? null : TextChangesOf(read.Table, DocxTableText.Read(edited), read.TextStart, first, last, places) : TextChangesOf(read, after!);
            return caret < 0 ? new DocxEditOutcome(changed) { TextChanges = changes } : CellsOutcome(changed, blockIndex, caret, changes);
        }
        bool deletes = pastedParagraphs is null && blocks is null && lines.Length == 1 && lines[0].Length == 0;
        List<ReplacedPart> parts = _checkedDelete is { } made && deletes && typedBefore == 0 && made.Range == (live, live.Tree.Version, blockIndex, offset, endBlock, endOffset, places)
            ? made.Parts : RangeReplacedLocked(live, blockIndex, offset, endBlock, endOffset, lines, pastedParagraphs, places, typedBefore, blocks);
        // the new paragraphs go into buffers a chunk at a time (a 10 MB paste is never joined into one string);
        // each is one block, as the editor made it
        DocxPieceRunBuilder pasted = live.NewRunBuilder();
        bool firstPart = true;
        foreach ((string xml, bool isBlock, TableRowsRead? rows) in parts)
        {
            if (rows is not null)
            {
                AddRowsLocked(live, pasted, rows, xml);
                firstPart = false;
                continue;
            }
            string part = firstPart ? DocxLiveBody.TrimLeadingBodyWhitespace(xml) : xml;
            if (part.Length == 0) continue;
            firstPart = false;
            byte[] bytes = Encoding.UTF8.GetBytes(part);
            // (what cannot stand in a paragraph is body-level markup, possibly several blocks: their starts found as the index pass does)
            pasted.Add(bytes, isBlock ? OneBlock : BlockStartsOfInserted(bytes));
        }
        SpliceRunLocked(live, blockIndex, endBlock, pasted);
        // the rows of the table the range starts in, where the caret is left, go on being known: a key there next reads its row
        if (parts[0].Rows is { } start && start.Rows.Block == blockIndex)
        {
            string edited = start.Head + start.Open + parts[0].Xml;
            int open = Encoding.UTF8.GetByteCount(start.Open);
            DocxTableRowIndex.Row[] rowsNow = DocxTableRowIndex.RowsOf(DocxTableText.Read(edited, keepsCodes: true), open);
            DocxBodyBlockScanner old = ScanRowsLocked(start.Rows, start.First, start.Last, start.Bytes), now = ScanTableLocked(Encoding.UTF8.GetBytes(edited));
            bool areScanned = DocxTableRowIndex.TakeScanned(rowsNow, now, start.Rows.HeadBytes, open);
            start.Rows.Replace(start.First, start.Last - start.First + 1, rowsNow, now.BlockTextLengths[0] - old.BlockTextLengths[0], areScanned);
            HoldTableRowsLocked(start.Rows);
        }
        return new DocxEditOutcome(true);
    }

    /// <summary>
    /// A part of what a range becomes: a block, or markup between blocks. <paramref name="Rows"/>: a table the range starts or ends in, of which only these rows were read:
    /// the XML is what they become, the rest of the table stays the bytes it is.
    /// </summary>
    private readonly record struct ReplacedPart(string Xml, bool IsBlock, TableRowsRead? Rows = null);

    /// <summary>The rows of a table read, as <paramref name="edited"/> (a table of theirs alone) has them: a part of the range's replacement.</summary>
    private static ReplacedPart RowsPart(TableRowsRead read, string edited) => KeepsHead(read, edited)
        ? new ReplacedPart(edited.Substring(read.RowsStart, edited.Length - read.RowsStart - EndOfRows(read.Rows, read.Last).Length), true, read)
        : throw new InvalidOperationException("Deleting text changed a table's columns.");

    /// <summary>A table whose rows <paramref name="read"/> become <paramref name="edited"/>, by reference but for them (VS Code pieceTreeBase.ts delete: the pieces beside the range stay).</summary>
    private void AddRowsLocked(DocxLiveBody live, DocxPieceRunBuilder builder, TableRowsRead read, string edited)
    {
        long start = _blocks.BlockStartOffset(read.Rows.Block), end = _blocks.BlockEndOffset(read.Rows.Block), from = start + read.Rows.StartOf(read.First), to = from + read.Bytes.Length;
        HoldRowsLocked(live, read.Rows.Block, start, read.Rows, read.First, read.Last, read.Bytes);
        byte[] bytes = Encoding.UTF8.GetBytes(edited);
        builder.AddExisting(start, from);
        builder.AddRaw(bytes, [], to == end ? [bytes.Length] : []);
        builder.AddExisting(to, end);
    }

    /// <summary>
    /// What <see cref="CheckDelete"/> made, for the delete that follows it (the text around the range: a paragraph or two, the tables at its ends), good for this range of
    /// this body as it stands (its version). Let go of by the next edit, whichever it is, an undo, a redo and a save.
    /// </summary>
    private ((DocxLiveBody Live, long Version, int Block, int Offset, int EndBlock, int EndOffset, DocxRangePlaces Places) Range, List<ReplacedPart> Parts)? _checkedDelete;

    /// <summary>For tests: whether what a check made is still held.</summary>
    internal bool HoldsCheckedDeleteForTest => _checkedDelete is not null;

    /// <summary>What <see cref="ReplaceRangeLocked"/> puts in the place of a range not inside one table, in order: blocks, and markup that lay between them. Throws what the edit is refused for, changes nothing.</summary>
    private List<ReplacedPart> RangeReplacedLocked(DocxLiveBody live, int blockIndex, int offset, int endBlock, int endOffset, string[] lines, DocxPastedParagraph[]? pastedParagraphs, DocxRangePlaces places = default, int typedBefore = 0, BlockPaste? blocks = null)
    {
        if (endBlock < blockIndex) throw new ArgumentException("The range ends before it starts.", nameof(endBlock));
        ThrowUnlessParagraphOrTable(endBlock);
        bool fromStart = offset == DocxParagraphReplaceRange.DocumentEdge, toEnd = endOffset == DocxParagraphReplaceRange.DocumentEdge;
        if (fromStart) offset = 0;
        if (toEnd) endOffset = IsTableLocked(endBlock) ? Math.Max(0, (int)TableRowsLocked(live, endBlock, isScanned: false).TextTotal - 1) : TextOfBlock(CurrentBlockXmlLocked(endBlock)).Length;
        // Tables in the range (Word): one the range covers whole goes with the text around it; one the range starts or ends in keeps
        // its cells, the covered text in them deleted - the new text then goes into the first of those cells.
        ReplacedPart? startTable = null, endTable = null;
        int firstBlock = blockIndex, lastBlock = endBlock;
        if (IsTableLocked(blockIndex) && offset > 0)
        {
            // (its rows from there on alone)
            TableRowsRead read = RowsOfRangeLocked(live, blockIndex, offset, int.MaxValue, keepsCodes: false, isScanned: false) ?? throw new DocxEditRefusedException("The table has no text to edit.");
            startTable = RowsPart(read, blocks is not null ? ReplacedInTableLocked(read.Table, offset - read.TextStart, read.Table.Text.Length, blocks, runsIn: false, runsOut: true, new DocxRangePlaces(places.Start, null))
                : ReplacedInTableLocked(read.Table, offset - read.TextStart, read.Table.Text.Length, lines, pastedParagraphs, runsIn: false, runsOut: true, new DocxRangePlaces(places.Start, null), typedBefore));
            if (blocks is not null) blocks.CaretInTable += read.TextStart;
            (lines, pastedParagraphs, typedBefore, blocks) = ([""], null, 0, null);
            firstBlock++;
        }
        if (IsTableLocked(endBlock))
        {
            if (endOffset < TableRowsLocked(live, endBlock, isScanned: false).TextTotal - 1)
            {
                TableRowsRead read = RowsOfRangeLocked(live, endBlock, 0, endOffset, keepsCodes: false, isScanned: false)!;
                endTable = RowsPart(read, DocxTableEditor.ReplaceRange(read.Table.Xml, -read.TextStart, endOffset - read.TextStart, [""], runsIn: true, places: new DocxRangePlaces(null, places.End)));
                lastBlock--;
            }
        }
        // the range's first and last paragraph are edited; of the blocks between them only what stays is looked for
        int firstParagraph = firstBlock, lastParagraph = lastBlock;
        while (firstParagraph <= lastBlock && _blocks.BlockKindOf(firstParagraph) != WordDocumentBlockKind.Paragraph) firstParagraph++;
        while (lastParagraph > firstParagraph && _blocks.BlockKindOf(lastParagraph) != WordDocumentBlockKind.Paragraph) lastParagraph--;
        var paragraphs = new List<string>(2);
        var paragraphBlocks = new List<int>(2);
        var rest = new StringBuilder();
        DocxTakenOutParagraphs ahead = new(), between = new(), behind = new();
        for (int block = firstBlock; block < firstParagraph; block++) TakeOutBlockLocked(live, block, ahead, rest);
        if (firstParagraph <= lastBlock)
        {
            // the live body holds every block as it stands: its bytes, not a read through the block reader
            paragraphs.Add(LiveBlockLocked(live, firstParagraph));
            paragraphBlocks.Add(firstParagraph);
            if (lastParagraph > firstParagraph)
            {
                TakeOutBlocksLocked(live, firstParagraph + 1, lastParagraph - 1, between, rest);
                paragraphs.Add(LiveBlockLocked(live, lastParagraph));
                paragraphBlocks.Add(lastParagraph);
            }
            for (int block = lastParagraph + 1; block <= lastBlock; block++) TakeOutBlockLocked(live, block, behind, rest);
        }
        // no paragraph in the range (tables only): an empty one stays, to write in and to keep tables apart
        if (paragraphs.Count == 0) { paragraphs.Add("<w:p><w:r></w:r></w:p>"); paragraphBlocks.Add(blockIndex); }
        bool runsIn = IsTableLocked(blockIndex), runsOut = IsTableLocked(endBlock);
        if (runsIn) offset = 0;
        if (runsOut) endOffset = DocxParagraphEditor.Text(paragraphs[paragraphs.Count - 1]).Length;
        DocxPastedBlocks? parts = null;
        if (blocks is not null)
        {
            string end = paragraphs[paragraphs.Count - 1];
            // what stands at the place without length and is not taken out (a picture) is after the caret, or before it
            int after = DocxRangeContent.PlaceCount(end, endOffset) - (places.End ?? (blockIndex == endBlock && offset == endOffset ? places.Start : null) ?? 0);
            parts = blocks.At(runsIn || DocxTableEditor.IsAtStart(paragraphs[0], offset, places.Start), after <= 0 && endTable is null && !runsOut && !toEnd && endOffset == DocxParagraphEditor.Text(end).Length && end.IndexOf("sectPr", StringComparison.Ordinal) < 0 && IsBeforeParagraphLocked(lastBlock));
            lines = parts.Lines;
        }
        // text over a range that begins at a paragraph's end: the look is that of the first character after it, in a paragraph that goes
        string? look = null;
        if (lastParagraph > firstParagraph + 1 && !runsIn && lines.Any(line => line.Length > 0) && offset == DocxParagraphEditor.Text(paragraphs[0]).Length)
            for (int block = firstParagraph + 1; block < lastParagraph && look is null; block++)
                if (_blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph) look = DocxParagraphEditor.LookOfRange([LiveBlockLocked(live, block)], 0, int.MaxValue);
        List<string> replacedParagraphs;
        try { replacedParagraphs = DocxParagraphEditor.ReplaceRange(paragraphs, between.WhatStays(), offset, endOffset, lines, runsIn || fromStart, runsOut || toEnd, pastedParagraphs is null && blocks is null ? WithNextStyleLocked : null, places,
            ahead.WhatStays(), behind.WhatStays(), look); }
        catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0 && exception.Paragraph < paragraphBlocks.Count)
        { throw exception.AtBlock(paragraphBlocks[exception.Paragraph]); }
        if (pastedParagraphs is not null) FormatPastedLocked(replacedParagraphs, offset, pastedParagraphs);
        if (blocks is not null) PutBlocksLocked(replacedParagraphs, offset, parts!, blocks, null, null, FollowsTableLocked(blockIndex), blockIndex);
        else DirectLinesLocked(replacedParagraphs, offset, lines, typedBefore);      // (after a pasted style: it may turn the paragraph)
        var replaced = new List<ReplacedPart>(replacedParagraphs.Count + 3);
        if (startTable is { } atStart) replaced.Add(atStart);       // one block, as a paragraph is
        foreach (string paragraph in replacedParagraphs) replaced.Add(new ReplacedPart(paragraph, true));
        if (rest.Length > 0) replaced.Add(new ReplacedPart(rest.ToString(), false));
        if (endTable is { } atEnd) replaced.Add(atEnd);
        Stage("range");
        return replaced;
    }

    private string LiveBlockLocked(DocxLiveBody live, int block)
    {
        long start = _blocks.BlockStartOffset(block);
        return live.ReadString(start, _blocks.BlockEndOffset(block) - start);
    }

    /// <summary>What stays of a block that goes whole: a table nothing, a paragraph what <paramref name="between"/> finds, body-level marks themselves, in their order; what is no mark, <paramref name="rest"/>, goes after the new paragraphs.</summary>
    private void TakeOutBlockLocked(DocxLiveBody live, int block, DocxTakenOutParagraphs between, StringBuilder rest)
    {
        WordDocumentBlockKind kind = _blocks.BlockKindOf(block);
        string xml = LiveBlockLocked(live, block);
        if (kind == WordDocumentBlockKind.Paragraph) { between.Add(xml); return; }
        // a table goes, and a content control over paragraphs (docedt.cxx DelFullPara takes its nodes like any others): the marks in it that have their other end outside stay
        if (kind == WordDocumentBlockKind.Table) { between.AddMarks(DocxRangeContent.MarksIn(xml, withOwnComments: false)); return; }
        if (kind == WordDocumentBlockKind.ContentControl)
        {
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
            if (tags.Any(tag => tag.LocalName == "sectPr")) throw new DocxEditRefusedException("Paragraphs that end a section are not joined yet (the section break would move).");
            if (!DocxLinks.HoldsWholeFields(xml, tags, 0, DocxEditXmlTags.CloseOf(tags, 0)))
                throw new DocxEditRefusedException("A content control holding one end of a field is not deleted: the field's other end would stay.", DocxEditRefusal.Field);
            between.AddMarks(DocxRangeContent.MarksIn(xml, withOwnComments: true));
            return;
        }
        if (kind != WordDocumentBlockKind.Other || DocxEditXmlTags.Read(xml).Any(tag => tag.LocalName is "p" or "t" or "tbl" or "drawing" or "pict" or "object"))
            throw new DocxEditRefusedException("Content that is not a paragraph lies in the range: it is not replaced.");
        between.AddMarks(DocxRangeContent.MarksBetween(xml, out string others));
        rest.Append(others);
    }

    /// <summary>
    /// The same of blocks <paramref name="first"/>..<paramref name="last"/>, their bytes gone through once, a window at a time: a paragraph of ordinary runs is
    /// passed as it stands there (<see cref="DocxTakenOutParagraphs.Pass"/>), the index asked only for a block that is something else.
    /// </summary>
    [System.Runtime.CompilerServices.MethodImpl(DocxTakenOutParagraphs.CompiledWhole)]
    private void TakeOutBlocksLocked(DocxLiveBody live, int first, int last, DocxTakenOutParagraphs between, StringBuilder rest)
    {
        if (last < first) return;
        long at = _blocks.BlockStartOffset(first), end = _blocks.BlockEndOffset(last);
        byte[] window = System.Buffers.ArrayPool<byte>.Shared.Rent((int)Math.Min(DeleteWindow, end - at));
        try
        {
            while (at < end)
            {
                int count = (int)Math.Min(window.Length, end - at), done = 0;
                live.Tree.Read(at, window.AsSpan(0, count));
                while (done < count)
                {
                    int open = window.AsSpan(done, count - done).IndexOf((byte)'<');
                    if (open < 0) { done = count; break; }
                    int length = between.Pass(window.AsSpan(done + open, count - done - open));
                    if (length > 0) { done += open + length; continue; }
                    // cut by the window's end: read again from here, once the window can hold more of it
                    if (length == DocxTakenOutParagraphs.IsCut && done > 0 && at + count < end) break;
                    int block = live.Tree.BlocksBefore(at + done + open + 1) - 1;
                    // (bytes after a block that start none, a comment say, are its own: they go with it)
                    int blockEnd = (int)Math.Min(int.MaxValue, _blocks.BlockEndOffset(block) - at);
                    if (_blocks.BlockStartOffset(block) == at + done + open)
                    {
                        // a table without marks leaves nothing: not read
                        ReadOnlySpan<byte> held = blockEnd <= count ? window.AsSpan(done + open, blockEnd - done - open) : default;
                        if (!held.StartsWith("<w:tbl"u8) || held.IndexOf(":bookmark"u8) >= 0 || held.IndexOf(":perm"u8) >= 0 || held.IndexOf("Range"u8) >= 0)
                            TakeOutBlockLocked(live, block, between, rest);
                    }
                    done = blockEnd;
                }
                at += done;
            }
        }
        finally { System.Buffers.ArrayPool<byte>.Shared.Return(window); }
    }

    /// <summary>How much of a deleted range is held at once.</summary>
    private const int DeleteWindow = 1 << 18;

    /// <summary>
    /// Throws what deleting [<paramref name="offset"/> of <paramref name="blockIndex"/>, <paramref name="endOffset"/> of <paramref name="endBlock"/>) would throw
    /// (<see cref="DocxParagraphReplaceRange"/>), and edits nothing: a cut asks before it writes the clipboard, and its delete then takes what was made here.
    /// </summary>
    public void CheckDelete(int blockIndex, int offset, int endBlock, int endOffset, int? placesBefore = null, int? endPlacesBefore = null)
    {
        var places = new DocxRangePlaces(placesBefore, endPlacesBefore);
        lock (_readLock)
        {
            ThrowIfSavedOver();
            ThrowIfBigBodyChangedOutside();
            try
            {
                ThrowIfJournalWaiting();
                ThrowUnlessParagraphOrTable(blockIndex);
                DocxLiveBody live = LiveForEditLocked();
                if (blockIndex == endBlock && IsTableLocked(blockIndex))
                {
                    RangeInTableReplacedLocked(live, blockIndex, offset, endOffset, [""], null, places);
                    _checkedDelete = null;
                    return;
                }
                List<ReplacedPart> parts = RangeReplacedLocked(live, blockIndex, offset, endBlock, endOffset, [""], null, places);
                // (a range in one block is deleted as text: nothing would take it)
                _checkedDelete = endBlock > blockIndex ? ((live, live.Tree.Version, blockIndex, offset, endBlock, endOffset, places), parts) : null;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private DocxLiveBody LiveForEditLocked() => LiveLocked() ?? throw new DocxEditRefusedException(_builder is not null ? "The document is still being indexed."
        : "This document's body cannot be edited by paragraphs (it is not a .docx body read through an index).", _builder is not null ? DocxEditRefusal.Indexing : DocxEditRefusal.Other);

    /// <summary>
    /// The rich paste's formatting over the paragraphs <see cref="DocxParagraphEditor.ReplaceRange"/> made: paragraph i holds pasted
    /// paragraph i's text (the first from <paramref name="offset"/>, the others from 0); each run with a format gets it over its text,
    /// and each pasted paragraph but the last its mark's style (see <see cref="DocxParagraphReplaceRangeFormatted"/>).
    /// </summary>
    private void FormatPastedLocked(List<string> paragraphs, int offset, DocxPastedParagraph[] pasted, DocxTableText.Table? table = null, DocxTableText? tableText = null)
    {
        ThrowIfNotPasted(pasted);
        FormatPastedParagraphsLocked(paragraphs, offset, pasted, new PastedAdditions(), table, tableText);
    }

    /// <summary>
    /// The letters a paragraph has from its styles alone, the table's too that it goes into; null: not known from them (a character style in it, a table style that gives some cells other
    /// letters than the rest): a paste says all of its look there.
    /// </summary>
    private WordRunFormatting? LettersOfPlaceLocked(string xml, PastedAdditions added, DocxTableText.Table? table, DocxTableText? tableText)
    {
        if (xml.IndexOf("rStyle", StringComparison.Ordinal) >= 0) return null;
        string? tableStyle = table is null ? null : new DocxTableCellConditions(tableText!, table, _styles).StyleId;
        string prefix = DocxParagraphPropertyXml.PrefixOf(xml), style = DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(xml, "pStyle"), prefix + "val") ?? "";
        if (!added.Letters.TryGetValue((tableStyle, style), out WordRunFormatting? letters))
            added.Letters[(tableStyle, style)] = letters = tableStyle is not null && _styles.ChainOf(tableStyle).Any(one => one.Style.Elements(DocxStyleCascade.W + "tblStylePr").Any(part => part.Element(DocxStyleCascade.W + "rPr") is not null))
                ? null : _styles.ResolveParagraph(style.Length == 0 ? null : style, null, tableStyle).RunFormatting;
        return letters;
    }

    /// <summary>
    /// A pasted run's format without what the paragraph's style gives it there anyway: Word writes none of it then (scripts/word-pasted-same-look-probe.ps1, run), so the letters go on following the style.
    /// Only for a format that takes the run's own first (<see cref="DocxRunFormat.Clear"/>): else what stood there would show.
    /// </summary>
    private static DocxRunFormat WithoutThePlaces(DocxRunFormat format, WordRunFormatting place)
    {
        if (!format.Clear) return format;
        const string WordsFont = "Times New Roman";      // where neither the styles nor the document's defaults name one, and 10 pt (Word, run)
        static int SizeOf(int halfPoints) => halfPoints > 0 ? halfPoints : 20;
        bool? Toggle(bool? given, WordToggleProperty property) => given == place.Toggles.IsOn(property) ? null : given;
        int? Size(int? given, int ofPlace) => given == SizeOf(ofPlace) ? null : given;
        string? Font(string? given, string? ofPlace) => string.Equals(given, ofPlace ?? WordsFont, StringComparison.OrdinalIgnoreCase) ? null : given;
        DocxRunFormat apart = format.SetsApart ? format
            : format with { SetsApart = true, BidiBold = format.Bold, BidiItalic = format.Italic, BidiFontSizeHalfPoints = format.FontSizeHalfPoints, BidiFontName = format.FontName };
        DocxRunFormat left = apart with
        {
            Bold = Toggle(apart.Bold, WordToggleProperty.Bold), BidiBold = Toggle(apart.BidiBold, WordToggleProperty.BoldComplexScript),
            Italic = Toggle(apart.Italic, WordToggleProperty.Italic), BidiItalic = Toggle(apart.BidiItalic, WordToggleProperty.ItalicComplexScript),
            FontSizeHalfPoints = Size(apart.FontSizeHalfPoints, place.FontSizeHalfPoints), BidiFontSizeHalfPoints = Size(apart.BidiFontSizeHalfPoints, place.ComplexScriptFontSizeHalfPoints),
            FontName = Font(apart.FontName, place.FontName), BidiFontName = Font(apart.BidiFontName, place.ComplexScriptFontName),
            Underline = format.Underline == place.IsUnderlined ? null : format.Underline,
            Color = string.Equals(format.Color, place.ColorHex ?? "auto", StringComparison.OrdinalIgnoreCase) ? null : format.Color,
        };
        // both sets the same: said once, as it came
        bool isOnce = !format.SetsApart && left.Bold == left.BidiBold && left.Italic == left.BidiItalic && left.FontSizeHalfPoints == left.BidiFontSizeHalfPoints && left.FontName == left.BidiFontName;
        return isOnce ? left with { SetsApart = false, BidiBold = null, BidiItalic = null, BidiFontSizeHalfPoints = null, BidiFontName = null } : left;
    }

    /// <summary>What one paste adds to the document, wherever its text goes: its lists by kind and its styles by name.</summary>
    private sealed class PastedAdditions
    {
        public readonly Dictionary<string, int> Lists = new(StringComparer.Ordinal);
        public readonly Dictionary<string, string?> StyleIds = new(StringComparer.Ordinal);
        /// <summary>What <see cref="LettersOfPlaceLocked"/> found, by the table's style and the paragraph's.</summary>
        public readonly Dictionary<(string? Table, string Paragraph), WordRunFormatting?> Letters = [];
    }

    /// <summary>Every format is checked before anything changes: a bad one refuses the whole paste.</summary>
    private static void ThrowIfNotPasted(IEnumerable<DocxPastedParagraph> pasted)
    {
        var checkedFormats = new HashSet<DocxRunFormat>();
        foreach (DocxPastedParagraph paragraph in pasted)
        {
            foreach (DocxPastedRun run in paragraph.Runs)
                if (run.Format is { } format && checkedFormats.Add(format)) format.Validate();
            if (paragraph.ListKind is not (null or "bullet" or "number"))
                throw new ArgumentException($"List kind \"{paragraph.ListKind}\" is not \"bullet\" or \"number\".");
        }
    }

    private void FormatPastedParagraphsLocked(List<string> paragraphs, int offset, DocxPastedParagraph[] pasted, PastedAdditions added, DocxTableText.Table? table = null, DocxTableText? tableText = null)
    {
        (Dictionary<string, int> pasteLists, Dictionary<string, string?> styleIds) = (added.Lists, added.StyleIds);
        var shapes = new DocxPastedParagraphShapes();
        for (int i = 0; i < pasted.Length && i < paragraphs.Count; i++)
        {
            DocxPastedParagraph paragraph = pasted[i];
            string xml = paragraphs[i];
            // a paragraph of its own between the first and the last holds only pasted text: formatted once per shape
            if (i > 0 && i < pasted.Length - 1 && i < paragraphs.Count - 1 && !FormatsPastedParagraphsAloneForTest)
            {
                string? middleStyle = paragraph.StyleName is { } name ? PastedStyleIdLocked(name, pasted, i, styleIds) : null;
                int? numId = paragraph.ListKind is { } kind ? PastedListNumIdLocked(kind, pasteLists) : null;
                string extra = $"{(paragraph.StyleName is null ? "" : "s" + middleStyle)}\0{numId}\0{paragraph.ListLevel}";
                paragraphs[i] = shapes.Apply(xml, paragraph.Runs, extra, (held, runs) =>
                {
                    if (paragraph.StyleName is not null) held = DocxParagraphFormatter.SetStyle(held, middleStyle);
                    if (numId is { } list) held = DocxParagraphFormatter.SetNumbering(held, list, paragraph.ListLevel);
                    else if (paragraph.StyleName is not null) held = DocxParagraphFormatter.RemoveNumbering(held);
                    return WithPastedRuns(held, 0, runs, LettersOfPlaceLocked(held, added, table, tableText));
                });
                continue;
            }
            // the last paragraph's mark is the destination's, so its style too - unless it holds only pasted text: one title pasted
            // into an empty paragraph is that title (plain text leaves the paragraph's style alone)
            if (paragraph.StyleName is { } styleName
                && (i < pasted.Length - 1 || (paragraph.Text.Length > 0 && !string.Equals(styleName, "Normal", StringComparison.OrdinalIgnoreCase)
                                              && DocxParagraphEditor.Text(xml).Length == paragraph.Text.Length)))
                xml = DocxParagraphFormatter.SetStyle(xml, PastedStyleIdLocked(styleName, pasted, i, styleIds));
            // a list item's numbering is the paragraph's, as its style: every pasted paragraph but the last, and the last too when
            // its paragraph holds only pasted text (no destination text joins it)
            if (paragraph.ListKind is { } listKind
                && (i < pasted.Length - 1 || (i > 0 && DocxParagraphEditor.Text(xml).Length == paragraph.Text.Length)))
                xml = DocxParagraphFormatter.SetNumbering(xml, PastedListNumIdLocked(listKind, pasteLists), paragraph.ListLevel);
            // Keep Source Formatting: a pasted paragraph with its own mark (all but the last) takes the source paragraph's
            // properties, so a destination list item's numbering (which the split copied to it) does not stay on a pasted non-list
            // paragraph - Word: the paragraph mark holds the paragraph's formatting, and the pasted mark is the source's
            else if (paragraph.ListKind is null && paragraph.StyleName is not null && i < pasted.Length - 1)
                xml = DocxParagraphFormatter.RemoveNumbering(xml);
            paragraphs[i] = WithPastedRuns(xml, i == 0 ? offset : 0, paragraph.Runs, LettersOfPlaceLocked(xml, added, table, tableText));
        }
    }

    /// <summary>For tests: every pasted paragraph formatted on its own (no shapes), to compare the two.</summary>
    internal static bool FormatsPastedParagraphsAloneForTest { get; set; }

    /// <summary>The paragraph with each run's format over its text, the first run's text starting at <paramref name="at"/>. <paramref name="place"/>: the letters its styles give it, null when not known.</summary>
    private static string WithPastedRuns(string xml, int at, DocxPastedRun[] runs, WordRunFormatting? place)
    {
        foreach (DocxPastedRun run in runs)
        {
            if (run.Format is { } format && run.Text.Length > 0)
                xml = DocxParagraphFormatter.FormatTyped(xml, at, at + run.Text.Length, new(place is null ? format : WithoutThePlaces(format, place)));
            at += run.Text.Length;
        }
        return xml;
    }

    /// <summary>
    /// The id of the style pasted paragraph <paramref name="i"/> names; one the document lacks is added (its definition kept on the
    /// paragraph with the id it got, for the journal). Null: the default style, or one that cannot be added.
    /// </summary>
    private string? PastedStyleIdLocked(string styleName, DocxPastedParagraph[] pasted, int i, Dictionary<string, string?> styleIds)
    {
        // a document has many styles, a paste few: each name looked up once (one that could not be added: again when a definition comes)
        if (styleIds.TryGetValue(styleName, out string? known) && (known is not null || pasted[i].StyleDefinition is null)) return known;
        string? styleId = null;
        XElement? added = null;
        try { (styleId, added) = ResolveParagraphStyleLocked(styleName, pasted[i].StyleDefinition, freeId: true); }
        catch (DocxEditRefusedException exception) when (exception.Reason == DocxEditRefusal.Style) { }       // a style that cannot be added: the text comes in the default one
        if (added is not null)
        {
            _styles.AddStyle(added);
            _addedStyles.Add(added);
            pasted[i] = pasted[i] with { StyleDefinition = DocxStyleCascade.TextOf(added) };
        }
        return styleIds[styleName] = styleId;
    }

    /// <summary>
    /// The document's id for a pasted table's style: its own of that name, else the one the paste brings (<see cref="DocxPastedTable.Styles"/>), with those under it that it lacks, else
    /// Word's own. Null: the table comes without a style.
    /// </summary>
    private string? PastedTableStyleLocked(string name, string[]? brought)
    {
        if (_styles.StyleIdByName(name, "table") is { } held) return held;
        if (brought is not { Length: > 0 and <= 100 } || _parts.PartNames.Styles is not { } part || !_parts.HasPart(part)) return BuiltInStyleLocked(name, "table");
        XNamespace w = DocxStyleCascade.W;
        var ids = new Dictionary<string, string>(StringComparer.Ordinal);       // the copy's id -> the document's
        foreach (XElement style in brought.Select(DocxPastedProperties.Style).OfType<string>().Select(XElement.Parse))
        {
            string own = (string)style.Attribute(w + "styleId")!, named = (string)style.Element(w + "name")!.Attribute(w + "val")!;
            if (_styles.StyleIdByName(named, "table") is { } known) { ids[own] = known; continue; }
            string id = ids[own] = FreeStyleIdLocked(own);
            style.SetAttributeValue(w + "styleId", id);
            if (style.Element(w + "basedOn") is { } basedOn)
            {
                if (ids.TryGetValue((string)basedOn.Attribute(w + "val")!, out string? under) && under != id) basedOn.SetAttributeValue(w + "val", under);
                else basedOn.Remove();
            }
            _styles.AddStyle(style);
            _addedStyles.Add(style);
        }
        return _styles.StyleIdByName(name, "table") ?? BuiltInStyleLocked(name, "table");
    }

    /// <summary>Lists a paste added (<see cref="PastedListNumIdLocked"/>): the save writes them into numbering.xml.</summary>
    private readonly List<(XElement AbstractNum, XElement Num)> _addedLists = [];
    internal int ListCountForTest => _addedLists.Count;
    /// <summary>The bullet list pastes share (bullets have no count to restart); 0 before the first.</summary>
    private int _pastedBulletNumId;

    /// <summary>
    /// The w:numId a pasted list item of <paramref name="kind"/> uses: one list per paste for numbers (each paste counts from 1,
    /// as Word's pasted list starts its own numbering), one bullet list for every paste. A new list is a w:abstractNum with nine
    /// levels and its w:num (ids above every one the document has), known to the labels at once and saved into numbering.xml.
    /// Deterministic: a journal replay makes the same ids.
    /// </summary>
    private int PastedListNumIdLocked(string kind, Dictionary<string, int> thisPaste)
    {
        if (thisPaste.TryGetValue(kind, out int numId)) return numId;
        if (kind == "bullet" && _pastedBulletNumId > 0) return thisPaste[kind] = _pastedBulletNumId;
        DocxNumberingDefinitions numbering = _parts.Numbering;
        (numId, int abstractId) = FreeListIdsLocked();
        (XElement abstractNum, XElement num) = PastedListDefinition(kind == "bullet", numId, abstractId);
        numbering.Add(abstractNum, num);
        _addedLists.Add((abstractNum, num));
        if (kind == "bullet") _pastedBulletNumId = numId;
        return thisPaste[kind] = numId;
    }

    /// <summary>
    /// Word's default bulleted / numbered list (from memory, not checked in a source): levels 0-8 indented 720 twips each with a
    /// 360 hanging indent; bullets "•", "o", "▪" in turn; numbers "1.", "a.", "i." in turn, each level restarting after the one above.
    /// </summary>
    internal static (XElement AbstractNum, XElement Num) PastedListDefinition(bool bullet, int numId, int abstractId)
    {
        XNamespace w = DocxStyleCascade.W;
        var abstractNum = new XElement(w + "abstractNum", new XAttribute(XNamespace.Xmlns + "w", w.NamespaceName), new XAttribute(w + "abstractNumId", abstractId),
            new XElement(w + "multiLevelType", new XAttribute(w + "val", "hybridMultilevel")));
        string[] bullets = ["\u2022", "o", "\u25AA"];
        string[] formats = ["decimal", "lowerLetter", "lowerRoman"];
        for (int level = 0; level < 9; level++)
        {
            abstractNum.Add(new XElement(w + "lvl", new XAttribute(w + "ilvl", level),
                new XElement(w + "start", new XAttribute(w + "val", 1)),
                new XElement(w + "numFmt", new XAttribute(w + "val", bullet ? "bullet" : formats[level % 3])),
                new XElement(w + "lvlText", new XAttribute(w + "val", bullet ? bullets[level % 3] : $"%{level + 1}.")),
                new XElement(w + "lvlJc", new XAttribute(w + "val", "left")),
                new XElement(w + "pPr", new XElement(w + "ind", new XAttribute(w + "left", 720 * (level + 1)), new XAttribute(w + "hanging", 360)))));
        }
        var num = new XElement(w + "num", new XAttribute(XNamespace.Xmlns + "w", w.NamespaceName), new XAttribute(w + "numId", numId),
            new XElement(w + "abstractNumId", new XAttribute(w + "val", abstractId)));
        return (abstractNum, num);
    }

    private void ThrowIfJournalWaiting()
    {
        if (_journal?.State == DocxEditJournalState.ChangedOutside)
            throw new DocxEditRefusedException("Unsaved edits of another version of this document are waiting: recover or discard them first.", DocxEditRefusal.WaitingEdits);
        LetGoOfLostJournalLocked();
    }

    /// <summary>
    /// A journal whose records went with its disk, and nothing unsaved (an edit was undone since): it has nothing to give back, so it begins anew, as after a save, and does not
    /// refuse every edit until the document is opened again.
    /// </summary>
    private void LetGoOfLostJournalLocked()
    {
        if (_journal is not { IsLost: true } journal || HasEdits || _edits.CanRedo) return;
        journal.OpenAgainIfLost();
        if (!journal.IsLost) return;
        _live?.MarkJournalStart();      // first: a file that cannot be deleted refuses this edit, the next begins the journal anew
        journal.Discard();
    }

    private void ThrowUnlessParagraph(int blockIndex)
    {
        if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
        if (blockIndex < 0 || blockIndex >= _blocks.BlockCount || _blocks.BlockKindOf(blockIndex) != WordDocumentBlockKind.Paragraph)
            throw new DocxEditRefusedException($"Block {blockIndex} is not a paragraph of this document: only paragraphs are edited.");
    }

    private void ApplyEditLocked(int blockIndex, DocxRunEdit edit)
    {
        ThrowUnlessParagraph(blockIndex);
        // a big document keeps run edits as block overlays (its save then rebases the sidecar index) until a paragraph edit
        // makes its edited body (LiveLocked takes the overlays over). An overlay leaves the numbers of the other blocks as they
        // are - the drawing before the save and SaveRebasedIndexLocked both rest on it - so an edit that changes them is made in the body
        string current = CurrentBlockXmlLocked(blockIndex);
        bool isInBody = _live is not null || _blockReader.Body is not null;
        string? edited = isInBody || current.Contains("<w:sectPr", StringComparison.Ordinal) ? DocxRunEditor.Apply(current, edit) : null;
        if (edited is not null && (isInBody || ChangesSectionEndItem(current, edited)) && LiveLocked() is { } live)
        {
            long? last = live.NextUndo?.Id;
            _cellsOfEdit = DocxCellsMoved.Kind.Kept;
            try { ReplaceLiveBlockLocked(live, blockIndex, current, edited, continuesUndoStep: false); }
            finally { _cellsOfEdit = DocxCellsMoved.Kind.NotKnown; }
            live.MarkLastStepKeepsCells(last);
            return;
        }
        _edits.Apply(blockIndex, current, edit);
        _blockReader.Edits = _edits;
    }

    private DocxEditOutcome ApplyParagraphEditLocked(int blockIndex, DocxParagraphEdit edit)
    {
        // the styles the edit brought go on its undo step; none stay when it changed nothing or failed
        bool kept = false;
        try
        {
            DocxEditOutcome outcome = MakeParagraphEditLocked(blockIndex, edit);
            if (_addedStyles.Count > 0 && outcome.Changed)
                _live!.AddStylesToLast(AddedStyles());
            kept = outcome.Changed;
            return outcome;
        }
        finally
        {
            if (!kept)
                foreach (XElement style in _addedStyles) _styles.RemoveStyle((string)style.Attribute(DocxStyleCascade.W + "styleId")!);
            _addedStyles.Clear();
        }
    }

    /// <summary>The styles the edit being made brought, as a change.</summary>
    private DocxLiveBody.StyleChange[] AddedStyles() =>
        _addedStyles.Select(style => new DocxLiveBody.StyleChange((string)style.Attribute(DocxStyleCascade.W + "styleId")!, null, DocxStyleCascade.TextOf(style))).ToArray();

    private DocxEditOutcome MakeParagraphEditLocked(int blockIndex, DocxParagraphEdit edit)
    {
        if (edit is DocxSetNoteProperties noteProperties) return SetNotePropertiesLocked(noteProperties);
        if (edit is DocxRenameStyle or DocxDeleteStyle) { }       // the document's styles: no block is meant
        else if (edit is DocxParagraphReplacePlain or DocxParagraphReplaceEach)      // the range may begin at any block, a content control too: only those with a match are edited (ReplaceRun.Replace looks what they are)
        {
            if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
        }
        else if (edit is DocxParagraphSetFormat) ThrowUnlessHoldsParagraphs(blockIndex);
        else if (TakesTables(edit)) ThrowUnlessParagraphOrTable(blockIndex);
        else ThrowUnlessParagraph(blockIndex);
        DocxLiveBody live = LiveForEditLocked();
        switch (edit)
        {
            case DocxInsertTable insertTable: return InsertTableLocked(live, blockIndex, insertTable);
            case DocxTableEdit tableEdit: return EditTableLocked(live, blockIndex, tableEdit);
            case DocxSplitCell split: return SplitCellLocked(live, blockIndex, split);
            case DocxPasteTable cells: return PasteTableLocked(live, blockIndex, cells);
            case DocxPasteBlocks blocks: return PasteBlocksLocked(live, blockIndex, blocks);
            case DocxParagraphReplaceText inTable when IsTableLocked(blockIndex): return ReplaceTextInTableLocked(live, blockIndex, inTable);
            case DocxParagraphEnter enter: return EnterLocked(live, blockIndex, enter);
            case DocxParagraphSplit split:
                (string first, string second) = DocxParagraphEditor.Split(CurrentBlockXmlLocked(blockIndex), split.RunIndex, split.Offset);
                SpliceBlocksLocked(live, blockIndex, blockIndex, first + (DocxParagraphEditor.HoldsNothing(second) ? WithNextStyleLocked(second) : second));
                // unspnd.cxx SwUndoSplitNode::UndoImpl: where the paragraphs meet; RedoImpl: the new paragraph's start
                return new DocxEditOutcome(true) { Carets = new(new(blockIndex, DocxParagraphEditor.Text(first, keepsCodes: true).Length), new(blockIndex + 1, 0)) };
            case DocxParagraphJoinNext:
                // The next paragraph, past body-level markup between the two (a bookmark or comment range end, a proofing mark:
                // blocks of their own, kind Other), which is kept: the marks where the two meet, what cannot stand in a paragraph after it.
                int next = blockIndex + 1;
                while (next < _blocks.BlockCount && _blocks.BlockKindOf(next) == WordDocumentBlockKind.Other)
                {
                    // only empty markup is passed over: a block of its own with content (a content control's paragraphs) stays between
                    if (DocxEditXmlTags.Read(CurrentBlockXmlLocked(next)).Any(tag => tag.LocalName is "p" or "t" or "tbl" or "drawing" or "pict" or "object"))
                        throw new DocxEditRefusedException("Content lies between the two paragraphs: they are not joined.");
                    next++;
                }
                ThrowUnlessParagraph(next);
                string before = CurrentBlockXmlLocked(blockIndex);
                int joinedAt = DocxParagraphEditor.Text(before, keepsCodes: true).Length;
                long gapStart = _blocks.BlockEndOffset(blockIndex), gapEnd = _blocks.BlockStartOffset(next);
                string marks = DocxRangeContent.MarksBetween(live.ReadString(gapStart, gapEnd - gapStart), out string rest);
                string joined = DirectedLocked(DocxParagraphEditor.Join(before, CurrentBlockXmlLocked(next), marks), joinedAt, "", edit.TypedBefore);
                SpliceBlocksLocked(live, blockIndex, next, joined + rest);
                // the paragraph end taken out comes back: the caret past it, at the next one's start (SwUndRng::SetPaM: the range's end)
                return new DocxEditOutcome(true) { Carets = new(new(next, 0, 0), new(blockIndex, joinedAt, DocxRangeContent.PlaceCount(before, joinedAt))) };
            case DocxParagraphReplaceRangeFormatted formatted:
            {
                // the journal gets each style it brings with the id it was given here, so a replay gives it the same
                DocxPastedParagraph[] pasted = formatted.Paragraphs.ToArray();
                return ReplaceRangeLocked(live, blockIndex, formatted.Offset, formatted.EndBlock, formatted.EndOffset, formatted.Lines, pasted, places: DocxRangePlaces.Of(formatted), formatted.TypedBefore, formatted.PointIsStart)
                    with { JournalAs = formatted with { Paragraphs = pasted } };
            }
            case DocxParagraphReplaceRange range:
                return ReplaceRangeLocked(live, blockIndex, range.Offset, range.EndBlock, range.EndOffset, range.Lines, null, DocxRangePlaces.Of(range), range.TypedBefore, range.PointIsStart);
            case DocxParagraphReplaceText replace:
                string current = CurrentBlockXmlLocked(blockIndex);
                string typed = WithTypedText(current, replace);
                // a plain-typing step without a format; formatted typing (VS Code's typing merge) joins too when told
                ReplaceLiveBlockLocked(live, blockIndex, current, typed, replace.ContinuesUndoStep && (replace.Format is not null || !replace.ClearFormat));
                return new DocxEditOutcome(true);
            case DocxParagraphFormatRange format:
            {
                format.Format.Validate();
                int unformatted = 0;
                DocxParagraphFormatter.RunLooks looks = LooksLocked(format.Format);
                var whole = DocxParagraphShapeMemo.Formatting(looks, format.ResetParagraphs);
                // tables left as they are, counted from the blocks' bytes as the edit reads them (the index's kinds would scan the body again)
                int tables = 0;
                string FormatWhole(string xml, DocxParagraphShapeMemo memo)
                {
                    (string formatted, int nested) = memo.Apply(xml);
                    unformatted += nested;
                    return formatted;
                }
                bool isCaret = blockIndex == format.EndBlock && format.Offset == format.EndOffset && !format.ToDocumentEnd && format.EndsPastNested is null;
                string FormatPart(string xml, int from, int to, bool isFirst, bool isLast, bool mayTakeMark, DocxParagraphFormatter.RunLooks looks, bool isUntaken)
                {
                    bool? startsPast = isFirst ? format.StartsPastNested : false, endsPast = isLast ? format.EndsPastNested : null;
                    if (isCaret) (from, to) = DocxWordAt.Of(xml, from);      // the word or link it is in, as LibreOffice
                    else if (mayTakeMark && DocxParagraphMark.IsTakenBy(xml, from, to, format.Format, startsPast, endsPast)) to = int.MaxValue;
                    string ranged = DocxParagraphFormatter.FormatRange(xml, from, to, looks, out int left, startsPast, to == int.MaxValue ? null : endsPast);
                    unformatted += left;
                    return format.ResetParagraphs && !isUntaken && (isCaret || DocxParagraphFormatter.IsResetBy(xml, from, to)) ? DocxParagraphFormatter.ResetParagraph(ranged) : ranged;
                }
                int lastTo = format.ToDocumentEnd ? int.MaxValue : format.EndOffset;      // on to the document's end: its last mark too (Ctrl+A)
                bool changed = ReplaceParagraphsLocked(live, blockIndex, format.EndBlock, (block, xml) =>
                {
                    // a change of case reads the text: no paragraph is formatted by its shape
                    // a paragraph the range runs through: formatted whole (paragraphs of one shape formatted once)
                    if (block != blockIndex && block != format.EndBlock && !format.Format.DependsOnText) return FormatWhole(xml, whole);
                    int from = block == blockIndex ? format.Offset : 0;
                    int to = block == format.EndBlock ? lastTo : int.MaxValue;
                    return FormatPart(xml, from, to, block == blockIndex, block == format.EndBlock, blockIndex == format.EndBlock, looks, isUntaken: to == 0 && block != blockIndex);
                }, countTable: () => tables++, inTable: (format.Offset, lastTo), editTable: (block, table, textStart, cells) =>
                {
                    // a size step starts from the table style's size too: another table's paragraph of the same shape may grow otherwise
                    DocxParagraphFormatter.RunLooks tableLooks = format.Format.GrowSteps is null ? looks : LooksLocked(format.Format, table.Xml);
                    DocxParagraphShapeMemo tableWhole = format.Format.GrowSteps is null ? whole : DocxParagraphShapeMemo.Formatting(tableLooks, format.ResetParagraphs);
                    bool isFirst = true;
                    return DocxTableEditor.EditParagraphs(table, block == blockIndex ? format.Offset - textStart : 0, PlaceFrom(textStart, block == format.EndBlock ? lastTo : int.MaxValue), cells, (paragraph, from, to, _) =>
                    {
                        // one paragraph's text alone takes its mark; the last of several leaves it (the first of several has to == int.MaxValue)
                        bool isAlone = isFirst || blockIndex != format.EndBlock;
                        bool startsHere = isFirst && block == blockIndex && cells is null, isUntaken = to == 0 && !startsHere;       // the range only comes to its start
                        isFirst = false;
                        return from == 0 && to == int.MaxValue && !format.Format.DependsOnText ? FormatWhole(paragraph, tableWhole)
                            : FormatPart(paragraph, from, to, startsHere, block == format.EndBlock && to != int.MaxValue, isAlone, tableLooks, isUntaken);
                    });
                });
                return new DocxEditOutcome(changed, unformatted, tables);
            }
            case DocxParagraphSetStyle style:
            {
                (string? styleId, XElement? added) = ResolveParagraphStyleLocked(style.StyleName, style.StyleDefinition);
                DocxStylePut put = StylePutLocked(styleId, added);
                return PutStyleLocked(live, blockIndex, style.EndBlock, style.Offset, style.EndOffset, styleId, added, (xml, _) => put.Apply(xml));
            }
            case DocxParagraphCreateStyle create:
            {
                create.Format?.Validate();
                (string definition, string whole) = NewStyleLocked(blockIndex, create);
                (string? newId, XElement? made) = ResolveParagraphStyleLocked(create.StyleName, whole);
                return PutStyleLocked(live, blockIndex, create.EndBlock, create.Offset, create.EndOffset, newId, made,
                    (xml, inTable) => DocxParagraphFormatter.SetStyle(DocxStyleFromText.WithoutWhatTheStyleGives(xml, definition, inTable), newId))
                    with { JournalAs = create with { StyleId = newId } };      // a replay gives it the same id
            }
            case DocxParagraphUpdateStyle update: return UpdateStyleLocked(live, blockIndex, update);
            case DocxRenameStyle rename: return RenameStyleLocked(live, blockIndex, rename);
            case DocxDeleteStyle delete: return DeleteStyleLocked(live, blockIndex, delete);
            case DocxParagraphSetFormat paragraphFormat:
                return SetParagraphFormatLocked(live, blockIndex, paragraphFormat);
            case DocxParagraphSort sort:
                return SortParagraphsLocked(live, blockIndex, sort);
            case DocxParagraphReplacePlain plain: return ReplacePlainLocked(live, blockIndex, plain);
            case DocxParagraphReplaceEach each: return ReplaceEachLocked(live, blockIndex, each);
            case DocxParagraphReplaceFound found:
            {
                int endBlock = found.Occurrence >= 0 ? blockIndex : found.EndBlock;
                var places = new List<DocxReplacedPlaces>();
                int replaced = 0;
                var texts = new TextOnlyChangesFound(this);
                // one splice of the range, paragraphs without a match kept byte for byte: one undo step, one index update
                bool changed = ReplaceParagraphsLocked(live, blockIndex, endBlock, (block, xml) =>
                {
                    List<WordSearchSpan> spans = found.Search.SpansIn(xml);
                    if (found.Occurrence >= 0) spans = found.Occurrence < spans.Count ? [spans[found.Occurrence]] : [];
                    int[] startsAndLengths = spans.Where(span => span.IsReplaceable).SelectMany(span => new[] { span.Start, span.Length }).ToArray();
                    if (startsAndLengths.Length == 0) return xml;
                    places.Add(new DocxReplacedPlaces(block, startsAndLengths));
                    replaced += startsAndLengths.Length / 2;
                    return ReplacePlacesLocked(block, xml, startsAndLengths, found.Replacement, texts);
                }, texts: texts);
                // the journal keeps the places: its replay never asks the query language (its word lists may be others by then)
                return new DocxEditOutcome(changed, Replaced: replaced) { JournalAs = new DocxParagraphReplaceSpans(endBlock, places.ToArray(), found.Replacement) };
            }
            case DocxParagraphReplaceSpans spansEdit:
            {
                int at = 0, replaced = 0;      // the places ascend by block, as the blocks come
                var texts = new TextOnlyChangesFound(this);
                bool changed = ReplaceParagraphsLocked(live, blockIndex, spansEdit.EndBlock, (block, xml) =>
                {
                    if (at >= spansEdit.Places.Length || spansEdit.Places[at].Block != block) return xml;
                    int[] startsAndLengths = spansEdit.Places[at++].StartsAndLengths;
                    replaced += startsAndLengths.Length / 2;
                    return ReplacePlacesLocked(block, xml, startsAndLengths, spansEdit.Replacement, texts);
                }, texts: texts);
                return new DocxEditOutcome(changed, Replaced: replaced);
            }
            case DocxParagraphRemoveField remove:
                return new DocxEditOutcome(ReplaceParagraphsLocked(live, blockIndex, blockIndex, (_, xml) => DocxNoteFields.WithoutFieldBeside(xml, remove.Offset, remove.Backward), countTable: () => { }, inTable: (remove.Offset, remove.Offset), editTable: (_, table, textStart, _) =>
                {
                    int at = remove.Offset - textStart;
                    DocxTableText.Paragraph paragraph = table.Paragraphs[table.ParagraphAt(at)];
                    return table.Xml.Substring(0, paragraph.Start) + DocxNoteFields.WithoutFieldBeside(table.XmlOf(paragraph), at - paragraph.TextStart, remove.Backward) + table.Xml.Substring(paragraph.End);
                }));
            case DocxParagraphInsertNote insert:
            {
                WordDocumentNoteKind kind = insert.Kind;
                int noteId = insert.NoteId >= 0 ? insert.NoteId : NextNoteIdLocked(kind);
                SeeNoteIdLocked(live, kind, noteId);
                string paragraph = CurrentBlockXmlLocked(blockIndex);
                DocxNoteStyles styles = NoteStylesLocked(kind, make: true);
                string edited = DirectedLocked(DocxPlaceMarks.Edited(paragraph, insert.Offset, insert.PlacesBefore, (xml, at) => DocxNoteEditor.InsertReference(xml, at, kind, noteId, styles.Reference, CharacterLookLocked)),
                                               insert.Offset, "", insert.TypedBefore);
                string note = DocxNoteEditor.NoteXml(kind, noteId, [""], styles);
                SpliceBlocksLocked(live, blockIndex, blockIndex, edited, joinable: false, note: (kind, noteId, note));
                ReadOnlySpan<DocxNoteReference> inBlock = _blocks.NoteReferencesInBlocks(blockIndex, blockIndex);
                int ordinal = -1;
                for (int i = 0; i < inBlock.Length; i++) if (inBlock[i].Kind == kind && inBlock[i].NoteId == noteId) ordinal = i;
                // the journal gets the note's id: a replay gives it the same
                return new DocxEditOutcome(true, NoteOrdinal: ordinal) { JournalAs = insert with { NoteId = noteId } };
            }
            case DocxParagraphSetNoteText text:
            {
                DocxNoteReference reference = NoteReferenceLocked(blockIndex, text.Ordinal);
                if (text.ExpectedNote is { } expected && expected != (reference.Kind, reference.NoteId))
                    throw new DocxEditRefusedException("The note moved since its editor opened: its text is not saved there.");
                string note = DocxNoteEditor.NoteXml(reference.Kind, reference.NoteId, text.Lines, NoteStylesLocked(reference.Kind, make: false));
                if (live.Notes.TryGetValue((reference.Kind, reference.NoteId), out string? held) && held == note) return new DocxEditOutcome(false);
                if (!live.Notes.ContainsKey((reference.Kind, reference.NoteId))
                    && NoteLinesLocked(reference).SequenceEqual(text.Lines.Length == 0 ? [""] : text.Lines, StringComparer.Ordinal))
                    return new DocxEditOutcome(false);
                // the body is not touched: no block changes, the index stays (VS Code: a decoration's change redraws its lines only)
                live.Replace(0, 0, "", blockIndex, reference.Kind, reference.NoteId, note, NoteXmlFromPartLocked(reference.Kind, reference.NoteId));
                NoteContentChangedLocked();
                return new DocxEditOutcome(true);
            }
            case DocxParagraphEditNote editNote: return EditNoteLocked(live, blockIndex, editNote);
            case DocxEditHeaderFooter headerFooter: return EditHeaderFooterLocked(live, blockIndex, headerFooter);
            case DocxSwitchHeaderFooter headerSwitch: return SwitchHeaderFooterLocked(live, blockIndex, (before, section) => DocxHeaderFooterSwitching.Of(before, headerSwitch, section, IsHeaderFooterEmptyLocked));
            case DocxLinkHeaderFooter link: return SwitchHeaderFooterLocked(live, blockIndex, (before, section) => DocxHeaderFooterSwitching.Of(before, link, section));
            case DocxParagraphDeleteNote delete:
            {
                DocxNoteReference removed = NoteReferenceLocked(blockIndex, delete.Ordinal);     // the index's count, as the page's
                string holding = CurrentBlockXmlLocked(blockIndex), edited = DocxNoteEditor.RemoveReference(holding, removed.Kind, removed.NoteId);
                // the note itself stays held (an undo brings the reference back to it); a save writes only referenced notes
                SpliceBlocksLocked(live, blockIndex, blockIndex, edited, joinable: false);
                return new DocxEditOutcome(true);
            }
            default: throw new ArgumentException($"Unknown paragraph edit {edit.GetType().Name}.", nameof(edit));
        }
    }

    /// <summary>
    /// Word's "Footnote and Endnote" dialog, "Apply changes to: Whole document": every block ending a section (its w:sectPr)
    /// spliced with the kind's new properties, the first splice one undo step and the others joining it. The index follows
    /// locally: only the sections' note rules change (<see cref="TryIndexSpliceLocked"/> carries each section's record with its
    /// new rules), the notes' numbers are counted from them when drawn.
    /// </summary>
    private DocxEditOutcome SetNotePropertiesLocked(DocxSetNoteProperties properties)
    {
        properties.ThrowIfInvalid();
        DocxLiveBody live = LiveForEditLocked();
        int[] sectionEnds = _index!.SectionLastBlocks.ToArray();
        if (sectionEnds.Length == 0) throw new DocxEditRefusedException("The document has no section properties to hold its note settings.");
        bool changed = false;
        foreach (int block in sectionEnds)
        {
            string current = CurrentBlockXmlLocked(block);
            string edited = DocxNoteEditor.WithNoteProperties(current, properties)
                            ?? throw new DocxEditRefusedException($"Block {block} ends a section but holds no section properties.");
            if (edited == current) continue;
            SpliceBlocksLocked(live, block, block, edited, continuesStep: changed, joinable: false);
            changed = true;
        }
        if (changed) { _notePropertiesEdited = true; NoteContentChangedLocked(); }
        return new DocxEditOutcome(changed);
    }

    /// <summary>A note kind's properties as the document's last section has them (Word's "Footnote and Endnote" dialog shows them).</summary>
    public DocxNoteProperties NoteProperties(WordDocumentNoteKind kind)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
                int[] sectionEnds = _index.SectionLastBlocks;
                WordDocumentNoteNumberRule rule = WordDocumentNoteNumberRule.Default(kind);
                if (sectionEnds.Length == 0) return new DocxNoteProperties(DocxSetNoteProperties.DefaultPosition(kind), rule.Format, rule.Start, rule.Restart);
                return DocxNoteEditor.NotePropertiesOf(CurrentBlockXmlLocked(sectionEnds[sectionEnds.Length - 1]), kind)
                       ?? new DocxNoteProperties(DocxSetNoteProperties.DefaultPosition(kind), rule.Format, rule.Start, rule.Restart);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The note reference <paramref name="ordinal"/> of a block, as the index knows them (body order, both kinds).</summary>
    private DocxNoteReference NoteReferenceLocked(int blockIndex, int ordinal)
    {
        ReadOnlySpan<DocxNoteReference> references = _blocks.NoteReferencesInBlocks(blockIndex, blockIndex);
        if (ordinal < 0 || ordinal >= references.Length)
            throw new DocxEditRefusedException($"Block {blockIndex} has no note reference {ordinal}.");
        return references[ordinal];
    }

    /// <summary>A note's XML as its part has it now (namespaces declared on it), null when the part has no such note.</summary>
    private string? NoteXmlFromPartLocked(WordDocumentNoteKind kind, int id) => _noteReader.Read(kind, id)?.ToString(SaveOptions.DisableFormatting);

    /// <summary>The id of the note referenced <paramref name="ordinal"/>-th in a block (the note editor sends it back with its text).</summary>
    public int NoteIdAt(int blockIndex, int ordinal)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
            return NoteReferenceLocked(blockIndex, ordinal).NoteId;
        }
    }

    /// <summary>A note's text as plain lines: as an edit left it, else as its part has it.</summary>
    private string[] NoteLinesLocked(DocxNoteReference reference)
    {
        XElement? note = _live is { } live && live.Notes.TryGetValue((reference.Kind, reference.NoteId), out string? held)
            ? XElement.Parse(held) : _noteReader.Read(reference.Kind, reference.NoteId);
        return note is null ? [""] : DocxNoteEditor.NoteLines(note);
    }

    /// <summary>
    /// The plain text of the note referenced <paramref name="ordinal"/>-th in block <paramref name="blockIndex"/>, one line per
    /// note paragraph (the note editor's text; see <see cref="DocxParagraphSetNoteText"/>).
    /// </summary>
    public string[] NoteText(int blockIndex, int ordinal)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
                return NoteLinesLocked(NoteReferenceLocked(blockIndex, ordinal));
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// A new note id of a kind: above every id its part, the references and the held notes use. Found once (a walk over the
    /// ids), then counted on; never reused in this document's life, so a note taken back and made again never meets an old id.
    /// </summary>
    private int NextNoteIdLocked(WordDocumentNoteKind kind)
    {
        int index = (int)kind;
        if (_noteIdCeiling[index] is not { } ceiling)
        {
            // LibreOffice writes the two separators as ids 0 and 1, notes from 2 (docxattributeoutput.cxx FootnotesEndnotes)
            ceiling = 1;
            DocxNotesPartIndex? part = kind == WordDocumentNoteKind.Footnote ? _openedIndex?.FootnotesPart ?? _index!.FootnotesPart
                                                                             : _openedIndex?.EndnotesPart ?? _index!.EndnotesPart;
            if (part is not null) foreach (int id in part.NoteIds) ceiling = Math.Max(ceiling, id);
            ceiling = Math.Max(ceiling, _index!.MaxReferencedNoteId(kind));
            if (_openedIndex is { } opened && !ReferenceEquals(opened, _index)) ceiling = Math.Max(ceiling, opened.MaxReferencedNoteId(kind));
            // the undo / redo history may hold references the body does not (a note deleted, or taken back by undo, then the
            // index scanned again): an id it holds must not be given out again, or redo / undo would bring back a duplicate
            if (_live is { } live) ceiling = Math.Max(ceiling, live.MaxNoteIdInHistory(kind));
        }
        _noteIdCeiling[index] = ceiling + 1;
        return ceiling + 1;
    }
    private readonly int?[] _noteIdCeiling = new int?[2];

    /// <summary>An id a journal's record brought: never given out again either.</summary>
    private void SeeNoteIdLocked(DocxLiveBody live, WordDocumentNoteKind kind, int id)
    {
        live.SeeNoteId(kind, id);
        if (_noteIdCeiling[(int)kind] < id) _noteIdCeiling[(int)kind] = id;
    }

    /// <summary>A note's content changed (no block did): the host is told by <see cref="NoteVersion"/>, and it is drawn from the XML held now (<see cref="Stands"/>).</summary>
    private void NoteContentChangedLocked() => _noteVersion++;

    /// <summary>
    /// Whether the block is in the list of headings now (O(log n)). Asked before and after typing in it: when it is not, both times, the
    /// host's outline holds as it is and need not be read again.
    /// </summary>
    public bool IsHeadingBlock(int block) { lock (_readLock) return _index?.IsHeading(block) == true; }

    /// <summary>
    /// Counts up whenever the notes as the host lists them may have changed: a reference came, went or moved to another block,
    /// a number changed, a note's text changed. The host lists the notes again only then (not after typing).
    /// </summary>
    public int NoteVersion { get { lock (_readLock) return _noteVersion; } }
    private int _noteVersion;

    /// <summary>
    /// <paramref name="edit"/> (a paragraph's XML, whether it is in a table) on the paragraphs the range touches, the last one also when it only comes to its start
    /// (LibreOffice, docfmt.cxx SwDoc::SetTextFormatColl: the nodes from the first to the last), with the style
    /// <paramref name="added"/> (null: the document has it) known meanwhile and kept when anything changed.
    /// </summary>
    private DocxEditOutcome PutStyleLocked(DocxLiveBody live, int blockIndex, int lastBlock, int offset, int endOffset, string? styleId, XElement? added, Func<string, bool, string> edit)
    {
        if (added is not null) _styles.AddStyle(added);        // known while the paragraphs are drawn and indexed
        bool changed;
        int tables = 0;
        try
        {
            changed = ReplaceParagraphsLocked(live, blockIndex, lastBlock, (_, xml) => edit(xml, false), countTable: () => tables++, inTable: (offset, endOffset),
                editTable: (block, table, textStart, cells) => DocxTableEditor.EditParagraphs(table, block == blockIndex ? offset - textStart : 0, PlaceFrom(textStart, block == lastBlock ? endOffset : int.MaxValue), cells,
                    (paragraph, _, _, _) => edit(paragraph, true)));
        }
        catch
        {
            if (added is not null) _styles.RemoveStyle(styleId!);
            throw;
        }
        if (added is not null)
        {
            if (changed) _addedStyles.Add(added);
            else _styles.RemoveStyle(styleId!);
        }
        return new DocxEditOutcome(changed, SkippedTables: tables);
    }

    /// <summary>
    /// The definition of the style <paramref name="create"/> makes, under a free id, from the first paragraph
    /// with text in the range (none: its first); refused for a name that is taken or not Word's. The id is never one given before: text
    /// the editor does not reach (notes, headers) may still name a deleted style, and would take the new one's look.
    /// Whole: with what the table's style gives the text there.
    /// </summary>
    private (string OfText, string Whole) NewStyleLocked(int blockIndex, DocxParagraphCreateStyle create)
    {
        string name = create.StyleName;
        ThrowUnlessFreeStyleName(name);
        (string xml, int offset, bool atCaret, IReadOnlyList<XElement> ofTable) = FirstTextLocked(blockIndex, create.EndBlock, create.Offset, create.EndOffset);
        string? id = create.StyleId;
        // a journal from before ids were in it: numbered, as they were then
        for (int number = 1; _replaying && id is null; number++) if (_styles.StyleTypeOf("UserStyle" + number) is null) id = "UserStyle" + number;
        while (id is null || _styles.StyleTypeOf(id) is not null) id = "UserStyle" + Guid.NewGuid().ToString("N").Substring(0, 12);
        string made = DocxStyleFromText.Definition(xml, offset, atCaret, name, id, _styles.DefaultParagraphStyleId, held => _styles.StyleTypeOf(held) == "paragraph", create.Format);
        return (made, ofTable.Count == 0 ? made : DocxStyleCascade.TextOf(InTableLocked(made, ofTable)));
    }

    /// <summary>The paragraphs whose look a range has (not one it only comes to the start of), those in its tables too (with the table and its number there), each with where the range starts in it; read as they are asked for.</summary>
    private IEnumerable<(string Xml, int From, DocxTableText? Table, int Index)> ParagraphsFromLocked(int blockIndex, int endBlock, int offset, int endOffset)
    {
        DocxLiveBody live = LiveForEditLocked();
        for (int block = blockIndex; block <= Math.Min(endBlock, _blocks.BlockCount - 1); block++)
        {
            if (block > blockIndex && block == endBlock && endOffset == 0) yield break;
            int from = block == blockIndex ? offset : 0;
            if (_blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph) yield return (CurrentBlockXmlLocked(block).TrimStart(), from, null, 0);
            if (!IsTableLocked(block)) continue;
            bool isEnd = block == endBlock && endOffset != int.MaxValue;
            int length = (int)TableRowsLocked(live, block).TextTotal - 1;
            if (length < 0 && block != blockIndex) continue;
            DocxTableEditor.SelectedCells? cells = null;
            TableRowsRead read = (blockIndex == endBlock && isEnd ? RowsOfSelectionLocked(live, block, from, Math.Min(endOffset, length), keepsCodes: false, out cells)
                : RowsOfRangeLocked(live, block, from, isEnd ? Math.Min(endOffset, length) : int.MaxValue, keepsCodes: false)) ?? throw new DocxEditRefusedException("The table has no text to edit.");
            DocxTableText table = read.Table;
            if (cells is not null)
            {
                for (int i = 0; i < table.Paragraphs.Count; i++) if (cells.Hold(table.Paragraphs[i].Start)) yield return (table.XmlOf(table.Paragraphs[i]), 0, table, i);
                yield break;
            }
            from -= read.TextStart;
            int first = table.ParagraphAt(from), last = isEnd ? table.ParagraphAt(Math.Min(endOffset, length) - read.TextStart) : table.Paragraphs.Count - 1;
            if (last > first && isEnd && endOffset - read.TextStart == table.Paragraphs[last].TextStart) last--;
            for (int i = first; i <= last; i++) yield return (table.XmlOf(table.Paragraphs[i]), i == first ? from - table.Paragraphs[i].TextStart : 0, table, i);
        }
    }

    /// <summary>
    /// The id <see cref="DocxParagraphSetStyle"/> writes for <paramref name="name"/> (null: no w:pStyle, the default paragraph
    /// style), found by w:name; when no paragraph style has the name, the style <paramref name="definition"/> brings (not yet
    /// added), without one Word's built-in style of the name (<see cref="BuiltInStyleLocked"/>). Refused: a missing style without a definition, a definition whose id any style holds already (<paramref name="freeId"/>: it
    /// gets another id - a pasted style's id comes from its name, and the one that had the name may be renamed since).
    /// </summary>
    private (string? styleId, XElement? added) ResolveParagraphStyleLocked(string? name, string? definition, bool freeId = false)
    {
        if (name is null) return (null, null);
        if (_styles.ParagraphStyleIdByName(name) is { } found)
            return (found == _styles.DefaultParagraphStyleId ? null : found, null);
        if (string.Equals(name, "Normal", StringComparison.OrdinalIgnoreCase)) return (null, null);    // no style named so: the document's default
        if (definition is null && BuiltInStyleLocked(name, isChosen: true) is { } builtIn) return (builtIn, null);
        if (definition is null) throw new DocxEditRefusedException($"The document has no paragraph style named \"{name}\".", DocxEditRefusal.Style);
        if (_parts.PartNames.Styles is not { } stylesPart || !_parts.HasPart(stylesPart))
            throw new DocxEditRefusedException($"The document has no styles part to add the style \"{name}\" to.", DocxEditRefusal.Style);
        XElement style;
        try { style = XElement.Parse(definition); }
        catch (System.Xml.XmlException e) { throw new ArgumentException("The style definition is not XML: " + e.Message, nameof(definition)); }
        XNamespace w = DocxStyleCascade.W;
        string? id = (string?)style.Attribute(w + "styleId");
        if (style.Name != w + "style" || (string?)style.Attribute(w + "type") != "paragraph" || string.IsNullOrEmpty(id)
            || !string.Equals((string?)style.Element(w + "name")?.Attribute(w + "val"), name, StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException($"The definition is not a w:style of type paragraph named \"{name}\" with an id.", nameof(definition));
        if (freeId || _styles.StyleTypeOf(id!) is null && NamedIdsLocked().Styles.Contains(id!))
        {
            id = FreeStyleIdLocked(id!);
            style.SetAttributeValue(w + "styleId", id);
        }
        if (_styles.StyleTypeOf(id!) is { } taken)
            throw new DocxEditRefusedException($"The style id \"{id}\" is held by another {taken} style: \"{name}\" is not added.", DocxEditRefusal.Style);
        return (id, style);
    }

    /// <summary>
    /// The styles part with the styles edits changed (<see cref="DocxLiveBody.StylesToSave"/>) in place of its own, and the ones they
    /// made that it does not define yet put before its end tag (the rest of its bytes
    /// as they were, in the part's own encoding: UTF-8 or UTF-16, its byte order mark kept); null when nothing is to be added.
    /// Read from the file as it is now (an overwrite keeps Word's newer styles), after the file's stamp was checked
    /// (<paramref name="expectedLength"/>, <paramref name="expectedTicks"/>): a file changed outside gets the save's own refusal.
    /// </summary>
    private MemoryStream? StylesPartWithAddedStylesLocked(long expectedLength, long expectedTicks)
    {
        var changed = _live?.StylesToSave().ToList() ?? [];
        if (changed.Count == 0 || _parts.PartNames.Styles is not { } partName) return null;
        string fullPath = Path.GetFullPath(FilePath);
        DocxPackageSave.ThrowIfChanged(fullPath, new FileInfo(fullPath).Length, expectedLength, expectedTicks);
        byte[] bytes;
        using (FileStream source = WordDocumentFileStream.OpenShared(fullPath))
        using (var zip = new System.IO.Compression.ZipArchive(source, System.IO.Compression.ZipArchiveMode.Read))
        {
            System.IO.Compression.ZipArchiveEntry entry = zip.Entries.FirstOrDefault(e => string.Equals(e.FullName, partName, StringComparison.OrdinalIgnoreCase)) ?? throw new DocxEditRefusedException("The styles part is gone: the added styles cannot be saved.", DocxEditRefusal.Style);
            using Stream data = entry.Open();
            var buffer = new MemoryStream();
            data.CopyTo(buffer);
            bytes = buffer.ToArray();
        }
        // a style made here is added only when the part lacks its id; one the part had is replaced or taken out
        return WithStyles(bytes, changed.Where(style => style.IsNew && style.Xml is not null).Select(style => XElement.Parse(style.Xml!)),
                          changed.Where(style => !style.IsNew).ToDictionary(style => style.Id, style => style.Xml, StringComparer.Ordinal));
    }

    /// <summary>Whether <paramref name="at"/> lies inside a quoted attribute value of the tag starting at <paramref name="tagStart"/>.</summary>
    private static bool InsideAttributeValue(string text, int tagStart, int at)
    {
        char quote = '\0';
        for (int i = tagStart; i < at; i++)
        {
            char c = text[i];
            if (quote == '\0') { if (c is '"' or '\'') quote = c; }
            else if (c == quote) quote = '\0';
        }
        return quote != '\0';
    }

    /// <summary>
    /// <paramref name="part"/> (a styles part's bytes) with the <paramref name="styles"/> it does not define put before the
    /// root's end tag (a self-closed root is opened); null when it defines them all. Encoding from the byte order mark, else
    /// UTF-8 (the two encodings OOXML parts use, ECMA-376 Part 2 §8.1.4 from memory; XML 1.0 §4.3.3: UTF-16 starts with the
    /// mark), written back the same, mark kept. <paramref name="changed"/>: styles by id whose definition takes the place of the part's
    /// (null: taken out; one the part lacks is added).
    /// </summary>
    internal static MemoryStream? WithStyles(byte[] part, IEnumerable<XElement> styles, IReadOnlyDictionary<string, string?>? changed = null)
    {
        Encoding encoding;
        string text;
        using (var reader = new StreamReader(new MemoryStream(part, writable: false), new UTF8Encoding(false), detectEncodingFromByteOrderMarks: true))
        {
            text = reader.ReadToEnd();
            encoding = reader.CurrentEncoding;
        }
        byte[] preamble = encoding.GetPreamble();
        bool hasPreamble = preamble.Length > 0 && part.AsSpan().StartsWith(preamble);
        XDocument document = XDocument.Parse(text);
        XElement root = document.Root!;
        XNamespace w = DocxStyleCascade.W;
        var defined = new HashSet<string>(root.Elements(w + "style").Select(s => (string?)s.Attribute(w + "styleId") ?? ""), StringComparer.Ordinal);
        string added = string.Concat(styles.Where(s => !defined.Contains((string)s.Attribute(w + "styleId")!))
                                           .Select(s => s.ToString(SaveOptions.DisableFormatting)));
        bool replaced = false;
        if (changed is not null)
        {
            added += string.Concat(changed.Where(style => style.Value is not null && !defined.Contains(style.Key)).Select(style => style.Value));
            replaced = ReplaceStyles(ref text, root, changed);
        }
        if (added.Length == 0) return replaced ? Encoded(text) : null;
        // ECMA-376 Part 1 §17.7.4.18: the styles sit in w:styles, the root: before its end tag, or into it when self-closed
        string? prefix = root.GetPrefixOfNamespace(root.Name.Namespace);
        string name = string.IsNullOrEmpty(prefix) ? root.Name.LocalName : prefix + ":" + root.Name.LocalName;
        if (!root.IsEmpty)
        {
            int close = text.LastIndexOf("</" + name, StringComparison.Ordinal);
            if (close < 0) throw new InvalidDataException("The styles part's end tag was not found.");
            text = text.Substring(0, close) + added + text.Substring(close);
        }
        else
        {
            int open = text.IndexOf("<" + name, StringComparison.Ordinal);
            int tagEnd = open < 0 ? -1 : text.IndexOf("/>", open, StringComparison.Ordinal);
            while (tagEnd >= 0 && InsideAttributeValue(text, open, tagEnd)) tagEnd = text.IndexOf("/>", tagEnd + 2, StringComparison.Ordinal);
            if (tagEnd < 0) throw new InvalidDataException("The styles part's root tag was not found.");
            text = text.Substring(0, tagEnd) + ">" + added + "</" + name + ">" + text.Substring(tagEnd + 2);
        }
        return Encoded(text);

        MemoryStream Encoded(string whole)
        {
            var result = new MemoryStream();
            if (hasPreamble) result.Write(preamble, 0, preamble.Length);
            byte[] encoded = encoding.GetBytes(whole);
            result.Write(encoded, 0, encoded.Length);
            result.Position = 0;
            return result;
        }
    }

    /// <summary>
    /// One splice over blocks <paramref name="firstBlock"/>..<paramref name="lastBlock"/>: each paragraph replaced by
    /// <paramref name="edit"/>'s XML, every other byte (blocks that are not paragraphs, markup between blocks) kept. An undo
    /// step of its own (typing never joins it). False, and no splice, when no paragraph changed. A table goes through
    /// <paramref name="editTable"/>; without one, or when it holds text the editor does not model, it is kept and counted
    /// (<paramref name="countTable"/>) - but a range inside that one table is refused, so the user is told. <paramref name="editTable"/> gets the rows of
    /// <paramref name="inTable"/> alone (its places in the table's text) when the range is inside one table, and where their text starts in the table's.
    /// Without <paramref name="inTable"/> (a style deleted, not a range the user chose) one table alone is kept and counted too.
    /// <paramref name="takesControls"/>: a content control's paragraphs are edited as a table's are, else it is kept.
    /// </summary>
    private bool ReplaceParagraphsLocked(DocxLiveBody live, int firstBlock, int lastBlock, Func<int, string, string> edit, Action? countTable = null, Func<int, DocxTableText, int, DocxTableEditor.SelectedCells?, string>? editTable = null,
                                         TextOnlyChangesFound? texts = null, (int From, int To)? inTable = null, bool takesControls = false)
    {
        if (lastBlock < firstBlock) throw new ArgumentException("The range ends before it starts.");
        if (countTable is null) ThrowUnlessParagraph(lastBlock);
        else if (takesControls) ThrowUnlessHoldsParagraphs(lastBlock);
        else ThrowUnlessParagraphOrTable(lastBlock);
        if (inTable is { } places && firstBlock == lastBlock && editTable is not null && IsTableLocked(firstBlock))
        {
            try
            {
                return RowsOfSelectionLocked(live, firstBlock, places.From, places.To, keepsCodes: true, out DocxTableEditor.SelectedCells? cells) is { } read
                       && PutRowsLocked(live, firstBlock, read, editTable(firstBlock, read.Table, read.TextStart, cells), joinable: false);
            }
            catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(firstBlock); }
        }
        // the new blocks are written into buffers a chunk at a time as they are made (DocxPieceRunBuilder), never held as
        // one string; a block not changed is not copied twice (read, then appended)
        DocxPieceRunBuilder builder = live.NewRunBuilder();
        bool changed = false;
        var changedRanges = new ChangedBlockRanges(this);
        DocxPieceTree tree = live.Tree;
        for (int block = firstBlock; block <= lastBlock; block++)
        {
            // the block's bounds from the piece tree's own block metadata (O(log n), VS Code getLineContent through
            // nodeAt2 by line), not the index's block table: after a whole rescan that table finds a block's start by
            // scanning its span, a second pass over the body. The tree's blocks are the index's (TreeBlocksMatchIndexLocked).
            long blockStart = tree.BlockStartOffset(block), blockEnd = tree.BlockEndOffset(block);
            // the live body holds every block as it stands: its bytes, not a read through the block reader
            byte[] bytes = live.Read(blockStart, blockEnd - blockStart);
            bool paragraph = IsParagraphBlock(bytes);
            bool table = !paragraph && countTable is not null && (IsTableBlock(bytes) || takesControls && IsContentControlBlock(bytes));
            if (table && editTable is null)
            {
                if (firstBlock == lastBlock) throw new DocxEditRefusedException("This is not done in table cells yet.");
                countTable!();
                table = false;
            }
            if (paragraph || table)
            {
                string current = Encoding.UTF8.GetString(bytes), edited;
                try { edited = table ? editTable!(block, DocxTableText.Read(current, keepsCodes: true), 0, null) : edit(block, current); }
                catch (DocxEditRefusedException) when (table && (firstBlock != lastBlock || inTable is null)) { countTable!(); edited = current; }
                catch (DocxEditRefusedException exception) when (exception.Block < 0) { throw exception.AtBlock(block); }
                catch (DocxPlaceOutsideParagraphException exception) when (exception.Block < 0) { throw exception.AtBlock(block); }
                if (!string.Equals(current, edited, StringComparison.Ordinal))
                {
                    changed = true;
                    byte[] held = bytes;
                    bytes = Encoding.UTF8.GetBytes(block == firstBlock ? DocxLiveBody.TrimLeadingBodyWhitespace(edited) : edited);
                    if (texts is { IsTextsOnly: true }) { texts.Add(block, held, bytes); changedRanges.Add(block, bytes); }
                }
            }
            builder.Add(bytes, OneBlock);
        }
        if (!changed) return false;
        DocxTextOnlyChanges? textsOnly = texts?.Found(out _);
        SpliceRunLocked(live, firstBlock, lastBlock, builder, textsOnly, textsOnly is null ? null : changedRanges.Found());
        return true;
    }

    /// <summary>A paragraph with the places of a query's match replaced; one that became an item of its list by it, or stopped being one, is noted in <paramref name="texts"/>.</summary>
    private string ReplacePlacesLocked(int block, string xml, int[] startsAndLengths, string replacement, TextOnlyChangesFound texts)
    {
        string made = DocxParagraphSearch.ReplacePlaces(xml, startsAndLengths, replacement);
        var changes = new (int, int, string)[startsAndLengths.Length / 2];
        for (int i = 0; i < changes.Length; i++) changes[i] = (startsAndLengths[2 * i], startsAndLengths[2 * i] + startsAndLengths[2 * i + 1], replacement);
        made = DocxTextDirection.Replaced(made, xml, changes, ParagraphDirectionLocked);
        if (ChangesSectionEndItem(xml, made)) texts.Recounted.Add(block);
        return made;
    }

    /// <summary>
    /// Whether a block's bytes (from its start tag's '&lt;') are a <c>w:p</c>: the kind the index pass gives it
    /// (<see cref="DocxBodyBlockScanner"/> classifies a body child by its tag name, "w:p" a paragraph).
    /// </summary>
    internal static bool IsParagraphBlock(ReadOnlySpan<byte> bytes) => IsBlockTag(bytes, "<w:p"u8);

    /// <summary>Whether a block's bytes are a <c>w:tbl</c> (as <see cref="IsParagraphBlock"/>).</summary>
    internal static bool IsTableBlock(ReadOnlySpan<byte> bytes) => IsBlockTag(bytes, "<w:tbl"u8);

    /// <summary>Whether a block's bytes are a <c>w:sdt</c> (as <see cref="IsParagraphBlock"/>).</summary>
    internal static bool IsContentControlBlock(ReadOnlySpan<byte> bytes) => IsBlockTag(bytes, "<w:sdt"u8);

    private static bool IsBlockTag(ReadOnlySpan<byte> bytes, ReadOnlySpan<byte> open)
        => bytes.Length > open.Length && bytes.StartsWith(open) && bytes[open.Length] is (byte)'>' or (byte)'/' or (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n';

    /// <summary>One block starting at the bytes' first byte (a paragraph edited stays one paragraph; a block read whole is one).</summary>
    private static readonly int[] OneBlock = [0];

    /// <summary>
    /// For tests: whether the live body's piece tree has the blocks the index has (same count, starts and ends); why not
    /// in <paramref name="problem"/>. True with no live body.
    /// </summary>
    internal bool LiveTreeMatchesIndex(out string problem)
    {
        lock (_readLock)
        {
            problem = "";
            if (_live is null) return true;
            DocxPieceTree tree = _live.Tree;
            if (tree.BlockCount != _blocks.BlockCount) { problem = $"tree {tree.BlockCount} blocks, index {_blocks.BlockCount}"; return false; }
            for (int block = 0; block < tree.BlockCount; block++)
                if (tree.BlockStartOffset(block) != _blocks.BlockStartOffset(block) || tree.BlockEndOffset(block) != _blocks.BlockEndOffset(block))
                {
                    problem = $"block {block}: tree {tree.BlockStartOffset(block)}..{tree.BlockEndOffset(block)}, index {_blocks.BlockStartOffset(block)}..{_blocks.BlockEndOffset(block)}";
                    return false;
                }
            return true;
        }
    }

    /// <summary>
    /// For tests: an undo that fails inside the piece tree after its delete (before its insert) must leave the body, the held
    /// notes, the index and the note version as they were, and drop the undo / redo stacks (VS Code <c>_onError</c>).
    /// </summary>
    internal bool UndoFailingInTreeKeepsStateForTest(out string problem)
    {
        lock (_readLock)
        {
            problem = "";
            DocxLiveBody live = _live ?? throw new InvalidOperationException("No live body.");
            if (!live.CanUndo) throw new InvalidOperationException("Nothing to undo.");
            byte[] body = live.Read(0, live.Length);
            string notes = string.Join(";", live.Notes.OrderBy(n => n.Key.Kind).ThenBy(n => n.Key.Id).Select(n => $"{n.Key.Kind}{n.Key.Id}={n.Value}"));
            DocxRandomAccessIndex index = _index!;
            int blocks = _blocks.BlockCount, noteVersion = _noteVersion;
            long[] offsets = Enumerable.Range(0, blocks).Select(b => _blocks.BlockStartOffset(b)).ToArray();
            live.Tree.FailAfterDeleteForTest = () => throw new IOException("forced failure inside the tree");
            bool threw = false;
            try { UndoLocked(); }
            catch (IOException) { threw = true; }
            finally { live.Tree.FailAfterDeleteForTest = null; }
            string notesAfter = string.Join(";", live.Notes.OrderBy(n => n.Key.Kind).ThenBy(n => n.Key.Id).Select(n => $"{n.Key.Kind}{n.Key.Id}={n.Value}"));
            if (!threw) problem = "the forced failure did not surface";
            else if (!live.Read(0, live.Length).AsSpan().SequenceEqual(body)) problem = "the body changed";
            else if (notesAfter != notes) problem = "the held notes changed";
            else if (!ReferenceEquals(_index, index) || _blocks.BlockCount != blocks || Enumerable.Range(0, blocks).Any(b => _blocks.BlockStartOffset(b) != offsets[b])) problem = "the index changed";
            else if (_noteVersion != noteVersion) problem = "the note version moved";
            else if (live.CanUndo || live.CanRedo) problem = "the undo / redo stacks were kept";
            else if (!LiveTreeMatchesIndex(out problem)) { }
            return problem.Length == 0;
        }
    }

    /// <summary>For tests: blocks <paramref name="first"/>..<paramref name="last"/> replaced by raw XML, as a paste's converted blocks are.</summary>
    internal void SpliceBlocksForTest(int first, int last, string xml)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            SpliceBlocksLocked(LiveLocked() ?? throw new InvalidOperationException("No live body."), first, last, xml);
        }
    }

    /// <summary>For tests: block <paramref name="block"/>'s XML as the live body holds it.</summary>
    internal string BlockXmlForTest(int block)
    {
        lock (_readLock) return CurrentBlockXmlLocked(block);
    }

    /// <summary>For tests: a labeller of the document's lists, counting from their start.</summary>
    internal DocxDocumentParts.DocxListLabeller ListLabellerForTest() => _parts.CreateListLabeller();

    /// <summary>For tests: whether the document holds a live (edited) body.</summary>
    internal bool HasLiveBodyForTest { get { lock (_readLock) return _live is not null; } }

    /// <summary>For tests: how many times the live body was scanned whole again (an edit not kept local).</summary>
    internal static int WholeRescansForTest;
    internal static long WholeRescanTicksForTest;

    /// <summary>For tests: one block's XML replaced as typing replaces it (the single-block path), raw (whitespace and all); what it tells.</summary>
    internal DocxBlocksChange[] ReplaceBlockXmlForTest(int block, string xml)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            DocxLiveBody live = LiveLocked() ?? throw new InvalidOperationException("No live body.");
            _told = [];
            try
            {
                ReplaceLiveBlockLocked(live, block, CurrentBlockXmlLocked(block), xml, continuesUndoStep: false);
                return _told.ToArray();
            }
            finally { _told = null; }
        }
    }

    /// <summary>For tests: the live body's first <paramref name="length"/> bytes at the index's start of <paramref name="block"/>.</summary>
    internal string LiveBytesAtBlockForTest(int block, int length)
    {
        lock (_readLock)
        {
            DocxLiveBody live = _live ?? throw new InvalidOperationException("No live body.");
            return live.ReadString(_blocks.BlockStartOffset(block), length);
        }
    }

    /// <summary>For tests: the live body's piece count.</summary>
    internal int LivePieceCountForTest() { lock (_readLock) return _live?.Tree.Snapshot().Length ?? 0; }

    /// <summary>For tests: the live body (made now if needed) and its bytes, to keep a plain model of it from here.</summary>
    internal byte[] ObserveLiveBodyForTest(Action<long, int, byte[]> observer)
    {
        lock (_readLock)
        {
            DocxLiveBody live = LiveLocked() ?? throw new InvalidOperationException("No live body.");
            live.SpliceObserver = observer;
            return live.Read(0, live.Length);
        }
    }

    /// <summary>
    /// For tests: whether the live body reads as <paramref name="model"/> (a plain copy every change was applied to), and a fresh
    /// scan of the model finds the blocks the index and the piece tree have.
    /// </summary>
    internal bool LiveMatchesModel(byte[] model, out string problem)
    {
        lock (_readLock)
        {
            problem = "";
            DocxLiveBody live = _live ?? throw new InvalidOperationException("No live body.");
            if (!live.Read(0, live.Length).AsSpan().SequenceEqual(model)) { problem = $"body {live.Length} bytes differs from the model's {model.Length}"; return false; }
            return IndexMatchesFreshScanLocked(model, out problem);
        }
    }

    /// <summary>For tests: whether the index of the live body answers as a fresh scan of it does (see <see cref="LiveMatchesModel"/>).</summary>
    internal bool LiveIndexMatchesFreshScan(out string problem)
    {
        lock (_readLock)
        {
            DocxLiveBody live = _live ?? throw new InvalidOperationException("No live body.");
            return IndexMatchesFreshScanLocked(live.Read(0, live.Length), out problem);
        }
    }

    private bool IndexMatchesFreshScanLocked(byte[] model, out string problem)
    {
        {
            problem = "";
            var view = new MemoryStream(model, writable: false);
            DocxRandomAccessIndex scanned = DocxRandomAccessIndexBuilder.ReindexBody(view, _parts, _openedIndex!, (_index ?? _openedIndex!).HeaderFooterParts, HeaderFooterPartOfLocked);
            var table = new DocxCompactBlockTable(scanned, view, _parts.CreateListLabeller);
            if (table.BlockCount != _blocks.BlockCount) { problem = $"a fresh scan finds {table.BlockCount} blocks, the index {_blocks.BlockCount}"; return false; }
            if (!scanned.TextLengthGroupTotals.SequenceEqual(_index!.TextLengthGroupTotals)) { problem = "text-length group totals differ from a fresh scan's"; return false; }
            if (!scanned.Headings.SequenceEqual(_index.Headings))
            { problem = "headings differ from a fresh scan's"; return false; }
            if (!scanned.PageAnchors.SequenceEqual(_index.PageAnchors)) { problem = "saved page breaks differ from a fresh scan's"; return false; }
            // range items: open fields at every block, bookmarks, index entries, sections as a fresh scan finds them
            // a counter without \s: its headings may be left out of the kept states (DocxBlockRecordTree.HasNoLevel), they change no number
            string? Told(string? state) => state is null || _index.Records is not { } records ? state
                : System.Text.RegularExpressions.Regex.Replace(state, "([^\u0001-\u0003]+=-?[0-9]+);[1-9]", match =>
                {
                    string name = match.Groups[1].Value.Substring(0, match.Groups[1].Value.LastIndexOf('='));
                    return records.HasNoLevel(name) || match.Index == 0 && name[0] == Fields.WordFieldStack.CountersEntryPrefix && records.HasNoLevel(name.Substring(1)) ? match.Groups[1].Value : match.Value;
                });
            for (int block = 0; block < table.BlockCount; block++)
                if (!string.Equals(Told(scanned.OpenFieldsAt(block)), Told(_index.OpenFieldsAt(block)), StringComparison.Ordinal))
                { problem = $"block {block}: open fields '{_index.OpenFieldsAt(block)}', a fresh scan '{scanned.OpenFieldsAt(block)}'"; return false; }
            if (!scanned.BookmarkNames.SequenceEqual(_index.BookmarkNames) || !scanned.BookmarkBlocks.SequenceEqual(_index.BookmarkBlocks)
                || scanned.BookmarkNames.Any(name => scanned.BlockOfBookmark(name) != _index.BlockOfBookmark(name)))
            { problem = $"bookmarks {string.Join(",", _index.BookmarkBlocks)}, a fresh scan {string.Join(",", scanned.BookmarkBlocks)}"; return false; }
            if (!scanned.CountBlocks.SequenceEqual(_index.CountBlocks) || !scanned.Counts.SequenceEqual(_index.Counts)) { problem = "counted fields differ from a fresh scan's"; return false; }
            if (!scanned.IndexEntries.SequenceEqual(_index.IndexEntries)) { problem = "index entries differ from a fresh scan's"; return false; }
            if (!scanned.SectionLastBlocks.SequenceEqual(_index.SectionLastBlocks)
                || !scanned.SectionFootnoteRules.SequenceEqual(_index.SectionFootnoteRules) || !scanned.SectionEndnoteRules.SequenceEqual(_index.SectionEndnoteRules))
            { problem = $"sections {string.Join(",", _index.SectionLastBlocks)}, a fresh scan {string.Join(",", scanned.SectionLastBlocks)}"; return false; }
            if (!scanned.SectionLayouts.SequenceEqual(_index.SectionLayouts) || !scanned.HeaderFooterParts.SequenceEqual(_index.HeaderFooterParts))
            { problem = $"section layouts {string.Join(" ", _index.SectionLayouts)}, a fresh scan {string.Join(" ", scanned.SectionLayouts)}"; return false; }
            for (int block = 0; block < table.BlockCount; block += 97)
                if (scanned.EstimatedTextLength(block) != _index.EstimatedTextLength(block)) { problem = $"block {block}: estimated text length differs from a fresh scan's"; return false; }
            if (_index.Records is { } records && records.Check() is { } treeProblem) { problem = "block-record tree: " + treeProblem; return false; }
            if (!scanned.NoteReferences.SequenceEqual(_index.NoteReferences)) { problem = $"note references {string.Join(",", _index.NoteReferences.Take(20))}, a fresh scan's {string.Join(",", scanned.NoteReferences.Take(20))}"; return false; }
            for (int block = 0; block < table.BlockCount; block += 89)
                if (!scanned.NoteReferencesInBlocks(block, block + 40).SequenceEqual(_blocks.NoteReferencesInBlocks(block, block + 40).ToArray()))
                { problem = $"note references in blocks {block}..{block + 40} differ from a fresh scan's"; return false; }
            // anchors may sit elsewhere than a fresh scan puts them: each must be at its block's start, with its predecessor's facts
            // (what the spans before it do to the lists is told by the labels below)
            for (int i = 0; i < _index.AnchorCount; i++)
            {
                DocxIndexAnchor anchor = _index.AnchorAt(i);
                int b = anchor.FirstBlock;
                if (anchor.Offset != table.BlockStartOffset(b) || (b > 0 && (anchor.PreviousBlockOffset != table.BlockStartOffset(b - 1)
                    || anchor.PreviousBlockKind != table.BlockKindOf(b - 1) || anchor.PreviousStyleId != table.StyleIdOf(b - 1))))
                { problem = $"anchor {i} (block {b}) is not where its block starts or carries the wrong predecessor"; return false; }
                if (_index.AnchorIndexOf(b) != i) { problem = $"anchor {i}: AnchorIndexOf({b}) = {_index.AnchorIndexOf(b)}"; return false; }
            }
            static string Labels(IDocxBlockTable of, int block) => string.Join(" ", of.ListLabelsOf(block).Select(one => $"{one.Paragraph}:{one.Label.Text}|{one.Label.Context}"));
            for (int block = 0; block < table.BlockCount; block++)
                if (Labels(table, block) is var expected && Labels(_blocks, block) is var found && expected != found)
                { problem = $"block {block}: list labels '{found}', a fresh scan '{expected}'"; return false; }
            for (int block = 0; block < table.BlockCount; block++)
                if (table.BlockTextLengthOf(block) != _blocks.BlockTextLengthOf(block)) { problem = $"block {block}: a text length of {_blocks.BlockTextLengthOf(block)}, a fresh scan {table.BlockTextLengthOf(block)}"; return false; }
            // the numbers of some paragraphs alone, and an item's number as it would be at other places
            var random = new Random(table.BlockCount);
            (int Block, DocxBlockListLabel[] Labels)[] items = Enumerable.Range(0, table.BlockCount).Select(block => (block, table.ListLabelsOf(block))).Where(one => one.Item2.Length > 0).ToArray();
            for (int i = 0; i < 30 && items.Length > 0; i++)
            {
                (int block, DocxBlockListLabel[] all) = items[random.Next(items.Length)];
                int from = random.Next(all[all.Length - 1].Paragraph + 3) - 1, to = from + random.Next(12);
                if (!_blocks.ListLabelsOf(block, from, to).Select(one => (one.Paragraph, one.Label.Context)).SequenceEqual(all.Where(one => one.Paragraph >= from && one.Paragraph < to).Select(one => (one.Paragraph, one.Label.Context))))
                { problem = $"block {block}: the list labels of paragraphs {from}..{to} asked for alone"; return false; }
                (int other, DocxBlockListLabel[] of) = items[random.Next(items.Length)];
                int item = random.Next(all[all.Length - 1].Paragraph + 2), place = random.Next(of[of.Length - 1].Paragraph + 3);
                if (_blocks.ListContextBefore(block, item, other, place) is var here && table.ListContextBefore(block, item, other, place) is var there && here != there)
                { problem = $"paragraph {item} of block {block}, numbered at paragraph {place} of block {other}: '{here}', a fresh scan '{there}'"; return false; }
            }
            // notes: counts and every reference's label (as drawn in its block and as looked up by id) against the fresh scan's
            int footnotes = scanned.NoteReferences.Count(r => r.Kind == WordDocumentNoteKind.Footnote);
            if (NoteCountsLocked() != (footnotes, scanned.NoteReferences.Length - footnotes))
            { problem = $"note counts {NoteCountsLocked()}, a fresh scan ({footnotes}, {scanned.NoteReferences.Length - footnotes})"; return false; }
            var firstBlocks = new List<int>();
            for (int i = 0; i < scanned.SectionLastBlocks.Length; i++) firstBlocks.Add(i == 0 ? 0 : scanned.SectionLastBlocks[i - 1] + 1);
            var scannedNumbering = new WordDocumentNoteNumbering(firstBlocks, scanned.SectionFootnoteRules, scanned.SectionEndnoteRules);
            int ScannedNotesBefore(WordDocumentNoteKind kind, int blockIndex)
            {
                for (int i = scanned.NoteReferences.Length - 1; i >= 0; i--)
                    if (scanned.NoteReferences[i] is var r && r.BlockIndex < blockIndex && r.Kind == kind && r.Number > 0) return r.Number;
                return 0;
            }
            var seen = new HashSet<(WordDocumentNoteKind, int)>();
            foreach (DocxNoteReference reference in scanned.NoteReferences)
            {
                string label = scannedNumbering.Label(reference.Kind, reference.Number, reference.BlockIndex, ScannedNotesBefore);
                _drawingBlock = reference.BlockIndex;
                try
                {
                    if (ResolveNoteLabel(reference.Kind, reference.NoteId) is not { } drawn || drawn.label != label)
                    { problem = $"note {reference.Kind} {reference.NoteId} in block {reference.BlockIndex}: drawn as '{ResolveNoteLabel(reference.Kind, reference.NoteId)?.label}', a fresh scan '{label}'"; return false; }
                }
                finally { _drawingBlock = -1; }
                // by id (the note pane): the first reference to the id (a fresh scan's dictionary keeps the last)
                if (seen.Add((reference.Kind, reference.NoteId)) && scanned.NoteReferences.Count(r => r.Kind == reference.Kind && r.NoteId == reference.NoteId) == 1
                    && ResolveNoteLabel(reference.Kind, reference.NoteId)?.label != label)
                { problem = $"note {reference.Kind} {reference.NoteId}: looked up by id as '{ResolveNoteLabel(reference.Kind, reference.NoteId)?.label}', a fresh scan '{label}'"; return false; }
            }
            for (int block = 0; block < table.BlockCount; block++)
                if (table.BlockStartOffset(block) != _blocks.BlockStartOffset(block) || table.BlockEndOffset(block) != _blocks.BlockEndOffset(block))
                { problem = $"block {block}: a fresh scan {table.BlockStartOffset(block)}..{table.BlockEndOffset(block)}, index {_blocks.BlockStartOffset(block)}..{_blocks.BlockEndOffset(block)}"; return false; }
            return LiveTreeMatchesIndex(out problem);
        }
    }

    /// <summary>
    /// For tests: <see cref="DocxLiveBody.Restore"/> as a failed journal record uses it - the live body's state taken, the
    /// edits made, the state put back and the index made again: the body must read as before and the tree have its blocks.
    /// </summary>
    internal bool LiveRestoreRoundTrip(Action edits, out string problem)
    {
        DocxLiveBody live;
        DocxLiveBody.State state;
        byte[] before, afterOneUndo;
        string history;
        Action<long, int, byte[]>? observer;
        lock (_readLock)
        {
            live = LiveLocked() ?? throw new InvalidOperationException("No live body.");
            observer = live.SpliceObserver;     // the body ends as it began: a test's model of it is left as it is
            live.SpliceObserver = null;
            // what one undo from here gives, then back (the history as it was)
            if (UndoLocked() is null) throw new InvalidOperationException("Nothing to undo before the round trip.");
            afterOneUndo = live.Read(0, live.Length);
            RedoLocked();
            state = live.Snapshot();
            before = live.Read(0, live.Length);
            history = live.HistoryFingerprint();
        }
        string found = "";
        try { bool same = RestoreAndCompare(ref found); problem = found; return same; }
        finally { lock (_readLock) live.SpliceObserver = observer; }

        bool RestoreAndCompare(ref string problem)
        {
        edits();
        lock (_readLock)
        {
            live.Restore(state);
            ReindexLiveLocked();
            if (!live.Read(0, live.Length).AsSpan().SequenceEqual(before)) { problem = "the body differs after the restore"; return false; }
            if (live.HistoryFingerprint() != history) { problem = $"the history differs after the restore: {live.HistoryFingerprint()} vs {history}"; return false; }
            if (!LiveTreeMatchesIndex(out problem)) return false;
            UndoLocked();
            if (!live.Read(0, live.Length).AsSpan().SequenceEqual(afterOneUndo)) { problem = "one undo after the restore does not give what it gave before"; return false; }
            RedoLocked();
        }
        return LiveTreeMatchesIndex(out problem);
        }
    }

    /// <summary>
    /// A live body over the file's <paramref name="body"/>: its blocks from the file's index (<paramref name="opened"/>) through a
    /// block table of its own (the document's tables are replaced, and their views closed, as edits come); inserted blocks
    /// are found as the index pass finds them.
    /// </summary>
    private DocxLiveBody NewLiveBodyLocked(byte[] body, DocxRandomAccessIndex opened)
    {
        DocxLiveBody live = CreateLiveBody(body, opened);
        live.Tree.ChangeLock = _readLock;
        live.StyleSetter = SetCascadeStyle;
        return live;
    }

    private DocxLiveBody CreateLiveBody(byte[] body, DocxRandomAccessIndex opened)
    {
        // The opened body's block starts, chunked, from its index; the open's pass's own array goes.
        DocxChunkedBlockStarts? openedStarts = opened.BlockStarts;
        if (opened.ScannedBlockStartOffsets is not null) opened.DropScannedBlockStartOffsets();
        return new(body, new DocxCompactBlockTable(opened, new MemoryStream(body, writable: false), _parts.CreateListLabeller), inserted => (ScanBlocksAlone(inserted, 0, inserted.LongLength) ?? throw new DocxEditRefusedException("The inserted blocks could not be read.", DocxEditRefusal.Inconsistent)).BlockStartOffsets.Select(offset => (int)offset).ToArray(), openedStarts);
    }

    /// <summary>The live body of a small document, made at its first edit; null in sidecar mode.</summary>
    private DocxLiveBody? LiveLocked()
    {
        if (_live is null && _blockReader.Body is { } body)
        {
            _openedIndex = _index;
            _live = NewLiveBodyLocked(body, _index!);
            _live.NamedIds.Add(_index!.NamedWithoutDefinition);
            TableRowsOfNewBodyLocked();
            TakeCarriedLocked(_live);
            CaptureDefaultDirectionLocked();    // the first edit: a copy that never attached a journal rescues right too
        }
        else if (_live is null && _builder is null && _index is { } index && _blockReader.Package is not null)
        {
            if (index.DocumentEntry.UncompressedSize > DocxLiveBody.MaxBodyLength)
                throw new DocxEditRefusedException("A body over 2 GiB is not edited by paragraphs.", DocxEditRefusal.TooBig);
            // a file replaced since it was opened is not read by this one's checkpoints (they fit no other): with nothing unsaved it is opened again, as at any read
            if (IsFileChangedFrom(index)) throw _edits.HasEdits ? RefusedAsChangedOutside() : new WordDocumentSourceChangedException(FilePath);
            // a big document (sidecar mode): the edited body reads the file's body through a view of its own, the records'
            // original buffer reads block lengths per span (UseRecordsOverSpans) - nothing of the body held, no pass over it
            Stream package = _blockReader.DetachPackage()!;
            _livePackage = package;
            // every read of the view (the records' table and the edited body's original buffer share it) under one lock,
            // after the outside-change check
            var view = new DocxCheckedView(DocxEntryInflation.OpenView(package, index.DocumentEntry, index.Checkpoints), () => { if (IsFileChangedFrom(index)) throw RefusedAsChangedOutside(); });
            var table = new DocxCompactBlockTable(index, view, _parts.CreateListLabeller);
            bool recordsSet = index.UseRecordsOverSpans(table);
            _openedIndex = index;
            // the document's start tags up to the body (namespace declarations; a few KB): kept for the edited-text rescue
            long bodyStart = table.BlockCount > 0 ? table.BlockStartOffset(0) : 0;
            if (bodyStart is > 0 and <= 1 << 20)
            {
                var head = new byte[bodyStart];
                view.Position = 0;
                for (int read = 0, got; read < head.Length; read += got)
                    if ((got = view.Read(head, read, head.Length - read)) <= 0) throw new EndOfStreamException("The document ended before its body.");
                _documentHead = head;
            }
            _live = new DocxLiveBody(DocxOriginalBodyBuffer.OverView(view, view.Length, table, index.BlockStarts), BlockStartsOfInserted, view.Inner);
            _live.NamedIds.Add(index.NamedWithoutDefinition);
            TableRowsOfNewBodyLocked();
            _live.Tree.ChangeLock = _readLock;
            _live.StyleSetter = SetCascadeStyle;
            DocxCarriedHistory? carried = TakeCarriedLocked(_live);
            CaptureDefaultDirectionLocked();
            // run edits held as block overlays go into the edited body, one undo step a block (their own undo order is not
            // kept): each is the typing path's local update (one block replaced, its index shifted). The overlays are dropped
            // only once every one went in; a failure puts the document back on the file with its overlays.
            if (_edits.HasEdits)
            {
                var overlays = _edits.EditedBlocks.Select(block => (block, Xml: Encoding.UTF8.GetString(_edits.EditedBlock(block)!))).ToList();
                _blockReader.Edits = null;
                int taken = 0;
                try
                {
                    foreach (var (block, xml) in overlays)
                    {
                        if (taken++ == FailOverlayMigrationAtForTest) throw new IOException("Test: the overlay migration fails here.");
                        ReplaceLiveBlockLocked(_live, block, BodyBlockXmlLocked(block), xml, continuesUndoStep: false);
                    }
                    // journaled as every change is (all or nothing): a failed write takes the migration back below
                    if (_journal is not null && !_replaying) { _journal.AppendChange(WithHeldAtStart([new DocxEditJournalOverlaysTaken()])); _live.MarkHeldJournaled(); }
                }
                catch
                {
                    // back to the file read through its own reader, the overlays held as before: the index's records over the
                    // edited body's view taken back and the view closed (the package stays open: the new reader owns it)
                    _live = null;
                    _carried = carried;
                    if (recordsSet) index.DropRecordsOverSpans();
                    UseLiveIndexLocked(index, DocxBlockXmlReader.OverPackage(package, index, _parts));
                    _livePackage = null;
                    _documentHead = null;
                    _blockReader.Edits = _edits;
                    view.Dispose();
                    MigrationViewDisposedForTest = true;
                    throw;
                }
                _edits.Clear();
            }
        }
        return _live;
    }

    /// <summary>The waiting history (<see cref="_carried"/>) put into the edited body just made; returns it.</summary>
    private DocxCarriedHistory? TakeCarriedLocked(DocxLiveBody live)
    {
        if (_carried is not { } carried) return null;
        _carried = null;
        long began = System.Diagnostics.Stopwatch.GetTimestamp();
        try { live.TakeCarried(carried); }
        catch { carried.Dispose(); throw; }
        CarryTicksForTest += System.Diagnostics.Stopwatch.GetTimestamp() - began;
        return carried;
    }

    /// <summary>A new file for old text the undo history holds (<see cref="DocxCarriedHistory"/>), beside the edit journal; deleted when closed. Null without a journal.</summary>
    private Stream? OpenHistoryFile() => _journal is not { } journal ? null : NewHistoryFile(journal.JournalPath);

    internal static Stream NewHistoryFile(string journalPath) =>
        new FileStream(journalPath + HistoryFileMark + Guid.NewGuid().ToString("N"), FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 1 << 16, FileOptions.DeleteOnClose);

    /// <summary>For tests: the time spent on making histories ready for the saved file and taking them over, in Stopwatch ticks.</summary>
    internal static long CarryTicksForTest;

    /// <summary>For tests: <see cref="DocxLiveBody.HeldBytesForTest"/>.</summary>
    internal (long Bytes, long InFile) HeldHistoryForTest => _live?.HeldBytesForTest ?? default;

    private const string HistoryFileMark = ".undo-";

    /// <summary>Files <see cref="OpenHistoryFile"/> made, of any document, that a power cut left; one in use, here or in another process, is kept (it does not open).</summary>
    private static void DeleteLeftHistoryFiles(string journalPath)
    {
        string folder = Path.GetDirectoryName(journalPath)!;
        if (!Directory.Exists(folder)) return;      // made by the first record
        foreach (string file in Directory.GetFiles(folder, "*" + HistoryFileMark + "*"))
            try { new FileStream(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None, 1, FileOptions.DeleteOnClose).Dispose(); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }      // in use
    }

    /// <summary>
    /// For tests: whether the document.xml body is held whole in memory (a byte array, or a live body over one) or read
    /// from the file in windows, and its size in bytes.
    /// </summary>
    internal (bool WholeBodyHeld, long BodyBytes) BodyHoldingForTest
    {
        get
        {
            lock (_readLock)
            {
                if (_live is { } live) return (!live.IsOverFile, live.Length);
                if (_blockReader.Body is { } body) return (true, body.LongLength);
                return (false, _index?.DocumentEntry.UncompressedSize ?? -1);
            }
        }
    }

    /// <summary>For tests: the bytes edits wrote into the live body's buffers so far.</summary>
    internal long BytesWrittenForTest { get { lock (_readLock) return _live?.Tree.BytesWritten ?? 0; } }

    /// <summary>For tests: the bytes the last change (top of the undo stack) took out and put in; (0, 0) when none.</summary>
    internal (long Removed, long Inserted) LastChangeBytesForTest
    {
        get { lock (_readLock) return _live?.NextUndo is { } top ? (top.Removed.Length, top.Inserted.Length) : (0, 0); }
    }

    /// <summary>A big document's start tags up to its body (read when its editing began), for <see cref="SaveEditedTextAsCopy"/>.</summary>
    private byte[]? _documentHead;

    /// <summary>For tests: a failed overlay migration closed its view.</summary>
    internal static bool MigrationViewDisposedForTest;

    /// <summary>For tests: whether the index holds block records (none after a failed migration of a big document).</summary>
    internal bool HasBlockRecordsForTest { get { lock (_readLock) return _index?.HasBlockRecords ?? false; } }

    /// <summary>For tests: the bytes of the file held of the edited blocks (<see cref="DocxLiveBody.EditedText"/>).</summary>
    internal long HeldOfFileBytesForTest { get { lock (_readLock) return _live?.HeldOfFileBytesForTest ?? 0; } }

    /// <summary>For tests: whether the start tags for the edited-text rescue are held.</summary>
    internal bool HoldsDocumentHeadForTest { get { lock (_readLock) return _documentHead is not null; } }

    /// <summary>For tests: the overlay migration fails before taking this many overlays (-1: never).</summary>
    internal static int FailOverlayMigrationAtForTest = -1;

    /// <summary>The edit journal's file (null: none attached): where a big document's edits stay when its file changed outside.</summary>
    public string? EditJournalPath { get { lock (_readLock) return _journal?.JournalPath; } }

    /// <summary>
    /// A big document's edited body reads its unedited text from the file: when the file changed outside since it was opened
    /// (another length or write time, or gone), nothing more is read from it, edited or saved over it -
    /// <see cref="DocxEditRefusedException"/> with <see cref="DocxEditRefusal.ChangedOutside"/>. Checked before each edit and
    /// before each read of the file's body.
    /// </summary>
    private void ThrowIfBigBodyChangedOutside()
    {
        if (_live is { IsOverFile: true } && _openedIndex is { } opened && IsFileChangedFrom(opened)) throw RefusedAsChangedOutside();
    }

    /// <summary>Whether the file is another than <paramref name="opened"/> is of (another length or write time, or gone).</summary>
    private bool IsFileChangedFrom(DocxRandomAccessIndex opened)
    {
        try
        {
            var file = new FileInfo(FilePath);
            return !file.Exists || file.Length != opened.SourceFileLength
                   || file.LastWriteTimeUtc.Ticks is var ticks && ticks != opened.SourceLastWriteTicksUtc && !IsWrittenAgainAsItWas(ticks);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { return true; }
    }

    private DocxEditRefusedException RefusedAsChangedOutside() => new(
        "This big document's file changed outside while it was edited: its unedited text is read from the file, so it is not edited, read or saved over any more. "
        + "The edits are kept in the edit journal" + (_journal is { } journal ? " (" + journal.JournalPath + ")" : "")
        + "; their text can be saved to a new file.", DocxEditRefusal.ChangedOutside) { KeptAt = _journal?.JournalPath };

    /// <summary>
    /// With nothing unsaved, a file another program changed since it was opened is <see cref="WordDocumentSourceChangedException"/>: the host opens it
    /// again and edits that. Called before an edit, undo or redo: a body held in memory reads nothing from the file, so nothing else would notice.
    /// VS Code: textFileEditorModelManager.ts <c>onDidFilesChange</c> resolves a model again that is not dirty, never a dirty one. A file that is gone is
    /// not a changed one. The journal goes: its records come back to the text of the file that was, which is no unsaved work.
    /// </summary>
    public void ThrowIfChangedOutsideUnedited()
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            if (HasEdits || (_openedIndex ?? _index) is not { } opened) return;
            var file = new FileInfo(FilePath);
            if (!file.Exists || (file.Length, file.LastWriteTimeUtc.Ticks) == (opened.SourceFileLength, opened.SourceLastWriteTicksUtc)) return;
            if (file.Length == opened.SourceFileLength && IsWrittenAgainAsItWas(file.LastWriteTimeUtc.Ticks)) return;
            if (_journal is { State: not DocxEditJournalState.ChangedOutside } journal) journal.Discard();      // (that one's edits wait for the host's answer)
            throw new WordDocumentSourceChangedException(FilePath);
        }
    }

    /// <summary>
    /// The file this document reads, by its parts (<see cref="DocxPackageDirectory.Hash"/>; not known: by its size and write time): another opening with the same one reads
    /// the same text. Null while the index is being made.
    /// </summary>
    public string? FileStamp
    {
        get
        {
            lock (_readLock)
            {
                if ((_openedIndex ?? _index) is not { } opened) return null;
                byte[]? parts = _openedDirectory;
                try
                {
                    // (no longer the file read: what it holds now is not this document's)
                    if (parts is null && DocxPackageDirectory.Hash(FilePath) is { } now && CurrentStamp() == (opened.SourceFileLength, opened.SourceLastWriteTicksUtc)) parts = now;
                }
                catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }
                return parts is null ? FormattableString.Invariant($"{opened.SourceFileLength}.{opened.SourceLastWriteTicksUtc}") : Convert.ToBase64String(parts);
            }
        }
    }

    /// <summary>
    /// The rescue for a big document whose file changed outside while edited: the text of the blocks the edits changed, whole
    /// (of a table, the rows changed: <see cref="DocxLiveBody.EditedText"/>), goes into a plain new .docx <paramref name="copyPath"/>
    /// (paragraphs, tabs, breaks, right-to-left kept; formatting not). Only what is held is read - nothing from the file.
    /// The edits stay held, and in the journal. False, and no file: there is no text in what was changed (paragraphs deleted whole, or emptied).
    /// </summary>
    public bool SaveEditedTextAsCopy(string copyPath)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            if (string.Equals(Path.GetFullPath(copyPath), Path.GetFullPath(FilePath), StringComparison.OrdinalIgnoreCase))
                throw new DocxEditRefusedException("The edited text is saved to a new file, never over the document itself.");
            if (_live is not { } live) throw new DocxEditRefusedException("No paragraph edits are held: there is no edited text to save.");
            // the blocks go into the document's own start tags (their namespace declarations), read when editing began; the
            // edited blocks are streamed to the copy, never gathered into one array
            byte[] head = _documentHead ?? Encoding.UTF8.GetBytes("<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>");
            var segments = new List<(DocxPieceBuffer? Buffer, long Start, long Length, byte[]? Bytes)> { (null, 0, head.Length, head) };
            segments.AddRange(live.EditedText());
            byte[] tail = Encoding.UTF8.GetBytes("</w:body></w:document>");
            segments.Add((null, 0, tail.Length, tail));
            using (var looked = new DocxSegmentStream(segments))      // up to the first text
                if (!DocxPlainTextPackage.ParagraphsOf(looked).Any(paragraph => !string.IsNullOrWhiteSpace(paragraph.Text))) return false;
            using var edited = new DocxSegmentStream(segments);
            DocxPlainTextPackage.Write(copyPath, edited, _defaultRightToLeft);
            return true;
        }
    }

    /// <summary>The package stream a big document's edited body reads the file through (taken from its first block reader); disposed with the document.</summary>
    private Stream? _livePackage;

    private int[] BlockStartsOfInserted(byte[] inserted) =>
        (ScanBlocksAlone(inserted, 0, inserted.LongLength) ?? throw new DocxEditRefusedException("The inserted blocks could not be read.", DocxEditRefusal.Inconsistent)).BlockStartOffsets.Select(offset => (int)offset).ToArray();

    /// <summary>
    /// A text edit of one block of the live body (typing): when only its run texts changed - every tag but runs, run
    /// properties and texts the same - nothing the index knows of the other blocks changed, so the index is shifted
    /// (<see cref="DocxRandomAccessIndex.Rebased"/>, as after a save, step 4) and only this block is read again: its
    /// text length, heading and saved page breaks. No scan of the body: typing costs the same in any document size.
    /// Anything else (a break, a field, a note reference came or went; a block inside a field spanning paragraphs) scans
    /// the body again.
    /// </summary>
    private void ReplaceLiveBlockLocked(DocxLiveBody live, int blockIndex, string current, string edited, bool continuesUndoStep)
    {
        edited = DocxLiveBody.TrimLeadingBodyWhitespace(edited);     // once, before the body and the index see the bytes
        DocxRandomAccessIndex old = _index!;
        long start = _blocks.BlockStartOffset(blockIndex), end = _blocks.BlockEndOffset(blockIndex);
        CheckTreeBounds(live, blockIndex, blockIndex, start, end, "typing");
        int oldTextLength = _blocks.BlockTextLengthOf(blockIndex);
        // a field code's text, a section break or the first letter of (last out of) a list paragraph that ends a section: the splice
        // path decides (counters, layouts); the fast path keeps the block's bookmarks and index entries from its own scan
        bool endsSection = current.Contains("sectPr", StringComparison.Ordinal);
        if ((endsSection && ChangesSectionEndItem(current, edited)) || !SameShapeExceptRunTexts(current, edited) || old.OpenFieldStackAt(blockIndex) is not null
            || (endsSection && !SameSectionProperties(current, edited)) || HoldsFieldMarkup(Encoding.UTF8.GetBytes(current)) || HoldsFieldMarkup(Encoding.UTF8.GetBytes(edited)))
        {
            SpliceBlocksLocked(live, blockIndex, blockIndex, edited, continuesStep: continuesUndoStep);
            return;
        }
        // only what changed is written and named by the undo step (VS Code: the operation's own range, pieceTreeTextBuffer.ts _doApplyEdits)
        byte[] held = live.Read(start, end - start), made = Encoding.UTF8.GetBytes(edited);
        (int same, int sameEnd) = DocxLiveBody.SameEnds(held, made, leaves: 1);
        if (same == 0 || sameEnd == 0) live.Replace(start, end, edited, blockIndex, continuesUndoStep);
        else live.ReplaceInside(start, end, start + same, end - sameEnd, made.AsSpan(same, made.Length - same - sameEnd).ToArray(), blockIndex, continuesUndoStep);
        live.MarkLastBlocks(1, 1);
        ShiftLiveIndexLocked(live, blockIndex, start, end, Encoding.UTF8.GetBytes(edited), oldTextLength);
        TellLettersLocked(blockIndex, edited, current);
    }

    /// <summary>
    /// Whether a changed paragraph that ends a section became an item of its list, or stopped being one: its first letter typed, its
    /// last one deleted. The items after it are then numbered again. Any other paragraph is told by its bytes, without a scan.
    /// </summary>
    private bool ChangesSectionEndItem(string before, string after) =>
        (before.Contains("<w:sectPr", StringComparison.Ordinal) || after.Contains("<w:sectPr", StringComparison.Ordinal))
        && ChangesSectionEndItem(Encoding.UTF8.GetBytes(before), Encoding.UTF8.GetBytes(after));

    private bool ChangesSectionEndItem(ReadOnlySpan<byte> before, ReadOnlySpan<byte> after) =>
        DocxTextOnlyChanges.MayChangeSectionEndItem(before, after) && !CountsAloneLocked(before).CountsAs(CountsAloneLocked(after));

    /// <summary>What a block counts in its lists, read alone.</summary>
    private DocxListLabelTable CountsAloneLocked(ReadOnlySpan<byte> block) => ScanBlocksAlone(block.ToArray(), 0, block.Length)!.ListLabels;

    /// <summary>
    /// The index after one block's run texts changed (bytes [<paramref name="start"/>, <paramref name="end"/>) are now
    /// <paramref name="newBytes"/>): shifted, and only this block read again. No scan of the body.
    /// </summary>
    private void ShiftLiveIndexLocked(DocxLiveBody live, int blockIndex, long start, long end, byte[] newBytes, int oldTextLength)
    {
        DocxRandomAccessIndex old = _index!;
        long delta = newBytes.LongLength - (end - start);
        long Shift(long offset) => offset > start ? offset + delta : offset;
        if (old.RecordsForEdit() is { } records)
        {
            // the block's record replaced in the tree (O(log n)); the index's lists are made from the tree at their next ask
            DocxBodyBlockScanner alone = ScanBlocksAlone(newBytes, start, start + newBytes.LongLength)
                                         ?? throw new DocxEditRefusedException("The edited block could not be read.", DocxEditRefusal.Inconsistent);
            DocxRandomAccessIndex shifted = old.Rebased(old.SourceFileLength, old.SourceLastWriteTicksUtc, old.DocumentEntry, old.Checkpoints, Shift,
                                                        null, null, null, old.FootnotesPart, old.EndnotesPart).WithRecords(records);
            // its text length is what the scan alone counted, as for blocks put in: the table reads a span up to where the records say it ends,
            // and they say so only once the block's new record is in
            records.Replace(blockIndex, 1, new DocxBlockRecordTree.NewBlocks([alone.BlockTextLengths[0]], [newBytes.LongLength], alone.Headings.Where(h => h.BlockIndex == 0),
                alone.PageAnchors.Where(p => p.BlockIndex == 0),
                alone.NoteReferences.Where(n => n.BlockIndex == 0).Select(n => new DocxBlockRecordTree.NoteRecord(0, n.Kind, n.NoteId, n.Number > 0)), [],
                alone.BookmarkNames.Select(name => (0, name)), alone.IndexEntries.Select(FieldLookups.ParseEntry).Select(e => (0, e.code)),
                records.SectionAt(blockIndex) is { } section ? [section with { Record = 0 }] : null,
                Counts: alone.CountBlocks.Zip(alone.Counts, (block, count) => (block, count))));
            shifted = shifted.WithRecords(records);
            UseLiveIndexLocked(shifted, DocxBlockXmlReader.OverLiveBody(live, shifted, _parts, _blockReader), (blockIndex, 1, 1));
            return;
        }
        (WordDocumentHeading[] headings, WordDocumentPageAnchor[] pageAnchors) =
            BlockFactsAfterEdits(old, [new EditedBlockShape(blockIndex, start, end, newBytes, oldTextLength)]);
        int[] totals = (int[])old.TextLengthGroupTotals.Clone();
        DocxRandomAccessIndex index = old.Rebased(old.SourceFileLength, old.SourceLastWriteTicksUtc, old.DocumentEntry, old.Checkpoints, Shift,
                                                  totals, headings, pageAnchors, old.FootnotesPart, old.EndnotesPart);
        DocxBlockXmlReader reader = DocxBlockXmlReader.OverLiveBody(live, index, _parts, _blockReader);
        // Rebased keeps this very array: the block's new text length, by the table the reader uses.
        int newTextLength = reader.Table.BlockTextLengthOf(blockIndex);
        totals[blockIndex / DocxRandomAccessIndex.TextLengthGroupSize] += newTextLength - oldTextLength;
        UseLiveIndexLocked(index, reader, (blockIndex, 1, 1));
    }

    /// <summary>
    /// For tests (and always in a Debug build): every splice's byte range, taken from the index's block table, is checked
    /// against the piece tree's own block bounds before the body changes, and every index swapped in (an edit, undo / redo,
    /// a journal replay, a whole rescan) against the tree at the blocks it changed. O(log n) each.
    /// </summary>
    internal static bool VerifiesTreeBoundsForTest;

    /// <summary>For tests: how many journal replays stopped at a record that did not apply (the rest of the journal dropped).</summary>
    internal static int ReplayRecordsNotAppliedForTest;

    /// <summary>For tests: the next replayed record of this document fails as one that does not apply / as a failed tree-bounds check (per document, so parallel tests cannot cross-fire).</summary>
    internal bool FailNextReplayRecordForTest, FailNextReplayTreeBoundsForTest;

    /// <summary>For tests: how many times TreeBlocksMatchIndexLocked compared against a rescan's own block starts (no span scan).</summary>
    internal static int TreeMatchFromScannedStartsForTest;

    private static bool VerifiesTreeBounds =>
#if DEBUG
        true;
#else
        VerifiesTreeBoundsForTest;
#endif

    /// <summary>Blocks first..last are bytes [start, end) in the tree as in the index (see <see cref="VerifiesTreeBoundsForTest"/>).</summary>
    private static void CheckTreeBounds(DocxLiveBody live, int first, int last, long start, long end, string where)
    {
        if (!VerifiesTreeBounds) return;
        DocxPieceTree tree = live.Tree;
        if (tree.BlockStartOffset(first) != start || tree.BlockEndOffset(last) != end)
            throw new DocxTreeBoundsException($"{where}: blocks {first}..{last} are {start}..{end} in the index, {tree.BlockStartOffset(first)}..{tree.BlockEndOffset(last)} in the piece tree.");
    }

    /// <summary>
    /// Replaces blocks <paramref name="first"/>..<paramref name="last"/> of the live body with <paramref name="xml"/> (one undo
    /// step, <see cref="DocxLiveBody.Replace"/>) and brings the index up to date: locally (<see cref="TryIndexSpliceLocked"/>)
    /// when nothing in the old or new blocks reaches other blocks, else by scanning the body again.
    /// </summary>
    private void SpliceBlocksLocked(DocxLiveBody live, int first, int last, string xml, bool continuesStep = false, bool joinable = true,
                                    (WordDocumentNoteKind kind, int id, string xml)? note = null)
    {
        long start = _blocks.BlockStartOffset(first), end = _blocks.BlockEndOffset(last);
        CheckTreeBounds(live, first, last, start, end, "splice");
        xml = DocxLiveBody.TrimLeadingBodyWhitespace(xml);     // once, before the body and the index see the bytes
        long insertedLength = Encoding.UTF8.GetByteCount(xml);
        bool oldLists = false;
        string? openFields = null;
        CarriedSection[]? oldSections = null;
        bool local = IsLocalLocked(live, first, last, end - start, insertedLength, out oldLists, out openFields, out oldSections);
        Telling? telling = TellBeforeLocked(live, first, last, start, end, null, xml);
        // one change of the body and the note together: one undo step (VS Code's pushEditOperations: one batch, one event)
        long versionBefore = live.Tree.Version;
        if (note is { } made) live.Replace(start, end, xml, first, made.kind, made.id, made.xml);
        else live.Replace(start, end, xml, first, continuesStep, joinable);
        IndexAfterSpliceOrTakeBackLocked(live, first, last, start, end, insertedLength, local, oldLists, openFields, oldSections, versionBefore: versionBefore);
        TellAfterLocked(live, telling);
    }

    /// <summary>
    /// <see cref="SpliceBlocksLocked"/> for bytes [<paramref name="from"/>, <paramref name="to"/>) inside one block, a table: only they are written and named by the undo step;
    /// the index reads the block again.
    /// </summary>
    private void SpliceInsideLocked(DocxLiveBody live, int block, long from, long to, byte[] bytes, bool continuesStep, bool joinable)
    {
        long start = _blocks.BlockStartOffset(block), end = _blocks.BlockEndOffset(block), insertedLength = end - start - (to - from) + bytes.LongLength;
        CheckTreeBounds(live, block, block, start, end, "splice inside");
        bool local = IsLocalLocked(live, block, block, end - start, insertedLength, out bool oldLists, out string? openFields, out CarriedSection[]? oldSections);
        Telling? telling = _told is null ? null
            : TellBeforeLocked(live, block, block, start, end, null, live.ReadString(start, from - start) + Encoding.UTF8.GetString(bytes) + live.ReadString(to, end - to));
        long versionBefore = live.Tree.Version;
        live.ReplaceInside(start, end, from, to, bytes, block, continuesStep, joinable);
        IndexAfterSpliceOrTakeBackLocked(live, block, block, start, end, insertedLength, local, oldLists, openFields, oldSections, versionBefore: versionBefore);
        TellAfterLocked(live, telling);
    }

    /// <summary>
    /// <see cref="SpliceBlocksLocked"/> for a range edit whose new blocks a <see cref="DocxPieceRunBuilder"/> wrote: the run goes
    /// in as pieces, and the index is brought up to date reading it in chunks. The tree's block count must then be the index's
    /// (the builder was told where blocks start): else the change is taken back and refused.
    /// </summary>
    /// <param name="texts">Given when the new blocks differ from the old ones in their texts only: the index follows from it.</param>
    /// <summary>
    /// The last edit's, undo's or redo's stages and their milliseconds ("find=12.3ms edit=40.1ms journal=3.0ms"), measured under the
    /// document's lock: for the host's timing log (the live test's Replace All speed), nothing else.
    /// </summary>
    public string LastEditStages { get; private set; } = "";

    private readonly System.Text.StringBuilder _stages = new();
    private readonly System.Diagnostics.Stopwatch _stageWatch = new();

    private void StartStages()
    {
        _stages.Clear();
        _stageWatch.Restart();
    }

    /// <summary>The time since the last stage, logged as <paramref name="name"/>'s.</summary>
    private void Stage(string name)
    {
        _stages.Append(name).Append('=').Append(_stageWatch.Elapsed.TotalMilliseconds.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture)).Append("ms ");
        _stageWatch.Restart();
    }

    private void SpliceRunLocked(DocxLiveBody live, int first, int last, DocxPieceRunBuilder builder, DocxTextOnlyChanges? texts = null, int[]? changedBlocks = null, bool keepsSections = false, DocxReplacedRun? run = null,
                                 DocxReplacedRun.Known? known = null)
    {
        long start = _blocks.BlockStartOffset(first), end = _blocks.BlockEndOffset(last);
        CheckTreeBounds(live, first, last, start, end, "range splice");
        // the size limit before Finish adds the builder's buffers to the tree
        live.ThrowIfTooLong(live.Length - (end - start) + builder.Length);
        DocxPieceRun inserted = builder.Finish();
        bool oldLists = false;
        string? openFields = null;
        CarriedSection[]? oldSections = null;
        GroupFacts[]? groups = run is null ? null : FactsOfGroupsLocked(live, run, isUndone: false, known);
        bool local = texts is null && groups is null && IsLocalLocked(live, first, last, end - start, inserted.Length, out oldLists, out openFields, out oldSections);
        Telling? telling = TellBeforeLocked(live, first, last, start, end, inserted, null, texts, keepsSections);
        long versionBefore = live.Tree.Version;
        Stage("spliceStart");
        live.ReplaceRun(start, end, inserted, first, keepsSections);
        Stage("tree");
        IndexAfterSpliceOrTakeBackLocked(live, first, last, start, end, inserted.Length, local, oldLists, openFields, oldSections,
                                         failForTest: FailNextRunIndexUpdateForTest, versionBefore: versionBefore, texts: texts, run: run, groups: groups, known: known);
        Stage("index");
        FailNextRunIndexUpdateForTest = false;
        // the builder was told where blocks start: the tree's blocks in the new range must be where the index found them
        bool mismatch = MismatchNextRunBlocksForTest;
        MismatchNextRunBlocksForTest = false;
        if (mismatch || !TreeBlocksMatchIndexLocked(live, first, start + inserted.Length))
        {
            // taken back as an undo (local where the change was), then dropped from the redo stack. When the undo itself fails
            // (the file changed outside while the blocks were read), the body is put back to before the change all the same
            // (taken back directly when the undo did not get to it), the redo stack restored, the index scanned again where
            // it can be, and the refusal carries the undo's reason.
            long versionChanged = live.Tree.Version;
            DocxEditRefusal reason = DocxEditRefusal.Other;
            try
            {
                if (FailNextMismatchUndoForTest) { FailNextMismatchUndoForTest = false; throw new DocxEditRefusedException("Test: the take-back undo fails.", DocxEditRefusal.ChangedOutside); }
                UndoOrRedoLocked(live, live.NextUndo, undo: true, live.Undo);
                live.DropRedoTop();
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                reason = e is DocxEditRefusedException refused ? refused.Reason : DocxEditRefusal.ChangedOutside;
                if (live.Tree.Version == versionChanged) live.TakeBackLast();     // the undo did not reach the body
                else live.DropRedoTop();
                live.Tree.RestoreVersion(versionBefore);
                try { ReindexLiveLocked(); }
                catch (Exception again) when (again is not OutOfMemoryException) { }   // the file is gone or changed: the host reopens it (every read refuses meanwhile)
            }
            finally { live.RestoreClearedRedo(); }
            throw reason != DocxEditRefusal.ChangedOutside
                ? new DocxEditRefusedException("The edit's new blocks were not where they were expected: it is not made.", DocxEditRefusal.Inconsistent)
                : new DocxEditRefusedException("The edit's new blocks were not where they were expected, and the file changed outside: it is not made.", reason) { KeptAt = _journal?.JournalPath };
        }
        if (changedBlocks is not null && live.CanUndo) live.MarkLastChangedBlocks(changedBlocks);
        TellAfterLocked(live, telling, changedBlocks);
        Stage("told");
    }

    /// <summary>
    /// Whether the tree's block count is the index's, and the tree's blocks from <paramref name="first"/> up to the end of the
    /// new bytes (<paramref name="newEnd"/>) start and end where the index has them: O(new blocks · log n).
    /// </summary>
    private bool TreeBlocksMatchIndexLocked(DocxLiveBody live, int first, long newEnd)
    {
        DocxPieceTree tree = live.Tree;
        if (tree.BlockCount != _blocks.BlockCount) return false;
        // after a change of texts, or of a few blocks with many texts, over much of the body: both lists walked once, side by side. A block alone is found in
        // O(log n), four descents a block here, so past an eighth of the blocks the walk is the shorter way
        if (live.NextUndo is { } changed && (changed.Texts is not null || changed.Run is not null) && changed.InsertedBlocks > tree.BlockCount / 8 && _index!.Records is { } records)
        {
            using IEnumerator<long> known = records.BlockStarts().GetEnumerator();
            foreach (long start in tree.BlockStarts())
                if (!known.MoveNext() || known.Current != start) return false;
            return !known.MoveNext() && _index.BodyEndOffset == records.OffsetOf(records.BlockCount) && tree.BlockEndOffset(tree.BlockCount - 1) == _index.BodyEndOffset;
        }
        // an index just made by a whole rescan holds every block start its pass found: compared from there (the block
        // table would find each start by scanning its span again, a second pass over the body)
        // (after a local splice the index is a new one without them: the table, over the few new blocks)
        long[]? scanned = _index!.ScannedBlockStartOffsets is { } starts && starts.Length == tree.BlockCount ? starts : null;
        if (scanned is not null) Interlocked.Increment(ref TreeMatchFromScannedStartsForTest);
        for (int block = first; block < tree.BlockCount; block++)
        {
            long at = scanned?[block] ?? _blocks.BlockStartOffset(block);
            long end = block + 1 >= tree.BlockCount ? _blocks.BlockEndOffset(block)
                       : scanned?[block + 1] ?? _blocks.BlockEndOffset(block);
            if (tree.BlockStartOffset(block) != at || tree.BlockEndOffset(block) != end) return false;
            if (at >= newEnd) break;
        }
        return true;
    }

    /// <summary>
    /// <see cref="IndexAfterSpliceLocked"/>; when it throws (the file changed outside while its text was read, say), the change is
    /// taken back from the body and the undo stack, so the body and the history stay what the index describes.
    /// </summary>
    private void IndexAfterSpliceOrTakeBackLocked(DocxLiveBody live, int first, int last, long start, long end, long insertedLength, bool local, bool oldLists,
                                                  string? openFields, CarriedSection[]? oldSections,
                                                  bool failForTest = false, long? versionBefore = null, DocxTextOnlyChanges? texts = null,
                                                  DocxReplacedRun? run = null, GroupFacts[]? groups = null, DocxReplacedRun.Known? known = null)
    {
        long versionAfter = live.Tree.Version;
        // the index before: a local update builds a new index (WithBlocksReplaced) but changes the block records it shares in
        // place, as the last step; a whole rescan builds one on the side; either is swapped in at the end (UseLiveIndexLocked)
        DocxRandomAccessIndex? indexBefore = _index;
        DocxBlockRecordTree? recordsBefore = indexBefore?.Records;
        long recordsVersion = recordsBefore?.Version ?? 0;
        try
        {
            if (failForTest) throw new DocxEditRefusedException("Test: the index update fails.", DocxEditRefusal.ChangedOutside);
            if (texts is not null && IndexAfterTextsLocked(live, texts, isUndone: false, first, last))
            {
                live.MarkLastBlocks(last - first + 1, last - first + 1);
                live.MarkLastTexts(texts);
            }
            else if (groups is not null && IndexAfterRunLocked(live, run!, groups, isUndone: false, first, last, known: known))
            {
                live.MarkLastBlocks(last - first + 1, last - first + 1 + run!.BlockDelta);
                live.MarkLastRun(run);
            }
            else IndexAfterSpliceLocked(live, first, last, start, end, insertedLength, local, oldLists, openFields, oldSections);
        }
        catch
        {
            // the index still describes the body before the change (its reader's views were made at that version): the body
            // goes back to it, version and all, so those views read again
            live.TakeBackLast();
            if (live.Tree.Version > versionAfter && versionBefore is { } before) live.Tree.RestoreVersion(before);
            // a failure after the shared records changed (or after the new index was swapped in): the old index no longer
            // describes the body, so one is built again from the body as it is now (a whole scan, only on this failure)
            if (!ReferenceEquals(_index, indexBefore) || recordsBefore is not null && recordsBefore.Version != recordsVersion)
            {
                IndexRebuiltAfterFailureForTest++;
                try { ReindexLiveLocked(); }
                catch (Exception again) when (again is not OutOfMemoryException) { }   // the file is gone or changed: the host reopens it
            }
            throw;
        }
    }

    /// <summary>The index after blocks <paramref name="first"/>..<paramref name="last"/> changed in their texts only; false (nothing changed) when it has no records.</summary>
    private bool IndexAfterTextsLocked(DocxLiveBody live, DocxTextOnlyChanges texts, bool isUndone, int first, int last)
    {
        if (_index!.WithTextsChanged(texts, isUndone) is not { } index) return false;
        UseLiveIndexLocked(index, DocxBlockXmlReader.OverLiveBody(live, index, _parts, _blockReader), (first, last - first + 1, last - first + 1));
        return true;
    }

    /// <summary>What <see cref="BlocksStayLocalLocked"/> tells of a group's blocks before they are changed.</summary>
    private readonly record struct GroupFacts(bool ListItems, string? OpenFields, CarriedSection[]? Sections);

    /// <summary>Of each group of <paramref name="run"/>, before the change is made or taken back; null: one of them reaches other blocks.</summary>
    private GroupFacts[]? FactsOfGroupsLocked(DocxLiveBody live, DocxReplacedRun run, bool isUndone, DocxReplacedRun.Known? known = null)
    {
        var facts = new GroupFacts[run.Groups.Length];
        DocxBlockRecordTree? records = known is null ? null : _index!.RecordsForEdit();
        int i = 0;
        foreach (var (now, _, _, removed, _) in run.Steps(isUndone))
        {
            if (known?.Groups[i] is { } told && _index!.OpenFieldStackAt(now) is null && records is not null && records.CountsBefore(now).OpenFields == records.CountsBefore(now + removed + 1).OpenFields)
            {
                facts[i++] = new GroupFacts(told.ListItems, null, null);
                continue;
            }
            if (!BlocksStayLocalLocked(live, now, now + removed - 1, out bool listItems, out string? openFields, out CarriedSection[]? sections)) return null;
            facts[i++] = new GroupFacts(listItems, openFields, sections);
        }
        return facts;
    }

    /// <summary>
    /// The index after <paramref name="run"/> was made (or taken back) in the live body: the texts and the blank ones by their numbers, the groups' new blocks scanned one group after the other. False when a new block
    /// reaches others after all: the index is to be made anew.
    /// </summary>
    private bool IndexAfterRunLocked(DocxLiveBody live, DocxReplacedRun run, GroupFacts[] facts, bool isUndone, int first, int last, DocxBlockRecordTree.TakenOut? taken = null, DocxReplacedRun.Known? known = null)
    {
        DocxRandomAccessIndex? index = isUndone ? _index : _index!.WithTextsChanged(run.Texts, isUndone: false);
        if (index?.RecordsForEdit() is not { } records) return false;
        if (!isUndone && run.Blank.Length > 0) index = index.WithoutBlank(run.Blank, known?.Blank, FactsOf, out taken);
        bool sectionMoved = false;
        int i = 0;
        long text = records.Total.Text;
        foreach (var (_, then, at, removed, added) in run.Steps(isUndone))
        {
            // (offsets as the index has them on the way: the blank ones and the texts are taken back last)
            if (known?.Groups[i] is { } told)
            {
                long before = told.TextBefore + records.Total.Text - text, from = live.Tree.BlockStartOffset(then);
                records.CutBefore(at + removed, before + told.Text, from + told.Length);
                records.CutBefore(at, before, from);
            }
            long start = records.OffsetOf(at), end = records.OffsetOf(at + removed);
            DocxPieceRun blocks = live.Slice(live.Tree.BlockStartOffset(then), live.Tree.BlockEndOffset(then + added - 1));
            GroupFacts of = facts[i++];
            if (SplicedLocked(index!, at, removed, start, end, blocks, of.ListItems, of.OpenFields, of.Sections, null, out int found, ref sectionMoved) is not { } next || found != added) return false;
            index = next;
            // (made with the first change of an opened file's own)
            records = next.Records!;
        }
        if (isUndone && run.Blank.Length > 0) index = index!.WithBlankPutBack(run.Blank, taken!, FactsOf);
        if (isUndone) index = index!.WithTextsChanged(run.Texts, isUndone: true)!;
        UseLiveIndexLocked(index!, DocxBlockXmlReader.OverLiveBody(live, index!, _parts, _blockReader), (first, last - first + 1, last - first + 1 + (isUndone ? -run.BlockDelta : run.BlockDelta)), sectionMoved);
        live.KeepTaken(undone: isUndone, isUndone ? null : taken);
        RunsByGroupsForTest++;
        return true;

        // of a block of the live body, by its place before the change (one in a group: whatever, the group's own splice says it after)
        (WordDocumentBlockKind, string?) FactsOf(int block)
        {
            if (!isUndone) block = run.PlaceAfter(block);
            long from = live.Tree.BlockStartOffset(block);
            byte[] bytes = live.Read(from, checked((int)(live.Tree.BlockEndOffset(block) - from)));
            DocxBodyBlockScanner scanned = ScanBlocksAlone(bytes, 0, bytes.Length) ?? throw new DocxEditRefusedException("The block could not be read.", DocxEditRefusal.Inconsistent);
            return (scanned.BlockKinds[0], scanned.BlockStyleIds[0] is var style and >= 0 ? scanned.StyleIdTable[style] : null);
        }
    }

    /// <summary>For tests: Replace Alls, their undos and redos, whose index followed from their texts and their groups of blocks.</summary>
    internal static int RunsByGroupsForTest;

    /// <summary>The index after blocks first..last (bytes [start, end)) became the live body's bytes [start, start + insertedLength).</summary>
    private void IndexAfterSpliceLocked(DocxLiveBody live, int first, int last, long start, long end, long insertedLength, bool local, bool oldLists,
                                        string? openFields, CarriedSection[]? oldSections)
    {
        int? added = null;
        if (local)
        {
            DocxPieceRun inserted = live.Slice(start, start + insertedLength);
            added = TryIndexSpliceLocked(live, first, last - first + 1, start, end, inserted, oldLists, openFields, oldSections);
        }
        if (added is { } count) live.MarkLastBlocks(last - first + 1, count);
        else ReindexLiveLocked();
    }

    /// <summary>
    /// A journal's body change replayed through the tree: the blocks it touches (from its byte range, through the block
    /// table: O(log n) + one span) are spliced as an edit's blocks are, the index brought up to date locally when nothing
    /// in them reaches other blocks (<see cref="TryIndexSpliceLocked"/>), else by a scan of the body (as an edit would).
    /// </summary>
    private void ReplayBodyChangeLocked(DocxLiveBody live, DocxEditJournalBodyChange change, DocxPieceRunBuilder? partsRun = null)
    {
        if (change.Styles is null) { ReplayBodyAloneLocked(live, change, partsRun, null); return; }
        // the styles it set too, as the cascade has them now for its undo; known while the blocks are indexed
        DocxLiveBody.StyleChange[] styles = change.Styles.Select(style => new DocxLiveBody.StyleChange(style.Id, _styles.DefinitionOf(style.Id), style.Xml)).ToArray();
        _stylesChanging = true;
        try
        {
            foreach (DocxLiveBody.StyleChange style in styles) SetCascadeStyle(style.Id, style.After);
            ReplayBodyAloneLocked(live, change, partsRun, styles);
        }
        catch
        {
            foreach (DocxLiveBody.StyleChange style in styles) SetCascadeStyle(style.Id, style.Before);
            throw;
        }
        finally { _stylesChanging = false; }
    }

    private void ReplayBodyAloneLocked(DocxLiveBody live, DocxEditJournalBodyChange change, DocxPieceRunBuilder? partsRun, DocxLiveBody.StyleChange[]? styles)
    {
        long insertedLength = partsRun?.Length ?? change.Inserted.LongLength;
        if (change.Start < 0 || change.RemovedLength < 0 || change.Start + (long)change.RemovedLength > live.Length)
            throw new InvalidDataException("A journal body change lies outside the body.");
        int first = -1, last = -1;
        if (_blocks is DocxCompactBlockTable table && _blocks.BlockCount > 0)
        {
            first = Math.Max(0, table.BlocksStartingBefore(change.Start + 1L) - 1);
            last = Math.Max(first, table.BlocksStartingBefore(change.Start + (long)Math.Max(1, change.RemovedLength)) - 1);
        }
        long blockStart = first >= 0 ? _blocks.BlockStartOffset(first) : 0, blockEnd = last >= 0 ? _blocks.BlockEndOffset(last) : 0;
        bool oldLists = false;
        string? openFields = null;
        CarriedSection[]? oldSections = null;
        if (first >= 0) CheckTreeBounds(live, first, last, blockStart, blockEnd, "journal replay");
        bool inside = first >= 0 && blockStart <= change.Start && change.Start + (long)change.RemovedLength <= blockEnd;
        long newLength = blockEnd - blockStart - change.RemovedLength + insertedLength;
        bool local = inside && IsLocalLocked(live, first, last, blockEnd - blockStart, newLength, out oldLists, out openFields, out oldSections);
        DocxLiveBody.NoteChange? noteChange = change.Note is { } note ? new DocxLiveBody.NoteChange(note.Kind, note.Id, null, note.Xml) : null;
        // a change inside one block (a step names only what it changed): no block starts or ends in its bytes
        long changeEnd = change.Start + (long)change.RemovedLength;
        (long First, long Last) kept = inside && first == last && blockStart < change.Start && changeEnd < blockEnd ? (change.Start - blockStart, blockEnd - changeEnd) : default;
        if (partsRun is null) live.ReplayChange(change.Start, change.RemovedLength, change.Inserted, change.CaretBlock, noteChange, kept);
        else
        {
            live.ReplayChangeRun(change.Start, change.RemovedLength, kept.First == 0 ? RunOfPartsLocked(live, partsRun) : partsRun.Finish(), change.CaretBlock, noteChange, kept);
            ReplayedChangesInPartsForTest++;
        }
        if (styles is not null) live.AddStylesToLast(styles);
        NoteContentChangedLocked();
        // the new blocks read from the tree (the change is in it now): no concatenated copy
        int? added = null;
        if (local)
        {
            DocxPieceRun newBlocks = live.Slice(blockStart, blockStart + newLength);
            added = TryIndexSpliceLocked(live, first, last - first + 1, blockStart, blockEnd, newBlocks, oldLists, openFields, oldSections);
        }
        if (added is null) ReindexLiveLocked();
    }

    /// <summary>
    /// A change's bytes, written into the tree's buffers part by part as the journal was read (raw, VS Code createNewPieces'
    /// chunks): the blocks found by one scan of those buffers themselves (no copy), then set where each start / end falls.
    /// </summary>
    private DocxPieceRun RunOfPartsLocked(DocxLiveBody live, DocxPieceRunBuilder builder)
    {
        DocxBodyBlockScanner scanner = ScanRunAlone(builder.Unfinished(), 0) ?? throw new DocxEditRefusedException("The change's blocks could not be read.", DocxEditRefusal.Inconsistent);
        IReadOnlyList<long> starts = scanner.BlockStartOffsets;
        if (builder.Length > 0 && (starts.Count == 0 || starts[0] != 0)) throw new DocxEditRefusedException("The change does not start at a block: it is not made.", DocxEditRefusal.Inconsistent);
        builder.SetBlocks(starts);
        live.ThrowIfTooLong(live.Length + builder.Length);
        return builder.Finish();
    }

    /// <summary>A w:sectPr in the blocks an edit replaces: its bytes, its record, and the block that ends the section.</summary>
    private readonly record struct CarriedSection(byte[] Bytes, DocxBlockRecordTree.SectionRecord Record, int Block);

    /// <summary>
    /// Whether a local index update pays: it scans the old and the new bytes of the range, the body scanned again reads the
    /// whole body once. A big delete, which puts in next to nothing, is local without paying (<see cref="IsLocalLocked"/>).
    /// </summary>
    private static bool IsWorthLocal(long bodyLength, long removedBytes, long insertedBytes) => removedBytes + insertedBytes < bodyLength / 2;

    /// <summary>
    /// Whether the index follows a change of blocks <paramref name="first"/>..<paramref name="last"/> locally: when that pays (<see cref="IsWorthLocal"/>) and the blocks
    /// reach no others (<see cref="BlocksStayLocalLocked"/>). A big delete puts in next to nothing: local too, when a look over the names in the blocks is enough
    /// to tell - its undo then finds their records and scans nothing.
    /// </summary>
    private bool IsLocalLocked(DocxLiveBody live, int first, int last, long removedBytes, long insertedBytes, out bool listItems, out string? openFields,
                               out CarriedSection[]? sections)
    {
        listItems = false;
        openFields = null;
        sections = null;
        bool isWorth = IsWorthLocal(live.Length, removedBytes, insertedBytes);
        return (isWorth || insertedBytes < live.Length / 2) && BlocksStayLocalLocked(live, first, last, out listItems, out openFields, out sections, isScannedOnlyWhenLight: !isWorth);
    }

    /// <summary>From how many blocks on what the index held of blocks taken out is kept for the undo (fewer are scanned again as quickly). Set by tests.</summary>
    internal static int KeepsTakenFrom = 64;

    /// <summary>
    /// Whether blocks <paramref name="first"/>..<paramref name="last"/> (as the index knows them) hold nothing whose effect
    /// reaches other blocks: no field, bookmark, section break (a table is one block and reaches no other). List items are local (the counters after them
    /// follow from what the spans do to their lists: <paramref name="listItems"/>), note references too (numbered by rank in the records).
    /// </summary>
    private bool BlocksStayLocalLocked(DocxLiveBody live, int first, int last, out bool listItems, out string? openFields,
                                       out CarriedSection[]? sections, bool isScannedOnlyWhenLight = false)
    {
        listItems = false;
        openFields = null;
        sections = null;
        DocxRandomAccessIndex index = _index!;
        if (_stylesChanging || !index.HasBlockRecords || last >= _blocks.BlockCount) return false;
        long start = _blocks.BlockStartOffset(first), end = _blocks.BlockEndOffset(last);
        DocxPieceRun blocks = live.Slice(start, end);      // piece references, read in chunks by the checks below
        // Fields open where the blocks start (a field over paragraphs): the edit is local when
        // the same fields are open at every block of the range and after it, and the blocks hold no field
        // markup - the range lies inside the fields' block range, which grows or shrinks
        // with it and the new blocks start inside it too (VS Code intervalTree.ts nodeAcceptEdit: an edit strictly inside a
        // range moves only its end). O(range · log n).
        openFields = index.OpenFieldStackAt(first);
        // most ranges hold none of it: told by the few names that could reach out, without a scan of the blocks
        if (openFields is null && index.RecordsForEdit() is { } held && held.CountsBefore(Math.Min(last + 2, held.BlockCount)).OpenFields == held.CountsBefore(first).OpenFields
            && HoldsListItemsOnly(blocks) is { } lists)
        {
            listItems = lists;
            return true;
        }
        if (isScannedOnlyWhenLight) return false;
        for (int block = first + 1; block <= last + 1; block++)
        {
            string? at = block < _blocks.BlockCount ? index.OpenFieldStackAt(block) : null;
            if (!string.Equals(at, openFields, StringComparison.Ordinal)) return false;
        }
        // the blocks' own scan (as the new blocks get): no field reaching past them
        if (ScanRunAlone(blocks, start) is not { } scanner || ReachesOtherBlocks(scanner)) return false;
        // section breaks in the blocks: local only when the new blocks hold the very same w:sectPr in the same order (typing in the
        // paragraph that ends a section) - their records (layout, note rules, as the whole scan read them) are carried over
        if (SectionPropertiesOf(blocks) is not { } sectPr || scanner.SectionLastBlocks.Count != sectPr.Count) return false;
        if (sectPr.Count > 0)
        {
            // the records as the edit will change them: the index's own, or (right after a whole rescan) a tree over its arrays, O(1)
            if (_index!.RecordsForEdit() is not { } records) return false;
            var carried = new CarriedSection[sectPr.Count];
            for (int i = 0; i < carried.Length; i++)
            {
                int block = first + scanner.SectionLastBlocks[i];
                if (i > 0 && block <= carried[i - 1].Block || records.SectionAt(block) is not { } record) return false;      // two in one block: not told apart
                carried[i] = new CarriedSection(sectPr[i], record, block);
            }
            sections = carried;
        }
        if (openFields is not null && HoldsFieldMarkup(blocks)) return false;
        listItems = HoldsListItems(scanner) || blocks.Contains("numPr"u8);
        return true;
    }

    private static readonly byte[] FieldName = Encoding.ASCII.GetBytes("fld"), SectionName = Encoding.ASCII.GetBytes("sectPr"),
                                   NumberingName = Encoding.ASCII.GetBytes("numPr"), StyleName = Encoding.ASCII.GetBytes("<w:pStyle");

    /// <summary>
    /// Whether blocks without a field or a section break may hold a list item (w:numPr, or a style with numbering), from their bytes gone through a chunk
    /// at a time; null when the names of a field or a section break are among them: only a scan tells what they are.
    /// </summary>
    private bool? HoldsListItemsOnly(DocxPieceRun blocks)
    {
        const int Tail = 512;       // a tag cut by a chunk's end is seen whole in the next (a longer one: scanned)
        byte[] window = System.Buffers.ArrayPool<byte>.Shared.Rent(DocxPieceRun.ChunkSize + Tail);
        int held = 0;
        bool known = true, lists = false;
        byte[] style = [];
        try
        {
            blocks.ForEachChunk((chunk, count) =>
            {
                Buffer.BlockCopy(chunk, 0, window, held, count);
                int length = held + count, cut = window.AsSpan(0, length).LastIndexOf((byte)'<');
                held = cut < 0 ? 0 : length - cut;
                if (held > Tail) return known = false;
                ReadOnlySpan<byte> bytes = window.AsSpan(0, length);
                if (bytes.IndexOf(FieldName) >= 0 || bytes.IndexOf(SectionName) >= 0) return known = false;
                // (a tag that may go on in the next chunk is looked at there)
                lists = lists || MayHoldListItems(bytes, cut < 0 ? length : cut, ref style);
                Buffer.BlockCopy(window, length - held, window, 0, held);
                return true;
            });
        }
        finally { System.Buffers.ArrayPool<byte>.Shared.Return(window); }
        return known ? lists : null;
    }

    /// <summary>Whether blocks may hold a list item: w:numPr, or a style with numbering, its tag from before <paramref name="stylesTo"/> on.</summary>
    /// <param name="style">The last style's tag looked at, which has none.</param>
    private bool MayHoldListItems(ReadOnlySpan<byte> bytes, int stylesTo, ref byte[] style)
    {
        if (bytes.IndexOf(NumberingName) >= 0) return true;
        for (int at = 0, found; (found = bytes.Slice(at).IndexOf(StyleName)) >= 0; at += StyleName.Length)
        {
            at += found;
            if (at >= stylesTo) return false;
            ReadOnlySpan<byte> tag = bytes.Slice(at);
            int end = tag.IndexOf((byte)'>');
            if (end >= 0) tag = tag.Slice(0, end);
            // the same as the one before, as mostly
            if (tag.SequenceEqual(style)) continue;
            string name = Encoding.UTF8.GetString(tag.ToArray());
            int value = name.IndexOf("w:val=\"", StringComparison.Ordinal) + 7, close = value < 7 ? -1 : name.IndexOf('"', value);
            // (one written in another way: taken for a list item, whose span is then only read again)
            if (close < 0 || name.IndexOf('&') >= 0 || _styles.NumberingOf(name.Substring(value, close - value)).numId >= 0) return true;
            style = tag.ToArray();
        }
        return false;
    }

    /// <summary>
    /// Blocks scanned on their own, as the index pass reads them (block indexes from 0): the bytes [<paramref name="from"/>,
    /// <paramref name="to"/>) of <paramref name="bytes"/>, or all of it when it holds just those bytes (offsets from <paramref name="from"/>).
    /// </summary>
    private DocxBodyBlockScanner? ScanBlocksAlone(byte[] bytes, long from, long to, bool marksRows = false)
    {
        byte[] blocks = bytes.LongLength == to - from ? bytes : bytes.AsSpan((int)from, (int)(to - from)).ToArray();
        DocxDocumentParts.DocxListLabeller labeller = _parts.CreateListLabeller();
        var scanner = new DocxBodyBlockScanner(labeller, _parts.Styles.HeadingLevelOf, _parts.Compatibility, HeaderFooterPartOfLocked) { RowMarks = marksRows ? [] : null };
        scanner.SeedAtBodyLevel(from);
        scanner.Feed(blocks, blocks.Length);
        scanner.Finish();
        return scanner;
    }

    /// <summary>Blocks scanned on their own (block indexes from 0), fed from <paramref name="run"/> a chunk at a time; offsets from <paramref name="from"/>.</summary>
    private DocxBodyBlockScanner? ScanRunAlone(DocxPieceRun run, long from)
    {
        DocxDocumentParts.DocxListLabeller labeller = _parts.CreateListLabeller();
        var scanner = new DocxBodyBlockScanner(labeller, _parts.Styles.HeadingLevelOf, _parts.Compatibility, HeaderFooterPartOfLocked);
        scanner.SeedAtBodyLevel(from);
        run.ForEachChunk((chunk, count) => { scanner.Feed(chunk, count); return true; });
        scanner.Finish();
        BlocksScannedForTest += scanner.BlockStartOffsets.Count;
        return scanner;
    }

    /// <summary>For tests: the blocks changes had scanned on their own (a scan of the whole body counts in <see cref="WholeRescansForTest"/>).</summary>
    internal static long BlocksScannedForTest;

    /// <summary>
    /// Whether scanned blocks hold a field whose effect reaches past them: one open over a block
    /// boundary or at their end. Bookmarks, index entries and counted fields do not: the records carry them with their blocks.
    /// </summary>
    private static bool ReachesOtherBlocks(DocxBodyBlockScanner scanner) =>
        scanner.BlockOpenFieldIds.Any(id => id >= 0) || scanner.LeavesFieldState;

    /// <summary>The bytes of the one w:sectPr in <paramref name="xml"/> (null when none); <paramref name="count"/>: how many there are.</summary>
    private static byte[]? SectionPropertiesOf(ReadOnlySpan<byte> xml, out int count)
    {
        count = 0;
        byte[]? found = null;
        ReadOnlySpan<byte> rest = xml;
        for (int at; (at = rest.IndexOf("<w:sectPr"u8)) >= 0;)
        {
            ReadOnlySpan<byte> from = rest.Slice(at);
            int tagEnd = from.IndexOf((byte)'>');
            if (tagEnd < 0) { count = 2; return null; }
            int end = from[tagEnd - 1] == (byte)'/' ? tagEnd + 1 : from.IndexOf("</w:sectPr>"u8) is var close and >= 0 ? close + 11 : -1;
            if (end < 0) { count = 2; return null; }
            count++;
            found = from.Slice(0, end).ToArray();
            rest = from.Slice(end);
        }
        return count == 1 ? found : null;
    }

    /// <summary>The bytes of every w:sectPr in a run, in order, read in chunks (only they are copied); null when one is not closed.</summary>
    private static List<byte[]>? SectionPropertiesOf(DocxPieceRun run)
    {
        List<byte[]> found = [];
        for (long at = run.IndexOf("<w:sectPr"u8); at >= 0; at = run.IndexOf("<w:sectPr"u8, at + 1))
        {
            long tagEnd = run.IndexOf(">"u8, at);
            if (tagEnd < 0) return null;
            long end = run.Read(tagEnd - 1, 1)[0] == (byte)'/' ? tagEnd + 1 : run.IndexOf("</w:sectPr>"u8, at) is var close and >= 0 ? close + 11 : -1;
            if (end < 0 || end - at > int.MaxValue) return null;
            found.Add(run.Read(at, (int)(end - at)));
            at = end - 1;
        }
        return found;
    }

    /// <summary>Whether the run holds field markup (read in chunks).</summary>
    private static bool HoldsFieldMarkup(DocxPieceRun run)
    {
        foreach (byte[] name in FieldMarkup)
            if (run.Contains(name)) return true;
        return false;
    }

    private static readonly byte[][] FieldMarkup = new[] { "fldChar", "fldSimple", "instrText" }.Select(Encoding.ASCII.GetBytes).ToArray();

    /// <summary>Whether the bytes hold field markup.</summary>
    private static bool HoldsFieldMarkup(ReadOnlySpan<byte> xml)
    {
        foreach (byte[] name in FieldMarkup)
            if (xml.IndexOf(name) >= 0) return true;
        return false;
    }

    /// <summary>Whether scanned blocks hold a list item (through numPr or a numbered style).</summary>
    private static bool HoldsListItems(DocxBodyBlockScanner scanner) => scanner.ListLabels.Count > 0;

    /// <summary>
    /// The index after <paramref name="removed"/> blocks from <paramref name="first"/> (bytes [<paramref name="start"/>,
    /// <paramref name="oldEnd"/>)) became <paramref name="inserted"/> (already in the live body): only the new bytes are scanned,
    /// the rest of the index shifted (<see cref="DocxRandomAccessIndex.WithBlocksReplaced"/>). Returns the new block count of
    /// the range, or null (nothing changed) when the new blocks reach other blocks after all.
    /// </summary>
    private int? TryIndexSpliceLocked(DocxLiveBody live, int first, int removed, long start, long oldEnd, DocxPieceRun inserted, bool oldListItems, string? openFields,
                                      CarriedSection[]? oldSections, bool undone = false)
    {
        DocxBlockRecordTree.TakenOut? taken = null;
        bool sectionMoved = false;
        DocxRandomAccessIndex? index = SplicedLocked(_index!, first, removed, start, oldEnd, inserted, oldListItems, openFields, oldSections,
                                                     removed >= KeepsTakenFrom && openFields is null && oldSections is null ? given => taken = given : null, out int added, ref sectionMoved);
        if (index is null) return null;
        if (FailAfterIndexSpliceForTest) { FailAfterIndexSpliceForTest = false; throw new DocxEditRefusedException("Test: the index update fails after the records changed.", DocxEditRefusal.ChangedOutside); }
        // passed only once the index is made: a refused or failed splice changes nothing
        UseLiveIndexLocked(index, DocxBlockXmlReader.OverLiveBody(live, index, _parts, _blockReader), (first, removed, added), sectionMoved);
        live.KeepTaken(undone, taken);
        if (sectionMoved && oldSections is { } old && SectionPropertiesOf(inserted) is { } newSectPr)
        {
            // the sections whose w:sectPr changed: at the end of a step over several places, else now
            int section = index.Records is { } counted ? counted.CountsBefore(first).Sections : 0;
            SortedSet<int> changed = _storiesToFollow ?? [];
            for (int i = 0; i < old.Length; i++) if (!newSectPr[i].AsSpan().SequenceEqual(old[i].Bytes)) changed.Add(section + i);
            if (_storiesToFollow is null) FollowStoriesLocked(changed);
        }
        return added;
    }

    /// <summary><paramref name="index"/> after the splice (<see cref="TryIndexSpliceLocked"/>), not in use yet; null (nothing changed) when the new blocks reach others.</summary>
    /// <param name="sectionMoved">Set when a section ends on another block now, or its note rules changed.</param>
    private DocxRandomAccessIndex? SplicedLocked(DocxRandomAccessIndex index, int first, int removed, long start, long oldEnd, DocxPieceRun inserted, bool oldListItems, string? openFields,
                                                 CarriedSection[]? oldSections, Action<DocxBlockRecordTree.TakenOut>? taken, out int added, ref bool sectionMoved)
    {
        DocxBodyBlockScanner scanner = ScanRunAlone(inserted, start) ?? throw new DocxEditRefusedException("The inserted blocks could not be read.", DocxEditRefusal.Inconsistent);
        added = scanner.BlockStartOffsets.Count;
        if (ReachesOtherBlocks(scanner)) return null;
        CarriedSection[] old = oldSections ?? [];
        if (SectionPropertiesOf(inserted) is not { } newSectPr || newSectPr.Count != old.Length || scanner.SectionLastBlocks.Count != old.Length) return null;
        var carried = new DocxBlockRecordTree.SectionRecord[old.Length];
        for (int i = 0; i < old.Length; i++)
        {
            // the same w:sectPr, or one whose note properties, header / footer references or title page alone changed: the record
            // carried with the rules the scan of the new blocks read from it
            bool same = newSectPr[i].AsSpan().SequenceEqual(old[i].Bytes);
            if (!same && !SameExceptCarriedProperties(old[i].Bytes, newSectPr[i])) return null;
            // the record clamped onto the new blocks as WithBlocksReplaced puts a fresh one (its Over kept: blocks it reaches past)
            int lastBlock = scanner.SectionLastBlocks[i];
            if (i > 0 && lastBlock <= scanner.SectionLastBlocks[i - 1]) return null;
            carried[i] = old[i].Record with { Record = Math.Min(lastBlock, scanner.BlockStartOffsets.Count - 1) };
            if (!same) carried[i] = carried[i] with { FootnoteRule = scanner.SectionFootnoteRules[i], EndnoteRule = scanner.SectionEndnoteRules[i],
                                                      Layout = old[i].Record.Layout with { HasTitlePage = scanner.SectionLayouts[i].HasTitlePage } };
            // the section now ends on another block (same block count), or its rules changed: the sections' note numbering is made again
            sectionMoved |= first + lastBlock != old[i].Block || !same;
        }
        if (openFields is not null && HoldsFieldMarkup(inserted)) return null;
        bool listItems = oldListItems || HoldsListItems(scanner) || inserted.Contains("numPr"u8);
        bool isRefused = RefuseNextIndexSpliceForTest;
        RefuseNextIndexSpliceForTest = false;
        return isRefused ? null : index.WithBlocksReplaced(first, removed, oldEnd, inserted.Length - (oldEnd - start), scanner, listItems, openFields, carried, taken);
    }

    /// <summary>
    /// An undo or redo of <paramref name="splice"/> (applied by <paramref name="apply"/>): a run-texts-only change whose block
    /// still spans exactly the bytes it put in shifts the index (as typing does); anything else scans the body again.
    /// </summary>
    private int? UndoOrRedoLocked(DocxLiveBody live, DocxLiveBody.Splice? splice, bool undo, Func<int?> apply)
    {
        if (splice is { ChangesStylesOnly: true, Styles: { } named } && !ChangesOthers(named))
        {
            int? namedBlock = apply();      // renamed, or new ones of a step: no block changed
            StylesChangedLocked(reindex: false);
            return namedBlock;
        }
        if (splice is { Styles: { } styles } && !ChangesOthers(styles))
        {
            // a style the step made: only the blocks of the splice name it
            int? changed = UndoOrRedoBlocksLocked(live, splice, undo, apply);
            StylesChangedLocked(reindex: false);
            return changed;
        }
        if (splice is { Styles: not null })
        {
            // a style changed or deleted: blocks anywhere may look and count otherwise, so the index is built again
            int? styleBlock = apply();
            StylesChangedLocked(reindex: true);
            return styleBlock;
        }
        return UndoOrRedoBlocksLocked(live, splice, undo, apply);
    }

    private int? UndoOrRedoBlocksLocked(DocxLiveBody live, DocxLiveBody.Splice? splice, bool undo, Func<int?> apply)
    {
        if (splice is { ChangesNoBlocks: true })
        {
            // a note's text: no block changed, the index stays
            int? noteBlock = apply();
            if (splice is { Note: not null }) NoteContentChangedLocked();
            if (splice is { Parts: { } parts }) PartsChangedLocked(parts);
            return noteBlock;
        }
        // a step that kept the block count tells the blocks it changed as the edit told them, whatever way the index follows below (VS Code
        // textModel._applyUndo / _applyRedo -> _doApplyEdits: an undo sends the same content-change events an edit does)
        _undoRedoChangedBlocks = splice?.ChangedBlocks;
        if (splice is not { InsertedBlocks: > 0 } known)
        {
            int? changed = apply();
            if (splice is { Note: not null }) NoteContentChangedLocked();
            if (changed is not null) ReindexLiveLocked();
            return changed;
        }
        int first = known.CaretBlock, blocks = undo ? known.InsertedBlocks : known.RemovedBlocks;
        DocxPieceRun now = undo ? known.Inserted : known.Removed, then = undo ? known.Removed : known.Inserted;
        int last = first + blocks - 1;
        if ((known.Texts is not null || known.Run is not null) && _index!.HasBlockRecords && last < _blocks.BlockCount && _blocks.BlockStartOffset(first) == known.Start && _blocks.BlockEndOffset(last) - known.Start == now.Length)
        {
            DocxBlockRecordTree.TakenOut? blank = known.Taken is { } went && _index.Records is { } current && went.IsOf(current) ? went : null;
            // (the records of the blank ones are kept until a save, and the index read after one may have an anchor among them: the body is scanned then)
            GroupFacts[]? groups = known.Run is { } run && (run.Blank.Length == 0 || (undo ? blank is not null : _index.RecordsForEdit() is { } edited && !run.Blank.Any(these => edited.AnchorsBefore(these.First) != edited.AnchorsBefore(these.First + these.Count)))) ? FactsOfGroupsLocked(live, run, undo) : null;
            int? textBlock = apply();
            if (!(known.Texts is { } texts ? IndexAfterTextsLocked(live, texts, undo, first, last) : groups is not null && IndexAfterRunLocked(live, known.Run!, groups, undo, first, last, blank))) ReindexLiveLocked();
            return textBlock;
        }
        bool oldLists = false;
        string? openFields = null;
        CarriedSection[]? oldSections = null;
        // the blocks coming back may be known to the index still: then only those going are looked at
        DocxBlockRecordTree.TakenOut? taken = known.Taken is { } kept && _index!.Records is { } records && kept.IsOf(records) ? kept : null;
        bool local = last < _blocks.BlockCount && _blocks.BlockStartOffset(first) == known.Start && _blocks.BlockEndOffset(last) - known.Start == now.Length
                     && IsLocalLocked(live, first, last, now.Length, taken is null ? then.Length : 0, out oldLists, out openFields, out oldSections);
        int? result = apply();
        if (splice is { Note: not null }) NoteContentChangedLocked();
        live.KeepTaken(undone: undo, null);
        if (local && taken is not null && openFields is null && oldSections is null && _index!.WithBlocksPutBack(first, blocks, known.Start + now.Length, then.Length - now.Length, taken) is { } index)
        {
            BlocksPutBackForTest++;
            UseLiveIndexLocked(index, DocxBlockXmlReader.OverLiveBody(live, index, _parts, _blockReader), (first, blocks, taken.Blocks));
            return result;
        }
        // the bytes put back, read from the tree now holding them (piece references, read in chunks)
        if (!local || TryIndexSpliceLocked(live, first, blocks, known.Start, known.Start + now.Length, live.Slice(known.Start, known.Start + then.Length), oldLists, openFields, oldSections, undone: undo) is null) ReindexLiveLocked();
        return result;
    }

    /// <summary>For tests: undos and redos that put the index's own records back.</summary>
    internal static int BlocksPutBackForTest;

    private static bool NamesList(XElement style) => style.Element(DocxStyleCascade.W + "pPr")?.Element(DocxStyleCascade.W + "numPr")?.Element(DocxStyleCascade.W + "numId") is not null;

    /// <summary>Whether a style's definition names a list, itself or by what it is based on (the document need not have it yet).</summary>
    private bool NamesListLocked(XElement definition) =>
        NamesList(definition) || _styles.ChainOf((string?)definition.Element(DocxStyleCascade.W + "basedOn")?.Attribute(DocxStyleCascade.W + "val")).Any(layer => NamesList(layer.Style));

    /// <summary>The paragraph style <paramref name="styleId"/>, or the one just made (<paramref name="definition"/>), put on paragraphs of the body or of a header.</summary>
    private DocxStylePut StylePutLocked(string? styleId, XElement? definition)
    {
        bool hasList = definition is not null ? NamesListLocked(definition) : _styles.ChainOf(styleId ?? _styles.DefaultParagraphStyleId).Any(layer => NamesList(layer.Style));
        return new DocxStylePut(styleId, hasList, _styles.DefaultParagraphStyleId);
    }

    /// <summary>Two w:sectPr the same once what a carried record takes from the new one is left out: note properties, header / footer references, w:titlePg.</summary>
    private static bool SameExceptCarriedProperties(byte[] before, byte[] after)
    {
        // by the tag reader (any prefix; only the w:sectPr's own children, never ones nested in a w:sectPrChange)
        static string Kept(byte[] sectPr) => DocxSectionReferenceXml.Without(DocxNoteEditor.WithoutNoteProperties(Encoding.UTF8.GetString(sectPr)));
        return Kept(before) == Kept(after);
    }

    private static bool SameSectionProperties(string before, string after) =>
        SectionPropertiesOf(Encoding.UTF8.GetBytes(before), out int a) is { } x && a == 1
        && SectionPropertiesOf(Encoding.UTF8.GetBytes(after), out int b) is { } y && b == 1 && x.AsSpan().SequenceEqual(y);

    /// <summary>Whether two versions of a block differ in run texts only: the same tags, runs, run properties and texts left out.</summary>
    private static bool SameShapeExceptRunTexts(string before, string after)
    {
        static List<string> Shape(string xml)
        {
            var shape = new List<string>();
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
            for (int i = 0; i < tags.Count; i++)
            {
                DocxEditXmlTag tag = tags[i];
                if (tag.LocalName == "rPr" && tag.Kind == DocxEditXmlTagKind.Open) { i = DocxEditXmlTags.CloseOf(tags, i); continue; }
                if (tag.LocalName is "r" or "t" or "rPr") continue;
                shape.Add(xml.Substring(tag.Start, tag.End - tag.Start));
            }
            return shape;
        }
        return Shape(before).SequenceEqual(Shape(after), StringComparer.Ordinal);
    }

    /// <summary>
    /// The live body's index scanned again (one pass over a small body) and every fact taken from the old one dropped:
    /// note numbers, sections, headings.
    /// </summary>
    private void ReindexLiveLocked()
    {
        DocxLiveBody live = _live!;
        WholeRescansForTest++;
        _storiesToFollow?.Clear();      // the scan reads every section's
        long began = System.Diagnostics.Stopwatch.GetTimestamp();
        DocxRandomAccessIndex index = DocxRandomAccessIndexBuilder.ReindexBody(new DocxPieceTreeStream(live.Tree), _parts, _openedIndex!, (_index ?? _openedIndex!).HeaderFooterParts, HeaderFooterPartOfLocked);
        WholeRescanTicksForTest += System.Diagnostics.Stopwatch.GetTimestamp() - began;
        UseLiveIndexLocked(index, DocxBlockXmlReader.OverLiveBody(live, index, _parts, _blockReader));
    }

    private int _sectionsInRecords = -1;

    /// <summary>For tests: how many times an edit made the sections' note numbering / page setup again.</summary>
    internal static int SectionsRemadeForTest;

    /// <summary>For tests: the next local index splice is refused (as WithBlocksReplaced returning null): the edit rescans.</summary>
    internal static bool RefuseNextIndexSpliceForTest;

    /// <param name="edit">The blocks the edit replaced (first, removed, added), when known (null: a whole rescan).</param>
    /// <param name="carriedSectionMoved">A carried w:sectPr now ends on another block (same counts).</param>
    private void UseLiveIndexLocked(DocxRandomAccessIndex index, DocxBlockXmlReader reader, (int First, int Removed, int Added)? edit = null,
                                   bool carriedSectionMoved = false)
    {
        bool notesMoved = _index is null || !ReferenceEquals(_index.NoteListToken, index.NoteListToken);
        // every id the body held at any time (records are append-only bounds; a fresh scan's original buffer its own maximum)
        if (_live is { } seenBy)
        {
            seenBy.SeeNoteId(WordDocumentNoteKind.Footnote, index.MaxReferencedNoteId(WordDocumentNoteKind.Footnote));
            seenBy.SeeNoteId(WordDocumentNoteKind.Endnote, index.MaxReferencedNoteId(WordDocumentNoteKind.Endnote));
        }
        // the sections' note numbering is made again only when a section came or went, or blocks before section ends moved
        // (their first blocks shift); typing inside a block keeps it
        int sections = index.Records?.Total.Sections ?? index.SectionLastBlocks.Length;     // a rescanned index: its own count (the next splice compares to it)
        bool sectionsMoved = _index is null || index.Records is null || sections != _sectionsInRecords || _index.BlockCount != index.BlockCount
                             || carriedSectionMoved;
        // the notes are numbered by their section: one that came, went, ends elsewhere or has other note settings now (an undo of them too) gives them other labels
        if (notesMoved || carriedSectionMoved || _sectionsInRecords >= 0 && sections != _sectionsInRecords) _noteVersion++;
        _sectionsInRecords = sections;
        _blockReader.Dispose();
        _blockReader = reader;
        _index = index;
        IDocxBlockTable before = _blocks;
        _blocks = reader.Table;
        // the big tables outside the edit, and the one whose rows are held, stay known (a change inside its rows holds them again)
        DocxTableRowIndex? held = null;
        if (edit is { } blocks)
        {
            if (before is DocxCompactBlockTable was && _blocks is DocxCompactBlockTable now) now.FollowKnown(was, blocks.First, blocks.Removed, blocks.Added);
            if (_tableRows is { } rows && _live is not null && ReferenceEquals(_tableRowsBody, _live) && (rows.Block < blocks.First || rows.Block >= blocks.First + blocks.Removed))
            {
                if (rows.Block >= blocks.First) rows.Block += blocks.Added - blocks.Removed;
                held = rows;
            }
        }
        HoldTableRowsLocked(held);
        if (VerifiesTreeBounds && _live is { } checkedLive)
        {
            if (checkedLive.Tree.BlockCount != _blocks.BlockCount)
                throw new DocxTreeBoundsException($"index swap: {_blocks.BlockCount} blocks in the index, {checkedLive.Tree.BlockCount} in the piece tree.");
            // the blocks the change made (a whole rescan: the first and the last), and the block after them
            int from = edit is { } changed ? changed.First : 0, to = edit is { } made ? made.First + Math.Max(made.Added, 1) : _blocks.BlockCount - 1;
            foreach (int block in new[] { from, to - 1, to })
                if (block >= 0 && block < _blocks.BlockCount)
                    CheckTreeBounds(checkedLive, block, block, _blocks.BlockStartOffset(block), _blocks.BlockEndOffset(block), "index swap");
        }
        // the note numbers by id are made again only when a reference came, went or moved, and only when asked
        // (a block's own references are read from the index's records while it is drawn: ResolveNoteLabel)
        if (notesMoved)
        {
            _noteNumbersStale = true;
            _noteReferences = null;
            _firstNoteIndexById = null;
            _noteReferenceCounts = null;
        }
        if (sectionsMoved)
        {
            SectionsRemadeForTest++;
            _noteNumbering = null;
            _sections = null;
        }
        _headingsSnapshot = null;
        _bodyVersion++;      // what was drawn of the notes, headers and footers stays, but for what a field read in the body (Stands)
        _searchFields = null;
    }

    /// <summary>An edit made (or replayed from the journal), its undo step named by what it did.</summary>
    private DocxEditOutcome ApplyNamedEditLocked(int blockIndex, DocxParagraphEdit edit)
    {
        long? last = _live?.NextUndo?.Id;
        DocxCellsMoved.Kind cells = _cellsOfEdit = DocxCellsMoved.KindOf(blockIndex, edit);
        DocxEditOutcome outcome;
        try { outcome = ApplyParagraphEditLocked(blockIndex, edit); }
        finally { _cellsOfEdit = DocxCellsMoved.Kind.NotKnown; }
        // (an edit that changes nothing makes no step, and yet takes the steps of before the last save in: the last of those keeps its own name)
        if (outcome.Changed && _live is { } live && live.NextUndo is { } made && made.Id != last)
        {
            if (cells == DocxCellsMoved.Kind.Kept) live.MarkLastStepKeepsCells(last);
            DocxEditStep step = DocxEditStep.Of(edit);
            if (step.Kind == DocxEditStepKind.Other && outcome.JournalAs is { } journaled) step = DocxEditStep.Of(journaled);
            live.MarkLastStep(step, outcome.Carets ?? DocxStepCarets.Of(blockIndex, edit, outcome, IsTableLocked(blockIndex)));
        }
        return outcome;
    }

    private void TakeBackLastLocked()
    {
        if (_live is { } live)
        {
            DocxLiveBody.Splice[] step = live.NextUndoStep;
            bool noteOnly = step.All(change => change.ChangesNoBlocks);
            live.TakeBackLastStep();
            NoteContentChangedLocked();
            foreach (DocxLiveBody.Splice change in step) if (change.Parts is { } parts) PartsChangedLocked(parts);
            if (!noteOnly) ReindexLiveLocked();     // a note's text alone changed no block
        }
        else _edits.Undo();
    }

    private int? UndoLocked()
    {
        _typedOn = null;      // (a redo of the typing brings its step back)
        if (_live is null && !_edits.CanUndo && _carried is { Undo.Length: > 0 }) CarriedBodyLocked();
        if (_live is not { } live) return ToldAlone(_edits.NextUndoBlock, _edits.Undo);
        return UndoOrRedoStepLocked(live, undo: true);
    }

    /// <summary>The edited body made for the waiting history; refused (never a silent nothing) while the file is still being indexed.</summary>
    private void CarriedBodyLocked()
    {
        if (LiveLocked() is null) throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
        ThrowIfBigBodyChangedOutside();     // no steps over a file replaced since it was opened
    }

    private int? RedoLocked()
    {
        if (_live is null && RedoesCarried) CarriedBodyLocked();
        if (_live is not { } live) return ToldAlone(_edits.NextRedoBlock, _edits.Redo);
        return UndoOrRedoStepLocked(live, undo: false);
    }

    /// <summary>The step being undone / redone kept the block count and changed only these blocks (set under the lock, read by its caller there).</summary>
    private int[]? _undoRedoChangedBlocks;

    /// <summary>Takes back the last edit; returns the block to draw again, or null.</summary>
    public int? Undo() => Undo(out _);

    /// <summary>
    /// <see cref="Undo()"/>, and what it changed (null: there was nothing to undo). VS Code textModel.ts _applyUndo -> _doApplyEdits:
    /// an undo tells the same changes as the edit.
    /// </summary>
    public int? Undo(out DocxUndoneChange? change)
    {
        EndHeldFinds();
        lock (_readLock)
        {
            ThrowIfSavedOver();
            ThrowIfBigBodyChangedOutside();
            _undoRedoChangedBlocks = null;
            _undoRedoChange = null;
            _undoneStep = null;
            StartStages();
            try
            {
                LetGoOfLostJournalLocked();
                int? block = UndoLocked();
                change = UndoneLocked();
                Stage("undo");
                if (block is not null) JournalOrTakeBack(UndoRedoRecord(new DocxEditJournalUndo()), () => RedoLocked());
                Stage("journal");
                LastEditStages = _stages.ToString();
                return block;
            }
            finally
            {
                _checkedDelete = null;
                _releasableFile?.Release();
            }
        }
    }

    /// <summary>Makes the last undone edit again; returns the block to draw again, or null.</summary>
    public int? Redo() => Redo(out _);

    /// <summary><see cref="Redo()"/>, and what it changed (null: there was nothing to redo).</summary>
    public int? Redo(out DocxUndoneChange? change)
    {
        EndHeldFinds();
        lock (_readLock)
        {
            ThrowIfSavedOver();
            ThrowIfBigBodyChangedOutside();
            _undoRedoChangedBlocks = null;
            _undoRedoChange = null;
            _undoneStep = null;
            StartStages();
            try
            {
                LetGoOfLostJournalLocked();
                int? block = RedoLocked();
                change = UndoneLocked();
                Stage("redo");
                if (block is not null) JournalOrTakeBack(UndoRedoRecord(new DocxEditJournalRedo()), () => UndoLocked());
                Stage("journal");
                LastEditStages = _stages.ToString();
                return block;
            }
            finally
            {
                _checkedDelete = null;
                _releasableFile?.Release();
            }
        }
    }

    /// <summary>
    /// An undo / redo is logged as itself, but one of a change made before the journal (the history taken over across a
    /// save) as the body change it made: replaying the journal on the saved file cannot undo what it does not hold. Before it, the
    /// notes the change refers to that are held here: the save may have dropped them from the file with their references. (LibreOffice
    /// keeps a deleted footnote with the undo step: undobj.cxx SwUndoSaveContent::DelContentIndex, AddTextAttr.)
    /// </summary>
    private IEnumerable<DocxEditJournalRecord> UndoRedoRecord(DocxEditJournalRecord record)
    {
        if (_live is not { } live || _applied.Count == 0 || _applied.All(change => change.Id >= live.JournalFromId)) return [record];
        return RecordsOf(_applied, record is DocxEditJournalUndo ? DocxEditJournalStepKind.Undone : DocxEditJournalStepKind.Redone);
    }

    /// <summary>A step as the changes it made, in their order: its head record, then each one's.</summary>
    private IEnumerable<DocxEditJournalRecord> RecordsOf(IReadOnlyList<DocxLiveBody.AppliedChange> step, DocxEditJournalStepKind kind)
    {
        // the notes first: they are no change of the step. Each change's bytes stand where the changes made after it left them
        for (int i = 0; i < step.Count; i++)
        {
            if (step[i].Inserted.Length == 0) continue;
            long start = step[i].Start;
            for (int after = i + 1; after < step.Count; after++)
                if (step[after].Start < start) start += step[after].Inserted.Length - step[after].RemovedLength;
            foreach (DocxEditJournalNotesHeld held in NotesHeldFor(start, step[i].Inserted.Length)) yield return held;
        }
        yield return new DocxEditJournalStep(step.Count, kind);
        foreach (DocxLiveBody.AppliedChange change in step)
            foreach (DocxEditJournalRecord record in RecordsOf(change)) yield return record;
    }

    private static IEnumerable<DocxEditJournalRecord> RecordsOf(DocxLiveBody.AppliedChange change)
    {
        if (change.Parts is { } partsSet)
        {
            yield return new DocxEditJournalPartsChange(partsSet, change.CaretBlock);
            yield break;
        }
        // the change's bytes read from its pieces a part at a time (windowed): one record per part, none over the part size
        DocxPieceRun inserted = change.Inserted;
        int parts = (int)Math.Max(0, (inserted.Length - 1) / JournalPartBytes);
        DocxEditJournalNote? note = change.Note is { } set ? new DocxEditJournalNote(set.Kind, set.Id, set.After) : null;
        yield return new DocxEditJournalBodyChange(checked((int)change.Start), checked((int)change.RemovedLength),
                                                   inserted.Read(0, (int)Math.Min(JournalPartBytes, inserted.Length)), change.CaretBlock, note, parts,
                                                   change.Styles?.Select(style => new DocxEditJournalStyle(style.Id, style.After)).ToArray());
        for (long at = JournalPartBytes; at < inserted.Length; at += JournalPartBytes)
            yield return new DocxEditJournalBodyChangePart(inserted.Read(at, (int)Math.Min(JournalPartBytes, inserted.Length - at)));
    }

    /// <summary>
    /// The held notes the blocks of these bytes refer to, a record for each part's length of them. Asked from the index, only when notes are held:
    /// O(log n) and the notes in those blocks.
    /// </summary>
    private IEnumerable<DocxEditJournalNotesHeld> NotesHeldFor(long start, long length)
    {
        if (_live is not { Notes.Count: > 0 } live || length == 0) yield break;
        int first = Math.Max(0, live.Tree.BlocksBefore(start + 1) - 1), last = Math.Max(first, live.Tree.BlocksBefore(start + length) - 1);
        var notes = new List<DocxEditJournalNote>();
        var seen = new HashSet<(WordDocumentNoteKind, int)>();      // a note two references name (one copied in the file) goes in once
        long characters = 0;
        foreach (DocxNoteReference reference in _blocks.NoteReferencesInBlocks(first, last).ToArray())
        {
            if (!seen.Add((reference.Kind, reference.NoteId)) || !live.Notes.TryGetValue((reference.Kind, reference.NoteId), out string? xml)) continue;
            notes.Add(new DocxEditJournalNote(reference.Kind, reference.NoteId, xml));
            if ((characters += xml.Length) < JournalPartBytes) continue;
            yield return new DocxEditJournalNotesHeld(notes.ToArray());
            notes.Clear();
            characters = 0;
        }
        if (notes.Count > 0) yield return new DocxEditJournalNotesHeld(notes.ToArray());
    }

    /// <summary>For tests: the next range edit's index update throws (as a file changed outside would), after the body changed.</summary>
    internal static bool FailNextRunIndexUpdateForTest;

    /// <summary>For tests: the next range edit's new blocks are taken as not where the index found them.</summary>
    internal static bool MismatchNextRunBlocksForTest;

    /// <summary>For tests: the undo that takes back a range edit whose blocks did not match fails (as when the file changed outside).</summary>
    internal static bool FailNextMismatchUndoForTest;

    /// <summary>For tests: the next local index update fails after the shared block records changed (before the swap).</summary>
    internal static bool FailAfterIndexSpliceForTest;

    /// <summary>For tests: how many times an index update that failed after changing the records had the index built again.</summary>
    internal static int IndexRebuiltAfterFailureForTest;

    /// <summary>For tests: body changes replayed from records in parts.</summary>
    internal static int ReplayedChangesInPartsForTest;

    /// <summary>The bytes one journal record of a body change holds.</summary>
    internal static int JournalPartBytes = 1 << 20;

    /// <summary>
    /// The edit history of the document just saved (<see cref="SaveEdits"/>), handed to the copy the host opens on the saved
    /// file (<see cref="AdoptEditHistory"/>), so undo goes on across the save as in VS Code, for a document and a step of any
    /// size; null when taken already, when only run edits were made, or when the old text it needs could not be written out.
    /// </summary>
    public DocxEditHistory? TakeEditHistory()
    {
        lock (_readLock)
        {
            DocxEditHistory? history = _savedHistory;
            _savedHistory = null;
            if (history is not null) history.TypedOn = _typedOn;
            history?.Live?.ForgetTaken();       // (its start of the body still knows this copy's index: that would hold them)
            return history;
        }
    }

    /// <summary>
    /// Takes over the history of the copy that saved this file (<see cref="TakeEditHistory"/>): this copy's body must be
    /// what that one saved, else <see cref="DocxEditRefusedException"/> (the file changed in between). A body held in memory
    /// before and after goes on as it is, compared byte for byte; any other takes the steps in at the first edit or undo, once
    /// indexed, the file being the one saved by its length and write time. A history not taken over is closed. Call before <see cref="AttachJournal"/>.
    /// </summary>
    public void AdoptEditHistory(DocxEditHistory history)
    {
        try { AdoptHistory(history); }
        catch { history.Dispose(); throw; }
    }

    private void AdoptHistory(DocxEditHistory history)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            if (_live is not null || _journal is not null || _carried is not null) throw new InvalidOperationException("The document is already being edited.");
            if (history.Live is not { } held || _index is null || _blockReader.Body is not { } body)
            {
                // (also when this copy was opened before the file was written over: its body is the old one)
                bool isOlder = _index is { } opened && (opened.SourceFileLength, opened.SourceLastWriteTicksUtc) != history.SavedStamp;
                if (isOlder || CurrentStamp() != history.SavedStamp) throw new DocxEditRefusedException("The file is not the one the history was saved to.");
                _typedOn = history.TypedOn;
                try { _carried = history.CarriedSteps(); }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException)
                { throw new DocxEditRefusedException("The undo history's old text could not be written out: " + e.Message); }      // the disk is full
                return;
            }
            if (!body.AsSpan().SequenceEqual(held.Body)) throw new DocxEditRefusedException("The file is not the one the history was saved to.");
            _openedIndex = _index;
            _typedOn = history.TypedOn;
            _live = held;
            _live.Tree.ChangeLock = _readLock;     // the history moves to this document: its changes are made under this lock now
            _live.StyleSetter = SetCascadeStyle;
            CaptureDefaultDirectionLocked();
        }
    }

    /// <summary>
    /// Logs a change already made in memory; when the journal cannot be written (disk full, file held elsewhere) the
    /// change is taken back and the error goes to the caller, so what is held always matches what is logged.
    /// </summary>
    private void JournalOrTakeBack(DocxEditJournalRecord record, Action takeBack) => JournalOrTakeBack([record], takeBack);

    /// <summary>
    /// <see cref="JournalOrTakeBack(DocxEditJournalRecord, Action)"/> for the records of one change (made one at a time as they
    /// are written), all or nothing: a failure halfway cuts the journal back to before the change (<see cref="DocxEditJournal.AppendChange"/>).
    /// </summary>
    private void JournalOrTakeBack(IEnumerable<DocxEditJournalRecord> records, Action takeBack)
    {
        if (_journal is null) return;
        try { _journal.AppendChange(WithHeldAtStart(records)); }
        catch
        {
            takeBack();
            throw;
        }
        _live?.MarkHeldJournaled();
    }

    /// <summary>
    /// Writes the edits into the file (a new package, swapped in; see <see cref="DocxPackageSave"/>) and returns
    /// the saved file's stamp. Refused with <see cref="WordDocumentSourceChangedException"/> when the file
    /// changed since it was opened; an <see cref="IOException"/> when Word holds it. The edits are kept on
    /// failure. After a successful save this document is stale: the host reopens the saved file.
    /// </summary>
    /// <param name="overwriteChangedFile">The user chose to keep this version over a file changed outside since it was opened
    /// (VS Code's "overwrite"): the stamp check is made against the file as it is now.</param>
    public (long Length, long LastWriteTicksUtc) SaveEdits(bool overwriteChangedFile = false)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            _checkedDelete = null;
            try
            {
                DocxRandomAccessIndex index = _index ?? throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
                // before any look at the file: a save cut short may have left it missing
                if (DocxPackageSave.PutBackUnfinished(Path.GetFullPath(FilePath), index.SourceFileLength, index.SourceLastWriteTicksUtc)) _cutShortVersion = _newVersion;
                if (!IsZipPackage(FilePath)) throw new DocxEditRefusedException("Only .docx packages are saved.");
                // the stamp first: a file saved again after the part check fails the save's own stamp check
                (long Length, long Ticks) expected = overwriteChangedFile ? CurrentStamp() : (index.SourceFileLength, index.SourceLastWriteTicksUtc);
                if (overwriteChangedFile) ThrowIfOverwriteUnsafe(index);
                ThrowIfBigBodyChangedOutside();
                FlushJournalForSaveLocked();
                if (_carried is not null && _edits.HasEdits) LiveLocked();      // run edits alone: saved with the history that waits
                if (_live is { } live) return SaveLiveLocked(live, _openedIndex!, overwriteChangedFile ? expected : null);
                IDocxBlockTable table = _blocks;
                var editedRanges = _edits.EditedBlocks
                    .Select(block => (table.BlockStartOffset(block), table.BlockEndOffset(block), _edits.EditedBlock(block)!))
                    .ToList();
                List<EditedBlockShape> shapes = EditedBlockShapesLocked();
                using var part = new DocxEditedPartStream(_blockReader.DocumentXmlView, index.DocumentEntry.UncompressedSize, editedRanges);
                var saved = DocxPackageSave.Save(FilePath, new Dictionary<string, Stream> { [index.DocumentEntry.Name] = part },
                                                 expected.Length, expected.Ticks, written: NoteNewVersionLocked, madeAgain: _cutShortVersion);
                _edits.Clear();
                _savedOver = true;
                // a history that waits, nothing edited since: the body is as it was, so its steps go on to the next copy as they are
                if (_carried is { } waiting) (_savedHistory, _carried) = (new DocxEditHistory(null, waiting, saved), null);
                try { _journal?.Reset(saved.Length, saved.LastWriteTicksUtc); }     // the file holds the edits now
                catch (IOException e)
                {
                    // Next open reports ChangedOutside (old fingerprint) and the host offers to discard.
                    throw new IOException("The document was saved, but its edit journal could not be cleared: " + e.Message, e);
                }
                try { SaveRebasedIndexLocked(index, shapes, saved); }
                catch (Exception e) when (e is IOException or InvalidDataException or UnauthorizedAccessException)
                {
                    // The sidecar keeps the old stamp, so the reopen rejects it and builds the index anew: slower, still right.
                    throw new IOException("The document was saved, but its index could not be updated (it is rebuilt on reopen): " + e.Message, e);
                }
                return saved;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The new version this document's last save wrote (<see cref="DocxEditJournal.NoteNewVersion"/>), known here without a journal too.</summary>
    private (long Length, long LastWriteTicksUtc)? _newVersion;

    /// <summary>The one a save cut short left beside the file: its edits are held here still, so the next save that ends takes it away.</summary>
    private (long Length, long LastWriteTicksUtc)? _cutShortVersion;

    private void NoteNewVersionLocked((long Length, long LastWriteTicksUtc) made)
    {
        _newVersion = made;
        if (_isJournalOnDisk) _journal?.NoteNewVersion(made);
    }

    /// <summary>
    /// A power cut inside the swap puts the original back with the journal's edits, so they are forced to the disk before it begins. A disk that refuses does not stop the save, whose
    /// file may well be on another one: the new version is not noted then, so a save cut short leaves it kept for the user, whatever the journal has.
    /// </summary>
    private void FlushJournalForSaveLocked()
    {
        _isJournalOnDisk = true;
        if (_journal is not { } journal) return;
        journal.OpenAgainIfLost();
        try { journal.FlushToDisk(); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            _isJournalOnDisk = false;
            journal.ForgetNewVersion();
        }
    }

    /// <summary>The save under way has the journal's edits on the disk.</summary>
    private bool _isJournalOnDisk;

    /// <summary>
    /// Keeping this version over a changed file writes this document.xml with the file's other parts as they are now
    /// (Word rewrites styles and settings on every save): safe when everything it refers to is still there and the same
    /// (<see cref="DocxOverwriteReferences"/>), else <see cref="DocxOverwriteRefusedException"/>. Big documents read
    /// their unedited blocks from the file, which changed: never overwritten.
    /// </summary>
    private void ThrowIfOverwriteUnsafe(DocxRandomAccessIndex index)
    {
        if (_live is not { } live || _editedOverRelationships is not { } before)
            throw new DocxOverwriteRefusedException("Only a small document being edited can be saved over a changed file.");
        if (live.IsOverFile)
            throw new DocxOverwriteRefusedException("A big document's unedited text is read from the file, which changed outside: it is not saved over it.");
        if (DocxOverwriteReferences.Conflict(FilePath, index.DocumentEntry.Name, live.Body, before,
                                                       StyleIdsOfTheSaveLocked()) is { } conflict)
            throw new DocxOverwriteRefusedException("This version cannot be saved over the changed file: " + conflict + ".");
    }

    /// <summary>
    /// Writes the edited version to a new file <paramref name="copyPath"/> (which must not exist), leaving this file
    /// untouched - the rescue when this version cannot be saved over a file changed outside. Works while the file changed:
    /// a small document's held body goes with the file's other parts as they are now when every reference still resolves
    /// (as an overwrite would), else its text alone goes into a plain new .docx (paragraphs, tabs, breaks, right-to-left
    /// kept; formatting, pictures and notes not). A big document reads its unedited text from the file, so it is copied
    /// only while the file is unchanged (<see cref="DocxEditRefusedException"/> otherwise). The edits stay held either way.
    /// Returns true when only the text was kept.
    /// </summary>
    public bool SaveEditsAsCopy(string copyPath)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            bool plainTextWritten = false;
            try
            {
                DocxRandomAccessIndex index = _index ?? throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
                if (!File.Exists(FilePath))
                {
                    // deleted or renamed outside: the held body is all there is - its text goes to the copy
                    if (_live is { IsOverFile: true }) ThrowIfBigBodyChangedOutside();     // typed: ChangedOutside (the file is gone)
                    if (_live is not { } held)
                        throw new DocxEditRefusedException(_blockReader.Body is not null
                            ? "No edits are held: there is nothing to save as a copy of the file that is gone."
                            : "The file is gone, and a big document's unedited text was in it: no copy can be made.");
                    plainTextWritten = true;
                    DocxPlainTextPackage.Write(copyPath, held.Body, _defaultRightToLeft);
                    return true;
                }
                if (!IsZipPackage(FilePath)) throw new DocxEditRefusedException("Only .docx packages are saved.");
                DocxRandomAccessIndex opened = _live is null ? index : _openedIndex!;
                (long Length, long Ticks) now = CurrentStamp();
                bool changed = now != (opened.SourceFileLength, opened.SourceLastWriteTicksUtc);
                // a held body keeps the direction taken when its editing began: the styles may hold edits since, taken back later
                if (_live is null) CaptureDefaultDirectionLocked();
                if (_live is { IsOverFile: true } overFile)
                {
                    if (changed) ThrowIfBigBodyChangedOutside();       // typed: ChangedOutside, naming the journal and the text rescue
                    using Stream streamed = BodyStreamForSaveLocked(overFile);
                    var overFileParts = new Dictionary<string, Stream> { [opened.DocumentEntry.Name] = streamed };
                    using MemoryStream? overFileStyles = StylesPartWithAddedStylesLocked(now.Length, now.Ticks);
                    if (overFileStyles is not null) overFileParts[_parts.PartNames.Styles!] = overFileStyles;
                    using NotesSaveParts overFileNotes = NotesPartsForSaveLocked(overFile, opened);
                    foreach (var notesPart in overFileNotes.Replaced) overFileParts[notesPart.Key] = notesPart.Value;
                    DocxPackageSave.SaveCopy(FilePath, copyPath, overFileParts, now.Length, now.Ticks, overFileNotes.Added, overFileNotes.Removed);
                    return false;
                }
                if (_live is { } live)
                {
                    if (changed && (_editedOverRelationships is not { } before
                                    || DocxOverwriteReferences.Conflict(FilePath, opened.DocumentEntry.Name, live.Body, before,
                                           StyleIdsOfTheSaveLocked()) is not null))
                    {
                        plainTextWritten = true;
                        DocxPlainTextPackage.Write(copyPath, live.Body, _defaultRightToLeft);
                        return true;
                    }
                    using var body = new MemoryStream(live.Body, writable: false);
                    var parts = new Dictionary<string, Stream> { [opened.DocumentEntry.Name] = body };
                    using MemoryStream? styles = StylesPartWithAddedStylesLocked(now.Length, now.Ticks);
                    if (styles is not null) parts[_parts.PartNames.Styles!] = styles;
                    using NotesSaveParts notes = NotesPartsForSaveLocked(live, opened);
                    foreach (var notesPart in notes.Replaced) parts[notesPart.Key] = notesPart.Value;
                    DocxPackageSave.SaveCopy(FilePath, copyPath, parts, now.Length, now.Ticks, notes.Added, notes.Removed);
                    return false;
                }
                if (changed)
                    throw new DocxEditRefusedException(_blockReader.Body is not null
                        ? "No edits are held: there is nothing to save as a copy of the changed file."
                        : "A big document's unedited text is read from the file, which changed outside: no copy can be made.");
                IDocxBlockTable table = _blocks;
                var editedRanges = _edits.EditedBlocks
                    .Select(block => (table.BlockStartOffset(block), table.BlockEndOffset(block), _edits.EditedBlock(block)!))
                    .ToList();
                using var part = new DocxEditedPartStream(_blockReader.DocumentXmlView, index.DocumentEntry.UncompressedSize, editedRanges);
                DocxPackageSave.SaveCopy(FilePath, copyPath, new Dictionary<string, Stream> { [index.DocumentEntry.Name] = part },
                                         index.SourceFileLength, index.SourceLastWriteTicksUtc);
                return false;
            }
            catch (Exception exception) when (exception is FileNotFoundException or DirectoryNotFoundException
                                              && !File.Exists(FilePath) && _live is not null
                                              // the copy's own folder or drive failing is not retried: only the file gone while it was read
                                              && !plainTextWritten && !_live.IsOverFile && Directory.Exists(Path.GetDirectoryName(Path.GetFullPath(copyPath))))
            {
                DocxPlainTextPackage.Write(copyPath, _live!.Body, _defaultRightToLeft);      // gone while it was read
                return true;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// The edit history for the file <see cref="SaveEditsAsCopy"/> just wrote (<paramref name="copyPath"/>: where it is now; asked before it is put in another file's
    /// place, so that what is measured is what was written), for the document the host opens
    /// on it (<see cref="AdoptEditHistory"/>): a Save As goes on in the new file with its undo, back past earlier saves too. LibreOffice: objstor.cxx
    /// <c>SfxObjectShell::DoSaveCompleted</c>, <c>pMedium = pNewMed</c>, another file under the same document. This document keeps its own edits and history:
    /// another view may go on in it. Null when there is nothing to undo or redo, or when the old text could not be written out (a full disk)
    /// or read any more (a big document's file changed outside).
    /// Not for a copy of plain text only: its body is another. O(pieces of the body and the steps), and one read of the text the body no longer has.
    /// </summary>
    public DocxEditHistory? CopyEditHistory(string copyPath)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            if (!CanUndo && !CanRedo) return null;
            try
            {
                if (LiveLocked() is not { } live) return null;
                var copy = new FileInfo(copyPath);
                (long Length, long LastWriteTicksUtc) stamp = (copy.Length, copy.LastWriteTimeUtc.Ticks);
                if (live.Parts.Count > 0) NamedIdsLocked();
                DocxCarriedHistory carried = live.Carry(OpenHistoryFile, isCopy: true);
                live.CompleteCopied(carried);
                return new DocxEditHistory(null, carried, stamp);
            }
            // (refused: the file changed since the copy was written, and the old text is in it. The copy is whole all the same)
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or DocxEditRefusedException) { return null; }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// Keeps the paragraphs' default direction as the file's styles have it (editing begins, a history is taken over, a copy is
    /// made of a document not edited), before any style edit: a text-only rescue copy of a file gone since then gets it right too.
    /// </summary>
    private void CaptureDefaultDirectionLocked()
    {
        _defaultRightToLeft = _styles.ResolveParagraphStyle(null).IsRightToLeft;
    }

    private (long Length, long Ticks) CurrentStamp()
    {
        var file = new FileInfo(FilePath);
        return (file.Length, file.LastWriteTimeUtc.Ticks);
    }

    /// <summary>A small document's save: the body held is the new document.xml; its history waits for the saved file's copy.</summary>
    private (long Length, long LastWriteTicksUtc) SaveLiveLocked(DocxLiveBody live, DocxRandomAccessIndex opened, (long Length, long Ticks)? expected)
    {
        if (live.Parts.Count > 0) NamedIdsLocked();      // while the file has the headers as they were: the history may bring them back
        // the body streamed through the pieces in order (VS Code createSnapshot -> read chunks): original pieces read from
        // the held body or the file's inflation view, added pieces from their buffers; never flattened
        using Stream part = BodyStreamForSaveLocked(live);
        var parts = new Dictionary<string, Stream> { [opened.DocumentEntry.Name] = part };
        using MemoryStream? styles = StylesPartWithAddedStylesLocked(expected?.Length ?? opened.SourceFileLength, expected?.Ticks ?? opened.SourceLastWriteTicksUtc);
        if (styles is not null) parts[_parts.PartNames.Styles!] = styles;
        using NotesSaveParts notes = NotesPartsForSaveLocked(live, opened);
        foreach (var notesPart in notes.Replaced) parts[notesPart.Key] = notesPart.Value;
        // a big document's history reads the file the save replaces: made ready for the saved one while the old one is there
        DocxCarriedHistory? carried = null;
        if (live.IsOverFile)
        {
            long began = System.Diagnostics.Stopwatch.GetTimestamp();
            try { carried = live.Carry(OpenHistoryFile); }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }      // the disk is full: the save goes on, without the history (the host is told: null)
            CarryTicksForTest += System.Diagnostics.Stopwatch.GetTimestamp() - began;
        }
        (long Length, long LastWriteTicksUtc) saved;
        try
        {
            saved = DocxPackageSave.Save(FilePath, parts,
                                         expected?.Length ?? opened.SourceFileLength, expected?.Ticks ?? opened.SourceLastWriteTicksUtc, notes.Added, notes.Removed, NoteNewVersionLocked, _cutShortVersion);
        }
        catch { carried?.Written?.Dispose(); throw; }       // the history stays with this document
        _savedOver = true;
        live.MarkSaved();
        if (live.IsOverFile)
        {
            if (carried is not null) live.CompleteCarried(carried);
            live.DisposeHeld(carried);
        }
        _savedHistory = live.IsOverFile ? carried is null ? null : new DocxEditHistory(null, carried, saved) : new DocxEditHistory(live, null, saved, _journal?.JournalPath);
        _live = null;       // the file holds the edits now
        try { _journal?.Reset(saved.Length, saved.LastWriteTicksUtc); }
        catch (IOException e) { throw new IOException("The document was saved, but its edit journal could not be cleared: " + e.Message, e); }
        return saved;       // no sidecar: a small document is indexed on open
    }

    /// <summary>
    /// The edited body as a stream through the piece tree (<see cref="DocxPieceTreeStream"/>). Over a big document's file it
    /// lets the file go once read to its end: the save then replaces the file (Windows refuses to replace a file still open).
    /// </summary>
    private Stream BodyStreamForSaveLocked(DocxLiveBody live) =>
        live.IsOverFile ? new DocxReleasingStream(new DocxPieceTreeStream(live.Tree), () => _releasableFile?.Release()) : new DocxPieceTreeStream(live.Tree);

    /// <summary>A block's XML as the block reader reads it (the body as it stands), without the run-edit overlays.</summary>
    private string BodyBlockXmlLocked(int blockIndex)
    {
        (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) = _blockReader.ReadBlockBytes(blockIndex, 1);
        if (blocks.Count == 0) throw new ArgumentOutOfRangeException(nameof(blockIndex), $"Block {blockIndex} is not in the document.");
        return Encoding.UTF8.GetString(bytes, blocks[0].start, blocks[0].length);
    }

    private string CurrentBlockXmlLocked(int blockIndex)
    {
        (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) = _blockReader.ReadBlockBytes(blockIndex, 1);
        if (blocks.Count == 0) throw new ArgumentOutOfRangeException(nameof(blockIndex), $"Block {blockIndex} is not in the document.");
        byte[]? edited = _edits.EditedBlock(blockIndex);
        return edited is not null ? Encoding.UTF8.GetString(edited) : Encoding.UTF8.GetString(bytes, blocks[0].start, blocks[0].length);
    }

    private static bool IsZipPackage(string path)
    {
        using FileStream file = WordDocumentFileStream.OpenShared(path);
        return file.ReadByte() == 'P' && file.ReadByte() == 'K';
    }
}

/// <summary>An edit history carried from the copy that saved a document to the copy of the saved file: a small one's body with its undo / redo, or a big one's steps.</summary>
public sealed class DocxEditHistory : IDisposable
{
    private readonly DocxCarriedHistory? _carried;
    private readonly string? _journalPath;

    internal DocxEditHistory(DocxLiveBody? live, DocxCarriedHistory? carried, (long Length, long LastWriteTicksUtc) savedStamp, string? journalPath = null)
    {
        _journalPath = journalPath;
        Live = live;
        _carried = carried;
        SavedStamp = savedStamp;
    }

    internal DocxLiveBody? Live { get; }
    internal (long Length, long LastWriteTicksUtc) SavedStamp { get; }
    /// <summary>Where the user was typing at the save.</summary>
    internal DocxWindowedDocument.TypedOn? TypedOn { get; set; }

    /// <summary>The steps alone (a small document that grew over the limit of the held ones: what they need of its old body is written out as a big one's is).</summary>
    internal DocxCarriedHistory CarriedSteps()
    {
        if (_carried is not null) return _carried;
        DocxCarriedHistory carried = Live!.Carry(() => _journalPath is null ? null : DocxWindowedDocument.NewHistoryFile(_journalPath));
        Live.CompleteCarried(carried);
        Live.DisposeHeld(carried);
        return carried;
    }

    /// <summary>For a history no document takes over.</summary>
    public void Dispose()
    {
        _carried?.Dispose();
        Live?.DisposeHeld();
    }
}

/// <summary>The index's block bounds and the piece tree's disagree (<see cref="DocxWindowedDocument.VerifiesTreeBoundsForTest"/>).</summary>
internal sealed class DocxTreeBoundsException(string message) : InvalidOperationException(message);
