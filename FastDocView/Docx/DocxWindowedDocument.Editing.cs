using System.Text;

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
    private DocxEditJournal? _journal;
    /// <summary>Set by a successful <see cref="SaveEdits"/>: the file is new and this document's index describes the old one.</summary>
    private bool _savedOver;

    private void ThrowIfSavedOver()
    {
        if (_savedOver) throw new InvalidOperationException("The document was saved; reopen it to read or edit the saved file.");
    }

    public bool HasEdits => _edits.HasEdits;
    public bool CanUndo => _edits.CanUndo;
    public bool CanRedo => _edits.CanRedo;

    /// <summary>
    /// Starts logging this document's edits to its journal in <paramref name="journalFolder"/> (the host's folder for
    /// journals). Unsaved edits found there from an earlier session on this same version of the file are replayed
    /// first (<see cref="DocxEditJournalState.Recoverable"/>; the blocks to draw again are <see cref="EditedBlocks"/>).
    /// Edits of another version are not replayed (<see cref="DocxEditJournalState.ChangedOutside"/>): the host asks,
    /// then <see cref="DiscardJournal"/> - until then editing is refused, so the old records are not mixed with new ones.
    /// </summary>
    public DocxEditJournalState AttachJournal(string journalFolder)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                DocxRandomAccessIndex index = _index ?? throw new DocxEditRefusedException("The document is still being indexed.");
                if (_journal is not null) throw new InvalidOperationException("A journal is already attached.");
                DocxEditJournal journal = DocxEditJournal.Open(journalFolder, FilePath, index.SourceFileLength, index.SourceLastWriteTicksUtc);
                _journal = journal;
                if (journal.State == DocxEditJournalState.Recoverable) ReplayLocked(journal);
                return journal.State;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>Drops the attached journal's records (the user chose not to recover them); editing goes on with an empty journal.</summary>
    public void DiscardJournal() { lock (_readLock) _journal?.Discard(); }

    /// <summary>Forces the journal to the disk (survives power loss). For idle moments: it costs a disk flush.</summary>
    public void FlushJournalToDisk() { lock (_readLock) _journal?.FlushToDisk(); }

    /// <summary>The blocks that hold unsaved edits, in body order (after a recovery: the ones to draw again).</summary>
    public IReadOnlyList<int> EditedBlocks { get { lock (_readLock) return _edits.EditedBlocks.ToList(); } }

    /// <summary>
    /// Replays the journal's records. A record that no longer applies (the document reader changed its rules) ends
    /// the replay: the journal is rewritten with the records that did apply, so it matches the edits held.
    /// </summary>
    private void ReplayLocked(DocxEditJournal journal)
    {
        _blockReader.Edits = _edits;
        var applied = new List<DocxEditJournalRecord>();
        foreach (DocxEditJournalRecord record in journal.FoundRecords)
        {
            try
            {
                switch (record)
                {
                    case DocxEditJournalEdit edit:
                        if (edit.BlockIndex < 0 || edit.BlockIndex >= _blocks.BlockCount || _blocks.BlockKindOf(edit.BlockIndex) != WordDocumentBlockKind.Paragraph)
                            throw new DocxEditRefusedException($"Journal record for block {edit.BlockIndex}, which is not a paragraph of this document.");
                        _edits.Apply(edit.BlockIndex, CurrentBlockXmlLocked(edit.BlockIndex), edit.Edit);
                        break;
                    case DocxEditJournalUndo: _edits.Undo(); break;
                    case DocxEditJournalRedo: _edits.Redo(); break;
                }
                applied.Add(record);
            }
            catch (Exception e) when (e is DocxEditRefusedException or ArgumentException or InvalidDataException)
            {
                journal.Discard();
                foreach (DocxEditJournalRecord kept in applied) journal.Append(kept);
                break;
            }
        }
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

    /// <summary>The text of each addressable run of paragraph <paramref name="blockIndex"/> (see <see cref="DocxRunEditor"/>).</summary>
    public IReadOnlyList<string> RunTexts(int blockIndex) => DocxRunEditor.RunTexts(BlockXml(blockIndex));

    /// <summary>
    /// Applies <paramref name="edit"/> to paragraph <paramref name="blockIndex"/>. Throws
    /// <see cref="DocxEditRefusedException"/> for a place the editor does not model yet; nothing changes then.
    /// </summary>
    public void ApplyEdit(int blockIndex, DocxRunEdit edit)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.");
                if (_blocks.BlockKindOf(blockIndex) != WordDocumentBlockKind.Paragraph) throw new DocxEditRefusedException("Only paragraphs are edited.");
                if (_journal?.State == DocxEditJournalState.ChangedOutside)
                    throw new DocxEditRefusedException("Unsaved edits of another version of this document are waiting: recover or discard them first.");
                _edits.Apply(blockIndex, CurrentBlockXmlLocked(blockIndex), edit);
                _blockReader.Edits = _edits;
                JournalOrTakeBack(new DocxEditJournalEdit(blockIndex, edit), () => _edits.Undo());
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>Takes back the last edit; returns the block to draw again, or null.</summary>
    public int? Undo()
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            int? block = _edits.Undo();
            if (block is not null) JournalOrTakeBack(new DocxEditJournalUndo(), () => _edits.Redo());
            return block;
        }
    }

    /// <summary>Makes the last undone edit again; returns the block to draw again, or null.</summary>
    public int? Redo()
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            int? block = _edits.Redo();
            if (block is not null) JournalOrTakeBack(new DocxEditJournalRedo(), () => _edits.Undo());
            return block;
        }
    }

    /// <summary>
    /// Logs a change already made in memory; when the journal cannot be written (disk full, file held elsewhere) the
    /// change is taken back and the error goes to the caller, so what is held always matches what is logged.
    /// </summary>
    private void JournalOrTakeBack(DocxEditJournalRecord record, Action takeBack)
    {
        if (_journal is null) return;
        try { _journal.Append(record); }
        catch
        {
            takeBack();
            throw;
        }
    }

    /// <summary>
    /// Writes the edits into the file (a new package, swapped in; see <see cref="DocxPackageSave"/>) and returns
    /// the saved file's stamp. Refused with <see cref="WordDocumentSourceChangedException"/> when the file
    /// changed since it was opened; an <see cref="IOException"/> when Word holds it. The edits are kept on
    /// failure. After a successful save this document is stale: the host reopens the saved file.
    /// </summary>
    public (long Length, long LastWriteTicksUtc) SaveEdits()
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                DocxRandomAccessIndex index = _index ?? throw new DocxEditRefusedException("The document is still being indexed.");
                if (!IsZipPackage(FilePath)) throw new DocxEditRefusedException("Only .docx packages are saved.");
                IDocxBlockTable table = _blocks;
                var editedRanges = _edits.EditedBlocks
                    .Select(block => (table.BlockStartOffset(block), table.BlockEndOffset(block), _edits.EditedBlock(block)!))
                    .ToList();
                List<EditedBlockShape> shapes = EditedBlockShapesLocked();
                using var part = new DocxEditedPartStream(_blockReader.DocumentXmlView, index.DocumentEntry.UncompressedSize, editedRanges);
                var saved = DocxPackageSave.Save(FilePath, new Dictionary<string, Stream> { [index.DocumentEntry.Name] = part },
                                                 index.SourceFileLength, index.SourceLastWriteTicksUtc);
                _edits.Clear();
                _savedOver = true;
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
