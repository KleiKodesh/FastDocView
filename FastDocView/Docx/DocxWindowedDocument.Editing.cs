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
    /// <summary>A small document's edited body (in-memory mode, step 2b); null until its first edit, and always in sidecar mode.</summary>
    private DocxLiveBody? _live;
    /// <summary>The index made at open: its source stamp and notes parts stay until the save (a live body's index is scanned again after each edit).</summary>
    private DocxRandomAccessIndex? _openedIndex;
    private DocxEditJournal? _journal;
    /// <summary>Set by a successful <see cref="SaveEdits"/>: the file is new and this document's index describes the old one.</summary>
    private bool _savedOver;

    private void ThrowIfSavedOver()
    {
        if (_savedOver) throw new InvalidOperationException("The document was saved; reopen it to read or edit the saved file.");
    }

    public bool HasEdits => _live?.HasEdits ?? _edits.HasEdits;
    public bool CanUndo => _live?.CanUndo ?? _edits.CanUndo;
    public bool CanRedo => _live?.CanRedo ?? _edits.CanRedo;

    /// <summary>
    /// Whether paragraphs can be split and joined (<see cref="ApplyParagraphEdit"/>): a small document whose body is held
    /// (in-memory mode). A big one takes run edits only for now: its index would need the block count changed in place.
    /// </summary>
    public bool EditsParagraphs => _live is not null || _blockReader.Body is not null;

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

    /// <summary>
    /// The blocks that hold unsaved edits, in body order (after a recovery: the ones to draw again). Empty for a small
    /// document (<see cref="EditsParagraphs"/>): its blocks may have come and gone, so the host draws it all again.
    /// </summary>
    public IReadOnlyList<int> EditedBlocks { get { lock (_readLock) return _live is null ? _edits.EditedBlocks.ToList() : []; } }

    /// <summary>
    /// Replays the journal's records. A record that no longer applies (the document reader changed its rules) ends
    /// the replay: the journal is rewritten with the records that did apply, so it matches the edits held.
    /// </summary>
    private void ReplayLocked(DocxEditJournal journal)
    {
        var applied = new List<DocxEditJournalRecord>();
        foreach (DocxEditJournalRecord record in journal.FoundRecords)
        {
            try
            {
                switch (record)
                {
                    case DocxEditJournalEdit edit: ApplyEditLocked(edit.BlockIndex, edit.Edit); break;
                    case DocxEditJournalParagraph paragraph: ApplyParagraphEditLocked(paragraph.BlockIndex, paragraph.Edit); break;
                    case DocxEditJournalUndo: UndoLocked(); break;
                    case DocxEditJournalRedo: RedoLocked(); break;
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

    /// <summary>The paragraph's text as <see cref="DocxParagraphReplaceText"/> counts it (its runs' texts one after another).</summary>
    public string ParagraphText(int blockIndex) => DocxParagraphEditor.Text(BlockXml(blockIndex));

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
                ThrowIfJournalWaiting();
                ApplyEditLocked(blockIndex, edit);
                JournalOrTakeBack(new DocxEditJournalEdit(blockIndex, edit), TakeBackLastLocked);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// Splits or joins paragraphs (Enter, Backspace at a paragraph's start): see <see cref="DocxParagraphEditor"/>. Small
    /// documents only (<see cref="EditsParagraphs"/>). The block count changes: the host lays the document out again from
    /// <see cref="BlockCount"/>. A split puts the new paragraph at <paramref name="blockIndex"/> + 1.
    /// </summary>
    public void ApplyParagraphEdit(int blockIndex, DocxParagraphEdit edit)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                ThrowIfJournalWaiting();
                ApplyParagraphEditLocked(blockIndex, edit);
                JournalOrTakeBack(new DocxEditJournalParagraph(blockIndex, edit), TakeBackLastLocked);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private void ThrowIfJournalWaiting()
    {
        if (_journal?.State == DocxEditJournalState.ChangedOutside)
            throw new DocxEditRefusedException("Unsaved edits of another version of this document are waiting: recover or discard them first.");
    }

    private void ThrowUnlessParagraph(int blockIndex)
    {
        if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.");
        if (blockIndex < 0 || blockIndex >= _blocks.BlockCount || _blocks.BlockKindOf(blockIndex) != WordDocumentBlockKind.Paragraph)
            throw new DocxEditRefusedException($"Block {blockIndex} is not a paragraph of this document: only paragraphs are edited.");
    }

    private void ApplyEditLocked(int blockIndex, DocxRunEdit edit)
    {
        ThrowUnlessParagraph(blockIndex);
        if (LiveLocked() is { } live)
        {
            string edited = DocxRunEditor.Apply(CurrentBlockXmlLocked(blockIndex), edit);
            live.Replace(_blocks.BlockStartOffset(blockIndex), _blocks.BlockEndOffset(blockIndex), edited, blockIndex);
            ReindexLiveLocked();
            return;
        }
        _edits.Apply(blockIndex, CurrentBlockXmlLocked(blockIndex), edit);
        _blockReader.Edits = _edits;
    }

    private void ApplyParagraphEditLocked(int blockIndex, DocxParagraphEdit edit)
    {
        ThrowUnlessParagraph(blockIndex);
        DocxLiveBody live = LiveLocked() ?? throw new DocxEditRefusedException("Paragraphs are split and joined in small documents only for now.");
        switch (edit)
        {
            case DocxParagraphSplit split:
                (string first, string second) = DocxParagraphEditor.Split(CurrentBlockXmlLocked(blockIndex), split.RunIndex, split.Offset);
                live.Replace(_blocks.BlockStartOffset(blockIndex), _blocks.BlockEndOffset(blockIndex), first + second, blockIndex);
                break;
            case DocxParagraphJoinNext:
                // The next paragraph, past body-level markup between the two (a bookmark or comment range end, a proofing mark:
                // blocks of their own, kind Other), which is kept, after the joined paragraph.
                int next = blockIndex + 1;
                while (next < _blocks.BlockCount && _blocks.BlockKindOf(next) == WordDocumentBlockKind.Other)
                {
                    // only empty markup is passed over: a block of its own with content (a content control's paragraphs) stays between
                    if (DocxEditXmlTags.Read(CurrentBlockXmlLocked(next)).Any(tag => tag.LocalName is "p" or "t" or "tbl" or "drawing" or "pict" or "object"))
                        throw new DocxEditRefusedException("Content lies between the two paragraphs: they are not joined.");
                    next++;
                }
                ThrowUnlessParagraph(next);
                string joined = DocxParagraphEditor.Join(CurrentBlockXmlLocked(blockIndex), CurrentBlockXmlLocked(next));
                long gapStart = _blocks.BlockEndOffset(blockIndex), gapEnd = _blocks.BlockStartOffset(next);
                string gap = Encoding.UTF8.GetString(live.Body, (int)gapStart, (int)(gapEnd - gapStart));
                live.Replace(_blocks.BlockStartOffset(blockIndex), _blocks.BlockEndOffset(next),
                             joined + (string.IsNullOrWhiteSpace(gap) ? "" : gap), blockIndex);
                break;
            case DocxParagraphReplaceText replace:
                string replaced = DocxParagraphEditor.ReplaceText(CurrentBlockXmlLocked(blockIndex), replace.Offset, replace.Length, replace.Text);
                live.Replace(_blocks.BlockStartOffset(blockIndex), _blocks.BlockEndOffset(blockIndex), replaced, blockIndex, replace.ContinuesUndoStep);
                break;
            default: throw new ArgumentException($"Unknown paragraph edit {edit.GetType().Name}.", nameof(edit));
        }
        ReindexLiveLocked();
    }

    /// <summary>The live body of a small document, made at its first edit; null in sidecar mode.</summary>
    private DocxLiveBody? LiveLocked()
    {
        if (_live is null && _blockReader.Body is { } body)
        {
            _openedIndex = _index;
            _live = new DocxLiveBody(body);
        }
        return _live;
    }

    /// <summary>
    /// The live body's index scanned again (one pass over a small body) and every fact taken from the old one dropped:
    /// note numbers, sections, headings, cached note / header HTML (fields in them read headings and numbers).
    /// </summary>
    private void ReindexLiveLocked()
    {
        DocxLiveBody live = _live!;
        DocxRandomAccessIndex index = DocxRandomAccessIndexBuilder.ReindexBody(live.Body, _parts, _openedIndex!);
        DocxBlockXmlReader reader = DocxBlockXmlReader.OverBody(live.Body, index, _parts);
        _blockReader.Dispose();
        _blockReader = reader;
        _index = index;
        _blocks = reader.Table;
        _noteNumbers.Clear();
        _noteReferencesRecorded = 0;
        _footnoteCount = 0;
        _endnoteCount = 0;
        RecordNewNoteReferences();
        _noteNumbering = null;
        _sections = null;
        _headingsSnapshot = null;
        _noteReferences = null;
        _firstNoteIndexById = null;
        _noteReferenceCounts = null;
        _noteHtmlCache.Clear();
        _noteHtmlCacheCharacters = 0;
        _headerFooterHtmlCache.Clear();
        _headerFooterHtmlCacheCharacters = 0;
        _searchFields = null;
    }

    private void TakeBackLastLocked()
    {
        if (_live is { } live)
        {
            live.TakeBackLast();
            ReindexLiveLocked();
        }
        else _edits.Undo();
    }

    private int? UndoLocked()
    {
        if (_live is not { } live) return _edits.Undo();
        int? block = live.Undo();
        if (block is not null) ReindexLiveLocked();
        return block;
    }

    private int? RedoLocked()
    {
        if (_live is not { } live) return _edits.Redo();
        int? block = live.Redo();
        if (block is not null) ReindexLiveLocked();
        return block;
    }

    /// <summary>Takes back the last edit; returns the block to draw again, or null.</summary>
    public int? Undo()
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            int? block = UndoLocked();
            if (block is not null) JournalOrTakeBack(new DocxEditJournalUndo(), () => RedoLocked());
            return block;
        }
    }

    /// <summary>Makes the last undone edit again; returns the block to draw again, or null.</summary>
    public int? Redo()
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            int? block = RedoLocked();
            if (block is not null) JournalOrTakeBack(new DocxEditJournalRedo(), () => UndoLocked());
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
                if (_live is { } live) return SaveLiveLocked(live, _openedIndex!);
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

    /// <summary>A small document's save: the body held is the new document.xml.</summary>
    private (long Length, long LastWriteTicksUtc) SaveLiveLocked(DocxLiveBody live, DocxRandomAccessIndex opened)
    {
        using var part = new MemoryStream(live.Body, writable: false);
        var saved = DocxPackageSave.Save(FilePath, new Dictionary<string, Stream> { [opened.DocumentEntry.Name] = part },
                                         opened.SourceFileLength, opened.SourceLastWriteTicksUtc);
        _savedOver = true;
        _live = null;       // the file holds the edits now
        try { _journal?.Reset(saved.Length, saved.LastWriteTicksUtc); }
        catch (IOException e) { throw new IOException("The document was saved, but its edit journal could not be cleared: " + e.Message, e); }
        return saved;       // no sidecar: a small document is indexed on open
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
