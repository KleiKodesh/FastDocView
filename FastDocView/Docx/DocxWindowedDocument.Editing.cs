using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Editing (docs/EDITING-PLAN.md, step 2): run edits on one paragraph at a time, held in
/// <see cref="DocxBodyEdits"/> over the unchanged file and drawn by <see cref="RenderBlocks"/> like any block;
/// undo / redo per edit; <see cref="SaveEdits"/> writes a new package through <see cref="DocxPackageSave"/>.
/// Only the edited paragraphs are ever read or held. Edits change no block's kind, style or count, so the
/// index stays valid until the save; after a save the host reopens the document on the saved file.
/// </summary>
public sealed partial class DocxWindowedDocument
{
    private readonly DocxBodyEdits _edits = new();
    /// <summary>Set by a successful <see cref="SaveEdits"/>: the file is new and this document's index describes the old one.</summary>
    private bool _savedOver;

    private void ThrowIfSavedOver()
    {
        if (_savedOver) throw new InvalidOperationException("The document was saved; reopen it to read or edit the saved file.");
    }

    public bool HasEdits => _edits.HasEdits;
    public bool CanUndo => _edits.CanUndo;
    public bool CanRedo => _edits.CanRedo;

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
                _edits.Apply(blockIndex, CurrentBlockXmlLocked(blockIndex), edit);
                _blockReader.Edits = _edits;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>Takes back the last edit; returns the block to draw again, or null.</summary>
    public int? Undo() { lock (_readLock) { ThrowIfSavedOver(); return _edits.Undo(); } }

    /// <summary>Makes the last undone edit again; returns the block to draw again, or null.</summary>
    public int? Redo() { lock (_readLock) { ThrowIfSavedOver(); return _edits.Redo(); } }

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
                using var part = new DocxEditedPartStream(_blockReader.DocumentXmlView, index.DocumentEntry.UncompressedSize, editedRanges);
                var saved = DocxPackageSave.Save(FilePath, new Dictionary<string, Stream> { [index.DocumentEntry.Name] = part },
                                                 index.SourceFileLength, index.SourceLastWriteTicksUtc);
                _edits.Clear();
                _savedOver = true;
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
