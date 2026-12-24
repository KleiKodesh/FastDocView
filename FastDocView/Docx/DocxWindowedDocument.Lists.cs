namespace FastDocView.Docx;

/// <summary>What a host lists of blocks [<paramref name="First"/>, First + Lengths.Length): their text lengths, headings, note references and saved page breaks.</summary>
public sealed record DocxBlockLists(int First, int[] Lengths, WordDocumentHeading[] Headings, WordDocumentNoteReference[] Notes, WordDocumentPageAnchor[] PageBreaks);

/// <summary>
/// The lists a host holds of the whole document, kept by what each edit tells instead of read again. VS Code: a model's content change has its
/// version (textModel.ts _doApplyEdits: _increaseVersionId, the event carries getVersionId()), and a view skips one it has already read
/// (viewModelLines.ts onModelLinesInserted: versionId &lt;= _validModelVersionId). LibreOffice shifts the note list from the changed node on
/// (ftnidx.cxx SwFootnoteIdxs::UpdateFootnote).
/// </summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>
    /// Counts up with every change of the block lists: any edit, undo or redo, and when the index gets complete. It goes on across a save
    /// (<see cref="AdoptEditHistory"/>: the same body), so what a host holds then holds too.
    /// </summary>
    public int ListsVersion { get { lock (_readLock) return _listsVersion; } }
    private int _listsVersion = 1;
    private bool _isListsVersionCarried;

    /// <summary>Whether the whole lists can be read under <see cref="ListsVersion"/>: not while the document is being indexed.</summary>
    public bool HasWholeLists { get { lock (_readLock) return _index is not null; } }

    /// <summary>The most blocks an edit's reply lists; past it the host reads the lists whole.</summary>
    public const int MaxListedBlocks = 4096;

    /// <summary>
    /// The lists of the blocks <paramref name="change"/> changed, one a range (its <see cref="DocxBlocksChange.ChangedBlocks"/>, else all of it),
    /// numbered as the change tells them; null: too many, the whole document, or not indexed yet. O(log n) a block and an item in them.
    /// </summary>
    /// <param name="moved">How far the blocks moved since the change (a later change before them).</param>
    public DocxBlockLists[]? ListsOf(DocxBlocksChange change, int moved = 0)
    {
        lock (_readLock)
        {
            if (change.IsWhole || _index is not { } index) return null;
            int[] ranges = change.ChangedBlocks ?? [change.First, change.NewLast];
            long blocks = 0;
            for (int k = 0; k < ranges.Length; k += 2) blocks += ranges[k + 1] - ranges[k] + 1;
            if (blocks > MaxListedBlocks) return null;
            var lists = new DocxBlockLists[ranges.Length / 2];
            for (int k = 0; k < lists.Length; k++)
            {
                int first = ranges[2 * k] + moved, last = Math.Min(ranges[2 * k + 1] + moved, _blocks.BlockCount - 1);
                var lengths = new int[Math.Max(0, last - first + 1)];
                for (int i = 0; i < lengths.Length; i++) lengths[i] = EstimatedTextLength(first + i);
                (WordDocumentHeading[] headings, DocxNoteReference[] notes, WordDocumentPageAnchor[] pages) = lengths.Length == 0 ? ([], [], []) : index.ItemsIn(first, last);
                lists[k] = new DocxBlockLists(first - moved, lengths, headings.Select(heading => heading with { BlockIndex = heading.BlockIndex - moved }).ToArray(),
                                              notes.Select(note => new WordDocumentNoteReference(note.Kind, note.Number, note.BlockIndex - moved)).ToArray(),
                                              pages.Select(page => page with { BlockIndex = page.BlockIndex - moved }).ToArray());
            }
            return lists;
        }
    }
}

/// <summary>
/// The changes of one call of the host (an edit, or several steps undone at once) with their lists. A change that no later step joins is listed
/// when the next one is made: by then that one may stand before it, so its blocks are read where they are now. Hold the document meanwhile.
/// </summary>
public sealed class DocxToldChanges(DocxWindowedDocument document)
{
    private readonly List<DocxBlockLists[]?> _lists = [];
    private DocxUndoneChange? _changes;

    /// <summary><see cref="DocxWindowedDocument.ListsVersion"/> before the first change.</summary>
    public int From { get; } = document.ListsVersion;

    /// <summary>What was made so far (null: nothing).</summary>
    public DocxUndoneChange? Changes => _changes;

    public void Add(DocxUndoneChange next)
    {
        int before = _changes?.Blocks.Length ?? 0;
        DocxBlocksChange? last = before > 0 ? _changes!.Blocks[before - 1] : null;
        _changes = _changes?.Then(next) ?? next;
        if (last is not { } closed || _changes.Blocks.Length <= before) return;
        int moved = 0;
        for (int i = before; i < _changes.Blocks.Length; i++)
            if (_changes.Blocks[i] is var later && later.First <= closed.First) moved += later.NewLast - later.OldLast;
        _lists.Add(document.ListsOf(closed, moved));
    }

    /// <summary>The changes and each one's lists; the version now.</summary>
    public (DocxUndoneChange? Changes, DocxBlockLists[]?[] Lists, int Version) Take()
    {
        if (_changes is { Blocks.Length: > 0 } made)
            while (_lists.Count < made.Blocks.Length) _lists.Add(_lists.Count == made.Blocks.Length - 1 ? document.ListsOf(made.Blocks[_lists.Count]) : null);
        return (_changes, _lists.ToArray(), document.ListsVersion);
    }
}
