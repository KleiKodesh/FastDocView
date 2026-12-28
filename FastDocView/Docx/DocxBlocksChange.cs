namespace FastDocView.Docx;

/// <summary>What an undo or a redo changed. A step of several changes tells each, in the order they were made.</summary>
/// <param name="Blocks">The block ranges, to be taken in this order (empty: no body block): each one's First and OldLast count in the document as the ones before it in
/// this list left it, its NewLast and places after it as it is once this one is made too. So the last one's NewLast counts in the document as it stands now.</param>
/// <param name="Parts">The names of the parts of the package changed beside the body and the notes (a header's text); empty: none.</param>
public sealed record DocxUndoneChange(DocxBlocksChange[] Blocks, string[] Parts)
{
    /// <summary>Where the caret goes: the place the step itself names (<see cref="DocxStepCarets"/>).</summary>
    public DocxCaret Caret { get; init; }
    /// <summary>An undone delete of a selection, or a format of one undone or made again: it is selected again, from here to <see cref="Caret"/>; null: a bare caret.</summary>
    public DocxCaret? SelectedFrom { get; init; }
    /// <summary>
    /// The body's caret stays where it is: what was undone is beside the body's text - which headers its sections show, or a header's own text. LibreOffice:
    /// SwUndoPageDesc.cxx UndoImpl gives the undo's cursor no place, and SwEditShell::Undo keeps the one there was. <see cref="Caret"/> then names a block of the
    /// section the step was made from.
    /// </summary>
    public bool KeepsCaret { get; init; }
    /// <summary>
    /// The place in the header's or footer's own text the last step names, Block: its paragraph (<see cref="DocxWindowedDocument.HeaderFooterForEditing"/>); From: what it selects
    /// again starts there, null: a bare caret. Null: no header's text was undone, or it names no place.
    /// </summary>
    public (DocxCaret Caret, DocxCaret? From)? InStory { get; init; }

    /// <summary>What it did to the text.</summary>
    public DocxStepText Text { get; init; }

    /// <summary>This one, then <paramref name="next"/> (several steps undone at once).</summary>
    public DocxUndoneChange Then(DocxUndoneChange next)
    {
        var blocks = new List<DocxBlocksChange>(Blocks);
        foreach (DocxBlocksChange change in next.Blocks) DocxBlocksChange.Add(blocks, change);
        return new DocxUndoneChange(blocks.ToArray(), Parts.Union(next.Parts).ToArray())
        {
            Caret = next.KeepsCaret && !KeepsCaret ? Caret : next.Caret, SelectedFrom = next.KeepsCaret ? SelectedFrom : next.SelectedFrom, KeepsCaret = KeepsCaret && next.KeepsCaret,
            InStory = next.InStory, Text = Text.Then(next.Text, Blocks.Concat(next.Blocks).All(change => change.NewLast == change.OldLast)),
        };
    }
}

/// <summary>
/// What an undo or a redo changed, in blocks: [<see cref="First"/>, <see cref="OldLast"/>] as they were numbered before it are
/// [<see cref="First"/>, <see cref="NewLast"/>] now, every block after them only moved. VS Code tells an undo by the same content
/// change events as an edit (textModel.ts _applyUndo / _applyRedo -> _applyUndoRedoEdits -> _doApplyEdits: one ModelRawLineChanged
/// a line edited, ModelRawLinesDeleted / ModelRawLinesInserted for the rest), so the view shifts its lines and draws only those
/// (viewModelImpl.ts onDidChangeContentOrInjectedText, viewLayer.ts onLinesChanged / onLinesDeleted / onLinesInserted).
/// </summary>
/// <param name="First">The first block changed.</param>
/// <param name="OldLast">The last one, by the numbering before.</param>
/// <param name="NewLast">The last one, by the numbering after.</param>
public readonly record struct DocxBlocksChange(int First, int OldLast, int NewLast)
{
    /// <summary>The lists that count otherwise after the range, each with where: usually none or one. LibreOffice tells every later item of the list
    /// (SwNumberTree.cxx SwNumberTreeNode::NotifyInvalidChildren); here the list and its levels are named, never the items. Null: none.</summary>
    public DocxListRenumbered[]? Renumbered { get; init; }

    /// <summary>A numbered note came or went: the notes of blocks from this one on (numbered as after the change) have another number; null: none.</summary>
    public int? NotesFrom { get; init; }

    /// <summary>The blocks (numbered as after the change; End: the one after the last) whose counted fields (SEQ, AUTONUM, LISTNUM) may show another number; null: none.
    /// LibreOffice counts every number field of the document again (DocumentFieldsManager.cxx DocumentFieldsManager::UpdateExpFields); here up to where they count as before.</summary>
    public (int First, int End)? Counted { get; init; }

    /// <summary>Blocks from this one on (numbered as after the change) read otherwise too, at their own place; null: none. Only for a field that goes on past the
    /// range (one over paragraphs), of which nothing says what each block after it shows.</summary>
    public int? RenumbersFrom { get; init; }

    /// <summary>What a field elsewhere may read of the changed blocks is another now: a number, a heading, a bookmark's or index entry's block, a style (REF, TOC,
    /// PAGEREF, INDEX, STYLEREF). Letters alone do not tell it, a heading's in a Replace All do.</summary>
    public bool IsReadElsewhere { get; init; }

    /// <summary>Blocks anywhere may look otherwise: a style that others are in, or a section's properties (page size, columns,
    /// how notes count - of the blocks before its end). The range is then the document's.</summary>
    public bool IsWhole { get; init; }

    /// <summary>A section shows other headers or footers, or has a first page of its own or none now (its w:sectPr's references, w:titlePg), and so may the sections after it:
    /// the pages change, no block's drawing does. The host asks for the sections again.</summary>
    public bool HasOtherHeaders { get; init; }

    /// <summary>The blocks really changed inside the range, [first, last] pairs ascending (the count is kept); null: the whole range.</summary>
    public int[]? ChangedBlocks { get; init; }

    /// <summary>How many table cells the blocks have more, by the steps that made some, and how many fewer, by those that took some out: with both none, every cell is where it was among its table's,
    /// whatever its text; with one of them, cells only came or only went. Both, 1 each: not counted (<see cref="DocxWindowedDocument"/> MostCountedBytes).</summary>
    public int CellsAdded { get; init; }
    public int CellsRemoved { get; init; }

    /// <summary>This change with cells that many more (below 0: fewer).</summary>
    internal DocxBlocksChange WithCells(int more) => this with { CellsAdded = Math.Max(0, more), CellsRemoved = Math.Max(0, -more) };

    private int Added => NewLast - OldLast;

    /// <summary>
    /// Whether <paramref name="block"/> (its number after the change; none of the blocks changed), as it was drawn before the change, reads otherwise now. THE rule for
    /// every cache of drawn blocks: what it does not name is kept, and only moved (paged-view/src/pagedBlockCache.ts isReached is its copy).
    /// </summary>
    public bool Reaches(int block, WordDocumentBlockHtml drawn)
    {
        if (IsWhole || block >= RenumbersFrom) return true;
        if (drawn.ReadsOtherBlocks && (Added != 0 || IsReadElsewhere || Renumbered is not null || NotesFrom is not null || Counted is not null || RenumbersFrom is not null)) return true;
        if (drawn.ShowsCounter && Counted is { } counted && block >= counted.First && block < counted.End) return true;
        if (block >= NotesFrom && drawn.Notes.Count > 0) return true;
        if (Renumbered is { } renumbered)
            foreach (DocxListRenumbered one in renumbered)
                if ((one.List is null || drawn.ListId is null || one.List == drawn.ListId) && (one.Levels & drawn.ListLevels) != 0 && block >= one.First && block < one.End) return true;
        return false;
    }

    /// <summary>How many changes <see cref="Add"/> keeps apart.</summary>
    internal const int MostApart = 16;

    /// <summary>
    /// <paramref name="next"/> made after the ones in <paramref name="changes"/> (several steps undone at once). In place both:
    /// one change with the blocks of both; touching: one range; else kept as a change of its own, told in order - each by the
    /// numbering the ones before it left, as VS Code's events are.
    /// </summary>
    public static void Add(List<DocxBlocksChange> changes, DocxBlocksChange next)
    {
        if (changes.Count == 0) { changes.Add(next); return; }
        DocxBlocksChange last = changes[changes.Count - 1];
        bool inPlace = last.Added == 0 && next.Added == 0;
        bool touches = next.First <= last.NewLast + 1 && next.OldLast >= last.First - 1;
        if (!inPlace && !touches && !last.IsWhole && !next.IsWhole && changes.Count < MostApart) { changes.Add(next); return; }
        changes[changes.Count - 1] = last.Then(next, inPlace);
    }

    private DocxBlocksChange Then(DocxBlocksChange next, bool inPlace) =>
        new(Math.Min(First, next.First),
            next.OldLast > NewLast ? next.OldLast - Added : OldLast,
            NewLast > next.OldLast ? NewLast + next.Added : next.NewLast)
        {
            Renumbered = DocxListRenumbered.Together(Renumbered, next),
            NotesFrom = Earlier(next.Moved(NotesFrom), next.NotesFrom),
            Counted = Together(Counted is { } counted ? (next.Moved(counted.First)!.Value, next.MovedEnd(counted.End)) : null, next.Counted),
            RenumbersFrom = Earlier(next.Moved(RenumbersFrom), next.RenumbersFrom),
            IsReadElsewhere = IsReadElsewhere || next.IsReadElsewhere || !inPlace,
            IsWhole = IsWhole || next.IsWhole,
            HasOtherHeaders = HasOtherHeaders || next.HasOtherHeaders,
            CellsAdded = CellsAdded + next.CellsAdded, CellsRemoved = CellsRemoved + next.CellsRemoved,
            ChangedBlocks = inPlace ? Union(ChangedBlocks ?? [First, OldLast], next.ChangedBlocks ?? [next.First, next.OldLast]) : null,
        };

    /// <summary>Where a place the blocks after which were told is once this change is made too.</summary>
    internal int? Moved(int? from) => from is not { } block ? null : block > OldLast ? block + Added : Math.Min(block, First);

    /// <summary>The same for the end of such a place: the block after its last.</summary>
    internal int MovedEnd(int end) => end > OldLast ? end + Added : Math.Max(end, NewLast + 1);

    public bool Equals(DocxBlocksChange other) =>
        First == other.First && OldLast == other.OldLast && NewLast == other.NewLast && NotesFrom == other.NotesFrom && RenumbersFrom == other.RenumbersFrom
        && Counted == other.Counted && IsWhole == other.IsWhole && HasOtherHeaders == other.HasOtherHeaders && CellsAdded == other.CellsAdded && CellsRemoved == other.CellsRemoved && IsReadElsewhere == other.IsReadElsewhere && (Renumbered ?? []).SequenceEqual(other.Renumbered ?? []) && (ChangedBlocks ?? []).SequenceEqual(other.ChangedBlocks ?? []);

    public override int GetHashCode() => First * 31 * 31 + OldLast * 31 + NewLast;

    public override string ToString() =>
        $"{First}-{OldLast}>{NewLast}{(IsWhole ? " whole" : "")}{(HasOtherHeaders ? " headers" : "")}{(CellsAdded > 0 ? $" cells+{CellsAdded}" : "")}{(CellsRemoved > 0 ? $" cells-{CellsRemoved}" : "")}{(IsReadElsewhere ? " read" : "")}{(ChangedBlocks is { } blocks ? $"[{string.Join(",", blocks)}]" : "")}"
        + $"{string.Concat((Renumbered ?? []).Select(one => $" list {one.List?.ToString() ?? "any"} levels {one.Levels:x} {one.First}..{one.End}"))}"
        + $"{(NotesFrom is { } notes ? $" notes+{notes}" : "")}{(Counted is { } counted ? $" counted {counted.First}..{counted.End}" : "")}{(RenumbersFrom is { } from ? $" all+{from}" : "")}";

    private static (int First, int End)? Together((int First, int End)? one, (int First, int End)? other) =>
        one is { } a && other is { } b ? (Math.Min(a.First, b.First), Math.Max(a.End, b.End)) : one ?? other;

    private static int? Earlier(int? one, int? other) => one is { } a && other is { } b ? Math.Min(a, b) : one ?? other;

    /// <summary>Two ascending [first, last] lists as one; null past <see cref="DocxEditOutcome.MaxChangedBlockRanges"/> pairs.</summary>
    private static int[]? Union(int[] one, int[] other)
    {
        var pairs = new List<int>();
        for (int i = 0, j = 0; i < one.Length || j < other.Length;)
        {
            bool takesOne = j >= other.Length || i < one.Length && one[i] <= other[j];
            int from = takesOne ? one[i] : other[j], to = takesOne ? one[i + 1] : other[j + 1];
            if (takesOne) i += 2; else j += 2;
            if (pairs.Count > 0 && from <= pairs[pairs.Count - 1] + 1) { pairs[pairs.Count - 1] = Math.Max(pairs[pairs.Count - 1], to); continue; }
            if (pairs.Count >= 2 * DocxEditOutcome.MaxChangedBlockRanges) return null;
            pairs.Add(from);
            pairs.Add(to);
        }
        return pairs.ToArray();
    }
}

/// <summary>Items of a list whose number is another after a change: those from <see cref="First"/> up to <see cref="End"/> (not in it; numbered as after the
/// change) whose label shows one of <see cref="Levels"/>. From End on the list counts as before.</summary>
/// <param name="List">The w:abstractNum; null: any list (a change too big to be read for what it counts).</param>
/// <param name="Levels">The levels that count otherwise, a bit each.</param>
public readonly record struct DocxListRenumbered(int? List, int Levels, int First, int End)
{
    /// <summary>How many lists a change names one by one; past it: any list.</summary>
    internal const int MostLists = 16;

    /// <summary><paramref name="earlier"/>, where <paramref name="next"/>, made after it, leaves it, with what that one tells: a list once.</summary>
    internal static DocxListRenumbered[]? Together(DocxListRenumbered[]? earlier, DocxBlocksChange next)
    {
        if (earlier is null) return next.Renumbered;
        var lists = new List<DocxListRenumbered>();
        foreach (DocxListRenumbered one in earlier) Add(one with { First = next.Moved(one.First)!.Value, End = next.MovedEnd(one.End) });
        foreach (DocxListRenumbered one in next.Renumbered ?? []) Add(one);
        return Bounded(lists);

        void Add(DocxListRenumbered one)
        {
            int at = lists.FindIndex(held => held.List == one.List);
            if (at < 0) lists.Add(one);
            else lists[at] = new DocxListRenumbered(one.List, lists[at].Levels | one.Levels, Math.Min(lists[at].First, one.First), Math.Max(lists[at].End, one.End));
        }
    }

    internal static DocxListRenumbered[]? Bounded(List<DocxListRenumbered> lists) =>
        lists.Count == 0 ? null : lists.Count <= MostLists ? lists.ToArray()
        : [new DocxListRenumbered(null, lists.Aggregate(0, (levels, one) => levels | one.Levels), lists.Min(one => one.First), lists.Max(one => one.End))];
}
