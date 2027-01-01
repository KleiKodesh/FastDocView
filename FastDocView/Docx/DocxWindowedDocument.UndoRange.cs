using System.Text;

namespace FastDocView.Docx;

/// <summary>Which blocks an undo or a redo changed (<see cref="DocxBlocksChange"/>).</summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>What the last undo / redo changed (set under the lock, read by its caller there); null: nothing.</summary>
    private DocxBlocksChange? _undoRedoChange;
    /// <summary>What it did to the text (set with <see cref="_undoRedoChange"/>).</summary>
    private DocxStepText _undoRedoText;
    /// <summary>Where the last undo / redo leaves the caret (set with <see cref="_undoRedoChange"/>).</summary>
    private DocxCaret _undoRedoCaret;
    /// <summary>What it selects again starts here and ends at <see cref="_undoRedoCaret"/>; null: a bare caret.</summary>
    private DocxCaret? _undoRedoSelectedFrom;

    /// <summary>
    /// Undoes / redoes <paramref name="splice"/>, and keeps what it changed in <see cref="_undoRedoChange"/>. The range is read from the
    /// step's own bytes: the piece tree counts the blocks before them (O(log n)) and how many blocks the step added - whatever way
    /// the index follows, and for a step taken over from before a save too.
    /// </summary>
    /// <param name="rows">The rows of a table it changes, where they were read.</param>
    /// <param name="tellsCaret">False for one change of a step of several: the step tells the caret once, for all of them.</param>
    private int? UndoOrRedoToldLocked(DocxLiveBody live, DocxLiveBody.Splice? splice, bool undo, Func<int?> apply, RowsUndone? rows = null, bool tellsCaret = true)
    {
        _undoRedoChange = null;
        _undoRedoChangedBlocks = null;
        if (splice is not { } step) return UndoOrRedoLocked(live, splice, undo, apply);
        DocxPieceTree tree = live.Tree;
        DocxPieceRun now = undo ? step.Inserted : step.Removed, then = undo ? step.Removed : step.Inserted;
        int countBefore = tree.BlockCount, first, oldLast;
        if (now.Length == 0 && then.Length == 0) first = oldLast = Clamped(step.CaretBlock, countBefore);      // a note's text, a style alone
        else
        {
            first = Math.Max(0, tree.BlocksBefore(step.Start + 1) - 1);
            oldLast = now.Length == 0 ? first : Math.Max(first, tree.BlocksBefore(step.Start + now.Length) - 1);
            // nothing taken out: the blocks go in before the one starting there (after the last at the body's end)
            if (now.Length == 0 && step.Start >= tree.Length) first = oldLast = Clamped(countBefore - 1, countBefore);
        }
        string? before = first == oldLast && now.Length > 0 && then.Length > 0 ? ParagraphXmlLocked(first) : null;
        Telling telling = BeforeChangeLocked(live, step, now, then, undo, first, oldLast);
        string? textBefore = !tellsCaret || NamesPlace(step, undo) ? null : CaretTextLocked(step.CaretBlock);
        int? result = UndoOrRedoLocked(live, splice, undo, apply);
        if (result is not { } caretBlock) return null;
        if (tellsCaret) TellCaretLocked(step, undo, () => EndOfChange(caretBlock, textBefore, CaretTextLocked(caretBlock)));
        _undoRedoChange = AfterChangeLocked(live, telling, _undoRedoChangedBlocks);
        _undoRedoText = now.Length == 0 && then.Length == 0 ? DocxStepText.None
            : before is not null && live.Tree.BlockCount == countBefore && ParagraphXmlLocked(first) is { } after ? DocxStepText.Of(first, before, after, tellsCaret ? _undoRedoCaret : null)
            : rows is not null && first == oldLast && live.Tree.BlockCount == countBefore ? DocxStepText.Of(first, rows.Before, rows.After, tellsCaret ? _undoRedoCaret : null, rows.TextStart)
            : DocxStepText.IsAtOnePlace(step.Step.Kind) ? TextOfRuns() : live.Tree.BlockCount != countBefore ? DocxStepText.Unknown : DocxStepText.Of(step.Step.Kind);
        return result;

        DocxStepText TextOfRuns()
        {
            DocxRunBlocks were = new(now), are = new(then);
            return DocxStepText.OfParagraphs(first, were.Count, were.Xml, are.Count, are.Xml, tellsCaret ? _undoRedoCaret : null);
        }
        static int Clamped(int block, int count) => Math.Max(0, Math.Min(block, count - 1));
    }

    /// <summary>The XML of a block that is a paragraph; null: another kind.</summary>
    private string? ParagraphXmlLocked(int block) => block >= 0 && block < _blocks.BlockCount && _blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph ? CurrentBlockXmlLocked(block) : null;

    /// <summary>What a change of blocks is told by, taken before it is made: the change is told once it is (<see cref="AfterChangeLocked"/>).</summary>
    private readonly record struct Telling(Reach Reach, int CountBefore, int First, int OldLast, string? FieldsBefore, Fields.WordFieldSequenceCounters? CountersBefore, bool IsTextsOnly, int? Recounted, DocxCellsMoved? Cells);

    /// <summary>
    /// What changing the blocks <paramref name="first"/>..<paramref name="last"/> (<paramref name="now"/>, to <paramref name="then"/>) will do outside them: one
    /// answer for an edit, its undo and its redo. The work follows the blocks changed.
    /// </summary>
    private Telling BeforeChangeLocked(DocxLiveBody live, DocxLiveBody.Splice step, DocxPieceRun now, DocxPieceRun then, bool undo, int first, int last)
    {
        int count = live.Tree.BlockCount;
        Reach reach = ReachWithStylesOf(live, step, now, then, undo, first, last);
        if (reach.Before && BesideLocked(first, -1) is >= 0 and var above) first = above;
        if (reach.After) last = DrawnToLocked(BesideLocked(last, 1) is var below && below < count ? below : last);
        return new Telling(reach, count, first, last, OpenFieldsAfter(last), CountersAfter(last), step.Texts is not null, step.Texts is { Recounted: { Length: > 0 } recounted } ? recounted[0] : null,
                           step.Texts is not null || step.ChangesNoBlocks ? DocxCellsMoved.None : step.CellsBy(undo));
    }

    /// <summary>Past so many bytes a change's cells are not counted, and are told as not known: a table that big is written whole by its column commands alone.</summary>
    private const long MostCountedBytes = 1 << 24;

    /// <summary>What the edit being made may do to table cells, by its kind; between edits not known.</summary>
    private DocxCellsMoved.Kind _cellsOfEdit;

    /// <summary>The cells an edit puts in and takes out by making whole rows or blocks <paramref name="now"/> into <paramref name="then"/>; null: not known. Read once, when it is made: its step keeps the answer for its undo and
    /// redo (<see cref="DocxLiveBody.Splice"/>), and an edit of text or looks reads nothing for it.</summary>
    private DocxCellsMoved? CellsMovedByEdit(DocxPieceRun now, DocxPieceRun then) => _cellsOfEdit switch
    {
        DocxCellsMoved.Kind.Kept => DocxCellsMoved.None,
        DocxCellsMoved.Kind.NotKnown => null,
        _ => now.Length + then.Length > MostCountedBytes ? null : DocxCellsMoved.Between(now.ToArray(), then.ToArray(), _cellsOfEdit),
    };

    private DocxCellsMoved? CellsMovedByEdit(byte[] before, byte[] after) => _cellsOfEdit switch
    {
        DocxCellsMoved.Kind.Kept => DocxCellsMoved.None,
        DocxCellsMoved.Kind.NotKnown => null,
        _ => before.LongLength + after.Length > MostCountedBytes ? null : DocxCellsMoved.Between(before, after, _cellsOfEdit),
    };

    /// <summary>The block drawn above (-1) or below (1) a block: a bookmark or other markup between the two draws nothing. -1 or the block count: none.</summary>
    private int BesideLocked(int block, int direction)
    {
        do block += direction; while (block >= 0 && block < _blocks.BlockCount && _blocks.BlockKindOf(block) == WordDocumentBlockKind.Other);
        return block;
    }

    /// <summary>
    /// The block that draws the text of <paramref name="block"/>: it itself, or the one after it when it is a drop cap's frame, its mark is a tracked deletion or it is hidden whole, a chain
    /// of them the one after the last. LibreOffice does: a chain is one frame, which listens to all its paragraphs (redlnitr.cxx <c>CheckParaRedlineMerge</c>,
    /// StartListening for each node), so a letter in any of them is told to it (txtfrm.cxx <c>SwTextFrame::SwClientNotify</c>, sw::InsertText); a drop cap is letters of
    /// the paragraph itself from the import on (writerfilter DomainMapper_Impl.cxx <c>finishParagraph</c>).
    /// </summary>
    /// <param name="xml">The block's XML when the caller has it.</param>
    private int DrawnToLocked(int block, string? xml = null)
    {
        while (block + 1 < _blocks.BlockCount && DrawsInNextLocked(block, xml)) (block, xml) = (block + 1, null);
        return block;
    }

    private bool DrawsInNextLocked(int block, string? xml = null) =>
        _blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph && BesideFactsOf(xml ?? CurrentBlockXmlLocked(block), _blocks.StyleIdOf(block)).DrawsInNext;

    /// <summary>
    /// The blocks a replace that keeps the block count changed, and those that draw their text (<see cref="DrawnToLocked"/>), as [first, last] pairs in order; more than
    /// <see cref="DocxEditOutcome.MaxChangedBlockRanges"/> of them: none.
    /// </summary>
    internal sealed class ChangedBlockRanges(DocxWindowedDocument? document)
    {
        private List<int>? _pairs = [];
        private bool? _hasStyleDrawnInNext;

        /// <param name="bytes">The block's bytes: a paragraph that draws in the next one is known by them, one that surely does not is not parsed.</param>
        public void Add(int block, ReadOnlySpan<byte> bytes)
        {
            // inside a chain already followed to its end
            if (_pairs is not { } pairs || pairs.Count > 0 && block < pairs[pairs.Count - 1] && block >= pairs[pairs.Count - 2]) return;
            Add(block, MayDrawInNext(bytes) ? document!.DrawnToLocked(block, Encoding.UTF8.GetString(bytes.ToArray())) : block);
        }

        private void Add(int first, int last)
        {
            List<int> pairs = _pairs!;
            if (pairs.Count > 0 && first < pairs[pairs.Count - 2]) _pairs = null;          // not ascending: not told
            else if (pairs.Count > 0 && first <= pairs[pairs.Count - 1] + 1) pairs[pairs.Count - 1] = Math.Max(pairs[pairs.Count - 1], last);
            else if (pairs.Count >= 2 * DocxEditOutcome.MaxChangedBlockRanges) _pairs = null;
            else { pairs.Add(first); pairs.Add(last); }
        }

        public void Drop() => _pairs = null;

        public int[]? Found() => _pairs is { Count: > 0 } pairs ? pairs.ToArray() : null;

        private bool MayDrawInNext(ReadOnlySpan<byte> bytes) =>
            bytes.IndexOf("pPr"u8) >= 0 && (bytes.IndexOf("framePr"u8) >= 0 || bytes.IndexOf(":del"u8) >= 0 || bytes.IndexOf("<del"u8) >= 0 || bytes.IndexOf("moveFrom"u8) >= 0
                                            || IsInProperties(bytes, "vanish"u8) || IsInProperties(bytes, "rStyle"u8) || bytes.IndexOf("pStyle"u8) >= 0 && (_hasStyleDrawnInNext ??= document!.HasStylesDrawnInNext()));

        /// <summary>Whether the name stands before the end of a paragraph's properties: the mark's may hide it, a run's alone do not.</summary>
        private static bool IsInProperties(ReadOnlySpan<byte> bytes, ReadOnlySpan<byte> name) => bytes.IndexOf(name) is >= 0 and var at && bytes.Slice(at).IndexOf("pPr>"u8) >= 0;
    }

    /// <summary>Whether any paragraph style is a drop cap's, or hides its text.</summary>
    private bool HasStylesDrawnInNext() => _styles.ParagraphStyles().Select(style => style.Id).ToList().Any(id => _styles.HasDropCapStyle(id) || _styles.HasHiddenStyle(id));

    private string? OpenFieldsAfter(int block) => block + 1 < _blocks.BlockCount ? _index!.OpenFieldStackAt(block + 1) : null;

    /// <summary>The SEQ / AUTONUM / LISTNUM counters after <paramref name="block"/>: not to be changed, and kept as they are by an edit.</summary>
    private Fields.WordFieldSequenceCounters? CountersAfter(int block) => block + 1 < _blocks.BlockCount ? _index!.CounterStates.Before(_index.CountedFields.CountsBeforeBlock(block + 1)) : null;

    /// <summary><paramref name="change"/> with the counted fields after it that show another number, the counters there having been <paramref name="before"/>.</summary>
    private DocxBlocksChange WithCounted(DocxBlocksChange change, Fields.WordFieldSequenceCounters before)
    {
        IDocxCounts counts = _index!.CountedFields;
        DocxBlockRecordTree? records = _index.Records;
        int from = counts.CountsBeforeBlock(change.First), next = change.NewLast + 1, inRange = counts.CountsBeforeBlock(next) - from;
        var counted = _index.CounterStates.Moved(next, before, records is null ? null : name => records.IsOnlyIn(from, inRange, name), records is null ? null : records.HasNoLevel, out bool isMoved);
        // a counter shown at a bookmark (SEQ name bookmark), or the caption a REF shows, may stand anywhere
        if (!isMoved) return change;
        if (counted is not { } blocks) return change with { IsReadElsewhere = true };
        int end = Math.Min(blocks.End, _blocks.BlockCount);
        // the change is made: a file that cannot be read any more leaves the blocks told, and is refused by what reads it next
        try { end = DrawnToLocked(end - 1) + 1; }
        catch (Exception exception) when (exception is IOException or InvalidDataException or DocxEditRefusedException or WordDocumentSourceChangedException) { }
        return change with { Counted = (blocks.First, end), IsReadElsewhere = true };
    }

    /// <summary>The change <paramref name="before"/> was taken for, now made. Where a list counts as before again is found here (two spans read at most, whatever the document's size).</summary>
    /// <param name="changedBlocks">The blocks really changed in the range, when known (the count kept).</param>
    private DocxBlocksChange AfterChangeLocked(DocxLiveBody live, Telling before, int[]? changedBlocks)
    {
        int count = live.Tree.BlockCount;
        if (before.Reach.IsWhole) return Told(new DocxBlocksChange(0, Math.Max(0, before.CountBefore - 1), Math.Max(0, count - 1)) { IsWhole = true });
        // blocks taken out reach the ones beside them (ReachOf), so the range holds one on both sides, unless the document is empty now
        int newLast = Math.Max(before.First, before.OldLast + count - before.CountBefore), next = newLast + 1;
        DocxBlocksChange Told(DocxBlocksChange one) => one with { Cells = before.Cells };
        DocxBlocksChange change = Told(new DocxBlocksChange(before.First, before.OldLast, newLast) { IsReadElsewhere = before.Reach.ReadElsewhere, HasOtherHeaders = before.Reach.Headers });
        if (before.IsTextsOnly) change = change with { ChangedBlocks = changedBlocks };
        // texts alone: from the first block that counts otherwise on, the ones between it and the last changed too
        if (before.Recounted is { } recounted && recounted + 1 < count) return change with { Renumbered = [new DocxListRenumbered(null, DocxHtml.DocxListRun.AllLevels, recounted + 1, count)] };
        if (next >= count) return change;
        change = change with
        {
            Renumbered = before.Reach.AnyList ? [new DocxListRenumbered(null, DocxHtml.DocxListRun.AllLevels, next, count)] : RenumberedFrom(before.Reach.Lists, before.First, next),
            NotesFrom = before.Reach.Notes ? next : null,
            RenumbersFrom = string.Equals(before.FieldsBefore, OpenFieldsAfter(newLast), StringComparison.Ordinal) ? null : next,
        };
        if (before.CountersBefore is { } counters) change = WithCounted(change, counters);
        // more than texts changed: the blocks between the changed ones read as before only when nothing after the range counts otherwise
        bool reachesNothing = before.Reach is { Before: false, After: false, AnyList: false, Notes: false, Lists: null or { Count: 0 } } && change.RenumbersFrom is null && change.Counted is null;
        return before.IsTextsOnly || !reachesNothing || newLast != before.OldLast ? change : change with { ChangedBlocks = changedBlocks };
    }

    private DocxListRenumbered[]? RenumberedFrom(List<DocxHtml.DocxListRun.Difference>? lists, int first, int next)
    {
        if (lists is not { Count: > 0 }) return null;
        if (lists.Count > DocxListRenumbered.MostLists || _blocks is not DocxCompactBlockTable table) return [new DocxListRenumbered(null, DocxHtml.DocxListRun.AllLevels, next, _blocks.BlockCount)];
        var renumbered = new DocxListRenumbered[lists.Count];
        for (int i = 0; i < renumbered.Length; i++)
        {
            (int list, int levels, bool isUntilSet, bool needsUseBefore) = lists[i];
            renumbered[i] = new DocxListRenumbered(list, DocxHtml.DocxListRun.AllLevels, next, table.BlockCount);
            if (!isUntilSet) continue;
            // the change is made: a file that cannot be read any more leaves it told to the document's end, and is refused by what reads it next
            try { if (!needsUseBefore || table.IsListUsedBefore(first, list)) renumbered[i] = new DocxListRenumbered(list, levels, next, table.EndOfListDifference(next, list, levels)); }
            catch (Exception exception) when (exception is IOException or InvalidDataException or DocxEditRefusedException or WordDocumentSourceChangedException) { }
        }
        return renumbered;
    }

    // An edit tells what it changed as its undo does: each splice of the body adds its change here while an edit is made (null: nobody asks, as when a
    // journal is replayed).
    private List<DocxBlocksChange>? _told;

    /// <summary><see cref="BeforeChangeLocked"/> for an edit about to put <paramref name="inserted"/> (null: <paramref name="bytes"/>) in the place of blocks.</summary>
    private Telling? TellBeforeLocked(DocxLiveBody live, int first, int last, long start, long end, DocxPieceRun? inserted, string? bytes, DocxTextOnlyChanges? texts = null, bool keepsSections = false)
    {
        if (_told is null) return null;
        DocxPieceRun removed = live.Slice(start, end), put = inserted ?? DocxPieceRun.OfBytes(Encoding.UTF8.GetBytes(bytes!));
        return BeforeChangeLocked(live, new DocxLiveBody.Splice(start, removed, put, first, 0, Texts: texts, KeepsSections: keepsSections, Cells: CellsMovedByEdit(removed, put)), removed, put, undo: false, first, last);
    }

    private void TellAfterLocked(DocxLiveBody live, Telling? telling, int[]? changedBlocks = null)
    {
        if (_told is not { } told || telling is not { } before) return;
        live.MarkLastCells(before.Cells);
        DocxBlocksChange.Add(told, AfterChangeLocked(live, before, changedBlocks));
    }

    /// <summary>Letters in one block: it alone, unless another one draws them (<see cref="DrawnToLocked"/>).</summary>
    /// <param name="before">What it was, when letters may show a paragraph that was hidden whole: the next one drew it.</param>
    private void TellLettersLocked(int block, string? edited = null, string? before = null)
    {
        if (_told is not { } told) return;
        int last = before is null ? DrawnToLocked(block, edited) : Math.Max(DrawnToLocked(block, edited), DrawnToLocked(block, before));
        DocxBlocksChange.Add(told, new DocxBlocksChange(block, last, last) { Cells = DocxCellsMoved.None });
    }

    /// <summary>What an edit that changed something tells: its splices' changes; whole when it changed a style others are in; its block when no body byte changed (a note's text).</summary>
    private DocxBlocksChange[] ToldByEditLocked(DocxEditOutcome outcome, int blockIndex, int countBefore, long? stepBefore)
    {
        if (!outcome.Changed) return [];
        List<DocxBlocksChange> told = _told!;
        int count = _blocks.BlockCount;
        if (_live?.NextUndo is { Styles: { } styles } step && step.Id != stepBefore && ChangesOthers(styles))
            return [new DocxBlocksChange(0, Math.Max(0, countBefore - 1), Math.Max(0, count - 1)) { IsWhole = true, Cells = told.Select(one => one.Cells).Aggregate((DocxCellsMoved?)DocxCellsMoved.None, DocxCellsMoved.Together) }];
        if (told.Count == 0) TellLettersLocked(blockIndex);
        return told.ToArray();
    }

    /// <summary>A step of block overlays (no edited body yet): one block, its texts.</summary>
    private int? ToldAlone(int? next, Func<int?> apply)
    {
        _undoRedoChange = null;
        if (next is not { } block) return null;
        string? textBefore = CaretTextLocked(block), before = ParagraphXmlLocked(block);
        int last = DrawnToLocked(block, before);
        apply();
        last = Math.Max(last, DrawnToLocked(block));
        _undoRedoChange = new DocxBlocksChange(block, last, last) { Cells = DocxCellsMoved.None };
        (_undoRedoCaret, _undoRedoSelectedFrom) = (EndOfChange(block, textBefore, CaretTextLocked(block)), null);
        _undoRedoText = before is not null && ParagraphXmlLocked(block) is { } after ? DocxStepText.Of(block, before, after, _undoRedoCaret) : DocxStepText.Unknown;
        return block;
    }

    private static bool NamesPlace(DocxLiveBody.Splice step, bool undo) => step.Carets?.InBody(undo) is not null;

    /// <summary>Where the step just undone or redone leaves the caret, whatever way the index followed: the place it keeps, else <paramref name="endOfChange"/>.</summary>
    private void TellCaretLocked(DocxLiveBody.Splice step, bool undo, Func<DocxCaret> endOfChange)
    {
        DocxCaret caret = step.Carets?.InBody(undo) ?? endOfChange();
        // to the text's end (int.MaxValue: a range of whole paragraphs, or on to the document's end): its length now
        _undoRedoCaret = caret.Offset == int.MaxValue ? caret with { Offset = CaretTextLengthLocked(caret.Block) } : caret;
        DocxCaret? from = step.Carets is not { InStory: false } places ? null : undo ? places.SelectedFrom : places.RedoneFrom;
        _undoRedoSelectedFrom = from == _undoRedoCaret ? null : from;      // (to a text's end that holds nothing)
    }

    /// <summary>Where the step just undone or redone leaves the caret in the header or footer whose text it changed; null: it changed none, or names no place there.</summary>
    private (DocxCaret Caret, DocxCaret? From)? CaretInStoryLocked(DocxLiveBody.Splice[] step, bool undo)
    {
        foreach (DocxLiveBody.Splice change in step)
        {
            if (change.Carets is not { InStory: true } places || change.Parts?.FirstOrDefault(one => !one.Key.IsElement && _index?.HeaderFooterParts.Contains(one.Key.PartName) == true).Key is not { PartName: not null } part) continue;
            string?[] texts = _live!.Parts[part].Now is { } xml ? DocxNoteEditor.ParagraphTexts(xml) : [];
            // (to the text's end: int.MaxValue)
            DocxCaret Within(DocxCaret caret) => caret with { Offset = Math.Min(caret.Offset, caret.Block < texts.Length ? texts[caret.Block]?.Length ?? 0 : 0) };
            DocxCaret at = Within(undo ? places.Undone : places.Redone);
            DocxCaret? from = (undo ? places.SelectedFrom : places.RedoneFrom) is { } start ? Within(start) : null;
            return (at, from == at ? null : from);
        }
        return null;
    }

    /// <summary>
    /// The caret of a step that keeps no place (<see cref="DocxStepCarets.Of"/>: null): the end of what differs in its block's text, or in the
    /// rows of it that were read, their text starting at <paramref name="textStart"/>.
    /// </summary>
    private static DocxCaret EndOfChange(int block, string? before, string? after, int textStart = 0)
    {
        if (after is null) return new(block, textStart);
        before ??= "";
        int shorter = Math.Min(before.Length, after.Length), prefix = 0, suffix = 0;
        while (prefix < shorter && before[prefix] == after[prefix]) prefix++;
        while (suffix < shorter - prefix && before[before.Length - 1 - suffix] == after[after.Length - 1 - suffix]) suffix++;
        return new(block, textStart + after.Length - suffix);
    }

    /// <summary>The text a caret's offset counts in; null: a block without one, or one the editor does not model.</summary>
    private string? CaretTextLocked(int block)
    {
        if (block < 0 || block >= _blocks.BlockCount || _blocks.BlockKindOf(block) is not (WordDocumentBlockKind.Paragraph or WordDocumentBlockKind.Table)) return null;
        try { return TextOfBlock(CurrentBlockXmlLocked(block), keepsCodes: true); }
        catch (DocxEditRefusedException) { return null; }
    }

    /// <summary>Its length: a table's from its rows' sums, not its text.</summary>
    private int CaretTextLengthLocked(int block)
    {
        if (_live is not { } live || block < 0 || block >= _blocks.BlockCount || !IsTableLocked(block)) return CaretTextLocked(block)?.Length ?? 0;
        try { return Math.Max(0, (int)TableRowsLocked(live, block).TextTotal - 1); }
        catch (DocxEditRefusedException) { return 0; }
    }

    /// <summary>Past this many bytes a step's blocks are not scanned for what they count: any list's and note's numbers after them are told as moved, which only has the kept
    /// blocks that show one read again.</summary>
    private const long ReachScanBytes = 1 << 20;

    /// <summary>For tests: the style of this id does not parse when a redo's scan sets it.</summary>
    internal static string? FailScanStyleForTest;

    /// <summary>For tests: whether the document knows a style of this id now.</summary>
    internal bool HasStyleForTest(string id) => _styles.StyleTypeOf(id) is not null;

    /// <summary>
    /// <see cref="ReachOf"/> with the styles the step brings: one a redo makes again is not in the document yet, and the blocks that name it are scanned here (its list, its frame).
    /// Known for the scan only: the step sets them itself.
    /// </summary>
    private Reach ReachWithStylesOf(DocxLiveBody live, DocxLiveBody.Splice step, DocxPieceRun now, DocxPieceRun then, bool undo, int first, int last)
    {
        DocxLiveBody.StyleChange[] made = undo || step.Styles is not { } styles || ChangesOthers(styles) ? [] : styles;
        try
        {
            foreach (DocxLiveBody.StyleChange style in made)
            {
                if (FailScanStyleForTest == style.Id) throw new System.Xml.XmlException("Test: this style does not parse.");
                SetCascadeStyle(style.Id, style.After);
            }
            return ReachOf(live, step, now, then, first, last);
        }
        finally { foreach (DocxLiveBody.StyleChange style in made) SetCascadeStyle(style.Id, style.Before); }
    }

    /// <summary>What a change of blocks does outside them (<see cref="ReachOf"/>).</summary>
    /// <param name="IsWhole">A style others are in changed or went (a new or renamed one: none is), or a w:sectPr did (more of it than <paramref name="Headers"/> tells) - it holds for all the blocks before it back
    /// to the last one (ECMA-376 17.6.17), so blocks before the range change too.</param>
    /// <param name="Lists">The lists that count otherwise after them, by what the old and the new blocks do to their lists.</param>
    /// <param name="AnyList">Not read for that: any list may.</param>
    /// <param name="Notes">Another number of numbered notes in them.</param>
    /// <param name="ReadElsewhere">What a field elsewhere may read of them differs (<see cref="DocxBlocksChange.IsReadElsewhere"/>).</param>
    /// <param name="Before">The block before the range draws otherwise too (<see cref="BesideFactsOf"/>), <paramref name="After"/>: the one after it.</param>
    /// <param name="Headers">A w:sectPr has other header or footer references, or another w:titlePg (<see cref="DocxBlocksChange.HasOtherHeaders"/>).</param>
    private readonly record struct Reach(bool IsWhole = false, List<DocxHtml.DocxListRun.Difference>? Lists = null, bool AnyList = false, bool Notes = false, bool Before = false, bool After = false, bool ReadElsewhere = false, bool Headers = false);

    /// <summary>
    /// What changing the blocks <paramref name="now"/> to <paramref name="then"/> does outside them. Fields counted (SEQ) are compared by their state after the
    /// range, by the caller. A note's text does nothing there, texts alone (Replace All) as they say themselves (<see cref="DocxTextOnlyChanges.Recounted"/>).
    /// </summary>
    private Reach ReachOf(DocxLiveBody live, DocxLiveBody.Splice step, DocxPieceRun now, DocxPieceRun then, int first, int last)
    {
        if (step.Styles is { } styles && ChangesOthers(styles)) return new Reach(IsWhole: true);
        if (step.Texts is { } texts) return new Reach(After: DrawsInNextLocked(last), ReadElsewhere: texts.Headings.Length > 0 || texts.Recounted.Length > 0);
        if (step.ChangesNoBlocks || (now.Length == 0 && then.Length == 0)) return default;
        if (ReachOfMany(step, now, then, first, last) is { } known) return known;
        bool headers = false;
        if (!step.KeepsSections && !SameSections(now, then, out headers)) return new Reach(IsWhole: true);
        if (step.KeepsSections && VerifiesTreeBounds && (!SameSections(now, then, out bool others) || others)) throw new InvalidOperationException("An edit said that its section breaks stay as they are, and they do not.");
        if (now.Length + then.Length > ReachScanBytes || ScanRunAlone(now, 0) is not { } before || ScanRunAlone(then, 0) is not { } after)
            return NotRead with { Headers = headers };
        (bool reachesBefore, bool reachesAfter) = BesideReach(now, before, then, after);
        return new Reach(Lists: DocxHtml.DocxListRun.Differences(before.ListLabels.RunOf(0, before.ListLabels.End), after.ListLabels.RunOf(0, after.ListLabels.End)),
                         Notes: Counted(before, WordDocumentNoteKind.Footnote) != Counted(after, WordDocumentNoteKind.Footnote) || Counted(before, WordDocumentNoteKind.Endnote) != Counted(after, WordDocumentNoteKind.Endnote),
                         Before: reachesBefore, After: reachesAfter, ReadElsewhere: !ReadElsewhereAlike(before, after), Headers: headers);
    }

    /// <summary>A step too big to be read for it: it may do anything but to the sections.</summary>
    private static readonly Reach NotRead = new(AnyList: true, Notes: true, Before: true, After: true, ReadElsewhere: true);

    /// <param name="isListsToo">False: how their items count is compared by the caller.</param>
    private static bool ReadElsewhereAlike(DocxBodyBlockScanner one, DocxBodyBlockScanner other, bool isListsToo = true)
    {
        return one.BlockStartOffsets.Count == other.BlockStartOffsets.Count && one.BookmarkNames.SequenceEqual(other.BookmarkNames) && one.BookmarkBlocks.SequenceEqual(other.BookmarkBlocks)
               && one.Headings.SequenceEqual(other.Headings) && one.IndexEntries.SequenceEqual(other.IndexEntries) && one.NoteReferences.SequenceEqual(other.NoteReferences)
               && (!isListsToo || one.ListLabels.CountsAs(other.ListLabels) && one.BlockListStarts.SequenceEqual(other.BlockListStarts)) && Styles(one).SequenceEqual(Styles(other));

        static IEnumerable<string?> Styles(DocxBodyBlockScanner scanned) => scanned.BlockStyleIds.Select(id => id >= 0 ? scanned.StyleIdTable[id] : null);
    }

    /// <summary>What one side of a step holds that reaches further, and how its first and last block draw beside others.</summary>
    private readonly record struct SideFacts(int Blocks, bool ListItems, int Footnotes, int Endnotes, (string Facts, bool DrawsInNext) First, (string Facts, bool DrawsInNext) Last);

    /// <summary>
    /// <see cref="ReachOf"/> for a step that takes many blocks out of the body or puts them back (a big delete, its undo and redo): told by what the index holds of them
    /// and by their first and last block, the others not scanned. Null: scanned, as a few blocks are, or as list items must be.
    /// </summary>
    private Reach? ReachOfMany(DocxLiveBody.Splice step, DocxPieceRun now, DocxPieceRun then, int first, int last)
    {
        if (now.Length == 0 || then.Length == 0 || Math.Max(now.Length, then.Length) <= FewBytes || _index!.Records is not { } records) return null;
        if (_blocks.BlockStartOffset(first) != step.Start || _blocks.BlockEndOffset(last) != step.Start + now.Length) return null;
        SideFacts? before = now.Length <= FewBytes ? Few(now) : null, after = null;
        if (then.Length <= FewBytes) after = Few(then);
        else if (step.Run is null && step.Taken is { } taken && taken.IsOf(records) && taken.Bytes == then.Length)
        {
            (long firstLength, long lastLength) = records.EndLengthsOf(taken);
            after = new SideFacts(taken.Blocks, taken.ListItems, taken.Footnotes, taken.Endnotes, OfBlock(then.Read(0, checked((int)firstLength))), OfBlock(then.Read(then.Length - lastLength, checked((int)lastLength))));
        }
        if (after is null) return null;
        if (now.Length > FewBytes && HoldsListItemsOnly(now) is { } holdsLists)
        {
            DocxBlockRecordTree.Metrics from = records.CountsBefore(first), to = records.CountsBefore(last + 1);
            long firstLength = _blocks.BlockEndOffset(first) - step.Start, lastStart = _blocks.BlockStartOffset(last) - step.Start;
            before = new SideFacts(last - first + 1, holdsLists, to.Footnotes - from.Footnotes, to.Endnotes - from.Endnotes, OfBlock(now.Read(0, checked((int)firstLength))), OfBlock(now.Read(lastStart, checked((int)(now.Length - lastStart)))));
        }
        if (before is not { } one || after is not { } other) return null;
        // list items on either side: which list counts otherwise is told by a scan alone, of a step not too big for one; else any list is taken as counting otherwise
        bool lists = one.ListItems || other.ListItems;
        if (lists && now.Length + then.Length <= ReachScanBytes) return null;
        return new Reach(AnyList: lists, Notes: one.Footnotes != other.Footnotes || one.Endnotes != other.Endnotes,
                         Before: one.First.Facts != other.First.Facts, After: one.Last.DrawsInNext || other.Last.DrawsInNext || one.Last.Facts != other.Last.Facts, ReadElsewhere: true);

        SideFacts? Few(DocxPieceRun run)
        {
            if (HoldsListItemsOnly(run) is not { } holds || ScanRunAlone(run, 0) is not { } scanned || scanned.BlockStartOffsets.Count == 0) return null;
            int count = scanned.BlockStartOffsets.Count;
            return new SideFacts(count, holds, Counted(scanned, WordDocumentNoteKind.Footnote), Counted(scanned, WordDocumentNoteKind.Endnote), FactsOfBlock(run, scanned, 0), FactsOfBlock(run, scanned, count - 1));
        }
        (string, bool) OfBlock(byte[] block) => ScanBlocksAlone(block, 0, block.Length) is { } scanned && scanned.BlockStartOffsets.Count > 0 ? FactsOfBlock(DocxPieceRun.OfBytes(block), scanned, 0) : ("", true);
    }

    /// <summary>A step no larger than this on both sides is scanned.</summary>
    private const int FewBytes = 1 << 16;

    private static int Counted(DocxBodyBlockScanner scanner, WordDocumentNoteKind kind) => scanner.NoteReferences.Count(note => note.Kind == kind && note.Number > 0);

    /// <summary>
    /// Whether the blocks beside the range draw otherwise after the change. LibreOffice tells both (wsfrm.cxx
    /// <c>SwContentFrame::UpdateAttr_</c>, InvalidateNextPrt | InvalidatePrevPrt) when the paragraph's spacing, indents, border or
    /// shadow change (RES_UL_SPACE, RES_LR_SPACE and its three parts, RES_BOX, RES_SHADOW) or its style does
    /// (<c>UpdateAttrForFormatChange</c>), neither for a letter, a character format, alignment or tab stops. Here only the first
    /// block has one before the range and the last one after it, so those two are compared, old against new.
    /// </summary>
    private (bool Before, bool After) BesideReach(DocxPieceRun now, DocxBodyBlockScanner nowScanned, DocxPieceRun then, DocxBodyBlockScanner thenScanned)
    {
        if (now.Length == 0 || then.Length == 0 || nowScanned.BlockStartOffsets.Count == 0 || thenScanned.BlockStartOffsets.Count == 0) return (true, true);
        (string Facts, bool DrawsInNext) nowFirst = FactsOfBlock(now, nowScanned, 0), thenFirst = FactsOfBlock(then, thenScanned, 0);
        (string Facts, bool DrawsInNext) nowLast = nowScanned.BlockStartOffsets.Count == 1 ? nowFirst : FactsOfBlock(now, nowScanned, nowScanned.BlockStartOffsets.Count - 1),
                                         thenLast = thenScanned.BlockStartOffsets.Count == 1 ? thenFirst : FactsOfBlock(then, thenScanned, thenScanned.BlockStartOffsets.Count - 1);
        return (nowFirst.Facts != thenFirst.Facts, nowLast.DrawsInNext || thenLast.DrawsInNext || nowLast.Facts != thenLast.Facts);
    }

    /// <summary><see cref="BesideFactsOf"/> for a scanned block of a run, whatever its kind.</summary>
    private (string Facts, bool DrawsInNext) FactsOfBlock(DocxPieceRun run, DocxBodyBlockScanner scanned, int block)
    {
        long start = scanned.BlockStartOffsets[block], end = block + 1 < scanned.BlockStartOffsets.Count ? scanned.BlockStartOffsets[block + 1] : run.Length;
        WordDocumentBlockKind kind = scanned.BlockKinds[block];
        if (kind is not (WordDocumentBlockKind.Paragraph or WordDocumentBlockKind.ContentControl)) return ("block:" + kind, false);
        if (kind == WordDocumentBlockKind.ContentControl) return ($"block:{EdgeFactsOf(run, start, end, ofLast: false)}/{EdgeFactsOf(run, start, end, ofLast: true)}", false);
        string xml = System.Text.Encoding.UTF8.GetString(run.Read(start, checked((int)(end - start))));
        string? style = scanned.BlockStyleIds[block] is var id and >= 0 ? scanned.StyleIdTable[id] : null;
        (string facts, bool drawsInNext) = BesideFactsOf(xml, style);
        return ("p:" + style + facts, drawsInNext);
    }

    /// <summary>
    /// The style of a content control's first or last paragraph and what the paragraph beside it draws by, the contextual spacing setting among it
    /// (<see cref="Html.WordParagraphFormatting.ResolveContextualSpacing"/>); a table at that edge has none. The rest of the control is not read.
    /// </summary>
    private string EdgeFactsOf(DocxPieceRun run, long start, long end, bool ofLast)
    {
        if (DocxContentControlEdge.Read((from, count) => run.Read(start + from, count), end - start, ofLast) is not { } edge) return "none";
        string paragraph = System.Text.Encoding.UTF8.GetString(edge);
        string? style = DocxParagraphStyles.StyleIdOf(paragraph);
        return "p:" + style + BesideFactsOf(paragraph, style).Facts;
    }

    /// <summary>
    /// What the drawing of the paragraphs beside this one may ask of it: its paragraph properties without those that stay its own
    /// (<see cref="OwnParagraphProperties"/>) - borders join by border and indents, frames by w:framePr, automatic spacing by the list, contextual spacing by
    /// the style. DrawsInNext: its text is drawn in the paragraph after it (its mark a tracked deletion, or it is a drop cap's frame), or it is hidden whole, and the one after it stands beside the one before.
    /// </summary>
    private (string Facts, bool DrawsInNext) BesideFactsOf(string paragraph, string? styleId)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraph);
        bool mayBeHidden = _styles.HasHiddenStyle(styleId);
        if (tags.Count < 2 || tags[0].LocalName != "p" || tags[1] is not { LocalName: "pPr", Kind: DocxEditXmlTagKind.Open }) return IsHiddenWhole() ? ("hidden", true) : ("", false);
        var facts = new System.Text.StringBuilder();
        bool isFrame = _styles.HasDropCapStyle(styleId), isMarkDeleted = false;
        int close = DocxEditXmlTags.CloseOf(tags, 1);
        for (int i = 2; i < close; i++)
        {
            string name = tags[i].LocalName;
            int end = tags[i].Kind == DocxEditXmlTagKind.Open ? DocxEditXmlTags.CloseOf(tags, i) : i;
            if (name == "rPr")
            {
                isMarkDeleted = tags.Skip(i + 1).Take(end - i).Any(tag => tag.LocalName is "del" or "moveFrom");
                mayBeHidden |= tags.Skip(i + 1).Take(end - i).Any(tag => tag.LocalName is "vanish" or "rStyle");
            }
            else if (Array.IndexOf(OwnParagraphProperties, name) < 0) facts.Append(paragraph, tags[i].Start, tags[end].End - tags[i].Start);
            isFrame |= name == "framePr";
            i = end;
        }
        if (isMarkDeleted) facts.Append("deleted");
        bool isHidden = IsHiddenWhole();
        if (isHidden) facts.Append("hidden");
        return (facts.ToString(), isFrame || isMarkDeleted || isHidden);

        // (as the drawing tells it; a mark that nothing may hide is not read for it)
        bool IsHiddenWhole() => mayBeHidden && _renderer.JoinsNextParagraph(_blockReader.Parsed(paragraph));
    }

    /// <summary>Paragraph properties no paragraph beside it draws by. LibreOffice: RES_PARATR_TABSTOP repaints the paragraph alone, w:jc and
    /// the rest go the default way (UpdateAttr_); a page break moves the ones after it, which the page layout sees to.</summary>
    private static readonly string[] OwnParagraphProperties =
        ["jc", "tabs", "keepNext", "keepLines", "pageBreakBefore", "widowControl", "suppressLineNumbers", "suppressAutoHyphens", "outlineLvl", "textAlignment", "sectPr", "pPrChange"];

    /// <summary>
    /// Whether two runs hold the same w:sectPr elements in the same order, their header and footer references and w:titlePg aside
    /// (<paramref name="headers"/>: those differ).
    /// </summary>
    private static bool SameSections(DocxPieceRun one, DocxPieceRun other, out bool headers)
    {
        headers = false;
        long at = 0, otherAt = 0;
        while (true)
        {
            byte[]? a = NextSection(one, ref at), b = NextSection(other, ref otherAt);
            if (at < 0 || otherAt < 0) return at < 0 && otherAt < 0;
            if (a is null || b is null) return false;
            if (a.AsSpan().SequenceEqual(b)) continue;
            if (DocxSectionReferenceXml.Without(Encoding.UTF8.GetString(a)) != DocxSectionReferenceXml.Without(Encoding.UTF8.GetString(b))) return false;
            headers = true;
        }

        // the next element's bytes (null: no end found), and where to look on (-1: there is none)
        static byte[]? NextSection(DocxPieceRun run, ref long from)
        {
            long start = -1;
            int depth = 0;      // one inside a w:sectPrChange is part of it
            for (long name = run.IndexOf("sectPr"u8, from); name >= 0; name = run.IndexOf("sectPr"u8, name + 1))
            {
                if (run.Read(name + 6, 1)[0] is not ((byte)' ' or (byte)'>' or (byte)'/' or (byte)'\t' or (byte)'\r' or (byte)'\n') || TagStart(run, name, out bool isClosing) is not (>= 0 and var tag)) continue;
                long tagEnd = run.IndexOf(">"u8, name);
                if (tagEnd < 0) break;
                if (start < 0) start = tag;
                if (isClosing) depth--;
                else if (run.Read(tagEnd - 1, 1)[0] != (byte)'/') depth++;
                if (depth > 0) continue;
                from = tagEnd + 1;
                return run.Read(start, checked((int)(from - start)));
            }
            from = start < 0 ? -1 : from;
            return null;
        }

        // where the tag of this name starts ("<w:sectPr", "</w:sectPr", any prefix); -1: a text's or an attribute's
        static long TagStart(DocxPieceRun run, long name, out bool isClosing)
        {
            long from = Math.Max(0, name - 32);
            byte[] before = run.Read(from, (int)(name - from));
            int at = before.Length - 1;
            if (at >= 0 && before[at] == (byte)':') for (at--; at >= 0 && before[at] is not ((byte)'<' or (byte)'/' or (byte)'>' or (byte)' ' or (byte)'"'); at--) { }
            isClosing = at > 0 && before[at] == (byte)'/' && before[at - 1] == (byte)'<';
            return isClosing ? from + at - 1 : at >= 0 && before[at] == (byte)'<' ? from + at : -1;
        }
    }
}
