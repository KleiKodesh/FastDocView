namespace FastDocView.Docx;

/// <summary>Which blocks an undo or a redo changed (<see cref="DocxBlocksChange"/>).</summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>What the last undo / redo changed (set under the lock, read by its caller there); null: nothing.</summary>
    private DocxBlocksChange? _undoRedoChange;

    /// <summary>
    /// Undoes / redoes <paramref name="splice"/>, and keeps what it changed in <see cref="_undoRedoChange"/>. The range is read from the
    /// step's own bytes: the piece tree counts the blocks before them (O(log n)) and how many blocks the step added - whatever way
    /// the index follows, and for a step taken over from before a save too.
    /// </summary>
    private int? UndoOrRedoToldLocked(DocxLiveBody live, DocxLiveBody.Splice? splice, bool undo, Func<int?> apply)
    {
        _undoRedoChange = null;
        if (splice is not { } step) return UndoOrRedoLocked(live, splice, undo, apply);
        DocxPieceRun now = undo ? step.Inserted : step.Removed, then = undo ? step.Removed : step.Inserted;
        BeforeChange before = BeforeChangeLocked(live, step.Start, now.Length, then.Length, step.CaretBlock);
        Reach reach = ReachOf(live, step, now, then);
        int? result = UndoOrRedoLocked(live, splice, undo, apply);
        if (result is not null) _undoRedoChange = ChangeLocked(live, before, reach, _undoRedoChangedBlocks);
        return result;
    }

    /// <summary>
    /// Which blocks a change of the body's bytes is in, read before it is made: blocks First..OldLast, and what is told of the first block
    /// after its bytes (<paramref name="After"/>, <paramref name="FieldsAfter"/>), which only moves.
    /// </summary>
    private readonly record struct BeforeChange(int Count, int First, int OldLast, int After, string? FieldsAfter);

    private BeforeChange BeforeChangeLocked(DocxLiveBody live, long start, long removed, long inserted, int caretBlock)
    {
        DocxPieceTree tree = live.Tree;
        int count = tree.BlockCount, first, oldLast, after;
        if (removed == 0 && inserted == 0)      // a note's text, a style alone
        {
            first = oldLast = Math.Max(0, Math.Min(caretBlock, count - 1));
            after = oldLast + 1;
        }
        else if (removed > 0)
        {
            first = Math.Max(0, tree.BlocksBefore(start + 1) - 1);
            oldLast = Math.Max(first, tree.BlocksBefore(start + removed) - 1);
            after = oldLast + 1;
        }
        else
        {
            // nothing taken out: the blocks go in before the one starting there (after the last at the body's end)
            after = start >= tree.Length ? count : Math.Max(0, tree.BlocksBefore(start + 1) - 1);
            first = oldLast = Math.Max(0, Math.Min(after, count - 1));
        }
        return new BeforeChange(count, first, oldLast, after, FieldsOpenAt(after));
    }

    private string? FieldsOpenAt(int block) => block < _blocks.BlockCount ? _blocks.OpenFieldsAt(block) : null;

    /// <summary>What the change begun as <paramref name="before"/> did, once it is made and the index follows it.</summary>
    private DocxBlocksChange ChangeLocked(DocxLiveBody live, BeforeChange before, Reach reach, int[]? changedBlocks)
    {
        int count = live.Tree.BlockCount, added = count - before.Count, first = before.First, oldLast = before.OldLast;
        if (reach.IsWhole) return new DocxBlocksChange(0, Math.Max(0, before.Count - 1), Math.Max(0, count - 1)) { IsWhole = true };
        bool renumbers = reach.Renumbers || !string.Equals(before.FieldsAfter, FieldsOpenAt(before.After + added), StringComparison.Ordinal);
        if (reach.Before && first > 0) first--;
        if (reach.Joins)
        {
            // texts alone, the count kept: each paragraph whose text another one draws, and that one
            if (changedBlocks is not null) changedBlocks = WithDrawing(changedBlocks);
            oldLast = JoinedAfter(oldLast);
        }
        // the block beside the range is one of those that only move: read by its number after the change
        if (reach.After) oldLast = JoinedAfter(Math.Min(oldLast + 1, before.Count - 1) + added) - added;
        // blocks taken out reach the ones beside them (ReachOf), so the range holds one on both sides, unless the document is empty now
        int newLast = Math.Max(first, oldLast + added);
        int? renumbersFrom = renumbers ? newLast + 1 : null;
        int[]? renumbered = null;
        if (!renumbers && (reach.Lists is { Count: > 0 } || reach.Footnotes || reach.Endnotes)) (renumbered, renumbersFrom) = NumbersAfter(newLast + 1);
        return new DocxBlocksChange(first, oldLast, newLast)
        {
            RenumbersFrom = renumbersFrom,
            Renumbered = renumbered,
            ChangedBlocks = newLast == oldLast && !reach.Before && !reach.After ? changedBlocks : null,
        };

        // the later items of the lists and the later notes, as far as they are known one by one; from the range on where a field may show one of the
        // numbers that changed: LibreOffice brings its fields up to date when idle, here a block is drawn with its fields
        (int[]?, int?) NumbersAfter(int from)
        {
            if (_index is not { } index || _blocks is not DocxCompactBlockTable table) return (null, from);
            (List<int> pairs, int? on) items = reach.Lists is { Count: > 0 } lists ? table.ItemsOfListsFrom(from, lists) : ([], null),
                                       notes = reach.Footnotes || reach.Endnotes ? index.NotesFrom(from, reach.Footnotes, reach.Endnotes) : ([], null);
            if (reach.Lists is { Count: > 0 })
            {
                if (index.MayNumbersBeReferredTo(before.First, Math.Max(before.First, before.OldLast + added)) || (items.on is { } rest && index.MayNumbersBeReferredTo(rest, count - 1))) return (null, from);
                for (int k = 0; k < items.pairs.Count; k += 2)
                {
                    if (index.MayNumbersBeReferredTo(items.pairs[k], items.pairs[k + 1])) return (null, from);
                    items.pairs[k + 1] = JoinedAfter(items.pairs[k + 1]);
                }
            }
            int[]? all = DocxBlocksChange.Union(items.pairs.ToArray(), notes.pairs.ToArray());
            int? on = items.on is { } a && notes.on is { } b ? Math.Min(a, b) : items.on ?? notes.on;
            if (all is null) return (null, from);
            if (on is { } end)      // the pairs stand before it
            {
                int kept = 0;
                while (kept < all.Length && all[kept] < end) { all[kept + 1] = Math.Min(all[kept + 1], end - 1); kept += 2; }
                Array.Resize(ref all, kept);
            }
            return (all.Length > 0 ? all : null, on < count ? on : null);
        }
        int[]? WithDrawing(int[] pairs)
        {
            var blocks = new SortedSet<int>();
            for (int k = 0; k < pairs.Length; k += 2)
                for (int block = pairs[k]; block <= pairs[k + 1]; block++)
                    for (int drawing = block, last = JoinedAfter(block); drawing <= last; drawing++) blocks.Add(drawing);
            return ChangedRangesOf(blocks.ToArray());
        }
        // a paragraph whose mark is a tracked deletion draws in the one after it, a chain of them in the last one's
        int JoinedAfter(int block)
        {
            while (block >= 0 && block + 1 < _blocks.BlockCount && _blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph && BesideFactsOf(CurrentBlockXmlLocked(block), _blocks.StyleIdOf(block)).DrawsInNext) block++;
            return block;
        }
    }

    /// <summary>A step of block overlays (no edited body yet): one block, its texts.</summary>
    private int? ToldAlone(int? block)
    {
        if (block is not null) _listsVersion++;
        _undoRedoChange = block is { } changed ? new DocxBlocksChange(changed, changed, changed) : null;
        return block;
    }

    /// <summary>The splice an edit is making, taken before it (<see cref="DocxLiveBody.Changing"/>); how many the edit made; whether one is told.</summary>
    private BeforeChange _editBefore;
    private int _editSplices;
    private bool _tellsEdit;

    private void NoteEditSplice(long start, long removed, long inserted, int caretBlock)
    {
        if (!_tellsEdit) return;
        if (_editSplices++ == 0) _editBefore = BeforeChangeLocked(_live!, start, removed, inserted, caretBlock);
    }

    /// <summary>For the cost check: edits as they were before they told what they changed.</summary>
    internal static bool EditsAreUntoldForTest;

    /// <summary>
    /// <paramref name="apply"/> run, and what it changed told as an undo of it would (VS Code: both go through textModel.ts _doApplyEdits, which
    /// makes the content change events from the edit's own range). The range is taken before the splice, the reach from the bytes
    /// taken out and put in by this edit alone - the undo step may join typing before it. An edit of several splices: the whole document.
    /// </summary>
    private DocxEditOutcome ToldEditLocked(int blockIndex, Func<DocxEditOutcome> apply)
    {
        if (EditsAreUntoldForTest) return apply();
        _tellsEdit = true;
        _editSplices = 0;
        try
        {
            DocxEditOutcome outcome = apply();
            if (!outcome.Changed) return outcome;
            if (_live is not { } live) return outcome with { Change = new DocxBlocksChange(blockIndex, blockIndex, blockIndex) };
            DocxLiveBody.Splice top = live.NextUndo ?? live.LastMade;
            DocxLiveBody.Splice made = live.LastMade with { Texts = top.Texts, ChangedBlocks = top.ChangedBlocks };
            if (_editSplices == 0) _editBefore = BeforeChangeLocked(live, 0, 0, 0, made.CaretBlock);       // styles alone
            Reach reach = _editSplices > 1 ? new Reach(IsWhole: true) : ReachOf(live, made, made.Removed, made.Inserted);
            int[]? changedBlocks = made.ChangedBlocks ?? outcome.ChangedBlocks ?? (made.Texts is { } texts ? ChangedRangesOf(texts.Blocks) : null);
            return outcome with { Change = ChangeLocked(live, _editBefore, reach, changedBlocks) };
        }
        finally { _tellsEdit = false; }
    }

    /// <summary>
    /// Whether a paragraph of the run may be drawn in the one after it (<see cref="BesideFactsOf"/>): a frame or a deleted mark in its bytes, or
    /// the document has a drop cap style. A search of the bytes, so that a Replace All of plain paragraphs reads none of them again.
    /// </summary>
    private bool MayDrawInNext(DocxPieceRun run) =>
        run.Contains("framePr"u8) || run.Contains(":del "u8) || run.Contains("moveFrom "u8) || run.Contains("<del "u8)
        || _styles.ParagraphStyles().Any(style => _styles.HasDropCapStyle(style.Id));

    /// <summary>What a change does outside its own blocks (<see cref="ReachOf"/>).</summary>
    private readonly record struct Reach(bool IsWhole = false, bool Renumbers = false, bool Before = false, bool After = false, bool Joins = false,
                                         HashSet<int>? Lists = null, bool Footnotes = false, bool Endnotes = false);

    /// <summary>Past this many bytes, and most of the body, a step's blocks are not scanned for what they number: taken as renumbering.</summary>
    private const long ReachScanBytes = 1 << 20;

    /// <summary>
    /// What changing the blocks <paramref name="now"/> to <paramref name="then"/> does outside them.
    /// Whole: a style others are in changed or went (a new or renamed one: none is), or a w:sectPr did - it holds for all the
    /// blocks before it back to the last one (ECMA-376 17.6.17), so blocks before the range change too.
    /// Renumbers: the numbers after them may move, any; Lists, Footnotes, Endnotes: those of the lists whose places in them differ (abstract
    /// ids; a bullet has no number), or of the notes of a kind whose count does. Fields counted (SEQ) are
    /// compared by their state after the range, by the caller. A note's text, and texts alone (Replace All), do neither.
    /// Before / After: the block beside the range draws otherwise too (<see cref="BesideFactsOf"/>).
    /// </summary>
    private Reach ReachOf(DocxLiveBody live, DocxLiveBody.Splice step, DocxPieceRun now, DocxPieceRun then)
    {
        if (step.Styles is { } styles && ChangesOthers(styles)) return new Reach(true, true, false, false);
        if (step.Texts is not null) return new Reach(Joins: MayDrawInNext(then));
        if (step.IsNoteOnly || (now.Length == 0 && then.Length == 0)) return new Reach(false, false, false, false);
        if (!SameSections(now, then)) return new Reach(true, true, false, false);
        if (now.Length + then.Length > Math.Max(ReachScanBytes, live.Length / 2)) return new Reach(false, true, true, true);
        if (ScanRunAlone(now, 0) is not { } before || ScanRunAlone(then, 0) is not { } after) return new Reach(false, true, true, true);
        (bool reachesBefore, bool reachesAfter) = BesideReach(now, before, then, after);
        HashSet<int>? lists = null;
        if (!before.ListLabels.CountsAs(after.ListLabels))
        {
            lists = [];
            before.ListLabels.AddNumberedLists(lists);
            after.ListLabels.AddNumberedLists(lists);
        }
        return new Reach(Before: reachesBefore, After: reachesAfter, Lists: lists,
                         Footnotes: Counted(before, WordDocumentNoteKind.Footnote) != Counted(after, WordDocumentNoteKind.Footnote),
                         Endnotes: Counted(before, WordDocumentNoteKind.Endnote) != Counted(after, WordDocumentNoteKind.Endnote));

        static int Counted(DocxBodyBlockScanner scanner, WordDocumentNoteKind kind) => scanner.NoteReferences.Count(note => note.Kind == kind && note.Number > 0);
    }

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
        (string Facts, bool DrawsInNext) nowFirst = Of(now, nowScanned, 0), thenFirst = Of(then, thenScanned, 0);
        (string Facts, bool DrawsInNext) nowLast = nowScanned.BlockStartOffsets.Count == 1 ? nowFirst : Of(now, nowScanned, nowScanned.BlockStartOffsets.Count - 1),
                                         thenLast = thenScanned.BlockStartOffsets.Count == 1 ? thenFirst : Of(then, thenScanned, thenScanned.BlockStartOffsets.Count - 1);
        return (nowFirst.Facts != thenFirst.Facts, nowLast.DrawsInNext || thenLast.DrawsInNext || nowLast.Facts != thenLast.Facts);

        (string, bool) Of(DocxPieceRun run, DocxBodyBlockScanner scanned, int block)
        {
            long start = scanned.BlockStartOffsets[block], end = block + 1 < scanned.BlockStartOffsets.Count ? scanned.BlockStartOffsets[block + 1] : run.Length;
            string? style = scanned.BlockStyleIds[block] is var id and >= 0 ? scanned.StyleIdTable[id] : null;       // a content control's or table's too: contextual spacing asks it
            if (scanned.BlockKinds[block] != WordDocumentBlockKind.Paragraph) return ("block:" + style, false);
            (string facts, bool drawsInNext) = BesideFactsOf(System.Text.Encoding.UTF8.GetString(run.Read(start, checked((int)(end - start)))), style);
            return ("p:" + style + facts, drawsInNext);
        }
    }

    /// <summary>
    /// What the drawing of the paragraphs beside this one may ask of it: its paragraph properties without those that stay its own
    /// (<see cref="OwnParagraphProperties"/>) - borders join by border and indents, automatic spacing by the list, contextual spacing by
    /// the style. DrawsInNext: its text is drawn in the paragraph after it (its mark a tracked deletion, or it is a drop cap's frame).
    /// </summary>
    private (string Facts, bool DrawsInNext) BesideFactsOf(string paragraph, string? styleId)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraph);
        if (tags.Count < 2 || tags[0].LocalName != "p" || tags[1] is not { LocalName: "pPr", Kind: DocxEditXmlTagKind.Open }) return ("", false);
        var facts = new System.Text.StringBuilder();
        bool isFrame = _styles.HasDropCapStyle(styleId), isMarkDeleted = false;
        int close = DocxEditXmlTags.CloseOf(tags, 1);
        for (int i = 2; i < close; i++)
        {
            string name = tags[i].LocalName;
            int end = tags[i].Kind == DocxEditXmlTagKind.Open ? DocxEditXmlTags.CloseOf(tags, i) : i;
            if (name == "rPr") isMarkDeleted = tags.Skip(i + 1).Take(end - i).Any(tag => tag.LocalName is "del" or "moveFrom");
            else if (Array.IndexOf(OwnParagraphProperties, name) < 0) facts.Append(paragraph, tags[i].Start, tags[end].End - tags[i].Start);
            isFrame |= name == "framePr";
            i = end;
        }
        if (isMarkDeleted) facts.Append("deleted");
        return (facts.ToString(), isFrame || isMarkDeleted);
    }

    /// <summary>Paragraph properties no paragraph beside it draws by. LibreOffice: RES_PARATR_TABSTOP repaints the paragraph alone, w:jc and
    /// the rest go the default way (UpdateAttr_); a page break moves the ones after it, which the page layout sees to.</summary>
    private static readonly string[] OwnParagraphProperties =
        ["jc", "tabs", "keepNext", "keepLines", "pageBreakBefore", "widowControl", "suppressLineNumbers", "suppressAutoHyphens", "outlineLvl", "textAlignment", "sectPr", "pPrChange"];

    /// <summary>Whether two runs hold the same w:sectPr elements, byte for byte, in the same order.</summary>
    private static bool SameSections(DocxPieceRun one, DocxPieceRun other)
    {
        long at = NextSection(one, 0, out byte[]? a), otherAt = NextSection(other, 0, out byte[]? b);
        while (at >= 0 && otherAt >= 0)
        {
            if (a is null || b is null || !a.AsSpan().SequenceEqual(b)) return false;
            at = NextSection(one, at + 1, out a);
            otherAt = NextSection(other, otherAt + 1, out b);
        }
        return at < 0 && otherAt < 0;

        // where the next one starts (-1: none), and its bytes (null: no end found)
        static long NextSection(DocxPieceRun run, long from, out byte[]? bytes)
        {
            bytes = null;
            long start = run.IndexOf("sectPr"u8, from);
            while (start >= 0 && !OpensTag(run, start)) start = run.IndexOf("sectPr"u8, start + 1);
            if (start < 0) return -1;
            long tagEnd = run.IndexOf(">"u8, start);
            if (tagEnd < 0) return start;
            // up to the next closing tag of the name (of the one inside a w:sectPrChange, which comes last: the properties are before it)
            long end = tagEnd;
            if (run.Read(tagEnd - 1, 1)[0] != (byte)'/')
            {
                end = run.IndexOf("sectPr"u8, tagEnd);
                while (end >= 0 && OpensTag(run, end)) end = run.IndexOf("sectPr"u8, end + 1);
            }
            if (end >= 0) bytes = run.Read(start, checked((int)(end - start)));
            return start;
        }

        // whether the name found there is an opening tag's ("<w:sectPr", any prefix), not a closing one's or a text's
        static bool OpensTag(DocxPieceRun run, long name)
        {
            long from = Math.Max(0, name - 32);
            byte[] before = run.Read(from, (int)(name - from));
            int at = before.Length - 1;
            if (at >= 0 && before[at] == (byte)':') for (at--; at >= 0 && before[at] is not ((byte)'<' or (byte)'/' or (byte)'>' or (byte)' ' or (byte)'"'); at--) { }
            return at >= 0 && before[at] == (byte)'<';
        }
    }
}
