namespace FastDocView.Docx;

/// <summary>Which blocks an undo or a redo changed (<see cref="DocxBlocksChange"/>).</summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>What the last undo / redo changed (set under the lock, read by its caller there); null: nothing.</summary>
    private DocxBlocksChange? _undoRedoChange;
    /// <summary>Where the last undo / redo leaves the caret (set with <see cref="_undoRedoChange"/>).</summary>
    private DocxCaret _undoRedoCaret;
    /// <summary>What it selects again starts here and ends at <see cref="_undoRedoCaret"/>; null: a bare caret.</summary>
    private DocxCaret? _undoRedoSelectedFrom;

    /// <summary>
    /// Undoes / redoes <paramref name="splice"/>, and keeps what it changed in <see cref="_undoRedoChange"/>. The range is read from the
    /// step's own bytes: the piece tree counts the blocks before them (O(log n)) and how many blocks the step added - whatever way
    /// the index follows, and for a step taken over from before a save too.
    /// </summary>
    private int? UndoOrRedoToldLocked(DocxLiveBody live, DocxLiveBody.Splice? splice, bool undo, Func<int?> apply)
    {
        _undoRedoChange = null;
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
        (bool isWhole, bool renumbers, bool reachesBefore, bool reachesAfter) = ReachOf(live, step, now, then);
        if (reachesBefore && first > 0) first--;
        if (reachesAfter) oldLast = JoinedAfter(Math.Min(oldLast + 1, countBefore - 1));
        string? fieldsBefore = OpenFieldsAfter(oldLast);
        DocxCaret? kept = undo ? step.Carets?.Undone : step.Carets?.Redone;
        string? textBefore = kept is null ? CaretTextLocked(step.CaretBlock) : null;
        int? result = UndoOrRedoLocked(live, splice, undo, apply);
        if (result is not { } caretBlock) return null;
        // to the text's end (int.MaxValue: a range of whole paragraphs): its length now
        _undoRedoCaret = kept is not { } caret ? EndOfChange(caretBlock, textBefore)
                       : caret.Offset == int.MaxValue ? caret with { Offset = CaretTextLocked(caret.Block)?.Length ?? 0 } : caret;
        _undoRedoSelectedFrom = undo ? step.Carets?.SelectedFrom : step.Carets?.RedoneFrom;
        int newLast = oldLast + tree.BlockCount - countBefore;
        // blocks taken out reach the ones beside them (ReachOf), so the range holds one on both sides, unless the document is empty now
        if (newLast < first) newLast = first;
        _undoRedoChange = isWhole
            ? new DocxBlocksChange(0, Math.Max(0, countBefore - 1), Math.Max(0, tree.BlockCount - 1)) { IsWhole = true }
            : new DocxBlocksChange(first, oldLast, newLast)
            {
                // texts alone: from the first block that counts otherwise, the ones between it and the last changed too
                RenumbersFrom = step.Texts is { Recounted: { Length: > 0 } recounted } ? recounted[0] + 1 : renumbers || !string.Equals(fieldsBefore, OpenFieldsAfter(newLast), StringComparison.Ordinal) ? newLast + 1 : null,
                ChangedBlocks = newLast == oldLast && !reachesBefore && !reachesAfter ? _undoRedoChangedBlocks : null,
            };
        return result;

        // a paragraph whose mark is a tracked deletion draws in the one after it, a chain of them in the last one's
        int JoinedAfter(int block)
        {
            while (block + 1 < _blocks.BlockCount && _blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph && BesideFactsOf(CurrentBlockXmlLocked(block), _blocks.StyleIdOf(block)).DrawsInNext) block++;
            return block;
        }
        static int Clamped(int block, int count) => Math.Max(0, Math.Min(block, count - 1));
        string? OpenFieldsAfter(int block) => block + 1 < _blocks.BlockCount ? _blocks.OpenFieldsAt(block + 1) : null;
    }

    /// <summary>A step of block overlays (no edited body yet): one block, its texts.</summary>
    private int? ToldAlone(int? next, Func<int?> apply)
    {
        _undoRedoChange = null;
        if (next is not { } block) return null;
        string? textBefore = CaretTextLocked(block);
        apply();
        _undoRedoChange = new DocxBlocksChange(block, block, block);
        _undoRedoCaret = EndOfChange(block, textBefore);
        _undoRedoSelectedFrom = null;
        return block;
    }

    /// <summary>
    /// The caret of a step that keeps no place (<see cref="DocxStepCarets.Of"/>: null): the end of what differs in its block's text.
    /// </summary>
    private DocxCaret EndOfChange(int block, string? before)
    {
        if (CaretTextLocked(block) is not { } after) return new(block, 0);
        before ??= "";
        int shorter = Math.Min(before.Length, after.Length), prefix = 0, suffix = 0;
        while (prefix < shorter && before[prefix] == after[prefix]) prefix++;
        while (suffix < shorter - prefix && before[before.Length - 1 - suffix] == after[after.Length - 1 - suffix]) suffix++;
        return new(block, after.Length - suffix);
    }

    /// <summary>The text a caret's offset counts in; null: a block without one, or one the editor does not model.</summary>
    private string? CaretTextLocked(int block)
    {
        if (block < 0 || block >= _blocks.BlockCount || _blocks.BlockKindOf(block) is not (WordDocumentBlockKind.Paragraph or WordDocumentBlockKind.Table)) return null;
        try { return TextOfBlock(CurrentBlockXmlLocked(block), keepsCodes: true); }
        catch (DocxEditRefusedException) { return null; }
    }

    /// <summary>Past this many bytes, and most of the body, a step's blocks are not scanned for what they number: taken as renumbering.</summary>
    private const long ReachScanBytes = 1 << 20;

    /// <summary>
    /// What changing the blocks <paramref name="now"/> to <paramref name="then"/> does outside them.
    /// Whole: a style others are in changed or went (a new or renamed one: none is), or a w:sectPr did - it holds for all the
    /// blocks before it back to the last one (ECMA-376 17.6.17), so blocks before the range change too.
    /// Renumbers: another list place or count of numbered notes in them - the numbers after them move. Fields counted (SEQ) are
    /// compared by their state after the range, by the caller. A note's text does neither, texts alone (Replace All) as they say themselves.
    /// Before / After: the block beside the range draws otherwise too (<see cref="BesideFactsOf"/>).
    /// </summary>
    private (bool IsWhole, bool Renumbers, bool Before, bool After) ReachOf(DocxLiveBody live, DocxLiveBody.Splice step, DocxPieceRun now, DocxPieceRun then)
    {
        if (step.Styles is { } styles && ChangesOthers(styles)) return (true, true, false, false);
        if (step.Texts is { } texts) return (false, texts.Recounted.Length > 0, false, false);
        if (step.IsNoteOnly || (now.Length == 0 && then.Length == 0)) return (false, false, false, false);
        if (!SameSections(now, then)) return (true, true, false, false);
        if (now.Length + then.Length > Math.Max(ReachScanBytes, live.Length / 2)) return (false, true, true, true);
        if (ScanRunAlone(now, 0) is not { } before || ScanRunAlone(then, 0) is not { } after) return (false, true, true, true);
        (bool reachesBefore, bool reachesAfter) = BesideReach(now, before, then, after);
        return (false, CountOtherwise(before, after), reachesBefore, reachesAfter);
    }

    /// <summary>Whether two versions of blocks count otherwise: another list place, or another number of numbered notes.</summary>
    private static bool CountOtherwise(DocxBodyBlockScanner before, DocxBodyBlockScanner after)
    {
        return !before.ListLabels.CountsAs(after.ListLabels) || Counted(before, WordDocumentNoteKind.Footnote) != Counted(after, WordDocumentNoteKind.Footnote)
               || Counted(before, WordDocumentNoteKind.Endnote) != Counted(after, WordDocumentNoteKind.Endnote);

        static int Counted(DocxBodyBlockScanner scanner, WordDocumentNoteKind kind) => scanner.NoteReferences.Count(note => note.Kind == kind && note.Number > 0);
    }

    /// <summary>Whether the numbers after blocks changed from <paramref name="before"/> to <paramref name="after"/> move; past
    /// <see cref="ReachScanBytes"/> and most of the body taken as so, as <see cref="ReachOf"/> takes it.</summary>
    private bool NumbersMove(DocxLiveBody live, DocxPieceRun before, DocxPieceRun after) =>
        before.Length + after.Length > Math.Max(ReachScanBytes, live.Length / 2)
        || ScanRunAlone(before, 0) is not { } was || ScanRunAlone(after, 0) is not { } now || CountOtherwise(was, now);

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
