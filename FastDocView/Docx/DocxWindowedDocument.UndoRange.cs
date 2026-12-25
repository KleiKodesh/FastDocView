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
        (bool isWhole, bool renumbers, bool reachesBefore, bool reachesAfter) = ReachWithStylesOf(live, step, now, then, undo, first, oldLast);
        if (reachesBefore && first > 0) first--;
        if (reachesAfter) oldLast = JoinedAfter(Math.Min(oldLast + 1, countBefore - 1));
        string? fieldsBefore = OpenFieldsAfter(oldLast);
        int? result = UndoOrRedoLocked(live, splice, undo, apply);
        if (result is null) return null;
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
    private int? ToldAlone(int? block)
    {
        _undoRedoChange = block is { } changed ? new DocxBlocksChange(changed, changed, changed) : null;
        return block;
    }

    /// <summary>Past this many bytes, and most of the body, a step's blocks are not scanned for what they number: taken as renumbering.</summary>
    private const long ReachScanBytes = 1 << 20;

    /// <summary>For tests: the style of this id does not parse when a redo's scan sets it.</summary>
    internal static string? FailScanStyleForTest;

    /// <summary>For tests: whether the document knows a style of this id now.</summary>
    internal bool HasStyleForTest(string id) => _styles.StyleTypeOf(id) is not null;

    /// <summary>
    /// <see cref="ReachOf"/> with the styles the step brings: one a redo makes again is not in the document yet, and the blocks that name it are scanned here (its list, its frame).
    /// Known for the scan only: the step sets them itself.
    /// </summary>
    private (bool IsWhole, bool Renumbers, bool Before, bool After) ReachWithStylesOf(DocxLiveBody live, DocxLiveBody.Splice step, DocxPieceRun now, DocxPieceRun then, bool undo, int first, int last)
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

    /// <summary>
    /// What changing the blocks <paramref name="now"/> to <paramref name="then"/> does outside them.
    /// Whole: a style others are in changed or went (a new or renamed one: none is), or a w:sectPr did - it holds for all the
    /// blocks before it back to the last one (ECMA-376 17.6.17), so blocks before the range change too.
    /// Renumbers: another list place or count of numbered notes in them - the numbers after them move. Fields counted (SEQ) are
    /// compared by their state after the range, by the caller. A note's text does neither, texts alone (Replace All) as they say themselves.
    /// Before / After: the block beside the range draws otherwise too (<see cref="BesideFactsOf"/>).
    /// </summary>
    private (bool IsWhole, bool Renumbers, bool Before, bool After) ReachOf(DocxLiveBody live, DocxLiveBody.Splice step, DocxPieceRun now, DocxPieceRun then, int first, int last)
    {
        if (step.Styles is { } styles && ChangesOthers(styles)) return (true, true, false, false);
        if (step.Texts is { } texts) return (false, texts.Recounted.Length > 0, false, false);
        if (step.IsNoteOnly || (now.Length == 0 && then.Length == 0)) return (false, false, false, false);
        if (ReachOfMany(step, now, then, first, last) is { } known) return known;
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
    }

    /// <summary>Whether the numbers after blocks changed from <paramref name="before"/> to <paramref name="after"/> move; past
    /// <see cref="ReachScanBytes"/> and most of the body taken as so, as <see cref="ReachOf"/> takes it.</summary>
    private bool NumbersMove(DocxLiveBody live, DocxPieceRun before, DocxPieceRun after) =>
        before.Length + after.Length > Math.Max(ReachScanBytes, live.Length / 2)
        || ScanRunAlone(before, 0) is not { } was || ScanRunAlone(after, 0) is not { } now || CountOtherwise(was, now);

    /// <summary>What one side of a step holds that reaches further, and how its first and last block draw beside others.</summary>
    private readonly record struct SideFacts(int Blocks, bool ListItems, int Footnotes, int Endnotes, (string Facts, bool DrawsInNext) First, (string Facts, bool DrawsInNext) Last);

    /// <summary>
    /// <see cref="ReachOf"/> for a step that takes many blocks out of the body or puts them back (a big delete, its undo and redo): told by what the index holds of them
    /// and by their first and last block, the others not scanned. Null: scanned, as a few blocks are, or as list items must be.
    /// </summary>
    private (bool IsWhole, bool Renumbers, bool Before, bool After)? ReachOfMany(DocxLiveBody.Splice step, DocxPieceRun now, DocxPieceRun then, int first, int last)
    {
        if (now.Length == 0 || then.Length == 0 || Math.Max(now.Length, then.Length) <= FewBytes || _index!.Records is not { } records) return null;
        if (_blocks.BlockStartOffset(first) != step.Start || _blocks.BlockEndOffset(last) != step.Start + now.Length) return null;
        SideFacts? before = now.Length <= FewBytes ? Few(now) : null, after = null;
        if (then.Length <= FewBytes) after = Few(then);
        else if (step.Taken is { } taken && taken.IsOf(records) && taken.Bytes == then.Length)
        {
            (long firstLength, long lastLength) = records.EndLengthsOf(taken);
            after = new SideFacts(taken.Blocks, taken.ListItems, taken.Footnotes, taken.Endnotes, OfBlock(then.Read(0, checked((int)firstLength))), OfBlock(then.Read(then.Length - lastLength, checked((int)lastLength))));
        }
        if (after is null) return null;
        if (now.Length > FewBytes && HoldsListItemsOnly(now) is { } lists)
        {
            DocxBlockRecordTree.Metrics from = records.CountsBefore(first), to = records.CountsBefore(last + 1);
            long firstLength = _blocks.BlockEndOffset(first) - step.Start, lastStart = _blocks.BlockStartOffset(last) - step.Start;
            before = new SideFacts(last - first + 1, lists, to.Footnotes - from.Footnotes, to.Endnotes - from.Endnotes, OfBlock(now.Read(0, checked((int)firstLength))), OfBlock(now.Read(lastStart, checked((int)(now.Length - lastStart)))));
        }
        if (before is not { } one || after is not { } other) return null;
        // List items on either side: whether the numbers after them move is told by a scan alone. Blocks for as many blocks (a format, a style, a sort) are scanned, as the edit
        // was (RenumbersAfterLastLocked), and so is a small step. Else they are taken as moving: the count changed, so all after the range is drawn again anyway.
        if ((one.ListItems || other.ListItems) && (one.Blocks == other.Blocks || now.Length + then.Length <= ReachScanBytes)) return null;
        return (false, one.ListItems || other.ListItems || one.Footnotes != other.Footnotes || one.Endnotes != other.Endnotes,
                one.First.Facts != other.First.Facts, one.Last.DrawsInNext || other.Last.DrawsInNext || one.Last.Facts != other.Last.Facts);

        SideFacts? Few(DocxPieceRun run)
        {
            if (HoldsListItemsOnly(run) is not { } lists || ScanRunAlone(run, 0) is not { } scanned || scanned.BlockStartOffsets.Count == 0) return null;
            int count = scanned.BlockStartOffsets.Count;
            return new SideFacts(count, lists, Counted(scanned, WordDocumentNoteKind.Footnote), Counted(scanned, WordDocumentNoteKind.Endnote), FactsOfBlock(run, scanned, 0), FactsOfBlock(run, scanned, count - 1));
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
        string? style = scanned.BlockStyleIds[block] is var id and >= 0 ? scanned.StyleIdTable[id] : null;       // a content control's or table's too: contextual spacing asks it
        if (scanned.BlockKinds[block] != WordDocumentBlockKind.Paragraph) return ("block:" + style, false);
        (string facts, bool drawsInNext) = BesideFactsOf(System.Text.Encoding.UTF8.GetString(run.Read(start, checked((int)(end - start)))), style);
        return ("p:" + style + facts, drawsInNext);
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
