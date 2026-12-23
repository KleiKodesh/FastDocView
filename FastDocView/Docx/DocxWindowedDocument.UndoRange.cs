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
        (bool isWhole, bool renumbers) = ReachOf(live, step, now, then);
        string? fieldsBefore = OpenFieldsAfter(oldLast);
        int? result = UndoOrRedoLocked(live, splice, undo, apply);
        if (result is null) return null;
        int newLast = oldLast + tree.BlockCount - countBefore;
        // all the range's blocks went: told with the block beside it, so that the range holds one on both sides
        if (newLast < first)
        {
            if (first > 0) first--;
            else { oldLast = Math.Min(oldLast + 1, countBefore - 1); }
            newLast = Math.Max(first, oldLast + tree.BlockCount - countBefore);
        }
        _undoRedoChange = isWhole
            ? new DocxBlocksChange(0, Math.Max(0, countBefore - 1), Math.Max(0, tree.BlockCount - 1)) { IsWhole = true }
            : new DocxBlocksChange(first, oldLast, newLast)
            {
                RenumbersFrom = renumbers || !string.Equals(fieldsBefore, OpenFieldsAfter(newLast), StringComparison.Ordinal) ? newLast + 1 : null,
                ChangedBlocks = newLast == oldLast ? _undoRedoChangedBlocks : null,
            };
        return result;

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

    /// <summary>
    /// What changing the blocks <paramref name="now"/> to <paramref name="then"/> does outside them.
    /// Whole: a style others are in changed or went (a new or renamed one: none is), or a w:sectPr did - it holds for all the
    /// blocks before it back to the last one (ECMA-376 17.6.17), so blocks before the range change too.
    /// Renumbers: another list place or count of numbered notes in them - the numbers after them move. Fields counted (SEQ) are
    /// compared by their state after the range, by the caller. A note's text, and texts alone (Replace All), do neither.
    /// </summary>
    private (bool IsWhole, bool Renumbers) ReachOf(DocxLiveBody live, DocxLiveBody.Splice step, DocxPieceRun now, DocxPieceRun then)
    {
        if (step.Styles is { } styles && ChangesOthers(styles)) return (true, true);
        if (step.IsNoteOnly || step.Texts is not null || (now.Length == 0 && then.Length == 0)) return (false, false);
        if (!SameSections(now, then)) return (true, true);
        if (now.Length + then.Length > Math.Max(ReachScanBytes, live.Length / 2)) return (false, true);
        if (ScanRunAlone(now, 0) is not { } before || ScanRunAlone(then, 0) is not { } after) return (false, true);
        return (false, !before.ListLabels.CountsAs(after.ListLabels) || Counted(before, WordDocumentNoteKind.Footnote) != Counted(after, WordDocumentNoteKind.Footnote)
                       || Counted(before, WordDocumentNoteKind.Endnote) != Counted(after, WordDocumentNoteKind.Endnote));

        static int Counted(DocxBodyBlockScanner scanner, WordDocumentNoteKind kind) => scanner.NoteReferences.Count(note => note.Kind == kind && note.Number > 0);
    }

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
            if (start < 0) return -1;
            long tagEnd = run.IndexOf(">"u8, start);
            if (tagEnd < 0) return start;
            bool isOpen = run.Read(start - 1, 1)[0] is (byte)':' or (byte)'<' && run.Read(tagEnd - 1, 1)[0] != (byte)'/';
            long end = isOpen ? run.IndexOf("sectPr"u8, tagEnd) : tagEnd;
            if (end >= 0) bytes = run.Read(start, checked((int)(end - start)));
            return start;
        }
    }
}
