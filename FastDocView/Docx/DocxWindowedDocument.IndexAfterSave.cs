using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// Step 4 of editing (docs/EDITING-PLAN.md): after a save of run edits, the saved file's index is made from this one
/// instead of a full rescan, and stored as the sidecar, so reopening a big document after a save is instant.
///   • body checkpoints: the save deflated document.xml anew, so they are captured again by one inflate pass over the
///     new part (<see cref="DocxEntryInflationCursor"/>, the same capture as the index builder) - no XML scan;
///   • byte positions after an edited block shift by how much that block grew or shrank;
///   • the edited blocks' text lengths (scroll weights), heading texts and saved page breaks (whether one is at the
///     block's start depends on the text before it) are read again from those blocks only;
///   • the notes parts were copied raw: only their place in the package changes.
/// Run edits change no block's kind, style, list state, notes, fields, bookmarks or section, so the rest carries over.
/// Only for the sidecar mode: an in-memory document is re-read on reopen anyway (it is small). An edited paragraph
/// inside a field that spans paragraphs is read in that field's context only by a full scan: then no sidecar is
/// written and the reopen builds the index (the old sidecar's stamp no longer matches the file).
/// </summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>The sidecar index path of a .docx opened in sidecar mode; null otherwise.</summary>
    private string? _sidecarIndexPath;

    /// <summary>An edited block as the save sees it: its range in the old part, its new bytes, its old text length.</summary>
    private sealed record EditedBlockShape(int BlockIndex, long OldStart, long OldEnd, byte[] NewBytes, int OldTextLength);

    private List<EditedBlockShape> EditedBlockShapesLocked()
        => _edits.EditedBlocks
            .Select(block => new EditedBlockShape(block, _blocks.BlockStartOffset(block), _blocks.BlockEndOffset(block),
                                                  _edits.EditedBlock(block)!, _blocks.BlockTextLengthOf(block)))
            .ToList();

    /// <summary>Builds the saved file's index from <paramref name="old"/> and the edited blocks, and saves it as the sidecar.</summary>
    private void SaveRebasedIndexLocked(DocxRandomAccessIndex old, List<EditedBlockShape> edited, (long Length, long LastWriteTicksUtc) saved)
    {
        if (_sidecarIndexPath is null || edited.Any(block => old.OpenFieldStackAt(block.BlockIndex) is not null)) return;
        using FileStream package = WordDocumentFileStream.OpenShared(FilePath);
        ZipEntryLocation body = ZipEntryLocator.Locate(package, old.DocumentEntry.Name)
                                ?? throw new InvalidDataException($"The saved package has no {old.DocumentEntry.Name}.");
        var cursor = new DocxEntryInflationCursor(package, body, DocxRandomAccessIndexBuilder.DefaultCheckpointSpanBytes, snapToSparseBoundaries: true);
        while (cursor.ReadNextChunk() > 0) { }

        long Shift(long offset)
        {
            long delta = 0;
            foreach (EditedBlockShape block in edited)
                if (block.OldStart < offset) delta += block.NewBytes.LongLength - (block.OldEnd - block.OldStart);
            return offset + delta;
        }
        DocxNotesPartIndex? Moved(DocxNotesPartIndex? part)
            => part?.At(ZipEntryLocator.Locate(package, part.Entry.Name) ?? throw new InvalidDataException($"The saved package has no {part.Entry.Name}."));

        (WordDocumentHeading[] headings, WordDocumentPageAnchor[] pageAnchors) = BlockFactsAfterEdits(old, edited);
        DocxNotesPartIndex? footnotes = Moved(old.FootnotesPart);
        DocxNotesPartIndex? endnotes = Moved(old.EndnotesPart);
        int[] totals = (int[])old.TextLengthGroupTotals.Clone();
        DocxRandomAccessIndex rebased = old.Rebased(saved.Length, saved.LastWriteTicksUtc, body, cursor.Checkpoints, Shift, totals, headings, pageAnchors, footnotes, endnotes)
            .WithNamed(old.NamedWithoutDefinition);

        // The edited blocks' new text lengths, by the same scanner the index uses (in the block's own context).
        // The scanner needs the rebased index, so the totals are fixed up after it: Rebased keeps this very array.
        using Stream view = DocxEntryInflation.OpenView(package, body, cursor.Checkpoints);
        var table = new DocxCompactBlockTable(rebased, view, _parts.CreateListLabeller);
        foreach (EditedBlockShape block in edited)
            totals[block.BlockIndex / DocxRandomAccessIndex.TextLengthGroupSize] += table.BlockTextLengthOf(block.BlockIndex) - block.OldTextLength;
        rebased.WithBlockStarts(old.BlockStarts?.WithLengthsChanged(edited.OrderBy(block => block.BlockIndex)
            .Select(block => (block.BlockIndex, block.NewBytes.LongLength - (block.OldEnd - block.OldStart))).ToList()));
        rebased.Save(_sidecarIndexPath);
    }

    /// <summary>
    /// The headings and saved page breaks with each edited block's own read again from its new XML (a heading may
    /// change text, or appear / go when its text does; a page break is "at the block's start" when no text is before it).
    /// </summary>
    private (WordDocumentHeading[] headings, WordDocumentPageAnchor[] pageAnchors) BlockFactsAfterEdits(DocxRandomAccessIndex old, List<EditedBlockShape> edited)
    {
        var editedBlocks = new HashSet<int>(edited.Select(e => e.BlockIndex));
        var headings = old.Headings.Where(h => !editedBlocks.Contains(h.BlockIndex)).ToList();
        var pageAnchors = old.PageAnchors.Where(p => !editedBlocks.Contains(p.BlockIndex)).ToList();
        foreach (EditedBlockShape block in edited)
        {
            DocxDocumentParts.DocxListLabeller labeller = _parts.CreateListLabeller();
            var scanner = new DocxBodyBlockScanner(labeller, _parts.Styles.HeadingLevelOf, _parts.Compatibility, _parts.HeaderFooterPartOf);
            scanner.SeedAtBodyLevel(0);
            scanner.Feed(block.NewBytes, block.NewBytes.Length);
            scanner.Finish();
            headings.AddRange(scanner.Headings.Where(h => h.BlockIndex == 0).Select(h => h with { BlockIndex = block.BlockIndex }));
            pageAnchors.AddRange(scanner.PageAnchors.Where(p => p.BlockIndex == 0).Select(p => p with { BlockIndex = block.BlockIndex }));
        }
        // Body order (a stable sort keeps several breaks of one block in their order); page numbers follow the order.
        WordDocumentPageAnchor[] ordered = pageAnchors.OrderBy(p => p.BlockIndex).Select((p, i) => p with { PageIndex = i + 1 }).ToArray();
        return (headings.OrderBy(h => h.BlockIndex).ToArray(), ordered);
    }
}
