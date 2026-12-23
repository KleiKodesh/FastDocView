namespace FastDocView.Docx;

/// <summary>The section records after a change that puts section breaks in, takes them out or changes them.</summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>For tests: how many other sections' ends were read to follow a changed section break.</summary>
    internal static int SectionsReadForTest;

    /// <summary>
    /// The sections of a splice: those ending in the new blocks (by new block), those after it whose record changed (by their block after
    /// the splice), and the header / footer parts the document now names.
    /// </summary>
    private sealed record SectionSplice(IReadOnlyList<DocxBlockRecordTree.SectionRecord> Inside, List<(int Block, DocxBlockRecordTree.SectionRecord Section)> After, string[] Parts)
    {
        public void ApplyTo(DocxRandomAccessIndex index)
        {
            foreach (var (block, section) in After) index.Records!.SetSection(block, section);
            if (Parts.Length != index.HeaderFooterParts.Length) index.WithHeaderFooterParts(Parts);
        }
    }

    /// <summary>Whether a section ends in blocks [<paramref name="first"/>, first + <paramref name="count"/>) as the index knows them.</summary>
    private bool HoldsSectionEnds(int first, int count) =>
        _index!.RecordsForEdit() is { } records && records.SectionsBefore(first + count) > records.SectionsBefore(first);

    /// <summary>
    /// The sections once blocks [<paramref name="first"/>, first + <paramref name="removed"/>) (bytes [<paramref name="start"/>,
    /// <paramref name="oldEnd"/>)) have become <paramref name="inserted"/>, already in the live body; the index is still the one before.
    /// A section takes its headers and, continuous or next column, its kind of start from the section before it, so the section before
    /// the splice is read, and the ones after it until one comes out as it was. Nothing is changed here. Null: a section after the
    /// splice is not where its record says.
    /// </summary>
    private SectionSplice? SectionsAfterSpliceLocked(DocxLiveBody live, int first, int removed, long start, long oldEnd, DocxPieceRun inserted)
    {
        if (_index!.RecordsForEdit() is not { } records) return null;
        int before = records.SectionsBefore(first), next = records.SectionsBefore(first + removed), sections = records.Total.Sections;
        string[] parts = _index.HeaderFooterParts;
        (WordDocumentSection Layout, bool IsLandscape)? section = null;
        if (before > 0)
        {
            var (block, record) = records.SectionByOrdinal(before - 1);
            if (SectionEndLocked(live, _blocks.BlockStartOffset(block), _blocks.BlockEndOffset(block), null, parts).LastSection is not { } read) return null;
            section = (record.Layout, read.IsLandscape);
        }
        DocxBodyBlockScanner scanner = ScanRunAlone(inserted, start, section, parts);
        int added = scanner.BlockStartOffsets.Count;
        long byteDelta = inserted.Length - (oldEnd - start);
        var inside = scanner.SectionLastBlocks.Select((last, i) => new DocxBlockRecordTree.SectionRecord(Math.Min(last, added - 1), 0, scanner.SectionLayouts[i],
            scanner.SectionFootnoteRules[i], scanner.SectionEndnoteRules[i])).ToArray();
        var after = new List<(int, DocxBlockRecordTree.SectionRecord)>();
        for (; next < sections; next++)
        {
            section = scanner.LastSection;
            parts = scanner.HeaderFooterParts.ToArray();
            var (block, old) = records.SectionByOrdinal(next);
            scanner = SectionEndLocked(live, _blocks.BlockStartOffset(block) + byteDelta, _blocks.BlockEndOffset(block) + byteDelta, section, parts);
            if (scanner.SectionLayouts.Count != 1) return null;
            if (scanner.SectionLayouts[0] == old.Layout with { FirstBlockIndex = 0 }) break;
            after.Add((block + added - removed, old with { Layout = scanner.SectionLayouts[0] }));
        }
        return new SectionSplice(inside, after, scanner.HeaderFooterParts.ToArray());
    }

    private DocxBodyBlockScanner SectionEndLocked(DocxLiveBody live, long start, long end, (WordDocumentSection Layout, bool IsLandscape)? before, IReadOnlyList<string> parts)
    {
        SectionsReadForTest++;
        return ScanRunAlone(live.Slice(start, end), start, before, parts);
    }

    private DocxBodyBlockScanner ScanRunAlone(DocxPieceRun run, long from, (WordDocumentSection Layout, bool IsLandscape)? before, IReadOnlyList<string> parts)
    {
        var scanner = new DocxBodyBlockScanner(_parts.CreateListLabeller(), _parts.Styles.HeadingLevelOf, _parts.Compatibility, _parts.HeaderFooterPartOf);
        scanner.SeedAtBodyLevel(from);
        scanner.SeedSectionBefore(before, parts);
        run.ForEachChunk((chunk, count) => { scanner.Feed(chunk, count); return true; });
        scanner.Finish();
        return scanner;
    }
}
