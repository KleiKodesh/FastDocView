using System.Text;

namespace FastDocView.DocBinary;

/// <summary>
/// The compact index of a .doc's main text. It lists no block: the text is random-access through the piece table,
/// so it keeps one <see cref="WordIndexSpanAnchor"/> per ~128K characters (the first block starting past that CP,
/// the block before it, the list-numbering state there) and recovers a block's CP range, kind and list label by
/// rescanning its span with the same <see cref="DocBinaryBlockScanner"/> the index pass ran
/// (<see cref="DocBinaryCompactBlockTable"/>). What a reader needs without any scan stays: the headings (level +
/// text, blocks as Elias-Fano), the block of every note reference, text-length totals per 64 blocks (scroll weights).
/// Persisted as a sidecar for big documents (policy); the text itself is never copied.
/// </summary>
public sealed class DocBinaryBlockIndex
{
    private const string Magic = "KHDOCIDX";
    internal const int FormatVersion = 20;       // 20: the headings by the paragraph's own outline level; 19: an empty list paragraph that ends a section has no label; 18: a page break (0x0C not at a section's end) no longer ends its paragraph; 17: each section's page border (sprmSBrc* / sprmSPgbProp); 16: each section's vertical alignment (sprmSVjc) in the layout flags; 15: each section's header / footer story ids and page number format; 14: each section's page layout (paged view: paper height, columns, break type, header / footer distances, page number restart); 13: a note in a saved field result Word replaces is not numbered or listed; 12: ANLV fPrevSpace in labels, Word 2 right-to-left runs decoded in their ftcBi / lidBi code page; 11: Word 6/95 ANLD / OLST numbering labels and per-run code pages; 10: rows merged down (vertically merged cells); 9: list labels in every Word number format + raw symbol-font bullets; 8: gutter placement (right-to-left / at top) in section widths; 5: compact per-block tables; 6: no per-block tables — span anchors + list counter state, Elias-Fano lists; 7: section first blocks
    /// <summary>Characters between span anchors (256 KB of UTF-16 text): a random block rescans at most this much of the piece text.</summary>
    public const int AnchorSpanCharacters = 128 << 10;

    public long SourceFileLength { get; }
    public long SourceLastWriteTicksUtc { get; }
    public int MainTextCharacterCount { get; }
    public int BlockCount { get; }
    public WordIndexSpanAnchor[] Anchors { get; }
    /// <summary>Sum of the text lengths of blocks [64 i, 64 i + 64).</summary>
    public int[] TextLengthGroupTotals { get; }
    public WordDocumentHeading[] Headings { get; }
    /// <summary>The block of every note reference, in the order of <see cref="DocBinaryNoteReferences.References"/>.</summary>
    public int[] NoteReferenceBlocks { get; }
    /// <summary>The block every section starts in, in the order of <see cref="DocBinarySectionTable.ReadStartCps"/> - a reopen rescans no span for them.</summary>
    public int[] SectionFirstBlocks { get; }
    /// <summary>Outer table rows whose cells the next row continues (vertically merged): the row's block and a bit per cell (by its TC order).</summary>
    public int[] MergedRowBlocks { get; private init; } = [];
    public ulong[] MergedRowCells { get; private init; } = [];
    /// <summary>
    /// Each section's page layout, in the order of <see cref="SectionFirstBlocks"/> (unmerged, FirstBlockIndex unused; empty when the
    /// document has no PlcfSed): read from the Sepx records by the index pass (<see cref="DocBinarySectionTable.ReadLayouts"/>).
    /// </summary>
    public WordDocumentSection[] SectionLayouts { get; private init; } = [];

    /// <summary>The cells of row <paramref name="blockIndex"/> that the next row continues (bit i = cell i); 0 when none.</summary>
    public ulong CellsMergedBelow(int blockIndex)
    {
        int at = Array.BinarySearch(MergedRowBlocks, blockIndex);
        return at >= 0 ? MergedRowCells[at] : 0;
    }
    private readonly WordListCounterState.DeltaChain _listStates;

    private DocBinaryBlockIndex(long sourceFileLength, long sourceLastWriteTicksUtc, int mainTextCharacterCount, int blockCount,
                                WordIndexSpanAnchor[] anchors, int[] textLengthGroupTotals, WordDocumentHeading[] headings, int[] noteReferenceBlocks,
                                int[] sectionFirstBlocks)
    {
        SourceFileLength = sourceFileLength;
        SourceLastWriteTicksUtc = sourceLastWriteTicksUtc;
        MainTextCharacterCount = mainTextCharacterCount;
        BlockCount = blockCount;
        Anchors = anchors;
        TextLengthGroupTotals = textLengthGroupTotals;
        Headings = headings;
        NoteReferenceBlocks = noteReferenceBlocks;
        SectionFirstBlocks = sectionFirstBlocks;
        _listStates = new WordListCounterState.DeltaChain(anchors.Select(anchor => anchor.ListStateDelta).ToArray());
    }

    /// <summary>The list-numbering state at an anchor (what its span's scan starts counting from).</summary>
    public byte[] ListStateOf(int anchorIndex) => _listStates.StateAt(anchorIndex);

    public int AnchorIndexOf(int blockIndex) => WordIndexSpanAnchor.IndexOfBlock(Anchors, blockIndex);

    /// <summary>The average text length of the block's 64-block group — the scroll weight before its span is scanned.</summary>
    public int EstimatedTextLength(int blockIndex) => WordIndexTextLengthGroups.Average(TextLengthGroupTotals, BlockCount, blockIndex);

    /// <param name="lists">The document's list tables; <see cref="DocBinaryListDefinitions.Empty"/> when it has none.</param>
    /// <param name="noteReferenceCps">The CP of every note reference (body order), so each one's block is recorded.</param>
    /// <param name="sectionStartCps">The start CP of every section (<see cref="DocBinarySectionTable.ReadStartCps"/>), so each one's block is recorded.</param>
    /// <param name="sectionLayouts">Each section's page layout (<see cref="DocBinarySectionTable.ReadLayouts"/>), kept in the index.</param>
    public static DocBinaryBlockIndex Build(DocBinaryPieceTable pieces, DocBinaryParagraphHtmlRenderer renderer, DocBinaryStyleSheet styles,
                                            DocBinaryListDefinitions lists, IReadOnlyList<int> noteReferenceCps, IReadOnlyList<int> sectionStartCps,
                                            IReadOnlyList<WordDocumentSection> sectionLayouts, int mainTextCharacterCount, long sourceLength, long sourceLastWriteTicksUtc,
                                            IProgress<WordDocumentIndexProgress>? progress = null, CancellationToken cancellation = default)
        => new DocBinaryBlockIndexBuilder(pieces, renderer, styles, lists, noteReferenceCps, sectionStartCps, sectionLayouts, mainTextCharacterCount,
                                          sourceLength, sourceLastWriteTicksUtc, progress, cancellation).Complete();

    /// <summary>
    /// An index over the blocks a scan has found so far (<paramref name="scanner"/>, which may still be mid-text) or over every
    /// block once it finished: <paramref name="endCp"/> is where those blocks end. Notes and sections past it get no block yet.
    /// </summary>
    internal static DocBinaryBlockIndex FromScan(DocBinaryBlockScanner scanner, List<int> anchorBlocks, List<byte[]> anchorStates, int endCp,
                                                 IReadOnlyList<int> noteReferenceCps, IReadOnlyList<int> sectionStartCps, IReadOnlyList<WordDocumentSection> sectionLayouts,
                                                 long sourceLength, long sourceLastWriteTicksUtc, bool isComplete)
    {
        List<int> starts = scanner.BlockStartCps;
        int blockCount = starts.Count;
        int EndOf(int block) => block + 1 < blockCount ? starts[block + 1] : endCp;
        byte[][] deltas = WordListCounterState.Deltas(anchorStates);
        var anchors = new WordIndexSpanAnchor[anchorBlocks.Count];
        for (int i = 0; i < anchors.Length; i++)
        {
            int block = anchorBlocks[i];
            anchors[i] = new WordIndexSpanAnchor(block, starts[block], block > 0 ? starts[block - 1] : -1,
                                                 block > 0 ? scanner.BlockKinds[block - 1] : WordDocumentBlockKind.Other, deltas[i]);
        }
        var lengths = new int[blockCount];
        for (int i = 0; i < lengths.Length; i++) lengths[i] = EndOf(i) - starts[i];
        // complete: every reference / section lies in some block; partial: only those before endCp do (the prefix, both lists are in CP order)
        int KnownCount(IReadOnlyList<int> cps) { int n = 0; while (n < cps.Count && (isComplete || cps[n] < endCp)) n++; return n; }
        var noteBlocks = new int[KnownCount(noteReferenceCps)];
        for (int i = 0; i < noteBlocks.Length; i++) noteBlocks[i] = BlockAt(starts, noteReferenceCps[i]);
        // sections keep one entry each (the section table is read against them); one not reached yet starts after the known blocks
        var sectionBlocks = new int[sectionStartCps.Count];
        for (int i = 0; i < sectionBlocks.Length; i++)
            sectionBlocks[i] = isComplete || sectionStartCps[i] < endCp ? BlockAt(starts, Math.Min(sectionStartCps[i], endCp)) : blockCount;
        return new DocBinaryBlockIndex(sourceLength, sourceLastWriteTicksUtc, endCp, blockCount, anchors,
                                       WordIndexTextLengthGroups.Totals(lengths), scanner.Headings.ToArray(), noteBlocks, sectionBlocks)
        {
            MergedRowBlocks = scanner.MergedRowBlocks.ToArray(),
            MergedRowCells = scanner.MergedRowCells.ToArray(),
            SectionLayouts = sectionLayouts.ToArray(),
        };
    }

    /// <summary>The block containing a CP, among sorted block starts.</summary>
    internal static int BlockAt(IReadOnlyList<int> starts, int cp)
    {
        int low = 0, high = starts.Count - 1;
        while (low < high)
        {
            int middle = (low + high + 1) / 2;
            if (starts[middle] <= cp) low = middle; else high = middle - 1;
        }
        return low;
    }

    public bool MatchesSource(long fileLength, long lastWriteTicksUtc)
        => fileLength == SourceFileLength && lastWriteTicksUtc == SourceLastWriteTicksUtc;

    public bool MatchesSource(string documentPath)
    {
        var info = new FileInfo(documentPath);
        return info.Exists && MatchesSource(info.Length, info.LastWriteTimeUtc.Ticks);
    }

    /// <summary>Bytes per section of the serialised index — for size reports.</summary>
    public IReadOnlyList<(string section, long bytes)> SizeBreakdown()
    {
        var sizes = new List<(string, long)>();
        using var buffer = new MemoryStream();
        Write(buffer, sizes);
        return sizes;
    }

    public void Write(Stream destination) => Write(destination, null);

    private void Write(Stream destination, List<(string, long)>? sizes)
    {
        var writer = new BinaryWriter(destination, Encoding.UTF8, leaveOpen: true);
        long mark = destination.Position;
        void Section(string name) { writer.Flush(); sizes?.Add((name, destination.Position - mark)); mark = destination.Position; }
        writer.Write(Magic);
        writer.Write(FormatVersion);
        writer.Write(SourceFileLength);
        writer.Write(SourceLastWriteTicksUtc);
        writer.Write(MainTextCharacterCount);
        writer.Write(BlockCount);
        Section("header");
        WordIndexSpanAnchor.WriteAll(writer, Anchors);
        Section($"anchors ({Anchors.Length}, list state)");
        IndexBinaryArrays.WriteVarints(writer, TextLengthGroupTotals);
        Section("text-length groups");
        new EliasFanoSequence(Headings.Select(h => h.BlockIndex).ToArray()).Write(writer);
        foreach (WordDocumentHeading heading in Headings) writer.Write(WordIndexHeadingLevel.ToByte(heading));
        IndexBinaryArrays.WriteCompressedStrings(writer, Headings.Select(h => h.Text).ToArray());
        Section($"headings ({Headings.Length})");
        new EliasFanoSequence(NoteReferenceBlocks).Write(writer);
        Section($"note references ({NoteReferenceBlocks.Length})");
        new EliasFanoSequence(SectionFirstBlocks).Write(writer);
        Section($"section first blocks ({SectionFirstBlocks.Length})");
        IndexBinaryArrays.WriteDeltaVarints(writer, MergedRowBlocks);
        foreach (ulong cells in MergedRowCells) writer.Write(cells);
        Section($"rows merged down ({MergedRowBlocks.Length})");
        IndexBinaryArrays.WriteVarints(writer, SectionLayouts.SelectMany(SectionLayoutFields).ToArray());
        IndexBinaryArrays.WriteCompressedStrings(writer, SectionLayouts.Select(section => section.PageNumberFormat ?? "").ToArray());
        Section($"section layouts ({SectionLayouts.Length})");
        writer.Flush();
    }

    public static DocBinaryBlockIndex Read(Stream source)
    {
        var reader = new BinaryReader(source, Encoding.UTF8, leaveOpen: true);
        if (reader.ReadString() != Magic) throw new InvalidDataException("Not a .doc index.");
        if (reader.ReadInt32() != FormatVersion) throw new InvalidDataException(".doc index: unsupported version.");
        long length = reader.ReadInt64(), ticks = reader.ReadInt64();
        int mainText = reader.ReadInt32();
        int blockCount = reader.ReadInt32();
        if (blockCount < 0 || mainText < 0) throw new InvalidDataException(".doc index: negative count.");
        WordIndexSpanAnchor[] anchors = WordIndexSpanAnchor.ReadAll(reader, blockCount, mainText);
        int[] groupTotals = IndexBinaryArrays.ReadVarints(reader);
        WordIndexTextLengthGroups.Validate(groupTotals, blockCount);
        int[] headingBlocks = EliasFanoSequence.Read(reader).ToArray();
        var levels = new byte[headingBlocks.Length];
        for (int i = 0; i < levels.Length; i++) levels[i] = reader.ReadByte();
        string[] texts = IndexBinaryArrays.ReadCompressedStrings(reader);
        if (texts.Length != headingBlocks.Length || headingBlocks.Any(block => block >= blockCount)) throw new InvalidDataException(".doc index: headings do not match the blocks.");
        var headings = new WordDocumentHeading[headingBlocks.Length];
        for (int i = 0; i < headings.Length; i++) headings[i] = WordIndexHeadingLevel.Heading(headingBlocks[i], levels[i], texts[i]);
        int[] noteBlocks = EliasFanoSequence.Read(reader).ToArray();
        if (noteBlocks.Any(block => block >= Math.Max(1, blockCount))) throw new InvalidDataException(".doc index: note references do not match the blocks.");
        int[] sectionBlocks = EliasFanoSequence.Read(reader).ToArray();
        if (sectionBlocks.Any(block => block >= Math.Max(1, blockCount))) throw new InvalidDataException(".doc index: section starts do not match the blocks.");
        int[] mergedRowBlocks = IndexBinaryArrays.ReadDeltaVarintsInt32(reader);
        if (mergedRowBlocks.Any(block => (uint)block >= (uint)blockCount)) throw new InvalidDataException(".doc index: merged rows do not match the blocks.");
        var mergedRowCells = new ulong[mergedRowBlocks.Length];
        for (int i = 0; i < mergedRowCells.Length; i++) mergedRowCells[i] = reader.ReadUInt64();
        int[] layoutFields = IndexBinaryArrays.ReadVarints(reader);
        if (layoutFields.Length != sectionBlocks.Length * SectionLayoutFieldCount)
            throw new InvalidDataException(".doc index: section layouts do not match the sections.");
        string[] pageNumberFormats = IndexBinaryArrays.ReadCompressedStrings(reader);
        if (pageNumberFormats.Length != sectionBlocks.Length) throw new InvalidDataException(".doc index: page number formats do not match the sections.");
        var layouts = new WordDocumentSection[layoutFields.Length / SectionLayoutFieldCount];
        for (int i = 0; i < layouts.Length; i++)
            layouts[i] = SectionLayoutOf(layoutFields, i * SectionLayoutFieldCount) with { PageNumberFormat = pageNumberFormats[i].Length > 0 ? pageNumberFormats[i] : null };
        return new DocBinaryBlockIndex(length, ticks, mainText, blockCount, anchors, groupTotals, headings, noteBlocks, sectionBlocks)
        {
            MergedRowBlocks = mergedRowBlocks,
            MergedRowCells = mergedRowCells,
            SectionLayouts = layouts,
        };
    }

    // A section layout as small non-negative varints: each length + 1 (-1 = not known becomes 0), then the flags and the start, then
    // the six header / footer story ids (0 = none), the page border's flags (bit 0 from the page edge, bits 1-2 its display) and its
    // four sides (Docx.DocxRandomAccessIndex.BorderFields); the page number format names follow all layouts as strings ("" = decimal).
    private const int SectionLayoutFieldCount = 35;

    private static int[] SectionLayoutFields(WordDocumentSection section) =>
    [
        section.TextWidthTwips + 1, section.ColumnLeftTwips + 1, section.TopMarginTwips + 1, section.BottomMarginTwips + 1,
        section.PageWidthTwips + 1, section.PageHeightTwips + 1, section.ColumnCount, section.ColumnSpacingTwips + 1,
        section.HeaderDistanceTwips + 1, section.FooterDistanceTwips + 1, section.PageNumberStart + 1,
        (section.HasColumnSeparator ? 1 : 0) | (section.IsRightToLeft ? 2 : 0) | (section.HasTitlePage ? 4 : 0) | (section.IsColumnBalanceOff ? 8 : 0) | ((int)section.Start << 4)
            | ((int)section.VerticalAlignment << 8),
        section.Headers.HeaderDefault, section.Headers.HeaderFirst, section.Headers.HeaderEven, section.Headers.FooterDefault, section.Headers.FooterFirst, section.Headers.FooterEven,
        (section.PageBorders.IsFromPageEdge ? 1 : 0) | ((int)section.PageBorders.Display << 1),
        .. Docx.DocxRandomAccessIndex.BorderFields(section.PageBorders.Top), .. Docx.DocxRandomAccessIndex.BorderFields(section.PageBorders.Left),
        .. Docx.DocxRandomAccessIndex.BorderFields(section.PageBorders.Bottom), .. Docx.DocxRandomAccessIndex.BorderFields(section.PageBorders.Right),
    ];

    private static WordDocumentSection SectionLayoutOf(int[] fields, int at)
    {
        int flags = fields[at + 11];
        if (((flags >> 4) & 15) > (int)WordDocumentSectionStart.NextColumn || flags >> 10 != 0 || fields[at + 6] < 1) throw new InvalidDataException(".doc index: a section layout is out of range.");
        return new WordDocumentSection(0, fields[at] - 1, fields[at + 1] - 1, fields[at + 2] - 1, fields[at + 3] - 1, fields[at + 4] - 1, fields[at + 5] - 1,
                                       fields[at + 6], fields[at + 7] - 1, (flags & 1) != 0, (WordDocumentSectionStart)((flags >> 4) & 15), (flags & 2) != 0, (flags & 4) != 0,
                                       (flags & 8) != 0, fields[at + 8] - 1, fields[at + 9] - 1, fields[at + 10] - 1,
                                       Headers: new WordDocumentHeaderFooterSet(fields[at + 12], fields[at + 13], fields[at + 14], fields[at + 15], fields[at + 16], fields[at + 17]),
                                       VerticalAlignment: (WordDocumentVerticalAlignment)((flags >> 8) & 3),
                                       PageBorders: fields[at + 18] >> 3 != 0 || ((fields[at + 18] >> 1) & 3) == 3 ? throw new InvalidDataException(".doc index: a page border is out of range.")
                                           : new WordDocumentPageBorders(Docx.DocxRandomAccessIndex.BorderFrom(fields, at + 19), Docx.DocxRandomAccessIndex.BorderFrom(fields, at + 23),
                                                                         Docx.DocxRandomAccessIndex.BorderFrom(fields, at + 27), Docx.DocxRandomAccessIndex.BorderFrom(fields, at + 31),
                                                                         (fields[at + 18] & 1) != 0, (WordDocumentPageBorderDisplay)((fields[at + 18] >> 1) & 3)));
    }

    /// <summary>Saves the sidecar atomically with its record (<see cref="WordDocumentIndexCache.Save"/>); a failure leaves the old one or none - it is a cache.</summary>
    public void Save(string indexPath, string? documentPath = null) => WordDocumentIndexCache.Save(indexPath, Write, documentPath);

    public static DocBinaryBlockIndex? TryLoad(string indexPath, string documentPath)
    {
        if (!File.Exists(indexPath)) return null;
        try
        {
            using BinaryReader? reader = IndexBinaryArrays.TryOpenInMemory(indexPath);
            if (reader is null) return null;                  // gone, held or pending delete this instant: a cache miss
            DocBinaryBlockIndex index = Read(reader.BaseStream);
            return index.MatchesSource(documentPath) ? WordDocumentIndexCache.MarkUsed(indexPath, index) : null;
        }
        catch (Exception exception) when (exception is IOException or EndOfStreamException or InvalidDataException or OverflowException or ArgumentException or FormatException)
        {
            return null;
        }
    }
}
