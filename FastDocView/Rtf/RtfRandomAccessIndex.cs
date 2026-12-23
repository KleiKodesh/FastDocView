using System.Text;

namespace FastDocView.Rtf;

/// <summary>A note referenced in a block: kind, number among the auto-numbered notes of its kind (0 = custom mark), label.</summary>
public readonly record struct RtfNoteReference(int BlockIndex, WordDocumentNoteKind Kind, int Number, string Label);

/// <summary>
/// The compact index of one RTF file. RTF is plain bytes, so a block is a byte range of the file itself - no
/// checkpoints - and the index lists no block: it keeps the header tables rendering needs and one
/// <see cref="WordIndexSpanAnchor"/> per ~256 KB of file (that block's index and offset, the block before it, the
/// parser's group-state snapshot there and the list-numbering state as a delta). A block's byte range, kind, text
/// length, start snapshot and list label are recovered by rescanning its span with the same block rules the index
/// pass ran (<see cref="RtfRandomAccessIndexBuilder.ScanSpan"/>, served by <see cref="RtfCompactBlockTable"/>).
/// Index-time lists a reader needs without a scan stay: headings, note references, sections, bookmarks, text-length
/// totals per 64 blocks.
/// </summary>
public sealed class RtfRandomAccessIndex
{
    private const string Magic = "KHRTFIDX";
    internal const int FormatVersion = 36;    // 36: neighbours of one style with \contextualspace; 35: {\*\ftnsep} kept as a story (RtfHeaderFooterKind.FootnoteSeparator); 34: \htmautsp (paragraph spacing: the larger) after \margmirror; 33: page borders (\pgbrdr*, \pgbrdropt) in the section layouts, page border targets in the snapshot; 32: \vertal* section vertical alignment in the layout flags; 31: \margmirror (mirrored margins) after the header / footer table; 30: header / footer stories (each {\header*} / {\footer*} group's byte range + parser snapshot, six story ids per section, \facingp), page number format in the section layouts; 29: section layouts for the paged view (page height, columns, \nocolbal, break type, direction, title page, header / footer distance, page number restart) and \widowctrl in the header tables; snapshot: paragraph keep / widow flags, \trkeep / \trhdr; 28: East Asian font (\dbch\af in the snapshot, \stshfdbch in the header tables); 27: note blocks (each note-holding block's byte range, kind, label, field state and parser snapshot: a notes page reads no span); 26: section top / bottom margins (+1, 0 = unknown); 25: each open group's starting tab stops in the snapshot; 24: \deftab in the header tables, tab stops in the snapshot; 23: notes inside a field code (an EQ ruby's base) are indexed; 22: border groups (paragraphs joined to the next), cell text direction, border spacing / shadow / between (snapshot); 21: counted list labels stored beside {\listtext}; 20: list style links (\liststyleid), whole levels in list overrides; 19: note labels by section (\sftn* \saftn*), document restart words; 18: {\mmathPr} math settings in the header tables; 17: row height (\trrh) in the snapshot; 16: row definitions carry merges, vertical alignment, cell + row borders (snapshot), rows merged down; 15: list level character formatting, Word 6 levels; 14: list picture bullets; 13: list level fonts; 12: drop caps, hyphenation, language (group state + header); 11: gutter placement (rtlgutter, gutterprl) in section widths; 10: group state carries borders, shading, underline colour, emphasis; 9: section column lefts; 8: XE / TA entries;     // 7: anchor heads hold the open fields + field counters (RtfFieldTracker)
     // 4: compact block tables; 5: no per-block tables - span anchors + parser snapshot + list state, Elias-Fano lists; 6: row indent + alignment in the snapshot
    /// <summary>File bytes between span anchors: a random block rescans at most this much.</summary>
    public const long AnchorSpanBytes = 256 << 10;

    public long SourceFileLength { get; }
    public long SourceLastWriteTicksUtc { get; }
    public RtfDocumentTables Tables { get; }
    public bool IsRightToLeft { get; }
    public int BlockCount { get; }
    /// <summary>Where the last block ends (the last span's rescan stops there).</summary>
    public long LastBlockEndOffset { get; }
    public WordIndexSpanAnchor[] Anchors { get; }
    public int[] TextLengthGroupTotals { get; }
    public WordDocumentHeading[] Headings { get; }
    public RtfNoteReference[] NoteReferences { get; }         // body order
    /// <summary>Per section: its last block (inclusive) and its page text width in twips.</summary>
    public int[] SectionLastBlocks { get; init; } = [];
    public int[] SectionTextWidths { get; init; } = [];
    public int[] SectionColumnLefts { get; init; } = [];
    /// <summary>Per section: the top / bottom margin + 1 (twips; 0 = not known).</summary>
    public int[] SectionTopMargins { get; init; } = [];
    public int[] SectionBottomMargins { get; init; } = [];

    /// <summary>
    /// Per section, <see cref="SectionLayoutStride"/> values: page width + 1, page height + 1, column count, column spacing + 1, flags (the
    /// <see cref="WordDocumentSectionStart"/> in the low 3 bits, then <see cref="SectionColumnLineFlag"/>, <see cref="SectionRightToLeftFlag"/>,
    /// <see cref="SectionTitlePageFlag"/>, <see cref="SectionColumnBalanceOffFlag"/>), header distance + 1, footer distance + 1, restarted page number + 1 (0 = not known / continues),
    /// page number format (<see cref="PageNumberFormats"/> index; 0 = decimal), the page border (from the page edge, then its top, left,
    /// bottom and right as <see cref="Docx.DocxRandomAccessIndex.BorderFields"/>).
    /// </summary>
    public int[] SectionLayouts { get; init; } = [];
    public const int SectionLayoutStride = 26;   // + page border: from the page edge (1 / 0), then four sides of DocxRandomAccessIndex.BorderFields

    /// <summary>The section page number formats (\pgndec, \pgnucrm, \pgnlcrm, \pgnucltr, \pgnlcltr) as ST_NumberFormat names; 0 (decimal) is stored as null.</summary>
    public static readonly string?[] PageNumberFormats = [null, "upperRoman", "lowerRoman", "upperLetter", "lowerLetter"];

    /// <summary>The header / footer stories and each section's ids (<see cref="IWordDocumentWithHeadersFooters"/>).</summary>
    internal RtfHeaderFooterTable HeadersFooters { get; init; } = RtfHeaderFooterTable.Empty;

    /// <summary>\margmirror: even pages swap the left and right margins (<see cref="IWordDocumentWithPageSides"/>).</summary>
    internal bool HasMirrorMargins { get; init; }

    /// <summary>\htmautsp: two paragraphs the larger of their spacings apart (<see cref="IWordDocumentWithParagraphSpacing"/>).</summary>
    internal bool UsesLargerParagraphSpacing { get; init; }
    public const int SectionColumnLineFlag = 1 << 3, SectionRightToLeftFlag = 1 << 4, SectionTitlePageFlag = 1 << 5, SectionColumnBalanceOffFlag = 1 << 6;
    /// <summary>The section's vertical alignment (<see cref="WordDocumentVerticalAlignment"/>) in flags bits 7-8.</summary>
    public const int SectionVerticalAlignmentShift = 7;

    /// <summary>The sections as the paged view reads them: widths, margins and the stored layouts (adjacent ones merged by <see cref="WordDocumentPageSetup.FromSectionEnds(IReadOnlyList{int}, IReadOnlyList{WordDocumentSection})"/>).</summary>
    public IReadOnlyList<WordDocumentSection> Sections()
    {
        var layouts = new WordDocumentSection[SectionLastBlocks.Length];
        for (int i = 0; i < layouts.Length; i++)
        {
            int at = i * SectionLayoutStride, flags = SectionLayouts[at + 4];
            layouts[i] = new WordDocumentSection(0, SectionTextWidths[i], SectionColumnLefts[i], SectionTopMargins[i] - 1, SectionBottomMargins[i] - 1,
                PageWidthTwips: SectionLayouts[at] - 1, PageHeightTwips: SectionLayouts[at + 1] - 1, ColumnCount: SectionLayouts[at + 2],
                ColumnSpacingTwips: SectionLayouts[at + 3] - 1, HasColumnSeparator: (flags & SectionColumnLineFlag) != 0,
                Start: (WordDocumentSectionStart)(flags & 7), IsRightToLeft: (flags & SectionRightToLeftFlag) != 0, HasTitlePage: (flags & SectionTitlePageFlag) != 0,
                IsColumnBalanceOff: (flags & SectionColumnBalanceOffFlag) != 0,
                HeaderDistanceTwips: SectionLayouts[at + 5] - 1, FooterDistanceTwips: SectionLayouts[at + 6] - 1, PageNumberStart: SectionLayouts[at + 7] - 1,
                PageNumberFormat: PageNumberFormats[SectionLayouts[at + 8]], Headers: HeadersFooters.SectionSet(i),
                VerticalAlignment: (WordDocumentVerticalAlignment)((flags >> SectionVerticalAlignmentShift) & 3),
                PageBorders: PageBordersAt(SectionLayouts, at + 9));
        }
        return WordDocumentPageSetup.FromSectionEnds(SectionLastBlocks, layouts);
    }

    private static WordDocumentPageBorders PageBordersAt(int[] layouts, int at)
    {
        if ((uint)layouts[at] > 1) throw new InvalidDataException("RTF index: bad page border.");
        var borders = new WordDocumentPageBorders(Docx.DocxRandomAccessIndex.BorderFrom(layouts, at + 1), Docx.DocxRandomAccessIndex.BorderFrom(layouts, at + 5),
                                                  Docx.DocxRandomAccessIndex.BorderFrom(layouts, at + 9), Docx.DocxRandomAccessIndex.BorderFrom(layouts, at + 13),
                                                  layouts[at] == 1);
        return borders.IsShown ? borders : default;
    }
    /// <summary>Bookmarks ({\*\bkmkstart name}) and the block each marks.</summary>
    public WordDocumentBookmarkTable Bookmarks { get; init; } = WordDocumentBookmarkTable.Empty;

    /// <summary>XE / TA field codes with their blocks ("block U+0001 code"): an INDEX / TOA saved without a result is built from them.</summary>
    public string[] IndexEntries { get; init; } = [];

    /// <summary>
    /// Outer table rows whose cells the next row continues (\clvmgf / \clvmrg): the row's block and a bit per cell (by its
    /// \cellx order). A row is one block, so a cell merged down is drawn as cells without the line between them; which cell
    /// goes on below needs the next row, so it is found at index time.
    /// </summary>
    public int[] MergedRowBlocks { get; init; } = [];
    public ulong[] MergedRowCells { get; init; } = [];

    /// <summary>The cells of row <paramref name="blockIndex"/> that the next row continues (bit i = cell i); 0 when none.</summary>
    public ulong CellsMergedBelow(int blockIndex)
    {
        int at = Array.BinarySearch(MergedRowBlocks, blockIndex);
        return at >= 0 ? MergedRowCells[at] : 0;
    }

    /// <summary>
    /// Paragraph blocks in one border group with the next block (the same borders, spacing, shadow and indents: Word boxes them
    /// together, LibreOffice frmtool.cxx SwBorderAttrs::JoinWithCmp :2566-2582 the same way). A paragraph is one block, so whether
    /// the next one continues the box is found at index time; sorted.
    /// </summary>
    public int[] BorderJoinedBlocks { get; init; } = [];

    /// <summary>Block <paramref name="blockIndex"/> and the block after it are one border group.</summary>
    /// <summary>
    /// Blocks whose last paragraph has the style of the next block's first one, where one of the two has \contextualspace ("the same style":
    /// <see cref="Html.WordParagraphFormatting.DropSameStyleSpace"/>), or that share a border group and both have a space there
    /// (<see cref="Html.WordParagraphFormatting.KeepLargerSpaceInBox"/>); for each the last paragraph's space after * 8, + 4 when a section on a new page starts between them, + 2 for one style, + 1 when it has \contextualspace.
    /// A row's last paragraph is its last cell's; over a continuous section's edge there is no "same style".
    /// </summary>
    public int[] SameStyleBlocks { get; init; } = [];
    public int[] SameStyleSpaces { get; init; } = [];

    /// <summary>What stands between a block in <see cref="SameStyleBlocks"/> and the next one; null for another block.</summary>
    internal RtfSpaceToNext? SpaceToNext(int blockIndex)
        => blockIndex >= 0 && Array.BinarySearch(SameStyleBlocks, blockIndex) is >= 0 and int at
            ? new(SameStyleSpaces[at] >> 3, (SameStyleSpaces[at] & 2) != 0, (SameStyleSpaces[at] & 1) != 0, (SameStyleSpaces[at] & 4) != 0) : null;

    public bool IsBorderJoinedToNext(int blockIndex) => blockIndex >= 0 && Array.BinarySearch(BorderJoinedBlocks, blockIndex) >= 0;
    /// <summary>The blocks holding notes, with what a span rescan would find for them (a notes page renders them without one).</summary>
    internal RtfNoteBlockTable NoteBlocks { get; init; } = RtfNoteBlockTable.Empty;
    private readonly WordListCounterState.DeltaChain _scanStates;

    public RtfRandomAccessIndex(long sourceFileLength, long sourceLastWriteTicksUtc, RtfDocumentTables tables, bool isRightToLeft,
                                int blockCount, long lastBlockEndOffset, WordIndexSpanAnchor[] anchors, int[] textLengthGroupTotals,
                                WordDocumentHeading[] headings, RtfNoteReference[] noteReferences)
    {
        SourceFileLength = sourceFileLength;
        SourceLastWriteTicksUtc = sourceLastWriteTicksUtc;
        Tables = tables;
        IsRightToLeft = isRightToLeft;
        BlockCount = blockCount;
        LastBlockEndOffset = lastBlockEndOffset;
        Anchors = anchors;
        TextLengthGroupTotals = textLengthGroupTotals;
        Headings = headings;
        NoteReferences = noteReferences;
        _scanStates = new WordListCounterState.DeltaChain(anchors.Select(anchor => anchor.ListStateDelta).ToArray(), WordIndexScanState.Apply);
    }

    /// <summary>The scan state (parser snapshot + list numbering) at an anchor: what its span's rescan starts from.</summary>
    public byte[] ScanStateOf(int anchorIndex) => _scanStates.StateAt(anchorIndex);

    public int AnchorIndexOf(int blockIndex) => WordIndexSpanAnchor.IndexOfBlock(Anchors, blockIndex);

    /// <summary>The average text length of the block's 64-block group - the scroll weight before its span is scanned.</summary>
    public int EstimatedTextLength(int blockIndex) => WordIndexTextLengthGroups.Average(TextLengthGroupTotals, BlockCount, blockIndex);

    public ReadOnlySpan<RtfNoteReference> NoteReferencesInBlock(int blockIndex)
    {
        int start = LowerBound(blockIndex), end = LowerBound(blockIndex + 1);
        return NoteReferences.AsSpan(start, end - start);
    }

    private int LowerBound(int blockIndex)
    {
        int low = 0, high = NoteReferences.Length;
        while (low < high)
        {
            int middle = (low + high) / 2;
            if (NoteReferences[middle].BlockIndex < blockIndex) low = middle + 1; else high = middle;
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

    // -- serialisation ------------------------------------------------------------------

    /// <summary>Bytes per section of the serialised index - for size reports.</summary>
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
        writer.Write(RtfGroupState.Size);                     // the anchors' snapshots are raw RtfGroupState bytes
        writer.Write(SourceFileLength);
        writer.Write(SourceLastWriteTicksUtc);
        writer.Write(IsRightToLeft);
        writer.Write(BlockCount);
        writer.Write(LastBlockEndOffset);
        Section("header");
        Tables.Write(writer);
        Section("header tables (fonts, colours, styles, lists)");
        WordIndexSpanAnchor.WriteAll(writer, Anchors);
        Section($"anchors ({Anchors.Length}, parser snapshot + list state)");
        IndexBinaryArrays.WriteVarints(writer, TextLengthGroupTotals);
        Section("text-length groups");
        new EliasFanoSequence(Headings.Select(h => h.BlockIndex).ToArray()).Write(writer);
        foreach (WordDocumentHeading heading in Headings) writer.Write((byte)heading.Level);
        IndexBinaryArrays.WriteCompressedStrings(writer, Headings.Select(h => h.Text).ToArray());
        Section($"headings ({Headings.Length})");
        new EliasFanoSequence(NoteReferences.Select(r => r.BlockIndex).ToArray()).Write(writer);
        var noteBytes = new List<byte>(NoteReferences.Length * 3);
        var previousNumber = new int[2];
        foreach (RtfNoteReference note in NoteReferences)
        {
            int kind = (int)note.Kind;
            noteBytes.Add((byte)kind);
            IndexBinaryArrays.AppendVarint(noteBytes, WordListCounterState.Zigzag(note.Number - previousNumber[kind]));
            previousNumber[kind] = note.Number;
        }
        writer.Write(noteBytes.Count);
        writer.Write(noteBytes.ToArray());
        IndexBinaryArrays.WriteCompressedStrings(writer, NoteReferences.Select(r => r.Label).ToArray());
        Section($"note references ({NoteReferences.Length})");
        NoteBlocks.Write(writer);
        Section($"note blocks ({NoteBlocks.Blocks.Length})");
        IndexBinaryArrays.WriteDeltaVarints(writer, SectionLastBlocks);
        IndexBinaryArrays.WriteVarints(writer, SectionTextWidths);
        IndexBinaryArrays.WriteVarints(writer, SectionColumnLefts);
        IndexBinaryArrays.WriteVarints(writer, SectionTopMargins);
        IndexBinaryArrays.WriteVarints(writer, SectionBottomMargins);
        IndexBinaryArrays.WriteVarints(writer, SectionLayouts);
        Section($"sections ({SectionLastBlocks.Length})");
        HeadersFooters.Write(writer);
        writer.Write(HasMirrorMargins);
        writer.Write(UsesLargerParagraphSpacing);
        Section($"headers / footers ({HeadersFooters.Count})");
        IndexBinaryArrays.WriteCompressedStrings(writer, Bookmarks.Names);
        new EliasFanoSequence(Bookmarks.Blocks).Write(writer);
        Section($"bookmarks ({Bookmarks.Names.Length})");
        IndexBinaryArrays.WriteCompressedStrings(writer, IndexEntries);
        IndexBinaryArrays.WriteDeltaVarints(writer, MergedRowBlocks);
        foreach (ulong cells in MergedRowCells) writer.Write(cells);
        Section($"rows merged down ({MergedRowBlocks.Length})");
        IndexBinaryArrays.WriteDeltaVarints(writer, BorderJoinedBlocks);
        Section($"border groups ({BorderJoinedBlocks.Length})");
        IndexBinaryArrays.WriteDeltaVarints(writer, SameStyleBlocks);
        IndexBinaryArrays.WriteVarints(writer, SameStyleSpaces);
        Section($"same style ({SameStyleBlocks.Length})");
        writer.Flush();
    }

    public static RtfRandomAccessIndex Read(Stream source)
    {
        var reader = new BinaryReader(source, Encoding.UTF8, leaveOpen: true);
        if (reader.ReadString() != Magic) throw new InvalidDataException("Not an RTF index.");
        if (reader.ReadInt32() != FormatVersion) throw new InvalidDataException("RTF index: unsupported version.");
        if (reader.ReadInt32() != RtfGroupState.Size) throw new InvalidDataException("RTF index: group-state layout changed.");
        long sourceLength = reader.ReadInt64();
        long sourceTicks = reader.ReadInt64();
        bool isRightToLeft = reader.ReadBoolean();
        int blockCount = reader.ReadInt32();
        long lastBlockEnd = reader.ReadInt64();
        if (blockCount < 0 || lastBlockEnd < 0) throw new InvalidDataException("RTF index: negative count.");
        RtfDocumentTables tables = RtfDocumentTables.Read(reader);
        WordIndexSpanAnchor[] anchors = WordIndexSpanAnchor.ReadAll(reader, blockCount, lastBlockEnd);
        int[] groupTotals = IndexBinaryArrays.ReadVarints(reader);
        WordIndexTextLengthGroups.Validate(groupTotals, blockCount);
        int[] headingBlocks = EliasFanoSequence.Read(reader).ToArray();
        var levels = new byte[headingBlocks.Length];
        for (int i = 0; i < levels.Length; i++) levels[i] = reader.ReadByte();
        string[] headingTexts = IndexBinaryArrays.ReadCompressedStrings(reader);
        if (headingTexts.Length != headingBlocks.Length || headingBlocks.Any(block => block >= blockCount)) throw new InvalidDataException("RTF index: headings do not match the blocks.");
        var headings = new WordDocumentHeading[headingBlocks.Length];
        for (int i = 0; i < headings.Length; i++) headings[i] = new WordDocumentHeading(headingBlocks[i], levels[i], headingTexts[i]);
        int[] noteBlocks = EliasFanoSequence.Read(reader).ToArray();
        int noteByteCount = reader.ReadInt32();
        if (noteByteCount < 0 || noteByteCount > reader.BaseStream.Length - reader.BaseStream.Position) throw new InvalidDataException("RTF index: note references damaged.");
        byte[] noteBytes = reader.ReadBytes(noteByteCount);
        if (noteBytes.Length != noteByteCount) throw new EndOfStreamException("RTF index: note references truncated.");
        string[] noteLabels = IndexBinaryArrays.ReadCompressedStrings(reader);
        if (noteLabels.Length != noteBlocks.Length || noteBlocks.Any(block => block >= Math.Max(1, blockCount))) throw new InvalidDataException("RTF index: note references do not match the blocks.");
        var notes = new RtfNoteReference[noteBlocks.Length];
        {
            int position = 0;
            var previousNumber = new int[2];
            for (int i = 0; i < notes.Length; i++)
            {
                if (position >= noteBytes.Length) throw new EndOfStreamException("RTF index: note references truncated.");
                int kind = noteBytes[position++];
                if (kind > 1) throw new InvalidDataException("RTF index: bad note kind.");
                previousNumber[kind] += WordListCounterState.Unzigzag(IndexBinaryArrays.ReadVarint(noteBytes, ref position));
                notes[i] = new RtfNoteReference(noteBlocks[i], (WordDocumentNoteKind)kind, previousNumber[kind], noteLabels[i]);
            }
        }
        RtfNoteBlockTable noteBlockTable = RtfNoteBlockTable.Read(reader, blockCount, lastBlockEnd);
        int[] sectionLastBlocks = IndexBinaryArrays.ReadDeltaVarintsInt32(reader);
        int[] sectionTextWidths = IndexBinaryArrays.ReadVarints(reader);
        int[] sectionColumnLefts = IndexBinaryArrays.ReadVarints(reader);
        int[] sectionTopMargins = IndexBinaryArrays.ReadVarints(reader);
        int[] sectionBottomMargins = IndexBinaryArrays.ReadVarints(reader);
        int[] sectionLayouts = IndexBinaryArrays.ReadVarints(reader);
        if (sectionLastBlocks.Length != sectionTextWidths.Length || sectionColumnLefts.Length != sectionTextWidths.Length
            || sectionTopMargins.Length != sectionTextWidths.Length || sectionBottomMargins.Length != sectionTextWidths.Length
            || sectionLayouts.Length != sectionTextWidths.Length * SectionLayoutStride || sectionLayouts.Where((value, i) => i % SectionLayoutStride == 4).Any(flags => (flags & 7) > (int)WordDocumentSectionStart.NextColumn)
            || sectionLayouts.Where((value, i) => i % SectionLayoutStride == 8).Any(format => (uint)format >= (uint)PageNumberFormats.Length) || sectionLastBlocks.Any(block => (uint)block >= (uint)blockCount))
            throw new InvalidDataException("RTF index: section table does not match the blocks.");
        for (int at = 9; at < sectionLayouts.Length; at += SectionLayoutStride) _ = PageBordersAt(sectionLayouts, at);   // throws on a bad page border
        RtfHeaderFooterTable headersFooters = RtfHeaderFooterTable.Read(reader, sourceLength, sectionLastBlocks.Length);
        bool hasMirrorMargins = reader.ReadBoolean();
        bool usesLargerParagraphSpacing = reader.ReadBoolean();
        string[] bookmarkNames = IndexBinaryArrays.ReadCompressedStrings(reader);
        int[] bookmarkBlocks = EliasFanoSequence.Read(reader).ToArray();
        if (bookmarkBlocks.Length != bookmarkNames.Length || bookmarkBlocks.Any(block => block < 0 || block >= Math.Max(1, blockCount)))
            throw new InvalidDataException("RTF index: bookmark table does not match the blocks.");
        string[] indexEntries = IndexBinaryArrays.ReadCompressedStrings(reader);
        int[] mergedRowBlocks = IndexBinaryArrays.ReadDeltaVarintsInt32(reader);
        if (mergedRowBlocks.Any(block => (uint)block >= (uint)blockCount)) throw new InvalidDataException("RTF index: merged rows do not match the blocks.");
        var mergedRowCells = new ulong[mergedRowBlocks.Length];
        for (int i = 0; i < mergedRowCells.Length; i++) mergedRowCells[i] = reader.ReadUInt64();
        int[] borderJoinedBlocks = IndexBinaryArrays.ReadDeltaVarintsInt32(reader);
        if (borderJoinedBlocks.Any(block => (uint)block >= (uint)blockCount)) throw new InvalidDataException("RTF index: border groups do not match the blocks.");
        int[] sameStyleBlocks = IndexBinaryArrays.ReadDeltaVarintsInt32(reader), sameStyleSpaces = IndexBinaryArrays.ReadVarints(reader);
        if (sameStyleBlocks.Length != sameStyleSpaces.Length || sameStyleBlocks.Any(block => (uint)block >= (uint)blockCount)) throw new InvalidDataException("RTF index: paragraphs of one style do not match the blocks.");
        return new RtfRandomAccessIndex(sourceLength, sourceTicks, tables, isRightToLeft, blockCount, lastBlockEnd, anchors, groupTotals, headings, notes)
        {
            SectionLastBlocks = sectionLastBlocks,
            SectionTextWidths = sectionTextWidths,
            SectionColumnLefts = sectionColumnLefts,
            SectionTopMargins = sectionTopMargins,
            SectionBottomMargins = sectionBottomMargins,
            SectionLayouts = sectionLayouts,
            Bookmarks = new WordDocumentBookmarkTable(bookmarkNames, bookmarkBlocks),
            IndexEntries = indexEntries,
            MergedRowBlocks = mergedRowBlocks,
            MergedRowCells = mergedRowCells,
            BorderJoinedBlocks = borderJoinedBlocks,
            SameStyleBlocks = sameStyleBlocks,
            SameStyleSpaces = sameStyleSpaces,
            NoteBlocks = noteBlockTable,
            HeadersFooters = headersFooters,
            HasMirrorMargins = hasMirrorMargins,
            UsesLargerParagraphSpacing = usesLargerParagraphSpacing,
        };
    }

    /// <summary>Saves the sidecar atomically with its record (<see cref="WordDocumentIndexCache.Save"/>); a failure leaves the old one or none - it is a cache.</summary>
    public void Save(string indexPath, string? documentPath = null) => WordDocumentIndexCache.Save(indexPath, Write, documentPath);

    public static RtfRandomAccessIndex? TryLoad(string indexPath, string documentPath)
    {
        if (!File.Exists(indexPath)) return null;
        try
        {
            using BinaryReader? reader = IndexBinaryArrays.TryOpenInMemory(indexPath);
            if (reader is null) return null;                  // gone, held or pending delete this instant: a cache miss
            RtfRandomAccessIndex index = Read(reader.BaseStream);
            return index.MatchesSource(documentPath) ? WordDocumentIndexCache.MarkUsed(indexPath, index) : null;
        }
        catch (Exception exception) when (exception is not OutOfMemoryException)
        {
            return null;                                     // a corrupt sidecar is only a cache miss
        }
    }
}

/// <summary>A block's last paragraph as the next block's first one sees it (<see cref="RtfRandomAccessIndex.SpaceToNext"/>).</summary>
internal readonly record struct RtfSpaceToNext(int SpaceAfter, bool IsSameStyle, bool IsContextual, bool StartsPage);
