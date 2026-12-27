using System.Text;
using SeekableDeflate;
using FastDocView.Docx;

namespace FastDocView.Odt;

/// <summary>
/// The compact index of one OpenDocument text. It lists no block: it holds where content.xml sits in the zip and its
/// deflate checkpoints (a .fodt has neither - offsets are file offsets), the root open tag and the captured style
/// sections, the list styles that labelled a paragraph (a reopen never reads styles.xml, so the rescan counts from
/// these), and one <see cref="WordIndexSpanAnchor"/> per ~256 KB of body: that block's index and offset, the block
/// before it, and the scanner's frames + list-numbering state there (as a delta). A block's byte range, kind, text
/// length, list level / label / layout are recovered by rescanning its span with the same
/// <see cref="OdtBodyBlockScanner"/> the index pass ran (<see cref="OdtCompactBlockTable"/>). Index-time lists a
/// reader needs without a scan stay: headings, note references, sections, bookmarks,
/// text-length totals per 64 blocks.
/// </summary>
public sealed class OdtRandomAccessIndex
{
    private const string Magic = "KHODTIDX";
    internal const int FormatVersion = 35;    // 35: 34 with 33; 34: a section says when its columns are the page style's own, the blocks a text:section begins or ends after; 33: list, heading and note start values within 16 bits, as LibreOffice reads them; 32: an index's title (text:index-title) holds blocks; 31: style:page-usage mirrored of the default page layout; 30: sections carry the page border (fo:border*, fo:margin to its outer edge; the text inside fo:padding); 29: sections carry their header / footer story ids (master page header, header-left, header-first, footer ...) and the page number format (style:num-format); 28: sections with their whole page layout (page size, columns, start, direction, header / footer distances, page number restart; text:section columns) and the saved page starts (text:soft-page-break), style sections keep the pagination properties and style:master-page-name; 27: note blocks (each note-holding block's byte range, kind, list values and field state: a notes page reads no span); 26: missing page-layout values take Word's defaults (Letter, 1 in margins); 25: a missing fo:margin-top / -bottom is LibreOffice's 2 cm; 24: section top / bottom margins (+1, 0 = unknown); 23: style sections keep style:tab-stops; 22: field states carry the heading (outline) counters, the outline style is kept with the list styles; 21: scan states carry the field values (OdtFieldState), bookmarks also list sequence ref-names and note ids, style sections keep date / time data styles; 20: list levels keep a bullet style:font-name resolved through the font-face declarations; 19: HasUnreadableRest (a body cut short or malformed); 18: style sections keep loext:writing-mode on cells; 17: style sections keep the Asian / complex languages and the script / rfc tags (list numbers in the paragraph language); 16: style sections keep table row heights (style:row-height / min-row-height); 15: list levels mark a recoded symbol bullet (Latin label script); 14: list levels keep picture bullets, symbol-font bullets and the label text style; 13: style sections keep fo:hyphenate, fo:language / fo:country and style:drop-cap; 12: loext:margin-gutter no longer added twice to section widths; 11: section column lefts (+1, 0 = unknown); 10: connected shapes (OdtConnectedShapeTable); 9: graphic properties whole, every named drawing style (hatch, opacity, marker, stroke-dash, fill-image) kept; 5: compact per-block tables; 6: no per-block tables - span anchors + scan state, used list styles, one window store, Elias-Fano lists; 7: graphic styles kept (frame wrap / position); 8: text box / shape graphic properties and draw:gradient kept
    /// <summary>Body bytes between span anchors: a random block rescans at most this much on top of the inflate from its checkpoint.</summary>
    public const long AnchorSpanBytes = 256 << 10;

    public long SourceFileLength { get; }
    public long SourceLastWriteTicksUtc { get; }
    public bool IsFlat { get; }
    public ZipEntryLocation? ContentEntry { get; }           // null for .fodt
    public IReadOnlyList<DeflateCheckpoint> Checkpoints { get; }
    public string RootOpenTag { get; }
    public string[] StyleSections { get; }
    /// <summary>The list styles that labelled a paragraph during the index pass, by name - what a span rescan counts labels from.</summary>
    public IReadOnlyDictionary<string, OdtListStyle> UsedListStyles { get; }
    public int BlockCount { get; }
    /// <summary>Where the last block ends (the last span's rescan stops there).</summary>
    public long LastBlockEndOffset { get; }
    public WordIndexSpanAnchor[] Anchors { get; }
    public int[] TextLengthGroupTotals { get; }
    public WordDocumentHeading[] Headings { get; }
    public OdtNoteReference[] NoteReferences { get; }        // body order
    /// <summary>The section starts as the index pass found them (OdtBodyBlockScanner.SectionStarts, see OdtPageSetup).</summary>
    public WordDocumentSection[] SectionStarts { get; init; } = [];
    /// <summary>The page starts LibreOffice saved (text:soft-page-break), body order (OdtBodyBlockScanner.PageAnchors).</summary>
    public WordDocumentPageAnchor[] PageAnchors { get; init; } = [];
    /// <summary>The blocks a text:section opens or closes after (OdtBodyBlockScanner.SectionEdges).</summary>
    public int[] SectionEdges { get; init; } = [];
    /// <summary>Bookmarks and reference marks (name -> block), see OdtBodyBlockScanner.BookmarkNames.</summary>
    public WordDocumentBookmarkTable Bookmarks { get; init; } = WordDocumentBookmarkTable.Empty;
    /// <summary>The body broke off after the last block (cut short, or a mismatched end tag): the reader shows one "could not be read" block after it.</summary>
    public bool HasUnreadableRest { get; init; }

    /// <summary>The default page layout is mirrored (<see cref="OdtPageSetup.IsDefaultMirrored"/>).</summary>
    public bool HasMirrorMargins { get; init; }
    /// <summary>The blocks holding notes, with what a span rescan would find for them (a notes page renders them without one).</summary>
    internal OdtNoteBlockTable NoteBlocks { get; init; } = OdtNoteBlockTable.Empty;
    /// <summary>The blocks holding shapes with an id (OdtBodyBlockScanner.ConnectedShapeBlocks) - only while <see cref="ConnectedShapes"/> is still to be recorded; not stored.</summary>
    internal int[] ConnectedShapeBlocks { get; init; } = [];
    /// <summary>The shapes connectors may be glued to, by id; null until recorded from <see cref="ConnectedShapeBlocks"/> (OdtWindowedDocument, before the index is saved).</summary>
    public OdtConnectedShapeTable? ConnectedShapes { get; internal set; }
    private readonly WordListCounterState.DeltaChain _scanStates;

    public OdtRandomAccessIndex(long sourceFileLength, long sourceLastWriteTicksUtc, bool isFlat, ZipEntryLocation? contentEntry,
                                IReadOnlyList<DeflateCheckpoint> checkpoints, string rootOpenTag, string[] styleSections,
                                IReadOnlyDictionary<string, OdtListStyle> usedListStyles, int blockCount, long lastBlockEndOffset,
                                WordIndexSpanAnchor[] anchors, int[] textLengthGroupTotals,
                                WordDocumentHeading[] headings, OdtNoteReference[] noteReferences)
    {
        SourceFileLength = sourceFileLength;
        SourceLastWriteTicksUtc = sourceLastWriteTicksUtc;
        IsFlat = isFlat;
        ContentEntry = contentEntry;
        Checkpoints = checkpoints;
        RootOpenTag = rootOpenTag;
        StyleSections = styleSections;
        UsedListStyles = usedListStyles;
        BlockCount = blockCount;
        LastBlockEndOffset = lastBlockEndOffset;
        Anchors = anchors;
        TextLengthGroupTotals = textLengthGroupTotals;
        Headings = headings;
        NoteReferences = noteReferences;
        _scanStates = new WordListCounterState.DeltaChain(anchors.Select(anchor => anchor.ListStateDelta).ToArray(), OdtBodyBlockScanner.ApplyScanStateDelta);
    }

    /// <summary>The scanner state (frames + numbering) at an anchor: what its span's rescan starts from.</summary>
    public byte[] ScanStateOf(int anchorIndex) => _scanStates.StateAt(anchorIndex);

    public int AnchorIndexOf(int blockIndex) => WordIndexSpanAnchor.IndexOfBlock(Anchors, blockIndex);

    /// <summary>The average text length of the block's 64-block group - the scroll weight before its span is scanned.</summary>
    public int EstimatedTextLength(int blockIndex) => WordIndexTextLengthGroups.Average(TextLengthGroupTotals, BlockCount, blockIndex);

    /// <summary>The note references inside blocks [first, last] - a slice of the body-ordered array.</summary>
    public ReadOnlySpan<OdtNoteReference> NoteReferencesInBlocks(int firstBlockIndex, int lastBlockIndex)
    {
        int start = LowerBound(firstBlockIndex), end = LowerBound(lastBlockIndex + 1);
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
        writer.Write(SourceFileLength);
        writer.Write(SourceLastWriteTicksUtc);
        writer.Write(IsFlat);
        writer.Write(ContentEntry is not null);
        if (ContentEntry is not null) DocxRandomAccessIndex.WriteEntry(writer, ContentEntry);
        writer.Write(BlockCount);
        writer.Write(LastBlockEndOffset);
        Section("header");
        DeflateCheckpointTable.Write(writer, Checkpoints);
        Section($"checkpoints + windows ({Checkpoints.Count})");
        IndexBinaryArrays.WriteCompressedString(writer, RootOpenTag);
        IndexBinaryArrays.WriteCompressedStrings(writer, StyleSections);
        Section("root tag + style sections");
        string[] styleNames = UsedListStyles.Keys.OrderBy(name => name, StringComparer.Ordinal).ToArray();
        IndexBinaryArrays.WriteCompressedStrings(writer, styleNames);
        using (var raw = new MemoryStream())
        {
            using (var styleWriter = new BinaryWriter(raw, Encoding.UTF8, leaveOpen: true))
                foreach (string name in styleNames) UsedListStyles[name].Write(styleWriter);
            WordIndexDeflatedBlob.Write(writer, raw.ToArray());
        }
        Section($"list styles ({styleNames.Length})");
        WordIndexSpanAnchor.WriteAll(writer, Anchors);
        Section($"anchors ({Anchors.Length}, scan state)");
        IndexBinaryArrays.WriteVarints(writer, TextLengthGroupTotals);
        Section("text-length groups");
        new EliasFanoSequence(Headings.Select(h => h.BlockIndex).ToArray()).Write(writer);
        foreach (WordDocumentHeading heading in Headings) writer.Write((byte)heading.Level);
        IndexBinaryArrays.WriteCompressedStrings(writer, Headings.Select(h => h.Text).ToArray());
        Section($"headings ({Headings.Length})");
        // note references: blocks as Elias-Fano; kind + number as varints (numbers delta-coded per kind); labels deflated. The bodies' byte
        // ranges are not stored: nothing reads them (a note is rendered inside its block), so a loaded index reports -1 for them.
        new EliasFanoSequence(NoteReferences.Select(r => r.BlockIndex).ToArray()).Write(writer);
        var noteBytes = new List<byte>(NoteReferences.Length * 3);
        var previousNumber = new int[2];
        foreach (OdtNoteReference note in NoteReferences)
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
        WriteSections(writer, SectionStarts);
        Section($"sections ({SectionStarts.Length})");
        IndexBinaryArrays.WriteDeltaVarints(writer, PageAnchors.Select(anchor => anchor.BlockIndex).ToArray());
        IndexBinaryArrays.WriteDeltaVarints(writer, PageAnchors.Select(anchor => anchor.PageIndex).ToArray());
        IndexBinaryArrays.WriteVarints(writer, PageAnchors.Select(anchor => anchor.IsAtBlockStart ? 1 : 0).ToArray());
        Section($"page anchors ({PageAnchors.Length})");
        IndexBinaryArrays.WriteDeltaVarints(writer, SectionEdges);
        Section($"section edges ({SectionEdges.Length})");
        IndexBinaryArrays.WriteCompressedStrings(writer, Bookmarks.Names);
        new EliasFanoSequence(Bookmarks.Blocks).Write(writer);
        Section($"bookmarks ({Bookmarks.Names.Length})");
        (ConnectedShapes ?? throw new InvalidOperationException("OpenDocument index: connected shapes not recorded yet.")).Write(writer);
        Section($"connected shapes ({ConnectedShapes.Count})");
        writer.Write(HasUnreadableRest);
        writer.Write(HasMirrorMargins);
        writer.Flush();
    }

    public static OdtRandomAccessIndex Read(Stream source)
    {
        var reader = new BinaryReader(source, Encoding.UTF8, leaveOpen: true);
        if (reader.ReadString() != Magic) throw new InvalidDataException("Not an OpenDocument index.");
        if (reader.ReadInt32() != FormatVersion) throw new InvalidDataException("OpenDocument index: unsupported version.");
        long sourceLength = reader.ReadInt64();
        long sourceTicks = reader.ReadInt64();
        bool isFlat = reader.ReadBoolean();
        ZipEntryLocation? entry = reader.ReadBoolean() ? DocxRandomAccessIndex.ReadEntry(reader) : null;
        int blockCount = reader.ReadInt32();
        long lastBlockEnd = reader.ReadInt64();
        if (blockCount < 0 || lastBlockEnd < 0) throw new InvalidDataException("OpenDocument index: negative count.");
        List<DeflateCheckpoint> checkpoints = DeflateCheckpointTable.Read(reader);
        string rootOpenTag = IndexBinaryArrays.ReadCompressedString(reader);
        string[] styleSections = IndexBinaryArrays.ReadCompressedStrings(reader);
        string[] styleNames = IndexBinaryArrays.ReadCompressedStrings(reader);
        var usedListStyles = new Dictionary<string, OdtListStyle>(StringComparer.Ordinal);
        using (var styleReader = new BinaryReader(new MemoryStream(WordIndexDeflatedBlob.Read(reader)), Encoding.UTF8))
            foreach (string name in styleNames) usedListStyles[name] = OdtListStyle.Read(styleReader);
        WordIndexSpanAnchor[] anchors = WordIndexSpanAnchor.ReadAll(reader, blockCount, lastBlockEnd);
        int[] groupTotals = IndexBinaryArrays.ReadVarints(reader);
        WordIndexTextLengthGroups.Validate(groupTotals, blockCount);
        int[] headingBlocks = EliasFanoSequence.Read(reader).ToArray();
        var levels = new byte[headingBlocks.Length];
        for (int i = 0; i < levels.Length; i++) levels[i] = reader.ReadByte();
        string[] headingTexts = IndexBinaryArrays.ReadCompressedStrings(reader);
        if (headingTexts.Length != headingBlocks.Length || headingBlocks.Any(block => block >= blockCount)) throw new InvalidDataException("OpenDocument index: headings do not match the blocks.");
        var headings = new WordDocumentHeading[headingBlocks.Length];
        for (int i = 0; i < headings.Length; i++) headings[i] = new WordDocumentHeading(headingBlocks[i], levels[i], headingTexts[i]);
        int[] noteBlocks = EliasFanoSequence.Read(reader).ToArray();
        int noteByteCount = reader.ReadInt32();
        if (noteByteCount < 0 || noteByteCount > reader.BaseStream.Length - reader.BaseStream.Position) throw new InvalidDataException("OpenDocument index: note references damaged.");
        byte[] noteBytes = reader.ReadBytes(noteByteCount);
        if (noteBytes.Length != noteByteCount) throw new EndOfStreamException("OpenDocument index: note references truncated.");
        string[] noteLabels = IndexBinaryArrays.ReadCompressedStrings(reader);
        if (noteLabels.Length != noteBlocks.Length || noteBlocks.Any(block => block >= blockCount)) throw new InvalidDataException("OpenDocument index: note references do not match the blocks.");
        var notes = new OdtNoteReference[noteBlocks.Length];
        {
            int position = 0;
            var previousNumber = new int[2];
            for (int i = 0; i < notes.Length; i++)
            {
                if (position >= noteBytes.Length) throw new EndOfStreamException("OpenDocument index: note references truncated.");
                int kind = noteBytes[position++];
                if (kind > 1) throw new InvalidDataException("OpenDocument index: bad note kind.");
                previousNumber[kind] += WordListCounterState.Unzigzag(IndexBinaryArrays.ReadVarint(noteBytes, ref position));
                notes[i] = new OdtNoteReference(noteBlocks[i], (WordDocumentNoteKind)kind, previousNumber[kind], noteLabels[i], -1, -1);
            }
        }
        OdtNoteBlockTable noteBlockTable = OdtNoteBlockTable.Read(reader, blockCount, lastBlockEnd);
        WordDocumentSection[] sectionStarts = ReadSections(reader, blockCount);
        int[] anchorBlocks = IndexBinaryArrays.ReadDeltaVarintsInt32(reader);
        int[] anchorPages = IndexBinaryArrays.ReadDeltaVarintsInt32(reader);
        int[] anchorAtStart = IndexBinaryArrays.ReadVarints(reader);
        if (anchorPages.Length != anchorBlocks.Length || anchorAtStart.Length != anchorBlocks.Length || anchorBlocks.Any(block => (uint)block >= (uint)Math.Max(1, blockCount)))
            throw new InvalidDataException("OpenDocument index: page anchors do not match the blocks.");
        var pageAnchors = new WordDocumentPageAnchor[anchorBlocks.Length];
        for (int i = 0; i < pageAnchors.Length; i++) pageAnchors[i] = new WordDocumentPageAnchor(anchorBlocks[i], anchorAtStart[i] != 0, anchorPages[i]);
        int[] sectionEdges = IndexBinaryArrays.ReadDeltaVarintsInt32(reader);
        if (sectionEdges.Any(edge => (uint)edge >= 2u * (uint)blockCount)) throw new InvalidDataException("OpenDocument index: section edges do not match the blocks.");
        string[] bookmarkNames = IndexBinaryArrays.ReadCompressedStrings(reader);
        int[] bookmarkBlocks = EliasFanoSequence.Read(reader).ToArray();
        if (bookmarkBlocks.Length != bookmarkNames.Length || bookmarkBlocks.Any(block => block < 0 || block >= Math.Max(1, blockCount)))
            throw new InvalidDataException("OpenDocument index: bookmark table does not match the blocks.");
        OdtConnectedShapeTable connectedShapes = OdtConnectedShapeTable.Read(reader);
        bool hasUnreadableRest = reader.ReadBoolean();
        bool hasMirrorMargins = reader.ReadBoolean();
        return new OdtRandomAccessIndex(sourceLength, sourceTicks, isFlat, entry, checkpoints, rootOpenTag, styleSections, usedListStyles,
                                        blockCount, lastBlockEnd, anchors, groupTotals, headings, notes)
        {
            SectionStarts = sectionStarts,
            PageAnchors = pageAnchors,
            SectionEdges = sectionEdges,
            Bookmarks = new WordDocumentBookmarkTable(bookmarkNames, bookmarkBlocks),
            ConnectedShapes = connectedShapes,
            HasUnreadableRest = hasUnreadableRest,
            HasMirrorMargins = hasMirrorMargins,
            NoteBlocks = noteBlockTable,
        };
    }

    /// <summary>
    /// The sections, one varint column per field: first blocks delta-coded, the text width, then the fields that may be -1 (not
    /// known) stored + 1 (<see cref="SectionFieldsPlusOne"/>), the column count, the flags (separator, right to left, title page,
    /// no balance) and the start.
    /// </summary>
    private static void WriteSections(BinaryWriter writer, WordDocumentSection[] sections)
    {
        int[] Column(Func<WordDocumentSection, int> value) => sections.Select(value).ToArray();
        IndexBinaryArrays.WriteDeltaVarints(writer, Column(section => section.FirstBlockIndex));
        IndexBinaryArrays.WriteVarints(writer, Column(section => section.TextWidthTwips));
        foreach (Func<WordDocumentSection, int> field in SectionFieldsPlusOne) IndexBinaryArrays.WriteVarints(writer, Column(section => field(section) + 1));
        IndexBinaryArrays.WriteVarints(writer, Column(section => section.ColumnCount));
        IndexBinaryArrays.WriteVarints(writer, Column(section => (section.HasColumnSeparator ? 1 : 0) | (section.IsRightToLeft ? 2 : 0) | (section.HasTitlePage ? 4 : 0) | (section.IsColumnBalanceOff ? 8 : 0) | (section.AreColumnsOfPage ? 16 : 0)));
        IndexBinaryArrays.WriteVarints(writer, Column(section => (int)section.Start));
        foreach (Func<WordDocumentHeaderFooterSet, int> story in SectionStories) IndexBinaryArrays.WriteVarints(writer, Column(section => story(section.Headers)));
        foreach (WordDocumentSection section in sections) writer.Write(section.PageNumberFormat ?? "");     // never "" itself: "" = decimal (null)
        // the page border: from the page edge, then its four sides (DocxRandomAccessIndex.BorderFields), a column each
        int[][] borders = sections.Select(section => PageBorderFields(section.PageBorders)).ToArray();
        for (int field = 0; field < PageBorderFieldCount; field++) IndexBinaryArrays.WriteVarints(writer, borders.Select(values => values[field]).ToArray());
    }

    private const int PageBorderFieldCount = 17;

    private static int[] PageBorderFields(WordDocumentPageBorders borders) =>
    [
        borders.IsFromPageEdge ? 1 : 0,
        .. Docx.DocxRandomAccessIndex.BorderFields(borders.Top), .. Docx.DocxRandomAccessIndex.BorderFields(borders.Left),
        .. Docx.DocxRandomAccessIndex.BorderFields(borders.Bottom), .. Docx.DocxRandomAccessIndex.BorderFields(borders.Right),
    ];

    /// <summary>The header / footer story ids of a section (0 = none), in order.</summary>
    private static readonly Func<WordDocumentHeaderFooterSet, int>[] SectionStories =
    [
        set => set.HeaderDefault, set => set.HeaderFirst, set => set.HeaderEven, set => set.FooterDefault, set => set.FooterFirst, set => set.FooterEven,
    ];

    /// <summary>The fields stored + 1 (-1 = not known), in order.</summary>
    private static readonly Func<WordDocumentSection, int>[] SectionFieldsPlusOne =
    [
        section => section.ColumnLeftTwips, section => section.TopMarginTwips, section => section.BottomMarginTwips, section => section.PageWidthTwips,
        section => section.PageHeightTwips, section => section.ColumnSpacingTwips, section => section.HeaderDistanceTwips, section => section.FooterDistanceTwips,
        section => section.PageNumberStart,
    ];

    private static WordDocumentSection[] ReadSections(BinaryReader reader, int blockCount)
    {
        int[] firstBlocks = IndexBinaryArrays.ReadDeltaVarintsInt32(reader);
        int[] widths = IndexBinaryArrays.ReadVarints(reader);
        int[][] plusOne = SectionFieldsPlusOne.Select(_ => IndexBinaryArrays.ReadVarints(reader)).ToArray();
        int[] columnCounts = IndexBinaryArrays.ReadVarints(reader);
        int[] flags = IndexBinaryArrays.ReadVarints(reader);
        int[] starts = IndexBinaryArrays.ReadVarints(reader);
        int[][] stories = SectionStories.Select(_ => IndexBinaryArrays.ReadVarints(reader)).ToArray();
        int count = firstBlocks.Length;
        if (stories.Any(column => column.Length != count)) throw new InvalidDataException("OpenDocument index: section stories do not match the sections.");
        string?[] numberFormats = new string?[count];
        for (int i = 0; i < count; i++) numberFormats[i] = reader.ReadString() is { Length: > 0 } format ? format : null;
        int[][] borderColumns = Enumerable.Range(0, PageBorderFieldCount).Select(_ => IndexBinaryArrays.ReadVarints(reader)).ToArray();
        if (borderColumns.Any(column => column.Length != count) || borderColumns[0].Any(edge => (uint)edge > 1))
            throw new InvalidDataException("OpenDocument index: page borders do not match the sections.");
        var borders = new WordDocumentPageBorders[count];
        for (int i = 0; i < count; i++)
        {
            int[] values = borderColumns.Select(column => column[i]).ToArray();
            borders[i] = new WordDocumentPageBorders(Docx.DocxRandomAccessIndex.BorderFrom(values, 1), Docx.DocxRandomAccessIndex.BorderFrom(values, 5),
                                                     Docx.DocxRandomAccessIndex.BorderFrom(values, 9), Docx.DocxRandomAccessIndex.BorderFrom(values, 13), values[0] == 1);
            if (!borders[i].IsShown) borders[i] = default;
        }
        if (widths.Length != count || plusOne.Any(column => column.Length != count) || columnCounts.Length != count || flags.Length != count || starts.Length != count
            || firstBlocks.Any(block => (uint)block >= (uint)Math.Max(1, blockCount)) || starts.Any(start => start > (int)WordDocumentSectionStart.NextColumn))
            throw new InvalidDataException("OpenDocument index: section table does not match the blocks.");
        var sections = new WordDocumentSection[count];
        for (int i = 0; i < count; i++)
            sections[i] = new WordDocumentSection(firstBlocks[i], widths[i], plusOne[0][i] - 1, plusOne[1][i] - 1, plusOne[2][i] - 1, plusOne[3][i] - 1, plusOne[4][i] - 1,
                Math.Max(1, columnCounts[i]), plusOne[5][i] - 1, (flags[i] & 1) != 0, (WordDocumentSectionStart)starts[i], (flags[i] & 2) != 0, (flags[i] & 4) != 0,
                (flags[i] & 8) != 0, plusOne[6][i] - 1, plusOne[7][i] - 1, plusOne[8][i] - 1, numberFormats[i],
                new WordDocumentHeaderFooterSet(stories[0][i], stories[1][i], stories[2][i], stories[3][i], stories[4][i], stories[5][i]),
                PageBorders: borders[i], AreColumnsOfPage: (flags[i] & 16) != 0);
        return sections;
    }

    // -- sidecar file helpers -----------------------------------------------------------

    /// <summary>Saves the sidecar atomically with its record (<see cref="WordDocumentIndexCache.Save"/>); a failure leaves the old one or none - it is a cache.</summary>
    public void Save(string indexPath, string? documentPath = null) => WordDocumentIndexCache.Save(indexPath, Write, documentPath);

    public static OdtRandomAccessIndex? TryLoad(string indexPath, string documentPath)
    {
        if (!File.Exists(indexPath)) return null;
        try
        {
            using BinaryReader? reader = IndexBinaryArrays.TryOpenInMemory(indexPath);
            if (reader is null) return null;                  // gone, held or pending delete this instant: a cache miss
            OdtRandomAccessIndex index = Read(reader.BaseStream);
            return index.MatchesSource(documentPath) ? WordDocumentIndexCache.MarkUsed(indexPath, index) : null;
        }
        catch (Exception exception) when (exception is IOException or InvalidDataException or EndOfStreamException or OverflowException or ArgumentException or FormatException)
        {
            return null;
        }
    }
}
