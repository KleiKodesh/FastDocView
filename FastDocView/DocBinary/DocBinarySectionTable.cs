namespace FastDocView.DocBinary;

/// <summary>
/// The page layout of each section of a .doc ([MS-DOC] 2.8.26 PlcfSed: (n + 1) CPs then n
/// 12-byte Sed records; Sed.fcSepx points into the WordDocument stream at a Sepx: a 2-byte cb, then
/// a grpprl of section sprms): the text width from sprmSXaPage (0xB01F), sprmSDxaLeft (0xB021),
/// sprmSDxaRight (0xB022), sprmSDzaGutter (0xB025), and the rest of the page layout (<see cref="LayoutOf"/>).
/// A section without a Sepx (fcSepx 0xFFFFFFFF), or without one of the sprms, takes the Sep defaults - xaPage 12240,
/// dxaLeft / dxaRight 1800, gutter 0 (Apache POI SEPAbstractType constructor; the RTF 1.5 spec \paperw / \margl / \margr
/// defaults agree). Read once by the index pass from the table stream: one small record per section, never the text.
/// </summary>
internal static class DocBinarySectionTable
{
    public const int DefaultPageWidthTwips = 12240;
    public const int DefaultMarginTwips = 1800;
    public static readonly int DefaultTextWidthTwips = WordDocumentPageSetup.TextWidth(DefaultPageWidthTwips, DefaultMarginTwips, DefaultMarginTwips, 0);

    /// <summary>Sep dyaTop / dyaBottom default: 1 in (Apache POI SEPAbstractType constructor; RTF 1.5 \margt / \margb defaults).</summary>
    public const int DefaultVerticalMarginTwips = 1440;
    /// <summary>sprmSDyaTop / sprmSDyaBottom (LibreOffice sprmids.hxx SDyaTop 0x9023, SDyaBottom 0x9024; signed, a negative value
    /// is an exact margin the header may not push - the distance is its absolute value, ww8par6.cxx:632 / 650 GetPageULData).</summary>
    private const ushort SprmSDyaTop = 0x9023, SprmSDyaBottom = 0x9024;
    private const ushort SprmSXaPage = 0xB01F, SprmSDxaLeft = 0xB021, SprmSDxaRight = 0xB022, SprmSDzaGutter = 0xB025;
    /// <summary>sprmSFRTLGutter: the gutter is on the right (LibreOffice sprmids.hxx:589 SFRTLGutter 0x322A, one byte).</summary>
    private const ushort SprmSFRightToLeftGutter = 0x322A;
    private const int SedSize = 12;
    private const int Word2SedSize = 6;        // Word 1/2: fn + fcSepx (ww8scan.cxx WW8PLCFx_SEPX: nStruct 6 for eVersion <= eWW2)

    /// <summary>The start CP of every section (PlcfSed's sorted CPs, clamped to 0) - the index pass records each one's block.</summary>
    public static int[] ReadStartCps(Stream tableStream, (uint offset, uint length) plcfSed, bool isWord2 = false)
        => TryReadPlc(tableStream, plcfSed, isWord2 ? Word2SedSize : SedSize, out byte[] plc, out int count, out _)
            ? Enumerable.Range(0, count).Select(i => Math.Max(0, BitConverter.ToInt32(plc, i * 4))).ToArray()
            : [];

    /// <summary>Word 6/95: each section's OLST (sprmSOlstAnm, translated to 0xD202), by the section's start CP; null where none.</summary>
    public static Func<int, byte[]?> ReadWord6Outlines(Stream wordDocument, Stream tableStream, (uint offset, uint length) plcfSed, DocBinaryWord6Sprms word6Sprms)
    {
        int sedSize = word6Sprms is { IsWord2: true } ? Word2SedSize : SedSize;
        if (!TryReadPlc(tableStream, plcfSed, sedSize, out byte[] plc, out int count, out int sedsAt)) return _ => null;
        var starts = new int[count];
        var outlines = new byte[]?[count];
        for (int i = 0; i < count; i++)
        {
            starts[i] = Math.Max(0, BitConverter.ToInt32(plc, i * 4));
            if (ReadSepx(wordDocument, BitConverter.ToUInt32(plc, sedsAt + i * sedSize + 2), word6Sprms) is not { } grpprl) continue;
            foreach ((ushort opcode, int at, int length) in DocBinaryPropertyModifiers.Sprms(grpprl, 0, grpprl.Length))
                if (opcode == 0xD202 && length >= DocBinaryWord6Numbering.OlstLength) outlines[i] = grpprl.AsSpan(at, length).ToArray();
        }
        return cp =>
        {
            int section = -1;
            for (int i = 0; i < starts.Length && starts[i] <= cp; i++) section = i;
            return section >= 0 ? outlines[section] : null;
        };
    }

    /// <summary>
    /// Each section's page layout, in PlcfSed order, unmerged (FirstBlockIndex 0: <see cref="Sections"/> pairs them with
    /// <see cref="DocBinaryBlockIndex.SectionFirstBlocks"/>). Read once, at the index pass; the index keeps them.
    /// </summary>
    /// <param name="documentProperties">The Dop, for iGutterPos (gutter at the top - <see cref="IsGutterAtTop"/>).</param>
    /// <param name="headers">The header document's stories: each section's <see cref="WordDocumentSection.Headers"/>, the previous
    /// sections' inherited (<see cref="DocBinaryHeaderStories.Resolve"/>); null: none.</param>
    public static WordDocumentSection[] ReadLayouts(Stream wordDocument, Stream tableStream, (uint offset, uint length) plcfSed,
                                                    (uint offset, uint length) documentProperties = default, DocBinaryWord6Sprms? word6Sprms = null,
                                                    DocBinaryHeaderStories? headers = null)
    {
        bool isGutterAtTop = IsGutterAtTop(tableStream, documentProperties);
        int sedSize = word6Sprms is { IsWord2: true } ? Word2SedSize : SedSize;
        if (!TryReadPlc(tableStream, plcfSed, sedSize, out byte[] plc, out int count, out int sedsAt)) return [];
        var layouts = new WordDocumentSection[count];
        var headerBits = new byte[count];
        for (int i = 0; i < count; i++)
            layouts[i] = LayoutOf(wordDocument, BitConverter.ToUInt32(plc, sedsAt + i * sedSize + 2), isGutterAtTop, word6Sprms, isFirstSection: i == 0, out headerBits[i]);
        if (headers is not null)
        {
            WordDocumentHeaderFooterSet[] sets = headers.Resolve(count, headerBits);
            for (int i = 0; i < count; i++) layouts[i] = layouts[i] with { Headers = sets[i] };
        }
        return layouts;
    }

    /// <summary>The section of a document without a PlcfSed: the Sep defaults.</summary>
    public static WordDocumentSection DefaultLayout { get; } = new(0, DefaultTextWidthTwips, -1, DefaultVerticalMarginTwips, DefaultVerticalMarginTwips,
                                                                   DefaultPageWidthTwips, DefaultPageHeightTwips, Start: WordDocumentSectionStart.NextPage,
                                                                   HeaderDistanceTwips: DefaultHeaderDistanceTwips, FooterDistanceTwips: DefaultHeaderDistanceTwips);

    /// <summary>
    /// The document's sections: each layout (<see cref="ReadLayouts"/>) at the block it starts in; adjacent ones merge
    /// (<see cref="WordDocumentPageSetup.FromSectionStarts"/>: only a continuous section of the same layout).
    /// </summary>
    /// <param name="firstBlocks">The block each section starts in, in the order of <see cref="ReadStartCps"/> (from the index).</param>
    /// <param name="footnoteRules">Each section's footnote rule (<see cref="ReadNoteNumbering"/>, same PlcfSed order), or null:
    /// sections whose rules differ are not merged.</param>
    public static IReadOnlyList<WordDocumentSection> Sections(IReadOnlyList<int> firstBlocks, IReadOnlyList<WordDocumentSection> layouts,
                                                              IReadOnlyList<WordDocumentNoteNumberRule>? footnoteRules = null)
    {
        if (layouts.Count == 0) return [DefaultLayout];
        if (firstBlocks.Count != layouts.Count) throw new InvalidDataException(".doc index: the section count does not match the document.");
        return WordDocumentPageSetup.FromSectionStarts(layouts.Select((layout, i) => layout.At(firstBlocks[i])),
                                                       footnoteRules?.Count == layouts.Count ? footnoteRules : null);
    }

    /// <summary>
    /// Every section boundary CP of PlcfSed, sorted (each section's start and the last one's end): a 0x0C just before one is a
    /// section mark, any other 0x0C a page break ([MS-DOC] 2.8.26 PlcfSed; LibreOffice ww8par.cxx:4094-4108 tells the two apart
    /// the same way: a section starting or ending right after the 0x0C).
    /// </summary>
    public static int[] ReadBoundaryCps(Stream tableStream, (uint offset, uint length) plcfSed, bool isWord2 = false)
        => TryReadPlc(tableStream, plcfSed, isWord2 ? Word2SedSize : SedSize, out byte[] plc, out int count, out _)
            ? Enumerable.Range(0, count + 1).Select(i => BitConverter.ToInt32(plc, i * 4)).Where((cp, i) => i < count || cp >= BitConverter.ToInt32(plc, (count - 1) * 4)).ToArray()
            : [];

    // Note numbering sprms (LibreOffice sw/source/filter/ww8/sprmids.hxx:606-611): sprmSRncFtn 0x303C, sprmSRncEdn 0x303E (one
    // byte: 0 continuous, 1 each section, 2 each page), sprmSNFtn 0x503F, sprmSNEdn 0x5041 (start, 2 bytes), sprmSNfcFtnRef 0x5040,
    // sprmSNfcEdnRef 0x5042 (MSONFC, 2 bytes). LibreOffice ignores them (ww8par6.cxx: SRncFtn has no handler) and numbers by the Dop
    // only (ww8par.cxx:5060-5085); Word numbers by each section's own (test-data/word-notes: Word 16 prints them), which we follow.
    private const ushort SprmSRncFtn = 0x303C, SprmSRncEdn = 0x303E, SprmSNFtn = 0x503F, SprmSNfcFtnRef = 0x5040, SprmSNEdn = 0x5041, SprmSNfcEdnRef = 0x5042;

    /// <summary>Each section's footnote / endnote numbering, keyed by the section's start CP (<see cref="WordDocumentNoteNumbering"/>
    /// positions are main-text CPs here). A section without the sprms takes the Sep defaults: decimal / lower roman, from 1, continuous.</summary>
    public static WordDocumentNoteNumbering ReadNoteNumbering(Stream wordDocument, Stream tableStream, (uint offset, uint length) plcfSed,
                                                              DocBinaryWord6Sprms? word6Sprms = null)
    {
        int sedSize = word6Sprms is { IsWord2: true } ? Word2SedSize : SedSize;
        if (!TryReadPlc(tableStream, plcfSed, sedSize, out byte[] plc, out int count, out int sedsAt)) return WordDocumentNoteNumbering.Defaults;
        var starts = new int[count];
        var footnotes = new WordDocumentNoteNumberRule[count];
        var endnotes = new WordDocumentNoteNumberRule[count];
        for (int i = 0; i < count; i++)
        {
            starts[i] = i == 0 ? 0 : Math.Max(starts[i - 1], BitConverter.ToInt32(plc, i * 4));
            WordDocumentNoteNumberRule footnote = WordDocumentNoteNumberRule.FootnoteDefault, endnote = WordDocumentNoteNumberRule.EndnoteDefault;
            uint fcSepx = BitConverter.ToUInt32(plc, sedsAt + i * sedSize + 2);
            if (ReadSepx(wordDocument, fcSepx, word6Sprms) is { } grpprl)
                foreach ((ushort opcode, int at, int length) in DocBinaryPropertyModifiers.Sprms(grpprl, 0, grpprl.Length))
                {
                    if (length == 1 && opcode is SprmSRncFtn or SprmSRncEdn)
                    {
                        var restart = grpprl[at] switch { 1 => WordDocumentNoteRestart.EachSection, 2 => WordDocumentNoteRestart.EachPage, _ => WordDocumentNoteRestart.Continuous };
                        if (opcode == SprmSRncFtn) footnote = footnote with { Restart = restart }; else endnote = endnote with { Restart = restart };
                    }
                    else if (length == 2)
                    {
                        ushort value = BitConverter.ToUInt16(grpprl, at);
                        switch (opcode)
                        {
                            case SprmSNFtn: footnote = footnote with { Start = value }; break;
                            case SprmSNEdn: endnote = endnote with { Start = value }; break;
                            case SprmSNfcFtnRef: footnote = footnote with { Format = DocBinaryListDefinitions.NumberFormatName((byte)Math.Min(value, (ushort)255)) }; break;
                            case SprmSNfcEdnRef: endnote = endnote with { Format = DocBinaryListDefinitions.NumberFormatName((byte)Math.Min(value, (ushort)255)) }; break;
                        }
                    }
                }
            footnotes[i] = footnote; endnotes[i] = endnote;
        }
        return new WordDocumentNoteNumbering(starts, footnotes, endnotes);
    }

    /// <summary>The Sepx grpprl at fcSepx (a 2-byte cb in Word 6/95 too - ww8scan.cxx WW8PLCFx_SEPX::GetSprms reads one byte only
    /// for Word 2); a Word 6/95 one translated to Word 97 sprms.</summary>
    private static byte[]? ReadSepx(Stream wordDocument, uint fcSepx, DocBinaryWord6Sprms? word6Sprms)
    {
        if (fcSepx == 0xFFFFFFFF || DocBinaryStructureReader.TryRead(wordDocument, (fcSepx, 2)) is not { } sizeBytes) return null;
        bool isWord2 = word6Sprms is { IsWord2: true };          // Word 1/2: a one-byte cb (WW8PLCFx_SEPX::GetSprms, eVersion <= eWW2)
        int cb = isWord2 ? sizeBytes[0] : BitConverter.ToInt16(sizeBytes, 0);
        uint grpprlAt = fcSepx + (isWord2 ? 1u : 2u);
        byte[]? grpprl = cb > 0 ? DocBinaryStructureReader.TryRead(wordDocument, (grpprlAt, (uint)cb)) : null;
        return grpprl is not null && word6Sprms is not null ? word6Sprms.ToWord97(grpprl, 0, grpprl.Length) : grpprl;
    }

    private static bool TryReadPlc(Stream tableStream, (uint offset, uint length) plcfSed, int sedSize, out byte[] plc, out int count, out int sedsAt)
    {
        plc = []; count = 0; sedsAt = 0;
        if (plcfSed.length < 4 + 4 + sedSize) return false;
        if (DocBinaryStructureReader.TryRead(tableStream, plcfSed) is not { } bytes) return false;
        plc = bytes;
        int entries = (int)((plcfSed.length - 4) / (4 + sedSize));
        sedsAt = (entries + 1) * 4;                        // the Seds follow ALL CPs, sorted or not
        // CPs out of order end the PLC (LibreOffice TruncToSortedRange, as for the other PLCs).
        count = DocBinaryStructureReader.SortedEntryCount(i => BitConverter.ToInt32(bytes, i * 4), entries);
        return count > 0;
    }

    /// <summary>
    /// Dop iGutterPos: the gutter is at the top of the page - bit 15 of the 16-bit word at offset 0x52 of the Dop (LibreOffice
    /// ww8scan.cxx:7741-7746 WW8Dop; ww8par.cxx:2117-2119 sets GUTTER_AT_TOP from it). Word 97 and later only: the Dop of a
    /// Word 6 / 95 file is shorter and has other fields there.
    /// </summary>
    private static bool IsGutterAtTop(Stream tableStream, (uint offset, uint length) dop)
    {
        if (dop.length < 0x54 || dop.offset + 0x54L > tableStream.Length) return false;
        return DocBinaryStructureReader.TryRead(tableStream, (dop.offset + 0x52, 2)) is { } word && (word[1] & 0x80) != 0;
    }

    /// <summary>
    /// Dop fMirrorMargins: left and right margins swap on even pages - bit 0x20 of the Dop's byte 6, the same in every version
    /// (LibreOffice ww8scan.cxx:7673 WW8Dop; ww8par.cxx:4313-4316 makes the page style mirrored from it).
    /// </summary>
    public static bool IsMirrorMargins(Stream tableStream, (uint offset, uint length) dop)
    {
        if (dop.length < 7 || dop.offset + 7L > tableStream.Length) return false;
        return DocBinaryStructureReader.TryRead(tableStream, (dop.offset + 6, 1)) is { } bits && (bits[0] & 0x20) != 0;
    }

    /// <summary>
    /// The Dop's fDontUseHTMLAutoSpacing (compatibility options 2 at byte 512, bit 0x04; LibreOffice ww8scan.cxx:7798-7806, 7969)
    /// clear: two paragraphs are the larger of their spacings apart (<see cref="IWordDocumentWithParagraphSpacing"/>). A Dop too
    /// short to hold it counts as set, LibreOffice's default (ww8scan.cxx:7623).
    /// </summary>
    public static bool UsesLargerParagraphSpacing(Stream tableStream, (uint offset, uint length) dop)
    {
        if (dop.length < 516 || dop.offset + 516L > tableStream.Length) return false;
        return DocBinaryStructureReader.TryRead(tableStream, (dop.offset + 512, 1)) is { } bits && (bits[0] & 0x04) == 0;
    }

    /// <summary>The section's text width and where its column starts (left margin + a left gutter - <see cref="WordDocumentPageSetup.GutterPlacement"/>).</summary>
    internal static (int width, int columnLeft, int top, int bottom) PageSetupOf(Stream wordDocument, uint fcSepx, bool isGutterAtTop, DocBinaryWord6Sprms? word6Sprms)
    {
        WordDocumentSection layout = LayoutOf(wordDocument, fcSepx, isGutterAtTop, word6Sprms, isFirstSection: false);
        return (layout.TextWidthTwips, layout.ColumnLeftTwips, layout.TopMarginTwips, layout.BottomMarginTwips);
    }

    // The page layout's other section sprms ([MS-DOC] 2.6.4 Section Properties; LibreOffice sprmids.hxx:557-613). Word 6/95 and
    // Word 1/2 ones arrive translated to these (DocBinaryWord6Sprms).
    private const ushort SprmSBkc = 0x3009, SprmSFTitlePage = 0x300A, SprmSCcolumns = 0x500B, SprmSDxaColumns = 0x900C, SprmSFPgnRestart = 0x3011;
    private const ushort SprmSDyaHdrTop = 0xB017, SprmSDyaHdrBottom = 0xB018, SprmSLBetween = 0x3019, SprmSPgnStart97 = 0x501C, SprmSPgnStart = 0x7044;
    private const ushort SprmSYaPage = 0xB020, SprmSFBiDi = 0x3228;
    /// <summary>sprmSNfcPgn 0x300E (one byte, [MS-DOC] 2.6.4; LibreOffice sprmids.hxx:567); sprmSGprfIhdt 0x3014 (sprmids.hxx:65, a Word
    /// 6/95 sprm 153 / Word 2 sprm 128 translated, DocBinaryWord6Sprms).</summary>
    private const ushort SprmSNfcPgn = 0x300E, SprmSGprfIhdt = 0x3014;
    /// <summary>sprmSVjc: the section's vertical alignment, 1 centre, 2 justified, 3 bottom, else top (LibreOffice sprmids.hxx:576 SVjc 0x301A; ww8par6.cxx:5259-5279; Word 6: 159).</summary>
    private const ushort SprmSVjc = 0x301A;

    /// <summary>Sep yaPage default: 11 in ([MS-DOC] 2.6.4 sprmSYaPage; LibreOffice ww8scan.cxx:8486 SEPr yaPage lLetterHeight).</summary>
    public const int DefaultPageHeightTwips = 15840;
    /// <summary>Sep dyaHdrTop / dyaHdrBottom default 720 (LibreOffice ww8par6.cxx:1198-1199, ww8scan.cxx:8488; [MS-DOC] 2.6.4: the
    /// installation language's default, 720 or 708, which Word 97-2002 do not write - notes 159 / 160).</summary>
    public const int DefaultHeaderDistanceTwips = 720;
    /// <summary>sprmSCcolumns MUST be at most 43: at most 44 columns ([MS-DOC] 2.6.4; LibreOffice ww8par6.cxx:994-999 clamps to
    /// MAX_NO_OF_SEP_COLUMNS 44, ww8struc.hxx:1004).</summary>
    private const int MaximumColumnCount = 44;
    /// <summary>sprmSPgnStart MUST be at most 2147483646 ([MS-DOC] 2.6.4).</summary>
    private const long MaximumPageNumberStart = 2147483646;

    /// <summary>
    /// One section's page layout from its Sepx (the Sep defaults where a sprm is missing):
    /// <list type="bullet">
    /// <item>width, margins and gutter as before; the paper height (sprmSYaPage). Paper sizes are stored as laid out - a landscape
    /// section stores its turned size: LibreOffice reads xaPage / yaPage as they are (ww8par6.cxx:1097-1100, 519-522) and
    /// sprmSBOrientation only flags the page landscape (ww8par6.cxx:1094, 517), so it is not needed here;</item>
    /// <item>text columns: sprmSCcolumns (count - 1), sprmSDxaColumns (spacing; -1 when not written: Word 97-2002 write it only
    /// when it differs from the default, [MS-DOC] note 157), sprmSLBetween (a line between); sprmSFEvenlySpaced 0 (columns of
    /// their own widths, sprmSDxaColWidth / sprmSDxaColSpacing) is not read: laid out evenly;</item>
    /// <item>the break type, sprmSBkc ([MS-DOC] SBkcOperand: 0 continuous, 1 new column, 2 new page, 3 even page, 4 odd page;
    /// default new page). It is how this section starts after the previous one: LibreOffice ww8par6.cxx:963-976 takes each
    /// section's bkc for the break before it, and ignores the first section's;</item>
    /// <item>sprmSFBiDi, sprmSFTitlePage; header / footer distances (sprmSDyaHdrTop / sprmSDyaHdrBottom);</item>
    /// <item>the page number restart: sprmSFPgnRestart with sprmSPgnStart97 (or the 32-bit sprmSPgnStart) - the start value is
    /// ignored without the restart, default 0 ([MS-DOC] 2.6.4; LibreOffice ww8par6.cxx:1123-1125, ww8par.cxx:4391-4392). As
    /// LibreOffice (ww8par6.cxx:1127-1133), a first section starting on an even page without a restart numbers from 2.</item>
    /// <item>the page number format, sprmSNfcPgn (<see cref="PageNumberFormatName"/>). The header / footer stories are set by
    /// <see cref="ReadLayouts"/> (they depend on the sections before).</item>
    /// </list>
    /// </summary>
    internal static WordDocumentSection LayoutOf(Stream wordDocument, uint fcSepx, bool isGutterAtTop, DocBinaryWord6Sprms? word6Sprms, bool isFirstSection)
        => LayoutOf(wordDocument, fcSepx, isGutterAtTop, word6Sprms, isFirstSection, out _);

    /// <param name="headerBits">Word 6/95, 1/2: the section's sprmSGprfIhdt (which header / footer stories it has); 0 when absent.
    /// Word 97 and later do not use it (LibreOffice ww8par6.cxx:1236-1240 reads it for eVer &lt;= eWW7 only).</param>
    private static WordDocumentSection LayoutOf(Stream wordDocument, uint fcSepx, bool isGutterAtTop, DocBinaryWord6Sprms? word6Sprms, bool isFirstSection,
                                                out byte headerBits)
    {
        headerBits = 0;
        int pageNumberFormat = 0;
        int page = DefaultPageWidthTwips, pageHeight = DefaultPageHeightTwips, left = DefaultMarginTwips, right = DefaultMarginTwips, gutter = 0;
        int top = DefaultVerticalMarginTwips, bottom = DefaultVerticalMarginTwips;
        int headerDistance = DefaultHeaderDistanceTwips, footerDistance = DefaultHeaderDistanceTwips;
        int columnCount = 1, columnSpacing = -1, breakCode = 2;
        long pageNumberStart = 0;
        bool isRightToLeftGutter = false, hasSeparator = false, isRightToLeft = false, hasTitlePage = false, restartsPageNumbers = false;
        WordDocumentVerticalAlignment verticalAlignment = WordDocumentVerticalAlignment.Top;
        var borders80 = new WordDocumentPageBorderSide[4];
        var borders = new WordDocumentPageBorderSide?[4];
        int pageBorderProperties = 0;
        if (ReadSepx(wordDocument, fcSepx, word6Sprms) is { } grpprl)
        {
            foreach ((ushort opcode, int at, int length) in DocBinaryPropertyModifiers.Sprms(grpprl, 0, grpprl.Length))
            {
                if (length == 1)
                {
                    bool flag = grpprl[at] != 0;
                    switch (opcode)
                    {
                        case SprmSFRightToLeftGutter: isRightToLeftGutter = flag; break;
                        case SprmSBkc: breakCode = grpprl[at]; break;
                        case SprmSFTitlePage: hasTitlePage = flag; break;
                        case SprmSFPgnRestart: restartsPageNumbers = flag; break;
                        case SprmSLBetween: hasSeparator = flag; break;
                        case SprmSFBiDi: isRightToLeft = flag; break;
                        case SprmSNfcPgn: pageNumberFormat = grpprl[at]; break;
                        case SprmSVjc: verticalAlignment = grpprl[at] switch { 1 => WordDocumentVerticalAlignment.Center, 2 => WordDocumentVerticalAlignment.Justified, 3 => WordDocumentVerticalAlignment.Bottom, _ => WordDocumentVerticalAlignment.Top }; break;
                        case SprmSGprfIhdt when word6Sprms is not null: headerBits = grpprl[at]; break;
                    }
                    continue;
                }
                if (opcode == SprmSPgnStart && length == 4) { pageNumberStart = BitConverter.ToUInt32(grpprl, at); continue; }
                if (word6Sprms is null && opcode is >= SprmSBrcTop80 and <= SprmSBrcRight80 && length == 4)
                {   // Brc80 ([MS-DOC] 2.9.17): dptLineWidth, brcType, ico, dptSpace (5 bits); ww8struc.hxx:260-281
                    borders80[opcode - SprmSBrcTop80] = PageBorderSide(grpprl[at + 1], grpprl[at], DocBinaryPropertyModifiers.IcoColor(grpprl[at + 2]), grpprl[at + 3]);
                    continue;
                }
                if (word6Sprms is null && opcode is >= SprmSBrcTop and <= SprmSBrcRight && length >= 8)
                {   // Brc ([MS-DOC] 2.9.16): cv (COLORREF, fAuto 0xFF in its last byte), dptLineWidth, brcType, dptSpace; overrides the Brc80 (ww8par6.cxx:1370-1378)
                    borders[opcode - SprmSBrcTop] = PageBorderSide(grpprl[at + 5], grpprl[at + 4], grpprl[at + 3] == 0xFF ? null : $"{grpprl[at]:X2}{grpprl[at + 1]:X2}{grpprl[at + 2]:X2}", grpprl[at + 6]);
                    continue;
                }
                if (word6Sprms is null && opcode == SprmSPgbProp && length == 2) { pageBorderProperties = BitConverter.ToUInt16(grpprl, at); continue; }
                if (length != 2) continue;
                // unsigned: the paper sizes, header / footer distances (YAS_nonNeg), the column count, sprmSPgnStart97
                int value = opcode is SprmSXaPage or SprmSYaPage or SprmSDyaHdrTop or SprmSDyaHdrBottom or SprmSCcolumns or SprmSPgnStart97
                    ? BitConverter.ToUInt16(grpprl, at) : BitConverter.ToInt16(grpprl, at);
                switch (opcode)
                {
                    case SprmSXaPage: page = value; break;
                    case SprmSYaPage: pageHeight = value; break;
                    case SprmSDxaLeft: left = value; break;
                    case SprmSDxaRight: right = value; break;
                    case SprmSDzaGutter: gutter = value; break;
                    case SprmSDyaTop: top = value; break;
                    case SprmSDyaBottom: bottom = value; break;
                    case SprmSDyaHdrTop: headerDistance = value; break;
                    case SprmSDyaHdrBottom: footerDistance = value; break;
                    case SprmSCcolumns: columnCount = Math.Min(value, MaximumColumnCount - 1) + 1; break;
                    case SprmSDxaColumns: columnSpacing = value; break;
                    case SprmSPgnStart97: pageNumberStart = value; break;
                }
            }
        }
        var placement = WordDocumentPageSetup.GutterPlacement(gutter, isRightToLeftGutter, isGutterAtTop);
        int topMargin = WordDocumentPageSetup.VerticalMargin(top);
        if (topMargin >= 0) topMargin += WordDocumentPageSetup.TopGutter(gutter, isGutterAtTop);
        WordDocumentSectionStart start = breakCode switch
        {
            0 => WordDocumentSectionStart.Continuous,
            1 => WordDocumentSectionStart.NextColumn,
            3 => WordDocumentSectionStart.EvenPage,
            4 => WordDocumentSectionStart.OddPage,
            _ => WordDocumentSectionStart.NextPage,
        };
        if (isFirstSection)
        {
            if (!restartsPageNumbers && start == WordDocumentSectionStart.EvenPage) { restartsPageNumbers = true; pageNumberStart = 2; }
            start = WordDocumentSectionStart.NextPage;
        }
        return new WordDocumentSection(0, WordDocumentPageSetup.TextWidth(page, left, right, placement.WidthGutter), WordDocumentPageSetup.ColumnLeft(left, placement.LeftGutter),
                                       topMargin, WordDocumentPageSetup.VerticalMargin(bottom), PageLength(page), PageLength(pageHeight), columnCount,
                                       columnCount > 1 ? columnSpacing : -1, hasSeparator && columnCount > 1, start, isRightToLeft, hasTitlePage, IsColumnBalanceOff: false,
                                       headerDistance, footerDistance, restartsPageNumbers ? (int)Math.Min(pageNumberStart, MaximumPageNumberStart) : -1,
                                       PageNumberFormatName(pageNumberFormat), VerticalAlignment: verticalAlignment,
                                       PageBorders: PageBordersOf(borders80, borders, pageBorderProperties));
    }

    // sprmSBrcTop80..Right80, sprmSPgbProp, sprmSBrcTop..Right (LibreOffice sprmids.hxx:590-602); Word 97 and later
    // (ww8par6.cxx:1360 reads them only when !bVer67)
    private const ushort SprmSBrcTop80 = 0x702B, SprmSBrcRight80 = 0x702E, SprmSPgbProp = 0x522F, SprmSBrcTop = 0xD234, SprmSBrcRight = 0xD237;

    /// <summary>
    /// sprmSPgbProp ([MS-DOC] 2.9.204 PGBProp; LibreOffice ww8par6.cxx:1211-1214): pgbApplyTo bits 0-2 (1 first page only, 2 all
    /// but the first: ww8par.cxx:4303-4306), pgbOffsetFrom bits 5-7 (1 from the page edge: ww8par6.cxx:567).
    /// </summary>
    private static WordDocumentPageBorders PageBordersOf(WordDocumentPageBorderSide[] borders80, WordDocumentPageBorderSide?[] borders, int properties)
    {
        WordDocumentPageBorderSide Side(int i) => borders[i] ?? borders80[i];
        var result = new WordDocumentPageBorders(Side(0), Side(1), Side(2), Side(3), ((properties >> 5) & 7) == 1,
                                                 (properties & 7) switch { 1 => WordDocumentPageBorderDisplay.FirstPage, 2 => WordDocumentPageBorderDisplay.NotFirstPage, _ => WordDocumentPageBorderDisplay.AllPages });
        return result.IsShown ? result : default;
    }

    /// <summary>
    /// A brcType as its w:val name (ECMA-376 17.18.2 ST_Border lists them in brcType order). LibreOffice
    /// (editeng borderline.cxx ConvertBorderStyleFromWord; ww8par6.cxx:1469-1473): hairline 5 a single line, 13 / 16 / 19
    /// (thin-thick-thin) as thick-thin. 26 / 27 are outset / inset (LibreOffice lacks them and falls back to 0x12 / 0x11 at
    /// ww8par6.cxx:1469-1473; the index stores them, so Word's own style is kept).
    /// </summary>
    private static WordDocumentPageBorderSide PageBorderSide(byte brcType, byte widthEighths, string? color, byte space)
    {
        string? style = brcType switch
        {
            1 or 5 => "single", 2 => "thick", 3 => "double", 6 => "dotted", 7 => "dashed", 8 => "dotDash", 9 => "dotDotDash", 10 => "triple",
            11 => "thinThickSmallGap", 12 or 13 => "thickThinSmallGap", 14 => "thinThickMediumGap", 15 or 16 => "thickThinMediumGap",
            17 => "thinThickLargeGap", 18 or 19 => "thickThinLargeGap", 20 => "wave", 21 => "doubleWave", 22 => "dashSmallGap",
            23 => "dashDotStroked", 24 => "threeDEmboss", 25 => "threeDEngrave", 26 => "outset", 27 => "inset", _ => null,
        };
        return style is null ? default : new WordDocumentPageBorderSide(style, Math.Min((int)widthEighths, 96), color, space & 0x1F);
    }

    /// <summary>
    /// sprmSNfcPgn: an MSONFC ([MS-DOC] 2.6.4: "An 8-bit MSONFC ... that specifies the numbering format used for page numbers";
    /// [MS-OSHARED] 2.2.1.3) as its ST_NumberFormat name (<see cref="DocBinaryListDefinitions.NumberFormatName"/>, the names Word
    /// saves for each code); null for decimal, the default. [MS-DOC] note 158: a format that is not a counting number (a bullet,
    /// none) may fall back - to decimal here. LibreOffice keeps only 0-4 and reads any other code as decimal
    /// (ww8par6.cxx:982-985, the table at :857-861); Word prints its Hebrew and other formats, so the whole MSONFC is kept.
    /// </summary>
    internal static string? PageNumberFormatName(int nfc)
        => DocBinaryListDefinitions.NumberFormatName((byte)nfc) is var name && name is "decimal" or "bullet" or "none" ? null : name;

    /// <summary>A paper side: sprmSXaPage / sprmSYaPage MUST lie in [144, 31680] ([MS-DOC] 2.6.4); another value is not known (-1).</summary>
    private static int PageLength(int twips) => twips is >= 144 and <= 31680 ? twips : -1;
}
