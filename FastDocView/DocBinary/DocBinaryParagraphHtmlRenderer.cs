using System.Text;
using FastDocView.DocxHtml;
using FastDocView.Html;

namespace FastDocView.DocBinary;

/// <summary>
/// Renders .doc text to HTML. A paragraph (CP range): PAPX → style chain + direct paragraph sprms,
/// then CHPX runs across its pieces for character formatting, with Word's control characters
/// mapped (tabs, line breaks, field codes hidden, special characters, note references). A table
/// row (CP range of its cells up to the row-end mark): one &lt;table&gt;&lt;tr&gt; whose cell
/// widths come from the row-end paragraph's sprmTDefTable. A note body: its paragraphs, with the
/// leading auto-number character shown as the note's label.
/// </summary>
public sealed class DocBinaryParagraphHtmlRenderer
{
    private const char CellOrRowMark = '\u0007';
    private const char AutoNumberedNoteMark = '\u0002';

    private readonly DocBinaryPieceTable _pieces;
    private readonly DocBinaryFormattedDiskPages _pages;
    private readonly DocBinaryStyleSheet _styles;
    private readonly DocBinaryNoteReferences? _notes;

    /// <summary>
    /// Table facts of a paragraph's PAPX: inside a table, its depth (sprmPItap), whether it ends an outer row (sprmPFTtp), a
    /// nested cell (sprmPFInnerTableCell) or a nested row (sprmPFInnerTtp), and — on a row end — the cell edges and widths
    /// (twips), the cells (merges, vertical alignment, own borders), right-to-left column order, per-cell shading and the
    /// table's six default borders (top, left, bottom, right, inside horizontal, inside vertical; sprmTTableBorders); for the paged
    /// view, whether the row may not break across pages (sprmTFCantSplit) and is a header row (sprmTTableHeader).
    /// </summary>
    public readonly record struct TableParagraphInfo(bool IsInTable, bool IsRowEnd, int[]? CellWidthsTwips,
                                                     bool IsRightToLeft = false, string?[]? CellShadingHex = null, string?[]? DefaultBorders = null,
                                                     int Justification = 0, int? LeftEdgeTwips = null, int? RowWidthTwips = null,
                                                     int Depth = 1, bool IsInnerCellEnd = false, bool IsInnerRowEnd = false,
                                                     int[]? CellEdgesTwips = null, DocBinaryTableCell[]? Cells = null, int RowHeightTwips = 0,
                                                     bool IsCantSplit = false, bool IsHeaderRow = false,
                                                     WordCellMargins Margins = default, WordCellMargins[]? CellMargins = null);

    public DocBinaryParagraphHtmlRenderer(DocBinaryPieceTable pieces, DocBinaryFormattedDiskPages pages, DocBinaryStyleSheet styles,
                                          DocBinaryNoteReferences? notes = null)
    {
        _pieces = pieces;
        _pages = pages;
        _styles = styles;
        _notes = notes;
    }

    /// <summary>The document's list tables: list paragraphs take their level's indents and label formatting.</summary>
    public DocBinaryListDefinitions Lists { get; set; } = DocBinaryListDefinitions.Empty;

    /// <summary>The default tab stop interval (Dop dxaTab), twips.</summary>
    public int DefaultTabStopTwips { get; set; } = WordListLabelHtml.DefaultTabStopTwips;
    /// <summary>A Word 6/95 file: its numbering comes from sprmPNLvlAnm / sprmPAnld (DocBinaryWord6Numbering).</summary>
    public bool IsWord6 { get; set; }
    /// <summary>Word 6/95: the OLST (sprmSOlstAnm) of the section holding a CP, null when that section has none.</summary>
    public Func<int, byte[]?>? Word6OutlineAt { get; set; }

    /// <summary>Dop fAutoHyphen: the document hyphenates automatically (LibreOffice ww8scan.cxx WW8Dop byte 5 bit 0x10; ww8par2.cxx sets it on the base style).</summary>
    public bool IsAutoHyphenation { get; set; }

    /// <inheritdoc cref="IWordDocumentWithParagraphSpacing.UsesLargerParagraphSpacing"/>
    public bool UsesLargerParagraphSpacing { get; set; }

    /// <summary>Whether the paragraph [cpStart, cpEnd) is a drop-cap frame (sprmPDcs fdct 1 or 2, LibreOffice ww8par6.cxx IsDropCap).</summary>
    public bool IsDropCapFrame(int cpStart, int cpEnd) => ResolveParagraph(cpStart, cpEnd).formatting.DropCapLines > 0;
    /// <summary>Bookmarks: each one's start renders as an empty &lt;span class="bookmark" id&gt; (the target of in-document links).</summary>
    public DocBinaryBookmarks Bookmarks { get; set; } = DocBinaryBookmarks.Empty;

    /// <summary>The field tables (flags, fields open at a block start, counters); <see cref="DocBinaryFields.Empty"/> without them.</summary>
    internal DocBinaryFields FieldTable { get; set; } = DocBinaryFields.Empty;

    /// <summary>What fields Word saved without a result are computed from (document properties, bookmarks); null: the code only.</summary>
    public Fields.WordFieldContext? FieldContext { get; set; }

    /// <summary>A form field's FFData at a data-stream location (the 0x01 in its code), or null.</summary>
    public Func<uint, Fields.WordFormFieldState?>? FormFieldData { get; set; }

    /// <summary>The headings (CP, level) - SEQ \s resets at them.</summary>
    public Func<IEnumerable<(int cp, int level)>>? HeadingPositions { get; set; }

    private DocBinaryFieldReader? _fields;                 // the fields open where the story being rendered is

    /// <summary>A field reader for a story starting at <paramref name="cp"/>; <paramref name="restore"/>: rebuild the fields open there (a main-text block).</summary>
    internal DocBinaryFieldReader NewFieldReader(int cp, bool restore)
    {
        bool isMain = cp < _mainTextEnd;
        var reader = new DocBinaryFieldReader(FieldTable, FieldContext,
                                              isMain ? at => FieldTable.CountersBefore(at, _pieces.ReadText, HeadingPositions ?? (() => [])) : null)
        { FormData = FormFieldData, DataLocationAt = DataLocationAt };
        if (restore && isMain) reader.RestoreAt(cp, _pieces.ReadText);
        return reader;
    }

    private int _mainTextEnd = int.MaxValue;

    /// <summary>The main text's character count (ccpText): fields there count and run across blocks.</summary>
    public int MainTextEnd { get => _mainTextEnd; set => _mainTextEnd = value; }

    private bool _isParagraphRightToLeft;   // the paragraph being rendered: a right-to-left run in a left-to-right one is embedded

    public (WordParagraphFormatting formatting, int styleIndex) ResolveParagraph(int cpStart, int cpEnd)
    {
        DocBinaryFormattedDiskPages.PropertyRun? run = ParagraphRunOf(cpStart, cpEnd);
        int styleIndex = StyleIndexOf(run);
        WordParagraphFormatting style = _styles.ResolveParagraphStyle(styleIndex);
        WordParagraphFormatting formatting = style.Clone();
        (byte[] grpprl, int start, int length)? direct = run is { GrpprlLength: > 2 } directRun
            ? _pages.ExpandHugePapx(directRun.Page, directRun.GrpprlStart + 2, directRun.GrpprlLength - 2) : null;
        byte[]? prm = PrmGrpprlOfParagraph(cpStart, cpEnd);
        void ApplyDirect(WordParagraphFormatting target)
        {
            if (direct is { } d) DocBinaryPropertyModifiers.ApplyParagraphSprms(target, d.grpprl, d.start, d.length);
            // Fast-saved files: the piece's Prm applies after the PAPX ([MS-DOC] 2.4.6.1 step 4).
            if (prm is not null) DocBinaryPropertyModifiers.ApplyParagraphSprms(target, prm, 0, prm.Length);
        }
        ApplyDirect(formatting);
        // A list paragraph: its level's grpprlPapx (indents, the list tab stop) goes between the style and the paragraph's
        // own sprms - LibreOffice ww8par3.cxx applies it at the sprmPIlfo, and Word writes sprms in ascending order, so
        // sprmPIlfo (0x460B) precedes the indent sprms (0x840F, 0x845E, ...) that then override the level.
        if (Lists.LevelOfParagraph(formatting.NumberingId, formatting.NumberingLevel) is { ParagraphGrpprl.Length: > 0 } level)
        {
            formatting = style.Clone();
            DocBinaryPropertyModifiers.ApplyParagraphSprms(formatting, level.ParagraphGrpprl, 0, level.ParagraphGrpprl.Length);
            ApplyDirect(formatting);
        }
        // sprmPWr or sprmPPc makes a frame (ww8par.hxx ApoTestResults::HasFrame), and one that says nothing else is none (ww8par6.cxx WW8FlyPara::IsEmpty)
        if (formatting is { Frame: { Wrap: null, OriginY: null } or { Wrap: null or "auto" or "around", OriginX: "text", OriginY: null or "margin", X: null, AlignX: null or "left", Y: null, AlignY: null, Width: 0, Height: 0, SpaceX: 0, SpaceY: 0 } }
            or { DropCapLines: > 0 }) formatting.Frame = null;
        return (formatting, styleIndex);
    }

    private static int StyleIndexOf(DocBinaryFormattedDiskPages.PropertyRun? run) => run is { GrpprlLength: >= 2 } papx ? BitConverter.ToUInt16(papx.Page, papx.GrpprlStart) : 0;

    private int StyleIndexOf((int start, int end) paragraph) => StyleIndexOf(ParagraphRunOf(paragraph.start, paragraph.end));

    /// <summary>The Prm grpprl of the piece holding the paragraph mark, or null (the common case).</summary>
    private byte[]? PrmGrpprlOfParagraph(int cpStart, int cpEnd) => _pieces.PieceOf(Math.Max(cpStart, cpEnd - 1)).PrmGrpprl;

    /// <summary>
    /// sprmPFInTable / sprmPFTtp / sprmPItap / sprmPFInnerTableCell / sprmPFInnerTtp and the row's table sprms of the paragraph
    /// ending at cpEnd. As LibreOffice (ww8par2.cxx:1949-1967): sprmTTableBorders (Word 2000+) wins over sprmTTableBorders80, and
    /// the sprmTSetBrc80 / sprmTSetBrc are applied after sprmTDefTable, in file order.
    /// </summary>
    public TableParagraphInfo ReadTableInfo(int cpStart, int cpEnd)
    {
        DocBinaryFormattedDiskPages.PropertyRun? run = ParagraphRunOf(cpStart, cpEnd);
        bool isInTable = false, isRowEnd = false, isRightToLeft = false, isInnerCellEnd = false, isInnerRowEnd = false;
        int depth = 1, depthChange = 0;
        int[]? widths = null, edges = null;
        DocBinaryTableCell[]? cells = null;
        string?[]? shading = null;
        string?[]? borders = null, borders80 = null;
        List<(byte[] grpprl, int at, int length, bool isBrc80)>? setBorders = null;
        List<(int first, int limit, int flow)>? textFlows = null;
        var borderColors = new (byte[] grpprl, int at, int length)?[4];
        int rowHeight = 0;
        bool isCantSplit = false, isHeaderRow = false;
        int gapHalf = 0, paperJustification = 0;
        int? ownJustification = null;
        WordCellMargins? defaultMargins = null;
        WordCellMargins[]? cellMargins = null;
        int? dxaLeft = null, firstCenter = null, lastCenter = null, preferredWidth = null;
        void ReadSprms(byte[] grpprl, int start, int length)
        {
            foreach ((ushort opcode, int operandAt, int operandLength) in DocBinaryPropertyModifiers.Sprms(grpprl, start, length))
            {
                switch (opcode)
                {
                    case 0x2416: isInTable = grpprl[operandAt] != 0; break;                     // sprmPFInTable
                    case 0x2417: isRowEnd = grpprl[operandAt] != 0; break;                      // sprmPFTtp
                    case 0x244C: isInnerRowEnd = grpprl[operandAt] != 0; break;                 // sprmPFInnerTtp
                    case 0x244B: isInnerCellEnd = grpprl[operandAt] != 0; break;                // sprmPFInnerTableCell
                    case 0x6649: if (operandLength >= 4) depth = BitConverter.ToInt32(grpprl, operandAt); break;          // sprmPItap
                    case 0x664A: if (operandLength >= 4) depthChange += BitConverter.ToInt32(grpprl, operandAt); break;   // sprmPDtap
                    case 0xD608:                                                                // sprmTDefTable
                        widths = CellWidths(grpprl, operandAt, operandLength);
                        if (widths is not null)
                        {
                            firstCenter = BitConverter.ToInt16(grpprl, operandAt + 1);
                            lastCenter = BitConverter.ToInt16(grpprl, operandAt + 1 + widths.Length * 2);
                            edges = new int[widths.Length + 1];
                            for (int i = 0; i < edges.Length; i++) edges[i] = BitConverter.ToInt16(grpprl, operandAt + 1 + i * 2);
                            cells = ReadCells(grpprl, operandAt, operandLength, widths.Length);
                        }
                        break;
                    case 0x548A: ownJustification = grpprl[operandAt] & 0x3; break;             // sprmTJc: by the row's own start and end
                    case 0x5400: paperJustification = grpprl[operandAt] & 0x3; break;           // sprmTJc90: by the paper's left and right (Word writes both, each where it is not 0)
                    case 0x9601: dxaLeft = BitConverter.ToInt16(grpprl, operandAt); break;       // sprmTDxaLeft
                    case 0x9602: gapHalf = BitConverter.ToInt16(grpprl, operandAt); break;       // sprmTDxaGapHalf
                    // sprmTCellPaddingDefault: itcFirst, itcLim, grfbrc, ftsWidth, wWidth; LibreOffice reads the sides and the width alone (ww8par2.cxx WW8TabBandDesc::ProcessSpacing)
                    case 0xD634 when operandLength == 6:
                        WordCellMargins margins = defaultMargins ?? default;
                        StateMargins(ref margins, grpprl, operandAt);
                        defaultMargins = margins;
                        break;
                    // sprmTCellPadding: the same, for the cells it names, in twips (ftsWidth 3) or not at all (ProcessSpecificSpacing)
                    case 0xD632 when operandLength == 6 && grpprl[operandAt + 3] == 3:
                        cellMargins ??= new WordCellMargins[64];
                        for (int i = grpprl[operandAt]; i < grpprl[operandAt + 1] && i < cellMargins.Length; i++) StateMargins(ref cellMargins[i], grpprl, operandAt);
                        break;
                    case 0xF614:                                                                 // sprmTTableWidth: ftsWidth, wWidth
                        if (operandLength >= 3 && grpprl[operandAt] == 3) preferredWidth = grpprl[operandAt + 2] * 0x100 + grpprl[operandAt + 1];
                        break;
                    case 0x560B: isRightToLeft = BitConverter.ToUInt16(grpprl, operandAt) != 0; break;   // sprmTFBiDi
                    case 0xD612: shading = CellShading(grpprl, operandAt, operandLength); break;         // sprmTCellShd
                    case 0xD613: borders = TableBorders(grpprl, operandAt, operandLength, 8); break;     // sprmTTableBorders (Brc)
                    case 0xD605: borders80 = TableBorders(grpprl, operandAt, operandLength, 4); break;   // sprmTTableBorders80 (Brc80)
                    case 0x9407: if (operandLength >= 2) rowHeight = BitConverter.ToInt16(grpprl, operandAt); break;      // sprmTDyaRowHeight: > 0 at least, < 0 exact (ww8par2.cxx:3150-3162)
                    // sprmTFCantSplit; sprmTFCantSplit90 (0x3403) is ignored by Word 2002 and later ([MS-DOC] 2.6.3, notes 150 / 152 /
                    // 153) and by LibreOffice (ww8par2.cxx:1620-1636 maps only 0x3466, :1849-1851) - but a Word 6/95 file's sprmTFCantSplit
                    // (185) is translated to 0x3403 (DocBinaryWord6Sprms) and is the only one such a file has
                    case 0x3466: isCantSplit = grpprl[operandAt] != 0; break;
                    case 0x3403 when IsWord6: isCantSplit = grpprl[operandAt] != 0; break;
                    case 0x3404: isHeaderRow = grpprl[operandAt] != 0; break;                     // sprmTTableHeader (ww8par2.cxx:1861-1865)
                    // sprmTBrcTopCv / LeftCv / BottomCv / RightCv: a COLORREF per cell for its TC border (Word writes them for colours
                    // outside the 16-colour ico palette; LibreOffice ignores them - ww8par6.cxx:6345-6348 - Word 16 shows them)
                    case 0xD61A: borderColors[DocBinaryTableCell.Top] = (grpprl, operandAt, operandLength); break;
                    case 0xD61B: borderColors[DocBinaryTableCell.Left] = (grpprl, operandAt, operandLength); break;
                    case 0xD61C: borderColors[DocBinaryTableCell.Bottom] = (grpprl, operandAt, operandLength); break;
                    case 0xD61D: borderColors[DocBinaryTableCell.Right] = (grpprl, operandAt, operandLength); break;
                    case 0xD620: (setBorders ??= new()).Add((grpprl, operandAt, operandLength, true)); break;    // sprmTSetBrc80
                    case 0xD62F: (setBorders ??= new()).Add((grpprl, operandAt, operandLength, false)); break;   // sprmTSetBrc
                    case 0x7629:                                                                 // sprmTTextFlow: itcFirst, itcLim, grpfTextFlow (ww8par2.cxx ProcessDirection)
                        if (operandLength >= 4) (textFlows ??= new()).Add((grpprl[operandAt], grpprl[operandAt + 1], BitConverter.ToUInt16(grpprl, operandAt + 2)));
                        break;
                }
            }
        }
        if (run is { GrpprlLength: > 2 } papx)
        {
            (byte[] grpprl, int start, int length) = _pages.ExpandHugePapx(papx.Page, papx.GrpprlStart + 2, papx.GrpprlLength - 2);
            ReadSprms(grpprl, start, length);
        }
        if (PrmGrpprlOfParagraph(cpStart, cpEnd) is { } prm) ReadSprms(prm, 0, prm.Length);     // a Prm0 can carry sprmPFInTable / sprmPFTtp
        if (cells is not null)
            for (int side = 0; side < 4; side++)
                if (borderColors[side] is { } colors) ApplyBorderColors(cells, side, colors.grpprl, colors.at, colors.length);
        if (cells is not null && textFlows is not null)
            foreach ((int firstCell, int limit, int flow) in textFlows)
                for (int i = firstCell; i < limit && i < cells.Length; i++) cells[i].TextFlowOverride = flow;
        if (cells is not null && setBorders is not null)
            foreach ((byte[] grpprl, int at, int length, bool isBrc80) in setBorders) SetCellBorders(cells, grpprl, at, length, isBrc80);
        // sprmTDxaLeft moves the row so its first cell boundary is dxaLeft - dxaGapHalf (LibreOffice ww8par2.cxx WW8TabDesc:
        // "Use sprmTDxaLeft to adjust the left indent ... Use dxaGapHalf during calculation").
        int? leftEdge = firstCenter is { } first ? (dxaLeft is { } left ? left - gapHalf : first) : null;
        int? rowWidth = preferredWidth ?? (firstCenter is { } a && lastCenter is { } b && b > a ? b - a : null);
        int justification = ownJustification ?? (isRightToLeft ? paperJustification switch { 0 => 2, 2 => 0, _ => paperJustification } : paperJustification);
        return new TableParagraphInfo(isInTable || isRowEnd || isInnerRowEnd, isRowEnd, widths, isRightToLeft, shading, borders ?? borders80, justification, leftEdge, rowWidth,
                                      Math.Max(1, depth + depthChange), isInnerCellEnd, isInnerRowEnd, edges, cells, rowHeight, isCantSplit, isHeaderRow,
                                      // half the gap between the cells is the side margin only where the row states no default margin at all (ww8par2.cxx WW8TabDesc::SetTabBorders)
                                      defaultMargins ?? WordCellMargins.Sides(gapHalf), cellMargins);
    }

    private static void StateMargins(ref WordCellMargins margins, byte[] grpprl, int operandAt)
    {
        for (int side = WordCellMargins.Top; side <= WordCellMargins.Right; side++)
            if ((grpprl[operandAt + 2] & (1 << side)) != 0) margins.State(side, BitConverter.ToUInt16(grpprl, operandAt + 4));
    }

    private DocBinaryFormattedDiskPages.PropertyRun? ParagraphRunOf(int cpStart, int cpEnd)
        => _pages.ParagraphRunAt(_pieces.FileOffsetOf(Math.Max(cpStart, cpEnd - 1)));

    /// <summary>
    /// Every section boundary CP (<see cref="DocBinarySectionTable.ReadBoundaryCps"/>, sorted): a 0x0C right before one is a section
    /// mark - the section's own start (<see cref="WordDocumentSection.Start"/>) covers that break - any other 0x0C a page break.
    /// </summary>
    public int[] SectionBoundaryCps { get; set; } = [];

    /// <summary>Rendering a table row's cells (outer or nested): page / column breaks and pagination attributes do not apply there.</summary>
    private bool _isInRow;

    /// <summary>
    /// A CP of the body itself: the main text, outside table rows and text boxes - where the paged view's page and column breaks and
    /// pagination attributes apply. Word ignores page / section breaks in a table (LibreOffice ww8par.cxx:3442-3444 #i1909) and a
    /// column break there (ww8par.cxx:3526 !m_nInTable); keeping a paragraph's lines together is ignored in a table too ([MS-DOC]
    /// note 148).
    /// </summary>
    private bool IsBodyAt(int cp) => _textBoxDepth == 0 && !_isInRow && cp < _mainTextEnd;

    /// <summary>The paragraph's pagination attributes (<see cref="DocBinaryParagraphPagination"/>): style chain, list level, PAPX, Prm -
    /// the order <see cref="ResolveParagraph"/> applies them in.</summary>
    private string? PaginationAttributes(int cpStart, int cpEnd, int styleIndex, WordParagraphFormatting formatting)
    {
        DocBinaryParagraphPagination flags = _styles.ResolveParagraphPagination(styleIndex);
        if (Lists.LevelOfParagraph(formatting.NumberingId, formatting.NumberingLevel) is { ParagraphGrpprl.Length: > 0 } level)
            flags = DocBinaryParagraphPaginationSprms.Apply(flags, level.ParagraphGrpprl, 0, level.ParagraphGrpprl.Length);
        if (ParagraphRunOf(cpStart, cpEnd) is { GrpprlLength: > 2 } papx)
        {
            (byte[] grpprl, int start, int length) = _pages.ExpandHugePapx(papx.Page, papx.GrpprlStart + 2, papx.GrpprlLength - 2);
            flags = DocBinaryParagraphPaginationSprms.Apply(flags, grpprl, start, length);
        }
        if (PrmGrpprlOfParagraph(cpStart, cpEnd) is { } prm) flags = DocBinaryParagraphPaginationSprms.Apply(flags, prm, 0, prm.Length);
        return DocBinaryParagraphPaginationSprms.Attributes(flags);
    }

    /// <summary>A row's pagination attributes for its &lt;tr&gt; (docs/paged-view/PAGINATION-CONTRACT.md §3); null when none. A header row
    /// counts only in the table's leading run of header rows ([MS-DOC] 2.6.3 sprmTTableHeader) - the paginator repeats that run.</summary>
    private static string? RowPaginationAttributes(in TableParagraphInfo row)
        => (row.IsCantSplit || !WordTableRowHeight.MaySplit(row.RowHeightTwips), row.IsHeaderRow) switch
        {
            (true, true) => "data-cant-split data-header-row",
            (true, false) => "data-cant-split",
            (false, true) => "data-header-row",
            _ => null,
        };

    /// <summary>
    /// A page break (0x0C that ends no section) or a column break (0x0E) in the body: a marker the paged view breaks at
    /// ([MS-DOC] 2.6.4 sprmSCcolumns: "An end-of-column character (0xE) at a particular CP specifies a manual column break";
    /// LibreOffice ww8par.cxx:3522-3534 and 3581-3583 - a column break in a single-column section is a page break, which the
    /// paginator decides). A 0x0C ends its block only as a section mark (<see cref="DocBinaryBlockScanner"/>); as a page break it
    /// stays in its paragraph and the marker sits where it is - the text after it goes on, on the new page.
    /// </summary>
    private string? BreakMarkerAt(char c, int cp)
    {
        if (!IsBodyAt(cp)) return null;
        if (c == '\u000E') return "<span class=\"column-break\"></span>";
        return Array.BinarySearch(SectionBoundaryCps, cp + 1) < 0 ? "<span class=\"page-break\"></span>" : null;
    }

    /// <summary>sprmTCellShd: one 10-byte Shd per cell (cvFore, cvBack, ipat) → each cell's background.</summary>
    private static string?[] CellShading(byte[] grpprl, int operandAt, int operandLength)
    {
        var shading = new string?[operandLength / 10];
        for (int cell = 0; cell < shading.Length; cell++)
        {
            int back = operandAt + cell * 10 + 4;
            if (grpprl[back + 3] == 0xFF) continue;                                   // auto
            string hex = $"{grpprl[back]:X2}{grpprl[back + 1]:X2}{grpprl[back + 2]:X2}";
            if (hex != "FFFFFF") shading[cell] = hex;
        }
        return shading;
    }

    /// <summary>sprmTTableBorders(80): six Brc (8 bytes) / Brc80 (4 bytes) - top, left, bottom, right, inside horizontal, inside vertical (LibreOffice ww8par2.cxx ProcessSprmTTableBorders, :1277-1311).</summary>
    private static string?[]? TableBorders(byte[] grpprl, int operandAt, int operandLength, int size)
    {
        if (operandLength < 6 * size) return null;
        var borders = new string?[6];
        for (int i = 0; i < 6; i++) borders[i] = BorderCssOf(grpprl, operandAt + i * size, size) ?? "none";
        return borders;
    }

    /// <summary>A Brc80 (4 bytes) or Brc (8 bytes) as CSS; null for brcType 0 (not set: LibreOffice ww8par2.cxx:2222-2246 takes the table's border then).</summary>
    private static string? BorderCssOf(byte[] grpprl, int at, int size)
    {
        if (at + size > grpprl.Length) return null;
        byte type = grpprl[at + (size == 4 ? 1 : 5)];
        if (type == 0) return null;
        return size == 4 ? DocBinaryPropertyModifiers.Brc80Css(grpprl, at) : DocBinaryPropertyModifiers.BrcCss(grpprl, at, 8);
    }

    /// <summary>The TC80s after the cell edges of a TDefTableOperand (20 bytes each: tcgrf, wWidth, brcTop / Left / Bottom / Right as Brc80); cells not saved stay empty (LibreOffice ReadDef: nFileCols).</summary>
    private static DocBinaryTableCell[] ReadCells(byte[] grpprl, int operandAt, int operandLength, int cellCount)
    {
        var cells = new DocBinaryTableCell[cellCount];
        int first = operandAt + 1 + (cellCount + 1) * 2;
        int saved = Math.Max(0, (operandLength - 1 - (cellCount + 1) * 2) / 20);
        for (int i = 0; i < cellCount; i++)
        {
            var cell = new DocBinaryTableCell();
            int at = first + i * 20;
            if (i < saved && at + 20 <= grpprl.Length)
            {
                cell.Flags = BitConverter.ToUInt16(grpprl, at);
                for (int side = 0; side < 4; side++) cell.Borders[side] = BorderCssOf(grpprl, at + 4 + side * 4, 4);
            }
            cells[i] = cell;
        }
        return cells;
    }

    /// <summary>A sprmTBrc*Cv: per cell a COLORREF (r, g, b, fAuto/0xFF); a cell with its own line on that side takes the colour.</summary>
    private static void ApplyBorderColors(DocBinaryTableCell[] cells, int side, byte[] grpprl, int at, int length)
    {
        for (int i = 0; i < cells.Length && (i + 1) * 4 <= length && at + i * 4 + 4 <= grpprl.Length; i++)
        {
            int color = at + i * 4;
            if (grpprl[color + 3] != 0 || cells[i].Borders[side] is not { } css || css == "none") continue;   // auto / nil: keep the ico colour
            int hash = css.LastIndexOf('#');
            if (hash < 0) continue;
            cells[i].Borders[side] = css.Substring(0, hash) + $"#{grpprl[color]:X2}{grpprl[color + 1]:X2}{grpprl[color + 2]:X2}";
        }
    }

    /// <summary>
    /// sprmTSetBrc80 / sprmTSetBrc: itcFirst, itcLim, the sides (bit 0 top, 1 left, 2 bottom, 3 right), then a Brc80 / Brc put on
    /// cells itcFirst..itcLim-1 (LibreOffice ww8par2.cxx ProcessSprmTSetBRC, :1208-1275).
    /// </summary>
    private static void SetCellBorders(DocBinaryTableCell[] cells, byte[] grpprl, int at, int length, bool isBrc80)
    {
        int size = isBrc80 ? 4 : 8;
        if (length < 3 + size) return;
        int firstCell = grpprl[at], limit = Math.Min((int)grpprl[at + 1], cells.Length);
        int sides = grpprl[at + 2];
        string? css = BorderCssOf(grpprl, at + 3, size);         // brcType 0 clears the side back to the table border (ww8par2.cxx:2226)
        for (int i = firstCell; i < limit; i++)
            for (int side = 0; side < 4; side++)
                if ((sides & (1 << side)) != 0) cells[i].Borders[side] = css;
    }

    /// <summary>TDefTableOperand: itcMac, then itcMac + 1 cell boundaries (rgdxaCenter) → widths.</summary>
    private static int[]? CellWidths(byte[] page, int operandAt, int operandLength)
    {
        if (operandLength < 3) return null;
        int cellCount = page[operandAt];
        if (cellCount <= 0 || operandAt + 1 + (cellCount + 1) * 2 > page.Length) return null;
        var widths = new int[cellCount];
        for (int i = 0; i < cellCount; i++)
            widths[i] = Math.Abs(BitConverter.ToInt16(page, operandAt + 1 + (i + 1) * 2) - BitConverter.ToInt16(page, operandAt + 1 + i * 2));
        return widths;
    }

    /// <param name="above">The paragraph right above this one, <paramref name="below"/> the one below (contextual spacing); null: none, a table, or a continuous section break between.</param>
    /// <param name="noteLabel">Inside a note body: the label its auto-number mark shows.</param>
    /// <param name="listLabel">The paragraph's list label from the index (counted at index time), shown before the text.</param>
    /// <param name="dropCapParagraph">The drop-cap frame paragraph before this one (Word keeps the initial in a paragraph of its own), drawn at its start.</param>
    public string Render(int cpStart, int cpEnd, (int start, int end)? above = null, (int start, int end)? below = null, string? noteLabel = null, string? listLabel = null,
                         (int cpStart, int cpEnd)? dropCapParagraph = null)
    {
        var html = new StringBuilder(512);
        DocBinaryFieldReader? outer = _fields;
        WordParagraphsAbove drawnAbove = default;                  // a block's own space is the view's
        if (_textBoxDepth == 0) _fields = NewFieldReader(cpStart, restore: true);
        AppendParagraph(html, cpStart, cpEnd, above, below, noteLabel, ref drawnAbove, listLabel, dropCapParagraph, isFirst: cpStart == 0);
        if (_textBoxDepth == 0) _fields = outer;
        return html.ToString();
    }

    /// <param name="drawnAbove">The paragraph drawn right above in the same cell, text box or note; this one after it.</param>
    private void AppendParagraph(StringBuilder html, int cpStart, int cpEnd, (int start, int end)? above, (int start, int end)? below, string? noteLabel, ref WordParagraphsAbove drawnAbove,
                                 string? listLabel = null, (int cpStart, int cpEnd)? dropCapParagraph = null, bool isFirst = false, bool isLast = false, bool hasFrames = false)
    {
        (WordParagraphFormatting formatting, int styleIndex) = ResolveParagraph(cpStart, cpEnd);
        formatting.IsHyphenated = IsAutoHyphenation && !formatting.IsAutoHyphenationSuppressed;
        bool IsSameList((int start, int end)? beside) => formatting.NumberingId > 0 && beside is { } one && ResolveParagraph(one.start, one.end).formatting.NumberingId == formatting.NumberingId;
        formatting.ResolveAutoSpacing(UsesLargerParagraphSpacing, isFirst, isLast, () => IsSameList(above), () => IsSameList(below));
        if (formatting.IsContextualSpacing)
            formatting.ResolveContextualSpacing(above is { } upper && StyleIndexOf(upper) == styleIndex, below is { } lower && StyleIndexOf(lower) == styleIndex, UsesLargerParagraphSpacing,
                                                () => ResolveParagraph(above!.Value.start, above.Value.end).formatting.IsContextualSpacing);
        // paragraphs of the same borders and indents right under each other stand in one box (LibreOffice frmtool.cxx SwBorderAttrs::JoinWithCmp; Word: borders-cell-groups-v1)
        if (formatting.BorderGroupKey is { } box)
        {
            bool IsInBox((int start, int end)? beside) => beside is { } one && ResolveParagraph(one.start, one.end).formatting.BorderGroupKey == box;
            (formatting.IsBorderJoinedAbove, formatting.IsBorderJoinedBelow) = (IsInBox(above), IsInBox(below));
        }
        WordParagraphsAbove outerAbove = drawnAbove;
        int paragraphStart = html.Length;
        if (above is null) drawnAbove = default;
        formatting.AddSpaceOf(drawnAbove.Of(formatting, hasFrames), UsesLargerParagraphSpacing);
        drawnAbove = drawnAbove.Then(formatting, hasFrames);
        if (formatting.Frame is { } frame && IsBodyAt(cpStart))
        {
            formatting.BodyFrame = frame;
            formatting.SharesFrame = above is { } before && frame.Equals(ResolveParagraph(before.start, before.end).formatting.Frame) || below is { } after && frame.Equals(ResolveParagraph(after.start, after.end).formatting.Frame);
            formatting.BodyFrameTextLeftPt = PageBox.TextLeftPt;
        }
        formatting.DefaultTabStopTwips = DefaultTabStopTwips;
        int headingLevel = _styles.HeadingLevelOf(styleIndex);
        string tag = _textBoxDepth > 0 ? "span" : headingLevel is >= 1 and <= 6 ? "h" + headingLevel : "p";

        bool outerRightToLeft = _isParagraphRightToLeft;
        string? attributes = formatting.ParagraphAttributes;
        if (IsBodyAt(cpStart) && PaginationAttributes(cpStart, cpEnd, styleIndex, formatting) is { } pagination)
            attributes = attributes is null ? pagination : attributes + " " + pagination;
        int tagStart = html.Length;
        WordParagraphLineBoxes? outerLineBoxes = _lineBoxes;           // a paragraph inside this one (a text box) keeps its own
        WordRunFormatting MarkLine()
        {
            // in a right-to-left paragraph the mark is drawn in the complex-script set: Word's empty para 2 of hon-yosef.doc (right
            // to left, David the complex-script font of a Calibri mark) is 14.7 pt high, David's line; the left-to-right separator
            // story's empty paragraph is Calibri's 18.25 pt (word-pdf.yml paragraphInfo and PDF)
            WordRunFormatting mark = ParagraphMarkFormatting(cpEnd, formatting.RunFormatting, _styles.ResolveParagraphStyle(styleIndex).RunFormatting);
            if (!formatting.IsRightToLeft || mark.UsesComplexScriptProperties) return mark;
            mark = mark.Clone();
            mark.IsRightToLeft = true;
            return mark;
        }
        _lineBoxes = new WordParagraphLineBoxes(formatting.RunFormatting, markOf: MarkLine);
        WordHtmlText.AppendOpenTag(html, tag, formatting.ToCss() + (_textBoxDepth > 0 ? "display:block;" : ""),
                                   _textBoxDepth > 0 ? "text-box-paragraph" : null, formatting.IsRightToLeft, attributes);
        _isParagraphRightToLeft = formatting.IsRightToLeft;
        WordRunFormatting styleBase = _styles.ResolveParagraphStyle(styleIndex).RunFormatting;
        if (listLabel is { Length: > 0 })
        {
            if (IsWord6) AppendWord6ListLabel(html, listLabel, formatting, ParagraphMarkFormatting(cpEnd, formatting.RunFormatting, styleBase), cpStart);
            else AppendListLabel(html, listLabel, formatting, ParagraphMarkFormatting(cpEnd, formatting.RunFormatting, styleBase));
        }
        if (dropCapParagraph is { } dropCap) AppendDropCap(html, dropCap.cpStart, dropCap.cpEnd, formatting.RunFormatting, noteLabel);
        DocBinaryFieldReader fields = _fields ??= NewFieldReader(cpStart, restore: _textBoxDepth == 0);
        _baselineShift = 0;
        if (fields.ReopenLink() is { } openLink) html.Append(openLink);   // a link field that runs on from the paragraph before
        int contentStart = html.Length;
        foreach ((WordRunFormatting runFormatting, string text, bool isSpecial, int runCp, uint? picture) in CharacterRuns(cpStart, cpEnd, formatting.RunFormatting, styleBase))
            AppendRunHtml(html, runFormatting, formatting.RunFormatting, text, isSpecial, runCp, fields, noteLabel, picture);
        if (fields.CloseLinkAtParagraphEnd()) html.Append("</a>");    // a link field that goes on past the paragraph
        if (WordLastLineHtml.EndsWithBreak(html, contentStart, out _)) _lineBoxes.NoteLastLine(html, MarkLine(), formatting.RunFormatting);
        // auto line spacing: a multiple of the largest single line of the text's faces (the mark's when it has none)
        _lineBoxes.Apply(html, tagStart, formatting);
        _lineBoxes = outerLineBoxes;
        bool isGone = below is not null && ParagraphMarkFormatting(cpEnd, formatting.RunFormatting, styleBase).IsHidden && !WordDrawnHtml.DrawsSomething(html.ToString(contentStart, html.Length - contentStart));
        html.Append("</").Append(tag).Append('>');
        if (_textBoxDepth > 0) _isParagraphRightToLeft = outerRightToLeft;
        // one whose text and mark are both hidden is not there, without a line and without its spaces (Word 16: scripts/word-hidden-paragraphs-probe.ps1); the last one before a table, and of a cell, stays
        if (isGone) { html.Length = paragraphStart; drawnAbove = outerAbove; }
    }

    /// <summary>
    /// The label drawn as Word does: the paragraph's character formatting plus the level's grpprlChpx, followed by its
    /// ixchFollow (LVLF, [MS-DOC] 2.9.150; LibreOffice ww8par3.cxx: 0 tab, 1 space, 2 nothing).
    /// </summary>
    private void AppendListLabel(StringBuilder html, string label, WordParagraphFormatting formatting, WordRunFormatting markFormatting)
    {
        DocBinaryListDefinitions.LevelDefinition? level = Lists.LevelOfParagraph(formatting.NumberingId, formatting.NumberingLevel);
        string? css = null;
        WordRunFormatting labelFormatting = markFormatting;
        if (level is { CharacterGrpprl.Length: > 0 })
        {
            labelFormatting = markFormatting.Clone();
            DocBinaryPropertyModifiers.ApplyCharacterSprms(labelFormatting, level.CharacterGrpprl, 0, level.CharacterGrpprl.Length, fonts: _styles.Fonts);
        }
        // Latin or complex-script set by the label's own characters and the paragraph's direction (WordListLabelScript)
        labelFormatting = WordListLabelScript.WithScript(labelFormatting, WordListLabelScript.UsesComplexScript(label, formatting.IsRightToLeft));
        if (level is { CharacterGrpprl.Length: > 0 } && DocBinaryPropertyModifiers.PictureBulletIndexIn(level.CharacterGrpprl, 0, level.CharacterGrpprl.Length) is { } pictureIndex
            && PictureBulletLocation(pictureIndex) is { } location && Pictures.Locate(location) is { } picture)
            label = WordListLabelHtml.PictureLabel(location.ToString(System.Globalization.CultureInfo.InvariantCulture), picture.widthPt, picture.heightPt);
        else if (level is { IsBullet: true })
        {
            (label, bool keepsFont) = WordSymbolFontBullet.Resolve(label, labelFormatting.FontName);
            if (!keepsFont)
            {
                if (ReferenceEquals(labelFormatting, formatting.RunFormatting) || ReferenceEquals(labelFormatting, markFormatting)) labelFormatting = labelFormatting.Clone();
                labelFormatting.FontName = formatting.RunFormatting.FontName;                 // the recoded bullet draws in the text's font
                labelFormatting.ComplexScriptFontName = formatting.RunFormatting.ComplexScriptFontName;
            }
        }
        if (!ReferenceEquals(labelFormatting, formatting.RunFormatting) || labelFormatting.HasBaselineShift) css = labelFormatting.ToCssInParagraph(formatting.RunFormatting);
        if (css is { Length: 0 }) css = null;
        WordListLabelSuffix suffix = level?.FollowCharacter switch { 1 => WordListLabelSuffix.Space, 2 => WordListLabelSuffix.Nothing, _ => WordListLabelSuffix.Tab };
        WordListLabelAlignment alignment = level?.Justification switch { 1 => WordListLabelAlignment.Center, 2 => WordListLabelAlignment.End, _ => WordListLabelAlignment.Start };
        int labelStart = html.Length;
        WordListLabelHtml.Append(html, label, css, suffix, formatting, DefaultTabStopTwips, alignment, legacy: level?.Legacy);
        _lineBoxes?.NoteListLabel(html, labelStart, labelFormatting);
    }

    /// <summary>
    /// A Word 6 / 95 label (<see cref="DocBinaryWord6Numbering"/>): the paragraph mark's character formatting under the ANLV's
    /// own (bold, italic, caps, strike, underline, colour, font, size), placed by its dxaIndent / dxaSpace / fHang.
    /// </summary>
    private void AppendWord6ListLabel(StringBuilder html, string label, WordParagraphFormatting formatting, WordRunFormatting markFormatting, int cpStart)
    {
        WordRunFormatting labelFormatting = markFormatting;
        WordListLabelLegacy? spacing = null;
        if (DocBinaryWord6Numbering.LabelLevelOf(formatting.Word6NumberingLevel, formatting.Word6Numbering, Word6OutlineAt?.Invoke(cpStart)) is { } anlv)
        {
            byte[] sprms = DocBinaryWord6Numbering.LabelCharacterSprms(anlv.source, anlv.at, _styles.Fonts.Count);
            if (sprms.Length > 0)
            {
                labelFormatting = markFormatting.Clone();
                DocBinaryPropertyModifiers.ApplyCharacterSprms(labelFormatting, sprms, 0, sprms.Length, fonts: _styles.Fonts);
            }
            spacing = DocBinaryWord6Numbering.LabelSpacing(anlv.source, anlv.at);
        }
        labelFormatting = WordListLabelScript.WithScript(labelFormatting, WordListLabelScript.UsesComplexScript(label, formatting.IsRightToLeft));
        string? css = ReferenceEquals(labelFormatting, formatting.RunFormatting) && !labelFormatting.HasBaselineShift ? null : labelFormatting.ToCssInParagraph(formatting.RunFormatting);
        if (css is { Length: 0 }) css = null;
        int labelStart = html.Length;
        WordListLabelHtml.Append(html, label, css, WordListLabelSuffix.Tab, formatting, DefaultTabStopTwips, legacy: spacing);
        _lineBoxes?.NoteListLabel(html, labelStart, labelFormatting);
    }

    /// <summary>
    /// The paragraph mark's character formatting: Word draws a list label in it (LibreOffice turns on
    /// APPLY_PARAGRAPH_MARK_FORMAT_TO_NUMBERING for .doc, ww8par.cxx:1955), under the level's grpprlChpx.
    /// </summary>
    private WordRunFormatting ParagraphMarkFormatting(int cpEnd, WordRunFormatting paragraphBase, WordRunFormatting styleBase)
    {
        foreach ((WordRunFormatting mark, _, _, _, _) in CharacterRuns(cpEnd - 1, cpEnd, paragraphBase, styleBase)) return mark;
        return paragraphBase;
    }

    private List<uint>? _pictureBullets;

    /// <summary>
    /// Picture bullet <paramref name="index"/>: the index-th inline picture of the paragraph holding the "_PictureBullets"
    /// bookmark, from the bookmark's start on (LibreOffice ww8par.cxx:5302-5334 collects the as-character pictures of that
    /// paragraph at or after the bookmark start, :5343-5348 picks the one the level names). Read once, on the first picture
    /// bullet: one paragraph's runs, its pictures' PICF offsets kept.
    /// </summary>
    private uint? PictureBulletLocation(int index)
    {
        if (_pictureBullets is null)
        {
            _pictureBullets = new List<uint>();
            if (Bookmarks.StartOf("_PictureBullets") is { } start)
            {
                int end = start, total = _pieces.TotalCharacterCount;
                const int Chunk = 1024;
                while (end < total)
                {
                    string text = _pieces.ReadText(end, Math.Min(total, end + Chunk));
                    int mark = text.IndexOf('\r');
                    if (mark >= 0) { end += mark; break; }
                    if (text.Length == 0) { end = total; break; }
                    end += text.Length;
                }
                var empty = new WordRunFormatting();
                foreach ((_, string text, bool isSpecial, _, uint? picture) in CharacterRuns(start, end, empty, empty))
                    if (isSpecial && picture is { } location)
                        foreach (char c in text)
                            if (c == '\u0001') _pictureBullets.Add(location);
            }
        }
        return index < _pictureBullets.Count ? _pictureBullets[index] : null;
    }

    /// <summary>
    /// The outer table rows of one block, each up to its row-end mark: one row, or the rows a cell merged down ties (<see cref="WordMergedRows"/>), drawn as one &lt;table&gt; with rowspans. Cells end at cell
    /// marks. Nested tables (sprmPItap &gt; 1) are drawn inside their cell, each a whole &lt;table&gt; as well.
    /// <paramref name="isFirstRow"/> / <paramref name="isLastRow"/>: the rows begin / end the table, which picks its outer or inside horizontal border (LibreOffice ww8par2.cxx:2226-2246).
    /// </summary>
    public string RenderRows(int cpStart, int cpEnd, bool isFirstRow = true, bool isLastRow = true)
    {
        DocBinaryFieldReader? outer = _fields;
        if (_textBoxDepth == 0) _fields = NewFieldReader(cpStart, restore: true);
        bool outerInRow = _isInRow;
        _isInRow = true;
        try { return RenderRowsWithFields(cpStart, cpEnd, isFirstRow, isLastRow); }
        finally { if (_textBoxDepth == 0) _fields = outer; _isInRow = outerInRow; }
    }

    /// <summary>A row while its table is read: the row-end paragraph's facts and its cells' HTML.</summary>
    private readonly record struct ReadRow(TableParagraphInfo Info, List<string> Cells);

    /// <summary>One table depth while a row is read: the cell being filled, the cells of its row so far, its finished rows.</summary>
    private sealed class TableDepth
    {
        public readonly StringBuilder Cell = new();
        public readonly List<string> Cells = new();
        public readonly List<ReadRow> Rows = new();
        public (int start, int end)? Above;                 // the paragraph before in the same cell
        public WordParagraphsAbove DrawnAbove;        // the last one drawn, that one where there is one
    }

    private string RenderRowsWithFields(int cpStart, int cpEnd, bool isFirstRow, bool isLastRow)
    {
        string text = _pieces.ReadText(cpStart, cpEnd);
        var paragraphs = new List<(int start, int end, char mark)>();
        int paragraphStart = cpStart;
        for (int i = 0; i < text.Length; i++)
        {
            if (text[i] is not ('\r' or CellOrRowMark)) continue;
            paragraphs.Add((paragraphStart, cpStart + i + 1, text[i]));
            paragraphStart = cpStart + i + 1;
        }
        if (paragraphs.Count == 0) return Render(cpStart, cpEnd);

        // Word 2000+ nesting (LibreOffice ww8par.cxx:2729-2733 TabRowSprm, :3686 tdf#106799): a paragraph's depth is sprmPItap;
        // a nested cell ends at sprmPFInnerTableCell, a nested row at sprmPFInnerTtp (which also ends its cell); an outer cell at
        // its cell mark. A nested table is complete when a paragraph of a shallower depth follows.
        var depths = new List<TableDepth> { new() };
        TableDepth DepthOf(int depth) { while (depths.Count < depth) depths.Add(new TableDepth()); return depths[depth - 1]; }
        void FlushDeeperThan(int depth)
        {
            for (int level = depths.Count; level > depth; level--)
            {
                TableDepth table = depths[level - 1];
                if (table.Cell.Length > 0 || table.Cells.Count > 0) CloseRow(table, default);
                if (table.Rows.Count == 0) continue;
                var nested = new StringBuilder(256);
                AppendNestedTable(nested, table.Rows);
                table.Rows.Clear();
                TableDepth holder = depths[level - 2];
                holder.Cell.Append(nested);
                holder.Above = null;
            }
        }
        for (int i = 0; i < paragraphs.Count; i++)
        {
            (int start, int end, char mark) = paragraphs[i];
            TableParagraphInfo info = ReadTableInfo(start, end);
            if (info.IsRowEnd) { FlushDeeperThan(1); CloseRow(depths[0], info); continue; }
            int depth = info.IsInTable || mark == CellOrRowMark ? info.Depth : 1;
            FlushDeeperThan(depth);
            TableDepth table = DepthOf(depth);
            if (depth > 1 && info.IsInnerRowEnd) { CloseRow(table, info); continue; }
            bool endsCell = depth > 1 ? info.IsInnerCellEnd : mark == CellOrRowMark;
            (int start, int end)? below = null;
            if (!endsCell && i + 1 < paragraphs.Count && (paragraphs[i + 1].start, paragraphs[i + 1].end) is var next
                && ReadTableInfo(next.start, next.end) is { IsRowEnd: false } nextInfo && (nextInfo.IsInTable || paragraphs[i + 1].mark == CellOrRowMark ? nextInfo.Depth : 1) == depth) below = next;
            AppendParagraph(table.Cell, start, end, table.Above, below, null, ref table.DrawnAbove, isFirst: table.Cell.Length == 0, isLast: endsCell);
            table.Above = (start, end);
            if (endsCell) { table.Cells.Add(table.Cell.ToString()); table.Cell.Clear(); table.Above = null; }
        }
        FlushDeeperThan(1);
        TableDepth outer = depths[0];
        if (outer.Cell.Length > 0 || outer.Cells.Count > 0 || outer.Rows.Count == 0) CloseRow(outer, ReadTableInfo(paragraphs[paragraphs.Count - 1].start, paragraphs[paragraphs.Count - 1].end));   // a row without its end mark

        var html = new StringBuilder(1024);
        AppendRowsTable(html, outer.Rows, isFirstRow, isLastRow);
        return html.ToString();
    }

    /// <summary>The rows of a block as its &lt;table&gt;, where the first of them stands.</summary>
    private void AppendRowsTable(StringBuilder html, List<ReadRow> rows, bool isFirstRow, bool isLastRow)
    {
        // the column order is the table's (sprmTFBiDi - LibreOffice ww8par2.cxx:1871-1872 m_bIsBiDi), not the row-end paragraph's direction
        TableParagraphInfo first = rows[0].Info;
        var body = new StringBuilder(1024);
        WordMergedRows.Grid? grid = null;
        if (rows.Count > 1)
        {
            grid = Lay(rows, out bool hasEdges);
            if (hasEdges)
            {
                int[] edges = first.CellEdgesTwips!;
                if (Math.Abs(grid.Start - edges[0]) > 3 || Math.Abs(grid.End - edges[first.Cells!.Length]) > 3)      // (another row goes further out)
                    first = first with { RowWidthTwips = grid.End - grid.Start, LeftEdgeTwips = (first.LeftEdgeTwips ?? 0) + grid.Start - edges[0] };
                WordMergedRows.AppendColumns(body, grid);
            }
        }
        WordRowLines lines = AppendRows(body, rows, grid, isFirstRow, isLastRow, hasRowAttributes: true);
        WordHtmlText.AppendOpenTag(html, "table", "table-layout:fixed;" + RowPlacementCss(first) + lines.Css, "table-row", first.IsRightToLeft);
        html.Append(body).Append("</table>");
    }

    /// <summary>A row ends: its open cell is closed (a row-end mark ends its cell too) and the row waits for the rest of its table.</summary>
    private static void CloseRow(TableDepth table, TableParagraphInfo info)
    {
        if (table.Cell.Length > 0) { table.Cells.Add(table.Cell.ToString()); table.Cell.Clear(); }
        table.Rows.Add(new ReadRow(info, new List<string>(table.Cells)));
        table.Cells.Clear();
        table.Above = null;
    }

    /// <summary>
    /// The cells of a row by its definition (sprmTDefTable): fFirstMerged + fMerged are one cell (LibreOffice ww8par2.cxx MergeCells), fVertRestart begins a cell merged down, fVertMerge alone goes on in one.
    /// Null: the definition does not say where they stand.
    /// </summary>
    internal static List<WordRowCell>? CellsOf(in TableParagraphInfo row)
    {
        if (row is not { Cells: { } cells, CellEdgesTwips: { } edges } || edges.Length <= cells.Length) return null;
        var found = new List<WordRowCell>(cells.Length);
        for (int i = 0, end; i < cells.Length; i = end)
        {
            end = CellsTogether(cells, i);
            found.Add(new WordRowCell(i, edges[i], edges[end], cells[i].IsVerticalRestart, cells[i].ContinuesAbove, end - i));
        }
        return found;
    }

    /// <summary>The cell after those merged across with cell <paramref name="first"/>.</summary>
    private static int CellsTogether(DocBinaryTableCell[]? cells, int first)
    {
        int end = first + 1;
        while (cells is not null && end < cells.Length && cells[end].ContinuesBefore) end++;
        return end;
    }

    /// <summary>The rows on one set of columns; <paramref name="hasEdges"/> false: a row's definition does not say where its cells stand (or gives one no width), and they are counted off.</summary>
    private static WordMergedRows.Grid Lay(List<ReadRow> rows, out bool hasEdges)
    {
        var placed = rows.Select(row => CellsOf(row.Info) is { } cells && row.Cells.Count <= row.Info.Cells!.Length && cells.All(cell => cell.End - cell.Start > 3) ? cells : null).ToList();
        hasEdges = placed.All(cells => cells is not null);
        return WordMergedRows.Lay(hasEdges ? placed! : rows.Select(row => CountedCells(row)).ToList());
    }

    private const int CountedCellWidth = 1000;

    private static List<WordRowCell> CountedCells(in ReadRow row)
    {
        DocBinaryTableCell[]? cells = row.Info.Cells;
        var found = new List<WordRowCell>();
        for (int i = 0, end; i < Math.Max(cells?.Length ?? 0, row.Cells.Count); i = end)
        {
            end = CellsTogether(cells, i);
            DocBinaryTableCell? cell = cells is not null && i < cells.Length ? cells[i] : null;
            found.Add(new WordRowCell(i, i * CountedCellWidth, end * CountedCellWidth, cell is { IsVerticalRestart: true }, cell is { ContinuesAbove: true }, end - i));
        }
        return found;
    }

    /// <summary>A nested table, all its rows read: one &lt;table&gt;.</summary>
    private void AppendNestedTable(StringBuilder html, List<ReadRow> rows)
    {
        WordHtmlText.AppendOpenTag(html, "table", "table-layout:fixed;", "nested-table", rows[0].Info.IsRightToLeft);
        WordMergedRows.Grid grid = Lay(rows, out bool hasEdges);
        if (hasEdges && !grid.IsAlike) WordMergedRows.AppendColumns(html, grid);
        AppendRows(html, rows, grid, isFirstRow: true, isLastRow: true, hasRowAttributes: false);
        html.Append("</table>");
    }

    /// <summary>The &lt;tr&gt;s; <paramref name="grid"/> null: one row, which stands alone. Returns the lines over the first and under the last.</summary>
    private WordRowLines AppendRows(StringBuilder html, List<ReadRow> rows, WordMergedRows.Grid? grid, bool isFirstRow, bool isLastRow, bool hasRowAttributes)
    {
        var lines = new WordRowLines();
        var underMerge = new WordRowsUnderMerge();
        for (int r = 0; r < rows.Count; r++)
        {
            int rowOpenAt = html.Length;
            WordTableRowHeight.AppendRowOpen(html, rows[r].Info.RowHeightTwips);
            if (hasRowAttributes && RowPaginationAttributes(rows[r].Info) is { } attributes) html.Insert(rowOpenAt + "<tr".Length, " " + attributes);
            WordMergedRows.Place[] places = grid?.Rows[r] ?? WordMergedRows.Alone(CountedCells(rows[r]));
            underMerge.BeginRow();
            foreach (WordMergedRows.Place place in places) underMerge.Cell(place.Rows);
            AppendRowCells(html, rows, r, places, isFirstRow, isLastRow, ref lines);
            underMerge.EndRow(html, rowOpenAt, hasHeight: rows[r].Info.RowHeightTwips != 0);
            html.Append("</tr>");
        }
        return lines;
    }

    /// <summary>
    /// The &lt;td&gt;s of row <paramref name="r"/> from its definition (LibreOffice ww8par2.cxx WW8TabDesc): widths from the cell edges, the text of the cells merged into another dropped, fill
    /// (sprmTCellShd), vertical alignment (TC vertAlign, :3116-3130), borders: the cell's own (TC brc*, sprmTSetBrc), else the table's for that side - outer top / bottom on the table's first /
    /// last row, else inside horizontal; outer left / right on the first / last cell, else inside vertical (:2222-2246). The line under a cell merged down is its last cell's.
    /// </summary>
    private void AppendRowCells(StringBuilder html, List<ReadRow> rows, int r, WordMergedRows.Place[] places, bool isFirstRow, bool isLastRow, ref WordRowLines lines)
    {
        TableParagraphInfo row = rows[r].Info;
        DocBinaryTableCell[]? cells = row.Cells;
        int count = Math.Max(cells?.Length ?? 0, rows[r].Cells.Count);
        foreach (WordMergedRows.Place place in places)
        {
            int i = place.Index, last = CellsTogether(cells, i) - 1;
            DocBinaryTableCell? cell = cells is not null && i < cells.Length ? cells[i] : null;
            var css = new StringBuilder();
            if (row.CellEdgesTwips is { } edges && last + 1 < edges.Length)
            {
                int width = Math.Abs(edges[last + 1] - edges[i]);
                if (width > 0) css.Append("width:").Append(WordParagraphFormatting.TwipsToPt(width)).Append("pt;");
            }
            else if (row.CellWidthsTwips is { } widths && i < widths.Length && widths[i] > 0)
                css.Append("width:").Append(WordParagraphFormatting.TwipsToPt(widths[i])).Append("pt;");
            if (row.CellShadingHex is { } shading && i < shading.Length && shading[i] is { } fill)
                css.Append("background:").Append(WordHtmlColor.Css(fill)).Append(';');
            (row.CellMargins is { } own && i < own.Length ? own[i].Over(row.Margins) : row.Margins).AppendCss(css);
            if (cell is { VerticalAlignment: 1 or 2 } aligned) css.Append("vertical-align:").Append(aligned.VerticalAlignment == 1 ? "middle" : "bottom").Append(';');
            if (DocxTableFormatting.TextDirectionCss(cell?.TextDirectionName) is { } direction) css.Append(direction);
            TableParagraphInfo lastRow = rows[place.LastRow].Info;
            if (HasBorders(row) || HasBorders(lastRow))
            {
                string?[] table = row.DefaultBorders ?? new string?[6], lastTable = lastRow.DefaultBorders ?? new string?[6];
                DocBinaryTableCell? endCell = cells is not null && last < cells.Length ? cells[last] : cell;
                DocBinaryTableCell? lowest = lastRow.Cells is { } lowestCells && place.LastIndex < lowestCells.Length ? lowestCells[place.LastIndex] : cell;
                bool isFirstCell = i == 0, isLastCell = last >= count - 1, endsTable = isLastRow && place.LastRow == rows.Count - 1;
                static string Side(string? own, string? fallback) => own ?? fallback ?? "none";
                string over = Side(cell?.Borders[DocBinaryTableCell.Top], isFirstRow && r == 0 ? table[0] : table[4]);
                string under = Side(lowest?.Borders[DocBinaryTableCell.Bottom], endsTable ? lastTable[2] : lastTable[4]);
                lines.Add(r == 0 ? over : null, place.LastRow == rows.Count - 1 ? under : null);
                css.Append("border-top:").Append(over).Append(";border-bottom:").Append(under).Append(';');
                css.Append("border-left:").Append(Side(cell?.Borders[DocBinaryTableCell.Left], isFirstCell ? table[1] : table[5])).Append(';');
                css.Append("border-right:").Append(Side(endCell?.Borders[DocBinaryTableCell.Right], isLastCell ? table[3] : table[5])).Append(';');
            }
            WordMergedRows.AppendGaps(html, place);
            html.Append("<td");
            if (place.Columns > 1) html.Append(" colspan=\"").Append(place.Columns.ToString(System.Globalization.CultureInfo.InvariantCulture)).Append('"');
            if (place.Rows > 1) html.Append(" rowspan=\"").Append(place.Rows.ToString(System.Globalization.CultureInfo.InvariantCulture)).Append('"');
            if (css.Length > 0) html.Append(" style=\"").Append(css).Append('"');
            html.Append('>');
            if (i < rows[r].Cells.Count) WordTableRowHeight.AppendCellContent(html, rows[r].Cells[i], place.Rows == 1 ? row.RowHeightTwips : WordMergedRows.HeightOver(rows.Skip(r).Take(place.Rows).Select(one => one.Info.RowHeightTwips)));
            html.Append("</td>");
        }
    }

    /// <summary>A row that names no border has no lines (Word 16: scripts/word-borderless-tables-probe.ps1; LibreOffice the same).</summary>
    private static bool HasBorders(in TableParagraphInfo row) => row.DefaultBorders is not null || (row.Cells?.Any(cell => cell.Borders.Any(border => border is not null)) ?? false);

    /// <summary>
    /// Where a row sits: its width is sprmTTableWidth in twips (ftsWidth 3), else its cell boundaries' span; its first boundary (after sprmTDxaLeft) is the indent from the margin at its own start, the right one
    /// for a right-to-left row (sprmTFBiDi). Word 16 so (scripts/word-rtl-rows-probe.ps1); LibreOffice ww8par2.cxx WW8TabDesc takes sprmTJc90 alone, the paper's side.
    /// </summary>
    private string RowPlacementCss(TableParagraphInfo row)
    {
        int width = Math.Max(0, row.RowWidthTwips ?? 0), indent = row.LeftEdgeTwips ?? 0;
        string css = width > 0 ? "width:" + WordParagraphFormatting.TwipsToPt(width) + "pt;" : "";
        return css + row.Justification switch
        {
            1 or 3 => "margin-inline:auto;" + WordTableSides.Centered(width, ColumnWidthPt),
            2 => "margin-inline-start:auto;" + WordTableSides.AtEnd(width, ColumnWidthPt),
            _ => WordTableSides.StartCss(indent) + WordTableSides.AtStart(width, indent, ColumnWidthPt),
        };
    }

    /// <summary>A footnote/endnote body: its paragraphs; the leading auto-number mark shows <paramref name="label"/>.</summary>
    public string RenderNote(int textStartCp, int textEndCp, string label)
    {
        DocBinaryFieldReader? outer = _fields;
        _fields = NewFieldReader(textStartCp, restore: false);
        try { return RenderNoteWithFields(textStartCp, textEndCp, label); }
        finally { _fields = outer; }
    }

    private string RenderNoteWithFields(int textStartCp, int textEndCp, string label)
    {
        var html = new StringBuilder(256);
        string text = _pieces.ReadText(textStartCp, textEndCp);
        int paragraphStart = textStartCp;
        (int start, int end)? above = null;
        WordParagraphsAbove drawnAbove = default;
        for (int i = 0; i < text.Length; i++)
        {
            if (text[i] != '\r' && i != text.Length - 1) continue;
            int end = textStartCp + i + 1, next = i + 1 < text.Length ? text.IndexOf('\r', i + 1) : -1;
            (int start, int end)? below = i + 1 < text.Length ? (end, next < 0 ? textEndCp : textStartCp + next + 1) : null;
            AppendParagraph(html, paragraphStart, end, above, below, label, ref drawnAbove, isFirst: html.Length == 0);
            (above, paragraphStart) = ((paragraphStart, end), end);
        }
        return html.ToString();
    }

    /// <summary>
    /// The search's view of [cpStart, cpEnd): the text Word shows (field codes hidden, results kept), a tab a space,
    /// paragraph / cell / row / line / page marks separators, other control characters (note references, pictures) dropped.
    /// </summary>
    /// <summary>Feeds a CP range's text to the matcher, read from the piece table (notes, text boxes; the golden reference for the body's one-pass search).</summary>
    /// <param name="isBlock">A main-text block: the fields open at its start are rebuilt, as the renderer does.</param>
    /// <param name="noteMark">A note's text: the label its own mark (0x02) shows, as <see cref="RenderNote"/> draws it; null elsewhere.</param>
    public void FeedSearchText(int cpStart, int cpEnd, WordDocumentSearchMatcher matcher, bool isBlock = false, string? noteMark = null)
        => FeedSearchCharacters(_pieces.ReadText(cpStart, cpEnd).AsSpan(), cpStart, matcher, isBlock, noteMark);

    /// <summary>
    /// Feeds one block's (or note's) characters to the matcher through the renderer's field reader: what shows is read (a
    /// cached result once, a computed one instead of a missing / recomputed one), codes, page placeholders and hidden
    /// fields are not; tabs as spaces, marks as separators. The characters' pictures (form-field data) are not known here:
    /// a form field's state comes from its FFData only when rendered - a checkbox is not text either way; a drop-down's
    /// shown entry is searched only through its cached result.
    /// </summary>
    public void FeedSearchCharacters(ReadOnlySpan<char> text, int cpStart, WordDocumentSearchMatcher matcher, bool isBlock, string? noteMark = null)
    {
        DocBinaryFieldReader fields = NewFieldReader(cpStart, restore: isBlock);
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            DocBinaryFieldReader.Step step = fields.Consume(c, cpStart + i, null);
            if (step.Output is { Text: { } shown, IsSearchable: true }) matcher.Feed(shown.AsSpan());
            if (step.IsConsumed) continue;
            if (c >= ' ') matcher.Feed(c);
            else if (c == '\t') matcher.Feed(' ');
            else if (c == AutoNumberedNoteMark && noteMark is not null) matcher.Feed(noteMark.AsSpan());   // a note's own mark: its label, as drawn
            else if (c is '\r' or '\u0007' or '\u000B' or '\u000C' or AutoNumberedNoteMark) matcher.Separator();   // a note's mark is drawn here: a match never crosses it
            else if (c == '\u0001' && DataLocationAt(cpStart + i) is { } location && !IsHiddenAt(cpStart + i, ParagraphEndAfter(text, i, cpStart)))   // hidden: not drawn (AppendRunHtml), so not searched
            {
                if (EquationOf(location) is { } equation) FeedEquationText(equation, matcher);     // a picture of an equation: its text is shown (AppendPicture), so searched
                else if (ObjectIdBefore(cpStart + i) is { } objectId && Charts?.Invoke(objectId) is { } chart && Pictures.Locate(location) is not null)   // drawn only where its preview box is known (AppendPicture)
                    foreach (string chartText in chart.Texts()) { matcher.Separator(); matcher.Feed(chartText.AsSpan()); matcher.Separator(); }
            }
        }
    }

    /// <summary>The CP just after the paragraph mark (or cell mark) at or after <paramref name="i"/> in the fed text; the text's end when there is none.</summary>
    private static int ParagraphEndAfter(ReadOnlySpan<char> text, int i, int cpStart)
    {
        for (int k = i; k < text.Length; k++)
            if (text[k] is '\r' or '\u0007') return cpStart + k + 1;
        return cpStart + text.Length;
    }

    /// <summary>Whether the character at <paramref name="cp"/> is hidden (sprmCFVanish) as the renderer resolves it: paragraph style, character style, direct formatting.</summary>
    private bool IsHiddenAt(int cp, int paragraphEnd)
    {
        // the whole paragraph's range: in a fast-saved file the paragraph's Prm is the one of the piece holding its mark (PrmGrpprlOfParagraph)
        (WordParagraphFormatting paragraph, int styleIndex) = ResolveParagraph(cp, paragraphEnd);
        WordRunFormatting styleBase = _styles.ResolveParagraphStyle(styleIndex).RunFormatting;
        foreach ((WordRunFormatting formatting, _, _, _, _) in CharacterRuns(cp, cp + 1, paragraph.RunFormatting, styleBase)) return formatting.IsHidden;
        return false;
    }

    /// <summary>An equation's text (its m:t, as the renderer shows them) to the matcher.</summary>
    internal static void FeedEquationText(System.Xml.Linq.XElement equation, WordDocumentSearchMatcher matcher)
    {
        matcher.Feed(WordOfficeMathHtml.SearchText(equation).AsSpan());
    }

    /// <summary>Text with no fields to follow (a WordArt string): tabs as spaces, marks as separators.</summary>
    public static void FeedLiteralSearchCharacters(ReadOnlySpan<char> text, WordDocumentSearchMatcher matcher)
    {
        foreach (char c in text)
        {
            if (c >= ' ') matcher.Feed(c);
            else if (c == '\t') matcher.Feed(' ');
            else if (c is '\r' or '\u0007' or '\u000B' or '\u000C') matcher.Separator();
        }
    }

    public string PlainText(int cpStart, int cpEnd)
    {
        var text = new StringBuilder();
        DocBinaryFieldReader fields = NewFieldReader(cpStart, restore: false);
        string characters = _pieces.ReadText(cpStart, cpEnd);
        for (int i = 0; i < characters.Length; i++)
        {
            char c = characters[i];
            DocBinaryFieldReader.Step step = fields.Consume(c, cpStart + i, null);
            if (step.Output.Text is { } shown) text.Append(shown);
            if (step.IsConsumed) continue;
            if (c >= ' ' || c == '\t') text.Append(c == '\t' ? ' ' : c);
        }
        return text.ToString().Trim();
    }

    /// <summary>
    /// The data location (sprmCPicLocation 0x6A03) of the character at <paramref name="cp"/>, whatever sprmCFData / sprmCFOle2 say:
    /// a form field's 0x01 carries sprmCFData with the location of its FFData (LibreOffice ww8par3.cxx:2063-2080 reads the
    /// location the same way, sprm 0x6A03, for form fields); null when none.
    /// </summary>
    internal uint? DataLocationAt(int cp) => CharacterLocationAt(cp, 0x6A03, requiresObject: false);

    /// <summary>
    /// The ObjectPool storage id of an embedded object whose preview picture is the 0x01 at <paramref name="cp"/>: the field
    /// separator 0x14 just before it (Word writes EMBED fields so: 0x13 code 0x14 0x01 0x15) carries sprmCFOle2 and a
    /// sprmCPicLocation that is the storage id (checked on Word 16's .doc: 0x6A03 = 1855890659 = "_1855890659"); LibreOffice
    /// keeps that location as the object's when fOle2 is set (ww8par6.cxx:2951-2989 Read_Obj / Read_PicLoc) and opens
    /// "_" + it (ww8par4.cxx:342). Null when there is none.
    /// </summary>
    internal uint? ObjectIdBefore(int cp)
    {
        if (cp <= 0 || Charts is null || _pieces.ReadText(cp - 1, cp) != "\u0014") return null;
        return CharacterLocationAt(cp - 1, 0x6A03, requiresObject: true);
    }

    private uint? CharacterLocationAt(int cp, ushort sprm, bool requiresObject)
    {
        foreach ((DocBinaryPieceTable.Piece piece, int segmentStart, _) in _pieces.SegmentsOf(cp, cp + 1))
        {
            uint? location = null;
            bool isObject = false;
            if (_pages.CharacterRunAt(piece.FileOffsetOf(segmentStart)) is { GrpprlLength: > 0 } direct)
            {
                location = DocBinaryPropertyModifiers.LocationIn(direct.Page, direct.GrpprlStart, direct.GrpprlLength, sprm);
                isObject = DocBinaryPropertyModifiers.PictureCharacterIn(direct.Page, direct.GrpprlStart, direct.GrpprlLength).isObject;
            }
            if (piece.PrmGrpprl is { } prm)
            {
                if (DocBinaryPropertyModifiers.LocationIn(prm, 0, prm.Length, sprm) is { } prmLocation) location = prmLocation;
                isObject |= DocBinaryPropertyModifiers.PictureCharacterIn(prm, 0, prm.Length).isObject;
            }
            return requiresObject && !isObject ? null : location;
        }
        return null;
    }

    private IEnumerable<(WordRunFormatting formatting, string text, bool isSpecial, int cp, uint? picture)> CharacterRuns(
        int cpStart, int cpEnd, WordRunFormatting paragraphBase, WordRunFormatting styleBase)
    {
        foreach ((DocBinaryPieceTable.Piece piece, int segmentStart, int segmentEnd) in _pieces.SegmentsOf(cpStart, cpEnd))
        {
            int cp = segmentStart;
            while (cp < segmentEnd)
            {
                uint fc = piece.FileOffsetOf(cp);
                DocBinaryFormattedDiskPages.PropertyRun? run = _pages.CharacterRunAt(fc);
                int runEndCp = segmentEnd;
                if (run is { } chpx && chpx.FcEnd > fc)
                    runEndCp = Math.Min(segmentEnd, cp + (int)((chpx.FcEnd - fc) / (uint)piece.BytesPerCharacter));
                if (runEndCp <= cp) runEndCp = cp + 1;

                WordRunFormatting formatting = paragraphBase.Clone();
                bool isSpecial = false;
                char? symbol = null;
                uint? picture = null;
                bool isObject = false;
                if (run is { GrpprlLength: > 0 } direct)
                {
                    int? characterStyle = DocBinaryPropertyModifiers.StyleIndexIn(direct.Page, direct.GrpprlStart, direct.GrpprlLength);
                    if (characterStyle is { } index && _styles[index] is { IsParagraphStyle: false } style)
                        DocBinaryPropertyModifiers.ApplyCharacterSprms(formatting, style.CharacterGrpprl, 0, style.CharacterGrpprl.Length, styleBase, _styles.Fonts);
                    DocBinaryPropertyModifiers.ApplyCharacterSprms(formatting, direct.Page, direct.GrpprlStart, direct.GrpprlLength, styleBase, _styles.Fonts);
                    isSpecial = DocBinaryPropertyModifiers.HasSpecialCharacterFlag(direct.Page, direct.GrpprlStart, direct.GrpprlLength);
                    symbol = DocBinaryPropertyModifiers.SymbolCharacterIn(direct.Page, direct.GrpprlStart, direct.GrpprlLength);
                    (picture, isObject) = DocBinaryPropertyModifiers.PictureCharacterIn(direct.Page, direct.GrpprlStart, direct.GrpprlLength);
                }
                if (piece.PrmGrpprl is { } prm)             // fast-saved files: the piece's Prm applies after the CHPX ([MS-DOC] §2.4.6.2)
                {
                    DocBinaryPropertyModifiers.ApplyCharacterSprms(formatting, prm, 0, prm.Length, styleBase, _styles.Fonts);
                    isSpecial |= DocBinaryPropertyModifiers.HasSpecialCharacterFlag(prm, 0, prm.Length);
                    symbol ??= DocBinaryPropertyModifiers.SymbolCharacterIn(prm, 0, prm.Length);
                    (uint? prmPicture, bool prmObject) = DocBinaryPropertyModifiers.PictureCharacterIn(prm, 0, prm.Length);
                    picture = prmPicture ?? picture;
                    isObject |= prmObject;
                }
                string runText = _pieces.ReadText(cp, runEndCp);
                if (symbol is { } symbolCharacter) runText = new string(symbolCharacter, runText.Length);   // sprmCSymbol replaces the placeholder
                yield return (formatting, runText, isSpecial, cp, isObject ? null : picture);
                cp = runEndCp;
            }
        }
    }

    /// <summary>
    /// The drop-cap frame paragraph's runs inside a drop-cap span at the start of the text paragraph (LibreOffice ww8par.cxx
    /// m_bDropCap / m_xPreviousNode joins the two the same way). The runs keep font and color; the size and raised position
    /// Word gives them to fill the frame are dropped (ww8par.cxx: "reset the font size and text position for the dropcap").
    /// </summary>
    private void AppendDropCap(StringBuilder html, int cpStart, int cpEnd, WordRunFormatting paragraphBase, string? noteLabel)
    {
        (WordParagraphFormatting dropCap, int styleIndex) = ResolveParagraph(cpStart, cpEnd);
        WordDropCapHtml.Open(html, dropCap);
        DocBinaryFieldReader? outer = _fields;
        DocBinaryFieldReader fields = _fields = NewFieldReader(cpStart, restore: _textBoxDepth == 0);
        WordRunFormatting styleBase = _styles.ResolveParagraphStyle(styleIndex).RunFormatting;
        WordParagraphLineBoxes? paragraphLines = _lineBoxes;
        _lineBoxes = null;                                                     // the initial sets no line of the paragraph (.drop-cap line-height 1)
        foreach ((WordRunFormatting runFormatting, string text, bool isSpecial, int runCp, uint? picture) in CharacterRuns(cpStart, cpEnd, dropCap.RunFormatting, styleBase))
        {
            runFormatting.FontSizeHalfPoints = paragraphBase.FontSizeHalfPoints;
            runFormatting.ComplexScriptFontSizeHalfPoints = paragraphBase.ComplexScriptFontSizeHalfPoints;
            runFormatting.PositionHalfPoints = 0;
            // (nor raised by the paragraph's own superscript)
            if (paragraphBase.IsSuperscript || paragraphBase.IsSubscript) runFormatting.IsSuperscript = runFormatting.IsSubscript = false;
            AppendRunHtml(html, runFormatting, paragraphBase, text, isSpecial, runCp, fields, noteLabel, picture);
        }
        _lineBoxes = paragraphLines;
        if (fields.CloseLinkAtParagraphEnd()) html.Append("</a>");
        _fields = outer;
        _baselineShift = 0;
        WordDropCapHtml.Close(html);
    }

    /// <summary>The line heights of the paragraph being written's runs (<see cref="WordParagraphLineBoxes"/>).</summary>
    private WordParagraphLineBoxes? _lineBoxes;

    private void AppendRunHtml(StringBuilder html, WordRunFormatting formatting, WordRunFormatting paragraphBase,
                               string text, bool isSpecial, int runCp, DocBinaryFieldReader fieldState, string? noteLabel, uint? picture = null)
    {
        var visible = new StringBuilder(text.Length);
        string? eastAsianFont = WordEastAsianText.SwitchCss(formatting);
        int eastAsianSpanEnd = -1;
        string css = formatting.ToCssInParagraph(paragraphBase) + WordHtmlText.RunDirectionCss(formatting.IsRightToLeft, _isParagraphRightToLeft) + BaselineShiftCss;
        void Flush()
        {
            if (visible.Length == 0) return;
            string shown = visible.ToString();
            bool isLine = !formatting.IsHidden && !string.IsNullOrWhiteSpace(shown);
            int styleAt = -1;
            if (css.Length > 0) { html.Append("<span style=\""); styleAt = html.Length; html.Append(css).Append("\">"); }
            int textStart = html.Length;
            WordHtmlText.AppendScaled(html, WordHtmlText.WithWordScriptShaping(shown), formatting.CharacterScalePercent);
            if (isLine) _lineBoxes?.Note(formatting, styleAt, textStart, html.Length, css.Contains("line-height"));
            else if (!formatting.IsHidden) _lineBoxes?.NoteSpace(styleAt, css.Contains("line-height"));
            if (css.Length > 0) html.Append("</span>");
            visible.Clear();
            eastAsianSpanEnd = -1;
        }
        // the drawing of a SHAPE field is a letter of its line, whatever its anchor says (LibreOffice ww8par.hxx IsInlineEscherHack, ww8graf.cxx ProcessEscherAlign: FLY_AS_CHAR)
        WordPictureLayout InShapeField(WordPictureLayout layout) => fieldState.IsInShapeResult ? layout with { Wrap = WordPictureWrap.Inline } : layout;
        int nextBookmark = Bookmarks.FirstAtOrAfter(runCp);
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            while (nextBookmark < Bookmarks.StartCps.Length && Bookmarks.StartCps[nextBookmark] == runCp + i)
            {
                Flush();
                html.Append("<span class=\"bookmark\" id=\"").Append(WordHtmlText.Encode(DocxHtml.DocxBlockHtmlRenderer.BookmarkElementId(Bookmarks.Names[nextBookmark++]))).Append("\"></span>");
            }
            DocBinaryFieldReader.Step step = fieldState.Consume(c, runCp + i, isSpecial ? picture : null);
            if (step.IsConsumed)
            {
                if (step.LinkClose) { Flush(); html.Append("</a>"); }
                if (step.LinkOpen is { } linkOpen) { Flush(); html.Append(linkOpen); }
                if (step.Output.BaselineShiftPt != 0)
                {
                    // the text after an ADVANCE \u / \d: a new span from here on
                    Flush();
                    _baselineShift += step.Output.BaselineShiftPt;
                    css = formatting.ToCssInParagraph(paragraphBase) + WordHtmlText.RunDirectionCss(formatting.IsRightToLeft, _isParagraphRightToLeft) + BaselineShiftCss;
                }
                if (step.Output.Text is not null || step.Output.Html is not null)
                {
                    // a computed result or placeholder, in the run's formatting, in the field's link when no link is open
                    if (step.OutputLink is { } outputLink) { Flush(); html.Append(outputLink); }
                    if (step.Output.Html is { } markup)
                    {
                        Flush();
                        int outputStart = html.Length;
                        // (in a paragraph whose style raises its text: no span of the run stands around it)
                        string raise = paragraphBase.HasBaselineShift ? formatting.BaselineShiftCss : "";
                        if (raise.Length > 0) html.Append("<span style=\"").Append(raise).Append("\">");
                        html.Append(WithNoteMarks(markup, step.OutputNoteCps));
                        if (raise.Length > 0) html.Append("</span>");
                        if (!formatting.IsHidden) _lineBoxes?.Note(formatting, -1, outputStart, html.Length, css.Contains("line-height"));
                    }
                    else visible.Append(WordHtmlText.Encode(step.Output.Text!));
                    if (step.OutputLink is not null) { Flush(); html.Append("</a>"); }
                }
                // marks of notes in a field code the field's HTML did not place (any field but an EQ): Word 16 draws none
                // (note-in-field-keyword-v1.doc.pdf); each field's own come with its step and the rest are dropped, numbers kept
                continue;
            }
            switch (c)
            {
                case '\u000C' or '\u000E' when BreakMarkerAt(c, runCp + i) is { } marker:
                    Flush();
                    html.Append(marker);
                    continue;
                case '\r': case CellOrRowMark: case '\u000C': case '\u000E': continue;   // paragraph / cell / section / column marks
                case '\t': visible.Append('\t'); continue;
                case '\u000B': visible.Append("<br>"); continue;
                case '\u001E': visible.Append('‑'); continue;
                case '\u001F': visible.Append('­'); continue;
                case '\u0001' when isSpecial && fieldState.IsInShapeResult && !(i + 1 < text.Length && text[i + 1] == '\u0001'): continue;
                case '\u0001' when isSpecial && picture is { } location:
                    Flush();
                    if (!formatting.IsHidden) AppendPicture(html, location, runCp + i);   // hidden text (sprmCFVanish): e.g. the "_PictureBullets" pictures
                    continue;
                case '\u0008' when isSpecial && _textBoxDepth == 0 && FloatingPictures?.At(runCp + i - FloatingAnchorBase, PageBox) is { } floating:
                    Flush();
                    WordPictureHtml.Append(html, InShapeField(floating.layout) with { ColumnWidthPt = ColumnWidthPt, ColumnLeftPt = ColumnLeftPt }, floating.pictureId);
                    continue;
                case '\u0008' when isSpecial && _textBoxDepth == 0 && FloatingPictures?.Drawing(runCp + i - FloatingAnchorBase, PageBox) is { } drawing:
                    Flush();
                    AppendDrawing(html, drawing with { Layout = InShapeField(drawing.Layout) with { ColumnWidthPt = ColumnWidthPt, ColumnLeftPt = ColumnLeftPt } });
                    continue;
                case '\u0001': case '\u0008': if (isSpecial) visible.Append("<span class=\"unsupported\">[image]</span>"); continue;
                case AutoNumberedNoteMark:
                    if (isSpecial) AppendNoteMark(visible, runCp + i, noteLabel);
                    continue;
                case '\u0005': continue;                                                  // annotation reference
                // the footnote separator / continuation separator ([MS-DOC] 2.4.4 special characters, a separator story's content):
                // drawn by the paged view itself; a zero-width character in the run's own formatting keeps its line - Word's PDF of
                // hon-yosef.doc sizes the separator paragraph by it (Calibri, in a right-to-left paragraph whose mark is David)
                case '\u0003' or '\u0004' when isSpecial: visible.Append('\u200B'); continue;
            }
            if (c < ' ') continue;
            if (eastAsianFont is not null && WordEastAsianText.IsEastAsian(WordEastAsianText.CodePointAt(text, i, out int length), formatting))
            {
                // in the run's East Asian face (WordEastAsianText); a character right after the last one joins its span
                if (eastAsianSpanEnd == visible.Length && visible.Length > 0) visible.Length -= "</span>".Length;
                else WordEastAsianText.AppendOpen(visible, eastAsianFont);
                visible.Append(WordHtmlText.Encode(text.Substring(i, length))).Append("</span>");
                eastAsianSpanEnd = visible.Length;
                i += length - 1;
                continue;
            }
            visible.Append(WordHtmlText.Encode(c.ToString()));
        }
        Flush();
    }

    private int _textBoxDepth;

    /// <summary>ADVANCE \u / \d: points the paragraph's later runs are raised (negative: lowered), as a relative offset.</summary>
    private double _baselineShift;
    private string BaselineShiftCss => _baselineShift == 0 ? "" : "position:relative;top:" + (-_baselineShift).ToString(System.Globalization.CultureInfo.InvariantCulture) + "pt;";


    /// <summary>
    /// A drawing object (shapes, a group, text boxes): a plain rectangle text box as <see cref="WordPictureHtml.OpenTextBox"/> with
    /// its line as the border and its fill; anything else as <see cref="WordShapeHtml"/> (one frame at the FSPA placement, the
    /// outlines in one SVG, each text box over its shape, group pictures at their box). A text box's paragraphs are its story's
    /// CP range rendered as block spans; shapes inside a text box are not drawn again (their anchors are in that story).
    /// </summary>
    private void AppendDrawing(StringBuilder html, DocBinaryDrawing drawing)
    {
        _textBoxDepth++;
        try
        {
            if (drawing.IsPlainTextBox)
            {
                WordShape box = drawing.Shapes[0];
                WordTextBoxStyle style = box.TextStyle with
                {
                    BorderColor = box.LineColor, BorderWidthPt = box.LineWidthPt, FillColor = box.FillColor, GrowsWithText = drawing.GrowsWithText,
                };
                WordPictureHtml.OpenTextBox(html, drawing.Layout, style);
                AppendStory(html, drawing.TextRanges[box.TextIndex]);
                WordPictureHtml.CloseTextBox(html);
                return;
            }
            bool inFlow = drawing.Shapes.Count == 1 && drawing.TextRanges.Count == 1 && drawing.GrowsWithText && drawing.Shapes[0].RotationDegrees == 0;
            WordShapeHtml.OpenFrame(html, drawing.Layout, inFlow);
            WordShapeHtml.AppendGeometry(html, drawing.Shapes, drawing.Layout.WidthPt, drawing.Layout.HeightPt, stretches: inFlow);
            foreach (WordShape shape in drawing.Shapes)
            {
                if (shape.Geometry == WordShapeGeometry.Picture) { WordShapeHtml.AppendPicture(html, shape); continue; }
                if (shape.TextIndex < 0) continue;
                WordShapeHtml.OpenShapeText(html, shape, inFlow);
                AppendStory(html, drawing.TextRanges[shape.TextIndex]);
                WordShapeHtml.CloseShapeText(html);
            }
            WordShapeHtml.CloseFrame(html);
        }
        finally { _textBoxDepth--; }
    }

    /// <summary>A text-box story range as paragraphs (each ends at a paragraph mark, the last at the range's end).</summary>
    private void AppendStory(StringBuilder html, DocBinaryShapeText story)
    {
        if (story.Literal is { } literal)
        {
            // WordArt: its own string, in its font and size, centred (a text path fits it to the shape)
            html.Append("<span class=\"text-box-paragraph\" style=\"display:block;text-align:center;white-space:pre-wrap;");
            if (story.FontFamily is { Length: > 0 } font) html.Append("font-family:'").Append(WordHtmlText.Encode(font.Replace("'", ""))).Append("';");
            if (story.Color is { } color) html.Append("color:").Append(color).Append(';');
            if (story.FontSizePt > 0) html.Append("font-size:").Append(story.FontSizePt.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture)).Append("pt;");
            html.Append("\">").Append(WordHtmlText.Encode(literal)).Append("</span>");
            return;
        }
        (int start, int end) range = (story.Start, story.End);
        DocBinaryFieldReader? outerFields = _fields;
        _fields = NewFieldReader(range.start, restore: false);           // a text box's own fields
        try { AppendStoryText(html, range); }
        finally { _fields = outerFields; }
    }

    /// <summary>
    /// A story outside the main text drawn as block HTML (a header / footer, [MS-DOC] 2.3.3): its paragraphs as the body draws
    /// them and its table rows as rows, its own fields (a field never runs in from the main text; page fields are placeholders).
    /// </summary>
    public string RenderStory(int cpStart, int cpEnd)
    {
        var html = new StringBuilder(256);
        DocBinaryFieldReader? outer = _fields;
        _fields = NewFieldReader(cpStart, restore: false);
        try { AppendStoryText(html, (cpStart, cpEnd), hasFrames: true); }
        finally { _fields = outer; }
        return html.ToString();
    }

    /// <param name="hasFrames">A header or footer: its framed paragraphs stand in their frames.</param>
    private void AppendStoryText(StringBuilder html, (int start, int end) range, bool hasFrames = false)
    {
        string text = _pieces.ReadText(range.start, range.end);
        WordParagraphsAbove drawnAbove = default;
        Dictionary<int, string>? frames = null;                    // by a frame's first paragraph, what opens it
        HashSet<int> frameEnds = [];
        if (hasFrames)
        {
            List<(int Start, WordParagraphFormatting? Formatting, bool HasText)> paragraphs = [];
            for (int i = 0, from = 0; i < text.Length; i++)
            {
                if (text[i] is not ('\r' or CellOrRowMark) && i != text.Length - 1) continue;
                (int start, int end) = (range.start + from, range.start + i + 1);
                WordParagraphFormatting? formatting = ReadTableInfo(start, end).IsInTable ? null : ResolveParagraph(start, end).formatting;
                paragraphs.Add((start, formatting, i > from));
                from = i + 1;
            }
            foreach ((int first, int last, string open) in WordParagraphFrame.OfStory(paragraphs.ConvertAll(paragraph => (paragraph.Formatting, paragraph.HasText)), ColumnWidthPt, PageBox.TextTopPt, textGoesRound: false))
            {
                (frames ??= [])[paragraphs[first].Start] = open;
                frameEnds.Add(paragraphs[last].Start);
            }
        }
        int paragraphStart = range.start;
        (int start, int end)? above = null;
        int? rowStart = null, blockStart = null;  // a table row of the story: its paragraphs up to the row-end mark; and the rows tied to the one before it, drawn together as the body draws them
        var mergedRows = new WordMergedRows();
        void DrawRows(int rowsEnd)
        {
            if (blockStart is { } first && first < rowsEnd) html.Append(RenderRows(first, rowsEnd));
            blockStart = null;
        }
        for (int i = 0; i < text.Length; i++)
        {
            if (text[i] is not ('\r' or CellOrRowMark) && i != text.Length - 1) continue;
            int end = range.start + i + 1;
            if (end > paragraphStart)
            {
                TableParagraphInfo table = ReadTableInfo(paragraphStart, end);
                if (table.IsInTable)
                {
                    rowStart ??= paragraphStart;
                    if (table.IsRowEnd)
                    {
                        if (!mergedRows.Follow(CellsOf(table) ?? [])) DrawRows(rowStart.Value);
                        blockStart ??= rowStart;
                        if (!mergedRows.IsOpen) DrawRows(end);
                        rowStart = null; above = null;
                    }
                }
                else
                {
                    DrawRows(rowStart ?? paragraphStart);
                    if (rowStart is { } openRow) { html.Append(RenderRows(openRow, paragraphStart)); rowStart = null; }
                    mergedRows.Clear();
                    int next = i + 1 < text.Length ? text.IndexOf('\r', i + 1) : -1;     // a cell's mark in between: a table row's paragraph
                    (int start, int end)? below = i + 1 < text.Length ? (end, next < 0 ? range.end : range.start + next + 1) : null;
                    if (below is { } following && (text.IndexOf(CellOrRowMark, i + 1, following.end - following.start) >= 0 || ReadTableInfo(following.start, following.end).IsInTable)) below = null;
                    if (frames?.TryGetValue(paragraphStart, out string? open) == true) html.Append(open);
                    AppendParagraph(html, paragraphStart, end, above, below, null, ref drawnAbove, isFirst: paragraphStart == range.start, hasFrames: hasFrames);
                    if (frameEnds.Contains(paragraphStart)) html.Append(WordParagraphFrame.Close);
                    above = (paragraphStart, end);
                }
            }
            paragraphStart = end;
        }
        DrawRows(rowStart ?? range.end);
        if (rowStart is { } lastRow) html.Append(RenderRows(lastRow, range.end));
    }

    /// <summary>The Data stream's pictures (inline 0x01 pictures); none for a document without a Data stream.</summary>
    internal DocBinaryPictures Pictures { get; set; } = new(null);

    /// <summary>The main text's floating (0x08) pictures; null when not set.</summary>
    /// <summary>The text width (points) of the section of the block being rendered: the column a floating object picks its nearer edge in (0 = unknown).</summary>
    public double ColumnWidthPt { get; set; }
    /// <summary>Where that column starts from the page's left edge (points; -1 = not known).</summary>
    public double ColumnLeftPt { get; set; } = -1;
    /// <summary>The page of what is being rendered: sizes in percent are of it (<see cref="Html.WordRelativeSize"/>).</summary>
    public Html.WordPageBox PageBox { get; set; }
    internal DocBinaryFloatingPictures? FloatingPictures { get; set; }
    /// <summary>The CP <see cref="FloatingPictures"/>' anchors count from: 0 for the main text's, the header document's start for
    /// the header shapes (PlcSpaHdr CPs count from the header story - ww8par.cxx:3656, ww8graf.cxx:2605-2620).</summary>
    internal int FloatingAnchorBase { get; set; }

    /// <summary>
    /// An inline picture (a .doc 0x01 picture is always in the line: LibreOffice ww8par.cxx imports it FLY_AS_CHAR) at its PICF
    /// size; its id is the PICF offset (<see cref="IWordWindowedDocument.ReadPicture"/>). A picture we cannot show keeps a box.
    /// </summary>
    private void AppendPicture(StringBuilder html, uint location, int cp = -1)
    {
        if (EquationOf(location) is { } equation) { WordOfficeMathHtml.Append(html, equation, WordOfficeMathHtml.RunColorCss); return; }   // Word's picture of an equation: the equation itself
        if (ObjectIdBefore(cp) is { } objectId && Charts?.Invoke(objectId) is { } chart && Pictures.Locate(location) is { } box)
        {
            // an embedded Excel chart object: drawn from its chart records at the preview picture's size (the preview is not shown)
            WordShapeHtml.OpenFrame(html, new WordPictureLayout(box.widthPt, box.heightPt, WordPictureWrap.Inline, WordPictureSide.Left, 0, 0, 0, 0), growsWithText: false);
            html.Append(chart.Svg(box.widthPt, box.heightPt));
            WordShapeHtml.CloseFrame(html);
            return;
        }
        if (Pictures.Locate(location) is { } picture)
            WordPictureHtml.Append(html, new WordPictureLayout(picture.widthPt, picture.heightPt, WordPictureWrap.Inline, WordPictureSide.Left, 0, 0, 0, 0, Crop: picture.crop,
                                                         Effects: Pictures.Effects(location)),
                                   WordPictureHtml.ContentTypeOf(picture.extension) is null ? null    // a Word 6 / 2 metafile: its box at its size
                                   : location.ToString(System.Globalization.CultureInfo.InvariantCulture));
        else html.Append("<span class=\"unsupported\">[image]</span>");
    }

    /// <summary>
    /// The chart of an OLE object's 0x01 (sprmCFOle2 with sprmCPicLocation = its ObjectPool storage id, LibreOffice
    /// ww8par6.cxx:2950-2990 Read_Obj / Read_PicLoc, ww8par4.cxx:342): an embedded Excel chart read on demand; null when the
    /// object is not one (its preview picture is shown).
    /// </summary>
    internal Func<uint, DocxHtml.DocxChart?>? Charts { get; set; }

    /// <summary>The m:oMathPara / m:oMath of a picture's equationXML (<see cref="DocBinaryPictures.EquationXml"/>); null: none or unreadable.</summary>
    internal System.Xml.Linq.XElement? EquationOf(uint location)
    {
        if (Pictures.EquationXml(location) is not { Length: > 0 } xml) return null;
        try
        {
            System.Xml.Linq.XElement root = System.Xml.Linq.XElement.Parse(xml.Trim('\uFEFF', '\0'));   // the property's string ends in NULs
            return root.Descendants().FirstOrDefault(WordOfficeMathHtml.IsMathZone);
        }
        catch (System.Xml.XmlException) { return null; }
    }

    /// <summary>
    /// A field's HTML with each note-reference placeholder of its code (<see cref="WordFieldRuby.NoteMarkPlaceholder"/>) as that
    /// note's mark, in code order (an EQ ruby's base in Word's PDF: "abc" then the mark). Marks it does not place are not drawn (Word draws none).
    /// </summary>
    private string WithNoteMarks(string markup, IReadOnlyList<int>? noteCps)
    {
        if (markup.IndexOf(Fields.WordFieldRuby.NoteMarkPlaceholder) < 0) return markup;
        var result = new StringBuilder(markup.Length + 64);
        int next = 0;
        foreach (char c in markup)
        {
            if (c != Fields.WordFieldRuby.NoteMarkPlaceholder) { result.Append(c); continue; }
            if (noteCps is not null && next < noteCps.Count) AppendNoteMark(result, noteCps[next++], null);
        }
        return result.ToString();
    }

    /// <summary>In the main text: a numbered note reference. Inside a note body: the note's own number.</summary>
    private void AppendNoteMark(StringBuilder html, int cp, string? noteLabel)
    {
        if (noteLabel is not null) { html.Append("<span class=\"note-mark\">").Append(WordHtmlText.Encode(noteLabel)).Append("</span>"); return; }
        if (_notes?.At(cp) is not { } reference) { html.Append("<sup class=\"note-reference\">*</sup>"); return; }
        string kind = reference.Kind == WordDocumentNoteKind.Footnote ? "footnote" : "endnote";
        html.Append("<sup class=\"note-reference\" data-note-kind=\"").Append(kind).Append("\" data-note-number=\"").Append(reference.Number).Append("\">")
            .Append(WordHtmlText.Encode(_notes!.Label(reference))).Append("</sup>");
    }


}
