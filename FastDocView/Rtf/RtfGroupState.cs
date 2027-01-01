using System.Runtime.InteropServices;
using FastDocView.Html;

namespace FastDocView.Rtf;

/// <summary>Where the text of a group goes.</summary>
internal enum RtfDestination : byte
{
    Body = 0,
    Skip,
    FontTable,
    ColorTable,
    StyleSheet,
    ListTable,
    List,
    ListLevel,
    ListLevelText,
    ListLevelNumbers,
    ListOverrideTable,
    ListOverride,
    ListOverrideLevel,
    Footnote,
    ListText,
    /// <summary>{\*\fldinst ...} and {\*\bkmkstart name}: their text is captured and reported when the group closes.</summary>
    FieldInstruction,
    BookmarkStart,
    /// <summary>The bookmark-end group (RTF 1.5 spec "Bookmarks"), captured like the start.</summary>
    BookmarkEnd,
    /// <summary>{\*\formfield ...} inside a field's code: \fftype / \ffres / \ffdefres read, no text.</summary>
    FormField,
    /// <summary>{\*\ffl entry} / {\*\ffdeftext text} inside a form field: their text is the entry / the default.</summary>
    FormFieldText,
    /// <summary>{\shp} / {\shpgrp}, {\*\shpinst}, {\sp}, {\sn}, {\sv}: read for the shape's properties, no text.</summary>
    Shape,
    ShapeInstruction,
    ShapeProperty,
    ShapePropertyName,
    ShapePropertyValue,
    /// <summary>{\shptxt}: a text box's paragraphs.</summary>
    TextBox,
    /// <summary>{\*\listpicture} in the list table: its {\pict} groups are the picture bullets, numbered from 0.</summary>
    ListPicture,
}

/// <summary>
/// Which character slot (Latin or complex script) \f, \fs, \b, \i and their associated forms set — LibreOffice's
/// RTFParserState::RunType (rtfdispatchflag.cxx LTRCH / RTLCH, rtfdispatchvalue.cxx F / AF / FS / AFS):
/// after \rtlch (or \ltrch then \rtlch) they set the complex-script slot, otherwise the Latin one.
/// </summary>
internal enum RtfRunType : byte { None, RightToLeftFirst, RightToLeftThenLeftToRight, LeftToRightFirst, LeftToRightThenRightToLeft }

/// <summary>
/// \loch / \hich / \dbch: the characters the next font words name, until the next \rtlch / \ltrch / \plain. Only \dbch changes
/// anything: its \af (and \f, see RtfParser) names the East Asian face (Word 16, test-data/rtf-east-asian). \loch / \hich leave
/// the \rtlch / \ltrch slot choice as it is (Word 16: \rtlch\loch\afN still names the complex-script face). LibreOffice instead
/// lets them replace the slot choice (RunType LOCH / HICH / DBCH, rtfdispatchflag.cxx:872-880, rtfdispatchvalue.cxx:171-187 and
/// 739-756, rtfdocumentimpl.cxx:2255-2290) and sends both \f and \af after \dbch to w:rFonts eastAsia.
/// </summary>
internal enum RtfCharacterClass : byte { None, LowAnsi, HighAnsi, DoubleByte }

[Flags]
internal enum RtfStateFlags : uint
{
    None = 0,
    Bold = 1 << 0, Italic = 1 << 1, ComplexBold = 1 << 2, ComplexItalic = 1 << 3, Strike = 1 << 4, Hidden = 1 << 5,
    AllCaps = 1 << 6, SmallCaps = 1 << 7, Superscript = 1 << 8, Subscript = 1 << 9, Outline = 1 << 10, Shadow = 1 << 11,
    Emboss = 1 << 12, Imprint = 1 << 13,
    // the complex-script slot was set explicitly since \plain (RichEdit writes Hebrew with \f / \fs only, no \rtlch)
    ComplexFontSet = 1 << 14, ComplexSizeSet = 1 << 15, ComplexBoldSet = 1 << 16, ComplexItalicSet = 1 << 17,
    CharacterMask = (1 << 20) - 1,
    // paragraph
    RightToLeftParagraph = 1 << 20, InTable = 1 << 21, PageBreakBefore = 1 << 22, LineSpacingMultiple = 1 << 23,
    HasStartIndent = 1 << 24, HasEndIndent = 1 << 25,
    NoAutoHyphenation = 1 << 26,  // \hyphpar0 (LibreOffice rtfdocumentimpl.cxx:2366: suppressAutoHyphens = bParam && nParam == 0)
    DropCapInMargin = 1 << 27,    // \dropcapt2
    ParagraphMask = 0xFFu << 20,
    // group
    // \lbrN: the clearing of the next \line (1 left, 2 right, 3 all; LibreOffice rtfdispatchvalue.cxx:1779-1800 LBR -> w:br clear),
    // a character property kept in two bits (not in CharacterMask: \plain resets it explicitly)
    LineBreakClearLeft = 1u << 28, LineBreakClearRight = 1u << 29, LineBreakClearMask = LineBreakClearLeft | LineBreakClearRight,
    DropText = 1u << 30,          // the ANSI half of \upr (the \ud half is used)
}

/// <summary>
/// The paragraph's pagination properties (RTF 1.5 spec "Paragraph Formatting Properties": \keep, \keepn, \widctlpar, \nowidctlpar),
/// reset by \pard, and \sbauto, \saauto, \contextualspace with them. Widow control is three-way: set on or off for the paragraph, or neither (the document's \widowctrl decides).
/// </summary>
[Flags]
internal enum RtfParagraphKeep : byte { None = 0, KeepTogether = 1, KeepWithNext = 2, WidowControlOn = 4, WidowControlOff = 8, AutoSpaceBefore = 16, AutoSpaceAfter = 32, ContextualSpacing = 64 }

/// <summary>\trkeep / \trhdr of a row definition.</summary>
[Flags]
internal enum RtfRowPagination : byte { None = 0, CantSplit = 1, HeaderRow = 2 }

internal enum RtfUnderline : byte { None, Single, Double, Dotted, Dashed, Wave, Thick, Words }

internal enum RtfAlignment : byte { Unset, Left, Right, Center, Justify }

/// <summary>Where the \brdr* modifiers that follow go (LibreOffice RTFBorderState, rtfdocumentimpl.cxx:169-203 putBorderProperty).</summary>
internal enum RtfBorderTarget : byte
{
    None, Character, Top, Left, Bottom, Right, Box, Other, Between,
    // a section's page border side (\pgbrdrt / l / b / r): its modifiers go to the index builder (RtfSink.PageBorder)
    PageTop, PageLeft, PageBottom, PageRight,
    // the row definition's (parser state, not group state): the next \cellx's sides, the row's outer sides and inner lines
    CellTop, CellLeft, CellBottom, CellRight, RowTop, RowLeft, RowBottom, RowRight, RowHorizontal, RowVertical,
}

/// <summary>A cell's merge marks (\clmgf / \clmrg across, \clvmgf / \clvmrg down).</summary>
[Flags]
internal enum RtfCellMerge : byte { None = 0, First = 1, Continue = 2, VerticalFirst = 4, VerticalContinue = 8 }

/// <summary>One cell of a row definition: its right edge (\cellx), fill (\clcbpat, \clshdng), merge marks, vertical alignment, text direction and borders.</summary>
[StructLayout(LayoutKind.Sequential, Pack = 1)]
internal struct RtfCellDefinition
{
    public int Boundary;
    public short Shading;            // colour-table index, 0 = none
    public short ShadingPercent;     // \clshdng in hundredths of a percent
    public RtfCellMerge Merge;
    public byte VerticalAlignment;   // 0 top, 1 centre, 2 bottom
    public RtfCellTextDirection TextDirection;   // \cltx*
    public RtfBorder Top, Left, Bottom, Right;
    public WordCellMargins Margins;  // \clpad*: the cell's own
}

/// <summary>
/// The margins a row definition gives its cells: \trpadd*, and at a side it does not state half the gap between the cells (\trgaph); LibreOffice rtfdispatchvalue.cxx sets \trpadd* on each cell too, so
/// \trgaph, a table's default, never goes over it.
/// </summary>
internal struct RtfRowMargins
{
    public WordCellMargins Stated;
    public int GapHalf;
    public readonly WordCellMargins Margins => Stated.Over(WordCellMargins.Sides(GapHalf));
}

internal enum RtfBorderStyle : byte { Absent, Single, Double, Dotted, Dashed, None }

/// <summary>\cltxlrtb / \cltxtbrl / \cltxbtlr / \cltxlrtbv / \cltxtbrlv: LibreOffice rtfdispatchflag.cxx:486-500 maps them to the .docx
/// ST_TextDirection values lrTb / tbRl / btLr / lrTbV / tbRlV, drawn here by the .docx mapping (DocxTableFormatting.TextDirectionCss).</summary>
internal enum RtfCellTextDirection : byte { LeftToRightTopToBottom, TopToBottomRightToLeft, BottomToTopLeftToRight, LeftToRightTopToBottomVertical, TopToBottomRightToLeftVertical }

/// <summary>One border: its line (Absent = not set), width in twips (\brdrwN, 0 = not given), colour (\brdrcfN), distance from the
/// text in twips (\brspN; rtfdispatchvalue.cxx:1049-1055 BRSP -> w:space) and shadow (\brdrsh; rtfdispatchflag.cxx:1288-1290 -> w:shadow).</summary>
[StructLayout(LayoutKind.Sequential, Pack = 1)]
internal struct RtfBorder
{
    public RtfBorderStyle Style;
    public short Width;
    public short Color;
    public short Space;
    public byte IsShadowed;
}

/// <summary>A framed paragraph's words (\phmrg, \posxc, \wraparound ...): a value of each part, 0 = not said.</summary>
[Flags]
internal enum RtfFrameFlags : ushort
{
    AcrossMargin = 1, AcrossPage = 2, AcrossText = 3, AcrossMask = 3,
    DownMargin = 1 << 2, DownPage = 2 << 2, DownText = 3 << 2, DownMask = 3 << 2,
    Left = 1 << 4, Center = 2 << 4, Right = 3 << 4, Inside = 4 << 4, Outside = 5 << 4, HasX = 6 << 4, AlignXMask = 7 << 4,
    Top = 1 << 7, Middle = 2 << 7, Bottom = 3 << 7, InsideDown = 4 << 7, OutsideDown = 5 << 7, HasY = 6 << 7, InLine = 7 << 7, AlignYMask = 7 << 7,
    NotBeside = 1 << 10, NoWrap = 2 << 10, Around = 3 << 10, Through = 4 << 10, Tight = 5 << 10, WrapMask = 7 << 10,
    Down = 1 << 13, Up = 2 << 13, DownTurned = 3 << 13, TextMask = 7 << 13,
}

/// <summary>
/// The state of one RTF group (RTF 1.5 spec "Conventions of an RTF reader": destination, character, paragraph
/// properties live in the group state; '{' saves it, '}' restores it). Plain unmanaged data so the index can
/// store a stack snapshot per block as raw bytes and a window restores it without re-reading the file from the start.
/// </summary>
[StructLayout(LayoutKind.Sequential, Pack = 1)]
internal struct RtfGroupState
{
    public RtfDestination Destination;
    public RtfRunType RunType;
    public byte UnicodeSkipCount;          // \ucN (default 1)
    public RtfUnderline Underline;
    public RtfAlignment Alignment;
    public byte ListLevel;                 // \ilvl
    public sbyte OutlineLevel;             // \outlinelevel, -1 = none
    public byte NestingLevel;              // \itap
    public RtfStateFlags Flags;
    public ushort CodePage;                // the code page \'xx bytes decode with
    public short Font, ComplexFont;        // \f numbers (-1 none)
    public short FontSize, ComplexFontSize;   // half-points
    public short ForegroundColor, BackgroundColor, ShadingColor;   // color table indexes, 0 = auto
    public byte Highlight;                 // spec palette 1..16
    public short Position;                 // \up (+) / \dn (-) half-points
    public short CharacterSpacing;         // \expndtw twips
    public short CharacterScale;           // \charscalex percent; 0 = 100
    public short Style;                    // \s
    public short ListOverride;             // \ls (0 = none)
    public int LeftIndent, RightIndent, StartIndent, EndIndent, FirstLineIndent, SpaceBefore, SpaceAfter, LineSpacing;
    public short UnderlineColor;           // \ulc, color table index (0 = the text colour)
    public byte EmphasisMark;              // \acc*: 0 none, 1 dot, 2 comma, 3 circle, 4 under dot
    public RtfBorderTarget BorderTarget;
    public short CharacterPatternColor;    // \chcfpat
    public short CharacterShading;         // \chshdng, hundredths of a percent (a \chbg* pattern = 3333)
    public RtfBorder CharacterBorder;      // \chbrdr
    public RtfBorder BorderTop, BorderLeft, BorderBottom, BorderRight;   // \brdrt / \brdrl / \brdrb / \brdrr / \box (physical sides)
    public RtfBorder BorderBetween;        // \brdrbtw: between the paragraphs of one border group (rtfdispatchflag.cxx:766-787 -> w:pBdr between)
    public short ParagraphBackgroundColor, ParagraphPatternColor;       // \cbpat (the fill), \cfpat (the pattern colour)
    public short ParagraphShading;         // \shading, hundredths of a percent (a \bg* pattern = 3333)
    public short FrameHorizontalDistance;  // \dxfrtext / \dfrmtxtx twips: a frame's gap to the text (a drop cap's distance)
    public short FrameVerticalDistance;    // \dxfrtext / \dfrmtxty twips
    public short FrameX, FrameY, FrameWidth, FrameHeight;   // \posx, \posy, \absw, \absh (negative: exactly) twips
    public RtfFrameFlags Frame;            // where the frame is placed against, aligned and wrapped
    public byte DropCapLines;              // \dropcapliN: the paragraph is a drop-cap frame dropping N lines (0 = none)
    public ushort Language;                // \langN (LCID), 0 = the document default (\deflang)
    public short EastAsianFont;            // \dbch\afN (or \dbch\fN): the face East Asian characters draw in (-1 = the document's \stshfdbch)
    public RtfCharacterClass CharacterClass;   // \loch / \hich / \dbch until \rtlch / \ltrch / \plain
    public RtfParagraphKeep Keep;          // \keep / \keepn / \widctlpar / \nowidctlpar

    public static int Size => System.Runtime.CompilerServices.Unsafe.SizeOf<RtfGroupState>();

    public readonly bool Has(RtfStateFlags flag) => (Flags & flag) != 0;

    public void Set(RtfStateFlags flag, bool on)
    {
        if (on) Flags |= flag; else Flags &= ~flag;
    }

    public bool IsInTable => Has(RtfStateFlags.InTable) || NestingLevel > 0;

    /// <summary>Character properties back to the document defaults (\plain).</summary>
    public void ResetCharacter(short defaultFont, ushort defaultCodePage)
    {
        Flags &= ~(RtfStateFlags.CharacterMask | RtfStateFlags.LineBreakClearMask);
        RunType = RtfRunType.None;
        Underline = RtfUnderline.None;
        Font = defaultFont; ComplexFont = defaultFont;
        FontSize = 24; ComplexFontSize = 24;     // \fs default 24 (RTF 1.5 spec, LibreOffice table)
        ForegroundColor = 0; BackgroundColor = 0; ShadingColor = 0; Highlight = 0;
        Position = 0; CharacterSpacing = 0; CharacterScale = 0;
        UnderlineColor = 0; EmphasisMark = 0; CharacterPatternColor = 0; CharacterShading = 0; CharacterBorder = default; Language = 0;
        EastAsianFont = -1; CharacterClass = RtfCharacterClass.None;
        if (BorderTarget == RtfBorderTarget.Character) BorderTarget = RtfBorderTarget.None;
        CodePage = defaultCodePage;
    }

    /// <summary>Paragraph properties back to the defaults (\pard; LibreOffice also selects style 0).</summary>
    public void ResetParagraph()
    {
        Flags &= ~RtfStateFlags.ParagraphMask;
        Alignment = RtfAlignment.Unset;
        ListLevel = 0; ListOverride = 0; OutlineLevel = -1; NestingLevel = 0; Style = 0;
        LeftIndent = RightIndent = StartIndent = EndIndent = FirstLineIndent = SpaceBefore = SpaceAfter = LineSpacing = 0;
        BorderTop = BorderLeft = BorderBottom = BorderRight = BorderBetween = default;
        ParagraphBackgroundColor = ParagraphPatternColor = ParagraphShading = 0;
        DropCapLines = 0; FrameHorizontalDistance = FrameVerticalDistance = FrameX = FrameY = FrameWidth = FrameHeight = 0; Frame = 0; Keep = RtfParagraphKeep.None;
        if (BorderTarget != RtfBorderTarget.Character) BorderTarget = RtfBorderTarget.None;
    }

    public static RtfGroupState Initial(short defaultFont, ushort defaultCodePage)
    {
        var state = new RtfGroupState { UnicodeSkipCount = 1 };
        state.ResetCharacter(defaultFont, defaultCodePage);
        state.ResetParagraph();
        return state;
    }
}
