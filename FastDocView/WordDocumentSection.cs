namespace FastDocView;

/// <summary>
/// Where a section's text sits between the top and bottom margins on each page (.docx w:vAlign, ECMA-376 17.6.23 ST_VerticalJc;
/// LibreOffice keeps it as the page style's TextVerticalAdjust, DomainMapper.cxx:3340-3360). Justified spreads the paragraphs.
/// </summary>
public enum WordDocumentVerticalAlignment { Top, Center, Bottom, Justified }

/// <summary>
/// One side of a page border (.docx w:pgBorders w:top / w:left / w:bottom / w:right, ECMA-376 17.6.10): its line style (ST_Border,
/// null = none), width in eighths of a point (w:sz), colour (RRGGBB, null = auto) and distance in points (w:space).
/// </summary>
public readonly record struct WordDocumentPageBorderSide(string? Style, int WidthEighths, string? Color, int SpacePoints)
{
    public bool IsShown => Style is { Length: > 0 } and not ("none" or "nil");
}

/// <summary>w:pgBorders w:display (ECMA-376 17.18.6 ST_PageBorderDisplay): the section's pages that show its border.</summary>
public enum WordDocumentPageBorderDisplay { AllPages, FirstPage, NotFirstPage }

/// <summary>
/// A section's page border. Word's PDF (test-data/paged-borders/page-borders-v1.docx): from the page edge (w:offsetFrom page) a
/// line's outer edge is w:space from the edge; from the text (the default) its inner edge is w:space outside the text; a double
/// line of w:sz is two lines of w:sz with a w:sz gap (CSS double at three times the width).
/// </summary>
public readonly record struct WordDocumentPageBorders(WordDocumentPageBorderSide Top, WordDocumentPageBorderSide Left, WordDocumentPageBorderSide Bottom,
                                                      WordDocumentPageBorderSide Right, bool IsFromPageEdge,
                                                      WordDocumentPageBorderDisplay Display = WordDocumentPageBorderDisplay.AllPages)
{
    public bool IsShown => Top.IsShown || Left.IsShown || Bottom.IsShown || Right.IsShown;
}

/// <summary>
/// A run of blocks laid out at one page text width - a Word section. A document's sections are
/// listed in block order; section i covers blocks [FirstBlockIndex(i), FirstBlockIndex(i + 1)) and
/// the last one runs to the end. <see cref="TextWidthTwips"/> is the page width minus the left and
/// right margins and the gutter (twips, 1/1440 inch), as Word and LibreOffice lay out the text.
/// Index-time data; no file access.
/// </summary>
/// <param name="ColumnLeftTwips">Where the text column starts from the page's left edge: left margin + gutter (twips); -1 = not
/// known. Turns an object offset from the page edge into one from the column.</param>
/// <param name="TopMarginTwips">The page's top margin (twips), a gutter at the top included (<see cref="WordDocumentPageSetup.TopGutter"/>); -1 = not known.</param>
/// <param name="BottomMarginTwips">The page's bottom margin (twips); -1 = not known.</param>
/// <param name="PageWidthTwips">Paper width (twips), as laid out (orientation already applied: Word stores the turned size); -1 = not known.</param>
/// <param name="PageHeightTwips">Paper height (twips); -1 = not known.</param>
/// <param name="ColumnCount">Text columns of the section (1 = none).</param>
/// <param name="ColumnSpacingTwips">Space between columns (twips); -1 = not known (Word's default 0.5 in applies).</param>
/// <param name="HasColumnSeparator">A line is drawn between the columns.</param>
/// <param name="Start">How the section starts after the previous one (Word's section break type).</param>
/// <param name="IsRightToLeft">Right-to-left section: columns run from the right (.docx w:bidi in sectPr, RTF \rtlsect, .doc sprmSFBiDi).</param>
/// <param name="HasTitlePage">The first page uses its own header / footer (.docx w:titlePg, RTF \titlepg, .doc sprmSFTitlePage).</param>
/// <param name="IsColumnBalanceOff">Columns are not balanced at the section's end (.docx w:noColumnBalance, <see cref="WithColumnsFilledBeforePages"/>).</param>
/// <param name="HeaderDistanceTwips">Paper top to the header (twips); -1 = not known.</param>
/// <param name="FooterDistanceTwips">Paper bottom to the footer (twips); -1 = not known.</param>
/// <param name="PageNumberStart">The page number the section restarts at; -1 = continues from the previous section.</param>
/// <param name="PageNumberFormat">The section's page number format (ECMA-376 ST_NumberFormat name: "decimal", "upperRoman", "lowerRoman",
/// "upperLetter", "lowerLetter", "hebrew1", "hebrew2", ...); null = decimal.</param>
/// <param name="Headers">The section's header and footer stories (<see cref="IWordDocumentWithHeadersFooters"/>), linked-to-previous resolved.</param>
/// <param name="AreColumnsOfPage">The columns are the page style's own (.odt style:page-layout): a line between them runs down the whole page body.</param>
public readonly record struct WordDocumentSection(int FirstBlockIndex, int TextWidthTwips, int ColumnLeftTwips = -1, int TopMarginTwips = -1, int BottomMarginTwips = -1,
                                                  int PageWidthTwips = -1, int PageHeightTwips = -1, int ColumnCount = 1, int ColumnSpacingTwips = -1,
                                                  bool HasColumnSeparator = false, WordDocumentSectionStart Start = WordDocumentSectionStart.Unknown,
                                                  bool IsRightToLeft = false, bool HasTitlePage = false, bool IsColumnBalanceOff = false,
                                                  int HeaderDistanceTwips = -1, int FooterDistanceTwips = -1, int PageNumberStart = -1,
                                                  string? PageNumberFormat = null, WordDocumentHeaderFooterSet Headers = default,
                                                  WordDocumentVerticalAlignment VerticalAlignment = WordDocumentVerticalAlignment.Top,
                                                  WordDocumentPageBorders PageBorders = default, bool AreColumnsOfPage = false)
{
    /// <summary>
    /// Same page layout (everything but where the section starts) - adjacent sections like this merge, unless the later one
    /// starts a new page or restarts page numbers (a merge would lose the break the paged view needs).
    /// </summary>
    public bool HasSameLayout(WordDocumentSection other)
        => TextWidthTwips == other.TextWidthTwips && ColumnLeftTwips == other.ColumnLeftTwips && TopMarginTwips == other.TopMarginTwips && BottomMarginTwips == other.BottomMarginTwips
           && PageWidthTwips == other.PageWidthTwips && PageHeightTwips == other.PageHeightTwips && ColumnCount == other.ColumnCount
           && ColumnSpacingTwips == other.ColumnSpacingTwips && HasColumnSeparator == other.HasColumnSeparator && IsRightToLeft == other.IsRightToLeft
           && HasTitlePage == other.HasTitlePage && IsColumnBalanceOff == other.IsColumnBalanceOff
           && HeaderDistanceTwips == other.HeaderDistanceTwips && FooterDistanceTwips == other.FooterDistanceTwips
           && PageNumberFormat == other.PageNumberFormat && Headers == other.Headers && VerticalAlignment == other.VerticalAlignment && PageBorders == other.PageBorders
           && AreColumnsOfPage == other.AreColumnsOfPage
           && other.Start is WordDocumentSectionStart.Continuous or WordDocumentSectionStart.Unknown && other.PageNumberStart < 0;

    /// <summary>
    /// A Word document's sections with the columns before a section that starts a new page unbalanced, as LibreOffice reads the file: .docx and .rtf
    /// writerfilter PropertyMap.cxx SectionPropertyMap::CloseSectionGroup (:1936-1938, "these BreakTypes are effectively page-breaks: don't evenly
    /// distribute text in columns before a page break"), .doc ww8par.cxx wwSectionManager::InsertSegments (:4567-4577). An .odt section says it itself
    /// (text:dont-balance-text-columns).
    /// </summary>
    internal static IReadOnlyList<WordDocumentSection> WithColumnsFilledBeforePages(IReadOnlyList<WordDocumentSection> sections)
    {
        WordDocumentSection[]? result = null;
        for (int i = 0; i + 1 < sections.Count; i++)
        {
            if (sections[i].ColumnCount <= 1 || sections[i].IsColumnBalanceOff
                || sections[i + 1].Start is WordDocumentSectionStart.Continuous or WordDocumentSectionStart.NextColumn) continue;
            result ??= [.. sections];
            result[i] = sections[i] with { IsColumnBalanceOff = true };
        }
        return result ?? sections;
    }

    /// <summary>The same section starting at another block.</summary>
    public WordDocumentSection At(int firstBlockIndex) => this with { FirstBlockIndex = firstBlockIndex };
}

/// <summary>
/// A section's header and footer stories as ids for <see cref="IWordDocumentWithHeadersFooters.RenderHeaderFooter"/>; 0 = none.
/// Word's choice per page (ECMA-376 17.10.5 headerReference, 17.10.6 titlePg, 17.15.1.35 evenAndOddHeaders): the first page of the
/// section uses First when the section has a title page; with even-and-odd headers on, even pages use Even; every other page
/// Default. A reference a section leaves out is the previous section's (linked to previous), resolved at index time, so every
/// id here is final. An id is stable for the life of the open document.
/// </summary>
public readonly record struct WordDocumentHeaderFooterSet(int HeaderDefault, int HeaderFirst, int HeaderEven, int FooterDefault, int FooterFirst, int FooterEven)
{
    public bool IsEmpty => HeaderDefault == 0 && HeaderFirst == 0 && HeaderEven == 0 && FooterDefault == 0 && FooterFirst == 0 && FooterEven == 0;
}

/// <summary>A header or footer story rendered for the paged view: its paragraphs and tables in order, page fields as placeholders.</summary>
/// <param name="Html">Block HTML like a body block's (the host wraps it in .word-document); PAGE / NUMPAGES / SECTIONPAGES as
/// field-page-placeholder spans the paged view fills per page; floating pictures / shapes as in the body.</param>
public sealed record WordDocumentHeaderFooterHtml(int Id, string Html);

/// <summary>A document whose pages have sides (the paged view): left and right pages lay their margins out mirrored.</summary>
public interface IWordDocumentWithPageSides
{
    /// <summary>Even pages swap the left and right margins (.docx settings w:mirrorMargins, .doc Dop fMirrorMargins, RTF \margmirror).</summary>
    bool HasMirrorMargins { get; }
}

/// <summary>
/// A document with its own footnote separator (the paged view): Word draws that story above a page's notes, so its paragraph
/// sets the room the separator takes (Word's PDF of test-data/paged-real/hon-yosef.doc: the notes start 28.25 pt below the
/// separator paragraph's top on pages 2 and 3 - its 13 pt Calibri line at 1.15 and 10 pt after, the story's formatting).
/// </summary>
public interface IWordDocumentWithNoteSeparator
{
    /// <summary>The footnote separator story's HTML; null when the document has none of its own (Word draws its default).</summary>
    string? RenderFootnoteSeparator();
}

/// <summary>
/// How a document spaces two paragraphs (the paged view): Word takes the larger of the first's space after and the second's space
/// before, or adds them when the document asks (word-pdf.yml paragraphInfo of test-data/paged-spacing/paragraph-spacing-v1.docx:
/// 20 pt apart without w:doNotUseHTMLParagraphAutoSpacing, 30 pt with it; Word's own .doc / .rtf saves carry it as the Dop's
/// fDontUseHTMLAutoSpacing and the lack of \htmautsp). LibreOffice: PARA_SPACE_MAX, flowfrm.cxx:1652-1670.
/// </summary>
public interface IWordDocumentWithParagraphSpacing
{
    /// <summary>The larger of space after and space before separates two paragraphs (else their sum).</summary>
    bool UsesLargerParagraphSpacing { get; }
}

/// <summary>
/// The Word version a document is laid out for (the paged view's table rules that changed with Word 2013, pagedFlow.ts): .docx
/// settings.xml's compatibilityMode, 12 without one; .doc and .rtf open in Word in mode 11 and .odt in mode 15, whatever saved them
/// (Document.CompatibilityMode, word-pdf.yml runs 50972526815, 50974068867, 50974715476; an .rtf with \nouicompat opens in 12, whose table rules are 11's).
/// </summary>
public interface IWordDocumentWithCompatibilityMode
{
    /// <summary>11 (Word 2003), 12 (2007), 14 (2010), 15 (2013 and later).</summary>
    int WordCompatibilityMode { get; }

    /// <summary>
    /// The mark of a paragraph that ends with a page break has a line of its own on the page after the break (else what follows starts at
    /// that page's top): where settings.xml has w:splitPgBreakAndParaMark, always in .doc (whatever the
    /// Dop's fSplitPgBreakAndParaMark), in .rtf without \spltpgpar. (Word itself does not from mode 15 on; LibreOffice asks no mode, and it is followed.) Word's pages of test-data/paged-tables/break-mark-*, break-runs-* and
    /// break-ends-* (NOTES.md, the mark after a page break); LibreOffice: DomainMapper.cxx:4796-4825, GetSplitPgBreakAndParaMark.
    /// </summary>
    bool HasMarkLineAfterPageBreak { get; }
}

/// <summary>
/// A document whose header and footer stories can be rendered (the paged view). Ids come from
/// <see cref="WordDocumentSection.Headers"/>. A story is small and read on its own when asked for - never the body.
/// </summary>
public interface IWordDocumentWithHeadersFooters
{
    /// <summary>Even pages use their own header / footer (.docx settings w:evenAndOddHeaders, .doc Dop fFacingPages, RTF \facingp, ODF style:header-left).</summary>
    bool HasEvenAndOddHeaders { get; }

    /// <summary>Header / footer story <paramref name="id"/> (> 0) rendered; null for an unknown id.</summary>
    WordDocumentHeaderFooterHtml? RenderHeaderFooter(int id);
}

/// <summary>
/// How a section starts (ECMA-376 17.18.77 ST_SectionMark; RTF \sbknone \sbkcol \sbkpage \sbkeven \sbkodd; .doc sprmSBkc
/// bkc 0-4; ODF: a master-page change is a new page, a text:section with columns is continuous). Word's default is a new page;
/// <see cref="Unknown"/> (a format that does not record it) is laid out as a new page and merges like a continuous one.
/// </summary>
public enum WordDocumentSectionStart : byte
{
    Unknown = 0,
    NextPage = 1,
    Continuous = 2,
    EvenPage = 3,
    OddPage = 4,
    NextColumn = 5,
}

/// <summary>
/// A page break the producing application saved with the file (.docx w:lastRenderedPageBreak, ECMA-376 17.3.3.13; .odt
/// text:soft-page-break): where Word or LibreOffice last started a page. A hint only - LibreOffice itself never uses it on
/// import (no handler in writerfilter / xmloff, docs/paged-view/research-libreoffice-pagination.md §6); the paged view uses
/// it to start measuring near a far page without measuring everything before it.
/// </summary>
/// <param name="BlockIndex">The block the saved page starts in.</param>
/// <param name="IsAtBlockStart">The page starts at the block's beginning (no text of the block before the break).</param>
/// <param name="PageIndex">The saved page's zero-based number: saved breaks before it, in body order (inside tables too).</param>
public readonly record struct WordDocumentPageAnchor(int BlockIndex, bool IsAtBlockStart, int PageIndex);

/// <summary>
/// A document that knows the page breaks its producer saved (see <see cref="WordDocumentPageAnchor"/>). Index-time data, no file
/// access; while an on-demand index builds, the anchors found so far. Implemented by .docx and .odt.
/// </summary>
public interface IWordDocumentWithPageAnchors
{
    IReadOnlyList<WordDocumentPageAnchor> PageAnchors { get; }
}

/// <summary>
/// A document whose sections are known only up to a point while its on-demand index builds (.docx: a section's w:sectPr comes at
/// its END in document.xml, so the blocks after the last one read belong to a section whose page setup is not known yet; .doc: the
/// blocks scanned since its partial index was last made). The
/// paged view lays out only blocks below <see cref="SettledBlockCount"/> until the index is complete, so a page never takes a
/// provisional page setup (its breaks would then depend on how far the index had got). Formats whose page setup is known where a
/// section begins do not implement it: every known block's section is final.
/// </summary>
public interface IWordDocumentWithSectionReach
{
    /// <summary>Blocks [0, SettledBlockCount) have their final section; the known block count once the index is complete.</summary>
    int SettledBlockCount { get; }
}

/// <summary>
/// Page setup defaults and the text-width rule shared by the formats. Where Word and LibreOffice differ on a default, Word's
/// is the rule (every format, .odt and plain text included); LibreOffice's source is cited for how values are parsed only.
/// </summary>
public static class WordDocumentPageSetup
{
    /// <summary>
    /// A document without page setup (.docx without w:pgSz / w:pgMar, .txt, web archives): Letter
    /// (8.5 in) with 1 in margins and no gutter - LibreOffice's Word import defaults
    /// (sw/source/writerfilter/dmapper/PropertyMap.cxx, SectionPropertyMap: PAPER_LETTER,
    /// m_nLeftMargin / m_nRightMargin = 1 in, m_nGutterMargin = 0).
    /// </summary>
    public const int LetterPageWidthTwips = 12240;
    public const int LetterPageHeightTwips = 15840;
    public const int DefaultMarginTwips = 1440;
    public const int DefaultTextWidthTwips = LetterPageWidthTwips - 2 * DefaultMarginTwips;   // 9360 = 6.5 in

    /// <summary>The narrowest width reported; a page setup leaving less (broken margins) falls back to the default.</summary>
    public const int MinimumTextWidthTwips = 720;

    /// <summary>One section covering the whole document at the default width.</summary>
    public static IReadOnlyList<WordDocumentSection> DefaultSections { get; } = [new WordDocumentSection(0, DefaultTextWidthTwips, -1, DefaultMarginTwips, DefaultMarginTwips,
        LetterPageWidthTwips, LetterPageHeightTwips)];

    /// <summary>
    /// A top or bottom margin as Word lays it out: OOXML w:pgMar w:top / w:bottom (ST_SignedTwipsMeasure) and RTF
    /// \margtsxn may be negative - a negative value means the text may not push the margin down (header / footer
    /// overlap), and the distance itself is the absolute value: LibreOffice writerfilter PropertyMap.cxx:1157 / 1178
    /// (PrepareHeaderFooterProperties, std::abs of m_nTopMargin / m_nBottomMargin; RTF \margt goes through the same
    /// pgMar path, rtfdispatchvalue.cxx:1337-1355) and ww8par6.cxx:632 / 650 (GetPageULData, std::abs of dyaTop /
    /// dyaBottom). Implausible values give -1 (not known).
    /// </summary>
    public static int VerticalMargin(int? marginTwips) => marginTwips is { } margin && Math.Abs((long)margin) <= 31680 ? Math.Abs(margin) : -1;

    /// <summary>
    /// The gutter added to the top margin: with the document's gutter-at-top setting the gutter sits at the top of the
    /// page: LibreOffice's layout adds the gutter to the page's top space when GUTTER_AT_TOP is set
    /// (sw/source/core/layout/frmtool.cxx:2368-2374 SwBorderAttrs::CalcTop_), set from .docx w:gutterAtTop, RTF
    /// \gutterprl and .doc Dop iGutterPos (ww8par.cxx:2116-2119); otherwise 0.
    /// </summary>
    public static int TopGutter(int gutterTwips, bool isAtTop) => isAtTop ? Math.Max(0, gutterTwips) : 0;

    /// <summary>The top margin (points) of the document's first section; -1 = not known.</summary>
    public static double TopMarginPoints(IReadOnlyList<WordDocumentSection> sections) => sections.Count > 0 && sections[0].TopMarginTwips >= 0 ? sections[0].TopMarginTwips / 20.0 : -1;

    /// <summary>The bottom margin (points) of the document's last section; -1 = not known.</summary>
    public static double BottomMarginPoints(IReadOnlyList<WordDocumentSection> sections) => sections.Count > 0 && sections[sections.Count - 1].BottomMarginTwips >= 0 ? sections[sections.Count - 1].BottomMarginTwips / 20.0 : -1;

    /// <summary>
    /// Page width minus left, right margins and gutter. The gutter always narrows the text: Word adds
    /// it to the left (or inner / top-bound) margin (RTF 1.5 spec \guttersxn; LibreOffice
    /// PropertyMap.cxx subtracts GutterMargin from the left margin's text area). A gutter at the top
    /// (w:gutterAtTop) does not narrow the width; formats pass 0 then.
    /// </summary>
    public static int TextWidth(int pageWidthTwips, int leftMarginTwips, int rightMarginTwips, int gutterTwips)
    {
        long width = (long)pageWidthTwips - Math.Max(0, leftMarginTwips) - Math.Max(0, rightMarginTwips) - Math.Max(0, gutterTwips);
        return width >= MinimumTextWidthTwips && width <= 31680 * 2 ? (int)width : DefaultTextWidthTwips;
    }

    /// <summary>The text width (points) of the section holding block <paramref name="blockIndex"/>.</summary>
    public static double TextWidthPointsAt(IReadOnlyList<WordDocumentSection> sections, int blockIndex) => SectionAt(sections, blockIndex).TextWidthTwips / 20.0;

    /// <summary>Where the text column of block <paramref name="blockIndex"/>'s section starts from the page's left edge (points); -1 = not known.</summary>
    public static double ColumnLeftPointsAt(IReadOnlyList<WordDocumentSection> sections, int blockIndex)
        => SectionAt(sections, blockIndex).ColumnLeftTwips is >= 0 and var left ? left / 20.0 : -1;

    /// <summary>The left margin plus a left gutter: where the text column starts on the page (twips).</summary>
    public static int ColumnLeft(int leftMarginTwips, int gutterTwips) => Math.Max(0, leftMarginTwips) + Math.Max(0, gutterTwips);

    /// <summary>
    /// Where the gutter goes. On the left by default; on the right with a right-to-left gutter (.docx w:rtlGutter, ECMA-376
    /// 17.6.16; RTF \rtlgutter; .doc sprmSFRTLGutter 0x322A, LibreOffice ww8par6.cxx:480-487 "fRTLGutter is set if the
    /// gutter is on the right"), where it still narrows the text but no longer moves the column's start; at the top of the
    /// page with the document's gutter-at-top setting (.docx w:gutterAtTop, ECMA-376 17.15.1.49; RTF \gutterprl, LibreOffice
    /// rtfdispatchflag.cxx:1363-1364; .doc Dop iGutterPos, ww8scan.cxx:7741-7746 and ww8par6.cxx:480-483 "placed on the left
    /// unless the global dop options are to put it on top"; .odt GutterAtTop in settings.xml), where it takes nothing from the
    /// width (LibreOffice PropertyMap.cxx:760-769 moves it to the top margin).
    /// </summary>
    /// <returns>The gutter that narrows the text width, and the gutter that moves the column's start.</returns>
    public static (int WidthGutter, int LeftGutter) GutterPlacement(int gutterTwips, bool isRightToLeft, bool isAtTop)
        => isAtTop ? (0, 0) : (gutterTwips, isRightToLeft ? 0 : gutterTwips);

    /// <summary>The page of block <paramref name="blockIndex"/>'s section, for sizes in percent.</summary>
    public static Html.WordPageBox PageBoxAt(IReadOnlyList<WordDocumentSection> sections, int blockIndex) => Html.WordPageBox.Of(SectionAt(sections, blockIndex));

    /// <summary>The same where a percent of the text's width is of the column the object is anchored in (LibreOffice fly.cxx SwFlyFrame::CalcRel: the frame around its anchor).</summary>
    public static Html.WordPageBox ColumnPageBoxAt(IReadOnlyList<WordDocumentSection> sections, int blockIndex)
    {
        WordDocumentSection section = SectionAt(sections, blockIndex);
        Html.WordPageBox page = Html.WordPageBox.Of(section);
        if (section.ColumnCount <= 1 || page.TextWidthPt <= 0) return page;
        double gaps = (section.ColumnSpacingTwips >= 0 ? section.ColumnSpacingTwips : 720) / 20.0 * (section.ColumnCount - 1);
        return page with { TextWidthPt = Math.Max(0, page.TextWidthPt - gaps) / section.ColumnCount };
    }

    private static WordDocumentSection SectionAt(IReadOnlyList<WordDocumentSection> sections, int blockIndex)
    {
        int low = 0, high = sections.Count - 1, found = -1;      // the last section starting at or before the block
        while (low <= high)
        {
            int middle = (low + high) >> 1;
            if (sections[middle].FirstBlockIndex <= blockIndex) { found = middle; low = middle + 1; } else high = middle - 1;
        }
        return found >= 0 ? sections[found] : DefaultSections[0];
    }

    /// <summary>
    /// Sections from section ends: <paramref name="lastBlockIndexes"/>[i] is the last block of section i
    /// (inclusive), <paramref name="widths"/>[i] its text width. Blocks after the last recorded end (a
    /// section whose page setup is not known yet, while the index builds) belong to the last section.
    /// </summary>
    public static IReadOnlyList<WordDocumentSection> FromSectionEnds(IReadOnlyList<int> lastBlockIndexes, IReadOnlyList<int> widths, IReadOnlyList<int>? columnLefts = null,
        IReadOnlyList<int>? topMargins = null, IReadOnlyList<int>? bottomMargins = null)
    {
        if (lastBlockIndexes.Count == 0) return DefaultSections;
        var sections = new List<WordDocumentSection>(lastBlockIndexes.Count);
        int first = 0;
        for (int i = 0; i < lastBlockIndexes.Count; i++)
        {
            int left = columnLefts is not null && i < columnLefts.Count ? columnLefts[i] : -1;
            int top = topMargins is not null && i < topMargins.Count ? topMargins[i] : -1;
            int bottom = bottomMargins is not null && i < bottomMargins.Count ? bottomMargins[i] : -1;
            var section = new WordDocumentSection(first, widths[i], left, top, bottom);
            if (sections.Count == 0 || !sections[sections.Count - 1].HasSameLayout(section)) sections.Add(section);
            first = lastBlockIndexes[i] + 1;
        }
        return sections;
    }

    /// <summary>
    /// Sections from section ends with their whole page setup: <paramref name="layouts"/>[i] describes section i (its
    /// FirstBlockIndex is ignored). Adjacent sections with the same layout merge (<see cref="WordDocumentSection.HasSameLayout"/>).
    /// </summary>
    /// <param name="footnoteRules">Each section's footnote numbering rule (same order), or null: sections whose rules differ stay
    /// apart even with the same layout - the paged view numbers footnotes per page by the rule of a page's section. A section that
    /// starts with a continuous break stays apart too: Word starts it on a new page when its page holds footnote references from
    /// before it (NOTES.md 2026-12-02, word-pdf.yml), which the paged view needs the break for.</param>
    public static IReadOnlyList<WordDocumentSection> FromSectionEnds(IReadOnlyList<int> lastBlockIndexes, IReadOnlyList<WordDocumentSection> layouts,
                                                                     IReadOnlyList<WordDocumentNoteNumberRule>? footnoteRules = null)
    {
        if (lastBlockIndexes.Count == 0) return DefaultSections;
        var sections = new List<WordDocumentSection>(lastBlockIndexes.Count);
        int first = 0;
        for (int i = 0; i < lastBlockIndexes.Count && i < layouts.Count; i++)
        {
            WordDocumentSection section = layouts[i].At(first);
            if (sections.Count == 0) sections.Add(section.At(0));
            else if (!sections[sections.Count - 1].HasSameLayout(section) || !HaveSameRule(footnoteRules, i - 1, i) || section.Start == WordDocumentSectionStart.Continuous) sections.Add(section);
            first = lastBlockIndexes[i] + 1;
        }
        return sections;
    }

    /// <summary>
    /// Sections from section starts (formats whose page setup is known where a section begins):
    /// adjacent sections with the same width are merged; the first always starts at block 0.
    /// </summary>
    /// <param name="footnoteRules">As for <see cref="FromSectionEnds(IReadOnlyList{int}, IReadOnlyList{WordDocumentSection}, IReadOnlyList{WordDocumentNoteNumberRule}?)"/>.</param>
    public static IReadOnlyList<WordDocumentSection> FromSectionStarts(IEnumerable<WordDocumentSection> starts, IReadOnlyList<WordDocumentNoteNumberRule>? footnoteRules = null)
    {
        var sections = new List<WordDocumentSection>();
        int i = -1;
        foreach (WordDocumentSection section in starts)
        {
            i++;
            if (sections.Count > 0 && section.FirstBlockIndex <= sections[sections.Count - 1].FirstBlockIndex) { sections[sections.Count - 1] = section with { FirstBlockIndex = sections[sections.Count - 1].FirstBlockIndex }; continue; }
            if (sections.Count > 0 && sections[sections.Count - 1].HasSameLayout(section) && HaveSameRule(footnoteRules, i - 1, i) && section.Start != WordDocumentSectionStart.Continuous) continue;
            sections.Add(sections.Count == 0 ? section with { FirstBlockIndex = 0 } : section);
        }
        return sections.Count == 0 ? DefaultSections : sections;
    }

    private static bool HaveSameRule(IReadOnlyList<WordDocumentNoteNumberRule>? rules, int previous, int current)
        => rules is null || previous < 0 || current >= rules.Count || previous >= rules.Count || rules[previous] == rules[current];

    /// <summary>
    /// A length in twips from an OOXML / ODF measure: a bare number is twips (OOXML ST_TwipsMeasure);
    /// a universal measure carries a unit (mm, cm, in, pt, pc, pi). Null when it cannot be read.
    /// </summary>
    public static int? ParseTwips(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return null;
        value = value.Trim();
        int unitStart = value.Length;
        while (unitStart > 0 && char.IsLetter(value[unitStart - 1])) unitStart--;
        if (!double.TryParse(value.Substring(0, unitStart), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double number))
            return null;
        double twips = value.Substring(unitStart).ToLowerInvariant() switch
        {
            "" => number,
            "in" => number * 1440,
            "cm" => number * 1440 / 2.54,
            "mm" => number * 1440 / 25.4,
            "pt" => number * 20,
            "pc" or "pi" => number * 240,
            _ => double.NaN,
        };
        return !double.IsNaN(twips) && !double.IsInfinity(twips) && Math.Abs(twips) < int.MaxValue ? (int)Math.Round(twips) : null;
    }
}
