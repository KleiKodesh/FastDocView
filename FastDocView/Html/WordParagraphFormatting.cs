using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace FastDocView.Html;

public enum WordParagraphAlignment { Start, Center, End, Justify }

/// <summary>
/// The resolved paragraph formatting, format-neutral (filled from the .docx style cascade + pPr,
/// or from .doc PAPX sprms). Measures are twips (1/20 pt) as both formats store them.
/// </summary>
public sealed class WordParagraphFormatting
{
    public WordParagraphAlignment? Alignment;
    public bool IsRightToLeft;
    public int LeftIndentTwips;
    public int RightIndentTwips;
    /// <summary>
    /// .doc only: the alignment came from sprmPJc80, whose values are physical ([MS-DOC] 2.6.2: 0 = physically left,
    /// 2 = physically right) — Start/End then mean left/right whatever the direction. sprmPJc is logical.
    /// </summary>
    public bool IsAlignmentPhysical;
    /// <summary>.doc only: the indent came from sprmPDxaLeft80 / sprmPDxaRight80 — physical left / right ([MS-DOC] 2.6.2), not start / end.</summary>
    public bool IsLeftIndentPhysical, IsRightIndentPhysical;
    public int FirstLineIndentTwips;        // negative = hanging
    public int SpaceBeforeTwips;
    public int SpaceAfterTwips;
    /// <summary>
    /// The space before or after a paragraph as Word takes it from a .docx or .doc (measured in Word, test-data/paged-spacing/space-limits.docx,
    /// NOTES.md): the low 16 bits, unsigned - 40000 is 2000 pt, 65736 is 10 pt, -200 is 3266.8 pt - and 65535 is none.
    /// (LibreOffice, writerfilter ConversionHelper.cxx convertTwipToMm100_Limited, takes any "after" from 32768 on as none.)
    /// </summary>
    public static int WordSpace(int twips) => (twips & 0xFFFF) is var space && space != 0xFFFF ? space : 0;
    /// <summary>
    /// A space as CSS. One past what Word's dialog takes (1584 pt, a wrong number in the file) is at most a page in the pages view, which gives
    /// the page's height: Word ends the page there, in a table cell too (space-cells.*), and a browser's table row runs on through empty pages.
    /// </summary>
    private static string SpaceCss(int twips) => IsCapped(twips) ? $"min({TwipsToPt(twips)}pt,var(--paged-body-height,{TwipsToPt(twips)}pt))" : TwipsToPt(twips) + "pt";
    private static bool IsCapped(int twips) => twips > 31681;
    /// <summary>The same from .rtf \sb and \sa (space-limits.rtf, space-bounds.rtf): past 31681 either way Word has no space, not the one set before it.</summary>
    public static int WordRtfSpace(int twips) => twips is > 31681 or < -31681 ? 0 : WordSpace(twips);
    public bool IsSpaceBeforeAuto;          // w:spacing beforeAutospacing, sprmPFDyaBeforeAuto, \sbauto: Word's HTML-style automatic spacing (ResolveAutoSpacing)
    public bool IsSpaceAfterAuto;           // w:spacing afterAutospacing
    public int LineSpacingTwipsOrAuto;      // >0 with IsLineSpacingAuto → multiple of 240
    public bool IsLineSpacingAuto = true;
    /// <summary>Not auto: the value is the exact line height (.docx lineRule exact, .doc / RTF negative dyaLine / \sl); otherwise it is a minimum (atLeast).</summary>
    public bool IsLineSpacingExact;

    /// <summary>
    /// One "line" of Word's proportional spacing as a multiple of the font size: Word counts auto spacing in 240ths of the
    /// font's single line height (ascent + descent), not of the em. 1.15 is that height for Times New Roman and Arial (the
    /// document stylesheet's base line-height uses the same figure); measured against LibreOffice's PDF: a 12 pt line with
    /// line=240 is 13.8 pt apart, with 276 (1.15) 15.9 pt.
    /// </summary>
    public const double SingleLineHeightEm = 1.15;
    /// <summary>
    /// A line height in em, written to 4 decimals: 3 decimals moved hon-yosef.doc's 13 pt David lines (1.15 x 2015/2048 em =
    /// 14.709 pt, written 1.131 = 14.703 pt, Chromium's 1/64 px floor 14.695 pt) 0.016 pt a line from Word's 14.712 pt average
    /// (Word's PDF, 414 lines on pages 2-60), about 0.6 pt a page.
    /// </summary>
    public const string LineHeightEmFormat = "0.####";

    /// <summary>
    /// One single-spaced line of a face in em: its hhea ascender - descender + line gap (<see cref="WordFontMetrics.LineHeightEm"/>),
    /// as Word spaces body text - Word's PDF of test-data/line-height/line-height-fonts-v1.docx: Times New Roman and Arial
    /// 1.150 em (hhea 1.1499, not their win 1.1074 / 1.1172), Calibri 1.221 (1.2207), David 0.984 (0.9839); the face of the
    /// text counts, not the paragraph mark's (David text in a Calibri-mark paragraph: 0.984). A face with no file or table:
    /// <see cref="SingleLineHeightEm"/>.
    /// </summary>
    public static double SingleLineHeightEmOf(string? fontName)
        => fontName is not { Length: > 0 } ? SingleLineHeightEm
         : WordFontMetrics.Of(fontName) is { LineHeightEm: > 0.3 and < 4 } face ? face.LineHeightEm
         : KnownLineHeightsEm.TryGetValue(fontName, out double known) ? known : SingleLineHeightEm;

    /// <summary>
    /// hhea line heights of faces read from Windows 11's font files (word-pdf.yml fontMetrics, 2026-12-02), for a machine
    /// without the file: David / David Bold 1505 - (-510) + 0 over 2048 units per em; Tahoma / Tahoma Bold 2049 - (-423) + 0
    /// over 2048 (word-pdf.yml run 49249344605; win ascent + descent the same), which Word spaces 10 pt lines of at 12 pt (run
    /// 49250648412, Bug51834.doc paragraphs 108-111). (Calibri, Cambria, Times New Roman,
    /// Arial come from <see cref="WordFontMetrics"/>'s own tables.)
    /// </summary>
    private static readonly Dictionary<string, double> KnownLineHeightsEm = new(StringComparer.OrdinalIgnoreCase) { ["David"] = 2015 / 2048.0, ["Tahoma"] = 2472 / 2048.0 };

    /// <summary>Whether the line height is a multiple of the text's single line (auto spacing, or none given: Word's single line).</summary>
    public bool HasAutoLineHeight => LineSpacingTwipsOrAuto <= 0 || IsLineSpacingAuto;

    /// <summary>Whether each line is as high as the spacing says, whatever stands in it.</summary>
    public bool HasExactLines => !HasAutoLineHeight && IsLineSpacingExact;

    /// <summary>That multiple: w:line / 240 for auto spacing, 1 when none is given.</summary>
    public double AutoLineMultiple => LineSpacingTwipsOrAuto <= 0 ? 1 : LineSpacingTwipsOrAuto / 240.0;

    /// <summary>
    /// An auto-spaced paragraph's open tag's line-height (written with <see cref="SingleLineHeightEm"/> at <paramref name="tagStart"/>)
    /// set to the multiple times <paramref name="singleLineEm"/> (<see cref="WordParagraphLineBoxes"/> chooses it). Unitless, so a
    /// run without a line-height of its own gets that many times its own size.
    /// </summary>
    public void SetAutoLineHeight(StringBuilder html, int tagStart, double singleLineEm)
    {
        if (Math.Abs(singleLineEm - SingleLineHeightEm) < 0.0005) return;
        int tagLength = html.ToString(tagStart, Math.Min(html.Length - tagStart, 4096)).IndexOf('>');
        if (tagLength < 0) return;
        if (LineSpacingTwipsOrAuto <= 0)
        {
            // no line spacing given anywhere: Word's single line (w:spacing line 240 auto); the stylesheet's 1.15 em otherwise
            string tag = html.ToString(tagStart, tagLength);
            string single = "line-height:" + singleLineEm.ToString(LineHeightEmFormat, CultureInfo.InvariantCulture) + ";";
            int style = tag.IndexOf("style=\"", StringComparison.Ordinal);
            if (style >= 0) html.Insert(tagStart + style + 7, single);
            else html.Insert(tagStart + tagLength, " style=\"" + single + "\"");
            return;
        }
        if (!IsLineSpacingAuto) return;
        string written = "line-height:" + (LineSpacingTwipsOrAuto / 240.0 * SingleLineHeightEm).ToString(LineHeightEmFormat, CultureInfo.InvariantCulture) + ";";
        int at = html.ToString(tagStart, tagLength).IndexOf(written, StringComparison.Ordinal);
        if (at < 0) return;
        html.Remove(tagStart + at, written.Length)
            .Insert(tagStart + at, "line-height:" + (LineSpacingTwipsOrAuto / 240.0 * singleLineEm).ToString(LineHeightEmFormat, CultureInfo.InvariantCulture) + ";");
    }
    /// <summary>Word 6/95 .doc only: sprmPNLvlAnm (1-9 outline, 10 numbering, 11 bullets, 12 pause; 0 none) and the sprmPAnld ANLD bytes - see DocBinaryWord6Numbering.</summary>
    public int Word6NumberingLevel;
    public byte[]? Word6Numbering;
    public int OutlineLevel = -1;           // 0-8 → heading 1-9
    public int NumberingId = -1;
    public int NumberingLevel;
    public bool IsInTable;
    public string? ShadingHex;              // paragraph background "RRGGBB"
    public bool DoesNotJoinBorder;          // .odt style:join-border="false"
    public bool IsContextualSpacing;        // no space between paragraphs of the same style
    public int FirstTabStopTwips;           // 0 = default stops; drives CSS tab-size
    /// <summary>The custom tab stops after every style layer (w:tabs; "clear" removes a stop inherited at the same position), by position.</summary>
    public WordTabStop[] TabStops = [];
    /// <summary>The document's default tab interval, twips (.docx w:defaultTabStop, .doc Dop dxaTab, RTF \deftab, ODT style:tab-stop-distance); 0 = 720.</summary>
    public int DefaultTabStopTwips;
    /// <summary>
    /// Tab positions count from the start indent, not from the text area's edge: OpenDocument's default (LibreOffice
    /// DocumentSettingId::TABS_RELATIVE_TO_INDENT, txttab.cxx NewTabPortion nTabLeft). Word measures them from the margin.
    /// </summary>
    public bool AreTabStopsRelativeToIndent;
    public string? StyleKey;                // what "same style" means for contextual spacing
    /// <summary>Resolved by the renderer, for a paragraph with contextual spacing (<see cref="ResolveContextualSpacing"/>): its space before / after counts for nothing.</summary>
    public bool DropsSpaceBefore, DropsSpaceAfter;

    /// <summary>
    /// Contextual spacing: a paragraph with the setting has no space of its own on a side where a paragraph of its style stands; what the other one has there
    /// is that one's to drop, and nothing is taken back. LibreOffice does the same: flowfrm.cxx <c>SwFlowFrame::CalcUpperSpace</c>, frmtool.cxx
    /// <c>GetSpacingValuesOfFrame</c>. Where the document adds two spaces up (PARA_SPACE_MAX there) the space before goes only when the paragraph above has the
    /// setting too (<c>CalcUpperSpace</c>: "FIXME: apply bHalfContextualSpacing"; Word drops it: NOTES.md).
    /// </summary>
    /// <param name="isSameStyleAbove">A paragraph of this one's style stands right above, <paramref name="isSameStyleBelow"/> right below.</param>
    /// <param name="isAboveContextual">Whether that one above has the setting too; asked only where spaces are added up.</param>
    /// <param name="usesLargerSpacing"><see cref="IWordDocumentWithParagraphSpacing.UsesLargerParagraphSpacing"/>.</param>
    public void ResolveContextualSpacing(bool isSameStyleAbove, bool isSameStyleBelow, bool usesLargerSpacing, Func<bool> isAboveContextual)
    {
        DropsSpaceBefore = isSameStyleAbove && (usesLargerSpacing || isAboveContextual());
        DropsSpaceAfter = isSameStyleBelow;
    }

    /// <summary>
    /// Contextual spacing between this paragraph and the one right above it in the same cell, text box, note, header or footer, both known: what of their spaces goes (<see cref="ResolveContextualSpacing"/>).
    /// True: the one above loses its space after.
    /// </summary>
    public bool ResolveContextualSpacingWith(WordParagraphFormatting above, bool usesLargerSpacing)
    {
        if (StyleKey is null || above.StyleKey != StyleKey) return false;
        DropsSpaceBefore = IsContextualSpacing && (usesLargerSpacing || above.IsContextualSpacing);
        return above.IsContextualSpacing;
    }

    /// <summary>The space after of the paragraph above, where it stands over this one's own space before (<see cref="AddSpaceOf"/>).</summary>
    public int SpaceAddedAboveTwips;

    /// <summary>
    /// Two paragraphs one under the other in a cell, a text box or a note: a browser puts them the larger of their two spaces apart. In a document that adds the two up
    /// (<see cref="IWordDocumentWithParagraphSpacing.UsesLargerParagraphSpacing"/> false; LibreOffice flowfrm.cxx SwFlowFrame::CalcUpperSpace with PARA_SPACE_MAX set) the space over the lower one holds both.
    /// </summary>
    public void AddSpaceOf(WordParagraphFormatting? above, bool usesLargerSpacing)
    {
        SpaceAddedAboveTwips = 0;
        if (usesLargerSpacing || above is null || above.DropsSpaceAfter || above.IsBorderJoinedBelow || DropsSpaceBefore || IsBorderJoinedAbove) return;
        if (above.SpaceAfterTwips > 0 && SpaceBeforeTwips > 0 && !IsCapped(above.SpaceAfterTwips + SpaceBeforeTwips)) SpaceAddedAboveTwips = above.SpaceAfterTwips;
    }

    /// <summary>
    /// Automatic spacing: 280 twips, or 100 where the document adds two spaces up (doNotUseHTMLParagraphAutoSpacing); unless it does, none before the first paragraph of the document, a cell or a text box and none
    /// after the last one of a cell or text box, but for a numbered one; and none between list paragraphs of the same list. LibreOffice: DomainMapper_Impl.cxx finishParagraph, ClearPreviousParagraph (.docx; in an .rtf's cell 24.2 keeps the space before, Word does not),
    /// ww8par.cxx AppendTextNode, ww8par2.cxx WW8TabDesc::SetPamInCell (.doc); Word 16: scripts/word-auto-space-probe.ps1.
    /// </summary>
    public void ResolveAutoSpacing(bool usesLargerSpacing, bool isFirst, bool isLast, Func<bool> isSameListAbove, Func<bool> isSameListBelow)
    {
        int automatic = usesLargerSpacing ? 280 : 100;
        if (IsSpaceBeforeAuto) SpaceBeforeTwips = usesLargerSpacing && isFirst || isSameListAbove() ? 0 : automatic;
        if (IsSpaceAfterAuto) SpaceAfterTwips = usesLargerSpacing && isLast && NumberingId <= 0 || isSameListBelow() ? 0 : automatic;
    }
    public string? BorderTopCss;            // CSS border values ("1pt solid #000"), null = none
    public string? BorderBottomCss;
    public string? BorderBetweenCss;        // w:pBdr/w:between: drawn between paragraphs of one border group
    public bool IsBorderJoinedAbove;        // same border group as the paragraph before: no top border (the between one instead), its spacing inside the box
    public bool IsBorderJoinedBelow;        // same border group as the paragraph after: no bottom border, its spacing inside the box
    // physical sides, a right-to-left paragraph too (Word 16.0.20625 measured on .docx / .doc / .rtf, NOTES "Home > Paragraph")
    public string? BorderLeftCss;
    public string? BorderRightCss;
    /// <summary>
    /// The distance between the text and each border, twips (.docx w:space, RTF \brsp); null = the default padding (1 pt above and
    /// below, 4 pt at the sides). Word measures it from the text to the line (ECMA-376 17.3.4 space: "the spacing offset ... between
    /// the text and this border").
    /// </summary>
    public int? BorderTopSpaceTwips, BorderBottomSpaceTwips, BorderLeftSpaceTwips, BorderRightSpaceTwips;
    /// <summary>The border box's shadow (.docx w:shadow, RTF \brdrsh): Word draws it right and below the box, as wide as the line; null = none.</summary>
    public string? BorderShadowColorCss;
    public double BorderShadowWidthPt;
    public WordRunFormatting RunFormatting = new();

    /// <summary>
    /// A drop cap: the number of lines the initial drops (0 = none). Word keeps the initial in a framed paragraph of its own
    /// (.docx w:framePr dropCap / lines / hSpace, .doc sprmPDcs + sprmPDxaFromText, RTF \dropcapli / \dropcapt); the
    /// renderers draw that paragraph at the start of the next one (<see cref="WordDropCapHtml"/>). ODT style:drop-cap is
    /// on the text paragraph itself (its first <see cref="DropCapCharacterCount"/> characters).
    /// </summary>
    public int DropCapLines;
    /// <summary>The frame the paragraph stands in, null when it is in the text (a drop cap is told above).</summary>
    public Html.WordParagraphFrame? Frame;

    /// <summary>How the text of the paragraph's frame runs, a w:textDirection name (tbRl, btLr ...); without a frame it says nothing (Word, v-no-frame of scripts/make-frame-cases.py).</summary>
    public string? FrameTextDirection;

    /// <summary>Set by the renderer for a framed paragraph of the body, not of a header, a table or a text box.</summary>
    public Html.WordParagraphFrame? BodyFrame;
    /// <summary>The paragraph above or below stands in the same frame.</summary>
    public bool SharesFrame;
    public double BodyFrameTextLeftPt;
    /// <summary>The initial sits in the margin, not in the text (.docx dropCap="margin", .doc fdct 2, RTF \dropcapt2).</summary>
    public bool IsDropCapInMargin;
    /// <summary>The gap between the initial and the text, twips (.docx hSpace, .doc sprmPDxaFromText, ODT style:distance).</summary>
    public int DropCapDistanceTwips;
    /// <summary>ODT only: how many characters of the paragraph the drop cap takes (style:length; 0 with lines = 1, "word" = -1).</summary>
    public int DropCapCharacterCount;

    /// <summary>Automatic hyphenation is off for this paragraph (.docx suppressAutoHyphens, .doc sprmPFNoAutoHyph, RTF \hyphpar0, ODT fo:hyphenate false).</summary>
    public bool IsAutoHyphenationSuppressed;
    /// <summary>ODT only: fo:hyphenate true on the paragraph's style (ODT has no document switch).</summary>
    public bool IsAutoHyphenationRequested;
    /// <summary>Resolved by the renderer: the document hyphenates automatically and this paragraph does not opt out → CSS hyphens:auto (with the paragraph's lang, which Chromium needs).</summary>
    public bool IsHyphenated;

    /// <summary>The indent on the paragraph's start side, twips (a physical left indent is the end side of a bidi paragraph, see <see cref="ToCss"/>).</summary>
    public int StartIndentTwips
        => (IsLeftIndentPhysical && IsRightToLeft ? 0 : LeftIndentTwips) + (IsRightIndentPhysical && IsRightToLeft ? RightIndentTwips : 0);

    public WordParagraphFormatting Clone()
    {
        var clone = (WordParagraphFormatting)MemberwiseClone();
        clone.RunFormatting = RunFormatting.Clone();
        return clone;
    }

    public string ToCss()
    {
        var css = new StringBuilder();
        int spaceBefore = DropsSpaceBefore ? 0 : SpaceBeforeTwips, spaceAfter = DropsSpaceAfter ? 0 : SpaceAfterTwips;
        if (Alignment is { } alignment)
            css.Append("text-align:").Append(alignment switch
            {
                WordParagraphAlignment.Center => "center",
                WordParagraphAlignment.Justify => "justify",
                WordParagraphAlignment.End => IsRightToLeft && !IsAlignmentPhysical ? "left" : "right",
                _ => IsRightToLeft && !IsAlignmentPhysical ? "right" : "left",
            }).Append(';');
        // Word's "left"/"right" indent are start/end in a bidi paragraph; CSS logical properties match.
        // A physical left indent is the end side of a bidi paragraph (LibreOffice ww8par6.cxx Read_LR swaps them the same way).
        int startIndent = StartIndentTwips, endIndent = LeftIndentTwips + RightIndentTwips - startIndent;
        if (BodyFrame?.BodyCss(SharesFrame, (IsRightToLeft ? endIndent : startIndent) / 20.0, (IsRightToLeft ? startIndent : endIndent) / 20.0, BodyFrameTextLeftPt) is { } frame) css.Append(frame);
        else
        {
            if (LeftIndentTwips != 0) css.Append(IsLeftIndentPhysical && IsRightToLeft ? "margin-inline-end:" : "margin-inline-start:").Append(TwipsToPt(LeftIndentTwips)).Append("pt;");
            if (RightIndentTwips != 0) css.Append(IsRightIndentPhysical && IsRightToLeft ? "margin-inline-start:" : "margin-inline-end:").Append(TwipsToPt(RightIndentTwips)).Append("pt;");
        }
        if (FirstLineIndentTwips != 0) css.Append("text-indent:").Append(TwipsToPt(FirstLineIndentTwips)).Append("pt;");
        // Inside a border group the spacing between the paragraphs is inside the box (padding), so the side borders run on. One past Word's limits
        // ends the page there (space-contextual.docx) and is a margin: a browser does not end a page inside a box's padding.
        if (spaceBefore != 0 && (!IsBorderJoinedAbove || IsCapped(spaceBefore))) css.Append("margin-top:").Append(SpaceCss(spaceBefore + SpaceAddedAboveTwips)).Append(';');
        if (spaceAfter != 0 && (!IsBorderJoinedBelow || IsCapped(spaceAfter))) css.Append("margin-bottom:").Append(SpaceCss(spaceAfter)).Append(';');
        if (ShadingHex is not null) css.Append("background-color:").Append(WordHtmlColor.Css(ShadingHex)).Append(';');
        if (FirstTabStopTwips > 0) css.Append("tab-size:").Append(TwipsToPt(FirstTabStopTwips)).Append("pt;");
        bool hasBorder = false;
        string? top = IsBorderJoinedAbove ? BorderBetweenCss : BorderTopCss;
        string? bottom = IsBorderJoinedBelow ? null : BorderBottomCss;
        foreach ((string property, string? value) in new[] { ("border-top", top), ("border-bottom", bottom),
                                                              ("border-left", BorderLeftCss), ("border-right", BorderRightCss) })
        {
            if (value is null or "none") continue;
            css.Append(property).Append(':').Append(value).Append(';');
            hasBorder = true;
        }
        if (hasBorder || IsBorderJoinedAbove || IsBorderJoinedBelow)
        {
            // a side without a line has no distance (Word's heading of hon-yosef.doc: a bottom border 4 pt from the text and none
            // above, Paragraph.Borders.DistanceFromTop 0 - its first line starts right after the spacing, word-pdf.yml paragraphInfo)
            static bool Drawn(string? line) => line is not (null or "none");
            string paddingTop = IsBorderJoinedAbove ? (IsCapped(spaceBefore) ? "0pt" : SpaceCss(spaceBefore)) : Drawn(top) ? Space(BorderTopSpaceTwips, "1pt") : "0pt";
            string paddingBottom = IsBorderJoinedBelow ? (IsCapped(spaceAfter) ? "0pt" : SpaceCss(spaceAfter)) : Drawn(bottom) ? Space(BorderBottomSpaceTwips, "1pt") : "0pt";
            string paddingLeft = Drawn(BorderLeftCss) ? Space(BorderLeftSpaceTwips, "4pt") : "0pt", paddingRight = Drawn(BorderRightCss) ? Space(BorderRightSpaceTwips, "4pt") : "0pt";
            if (paddingLeft == paddingRight) css.Append("padding:").Append(paddingTop).Append(' ').Append(paddingLeft).Append(' ').Append(paddingBottom).Append(';');
            else css.Append("padding-top:").Append(paddingTop).Append(";padding-bottom:").Append(paddingBottom)
                    .Append(";padding-left:").Append(paddingLeft).Append(";padding-right:").Append(paddingRight).Append(';');
            // the shadow runs along the right and the bottom of the box; inside a border group only the group's last paragraph has the bottom one
            if (BorderShadowColorCss is { } shadow && BorderShadowWidthPt > 0)
            {
                string width = BorderShadowWidthPt.ToString("0.##", CultureInfo.InvariantCulture) + "pt";
                css.Append("box-shadow:").Append(width).Append(' ').Append(IsBorderJoinedBelow ? "0" : width).Append(" 0 0 ").Append(shadow).Append(';');
            }
        }
        if (LineSpacingTwipsOrAuto > 0)
        {
            if (IsLineSpacingAuto) css.Append("line-height:").Append((LineSpacingTwipsOrAuto / 240.0 * SingleLineHeightEm).ToString(LineHeightEmFormat, CultureInfo.InvariantCulture)).Append(';');
            else if (IsLineSpacingExact) css.Append("line-height:").Append(TwipsToPt(LineSpacingTwipsOrAuto)).Append("pt;");
            // at least: the single line height unless the stated minimum is larger
            else css.Append("line-height:max(").Append(SingleLineHeightEm.ToString("0.##", CultureInfo.InvariantCulture)).Append("em,").Append(TwipsToPt(LineSpacingTwipsOrAuto)).Append("pt);");
        }
        if (IsHyphenated) css.Append("hyphens:auto;");
        // lines go on the runs: a child cannot remove a parent's line, nor can a run shown again in a style of hidden text be seen in a hidden paragraph
        WordRunFormatting own = RunFormatting.WithoutBaselineShift();
        if (own.IsHidden) { own = own.Clone(); own.IsHidden = false; }
        css.Append(own.ToCss(null, WordDecorationOutput.None));
        return css.ToString();
    }

    /// <summary>
    /// What makes consecutive paragraphs one border group (ECMA-376 §17.3.1.24 pBdr: "the same set of paragraph border
    /// settings"; Open-Xml-PowerTools' CreateBorderDivs also requires the same indents): every border and the indents.
    /// Null when the paragraph has no border at all.
    /// </summary>
    public string? BorderGroupKey
        => DoesNotJoinBorder || BorderTopCss is null or "none" && BorderBottomCss is null or "none" && BorderLeftCss is null or "none" && BorderRightCss is null or "none"
           && BorderBetweenCss is null or "none"
            ? null
            : string.Join("|", BorderTopCss, BorderBottomCss, BorderLeftCss, BorderRightCss, BorderBetweenCss, LeftIndentTwips, RightIndentTwips,
                          BorderTopSpaceTwips, BorderBottomSpaceTwips, BorderLeftSpaceTwips, BorderRightSpaceTwips, BorderShadowColorCss, BorderShadowWidthPt);

    private static string Space(int? twips, string fallback) => twips is { } value ? TwipsToPt(value) + "pt" : fallback;

    /// <summary>The lang attribute for a hyphenated paragraph (Chromium hyphenates only text whose language it knows); null otherwise.</summary>
    public string? HyphenationLanguageAttribute
        => IsHyphenated && RunFormatting.Language is { Length: > 0 } language && language.All(c => char.IsLetterOrDigit(c) || c == '-')
            ? "lang=\"" + language + "\"" : null;

    /// <summary>
    /// What the client-side tab layout needs (the page's tab pass, fastDocViewTabs.ts): <c>data-tabs="D S F R;pos a l;..."</c> with
    /// D the default interval, S the start indent, F the first-line indent (pt), R 1 when stops count from the indent, then the
    /// stops by position (pt): a = l(eft) c(enter) r(ight) d(ecimal) b(ar), l = the leader: "" none, d dot, h hyphen, u underscore,
    /// H heavy, m middle dot; a decimal stop that aligns on another character than '.' adds its UTF-16 code ("200 d  44": a comma).
    /// Null when the browser's own tabs already land where Word puts them (no stops, no indent, the
    /// default 36 pt interval: CSS tab-size 36pt counts from the same edge).
    /// </summary>
    public string? TabStopsAttribute
    {
        get
        {
            int interval = DefaultTabStopTwips > 0 ? DefaultTabStopTwips : 720;
            int start = StartIndentTwips;
            if (TabStops.Length == 0 && interval == 720 && start == 0 && FirstLineIndentTwips >= 0) return null;
            var value = new StringBuilder("data-tabs=\"");
            value.Append(TwipsToExactPt(interval)).Append(' ').Append(TwipsToExactPt(start)).Append(' ').Append(TwipsToExactPt(FirstLineIndentTwips))
                 .Append(' ').Append(AreTabStopsRelativeToIndent ? '1' : '0');
            foreach (WordTabStop stop in TabStops)
            {
                char alignment = stop.Alignment switch { "center" => 'c', "right" or "end" => 'r', "decimal" => 'd', "bar" => 'b', "clear" => '\0', _ => 'l' };
                if (alignment == '\0') continue;
                value.Append(';').Append(TwipsToExactPt(stop.PositionTwips)).Append(' ').Append(alignment).Append(' ').Append(stop.Leader switch
                {
                    "dot" => "d", "hyphen" => "h", "underscore" => "u", "heavy" => "H", "middleDot" => "m", _ => "",
                });
                char decimalCharacter = stop.DecimalCharacter != '\0' ? stop.DecimalCharacter : SystemDecimalSymbol;
                if (alignment == 'd' && decimalCharacter != '.') value.Append(' ').Append(((int)decimalCharacter).ToString(CultureInfo.InvariantCulture));
            }
            return value.Append('"').ToString();
        }
    }

    /// <summary>The paragraph tag's extra attributes: the hyphenation language and the tab layout data.</summary>
    public string? ParagraphAttributes
        => (HyphenationLanguageAttribute, TabStopsAttribute) switch
        {
            (null, var tabs) => tabs,
            (var language, null) => language,
            (var language, var tabs) => language + " " + tabs,
        };

    /// <summary>
    /// The character Word's decimal stops align on: the system's decimal symbol (Windows Region settings), not the document's language
    /// nor settings w:decimalSymbol (Word 16, 2026-11-25: "12.34" / "12,34" / "1.234,5" in en-US and de-DE runs, documents with
    /// en-US / de-DE defaults and decimalSymbol "," / ".", all aligned on '.' under a '.' system symbol; test-data/tab-stops/
    /// tab-stops-decimal-v1). LibreOffice does the same for a stop without its own character (editeng/source/items/paraitem.cxx:1008-1011,
    /// SvxTabStop::fillDecimal: the system locale's separator). The host's current culture by default (on Windows it carries the
    /// user's Region override; WASM's invariant culture gives '.'); a host may set it.
    /// </summary>
    public static char SystemDecimalSymbol { get; set; } = CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator is { Length: > 0 } symbol ? symbol[0] : '.';

    private static string TwipsToExactPt(int twips) => (twips / 20.0).ToString("0.##", CultureInfo.InvariantCulture);

    public static string TwipsToPt(int twips) => (twips / 20.0).ToString("0.#", CultureInfo.InvariantCulture);
}

/// <summary>
/// A custom tab stop (ECMA-376 §17.3.1.37): position in twips, alignment (ST_TabJc: left, center, right, decimal, bar, num, start, end)
/// and leader (ST_TabTlc). <paramref name="DecimalCharacter"/>: the character a decimal stop aligns on when the format names one
/// (OpenDocument style:char); '\0' = the system's decimal symbol, as Word uses (<see cref="WordParagraphFormatting.SystemDecimalSymbol"/>).
/// </summary>
public readonly record struct WordTabStop(int PositionTwips, string Alignment, string Leader, char DecimalCharacter = '\0');
