namespace FastDocView.Html;

/// <summary>
/// A Word frame: a paragraph taken out of the text and put at a place of its own (.docx w:framePr without a drop cap). Paragraphs one after another with the same
/// frame stand in one (LibreOffice DomainMapper_Impl.cxx finishParagraph). Lengths in twips; origins "text", "margin", "page"; a value that is not said is null.
/// </summary>
public sealed record WordParagraphFrame
{
    public int Width { get; init; }                          // 0: as wide as its text
    public int Height { get; init; }                         // 0: as high as its text
    public bool IsHeightExact { get; init; }
    public int? X { get; init; }
    public int? Y { get; init; }
    public string? AlignX { get; init; }                     // left, center, right, inside, outside
    public string? AlignY { get; init; }                     // top, center, bottom, inside, outside (inline: an ordinary paragraph)
    public string OriginX { get; init; } = "text";
    public string? OriginY { get; init; }
    public string? Wrap { get; init; }
    public int SpaceX { get; init; }
    public int SpaceY { get; init; }

    /// <summary>A paragraph "inline" is no frame (DomainMapper.cxx LN_CT_FramePr_yAlign: frame mode off; Word prints it in the text).</summary>
    public bool IsInline => Y is null && AlignY == "inline";

    /// <summary>
    /// How the frame stands in a header or footer, as the objects there do. Word flows the text beside it on both sides; CSS has floats at an edge only, so a frame at
    /// the left or right that stands from its text is one, and any other goes out of the text's flow, to its place on the page: that text would run under it.
    /// </summary>
    /// <param name="topMarginPt">The section's own top margin: a place from the margin counts from it, not from where a high header moved the body (Word, h-anchor-missing-y).</param>
    /// <param name="holdsSeveral">Two paragraphs or more: as wide as the column when it says no width (LibreOffice fly.cxx lcl_CalcAutoWidth, tdf#124423; Word too).</param>
    /// <param name="isLast">Nothing stands after it: it keeps its line (Word has an empty paragraph there).</param>
    public WordPictureLayout StoryLayout(double columnWidthPt, double topMarginPt, bool holdsSeveral, bool isLast, double boxSpacePt = 0)
    {
        // a place that is given goes before an alignment (Word, h-x-and-align and h-y-and-align of scripts/make-frame-cases.py)
        string? alignX = X is null ? AlignX : null, alignY = Y is null ? AlignY : null;
        // (no origin: the margin, in Word also without a place; LibreOffice takes the text then, MakeFrameProperties)
        bool isFromText = OriginY == "text", isNear = isFromText && OriginX != "page" && X is null or 0 or 1;
        double Pt(int twips) => twips / 20.0;
        bool isRight = alignX is "right" or "outside";
        var layout = new WordPictureLayout(Width > 0 ? Pt(Width) + boxSpacePt : holdsSeveral ? columnWidthPt : 0, Pt(Height), WordPictureWrap.Square,
                                           isRight ? WordPictureSide.Right : alignX == "center" ? WordPictureSide.Center : WordPictureSide.Left,
                                           0, isRight ? 0 : Pt(SpaceX), Pt(SpaceY), isRight ? Pt(SpaceX) : 0,
                                           ColumnWidthPt: columnWidthPt, VerticalOffsetPt: isFromText && Y is < -1 or > 1 ? Pt(Y!.Value) : 0);
        if (isLast || isFromText && Wrap == "notBeside") return layout with { Wrap = WordPictureWrap.TopAndBottom, LeftPt = 0, RightPt = 0, OffsetPt = X is > 1 ? Pt(X.Value) : 0 };
        if (isNear && alignX != "center" && Wrap != "none") return layout;
        WordStoryPlace left = OriginX == "page" && alignX is "left" or "inside" ? new("leftMargin", "right", 0)         // beside the text, not at the paper's edge
                            : OriginX == "page" && isRight ? new("rightMargin", null, 0)                                 // (Word, h-page-right; ww8par6.cxx WW8SwFlyPara)
                            : new(OriginX == "text" ? "column" : OriginX, alignX, Pt(X ?? 0));
        return layout with
        {
            Wrap = WordPictureWrap.None, IsBehindText = false, StoryLeft = left,
            StoryTop = isFromText ? null : OriginY != "page" && alignY is null && topMarginPt > 0 ? new("page", null, topMarginPt + Pt(Y ?? 0)) : new(OriginY ?? "margin", alignY, Pt(Y ?? 0)),
        };
    }
}
