using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Html;

/// <summary>
/// A Word frame: a paragraph taken out of the text and put at a place of its own (.docx w:framePr without a drop cap, .doc sprmPPc and those beside it, RTF \posx, \absw, \phmrg ...). Paragraphs one after another with the same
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
    /// How the frame stands in a header or footer. The text goes round it only in a .docx of compatibility mode 15 (Word; LibreOffice txtfly.cxx InitAnchoredObjList,
    /// bWordCompatibility); in every other file it takes no room and long text runs under it. CSS has text at one side of an object only: of the frames the text goes round,
    /// those at the left or right are floats, and any other takes no room either.
    /// </summary>
    /// <param name="topMarginPt">The section's own top margin: a place from the margin counts from it, not from where a high header moved the body (Word, h-anchor-missing-y).</param>
    /// <param name="holdsSeveral">Two paragraphs or more: as wide as the column when it says no width (LibreOffice fly.cxx lcl_CalcAutoWidth, tdf#124423; Word too).</param>
    /// <param name="hasTextBeside">Whether the story has text of its own.</param>
    private void AppendStoryCss(StringBuilder css, double columnWidthPt, double topMarginPt, bool textGoesRound, bool holdsSeveral, bool hasTextBeside, double linesLeftPt, double linesRightPt)
    {
        double Pt(int twips) => twips / 20.0;
        string Points(double points) => points.ToString("0.##", CultureInfo.InvariantCulture) + "pt";
        // a place that is given goes before an alignment (Word, h-x-and-align and h-y-and-align of scripts/make-frame-cases.py)
        string? alignX = X is null ? AlignX : null, alignY = Y is null ? AlignY : null;
        // no origin: the margin; in the older files the text when no place is given (Word, m14-anchor-missing; ww8par6.cxx WW8FlyPara::Read, #i8798#)
        bool isFromText = OriginY == "text" || !textGoesRound && Y is null && alignY is null;
        bool isRight = alignX is "right" or "outside", isPerPage = alignX is "inside" or "outside";
        if (Width > 0 || holdsSeveral) css.Append("width:").Append(Points(Width > 0 ? Pt(Width) : columnWidthPt)).Append(';');
        // (not fit-content: beside its place that is the room left there, a letter wide at the margin)
        else css.Append("width:max-content;max-width:").Append(Points(columnWidthPt)).Append("!important;");
        if (Height > 0) css.Append(IsHeightExact ? "height:" : "min-height:").Append(Points(Pt(Height))).Append(IsHeightExact ? ";overflow-y:clip;" : ";");
        css.Append("padding:0;border:0;");

        // (its space above does not move it: Word, h-space)
        double down = isFromText && Y is < -1 or > 1 ? Pt(Y!.Value) : 0, under = Pt(SpaceY), offset = Pt(X ?? 0);
        if (isFromText && textGoesRound && Wrap == "notBeside")
        {
            css.Append("display:block;margin:").Append(Points(down)).Append(' ').Append(isRight ? "0 " : "auto ").Append(Points(under)).Append(' ')
               .Append(alignX == "center" || isRight ? "auto;" : Points(offset) + ";");
            return;
        }
        // (inside and outside change their sides on every even page, which a float does not: only where text would run under them)
        if (isFromText && textGoesRound && Wrap != "none" && OriginX != "page" && alignX != "center" && X is null or <= 1 && (!isPerPage || hasTextBeside))
        {
            // a frame's lines hang out of it and the text keeps 1.5 pt from them (Word, the h-box cases)
            double lines = isRight ? linesLeftPt : linesRightPt, beside = Pt(SpaceX) + (lines > 0 ? lines + 1.5 : 0);
            css.Append(isRight ? "float:right;margin:" : "float:left;margin:").Append(Points(down)).Append(' ').Append(Points(isRight ? 0 : beside)).Append(' ')
               .Append(Points(under)).Append(' ').Append(Points(isRight ? beside : X is < 0 ? offset : 0)).Append(';');
            if (down > 0) css.Append("shape-outside:inset(").Append(Points(down)).Append(" 0 0);");       // the lines above it keep their width
            return;
        }
        if (isFromText && OriginX != "page" && !isPerPage)
        {
            // a float that is no wider than nothing: the text keeps its lines, the story is as high as it reaches
            css.Append("float:left;position:relative;margin:").Append(Points(down)).Append(" -100% 0 0;");
            if (alignX == "center") css.Append("left:50%;translate:-50%;");
            else if (isRight) css.Append("left:100%;translate:-100%;");
            else if (offset != 0) css.Append("left:").Append(Points(offset)).Append(';');
            return;
        }
        WordStoryPlace left = OriginX == "page" && alignX == "left" ? new("leftMargin", "right", 0)                      // beside the text, not at the paper's edge
                            : OriginX == "page" && alignX == "right" ? new("rightMargin", null, 0)                       // (Word, h-page-right; ww8par6.cxx WW8SwFlyPara)
                            : OriginX == "page" && isPerPage ? new(alignX + "Margin", isRight ? "inside" : "outside", 0)
                            : new(OriginX == "text" ? "column" : OriginX, alignX, offset);
        WordPictureHtml.AppendPlacement(css, new WordPictureLayout(0, 0, WordPictureWrap.None, WordPictureSide.Left, 0, 0, 0, 0, VerticalOffsetPt: down, IsBehindText: false, StoryLeft: left,
            StoryTop: isFromText ? null : OriginY != "page" && alignY is null && topMarginPt > 0 ? new("page", null, topMarginPt + Pt(Y ?? 0)) : new(OriginY ?? "margin", alignY, Pt(Y ?? 0))));
    }

    /// <summary>
    /// The frames among a header's or footer's paragraphs, null standing for a table (a frame in one is an ordinary paragraph: DomainMapper_Impl.cxx CheckUnregisteredFrameConversion;
    /// Word, h-in-cell): the first and the last paragraph of each and what is written before the first; after the last comes <see cref="Close"/>.
    /// </summary>
    public static IEnumerable<(int First, int Last, string Open)> OfStory(IReadOnlyList<(WordParagraphFormatting? Formatting, bool HasText)> paragraphs, double columnWidthPt, double topMarginPt,
                                                                          bool textGoesRound)
    {
        WordParagraphFrame? FrameAt(int at) => paragraphs[at].Formatting?.Frame is { IsInline: false } frame ? frame : null;
        bool hasText = false;
        for (int i = 0; i < paragraphs.Count; i++) hasText |= FrameAt(i) is null && (paragraphs[i].Formatting is null || paragraphs[i].HasText);
        for (int first = 0, last; first < paragraphs.Count; first = last + 1)
        {
            last = first;
            if (FrameAt(first) is not { } frame) continue;
            while (last + 1 < paragraphs.Count && frame.Equals(FrameAt(last + 1))) last++;
            WordParagraphFormatting formatting = paragraphs[first].Formatting!;
            double linesLeft = LinesPt(formatting.BorderLeftCss, formatting.BorderLeftSpaceTwips), linesRight = LinesPt(formatting.BorderRightCss, formatting.BorderRightSpaceTwips);
            var html = new StringBuilder("<span class=\"text-box\" style=\"box-sizing:border-box;overflow-wrap:break-word;");
            frame.AppendStoryCss(html, columnWidthPt, topMarginPt, textGoesRound, holdsSeveral: last > first, hasText, linesLeft, linesRight);
            if (DocxHtml.DocxTableFormatting.TextDirectionCss(formatting.FrameTextDirection) is { } direction)      // (.doc and .rtf too, as Word; LibreOffice reads it in .docx only: ww8par6.cxx PFrameTextFlow)
            {
                html.Append("\"><span style=\"display:block;width:100%;").Append(frame.IsHeightExact && frame.Height > 0 ? "height:100%;" : "height:max-content;min-height:inherit;").Append(direction).Append("\">");
                yield return (first, last, html.ToString());
                continue;
            }
            // its lines hang out at the sides, its text begins at its place (Word)
            html.Append("\"><span style=\"display:block;margin:0 -").Append(linesRight.ToString("0.##", CultureInfo.InvariantCulture)).Append("pt 0 -")
                .Append(linesLeft.ToString("0.##", CultureInfo.InvariantCulture)).Append("pt\">");
            yield return (first, last, html.ToString());
        }
    }

    /// <summary>
    /// A framed paragraph of the body: a block of its own as before, in the text, with the frame's width and its side or distance in the column - in place of the paragraph's margins, its
    /// indents inside the frame. Nothing is said for paragraphs that share a frame without a width: that is the column's (fly.cxx lcl_CalcAutoWidth). A place outside the column is its edge.
    /// </summary>
    /// <param name="textLeftPt">Where the column begins on the page.</param>
    public string? BodyCss(bool isShared, double leftIndentPt, double rightIndentPt, double textLeftPt)
    {
        if (Width == 0 && isShared) return null;
        static string Points(double points) => points.ToString("0.##", CultureInfo.InvariantCulture) + "pt";
        string? alignX = X is null ? AlignX : null;
        double width = Width / 20.0, offset = Math.Max(0, (X ?? 0) / 20.0 - (OriginX == "page" && X is not null ? textLeftPt : 0));
        var css = new StringBuilder("box-sizing:content-box;max-width:100%;width:").Append(Width > 0 ? Points(Math.Max(0, width - leftIndentPt - rightIndentPt)) : "fit-content").Append(';');
        if (alignX is "center") css.Append("margin-left:auto;margin-right:auto;");
        else if (alignX is "right" or "outside") css.Append("margin-left:auto;margin-right:").Append(Points(rightIndentPt)).Append(';');
        else if (offset <= 1) css.Append("margin-left:").Append(Points(leftIndentPt)).Append(";margin-right:auto;");
        else if (Width > 0) css.Append("margin-left:calc(").Append(Points(leftIndentPt)).Append(" + max(0px,min(").Append(Points(offset)).Append(",100% - ").Append(Points(width)).Append(")));margin-right:auto;");
        else css.Append("margin-left:min(").Append(Points(offset + leftIndentPt)).Append(",50%);margin-right:auto;");      // (as wide as its text: how wide is not known here)
        if (Height > 0 && !isShared) css.Append("min-height:").Append(Points(Height / 20.0)).Append(';');                  // (exactly that high: Word cuts the text there, here it is all shown)
        return css.ToString();
    }

    public const string Close = "</span></span>";

    /// <summary>The room a paragraph's line at a side takes: its space and its width.</summary>
    private static double LinesPt(string? line, int? spaceTwips)
        => line is null or "none" ? 0 : (spaceTwips ?? 80) / 20.0 + (Regex.Match(line, @"([\d.]+)pt") is { Success: true } width ? double.Parse(width.Groups[1].Value, CultureInfo.InvariantCulture) : 0);
}
