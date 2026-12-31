namespace FastDocView.Html;

/// <summary>A page as an object's size in percent and a table's place see it (points): the paper and where the text stands on it, 0 = not known; and whether its section runs from the right.</summary>
public readonly record struct WordPageBox(double WidthPt, double HeightPt, double TextLeftPt, double TextWidthPt, double TextTopPt, double TextHeightPt, bool IsRightToLeft = false)
{
    /// <summary>The margin after the text on each axis.</summary>
    public double RightPt => WidthPt > 0 && TextWidthPt > 0 ? Math.Max(0, WidthPt - TextLeftPt - TextWidthPt) : 0;
    public double BottomPt => HeightPt > 0 && TextHeightPt > 0 ? Math.Max(0, HeightPt - TextTopPt - TextHeightPt) : 0;

    public static WordPageBox Of(in WordDocumentSection section)
    {
        static double Known(int twips) => twips > 0 ? twips / 20.0 : 0;
        bool hasHeight = section is { PageHeightTwips: > 0, TopMarginTwips: >= 0, BottomMarginTwips: >= 0 };
        return new(Known(section.PageWidthTwips), Known(section.PageHeightTwips), Known(section.ColumnLeftTwips), Known(section.TextWidthTwips), Known(section.TopMarginTwips),
                   hasHeight ? Known(section.PageHeightTwips - section.TopMarginTwips - section.BottomMarginTwips) : 0, section.IsRightToLeft);
    }
}

/// <summary>What a size in percent is of: the text between the margins, the paper, or the margin before the text (left, top) / after it (right, bottom). <see cref="Unknown"/>: the size saved beside the percent stays.</summary>
public enum WordSizeOrigin { Margin, Page, LeadingMargin, TrailingMargin, Unknown }

/// <summary>
/// An object's size in percent of its page, for every format. It is what counts; the length saved beside it is only what the size was when the file was last saved.
/// Real Word (scripts/word-relative-size-probe.ps1): dml-shape-relsize.docx, wp:extent 88 x 63 pt, 40 % / 20 % of the margins' 468 x 640.3 pt = 187.2 x 128.1 pt; a group the same.
/// Saved by Word as .rtf and .doc, and the .rtf's box made 50 x 35 pt larger, it opens them at the percent too, 1 to 2 pt less.
/// LibreOffice the same (GraphicImport.cxx lcl_attribute CT_SizeRelH / CT_SizeRelV, fly.cxx SwFlyFrame::CalcRel), but rounded to whole percents; Word does not round (rel-size-round.docx:
/// 7.6 % of 595.3 = 45.25 pt).
/// A page whose size the file does not say: the saved length stays.
/// </summary>
/// <param name="WidthPercent">0 = the width is a length.</param>
/// <param name="HeightPercent">0 = the height is a length.</param>
public readonly record struct WordRelativeSize(double WidthPercent, WordSizeOrigin WidthOf, double HeightPercent, WordSizeOrigin HeightOf)
{
    /// <summary>The size on <paramref name="page"/> of an object saved as <paramref name="widthPt"/> x <paramref name="heightPt"/>.</summary>
    /// <param name="hasVerticalText">Its text runs down or up: Word keeps the saved width (tbrl-textbox.docx: 186.8 pt beside 40 % = 187.2, and 236.8 when the .rtf says so; fdo78957.docx: 32.25 pt beside 5 % of 414).</param>
    /// <param name="fitsText">The object is as high as its text: Word leaves its percent out (tdf115719.docx: 20 % of 720 pt, drawn 52.9 pt and 344.9 pt high).</param>
    public (double WidthPt, double HeightPt) On(in WordPageBox page, double widthPt, double heightPt, bool fitsText = false, bool hasVerticalText = false)
    {
        double across = WidthOf switch
        {
            WordSizeOrigin.Margin => page.TextWidthPt,
            WordSizeOrigin.Page => page.WidthPt,
            WordSizeOrigin.LeadingMargin => page.TextLeftPt,
            WordSizeOrigin.TrailingMargin => page.RightPt,
            _ => 0,
        };
        double down = HeightOf switch
        {
            WordSizeOrigin.Margin => page.TextHeightPt,
            WordSizeOrigin.Page => page.HeightPt,
            WordSizeOrigin.LeadingMargin => page.TextTopPt,
            WordSizeOrigin.TrailingMargin => page.BottomPt,
            _ => 0,
        };
        return (WidthPercent > 0 && across > 0 && !hasVerticalText ? across * WidthPercent / 100 : widthPt, HeightPercent > 0 && down > 0 && !fitsText ? down * HeightPercent / 100 : heightPt);
    }

    /// <summary>The OfficeArt properties pctHoriz, pctVert (tenths of a percent), sizerelh, sizerelv (0 margin, 1 page, 2 / 3 the margin before / after the text, 4 inside, 5 outside;
    /// not given = the page) of .doc and .rtf, as Word writes and reads them (the probe above); LibreOffice rtfsdrimport.cxx RTFSdrImport::resolve reads 0 and 1 from .rtf, and nothing from .doc.</summary>
    public static WordRelativeSize FromOfficeArt(long across, long down, long acrossOf, long downOf) =>
        new(Math.Max(0, across / 10.0), Origin(acrossOf), Math.Max(0, down / 10.0), Origin(downOf));

    private static WordSizeOrigin Origin(long value) => value switch { 0 => WordSizeOrigin.Margin, 1 => WordSizeOrigin.Page, 2 or 5 => WordSizeOrigin.LeadingMargin, 3 or 4 => WordSizeOrigin.TrailingMargin, _ => WordSizeOrigin.Unknown };

    /// <summary>What wp14:sizeRelH / sizeRelV relativeFrom and VML's mso-width-relative / mso-height-relative name (not given = the page: Word saved tdf120547.docx's 42 % as 257.7 of 612 pt).
    /// The inside margin is the right one and the outside margin the left one, on every page: Word (tdf133861_RelativeAnchorWidthFromInsideOutsideMargin.docx, margins 127.6 and 72 pt, pages 1 and 2 alike: 70.5 inside,
    /// 126.2 outside), and LibreOffice (GraphicImport.cxx: insideMargin = PAGE_RIGHT, outsideMargin = PAGE_LEFT).</summary>
    public static WordSizeOrigin Origin(string? relativeFrom) => relativeFrom switch
    {
        "margin" => WordSizeOrigin.Margin,
        null or "page" => WordSizeOrigin.Page,
        "leftMargin" or "outsideMargin" or "topMargin" or "left-margin-area" or "outer-margin-area" or "top-margin-area" => WordSizeOrigin.LeadingMargin,
        "rightMargin" or "insideMargin" or "bottomMargin" or "right-margin-area" or "inner-margin-area" or "bottom-margin-area" => WordSizeOrigin.TrailingMargin,
        _ => WordSizeOrigin.Unknown,
    };
}
