namespace FastDocView.Html;

/// <summary>
/// Where a table wider than the text area stands on a page: in the middle it goes out on both sides, set to its end side it goes out at its start, and from its own start it goes out at the end (Word 16:
/// scripts/word-rtl-tables-probe.ps1; LibreOffice the same but for right-to-left tables). By "auto" margins, right for a table that fits, the browser begins one that is too wide at the left whatever they say.
/// For the page alone (paged-view PAGED_FLOW_CSS, --side-start): the continuous view cannot be scrolled to what is out on the left.
/// </summary>
internal static class WordTableSides
{
    public static string Centered(int widthTwips, double textWidthPt) => Css(widthTwips, textWidthPt, $"calc((100% - {Points(widthTwips)}) / 2)", $"calc((100% - {Points(widthTwips)}) / 2)");
    public static string AtEnd(int widthTwips, double textWidthPt) => Css(widthTwips, textWidthPt, $"calc(100% - {Points(widthTwips)})", "0px");
    public static string AtStart(int widthTwips, int indentTwips, double textWidthPt) => Css(widthTwips, textWidthPt - indentTwips / 20.0, Points(indentTwips), $"calc(100% - {Points(widthTwips + indentTwips)})");

    /// <summary>
    /// In a right-to-left section of a document of Word 2013 or later no table begins left of the text: one that would (in the middle, at an end, or from the right and too wide) begins at the text's left edge and
    /// goes out at the right; only a left-to-right table's own indent takes it further left (Word 16, the same probe: tables of 440 to 600 pt in 468; before Word 2013, and in a left-to-right section, they do go out).
    /// </summary>
    public static string AtLeft(int widthTwips, double roomPt, bool isRightToLeft)
    {
        string rest = $"calc(100% - {Points(widthTwips)})";
        return isRightToLeft ? Css(widthTwips, roomPt, rest, "0px") : Css(widthTwips, roomPt, "0px", rest);
    }

    /// <summary>The margins of a table that begins at its own start side, so far in: what holds in the continuous view too.</summary>
    public static string StartCss(int indentTwips) => (indentTwips == 0 ? "" : "margin-inline-start:" + Points(indentTwips) + ";") + "margin-inline-end:auto;";

    private static string Points(int twips) => WordParagraphFormatting.TwipsToPt(twips) + "pt";
    private static string Css(int widthTwips, double roomPt, string start, string end) => widthTwips / 20.0 > roomPt && widthTwips > 0 && roomPt > 0 ? $"--side-start:{start};--side-end:{end};" : "";
}
