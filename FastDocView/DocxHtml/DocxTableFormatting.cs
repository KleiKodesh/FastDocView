using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FastDocView.Html;

namespace FastDocView.DocxHtml;

/// <summary>
/// Table and cell properties → CSS (ECMA-376 §17.4): widths (tblW / tcW in twips, fiftieths of a
/// percent, or auto), borders (tblBorders / tcBorders, w:sz in eighths of a point), cell margins
/// (tblCellMar), vertical alignment (vAlign) and cell shading. Cell borders override the table's.
/// </summary>
public static class DocxTableFormatting
{
    private static readonly XNamespace W = DocxStyleCascade.W;

    /// <summary>Per-side CSS border values ("1pt solid #000" / "none"); null side = not specified.</summary>
    public sealed record Borders(string? Top, string? Start, string? Bottom, string? End, string? InsideHorizontal, string? InsideVertical)
    {
        public static readonly Borders None = new(null, null, null, null, null, null);
    }

    public static string? WidthCss(XElement? width)
    {
        if (width is null) return null;
        string type = (string?)width.Attribute(W + "type") ?? "dxa";
        if (!int.TryParse((string?)width.Attribute(W + "w"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) || value <= 0) return null;
        return type switch
        {
            "dxa" => WordParagraphFormatting.TwipsToPt(value) + "pt",
            "pct" => (value / 50.0).ToString("0.#", CultureInfo.InvariantCulture) + "%",
            _ => null,
        };
    }

    public static Borders ReadBorders(XElement? borders) => ReadBorders(borders, null);

    public static Borders ReadBorders(XElement? borders, DocxTheme? theme)
    {
        if (borders is null) return Borders.None;
        return new Borders(
            BorderCss(borders.Element(W + "top"), theme),
            BorderCss(borders.Element(W + "start") ?? borders.Element(W + "left"), theme),
            BorderCss(borders.Element(W + "bottom"), theme),
            BorderCss(borders.Element(W + "end") ?? borders.Element(W + "right"), theme),
            BorderCss(borders.Element(W + "insideH"), theme),
            BorderCss(borders.Element(W + "insideV"), theme));
    }

    /// <summary>One border element → CSS, or null when absent.</summary>
    public static string? BorderCss(XElement? border) => BorderCss(border, null);

    /// <summary>One border element → CSS; the color goes through the theme (themeColor + tint / shade supersede @color, §17.3.2.3).</summary>
    public static string? BorderCss(XElement? border, DocxTheme? theme)
    {
        if (border is null) return null;
        string style = (string?)border.Attribute(W + "val") ?? "single";
        if (style is "nil" or "none") return "none";
        int eighths = DocxStyleCascade.TwipsAttribute(border, "sz") ?? 4;
        string width = Math.Max(0.25, eighths / 8.0).ToString("0.##", CultureInfo.InvariantCulture) + "pt";
        string cssStyle = style switch { "double" => "double", "dotted" => "dotted", "dashed" or "dashSmallGap" => "dashed", _ => "solid" };
        string? color = DocxTheme.ResolveColorHex(border, "color", theme);
        string cssColor = color is not null ? "#" + color : "#000";
        return $"{width} {cssStyle} {cssColor}";
    }

    /// <summary>
    /// w:textDirection (ST_TextDirection, transitional and strict names) as CSS writing-mode. Mapping read in
    /// LibreOffice DomainMapper.cxx: tbRl → TB_RL, tbRlV → TB_RL90, btLr → BT_LR, tbLrV → TB_LR, lrTb / lrTbV → LR_TB.
    /// </summary>
    public static string? TextDirectionCss(string? value) => value switch
    {
        "tbRl" or "rl" or "tbRlV" or "rlV" => "writing-mode:vertical-rl;",
        "btLr" or "lr" => "writing-mode:sideways-lr;",
        "tbLrV" or "lrV" => "writing-mode:vertical-lr;",
        _ => null,                               // lrTb / tb / lrTbV / tbV: horizontal, the default
    };

    /// <summary>The table's borders, each side from the last of its style's and its own properties that names it.</summary>
    public static Borders TableBorders(IEnumerable<XElement> tablePropertyLayers, DocxTheme? theme)
    {
        Borders all = Borders.None;
        foreach (XElement layer in tablePropertyLayers)
        {
            if (layer.Element(W + "tblBorders") is not { } element) continue;
            Borders one = ReadBorders(element, theme);
            all = new Borders(one.Top ?? all.Top, one.Start ?? all.Start, one.Bottom ?? all.Bottom, one.End ?? all.End, one.InsideHorizontal ?? all.InsideHorizontal, one.InsideVertical ?? all.InsideVertical);
        }
        return all;
    }

    /// <summary>Which of the table's outer sides a cell stands at; a cell merged down to the last row stands at the bottom.</summary>
    public readonly record struct CellEdges(bool IsTop, bool IsBottom, bool IsStart, bool IsEnd);

    /// <param name="styleCellProperties">The table style's tcPr layers for this cell (whole table, then conditional parts);
    /// the cell's own tcPr wins over them per property, the last layer over the earlier ones.</param>
    /// <param name="bottomOfLast">The line under a cell merged down: its last cell's.</param>
    public static string CellCss(XElement? tcPr, Borders tableBorders, CellEdges edges, DocxTheme? theme, IReadOnlyList<XElement> styleCellProperties, Func<string?>? bottomOfLast = null)
    {
        var css = new StringBuilder();
        if (WidthCss(tcPr?.Element(W + "tcW")) is { } width) css.Append("width:").Append(width).Append(';');
        if (CellFill(tcPr, theme, styleCellProperties) is { } fill) css.Append("background:").Append(fill).Append(';');
        string? verticalAlign = (string?)tcPr?.Element(W + "vAlign")?.Attribute(W + "val");
        if (verticalAlign is "center" or "bottom") css.Append("vertical-align:").Append(verticalAlign == "center" ? "middle" : "bottom").Append(';');
        if (TextDirectionCss((string?)tcPr?.Element(W + "textDirection")?.Attribute(W + "val")) is { } direction) css.Append(direction);

        Borders cell = CellBorders(tcPr, theme, styleCellProperties);
        // A cell takes its own border, else the table's: the outer one at the table's side, the inside one between two cells (DomainMapperTableHandler.cxx lcl_computeCellBorders; a copy as Word has it: DocxCopiedTableLook)
        string? horizontal = cell.InsideHorizontal ?? tableBorders.InsideHorizontal, vertical = cell.InsideVertical ?? tableBorders.InsideVertical;
        AppendBorder(css, "border-top", cell.Top ?? (edges.IsTop ? tableBorders.Top : horizontal));
        AppendBorder(css, "border-bottom", (bottomOfLast is null ? cell.Bottom : bottomOfLast()) ?? (edges.IsBottom ? tableBorders.Bottom : horizontal));
        AppendBorder(css, "border-inline-start", cell.Start ?? (edges.IsStart ? tableBorders.Start : vertical));
        AppendBorder(css, "border-inline-end", cell.End ?? (edges.IsEnd ? tableBorders.End : vertical));
        return css.ToString();
    }

    /// <summary>The shading a cell is drawn with, its own or the last style layer's that has one, as a CSS colour.</summary>
    internal static string? CellFill(XElement? tcPr, DocxTheme? theme, IReadOnlyList<XElement> styleCellProperties)
    {
        return CellFillHex(tcPr, theme, styleCellProperties) is { } fill ? WordHtmlColor.Css(fill) : null;
    }

    /// <summary>The same as the document has it, for a copy: another program knows no light-dark() (Word 16 then gives the cell none; run).</summary>
    internal static string? CellFillHex(XElement? tcPr, DocxTheme? theme, IReadOnlyList<XElement> styleCellProperties)
    {
        XElement? shading = tcPr?.Element(W + "shd") ?? styleCellProperties.Select(layer => layer.Element(W + "shd")).LastOrDefault(element => element is not null);
        return shading is not null ? DocxStyleCascade.FillHex(shading, theme) : null;
    }

    /// <summary>A cell's borders, its own and those its style's layers give it; null where the table's go.</summary>
    internal static Borders CellBorders(XElement? tcPr, DocxTheme? theme, IReadOnlyList<XElement> styleCellProperties)
    {
        Borders cell = ReadBorders(tcPr?.Element(W + "tcBorders"), theme);
        foreach (XElement layer in Enumerable.Reverse(styleCellProperties))       // the cell's own sides first, then the last style layer that has one
        {
            if (layer.Element(W + "tcBorders") is not { } styleBorders) continue;
            Borders style = ReadBorders(styleBorders, theme);
            cell = new Borders(cell.Top ?? style.Top, cell.Start ?? style.Start, cell.Bottom ?? style.Bottom, cell.End ?? style.End,
                               cell.InsideHorizontal ?? style.InsideHorizontal, cell.InsideVertical ?? style.InsideVertical);
        }
        return cell;
    }

    /// <summary>The left and right margin of a cell whose table and styles state none, in twips (LibreOffice DomainMapperTableHandler.cxx DEF_BORDER_DIST, 0.19 cm); above and below it is none.</summary>
    public const int DefaultSideMarginTwips = 108;

    /// <summary>
    /// The sides that w:tblCellMar or w:tcMar names, as padding; a cell's own go after the table's, side by side (LibreOffice TablePropertiesHandler.cxx, tcMar: only the sides that are there are the
    /// cell's). They are the page's sides, in a right-to-left table and in a cell of vertical text too (LibreOffice: run; <see cref="CellMargin"/>).
    /// </summary>
    public static string CellMarginCss(XElement? cellMargins, bool isRightToLeft)
    {
        if (cellMargins is null) return "";
        var css = new StringBuilder();
        foreach (string side in (string[])["top", "bottom", "left", "right"])
            if (CellMargin(cellMargins, side, isRightToLeft) is { } twips) css.Append("padding-").Append(side).Append(':').Append(WordParagraphFormatting.TwipsToPt(twips)).Append("pt;");
        return css.ToString();
    }

    /// <summary>
    /// The margin at a side of the page, in twips; null: not named. w:left is the page's left in a right-to-left table too: Word's own copy (scripts/word-paste-ours-check.ps1) and LibreOffice
    /// (CellMarginHandler.cxx lcl_sprm). w:start and w:end go by the table's direction (ECMA-376 17.4.35, 17.4.10); LibreOffice leaves that open ("TODO") and takes them as left and right.
    /// </summary>
    internal static int? CellMargin(XElement? margins, string side, bool isRightToLeft)
    {
        string? logical = side switch { "left" => isRightToLeft ? "end" : "start", "right" => isRightToLeft ? "start" : "end", _ => null };
        return DocxStyleCascade.TwipsAttribute(margins?.Element(W + side) ?? (logical is null ? null : margins?.Element(W + logical)), "w");
    }

    private static void AppendBorder(StringBuilder css, string property, string? value)
    {
        if (value is not null) css.Append(property).Append(':').Append(value).Append(';');
    }
}
