using System.Globalization;
using System.Net;
using System.Text;
using System.Xml.Linq;
using FastDocView.DocxHtml;
using Formatting = FastDocView.DocxHtml.DocxTableFormatting;

namespace FastDocView.Docx;

/// <summary>
/// A copied table's look as attributes of its HTML (<see cref="DocxClipboardHtml"/>), twice: as CSS for other programs - physical sides and Word's own mso- names, as its clipboard HTML has them
/// (scripts/word-paste-table-probe.ps1) - and in <c>data-word-</c> attributes exactly as the file has it (<see cref="DocxPastedProperties"/>), for a paste here. Word and LibreOffice have a format
/// of their own beside the HTML for that (LibreOffice swdtflvr.cxx SwTransferable::PasteFileContent, EMBED_SOURCE); a web page's copy has only the HTML.
/// </summary>
internal sealed class DocxCopiedTableLook
{
    private static readonly XNamespace W = DocxStyleCascade.W;
    private readonly DocxTableText _text;
    private readonly DocxTableText.Table _table;
    private readonly DocxStyleCascade _styles;
    private readonly DocxTableCellConditions _conditions;
    private readonly Formatting.Borders _borders;
    /// <summary>The cells' margins the table gives, in twips: top, right, bottom, left of the page.</summary>
    private readonly int[] _margins;
    private readonly bool _isRightToLeft;
    private readonly XElement? _alignment, _indent;

    public DocxCopiedTableLook(DocxTableText text, DocxTableText.Table table, DocxStyleCascade styles)
    {
        (_text, _table, _styles, _conditions) = (text, table, styles, new DocxTableCellConditions(text, table, styles));
        List<XElement> layers = [.. styles.TableStyleProperties(_conditions.StyleId, "tblPr")];
        if (Parsed(Own("tblPr", table.PropertiesStart, table.PropertiesEnd)) is { } own) layers.Add(own);
        XElement? Last(string name) => layers.Select(layer => layer.Element(W + name)).LastOrDefault(element => element is not null);
        _isRightToLeft = Last("bidiVisual") is { } bidi && DocxStyleCascade.IsOn(bidi.Attribute(W + "val"));
        _borders = Formatting.ReadBorders(Last("tblBorders"), styles.Theme);
        // (none said: 0.08 inch at the sides, as Word has a table then; run, scripts/word-paste-ours-check.ps1)
        _margins = MarginsOf(Last("tblCellMar"), [0, 108, 0, 108]);
        (_alignment, _indent) = (Last("jc"), Last("tblInd"));
    }

    /// <summary>Margins (top, right, bottom, left of the page), the sides `margins` does not name as `otherwise`.</summary>
    private int[] MarginsOf(XElement? margins, int[] otherwise)
    {
        // w:left is the page's left in a right-to-left table too: Word's own copy (scripts/word-paste-ours-check.ps1) and LibreOffice (CellMarginHandler.cxx lcl_sprm)
        int Side(string name, string? logical, int none) => DocxStyleCascade.TwipsAttribute(margins?.Element(W + name) ?? (logical is null ? null : margins?.Element(W + logical)), "w") ?? none;
        return [Side("top", null, otherwise[0]), Side("right", _isRightToLeft ? "start" : "end", otherwise[1]), Side("bottom", null, otherwise[2]), Side("left", _isRightToLeft ? "end" : "start", otherwise[3])];
    }
    private static string Sides(int[] margins) => string.Join(" ", margins.Select(Points));

    private string Own(string name, int start, int end, Func<string, string?>? styleOf = null) => start < 0 ? "" : DocxPastedProperties.Of(_text.Xml.Substring(start, end - start), _text.Prefix, name, styleOf);
    private static XElement? Parsed(string properties) => properties.Length == 0 ? null : (XElement?)XElement.Parse($"<x xmlns:w=\"{W}\">{properties}</x>").FirstNode;
    private static string Attribute(string name, string value) => value.Length == 0 ? "" : $" {name}=\"{WebUtility.HtmlEncode(value)}\"";
    private static string Points(int twips) => (twips / 20.0).ToString("0.##", CultureInfo.InvariantCulture) + "pt";

    /// <param name="widths">Its columns' in twips, those copied.</param>
    /// <param name="isWhole">All of it is copied: the width it has as a table is that of the copy too.</param>
    /// <param name="hasStyles">The table styles the copy has already: each comes with the first table that has it.</param>
    public string Table(IReadOnlyCollection<int> widths, bool isWhole, HashSet<string> hasStyles)
    {
        string own = Own("tblPr", _table.PropertiesStart, _table.PropertiesEnd, _styles.NameOf);
        if (!isWhole && own.Length > 0) own = DocxPastedProperties.Written("tblPr", DocxPastedProperties.Read(own, "w:", name => name).FindAll(property => property.Name != "tblW"));
        string styles = _conditions.StyleId is { } id && hasStyles.Add(id) ? string.Concat(_styles.ChainOf(id).Select(style => DocxPastedProperties.Style(DocxStyleCascade.TextOf(style.Style)))) : "";
        string side = (string?)_alignment?.Attribute(W + "val") switch { "center" => "center", "right" or "end" => _isRightToLeft ? "left" : "right", _ => "" };
        string margin = side.Length == 0 && DocxStyleCascade.TwipsAttribute(_indent, "w") is { } indent && indent != 0 && (string?)_indent!.Attribute(W + "type") is null or "dxa" ? $"margin-{(_isRightToLeft ? "right" : "left")}:{Points(indent)};" : "";
        return $" dir=\"{(_isRightToLeft ? "rtl" : "ltr")}\"{Attribute("align", side)} style=\"border-collapse:collapse;mso-padding-alt:{Sides(_margins)};{margin}\""
            // (said even when it has none: a paste then gives it none, not a new table's)
            + Attribute("data-word-properties", own.Length == 0 ? "<w:tblPr></w:tblPr>" : own) + Attribute("data-word-grid", string.Join(" ", widths.Select(width => width.ToString(CultureInfo.InvariantCulture)))) + Attribute("data-word-styles", styles);
    }

    public bool IsHeader(DocxTableText.Row row) => Parsed(Own("trPr", row.PropertiesStart, row.PropertiesEnd))?.Element(W + "tblHeader") is { } header && DocxStyleCascade.IsOn(header.Attribute(W + "val"));

    public string? StyleId => _conditions.StyleId;

    public string Row(DocxTableText.Row row)
    {
        string own = Own("trPr", row.PropertiesStart, row.PropertiesEnd);
        if (Parsed(own) is not { } properties) return "";
        var css = new StringBuilder();
        if (properties.Element(W + "cantSplit") is { } whole && DocxStyleCascade.IsOn(whole.Attribute(W + "val"))) css.Append("page-break-inside:avoid;");
        if (DocxStyleCascade.TwipsAttribute(properties.Element(W + "trHeight"), "val") is { } height and > 0)
            css.Append("height:").Append(Points(height)).Append(';').Append((string?)properties.Element(W + "trHeight")!.Attribute(W + "hRule") == "exact" ? "mso-height-rule:exactly;" : "");
        return Attribute("style", css.ToString()) + Attribute("data-word-properties", own);
    }

    /// <summary>A border as Word's own clipboard has it (scripts/word-paste-table-probe.ps1): the automatic colour by its name, a double line by the width of both and the room between.</summary>
    private static string AsWordWrites(string border)
    {
        string[] parts = border.Split(' ');      // (DocxTableFormatting.BorderCss: width, line, colour)
        if (parts[1] == "double") parts[0] = (3 * double.Parse(parts[0].Substring(0, parts[0].Length - 2), CultureInfo.InvariantCulture)).ToString("0.##", CultureInfo.InvariantCulture) + "pt";
        if (parts[2] == "#000") parts[2] = "windowtext";
        return string.Join(" ", parts);
    }

    /// <param name="isFirstRow">No copied row is above it; the others the same: such a side has the table's outer border.</param>
    /// <param name="css">What its place in the copy gives it.</param>
    public string Cell(DocxTableText.Cell cell, bool isFirstRow, bool isLastRow, bool isFirstColumn, bool isLastColumn, string css)
    {
        string own = Own("tcPr", cell.PropertiesStart, cell.PropertiesEnd);
        XElement? properties = Parsed(own);
        List<XElement> ofStyle = _styles.TableStyleCellProperties(_conditions.StyleId, _conditions.Of(cell));
        Formatting.Borders borders = Formatting.CellBorders(properties, _styles.Theme, ofStyle);
        (string start, string end) = _isRightToLeft ? ("right", "left") : ("left", "right");
        var style = new StringBuilder(css);
        void Border(string side, string? value) { if (value is not null and not "none") style.Append("border-").Append(side).Append(':').Append(AsWordWrites(value)).Append(';'); }
        Border("top", borders.Top ?? (isFirstRow ? _borders.Top : _borders.InsideHorizontal));
        Border("bottom", borders.Bottom ?? (isLastRow ? _borders.Bottom : _borders.InsideHorizontal));
        Border(start, borders.Start ?? (isFirstColumn ? _borders.Start : _borders.InsideVertical));
        Border(end, borders.End ?? (isLastColumn ? _borders.End : _borders.InsideVertical));
        if (Formatting.CellFillHex(properties, _styles.Theme, ofStyle) is { } fill) style.Append("background:#").Append(fill.TrimStart('#')).Append(';');
        style.Append("padding:").Append(Sides(MarginsOf(properties?.Element(W + "tcMar"), _margins))).Append(';');
        style.Append("vertical-align:").Append((string?)properties?.Element(W + "vAlign")?.Attribute(W + "val") switch { "center" => "middle", "bottom" => "bottom", _ => "top" }).Append(';');
        if (properties?.Element(W + "noWrap") is { } noWrap && DocxStyleCascade.IsOn(noWrap.Attribute(W + "val"))) style.Append("white-space:nowrap;");
        return Attribute("style", style.ToString()) + Attribute("data-word-properties", own);
    }
}
