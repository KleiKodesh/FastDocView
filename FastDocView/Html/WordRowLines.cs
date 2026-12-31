using System.Globalization;

namespace FastDocView.Html;

/// <summary>
/// The widest line over and under a table row that is a block and a table of its own (.doc, .rtf), in points. Two rows of a table share one line, as wide as the wider of the two (LibreOffice
/// tabfrm.cxx, collapsing borders: SwRowFrame::GetTopMarginForLowers, GetBottomLineSize): which rows meet on a page the page knows (paged-view pagedRowLines.ts), so the row only says its lines.
/// </summary>
public struct WordRowLines
{
    private double _over, _under;

    /// <summary>A row that names no line has the stylesheet's, 1 px.</summary>
    public static WordRowLines OfStylesheet => new() { _over = 0.75, _under = 0.75 };

    /// <summary>A cell's lines as CSS ("0.5pt solid #000", "none").</summary>
    public void Add(string? over, string? under)
    {
        _over = Math.Max(_over, Points(over));
        _under = Math.Max(_under, Points(under));
    }

    private static double Points(string? line)
    {
        int end = line?.IndexOf("pt", StringComparison.Ordinal) ?? -1;
        return end > 0 && double.TryParse(line!.Substring(0, end), NumberStyles.Float, CultureInfo.InvariantCulture, out double points) ? points : 0;
    }

    public readonly string Css => FormattableString.Invariant($"--row-lines:{_over:0.##} {_under:0.##};");
}
