using System.Text;

namespace FastDocView.Html;

/// <summary>
/// The space between a table cell's edge and its text, a side at a time in twips, and which sides were stated (.doc sprmTCellPadding, sprmTCellPaddingDefault, sprmTDxaGapHalf; RTF \clpad*, \trpadd*,
/// \trgaph). A side nobody states has none (<see cref="WordDocumentHtmlStylesheet"/>, --cell-margins).
/// </summary>
public struct WordCellMargins
{
    /// <summary>The sides as [MS-DOC] numbers their bits: top 0, left 1, bottom 2, right 3.</summary>
    public const int Top = 0, Left = 1, Bottom = 2, Right = 3;

    private int _top, _left, _bottom, _right;
    private byte _stated;

    /// <summary>The same margin at the left and the right, none said above and below.</summary>
    public static WordCellMargins Sides(int twips)
    {
        var margins = new WordCellMargins();
        margins.State(Left, twips);
        margins.State(Right, twips);
        return margins;
    }

    public readonly int this[int side] => side switch { Top => _top, Left => _left, Bottom => _bottom, _ => _right };

    public void State(int side, int twips)
    {
        twips = Math.Max(0, twips);
        switch (side)
        {
            case Top: _top = twips; break;
            case Left: _left = twips; break;
            case Bottom: _bottom = twips; break;
            default: _right = twips; break;
        }
        _stated |= (byte)(1 << side);
    }

    /// <summary>These sides, and where one is not stated the side of <paramref name="under"/> (a cell's own go over its row's).</summary>
    public readonly WordCellMargins Over(WordCellMargins under)
    {
        for (int side = Top; side <= Right; side++)
            if ((_stated & (1 << side)) != 0) under.State(side, this[side]);
        return under;
    }

    public readonly void AppendCss(StringBuilder css)
    {
        if ((_top | _left | _bottom | _right) == 0) return;
        css.Append("padding:");
        foreach (int twips in (int[])[_top, _right, _bottom, _left]) css.Append(twips == 0 ? "0" : WordParagraphFormatting.TwipsToPt(twips) + "pt").Append(' ');
        css[css.Length - 1] = ';';
    }
}
