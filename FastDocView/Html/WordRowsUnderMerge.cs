using System.Text;

namespace FastDocView.Html;

/// <summary>
/// The rows of a table while they are written, so that what a cell merged down needs over its rows goes to the last of them, as in Word 16 (scripts/word-merged-heights-probe.ps1) and LibreOffice (tabfrm.cxx
/// lcl_CalcMinRowHeight, a cell with row span -1: the merged cell less the rows above). The browser shares it among the rows that name no height, else among all: so each row a merged cell goes on under, and none
/// ends in, names one of 1 px. That is a least height, and any text is higher.
/// </summary>
internal sealed class WordRowsUnderMerge
{
    private readonly HashSet<int> _lastRows = [];
    private int _row = -1, _furthest = -1;

    public void BeginRow() => _row++;

    public void Cell(int rowSpan)
    {
        if (rowSpan <= 1) return;
        _lastRows.Add(_row + rowSpan - 1);
        _furthest = Math.Max(_furthest, _row + rowSpan - 1);
    }

    /// <param name="rowOpen">Where the row's &lt;tr&gt; begins in <paramref name="html"/>.</param>
    /// <param name="hasHeight">The row names a height of its own.</param>
    public void EndRow(StringBuilder html, int rowOpen, bool hasHeight)
    {
        if (!hasHeight && _furthest > _row && !_lastRows.Contains(_row)) html.Insert(rowOpen + "<tr".Length, " style=\"height:1px\"");
    }
}
