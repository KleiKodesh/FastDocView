using System.Text;

namespace FastDocView.Html;

/// <summary>
/// The rows of a table while they are written, so that what a cell merged down needs over its rows goes to the last of them, as in Word 16 (scripts/word-merged-heights-probe.ps1) and LibreOffice (tabfrm.cxx
/// lcl_CalcMinRowHeight, a cell with row span -1: the merged cell less the rows above). The browser shares it among the rows that name no height, else among all: so each row a merged cell goes on under, and none
/// ends in, names one of 1 px. That is a least height, and any text is higher. Where the last one states a height itself it is marked, and its cells get a height in percent of none (WordDocumentHtmlStylesheet): then the
/// browser does not count it among the rows that name one, and its stated height is a least one all the same (Blink table_layout_utils.cc, ComputeMinimumRowBlockSize and DistributeExcessBlockSizeToRows).
/// </summary>
internal sealed class WordRowsUnderMerge
{
    /// <summary>On a row in which a merge begins or ends among the rows another one ties: there the browser gives the heights otherwise than to the last rows, and the pages reckon them (pagedRowHeights.ts).</summary>
    private const string AcrossMark = " data-merge-across";

    private readonly HashSet<int> _lastRows = [];
    private int _row = -1, _furthest = -1, _furthestBefore = -1;
    private bool _begins;

    public void BeginRow() { _row++; _furthestBefore = _furthest; _begins = false; }

    public void Cell(int rowSpan)
    {
        if (rowSpan <= 1) return;
        _begins = true;
        _lastRows.Add(_row + rowSpan - 1);
        _furthest = Math.Max(_furthest, _row + rowSpan - 1);
    }

    /// <param name="rowOpen">Where the row's &lt;tr&gt; begins in <paramref name="html"/>.</param>
    /// <param name="hasHeight">The row names a height of its own.</param>
    public void EndRow(StringBuilder html, int rowOpen, bool hasHeight)
    {
        bool isLast = _lastRows.Contains(_row);
        if (!hasHeight && _furthest > _row && !isLast) html.Insert(rowOpen + "<tr".Length, " style=\"height:1px\"");
        else if (hasHeight && isLast) html.Insert(rowOpen + "<tr".Length, " data-merge-ends");
        if ((_begins && _furthestBefore >= _row) || (isLast && _furthest > _row)) html.Insert(rowOpen + "<tr".Length, AcrossMark);
    }
}
