namespace FastDocView.Html;

/// <summary>A cell of a table row as its row defines it: where it begins and ends (twips from the text's start side), the cells merged into it across counted in, whether it begins or goes on in a cell merged down, and how many cells it is made of.</summary>
public readonly record struct WordRowCell(int Index, int Start, int End, bool BeginsMerge = false, bool ContinuesMerge = false, int Columns = 1);

/// <summary>
/// Which rows of a .doc or .rtf table are tied by a cell merged down (.doc fVertRestart and fVertMerge, RTF \clvmgf and \clvmrg): those are one block and one &lt;table&gt; with a real rowspan; every other row is
/// a block of its own, so a long table stays windowed. A cell goes on in the merged cell above that has its two edges (within 3 twips); any other keeps its own text: Word draws the text of a narrower one, and
/// of the first of several that go on in none (scripts/word-merged-rows-probe.ps1). LibreOffice shows the latter too (ww8par2.cxx WW8TabDesc::FindMergeGroup, unotext.cxx lcl_ApplyCellProperties).
/// </summary>
public sealed class WordMergedRows
{
    private const int Tolerance = 3;
    private List<(int Start, int End)> _open = [], _next = [];

    /// <summary>The last row has cells merged down that the next row may go on in.</summary>
    public bool IsOpen => _open.Count > 0;

    /// <summary>No row follows the last one: something else stands between.</summary>
    public void Clear() => _open.Clear();

    /// <summary>The next row; whether it goes on in a merged cell of the rows before it.</summary>
    public bool Follow(IReadOnlyList<WordRowCell> cells)
    {
        _next.Clear();
        foreach ((int Start, int End) merged in _open) if (GoesOn(merged.Start, merged.End, cells)) _next.Add(merged);
        bool goesOn = _next.Count > 0;
        foreach (WordRowCell cell in cells) if (cell.BeginsMerge) _next.Add((cell.Start, cell.End));
        (_open, _next) = (_next, _open);
        return goesOn;
    }

    private static bool IsOf(in WordRowCell cell, int start, int end) => cell.ContinuesMerge && Math.Abs(cell.Start - start) <= Tolerance && Math.Abs(cell.End - end) <= Tolerance;

    private static bool GoesOn(int start, int end, IReadOnlyList<WordRowCell> cells)
    {
        foreach (WordRowCell cell in cells) if (IsOf(cell, start, end)) return true;
        return false;
    }

    /// <summary>A cell as it is drawn: the empty places before it (columns each), the columns and rows it takes, and the row and cell its lower line is of (a merged cell's last).</summary>
    public readonly record struct Place(int Index, int[] GapsBefore, int Columns, int Rows, int LastRow, int LastIndex);

    /// <summary>The rows of one table on one set of columns (their widths in twips).</summary>
    /// <param name="IsAlike">Every row has the same cells: their own widths say it all.</param>
    public sealed record Grid(Place[][] Rows, int[] ColumnWidths, bool IsAlike, int Start, int End);

    /// <summary>
    /// The rows laid on the edges of them all (edges up to 3 twips apart are one: ww8struc.hxx WW8_TCell). A row that begins further in, or whose cells leave a place out, has an empty place there.
    /// </summary>
    public static Grid Lay(IReadOnlyList<IReadOnlyList<WordRowCell>> rows)
    {
        var edges = new List<int>();
        foreach (IReadOnlyList<WordRowCell> row in rows) foreach (WordRowCell cell in row) { edges.Add(cell.Start); edges.Add(cell.End); }
        edges.Sort();
        int kept = 0;
        for (int i = 0; i < edges.Count; i++) if (i == 0 || edges[i] - edges[kept - 1] > Tolerance) edges[kept++] = edges[i];
        edges.RemoveRange(kept, edges.Count - kept);
        int ColumnAt(int edge) { int at = edges.BinarySearch(edge); return at >= 0 ? at : Math.Max(0, ~at - 1); }

        var places = new Place[rows.Count][];
        var takenTo = new int[Math.Max(1, edges.Count)];                // by column: the row up to which a merged cell from above takes it
        bool isAlike = true;
        for (int r = 0; r < rows.Count; r++)
        {
            var drawn = new List<Place>(rows[r].Count);
            var gaps = new List<int>();
            int at = 0;
            void GapTo(int column)
            {
                for (int run = 0; at < column || run > 0; at++)
                {
                    bool isFree = at < column && takenTo[at] <= r;
                    if (isFree) { run++; continue; }
                    if (run > 0) gaps.Add(run);
                    run = 0;
                    if (at >= column) break;
                }
            }
            foreach (WordRowCell cell in rows[r])
            {
                int first = ColumnAt(cell.Start), end = Math.Max(first + 1, ColumnAt(cell.End));
                if (cell.ContinuesMerge && first < edges.Count && takenTo[first] > r) continue;                  // in the merged cell above
                GapTo(first);
                int last = r, lastIndex = cell.Index;
                if (cell.BeginsMerge)
                    while (last + 1 < rows.Count && GoesOn(cell.Start, cell.End, rows[last + 1]))
                    {
                        last++;
                        foreach (WordRowCell below in rows[last]) if (IsOf(below, cell.Start, cell.End)) lastIndex = below.Index;
                    }
                for (int column = first; column < end && column < takenTo.Length; column++) takenTo[column] = last + 1;
                isAlike &= end - first == 1 && gaps.Count == 0;
                drawn.Add(new Place(cell.Index, gaps.Count == 0 ? [] : gaps.ToArray(), end - first, last - r + 1, last, lastIndex));
                gaps.Clear();
                at = end;
            }
            places[r] = drawn.ToArray();
        }
        int[] widths = edges.Count < 2 ? [] : Enumerable.Range(0, edges.Count - 1).Select(i => edges[i + 1] - edges[i]).ToArray();
        return new Grid(places, widths, isAlike, edges.Count > 0 ? edges[0] : 0, edges.Count > 0 ? edges[edges.Count - 1] : 0);
    }

    /// <summary>The places of a row that stands alone: its cells as they are.</summary>
    public static Place[] Alone(IEnumerable<WordRowCell> cells, int row = 0) => cells.Select(cell => new Place(cell.Index, [], cell.Columns, 1, row, cell.Index)).ToArray();

    public static void AppendColumns(System.Text.StringBuilder html, Grid grid)
    {
        html.Append("<colgroup>");
        foreach (int width in grid.ColumnWidths) html.Append("<col style=\"width:").Append(WordParagraphFormatting.TwipsToPt(width)).Append("pt\">");
        html.Append("</colgroup>");
    }

    /// <summary>The height of a cell over rows of these heights (WordTableRowHeight: negative = exact): exact where they all are, and cut there (Word 16, the same probe; LibreOffice the same).</summary>
    public static int HeightOver(IEnumerable<int> rowHeights)
    {
        int sum = 0;
        foreach (int height in rowHeights) { if (height >= 0) return 0; sum += height; }
        return sum;
    }

    /// <summary>The empty places before a cell, as a .docx row's skipped columns are drawn (DocxBlockHtmlRenderer.AppendGridGap).</summary>
    public static void AppendGaps(System.Text.StringBuilder html, in Place place)
    {
        foreach (int columns in place.GapsBefore)
        {
            html.Append("<td class=\"grid-gap\"");
            if (columns > 1) html.Append(" colspan=\"").Append(columns.ToString(System.Globalization.CultureInfo.InvariantCulture)).Append('"');
            html.Append(" style=\"border:none;padding:0;\"></td>");
        }
    }
}
