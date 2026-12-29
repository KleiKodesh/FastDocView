using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Rows and columns put in and taken out. Only the new or changed rows, cell properties and the grid are written; every other byte of
/// the table stays. Rules as LibreOffice core f269e6c1 sw/source/core/table/swnewtable.cxx, cited at each.
/// </summary>
internal static partial class DocxTableEditor
{
    /// <summary>The cells a range covers in <see cref="Table"/>: rows [FirstRow, LastRow], grid columns [FirstColumn, EndColumn).</summary>
    internal sealed record CellRange(DocxTableText.Table Table, int FirstRow, int LastRow, int FirstColumn, int EndColumn, bool IsOneCell);

    /// <summary>The table both places are in, and the rows and columns from one to the other. Places in two tables of one block are refused (<see cref="CellsBetween"/>).</summary>
    public static CellRange RangeOf(DocxTableText table, int offset, int endOffset)
    {
        DocxTableText.Cell from = table.Paragraphs[table.ParagraphAt(offset)].Cell, to = table.Paragraphs[table.ParagraphAt(endOffset)].Cell;
        return ReferenceEquals(from.Row.Table, to.Row.Table) ? RangeOf(from, to) : throw new DocxEditRefusedException("The selection starts in one table and ends in another.");
    }

    private static CellRange RangeOf(DocxTableText.Cell first, DocxTableText.Cell last)
    {
        DocxTableText.Table inner = first.Row.Table;
        if (inner.HasWrappedRows) throw new DocxEditRefusedException("Rows in a content control are not edited yet.");
        bool isOneCell = ReferenceEquals(first, last);
        int firstRow = inner.Rows.IndexOf(first.Row), lastRow = inner.Rows.IndexOf(last.Row);
        // a merged cell at either end reaches down to its last row; one cell alone is its own first row (swnewtable.cxx CreateSelection)
        if (!isOneCell) lastRow = Math.Max(MergeEnd(inner, firstRow, first), MergeEnd(inner, lastRow, last));
        return new CellRange(inner, firstRow, lastRow, Math.Min(first.Column, last.Column), Math.Max(first.Column + first.Span, last.Column + last.Span), isOneCell);
    }

    /// <summary>The cell of <paramref name="inner"/> that is <paramref name="cell"/> or holds it (through nested tables), or null.</summary>
    private static DocxTableText.Cell? CellIn(DocxTableText.Table inner, DocxTableText.Cell? cell)
    {
        while (cell is not null && !ReferenceEquals(cell.Row.Table, inner)) cell = cell.Row.Table.Parent;
        return cell;
    }

    private static DocxTableText.Cell? CellAt(DocxTableText.Table table, int row, int column) =>
        row < 0 || row >= table.Rows.Count ? null : table.Rows[row].Cells.Find(cell => cell.Column <= column && column < cell.Column + cell.Span);

    /// <summary>The last row a cell merged down from <paramref name="row"/> covers.</summary>
    private static int MergeEnd(DocxTableText.Table table, int row, DocxTableText.Cell cell)
    {
        if (cell.VerticalMerge.Length == 0) return row;
        while (CellAt(table, row + 1, cell.Column) is { VerticalMerge: "continue" } below && below.Column == cell.Column) row++;
        return row;
    }

    /// <summary>
    /// As many new rows as the range has, over its first or under its last (under a merged cell's last row: swnewtable.cxx
    /// lcl_LineIndex), each like the row it stands beside: see <see cref="InsertRows"/>.
    /// </summary>
    public static (string Xml, int CaretOffset) InsertRowsBeside(DocxTableText table, CellRange range, bool above)
    {
        int beside = above ? range.FirstRow : range.LastRow;
        if (!above && range.IsOneCell && CellAt(range.Table, range.FirstRow, range.FirstColumn) is { } cell) beside = MergeEnd(range.Table, range.FirstRow, cell);
        int count = range.IsOneCell ? 1 : range.LastRow - range.FirstRow + 1;
        return InsertRows(table, range.Table, beside, above, count);
    }

    /// <summary>
    /// The range's rows taken out; null when none would be left (the table goes). A cell merged down from a deleted row starts in the
    /// next row it covers, with that row's own content (swnewtable.cxx PrepareDelBoxes): <paramref name="isStarted"/>.
    /// </summary>
    public static (string Xml, int CaretOffset)? DeleteRows(DocxTableText table, CellRange range, out bool isStarted)
    {
        isStarted = false;
        DocxTableText.Table inner = range.Table;
        if (range.FirstRow == 0 && range.LastRow == inner.Rows.Count - 1) return null;
        var changes = new List<(int start, int end, string xml)>();
        for (int row = range.FirstRow; row <= range.LastRow; row++) changes.Add((inner.Rows[row].Start, inner.Rows[row].End, ""));
        if (range.LastRow + 1 < inner.Rows.Count)
            foreach (DocxTableText.Cell cell in inner.Rows[range.LastRow + 1].Cells)
            {
                if (cell.VerticalMerge != "continue") continue;
                int start = range.LastRow;
                while (start >= range.FirstRow && CellAt(inner, start, cell.Column) is { VerticalMerge: "continue" }) start--;
                if (start < range.FirstRow) continue;
                changes.Add(PropertiesOf(table, cell, properties => SetCellProperty(properties, table.Prefix, "vMerge", $"<{table.Prefix}vMerge {table.Prefix}val=\"restart\"/>")));
                isStarted = true;
            }
        string xml = Splice(table.Xml, changes);
        return (xml, PlaceBesideRows(xml, inner.Start, range.FirstRow, inner.RowsAfter > 0));
    }

    /// <summary>
    /// New columns before the range's first or after its last, as many as the cells its first row has in it. The table keeps its width:
    /// every column gives in proportion (swnewtable.cxx NewInsertCol). A cell over the place grows; new cells are like the one beside
    /// them (its merge down too) and empty.
    /// </summary>
    public static (string Xml, int CaretOffset) InsertColumns(DocxTableText table, CellRange range, bool before)
    {
        DocxTableText.Table inner = range.Table;
        int at = before ? range.FirstColumn : range.EndColumn, beside = before ? range.FirstColumn : range.EndColumn - 1;
        int count = Math.Max(1, inner.Rows[range.FirstRow].Cells.Count(cell => cell.Column >= range.FirstColumn && cell.Column < range.EndColumn));
        List<int> grid = GridOf(inner);
        if (grid.Count + count > DocxInsertTable.MaxColumns) throw new DocxEditRefusedException($"A table has at most {DocxInsertTable.MaxColumns} columns.", DocxEditRefusal.TooManyColumns);
        long total = grid.Sum(width => (long)width);
        long added = grid.Skip(range.FirstColumn).Take(range.EndColumn - range.FirstColumn).Sum(width => (long)width);
        var wide = grid.ConvertAll(width => (long)width);
        for (int i = 0; i < count; i++) wide.Insert(at, added * (i + 1) / count - added * i / count);
        List<int> widths = Scaled(wide, total);
        var changes = new List<(int start, int end, string xml)>();
        AddGridChanges(table, inner, widths, changes);
        foreach (DocxTableText.Row row in inner.Rows)
        {
            int gridBefore = row.GridBefore + (at < row.GridBefore ? count : 0);
            DocxTableText.Cell? last = row.Cells.Count > 0 ? row.Cells[row.Cells.Count - 1] : null;
            int end = last is null ? row.GridBefore : last.Column + last.Span;
            int gridAfter = row.GridAfter + (at > end ? Math.Min(count, row.GridAfter > 0 ? count : 0) : 0);
            AddRowChanges(table, row, gridBefore, gridAfter, widths, changes);
            int column = gridBefore;
            bool isPut = at < row.GridBefore || at > end || last is null;
            void Put(int position)
            {
                // the row may skip the column beside (w:gridBefore / w:gridAfter): its nearest cell then, not merged with the one above it
                DocxTableText.Cell? over = row.Cells.Find(cell => cell.Column <= beside && beside < cell.Column + cell.Span);
                DocxTableText.Cell like = over ?? (beside < row.GridBefore ? row.Cells[0] : last!);
                var cells = new StringBuilder();
                for (int i = 0; i < count; i++) cells.Append(NewCellLike(table, inner, like, WidthOf(widths, column + i, 1), isMergeKept: over is not null));
                changes.Add((position, position, cells.ToString()));
                column += count;
                isPut = true;
            }
            foreach (DocxTableText.Cell cell in row.Cells)
            {
                if (!isPut && cell.Column == at) Put(cell.Start);
                int span = cell.Span;
                if (!isPut && cell.Column < at && at < cell.Column + cell.Span) { span += count; isPut = true; }
                AddCellChanges(table, cell, column, span, widths, changes);
                column += span;
            }
            if (!isPut) Put(last!.End);
        }
        string xml = Splice(table.Xml, changes);
        return (xml, PlaceInCell(xml, inner.Start, range.FirstRow, at));
    }

    /// <summary>The range's columns taken out; null when no cell would be left (the table goes). The table keeps its width:
    /// the columns beside them share what they leave, half each, all of it to the one side at the table's edge (swnewtable.cxx PrepareDeleteCol, from ndtbl.cxx SwDoc::DeleteRowCol); a cell reaching past
    /// them keeps what its columns then have. Word leaves the other columns as wide as they were, and the table narrower.</summary>
    public static (string Xml, int CaretOffset)? DeleteColumns(DocxTableText table, CellRange range)
    {
        DocxTableText.Table inner = range.Table;
        int from = range.FirstColumn, to = range.EndColumn;
        int Overlap(int start, int length) => Math.Max(0, Math.Min(start + length, to) - Math.Max(start, from));
        if (inner.Rows.All(row => row.Cells.All(cell => Overlap(cell.Column, cell.Span) == cell.Span))) return null;
        List<int> widths = GridOf(inner);
        int left = 0;
        for (int column = from; column < to; column++) left += widths[column];
        int before = from == 0 ? 0 : to == widths.Count ? left : left / 2;
        if (from > 0) widths[from - 1] += before;
        if (to < widths.Count) widths[to] += left - before;
        widths.RemoveRange(from, to - from);
        var changes = new List<(int start, int end, string xml)>();
        AddGridChanges(table, inner, widths, changes);
        int caretRow = range.FirstRow, index = -1;
        foreach (DocxTableText.Row row in inner.Rows)
        {
            index++;
            if (row.Cells.All(cell => Overlap(cell.Column, cell.Span) == cell.Span))
            {
                changes.Add((row.Start, row.End, ""));      // a row holds at least one cell
                if (index < range.FirstRow) caretRow--;
                continue;
            }
            int gridBefore = row.GridBefore - Overlap(0, row.GridBefore);
            DocxTableText.Cell last = row.Cells[row.Cells.Count - 1];
            AddRowChanges(table, row, gridBefore, row.GridAfter - Overlap(last.Column + last.Span, row.GridAfter), widths, changes);
            int column = gridBefore;
            foreach (DocxTableText.Cell cell in row.Cells)
            {
                int span = cell.Span - Overlap(cell.Column, cell.Span);
                if (span == 0) { changes.Add((cell.Start, cell.End, "")); continue; }
                AddCellChanges(table, cell, column, span, widths, changes);
                column += span;
            }
        }
        string xml = Splice(table.Xml, changes);
        return (xml, PlaceInCell(xml, inner.Start, caretRow, Math.Min(from, widths.Count - 1)));
    }

    // ---- The grid and the widths ----

    /// <summary>The columns' widths in twips, one for every column a row uses: w:tblGrid's, a missing or zero one from a cell of that column alone, else the others' average.</summary>
    internal static List<int> GridOf(DocxTableText.Table table)
    {
        int columns = table.Rows.Count == 0 ? 0 : table.Rows.Max(row => row.GridAfter + (row.Cells.Count == 0 ? row.GridBefore : row.Cells[row.Cells.Count - 1].Column + row.Cells[row.Cells.Count - 1].Span));
        return GridOf(table.Grid, columns, column => table.Rows.SelectMany(row => row.Cells).FirstOrDefault(cell => cell.Column == column && cell.Span == 1 && cell.WidthTwips > 0)?.WidthTwips ?? 0);
    }

    /// <summary>The same rule for whoever reads the table another way (the drawing, which writes the widths on the table for the page).</summary>
    /// <param name="ownWidth">The width of the first cell that has one and is of that column alone; 0: none.</param>
    internal static List<int> GridOf(IEnumerable<int> grid, int columns, Func<int, int> ownWidth)
    {
        var widths = new List<int>(grid.Select(width => Math.Max(0, width)));
        while (widths.Count < columns) widths.Add(0);
        for (int column = 0; column < widths.Count; column++)
            if (widths[column] == 0) widths[column] = ownWidth(column);
        int known = widths.Count(width => width > 0);
        int usual = known == 0 ? 1440 : Math.Max(1, (int)(widths.Sum(width => (long)width) / known));
        return widths.ConvertAll(width => width > 0 ? width : usual);
    }

    /// <summary>The widths in proportion so that they come to <paramref name="total"/> (at least a twip each).</summary>
    private static List<int> Scaled(List<long> widths, long total)
    {
        long sum = widths.Sum(), at = 0;
        var scaled = new List<int>(widths.Count);
        foreach (long width in widths)
        {
            scaled.Add(Math.Max(1, (int)((at + width) * total / sum - at * total / sum)));
            at += width;
        }
        return scaled;
    }

    private static int WidthOf(List<int> widths, int column, int span)
    {
        int width = 0;
        for (int i = Math.Max(0, column); i < column + span && i < widths.Count; i++) width += widths[i];
        return width;
    }

    /// <summary>w:tblGrid written anew (after w:tblPr: CT_Tbl), and a table width in twips as their sum.</summary>
    private static void AddGridChanges(DocxTableText table, DocxTableText.Table inner, List<int> widths, List<(int start, int end, string xml)> changes)
    {
        string p = table.Prefix;
        if (inner.PropertiesStart >= 0)
        {
            string properties = table.Xml.Substring(inner.PropertiesStart, inner.PropertiesEnd - inner.PropertiesStart);
            string changed = WithWidth(properties, p, "tblW", WidthOf(widths, 0, widths.Count));
            if (changed != properties) changes.Add((inner.PropertiesStart, inner.PropertiesEnd, changed));
        }
        string grid = GridXml(p, widths);
        int at = inner.PropertiesEnd >= 0 ? inner.PropertiesEnd : inner.Rows[0].Start;
        changes.Add(inner.GridStart >= 0 ? (inner.GridStart, inner.GridEnd, grid) : (at, at, grid));
    }

    private static string GridXml(string p, List<int> widths) =>
        $"<{p}tblGrid>" + string.Concat(widths.Select(width => $"<{p}gridCol {p}w=\"{Number(width)}\"/>")) + $"</{p}tblGrid>";

    /// <summary>A row's skipped columns before and after its cells (w:gridBefore / w:gridAfter and their widths), when they changed.</summary>
    private static void AddRowChanges(DocxTableText table, DocxTableText.Row row, int gridBefore, int gridAfter, List<int> widths, List<(int start, int end, string xml)> changes)
    {
        if (row.PropertiesStart < 0 || row.GridBefore == 0 && row.GridAfter == 0) return;
        string held = table.Xml.Substring(row.PropertiesStart, row.PropertiesEnd - row.PropertiesStart);
        changes.Add((row.PropertiesStart, row.PropertiesEnd, RowAtColumns(held, table.Prefix, gridBefore, gridAfter, widths)));
    }

    private static string RowAtColumns(string held, string p, int gridBefore, int gridAfter, List<int> widths)
    {
        string kept = WithoutChildren(held, "gridBefore", "gridAfter", "wBefore", "wAfter");
        var skipped = new StringBuilder();
        if (gridBefore > 0) skipped.Append($"<{p}gridBefore {p}val=\"{Number(gridBefore)}\"/>");
        if (gridAfter > 0) skipped.Append($"<{p}gridAfter {p}val=\"{Number(gridAfter)}\"/>");
        if (gridBefore > 0) skipped.Append($"<{p}wBefore {p}w=\"{Number(WidthOf(widths, 0, gridBefore))}\" {p}type=\"dxa\"/>");
        if (gridAfter > 0) skipped.Append($"<{p}wAfter {p}w=\"{Number(WidthOf(widths, widths.Count - gridAfter, gridAfter))}\" {p}type=\"dxa\"/>");
        // right after the start tag: CT_TrPrBase's children stand in any order, before w:ins / w:del / w:trPrChange
        return kept.Insert(kept.IndexOf('>') + 1, skipped.ToString());
    }

    /// <summary>A cell's span and width at its new columns, when they changed (a width not in twips, or none, stays).</summary>
    private static void AddCellChanges(DocxTableText table, DocxTableText.Cell cell, int column, int span, List<int> widths, List<(int start, int end, string xml)> changes)
    {
        (int start, int end, string xml) change = PropertiesOf(table, cell, properties => CellAtColumns(properties, table.Prefix, cell.Span, span, WidthOf(widths, column, span)));
        if (change.xml.Length != change.end - change.start || string.CompareOrdinal(table.Xml, change.start, change.xml, 0, change.xml.Length) != 0) changes.Add(change);
    }

    private static string CellAtColumns(string properties, string p, int spanWas, int span, int width)
    {
        if (span != spanWas) properties = SetCellProperty(properties, p, "gridSpan", span > 1 ? $"<{p}gridSpan {p}val=\"{Number(span)}\"/>" : null);
        return WithWidth(properties, p, "tcW", width);
    }

    /// <summary>A width element of these properties set to <paramref name="twips"/>, unless it is absent or automatic. A share of the table (pct) becomes twips: the shares would no longer come to the whole.</summary>
    private static string WithWidth(string properties, string p, string localName, int twips)
    {
        if (properties.Length == 0) return properties;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(properties);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return properties;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != localName) continue;
            string? type = DocxTableText.ValueOf(properties, tags[child], "type");
            if (type is "auto" or "nil" || type == "pct" && localName == "tblW") return properties;      // the table's own share of the page stays
            int end = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
            return properties.Substring(0, tags[child].Start) + $"<{p}{localName} {p}w=\"{Number(twips)}\" {p}type=\"dxa\"/>" + properties.Substring(end);
        }
        return properties;
    }

    private static (int start, int end, string xml) PropertiesOf(DocxTableText table, DocxTableText.Cell cell, Func<string, string> edit) => cell.PropertiesStart < 0
        ? (cell.OpenEnd, cell.OpenEnd, edit(""))
        : (cell.PropertiesStart, cell.PropertiesEnd, edit(table.Xml.Substring(cell.PropertiesStart, cell.PropertiesEnd - cell.PropertiesStart)));

    /// <summary>An empty cell one column wide with another's look: its properties (no span), its first paragraph's formatting.</summary>
    private static string NewCellLike(DocxTableText table, DocxTableText.Table inner, DocxTableText.Cell like, int width, bool isMergeKept)
    {
        string p = table.Prefix;
        string properties = like.PropertiesStart < 0 ? "" : WithoutChildren(table.Xml.Substring(like.PropertiesStart, like.PropertiesEnd - like.PropertiesStart), "cnfStyle", "hMerge", "cellIns", "cellDel", "cellMerge", "tcPrChange");
        if (!isMergeKept) properties = WithoutChildren(properties, "vMerge");
        return $"<{p}tc>{CellAtColumns(properties, p, like.Span, 1, width)}{EmptyCellContent(table, inner, like)}</{p}tc>";
    }

    /// <summary>The caret's place when the table draws no cell any more, or none in the rows read: under the table (<see cref="PlaceBesideRows"/>).</summary>
    public const int NoCell = -1;

    /// <summary>
    /// The place at the start of the cell at a row and column of the table starting at <paramref name="tableStart"/> (the cell merged over it, when it is drawn in a row above;
    /// neither drawn: another cell of the row).
    /// </summary>
    private static int PlaceInCell(string xml, int tableStart, int row, int column) => PlacesInCells(xml, tableStart, [(row, column)]).Places[0];

    /// <summary>The same for several cells, and the table read.</summary>
    private static (int[] Places, DocxTableText Edited) PlacesInCells(string xml, int tableStart, (int Row, int Column)[] cells)
    {
        (DocxTableText edited, DocxTableText.Table inner) = EditedTable(xml, tableStart);
        return (Array.ConvertAll(cells, one =>
        {
            DocxTableText.Cell? cell = null;
            for (int at = Math.Min(one.Row, inner.Rows.Count - 1); at >= 0 && cell is null; at--)
                cell = CellShownAt(inner, at, one.Column) ?? inner.Rows[at].Cells.FindLast(held => held.IsDrawn);
            return PlaceOf(edited, inner, cell);
        }), edited);
    }

    /// <summary>
    /// The caret's place after rows were taken out from <paramref name="row"/> on: the next row's first cell, else the last cell of the row before, else under
    /// the table - after a table in a cell, or <see cref="NoCell"/> (LibreOffice fetab.cxx SwFEShell::DeleteRow). A row deleted as a tracked change is not drawn and is passed over (there where
    /// changes are hidden), and so is a cell that is not (merged down from another: the next drawn one of the row).
    /// </summary>
    private static int PlaceBesideRows(string xml, int tableStart, int row, bool hasRowsAfter)
    {
        (DocxTableText edited, DocxTableText.Table inner) = EditedTable(xml, tableStart);
        DocxTableText.Cell? cell = null;
        for (int at = row; at < inner.Rows.Count && cell is null; at++)
            cell = inner.Rows[at].Cells.Find(one => one.IsDrawn) ?? MergedOver(at, last: false);
        if (cell is null && inner.Parent is null && hasRowsAfter) return NoCell;
        for (int at = Math.Min(row, inner.Rows.Count) - 1; at >= 0 && cell is null; at--)
            cell = inner.Rows[at].Cells.FindLast(one => one.IsDrawn) ?? MergedOver(at, last: true);
        return PlaceOf(edited, inner, cell);

        // (every cell of a row goes on from the rows above)
        DocxTableText.Cell? MergedOver(int at, bool last) => inner.Rows[at].IsDeleted ? null
            : (last ? inner.Rows[at].Cells.AsEnumerable().Reverse() : inner.Rows[at].Cells).Where(one => !one.IsDeleted).Select(one => CellShownAt(inner, at, one.Column)).FirstOrDefault(one => one is not null);
    }

    private static (DocxTableText Edited, DocxTableText.Table Inner) EditedTable(string xml, int tableStart)
    {
        DocxTableText edited = DocxTableText.Read(xml);
        _ = edited.Text;
        return (edited, edited.Root.Start == tableStart ? edited.Root : edited.Tables.First(nested => nested.Start == tableStart));
    }

    /// <summary>The drawn cell at a row and column: the one there, or the one above that is merged down over it; null: none is drawn there.</summary>
    private static DocxTableText.Cell? CellShownAt(DocxTableText.Table table, int row, int column)
    {
        DocxTableText.Cell? cell = CellAt(table, row, column);
        while (cell is { IsDrawn: false, VerticalMerge: "continue" }) cell = CellAt(table, --row, column);
        return cell is { IsDrawn: true } ? cell : null;
    }

    /// <summary>The start of <paramref name="cell"/> (its first paragraph, a table nested in its start included); null: after a table in a cell, or <see cref="NoCell"/>.</summary>
    private static int PlaceOf(DocxTableText edited, DocxTableText.Table inner, DocxTableText.Cell? cell)
    {
        DocxTableText.Paragraph? place = edited.Paragraphs.Find(paragraph => cell is not null && ReferenceEquals(CellIn(inner, paragraph.Cell), cell));
        if (place is null && inner.Parent is not null) place = edited.Paragraphs.Find(paragraph => paragraph.Start >= inner.End);
        return place?.TextStart ?? NoCell;
    }
}
