using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Cells merged into one and one cell split into several, in the new-table model of LibreOffice core f269e6c1
/// sw/source/core/table/swnewtable.cxx (cited at each). As in the other commands only the changed cells, the rows they need and the
/// grid are written.
/// </summary>
internal static partial class DocxTableEditor
{
    /// <summary>A column's edge this near (twips) to where a split wants one is used for it: no slivers of columns.</summary>
    private const int EdgeTolerance = 20;

    /// <summary>
    /// The range's cells made one (swnewtable.cxx PrepareMerge): the first keeps its properties, with the right and bottom lines of the
    /// last; the texts follow one another in it, empty cells give nothing. Over several rows it is merged down (w:vMerge); a row left
    /// with only cells continued from above goes (FindSuperfluousRows_). Null for one cell.
    /// The range grows to the whole cells it touches (our choice: LibreOffice's CollectBoxSelection rounds such a range or refuses it).
    /// </summary>
    public static (string Xml, int CaretOffset)? MergeCells(DocxTableText table, CellRange range) =>
        Merged(table, range) is { } made ? (made.Xml, PlaceInCell(made.Xml, range.Table.Start, made.Row, made.Column)) : null;

    /// <summary>The merge, and the row and column of the cell it made.</summary>
    private static (string Xml, int Row, int Column)? Merged(DocxTableText table, CellRange range)
    {
        if (range.IsOneCell) return null;
        DocxTableText.Table inner = range.Table;
        string p = table.Prefix;
        (int firstRow, int lastRow, int from, int to) = WholeCells(inner, range);
        List<DocxTableText.Cell> CellsIn(int row) => inner.Rows[row].Cells.FindAll(cell => cell.Column >= from && cell.Column < to);
        for (int row = firstRow; row <= lastRow; row++)
        {
            ThrowIfTracked(inner.Rows[row]);
            if (CellsIn(row).Sum(cell => cell.Span) != to - from) throw new DocxEditRefusedException("The selected cells do not make a rectangle.", DocxEditRefusal.NotRectangle);
        }
        DocxTableText.Cell master = CellsIn(firstRow)[0];
        DocxTableText.Cell last = Enumerable.Range(firstRow, lastRow - firstRow + 1).Select(row => CellsIn(row).Last()).LastOrDefault(cell => cell.IsDrawn) ?? master;
        bool IsSuperfluous(int row) => row > firstRow && inner.Rows[row].Cells.TrueForAll(cell => cell.Column >= from && cell.Column < to || cell.VerticalMerge == "continue");
        int rowsLeft = Enumerable.Range(firstRow, lastRow - firstRow + 1).Count(row => !IsSuperfluous(row));

        // the texts in order; bookmarks and the like of what goes stay at their place among them
        var content = new StringBuilder();
        var marks = new StringBuilder();
        void Take(DocxTableText.Cell cell)
        {
            string held = ContentOf(table, cell);
            if (!cell.IsDrawn || IsBlank(held)) { marks.Append(MarksOf(held)); return; }
            content.Append(marks).Append(held);
            marks.Clear();
        }
        for (int row = firstRow; row <= lastRow; row++)
        {
            List<DocxTableText.Cell> cells = CellsIn(row);
            bool goes = IsSuperfluous(row);
            // (a first cell continued from a row that is not there becomes the merged one: its marks are taken too)
            foreach (DocxTableText.Cell cell in cells) if (goes || row == firstRow || cell.IsDrawn || !ReferenceEquals(cell, cells[0])) Take(cell);
            if (!goes) continue;
            int at = inner.Rows[row].OpenEnd;
            foreach (DocxTableText.Cell cell in inner.Rows[row].Cells)
            {
                marks.Append(MarksOf(table.Xml.Substring(at, cell.Start - at)));
                if (!cells.Contains(cell)) marks.Append(MarksOf(ContentOf(table, cell)));
                at = cell.End;
            }
            marks.Append(MarksOf(table.Xml.Substring(at, ContentEndOf(table, at, inner.Rows[row].End) - at)));
        }
        string merged = WithMarksAtEnd(content.Length > 0 ? content.ToString() : WithoutMarks(ContentOf(table, master)), marks.ToString());

        string look = WithEdgesOf(WithoutChildrenOf(PropertiesXml(table, master), "hMerge"), p, PropertiesXml(table, last));
        if (to - from != master.Span) look = CellAtColumns(look, p, master.Span, to - from, WidthOf(GridOf(inner), from, to - from));
        var changes = new List<(int start, int end, string xml)>();
        for (int row = firstRow; row <= lastRow; row++)
        {
            if (IsSuperfluous(row)) { changes.Add((inner.Rows[row].Start, inner.Rows[row].End, "")); continue; }
            List<DocxTableText.Cell> cells = CellsIn(row);
            DocxTableText.Cell kept = cells[0];
            List<DocxTableText.Row> gone = inner.Rows.Skip(row + 1).Take(lastRow - row).TakeWhile((_, below) => IsSuperfluous(row + 1 + below)).ToList();
            if (gone.Count > 0 && inner.Rows[row].PropertiesStart >= 0)
                changes.Add((inner.Rows[row].PropertiesStart, inner.Rows[row].PropertiesEnd, WithHeightsOf(table, inner.Rows[row], gone)));
            bool isMaster = ReferenceEquals(kept, master);
            string properties = isMaster ? look : WithoutChildrenOf(look, "cnfStyle", "cellIns", "cellMerge", "tcPrChange");
            properties = SetCellProperty(properties, p, "vMerge", rowsLeft == 1 ? null : isMaster ? $"<{p}vMerge {p}val=\"restart\"/>" : $"<{p}vMerge/>");
            string body = isMaster ? merged : kept.IsDrawn ? EmptyCellContent(table, inner, kept) : ContentOf(table, kept);
            changes.Add((kept.OpenEnd, ContentEndOf(table, kept.OpenEnd, kept.End), properties + body));
            foreach (DocxTableText.Cell cell in cells.Skip(1)) changes.Add((cell.Start, cell.End, ""));
        }
        return (WithRangesInOrder(Splice(table.Xml, changes), inner.Start), firstRow, from);
    }

    /// <summary>
    /// A bookmark's, comment's, permission's or move's end that the merge brought before its start (the start in a cell between, in an
    /// earlier row): the start goes right before it, so the range never runs backwards. Only from <paramref name="tableStart"/> on: the
    /// merged table stays where it starts. Ids may come again in a document: an end is its own start's (one open before it, or none
    /// in this block), and a start with an end of its own after it stays.
    /// </summary>
    private static string WithRangesInOrder(string xml, int tableStart)
    {
        var open = new HashSet<string>();                           // ranges started and not ended
        var ends = new Dictionary<string, DocxEditXmlTag>();        // ends without a start before them
        var behind = new Dictionary<string, (DocxEditXmlTag End, DocxEditXmlTag Start)>();
        foreach (DocxEditXmlTag tag in DocxEditXmlTags.Read(xml))
        {
            if (!DocxTableText.IsEmptyMarkup(tag.LocalName) || DocxTableText.ValueOf(xml, tag, "id") is not { } id) continue;
            if (tag.Kind == DocxEditXmlTagKind.Close) continue;
            if (tag.LocalName.EndsWith("End", StringComparison.Ordinal))
            {
                string range = tag.LocalName.Substring(0, tag.LocalName.Length - 3) + id;
                if (open.Remove(range)) behind.Remove(range);
                else if (tag.Start >= tableStart) ends[range] = tag;
            }
            else if (tag.LocalName.EndsWith("Start", StringComparison.Ordinal))
            {
                string range = tag.LocalName.Substring(0, tag.LocalName.Length - 5) + id;
                open.Add(range);
                if (tag.Kind == DocxEditXmlTagKind.Empty && !behind.ContainsKey(range) && ends.TryGetValue(range, out DocxEditXmlTag end)) behind[range] = (end, tag);
            }
        }
        var changes = new List<(int start, int end, string xml)>();
        foreach ((DocxEditXmlTag end, DocxEditXmlTag start) in behind.Values)
        {
            changes.Add((end.Start, end.Start, xml.Substring(start.Start, start.End - start.Start)));
            changes.Add((start.Start, start.End, ""));
        }
        return Splice(xml, changes.OrderBy(change => change.start).ToList());
    }

    private static void ThrowIfTracked(DocxTableText.Row row)
    {
        if (row.IsDeleted || row.Cells.Exists(cell => cell.IsDeleted))
            throw new DocxEditRefusedException("Rows or cells deleted as tracked changes are not merged or split.", DocxEditRefusal.TrackedChange);
    }

    /// <summary>The range grown until no cell reaches out of it, across or down.</summary>
    private static (int FirstRow, int LastRow, int From, int To) WholeCells(DocxTableText.Table table, CellRange range)
    {
        int firstRow = range.FirstRow, lastRow = range.LastRow, from = range.FirstColumn, to = range.EndColumn;
        bool hasGrown = true;
        while (hasGrown)
        {
            hasGrown = false;
            for (int row = firstRow; row <= lastRow && !hasGrown; row++)
                foreach (DocxTableText.Cell cell in table.Rows[row].Cells)
                {
                    if (cell.Column >= to || cell.Column + cell.Span <= from) continue;
                    (int left, int right) = AcrossOf(cell);
                    int start = row;
                    for (DocxTableText.Cell? at = cell; row == firstRow && at is { VerticalMerge: "continue" }; start--)
                    {
                        at = CellAt(table, start - 1, cell.Column);
                        if (at is null || at.VerticalMerge.Length == 0 || at.Column != cell.Column) break;
                    }
                    int end = row == lastRow ? MergeEnd(table, row, cell) : lastRow;
                    if (left >= from && right <= to && start >= firstRow && end <= lastRow) continue;
                    from = Math.Min(from, left);
                    to = Math.Max(to, right);
                    firstRow = Math.Min(firstRow, start);
                    lastRow = Math.Max(lastRow, end);
                    hasGrown = true;
                    break;
                }
        }
        return (firstRow, lastRow, from, to);
    }

    /// <summary>The columns [Left, Right) of the cells merged across with this one by w:hMerge (one cell in LibreOffice: DomainMapperTableHandler.cxx:997-1013, 1655); its own without one.</summary>
    private static (int Left, int Right) AcrossOf(DocxTableText.Cell cell)
    {
        List<DocxTableText.Cell> cells = cell.Row.Cells;
        int first = cells.IndexOf(cell), last = first;
        while (first > 0 && cells[first].HorizontalMerge == "continue" && cells[first - 1].HorizontalMerge.Length > 0) first--;
        while (cells[last].HorizontalMerge.Length > 0 && last + 1 < cells.Count && cells[last + 1].HorizontalMerge == "continue") last++;
        return (cells[first].Column, cells[last].Column + cells[last].Span);
    }

    /// <summary>The range's cell split; several cells, and one of w:hMerge with those it goes on over, are merged first (<see cref="Merged"/>), and that cell is split. Null when nothing changes.</summary>
    public static (string Xml, int CaretOffset)? SplitCells(DocxTableText table, CellRange range, int rows, int columns, out bool isMerged)
    {
        if (range.IsOneCell && AcrossOf(CellAt(range.Table, range.FirstRow, range.FirstColumn)!) is var (left, right) && right - left > range.EndColumn - range.FirstColumn)
            range = range with { FirstColumn = left, EndColumn = right, IsOneCell = false };
        isMerged = false;
        if (Merged(table, range) is not { } made) return SplitCell(table, range, rows, columns);
        isMerged = true;
        // found by its row and column: its text may start in a table nested in it
        DocxTableText edited = DocxTableText.Read(made.Xml);
        DocxTableText.Table inner = edited.Root.Start == range.Table.Start ? edited.Root : edited.Tables.First(nested => nested.Start == range.Table.Start);
        DocxTableText.Cell cell = CellAt(inner, made.Row, made.Column)!;
        return SplitCell(edited, new CellRange(inner, made.Row, made.Row, cell.Column, cell.Column + cell.Span, true), rows, columns)
               ?? (made.Xml, PlaceInCell(made.Xml, range.Table.Start, made.Row, made.Column));
    }

    /// <summary>
    /// The cell the range starts in made <paramref name="rows"/> x <paramref name="columns"/> cells of equal width, its text in the first
    /// (swnewtable.cxx NewSplitRow). Rows: the ones a merged cell covers are used first (lcl_UnMerge), more are put under its last,
    /// the other cells of that row merged down over them, its set height divided (InsertSpannedRow). Columns: the edges the table has at
    /// those places are used, others are added, the cells over them widened (w:gridSpan). Null when nothing changes.
    /// </summary>
    private static (string Xml, int CaretOffset)? SplitCell(DocxTableText table, CellRange range, int rows, int columns)
    {
        if (rows == 1 && columns == 1) return null;
        DocxTableText.Table inner = range.Table;
        string p = table.Prefix;
        int firstRow = range.FirstRow, left = range.FirstColumn;
        DocxTableText.Cell split = CellAt(inner, firstRow, left)!;
        int lastRow = MergeEnd(inner, firstRow, split), covered = lastRow - firstRow + 1, span = split.Span;
        for (int row = firstRow; row <= lastRow; row++)
        {
            ThrowIfTracked(inner.Rows[row]);
            if (CellAt(inner, row, left)!.Span != span) throw new DocxEditRefusedException("The merged cell is not as wide in every row.", DocxEditRefusal.NotRectangle);
        }

        // the edges inside the cell, from its start: the table's own, and the ones the split adds
        List<int> grid = GridOf(inner);
        int width = WidthOf(grid, left, span);
        if (columns > 1 && width / columns < 2 * EdgeTolerance) throw new DocxEditRefusedException("The cell is too narrow for so many columns.", DocxEditRefusal.TooManyColumns);
        var own = new List<int> { 0 };
        for (int column = left; column < left + span; column++) own.Add(own[own.Count - 1] + grid[column]);
        var edges = new List<int>(own);
        var cuts = new List<int> { 0 };
        for (int part = 1; part < columns; part++)
        {
            int wanted = (int)((long)width * part / columns);
            int near = own.Find(edge => edge > 0 && edge < width && Math.Abs(edge - wanted) < EdgeTolerance);
            if (near == 0) edges.Add(near = wanted);
            cuts.Add(near);
        }
        cuts.Add(width);
        edges.Sort();
        int added = edges.Count - own.Count;
        if (grid.Count + added > DocxInsertTable.MaxColumns) throw new DocxEditRefusedException($"A table has at most {DocxInsertTable.MaxColumns} columns.", DocxEditRefusal.TooManyColumns);
        // an old column's number in the new grid
        int NewColumn(int column) => column <= left ? column : column >= left + span ? column + added : left + edges.IndexOf(own[column - left]);
        var widths = new List<int>(grid.Take(left));
        for (int i = 1; i < edges.Count; i++) widths.Add(edges[i] - edges[i - 1]);
        widths.AddRange(grid.Skip(left + span));

        // which rows start a part (lcl_UnMerge: the covered rows shared out in order)
        int put = Math.Max(0, rows - covered), total = covered + put;
        var starts = new HashSet<int>(Enumerable.Range(0, rows).Select(part => part * total / rows));
        string? MergeOf(int row) => !starts.Contains(row) ? $"<{p}vMerge/>" : row + 1 < total && !starts.Contains(row + 1) ? $"<{p}vMerge {p}val=\"restart\"/>" : null;

        string Parts(DocxTableText.Cell cell, int row, bool isNew)
        {
            var made = new StringBuilder();
            string look = WithoutChildrenOf(PropertiesXml(table, cell), "hMerge"), empty = EmptyCellContent(table, inner, cell);
            for (int part = 0; part < columns; part++)
            {
                bool isOwn = part == 0 && !isNew;
                string properties = isOwn ? look : WithoutChildrenOf(look, "cnfStyle", "cellIns", "cellMerge", "tcPrChange");
                if (columns > 1) properties = CellAtColumns(properties, p, span, edges.IndexOf(cuts[part + 1]) - edges.IndexOf(cuts[part]), cuts[part + 1] - cuts[part]);
                made.Append(isOwn ? table.Xml.Substring(cell.Start, cell.OpenEnd - cell.Start) : $"<{p}tc>").Append(SetCellProperty(properties, p, "vMerge", MergeOf(row)))
                    .Append(isOwn ? ContentOf(table, cell) : empty).Append($"</{p}tc>");
            }
            return made.ToString();
        }

        var changes = new List<(int start, int end, string xml)>();
        if (added > 0)
        {
            int at = inner.PropertiesEnd >= 0 ? inner.PropertiesEnd : inner.Rows[0].Start;
            changes.Add(inner.GridStart >= 0 ? (inner.GridStart, inner.GridEnd, GridXml(p, widths)) : (at, at, GridXml(p, widths)));
        }
        for (int index = 0; index < inner.Rows.Count; index++)
        {
            DocxTableText.Row row = inner.Rows[index];
            bool isLast = put > 0 && index == lastRow;      // the row new ones go under
            string held = row.PropertiesStart < 0 ? "" : table.Xml.Substring(row.PropertiesStart, row.PropertiesEnd - row.PropertiesStart), properties = held;
            int gridBefore = NewColumn(row.GridBefore), gridAfter = widths.Count - NewColumn(Math.Max(0, grid.Count - row.GridAfter));
            if (gridBefore != row.GridBefore || gridAfter != row.GridAfter) properties = RowAtColumns(properties, p, gridBefore, gridAfter, widths);
            if (isLast) properties = WithHeightDivided(properties, p, put + 1);
            if (properties != held) changes.Add((row.PropertiesStart, row.PropertiesEnd, properties));
            // that row again for the new ones: the split cell's parts in the middle, every other cell goes on down
            StringBuilder before = new(), after = new();
            bool isPast = false;
            foreach (DocxTableText.Cell cell in row.Cells)
            {
                if (index >= firstRow && index <= lastRow && cell.Column == left)
                {
                    changes.Add((cell.Start, cell.End, Parts(cell, index - firstRow, isNew: false)));
                    isPast = true;
                    continue;
                }
                int spanNow = NewColumn(cell.Column + cell.Span) - NewColumn(cell.Column);
                string Widened(string own) => spanNow == cell.Span ? own : SetCellProperty(own, p, "gridSpan", $"<{p}gridSpan {p}val=\"{Number(spanNow)}\"/>");
                bool startsMerge = isLast && cell.VerticalMerge.Length == 0;
                if (spanNow != cell.Span || startsMerge)
                    changes.Add(PropertiesOf(table, cell, own => startsMerge ? SetCellProperty(Widened(own), p, "vMerge", $"<{p}vMerge {p}val=\"restart\"/>") : Widened(own)));
                if (!isLast) continue;
                string below = SetCellProperty(Widened(WithoutChildrenOf(PropertiesXml(table, cell), "cnfStyle", "cellIns", "cellMerge", "tcPrChange")), p, "vMerge", $"<{p}vMerge/>");
                (isPast ? after : before).Append($"<{p}tc>").Append(below).Append(EmptyCellContent(table, inner, cell)).Append($"</{p}tc>");
            }
            if (!isLast) continue;
            string start = RowStart(table, row) + WithoutChildrenOf(properties, "cnfStyle", "ins", "del", "trPrChange") + before, end = after + $"</{p}tr>";
            DocxTableText.Cell lowest = CellAt(inner, lastRow, left)!;
            changes.Add((row.End, row.End, string.Concat(Enumerable.Range(covered, put).Select(part => start + Parts(lowest, part, isNew: true) + end))));
        }
        string xml = Splice(table.Xml, changes);
        return (xml, PlaceInCell(xml, inner.Start, firstRow, left));
    }

    // ---- A cell's parts ----

    /// <summary><see cref="WithoutChildren"/> of properties that may be absent ("").</summary>
    private static string WithoutChildrenOf(string properties, params string[] localNames) => properties.Length == 0 ? "" : WithoutChildren(properties, localNames);

    private static string PropertiesXml(DocxTableText table, DocxTableText.Cell cell) =>
        cell.PropertiesStart < 0 ? "" : table.Xml.Substring(cell.PropertiesStart, cell.PropertiesEnd - cell.PropertiesStart);

    /// <summary>Where an element's end tag starts (never before <paramref name="openEnd"/>: an empty element has none).</summary>
    private static int ContentEndOf(DocxTableText table, int openEnd, int end) => Math.Max(openEnd, table.Xml.LastIndexOf("</", end - 1, StringComparison.Ordinal));

    private static string ContentOf(DocxTableText table, DocxTableText.Cell cell)
    {
        int start = cell.PropertiesStart < 0 ? cell.OpenEnd : cell.PropertiesEnd;
        return table.Xml.Substring(start, ContentEndOf(table, start, cell.End) - start);
    }

    /// <summary>One paragraph without any content (LibreOffice does not move such a cell's: PrepareMerge, IsEmptyBox).</summary>
    private static bool IsBlank(string content)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(content);
        int paragraphs = 0;
        for (int i = 0; i < tags.Count; i++)
        {
            string name = tags[i].LocalName;
            if (tags[i].Kind == DocxEditXmlTagKind.Close || DocxTableText.IsEmptyMarkup(name)) continue;
            if (name is "pPr" or "rPr") i = DocxEditXmlTags.CloseOf(tags, i);
            else if (name == "p") { if (++paragraphs > 1) return false; }
            else if (name == "t") { if (tags[i].Kind == DocxEditXmlTagKind.Open && tags[i + 1].Start > tags[i].End) return false; }
            else if (name != "r") return false;
        }
        return true;
    }

    /// <summary>The bookmarks, comment ranges and the like in this XML, without what stands between them.</summary>
    private static string MarksOf(string xml) =>
        string.Concat(DocxEditXmlTags.Read(xml).Where(tag => DocxTableText.IsEmptyMarkup(tag.LocalName) && tag.LocalName != "proofErr").Select(tag => xml.Substring(tag.Start, tag.End - tag.Start)));

    private static string WithoutMarks(string xml) =>
        Splice(xml, DocxEditXmlTags.Read(xml).Where(tag => DocxTableText.IsEmptyMarkup(tag.LocalName)).Select(tag => (tag.Start, tag.End, "")).ToList());

    /// <summary>The marks put at the end of the last paragraph (a cell ends with one: CT_Tc).</summary>
    private static string WithMarksAtEnd(string content, string marks)
    {
        if (marks.Length == 0) return content;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(content);
        if (tags.Count == 0) return content + marks;
        DocxEditXmlTag end = tags[tags.Count - 1];
        if (end.LocalName != "p") return content + marks;
        if (end.Kind == DocxEditXmlTagKind.Close) return content.Insert(end.Start, marks);
        string open = content.Substring(end.Start, end.End - end.Start);
        return content.Substring(0, end.Start) + open.Substring(0, open.LastIndexOf('/')).TrimEnd() + ">" + marks + $"</{end.Name}>" + content.Substring(end.End);
    }

    /// <summary>CT_TcBorders' order (ECMA-376 wml.xsd; start / end are the strict names of left / right).</summary>
    private static readonly string[] BorderOrder = ["top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl"];

    /// <summary>A cell's properties with its right and bottom lines as another cell's (PrepareMerge: the right and bottom border come from the right-bottom box).</summary>
    private static string WithEdgesOf(string properties, string p, string other)
    {
        static bool IsEdge(string name) => name is "bottom" or "end" or "right";
        static List<(string Name, string Xml)> Lines(string tcPr)
        {
            var lines = new List<(string, string)>();
            if (tcPr.Length == 0) return lines;
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(tcPr);
            if (tags[0].Kind == DocxEditXmlTagKind.Empty) return lines;
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            {
                if (tags[child].LocalName != "tcBorders" || tags[child].Kind == DocxEditXmlTagKind.Empty) continue;
                foreach (int line in DocxEditXmlTags.ChildrenOf(tags, child)) lines.Add((tags[line].LocalName, tcPr.Substring(tags[line].Start, tags[DocxEditXmlTags.CloseOf(tags, line)].End - tags[line].Start)));
            }
            return lines;
        }
        List<(string Name, string Xml)> own = Lines(properties), from = Lines(other);
        if (own.Count == 0 && from.Count == 0) return properties;
        string lines = string.Concat(own.Where(line => !IsEdge(line.Name)).Concat(from.Where(line => IsEdge(line.Name))).OrderBy(line => Array.IndexOf(BorderOrder, line.Name)).Select(line => line.Xml));
        return SetCellProperty(properties, p, "tcBorders", lines.Length == 0 ? null : $"<{p}tcBorders>{lines}</{p}tcBorders>");
    }

    /// <summary>
    /// A row's properties with its exact height grown by those of the rows that go below it: the merged cell is as high as before, its
    /// text not cut. At least that high when one of them is not exact (it may be higher than it says). Our choice: not checked in Word.
    /// </summary>
    private static string WithHeightsOf(DocxTableText table, DocxTableText.Row row, List<DocxTableText.Row> gone)
    {
        static (DocxEditXmlTag Tag, int Height, bool IsExact)? HeightOf(string properties)
        {
            if (properties.Length == 0) return null;
            foreach (DocxEditXmlTag tag in DocxEditXmlTags.Read(properties))
                if (tag.LocalName == "trHeight" && tag.Kind != DocxEditXmlTagKind.Close)
                    return int.TryParse(DocxTableText.ValueOf(properties, tag, "val"), out int height) && height > 0 ? (tag, height, DocxTableText.ValueOf(properties, tag, "hRule") == "exact") : null;
            return null;
        }
        static string PropertiesOfRow(DocxTableText table, DocxTableText.Row row) => row.PropertiesStart < 0 ? "" : table.Xml.Substring(row.PropertiesStart, row.PropertiesEnd - row.PropertiesStart);
        string properties = PropertiesOfRow(table, row), p = table.Prefix;
        if (HeightOf(properties) is not { IsExact: true } own) return properties;
        long height = own.Height;
        bool isExact = true;
        foreach (DocxTableText.Row one in gone)
        {
            (DocxEditXmlTag Tag, int Height, bool IsExact)? its = HeightOf(PropertiesOfRow(table, one));
            height += its?.Height ?? 0;
            isExact &= its?.IsExact == true;
        }
        return properties.Substring(0, own.Tag.Start) + $"<{own.Tag.Name} {p}val=\"{Number((int)Math.Min(height, MaxRowHeight))}\" {p}hRule=\"{(isExact ? "exact" : "atLeast")}\"{(own.Tag.Kind == DocxEditXmlTagKind.Empty ? "/>" : ">")}" + properties.Substring(own.Tag.End);
    }

    /// <summary>22 inches in twips, the highest a row is set here (Word's limit of a measurement, from memory).</summary>
    private const int MaxRowHeight = 31680;

    /// <summary>A row's set height (w:trHeight) shared by as many rows.</summary>
    private static string WithHeightDivided(string properties, string p, int rows)
    {
        if (properties.Length == 0) return properties;
        foreach (DocxEditXmlTag tag in DocxEditXmlTags.Read(properties))
        {
            if (tag.LocalName != "trHeight" || tag.Kind == DocxEditXmlTagKind.Close) continue;
            if (!int.TryParse(DocxTableText.ValueOf(properties, tag, "val"), out int height) || height <= 0) return properties;
            string rule = DocxTableText.ValueOf(properties, tag, "hRule") is { } kept ? $" {p}hRule=\"{DocxEditXmlText.EscapeAttribute(kept)}\"" : "";
            return properties.Substring(0, tag.Start) + $"<{tag.Name} {p}val=\"{Number(Math.Max(1, height / rows))}\"{rule}{(tag.Kind == DocxEditXmlTagKind.Empty ? "/>" : ">")}" + properties.Substring(tag.End);
        }
        return properties;
    }
}
