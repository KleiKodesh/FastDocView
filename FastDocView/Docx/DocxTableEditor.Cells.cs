using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// A selection of cells: its two places are in different cells of one table (LibreOffice crsrsh.cxx SwCursorShell::UpdateCursor makes a table cursor of such a selection).
/// Every cell of it is taken whole, whatever the places in the two cells. Rules read and run in LibreOffice (which: NOTES.md, "Selecting table cells").
/// </summary>
internal static partial class DocxTableEditor
{
    /// <param name="Range">The rows and columns from one end to the other, a merged end down to its last row.</param>
    /// <param name="Cells">The selected cells in document order, those merged into one above them too.</param>
    /// <param name="First">The end that comes first in the document; <paramref name="Last"/>: the other one.</param>
    internal sealed record SelectedCells(CellRange Range, List<DocxTableText.Cell> Cells, DocxTableText.Cell First, DocxTableText.Cell Last)
    {
        /// <summary>Whether a place of the table's XML is in a selected cell, tables in it included.</summary>
        public bool Hold(int at)
        {
            int low = 0, high = Cells.Count - 1;
            while (low < high)
            {
                int middle = (low + high + 1) / 2;
                if (Cells[middle].Start <= at) low = middle; else high = middle - 1;
            }
            return Cells[low].Start <= at && at < Cells[low].End;
        }
    }

    /// <summary>The cells selected from one place of the table's text to another; null: both are in the same cell, so the selection is text.</summary>
    public static SelectedCells? CellsOf(DocxTableText table, int offset, int endOffset) => endOffset <= offset ? null : CellsBetween(table, table.ParagraphAt(offset), table.ParagraphAt(endOffset));

    /// <summary>The one cell a place is in, selected as a cell: the places alone do not tell it from its text (crsrsh.cxx SwCursorShell::UpdateCursor stays in table mode once other cells were selected).</summary>
    public static SelectedCells CellAt(DocxTableText table, int offset)
    {
        DocxTableText.Cell cell = table.Paragraphs[table.ParagraphAt(offset)].Cell;
        CellRange range = RangeOf(cell, cell);
        return new SelectedCells(range with { LastRow = range.FirstRow }, [cell], cell, cell);
    }

    /// <summary>Whether a table is selected whole (fetab.cxx SwFEShell::HasWholeTabSelection): its first and its last cell are. Its rows are all read.</summary>
    public static bool IsWholeTable(SelectedCells cells)
    {
        List<DocxTableText.Row> rows = cells.Range.Table.Rows;
        return cells.Cells.Count > 0 && ReferenceEquals(cells.Cells[0], rows[0].Cells.FirstOrDefault()) && ReferenceEquals(cells.Cells[cells.Cells.Count - 1], rows[rows.Count - 1].Cells.LastOrDefault());
    }

    /// <summary>
    /// The same from a paragraph to a later one. In a content control, a header or a footer also null when they are not in one table there: the range is one of the body then.
    /// Refused: places in two tables of which one is in a cell of the other's, or both in cells of a third: such a selection is not made (swcrsr.cxx SwCursor::IsSelOvr).
    /// </summary>
    public static SelectedCells? CellsBetween(DocxTableText table, int first, int last)
    {
        DocxTableText.Cell from = table.Paragraphs[first].Cell, to = table.Paragraphs[last].Cell;
        if (ReferenceEquals(from, to)) return null;
        if (!ReferenceEquals(from.Row.Table, to.Row.Table))
        {
            for (DocxTableText.Table? inner = from.Row.Table; inner is not null; inner = inner.Parent?.Row.Table)
                if (CellIn(inner, to) is not null && !((table.IsControl || table.IsStory) && ReferenceEquals(inner, table.Root)))
                    throw new DocxEditRefusedException("The selection starts in one table and ends in another.", DocxEditRefusal.TwoTables);
            return null;
        }
        CellRange range = RangeOf(from, to);
        // swnewtable.cxx SwTable::CreateSelection and lcl_SearchSelBox; the edges there are the widths its import made of the grid, here the grid's own
        var edges = new List<long> { 0 };
        foreach (int width in GridOf(range.Table)) edges.Add(edges[edges.Count - 1] + width);
        long left = edges[range.FirstColumn], right = edges[range.EndColumn], middle = (left + right) / 2;
        var cells = new List<DocxTableText.Cell>();
        for (int row = range.FirstRow; row <= range.LastRow; row++)
            foreach (DocxTableText.Cell cell in range.Table.Rows[row].Cells)
            {
                long start = edges[cell.Column], end = edges[cell.Column + cell.Span];
                bool isTaken = end > left && (end <= right ? start >= left || end >= middle || end - left > left - start : start <= middle || end - right < right - start);
                // (both ends are in, whatever their widths: CreateSelection puts them in itself)
                if ((isTaken || ReferenceEquals(cell, from) || ReferenceEquals(cell, to)) && !cell.IsDeleted && !range.Table.Rows[row].IsDeleted) cells.Add(cell);
                if (end >= right) break;
            }
        return new SelectedCells(range, cells, from, to);
    }

    /// <summary>The columns in which an end of the selection goes on being merged down past the last row read.</summary>
    public static List<int> MergedOn(SelectedCells cells)
    {
        DocxTableText.Table table = cells.Range.Table;
        var columns = new List<int>();
        foreach (DocxTableText.Cell end in new[] { cells.First, cells.Last })
            if (end.VerticalMerge.Length > 0 && MergeEnd(table, table.Rows.IndexOf(end.Row), end) == table.Rows.Count - 1) columns.Add(end.Column);
        return columns;
    }

    /// <summary>
    /// The most paragraphs that what is pasted into several selected cells may make, those of its tables too (<see cref="ThrowIfTooMuch"/>). OURS: LibreOffice has no limit and puts it into each (run: 3,000 lines over 10 cells, 2.7 s; 12,000 not done after three minutes);
    /// 130,000 over 10 took 7 s here, and a page draws a table whole.
    /// </summary>
    internal const int MostParagraphsIntoCells = 100_000;

    /// <summary>The one check of <see cref="MostParagraphsIntoCells"/>, before anything is made: <paramref name="made"/> is what each cell filled gets. As many paragraphs as cells are never too many: each had one.</summary>
    private static void ThrowIfTooMuch(IEnumerable<int> made)
    {
        long all = 0;
        int cells = 0;
        foreach (int one in made)
        {
            all += one;
            if (++cells > 1 && all > cells && all > MostParagraphsIntoCells) throw new DocxEditRefusedException($"More than {MostParagraphsIntoCells} paragraphs into the selected cells: too much for one table.", DocxEditRefusal.TooMuchPasted);
        }
    }

    /// <summary>
    /// Every selected cell emptied (eddel.cxx SwEditShell::DeleteSel goes over the boxes), <paramref name="lines"/> put into <paramref name="target"/>, or <paramref name="intoEach"/> of them
    /// that is drawn (pasted text, and with it <paramref name="tables"/>, which <paramref name="formatNew"/> puts between the lines); the place after them in the target, and the table read again.
    /// One paragraph is left in a cell, with its first one's properties, and the look of its first text for what is typed there. A table the cell begins with stays, emptied the same way,
    /// before that paragraph; what else is in the cell goes. A cell merged into the one above is emptied with the rest.
    /// </summary>
    public static (string Xml, int CaretOffset, DocxTableText Made) ReplaceCells(DocxTableText table, SelectedCells cells, DocxTableText.Cell target, IReadOnlyList<string> lines, bool intoEach, Action<DocxTableText.Cell, List<string>, int>? formatNew,
        Func<string, string>? afterEnd, IEnumerable<DocxPastedTable>? tables = null)
    {
        if (intoEach) ThrowIfTooMuch(Enumerable.Repeat(lines.Count + (tables?.Sum(table => table.ParagraphsMade) ?? 0), cells.Cells.Count(cell => cell.IsDrawn)));
        // every cell is taken apart before one is filled: a cell that refuses leaves no list or style of the others behind
        List<CellContent> apart = [.. cells.Cells.Select(cell => TakenApart(ContentOf(table, cell), table.Prefix, keepsTable: true))];
        var replacements = new List<(int start, int end, string xml)>();
        int i = 0;
        foreach (DocxTableText.Cell cell in cells.Cells)
        {
            bool isTarget = intoEach ? cell.IsDrawn : ReferenceEquals(cell, target);
            int start = cell.PropertiesStart < 0 ? cell.OpenEnd : cell.PropertiesEnd;
            string held = ContentOf(table, cell), left = Emptied(held, apart[i++], isTarget ? lines : [""], isTarget && formatNew is not null ? (made, at) => formatNew(cell, made, at) : null, afterEnd);
            if (held != left) replacements.Add((start, start + held.Length, left));
        }
        string edited = Splice(table.Xml, replacements);
        (int[] places, DocxTableText made) = PlacesInCells(edited, cells.Range.Table.Start, [(cells.Range.Table.Rows.IndexOf(target.Row), target.Column)]);
        return (edited, places[0] + lines.Sum(line => line.Length) + lines.Count - 1, made);
    }

    /// <param name="Paragraph">Its first own paragraph's properties and look, without content; as one of no look when it has none.</param>
    /// <param name="Table">The table it begins with; null: none, or that one goes too.</param>
    /// <param name="Stays">The marks in the rest whose other ends stand outside, in order.</param>
    /// <param name="IsBlank">It is one paragraph that holds nothing.</param>
    private readonly record struct CellContent(string Paragraph, string? Table, List<string> Stays, bool IsBlank);

    /// <summary>
    /// What a cell's content leaves when it goes: the marks alone. What a tracked change put in or took out goes with the rest, as in LibreOffice (tblcpy.cxx lcl_CpyBox deletes the box's nodes)
    /// and in Word with tracking off, which also refuses, whatever is done with the cell, when a content control in it is not to be deleted (scripts/word-paste-review-probe.ps1); LibreOffice does not look at that.
    /// </summary>
    private static CellContent TakenApart(string content, string prefix, bool keepsTable)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(content);
        if (!DocxLinks.HoldsWholeFields(content, tags, -1, tags.Count))
            throw new DocxEditRefusedException("A cell holding one end of a field is not emptied: the field's other end would stay.", DocxEditRefusal.Field);
        // ECMA-376 Part 1 17.5.2.23 w:lock: the control is not to be deleted (one whose content alone is locked goes)
        if (tags.Exists(tag => tag.LocalName == "lock" && tag.Prefix == prefix
                               && DocxParagraphPropertyXml.Attribute(content.Substring(tag.Start, tag.End - tag.Start), prefix + "val") is "sdtLocked" or "sdtContentLocked"))
            throw new DocxEditRefusedException("A selected cell holds a content control that is locked against deletion.");
        string? first = null, table = null;
        var stays = new List<string>();      // the marks whose other ends stand outside, in order
        int blocks = 0;
        for (int i = 0; i < tags.Count; i++)
        {
            string name = tags[i].LocalName;
            if (tags[i].Kind == DocxEditXmlTagKind.Close || name is "sdt" or "sdtContent") continue;      // (a content control goes, what is in it is the cell's)
            int close = DocxEditXmlTags.CloseOf(tags, i);
            string xml = content.Substring(tags[i].Start, tags[close].End - tags[i].Start);
            i = close;
            if (name is "sdtPr" or "sdtEndPr") continue;
            if (DocxTableText.IsEmptyMarkup(name)) { stays.Add(DocxRangeContent.MarksIn(xml, withComments: true)); continue; }
            blocks++;
            if (name == "p")
            {
                first ??= xml;
                stays.Add(DocxRangeContent.MarksIn(xml, withComments: true));
            }
            else if (name != "tbl") throw new DocxEditRefusedException("Content that is not a paragraph lies in the cell: it is not emptied.");
            // viscrs.cxx / swcrsr.cxx SwTableCursor::MakeBoxSels: the box is taken from its first text on, in the table it begins with: that table is not in the range as a whole
            else if (blocks == 1 && keepsTable) table = xml;
            else stays.Add(DocxRangeContent.MarksIn(xml, withComments: true));
        }
        string? left = first is null ? null : WithoutTrackedMark(first);
        return new CellContent(left is null ? $"<{prefix}p><{prefix}r></{prefix}r></{prefix}p>" : WithoutContent(left), table, stays, blocks == 1 && left is not null && left == first && DocxParagraphEditor.HoldsNothing(left));
    }

    /// <summary>What is left of a cell's content, and <paramref name="lines"/> in it.</summary>
    private static string Emptied(string content, CellContent parts, IReadOnlyList<string> lines, Action<List<string>, int>? formatNew, Func<string, string>? afterEnd)
    {
        if (parts.IsBlank && lines.Count == 1 && lines[0].Length == 0) return content;
        string table = "", gaps = "";
        if (parts.Table is { } first)
        {
            table = EmptiedTable(first, lines, formatNew, afterEnd);
            (lines, formatNew) = ([""], null);
        }
        List<string> made = DocxParagraphEditor.ReplaceRange([parts.Paragraph], parts.Stays, ref gaps, 0, 0, lines, runsIn: true, runsOut: true, afterEnd);
        formatNew?.Invoke(made, 0);
        return table + string.Concat(made);
    }

    /// <summary>A table that stays with every cell emptied; <paramref name="lines"/> go into its first one.</summary>
    private static string EmptiedTable(string xml, IReadOnlyList<string> lines, Action<List<string>, int>? formatNew, Func<string, string>? afterEnd)
    {
        DocxTableText table = DocxTableText.Read(xml);
        if (table.Root.HasWrappedRows) throw new DocxEditRefusedException("Rows in a content control are not edited yet.");
        var replacements = new List<(int start, int end, string xml)>();
        foreach (DocxTableText.Cell cell in table.Root.Rows.SelectMany(row => row.Cells))
        {
            string held = ContentOf(table, cell), left = Emptied(held, TakenApart(held, table.Prefix, keepsTable: true), lines, formatNew, afterEnd);
            int start = cell.PropertiesStart < 0 ? cell.OpenEnd : cell.PropertiesEnd;
            if (held != left) replacements.Add((start, start + held.Length, left));
            (lines, formatNew) = ([""], null);
        }
        return Splice(xml, replacements);
    }

    /// <summary>The paragraph without a tracked change of its mark (put in, taken out, moved).</summary>
    private static string WithoutTrackedMark(string xml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        List<int> Under(int parent, string name) => tags[parent].Kind != DocxEditXmlTagKind.Open ? [] : DocxEditXmlTags.ChildrenOf(tags, parent).FindAll(child => tags[child].LocalName == name);
        var changes = Under(0, "pPr").SelectMany(properties => Under(properties, "rPr")).SelectMany(look => DocxEditXmlTags.ChildrenOf(tags, look)
            .FindAll(child => tags[child].LocalName is "ins" or "del" or "moveFrom" or "moveTo")).Select(child => (tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End, "")).ToList();
        return changes.Count == 0 ? xml : Splice(xml, changes);
    }

    /// <summary>The paragraph with its properties and without content; the look of its first text on an empty run, for what is typed there.</summary>
    internal static string WithoutContent(string xml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        string p = tags[0].Prefix, properties = "", look = "";
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return $"{xml.Substring(0, tags[0].End - 2).TrimEnd()}><{p}r></{p}r></{p}p>";
        string At(int open) => xml.Substring(tags[open].Start, tags[DocxEditXmlTags.CloseOf(tags, open)].End - tags[open].Start);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName == "pPr") properties = At(child);
            if (tags[child].LocalName != "r" || tags[child].Kind == DocxEditXmlTagKind.Empty) continue;
            List<int> parts = DocxEditXmlTags.ChildrenOf(tags, child);
            if (!parts.Exists(part => tags[part].LocalName is "t" or "tab" or "br")) continue;
            int own = parts.FindIndex(part => tags[part].LocalName == "rPr");
            if (own >= 0) look = At(parts[own]);
            break;
        }
        return $"{xml.Substring(0, tags[0].End)}{properties}<{p}r>{look}</{p}r></{p}p>";
    }

    /// <summary>Every paragraph in the selected cells, those not drawn too (a cell merged away), in order; <c>Index</c>: its place in <see cref="DocxTableText.Paragraphs"/>, -1: not drawn.</summary>
    private static IEnumerable<(int Start, int End, int Index)> ParagraphsIn(DocxTableText table, SelectedCells cells)
    {
        int drawn = 0;
        foreach (DocxTableText.Cell cell in cells.Cells)
        {
            string content = ContentOf(table, cell);
            int from = cell.PropertiesStart < 0 ? cell.OpenEnd : cell.PropertiesEnd;
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(content);
            for (int i = 0; i < tags.Count; i++)
            {
                if (tags[i].Kind == DocxEditXmlTagKind.Close || tags[i].LocalName != "p" || tags[i].Prefix != table.Prefix) continue;
                int close = DocxEditXmlTags.CloseOf(tags, i), start = from + tags[i].Start;
                while (drawn < table.Paragraphs.Count && table.Paragraphs[drawn].Start < start) drawn++;
                yield return (start, from + tags[close].End, drawn < table.Paragraphs.Count && table.Paragraphs[drawn].Start == start ? drawn : -1);
                i = close;
            }
        }
    }
}
