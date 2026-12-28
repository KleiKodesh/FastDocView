using System.Text;

namespace FastDocView.Docx;

/// <summary>Cells pasted where a table is (<see cref="DocxPasteTable"/>). Rules read and run in LibreOffice (which: NOTES.md, "Selecting table cells").</summary>
internal static partial class DocxTableEditor
{
    /// <summary>What the document gives a paste: the look of the paragraphs put into a cell (of <c>table</c>; null: of one being made), and a table made in a cell (the cell's width, a paragraph beside it, what is in its cells).</summary>
    internal interface IPastedLook
    {
        void Format(DocxTableText? table, DocxTableText.Cell? cell, List<string> made, DocxPastedParagraph[] paragraphs);
        string InnerTable(int cellWidth, string paragraphXml, DocxPastedTable source, DocxTableText? table, DocxTableText.Cell? cell);
    }

    /// <param name="Caret">The start of the cell the caret was in, or of the one the selection was moved to; after a table put into a cell.</param>
    /// <param name="From">The start of the cell at the selection's other end; -1: none was selected.</param>
    /// <param name="LeftOut">Pasted cells past the table's last column.</param>
    /// <param name="AsNew">The table as it went in, when it did as one of its own (<see cref="DocxPastedTable.AsNew"/>).</param>
    /// <param name="Made">The table after it, read.</param>
    internal readonly record struct PastedCells(string Xml, DocxTableText Made, int Caret, int From = -1, int LeftOut = 0, DocxPastedTable? AsNew = null);

    /// <summary>
    /// The cell whose content pasted cells replace: the one the place is in, when that is in its first paragraph (fecopy.cxx SwFEShell::Paste: the paragraph right after the cell's start
    /// node, so not one after a table the cell begins with). Null: they go in as a table of their own.
    /// </summary>
    public static DocxTableText.Cell? OverwrittenFrom(DocxTableText table, int offset)
    {
        int at = table.ParagraphAt(offset);
        DocxTableText.Cell cell = table.Paragraphs[at].Cell;
        return at == table.FirstParagraphAfter(cell.Start) && !table.Tables.Exists(nested => ReferenceEquals(nested.Parent, cell) && nested.Start < table.Paragraphs[at].Start)
               && !((table.IsStory || table.IsControl) && ReferenceEquals(cell.Row.Table, table.Root)) ? cell : null;
    }

    /// <summary>
    /// The one rule of which pasted cell goes where (tblcpy.cxx TableStructure::assignBoxes), row by row. Over selected cells the pasted rows and the cells of each are taken again from the first
    /// when they are used up. From a cell on, a pasted row's cells go one by one into the cells that end past that cell's left edge, whatever the widths; a pasted row that begins further in
    /// than the first one begins as many edges further here. A cell merged into the one above it uses up a pasted one, which is then in no cell.
    /// </summary>
    private static List<(DocxTableText.Cell Cell, DocxPastedCell Source)> Placed(IReadOnlyList<(DocxTableText.Row Row, List<DocxTableText.Cell> Cells)> rows, DocxTableText.Cell? from, DocxPastedTable source, out int leftOut)
    {
        var placed = new List<(DocxTableText.Cell, DocxPastedCell)>();
        leftOut = 0;
        List<int> edges = from is null ? [] : EdgesOf(rows.Select(row => (row.Row.GridBefore, row.Row.Cells.Select(cell => cell.Column + cell.Span)))),
            sourceEdges = from is null ? [] : EdgesOf(source.Rows.Select(row => (row.Before, EndsOf(row))));
        for (int i = 0; i < rows.Count; i++)
        {
            DocxPastedRow pasted = source.Rows[i % source.Rows.Length];
            if (pasted.Cells.Length == 0) continue;
            int next = 0;
            if (from is null)
            {
                foreach (DocxTableText.Cell cell in rows[i].Cells) placed.Add((cell, pasted.Cells[next++ % pasted.Cells.Length]));
                continue;
            }
            int start = edges.IndexOf(from.Column) + Math.Max(0, sourceEdges.IndexOf(pasted.Before) - sourceEdges.IndexOf(source.Rows[0].Before));
            foreach (DocxTableText.Cell cell in rows[i].Cells)
                if (next < pasted.Cells.Length && edges.IndexOf(cell.Column + cell.Span) > start) placed.Add((cell, pasted.Cells[next++]));
            leftOut += pasted.Cells.Skip(next).Count(cell => !cell.IsCovered);
        }
        placed.RemoveAll(place => !place.Item1.IsDrawn);
        return placed;
    }

    private static IEnumerable<int> EndsOf(DocxPastedRow row)
    {
        int at = row.Before;
        foreach (DocxPastedCell cell in row.Cells) yield return at += cell.Span;
    }

    /// <summary>The columns at which a cell of these rows begins or ends, in order: the edges TableStructure::addBox gathers.</summary>
    private static List<int> EdgesOf(IEnumerable<(int Before, IEnumerable<int> Ends)> rows) => [.. new SortedSet<int>(rows.SelectMany(row => row.Ends.Append(row.Before)).Append(0))];

    /// <summary>Selected cells filled with pasted ones; they are selected after it.</summary>
    public static PastedCells PasteOver(DocxTableText table, SelectedCells cells, bool pointIsStart, DocxPastedTable source, IPastedLook look)
    {
        DocxTableText.Table inner = cells.Range.Table;
        var rows = new List<(DocxTableText.Row, List<DocxTableText.Cell>)>();
        foreach (DocxTableText.Cell cell in cells.Cells)
        {
            if (rows.Count == 0 || !ReferenceEquals(rows[rows.Count - 1].Item1, cell.Row)) rows.Add((cell.Row, []));
            rows[rows.Count - 1].Item2.Add(cell);
        }
        List<(DocxTableText.Cell Cell, DocxPastedCell Source)> placed = Placed(rows, null, source, out _);
        ThrowIfTooMuch(placed.Select(place => place.Source.ParagraphsMade));
        string edited = Filled(table, placed, look);
        (DocxTableText.Cell point, DocxTableText.Cell mark) = pointIsStart ? (cells.First, cells.Last) : (cells.Last, cells.First);
        (int[] places, DocxTableText made) = PlacesInCells(edited, inner.Start, [(inner.Rows.IndexOf(point.Row), point.Column), (inner.Rows.IndexOf(mark.Row), mark.Column)]);
        return new PastedCells(edited, made, places[0], places[1]);
    }

    /// <summary>
    /// The cells from <paramref name="from"/> on, right and down, filled with pasted ones. Rows the table lacks are added like its last one, empty where nothing comes (InsNewTable:
    /// InsertRow behind the last line); <paramref name="table"/> then holds that row, and those a cell of it is merged down from.
    /// </summary>
    public static PastedCells PasteFrom(DocxTableText table, DocxTableText.Cell from, DocxPastedTable source, IPastedLook look)
    {
        DocxTableText.Table inner = from.Row.Table;
        if (inner.HasWrappedRows) throw new DocxEditRefusedException("Rows in a content control are not edited yet.");
        int row = inner.Rows.IndexOf(from.Row), missing = row + source.Rows.Length - inner.Rows.Count, column = from.Column, start = inner.Start;
        if (missing > 0)
        {
            (int before, int after) = (inner.RowsBefore, inner.RowsAfter);
            table = DocxTableText.Read(InsertRows(table, inner, inner.Rows.Count - 1, above: false, missing).Xml);
            inner = table.Root.Start == start ? table.Root : table.Tables.Find(nested => nested.Start == start)!;
            (inner.RowsBefore, inner.RowsAfter) = (before, after);
            from = CellAt(inner, row, column)!;
        }
        var rows = inner.Rows.Skip(row).Take(source.Rows.Length).Select(held => (held, held.IsDeleted ? [] : held.Cells.FindAll(cell => !cell.IsDeleted))).ToList();
        string edited = Filled(table, Placed(rows, from, source, out int leftOut), look);
        (int[] places, DocxTableText made) = PlacesInCells(edited, start, [(row, column)]);
        return new PastedCells(edited, made, places[0], LeftOut: leftOut);
    }

    /// <summary>The pasted table put into the cell at a place of its text; the caret after it.</summary>
    public static PastedCells PasteInto(DocxTableText table, int offset, DocxPastedTable source, IPastedLook look, int? places = null)
    {
        source = source.AsNew();
        DocxTableText.Cell cell = table.Paragraphs[table.ParagraphAt(offset)].Cell;
        (string edited, int caret, DocxTableText made) = InsertNested(table, offset, (width, held, _) => look.InnerTable(width, WithoutContent(held), source, table, cell), places, isCaretAfter: true);
        return new PastedCells(edited, made, caret, AsNew: source);
    }

    /// <summary>Whether a table stands right before the paragraph in its cell.</summary>
    public static bool FollowsTable(DocxTableText table, DocxTableText.Paragraph paragraph) => table.Tables.Exists(one => ReferenceEquals(one.Parent, paragraph.Cell) && one.End <= paragraph.Start
        && OnlyEmptyMarkup(table.Xml.Substring(one.End, paragraph.Start - one.End)));

    /// <summary>The length of the text of a cell that holds these blocks (<see cref="DocxTableText.Text"/>).</summary>
    public static int TextLengthOf(string prefix, IEnumerable<string> blocks) =>
        DocxTableText.Read($"<{prefix}tbl><{prefix}tblPr/><{prefix}tblGrid/><{prefix}tr><{prefix}tc>{string.Concat(blocks)}</{prefix}tc></{prefix}tr></{prefix}tbl>").Text.Length;

    /// <summary>Each cell's content replaced by its pasted one's: the cell keeps its own properties, so its width, shading and merging (tblcpy.cxx lcl_CpyBox copies the nodes in the box).</summary>
    private static string Filled(DocxTableText table, List<(DocxTableText.Cell Cell, DocxPastedCell Source)> placed, IPastedLook look)
    {
        // every cell is taken apart before one is filled: a cell that refuses leaves no list or style of the others behind
        List<CellContent> apart = placed.ConvertAll(place => TakenApart(ContentOf(table, place.Cell), table.Prefix, keepsTable: false));
        var replacements = new List<(int start, int end, string xml)>();
        for (int i = 0; i < placed.Count; i++)
        {
            (DocxTableText.Cell cell, DocxPastedCell source) = placed[i];
            string held = ContentOf(table, cell), paragraph = apart[i].Paragraph;
            // the page break the table starts with is the table's (WithPageBreakOf): it stays with what now stands first in it, also when it was on a table the cell begins with
            string? first = IsFirstCell(cell) ? table.XmlOf(table.Paragraphs[cell.Row.Table.FirstParagraph]) : null;
            bool startsPage = first is not null && HasPageBreak(first);
            string filled = PastedContent(table, cell, startsPage ? DocxParagraphPropertyXml.SetChild(paragraph, "pageBreakBefore", null) : paragraph, apart[i].Stays, source, InnerWidthOf(cell), look);
            if (startsPage) filled = WithPageBreakOf(first!, filled).Table;
            int start = cell.PropertiesStart < 0 ? cell.OpenEnd : cell.PropertiesEnd;
            if (held != filled) replacements.Add((start, start + held.Length, filled));
        }
        return Splice(table.Xml, replacements);
    }

    /// <summary>A cell's content as pasted: its paragraphs like <paramref name="paragraph"/> but for the look they bring, its tables; it ends with a paragraph (CT_Tc), as one stands between two tables.</summary>
    public static string PastedContent(DocxTableText? table, DocxTableText.Cell? cell, string paragraph, IReadOnlyList<string> stays, DocxPastedCell source, int width, IPastedLook look)
    {
        var content = new StringBuilder();
        bool isRepeated = false;
        void Put(DocxPastedParagraph[] paragraphs)
        {
            // (an empty paragraph that parts two tables is no item of a list)
            string gaps = "", place = isRepeated && paragraphs.Length == 1 && paragraphs[0].Runs.Length == 0 ? DocxParagraphPropertyXml.SetChild(paragraph, "numPr", null) : paragraph;
            List<string> made = DocxParagraphEditor.ReplaceRange([place], stays, ref gaps, 0, 0, [.. paragraphs.Select(one => one.Text)], runsIn: true, runsOut: true, afterEnd: null);
            look.Format(table, cell, made, paragraphs);
            foreach (string one in made) content.Append(one);
            stays = [];
            // (what the paragraph has once - its id, a page break before - is with the first)
            if (!isRepeated) paragraph = DocxParagraphPropertyXml.SetChild(EmptyParagraphLike(paragraph), "pageBreakBefore", null);
            isRepeated = true;
        }
        DocxPastedBlock[] blocks = source.IsCovered ? [] : source.Content;
        bool needsParagraph = false;
        for (int i = 0; i < blocks.Length;)
        {
            if (blocks[i].Table is { } inner)
            {
                if (needsParagraph) Put([new DocxPastedParagraph([])]);
                content.Append(look.InnerTable(width, paragraph, inner, table, cell));
                needsParagraph = true;
                i++;
                continue;
            }
            int end = i;
            while (end < blocks.Length && blocks[end].Table is null) end++;
            DocxPastedParagraph[] paragraphs = [.. blocks.Skip(i).Take(end - i).Select(block => block.Paragraph!)];
            Put(paragraphs);
            // (a style the paste added has its id on the paragraph now, for the journal)
            for (int at = 0; at < paragraphs.Length; at++) blocks[i + at] = blocks[i + at] with { Paragraph = paragraphs[at] };
            needsParagraph = false;
            i = end;
        }
        if (needsParagraph || content.Length == 0) Put([new DocxPastedParagraph([])]);
        return content.ToString();
    }
}
