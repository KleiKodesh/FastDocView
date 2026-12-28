namespace FastDocView.Docx;

/// <summary>
/// Cells pasted where a table is, what the clipboard begins with being a table. From a caret in the first paragraph of a cell, or a selection in one cell (deleted first): its cells take the
/// place of those from there on, right and down; rows that are missing are added, columns are not (<see cref="DocxEditOutcome.CellsLeftOut"/>). Over selected cells
/// (<see cref="DocxTableEditor.CellsOf"/>): those alone are filled, the pasted ones again and again or cut. From a caret in a later paragraph of a cell: a table in the cell.
/// LibreOffice, sw/source/core/frmedt/fecopy.cxx <c>SwFEShell::Paste</c>, tblcpy.cxx <c>SwTable::InsNewTable</c> (NOTES.md, "Selecting table cells").
/// One undo step; a selection is there again after it, the pasted cells' too.
/// </summary>
/// <param name="EndBlock">The block of the place, or in a header or footer the paragraph the selection ends in.</param>
public sealed record DocxPasteTable(int Offset, int EndBlock, int EndOffset, DocxPastedTable Table) : DocxParagraphEdit;

/// <summary>A copied table, or copied cells of one.</summary>
public sealed record DocxPastedTable(DocxPastedRow[] Rows)
{
    /// <summary>Tables in cells of one another that are read (a copy is another program's word).</summary>
    internal const int MaxDepth = 32;

    /// <summary>The columns of its own grid: the widest row's.</summary>
    public int Columns => Rows.Length == 0 ? 0 : Rows.Max(row => row.Before + row.Cells.Sum(cell => cell.Span));

    /// <summary>A copy of its own, for what a paste writes on its paragraphs. Throws for one that is no table.</summary>
    /// <param name="isPlain">Without styles and lists, which a header or footer does not take.</param>
    internal DocxPastedTable Checked(bool isPlain, int depth = 0)
    {
        if (depth > MaxDepth) throw new ArgumentException($"Tables in one another past {MaxDepth}.");
        if (Array.TrueForAll(Rows, row => row.Cells.Length == 0)) throw new ArgumentException("A pasted table without cells.");
        if (depth > 0 && Columns > DocxInsertTable.MaxColumns) throw new DocxEditRefusedException($"A table of {Columns} columns is not put into a cell.");
        return new DocxPastedTable([.. Rows.Select(row => row.Before < 0 ? throw new ArgumentException($"A row {row.Before} columns in.") : row with
        {
            Cells = [.. row.Cells.Select(cell => cell.Span < 1 ? throw new ArgumentException($"A cell over {cell.Span} columns.") : cell with
            {
                Content = [.. cell.Content.Select(block => block.Table is { } inner ? new DocxPastedBlock(null, inner.Checked(isPlain, depth + 1))
                    : block.Paragraph is { } paragraph ? new DocxPastedBlock(isPlain ? new DocxPastedParagraph(paragraph.Runs) : paragraph) : throw new ArgumentException("A pasted block that is nothing."))],
            })],
        })]);
    }

    /// <summary>Its paragraphs, those of tables in it too.</summary>
    internal IEnumerable<DocxPastedParagraph> Paragraphs() => Rows.SelectMany(row => row.Cells).SelectMany(cell => cell.Content)
        .SelectMany(block => block.Table is { } inner ? inner.Paragraphs() : [block.Paragraph!]);
}

/// <param name="Before">Columns left out before its first cell (cells copied from a table with edges not above one another).</param>
public sealed record DocxPastedRow(DocxPastedCell[] Cells, int Before = 0);

/// <param name="Span">The columns of the copied table it is over.</param>
/// <param name="IsCovered">The cell above goes down over it: it holds its place among the others and has nothing in it.</param>
public sealed record DocxPastedCell(DocxPastedBlock[] Content, int Span = 1, bool IsCovered = false);

/// <summary>A paragraph of a pasted cell, or a table in it.</summary>
public sealed record DocxPastedBlock(DocxPastedParagraph? Paragraph, DocxPastedTable? Table = null);
