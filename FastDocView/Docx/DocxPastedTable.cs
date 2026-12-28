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

/// <summary>
/// What a clipboard holds that has a table in it, pasted over a range (as <see cref="DocxParagraphReplaceRangeFormatted"/> does paragraphs): its paragraphs and tables in order. The first
/// paragraph's text joins what stands before it, the last one's what comes after; a table is a table, after or before what stands beside the place
/// (<see cref="DocxPastedBlocks.At"/>; NOTES.md, "Selecting table cells"). In a cell it stands in the cell. Where the clipboard begins with a table and the place is in one, its cells
/// go in instead: <see cref="DocxPasteTable"/>.
/// </summary>
public sealed record DocxPasteBlocks(int Offset, int EndBlock, int EndOffset, DocxPastedBlock[] Blocks) : DocxParagraphEdit;

/// <summary>A copied table, or copied cells of one.</summary>
public sealed record DocxPastedTable(DocxPastedRow[] Rows)
{
    /// <summary>Tables in cells of one another that are read (a copy is another program's word).</summary>
    internal const int MaxDepth = 32;

    /// <summary>Its w:tblPr as <see cref="DocxPastedProperties"/> has it, the style by its name; null: it brings no look, and gets a new table's.</summary>
    public string? Properties { get; init; }
    /// <summary>The widths of its columns in twips; null or not one for each: they share the width there is.</summary>
    public int[]? Widths { get; init; }
    /// <summary>The w:style elements of its style and of those it is based on, the last one first, for a document that lacks them. Once in a paste.</summary>
    public string[]? Styles { get; init; }

    /// <summary>The columns of its own grid: the widest row's.</summary>
    public int Columns => Rows.Length == 0 ? 0 : Rows.Max(row => row.Before + row.Cells.Sum(cell => cell.Span));

    /// <summary>A copy of its own, for what a paste writes on its paragraphs. Throws for one that is no table.</summary>
    /// <param name="isPlain">Without styles and lists, which a header or footer does not take.</param>
    internal DocxPastedTable Checked(bool isPlain, int depth = 0)
    {
        if (Array.TrueForAll(Rows, row => row.Cells.Length == 0)) throw new ArgumentException("A pasted table without cells.");
        return this with { Styles = Styles?.ToArray(), Rows = [.. Rows.Select(row => row.Before < 0 ? throw new ArgumentException($"A row {row.Before} columns in.") : row with
        {
            Cells = [.. row.Cells.Select(cell => cell.Span < 1 ? throw new ArgumentException($"A cell over {cell.Span} columns.") : cell with
            {
                Content = [.. cell.Content.SelectMany(block => block.Table is not { } inner ? [block]
                    // (past that depth the text alone goes in)
                    : depth < MaxDepth ? [new DocxPastedBlock(null, inner.Checked(isPlain, depth + 1) is var held && depth > 0 ? held.AsNew() : held)] : inner.Paragraphs().Select(paragraph => new DocxPastedBlock(paragraph)))
                    .Select(block => block.Table is not null ? block
                    : block.Paragraph is { } paragraph ? new DocxPastedBlock(isPlain ? new DocxPastedParagraph(paragraph.Runs) : paragraph) : throw new ArgumentException("A pasted block that is nothing."))],
            })],
        })] };
    }

    /// <summary>
    /// The table as it is put where none is: with the columns a table of Word's may have. What a row has past them goes into its last cell, the first paragraph of each cell joined to what is
    /// there, one mark for the two, the later one's (Word 16.0.17932, run: scripts/word-paste-review-probe2.ps1). LibreOffice has no such limit; a file with more is none Word opens (not run).
    /// </summary>
    internal DocxPastedTable AsNew()
    {
        const int most = DocxInsertTable.MaxColumns;
        if (Columns <= most) return this;
        return this with { Widths = Widths?.Length == Columns ? [.. Widths.Take(most)] : null, Rows = [.. Rows.Select(row =>
        {
            int column = Math.Min(row.Before, most - 1);
            var cells = new List<DocxPastedCell>();
            var past = new List<DocxPastedCell>();
            foreach (DocxPastedCell cell in row.Cells)
            {
                if (column >= most) { if (!cell.IsCovered && cell.Content.Length > 0) past.Add(cell); continue; }
                cells.Add(cell.Span > most - column ? cell with { Span = most - column } : cell);
                column += cells[cells.Count - 1].Span;
            }
            if (past.Count > 0)
            {
                DocxPastedCell last = cells[cells.Count - 1];
                cells[cells.Count - 1] = last with { IsCovered = false, Content = Joined([.. last.IsCovered ? [] : last.Content, null, .. past.SelectMany(cell => cell.Content.Append(null))]) };
            }
            return row with { Before = Math.Min(row.Before, most - 1), Cells = [.. cells] };
        })] };
    }

    /// <summary>The blocks of cells put into one; null: a cell ends.</summary>
    private static DocxPastedBlock[] Joined(IReadOnlyList<DocxPastedBlock?> blocks)
    {
        var joined = new List<DocxPastedBlock>();
        var runs = new List<DocxPastedRun>();
        DocxPastedParagraph? open = null;      // the last paragraph, whose runs these are
        bool isNewCell = false;
        void Close()
        {
            if (open is not null) joined.Add(new DocxPastedBlock(open with { Runs = [.. runs] }));
            open = null;
            runs.Clear();
        }
        foreach (DocxPastedBlock? block in blocks)
        {
            if (block is null) { isNewCell = true; continue; }
            if (block.Paragraph is not { } paragraph) { Close(); joined.Add(block); }
            else
            {
                if (!isNewCell) Close();
                if (open is null || paragraph.Runs.Length > 0) open = paragraph;
                runs.AddRange(paragraph.Runs);
            }
            isNewCell = false;
        }
        Close();
        return [.. joined];
    }

    /// <summary>Its paragraphs, those of tables in it too.</summary>
    internal IEnumerable<DocxPastedParagraph> Paragraphs() => Rows.SelectMany(row => row.Cells).SelectMany(cell => cell.Content)
        .SelectMany(block => block.Table is { } inner ? inner.Paragraphs() : [block.Paragraph!]);

    /// <summary>How many paragraphs it is in a document.</summary>
    internal int ParagraphsMade => Rows.Sum(row => row.Cells.Sum(cell => cell.ParagraphsMade));
}

/// <param name="Before">Columns left out before its first cell (cells copied from a table with edges not above one another).</param>
public sealed record DocxPastedRow(DocxPastedCell[] Cells, int Before = 0)
{
    /// <summary>Its w:trPr (<see cref="DocxPastedTable.Properties"/>).</summary>
    public string? Properties { get; init; }
}

/// <param name="Span">The columns of the copied table it is over.</param>
/// <param name="IsCovered">The cell above goes down over it: it holds its place among the others and has nothing in it.</param>
public sealed record DocxPastedCell(DocxPastedBlock[] Content, int Span = 1, bool IsCovered = false)
{
    /// <summary>How many paragraphs a cell with its content has: one stands after each table that no paragraph follows, and in a cell of nothing (<see cref="DocxTableEditor.PastedContent"/>).</summary>
    internal int ParagraphsMade => IsCovered || Content.Length == 0 ? 1
        : Content.Select((block, i) => block.Table is { } inner ? inner.ParagraphsMade + (i + 1 < Content.Length && Content[i + 1].Table is null ? 0 : 1) : 1).Sum();

    /// <summary>Its w:tcPr (<see cref="DocxPastedTable.Properties"/>).</summary>
    public string? Properties { get; init; }
}

/// <summary>A paragraph of a pasted cell, or a table in it.</summary>
public sealed record DocxPastedBlock(DocxPastedParagraph? Paragraph, DocxPastedTable? Table = null);

/// <summary>Pasted blocks as the paragraphs a range becomes (<see cref="DocxParagraphEditor.ReplaceRange"/>) and the tables between them.</summary>
/// <param name="Paragraphs">At least one: the first one's text joins what is before the place, the last one's what is after it.</param>
/// <param name="Tables">Each table, and which of the paragraphs it stands after; -1: before the first.</param>
/// <param name="From">For each of the paragraphs which block it is; -1: an empty one that parts a table from what is beside it.</param>
/// <param name="EndsWithTable">Nothing of the place stays after the last table: what comes next in the document is after it.</param>
internal sealed record DocxPastedBlocks(DocxPastedParagraph[] Paragraphs, int[] From, List<(int After, DocxPastedTable Table)> Tables, bool EndsWithTable)
{
    public string[] Lines => [.. Paragraphs.Select(paragraph => paragraph.Text)];

    /// <summary>
    /// As LibreOffice puts them (DocumentContentOperationsManager.cxx CopyImplImpl; run): a table at a paragraph's start stands before it, in its middle between its halves, and a copy
    /// that begins and ends with a table put at a paragraph's end stands after it, no empty paragraph left (Word leaves one). Two tables have a paragraph between them.
    /// </summary>
    /// <param name="isAtStart">Nothing stands before the place in its paragraph.</param>
    /// <param name="mayEndWithTable">Nothing stands after it there, and a paragraph comes next.</param>
    public static DocxPastedBlocks At(IReadOnlyList<DocxPastedBlock> blocks, bool isAtStart, bool mayEndWithTable)
    {
        var paragraphs = new List<DocxPastedParagraph>();
        var tables = new List<(int After, DocxPastedTable Table)>();
        var from = new List<int>();
        void Add(DocxPastedParagraph paragraph, int block) { paragraphs.Add(paragraph); from.Add(block); }
        void Empty() => Add(new DocxPastedParagraph([]), -1);
        bool startsWithTable = blocks[0].Table is not null;
        if (startsWithTable && !isAtStart) Empty();
        for (int i = 0; i < blocks.Count; i++)
        {
            if (blocks[i].Paragraph is { } paragraph) { Add(paragraph, i); continue; }
            if (i > 0 && blocks[i - 1].Table is not null) Empty();
            tables.Add((paragraphs.Count - 1, blocks[i].Table!));
        }
        bool endsWithTable = blocks[blocks.Count - 1].Table is not null && startsWithTable && !isAtStart && mayEndWithTable;
        if (blocks[blocks.Count - 1].Table is not null && !endsWithTable) Empty();
        return new DocxPastedBlocks([.. paragraphs], [.. from], tables, endsWithTable);
    }
}
