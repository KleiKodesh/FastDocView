using System.Globalization;
using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// A table block (<c>w:tbl</c>) as the editor addresses it: its drawn paragraphs in document order, their texts one after
/// another with one character between two - <see cref="ParagraphMark"/> inside a cell, <see cref="CellMark"/> from one cell to
/// the next (Word keeps a table in its text the same way, a cell ending in U+0007; here the mark stands only between cells). A
/// place in a table is an offset into that text, so typing, selections, formatting and undo name places as in a paragraph.
/// The paragraphs are the ones the renderer draws (DocxBlockHtmlRenderer.RenderTable / RenderBlocks: w:tbl / w:tr / w:tc and the
/// w:p, nested w:tbl and w:sdt content of a cell; no deleted rows or cells, no cells merged into the one above). Read by tags
/// with a stack of its own (tables nest without bound). Positions are in the block's XML, whose bytes outside an edit stay.
/// </summary>
internal sealed class DocxTableText
{
    public const char ParagraphMark = '\r', CellMark = '\x07';

    internal sealed class Table
    {
        public int Start, End;
        public int PropertiesStart = -1, PropertiesEnd = -1, GridStart = -1, GridEnd = -1;
        public Cell? Parent;
        public bool IsDrawn = true;
        /// <summary>Rows, or cells of a row, inside a content control or other wrapper: not drawn, not counted in <see cref="Rows"/>.</summary>
        public bool HasWrappedRows;
        public readonly List<Row> Rows = [];
        public readonly List<int> Grid = [];
        /// <summary>The drawn paragraphs of this table, nested tables' included: [FirstParagraph, LastParagraph] of <see cref="Paragraphs"/>; empty when last &lt; first.</summary>
        public int FirstParagraph, LastParagraph = -1;
    }

    internal sealed class Row(Table table)
    {
        public readonly Table Table = table;
        public int Start, End, OpenEnd, GridBefore, GridAfter;
        public int PropertiesStart = -1, PropertiesEnd = -1;
        public bool IsDeleted;
        public readonly List<Cell> Cells = [];
    }

    internal sealed class Cell(Row row)
    {
        public readonly Row Row = row;
        public int Start, End, OpenEnd, Column, Span = 1, WidthTwips;
        public int PropertiesStart = -1, PropertiesEnd = -1;
        /// <summary>"" (not merged), "restart" or "continue" (w:vMerge; no value = continue).</summary>
        public string VerticalMerge = "";
        /// <summary>w:hMerge (17.4.22), the older way to merge across, as <see cref="VerticalMerge"/>. Such cells are drawn, and taken as text, one by one.</summary>
        public string HorizontalMerge = "";
        public bool IsDeleted;
        public bool IsDrawn => Row.Table.IsDrawn && !Row.IsDeleted && !IsDeleted && VerticalMerge != "continue";
    }

    /// <param name="IsJoinedToPrevious">The paragraph before it in the same cell is its neighbour (nothing but markup without content between).</param>
    internal sealed class Paragraph(Cell cell, int start, int end, bool isJoinedToPrevious)
    {
        public readonly Cell Cell = cell;
        public readonly int Start = start, End = end;
        public readonly bool IsJoinedToPrevious = isJoinedToPrevious;
        public int TextStart, TextLength;
        public int TextEnd => TextStart + TextLength;
        public string Text = "";
    }

    public readonly string Xml;
    public readonly string Prefix;
    public readonly Table Root;
    public readonly List<Paragraph> Paragraphs = [];
    private string? _text;

    private readonly bool _keepsCodes;

    private DocxTableText(string xml, string prefix, Table root, bool keepsCodes) { Xml = xml; Prefix = prefix; Root = root; _keepsCodes = keepsCodes; }

    /// <summary>The block's text (see the class); each paragraph's as <see cref="DocxParagraphEditor.Text"/>.</summary>
    public string Text => _text ??= MakeText();
    public string XmlOf(Paragraph paragraph) => Xml.Substring(paragraph.Start, paragraph.End - paragraph.Start);

    private string MakeText()
    {
        var text = new StringBuilder();
        for (int i = 0; i < Paragraphs.Count; i++)
        {
            Paragraph paragraph = Paragraphs[i];
            if (i > 0) text.Append(ReferenceEquals(paragraph.Cell, Paragraphs[i - 1].Cell) ? ParagraphMark : CellMark);
            paragraph.TextStart = text.Length;
            paragraph.Text = DocxParagraphEditor.Text(XmlOf(paragraph), _keepsCodes);
            paragraph.TextLength = paragraph.Text.Length;
            text.Append(paragraph.Text);
        }
        return text.ToString();
    }

    /// <summary>The paragraph holding <paramref name="offset"/> of <see cref="Text"/> (a place before a mark is the paragraph's end).</summary>
    public int ParagraphAt(int offset)
    {
        int length = Text.Length;
        if (Paragraphs.Count == 0) throw new DocxEditRefusedException("The table has no text to edit.");
        if (offset < 0 || offset > length) throw new DocxPlaceOutsideParagraphException(nameof(offset), $"Offset {offset} is outside the table's {length} characters.");
        int low = 0, high = Paragraphs.Count - 1;
        while (low < high)
        {
            int middle = (low + high + 1) / 2;
            if (Paragraphs[middle].TextStart <= offset) low = middle; else high = middle - 1;
        }
        return low;
    }

    private enum Element : byte { Table, TableProperties, Grid, Row, RowProperties, Cell, CellProperties, Blocks, ContentControl }

    private sealed class Frame(Element kind, string name)
    {
        public readonly Element Kind = kind;
        public readonly string Name = name;
        public Table? Table;
        public Row? Row;
        public Cell? Cell;
        /// <summary>For a frame holding blocks: the last drawn paragraph, when only markup without content followed it.</summary>
        public bool PreviousIsParagraph, HasContent;
    }

    /// <summary>Markup that draws nothing and may stand between two paragraphs (bookmarks, comment ranges, proofing marks, permissions, move ranges).</summary>
    internal static bool IsEmptyMarkup(string localName) =>
        localName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "proofErr" or "permStart" or "permEnd"
            or "moveFromRangeStart" or "moveFromRangeEnd" or "moveToRangeStart" or "moveToRangeEnd" or "customXmlInsRangeStart" or "customXmlInsRangeEnd"
            or "customXmlDelRangeStart" or "customXmlDelRangeEnd" or "customXmlMoveFromRangeStart" or "customXmlMoveFromRangeEnd"
            or "customXmlMoveToRangeStart" or "customXmlMoveToRangeEnd";

    /// <summary>The table block read. <see cref="DocxEditRefusedException"/>: not a w:tbl, or text the editor does not model as the page draws it (a drop cap, a tracked paragraph mark). <paramref name="keepsCodes"/>: as <see cref="DocxParagraphEditor.Text"/>'s.</summary>
    public static DocxTableText Read(string xml, bool keepsCodes = false) => Read(xml, keepsCodes, int.MaxValue);

    /// <summary>
    /// The XML of the table's drawn paragraph <paramref name="paragraph"/> (its number in <see cref="Paragraphs"/>; past them, the last): the table is
    /// read only as far as that paragraph, and no paragraph's text is made.
    /// </summary>
    public static string ParagraphXml(string xml, int paragraph)
    {
        DocxTableText table = Read(xml, false, paragraph);
        if (table.Paragraphs.Count == 0) throw new DocxEditRefusedException("The table has no text to edit.");
        return table.XmlOf(table.Paragraphs[Math.Min(Math.Max(paragraph, 0), table.Paragraphs.Count - 1)]);
    }

    /// <param name="lastParagraph">Stops once this paragraph is read: what comes after it in the table is then missing.</param>
    private static DocxTableText Read(string xml, bool keepsCodes, int lastParagraph)
    {
        var reader = new DocxEditXmlTagReader(xml);
        List<DocxEditXmlTag> tags = reader.Tags;
        if (!reader.Has(0) || tags[0].LocalName != "tbl" || tags[0].Kind == DocxEditXmlTagKind.Close) throw new DocxEditRefusedException("The block is not a table.");
        string prefix = tags[0].Prefix;
        var root = new Table { Start = tags[0].Start };
        var model = new DocxTableText(xml, prefix, root, keepsCodes);
        var stack = new Stack<Frame>();
        stack.Push(new Frame(Element.Table, tags[0].Name) { Table = root });
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) { root.End = tags[0].End; return model; }
        for (int i = 1; stack.Count > 0 && reader.Has(i); i++)
        {
            DocxEditXmlTag tag = tags[i];
            Frame top = stack.Peek();
            if (tag.Kind == DocxEditXmlTagKind.Close)
            {
                Close(model, stack.Pop(), tag);
                continue;
            }
            bool isEmpty = tag.Kind == DocxEditXmlTagKind.Empty;
            string name = tag.Prefix == prefix ? tag.LocalName : "";
            Frame? child = null;
            switch (top.Kind)
            {
                case Element.Table:
                    Table table = top.Table!;
                    if (name == "tblPr") { table.PropertiesStart = tag.Start; child = new Frame(Element.TableProperties, tag.Name) { Table = table }; }
                    else if (name == "tblGrid") { table.GridStart = tag.Start; child = new Frame(Element.Grid, tag.Name) { Table = table }; }
                    else if (name == "tr")
                    {
                        var row = new Row(table) { Start = tag.Start, OpenEnd = tag.End };
                        table.Rows.Add(row);
                        child = new Frame(Element.Row, tag.Name) { Table = table, Row = row };
                    }
                    else if (!IsEmptyMarkup(name)) table.HasWrappedRows = true;
                    break;
                case Element.Grid:
                    if (name == "gridCol") top.Table!.Grid.Add(NumberOf(xml, tag, "w") ?? 0);
                    break;
                case Element.Row:
                    Row inRow = top.Row!;
                    if (name == "trPr") { inRow.PropertiesStart = tag.Start; child = new Frame(Element.RowProperties, tag.Name) { Row = inRow }; }
                    else if (name == "tc")
                    {
                        Cell? last = inRow.Cells.Count > 0 ? inRow.Cells[inRow.Cells.Count - 1] : null;
                        var cell = new Cell(inRow) { Start = tag.Start, OpenEnd = tag.End, Column = last is null ? inRow.GridBefore : last.Column + last.Span };
                        inRow.Cells.Add(cell);
                        child = new Frame(Element.Cell, tag.Name) { Table = top.Table, Cell = cell };
                    }
                    else if (name != "tblPrEx" && !IsEmptyMarkup(name)) top.Table!.HasWrappedRows = true;
                    break;
                case Element.RowProperties:
                    if (name == "gridBefore") top.Row!.GridBefore = Math.Max(0, NumberOf(xml, tag, "val") ?? 0);
                    else if (name == "gridAfter") top.Row!.GridAfter = Math.Max(0, NumberOf(xml, tag, "val") ?? 0);
                    else if (name == "del") top.Row!.IsDeleted = true;
                    break;
                case Element.CellProperties:
                    Cell owner = top.Cell!;
                    if (name == "gridSpan") owner.Span = Math.Max(1, NumberOf(xml, tag, "val") ?? 1);
                    else if (name == "vMerge") owner.VerticalMerge = ValueOf(xml, tag, "val") ?? "continue";
                    else if (name == "hMerge") owner.HorizontalMerge = ValueOf(xml, tag, "val") ?? "continue";
                    else if (name == "cellDel") owner.IsDeleted = true;
                    else if (name == "tcW" && ValueOf(xml, tag, "type") is null or "dxa") owner.WidthTwips = NumberOf(xml, tag, "w") ?? 0;
                    break;
                case Element.Cell:
                case Element.Blocks:
                    Cell holder = top.Cell!;
                    if (name == "tcPr" && top.Kind == Element.Cell) { holder.PropertiesStart = tag.Start; child = new Frame(Element.CellProperties, tag.Name) { Cell = holder }; break; }
                    if (name == "p")
                    {
                        int close = isEmpty ? i : reader.CloseOf(i);
                        if (holder.IsDrawn)
                        {
                            ThrowIfDrawnWithNext(tags, i, close);
                            model.Paragraphs.Add(new Paragraph(holder, tag.Start, tags[close].End, top.PreviousIsParagraph));
                            if (model.Paragraphs.Count > lastParagraph) return model;
                        }
                        top.PreviousIsParagraph = top.HasContent = true;
                        i = close;
                        continue;
                    }
                    if (name == "tbl")
                    {
                        var nested = new Table { Start = tag.Start, End = tag.End, Parent = holder, IsDrawn = holder.IsDrawn, FirstParagraph = model.Paragraphs.Count };
                        nested.LastParagraph = nested.FirstParagraph - 1;
                        top.PreviousIsParagraph = false;
                        top.HasContent = true;
                        if (holder.IsDrawn) model.Tables.Add(nested);
                        child = new Frame(Element.Table, tag.Name) { Table = nested };
                    }
                    else if (name == "sdt") { top.PreviousIsParagraph = false; top.HasContent = true; child = new Frame(Element.ContentControl, tag.Name) { Cell = holder }; }
                    else if (!IsEmptyMarkup(name)) top.PreviousIsParagraph = false;
                    break;
                case Element.ContentControl:
                    if (name == "sdtContent") child = new Frame(Element.Blocks, tag.Name) { Cell = top.Cell };
                    break;
            }
            if (isEmpty) { if (child is not null) Close(model, child, tag); }
            else if (child is not null) stack.Push(child);
            else i = reader.CloseOf(i);
        }
        return model;
    }

    /// <summary>The drawn tables nested in the block, in document order (the outer one, <see cref="Root"/>, not listed).</summary>
    public readonly List<Table> Tables = [];

    private static void Close(DocxTableText model, Frame frame, DocxEditXmlTag tag)
    {
        switch (frame.Kind)
        {
            case Element.Table: frame.Table!.End = tag.End; frame.Table.LastParagraph = model.Paragraphs.Count - 1; break;
            case Element.TableProperties: frame.Table!.PropertiesEnd = tag.End; break;
            case Element.Grid: frame.Table!.GridEnd = tag.End; break;
            case Element.Row: frame.Row!.End = tag.End; break;
            case Element.RowProperties: frame.Row!.PropertiesEnd = tag.End; break;
            case Element.Cell: frame.Cell!.End = tag.End; break;
            case Element.CellProperties: frame.Cell!.PropertiesEnd = tag.End; break;
        }
    }

    /// <summary>A paragraph the page draws joined to the next one (a tracked deletion of its mark, a drop cap's frame): its text and the page's do not agree.</summary>
    private static void ThrowIfDrawnWithNext(List<DocxEditXmlTag> tags, int open, int close)
    {
        for (int i = open + 1; i < close; i++)
        {
            string name = tags[i].LocalName;
            if (i == open + 1 && name != "pPr") return;         // w:pPr is the paragraph's first child (CT_P)
            if (name == "pPr" && tags[i].Kind != DocxEditXmlTagKind.Open) return;
            if (name == "framePr") throw new DocxEditRefusedException("A table holding framed text is not edited yet.");
            if (name is "del" or "moveFrom") throw new DocxEditRefusedException("A table holding tracked changes of paragraphs is not edited yet.", DocxEditRefusal.TrackedChange);
        }
    }

    internal static string? ValueOf(string xml, DocxEditXmlTag tag, string attribute)
        => DocxParagraphPropertyXml.Attribute(xml.Substring(tag.Start, tag.End - tag.Start), tag.Prefix + attribute);

    private static int? NumberOf(string xml, DocxEditXmlTag tag, string attribute)
        => int.TryParse(ValueOf(xml, tag, attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;
}
