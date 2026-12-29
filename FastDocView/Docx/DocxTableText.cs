using System.Globalization;
using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// A table block (<c>w:tbl</c>) as the editor addresses it: its drawn paragraphs in document order, their texts one after
/// another with one character between two - <see cref="ParagraphMark"/> inside a cell, <see cref="CellMark"/> from one cell to
/// the next (Word keeps a table in its text the same way, a cell ending in U+0007; here the mark stands only between cells). A
/// place in a table is an offset into that text, so typing, selections, formatting and undo name places as in a paragraph.
/// The paragraphs are the ones the renderer draws (DocxBlockHtmlRenderer.RenderTable / RenderBlocks: w:tbl / w:tr / w:tc and the
/// w:p, nested w:tbl and w:sdt content of a cell; no deleted rows or cells, no cells merged into the one above; the rows and cells in a content control or custom XML around them are the table's own). Read by tags
/// with a stack of its own (tables nest without bound). A block-level content control (<c>w:sdt</c>) is read the same way: its paragraphs as
/// those of one cell, its tables' cells after them.
/// Positions are in the block's XML, whose bytes outside an edit stay.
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
        /// <summary>Some of its rows, or of a row's cells, stand in a content control or other element around them: the commands on rows and columns refuse it.</summary>
        public bool HasWrappedRows;
        /// <summary>All its rows, those in content controls and custom XML too (LibreOffice draws them as any: run, and reads a control around rows as nothing).</summary>
        public readonly List<Row> Rows = [];
        /// <summary>The content controls and custom XML around several rows, in document order (one around another before it).</summary>
        public readonly List<Wrapper> Wrappers = [];
        /// <summary>While it is read: where the first element around the next row starts; -1: none yet.</summary>
        internal int NextRow = -1;
        /// <summary>How many more rows the table has before and after those read here (an edit reads the rows it is about).</summary>
        public int RowsBefore, RowsAfter;
        public readonly List<int> Grid = [];
        /// <summary>The drawn paragraphs of this table, nested tables' included: [FirstParagraph, LastParagraph] of <see cref="Paragraphs"/>; empty when last &lt; first.</summary>
        public int FirstParagraph, LastParagraph = -1;
    }

    /// <summary>A content control or custom XML around rows: its opening tags (with a control's properties) end at <see cref="ContentStart"/>.</summary>
    internal sealed class Wrapper(int start, string name)
    {
        public readonly int Start = start;
        public readonly string Name = name;
        public int ContentStart = -1, FirstRow, LastRow = -1;
    }

    internal sealed class Row(Table table)
    {
        /// <summary>Where it starts with what opens around it alone or around it and rows after it: <see cref="Start"/>, or an element before that. What closes after it is its own.</summary>
        public int Lead;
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
        /// <summary>While it is read: the last of <see cref="Paragraphs"/>, when only markup and the ends of content controls followed it here; -1: none.</summary>
        internal int LastRead = -1;
        public bool IsDrawn => Row.Table.IsDrawn && !Row.IsDeleted && !IsDeleted && VerticalMerge != "continue";
    }

    /// <summary>A content control of whole blocks, in a cell or in another control (<see cref="Parent"/>), or the block itself.</summary>
    internal sealed class Control(Control? parent, int start, int firstParagraph)
    {
        public readonly Control? Parent = parent;
        public readonly int Start = start, FirstParagraph = firstParagraph;
        public int End, LastParagraph = -1;
        /// <summary>It holds more than paragraphs: they are not one paragraph, whatever becomes of them.</summary>
        public bool HasOthers;
        /// <summary>Its text stays as it is (<see cref="KeepsItsText"/>).</summary>
        public bool IsLocked;
    }

    /// <param name="IsJoinedToPrevious">The paragraph before it in the same cell is its neighbour (nothing but markup without content between).</param>
    internal sealed class Paragraph(DocxTableText table, Cell cell, int start, int end, bool isJoinedToPrevious)
    {
        public readonly Cell Cell = cell;
        public readonly int Start = start, End = end;
        public readonly bool IsJoinedToPrevious = isJoinedToPrevious;
        /// <summary>In a content control whose text a replace leaves as it is (<see cref="KeepsItsText"/>).</summary>
        public bool IsLocked;
        /// <summary>The one before it is the paragraph it would be joined to: nothing between them but markup, and the ends of content controls (<see cref="DocxFindEdges"/>).</summary>
        public bool IsNextToPrevious;
        /// <summary>The innermost content control around it in its cell.</summary>
        public Control? Control;
        private int _textStart = -1;
        private string _text = "";
        /// <summary>Where its text starts in the block's (<see cref="DocxTableText.Text"/>, read when first asked).</summary>
        public int TextStart { get { ReadText(); return _textStart; } }
        public int TextLength => Text.Length;
        public int TextEnd => TextStart + TextLength;
        public string Text { get { ReadText(); return _text; } }
        private void ReadText() { if (_textStart < 0) _ = table.Text; }
        internal void Holds(int textStart, string text) => (_textStart, _text) = (textStart, text);
    }

    /// <summary>What this thread read as tables: an edit's cost, for the tests.</summary>
    [ThreadStatic] internal static long CharactersReadForTest;

    public readonly string Xml;
    public readonly string Prefix;
    public readonly Table Root;
    public readonly List<Paragraph> Paragraphs = [];
    private string? _text;

    private readonly bool _keepsCodes;

    private DocxTableText(string xml, string prefix, Table root, bool keepsCodes) { Xml = xml; Prefix = prefix; Root = root; _keepsCodes = keepsCodes; }

    /// <summary>The block's text (see the class); each paragraph's as <see cref="DocxParagraphEditor.Text"/>.</summary>
    public string Text => _text ??= MakeText();
    /// <summary>What stands at the block's ends: a content control's first and last paragraphs are neighbours of those around it (LibreOffice makes the control one in the text of each of its paragraphs,
    /// sw/source/writerfilter/dmapper/DomainMapper.cxx lcl_utext, createPlainTextControl at each paragraph's end); a table's cells are not.</summary>
    public DocxFindEdges Edges => DocxFindEdges.Marks | (Paragraphs.Count == 0 || !IsControl ? 0
        : (IsOwn(Paragraphs[0]) && Tables.TrueForAll(table => table.Start > Paragraphs[0].Start) ? DocxFindEdges.Start : 0)
          | (Paragraphs[Paragraphs.Count - 1] is var last && IsOwn(last) && Tables.TrueForAll(table => table.Start < last.Start) ? DocxFindEdges.End : 0));
    /// <summary>In the content control, header or footer that is the block, not in a cell.</summary>
    public bool IsOwn(Paragraph paragraph) => ReferenceEquals(paragraph.Cell.Row.Table, Root);
    /// <summary>The root is a content control of the body.</summary>
    public bool IsControl { get; private set; }
    /// <summary>The root is a header or footer: its blocks stand beside one another as the body's do.</summary>
    public bool IsStory { get; private set; }
    /// <summary>Of a header or footer: its content controls of whole blocks not in a cell, those in others too, in document order.</summary>
    public readonly List<Control> Controls = [];
    /// <summary>Of a header or footer: the elements outside its cells that are no paragraph, table, content control or empty markup.</summary>
    public readonly List<(int Start, int End)> Unknown = [];
    public string XmlOf(Paragraph paragraph) => Xml.Substring(paragraph.Start, paragraph.End - paragraph.Start);

    /// <summary>The length of one paragraph's text, the others' not read.</summary>
    public int LengthOf(Paragraph paragraph) => _text is null ? DocxParagraphEditor.Text(XmlOf(paragraph), _keepsCodes).Length : paragraph.TextLength;

    private string MakeText()
    {
        var text = new StringBuilder();
        for (int i = 0; i < Paragraphs.Count; i++)
        {
            Paragraph paragraph = Paragraphs[i];
            if (i > 0) text.Append(ReferenceEquals(paragraph.Cell, Paragraphs[i - 1].Cell) ? ParagraphMark : CellMark);
            string own = DocxParagraphEditor.Text(XmlOf(paragraph), _keepsCodes);
            paragraph.Holds(text.Length, own);
            text.Append(own);
        }
        return text.ToString();
    }

    /// <summary>The first drawn paragraph after a place of the XML (their number when there is none).</summary>
    public int FirstParagraphAfter(int at)
    {
        int low = 0, high = Paragraphs.Count;
        while (low < high)
        {
            int middle = (low + high) / 2;
            if (Paragraphs[middle].Start > at) high = middle; else low = middle + 1;
        }
        return low;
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

    private enum Element : byte { Table, TableProperties, Grid, Rows, RowsControl, Row, Cells, CellsControl, RowProperties, Cell, CellProperties, Blocks, ContentControl }

    private sealed class Frame(Element kind, string name)
    {
        public readonly Element Kind = kind;
        public readonly string Name = name;
        public Table? Table;
        public Row? Row;
        public Cell? Cell;
        /// <summary>For a frame holding blocks: the last drawn paragraph, when only markup without content followed it.</summary>
        public bool PreviousIsParagraph, HasContent;
        /// <summary>In, or itself, a content control that <see cref="KeepsItsText"/>.</summary>
        public bool IsLocked;
        public Control? Control;
        public Wrapper? Wrapper;
    }

    /// <summary>Markup that draws nothing and may stand between two paragraphs (bookmarks, comment ranges, proofing marks, permissions, move ranges).</summary>
    internal static bool IsEmptyMarkup(string localName) =>
        localName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "proofErr" or "permStart" or "permEnd"
            or "moveFromRangeStart" or "moveFromRangeEnd" or "moveToRangeStart" or "moveToRangeEnd" or "customXmlInsRangeStart" or "customXmlInsRangeEnd"
            or "customXmlDelRangeStart" or "customXmlDelRangeEnd" or "customXmlMoveFromRangeStart" or "customXmlMoveFromRangeEnd"
            or "customXmlMoveToRangeStart" or "customXmlMoveToRangeEnd";

    /// <summary>
    /// A content control (its <c>w:sdtPr</c>, <paramref name="open"/>) whose text is not the user's to change in the document: its content locked
    /// (ECMA-376 Part 1 17.5.2.23 w:lock, 17.18.50 contentLocked / sdtContentLocked), its text taken from a custom XML part, which Word reads
    /// again when it opens the file (17.5.2.6 w:dataBinding), a prompt and no text yet (17.5.2.39 w:showingPlcHdr), or picked, not typed (a list, a check box).
    /// </summary>
    private static bool KeepsItsText(string xml, List<DocxEditXmlTag> tags, int open)
    {
        if (tags[open].Kind == DocxEditXmlTagKind.Empty) return false;
        for (int i = open + 1, close = DocxEditXmlTags.CloseOf(tags, open); i < close; i++)
        {
            DocxEditXmlTag tag = tags[i];
            if (tag.LocalName is "dataBinding" or "dropDownList" or "checkbox") return true;
            if (tag.LocalName == "lock" && ValueOf(xml, tag, "val") is "contentLocked" or "sdtContentLocked") return true;
            if (tag.LocalName == "showingPlcHdr" && ValueOf(xml, tag, "val") is not ("0" or "false" or "off")) return true;
            if (tag.Kind == DocxEditXmlTagKind.Open) i = DocxEditXmlTags.CloseOf(tags, i);
        }
        return false;
    }

    /// <summary>The table block, block-level content control, or header / footer part (<see cref="IsStory"/>), read. <see cref="DocxEditRefusedException"/>: another block, or text the editor does not model as the page draws it (a drop cap, a tracked paragraph mark). <paramref name="keepsCodes"/>: as <see cref="DocxParagraphEditor.Text"/>'s.</summary>
    /// <param name="takesAnyParagraph">Also a paragraph drawn with the next one: the block is made of the body's own paragraphs, whose texts are read alone.</param>
    public static DocxTableText Read(string xml, bool keepsCodes = false, bool takesAnyParagraph = false)
    {
        CharactersReadForTest += xml.Length;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        if (tags.Count == 0 || tags[0].LocalName is not ("tbl" or "sdt" or "hdr" or "ftr") || tags[0].Kind == DocxEditXmlTagKind.Close) throw new DocxEditRefusedException("The block is not a table.");
        string prefix = tags[0].Prefix;
        var root = new Table { Start = tags[0].Start };
        var model = new DocxTableText(xml, prefix, root, keepsCodes);
        var stack = new Stack<Frame>();
        bool isControl = tags[0].LocalName == "sdt";
        model.IsStory = tags[0].LocalName is "hdr" or "ftr";
        stack.Push(model.IsStory ? new Frame(Element.Blocks, tags[0].Name) { Cell = new Cell(new Row(root)) }
            : isControl ? new Frame(Element.ContentControl, tags[0].Name) { Cell = new Cell(new Row(root)), Control = new Control(null, tags[0].Start, 0) } : new Frame(Element.Table, tags[0].Name) { Table = root });
        model.IsControl = isControl;
        if (isControl || model.IsStory) root.End = xml.Length;
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) { root.End = tags[0].End; return model; }
        for (int i = 1; i < tags.Count && stack.Count > 0; i++)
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
                case Element.Rows:
                    Table table = top.Table!;
                    if (top.Kind == Element.Table && name == "tblPr") { table.PropertiesStart = tag.Start; child = new Frame(Element.TableProperties, tag.Name) { Table = table }; }
                    else if (top.Kind == Element.Table && name == "tblGrid") { table.GridStart = tag.Start; child = new Frame(Element.Grid, tag.Name) { Table = table }; }
                    else if (name == "tr")
                    {
                        var row = new Row(table) { Start = tag.Start, OpenEnd = tag.End };
                        row.Lead = table.NextRow < 0 ? tag.Start : table.NextRow;
                        table.NextRow = -1;
                        table.Rows.Add(row);
                        child = new Frame(Element.Row, tag.Name) { Table = table, Row = row };
                    }
                    else if (!IsEmptyMarkup(name))
                    {
                        table.HasWrappedRows = true;
                        if (name is "sdt" or "customXml")
                        {
                            if (table.NextRow < 0) table.NextRow = tag.Start;
                            var around = new Wrapper(tag.Start, name) { FirstRow = table.Rows.Count };
                            table.Wrappers.Add(around);
                            child = new Frame(name == "sdt" ? Element.RowsControl : Element.Rows, tag.Name) { Table = table, Wrapper = around };
                            if (name == "customXml") around.ContentStart = tag.End;
                        }
                    }
                    break;
                case Element.RowsControl:
                case Element.CellsControl:
                    if (name == "sdtContent")
                    {
                        child = new Frame(top.Kind == Element.RowsControl ? Element.Rows : Element.Cells, tag.Name) { Table = top.Table, Row = top.Row };
                        if (top.Wrapper is { } control) control.ContentStart = tag.End;
                    }
                    else if (name == "sdtPr") top.IsLocked |= KeepsItsText(xml, tags, i);
                    break;
                case Element.Grid:
                    if (name == "gridCol") top.Table!.Grid.Add(NumberOf(xml, tag, "w") ?? 0);
                    break;
                case Element.Row:
                case Element.Cells:
                    Row inRow = top.Row!;
                    if (top.Kind == Element.Row && name == "trPr") { inRow.PropertiesStart = tag.Start; child = new Frame(Element.RowProperties, tag.Name) { Row = inRow }; }
                    else if (name == "tc")
                    {
                        Cell? last = inRow.Cells.Count > 0 ? inRow.Cells[inRow.Cells.Count - 1] : null;
                        var cell = new Cell(inRow) { Start = tag.Start, OpenEnd = tag.End, Column = last is null ? inRow.GridBefore : last.Column + last.Span };
                        inRow.Cells.Add(cell);
                        child = new Frame(Element.Cell, tag.Name) { Table = top.Table, Cell = cell };
                    }
                    else if (name != "tblPrEx" && !IsEmptyMarkup(name))
                    {
                        top.Table!.HasWrappedRows = true;
                        if (name == "sdt") child = new Frame(Element.CellsControl, tag.Name) { Table = top.Table, Row = inRow };
                        else if (name == "customXml") child = new Frame(Element.Cells, tag.Name) { Table = top.Table, Row = inRow };
                    }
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
                        int close = isEmpty ? i : DocxEditXmlTags.CloseOf(tags, i);
                        if (holder.IsDrawn)
                        {
                            if (!takesAnyParagraph) ThrowIfDrawnWithNext(tags, i, close);
                            bool isNext = holder.LastRead >= 0 && holder.LastRead == model.Paragraphs.Count - 1;
                            model.Paragraphs.Add(new Paragraph(model, holder, tag.Start, tags[close].End, top.PreviousIsParagraph) { IsLocked = top.IsLocked, IsNextToPrevious = isNext, Control = top.Control });
                            holder.LastRead = model.Paragraphs.Count - 1;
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
                        Other(holder, top.Control);
                        if (holder.IsDrawn) model.Tables.Add(nested);
                        child = new Frame(Element.Table, tag.Name) { Table = nested };
                    }
                    else if (name == "sdt") { top.PreviousIsParagraph = false; top.HasContent = true; child = new Frame(Element.ContentControl, tag.Name) { Cell = holder, Control = new Control(top.Control, tag.Start, model.Paragraphs.Count) }; if (model.IsStory && ReferenceEquals(holder.Row.Table, root)) model.Controls.Add(child.Control); }
                    else if (!IsEmptyMarkup(name))
                    {
                        top.PreviousIsParagraph = false;
                        Other(holder, top.Control);
                        if (model.IsStory && ReferenceEquals(holder.Row.Table, root)) model.Unknown.Add((tag.Start, tags[isEmpty ? i : DocxEditXmlTags.CloseOf(tags, i)].End));
                    }
                    break;
                case Element.ContentControl:
                    if (name == "sdtContent") child = new Frame(Element.Blocks, tag.Name) { Cell = top.Cell, Control = top.Control };
                    else if (name == "sdtPr") top.IsLocked |= top.Control!.IsLocked = KeepsItsText(xml, tags, i);      // before w:sdtContent (CT_SdtBlock)
                    break;
            }
            if (child is not null) child.IsLocked = top.IsLocked;
            if (isEmpty) { if (child is not null) Close(model, child, tag); }
            else if (child is not null) stack.Push(child);
            else i = DocxEditXmlTags.CloseOf(tags, i);
        }
        return model;
    }

    private static void Other(Cell holder, Control? around)
    {
        holder.LastRead = -1;
        MarkOthers(around);
    }

    private static void MarkOthers(Control? around)
    {
        for (Control? control = around; control is not null; control = control.Parent) control.HasOthers = true;
    }

    /// <summary>The drawn tables nested in the block, in document order (the outer one, <see cref="Root"/>, not listed).</summary>
    public readonly List<Table> Tables = [];

    private static void Close(DocxTableText model, Frame frame, DocxEditXmlTag tag)
    {
        switch (frame.Kind)
        {
            case Element.Table:
                frame.Table!.End = tag.End;
                frame.Table.LastParagraph = model.Paragraphs.Count - 1;
                frame.Table.Wrappers.RemoveAll(around => around.LastRow <= around.FirstRow);
                break;
            case Element.Rows or Element.RowsControl when frame.Wrapper is { } around:
                around.LastRow = frame.Table!.Rows.Count - 1;
                if (frame.Table.NextRow == around.Start) frame.Table.NextRow = -1;       // (one in another before its first row: the row starts with that one)
                break;
            case Element.TableProperties: frame.Table!.PropertiesEnd = tag.End; break;
            case Element.Grid: frame.Table!.GridEnd = tag.End; break;
            case Element.Row: frame.Row!.End = tag.End; break;
            case Element.RowProperties: frame.Row!.PropertiesEnd = tag.End; break;
            case Element.Cell: frame.Cell!.End = tag.End; break;
            case Element.CellProperties: frame.Cell!.PropertiesEnd = tag.End; break;
            case Element.ContentControl:
                (frame.Control!.End, frame.Control.LastParagraph) = (tag.End, model.Paragraphs.Count - 1);
                // one without a paragraph is no part of the text, and those around it are not one paragraph with it; the paragraphs beside it are neighbours
                if (frame.Control.LastParagraph < frame.Control.FirstParagraph) MarkOthers(frame.Control.Parent);
                break;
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
