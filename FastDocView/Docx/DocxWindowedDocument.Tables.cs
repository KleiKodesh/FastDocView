using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FastDocView.DocxHtml;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>
/// Editing tables: Insert > Table, typing and formatting in cells, table commands. A table is one block; a place in it is an offset
/// into its text (<see cref="DocxTableText"/>). Every edit is one splice of the blocks it touches, as the paragraph edits are: the
/// index follows locally, no pass over the document.
/// </summary>
public sealed partial class DocxWindowedDocument
{
    private bool IsTableLocked(int blockIndex) =>
        blockIndex >= 0 && blockIndex < _blocks.BlockCount && _blocks.BlockKindOf(blockIndex) == WordDocumentBlockKind.Table;

    /// <summary>The edits that take a place in a table as well as in a paragraph.</summary>
    private static bool TakesTables(DocxParagraphEdit edit) =>
        edit is DocxParagraphReplaceText or DocxParagraphEnter or DocxParagraphReplaceRange or DocxParagraphReplaceRangeFormatted or DocxParagraphFormatRange
            or DocxParagraphSetStyle or DocxParagraphCreateStyle or DocxParagraphUpdateStyle or DocxParagraphSetFormat or DocxInsertTable or DocxTableEdit or DocxSplitCell or DocxPasteTable or DocxPasteBlocks or DocxParagraphRemoveField;

    private void ThrowUnlessParagraphOrTable(int blockIndex)
    {
        if (_index is null || !IsTableLocked(blockIndex)) ThrowUnlessParagraph(blockIndex);
    }

    /// <summary>A paragraph, a table or a content control of the body: what a format of whole paragraphs reaches.</summary>
    private void ThrowUnlessHoldsParagraphs(int blockIndex)
    {
        if (_index is null || blockIndex < 0 || blockIndex >= _blocks.BlockCount || _blocks.BlockKindOf(blockIndex) != WordDocumentBlockKind.ContentControl) ThrowUnlessParagraphOrTable(blockIndex);
    }

    /// <summary>A block's text as the edit offsets count it: a paragraph's, or a table's or a content control's (<see cref="DocxTableText"/>).</summary>
    private static string TextOfBlock(string xml, bool keepsCodes = false) =>
        IsTableXml(xml) || IsXmlOf(xml, "<w:sdt") ? DocxTableText.Read(xml, keepsCodes).Text : DocxParagraphEditor.Text(xml, keepsCodes);

    private static bool IsTableXml(string xml) => IsXmlOf(xml, "<w:tbl");

    private static bool IsXmlOf(string xml, string open)
    {
        int at = xml.IndexOf('<');
        return at >= 0 && string.CompareOrdinal(xml, at, open, 0, 6) == 0 && at + 6 < xml.Length && xml[at + 6] is '>' or '/' or ' ' or '\t' or '\r' or '\n';
    }

    /// <summary>The lines a range takes from a table: its covered paragraphs one by one, as the page's copy has them.</summary>
    private static List<string> TableLines(string xml, int from, int to, int? placesBefore = null, int? endPlacesBefore = null)
    {
        DocxTableText table = DocxTableText.Read(xml);
        int length = table.Text.Length;
        if (table.Paragraphs.Count == 0 || from <= 0 && to >= length && placesBefore is null or 0 && endPlacesBefore is null) return DocxParagraphFormatter.PlainParagraphs(xml);      // the whole table, hidden cells' paragraphs too
        to = Math.Min(to, length);
        from = Math.Min(from, to);      // places read from a drawing that shows more than the modelled text (a link): never past it
        var lines = new List<string>();
        for (int i = table.ParagraphAt(from), last = table.ParagraphAt(to); i <= last; i++)
        {
            DocxTableText.Paragraph paragraph = table.Paragraphs[i];
            int start = Math.Max(0, from - paragraph.TextStart), end = Math.Min(paragraph.TextLength, to - paragraph.TextStart);
            // as a paragraph's copy: the text of links and content controls in the part too
            int? places = i == table.ParagraphAt(from) ? placesBefore : null, endPlaces = i == last ? endPlacesBefore : null;
            bool isWhole = start == 0 && end == paragraph.TextLength && places is null or 0 && endPlaces is null;
            lines.Add(DocxParagraphFormatter.RangeText(table.XmlOf(paragraph), start, isWhole ? int.MaxValue : Math.Max(start, end), places, endPlaces));
        }
        return lines;
    }

    /// <summary>The lines of selected cells: their drawn paragraphs one by one (LibreOffice's plain text of copied cells has no tabs either: run).</summary>
    private static IEnumerable<string> CellLines(DocxTableText table, DocxTableEditor.SelectedCells cells) =>
        table.Paragraphs.Where(paragraph => cells.Hold(paragraph.Start)).Select(paragraph => DocxParagraphFormatter.RangeText(table.XmlOf(paragraph), 0, int.MaxValue));

    /// <summary>
    /// A typed text's own formatting: after "Clear character formatting" at a caret (Word) none, with a caret format (Word: Bold
    /// pressed at the caret) that one, in the same edit; null for plain typing.
    /// </summary>
    private static DocxRunFormat? TypedFormatOf(DocxParagraphReplaceText replace)
    {
        DocxRunFormat? format = replace.Text.Length == 0 ? null
            : replace.Format is { } given ? given with { Clear = given.Clear || replace.ClearFormat }
            : replace.ClearFormat ? new DocxRunFormat(Clear: true) : null;
        format?.Validate();
        return format;
    }

    /// <summary>A paragraph's XML with the typed text (offsets in this paragraph).</summary>
    private string WithTypedText(string paragraphXml, DocxParagraphReplaceText replace, string? tableXml = null, StyleDirection? ofStyle = null)
    {
        string typed = DocxRangePlaces.Of(replace) is var places && places == default
            ? DocxParagraphEditor.ReplaceTextDeletingNotes(paragraphXml, replace.Offset, replace.Length, replace.Text)
            : DocxParagraphEditor.ReplaceRange([paragraphXml], replace.Offset, replace.Offset + replace.Length, [replace.Text], places: places)[0];
        typed = DirectedLocked(typed, replace.Offset, replace.Text, replace.TypedBefore, ofStyle);
        if (TypedFormatOf(replace) is not { } format) return typed;
        // with a look chosen at the caret at the paragraph's end, the mark has it too (Word): Enter goes on with it
        int end = replace.Offset + replace.Text.Length;
        // (not before a picture that ends the paragraph: that is not its end)
        bool isAtEnd = replace.Length == 0 && end == DocxParagraphEditor.Text(typed).Length && DocxRangeContent.PlacesAt(typed, end).Count == 0;
        return DocxParagraphFormatter.FormatTyped(typed, replace.Offset, isAtEnd ? int.MaxValue : end, LooksLocked(format, tableXml));
    }

    /// <summary>
    /// Typing in a cell. With cells selected each is emptied and the text goes into the one that comes last, wherever the selection was begun (LibreOffice wrtsh1.cxx SwWrtShell::Insert:
    /// Push, DelRight, Pop, <c>NormalizePam(false)</c>); a delete leaves the caret where the selection was moved to. Only the rows typed in are read (<see cref="DocxTableRowIndex"/>).
    /// </summary>
    private DocxEditOutcome ReplaceTextInTableLocked(DocxLiveBody live, int blockIndex, DocxParagraphReplaceText replace)
    {
        DocxTableEditor.SelectedCells? cells = null;
        TableRowsRead? selected = replace.Length > 0 ? RowsOfSelectionLocked(live, blockIndex, replace.Offset, replace.Offset + replace.Length, keepsCodes: false, out cells) : null;
        if (selected is not null && cells is not null)
        {
            DocxTableText.Cell target = replace.Text.Length == 0 && replace.PointIsStart ? cells.First : cells.Last;
            (string emptied, int caret, DocxTableText made) = DocxTableEditor.ReplaceCells(selected.Table, cells, target, [replace.Text], intoEach: false, (cell, typed, at) =>
            {
                DirectLinesLocked(typed, at, [replace.Text], ofStyle: new CellDirections(this, selected.Table).Of(FirstOf(selected.Table, cell)));
                if (TypedFormatOf(replace) is { } format) typed[0] = DocxParagraphFormatter.FormatRange(typed[0], at, at + replace.Text.Length, LooksLocked(format, selected.Head), out _);
            }, null);
            return CellsOutcome(PutRowsLocked(live, blockIndex, selected, emptied), blockIndex, selected.TextStart + caret, TextChangesOf(selected, made));
        }
        DocxTableRowIndex rows = TableRowsLocked(live, blockIndex);
        long start = _blocks.BlockStartOffset(blockIndex);
        if (replace.Length < 0) throw new DocxPlaceOutsideParagraphException(nameof(replace), $"A length of {replace.Length}.");
        (int row, int textStart) = rows.AtText(replace.Offset);
        byte[] before = selected is not null && (selected.First, selected.Last) == (row, row) ? selected.Bytes : TableRowsReadLocked(live, start, rows, row, 1);
        string current = AsTable(rows, row, row, Encoding.UTF8.GetString(before));
        DocxTableText table = DocxTableText.Read(current);
        DocxParagraphReplaceText inRows = replace with { Offset = replace.Offset - textStart };
        // the table's own properties, for a size its style gives
        string? head = replace.Format is null ? null : live.ReadString(start, rows.HeadBytes);
        int at = table.ParagraphAt(inRows.Offset);
        DocxTableText.Paragraph paragraph = table.Paragraphs[at];
        StyleDirection? ofStyle = replace.Text.Length == 0 ? null : CellDirectionLocked(live, blockIndex, start, rows, row, row, table, at);
        bool isInOne = table.ParagraphAt(inRows.Offset + replace.Length) == at;
        string edited = isInOne
            ? current.Substring(0, paragraph.Start) + WithTypedText(table.XmlOf(paragraph), inRows with { Offset = inRows.Offset - paragraph.TextStart }, head, ofStyle) + current.Substring(paragraph.End)
            : DocxTableEditor.ReplaceRange(current, inRows.Offset, inRows.Offset + replace.Length, [replace.Text], (made, offset) =>
            {
                DirectLinesLocked(made, offset, [replace.Text], ofStyle: ofStyle);
                if (TypedFormatOf(replace) is { } format) made[0] = DocxParagraphFormatter.FormatTyped(made[0], offset, offset + replace.Text.Length, LooksLocked(format, head));
            }, places: DocxRangePlaces.Of(replace));
        if (string.Equals(current, edited, StringComparison.Ordinal)) return new DocxEditOutcome(false);
        bool continuesStep = replace.ContinuesUndoStep && (replace.Format is not null || !replace.ClearFormat);
        PutRowsLocked(live, blockIndex, rows, row, row, before, Encoding.UTF8.GetBytes(OutOfTable(rows, row, row, edited)), continuesStep, joinable: true);
        return new DocxEditOutcome(true) { TextChanges = isInOne ? null : TextChangesOf(table, DocxTableText.Read(edited), textStart, inRows.Offset, inRows.Offset + replace.Length, DocxRangePlaces.Of(replace)) };
    }

    /// <summary>What an edit over cells answers: where it leaves the caret, which only it knows (the cells before that one are emptied).</summary>
    private static DocxEditOutcome CellsOutcome(bool changed, int blockIndex, int caret, DocxCellsTextChange[]? changes) =>
        new(changed) { CaretBlock = blockIndex, CaretOffset = caret, IsOfCells = true, TextChanges = changes };

    private static DocxCellsTextChange[]? TextChangesOf(TableRowsRead read, DocxTableText made) => DocxTableEditor.TextChanges(read.Table, made, read.TextStart)?.ToArray();

    /// <summary>The same for an edit from one place to another: in one cell, no other cell's text between them (a table in it, whose marks stay), that one change.</summary>
    private static DocxCellsTextChange[]? TextChangesOf(DocxTableText table, DocxTableText made, int textStart, int from, int to, DocxRangePlaces places)
    {
        to = Math.Min(to, table.Text.Length);
        int first = table.ParagraphAt(from), last = table.ParagraphAt(to), next = first + 1;
        while (next <= last && ReferenceEquals(table.Paragraphs[next].Cell, table.Paragraphs[first].Cell)) next++;
        bool isInCell = next > last;
        return DocxTableEditor.TextChanges(table, made, textStart, isInCell ? (from, to) : null, places)?.ToArray();
    }

    private static DocxTableText.Paragraph FirstOf(DocxTableText table, DocxTableText.Cell cell) => table.Paragraphs[table.FirstParagraphAfter(cell.Start)];

    /// <summary>The direction the styles give at paragraph <paramref name="at"/> of the rows read without the table's head (<see cref="CellDirections"/>): the head, which names the table's style, is read, the rows with it only when that style has a direction.</summary>
    private StyleDirection? CellDirectionLocked(DocxLiveBody live, int blockIndex, long start, DocxTableRowIndex rows, int first, int last, DocxTableText table, int at)
    {
        if (table.Paragraphs[at].Cell.Row.Table == table.Root)
        {
            if (TableStyleValue.Match(live.ReadString(start, rows.HeadBytes)) is not { Success: true } value || !_styles.TurnsText(DocxEditXmlText.Unescape(value.Groups[2].Value))) return null;
            table = ReadRowsLocked(live, blockIndex, rows, first, last, keepsCodes: false).Table;
        }
        return new CellDirections(this, table).Of(table.Paragraphs[at]);
    }

    /// <summary>
    /// Rows <paramref name="first"/>..<paramref name="last"/> (<paramref name="before"/>) become <paramref name="after"/>, as many rows or not: the bytes that differ are written, the
    /// index follows by those rows. A note reference, a field or a bookmark that came or went with them: the index reads the block again, as for any block.
    /// </summary>
    private void PutRowsLocked(DocxLiveBody live, int blockIndex, DocxTableRowIndex rows, int first, int last, byte[] before, byte[] after, bool continuesStep, bool joinable)
    {
        long start = _blocks.BlockStartOffset(blockIndex), end = _blocks.BlockEndOffset(blockIndex), rowStart = start + rows.StartOf(first);
        CheckTreeBounds(live, blockIndex, blockIndex, start, end, "rows of a table");
        HoldRowsLocked(live, blockIndex, start, rows, first, last, before);
        (int same, int sameEnd) = DocxLiveBody.SameEnds(before, after);
        byte[] changed = after.AsSpan(same, after.Length - same - sameEnd).ToArray();
        if (ChangeOfRowsLocked(live, blockIndex, start, rows, first, last, before, after) is not { } change)
        {
            SpliceInsideLocked(live, blockIndex, rowStart + same, rowStart + before.Length - sameEnd, changed, continuesStep, joinable);
            return;
        }
        live.ReplaceInside(start, end, rowStart + same, rowStart + before.Length - sameEnd, changed, blockIndex, continuesStep, joinable);
        live.MarkLastBlocks(1, 1);
        IndexAfterRowsLocked(live, blockIndex, start, rows, change);
        if (_told is not { } told) return;
        DocxCellsMoved? cells = CellsMovedByEdit(before, after);
        live.MarkLastCells(cells);
        DocxBlocksChange.Add(told, ToldOfRowsLocked(blockIndex, change, cells));
    }

    /// <summary>What a change of a table's rows tells: the table, and what counts otherwise after it.</summary>
    private DocxBlocksChange ToldOfRowsLocked(int blockIndex, RowsChange change, DocxCellsMoved? cells) => (change.Lists is not { } lists ? new DocxBlocksChange(blockIndex, blockIndex, blockIndex)
        : new DocxBlocksChange(blockIndex, blockIndex, blockIndex) { IsReadElsewhere = true, Renumbered = blockIndex + 1 < _blocks.BlockCount ? RenumberedFrom(lists, blockIndex, blockIndex + 1) : null })
        with { Cells = cells };

    /// <summary>Rows of a table read for an edit, as a table of their own.</summary>
    /// <param name="Head">The table's own tag, properties and grid, before its first row.</param>
    /// <param name="Open">What stands around the first of them and began before it (<see cref="DocxTableRowIndex.OpenOf"/>).</param>
    /// <param name="Table">The head, that and those rows: what the table editor edits. Its places start at <paramref name="TextStart"/> of the table's text.</param>
    private sealed record TableRowsRead(DocxTableRowIndex Rows, int First, int Last, int TextStart, string Head, string Open, byte[] Bytes, DocxTableText Table)
    {
        /// <summary>How many characters stand before the rows' own in <see cref="Table"/>.</summary>
        public int RowsStart => Head.Length + Open.Length;
        public bool IsWhole => First == 0 && Last == Rows.RowCount - 1;
    }

    /// <summary>For tests: an edit reads all rows, whatever it is about; what it makes must be the same.</summary>
    internal static bool ReadsAllRowsForTest;

    private TableRowsRead ReadRowsLocked(DocxLiveBody live, int blockIndex, DocxTableRowIndex rows, int first, int last, bool keepsCodes)
    {
        long start = _blocks.BlockStartOffset(blockIndex);
        string head = live.ReadString(start, rows.HeadBytes), open = rows.OpenOf(first);
        byte[] bytes = TableRowsReadLocked(live, start, rows, first, last - first + 1);
        DocxTableText table = DocxTableText.Read(head + open + Encoding.UTF8.GetString(bytes) + EndOfRows(rows, last), keepsCodes);
        (table.Root.RowsBefore, table.Root.RowsAfter) = (first, rows.RowCount - 1 - last);
        return new TableRowsRead(rows, first, last, rows.TextStartOf(first), head, open, bytes, table);
    }

    /// <summary>The rows from place <paramref name="from"/> to place <paramref name="to"/> of a table's text (int.MaxValue: to its last row); null when it draws no text, or the range ends before it starts.</summary>
    private TableRowsRead? RowsOfRangeLocked(DocxLiveBody live, int blockIndex, int from, int to, bool keepsCodes, bool isScanned = true)
    {
        DocxTableRowIndex rows = TableRowsLocked(live, blockIndex, isScanned);
        if (rows.TextTotal == 0) return null;
        int first = rows.AtText(from).Row, last = to == int.MaxValue ? rows.RowCount - 1 : rows.AtText(to).Row;
        if (last < first) return null;
        return ReadsAllRowsForTest ? ReadRowsLocked(live, blockIndex, rows, 0, rows.RowCount - 1, keepsCodes) : ReadRowsLocked(live, blockIndex, rows, first, last, keepsCodes);
    }

    /// <summary>
    /// The same for a selection inside the table. Over several cells (<paramref name="cells"/>) also the rows below that its ends are merged down over; every row when the table's grid
    /// does not give its columns (which cells are taken goes by their widths).
    /// </summary>
    private TableRowsRead? RowsOfSelectionLocked(DocxLiveBody live, int blockIndex, int from, int to, bool keepsCodes, out DocxTableEditor.SelectedCells? cells)
    {
        cells = null;
        TableRowsRead? read = RowsOfRangeLocked(live, blockIndex, from, to, keepsCodes);
        if (read is null || to == int.MaxValue) return read;
        cells = DocxTableEditor.CellsOf(read.Table, from - read.TextStart, to - read.TextStart);
        if (cells is null || read.IsWhole || !ReferenceEquals(cells.Range.Table, read.Table.Root)) return read;
        int last = read.Last, end = read.Rows.RowCount - 1;
        if (!DocxTableEditor.HoldsColumns(read.Table.Root)) read = ReadRowsLocked(live, blockIndex, read.Rows, 0, end, keepsCodes);
        else
        {
            List<int> columns = DocxTableEditor.MergedOn(cells);
            while (columns.Count > 0 && last < end)
            {
                List<DocxTableText.Cell> next = ReadRowsLocked(live, blockIndex, read.Rows, last + 1, last + 1, keepsCodes: true).Table.Root.Rows[0].Cells;
                columns.RemoveAll(column => !next.Exists(cell => cell.Column == column && cell.VerticalMerge == "continue"));
                if (columns.Count > 0) last++;
            }
            if (last == read.Last) return read;
            read = ReadRowsLocked(live, blockIndex, read.Rows, read.First, last, keepsCodes);
        }
        cells = DocxTableEditor.CellsOf(read.Table, from - read.TextStart, to - read.TextStart);
        return read;
    }

    /// <summary>A place of the table's text in the rows read from <paramref name="textStart"/> on (int.MaxValue: their end).</summary>
    private static int PlaceFrom(int textStart, int place) => place == int.MaxValue ? place : place - textStart;

    /// <summary>
    /// The rows a command from <paramref name="offset"/> to <paramref name="endOffset"/> needs: theirs, up to the nearest one above with all its cells drawn (a merged cell starts
    /// there at the latest; the caret goes there when the last rows are deleted) and down to the nearest one below that no merged cell reaches. LibreOffice: swnewtable.cxx
    /// <c>lcl_LineIndex</c> and <c>PrepareDelBoxes</c> look at the lines a merged cell spans.
    /// </summary>
    private TableRowsRead RowsForPlacesLocked(DocxLiveBody live, int blockIndex, int offset, int endOffset, bool all)
    {
        DocxTableRowIndex rows = TableRowsLocked(live, blockIndex);
        return RowsForCommandLocked(live, blockIndex, rows.AtText(Math.Min(offset, endOffset)).Row, rows.AtText(Math.Max(offset, endOffset)).Row, all);
    }

    /// <summary>The same from row <paramref name="first"/> to row <paramref name="last"/>.</summary>
    private TableRowsRead RowsForCommandLocked(DocxLiveBody live, int blockIndex, int first, int last, bool all)
    {
        DocxTableRowIndex rows = TableRowsLocked(live, blockIndex);
        int end = rows.RowCount - 1;
        if (all || ReadsAllRowsForTest) return ReadRowsLocked(live, blockIndex, rows, 0, end, keepsCodes: false);
        DocxTableText.Row Read(int row) => ReadRowsLocked(live, blockIndex, rows, row, row, keepsCodes: true).Table.Root.Rows[0];
        if (first > 0) first--;
        while (first > 0 && !(Read(first) is { Cells: { Count: > 0 } cells } && cells.TrueForAll(cell => cell.IsDrawn))) first--;
        if (last < end) last++;
        while (last < end && Read(last).Cells.Exists(cell => cell.VerticalMerge == "continue")) last++;
        return ReadRowsLocked(live, blockIndex, rows, first, last, keepsCodes: false);
    }

    /// <summary>The rows read as an edit of them made them (<paramref name="edited"/>: with the head). False, and nothing done, when they are as they were.</summary>
    private bool PutRowsLocked(DocxLiveBody live, int blockIndex, TableRowsRead read, string edited, bool joinable = true)
    {
        if (string.Equals(read.Table.Xml, edited, StringComparison.Ordinal)) return false;
        string rows = edited.Substring(0, edited.Length - EndOfRows(read.Rows, read.Last).Length);
        if (KeepsHead(read, edited))
        {
            PutRowsLocked(live, blockIndex, read.Rows, read.First, read.Last, read.Bytes, Encoding.UTF8.GetBytes(rows.Substring(read.RowsStart)), continuesStep: false, joinable);
            return true;
        }
        // the table's grid or width: its columns changed, in every row
        if (!read.IsWhole) throw new InvalidOperationException("A table's columns are not changed by some of its rows.");
        long start = _blocks.BlockStartOffset(blockIndex), end = _blocks.BlockEndOffset(blockIndex);
        byte[] before = live.Read(start, end - start), after = Encoding.UTF8.GetBytes(rows);
        live.HoldOfFile(start, end);
        (int same, int sameEnd) = DocxLiveBody.SameEnds(before, after);
        SpliceInsideLocked(live, blockIndex, start + same, end - sameEnd, after.AsSpan(same, after.Length - same - sameEnd).ToArray(), continuesStep: false, joinable);
        return true;
    }

    /// <summary>Whether an edit of rows read left what stands before the table's first row.</summary>
    private static bool KeepsHead(TableRowsRead read, string edited)
    {
        // its first row, or what opens before it
        string row = FirstTagOf(read.Bytes);
        return edited.StartsWith(read.Head + read.Open, StringComparison.Ordinal) && string.CompareOrdinal(edited, read.RowsStart, row, 0, row.Length) == 0;
    }

    // The rows of one table, the one the caret is in: made when its text is read there (ParagraphText) or by its first edit, kept true by the edits
    // of its rows and their undo, moved by edits of other blocks; dropped by any other change of it, by an index made anew, and by a read of another table's text.
    private DocxTableRowIndex? _tableRows;
    /// <summary>The body and its version <see cref="_tableRows"/> is of; null: the file's, no edited body made yet.</summary>
    private DocxLiveBody? _tableRowsBody;
    private long _tableRowsVersion;

    /// <summary>For tests: tables read whole for <see cref="DocxTableRowIndex"/>, and rows read by typing and its undo.</summary>
    internal int TablesReadForTest, TableRowsReadForTest;

    private void HoldTableRowsLocked(DocxTableRowIndex? rows)
    {
        (_tableRows, _tableRowsBody, _tableRowsVersion) = (rows, rows is null ? null : _live, _live?.Tree.Version ?? 0);
        if (_blocks is DocxCompactBlockTable table) table.HeldTable = rows;
    }

    /// <summary>The rows read from the file go on under the edited body just made over it.</summary>
    private void TableRowsOfNewBodyLocked() => HoldTableRowsLocked(_tableRowsBody is null && !_edits.HasEdits ? _tableRows : null);

    /// <summary>A block's text read (the caret came into it): a table's rows are kept for the first key there.</summary>
    private string TextOfBlockRead(int blockIndex)
    {
        string xml;
        DocxLiveBody? live;
        long version;
        bool isOfFile;
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try { xml = CurrentBlockXmlLocked(blockIndex); }
            finally { _releasableFile?.Release(); }
            live = _live;
            version = live?.Tree.Version ?? 0;
            isOfFile = live is not null || !_edits.HasEdits;
        }
        if (!IsTableXml(xml)) return DocxParagraphEditor.Text(xml);
        DocxTableText table = DocxTableText.Read(xml);
        string text = table.Text;
        byte[] bytes = Encoding.UTF8.GetBytes(xml);
        lock (_readLock)
            if (isOfFile && ReferenceEquals(live, _live) && version == (_live?.Tree.Version ?? 0) && (live is not null || !_edits.HasEdits))
            {
                TablesReadForTest++;
                HoldTableRowsLocked(new DocxTableRowIndex(blockIndex, table, ScanTableLocked(bytes)));
            }
        return text;
    }

    /// <summary>The rows of a table; read whole when they are not held. Throws what the table is refused for.</summary>
    /// <param name="isScanned">False: for an edit after which the rows are let go; the scan of the table, only for edits of its rows, is not made.</param>
    private DocxTableRowIndex TableRowsLocked(DocxLiveBody live, int blockIndex, bool isScanned = true)
    {
        long start = _blocks.BlockStartOffset(blockIndex), length = _blocks.BlockEndOffset(blockIndex) - start;
        if (_tableRows is { } held && held.Block == blockIndex && ReferenceEquals(_tableRowsBody, live) && _tableRowsVersion == live.Tree.Version && held.Bytes == length && (held.IsScanned || !isScanned)) return held;
        TablesReadForTest++;
        byte[] bytes = live.Read(start, length);
        var rows = new DocxTableRowIndex(blockIndex, DocxTableText.Read(Encoding.UTF8.GetString(bytes), keepsCodes: true), isScanned ? ScanTableLocked(bytes) : null);
        if (rows.Bytes != length) throw new DocxEditRefusedException("The table's bytes are not UTF-8 text.");
        HoldTableRowsLocked(rows);
        return rows;
    }

    /// <summary>The bytes of <paramref name="count"/> rows.</summary>
    private byte[] TableRowsReadLocked(DocxLiveBody live, long blockStart, DocxTableRowIndex rows, int first, int count)
    {
        TableRowsReadForTest += count;
        long from = rows.StartOf(first);
        return live.Read(blockStart + from, rows.StartOf(first + count) - from);
    }

    /// <summary>Rows as a table of their own, read as the whole one is; from <paramref name="first"/> to <paramref name="last"/> (the table's last row has its end tag after it).</summary>
    private static string AsTable(DocxTableRowIndex rows, int first, int last, string xml) => StartOfRows(rows, first) + xml + EndOfRows(rows, last);

    private static string StartOfRows(DocxTableRowIndex rows, int first) => $"<{rows.Prefix}tbl>{rows.OpenOf(first)}";

    private static string EndOfRows(DocxTableRowIndex rows, int last) => last == rows.RowCount - 1 ? "" : $"{rows.CloseOf(last)}</{rows.Prefix}tbl>";

    /// <summary>The start of the tag the bytes begin with, its name with it ("&lt;w:tr").</summary>
    private static string FirstTagOf(ReadOnlySpan<byte> xml) => Encoding.UTF8.GetString(xml.Slice(0, xml.IndexOfAny(" \t\r\n>/"u8)).ToArray());

    private static string OutOfTable(DocxTableRowIndex rows, int first, int last, string table)
    {
        int open = StartOfRows(rows, first).Length;
        return table.Substring(open, table.Length - open - EndOfRows(rows, last).Length);
    }

    /// <summary>
    /// The rows about to be changed are held as the file has them (<see cref="DocxLiveBody.HoldOfFile"/>), each from its start tag to its end tag. A change over several rows
    /// with something between them (a content control's tags, a bookmark) holds the table: only there those tags are whole.
    /// </summary>
    private static void HoldRowsLocked(DocxLiveBody live, int blockIndex, long blockStart, DocxTableRowIndex rows, int first, int last, ReadOnlySpan<byte> bytes)
    {
        if (!live.IsOverFile) return;
        byte[] startTag = Encoding.UTF8.GetBytes($"<{rows.Prefix}tr"), endTag = Encoding.UTF8.GetBytes($"</{rows.Prefix}tr>");
        int from = Math.Max(0, bytes.IndexOf(startTag));        // behind what opens before the first
        int length = 0;         // up to the end tag of the row read last
        for (int row = first, at = 0; row <= last; at += rows.BytesOf(row), row++)
        {
            int end = bytes.Slice(at, rows.BytesOf(row)).LastIndexOf(endTag);
            if (end < 0 || length < at)
            {
                live.HoldOfFile(blockStart, live.Tree.BlockEndOffset(blockIndex));
                return;
            }
            length = at + end + endTag.Length;
        }
        live.HoldOfFile(blockStart + rows.StartOf(first) + from, blockStart + rows.StartOf(first) + length);
    }

    /// <summary>What a change of rows does to the table's record and to the index of its rows: <paramref name="Count"/> rows from <paramref name="First"/> on become <paramref name="Rows"/>.</summary>
    /// <param name="PagesAtStart">How many more (or fewer) of the table's saved page breaks stand before all its text now.</param>
    /// <param name="Lists">The lists that count otherwise after these rows, in the table too; null: the rows' items count as they did.</param>
    /// <param name="AreScanned">Whether a scan finds these rows (<see cref="DocxTableRowIndex.TakeScanned"/>).</param>
    private readonly record struct RowsChange(int First, int Count, DocxTableRowIndex.Row[] Rows, bool AreScanned, int TextDelta, long ByteDelta, int PagesAtStart, List<DocxHtml.DocxListRun.Difference>? Lists);

    /// <summary>
    /// What <paramref name="after"/> in the place of rows <paramref name="first"/>..<paramref name="last"/> changes, before it is made. Null: more than the lengths of the
    /// table - something counted after the table or read elsewhere (note references, bookmarks, index entries, fields), or text not modelled - or what the table's
    /// record cannot take: the body is not changed before its index is known to follow.
    /// (Rows that come or go are not that: their text and bytes are counted as any.) LibreOffice does: a letter in a cell is told to its paragraph's own frame alone (ndtxt.cxx <c>SwTextNode::InsertText</c>, txtfrm.cxx <c>SwClientNotify</c>).
    /// </summary>
    private RowsChange? ChangeOfRowsLocked(DocxLiveBody live, int blockIndex, long blockStart, DocxTableRowIndex rows, int first, int last, byte[] before, byte[] after)
    {
        if (_stylesChanging || _index!.RecordsForEdit() is not { } records) return null;       // the index is made again whatever changed
        DocxTableRowIndex.Row[] made;
        int open = Encoding.UTF8.GetByteCount(rows.OpenOf(first));
        try
        {
            DocxTableText table = DocxTableText.Read(AsTable(rows, first, last, Encoding.UTF8.GetString(after)), keepsCodes: true);
            if (table.Root.Rows.Count == 0 || table.Root.Rows[0].Lead != rows.Prefix.Length + 5) return null;
            made = DocxTableRowIndex.RowsOf(table, open);
        }
        catch (DocxEditRefusedException) { return null; }
        // the end tag put after rows inside the table is not theirs
        if (EndOfRows(rows, last).Length is var end and > 0) made[made.Length - 1] = made[made.Length - 1] with { Bytes = made[made.Length - 1].Bytes - end };
        if (made.Sum(row => (long)row.Bytes) != after.LongLength) return null;
        DocxBodyBlockScanner old = ScanRowsLocked(rows, first, last, before), now = ScanRowsLocked(rows, first, last, after);
        bool areScanned = DocxTableRowIndex.TakeScanned(made, now, rows.Prefix.Length + 5, open);
        if (!ReadElsewhereAlike(old, now, isListsToo: false) || old.PageAnchors.Count != now.PageAnchors.Count || !SameFieldMarkup(before, after)) return null;
        int textDelta = now.BlockTextLengths[0] - old.BlockTextLengths[0];
        bool hadText = old.BlockTextLengths[0] > 0, hasText = now.BlockTextLengths[0] > 0;
        int pagesAtStart = 0;
        // a page break after text of the table stays after it: only the first text typed, or the last one before a break deleted, moves one
        if ((hadText != hasText || old.PageAnchors.Count > 0) && !rows.HasTextBefore(first))
        {
            int beyond = hadText == hasText ? 0 : PagesFromRowLocked(live, blockStart, rows, last + 1);
            pagesAtStart = now.PageAnchors.Count(page => page.IsAtBlockStart) - old.PageAnchors.Count(page => page.IsAtBlockStart) + (hasText ? 0 : beyond) - (hadText ? 0 : beyond);
        }
        if (!records.CanChangeBlock(blockIndex, pagesAtStart)) return null;
        List<DocxHtml.DocxListRun.Difference>? lists = old.ListLabels.CountsAs(now.ListLabels) ? null : DocxHtml.DocxListRun.Differences(old.ListLabels.RunOf(0, old.ListLabels.End), now.ListLabels.RunOf(0, now.ListLabels.End));
        return new RowsChange(first, last - first + 1, made, areScanned, textDelta, after.LongLength - before.LongLength, pagesAtStart, lists);
    }

    /// <summary>The saved page breaks from a row on that stand before all text from there on: the rows that hold one are read, up to the first with text.</summary>
    private int PagesFromRowLocked(DocxLiveBody live, long blockStart, DocxTableRowIndex rows, int row)
    {
        int pages = 0;
        for (; row < rows.RowCount; row++)
        {
            DocxTableRowIndex.RowFlags flags = rows.FlagsOf(row);
            if ((flags & DocxTableRowIndex.RowFlags.HasPageBreak) != 0)
                pages += ScanRowsLocked(rows, row, row, TableRowsReadLocked(live, blockStart, rows, row, 1)).PageAnchors.Count(page => page.IsAtBlockStart);
            if ((flags & DocxTableRowIndex.RowFlags.HasText) != 0) break;
        }
        return pages;
    }

    /// <summary>Rows <paramref name="first"/>..<paramref name="last"/>, scanned as a table of their own: what the index pass finds in them.</summary>
    private DocxBodyBlockScanner ScanRowsLocked(DocxTableRowIndex rows, int first, int last, ReadOnlySpan<byte> bytes)
    {
        byte[] open = Encoding.UTF8.GetBytes(StartOfRows(rows, first)), close = Encoding.UTF8.GetBytes(EndOfRows(rows, last)), table = new byte[open.Length + bytes.Length + close.Length];
        open.CopyTo(table, 0);
        bytes.CopyTo(table.AsSpan(open.Length));
        close.CopyTo(table, open.Length + bytes.Length);
        return ScanTableLocked(table);
    }

    /// <summary>One table's bytes scanned on their own, its rows marked.</summary>
    private DocxBodyBlockScanner ScanTableLocked(byte[] table) => ScanBlocksAlone(table, 0, table.Length, marksRows: true)!;

    /// <summary>Whether two versions of rows hold the same field markup and field codes, in the same order.</summary>
    private static bool SameFieldMarkup(ReadOnlySpan<byte> before, ReadOnlySpan<byte> after)
    {
        bool holds = HoldsFieldMarkup(before);
        if (holds != HoldsFieldMarkup(after)) return false;
        return !holds || Markup(Encoding.UTF8.GetString(before.ToArray())).SequenceEqual(Markup(Encoding.UTF8.GetString(after.ToArray())), StringComparer.Ordinal);

        static List<string> Markup(string xml)
        {
            var markup = new List<string>();
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
            for (int i = 0; i < tags.Count; i++)
                if (tags[i].LocalName is "fldChar" or "fldSimple" or "instrText" or "delInstrText")
                {
                    // a code's text with its tag
                    int end = tags[i] is { LocalName: "instrText" or "delInstrText", Kind: DocxEditXmlTagKind.Open } && i + 1 < tags.Count ? tags[i + 1].Start : tags[i].End;
                    markup.Add(xml.Substring(tags[i].Start, end - tags[i].Start));
                }
            return markup;
        }
    }

    /// <summary>The index after a change inside rows, made in the body: the table's record grows, its rows' entries are put anew. No other row is read.</summary>
    private void IndexAfterRowsLocked(DocxLiveBody live, int blockIndex, long start, DocxTableRowIndex rows, RowsChange change)
    {
        DocxRandomAccessIndex old = _index!;
        DocxBlockRecordTree records = old.RecordsForEdit() ?? throw new InvalidOperationException("The edited body's index holds no block records.");
        DocxRandomAccessIndex shifted = old.Rebased(old.SourceFileLength, old.SourceLastWriteTicksUtc, old.DocumentEntry, old.Checkpoints, offset => offset > start ? offset + change.ByteDelta : offset,
                                                    null, null, null, old.FootnotesPart, old.EndnotesPart).WithRecords(records);
        records.ChangeBlock(blockIndex, change.TextDelta, change.ByteDelta, change.PagesAtStart);
        if (change.Lists is not null) records.ListItemsChangedIn(blockIndex);
        shifted = shifted.WithRecords(records);
        UseLiveIndexLocked(shifted, DocxBlockXmlReader.OverLiveBody(live, shifted, _parts, _blockReader), (blockIndex, 1, 1));
        rows.Replace(change.First, change.Count, change.Rows, change.TextDelta, change.AreScanned);
        HoldTableRowsLocked(rows);
    }

    /// <summary>
    /// An undo or a redo of a change inside a table's rows: those rows are read and the index follows as after typing there. False, and nothing done: the step is
    /// something else (whole blocks, a note's text, styles, the table's columns), <see cref="UndoOrRedoToldLocked"/> takes it.
    /// </summary>
    /// <param name="rowsRead">The rows, where they were read: what it does to their text is told by them, whoever takes the step.</param>
    private bool UndoOrRedoInTableLocked(DocxLiveBody live, DocxLiveBody.Splice? next, bool undo, Func<int?> apply, out int? block, out RowsUndone? rowsRead)
    {
        (block, rowsRead) = (null, null);
        if (next is not { KeptFirst: > 0, Note: null, Texts: null } step) return false;
        // a style the step made is named in its rows alone, and one without a list counts nothing in them
        if (step.Styles is { } styles && (ChangesOthers(styles) || Array.Exists(styles, style => NamesListLocked(XElement.Parse(style.After!))))) return false;
        int blockIndex = live.Tree.BlocksBefore(step.BlockStart + 1) - 1;
        if (!IsTableLocked(blockIndex)) return false;
        DocxTableRowIndex rows = TableRowsLocked(live, blockIndex);
        DocxPieceRun now = undo ? step.Inserted : step.Removed, then = undo ? step.Removed : step.Inserted;
        int first = rows.AtByte(step.KeptFirst), last = now.Length == 0 ? first : rows.AtByte(step.KeptFirst + now.Length - 1);
        if (first < 0 || last < 0 || then.Length > int.MaxValue) return false;
        // the last rows go, from the start tag of the first of them on: the row before them is then the last, and holds the table's end tag
        if (first > 0 && last == rows.RowCount - 1 && step.KeptFirst - rows.StartOf(first) <= 1) first--;
        byte[] before = TableRowsReadLocked(live, step.BlockStart, rows, first, last - first + 1);
        int from = (int)(step.KeptFirst - rows.StartOf(first)), to = from + (int)now.Length;
        var after = new byte[before.Length - (to - from) + (int)then.Length];
        before.AsSpan(0, from).CopyTo(after);
        then.Read(0, (int)then.Length).CopyTo(after, from);
        before.AsSpan(to).CopyTo(after.AsSpan(from + (int)then.Length));
        RowsUndone read;
        try { rowsRead = read = new(RowsAsTable(rows, first, last, before), RowsAsTable(rows, first, last, after), rows.TextStartOf(first)); }
        catch (DocxEditRefusedException) { return false; }
        if (ChangeOfRowsLocked(live, blockIndex, step.BlockStart, rows, first, last, before, after) is not { } change) return false;
        HoldRowsLocked(live, blockIndex, step.BlockStart, rows, first, last, before);
        _undoRedoChangedBlocks = null;
        block = apply();
        live.KeepTaken(undone: undo, null);
        IndexAfterRowsLocked(live, blockIndex, step.BlockStart, rows, change);
        if (step.Styles is not null) StylesChangedLocked(reindex: false);
        _undoRedoChange = ToldOfRowsLocked(blockIndex, change, step.CellsBy(undo));
        TellCaretLocked(step, undo, () => EndOfChange(blockIndex, read.Before.Text, read.After.Text, read.TextStart));
        _undoRedoText = DocxStepText.Of(blockIndex, read.Before, read.After, _undoRedoCaret, read.TextStart);
        return true;
    }

    /// <summary>The rows a step changes, as they were and as it leaves them, and where their text starts in the table's.</summary>
    private sealed record RowsUndone(DocxTableText Before, DocxTableText After, int TextStart);

    /// <summary>Rows <paramref name="first"/>..<paramref name="last"/> read, as the table has them.</summary>
    private static DocxTableText RowsAsTable(DocxTableRowIndex rows, int first, int last, byte[] bytes) =>
        DocxTableText.Read(AsTable(rows, first, last, Encoding.UTF8.GetString(bytes)), keepsCodes: true);

    /// <summary>For tests: whether a table's rows are held and are what a fresh read of it gives, and the bytes held for each.</summary>
    internal bool TableRowsMatchFreshRead(int blockIndex, out double bytesPerRow)
    {
        lock (_readLock)
        {
            bytesPerRow = _tableRows?.BytesPerRowForTest ?? 0;
            return _tableRows is { } held && held.Block == blockIndex && ReferenceEquals(_tableRowsBody, _live) && _tableRowsVersion == (_live?.Tree.Version ?? 0)
                   && CurrentBlockXmlLocked(blockIndex) is var xml
                   && held.IsSameAs(new DocxTableRowIndex(blockIndex, DocxTableText.Read(xml, keepsCodes: true), ScanTableLocked(Encoding.UTF8.GetBytes(xml))));
        }
    }

    /// <summary>For tests: the big tables known without their rows (<see cref="DocxKnownTables"/>), and their bytes.</summary>
    internal (int Count, long Bytes) KnownTablesForTest { get { lock (_readLock) return _blocks is DocxCompactBlockTable { KnownTablesForTest: var known } ? (known.CountForTest, known.BytesForTest) : default; } }

    /// <summary>For tests: whether any table's rows are held.</summary>
    internal bool HoldsTableRowsForTest { get { lock (_readLock) return _tableRows is not null; } }

    /// <summary>The table with a range of its text replaced by lines, plain (<paramref name="pasted"/> null) or a rich paste's.</summary>
    private string ReplacedInTableLocked(DocxTableText table, int offset, int endOffset, string[] lines, DocxPastedParagraph[]? pasted, bool runsIn, bool runsOut, DocxRangePlaces places = default, int typedBefore = 0) =>
        DocxTableEditor.ReplaceRange(table.Xml, offset, endOffset, lines, (made, at) =>
        {
            if (pasted is not null) FormatPastedLocked(made, at, pasted, table.Paragraphs[table.ParagraphAt(offset)].Cell.Row.Table, table);
            DirectLinesLocked(made, at, lines, typedBefore, new CellDirections(this, table).Of(table.Paragraphs[table.ParagraphAt(offset)]));
        }, runsIn, runsOut, pasted is null ? WithNextStyleLocked : null, places);

    /// <summary>
    /// The same inside one table (Enter, a paste, a delete): the range's rows read, and what they become. Changes nothing. With cells selected each is emptied; the lines of an Enter go into
    /// the one the selection was moved to (<paramref name="pointIsStart"/>: its first; LibreOffice wrtsh1.cxx SwWrtShell::SplitNode: DelRight, then at the point), pasted ones into every one
    /// (LibreOffice, run: fecopy.cxx SwFEShell::Paste goes over the cursors of a table selection, one in each cell);
    /// <c>Caret</c>: the place after them, -1: no cells were selected. <c>Made</c>: the rows after it, when they were read; <c>Place</c>: where it was in them, no cells being selected.
    /// </summary>
    private (TableRowsRead Read, string Edited, int Caret, DocxTableText? Made, (int From, int To)? Place) RangeInTableReplacedLocked(DocxLiveBody live, int blockIndex, int offset, int endOffset, string[] lines, DocxPastedParagraph[]? pasted, DocxRangePlaces places = default,
        int typedBefore = 0, bool pointIsStart = false, BlockPaste? blocks = null)
    {
        bool fromStart = offset == DocxParagraphReplaceRange.DocumentEdge, toEnd = endOffset == DocxParagraphReplaceRange.DocumentEdge;
        if (fromStart) offset = 0;
        if (toEnd) endOffset = Math.Max(0, (int)TableRowsLocked(live, blockIndex).TextTotal - 1);
        if (endOffset < offset) throw new DocxPlaceOutsideParagraphException(nameof(endOffset), $"The range ends at {endOffset}, before it starts at {offset}.");
        DocxTableEditor.SelectedCells? cells = null;
        TableRowsRead read = (fromStart || toEnd ? RowsOfRangeLocked(live, blockIndex, offset, endOffset, keepsCodes: false) : RowsOfSelectionLocked(live, blockIndex, offset, endOffset, keepsCodes: false, out cells))
            ?? throw new DocxEditRefusedException("The table has no text to edit.");
        if (cells is null && blocks is not null)
        {
            string pastedInto = ReplacedInTableLocked(read.Table, offset - read.TextStart, endOffset - read.TextStart, blocks, fromStart, toEnd, places);
            return (read, pastedInto, read.TextStart + blocks.CaretInTable, null, (offset - read.TextStart, endOffset - read.TextStart));
        }
        if (cells is null) return (read, ReplacedInTableLocked(read.Table, offset - read.TextStart, endOffset - read.TextStart, lines, pasted, fromStart, toEnd, places, typedBefore), -1, null, (offset - read.TextStart, endOffset - read.TextStart));
        DocxTableText.Cell target = pointIsStart ? cells.First : cells.Last;
        if (blocks is not null)
        {
            DocxPastedBlocks parts = blocks.At(isAtStart: true);
            (string filled, int end, DocxTableText full) = DocxTableEditor.ReplaceCells(read.Table, cells, target, parts.Lines, intoEach: true, (cell, made, at) => PutBlocksLocked(made, at, parts, blocks, read.Table, cell, followsTable: false, isFirst: DocxTableEditor.IsFirstCell(cell)), null,
                parts.Tables.Select(put => put.Table));
            return (read, filled, read.TextStart + end - (parts.Lines.Sum(line => line.Length) + parts.Lines.Length - 1) + blocks.CaretInTable, full, null);
        }
        bool isPaste = pasted is not null || !IsDeleteOrEnter(lines);
        var added = new PastedAdditions();
        var directions = new CellDirections(this, read.Table);
        if (pasted is not null) ThrowIfNotPasted(pasted);
        (string edited, int caret, DocxTableText made) = DocxTableEditor.ReplaceCells(read.Table, cells, target, lines, isPaste, (cell, put, at) =>
        {
            if (pasted is not null) FormatPastedParagraphsLocked(put, at, pasted, added, cell.Row.Table, read.Table);
            DirectLinesLocked(put, at, lines, ofStyle: directions.Of(FirstOf(read.Table, cell)));
        }, pasted is null ? WithNextStyleLocked : null);
        return (read, edited, read.TextStart + caret, made, null);
    }

    /// <summary>Pasted blocks on their way into the document (<see cref="DocxPasteBlocks"/>).</summary>
    private sealed class BlockPaste(DocxPastedBlock[] blocks, PastedLook look)
    {
        public readonly DocxPastedBlock[] Blocks = blocks;
        public readonly PastedLook Look = look;
        /// <summary>After the paste, of a place in a table: the caret's in its text. (The callback that puts the blocks there counts from the start of the paragraph.)</summary>
        public int CaretInTable;
        /// <summary>After it, of a place in the body: how many blocks before the caret's, and its place there.</summary>
        public (int Blocks, int Offset) Caret;
        /// <summary>The caret's paragraph is the one that comes next in the document.</summary>
        public bool IsCaretInNext;

        public DocxPastedBlocks At(bool isAtStart, bool mayEndWithTable = false) => DocxPastedBlocks.At(Blocks, isAtStart, mayEndWithTable);
    }

    /// <summary>
    /// The paragraphs a range became (<paramref name="made"/>) with the look of the pasted ones, and the tables put in their places among them. <paramref name="table"/>,
    /// <paramref name="cell"/>: where they stand; null: in the body.
    /// </summary>
    /// <param name="isFirst">In a table: they stand at the start of its first cell.</param>
    private void PutBlocksLocked(List<string> made, int offset, DocxPastedBlocks parts, BlockPaste paste, DocxTableText? table, DocxTableText.Cell? cell, bool followsTable, int blockIndex = -1, bool isFirst = true)
    {
        string beside = DocxTableEditor.WithoutContent(made[0]);
        string[] lines = parts.Lines;
        paste.Look.FormatRange(table, cell, made, offset, parts.Paragraphs, lines);
        // (a style the paste added has its id on the paragraph now, for the journal)
        for (int i = 0; i < parts.From.Length; i++) if (parts.From[i] >= 0) paste.Blocks[parts.From[i]] = new DocxPastedBlock(parts.Paragraphs[i]);
        int rest = DocxParagraphEditor.Text(made[lines.Length - 1]).Length - lines[lines.Length - 1].Length - (lines.Length == 1 ? offset : 0);
        string prefix = DocxParagraphPropertyXml.PrefixOf(made[0]);
        if (prefix != "w:") throw new DocxEditRefusedException("The paragraph's markup does not use the w: prefix.");
        int cellWidth = cell is null ? 0 : DocxTableEditor.InnerWidthOf(cell), put = 0;
        foreach ((int after, DocxPastedTable source) in parts.Tables)
        {
            string xml = paste.Look.Table(cell is null ? null : cellWidth, blockIndex, beside, source, table, cell);
            if (after < 0)
            {
                if (isFirst) (xml, made[0]) = DocxTableEditor.WithPageBreakOf(made[0], xml);
                if (followsTable) made.Insert(put++, DocxTableEditor.EmptyParagraphLike(made[0]));
            }
            made.Insert(after + 1 + put++, xml);
        }
        if (cell is not null) paste.CaretInTable = DocxTableEditor.TextLengthOf(prefix, made) - rest;
        else if (parts.EndsWithTable) (paste.Caret, paste.IsCaretInNext) = ((made.Count, 0), true);
        else paste.Caret = (made.Count - 1, DocxParagraphEditor.Text(made[made.Count - 1]).Length - rest);
    }

    /// <summary>Pasted blocks in place of a range in one cell of a table, or from it on to the table's end.</summary>
    private string ReplacedInTableLocked(DocxTableText table, int offset, int endOffset, BlockPaste paste, bool runsIn, bool runsOut, DocxRangePlaces places)
    {
        DocxTableText.Paragraph place = table.Paragraphs[table.ParagraphAt(offset)];
        DocxPastedBlocks parts = paste.At(DocxTableEditor.IsAtStart(table.XmlOf(place), offset - place.TextStart, places.Start));
        string edited = DocxTableEditor.ReplaceRange(table.Xml, offset, endOffset, parts.Lines, (made, at) => PutBlocksLocked(made, at, parts, paste, table, place.Cell, DocxTableEditor.FollowsTable(table, place), isFirst: DocxTableEditor.IsFirstInTable(table, place)),
            runsIn, runsOut, null, places);
        paste.CaretInTable += place.TextStart;
        return edited;
    }

    /// <summary>What the clipboard holds, a table among it, pasted over a range of the body or of a table (<see cref="DocxPasteBlocks"/>).</summary>
    private DocxEditOutcome PasteBlocksLocked(DocxLiveBody live, int blockIndex, DocxPasteBlocks edit)
    {
        var paste = new BlockPaste([.. CheckedPaste(edit.Blocks, isPlain: false).Select(block => block.Table is { } table ? new DocxPastedBlock(null, table.AsNew()) : block)], new PastedLook(this));
        (int from, int to) = (edit.Offset == DocxParagraphReplaceRange.DocumentEdge ? 0 : edit.Offset, edit.EndOffset == DocxParagraphReplaceRange.DocumentEdge ? int.MaxValue : edit.EndOffset);
        bool startsInTable = IsTableLocked(blockIndex) && (blockIndex == edit.EndBlock || from > 0);
        DocxEditOutcome made = ReplaceRangeLocked(live, blockIndex, edit.Offset, edit.EndBlock, edit.EndOffset, [""], null, DocxRangePlaces.Of(edit), 0, edit.PointIsStart, paste);
        int caretBlock = blockIndex, caret = paste.Caret.Offset;
        if (startsInTable) caret = made.IsOfCells ? made.CaretOffset : paste.CaretInTable;
        else
        {
            caretBlock += paste.Caret.Blocks;
            // past bookmarks and the like that stand between blocks
            if (paste.IsCaretInNext) while (caretBlock < _blocks.BlockCount - 1 && _blocks.BlockKindOf(caretBlock) == WordDocumentBlockKind.Other) caretBlock++;
        }
        DocxCaret start = new(blockIndex, from, edit.PlacesBefore), stop = new(edit.EndBlock, to, edit.EndPlacesBefore ?? edit.PlacesBefore);
        (DocxCaret point, DocxCaret mark) = edit.PointIsStart ? (start, stop) : (stop, start);
        return new DocxEditOutcome(made.Changed)
        {
            CaretBlock = caretBlock, CaretOffset = caret, TextChanges = made.TextChanges, JournalAs = edit with { Blocks = paste.Blocks }, Carets = new DocxStepCarets(point, new(caretBlock, caret), start == stop ? null : mark),
        };
    }

    /// <summary>Lines that are no text put in: a delete's one, or an Enter's two.</summary>
    private static bool IsDeleteOrEnter(IReadOnlyList<string> lines) => lines.Count is 1 or 2 && lines.All(line => line.Length == 0);

    /// <summary>Cells pasted in a table (<see cref="DocxPasteTable"/>): the rows they go into are read, and the last one when rows are added.</summary>
    private DocxEditOutcome PasteTableLocked(DocxLiveBody live, int blockIndex, DocxPasteTable paste)
    {
        if (!IsTableLocked(blockIndex) || paste.EndBlock != blockIndex) throw new DocxEditRefusedException("Cells are pasted this way only inside one table.");
        if (paste.EndOffset < paste.Offset) throw new DocxPlaceOutsideParagraphException(nameof(paste), $"The range ends at {paste.EndOffset}, before it starts at {paste.Offset}.");
        DocxPastedTable source = CheckedPaste(paste.Table, isPlain: false);
        TableRowsRead read = RowsOfSelectionLocked(live, blockIndex, paste.Offset, paste.EndOffset, keepsCodes: false, out DocxTableEditor.SelectedCells? cells) ?? throw new DocxEditRefusedException("The table has no text to edit.");
        var look = new PastedLook(this);
        DocxTableEditor.PastedCells made;
        if (cells is not null) made = DocxTableEditor.PasteOver(read.Table, cells, paste.PointIsStart, source, look);
        else
        {
            bool addsRows = false;
            if (DocxTableEditor.OverwrittenFrom(read.Table, paste.Offset - read.TextStart) is { } from && ReferenceEquals(from.Row.Table, read.Table.Root))
            {
                int row = read.First + read.Table.Root.Rows.IndexOf(from.Row), end = read.Rows.RowCount - 1, last = row + source.Rows.Length - 1;
                addsRows = last > end;
                if (addsRows)
                {
                    read = RowsForCommandLocked(live, blockIndex, row, end, all: false);
                    if (!read.IsWhole && DocxTableCellConditions.HasMarks(read.Table, read.Table.Root, _styles)) read = RowsForCommandLocked(live, blockIndex, row, end, all: true);
                }
                else if (!read.IsWhole && last > read.Last) read = ReadRowsLocked(live, blockIndex, read.Rows, read.First, last, keepsCodes: false);
            }
            made = PastedAtLocked(read.Table, paste.Offset - read.TextStart, paste.EndOffset - read.TextStart, source, look, DocxRangePlaces.Of(paste));
        }
        // (an undo selects again what was selected, whichever end it was moved to)
        DocxCaret start = new(blockIndex, paste.Offset, paste.PlacesBefore), stop = new(blockIndex, paste.EndOffset, paste.EndPlacesBefore ?? paste.PlacesBefore);
        (DocxCaret point, DocxCaret mark) = paste.PointIsStart ? (start, stop) : (stop, start);
        int caret = read.TextStart + made.Caret, selectedFrom = made.From < 0 ? -1 : read.TextStart + made.From;
        bool changed = PutRowsLocked(live, blockIndex, read, made.Xml);
        // (a table of its own went in at the place, what was selected there taken out)
        DocxCellsTextChange[]? changes = cells is null && made.AsNew is not null ? TextChangesOf(read.Table, made.Made, read.TextStart, paste.Offset - read.TextStart, paste.EndOffset - read.TextStart, DocxRangePlaces.Of(paste)) : TextChangesOf(read, made.Made);
        return CellsOutcome(changed, blockIndex, caret, changes) with
        {
            SelectedFrom = selectedFrom, CellsLeftOut = made.LeftOut, JournalAs = paste with { Table = made.AsNew ?? source },
            Carets = new DocxStepCarets(point, new(blockIndex, caret), start == stop ? null : mark, selectedFrom < 0 ? null : new DocxCaret(blockIndex, selectedFrom)),
        };
    }

    /// <summary>Cells pasted at a caret in a table, or at a selection in one of its cells, which goes first.</summary>
    private DocxTableEditor.PastedCells PastedAtLocked(DocxTableText table, int offset, int endOffset, DocxPastedTable source, PastedLook look, DocxRangePlaces places)
    {
        DocxTableText before = table;
        DocxTableText.Table inner = DocxTableEditor.TableOf(table, offset);
        if (endOffset > offset || places.End > (places.Start ?? 0))
        {
            table = DocxTableText.Read(ReplacedInTableLocked(table, offset, endOffset, [""], null, false, false, places), takesAnyParagraph: table.IsStory);
            (table.Root.RowsBefore, table.Root.RowsAfter) = (before.Root.RowsBefore, before.Root.RowsAfter);
        }
        if (DocxTableEditor.OverwrittenFrom(table, offset) is not { } from) return DocxTableEditor.PasteInto(table, offset, source, look, places.Start);
        DocxTableEditor.PastedCells made = DocxTableEditor.PasteFrom(table, from, source, look);
        return made with { Xml = DocxTableCellConditions.WithMarks(before, inner, made.Xml, _styles) };
    }

    private static DocxPastedTable CheckedPaste(DocxPastedTable table, bool isPlain) => CheckedPaste([new DocxPastedBlock(null, table)], isPlain)[0].Table!;

    /// <summary>A copy of pasted blocks, for what the paste writes on them. Throws for what is none.</summary>
    private static DocxPastedBlock[] CheckedPaste(DocxPastedBlock[] blocks, bool isPlain)
    {
        // (as a cell with them, which checks its content)
        DocxPastedBlock[] own = new DocxPastedTable([new DocxPastedRow([new DocxPastedCell(blocks)])]).Checked(isPlain).Rows[0].Cells[0].Content;
        if (own.Length == 0) throw new ArgumentException("A paste of nothing.");
        ThrowIfNotPasted(own.SelectMany(block => block.Table is { } table ? table.Paragraphs() : [block.Paragraph!]));
        return own;
    }

    /// <summary>The look of pasted cells: their paragraphs' as an ordinary paste's, a table's its own (<see cref="DocxPastedTable.Properties"/>), or as a new one there.</summary>
    private sealed class PastedLook(DocxWindowedDocument document) : DocxTableEditor.IPastedLook
    {
        private readonly PastedAdditions _added = new();
        private (DocxTableText Table, CellDirections Of)? _directions;

        public void Format(DocxTableText? table, DocxTableText.Cell? cell, List<string> made, DocxPastedParagraph[] paragraphs)
        {
            // every paragraph of a cell comes with its own mark: none is the last one, which takes the destination's
            DocxPastedParagraph[] own = [.. paragraphs, new DocxPastedParagraph([])];
            FormatRange(table, cell, made, 0, own, [.. paragraphs.Select(paragraph => paragraph.Text)]);
            Array.Copy(own, paragraphs, paragraphs.Length);
        }

        /// <summary>The look of the paragraphs a range became, the first one's text from <paramref name="offset"/> on.</summary>
        public void FormatRange(DocxTableText? table, DocxTableText.Cell? cell, List<string> made, int offset, DocxPastedParagraph[] paragraphs, string[] lines)
        {
            document.FormatPastedParagraphsLocked(made, offset, paragraphs, _added, cell?.Row.Table, table);
            if (table is not null && _directions?.Table != table) _directions = (table, new CellDirections(document, table));
            document.DirectLinesLocked(made, offset, lines, ofStyle: table is null ? null : _directions!.Value.Of.Of(FirstOf(table, cell!)));
        }

        public string InnerTable(int cellWidth, string paragraphXml, DocxPastedTable source, DocxTableText? table, DocxTableText.Cell? cell) =>
            NewTable(cellWidth > 0 ? document.TableWidthTwips(cellWidth, isInCell: true) : document.TableWidthTwips(document.TextWidthTwipsLocked(0)), paragraphXml, source, table, cell);

        /// <summary>A pasted table that stands among the paragraphs of a place: in <paramref name="cell"/>, or in the body beside block <paramref name="blockIndex"/>.</summary>
        /// <param name="beside">A paragraph of the place, without content.</param>
        public string Table(int? cellWidth, int blockIndex, string beside, DocxPastedTable source, DocxTableText? table, DocxTableText.Cell? cell)
            => cellWidth is { } width ? InnerTable(width, beside, source, table, cell) : NewTable(document.TableWidthTwips(document.TextWidthTwipsLocked(blockIndex)), beside, source, table, cell);

        /// <summary>
        /// A pasted table where none is. Paragraphs that bring a style have nothing of the place's (Word, Keep Source Formatting; LibreOffice, DocumentContentOperationsManager.cxx CopyImplImpl, copies
        /// the nodes with their own attributes); those that take its look are like the ones of a new table there (Word, Merge Formatting), in a cell too.
        /// </summary>
        private string NewTable(int wide, string paragraphXml, DocxPastedTable source, DocxTableText? table, DocxTableText.Cell? cell)
        {
            (string properties, string look, bool isRightToLeft, _) = document.CellParagraphOf(paragraphXml, 0);
            string paragraph = source.Paragraphs().Any(one => one.StyleName is not null) ? "<w:p><w:r></w:r></w:p>" : $"<w:p>{properties}<w:r>{look}</w:r></w:p>";
            return DocxTableEditor.NewTable("w:", source, wide, source.Properties is null ? document.BuiltInStyleLocked("Table Grid", "table") : null, isRightToLeft,
                name => document.PastedTableStyleLocked(name, source.Styles), (pasted, width) => DocxTableEditor.PastedContent(table, cell, paragraph, [], pasted, width, this));
        }
    }

    private DocxEditOutcome InsertTableLocked(DocxLiveBody live, int blockIndex, DocxInsertTable insert)
    {
        if (insert.Rows < 1 || insert.Rows > DocxInsertTable.MaxRows || insert.Columns < 1 || insert.Columns > DocxInsertTable.MaxColumns)
            throw new ArgumentException($"A table of {insert.Rows} x {insert.Columns} cells is outside 1..{DocxInsertTable.MaxRows} rows, 1..{DocxInsertTable.MaxColumns} columns.");
        string? styleId = BuiltInStyleLocked("Table Grid", "table");
        string NewTable(int width, string paragraphXml, int offset)
        {
            (string properties, string look, bool isRightToLeft, int indent) = CellParagraphOf(paragraphXml, offset);
            int wide = width > 0 ? TableWidthTwips(width, isInCell: true) : TableWidthTwips(TextWidthTwipsLocked(blockIndex));
            // the room left beside the indent; none, or a table in a cell (not measured): no indent
            if (width > 0 || indent <= 0 || indent >= wide) indent = 0;
            return DocxTableEditor.NewTable("w:", insert.Rows, insert.Columns, wide - indent, styleId, isRightToLeft, properties, look, indent);
        }
        int caretBlock = blockIndex, caretOffset = 0;
        if (IsTableLocked(blockIndex))
        {
            TableRowsRead read = RowsOfRangeLocked(live, blockIndex, insert.Offset, insert.Offset, keepsCodes: false) ?? throw new DocxEditRefusedException("The table has no text to edit.");
            (string edited, caretOffset, _) = DocxTableEditor.InsertNested(read.Table, insert.Offset - read.TextStart, NewTable, insert.PlacesBefore);
            caretOffset += read.TextStart;
            PutRowsLocked(live, blockIndex, read, edited);
        }
        else
        {
            string current = CurrentBlockXmlLocked(blockIndex);
            if (DocxParagraphPropertyXml.PrefixOf(current) != "w:") throw new DocxEditRefusedException("The paragraph's markup does not use the w: prefix.");
            bool isAtStart = DocxTableEditor.IsAtStart(current, insert.Offset, insert.PlacesBefore), followsTable = isAtStart && FollowsTableLocked(blockIndex);
            string table = NewTable(0, current, insert.Offset), after = current;
            if (isAtStart) (table, after) = DocxTableEditor.WithPageBreakOf(current, table);
            SpliceBlocksLocked(live, blockIndex, blockIndex, DocxTableEditor.AtPlace(after, insert.Offset, table, followsTable, out _, insert.PlacesBefore));
            if (!isAtStart || followsTable) caretBlock++;
        }
        return new DocxEditOutcome(true) { CaretBlock = caretBlock, CaretOffset = caretOffset };
    }

    private int TextWidthTwipsLocked(int blockIndex) => (int)Math.Round(WordDocumentPageSetup.TextWidthPointsAt(Sections, blockIndex) * 20);

    /// <summary>
    /// The columns' widths together, of a table as wide as the text (`table-new*`): in a document of Word 2013's layout and later half a point
    /// less, in an older one the cells' margins wider: their text is as wide as the page's. In a cell of an older one three quarters of a point less (`table-in-cell-14`).
    /// </summary>
    private int TableWidthTwips(int textWidth, bool isInCell = false) => _styles.Compatibility.CompatibilityMode >= 15 ? textWidth - 10 : isInCell ? textWidth - 15 : textWidth + 2 * DocxTableEditor.CellMarginTwips;

    /// <summary>Whether a table stands right before the block (only markup without content between).</summary>
    private bool FollowsTableLocked(int blockIndex)
    {
        int before = blockIndex - 1;
        while (before >= 0 && _blocks.BlockKindOf(before) == WordDocumentBlockKind.Other && DocxTableEditor.OnlyEmptyMarkup(CurrentBlockXmlLocked(before))) before--;
        return IsTableLocked(before);
    }

    /// <summary>Whether a paragraph comes right after the block.</summary>
    private bool IsBeforeParagraphLocked(int blockIndex)
    {
        int next = blockIndex + 1;
        while (next < _blocks.BlockCount && _blocks.BlockKindOf(next) == WordDocumentBlockKind.Other && DocxTableEditor.OnlyEmptyMarkup(CurrentBlockXmlLocked(next))) next++;
        return next < _blocks.BlockCount && _blocks.BlockKindOf(next) == WordDocumentBlockKind.Paragraph;
    }

    /// <summary>
    /// What a new table takes from the place it is put at. Its cells' paragraphs have the place's paragraph properties, as in the file Word writes (`table-in-*`): the style,
    /// spacing, right indent, alignment and direction, and on their marks the look of the text there; the left indent is the table's. LibreOffice's table has the alignment and the direction
    /// alone (sw/source/core/docnode/ndtbl.cxx SwDoc::InsertTable), and a page break before moves to it (<see cref="DocxTableEditor.WithPageBreakOf"/>). A list, or a list's style, is not repeated in each cell.
    /// </summary>
    private (string Properties, string Look, bool IsRightToLeft, int Indent) CellParagraphOf(string paragraphXml, int offset)
    {
        string xml = paragraphXml.TrimStart();
        DocxNoteFields.TakenFrom(ref xml);      // the place counts a field as the edits do
        string prefix = DocxParagraphPropertyXml.PrefixOf(xml);
        string? styleId = DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(xml, "pStyle"), prefix + "val"), bidi = DocxParagraphPropertyXml.Child(xml, "bidi");
        bool isRightToLeft = bidi is null ? _styles.ResolveParagraphStyle(styleId).IsRightToLeft
                                          : DocxParagraphPropertyXml.Attribute(bidi, prefix + "val") is not ("0" or "false" or "off");
        string? indents = DocxParagraphPropertyXml.Child(xml, "ind");
        _ = int.TryParse(DocxParagraphPropertyXml.Attribute(indents, prefix + "left") ?? DocxParagraphPropertyXml.Attribute(indents, prefix + "start"), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int indent);

        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        int run = DocxParagraphEditor.RunAt(xml, offset).runIndex;
        string? look = run >= runs.Count ? null
            : DocxParagraphEditor.WithoutReferenceLook(DocxParagraphEditor.RunPropertiesOf(xml.Substring(runs[run].start, runs[run].end - runs[run].start)), prefix);

        string held = $"<{prefix}p>{DocxParagraphMark.PropertiesOf(xml)}</{prefix}p>";
        string? rightIndent = indents is null ? null : string.Concat(new[] { "right", "rightChars", "end", "endChars" }
            .Select(name => DocxParagraphPropertyXml.Attribute(indents, prefix + name) is { } value ? $" {prefix}{name}=\"{DocxEditXmlText.EscapeAttribute(value)}\"" : ""));
        held = DocxParagraphPropertyXml.SetChild(held, "ind", string.IsNullOrEmpty(rightIndent) ? null : $"<{prefix}ind{rightIndent}/>");
        foreach (string own in new[] { "numPr", "sectPr", "pPrChange", "rPr", "pageBreakBefore", "framePr", "cnfStyle" }) held = DocxParagraphPropertyXml.SetChild(held, own, null);
        if (styleId is not null && ListOfLocked(styleId, -1, -1).IsList)
        {
            held = DocxParagraphPropertyXml.SetChild(held, "pStyle", null);
            // a direction the style gave is kept on the cells themselves
            if (bidi is null && isRightToLeft != _styles.ResolveParagraphStyle(null).IsRightToLeft)
                held = DocxParagraphPropertyXml.SetChild(held, "bidi", isRightToLeft ? $"<{prefix}bidi/>" : $"<{prefix}bidi {prefix}val=\"0\"/>");
        }
        // the marks of a right-to-left paragraph are right-to-left (table-in-rtl)
        string? marks = !isRightToLeft || look?.Contains($"<{prefix}rtl") == true ? look
            : look is null ? $"<{prefix}rPr><{prefix}rtl/></{prefix}rPr>"
            : System.Text.RegularExpressions.Regex.Replace(look, $"(?=(<{prefix}(cs|em|lang|eastAsianLayout|specVanish|oMath)\\b[^>]*>)*</{prefix}rPr>$)", $"<{prefix}rtl/>");
        return (DocxParagraphMark.SetLook(DocxParagraphMark.PropertiesOf(held), prefix, marks), look ?? "", isRightToLeft, indent);
    }

    private DocxEditOutcome EditTableLocked(DocxLiveBody live, int blockIndex, DocxTableEdit edit)
    {
        if (!IsTableLocked(blockIndex)) throw new DocxEditRefusedException($"Block {blockIndex} is not a table.");
        if (edit.Command == DocxTableCommand.DeleteTable)
        {
            TableRowsRead read = RowsOfRangeLocked(live, blockIndex, edit.Offset, edit.Offset, keepsCodes: false) ?? throw new DocxEditRefusedException("The table has no text to edit.");
            return DeleteTableLocked(live, blockIndex, read, DocxTableEditor.TableOf(read.Table, edit.Offset - read.TextStart));
        }
        // a table's columns are in every row
        bool isOfColumns = edit.Command is DocxTableCommand.InsertColumnsBefore or DocxTableCommand.InsertColumnsAfter or DocxTableCommand.DeleteColumns;
        return CommandInTableLocked(live, blockIndex, edit.Offset, edit.EndOffset, isOfColumns, edit.Command == DocxTableCommand.MergeCells, (table, from, to) =>
        {
            if (edit.Command == DocxTableCommand.InsertRowBelow)
            {
                DocxTableText.Table inner = DocxTableEditor.TableOf(table, from);
                return (inner, DocxTableEditor.InsertRowBelow(table, inner, DocxTableEditor.RowOf(table, inner, to)));
            }
            DocxTableEditor.CellRange range = DocxTableEditor.RangeOf(table, from, to);
            bool isStarted = false;
            (string Xml, int CaretOffset)? made = edit.Command switch
            {
                DocxTableCommand.InsertRowsAbove => DocxTableEditor.InsertRowsBeside(table, range, above: true),
                DocxTableCommand.InsertRowsBelow => DocxTableEditor.InsertRowsBeside(table, range, above: false),
                DocxTableCommand.InsertColumnsBefore => DocxTableEditor.InsertColumns(table, range, before: true),
                DocxTableCommand.InsertColumnsAfter => DocxTableEditor.InsertColumns(table, range, before: false),
                DocxTableCommand.DeleteRows => DocxTableEditor.DeleteRows(table, range, out isStarted),
                DocxTableCommand.DeleteColumns => DocxTableEditor.DeleteColumns(table, range),
                DocxTableCommand.MergeCells => DocxTableEditor.MergeCells(table, range) ?? throw new DocxEditRefusedException("One cell alone is not merged."),
                _ => throw new ArgumentException($"Unknown table command {edit.Command}."),
            };
            // (a merge joins texts; a deleted row's merged cell starts in the next, with that one's; the first cell of a table in a cell has the text before that table in its stretch)
            if (isStarted || edit.Command == DocxTableCommand.MergeCells
                || range.Table.Parent is not null && edit.Command is not (DocxTableCommand.InsertRowsBelow or DocxTableCommand.InsertColumnsAfter)) _cellsOfEdit = DocxCellsMoved.Kind.NotKnown;
            return (range.Table, made);
        }, isDeletedWhenNull: true);
    }

    /// <summary>
    /// A command on rows, columns or cells: <paramref name="command"/> gets the rows read and the places in their text, and gives the table (this one or one in a cell) it is about
    /// and what it made of them. The rows it is about are read (<see cref="RowsForCommandLocked"/>); all of them when it is about columns, and when it shows to be: a split that adds
    /// one, a merge (<paramref name="usesColumns"/>) in a table whose grid does not name them all, or a style whose marks the rows after it may need too.
    /// </summary>
    private DocxEditOutcome CommandInTableLocked(DocxLiveBody live, int blockIndex, int offset, int endOffset, bool all, bool usesColumns,
        Func<DocxTableText, int, int, (DocxTableText.Table Table, (string Xml, int CaretOffset)? Made)> command, bool isDeletedWhenNull)
    {
        TableRowsRead read = RowsForPlacesLocked(live, blockIndex, offset, endOffset, all);
        (DocxTableText.Table table, (string Xml, int CaretOffset)? made) = command(read.Table, offset - read.TextStart, endOffset - read.TextStart);
        if (!read.IsWhole && ReferenceEquals(table, read.Table.Root)
            && (made is { } some && (some.CaretOffset == DocxTableEditor.NoCell || !KeepsHead(read, some.Xml)) || usesColumns && !DocxTableEditor.HoldsColumns(table) || DocxTableCellConditions.HasMarks(read.Table, table, _styles)))
            return CommandInTableLocked(live, blockIndex, offset, endOffset, all: true, usesColumns, command, isDeletedWhenNull);
        if (made is not { } done) return isDeletedWhenNull ? DeleteTableLocked(live, blockIndex, read, table) : new DocxEditOutcome(false);
        // (a cell split into as many as it covers already: the same rows)
        if (!PutRowsLocked(live, blockIndex, read, DocxTableCellConditions.WithMarks(read.Table, table, done.Xml, _styles))) return new DocxEditOutcome(false);
        if (done.CaretOffset != DocxTableEditor.NoCell) return new DocxEditOutcome(true) { CaretBlock = blockIndex, CaretOffset = read.TextStart + done.CaretOffset };
        // under the table: past bookmarks and the like that stand between blocks
        int under = blockIndex + 1;
        while (under < _blocks.BlockCount && _blocks.BlockKindOf(under) == WordDocumentBlockKind.Other) under++;
        return new DocxEditOutcome(true) { CaretBlock = under < _blocks.BlockCount ? under : blockIndex, CaretOffset = 0 };
    }

    private DocxEditOutcome SplitCellLocked(DocxLiveBody live, int blockIndex, DocxSplitCell split)
    {
        if (!IsTableLocked(blockIndex)) throw new DocxEditRefusedException($"Block {blockIndex} is not a table.");
        if (split.Rows < 1 || split.Rows > DocxInsertTable.MaxRows || split.Columns < 1 || split.Columns > DocxInsertTable.MaxColumns)
            throw new ArgumentException($"A split into {split.Rows} x {split.Columns} cells is outside 1..{DocxInsertTable.MaxRows} rows, 1..{DocxInsertTable.MaxColumns} columns.");
        return CommandInTableLocked(live, blockIndex, split.Offset, split.EndOffset, all: false, usesColumns: true, (table, from, to) =>
        {
            DocxTableEditor.CellRange range = DocxTableEditor.RangeOf(table, from, to);
            var made = DocxTableEditor.SplitCells(table, range, split.Rows, split.Columns, out bool isMerged);
            if (isMerged) _cellsOfEdit = DocxCellsMoved.Kind.NotKnown;      // (cells went and others came, and the rows may look as before)
            return (range.Table, made);
        }, isDeletedWhenNull: false);
    }

    private DocxEditOutcome DeleteTableLocked(DocxLiveBody live, int blockIndex, TableRowsRead read, DocxTableText.Table inner)
    {
        if (inner.Parent is null) return DeleteTableBlockLocked(live, blockIndex);
        _cellsOfEdit = DocxCellsMoved.Kind.NotKnown;      // (the texts before and after it in its cell are one stretch now)
        (string without, int after) = DocxTableEditor.DeleteNested(read.Table, inner);
        PutRowsLocked(live, blockIndex, read, without);
        return new DocxEditOutcome(true) { CaretBlock = blockIndex, CaretOffset = read.TextStart + after };
    }

    /// <summary>The table's block gone: the paragraph after it takes its place (a splice puts at least one block in), else an empty one.</summary>
    private DocxEditOutcome DeleteTableBlockLocked(DocxLiveBody live, int blockIndex)
    {
        int next = blockIndex + 1;
        if (next < _blocks.BlockCount && _blocks.BlockKindOf(next) == WordDocumentBlockKind.Paragraph)
        {
            long start = _blocks.BlockStartOffset(next);
            SpliceBlocksLocked(live, blockIndex, next, live.ReadString(start, _blocks.BlockEndOffset(next) - start));
        }
        else
        {
            string properties = RowsOfRangeLocked(live, blockIndex, 0, 0, keepsCodes: false) is { } first ? CellParagraphOf(first.Table.XmlOf(first.Table.Paragraphs[0]), 0).Properties : "";
            SpliceBlocksLocked(live, blockIndex, blockIndex, $"<w:p>{properties}<w:r></w:r></w:p>");
        }
        return new DocxEditOutcome(true) { CaretBlock = blockIndex, CaretOffset = 0 };
    }
}
