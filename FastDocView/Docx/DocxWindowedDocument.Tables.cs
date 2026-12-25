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
        edit is DocxParagraphReplaceText or DocxParagraphReplaceEach or DocxParagraphReplaceRange or DocxParagraphReplaceRangeFormatted or DocxParagraphFormatRange
            or DocxParagraphSetStyle or DocxParagraphCreateStyle or DocxParagraphUpdateStyle or DocxParagraphSetFormat or DocxInsertTable or DocxTableEdit or DocxSplitCell;

    private void ThrowUnlessParagraphOrTable(int blockIndex)
    {
        if (_index is null || !IsTableLocked(blockIndex)) ThrowUnlessParagraph(blockIndex);
    }

    /// <summary>A block's text as the edit offsets count it: a paragraph's, or a table's (<see cref="DocxTableText"/>).</summary>
    private static string TextOfBlock(string xml, bool keepsCodes = false) =>
        IsTableXml(xml) ? DocxTableText.Read(xml, keepsCodes).Text : DocxParagraphEditor.Text(xml, keepsCodes);

    private static bool IsTableXml(string xml)
    {
        int at = xml.IndexOf('<');
        return at >= 0 && string.CompareOrdinal(xml, at, "<w:tbl", 0, 6) == 0 && at + 6 < xml.Length && xml[at + 6] is '>' or '/' or ' ' or '\t' or '\r' or '\n';
    }

    /// <summary>The lines a range takes from a table: its covered paragraphs one by one, as the page's copy has them.</summary>
    private static List<string> TableLines(string xml, int from, int to, bool startsPastNested = false, bool? endsPastNested = null)
    {
        DocxTableText table = DocxTableText.Read(xml);
        int length = table.Text.Length;
        if (table.Paragraphs.Count == 0 || from <= 0 && to >= length && !startsPastNested && endsPastNested != false) return DocxParagraphFormatter.PlainParagraphs(xml);      // the whole table, hidden cells' paragraphs too
        to = Math.Min(to, length);
        from = Math.Min(from, to);      // places read from a drawing that shows more than the modelled text (a link): never past it
        var lines = new List<string>();
        for (int i = table.ParagraphAt(from), last = table.ParagraphAt(to); i <= last; i++)
        {
            DocxTableText.Paragraph paragraph = table.Paragraphs[i];
            int start = Math.Max(0, from - paragraph.TextStart), end = Math.Min(paragraph.TextLength, to - paragraph.TextStart);
            // as a paragraph's copy: the text of links and content controls in the part too
            bool startsPast = startsPastNested && i == table.ParagraphAt(from);
            bool? endsPast = i == last ? endsPastNested : null;
            bool isWhole = start == 0 && end == paragraph.TextLength && !startsPast && endsPast is null;
            lines.Add(DocxParagraphFormatter.RangeText(table.XmlOf(paragraph), start, isWhole ? int.MaxValue : Math.Max(start, end), startsPast, endsPast));
        }
        return lines;
    }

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
    private string WithTypedText(string paragraphXml, DocxParagraphReplaceText replace, string? tableXml = null)
    {
        string typed = DocxParagraphEditor.ReplaceTextDeletingNotes(paragraphXml, replace.Offset, replace.Length, replace.Text);
        return TypedFormatOf(replace) is { } format ? DocxParagraphFormatter.FormatRange(typed, replace.Offset, replace.Offset + replace.Text.Length, LooksLocked(format, tableXml), out _) : typed;
    }

    /// <summary>Typing in a cell; over several cells each is emptied and the text goes into the first. Only the rows typed in are read (<see cref="DocxTableRowIndex"/>).</summary>
    private DocxEditOutcome ReplaceTextInTableLocked(DocxLiveBody live, int blockIndex, DocxParagraphReplaceText replace)
    {
        DocxTableRowIndex rows = TableRowsLocked(live, blockIndex);
        long start = _blocks.BlockStartOffset(blockIndex), end = _blocks.BlockEndOffset(blockIndex);
        CheckTreeBounds(live, blockIndex, blockIndex, start, end, "typing in a table");
        if (replace.Length < 0) throw new DocxPlaceOutsideParagraphException(nameof(replace), $"A length of {replace.Length}.");
        (int first, int textStart) = rows.AtText(replace.Offset);
        int last = replace.Length == 0 ? first : rows.AtText(replace.Offset + replace.Length).Row;
        long rowStart = start + rows.StartOf(first);
        byte[] before = TableRowsReadLocked(live, start, rows, first, last - first + 1);
        string current = AsTable(rows, last, Encoding.UTF8.GetString(before));
        DocxTableText table = DocxTableText.Read(current);
        DocxParagraphReplaceText inRows = replace with { Offset = replace.Offset - textStart };
        // the table's own properties, for a size its style gives
        string? head = replace.Format is null ? null : live.ReadString(start, rows.HeadBytes);
        int at = table.ParagraphAt(inRows.Offset);
        DocxTableText.Paragraph paragraph = table.Paragraphs[at];
        string edited;
        if (table.ParagraphAt(inRows.Offset + replace.Length) == at)
        {
            string typed = WithTypedText(table.XmlOf(paragraph), inRows with { Offset = inRows.Offset - paragraph.TextStart }, head);
            edited = current.Substring(0, paragraph.Start) + typed + current.Substring(paragraph.End);
        }
        else
            edited = DocxTableEditor.ReplaceRange(current, inRows.Offset, inRows.Offset + replace.Length, [replace.Text], (made, offset) =>
            {
                if (TypedFormatOf(replace) is { } format) made[0] = DocxParagraphFormatter.FormatRange(made[0], offset, offset + replace.Text.Length, LooksLocked(format, head), out _);
            });
        if (string.Equals(current, edited, StringComparison.Ordinal)) return new DocxEditOutcome(false);
        bool continuesStep = replace.ContinuesUndoStep && (replace.Format is not null || !replace.ClearFormat);
        byte[] after = Encoding.UTF8.GetBytes(OutOfTable(rows, last, edited));
        if (ChangeOfRowsLocked(live, start, rows, first, last, before, after) is not { } change)
        {
            // a note reference, a field or a bookmark went with the text: what counts them after the table is found as for any block
            string whole = live.ReadString(start, rowStart - start) + Encoding.UTF8.GetString(after) + live.ReadString(rowStart + before.Length, end - rowStart - before.Length);
            SpliceBlocksLocked(live, blockIndex, blockIndex, whole, continuesStep);
            return new DocxEditOutcome(true);
        }
        HoldRowsLocked(live, blockIndex, start, rows, first, last, before);
        (int same, int sameEnd) = DocxLiveBody.SameEnds(before, after);
        live.ReplaceInside(start, end, rowStart + same, rowStart + before.Length - sameEnd, after.AsSpan(same, after.Length - same - sameEnd).ToArray(), blockIndex, continuesStep);
        live.MarkLastBlocks(1, 1);
        IndexAfterRowsLocked(live, blockIndex, start, rows, change);
        TellLettersLocked(blockIndex);
        return new DocxEditOutcome(true);
    }

    // The rows of one table, the one the caret is in: made when its text is read there (ParagraphText) or by its first edit, kept true by typing and its undo, dropped by any
    // other change of the body, by a read of another table's text, or of a paragraph's away from it.
    private DocxTableRowIndex? _tableRows;
    /// <summary>The body and its version <see cref="_tableRows"/> is of; null: the file's, no edited body made yet.</summary>
    private DocxLiveBody? _tableRowsBody;
    private long _tableRowsVersion;

    /// <summary>For tests: tables read whole for <see cref="DocxTableRowIndex"/>, and rows read by typing and its undo.</summary>
    internal int TablesReadForTest, TableRowsReadForTest;

    private void HoldTableRowsLocked(DocxTableRowIndex? rows) => (_tableRows, _tableRowsBody, _tableRowsVersion) = (rows, rows is null ? null : _live, _live?.Tree.Version ?? 0);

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
            // (the paragraph before the table is read beside a caret in it, for a completion)
            if (!IsTableXml(xml) && _tableRows is { } held && blockIndex != held.Block && blockIndex != held.Block - 1) HoldTableRowsLocked(null);
        }
        if (!IsTableXml(xml)) return DocxParagraphEditor.Text(xml);
        DocxTableText table = DocxTableText.Read(xml);
        string text = table.Text;
        var rows = new DocxTableRowIndex(blockIndex, table);
        lock (_readLock)
            if (isOfFile && ReferenceEquals(live, _live) && version == (_live?.Tree.Version ?? 0) && (live is not null || !_edits.HasEdits))
            {
                TablesReadForTest++;
                HoldTableRowsLocked(rows);
            }
        return text;
    }

    /// <summary>The rows of a table; read whole when they are not held. Throws what the table is refused for.</summary>
    private DocxTableRowIndex TableRowsLocked(DocxLiveBody live, int blockIndex)
    {
        long start = _blocks.BlockStartOffset(blockIndex), length = _blocks.BlockEndOffset(blockIndex) - start;
        if (_tableRows is { } held && held.Block == blockIndex && ReferenceEquals(_tableRowsBody, live) && _tableRowsVersion == live.Tree.Version && held.Bytes == length) return held;
        TablesReadForTest++;
        var rows = new DocxTableRowIndex(blockIndex, DocxTableText.Read(live.ReadString(start, length)));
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

    /// <summary>Rows as a table of their own, read as the whole one is; <paramref name="last"/>: the last of them (the table's last row has its end tag after it).</summary>
    private static string AsTable(DocxTableRowIndex rows, int last, string xml) => $"<{rows.Prefix}tbl>{xml}{EndOfRows(rows, last)}";

    private static string EndOfRows(DocxTableRowIndex rows, int last) => last == rows.RowCount - 1 ? "" : $"</{rows.Prefix}tbl>";

    private static string OutOfTable(DocxTableRowIndex rows, int last, string table)
    {
        int open = rows.Prefix.Length + 5;
        return table.Substring(open, table.Length - open - EndOfRows(rows, last).Length);
    }

    /// <summary>
    /// The rows about to be changed are held as the file has them (<see cref="DocxLiveBody.HoldOfFile"/>), each from its start tag to its end tag. A change over several rows
    /// with something between them (a content control's tags, a bookmark) holds the table: only there those tags are whole.
    /// </summary>
    private static void HoldRowsLocked(DocxLiveBody live, int blockIndex, long blockStart, DocxTableRowIndex rows, int first, int last, ReadOnlySpan<byte> bytes)
    {
        if (!live.IsOverFile) return;
        byte[] endTag = Encoding.UTF8.GetBytes($"</{rows.Prefix}tr>");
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
        live.HoldOfFile(blockStart + rows.StartOf(first), blockStart + rows.StartOf(first) + length);
    }

    /// <summary>What a change of rows does to the table's record and to the index of its rows.</summary>
    /// <param name="PagesAtStart">How many of the table's saved page breaks stand before all its text now; null: as many as before.</param>
    private readonly record struct RowsChange(int First, DocxTableRowIndex.Row[] Rows, int TextDelta, long ByteDelta, int? PagesAtStart);

    /// <summary>
    /// What <paramref name="after"/> in the place of rows <paramref name="first"/>..<paramref name="last"/> changes, before it is made. Null: more than the lengths of the
    /// table - rows came or went, or something counted after the table or read elsewhere (note references, bookmarks, index entries, fields), or text not modelled.
    /// LibreOffice does: a letter in a cell is told to its paragraph's own frame alone (ndtxt.cxx <c>SwTextNode::InsertText</c>, txtfrm.cxx <c>SwClientNotify</c>).
    /// </summary>
    private RowsChange? ChangeOfRowsLocked(DocxLiveBody live, long blockStart, DocxTableRowIndex rows, int first, int last, byte[] before, byte[] after)
    {
        DocxTableText table;
        DocxTableRowIndex.Row[] made;
        try
        {
            table = DocxTableText.Read(AsTable(rows, last, Encoding.UTF8.GetString(after)));
            if (table.Root.Rows.Count != last - first + 1 || table.Root.Rows[0].Start != rows.Prefix.Length + 5) return null;
            made = DocxTableRowIndex.RowsOf(table);
        }
        catch (DocxEditRefusedException) { return null; }
        // the end tag put after rows inside the table is not theirs
        if (EndOfRows(rows, last).Length is var end and > 0) made[made.Length - 1] = made[made.Length - 1] with { Bytes = made[made.Length - 1].Bytes - end };
        if (made.Sum(row => (long)row.Bytes) != after.LongLength) return null;
        int textDelta = 0, startsBefore = 0, startsAfter = 0, at = 0, atAfter = 0;
        bool hadText = false, hasText = false;
        for (int i = 0; i < made.Length; i++)
        {
            int length = rows.BytesOf(first + i);
            DocxBodyBlockScanner old = ScanRowLocked(rows, first + i, before.AsSpan(at, length)), now = ScanRowLocked(rows, first + i, after.AsSpan(atAfter, made[i].Bytes));
            if (!ReadElsewhereAlike(old, now) || old.PageAnchors.Count != now.PageAnchors.Count
                || !SameFieldMarkup(before.AsSpan(at, length), after.AsSpan(atAfter, made[i].Bytes))) return null;
            textDelta += now.BlockTextLengths[0] - old.BlockTextLengths[0];
            if (!hadText) startsBefore += old.PageAnchors.Count(page => page.IsAtBlockStart);
            if (!hasText) startsAfter += now.PageAnchors.Count(page => page.IsAtBlockStart);
            hadText |= old.BlockTextLengths[0] > 0;
            hasText |= now.BlockTextLengths[0] > 0;
            at += length;
            atAfter += made[i].Bytes;
        }
        int? pagesAtStart = null;
        // a page break after text of the table stays after it: only the first text typed, or the last one before a break deleted, moves one
        bool[] pages = _index!.RecordsForEdit()!.HeadingAndPagesAt(rows.Block).Pages;
        if (pages.Length > 0 && !rows.HasTextBefore(first))
        {
            int beyond = hadText == hasText ? 0 : PagesFromRowLocked(live, blockStart, rows, last + 1);
            pagesAtStart = pages.Count(isAtStart => isAtStart) + startsAfter - startsBefore + (hasText ? 0 : beyond) - (hadText ? 0 : beyond);
        }
        return new RowsChange(first, made, textDelta, after.LongLength - before.LongLength, pagesAtStart);
    }

    /// <summary>The saved page breaks from a row on that stand before all text from there on: the rows that hold one are read, up to the first with text.</summary>
    private int PagesFromRowLocked(DocxLiveBody live, long blockStart, DocxTableRowIndex rows, int row)
    {
        int pages = 0;
        for (; row < rows.RowCount; row++)
        {
            DocxTableRowIndex.RowFlags flags = rows.FlagsOf(row);
            if ((flags & DocxTableRowIndex.RowFlags.HasPageBreak) != 0)
                pages += ScanRowLocked(rows, row, TableRowsReadLocked(live, blockStart, rows, row, 1)).PageAnchors.Count(page => page.IsAtBlockStart);
            if ((flags & DocxTableRowIndex.RowFlags.HasText) != 0) break;
        }
        return pages;
    }

    /// <summary>A row scanned as a table of its own: what the index pass finds in it.</summary>
    private DocxBodyBlockScanner ScanRowLocked(DocxTableRowIndex rows, int row, ReadOnlySpan<byte> bytes)
    {
        byte[] open = Encoding.UTF8.GetBytes($"<{rows.Prefix}tbl>"), close = Encoding.UTF8.GetBytes(EndOfRows(rows, row)), table = new byte[open.Length + bytes.Length + close.Length];
        open.CopyTo(table, 0);
        bytes.CopyTo(table.AsSpan(open.Length));
        close.CopyTo(table, open.Length + bytes.Length);
        return ScanBlocksAlone(table, 0, table.Length)!;
    }

    /// <summary>Whether two versions of a row hold the same field markup and field codes, in the same order.</summary>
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
        shifted = shifted.WithRecords(records);
        UseLiveIndexLocked(shifted, DocxBlockXmlReader.OverLiveBody(live, shifted, _parts), (blockIndex, 1, 1));      // (lets go of the held rows)
        rows.Replace(change.First, change.Rows);
        HoldTableRowsLocked(rows);
    }

    /// <summary>
    /// An undo or a redo of a change inside a table's rows: those rows are read and the index follows as after typing there. False, and nothing done: the step is
    /// something else (whole blocks, a note's text, styles, rows that came or went), <see cref="UndoOrRedoToldLocked"/> takes it.
    /// </summary>
    private bool UndoOrRedoInTableLocked(DocxLiveBody live, DocxLiveBody.Splice? next, bool undo, Func<int?> apply, out int? block)
    {
        block = null;
        if (next is not { KeptFirst: > 0, Note: null, Styles: null, Texts: null } step) return false;
        int blockIndex = live.Tree.BlocksBefore(step.BlockStart + 1) - 1;
        if (!IsTableLocked(blockIndex)) return false;
        DocxTableRowIndex rows;
        try { rows = TableRowsLocked(live, blockIndex); }
        catch (DocxEditRefusedException) { return false; }        // a table typing is refused in: a command changed it
        DocxPieceRun now = undo ? step.Inserted : step.Removed, then = undo ? step.Removed : step.Inserted;
        int first = rows.AtByte(step.KeptFirst), last = now.Length == 0 ? first : rows.AtByte(step.KeptFirst + now.Length - 1);
        if (first < 0 || last < 0 || then.Length > int.MaxValue) return false;
        byte[] before = TableRowsReadLocked(live, step.BlockStart, rows, first, last - first + 1);
        int from = (int)(step.KeptFirst - rows.StartOf(first)), to = from + (int)now.Length;
        var after = new byte[before.Length - (to - from) + (int)then.Length];
        before.AsSpan(0, from).CopyTo(after);
        then.Read(0, (int)then.Length).CopyTo(after, from);
        before.AsSpan(to).CopyTo(after.AsSpan(from + (int)then.Length));
        if (ChangeOfRowsLocked(live, step.BlockStart, rows, first, last, before, after) is not { } change) return false;
        HoldRowsLocked(live, blockIndex, step.BlockStart, rows, first, last, before);
        _undoRedoChangedBlocks = null;
        block = apply();
        live.KeepTaken(undone: undo, null);
        IndexAfterRowsLocked(live, blockIndex, step.BlockStart, rows, change);
        _undoRedoChange = new DocxBlocksChange(blockIndex, blockIndex, blockIndex);
        return true;
    }

    /// <summary>For tests: whether a table's rows are held and are what a fresh read of it gives, and the bytes held for each.</summary>
    internal bool TableRowsMatchFreshRead(int blockIndex, out double bytesPerRow)
    {
        lock (_readLock)
        {
            bytesPerRow = _tableRows?.BytesPerRowForTest ?? 0;
            return _tableRows is { } held && held.Block == blockIndex && ReferenceEquals(_tableRowsBody, _live) && _tableRowsVersion == (_live?.Tree.Version ?? 0)
                   && held.IsSameAs(new DocxTableRowIndex(blockIndex, DocxTableText.Read(CurrentBlockXmlLocked(blockIndex))));
        }
    }

    /// <summary>For tests: whether any table's rows are held.</summary>
    internal bool HoldsTableRowsForTest { get { lock (_readLock) return _tableRows is not null; } }

    /// <summary>The table with a range of its text replaced by lines, plain (<paramref name="pasted"/> null) or a rich paste's.</summary>
    private string ReplacedInTableLocked(string table, int offset, int endOffset, string[] lines, DocxPastedParagraph[]? pasted, bool runsIn, bool runsOut) =>
        DocxTableEditor.ReplaceRange(table, offset, endOffset, lines, pasted is null ? null : (made, at) => FormatPastedLocked(made, at, pasted), runsIn, runsOut, pasted is null ? WithNextStyleLocked : null);

    private DocxEditOutcome InsertTableLocked(DocxLiveBody live, int blockIndex, DocxInsertTable insert)
    {
        if (insert.Rows < 1 || insert.Rows > DocxInsertTable.MaxRows || insert.Columns < 1 || insert.Columns > DocxInsertTable.MaxColumns)
            throw new ArgumentException($"A table of {insert.Rows} x {insert.Columns} cells is outside 1..{DocxInsertTable.MaxRows} rows, 1..{DocxInsertTable.MaxColumns} columns.");
        string current = CurrentBlockXmlLocked(blockIndex);
        (string? styleId, XElement? added) = ResolveGridStyleLocked();
        if (added is not null) _styles.AddStyle(added);        // known while the table is drawn and indexed
        try
        {
            string NewTable(int width, string paragraphXml)
            {
                (string properties, bool isRightToLeft) = CellParagraphOf(paragraphXml);
                return DocxTableEditor.NewTable("w:", insert.Rows, insert.Columns, width > 0 ? width : TextWidthTwipsLocked(blockIndex), styleId, isRightToLeft, properties);
            }
            int caretBlock = blockIndex, caretOffset = 0;
            if (IsTableLocked(blockIndex))
            {
                (string edited, caretOffset) = DocxTableEditor.InsertNested(current, insert.Offset, NewTable);
                SpliceBlocksLocked(live, blockIndex, blockIndex, edited);
            }
            else
            {
                if (DocxParagraphPropertyXml.PrefixOf(current) != "w:") throw new DocxEditRefusedException("The paragraph's markup does not use the w: prefix.");
                bool followsTable = insert.Offset == 0 && FollowsTableLocked(blockIndex);
                SpliceBlocksLocked(live, blockIndex, blockIndex, DocxTableEditor.AtPlace(current, insert.Offset, NewTable(0, current), followsTable, out _));
                if (insert.Offset > 0 || followsTable) caretBlock++;
            }
            if (added is not null) _addedStyles.Add(added);
            return new DocxEditOutcome(true) { CaretBlock = caretBlock, CaretOffset = caretOffset };
        }
        catch
        {
            if (added is not null) _styles.RemoveStyle(styleId!);
            throw;
        }
    }

    private int TextWidthTwipsLocked(int blockIndex) => (int)Math.Round(WordDocumentPageSetup.TextWidthPointsAt(Sections, blockIndex) * 20);

    /// <summary>Whether a table stands right before the block (only markup without content between).</summary>
    private bool FollowsTableLocked(int blockIndex)
    {
        int before = blockIndex - 1;
        while (before >= 0 && _blocks.BlockKindOf(before) == WordDocumentBlockKind.Other && DocxTableEditor.OnlyEmptyMarkup(CurrentBlockXmlLocked(before))) before--;
        return IsTableLocked(before);
    }

    /// <summary>
    /// What a new table's cells take from the paragraph it is inserted in: its style (not a heading's or a list's: every cell would be one),
    /// direction and alignment - Word's new cells take the paragraph's formatting (from memory); its lists, borders, indents and
    /// page breaks are not repeated per cell. And whether the paragraph is right-to-left: the table then is too.
    /// </summary>
    private (string Properties, bool IsRightToLeft) CellParagraphOf(string paragraphXml)
    {
        string xml = paragraphXml.TrimStart(), prefix = DocxParagraphPropertyXml.PrefixOf(xml);
        string? style = DocxParagraphPropertyXml.Child(xml, "pStyle"), bidi = DocxParagraphPropertyXml.Child(xml, "bidi");
        string? styleId = DocxParagraphPropertyXml.Attribute(style, prefix + "val");
        bool isRightToLeft = bidi is null ? _styles.ResolveParagraphStyle(styleId).IsRightToLeft
                                          : DocxParagraphPropertyXml.Attribute(bidi, prefix + "val") is not ("0" or "false" or "off");
        if (styleId is not null && (_styles.HeadingLevelOf(styleId) is >= 1 and <= 9 || ListOfLocked(styleId, -1, -1).IsList))
        {
            style = null;
            // a direction the style gave is kept on the cells themselves
            if (bidi is null && isRightToLeft != _styles.ResolveParagraphStyle(null).IsRightToLeft) bidi = isRightToLeft ? "<w:bidi/>" : "<w:bidi w:val=\"0\"/>";
        }
        string properties = style + bidi + DocxParagraphPropertyXml.Child(xml, "jc");
        return (properties.Length == 0 ? "" : $"<w:pPr>{properties}</w:pPr>", isRightToLeft);
    }

    /// <summary>The document's "Table Grid" style by its Word name, or the one to add; no id when there is no styles part to add it to.</summary>
    private (string? StyleId, XElement? Added) ResolveGridStyleLocked()
    {
        if (_styles.StyleIdByName(DocxTableEditor.GridStyleName, "table") is { } found) return (found, null);
        if (_parts.PartNames.Styles is not { } stylesPart || !_parts.HasPart(stylesPart)) return (null, null);
        string id = "TableGrid";
        for (int number = 1; _styles.StyleTypeOf(id) is not null; number++) id = "TableGrid" + number;      // the id is another style's: a free one
        return (id, XElement.Parse(DocxTableEditor.GridStyle(id, _styles.StyleIdByName("Normal Table", "table"))));
    }

    private DocxEditOutcome EditTableLocked(DocxLiveBody live, int blockIndex, DocxTableEdit edit)
    {
        if (!IsTableLocked(blockIndex)) throw new DocxEditRefusedException($"Block {blockIndex} is not a table.");
        DocxTableText table = DocxTableText.Read(CurrentBlockXmlLocked(blockIndex));
        DocxTableText.Table inner = DocxTableEditor.TableOf(table, edit.Offset);
        switch (edit.Command)
        {
            case DocxTableCommand.DeleteTable:
                return DeleteTableLocked(live, blockIndex, table, inner);
            case DocxTableCommand.InsertRowBelow:
                (string edited, int caret) = DocxTableEditor.InsertRowBelow(table, inner, DocxTableEditor.RowOf(table, inner, edit.EndOffset));
                SpliceBlocksLocked(live, blockIndex, blockIndex, DocxTableCellConditions.WithMarks(table, inner, edited, _styles));
                return new DocxEditOutcome(true) { CaretBlock = blockIndex, CaretOffset = caret };
        }
        DocxTableEditor.CellRange range = DocxTableEditor.RangeOf(table, edit.Offset, edit.EndOffset);
        (string Xml, int CaretOffset)? made = edit.Command switch
        {
            DocxTableCommand.InsertRowsAbove => DocxTableEditor.InsertRowsBeside(table, range, above: true),
            DocxTableCommand.InsertRowsBelow => DocxTableEditor.InsertRowsBeside(table, range, above: false),
            DocxTableCommand.InsertColumnsBefore => DocxTableEditor.InsertColumns(table, range, before: true),
            DocxTableCommand.InsertColumnsAfter => DocxTableEditor.InsertColumns(table, range, before: false),
            DocxTableCommand.DeleteRows => DocxTableEditor.DeleteRows(table, range),
            DocxTableCommand.DeleteColumns => DocxTableEditor.DeleteColumns(table, range),
            DocxTableCommand.MergeCells => DocxTableEditor.MergeCells(table, range) ?? throw new DocxEditRefusedException("One cell alone is not merged."),
            _ => throw new ArgumentException($"Unknown table command {edit.Command}."),
        };
        if (made is null) return DeleteTableLocked(live, blockIndex, table, range.Table);
        SpliceBlocksLocked(live, blockIndex, blockIndex, DocxTableCellConditions.WithMarks(table, range.Table, made.Value.Xml, _styles));
        return new DocxEditOutcome(true) { CaretBlock = blockIndex, CaretOffset = made.Value.CaretOffset };
    }

    private DocxEditOutcome SplitCellLocked(DocxLiveBody live, int blockIndex, DocxSplitCell split)
    {
        if (!IsTableLocked(blockIndex)) throw new DocxEditRefusedException($"Block {blockIndex} is not a table.");
        if (split.Rows < 1 || split.Rows > DocxInsertTable.MaxRows || split.Columns < 1 || split.Columns > DocxInsertTable.MaxColumns)
            throw new ArgumentException($"A split into {split.Rows} x {split.Columns} cells is outside 1..{DocxInsertTable.MaxRows} rows, 1..{DocxInsertTable.MaxColumns} columns.");
        DocxTableText table = DocxTableText.Read(CurrentBlockXmlLocked(blockIndex));
        DocxTableEditor.CellRange range = DocxTableEditor.RangeOf(table, split.Offset, split.EndOffset);
        (string Xml, int CaretOffset)? made = DocxTableEditor.SplitCells(table, range, split.Rows, split.Columns);
        if (made is null) return new DocxEditOutcome(false);
        SpliceBlocksLocked(live, blockIndex, blockIndex, DocxTableCellConditions.WithMarks(table, range.Table, made.Value.Xml, _styles));
        return new DocxEditOutcome(true) { CaretBlock = blockIndex, CaretOffset = made.Value.CaretOffset };
    }

    private DocxEditOutcome DeleteTableLocked(DocxLiveBody live, int blockIndex, DocxTableText table, DocxTableText.Table inner)
    {
        if (inner.Parent is null) return DeleteTableBlockLocked(live, blockIndex, table);
        (string without, int after) = DocxTableEditor.DeleteNested(table, inner);
        SpliceBlocksLocked(live, blockIndex, blockIndex, without);
        return new DocxEditOutcome(true) { CaretBlock = blockIndex, CaretOffset = after };
    }

    /// <summary>The table's block gone: the paragraph after it takes its place (a splice puts at least one block in), else an empty one.</summary>
    private DocxEditOutcome DeleteTableBlockLocked(DocxLiveBody live, int blockIndex, DocxTableText table)
    {
        int next = blockIndex + 1;
        if (next < _blocks.BlockCount && _blocks.BlockKindOf(next) == WordDocumentBlockKind.Paragraph)
        {
            long start = _blocks.BlockStartOffset(next);
            SpliceBlocksLocked(live, blockIndex, next, live.ReadString(start, _blocks.BlockEndOffset(next) - start));
        }
        else
        {
            string properties = table.Paragraphs.Count > 0 ? CellParagraphOf(table.XmlOf(table.Paragraphs[0])).Properties : "";
            SpliceBlocksLocked(live, blockIndex, blockIndex, $"<w:p>{properties}<w:r></w:r></w:p>");
        }
        return new DocxEditOutcome(true) { CaretBlock = blockIndex, CaretOffset = 0 };
    }
}
