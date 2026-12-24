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
        edit is DocxParagraphReplaceText or DocxParagraphEnter or DocxParagraphReplaceEach or DocxParagraphReplaceRange or DocxParagraphReplaceRangeFormatted or DocxParagraphFormatRange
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
        string typed = (replace.Length > 0 || replace.Text.Length == 0 ? null : DocxPlaceMarks.BehindNoteMarks(paragraphXml, replace.Offset, replace.NoteMarksBefore,
                marked => [DocxParagraphEditor.ReplaceText(marked, replace.Offset + 1, 0, replace.Text)])?[0])
            ?? DocxParagraphEditor.ReplaceTextDeletingNotes(paragraphXml, replace.Offset, replace.Length, replace.Text);
        if (TypedFormatOf(replace) is not { } format) return typed;
        // with a look chosen at the caret at the paragraph's end, the mark has it too (Word): Enter goes on with it
        int end = replace.Offset + replace.Text.Length;
        bool isAtEnd = replace.Length == 0 && end == DocxParagraphEditor.Text(typed).Length;
        return DocxParagraphFormatter.FormatRange(typed, replace.Offset, isAtEnd ? int.MaxValue : end, LooksLocked(format, tableXml), out _);
    }

    /// <summary>Typing in a cell; over several cells each is emptied and the text goes into the first.</summary>
    private DocxEditOutcome ReplaceTextInTableLocked(DocxLiveBody live, int blockIndex, DocxParagraphReplaceText replace)
    {
        string current = CurrentBlockXmlLocked(blockIndex);
        DocxTableText table = DocxTableText.Read(current);
        int at = table.ParagraphAt(replace.Offset);
        DocxTableText.Paragraph paragraph = table.Paragraphs[at];
        string edited;
        if (table.ParagraphAt(replace.Offset + replace.Length) == at)
        {
            string typed = WithTypedText(table.XmlOf(paragraph), replace with { Offset = replace.Offset - paragraph.TextStart }, current);
            edited = current.Substring(0, paragraph.Start) + typed + current.Substring(paragraph.End);
        }
        else
            edited = DocxTableEditor.ReplaceRange(current, replace.Offset, replace.Offset + replace.Length, [replace.Text], (made, offset) =>
            {
                if (TypedFormatOf(replace) is { } format) made[0] = DocxParagraphFormatter.FormatRange(made[0], offset, offset + replace.Text.Length, LooksLocked(format, current), out _);
            });
        if (string.Equals(current, edited, StringComparison.Ordinal)) return new DocxEditOutcome(false);
        ReplaceLiveBlockLocked(live, blockIndex, current, edited, replace.ContinuesUndoStep && (replace.Format is not null || !replace.ClearFormat));
        return new DocxEditOutcome(true);
    }

    private DocxEditOutcome ReplaceRangeInTableLocked(DocxLiveBody live, int blockIndex, int offset, int endOffset, string[] lines, DocxPastedParagraph[]? pasted, bool runsIn, bool runsOut, bool checksOnly, int noteMarksBefore)
    {
        string current = CurrentBlockXmlLocked(blockIndex);
        string edited = DocxTableEditor.ReplaceRange(current, offset, endOffset, lines, pasted is null ? (made, _) => PutNextStyleLocked(made, lines) : (made, at) => FormatPastedLocked(made, at, pasted), runsIn, runsOut, noteMarksBefore);
        if (checksOnly) return default;
        if (string.Equals(current, edited, StringComparison.Ordinal)) return new DocxEditOutcome(false);
        SpliceBlocksLocked(live, blockIndex, blockIndex, edited);
        return new DocxEditOutcome(true);
    }

    private DocxEditOutcome InsertTableLocked(DocxLiveBody live, int blockIndex, DocxInsertTable insert)
    {
        if (insert.Rows < 1 || insert.Rows > DocxInsertTable.MaxRows || insert.Columns < 1 || insert.Columns > DocxInsertTable.MaxColumns)
            throw new ArgumentException($"A table of {insert.Rows} x {insert.Columns} cells is outside 1..{DocxInsertTable.MaxRows} rows, 1..{DocxInsertTable.MaxColumns} columns.");
        string current = CurrentBlockXmlLocked(blockIndex);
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
            (string edited, caretOffset) = DocxTableEditor.InsertNested(current, insert.Offset, NewTable);
            SpliceBlocksLocked(live, blockIndex, blockIndex, edited);
        }
        else
        {
            if (DocxParagraphPropertyXml.PrefixOf(current) != "w:") throw new DocxEditRefusedException("The paragraph's markup does not use the w: prefix.");
            bool followsTable = insert.Offset == 0 && FollowsTableLocked(blockIndex);
            string table = NewTable(0, current, insert.Offset), after = current;
            if (insert.Offset == 0) (table, after) = DocxTableEditor.WithPageBreakOf(current, table);
            SpliceBlocksLocked(live, blockIndex, blockIndex, DocxTableEditor.AtPlace(after, insert.Offset, table, followsTable, out _));
            if (insert.Offset > 0 || followsTable) caretBlock++;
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

    /// <summary>
    /// What a new table takes from the place it is put at. Its cells' paragraphs have the place's paragraph properties, as in the file Word writes (`table-in-*`): the style,
    /// spacing, right indent, alignment and direction, and on their marks the look of the text there; the left indent is the table's. LibreOffice's table has the alignment and the direction
    /// alone (sw/source/core/docnode/ndtbl.cxx SwDoc::InsertTable), and a page break before moves to it (<see cref="DocxTableEditor.WithPageBreakOf"/>). A list, or a list's style, is not repeated in each cell.
    /// </summary>
    private (string Properties, string Look, bool IsRightToLeft, int Indent) CellParagraphOf(string paragraphXml, int offset)
    {
        string xml = paragraphXml.TrimStart(), prefix = DocxParagraphPropertyXml.PrefixOf(xml);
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
            string properties = table.Paragraphs.Count > 0 ? CellParagraphOf(table.XmlOf(table.Paragraphs[0]), 0).Properties : "";
            SpliceBlocksLocked(live, blockIndex, blockIndex, $"<w:p>{properties}<w:r></w:r></w:p>");
        }
        return new DocxEditOutcome(true) { CaretBlock = blockIndex, CaretOffset = 0 };
    }
}
