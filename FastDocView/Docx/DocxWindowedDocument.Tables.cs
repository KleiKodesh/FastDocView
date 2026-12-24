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

    /// <summary>Tells <paramref name="told"/> the table style and its parts each table paragraph that comes is under.</summary>
    private Action<DocxTableText, DocxTableText.Paragraph> CellStyles(Action<(string? Style, DocxTableConditions Conditions)> told)
    {
        DocxTableCellConditions? conditions = null;
        DocxTableText.Table? of = null;
        DocxTableText.Cell? last = null;
        return (table, paragraph) =>
        {
            if (ReferenceEquals(paragraph.Cell, last)) return;
            last = paragraph.Cell;
            if (conditions is null || !ReferenceEquals(of, last.Row.Table)) conditions = new DocxTableCellConditions(table, of = last.Row.Table, _styles);
            told(conditions.StyleId is null ? default : (conditions.StyleId, conditions.Of(last)));
        };
    }

    /// <summary>How the first text of a format's range looks: past empty paragraphs, in a table too; plain when it has none.</summary>
    private WordRunFormatting FirstLookLocked(int blockIndex, DocxParagraphFormatRange format)
    {
        for (int block = blockIndex; block <= format.EndBlock && block < _blocks.BlockCount; block++)
        {
            int from = block == blockIndex ? format.Offset : 0;
            string xml = CurrentBlockXmlLocked(block).TrimStart();
            if (!IsTableXml(xml))
            {
                if (DocxParagraphFormatter.LookAt(xml, from, _styles) is { } look) return look;
                continue;
            }
            DocxTableText table = DocxTableText.Read(xml, keepsCodes: true);
            _ = table.Text;      // its paragraphs' places
            (string? Style, DocxTableConditions Conditions) cell = default;
            var next = CellStyles(under => cell = under);
            foreach (DocxTableText.Paragraph paragraph in table.Paragraphs)
            {
                if (paragraph.TextEnd <= from) continue;
                next(table, paragraph);
                if (DocxParagraphFormatter.LookAt(table.XmlOf(paragraph), Math.Max(0, from - paragraph.TextStart), _styles, cell) is { } look) return look;
            }
        }
        return new WordRunFormatting();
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
    private static List<string> TableLines(string xml, int from, int to)
    {
        DocxTableText table = DocxTableText.Read(xml);
        int length = table.Text.Length;
        if (table.Paragraphs.Count == 0 || from <= 0 && to >= length) return DocxParagraphFormatter.PlainParagraphs(xml);      // the whole table, hidden cells' paragraphs too
        to = Math.Min(to, length);
        from = Math.Min(from, to);      // places read from a drawing that shows more than the modelled text (a link): never past it
        var lines = new List<string>();
        for (int i = table.ParagraphAt(from), last = table.ParagraphAt(to); i <= last; i++)
        {
            DocxTableText.Paragraph paragraph = table.Paragraphs[i];
            int start = Math.Max(0, from - paragraph.TextStart), end = Math.Min(paragraph.TextLength, to - paragraph.TextStart);
            // as a paragraph's copy: the text of links and content controls in the part too
            bool isWhole = start == 0 && end == paragraph.TextLength;
            lines.Add(DocxParagraphFormatter.RangeText(table.XmlOf(paragraph), start, isWhole ? int.MaxValue : Math.Max(start, end)));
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
    private static string WithTypedText(string paragraphXml, DocxParagraphReplaceText replace)
    {
        string typed = DocxParagraphEditor.ReplaceTextDeletingNotes(paragraphXml, replace.Offset, replace.Length, replace.Text);
        return TypedFormatOf(replace) is { } format ? DocxParagraphFormatter.FormatRange(typed, replace.Offset, replace.Offset + replace.Text.Length, format) : typed;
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
            string typed = WithTypedText(table.XmlOf(paragraph), replace with { Offset = replace.Offset - paragraph.TextStart });
            edited = current.Substring(0, paragraph.Start) + typed + current.Substring(paragraph.End);
        }
        else
            edited = DocxTableEditor.ReplaceRange(current, replace.Offset, replace.Offset + replace.Length, [replace.Text], (made, offset) =>
            {
                if (TypedFormatOf(replace) is { } format) made[0] = DocxParagraphFormatter.FormatRange(made[0], offset, offset + replace.Text.Length, format);
            });
        if (string.Equals(current, edited, StringComparison.Ordinal)) return new DocxEditOutcome(false);
        ReplaceLiveBlockLocked(live, blockIndex, current, edited, replace.ContinuesUndoStep && (replace.Format is not null || !replace.ClearFormat));
        return new DocxEditOutcome(true);
    }

    private DocxEditOutcome ReplaceRangeInTableLocked(DocxLiveBody live, int blockIndex, int offset, int endOffset, string[] lines, DocxPastedParagraph[]? pasted)
    {
        string current = CurrentBlockXmlLocked(blockIndex);
        string edited = DocxTableEditor.ReplaceRange(current, offset, endOffset, lines, pasted is null ? null : (made, at) => FormatPastedLocked(made, at, pasted));
        if (string.Equals(current, edited, StringComparison.Ordinal)) return new DocxEditOutcome(false);
        SpliceBlocksLocked(live, blockIndex, blockIndex, edited);
        return new DocxEditOutcome(true);
    }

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
