using System.Globalization;
using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Word's Insert > Table: a table of <paramref name="Rows"/> x <paramref name="Columns"/> empty cells at <paramref name="Offset"/> of
/// this paragraph (or of a table's cell text: a table in the cell). The paragraph is split there and the table stands between the
/// halves; at its start the table goes before it. A paragraph always follows a table, and two tables never touch (Word would join
/// them). Equal columns over the text width, the "Table Grid" style (added when the document lacks it), right-to-left
/// (<c>w:bidiVisual</c>) when the paragraph is. The outcome names the first cell (<see cref="DocxEditOutcome.CaretBlock"/>).
/// </summary>
public sealed record DocxInsertTable(int Offset, int Rows, int Columns) : DocxParagraphEdit
{
    /// <summary>Word's own limit of columns in a table (63); the rows of one insert.</summary>
    public const int MaxColumns = 63, MaxRows = 500;
}

/// <summary>What a <see cref="DocxTableEdit"/> does with the rows the range lies in.</summary>
public enum DocxTableCommand : byte
{
    /// <summary>The innermost table holding the range's start, deleted (a paragraph stays in its place).</summary>
    DeleteTable = 1,
    /// <summary>A new empty row under the range's last row, its cells as that row's (Tab in the last cell).</summary>
    InsertRowBelow = 2,
    /// <summary>As many new rows as the range has, above its first / below its last.</summary>
    InsertRowsAbove = 3, InsertRowsBelow = 4,
    /// <summary>As many new columns as the range has cells across, before its first / after its last in the table's own order (a right-to-left table's first column is the rightmost).</summary>
    InsertColumnsBefore = 5, InsertColumnsAfter = 6,
    /// <summary>The range's rows / columns deleted; the table, when none are left.</summary>
    DeleteRows = 7, DeleteColumns = 8,
    /// <summary>The range's cells made one, grown to the whole cells it touches; their texts follow one another in it.</summary>
    MergeCells = 9,
}

/// <summary>
/// The cell the range lies in made <paramref name="Rows"/> x <paramref name="Columns"/> cells, its text in the first; a range over
/// several cells is merged first, in the same edit.
/// </summary>
public sealed record DocxSplitCell(int Offset, int EndOffset, int Rows, int Columns) : DocxParagraphEdit;

/// <summary>A table command over the text [<paramref name="Offset"/>, <paramref name="EndOffset"/>] of a table block (<see cref="DocxWindowedDocument.ParagraphText"/>).</summary>
public sealed record DocxTableEdit(int Offset, int EndOffset, DocxTableCommand Command) : DocxParagraphEdit;

/// <summary>
/// Edits inside a table block by splicing its XML: everything outside the touched paragraphs, rows or cells stays byte for byte.
/// Places are offsets in the block's text (<see cref="DocxTableText"/>). Element order: CT_TblPrBase, CT_TcPrBase, CT_Tbl,
/// CT_Row, CT_Style in ECMA-376's wml.xsd.
/// </summary>
internal static partial class DocxTableEditor
{
    /// <summary>
    /// The text from <paramref name="offset"/> to <paramref name="endOffset"/> becomes <paramref name="lines"/>. Inside one cell as
    /// in paragraphs (<see cref="DocxParagraphEditor.ReplaceRange"/>). Over several cells, for a range that comes from outside the table or goes on after it (cells selected in one
    /// table: <see cref="ReplaceCells"/>): each cell's part is deleted, the cells stay, and the new text goes into the first.
    /// <paramref name="runsIn"/> / <paramref name="runsOut"/>: the range comes from a block before the table / goes on after it.
    /// <paramref name="formatNew"/>: the paragraphs the new text went into and the place of it in the first (a rich paste's formatting).
    /// <paramref name="afterEnd"/>: as there.
    /// </summary>
    public static string ReplaceRange(string tableXml, int offset, int endOffset, IReadOnlyList<string> lines, Action<List<string>, int>? formatNew = null, bool runsIn = false, bool runsOut = false,
        Func<string, string>? afterEnd = null, DocxRangePlaces places = default)
    {
        DocxTableText table = DocxTableText.Read(tableXml);
        int first = table.ParagraphAt(offset), last = table.ParagraphAt(endOffset);
        if (endOffset < offset) throw new DocxPlaceOutsideParagraphException(nameof(endOffset), $"The range ends at {endOffset}, before it starts at {offset}.");
        return ReplaceRange(table, first, offset - table.Paragraphs[first].TextStart, last, endOffset - table.Paragraphs[last].TextStart, lines, formatNew, runsIn, runsOut, afterEnd, places);
    }

    /// <summary>
    /// The same from <paramref name="offset"/> of paragraph <paramref name="first"/> to <paramref name="endOffset"/> of paragraph <paramref name="last"/> of a table, or of a header or footer
    /// (<see cref="DocxTableText.IsStory"/>). There what the range covers whole goes, as in the body (<see cref="WholeIn"/>), and paragraphs with nothing else left between them are
    /// joined; a table or a content control it covers in part stays with the rest of its text, not joined to what is beside it.
    /// </summary>
    public static string ReplaceRange(DocxTableText table, int first, int offset, int last, int endOffset, IReadOnlyList<string> lines, Action<List<string>, int>? formatNew = null, bool runsIn = false,
        bool runsOut = false, Func<string, string>? afterEnd = null, DocxRangePlaces places = default)
    {
        List<(int Start, int End, string Marks)> whole = table.IsStory ? WholeIn(table, first, offset, last, endOffset) : [];
        bool IsWhole(int paragraph) => whole.Exists(block => block.Start <= table.Paragraphs[paragraph].Start && table.Paragraphs[paragraph].End <= block.End);
        List<int> left = [.. Enumerable.Range(first, last - first + 1).Where(paragraph => !IsWhole(paragraph))];
        var replacements = new List<(int start, int end, string xml)>();
        for (int from = 0; from < left.Count;)
        {
            int to = from;
            while (to + 1 < left.Count && IsJoined(table, left[to], left[to + 1])) to++;
            DocxTableText.Paragraph start = table.Paragraphs[left[from]], end = table.Paragraphs[left[to]];
            int startOffset = left[from] == first ? offset : 0;
            int stopOffset = left[to] == last ? endOffset : table.LengthOf(end);
            bool takesText = from == 0;
            // a cell the range runs into or out of loses the note references at that edge too, as a paragraph does in the body
            bool isFirst = left[from] == first, isLast = left[to] == last;
            var between = new List<string>();
            string rest = "";      // what stands between paragraphs and cannot stand in one: kept after them, as a join in the body does
            int at = start.End;
            void PassTo(int next)
            {
                foreach ((int blockStart, int blockEnd, string marks) in whole)
                {
                    if (blockStart < at || blockEnd > next) continue;
                    Between(at, blockStart);
                    if (marks.Length > 0) between.Add(marks);
                    at = blockEnd;
                }
                Between(at, next);
            }
            void Between(int gapStart, int gapEnd)
            {
                string marks = DocxRangeContent.MarksBetween(table.Xml.Substring(gapStart, gapEnd - gapStart), out string others);
                if (marks.Length > 0) between.Add(marks);
                rest += others;
            }
            for (int i = from + 1; i <= to; i++)
            {
                DocxTableText.Paragraph paragraph = table.Paragraphs[left[i]];
                PassTo(paragraph.Start);
                if (i < to) between.Add(DocxTakenOutParagraphs.WhatStays(table.XmlOf(paragraph)));
                at = paragraph.End;
            }
            List<string> made = DocxParagraphEditor.ReplaceRange(from == to ? [table.XmlOf(start)] : [table.XmlOf(start), table.XmlOf(end)], between, startOffset, stopOffset,
                takesText ? lines : [""], runsIn: runsIn || !isFirst, runsOut: runsOut || !isLast, afterEnd, new DocxRangePlaces(isFirst ? places.Start : null, isLast ? places.End : null));
            if (takesText) formatNew?.Invoke(made, startOffset);
            replacements.Add((start.Start, end.End, string.Concat(made) + rest));
            from = to + 1;
        }
        // whole blocks beside the paragraphs that stay, not between two joined: their marks stay where they stood
        foreach ((int start, int end, string marks) in whole)
        {
            if (replacements.Exists(done => done.start <= start && end <= done.end)) continue;
            string stays = marks;
            if (left.Count == 0)      // tables only: an empty paragraph stays, to write in and to keep tables apart
            {
                List<string> made = DocxParagraphEditor.ReplaceRange([$"<{table.Prefix}p><{table.Prefix}r></{table.Prefix}r></{table.Prefix}p>"], [], 0, 0, lines, false, false, afterEnd);
                formatNew?.Invoke(made, 0);
                stays = string.Concat(made) + marks;
                left.Add(first);
            }
            replacements.Add((start, end, stays));
        }
        replacements.Sort((a, b) => a.start.CompareTo(b.start));
        return Splice(table.Xml, replacements);
    }

    /// <summary>Whether two paragraphs of a range become one when what is between them goes: neighbours in a cell, or in a header (not in its cells) with no content control's edge between.</summary>
    private static bool IsJoined(DocxTableText table, int one, int other)
    {
        DocxTableText.Paragraph before = table.Paragraphs[one], after = table.Paragraphs[other];
        if (!ReferenceEquals(before.Cell, after.Cell)) return false;
        return table.IsStory && table.IsOwn(after) ? ReferenceEquals(before.Control, after.Control) : other == one + 1 && after.IsJoinedToPrevious;
    }

    /// <summary>
    /// The tables and content controls outside a header's cells that a range takes whole, in order, with the marks in them (they may have their other end outside). A control or a table strictly
    /// between the range's ends goes (Word and LibreOffice, scripts/word-header-ranges-probe.ps1), and a table the range begins or ends in when all its text is taken and
    /// the range goes on outside it, as a table of the body does. Refused: content of another kind, which is no text here.
    /// </summary>
    private static List<(int Start, int End, string Marks)> WholeIn(DocxTableText table, int first, int offset, int last, int endOffset)
    {
        DocxTableText.Paragraph from = table.Paragraphs[first], to = table.Paragraphs[last];
        bool IsBetween(int start, int end) => start >= from.End && end <= to.Start;
        var found = new List<(int Start, int End, bool IsControl)>();
        foreach (DocxTableText.Control control in table.Controls)
            if (IsBetween(control.Start, control.End)) found.Add((control.Start, control.End, true));
        foreach (DocxTableText.Table one in table.Tables)
        {
            if (!ReferenceEquals(one.Parent?.Row.Table, table.Root)) continue;
            bool holdsFirst = one.Start < from.Start && from.End <= one.End, holdsLast = one.Start < to.Start && to.End <= one.End;
            // (one alone in a content control would leave it without a paragraph)
            bool isTakenFromEnd = !(holdsFirst && holdsLast) && !table.Controls.Exists(control => control.Start < one.Start && one.End <= control.End)
                && (holdsFirst ? first == one.FirstParagraph && offset == 0 : one.Start >= from.End) && (holdsLast ? last == one.LastParagraph && endOffset == table.LengthOf(to) : one.End <= to.Start);
            if (IsBetween(one.Start, one.End) || isTakenFromEnd) found.Add((one.Start, one.End, false));
        }
        found.Sort((a, b) => a.Start.CompareTo(b.Start));
        var whole = new List<(int Start, int End, string Marks)>();
        foreach ((int start, int end, bool isControl) in found)
        {
            if (whole.Count > 0 && end <= whole[whole.Count - 1].End) continue;      // in the one before
            string xml = table.Xml.Substring(start, end - start);
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
            if (!DocxLinks.HoldsWholeFields(xml, tags, 0, DocxEditXmlTags.CloseOf(tags, 0)))
                throw new DocxEditRefusedException("A table or content control holding one end of a field is not deleted: the field's other end would stay.", DocxEditRefusal.Field);
            whole.Add((start, end, DocxRangeContent.MarksIn(xml, withOwnComments: isControl)));
        }
        foreach ((int start, int end) in table.Unknown)
            if (IsBetween(start, end) && !whole.Exists(block => block.Start < start && end <= block.End)
                && DocxEditXmlTags.Read(table.Xml.Substring(start, end - start)).Any(tag => tag.LocalName is "p" or "t" or "tbl" or "drawing" or "pict" or "object"))
                throw new DocxEditRefusedException("Content that is not a paragraph lies in the range: it is not replaced.");
        return whole;
    }

    /// <summary>
    /// Every paragraph the range touches through <paramref name="edit"/> (its XML, the covered part of its text, whether all of it);
    /// the same string when nothing changed. A field's code and a tracked deletion count no text and stop nothing here (it is
    /// <paramref name="edit"/> that refuses them); a paragraph the range goes on past is edited to int.MaxValue (its mark too), as
    /// each is over the whole table, and the last one when the range goes on past the table (int.MaxValue; Word: scripts/word-header-ranges-probe.ps1, from the last cell out, bold) or takes
    /// all of it and comes from another cell (whole cells are then selected) - not an empty one the range merely comes to the start of, as a triple click in the cell before gives.
    /// </summary>
    /// <param name="cells">The range is a selection of cells of this table: their paragraphs whole, those merged away too (LibreOffice, run: bold and centred over a merged cell and the next).</param>
    public static string EditParagraphs(DocxTableText table, int offset, int endOffset, SelectedCells? cells, Func<string, int, int, bool, string> edit)
    {
        string tableXml = table.Xml;
        if (table.Paragraphs.Count == 0) return tableXml;
        var replacements = new List<(int start, int end, string xml)>();
        if (cells is not null)
        {
            foreach ((int start, int end, _) in ParagraphsIn(table, cells))
            {
                string held = tableXml.Substring(start, end - start), edited = edit(held, 0, int.MaxValue, true);
                if (!string.Equals(held, edited, StringComparison.Ordinal)) replacements.Add((start, end, edited));
            }
            return Splice(tableXml, replacements);
        }
        if (IsWhole(table, offset, endOffset))
        {
            foreach (DocxTableText.Paragraph paragraph in table.Paragraphs)
            {
                string held = table.XmlOf(paragraph), edited = edit(held, 0, int.MaxValue, true);
                if (!string.Equals(held, edited, StringComparison.Ordinal)) replacements.Add((paragraph.Start, paragraph.End, edited));
            }
            return Splice(tableXml, replacements);
        }
        int length = table.Text.Length;
        bool toEnd = endOffset == int.MaxValue;
        if (toEnd) endOffset = length;
        int first = table.ParagraphAt(offset), last = table.ParagraphAt(endOffset);
        for (int i = first; i <= last; i++)
        {
            DocxTableText.Paragraph paragraph = table.Paragraphs[i];
            int from = i == first ? offset - paragraph.TextStart : 0, to = i == last ? endOffset - paragraph.TextStart : paragraph.TextLength;
            bool isWhole = from == 0 && to == paragraph.TextLength;
            if (i < last || toEnd || isWhole && to > 0 && paragraph.Cell != table.Paragraphs[first].Cell) to = int.MaxValue;
            string held = table.XmlOf(paragraph), edited = edit(held, from, to, isWhole);
            if (!string.Equals(held, edited, StringComparison.Ordinal)) replacements.Add((paragraph.Start, paragraph.End, edited));
        }
        return Splice(tableXml, replacements);
    }

    /// <summary>
    /// The same for an edit of whole paragraphs over a table already read (keepsCodes). Each paragraph with its place in <see cref="DocxTableText.Paragraphs"/>;
    /// <paramref name="more"/>: changes outside the paragraphs, asked for after the last one. A paragraph of a cell merged away has no place there: -1.
    /// </summary>
    public static string EditParagraphs(DocxTableText table, int offset, int endOffset, SelectedCells? cells, Func<int, string, string> edit, Func<List<(int Start, int End, string Xml)>> more)
    {
        if (table.Paragraphs.Count == 0) return table.Xml;
        bool isWhole = IsWhole(table, offset, endOffset);
        int first = isWhole ? 0 : table.ParagraphAt(offset);
        int last = isWhole || endOffset == int.MaxValue ? table.Paragraphs.Count - 1 : table.ParagraphAt(endOffset);
        var replacements = new List<(int start, int end, string xml)>();
        foreach ((int start, int end, int i) in cells is not null ? ParagraphsIn(table, cells) : Enumerable.Range(first, last - first + 1).Select(i => (table.Paragraphs[i].Start, table.Paragraphs[i].End, i)))
        {
            string held = table.Xml.Substring(start, end - start), edited = edit(i, held);
            if (!string.Equals(held, edited, StringComparison.Ordinal)) replacements.Add((start, end, edited));
        }
        List<(int, int, string)> besides = more();
        if (besides.Count > 0)
        {
            replacements.AddRange(besides);
            // what goes in at a place comes before what is replaced from there (a cell's first w:tcPr, its first paragraph)
            replacements.Sort((a, b) => a.start != b.start ? a.start.CompareTo(b.start) : a.end.CompareTo(b.end));
        }
        return Splice(table.Xml, replacements);
    }

    /// <summary>The range takes the whole table (not only the last rows of one: <see cref="DocxTableText.Table.RowsBefore"/>).</summary>
    private static bool IsWhole(DocxTableText table, int offset, int endOffset) => offset == 0 && endOffset == int.MaxValue && table.Root.RowsBefore == 0;

    /// <summary>
    /// The columns <see cref="GridOf"/> gives are those of w:tblGrid, whatever the rows not read here hold: a merge or a split of some rows needs no others. (A column without a
    /// width there takes one from a cell anywhere in the table.)
    /// </summary>
    public static bool HoldsColumns(DocxTableText.Table table) => table.Grid.TrueForAll(width => width > 0) && GridOf(table).Count == table.Grid.Count;

    /// <summary>Replacements in order, not overlapping; the same string for none.</summary>
    internal static string Splice(string xml, List<(int start, int end, string xml)> replacements)
    {
        if (replacements.Count == 0) return xml;
        var result = new StringBuilder(xml.Length + 256);
        int at = 0;
        foreach ((int start, int end, string text) in replacements)
        {
            result.Append(xml, at, start - at).Append(text);
            at = end;
        }
        return result.Append(xml, at, xml.Length - at).ToString();
    }

    /// <summary>
    /// A new table's XML. Cells: <c>w:tcW</c> in twips (as LibreOffice writes every cell, docxattributeoutput.cxx:5188-5190), one paragraph
    /// each with <paramref name="paragraphProperties"/>; w:tblW auto and w:tblLook 04A0 as Word 16 writes a new table (NOTES.md "Editing tables").
    /// </summary>
    /// <param name="styleId">The table style; null: the borders are written on the table itself.</param>
    public static string NewTable(string prefix, int rows, int columns, int widthTwips, string? styleId, bool isRightToLeft, string paragraphProperties, string look = "", int indentTwips = 0)
    {
        string p = prefix;
        var xml = new StringBuilder(NewTableHead(p, columns, widthTwips, styleId, isRightToLeft, indentTwips, out int[] widths));
        for (int row = 0; row < rows; row++)
        {
            xml.Append($"<{p}tr>");
            for (int column = 0; column < columns; column++)
                xml.Append($"<{p}tc><{p}tcPr><{p}tcW {p}w=\"{Number(widths[column])}\" {p}type=\"dxa\"/></{p}tcPr><{p}p>{paragraphProperties}<{p}r>{look}</{p}r></{p}p></{p}tc>");
            xml.Append($"</{p}tr>");
        }
        return xml.Append($"</{p}tbl>").ToString();
    }

    /// <summary>
    /// The same with the cells of a pasted table: over as many columns, merged down and as far in as there; <paramref name="contentOf"/> gets a cell and the width of its text. One that
    /// brings its own look (<see cref="DocxPastedTable.Properties"/>) has it, its rows' and its cells' too, and its columns' widths.
    /// </summary>
    /// <param name="styleOf">The document's id for the table style of that name; null: it has none.</param>
    public static string NewTable(string prefix, DocxPastedTable source, int widthTwips, string? styleId, bool isRightToLeft, Func<string, string?> styleOf, Func<DocxPastedCell, int, string> contentOf)
    {
        string p = prefix;
        int columns = source.Columns;
        var xml = new StringBuilder(NewTableHead(p, columns, widthTwips, styleId, isRightToLeft, 0, out int[] widths,
            source.Properties is null ? null : DocxPastedProperties.Read(source.Properties, "w:", styleOf), source.Widths is { } own && own.Length == columns ? own : null));
        // (the many cells of a spreadsheet have few looks)
        var looks = new Dictionary<string, List<(string Name, string Xml)>>();
        for (int i = 0; i < source.Rows.Length; i++)
        {
            DocxPastedRow row = source.Rows[i];
            if (row.Cells.Length == 0) continue;
            int column = row.Before, after = columns - row.Before - row.Cells.Sum(cell => cell.Span);
            string Out(string side, int count) => count == 0 ? "" : $"<{p}grid{side} {p}val=\"{Number(count)}\"/>";
            string Width(string side, int from, int count) => count == 0 ? "" : $"<{p}w{side} {p}w=\"{Number(widths.Skip(from).Take(count).Sum())}\" {p}type=\"dxa\"/>";
            xml.Append($"<{p}tr>");
            string rowLook = string.Concat(DocxPastedProperties.Read(row.Properties, "w:").Select(property => property.Xml));
            if (row.Before > 0 || after > 0 || rowLook.Length > 0)
                xml.Append($"<{p}trPr>{Out("Before", row.Before)}{Out("After", after)}{Width("Before", 0, row.Before)}{Width("After", columns - after, after)}{rowLook}</{p}trPr>");
            foreach (DocxPastedCell cell in row.Cells)
            {
                int width = widths.Skip(column).Take(cell.Span).Sum();
                string merge = cell.IsCovered && IsAt(i - 1, column, covered: null) ? $"<{p}vMerge/>" : IsAt(i + 1, column, covered: true) ? $"<{p}vMerge {p}val=\"restart\"/>" : "";
                if (!looks.TryGetValue(cell.Properties ?? "", out List<(string Name, string Xml)>? look)) looks[cell.Properties ?? ""] = look = DocxPastedProperties.Read(cell.Properties, "w:");
                string ownWidth = look.Find(property => property.Name == "tcW").Xml ?? $"<{p}tcW {p}w=\"{Number(width)}\" {p}type=\"dxa\"/>";
                xml.Append($"<{p}tc><{p}tcPr>{ownWidth}{(cell.Span > 1 ? $"<{p}gridSpan {p}val=\"{Number(cell.Span)}\"/>" : "")}{merge}{string.Concat(look.Where(property => property.Name != "tcW").Select(property => property.Xml))}</{p}tcPr>{contentOf(cell, Math.Max(0, width - 2 * CellMarginTwips))}</{p}tc>");
                column += cell.Span;
            }
            xml.Append($"</{p}tr>");
        }
        return xml.Append($"</{p}tbl>").ToString();

        // whether a cell of that row begins at the column
        bool IsAt(int row, int column, bool? covered)
        {
            if (row < 0 || row >= source.Rows.Length) return false;
            int at = source.Rows[row].Before;
            foreach (DocxPastedCell cell in source.Rows[row].Cells)
            {
                if (at == column) return covered is null || cell.IsCovered == covered;
                at += cell.Span;
            }
            return false;
        }
    }

    /// <summary>A new table's start, properties and grid.</summary>
    /// <param name="own">A pasted one's own properties, in place of a new table's.</param>
    /// <param name="ownWidths">Its columns' widths.</param>
    private static string NewTableHead(string prefix, int columns, int widthTwips, string? styleId, bool isRightToLeft, int indentTwips, out int[] widths, List<(string Name, string Xml)>? own = null, int[]? ownWidths = null)
    {
        string p = prefix;
        var xml = new StringBuilder();
        xml.Append($"<{p}tbl><{p}tblPr>");
        if (own is not null)
        {
            // (w:tblW is there in every table Word writes)
            int at = own.FindIndex(property => property.Name is "tblW" or "jc" or "tblCellSpacing" or "tblInd" or "tblBorders" or "shd" or "tblLayout" or "tblCellMar" or "tblLook" or "tblCaption" or "tblDescription");
            if (at < 0 || own[at].Name != "tblW") own.Insert(at < 0 ? own.Count : at, ("tblW", $"<{p}tblW {p}w=\"0\" {p}type=\"auto\"/>"));
            xml.Append(string.Concat(own.Select(property => property.Xml))).Append($"</{p}tblPr><{p}tblGrid>");
        }
        else AppendNewLook();
        widths = new int[columns];
        for (int column = 0; column < columns; column++)
        {
            // the twips left over by the division spread over the columns: their sum is the width
            widths[column] = ownWidths is not null ? Math.Min(DocxPastedProperties.MostTwips, Math.Max(1, ownWidths[column])) : Math.Max(1, (int)((long)widthTwips * (column + 1) / columns - (long)widthTwips * column / columns));
            xml.Append($"<{p}gridCol {p}w=\"{Number(widths[column])}\"/>");
        }
        return xml.Append($"</{p}tblGrid>").ToString();

        void AppendNewLook()
        {
            if (styleId is not null) xml.Append($"<{p}tblStyle {p}val=\"{DocxEditXmlText.EscapeAttribute(styleId)}\"/>");
            if (isRightToLeft) xml.Append($"<{p}bidiVisual/>");
            xml.Append($"<{p}tblW {p}w=\"0\" {p}type=\"auto\"/>");
            if (indentTwips > 0) xml.Append($"<{p}tblInd {p}w=\"{Number(indentTwips)}\" {p}type=\"dxa\"/>");
            if (styleId is null) xml.Append(GridBorders(p)).Append(CellMargins(p));
            xml.Append($"<{p}tblLook {p}val=\"04A0\" {p}firstRow=\"1\" {p}lastRow=\"0\" {p}firstColumn=\"1\" {p}lastColumn=\"0\" {p}noHBand=\"0\" {p}noVBand=\"1\"/></{p}tblPr><{p}tblGrid>");
        }
    }

    /// <summary>
    /// The paragraph's own page break before moves to the table put before it (LibreOffice, sw/source/core/docnode/ndtbl.cxx SwDoc::InsertTable: "Move the hard
    /// PageDesc/PageBreak Attributes if needed"), and a table's is written on its first paragraph (sw/source/filter/ww8/wrtw8nds.cxx MSWordExportBase::OutputTextNode, isFirstInTable).
    /// Word leaves it on the paragraph and puts it in every cell too: each row on a page of its own. In a cell only what is <see cref="IsFirstInTable"/> has one to move: the break of the table around it
    /// (ndtbl.cxx lcl_transferTableBreaks), which the file has on the same paragraph; another paragraph there keeps its own.
    /// </summary>
    public static (string Table, string Paragraph) WithPageBreakOf(string paragraphXml, string tableXml)
    {
        string xml = paragraphXml.TrimStart(), prefix = DocxParagraphPropertyXml.PrefixOf(xml);      // the body's whitespace before a block stays before the paragraph
        if (!HasPageBreak(xml)) return (tableXml, paragraphXml);
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(tableXml);
        int open = tags.FindIndex(tag => tag.LocalName == "p" && tag.Prefix == prefix), start = tags[open].Start, end = tags[DocxEditXmlTags.CloseOf(tags, open)].End;
        string first = DocxParagraphPropertyXml.SetChild(tableXml.Substring(start, end - start), "pageBreakBefore", $"<{prefix}pageBreakBefore/>");
        return (tableXml.Substring(0, start) + first + tableXml.Substring(end), paragraphXml.Substring(0, paragraphXml.Length - xml.Length) + DocxParagraphPropertyXml.SetChild(xml, "pageBreakBefore", null));
    }

    /// <summary>Whether the paragraph has a page break before of its own.</summary>
    private static bool HasPageBreak(string paragraphXml) => DocxParagraphPropertyXml.Child(paragraphXml, "pageBreakBefore") is { } pageBreak
        && !(DocxParagraphPropertyXml.Attribute(pageBreak, DocxParagraphPropertyXml.PrefixOf(paragraphXml) + "val") is { } value && !DocxOnOff.IsOn(value));

    /// <summary>Whether the paragraph is the first thing in the first cell of its table.</summary>
    public static bool IsFirstInTable(DocxTableText table, DocxTableText.Paragraph paragraph) =>
        IsFirstCell(paragraph.Cell) && ReferenceEquals(table.Paragraphs[paragraph.Cell.Row.Table.FirstParagraph], paragraph);
    public static bool IsFirstCell(DocxTableText.Cell cell) => cell.Row.Table is { RowsBefore: 0 } own && ReferenceEquals(own.Rows[0], cell.Row) && ReferenceEquals(cell.Row.Cells[0], cell);

    private static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);

    /// <summary>Single 1/2 pt lines (w:sz in eighths of a point) around and between the cells: Word's "Table Grid".</summary>
    private static string GridBorders(string p) => $"<{p}tblBorders>" + string.Concat(new[] { "top", "left", "bottom", "right", "insideH", "insideV" }
        .Select(side => $"<{p}{side} {p}val=\"single\" {p}sz=\"4\" {p}space=\"0\" {p}color=\"auto\"/>")) + $"</{p}tblBorders>";

    /// <summary>Word's default cell margins, 0.08" (108 twips) left and right ("Normal Table", as Word 16 writes it).</summary>
    private static string CellMargins(string p) => $"<{p}tblCellMar><{p}top {p}w=\"0\" {p}type=\"dxa\"/><{p}left {p}w=\"108\" {p}type=\"dxa\"/><{p}bottom {p}w=\"0\" {p}type=\"dxa\"/><{p}right {p}w=\"108\" {p}type=\"dxa\"/></{p}tblCellMar>";
    public const int CellMarginTwips = 108;

    /// <summary>A table put into the cell holding <paramref name="offset"/>: the new block XML, where its first cell's text starts, and the block read again.</summary>
    /// <param name="newTable">The table's XML for the width its cell leaves (twips; 0 when the cell's width is not known) and the paragraph it goes into.</param>
    /// <param name="isCaretAfter">The place is in the paragraph after the table instead.</param>
    public static (string Xml, int CaretOffset, DocxTableText Made) InsertNested(DocxTableText table, int offset, Func<int, string, int, string> newTable, int? places = null, bool isCaretAfter = false)
    {
        DocxTableText.Paragraph paragraph = table.Paragraphs[table.ParagraphAt(offset)];
        string held = table.XmlOf(paragraph);
        DocxTableText.Cell cell = paragraph.Cell;
        bool followsTable = FollowsTable(table, paragraph);
        string put = newTable(InnerWidthOf(cell), held, offset - paragraph.TextStart);
        if (IsFirstInTable(table, paragraph) && IsAtStart(held, offset - paragraph.TextStart, places)) (put, held) = WithPageBreakOf(held, put);
        string inserted = AtPlace(held, offset - paragraph.TextStart, put, followsTable, out int tableAt, places);
        string xml = Splice(table.Xml, [(paragraph.Start, paragraph.End, inserted)]);
        int tableStart = paragraph.Start + tableAt;
        DocxTableText edited = DocxTableText.Read(xml);
        _ = edited.Text;
        DocxTableText.Table made = edited.Tables.First(t => t.Start == tableStart);
        return (xml, edited.Paragraphs[isCaretAfter ? made.LastParagraph + 1 : made.FirstParagraph].TextStart, edited);
    }

    /// <summary>The width of a cell's text in twips; 0: not known.</summary>
    internal static int InnerWidthOf(DocxTableText.Cell cell) =>
        Math.Max(0, (cell.WidthTwips > 0 ? cell.WidthTwips : cell.Row.Table.Grid.Skip(cell.Column).Take(cell.Span).Sum()) - 2 * CellMarginTwips);

    /// <summary>Whether a place is the paragraph's start: none of what has no length there is before it (<see cref="DocxParagraphEdit.PlacesBefore"/>).</summary>
    public static bool IsAtStart(string paragraphXml, int offset, int? places) => offset == 0 && (places is not > 0 || DocxRangeContent.PlaceCount(paragraphXml, 0) == 0);

    /// <summary>The paragraph with a table at <paramref name="offset"/> of its text: before it at its start, else between its two halves.</summary>
    /// <param name="followsTable">A table stands right before the paragraph: an empty paragraph goes between the two.</param>
    /// <param name="tableAt">Where the table starts in the result.</param>
    public static string AtPlace(string paragraphXml, int offset, string tableXml, bool followsTable, out int tableAt, int? places = null)
    {
        if (IsAtStart(paragraphXml, offset, places))
        {
            string between = followsTable ? EmptyParagraphLike(paragraphXml) : "";
            tableAt = between.Length;
            return between + tableXml + paragraphXml;
        }
        (string first, string second) = places is null ? DocxParagraphEditor.SplitAt(paragraphXml, offset)
            : DocxParagraphEditor.ReplaceRange([paragraphXml], offset, offset, ["", ""], places: new(places, places)) is var halves ? (halves[0], halves[1]) : default;
        tableAt = first.Length;
        return first + tableXml + second;
    }

    public static bool OnlyEmptyMarkup(string xml) => DocxEditXmlTags.Read(xml).All(tag => DocxTableText.IsEmptyMarkup(tag.LocalName));

    /// <summary>An empty paragraph with the paragraph's properties (no section break) and its last run's formatting, as Enter at its end makes it.</summary>
    public static string EmptyParagraphLike(string paragraphXml)
    {
        string prefix = DocxParagraphPropertyXml.PrefixOf(paragraphXml);
        try
        {
            string empty = DocxParagraphEditor.SplitAt(paragraphXml, DocxParagraphEditor.Text(paragraphXml).Length).second;
            // content without length after the last text (a bookmark's end, ...) is not repeated
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(empty);
            var kept = new StringBuilder(empty.Substring(0, tags[0].End));
            bool hasRun = false;
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            {
                bool isRun = tags[child].LocalName == "r";
                if (tags[child].LocalName != "pPr" && (!isRun || hasRun)) continue;
                hasRun |= isRun;
                string held = empty.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
                // a run's look alone: what it holds (a note's reference) is there once
                bool isNote = isRun && DocxEditXmlTags.Read(held).Exists(tag => tag.LocalName is "footnoteReference" or "endnoteReference");
                string? look = isRun ? DocxParagraphEditor.RunPropertiesOf(held) : null;
                kept.Append(isRun ? $"<{prefix}r>{(isNote ? DocxParagraphEditor.WithoutReferenceLook(look, prefix) : look)}</{prefix}r>" : held);
            }
            empty = kept.Append("</").Append(tags[0].Name).Append('>').ToString();
            foreach (string property in new[] { "sectPr", "cnfStyle", "pPrChange" }) empty = DocxParagraphPropertyXml.SetChild(empty, property, null);
            return empty;
        }
        catch (DocxEditRefusedException) { return $"<{prefix}p><{prefix}r></{prefix}r></{prefix}p>"; }      // a field or tracked change: nothing of it is copied
    }

    /// <summary>The innermost table holding the paragraph.</summary>
    public static DocxTableText.Table TableOf(DocxTableText table, int offset) => table.Paragraphs[table.ParagraphAt(offset)].Cell.Row.Table;

    /// <summary>The row of <paramref name="inner"/> holding the place (through a table nested in one of its cells too).</summary>
    public static int RowOf(DocxTableText table, DocxTableText.Table inner, int offset)
    {
        DocxTableText.Cell? cell = table.Paragraphs[table.ParagraphAt(offset)].Cell;
        while (cell is not null && !ReferenceEquals(cell.Row.Table, inner)) cell = cell.Row.Table.Parent;
        return cell is null ? throw new DocxEditRefusedException("The selection reaches past the table.") : inner.Rows.IndexOf(cell.Row);
    }

    /// <summary>A nested table taken out of its cell; the place after it (the cell keeps a paragraph: CT_Tc ends with one).</summary>
    public static (string Xml, int CaretOffset) DeleteNested(DocxTableText table, DocxTableText.Table nested)
    {
        int next = nested.LastParagraph + 1;
        bool hasNext = next < table.Paragraphs.Count && ReferenceEquals(table.Paragraphs[next].Cell, nested.Parent);
        string kept = hasNext ? "" : $"<{table.Prefix}p><{table.Prefix}r></{table.Prefix}r></{table.Prefix}p>";
        string xml = Splice(table.Xml, [(nested.Start, nested.End, kept)]);
        DocxTableText edited = DocxTableText.Read(xml);
        _ = edited.Text;
        return (xml, edited.Paragraphs.First(paragraph => paragraph.Start >= nested.Start).TextStart);
    }

    /// <summary>
    /// A new row under row <paramref name="rowIndex"/> of <paramref name="inTable"/>, its cells those of that row: widths, spans, borders,
    /// each cell's paragraph and character formatting (LibreOffice Tab in the last cell: trvltbl.cxx:39-98 SwCursorShell::GoNextCell,
    /// bAppendLine -> SwDoc::InsertRow after the last line). A cell merged over the place stays merged (vMerge continues through the
    /// new row); a repeated header row is copied as one only over or between header rows. The caret's place: the new row's first drawn cell.
    /// </summary>
    public static (string Xml, int CaretOffset) InsertRowBelow(DocxTableText table, DocxTableText.Table inTable, int rowIndex) =>
        InsertRows(table, inTable, rowIndex, above: false, 1);

    /// <summary><paramref name="count"/> rows as <see cref="InsertRowBelow"/>'s, under the row or <paramref name="above"/> it; the caret's place in the first.</summary>
    public static (string Xml, int CaretOffset) InsertRows(DocxTableText table, DocxTableText.Table inTable, int rowIndex, bool above, int count)
    {
        if (inTable.HasWrappedRows) throw new DocxEditRefusedException("Rows in a content control are not edited yet.");
        DocxTableText.Row source = inTable.Rows[rowIndex];
        DocxTableText.Row? below = rowIndex + 1 < inTable.Rows.Count ? inTable.Rows[rowIndex + 1] : null;
        string p = table.Prefix, xml = table.Xml;
        var row = new StringBuilder(RowStart(table, source));
        if (source.PropertiesStart >= 0)
        {
            // a repeated header row stays one only among the header rows at the table's top: a row put over or between them is one too
            string properties = WithoutChildren(xml.Substring(source.PropertiesStart, source.PropertiesEnd - source.PropertiesStart), "cnfStyle", "ins", "del", "trPrChange");
            bool isHeader = above || below is { PropertiesStart: >= 0 } && DocxEditXmlTags.Read(xml.Substring(below.PropertiesStart, below.PropertiesEnd - below.PropertiesStart)).Exists(tag => tag.LocalName == "tblHeader");
            row.Append(isHeader ? properties : WithoutChildren(properties, "tblHeader"));
        }
        foreach (DocxTableText.Cell cell in source.Cells)
        {
            if (cell.IsDeleted) continue;
            bool isMerged = above ? cell.VerticalMerge == "continue" : below?.Cells.Any(other => other.Column == cell.Column && other.VerticalMerge == "continue") == true;
            row.Append($"<{p}tc>");      // (its w:id names one cell)
            string properties = cell.PropertiesStart < 0 ? "" : WithoutChildren(xml.Substring(cell.PropertiesStart, cell.PropertiesEnd - cell.PropertiesStart), "cnfStyle", "cellIns", "cellDel", "cellMerge", "tcPrChange");
            row.Append(SetCellProperty(properties, p, "vMerge", isMerged ? $"<{p}vMerge/>" : null));
            row.Append(EmptyCellContent(table, inTable, cell)).Append($"</{p}tc>");
        }
        row.Append($"</{p}tr>");
        int at = above ? source.Start : source.End;
        string edited = Splice(xml, [(at, at, string.Concat(Enumerable.Repeat(row.ToString(), count)))]);
        DocxTableText made = DocxTableText.Read(edited);
        _ = made.Text;
        DocxTableText.Paragraph? caret = made.Paragraphs.FirstOrDefault(paragraph => paragraph.Start >= at && paragraph.Cell.Row.Start == at)
                                         ?? made.Paragraphs.LastOrDefault(paragraph => paragraph.Start < at);
        return (edited, caret?.TextStart ?? 0);
    }

    /// <summary>A new row's start tag as another's, with that row's own exceptions to the table's borders, margins and layout (w:tblPrEx, before w:trPr: CT_Row).</summary>
    private static string RowStart(DocxTableText table, DocxTableText.Row source)
    {
        var start = new StringBuilder(DocxParagraphEditor.WithoutParagraphIds(table.Xml.Substring(source.Start, source.OpenEnd - source.Start)));
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(table.Xml.Substring(source.Start, source.End - source.Start));
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (tags[child].LocalName == "tblPrEx")
                start.Append(WithoutChildren(table.Xml.Substring(source.Start + tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start), "tblPrExChange"));
        return start.ToString();
    }

    /// <summary>
    /// A new cell's one empty paragraph, like the first of <paramref name="like"/> (of the cell it is merged into, when it draws none): its properties and its mark's look, nothing of its
    /// content. LibreOffice swtable.cxx InsTableBox -> ndtbl.cxx SwNodes::InsBoxen: a new text node with that paragraph's style and own attributes, the mark's look
    /// (RES_PARATR_LIST_AUTOFMT; DomainMapper_Impl.cxx finishParagraph, "ListAutoFormat") put among them; the look of its runs is not. What stands for one paragraph or one author alone is left out: a
    /// section's end, a page break before (LibreOffice takes it over), tracked changes, the conditions of its place in the table.
    /// </summary>
    private static string EmptyCellContent(DocxTableText table, DocxTableText.Table inTable, DocxTableText.Cell like)
    {
        DocxTableText.Cell? drawn = like.IsDrawn ? like : inTable.Rows.TakeWhile(row => row.Start < like.Start).SelectMany(row => row.Cells)
            .LastOrDefault(cell => cell.Column == like.Column && cell.IsDrawn);
        DocxTableText.Paragraph? paragraph = drawn is null ? null : table.Paragraphs.FirstOrDefault(candidate => ReferenceEquals(candidate.Cell, drawn));
        return paragraph is null ? $"<{table.Prefix}p><{table.Prefix}r></{table.Prefix}r></{table.Prefix}p>" : EmptyParagraphOf(table.XmlOf(paragraph));
    }

    private static string EmptyParagraphOf(string paragraphXml)
    {
        string p = DocxParagraphPropertyXml.PrefixOf(paragraphXml), properties = DocxParagraphMark.PropertiesOf(paragraphXml);
        string? look = DocxParagraphMark.LookOf(properties);
        string empty = $"<{p}p>{DocxParagraphMark.SetLook(properties, p, look)}<{p}r>{look}</{p}r></{p}p>";
        if (DocxParagraphPropertyXml.Child(empty, "numPr") is { } list) empty = DocxParagraphPropertyXml.SetChild(empty, "numPr", WithoutChildren(list, "ins", "numberingChange"));
        foreach (string own in new[] { "pageBreakBefore", "sectPr", "cnfStyle", "pPrChange" }) empty = DocxParagraphPropertyXml.SetChild(empty, own, null);
        return empty;
    }

    /// <summary>CT_TcPrBase's order, then tcPrChange (ECMA-376 wml.xsd).</summary>
    private static readonly string[] CellPropertyOrder =
        ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange"];

    /// <summary>A w:tcPr ("" for none) with one property set at its place, or removed (null).</summary>
    public static string SetCellProperty(string tcPr, string p, string localName, string? element)
    {
        if (tcPr.Length == 0) return element is null ? "" : $"<{p}tcPr>{element}</{p}tcPr>";
        tcPr = WithoutChildren(tcPr, localName);
        if (element is null) return tcPr;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(tcPr);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return $"<{p}tcPr>{element}</{p}tcPr>";
        int rank = Array.IndexOf(CellPropertyOrder, localName);
        int at = tags[DocxEditXmlTags.CloseOf(tags, 0)].Start;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (Array.IndexOf(CellPropertyOrder, tags[child].LocalName) > rank) { at = tags[child].Start; break; }
        return tcPr.Insert(at, element);
    }

    /// <summary>The element without its direct children of these local names.</summary>
    internal static string WithoutChildren(string xml, params string[] localNames)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return xml;
        var removed = new List<(int start, int end, string xml)>();
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (Array.IndexOf(localNames, tags[child].LocalName) >= 0) removed.Add((tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End, ""));
        return Splice(xml, removed);
    }
}
