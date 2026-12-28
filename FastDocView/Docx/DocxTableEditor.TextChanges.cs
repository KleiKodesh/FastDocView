namespace FastDocView.Docx;

/// <summary>
/// One change an edit made in a block's text: <paramref name="Length"/> characters at <paramref name="Offset"/> became <paramref name="Text"/>. Several changes of one edit are in order, apart from
/// one another, and all count by the text before the edit (VS Code pieceTreeTextBuffer.ts _doApplyEdits tells one IModelContentChange for each edited range, last first, for the same reason).
/// </summary>
/// <param name="IsBehind">Rows put in after a cell: a caret at the end of that cell stays in it.</param>
public readonly record struct DocxCellsTextChange(int Offset, int Length, string Text, bool IsBehind = false);

/// <summary>What an edit of a table did to its text, cell by cell: the marks between the cells stay, and so does the text of every cell the edit left alone.</summary>
internal static partial class DocxTableEditor
{
    /// <summary>The changes that make <paramref name="after"/> of <paramref name="before"/>, by the text of <paramref name="before"/> moved by <paramref name="textStart"/>; null: other cells, not only other text and rows more.</summary>
    /// <param name="place">The edit was at one place of one cell, from here to there; null: of cells.</param>
    public static List<DocxCellsTextChange>? TextChanges(DocxTableText before, DocxTableText after, int textStart, (int From, int To)? place = null)
    {
        string was = before.Text, now = after.Text;
        if (place is var (from, to))
        {
            int kept = was.Length - to;
            if (now.Length >= from + kept && string.CompareOrdinal(was, 0, now, 0, from) == 0 && string.CompareOrdinal(was, to, now, now.Length - kept, kept) == 0)
                return [new DocxCellsTextChange(textStart + from, to - from, now.Substring(from, now.Length - kept - from))];
        }
        var changes = new List<DocxCellsTextChange>();
        return OfTable(before.Root, after.Root) ? changes : null;

        void Tell((int Start, int End) old, (int Start, int End) made, bool isBehind = false)
        {
            int length = old.End - old.Start;
            if (length == made.End - made.Start && string.CompareOrdinal(was, old.Start, now, made.Start, length) == 0) return;
            changes.Add(new DocxCellsTextChange(textStart + old.Start, length, now.Substring(made.Start, made.End - made.Start), isBehind));
        }

        bool OfTable(DocxTableText.Table old, DocxTableText.Table made)
        {
            if (made.Rows.Count < old.Rows.Count) return false;
            (int Old, int Made) end = (-1, -1);
            for (int i = 0; i < old.Rows.Count; i++)
            {
                List<DocxTableText.Cell> cells = old.Rows[i].Cells, others = made.Rows[i].Cells;
                if (cells.Count != others.Count) return false;
                for (int k = 0; k < cells.Count; k++)
                {
                    if (cells[k].IsDrawn != others[k].IsDrawn) return false;
                    if (!cells[k].IsDrawn) continue;
                    List<(DocxTableText.Table? Table, int First, int Last)> parts = PartsOf(before, cells[k]), othersParts = PartsOf(after, others[k]);
                    if (parts.Count == 0 && othersParts.Count == 0) continue;
                    if (parts.Count == 0 || othersParts.Count == 0) return false;
                    OfCell(parts, othersParts);
                    end = (before.Paragraphs[parts[parts.Count - 1].Last].TextEnd, after.Paragraphs[othersParts[othersParts.Count - 1].Last].TextEnd);
                }
            }
            if (made.Rows.Count == old.Rows.Count) return true;
            int last = after.FirstParagraphAfter(made.Rows[made.Rows.Count - 1].End) - 1;
            if (end.Old < 0 || last < 0) return false;
            Tell((end.Old, end.Old), (end.Made, after.Paragraphs[last].TextEnd), isBehind: true);
            return true;
        }

        // the paragraphs beside one another and the tables among them, one by one as far as they are of the same kind; the rest as one
        void OfCell(List<(DocxTableText.Table? Table, int First, int Last)> old, List<(DocxTableText.Table? Table, int First, int Last)> made)
        {
            int same = 0;
            while (same < old.Count && same < made.Count && old[same].Table is null == made[same].Table is null)
            {
                if (old[same].Table is { } table)
                {
                    int told = changes.Count;
                    if (!OfTable(table, made[same].Table!)) { changes.RemoveRange(told, changes.Count - told); break; }      // (another table in its place)
                }
                else Tell(SpanOf(before, old[same]), SpanOf(after, made[same]));
                same++;
            }
            if (same == old.Count && same == made.Count) return;
            (int oldEnd, int madeEnd) = (SpanOf(before, old[old.Count - 1]).End, SpanOf(after, made[made.Count - 1]).End);
            if (same == 0) Tell((SpanOf(before, old[0]).Start, oldEnd), (SpanOf(after, made[0]).Start, madeEnd));
            else Tell((SpanOf(before, old[same - 1]).End, oldEnd), (SpanOf(after, made[same - 1]).End, madeEnd));
        }
    }

    private static (int Start, int End) SpanOf(DocxTableText table, (DocxTableText.Table? Table, int First, int Last) part) => (table.Paragraphs[part.First].TextStart, table.Paragraphs[part.Last].TextEnd);

    /// <summary>What a cell holds, in order: its own paragraphs that stand beside one another, and each table among them, as the drawn paragraphs from the first to the last.</summary>
    private static List<(DocxTableText.Table? Table, int First, int Last)> PartsOf(DocxTableText table, DocxTableText.Cell cell)
    {
        var parts = new List<(DocxTableText.Table?, int, int)>();
        for (int i = table.FirstParagraphAfter(cell.Start), end = table.FirstParagraphAfter(cell.End); i < end;)
        {
            int first = i;
            DocxTableText.Cell holder = table.Paragraphs[i].Cell;
            if (ReferenceEquals(holder, cell))
            {
                while (i < end && ReferenceEquals(table.Paragraphs[i].Cell, cell)) i++;
                parts.Add((null, first, i - 1));
                continue;
            }
            while (!ReferenceEquals(holder.Row.Table.Parent, cell)) holder = holder.Row.Table.Parent!;
            DocxTableText.Table inner = holder.Row.Table;
            while (i < end && table.Paragraphs[i].Start < inner.End) i++;
            parts.Add((inner, first, i - 1));
        }
        return parts;
    }
}
