namespace FastDocView.Docx;

/// <summary>
/// One change an edit made in a block's text: <paramref name="Length"/> characters at <paramref name="Offset"/> became <paramref name="Text"/>. Several changes of one edit are in order, apart from
/// one another, and all count by the text before the edit (VS Code pieceTreeTextBuffer.ts _doApplyEdits tells one IModelContentChange for each edited range, last first, for the same reason).
/// </summary>
/// <param name="IsBehind">Rows put in after a cell: a caret at the end of that cell stays in it.</param>
/// <param name="PlacesBefore">How many of what stands in the text without a length (a picture, a note's mark) are before its start there (<see cref="DocxParagraphEdit.PlacesBefore"/>).</param>
/// <param name="EndPlacesBefore">The same at its end.</param>
/// <param name="Things">How many such were put in at the end of <paramref name="Text"/>.</param>
public readonly record struct DocxCellsTextChange(int Offset, int Length, string Text, bool IsBehind = false, int PlacesBefore = 0, int EndPlacesBefore = 0, int Things = 0);

/// <summary>What an edit of a table did to its text, cell by cell: the marks between the cells stay, and so does the text of every cell the edit left alone.</summary>
internal static partial class DocxTableEditor
{
    /// <summary>The changes that make <paramref name="after"/> of <paramref name="before"/>, by the text of <paramref name="before"/> moved by <paramref name="textStart"/>; null: other cells, not only other text and rows more.</summary>
    /// <param name="place">The edit was at one place of one cell, from here to there; null: of cells.</param>
    /// <param name="places">On which side of what stands without a length at those two places.</param>
    public static List<DocxCellsTextChange>? TextChanges(DocxTableText before, DocxTableText after, int textStart, (int From, int To)? place = null, DocxRangePlaces places = default)
    {
        string was = before.Text, now = after.Text;
        if (place is var (from, to))
        {
            int kept = was.Length - to;
            if (now.Length >= from + kept && string.CompareOrdinal(was, 0, now, 0, from) == 0 && string.CompareOrdinal(was, to, now, now.Length - kept, kept) == 0)
                return [new DocxCellsTextChange(textStart + from, to - from, now.Substring(from, now.Length - kept - from), PlacesBefore: places.Start ?? 0, EndPlacesBefore: places.End ?? (from == to ? places.Start ?? 0 : 0))];
        }
        var changes = new List<DocxCellsTextChange>();
        return OfTable(before.Root, after.Root) ? changes : null;

        // paragraphs of a cell from the start of the first to the end of the last
        void TellWhole((DocxTableText.Table? Table, int First, int Last) old, (DocxTableText.Table? Table, int First, int Last) made)
        {
            (int start, int end) = SpanOf(before, old);
            (int madeStart, int madeEnd) = SpanOf(after, made);
            List<(int Paragraph, int Position)> things = ThingsOf(before, old), madeThings = ThingsOf(after, made);
            if (end - start == madeEnd - madeStart && string.CompareOrdinal(was, start, now, madeStart, end - start) == 0 && things.SequenceEqual(madeThings)) return;
            changes.Add(new DocxCellsTextChange(textStart + start, end - start, now.Substring(madeStart, madeEnd - madeStart), EndPlacesBefore: AtEnd(before, old.Last, things), Things: AtEnd(after, made.Last, madeThings)));

            int AtEnd(DocxTableText table, int last, List<(int Paragraph, int Position)> held) => held.Count(thing => thing == (last - (ReferenceEquals(table, before) ? old.First : made.First), table.Paragraphs[last].TextLength));
        }

        // from behind paragraph `old` to the end of paragraph `oldLast`
        void TellBehind(int old, int oldLast, int made, int madeLast, bool isBehind = false)
        {
            int start = before.Paragraphs[old].TextEnd, madeStart = after.Paragraphs[made].TextEnd, end = before.Paragraphs[oldLast].TextEnd, madeEnd = after.Paragraphs[madeLast].TextEnd;
            if (end - start == madeEnd - madeStart && string.CompareOrdinal(was, start, now, madeStart, end - start) == 0) return;
            changes.Add(new DocxCellsTextChange(textStart + start, end - start, now.Substring(madeStart, madeEnd - madeStart), isBehind, PlacesAtEnd(before, old), PlacesAtEnd(before, oldLast), madeLast == made ? 0 : PlacesAtEnd(after, madeLast)));
        }

        bool OfTable(DocxTableText.Table old, DocxTableText.Table made)
        {
            if (made.Rows.Count < old.Rows.Count) return false;
            (int Old, int Made) end = (-1, -1);      // the last paragraphs of the rows that were there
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
                    end = (parts[parts.Count - 1].Last, othersParts[othersParts.Count - 1].Last);
                }
            }
            if (made.Rows.Count == old.Rows.Count) return true;
            int last = after.FirstParagraphAfter(made.Rows[made.Rows.Count - 1].End) - 1;
            if (end.Old < 0 || last < 0) return false;
            TellBehind(end.Old, end.Old, end.Made, last, isBehind: true);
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
                else TellWhole(old[same], made[same]);
                same++;
            }
            if (same == old.Count && same == made.Count) return;
            (int oldLast, int madeLast) = (old[old.Count - 1].Last, made[made.Count - 1].Last);
            if (same == 0) TellWhole((null, old[0].First, oldLast), (null, made[0].First, madeLast));
            else TellBehind(old[same - 1].Last, oldLast, made[same - 1].Last, madeLast);
        }
    }

    private static (int Start, int End) SpanOf(DocxTableText table, (DocxTableText.Table? Table, int First, int Last) part) => (table.Paragraphs[part.First].TextStart, table.Paragraphs[part.Last].TextEnd);

    /// <summary>What stands without a length in the paragraphs of <paramref name="part"/>: the paragraph, counted from the first of them, and the place in its text.</summary>
    private static List<(int Paragraph, int Position)> ThingsOf(DocxTableText table, (DocxTableText.Table? Table, int First, int Last) part)
    {
        var things = new List<(int, int)>();
        for (int i = part.First; i <= part.Last; i++)
        {
            string xml = table.XmlOf(table.Paragraphs[i]);
            if (!DocxRangeContent.MayBeMarkedForDrawing(System.Text.Encoding.UTF8.GetBytes(xml))) continue;
            DocxNoteFields.TakenFrom(ref xml);
            foreach (DocxRangeContent.Item item in DocxRangeContent.Items(xml)) if (item.HasPlace) things.Add((i - part.First, item.Position));
        }
        return things;
    }

    private static int PlacesAtEnd(DocxTableText table, int paragraph) => ThingsOf(table, (null, paragraph, paragraph)).Count(thing => thing.Position == table.Paragraphs[paragraph].TextLength);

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
