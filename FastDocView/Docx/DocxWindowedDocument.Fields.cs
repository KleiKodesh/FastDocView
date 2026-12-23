using System.Text;
using System.Xml.Linq;
using FastDocView.DocxHtml;
using FastDocView.Fields;

namespace FastDocView.Docx;

/// <summary>Putting fields and captions in (<see cref="DocxInsertField"/>, <see cref="DocxInsertCaption"/>): one splice of the blocks they touch, one undo step.</summary>
public sealed partial class DocxWindowedDocument
{
    private DocxEditOutcome InsertFieldLocked(DocxLiveBody live, int blockIndex, DocxInsertField insert)
    {
        WordFieldInstruction instruction = WordFieldInstruction.Parse(insert.Code);
        if (insert.Result is null && !WordFieldEvaluator.IsCounted(instruction.Name)) throw new ArgumentException($"A {instruction.Name} field is not counted: its result is given with it.", nameof(insert));
        // refused before the selection goes
        try { DocxFieldWriter.Complex("w:", insert.Code, insert.Result ?? ""); }
        catch (ArgumentException exception) { throw new DocxEditRefusedException(exception.Message); }
        bool replaces = insert.EndBlock >= 0 && (insert.EndBlock != blockIndex || insert.EndOffset != insert.Offset);
        if (replaces) ReplaceRangeLocked(live, blockIndex, insert.Offset, insert.EndBlock, insert.EndOffset, [""], null);
        try
        {
            string current = CurrentBlockXmlLocked(blockIndex);
            string result = insert.Result ?? "";
            string In(string paragraphXml, int offset, string before)
            {
                if (DocxNestedPlace.IsSided(offset)) return DocxNestedPlaces.At(paragraphXml, offset, 0, (xml, at) => [In(xml, at, before)])[0];
                (string first, string second, string prefix, string? look) = DocxFieldEditor.Cut(paragraphXml, offset);
                if (insert.Result is null) result = CountedResultLocked(blockIndex, before + first, instruction);
                return first + DocxFieldWriter.Complex(prefix, insert.Code, result, look) + second;
            }
            string edited;
            if (IsTableLocked(blockIndex))
            {
                DocxTableText table = DocxTableText.Read(current);
                DocxTableText.Paragraph paragraph = table.Paragraphs[table.ParagraphAt(insert.Offset)];
                string before = current.Substring(0, paragraph.Start);
                edited = before + In(table.XmlOf(paragraph), insert.Offset - paragraph.TextStart, before) + current.Substring(paragraph.End);
            }
            else edited = In(current, insert.Offset, "");
            SpliceBlocksLocked(live, blockIndex, blockIndex, edited, continuesStep: replaces, joinable: false);
            return new DocxEditOutcome(true) { CaretBlock = blockIndex, CaretOffset = DocxNestedPlace.OffsetOf(insert.Offset) + result.Length };
        }
        catch when (replaces)
        {
            UndoOrRedoLocked(live, live.NextUndo, undo: true, live.Undo);      // the selection comes back
            throw;
        }
    }

    /// <summary>
    /// What a counted field shows where <paramref name="xmlBefore"/> (the block's XML up to it) ends: the counters as the block starts (the
    /// index's), moved on by the fields and headings in that XML as the index pass reads them, then by the field itself.
    /// </summary>
    private string CountedResultLocked(int blockIndex, string xmlBefore, WordFieldInstruction instruction)
    {
        var scanner = new DocxBodyBlockScanner(_parts.CreateListLabeller(), _parts.Styles.HeadingLevelOf, _parts.Compatibility, _parts.HeaderFooterPartOf);
        scanner.SeedAtBodyLevel(0);
        byte[] bytes = Encoding.UTF8.GetBytes(xmlBefore);
        scanner.Feed(bytes, bytes.Length);
        WordFieldSequenceCounters counters = WordFieldSequenceCounters.Deserialize(_index!.CountersAt(blockIndex));
        foreach (WordFieldCount count in scanner.Counts) counters.Apply(count);
        return WordFieldEvaluator.Compute(instruction, new WordFieldContext(), WordFieldEvaluator.Count(instruction, counters)).Text ?? "";
    }

    /// <summary>
    /// Counts on from the last edit for about <paramref name="milliseconds"/> and adds the blocks whose counted fields show another number now to
    /// the ranges the host draws again, those next to the edit first; ends where the counters are as they were. LibreOffice updates its
    /// number fields when idle too (sw/source/core/layout/layact.cxx SwLayIdle, DocumentFieldsManager::UpdateExpFields). Returns whether more remain.
    /// </summary>
    private bool CountOnLocked(double milliseconds, DocxCompactBlockTable table)
    {
        if (_index?.Records is not { NumbersToTell: { } waiting } records) return false;
        var (from, shown, now) = waiting;
        long began = System.Diagnostics.Stopwatch.GetTimestamp();
        var changed = new List<(int, int)>();
        int last = -1, done = 0;
        bool isAlike = false;
        foreach (var (block, count) in records.CountsFrom(from))
        {
            if (done > 0 && done % 64 == 0 && (System.Diagnostics.Stopwatch.GetTimestamp() - began) * 1000.0 / System.Diagnostics.Stopwatch.Frequency > milliseconds) break;
            done++;
            int number = now.Apply(count);
            bool isSame = shown is not null && shown.Apply(count) == number;
            if (!isSame && count.Kind != WordFieldCount.CountKind.Heading && block != last) changed.Add((last = block, 1));
            if (isSame && shown!.IsSameAs(now)) { isAlike = true; break; }
        }
        table.AddPendingChanged(changed);
        from += done;
        records.NumbersToTell = isAlike || from >= records.Total.Counts ? null : (from, shown, now);
        return records.NumbersToTell is not null;
    }

    private DocxEditOutcome InsertCaptionLocked(DocxLiveBody live, int blockIndex, DocxInsertCaption insert)
    {
        insert.ThrowIfInvalid();
        string? found = _styles.ParagraphStyleIdByName(DocxFieldEditor.CaptionStyleName);
        string freeId = "Caption";
        for (int number = 1; found is null && _styles.StyleTypeOf(freeId) is not null; number++) freeId = "Caption" + number;
        (string? styleId, XElement? added) = ResolveParagraphStyleLocked(DocxFieldEditor.CaptionStyleName, found is null ? DocxFieldEditor.CaptionStyle(freeId, _styles.DefaultParagraphStyleId) : null);
        if (added is not null) _styles.AddStyle(added);        // known while the caption is drawn and indexed
        try
        {
            string current = CurrentBlockXmlLocked(blockIndex);
            int caretBlock = blockIndex, caretOffset = insert.Offset;
            string CaptionBeside(string paragraphXml, string before, bool keepsWithNext)
            {
                string prefix = DocxParagraphPropertyXml.PrefixOf(paragraphXml);
                bool isRightToLeft = CellParagraphOf(paragraphXml).IsRightToLeft;
                string bidi = isRightToLeft == _styles.ResolveParagraphStyle(styleId).IsRightToLeft ? "" : isRightToLeft ? $"<{prefix}bidi/>" : $"<{prefix}bidi {prefix}val=\"0\"/>";
                string number = insert.Code is { } code ? CountedResultLocked(blockIndex, before, WordFieldInstruction.Parse(code)) : "";
                return DocxFieldEditor.CaptionParagraph(prefix, insert, styleId, keepsWithNext, bidi, number);
            }
            string edited;
            if (IsTableLocked(blockIndex))
            {
                DocxTableText text = DocxTableText.Read(current);
                DocxTableText.Paragraph paragraph = text.Paragraphs[text.ParagraphAt(insert.Offset)];
                DocxTableText.Table table = paragraph.Cell.Row.Table;      // the innermost one (SwContentFrame::FindTabFrame)
                int start = insert.OfParagraph ? paragraph.Start : table.Start, end = insert.OfParagraph ? paragraph.End : table.End;
                bool isInCell = insert.OfParagraph || table.Parent is not null;
                if (!insert.Above && !insert.OfParagraph && LastParagraphOf(text, table) is { } last)
                {
                    // Word keeps the table with a caption below it by its last cell's last paragraph alone
                    string kept = DocxFieldEditor.WithKeepNext(text.XmlOf(last));
                    end += kept.Length - (last.End - last.Start);
                    current = current.Substring(0, last.Start) + kept + current.Substring(last.End);
                }
                int place = insert.Above ? start : end;
                string caption = CaptionBeside(text.XmlOf(paragraph), current.Substring(0, place), keepsWithNext: insert.Above && !insert.OfParagraph);
                edited = current.Insert(place, caption);
                if (insert.Above)
                {
                    if (isInCell) caretOffset += DocxParagraphEditor.Text(caption).Length + 1;
                    else caretBlock++;
                }
            }
            else
            {
                current = current.TrimStart();
                // a paragraph that ends a section: the caption below it ends the section in its place
                string? section = insert.Above ? null : DocxParagraphPropertyXml.Child(current, "sectPr");
                if (section is not null) current = DocxParagraphPropertyXml.SetChild(current, "sectPr", null);
                string caption = CaptionBeside(current, insert.Above ? "" : current, keepsWithNext: false);
                if (section is not null) caption = DocxParagraphPropertyXml.SetChild(caption, "sectPr", section);
                edited = insert.Above ? caption + current : current + caption;
                if (insert.Above) caretBlock++;
            }
            SpliceBlocksLocked(live, blockIndex, blockIndex, edited, joinable: false);
            if (added is not null) _addedStyles.Add(added);
            return new DocxEditOutcome(true) { CaretBlock = caretBlock, CaretOffset = caretOffset };
        }
        catch
        {
            if (added is not null) _styles.RemoveStyle((string)added.Attribute(DocxStyleCascade.W + "styleId")!);
            throw;
        }
    }

    /// <summary>The last paragraph of the table's last cell (its own, not a nested table's); null: none is drawn there.</summary>
    private static DocxTableText.Paragraph? LastParagraphOf(DocxTableText text, DocxTableText.Table table)
    {
        for (int i = text.Paragraphs.Count - 1; i >= 0; i--) if (ReferenceEquals(text.Paragraphs[i].Cell.Row.Table, table)) return text.Paragraphs[i];
        return null;
    }
}
