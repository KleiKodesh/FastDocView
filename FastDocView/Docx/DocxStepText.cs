namespace FastDocView.Docx;

/// <summary>
/// The one change of text in one block, as an edit's is told: the text from <paramref name="Offset"/> on, <paramref name="Length"/> of it, became <paramref name="Put"/>. Beside that, what stands in the text without a
/// length: how many are before the start and the end at their offsets (<see cref="DocxParagraphEdit.PlacesBefore"/>), and how many were put in at the end of <paramref name="Put"/>.
/// </summary>
public readonly record struct DocxChangedText(int Block, int Offset, int Length, string Put, int PlacesBefore, int EndPlacesBefore, int Things);

/// <summary>
/// What an undo or a redo did to the text. VS Code tells its own by the content changes themselves (textModel.ts _applyUndo -> _applyUndoRedoEdits), so what stood at a place follows it; LibreOffice's
/// step holds the two places its text and its objects stood between (undobj.cxx SwUndRng::SetPaM, an object being a character there).
/// </summary>
/// <param name="IsKnown">False: more than one place, or paragraphs came or went; what stands in the blocks told is to be read again.</param>
/// <param name="Change">Null, when known: no text and nothing that stands in it is another, only looks.</param>
public readonly record struct DocxStepText(bool IsKnown, DocxChangedText? Change)
{
    internal static DocxStepText None => new(true, null);
    internal static DocxStepText Unknown => default;

    /// <summary>This, then <paramref name="next"/>; <paramref name="isInPlace"/>: neither added or took away a block.</summary>
    internal DocxStepText Then(DocxStepText next, bool isInPlace) =>
        !IsKnown || !next.IsKnown || (Change is not null && (next.Change is not null || !isInPlace)) ? Unknown : new(true, Change ?? next.Change);

    /// <summary>
    /// Of a paragraph, as it was and as it is; <paramref name="textStart"/>: where its text starts in the block's. <paramref name="caret"/>: where the step leaves it, the change's end among letters or
    /// things alike (one of two pictures).
    /// </summary>
    internal static DocxStepText Of(int block, string before, string after, DocxCaret? caret, int textStart = 0)
    {
        if (before == after) return None;
        string text, now;
        try { (text, now) = (TextOf(ref before), TextOf(ref after)); }
        catch (DocxEditRefusedException) { return Unknown; }
        List<DocxRangeContent.Item> was = Things(before), puts = Things(after);
        bool IsSame(DocxRangeContent.Item one, DocxRangeContent.Item other) =>
            one.End - one.Start == other.End - other.Start && string.CompareOrdinal(before, one.Start, after, other.Start, one.End - one.Start) == 0;

        DocxRangeContent.Item Was(int fromEnd) => was[was.Count - 1 - fromEnd];
        DocxRangeContent.Item Put(int fromEnd) => puts[puts.Count - 1 - fromEnd];
        int shorter = Math.Min(text.Length, now.Length), fewer = Math.Min(was.Count, puts.Count), first = 0, last = 0, start = 0, suffix = 0;
        // what stands behind the caret, when it stood there before
        if (caret is { } left && left.Block == block && left.Offset - textStart is var at && at >= 0 && now.Length - at is var tail && tail >= 0 && tail <= text.Length
            && string.CompareOrdinal(text, text.Length - tail, now, at, tail) == 0)
        {
            int behind = puts.Count, there = left.PlacesBefore ?? 0;
            for (int i = 0; i < puts.Count; i++) if (puts[i].Position < at || (puts[i].Position == at && there-- > 0)) behind--;
            bool stood = behind <= was.Count && (behind == was.Count || text.Length - Was(behind).Position >= tail);
            for (int i = 0; stood && i < behind; i++) stood = text.Length - Was(i).Position == now.Length - Put(i).Position && IsSame(Was(i), Put(i));
            if (stood) (suffix, last) = (tail, behind);
        }
        while (start < shorter - suffix && text[start] == now[start]) start++;
        if (start > 0 && ((start < text.Length && char.IsLowSurrogate(text[start])) || (start < now.Length && char.IsLowSurrogate(now[start])))) start--;
        while (first < fewer - last && was[first].Position == puts[first].Position && was[first].Position <= start && IsSame(was[first], puts[first])) first++;
        if (first < was.Count) start = Math.Min(start, was[first].Position);
        if (first < puts.Count) start = Math.Min(start, puts[first].Position);
        while (suffix < shorter - start && text[text.Length - 1 - suffix] == now[now.Length - 1 - suffix]) suffix++;
        if (suffix > 0 && char.IsLowSurrogate(now[now.Length - suffix])) suffix--;
        while (last < fewer - first && text.Length - Was(last).Position == now.Length - Put(last).Position && text.Length - Was(last).Position <= suffix && IsSame(Was(last), Put(last))) last++;
        if (first + last < was.Count) suffix = Math.Min(suffix, text.Length - Was(last).Position);
        if (first + last < puts.Count) suffix = Math.Min(suffix, now.Length - Put(last).Position);

        int end = text.Length - suffix, putEnd = now.Length - suffix;
        if (start == end && start == putEnd && first + last == was.Count && first + last == puts.Count) return None;
        int placesBefore = 0, endPlaces = 0, things = 0;
        for (int i = 0; i < was.Count - last; i++)
        {
            if (i < first && was[i].Position == start) placesBefore++;
            if (was[i].Position == end) endPlaces++;
        }
        for (int i = first; i < puts.Count - last; i++) if (puts[i].Position == putEnd) things++;
        return new(true, new DocxChangedText(block, textStart + start, end - start, now.Substring(start, putEnd - start), placesBefore, endPlaces, things));

        static string TextOf(ref string xml) => DocxNoteFields.TakenFrom(ref xml) is null ? string.Concat(DocxRunEditor.Runs(xml, keepsCodes: true).Select(run => run.text)) : DocxNoteFields.TextOfStands(xml, keepsCodes: true);
        static List<DocxRangeContent.Item> Things(string xml) => DocxRangeContent.Items(xml).FindAll(item => item.HasPlace);
    }

    /// <summary>Of a table's rows: known when one paragraph in them is another.</summary>
    internal static DocxStepText Of(int block, DocxTableText before, DocxTableText after, DocxCaret? caret, int textStart)
    {
        if (before.Paragraphs.Count != after.Paragraphs.Count) return Unknown;
        DocxStepText step = None;
        for (int i = 0; i < before.Paragraphs.Count && step.IsKnown; i++)
            step = step.Then(Of(block, before.XmlOf(before.Paragraphs[i]), after.XmlOf(after.Paragraphs[i]), caret, textStart + before.Paragraphs[i].TextStart), isInPlace: true);
        return step;
    }

    /// <summary>Of a step over blocks not read for it: one that only gives looks is told by its kind.</summary>
    internal static DocxStepText Of(DocxEditStepKind kind) => kind is DocxEditStepKind.Format or DocxEditStepKind.Style or DocxEditStepKind.Paragraph or DocxEditStepKind.List ? None : Unknown;
}
