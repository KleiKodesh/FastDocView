using System.Xml.Linq;

namespace FastDocView.Docx;

/// <summary>A note edited where it is drawn: its paragraphs take the body's own text, run and paragraph edits.</summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>A note's XML as the last edit left it, else as its part has it; null when there is no such note.</summary>
    private string? NoteXmlLocked(DocxNoteReference reference) =>
        _live is { } live && live.Notes.TryGetValue((reference.Kind, reference.NoteId), out string? held) ? held : NoteXmlFromPartLocked(reference.Kind, reference.NoteId);

    private DocxEditOutcome EditNoteLocked(DocxLiveBody live, int blockIndex, DocxParagraphEditNote edit)
    {
        DocxNoteReference reference = NoteReferenceLocked(blockIndex, edit.Ordinal);
        if (edit.ExpectedNote is { } expected && expected != (reference.Kind, reference.NoteId))
            throw new DocxEditRefusedException("The note moved since it was opened: the edit is not made there.");
        string before = NoteXmlLocked(reference) ?? throw new DocxEditRefusedException("The note is not in the document.");
        string edited = before;
        int unformatted = 0;
        try { foreach (DocxNoteStep step in edit.Steps) edited = NoteStepLocked(edited, step, ref unformatted); }
        // the place is the note's, not the body block's: never told as a body paragraph to draw again
        catch (DocxPlaceOutsideParagraphException exception) { throw new DocxEditRefusedException($"The note's text is not what the edit was made on: {exception.Message}"); }
        if (edited == before) return new DocxEditOutcome(false, unformatted);
        // the body is not touched (as DocxParagraphSetNoteText)
        live.Replace(0, 0, "", blockIndex, reference.Kind, reference.NoteId, edited, NoteXmlFromPartLocked(reference.Kind, reference.NoteId));
        NoteContentChangedLocked();
        return new DocxEditOutcome(true, unformatted);
    }

    /// <summary>(the page tells the one the user sees: its note is always drawn as it is)</summary>
    private static DocxThingBeside ThingAt(string paragraph, DocxParagraphReplaceRange range)
    {
        int places = range.PlacesBefore ?? 0;
        return DocxRangeContent.Beside(paragraph, range.Offset, ref places, backward: false, _ => true);
    }

    private string NoteStepLocked(string noteXml, DocxNoteStep step, ref int unformatted)
    {
        switch (step.Edit)
        {
            case DocxParagraphReplaceRange range:
                if (range.Lines.Length == 0) throw new ArgumentException("No lines: an empty replacement is one empty line.", nameof(step));      // as its journal record is read
                DocxNoteFields.RefuseNotEdited(noteXml, step.Paragraph, range.EndBlock);
                if (step.IsOfOneThing)
                {
                    DocxThingBeside thing = default;
                    DocxNoteEditor.EditParagraphs(noteXml, step.Paragraph, step.Paragraph, held => { thing = ThingAt(held[0], range); return held; });
                    if (thing == DocxThingBeside.Control) return noteXml;
                    if (thing != DocxThingBeside.Deleted) throw new DocxEditRefusedException("What stands beside the caret holds text that is not edited.");
                }
                if (GoesOverBlocks(noteXml, step.Paragraph, range.EndBlock))
                    return HeaderRangeReplaced(noteXml, step.Paragraph, range.Offset, range.EndBlock, range.EndOffset, range.Lines, DocxRangePlaces.Of(range),
                        (made, offset) => DirectLinesLocked(made, offset, range.Lines, range.TypedBefore),
                        // (one line of text is typed text, which goes into the last cell: ReplaceTextInTableLocked)
                        range.PointIsStart && !(range.Lines.Length == 1 && range.Lines[0].Length > 0), isPaste: range.Lines.Length > 1 && !IsDeleteOrEnter(range.Lines));
                return DocxNoteEditor.EditParagraphs(noteXml, step.Paragraph, range.EndBlock, paragraphs =>
                {
                    IReadOnlyList<string> edited = DocxNoteFields.WithRange(paragraphs, range.Offset, range.EndOffset, range.Lines, DocxRangePlaces.Of(range), WithNextStyleLocked);
                    if (ReferenceEquals(edited, paragraphs) || edited.SequenceEqual(paragraphs)) return edited;
                    List<string> directed = [.. edited];
                    DirectLinesLocked(directed, range.Offset, range.Lines, range.TypedBefore);
                    return directed;
                });
            case DocxPasteTable paste:
            {
                if (!DocxNoteEditor.IsHeaderFooter(noteXml)) throw new DocxEditRefusedException("A note does not take pasted cells.");
                DocxNoteFields.RefuseNotEdited(noteXml, step.Paragraph, paste.EndBlock);
                (DocxTableText story, int first, int last) = StoryOf(noteXml, step.Paragraph, paste.Offset, paste.EndBlock, paste.EndOffset);
                _ = story.Text;
                int from = story.Paragraphs[first].TextStart + paste.Offset, to = story.Paragraphs[last].TextStart + paste.EndOffset;
                if (to < from) throw new DocxPlaceOutsideParagraphException(nameof(step), "The range ends before it starts.");
                DocxTableText.Table table = DocxTableEditor.TableOf(story, from);
                if (ReferenceEquals(table, story.Root)) throw new DocxEditRefusedException("Cells are pasted this way only inside one table.");
                DocxPastedTable source = CheckedPaste(paste.Table, isPlain: true);
                var look = new PastedLook(this);
                if (first != last && DocxTableEditor.CellsBetween(story, first, last) is { } cells) return DocxTableEditor.PasteOver(story, cells, paste.PointIsStart, source, look).Xml;
                if (!ReferenceEquals(story.Paragraphs[first].Cell, story.Paragraphs[last].Cell)) throw new DocxEditRefusedException("Cells are pasted this way only inside one table.");
                return PastedAtLocked(story, from, to, source, look, DocxRangePlaces.Of(paste)).Xml;
            }
            case DocxInsertField field:
            {
                if (field.Result is null) throw new DocxEditRefusedException("A field that is counted where it stands is not put into a note or a header yet: its result is given with it.");
                bool replaces = field.EndBlock >= 0;
                int last = replaces ? field.EndBlock : step.Paragraph;
                DocxNoteFields.RefuseNotEdited(noteXml, step.Paragraph, last);
                if (GoesOverBlocks(noteXml, step.Paragraph, last))
                {
                    char stand = '\uE000';
                    while (noteXml.IndexOf(stand) >= 0) stand++;
                    try
                    {
                        return HeaderRangeReplaced(noteXml, step.Paragraph, field.Offset, last, field.EndOffset, [stand.ToString()], DocxRangePlaces.Of(field),
                            (made, offset) =>
                            {
                                for (int i = 0; i < made.Count; i++) made[i] = DocxNoteFields.WithFieldAt(made[i], stand, field.Code, field.Result);
                                DirectLinesLocked(made, offset, [""], field.TypedBefore);
                            }, field.PointIsStart);
                    }
                    catch (ArgumentException exception) when (exception is not ArgumentOutOfRangeException) { throw new DocxEditRefusedException(exception.Message); }
                }
                try { return DocxNoteEditor.EditParagraphs(noteXml, step.Paragraph, last, paragraphs =>
                    {
                        List<string> made = [.. DocxNoteFields.WithField(paragraphs, field.Offset, replaces ? field.EndOffset : field.Offset, field.Code, field.Result, DocxRangePlaces.Of(field))];
                        DirectLinesLocked(made, field.Offset, [""], field.TypedBefore);
                        return made;
                    }); }
                catch (ArgumentException exception) when (exception is not ArgumentOutOfRangeException) { throw new DocxEditRefusedException(exception.Message); }
            }
            case DocxParagraphFormatRange format:
            {
                format.Format.Validate();
                DocxNoteFields.RefuseNotEdited(noteXml, step.Paragraph, format.EndBlock);
                int nested = 0;
                DocxParagraphFormatter.RunLooks looks = LooksLocked(format.Format);
                var fields = new DocxNoteFields();
                // the last one's mark: a table's from another of its cells (whole cells are then selected), and one all of whose text is taken from outside its table, as in the body
                (bool isFromAnotherCell, bool isFromOutside) = CameFrom(noteXml, step.Paragraph, format.EndBlock);
                (List<int> taken, bool areOfCells) = TakenFrom(noteXml, step.Paragraph, format.EndBlock);
                string formatted = DocxNoteEditor.EditEach(noteXml, step.Paragraph, format.EndBlock, taken, paragraphs => fields.Restored(paragraphs.Select((held, i) => fields.Edited(held, paragraph =>
                {
                    int from = i == 0 && !areOfCells ? format.Offset : 0, to = i == paragraphs.Count - 1 && !format.ToDocumentEnd && !areOfCells ? format.EndOffset : int.MaxValue;
                    if (isFromAnotherCell && i == paragraphs.Count - 1 && to > 0 && to < int.MaxValue && to == DocxNoteFields.TextOfStands(paragraph).Length) to = int.MaxValue;
                    if ((paragraphs.Count == 1 || isFromOutside && i == paragraphs.Count - 1) && DocxParagraphMark.IsTakenBy(paragraph, from, to, format.Format)) to = int.MaxValue;
                    string ranged = fields.Formatted(paragraph, from, to, looks, out int nestedHere);
                    nested += nestedHere;
                    return format.ResetParagraphs && !(i > 0 && to == 0) && DocxParagraphFormatter.IsResetBy(paragraph, from, to) ? DocxParagraphFormatter.ResetParagraph(ranged) : ranged;
                })).ToList()));
                unformatted += nested;
                return formatted;
            }
            case DocxParagraphSetFormat paragraphFormat:
            {
                paragraphFormat.Format.Validate();
                int start = step.Paragraph, end = paragraphFormat.EndBlock, markerLength = paragraphFormat.Format.DeleteTextStart;
                bool isListed = paragraphFormat.Format.List is not null;
                if ((isListed || markerLength > 0) && !DocxNoteEditor.IsHeaderFooter(noteXml)) throw new DocxEditRefusedException("A list is not made in a note yet.");
                if (markerLength > 0)      // the marker typed that the list takes the place of
                {
                    DocxNoteFields.RefuseNotEdited(noteXml, start, start);
                    noteXml = DocxNoteEditor.EditParagraphs(noteXml, start, start, paragraphs => DocxNoteFields.WithRange(paragraphs, 0, markerLength, [""]));
                }
                List<(int start, int end)> spans = DocxNoteEditor.ParagraphSpans(noteXml);
                if (start < 0 || end < start || end >= spans.Count) throw new DocxEditRefusedException($"The note has no paragraphs {start} to {end}.");
                List<int> taken = TakenFrom(noteXml, start, end).Paragraphs;
                IEnumerable<string> formattedParagraphs = taken.Select(i => Paragraph(i)!);
                DocxParagraphFormat decided = paragraphFormat.Format.Decided(() => ParagraphLooksLocked(Paragraph(taken[0])!),
                    kind => DocxParagraphFormat.IsWholeRange(formattedParagraphs.Select(paragraph => ListItemLocked(kind, paragraph))), sides => AreBorderedLocked(formattedParagraphs, sides));
                string? Paragraph(int i) => i >= 0 && i < spans.Count ? noteXml.Substring(spans[i].start, spans[i].end - spans[i].start) : null;
                string before = noteXml;
                var context = new ParagraphFormatContext(this, () => FormatListNumIdLocked(decided.List!,
                    ListAboveIn(Enumerable.Range(1, start).Select(back => before.Substring(spans[start - back].start, spans[start - back].end - spans[start - back].start)))));
                return DocxNoteEditor.EditEach(noteXml, start, end, taken,
                    paragraphs => paragraphs.Select((paragraph, i) =>
                    {
                        context.Around = () => (Paragraph(taken[i] - 1), Paragraph(taken[i] + 1));
                        return DocxParagraphPropertyXml.Apply(paragraph, decided, context);
                    }).ToList());
            }
            default: throw new DocxEditRefusedException($"A note does not take {step.Edit.GetType().Name}.");
        }
    }

    /// <summary>Whether the range between two paragraphs of a header or footer has a table, an edge of a cell or content control or a mark in it: the paragraphs are not simply joined.</summary>
    private static bool GoesOverBlocks(string storyXml, int first, int last) =>
        last > first && DocxNoteEditor.IsHeaderFooter(storyXml) && !DocxNoteEditor.AreTogether(storyXml, DocxNoteEditor.ParagraphSpans(storyXml), first, last);

    /// <summary>A range of a header over blocks, replaced as one of the body over tables is (<see cref="DocxTableEditor.ReplaceRange(DocxTableText, int, int, int, int, IReadOnlyList{string}, Action{List{string}, int}?, bool, bool, Func{string, string}?, DocxRangePlaces)"/>).</summary>
    private string HeaderRangeReplaced(string storyXml, int first, int offset, int last, int endOffset, IReadOnlyList<string> lines, DocxRangePlaces places, Action<List<string>, int> formatNew, bool pointIsStart, bool isPaste = false)
    {
        (DocxTableText story, int from, int to) = StoryOf(storyXml, first, offset, last, endOffset);
        if (DocxTableEditor.CellsBetween(story, from, to) is { } cells)
            return DocxTableEditor.ReplaceCells(story, cells, pointIsStart ? cells.First : cells.Last, lines, isPaste, (_, made, at) => formatNew(made, at), WithNextStyleLocked).Xml;
        return DocxTableEditor.ReplaceRange(story, from, offset, to, endOffset, lines, formatNew, afterEnd: WithNextStyleLocked, places: places);
    }

    /// <summary>A header or footer read, and which of its drawn paragraphs a range's two are. Throws for a place outside them.</summary>
    private static (DocxTableText Story, int First, int Last) StoryOf(string storyXml, int first, int offset, int last, int endOffset)
    {
        List<(int start, int end)> spans = DocxNoteEditor.ParagraphSpans(storyXml);
        if (first < 0 || last >= spans.Count) throw new DocxEditRefusedException($"The header has no paragraphs {first} to {last}.");
        DocxTableText story = DocxTableText.Read(storyXml, takesAnyParagraph: true);
        int IndexOf(int paragraph) => story.Paragraphs.FindIndex(one => one.Start == spans[paragraph].start) is >= 0 and var index ? index
            : throw new DocxEditRefusedException("A paragraph of a cell that is not drawn is not edited.");
        void Check(int paragraph, int at)
        {
            int length = DocxParagraphEditor.Text(storyXml.Substring(spans[paragraph].start, spans[paragraph].end - spans[paragraph].start)).Length;
            if (at < 0 || at > length) throw new DocxPlaceOutsideParagraphException(nameof(offset), $"Offset {at} is outside paragraph {paragraph}'s {length} characters.");
        }
        Check(first, offset);
        Check(last, endOffset);
        return (story, IndexOf(first), IndexOf(last));
    }

    /// <summary>The paragraphs of a header or footer a format from one to another is for: those between, or the ones in the cells selected when both are in cells of one table.</summary>
    private static (List<int> Paragraphs, bool AreOfCells) TakenFrom(string storyXml, int first, int last)
    {
        List<int> between = [.. Enumerable.Range(first, Math.Max(0, last - first + 1))];
        if (!GoesOverBlocks(storyXml, first, last)) return (between, false);
        List<(int start, int end)> spans = DocxNoteEditor.ParagraphSpans(storyXml);
        DocxTableText story = DocxTableText.Read(storyXml, keepsCodes: true, takesAnyParagraph: true);
        int IndexOf(int paragraph) => story.Paragraphs.FindIndex(one => one.Start == spans[paragraph].start);
        if (last >= spans.Count || IndexOf(first) is not (>= 0 and var from) || IndexOf(last) is not (>= 0 and var to) || DocxTableEditor.CellsBetween(story, from, to) is not { } cells) return (between, false);
        return ([.. Enumerable.Range(0, spans.Count).Where(i => cells.Hold(spans[i].start))], true);
    }

    /// <summary>Whether the last paragraph of a range is in another cell of its table than the first one of that table in the range, and whether the range comes from outside that table.</summary>
    private static (bool AnotherCell, bool Outside) CameFrom(string storyXml, int first, int last)
    {
        if (!GoesOverBlocks(storyXml, first, last)) return (false, false);
        List<(int Cell, int Table)> places = DocxNoteEditor.PlacesOf(storyXml, DocxNoteEditor.ParagraphSpans(storyXml), first, last);
        if (places.Count == 0 || places[places.Count - 1] is not { Table: >= 0 } end) return (false, false);
        return (places.Find(place => place.Table == end.Table).Cell != end.Cell, places[0].Table != end.Table);
    }

    /// <summary>
    /// The note referenced <paramref name="ordinal"/>-th in block <paramref name="blockIndex"/> as it is edited in place: its HTML, its own
    /// paragraphs' texts (the offsets <see cref="DocxParagraphEditNote"/> counts; null: that one is not edited) its id and its kind (each kind counts its own ids).
    /// </summary>
    public (string Html, string?[] Paragraphs, int NoteId, WordDocumentNoteKind Kind) NoteForEditing(int blockIndex, int ordinal)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
                DocxNoteReference reference = NoteReferenceLocked(blockIndex, ordinal);
                string xml = NoteXmlLocked(reference) ?? throw new DocxEditRefusedException("The note is not in the document.");
                DrawAtBlockLocked(blockIndex);
                return (NoteHtmlForEditingLocked(reference, xml), DocxNoteEditor.ParagraphTexts(xml), reference.NoteId, reference.Kind);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary><see cref="RenderNote"/>'s HTML, a field that is one character of the note's text in an element of its own.</summary>
    private string NoteHtmlForEditingLocked(DocxNoteReference reference, string xml) =>
        DocxNoteFields.WithDrawnFields(xml, noteXml => ReferenceEquals(noteXml, xml) ? RenderNote(reference).Html
            : _renderer.RenderNote(XElement.Parse(noteXml), reference.Kind, NoteLabel(reference)));

    /// <summary>The resolved look of paragraph <paramref name="paragraph"/> of that note (<see cref="ParagraphLooks(int, int)"/> of a body paragraph).</summary>
    public DocxParagraphLooks NoteParagraphLooks(int blockIndex, int ordinal, int paragraph)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.", DocxEditRefusal.Indexing);
                string xml = NoteXmlLocked(NoteReferenceLocked(blockIndex, ordinal)) ?? throw new DocxEditRefusedException("The note is not in the document.");
                List<(int start, int end)> spans = DocxNoteEditor.ParagraphSpans(xml);
                if (paragraph < 0 || paragraph >= spans.Count) throw new DocxEditRefusedException($"The note has no paragraph {paragraph}.");
                return ParagraphLooksLocked(xml.Substring(spans[paragraph].start, spans[paragraph].end - spans[paragraph].start));
            }
            finally { _releasableFile?.Release(); }
        }
    }
}
