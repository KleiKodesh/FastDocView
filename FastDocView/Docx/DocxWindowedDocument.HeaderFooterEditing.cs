using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The text of a header or footer changed: <paramref name="Steps"/> in order, as <see cref="DocxParagraphEditNote"/>'s, counted over the paragraphs
/// <see cref="DocxWindowedDocument.HeaderFooterForEditing"/> gives. One undo step. The block it is applied at is the one an undo goes back to (the
/// first of the page edited on). Every section that shows the part shows the change (Word's data: one part).
/// </summary>
/// <param name="PartName">The part (word/header1.xml), as <see cref="DocxWindowedDocument.HeaderFooterForEditing"/> names it.</param>
/// <param name="ContinuesUndoStep">Typing that goes on: joins the last step, when that edited the same part at the same block.</param>
public sealed record DocxEditHeaderFooter(string PartName, DocxNoteStep[] Steps, bool ContinuesUndoStep = false) : DocxParagraphEdit;

/// <summary>
/// The text of headers and footers edited, by the editors of the body and of notes. LibreOffice has one way too: a header's text is a text section of
/// the document's own nodes (DocumentLayoutManager.cxx MakeLayoutFormat: MakeTextSection with SwHeaderStartNode), so the body's functions edit it.
/// </summary>
public sealed partial class DocxWindowedDocument
{
    private DocxEditOutcome EditHeaderFooterLocked(DocxLiveBody live, int blockIndex, DocxEditHeaderFooter edit)
    {
        if (blockIndex < 0 || blockIndex >= _blocks.BlockCount) throw new ArgumentOutOfRangeException(nameof(blockIndex));
        string before = HeaderFooterTextLocked(edit.PartName);
        string edited = before;
        int unformatted = 0;
        // a list made is not taken back when a later step is refused: refused before any is made
        if (edit.Steps.Take(edit.Steps.Length - 1).Any(step => step.Edit is DocxParagraphSetFormat { Format.List: not null })) throw new DocxEditRefusedException("A new list is the last step of a header's edit.");
        try { foreach (DocxNoteStep step in edit.Steps) edited = step.Edit is DocxParagraphSetStyle style ? WithStyleLocked(edited, step.Paragraph, style) : NoteStepLocked(edited, step, ref unformatted); }
        // the place is the header's, not the body block's: never told as a body paragraph to draw again
        catch (DocxPlaceOutsideParagraphException exception) { throw new DocxEditRefusedException($"The header's text is not what the edit was made on: {exception.Message}"); }
        bool changed = edited != before && StepLocked(live, blockIndex, [], new DocxStepParts().SetText(edit.PartName, edited), edit.ContinuesUndoStep);
        return new DocxEditOutcome(changed, unformatted);
    }

    /// <summary>Paragraphs of a header given a style, as the body's are: the document's, one of Word's own or one a paste brings.</summary>
    private string WithStyleLocked(string storyXml, int paragraph, DocxParagraphSetStyle style)
    {
        (string? styleId, System.Xml.Linq.XElement? added) = ResolveParagraphStyleLocked(style.StyleName, style.StyleDefinition);
        if (added is not null)      // goes on this step (StepLocked), or again when nothing changes
        {
            _styles.AddStyle(added);
            _addedStyles.Add(added);
        }
        DocxNoteFields.RefuseNotEdited(storyXml, paragraph, style.EndBlock);
        DocxStylePut put = StylePutLocked(styleId, added);
        return DocxNoteEditor.EditEach(storyXml, paragraph, style.EndBlock, TakenFrom(storyXml, paragraph, style.EndBlock).Paragraphs, paragraphs => paragraphs.Select(put.Apply).ToList());
    }

    /// <summary>The text of a header or footer part some section shows, as the edits left it.</summary>
    private string HeaderFooterTextLocked(string partName)
    {
        if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.");
        if (!_index.HeaderFooterParts.Contains(partName)) throw new DocxEditRefusedException($"No section shows a header or footer {partName}.");
        return HeldOrReadLocked(new DocxPartKey(partName)).Now ?? throw new DocxEditRefusedException($"The part {partName} is gone: it is not edited.");
    }

    /// <summary>A header or footer part's bytes as the edits left it, else as the file has it; null: there is none.</summary>
    private byte[]? HeaderFooterBytesNowLocked(string partName) =>
        _live is { } live && live.Parts.TryGetValue(new DocxPartKey(partName), out DocxLiveBody.HeldPart? held)
            ? held.Now is { } text ? Encoding.UTF8.GetBytes(text) : null
            : _parts.ReadPartBytes(partName);

    /// <summary>
    /// The header or footer <paramref name="id"/> (<see cref="WordDocumentSection.Headers"/>) as it is edited in place: its HTML, a field that is one
    /// character in an element of its own; its paragraphs' texts, those in its tables and content controls too, in document order (the offsets
    /// <see cref="DocxEditHeaderFooter"/> counts; null: that one is not edited); and its part's name.
    /// </summary>
    public (string Html, string?[] Paragraphs, string PartName) HeaderFooterForEditing(int id)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                string partName = HeaderFooterPart(id) ?? throw new DocxEditRefusedException("The document has no such header or footer.");
                string xml = HeaderFooterTextLocked(partName);
                WordDocumentSection section = StorySection(id);
                return (DocxNoteFields.WithDrawnFields(xml, marked => StoryRoot(Encoding.UTF8.GetBytes(marked)) is { } root ? RenderStory(partName, root, section).html : ""),
                        DocxNoteEditor.ParagraphTexts(xml), partName);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// What the parts a step changed (<see cref="DocxEditOutcome.Parts"/>, <see cref="DocxUndoneChange.Parts"/>) are to the headers and footers: the ids (<see cref="WordDocumentSection.Headers"/>)
    /// of those whose text, pictures or links changed, null: any may have (a part is none of theirs); <c>OthersShown</c>: which ones the sections show may be others (the settings).
    /// </summary>
    public (int[]? Stories, bool OthersShown) HeaderFootersOf(string[] parts)
    {
        lock (_readLock)
        {
            if (parts.Length == 0) return ([], false);
            string[] known = _index?.HeaderFooterParts ?? [];
            var stories = new SortedSet<int>();
            bool othersShown = false, isKnown = true;
            foreach (string part in parts)
                if (part == SettingsPartName) othersShown = true;
                else if (Array.FindIndex(known, one => one == part || DocxPackagePartNames.RelationshipsPartName(one) == part) is var at and >= 0) stories.Add(at + 1);
                else isKnown = false;
            return (isKnown ? stories.ToArray() : null, othersShown || !isKnown);
        }
    }

    /// <summary>The resolved look of paragraph <paramref name="paragraph"/> of that part (<see cref="ParagraphLooks(int, int)"/> of a body paragraph).</summary>
    public DocxParagraphLooks HeaderFooterParagraphLooks(string partName, int paragraph)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                string xml = HeaderFooterTextLocked(partName);
                List<(int start, int end)> spans = DocxNoteEditor.ParagraphSpans(xml);
                if (paragraph < 0 || paragraph >= spans.Count) throw new DocxEditRefusedException($"The header has no paragraph {paragraph}.");
                return ParagraphLooksLocked(xml.Substring(spans[paragraph].start, spans[paragraph].end - spans[paragraph].start));
            }
            finally { _releasableFile?.Release(); }
        }
    }
}
