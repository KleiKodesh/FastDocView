using System.Xml.Linq;
using FastDocView.Html;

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
        if (edit.ExpectedNoteId >= 0 && reference.NoteId != edit.ExpectedNoteId)
            throw new DocxEditRefusedException("The note moved since it was opened: the edit is not made there.");
        string before = NoteXmlLocked(reference) ?? throw new DocxEditRefusedException("The note is not in the document.");
        string edited = before;
        int unformatted = 0;
        var made = (DocxNoteStep[])edit.Steps.Clone();      // as the journal keeps them: what a toggle came to
        try { for (int i = 0; i < made.Length; i++) edited = NoteStepLocked(edited, ref made[i], ref unformatted); }
        // the place is the note's, not the body block's: never told as a body paragraph to draw again
        catch (DocxPlaceOutsideParagraphException exception) { throw new DocxEditRefusedException($"The note's text is not what the edit was made on: {exception.Message}"); }
        if (edited == before) return new DocxEditOutcome(false, unformatted);
        // the body is not touched (as DocxParagraphSetNoteText)
        live.Replace(0, 0, "", blockIndex, reference.Kind, reference.NoteId, edited, NoteXmlFromPartLocked(reference.Kind, reference.NoteId));
        NoteContentChangedLocked();
        return new DocxEditOutcome(true, unformatted) { JournalAs = edit with { Steps = made } };
    }

    private string NoteStepLocked(string noteXml, ref DocxNoteStep step, ref int unformatted)
    {
        int first = step.Paragraph;
        switch (step.Edit)
        {
            case DocxParagraphReplaceRange range:
                if (range.Lines.Length == 0) throw new ArgumentException("No lines: an empty replacement is one empty line.", nameof(step));      // as its journal record is read
                return DocxNoteEditor.EditParagraphs(noteXml, first, range.EndBlock,
                    paragraphs => DocxNoteEditor.ReplaceRange(paragraphs, range.Offset, range.EndOffset, range.Lines));
            case DocxParagraphFormatRange format:
            {
                format.Format.Validate();
                if (format.Format.Toggle is not null)
                {
                    WordRunFormatting? look = null;
                    List<(int start, int end)> held = DocxNoteEditor.ParagraphSpans(noteXml);
                    for (int i = first; look is null && i <= format.EndBlock && i < held.Count; i++)
                        look = DocxParagraphFormatter.LookAt(noteXml.Substring(held[i].start, held[i].end - held[i].start), i == first ? format.Offset : 0, _styles);
                    format = format with { Format = format.Format.Toggled(look ?? new WordRunFormatting()) };
                    step = step with { Edit = format };
                }
                var looks = new DocxParagraphFormatter.RunLooks(format.Format, _styles);
                int nested = 0;
                string formatted = DocxNoteEditor.EditParagraphs(noteXml, first, format.EndBlock, paragraphs => paragraphs.Select((paragraph, i) =>
                {
                    int from = i == 0 ? format.Offset : 0, to = i == paragraphs.Count - 1 ? format.EndOffset : int.MaxValue;
                    nested += DocxParagraphFormatter.NestedRunCount(paragraph, from, to);
                    string ranged = from == to ? paragraph : DocxParagraphFormatter.FormatRange(paragraph, from, to, looks, out _);
                    return format.ResetParagraphs ? DocxParagraphFormatter.ResetParagraph(ranged) : ranged;
                }).ToList());
                unformatted += nested;
                return formatted;
            }
            case DocxParagraphSetFormat paragraphFormat:
            {
                paragraphFormat.Format.Validate();
                if (paragraphFormat.Format.List is not null || paragraphFormat.Format.DeleteTextStart > 0) throw new DocxEditRefusedException("A list is not made in a note yet.");
                var context = new ParagraphFormatContext(this, 0);
                List<(int start, int end)> spans = DocxNoteEditor.ParagraphSpans(noteXml);
                string? Paragraph(int i) => i >= 0 && i < spans.Count ? noteXml.Substring(spans[i].start, spans[i].end - spans[i].start) : null;
                return DocxNoteEditor.EditParagraphs(noteXml, first, paragraphFormat.EndBlock,
                    paragraphs => paragraphs.Select((paragraph, i) =>
                    {
                        context.Around = () => (Paragraph(first + i - 1), Paragraph(first + i + 1));
                        return DocxParagraphPropertyXml.Apply(paragraph, paragraphFormat.Format, context);
                    }).ToList());
            }
            default: throw new DocxEditRefusedException($"A note does not take {step.Edit.GetType().Name}.");
        }
    }

    /// <summary>
    /// The note referenced <paramref name="ordinal"/>-th in block <paramref name="blockIndex"/> as it is edited in place: its HTML, its own
    /// paragraphs' texts (the offsets <see cref="DocxParagraphEditNote"/> counts; null: that one is not edited) and its id.
    /// </summary>
    public (string Html, string?[] Paragraphs, int NoteId) NoteForEditing(int blockIndex, int ordinal)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.");
                DocxNoteReference reference = NoteReferenceLocked(blockIndex, ordinal);
                string xml = NoteXmlLocked(reference) ?? throw new DocxEditRefusedException("The note is not in the document.");
                return (RenderNote(reference).Html, DocxNoteEditor.ParagraphTexts(xml), reference.NoteId);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The resolved look of paragraph <paramref name="paragraph"/> of that note (<see cref="ParagraphLooks(int, int)"/> of a body paragraph).</summary>
    public DocxParagraphLooks NoteParagraphLooks(int blockIndex, int ordinal, int paragraph)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                if (_index is null) throw new DocxEditRefusedException("The document is still being indexed.");
                string xml = NoteXmlLocked(NoteReferenceLocked(blockIndex, ordinal)) ?? throw new DocxEditRefusedException("The note is not in the document.");
                List<(int start, int end)> spans = DocxNoteEditor.ParagraphSpans(xml);
                if (paragraph < 0 || paragraph >= spans.Count) throw new DocxEditRefusedException($"The note has no paragraph {paragraph}.");
                return ParagraphLooksLocked(xml.Substring(spans[paragraph].start, spans[paragraph].end - spans[paragraph].start));
            }
            finally { _releasableFile?.Release(); }
        }
    }
}
