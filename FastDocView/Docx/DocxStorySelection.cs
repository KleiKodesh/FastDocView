namespace FastDocView.Docx;

/// <summary>
/// A selection in a note, a header or a footer: from <see cref="Offset"/> of its paragraph <see cref="Paragraph"/> to <see cref="EndOffset"/> of <see cref="EndParagraph"/>, the paragraphs and offsets as
/// <see cref="DocxParagraphEditNote"/> counts them, and what is before each end among what has a place there and no length (<see cref="DocxParagraphEdit.PlacesBefore"/>).
/// </summary>
/// <param name="ShownFields">For each paragraph of it what its fields that are one character show, in their order (a page number is another on each page); null: what the file has.</param>
public readonly record struct DocxStorySelection(int Paragraph, int Offset, int EndParagraph, int EndOffset, int? PlacesBefore = null, int? EndPlacesBefore = null, IReadOnlyList<string?[]>? ShownFields = null);
