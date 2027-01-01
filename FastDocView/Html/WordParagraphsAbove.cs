namespace FastDocView.Html;

/// <summary>
/// The paragraphs drawn above the next one in the same cell, text box, note, header or footer, as its spaces see them (<see cref="WordParagraphFormatting.AddSpaceOf"/>): `Drawn`, the last one; `Text`, the last one that stands in
/// no frame. A framed paragraph takes no part in the text: that goes on from the one before the frame (LibreOffice: the frame is an object of the next paragraph, DomainMapper_Impl.cxx CheckUnregisteredFrameConversion), and
/// paragraphs in one frame stand one under the other. Default: none, where a cell begins or after a table.
/// </summary>
internal readonly record struct WordParagraphsAbove(WordParagraphFormatting? Drawn, WordParagraphFormatting? Text)
{
    private static WordParagraphFrame? FrameOf(WordParagraphFormatting? paragraph, bool hasFrames) => hasFrames && paragraph?.Frame is { IsInline: false } frame ? frame : null;

    /// <param name="hasFrames">Framed paragraphs stand in frames there: in a header or footer, outside its tables.</param>
    public WordParagraphFormatting? Of(WordParagraphFormatting paragraph, bool hasFrames)
        => FrameOf(paragraph, hasFrames) is { } frame ? frame.Equals(FrameOf(Drawn, hasFrames)) ? Drawn : null : Text;

    public WordParagraphsAbove Then(WordParagraphFormatting paragraph, bool hasFrames) => new(paragraph, FrameOf(paragraph, hasFrames) is null ? paragraph : Text);
}
