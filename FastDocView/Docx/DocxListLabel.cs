namespace FastDocView.Docx;

/// <summary>What separates a list label from the paragraph text (w:suff, ECMA-376 §17.9.28; tab when absent).</summary>
public enum DocxListLabelSuffix : byte { Tab, Space, Nothing }

/// <summary>
/// A list paragraph's label as counted at index time: the text ("3.", "ב."), what follows it, and the CSS of the
/// level's own run properties (lvl/rPr — font, bold, color…; empty when none). The renderer draws the label with
/// the paragraph mark's formatting plus this CSS, as Word formats numbering (§17.9.6 lvl rPr).
/// </summary>
/// <param name="LevelParagraphXml">The level's w:pPr as XML ("" when none): its indents and tab stops reach the paragraph.</param>
/// <param name="Alignment">w:lvlJc: left / start, center, right / end.</param>
public readonly record struct DocxListLabel(string Text, DocxListLabelSuffix Suffix, string LevelCss, string LevelParagraphXml = "",
                                            Html.WordListLabelAlignment Alignment = Html.WordListLabelAlignment.Start, string? Context = null,
                                            Html.WordListLabelLegacy? Legacy = null)
{
    /// <summary>
    /// Something is drawn: the text, or the tab or space after an empty number. LibreOffice sw/source/core/text/txtfld.cxx SwTextFormatter::NewNumberPortion makes
    /// the portion for a level without a text too under NO_NUMBERING_SHOW_FOLLOWBY, which sw/source/writerfilter/dmapper/DomainMapper.cxx sets for .docx and .rtf.
    /// </summary>
    public bool IsDrawn => Text is { Length: > 0 } || (Text is not null && Suffix != DocxListLabelSuffix.Nothing);

    /// <summary>By the text and its list alone: the level's CSS and w:pPr are long and the same for a level; equality compares everything.</summary>
    public override int GetHashCode() => unchecked((Text?.GetHashCode() ?? 0) * 397 ^ (Context?.GetHashCode() ?? 0));

    public static Html.WordListLabelAlignment AlignmentOf(string? value) => value switch
    {
        "center" => Html.WordListLabelAlignment.Center,
        "right" or "end" => Html.WordListLabelAlignment.End,
        _ => Html.WordListLabelAlignment.Start,
    };

    public static DocxListLabelSuffix SuffixOf(string? value) => value switch
    {
        "space" => DocxListLabelSuffix.Space,
        "nothing" => DocxListLabelSuffix.Nothing,
        _ => DocxListLabelSuffix.Tab,
    };
}
