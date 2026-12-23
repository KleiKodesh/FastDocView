using System.Globalization;
using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>The styles a note Word makes has: "footnote text" / "footnote reference", "endnote text" / "endnote reference".</summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>
    /// The ids of the kind's note styles, found by their names (a localized Word writes other ids). With <paramref name="make"/> those the
    /// document lacks are made as Word 16 makes them (docs/EDIT-FIDELITY.md, "Notes") and go on the edit's undo step; null: the document has
    /// none, or no styles part to add them to.
    /// </summary>
    private DocxNoteStyles NoteStylesLocked(WordDocumentNoteKind kind, bool make)
    {
        string name = kind == WordDocumentNoteKind.Footnote ? "footnote" : "endnote", id = kind == WordDocumentNoteKind.Footnote ? "Footnote" : "Endnote";
        string? text = _styles.StyleIdByName(name + " text", "paragraph"), reference = _styles.StyleIdByName(name + " reference", "character");
        if (!make || text is not null && reference is not null || _parts.PartNames.Styles is not { } part || !_parts.HasPart(part)) return new DocxNoteStyles(text, reference);

        string BasedOn(string? on) => on is null ? "" : $"<w:basedOn w:val=\"{DocxEditXmlText.EscapeAttribute(on)}\"/>";
        void Add(string definition)
        {
            XElement style = XElement.Parse(definition);
            _styles.AddStyle(style);        // known while the paragraph is drawn and indexed
            _addedStyles.Add(style);
        }
        string? font = _styles.StyleIdByName("Default Paragraph Font", "character");
        if (font is null)
        {
            font = FreeStyleIdLocked("DefaultParagraphFont");
            Add($"<w:style xmlns:w=\"{DocxNoteEditor.WordNamespace}\" w:type=\"character\" w:default=\"1\" w:styleId=\"{font}\"><w:name w:val=\"Default Paragraph Font\"/><w:uiPriority w:val=\"1\"/><w:semiHidden/><w:unhideWhenUsed/></w:style>");
        }
        string characters = BasedOn(font);
        const string Size = "<w:rPr><w:sz w:val=\"20\"/><w:szCs w:val=\"20\"/></w:rPr>";
        if (text is null)
        {
            text = FreeStyleIdLocked(id + "Text");
            string twin = FreeStyleIdLocked(id + "TextChar");
            Add($"<w:style xmlns:w=\"{DocxNoteEditor.WordNamespace}\" w:type=\"paragraph\" w:styleId=\"{text}\"><w:name w:val=\"{name} text\"/>{BasedOn(_styles.DefaultParagraphStyleId)}<w:link w:val=\"{twin}\"/>"
                + $"<w:uiPriority w:val=\"99\"/><w:semiHidden/><w:unhideWhenUsed/><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>{Size}</w:style>");
            Add($"<w:style xmlns:w=\"{DocxNoteEditor.WordNamespace}\" w:type=\"character\" w:customStyle=\"1\" w:styleId=\"{twin}\"><w:name w:val=\"{id} Text Char\"/>{characters}<w:link w:val=\"{text}\"/>"
                + $"<w:uiPriority w:val=\"99\"/><w:semiHidden/>{Size}</w:style>");
        }
        if (reference is null)
        {
            reference = FreeStyleIdLocked(id + "Reference");
            Add($"<w:style xmlns:w=\"{DocxNoteEditor.WordNamespace}\" w:type=\"character\" w:styleId=\"{reference}\"><w:name w:val=\"{name} reference\"/>{characters}"
                + "<w:uiPriority w:val=\"99\"/><w:semiHidden/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr></w:style>");
        }
        return new DocxNoteStyles(text, reference);
    }

    /// <summary>The id, or with a number behind it when a style has it, or had it in the undo history.</summary>
    private string FreeStyleIdLocked(string wanted)
    {
        string id = wanted;
        for (int number = 2; _styles.StyleTypeOf(id) is not null || _live?.Styles.ContainsKey(id) == true; number++) id = wanted + "n" + number.ToString(CultureInfo.InvariantCulture);
        return id;
    }
}
