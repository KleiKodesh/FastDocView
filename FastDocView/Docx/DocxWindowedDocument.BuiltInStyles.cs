using System.Globalization;
using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>The one place an edit gets a built-in style of Word from, put into the document the first time it is used.</summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>
    /// The id of Word's built-in style <paramref name="name"/> (its w:name in any language's Word: "heading 1", "footnote text", "List Paragraph"). The
    /// document's own is used as it is; one it has not is made as Word writes it (<see cref="DocxBuiltInStyles"/>), with those it is based on, linked to or
    /// followed by, and goes on the undo step of the edit being made (<see cref="_addedStyles"/>: none stays when the edit changed nothing). Null: not
    /// a style of Word's, or the document has no styles part.
    /// </summary>
    private string? BuiltInStyleLocked(string name, string type = "paragraph")
    {
        if (_styles.StyleIdByName(name, type) is { } held) return held;
        if (_parts.PartNames.Styles is not { } part || !_parts.HasPart(part) || DocxBuiltInStyles.Named(name, type) is not { } wanted) return null;
        XNamespace w = DocxStyleCascade.W;
        var ids = new Dictionary<string, string?>(StringComparer.Ordinal);      // Word's id -> the document's
        string? Take(XElement definition)
        {
            string wordId = (string)definition.Attribute(w + "styleId")!;
            if (ids.TryGetValue(wordId, out string? id)) return id;
            string kind = DocxBuiltInStyles.TypeOf(definition);
            id = kind == "paragraph" && definition.Attribute(w + "default") is not null ? _styles.DefaultParagraphStyleId : _styles.StyleIdByName(DocxBuiltInStyles.NameOf(definition), kind);
            if (id is not null || kind == "paragraph" && definition.Attribute(w + "default") is not null) return ids[wordId] = id;      // no Normal: the defaults are what it is based on
            id = ids[wordId] = FreeStyleIdLocked(wordId);
            var style = new XElement(definition);
            style.SetAttributeValue(w + "styleId", id);
            _styles.AddStyle(style);        // known while the paragraph is drawn and indexed
            _addedStyles.Add(style);
            foreach (string reference in new[] { "basedOn", "link", "next" })
            {
                if (style.Element(w + reference) is not { } element) continue;
                string? other = DocxBuiltInStyles.WithId((string)element.Attribute(w + "val")!) is { } named ? Take(named) : null;
                if (other is null) element.Remove();
                else element.SetAttributeValue(w + "val", other);
            }
            return id;
        }
        return Take(wanted);
    }

    /// <summary>The id, or with a number behind it when a style has it, or had it in the undo history.</summary>
    private string FreeStyleIdLocked(string wanted)
    {
        string id = wanted;
        for (int number = 2; _styles.StyleTypeOf(id) is not null || _live?.Styles.ContainsKey(id) == true; number++) id = wanted + "n" + number.ToString(CultureInfo.InvariantCulture);
        return id;
    }

    /// <summary>
    /// The styles of a note's text and mark, "footnote text" / "footnote reference" or "endnote text" / "endnote reference"; with <paramref name="make"/> those the
    /// document has not are made. Null: it has none (or no styles part to add them to).
    /// </summary>
    private DocxNoteStyles NoteStylesLocked(WordDocumentNoteKind kind, bool make)
    {
        string name = kind == WordDocumentNoteKind.Footnote ? "footnote" : "endnote";
        string? Style(string of, string type) => make ? BuiltInStyleLocked(of, type) : _styles.StyleIdByName(of, type);
        return new DocxNoteStyles(Style(name + " text", "paragraph"), Style(name + " reference", "character"));
    }
}
