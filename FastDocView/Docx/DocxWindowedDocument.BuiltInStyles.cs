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
    /// <param name="isChosen">The user puts the style on text: it is in Word's lists of styles from then on (no w:semiHidden, which one that comes with a command, a note or a
    /// comment, keeps).</param>
    private string? BuiltInStyleLocked(string name, string type = "paragraph", bool isChosen = false)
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
            if (isChosen && (definition == wanted || (string?)definition.Element(w + "link")?.Attribute(w + "val") == (string)wanted.Attribute(w + "styleId")!)) style.Elements(w + "semiHidden").Remove();
            foreach (string reference in new[] { "basedOn", "link", "next" })
            {
                if (style.Element(w + reference) is not { } element) continue;
                string? other = DocxBuiltInStyles.WithId((string)element.Attribute(w + "val")!) is { } named ? Take(named) : null;
                if (other is null) element.Remove();
                else element.SetAttributeValue(w + "val", other);
            }
            DocxBuiltInStyles.Fit(style, _styles.ResolveParagraphStyle(null).RunFormatting.FontSizeHalfPoints is > 0 and int size ? size * 10 : 200, _styles.DefaultsElement,
                _styles.ChainOf((string?)style.Element(w + "basedOn")?.Attribute(w + "val")).Select(layer => layer.Style));
            if (DocxBuiltInStyles.ListOf(wordId) is { } list)
            {
                if (style.Element(w + "pPr") is null) style.Add(new XElement(w + "pPr"));      // (these have no w:rPr after it)
                style.Element(w + "pPr")!.AddFirst(new XElement(w + "numPr", new XElement(w + "numId", new XAttribute(w + "val", AddBuiltInListLocked(list, id)))));
            }
            return id;
        }
        return Take(wanted);
    }

    /// <summary>The list of a style of Word's own ("List Bullet") added to the document's, and its w:numId: a list with its style, saved into numbering.xml.</summary>
    private int AddBuiltInListLocked(XElement list, string styleId)
    {
        XNamespace w = DocxStyleCascade.W;
        DocxNumberingDefinitions numbering = _parts.Numbering;
        (int numId, int abstractId) = FreeListIdsLocked();
        var abstractNum = new XElement(list);
        abstractNum.SetAttributeValue(XNamespace.Xmlns + "w", w.NamespaceName);
        abstractNum.SetAttributeValue(w + "abstractNumId", abstractId);
        abstractNum.Element(w + "lvl")!.Element(w + "pStyle")!.SetAttributeValue(w + "val", styleId);
        var num = new XElement(w + "num", new XAttribute(XNamespace.Xmlns + "w", w.NamespaceName), new XAttribute(w + "numId", numId), new XElement(w + "abstractNumId", new XAttribute(w + "val", abstractId)));
        numbering.Add(abstractNum, num);
        _addedLists.Add((abstractNum, num));
        return numId;
    }

    /// <summary>The ids of a new list: free in numbering.xml, and named nowhere in the document (<see cref="DocxNamedIds"/>) nor by a style.</summary>
    private (int NumId, int AbstractNumId) FreeListIdsLocked()
    {
        XNamespace w = DocxStyleCascade.W;
        return _parts.Numbering.FreeIds(NamedIdsLocked().Lists.Concat(_styles.AllStyles()
            .Select(style => style.Style.Element(w + "pPr")?.Element(w + "numPr")?.Element(w + "numId") is { } numId ? DocxStyleCascade.TwipsAttribute(numId, "val") ?? 0 : 0)));
    }

    /// <summary>
    /// The lists and styles the document names without having them. Those of headers, footers and comments are read here, once (each of these parts
    /// from its start to its end), at the first list or style an edit makes and at the save of an edited header.
    /// </summary>
    private DocxNamedIds NamedIdsLocked()
    {
        DocxLiveBody live = _live ?? throw new InvalidOperationException("Only an edit makes lists and styles.");
        if (live.AreNamedIdsWhole) return live.NamedIds;
        var scanner = new DocxNamedIds();
        foreach (string part in _parts.RelatedParts.Values.Where(IsOfOtherText).Select(part => part.PartName).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (_parts.ReadPartBytes(part) is not { } bytes) continue;
            var ofPart = new DocxNotesPartScanner();
            ofPart.Feed(bytes, bytes.Length);
            scanner.Add(ofPart.Named);
        }
        live.NamedIds.Add(scanner.Without(_styles, _parts.Numbering));
        live.AreNamedIdsWhole = true;
        return live.NamedIds;

        static bool IsOfOtherText((string Type, string PartName) part) =>
            part.Type.EndsWith("/header", StringComparison.OrdinalIgnoreCase) || part.Type.EndsWith("/footer", StringComparison.OrdinalIgnoreCase)
            || part.Type.EndsWith("/comments", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The id, or with a number behind it when a style has it, or had it in the undo history, or the document or a style of it names it (<see cref="DocxNamedIds"/>).</summary>
    private string FreeStyleIdLocked(string wanted)
    {
        XNamespace w = DocxStyleCascade.W;
        HashSet<string> named = NamedIdsLocked().Styles;
        // (not those being made: what they name is made with them)
        var byStyles = new HashSet<string?>(_styles.AllStyles().Where(style => !_addedStyles.Contains(style.Style))
            .SelectMany(style => style.Style.Elements().Where(child => child.Name == w + "basedOn" || child.Name == w + "link" || child.Name == w + "next")).Select(child => (string?)child.Attribute(w + "val")));
        string id = wanted;
        for (int number = 2; _styles.StyleTypeOf(id) is not null || named.Contains(id) || byStyles.Contains(id) || _live!.Styles.ContainsKey(id); number++) id = wanted + "n" + number.ToString(CultureInfo.InvariantCulture);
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
