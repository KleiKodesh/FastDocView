using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// Word's "Update to Match Selection" (a style of Home > Styles): the paragraph style <paramref name="StyleName"/> gets the look of the
/// range's first text (its paragraph's style and direct formatting, its first run's), and goes on the range's paragraphs, the direct
/// formatting it now gives taken off them. Every other paragraph of the style follows. One undo step.
/// </summary>
/// <param name="StyleDefinition">The w:style added when the document has no style of the name (a notebook's heading, say); null: refused then.</param>
/// <param name="Format">A format pending at the caret: part of the look.</param>
public sealed record DocxParagraphUpdateStyle(int EndBlock, string StyleName, int Offset, int EndOffset, string? StyleDefinition = null, DocxRunFormat? Format = null) : DocxParagraphEdit;

/// <summary>The user's own style (w:customStyle) under a new name; its id, and so every paragraph, stays. One undo step.</summary>
public sealed record DocxRenameStyle(string StyleId, string NewName) : DocxParagraphEdit;

/// <summary>
/// The user's own style deleted: its paragraphs become the default style's, styles based on it are based on what it was based
/// on (both from memory, not checked in Word). One undo step.
/// </summary>
public sealed record DocxDeleteStyle(string StyleId) : DocxParagraphEdit;

/// <summary>A paragraph style's definition made over to a paragraph's look.</summary>
internal static class DocxStyleUpdate
{
    private static readonly XNamespace W = DocxStyleCascade.W;

    /// <summary>A style's own matters, not taken from another style's look: its list and its place in the outline.</summary>
    private static readonly HashSet<string> OfTheStyle = new(StringComparer.Ordinal) { "numPr", "outlineLvl" };
    private static readonly HashSet<string> NotOfAStyle = new(StringComparer.Ordinal) { "rPr", "sectPr", "pPrChange", "rPrChange" };

    /// <summary>Attributes that say the same thing: one set takes the place of all of its group (w:ind, w:rFonts).</summary>
    private static readonly string[][] AttributeGroups =
    [
        ["left", "start", "leftChars", "startChars"], ["right", "end", "rightChars", "endChars"], ["firstLine", "hanging", "firstLineChars", "hangingChars"],
        ["ascii", "asciiTheme"], ["hAnsi", "hAnsiTheme"], ["eastAsia", "eastAsiaTheme"], ["cs", "cstheme"],
    ];

    /// <summary>
    /// <paramref name="style"/> with the properties of <paramref name="layers"/> (styles, the furthest first: what the paragraph's
    /// style has over <paramref name="basedOn"/>) and over them <paramref name="direct"/> (a w:style holding the paragraph's direct
    /// formatting), in place of its own but its list and outline level (<paramref name="own"/>).
    /// </summary>
    public static XElement Updated(XElement style, IReadOnlyList<XElement> own, IReadOnlyList<(string Id, XElement Style)> layers, XElement direct, string? basedOn)
    {
        XElement paragraph = new(W + "pPr"), run = new(W + "rPr");
        foreach ((_, XElement layer) in layers)
        {
            Merge(paragraph, layer.Element(W + "pPr"), name => !OfTheStyle.Contains(name));
            Merge(run, layer.Element(W + "rPr"), _ => true);
        }
        Merge(paragraph, direct.Element(W + "pPr"), name => !OfTheStyle.Contains(name));
        Merge(run, direct.Element(W + "rPr"), _ => true);

        foreach (XElement property in own) paragraph.Add(new XElement(property));

        var made = new XElement(style);
        made.Elements(W + "pPr").Remove();
        made.Elements(W + "rPr").Remove();
        SetBasedOn(made, basedOn);
        // pPr and rPr after the rest of a paragraph style's elements (ECMA-376 CT_Style's sequence)
        if (paragraph.HasElements) made.Add(Ordered(paragraph, DocxParagraphPropertyXml.Order));
        if (run.HasElements) made.Add(Ordered(run, DocxParagraphFormatter.RunPropertyOrder));
        return made;
    }

    /// <summary>
    /// A style whose base is deleted: it gets what the base gave it, list and outline level too, and goes on from the base's own (<paramref name="basedOn"/>), so that no text changes its
    /// look: as Word (word-edit-fidelity `style-delete-base`), a named difference from LibreOffice, whose dependents are only put on the deleted one's parent and lose the look
    /// (sw/source/core/attr/format.cxx SwFormat::Destr).
    /// </summary>
    public static XElement WithBase(XElement style, XElement deleted, string? basedOn)
    {
        if ((string?)style.Attribute(W + "type") is not ("paragraph" or "character"))      // a table's or a list's holds more than a look
        {
            SetBasedOn(style, basedOn);
            return style;
        }
        XElement? Held(params string[] path) => new[] { style, deleted }.Select(layer => path.Aggregate(layer.Element(W + "pPr"), (at, name) => at?.Element(W + name))).FirstOrDefault(found => found is not null);
        var own = new List<XElement>();
        if (new[] { Held("numPr", "ilvl"), Held("numPr", "numId") }.Where(part => part is not null).ToList() is { Count: > 0 } list) own.Add(new XElement(W + "numPr", list));
        if (Held("outlineLvl") is { } outline) own.Add(outline);
        return Updated(style, own, [("", deleted)], style, basedOn);
    }

    /// <summary>The w:rPr a character style gives with those it is based on (<paramref name="chain"/>, the furthest first).</summary>
    public static XElement RunLookOf(IEnumerable<XElement> chain)
    {
        var look = new XElement(W + "rPr");
        foreach (XElement style in chain) Merge(look, style.Element(W + "rPr"), _ => true);
        return look;
    }

    /// <summary>w:basedOn set (null: none) in its place: after the name and the aliases.</summary>
    public static void SetBasedOn(XElement style, string? basedOn)
    {
        style.Elements(W + "basedOn").Remove();
        if (basedOn is null) return;
        var element = new XElement(W + "basedOn", new XAttribute(W + "val", basedOn));
        if ((style.Element(W + "aliases") ?? style.Element(W + "name")) is { } before) before.AddAfterSelf(element);
        else style.AddFirst(element);
    }

    /// <summary>
    /// The w:style <paramref name="definition"/> made from a paragraph in a table, with what the table's style (<paramref name="table"/>: its layers, the furthest first) gives the
    /// text there and the paragraph's own style (<paramref name="chain"/>) and look do not: a style made from an example is all of its look, in Word
    /// (word-edit-fidelity `select-end-create-style-cell`) and in LibreOffice, where a table style's properties are the paragraph's own once read
    /// (sw/source/writerfilter/dmapper/DomainMapperTableHandler.cxx ApplyParagraphPropertiesFromTableStyle). Toggles are left out: set by the
    /// table's style and the paragraph's at once they cancel each other (ECMA-376 Part 1 17.7.3).
    /// </summary>
    public static XElement WithTable(XElement definition, IReadOnlyList<XElement> table, IReadOnlyList<XElement> chain)
    {
        if (table.Count == 0) return definition;
        var made = new XElement(definition);
        foreach ((string part, string[] order) in new[] { ("pPr", DocxParagraphPropertyXml.Order), ("rPr", DocxParagraphFormatter.RunPropertyOrder) })
        {
            var look = new XElement(W + part);
            foreach (XElement layer in table) Merge(look, layer.Element(W + part), name => !OfTheStyle.Contains(name) && !DocxStyleFromText.Toggles.Contains(name));
            foreach (XElement set in chain.SelectMany(style => style.Element(W + part)?.Elements() ?? []))
            {
                if (look.Element(set.Name) is not { } held) continue;
                if (set.Name.LocalName is "ind" or "rFonts" or "lang" || set.Name.LocalName == "spacing" && set.Attribute(W + "val") is null)
                    foreach (string name in set.Attributes().SelectMany(attribute => AttributeGroups.FirstOrDefault(group => group.Contains(attribute.Name.LocalName)) ?? [attribute.Name.LocalName]).ToList())
                        held.SetAttributeValue(W + name, null);
                else held.Remove();
                if (!held.HasAttributes && !held.HasElements) held.Remove();
            }
            Merge(look, made.Element(W + part), _ => true);
            made.Elements(W + part).Remove();
            if (look.HasElements) made.Add(Ordered(look, order));
        }
        return made;
    }

    private static void Merge(XElement target, XElement? source, Func<string, bool> takes)
    {
        if (source is null) return;
        foreach (XElement child in source.Elements())
        {
            string name = child.Name.Namespace == W ? child.Name.LocalName : "";
            if (NotOfAStyle.Contains(name) || !takes(name)) continue;
            XElement? held = target.Element(child.Name);
            if (held is null) target.Add(new XElement(child));
            // each attribute is inherited on its own; a w:spacing with w:val is a run's (one value)
            else if (name is "ind" or "rFonts" or "lang" || (name == "spacing" && child.Attribute(W + "val") is null))
            {
                foreach (XAttribute attribute in child.Attributes())
                    if (AttributeGroups.FirstOrDefault(group => group.Contains(attribute.Name.LocalName)) is { } group)
                        foreach (string same in group) held.SetAttributeValue(W + same, null);
                foreach (XAttribute attribute in child.Attributes()) held.SetAttributeValue(attribute.Name, attribute.Value);
            }
            else if (name == "pBdr")
            {
                foreach (XElement side in child.Elements())
                {
                    held.Elements(side.Name).Remove();
                    held.Add(new XElement(side));
                }
                held.ReplaceNodes(held.Elements().OrderBy(side => Array.IndexOf(DocxParagraphPropertyXml.BorderOrder, side.Name.LocalName)).ToList());
            }
            else if (name == "tabs")
            {
                foreach (XElement tab in child.Elements())
                {
                    held.Elements().Where(other => (string?)other.Attribute(W + "pos") == (string?)tab.Attribute(W + "pos")).Remove();
                    held.Add(new XElement(tab));
                }
            }
            else held.ReplaceWith(new XElement(child));
        }
    }

    private static XElement Ordered(XElement properties, string[] order)
    {
        int Rank(XElement child) => child.Name.Namespace == W && Array.IndexOf(order, child.Name.LocalName) is >= 0 and var rank ? rank : order.Length;
        return new XElement(properties.Name, properties.Elements().OrderBy(Rank).ToList());
    }
}
