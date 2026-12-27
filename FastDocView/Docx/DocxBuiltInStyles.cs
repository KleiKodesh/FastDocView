using System.IO;
using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// Word's built-in styles as Word 16 writes them into styles.xml when they are first used (Docx/wordBuiltInStyles.xml, taken from Word's own files:
/// docs/EDIT-FIDELITY.md, "Built-in styles"). Read once, when an edit first needs a style its document has not.
/// </summary>
internal static class DocxBuiltInStyles
{
    private static readonly Lazy<XElement> Root = new(() =>
    {
        using Stream stream = typeof(DocxBuiltInStyles).Assembly.GetManifestResourceStream("FastDocView.wordBuiltInStyles.xml")!;
        return XDocument.Load(stream).Root!;
    });

    private static readonly Lazy<Dictionary<string, XElement>> ById = new(() =>
        Root.Value.Elements(DocxStyleCascade.W + "style").ToDictionary(style => (string)style.Attribute(DocxStyleCascade.W + "styleId")!, StringComparer.Ordinal));

    /// <summary>The definition with the id English Word gives it (what another definition's w:basedOn, w:link and w:next say).</summary>
    public static XElement? WithId(string id) => ById.Value.TryGetValue(id, out XElement? style) ? style : null;

    /// <summary>The definition of the style named <paramref name="name"/> (w:name, case ignored), or null: not one of Word's.</summary>
    public static XElement? Named(string name, string type) => ById.Value.Values.FirstOrDefault(style => TypeOf(style) == type && string.Equals(NameOf(style), name, StringComparison.OrdinalIgnoreCase));

    /// <summary>The list ("List Bullet", "List Number 2", ...) a style of Word's own numbers its paragraphs by: a w:abstractNum without an id; null for the others.</summary>
    public static XElement? ListOf(string id) =>
        Root.Value.Elements(DocxStyleCascade.W + "abstractNum").FirstOrDefault(list => (string?)list.Element(DocxStyleCascade.W + "lvl")?.Element(DocxStyleCascade.W + "pStyle")?.Attribute(DocxStyleCascade.W + "val") == id);

    /// <summary>
    /// The definition for a document, as Word writes it there: an indent of so many text sizes ("toc 2", "index 1") at its text's size (<paramref name="textTwips"/>), and
    /// without the spacing, fonts and sizes that the document's <paramref name="defaults"/> (w:docDefaults) and the styles it is <paramref name="basedOn"/> (the furthest first) say already.
    /// </summary>
    public static void Fit(XElement style, int textTwips, XElement? defaults, IEnumerable<XElement> basedOn)
    {
        XNamespace w = DocxStyleCascade.W;
        if (style.Element(w + "pPr")?.Element(w + "ind") is { } indent && indent.Attribute("sized") is { } sized)
        {
            sized.Remove();
            foreach (XAttribute value in indent.Attributes()) value.Value = ((int)value * textTwips / 240).ToString(System.Globalization.CultureInfo.InvariantCulture);
        }
        if (style.Element(w + "pPr")?.Element(w + "spacing") is { } spacing && spacing.Attribute("normal") is { } normal)
        {
            normal.Remove();
            spacing.SetAttributeValue(w + "after", (string?)defaults?.Element(w + "pPrDefault")?.Element(w + "pPr")?.Element(w + "spacing")?.Attribute(w + "after") ?? "0");
        }
        var under = new List<XElement>();
        foreach (string part in new[] { "pPrDefault", "rPrDefault" })
            if (defaults?.Element(w + part) is { } said) under.Add(said);
        if (TypeOf(style) == "paragraph") under.AddRange(basedOn);      // (Word's linked character styles say again what their base says)
        foreach ((string group, string name) in new[] { ("pPr", "spacing"), ("rPr", "rFonts"), ("rPr", "sz"), ("rPr", "szCs") })
        {
            if (style.Element(w + group)?.Element(w + name) is not { } own) continue;
            var held = new Dictionary<XName, string>();
            foreach (XElement layer in under)
                foreach (XAttribute value in layer.Elements(w + group).Elements(w + name).Attributes())
                {
                    if (value.Name == w + "ascii" || value.Name == w + "hAnsi" || value.Name == w + "eastAsia") held.Remove(value.Name + "Theme");
                    else if (value.Name == w + "cs") held.Remove(w + "cstheme");
                    held[value.Name] = value.Value;
                }
            bool IsSaid(XName attribute) => held.TryGetValue(attribute, out string? same) && same == (string?)own.Attribute(attribute);
            bool isLineSaid = IsSaid(w + "line") && IsSaid(w + "lineRule");      // a line height and its kind are one
            foreach (XAttribute value in own.Attributes().ToList())
                if (value.Name == w + "line" || value.Name == w + "lineRule" ? isLineSaid : IsSaid(value.Name)) value.Remove();
            if (own.HasAttributes) continue;
            XElement holder = own.Parent!;
            own.Remove();
            if (!holder.HasElements) holder.Remove();
        }
    }

    public static IEnumerable<XElement> All => ById.Value.Values;
    public static string NameOf(XElement style) => (string)style.Element(DocxStyleCascade.W + "name")!.Attribute(DocxStyleCascade.W + "val")!;
    public static string TypeOf(XElement style) => (string)style.Attribute(DocxStyleCascade.W + "type")!;
}
