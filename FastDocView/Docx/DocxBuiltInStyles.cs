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
    private static readonly Lazy<Dictionary<string, XElement>> ById = new(() =>
    {
        using Stream stream = typeof(DocxBuiltInStyles).Assembly.GetManifestResourceStream("FastDocView.wordBuiltInStyles.xml")!;
        return XDocument.Load(stream).Root!.Elements(DocxStyleCascade.W + "style").ToDictionary(style => (string)style.Attribute(DocxStyleCascade.W + "styleId")!, StringComparer.Ordinal);
    });

    /// <summary>The definition with the id English Word gives it (what another definition's w:basedOn, w:link and w:next say).</summary>
    public static XElement? WithId(string id) => ById.Value.TryGetValue(id, out XElement? style) ? style : null;

    /// <summary>The definition of the style named <paramref name="name"/> (w:name, case ignored), or null: not one of Word's.</summary>
    public static XElement? Named(string name, string type) => ById.Value.Values.FirstOrDefault(style => TypeOf(style) == type && string.Equals(NameOf(style), name, StringComparison.OrdinalIgnoreCase));

    public static IEnumerable<XElement> All => ById.Value.Values;
    public static string NameOf(XElement style) => (string)style.Element(DocxStyleCascade.W + "name")!.Attribute(DocxStyleCascade.W + "val")!;
    public static string TypeOf(XElement style) => (string)style.Attribute(DocxStyleCascade.W + "type")!;
}
