using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.DocxHtml;
using FastDocView.Html;

namespace FastDocView.Docx;

public sealed partial class DocxWindowedDocument
{
    /// <summary>A run with no size anywhere, not in the document's defaults either: 10 pt (ECMA-376 Part 1 §17.3.2.38).</summary>
    private const int SizeOfNoStyle = 20;

    private static readonly Regex TableStyleValue = new(@"<(?:[\w.-]+:)?tblStyle\s[^>]*?val\s*=\s*([""'])(.*?)\1", RegexOptions.CultureInvariant);

    /// <summary>
    /// A run format's looks in this document: Word's Grow Font moves each size from what the run shows, which its paragraph's, table's and
    /// character's styles give when it has none of its own (<see cref="DocxStyleCascade"/>). <paramref name="tableXml"/>: the table the
    /// paragraphs are in; its style as a whole counts, not its parts for a first row or column. <paramref name="clearsAll"/>: over a range, what its clearing
    /// keeps (<see cref="DocxRunFormat.KeptByClearing"/>); null: typed text.
    /// </summary>
    private DocxParagraphFormatter.RunLooks LooksLocked(DocxRunFormat format, string? tableXml = null, bool? clearsAll = null)
    {
        Func<string, bool, bool>? kept = clearsAll is bool all ? (name, word) => DocxRunFormat.KeptByClearing(name, word, all) : null;
        if (format.GrowSteps is null) return new DocxParagraphFormatter.RunLooks(format, kept: kept);
        string? tableStyle = null;
        if (tableXml is not null)
        {
            int row = tableXml.IndexOf(":tr", StringComparison.Ordinal);      // the table's own w:tblPr comes before its rows
            if (TableStyleValue.Match(tableXml, 0, row < 0 ? tableXml.Length : row) is { Success: true } value) tableStyle = DocxEditXmlText.Unescape(value.Groups[2].Value);
        }
        XNamespace w = DocxStyleCascade.W;
        return new DocxParagraphFormatter.RunLooks(format, (paragraphStyle, characterStyle) =>
        {
            WordRunFormatting shown = _styles.ResolveRun(_styles.ResolveParagraphStyleInTable(tableStyle, paragraphStyle).RunFormatting,
                characterStyle is null ? null : new XElement(w + "rPr", new XElement(w + "rStyle", new XAttribute(w + "val", characterStyle))));
            return (shown.FontSizeHalfPoints > 0 ? shown.FontSizeHalfPoints : SizeOfNoStyle, shown.ComplexScriptFontSizeHalfPoints > 0 ? shown.ComplexScriptFontSizeHalfPoints : SizeOfNoStyle);
        }, kept);
    }
}
