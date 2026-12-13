using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// An edit of whole paragraphs (a range running through them: format, delete) done once per paragraph shape. Such an edit
/// depends on the paragraph's markup and on which text elements hold text, never on the text itself (no run is split at an
/// offset inside it), so the paragraph's shape - its XML with each text element's content masked - is edited, and the texts
/// filled back in (a select-all over 50k paragraphs of a few shapes: a few edits). The edit must be such a whole-paragraph
/// edit; it may keep every text (one marker each, in order) or drop them all.
/// </summary>
public sealed class DocxParagraphShapeMemo(Func<string, (string xml, int count)> edit)
{
    private const char Marker = '\uE000';
    private const int MaxShapes = 1024;
    private static readonly Regex TextElement = new(@"<((?:[A-Za-z_][\w.-]*:)?)t(?:\s[^>]*)?>([^<]+)</\1t>", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    private readonly Dictionary<string, (string xml, int count)> _byShape = new(StringComparer.Ordinal);

    /// <summary>A memo formatting whole paragraphs; the count is each paragraph's nested runs (not formatted).</summary>
    /// <paramref name="resetParagraphs"/>: each paragraph reset too (<see cref="DocxParagraphFormatter.ResetParagraph"/>).
    public static DocxParagraphShapeMemo Formatting(DocxRunFormat format, bool resetParagraphs = false) =>
        new(xml =>
        {
            string formatted = DocxParagraphFormatter.FormatRange(xml, 0, int.MaxValue, format);
            return (resetParagraphs ? DocxParagraphFormatter.ResetParagraph(formatted) : formatted, DocxParagraphFormatter.NestedRunCount(xml, 0, int.MaxValue));
        });

    /// <summary>A memo deleting whole paragraphs' text (their markup kept).</summary>
    public static DocxParagraphShapeMemo DeletingText() =>
        new(xml => (DocxParagraphEditor.ReplaceText(xml, 0, DocxParagraphEditor.Text(xml).Length, ""), 0));

    /// <summary>The paragraph edited (as <c>edit</c> makes it) and the edit's count.</summary>
    public (string xml, int count) Apply(string paragraphXml)
    {
        if (paragraphXml.IndexOf(Marker) >= 0) return edit(paragraphXml);
        var texts = new List<(int start, int length)>();
        var shape = new StringBuilder(paragraphXml.Length);
        int copied = 0;
        for (Match match = TextElement.Match(paragraphXml); match.Success; match = match.NextMatch())
        {
            Group content = match.Groups[2];
            shape.Append(paragraphXml, copied, content.Index - copied).Append(Marker);
            texts.Add((content.Index, content.Length));
            copied = content.Index + content.Length;
        }
        if (texts.Count == 0) return edit(paragraphXml);
        string key = shape.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString();
        if (!_byShape.TryGetValue(key, out (string xml, int count) known))
        {
            known = edit(key);
            if (_byShape.Count >= MaxShapes) _byShape.Clear();
            _byShape[key] = known;
        }
        if (known.xml.IndexOf(Marker) < 0) return known;            // every text dropped
        var filled = new StringBuilder(known.xml.Length + paragraphXml.Length);
        int at = 0, text = 0;
        for (int marker = known.xml.IndexOf(Marker); marker >= 0; marker = known.xml.IndexOf(Marker, at))
        {
            if (text == texts.Count) return edit(paragraphXml);
            filled.Append(known.xml, at, marker - at).Append(paragraphXml, texts[text].start, texts[text].length);
            text++;
            at = marker + 1;
        }
        if (text != texts.Count) return edit(paragraphXml);        // a shape whose texts moved otherwise: on its own
        return (filled.Append(known.xml, at, known.xml.Length - at).ToString(), known.count);
    }
}
