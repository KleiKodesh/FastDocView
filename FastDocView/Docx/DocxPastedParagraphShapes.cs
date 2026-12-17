using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// A rich paste's paragraphs formatted once per shape. A pasted paragraph of its own (neither the first nor the last of the
/// paste) is one text element holding the pasted text; what its runs' formats, its style and its list make of it depends on the
/// markup around that text and on each run's edges (a space at an edge needs xml:space), never on the characters between. So the
/// paragraph is formatted with a marker for each run's inner text, and the texts are filled in: a paste of 100k paragraphs of a
/// few shapes is a few edits (as <see cref="DocxParagraphShapeMemo"/> for whole-paragraph edits).
/// </summary>
internal sealed class DocxPastedParagraphShapes
{
    private const char Marker = '';
    private const int MaxShapes = 1024;
    private readonly Dictionary<string, string[]?> _byShape = new(StringComparer.Ordinal);
    private readonly Dictionary<DocxRunFormat, int> _formats = [];

    /// <summary>
    /// <paramref name="paragraphXml"/> after <paramref name="edit"/>, which is given the paragraph and its runs and formats, styles
    /// and numbers it; <paramref name="extra"/> names what else the edit depends on (the style, the list).
    /// </summary>
    public string Apply(string paragraphXml, DocxPastedRun[] runs, string extra, Func<string, DocxPastedRun[], string> edit)
    {
        if (!DocxParagraphShapeMemo.NextTextContent(paragraphXml, 0, out int contentStart, out int contentLength, out int matchEnd)
            || DocxParagraphShapeMemo.NextTextContent(paragraphXml, matchEnd, out _, out _, out _)
            || paragraphXml.IndexOf(Marker) >= 0) return edit(paragraphXml, runs);
        var masks = new StringBuilder();
        var content = new StringBuilder(contentLength);
        var key = new StringBuilder(extra).Append('\0');
        var masked = new DocxPastedRun[runs.Length];
        var inner = new List<string>(runs.Length);
        for (int i = 0; i < runs.Length; i++)
        {
            // a change of case reads the characters themselves
            if (runs[i].Format is { DependsOnText: true } || !TryMask(runs[i].Text, out string mask, out string? text)) return edit(paragraphXml, runs);
            masked[i] = runs[i] with { Text = mask };
            if (text is not null) inner.Add(DocxEditXmlText.Escape(text));
            masks.Append(mask);
            content.Append(DocxEditXmlText.Escape(runs[i].Text));
            int format = 0;
            if (runs[i].Format is { } set && !_formats.TryGetValue(set, out format)) _formats[set] = format = _formats.Count + 1;
            key.Append(mask).Append('\0').Append(format).Append('\0');
        }
        // the text element holds exactly the pasted text (no tab or break became an element of its own)
        if (content.Length != contentLength || string.CompareOrdinal(content.ToString(), 0, paragraphXml, contentStart, contentLength) != 0)
            return edit(paragraphXml, runs);
        int contentEnd = contentStart + contentLength;
        string shape = key.Append(paragraphXml, 0, contentStart).Append('\0').Append(paragraphXml, contentEnd, paragraphXml.Length - contentEnd).ToString();
        if (!_byShape.TryGetValue(shape, out string[]? parts))
        {
            string made = edit(string.Concat(paragraphXml.Substring(0, contentStart), masks.ToString(), paragraphXml.Substring(contentEnd)), masked);
            parts = made.Split(Marker);
            if (parts.Length != inner.Count + 1) parts = null;       // a marker lost or doubled: such paragraphs on their own
            if (_byShape.Count >= MaxShapes) _byShape.Clear();
            _byShape[shape] = parts;
        }
        if (parts is null) return edit(paragraphXml, runs);
        var filled = new StringBuilder(paragraphXml.Length + 64).Append(parts[0]);
        for (int i = 0; i < inner.Count; i++) filled.Append(inner[i]).Append(parts[i + 1]);
        return filled.ToString();
    }

    /// <summary>
    /// A run's text with a marker for what is between its edge spaces (<paramref name="inner"/>); a run of spaces with nothing
    /// between the edges, or an empty one, stays as it is (inner null). False: a character not written as itself in a text element.
    /// </summary>
    private static bool TryMask(string text, out string mask, out string? inner)
    {
        (mask, inner) = (text, null);
        foreach (char c in text)
            if (c < ' ' || char.IsSurrogate(c) || c is '￾' or '￿' or Marker) return false;
        if (text.Length == 0 || (text.Length == 1 && char.IsWhiteSpace(text[0]))) return true;
        int start = char.IsWhiteSpace(text[0]) ? 1 : 0, end = char.IsWhiteSpace(text[text.Length - 1]) ? text.Length - 1 : text.Length;
        if (end <= start) return true;
        inner = text.Substring(start, end - start);
        mask = string.Concat(text.Substring(0, start), Marker.ToString(), text.Substring(end));
        return true;
    }
}
