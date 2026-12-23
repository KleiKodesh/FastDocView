using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// An edit of whole paragraphs (a range running through them: format, delete) done once per paragraph shape. Such an edit
/// depends on the paragraph's markup and on which text elements hold text, never on the text itself or the paragraph's ids (no run is split at an
/// offset inside it), so the paragraph's shape - its XML with each text element's content masked - is edited, and the texts
/// filled back in (a select-all over 50k paragraphs of a few shapes: a few edits). The edit must be such a whole-paragraph
/// edit; it may keep every text (one marker each, in order) or drop them all.
/// </summary>
/// <param name="byScript">The edit depends on which script the texts are of too (<see cref="DocxParagraphFormatter.IsComplex"/>): it finds a marker of the same script for each.</param>
public sealed class DocxParagraphShapeMemo(Func<string, (string xml, int count)> edit, bool byScript = false)
{
    /// <summary>What stands for a text: a letter of no script to know, or with <c>byScript</c> of the text's: another letter for Hebrew and Arabic, none for a text without letters.</summary>
    private const char Marker = '\uE000', ComplexMarker = '\uFDD0', NeutralMarker = '\uFFFC';
    private static readonly char[] Markers = [Marker, ComplexMarker, NeutralMarker];
    private int NextMarker(string xml, int from) => byScript ? xml.IndexOfAny(Markers, from) : xml.IndexOf(Marker, from);
    private char MarkerOf(string xml, int start, int length) => !byScript ? Marker : DocxParagraphFormatter.IsComplex(xml.Substring(start, length)) switch { true => ComplexMarker, false => Marker, null => NeutralMarker };
    private const int MaxShapes = 1024;
    internal static readonly Regex TextElement = new(@"<((?:[A-Za-z_][\w.-]*:)?)t(?:\s[^>]*)?>([^<]+)</\1t>", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    private readonly Dictionary<string, (string xml, int count)> _byShape = new(StringComparer.Ordinal);

    /// <summary>A memo formatting whole paragraphs; the count is each paragraph's nested runs (not formatted).</summary>
    /// <paramref name="resetParagraphs"/>: each paragraph reset too (<see cref="DocxParagraphFormatter.ResetParagraph"/>).
    public static DocxParagraphShapeMemo Formatting(DocxRunFormat format, bool resetParagraphs = false) =>
        Formatting(new DocxParagraphFormatter.RunLooks(format), resetParagraphs);

    internal static DocxParagraphShapeMemo Formatting(DocxParagraphFormatter.RunLooks looks, bool resetParagraphs) =>
        new(xml =>
        {
            string formatted = DocxParagraphFormatter.FormatRange(xml, 0, int.MaxValue, looks, out int nested);
            return (resetParagraphs ? DocxParagraphFormatter.ResetParagraph(formatted) : formatted, nested);
        }, byScript: looks.Format.GrowSteps is not null);

    /// <summary>A memo deleting whole paragraphs' text (their markup kept).</summary>
    public static DocxParagraphShapeMemo DeletingText() =>
        new(xml => (DocxParagraphEditor.ReplaceText(xml, 0, DocxParagraphEditor.Text(xml).Length, ""), 0));

    /// <summary>
    /// The next match of <see cref="TextElement"/> at or after <paramref name="from"/>, found by hand (the regex was most of a
    /// select-all format's time): the content group's start and length, and where the match ends. Same matches as the regex:
    /// a '&lt;', an optional prefix ([A-Za-z_][\w.-]*:) tried first, 't', optionally whitespace and anything up to '&gt;', '&gt;',
    /// one or more characters other than '&lt;', then "&lt;/" + the same prefix + "t&gt;".
    /// </summary>
    internal static bool NextTextContent(string xml, int from, out int contentStart, out int contentLength, out int matchEnd)
    {
        for (int open = xml.IndexOf('<', from); open >= 0; open = xml.IndexOf('<', open + 1))
        {
            int name = open + 1, prefixEnd = name;          // [name, prefixEnd): the prefix with its ':'
            if (name < xml.Length && (IsAsciiLetter(xml[name]) || xml[name] == '_'))
            {
                int at = name + 1;
                while (at < xml.Length && (IsWordCharacter(xml[at]) || xml[at] == '.' || xml[at] == '-')) at++;
                if (at < xml.Length && xml[at] == ':' && TextElementAt(xml, open, at + 1, out contentStart, out contentLength, out matchEnd)) return true;
            }
            if (TextElementAt(xml, open, prefixEnd, out contentStart, out contentLength, out matchEnd)) return true;
        }
        contentStart = contentLength = matchEnd = 0;
        return false;
    }

    /// <summary>The rest of a match with the prefix xml[open + 1, prefixEnd) (empty: no prefix).</summary>
    private static bool TextElementAt(string xml, int open, int prefixEnd, out int contentStart, out int contentLength, out int matchEnd)
    {
        contentStart = contentLength = matchEnd = 0;
        int at = prefixEnd;
        if (at >= xml.Length || xml[at] != 't') return false;
        at++;
        if (at < xml.Length && char.IsWhiteSpace(xml[at]))
        {
            at = xml.IndexOf('>', at);
            if (at < 0) return false;
        }
        if (at >= xml.Length || xml[at] != '>') return false;
        int start = at + 1, end = xml.IndexOf('<', start);
        if (end < 0 || end == start) return false;
        int prefixLength = prefixEnd - open - 1;
        // "</" + prefix + "t>"
        if (end + 4 + prefixLength > xml.Length || xml[end + 1] != '/'
            || string.CompareOrdinal(xml, end + 2, xml, open + 1, prefixLength) != 0
            || xml[end + 2 + prefixLength] != 't' || xml[end + 3 + prefixLength] != '>') return false;
        contentStart = start;
        contentLength = end - start;
        matchEnd = end + 4 + prefixLength;
        return true;
    }

    private static bool IsAsciiLetter(char c) => c is >= 'A' and <= 'Z' or >= 'a' and <= 'z';

    /// <summary>Regex \w: letters, nonspacing marks, decimal digits, connector punctuation (and a few joiners .NET adds).</summary>
    private static bool IsWordCharacter(char c)
    {
        if (c < 128) return IsAsciiLetter(c) || c is >= '0' and <= '9' or '_';
        return TextElementWord.IsMatch(c.ToString());
    }

    private static readonly Regex TextElementWord = new(@"^\w$", RegexOptions.CultureInvariant);

    /// <summary>The paragraph edited (as <c>edit</c> makes it) and the edit's count.</summary>
    public (string xml, int count) Apply(string paragraphXml)
    {
        if (NextMarker(paragraphXml, 0) >= 0) return edit(paragraphXml);
        // the start tag is not part of the shape: Word gives each paragraph a w14:paraId of its own
        int tagStart = paragraphXml.IndexOf('<'), tagEnd = tagStart < 0 ? -1 : paragraphXml.IndexOf('>', tagStart);
        if (tagEnd < 1 || paragraphXml[tagEnd - 1] == '/' || paragraphXml.IndexOf("xmlns", tagStart, tagEnd - tagStart, StringComparison.Ordinal) >= 0) return edit(paragraphXml);
        int nameEnd = tagStart + 1;
        while (nameEnd < tagEnd && !char.IsWhiteSpace(paragraphXml[nameEnd])) nameEnd++;
        string tag = paragraphXml.Substring(0, tagEnd + 1), opening = paragraphXml.Substring(tagStart, nameEnd - tagStart) + ">";
        var texts = new List<(int start, int length)>();
        var shape = new StringBuilder(paragraphXml.Length).Append(opening);
        int copied = tagEnd + 1;
        for (int from = copied; NextTextContent(paragraphXml, from, out int contentStart, out int contentLength, out int matchEnd); from = matchEnd)
        {
            shape.Append(paragraphXml, copied, contentStart - copied).Append(MarkerOf(paragraphXml, contentStart, contentLength));
            texts.Add((contentStart, contentLength));
            copied = contentStart + contentLength;
        }
        if (texts.Count == 0) return edit(paragraphXml);
        string key = shape.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString();
        if (!_byShape.TryGetValue(key, out (string xml, int count) known))
        {
            known = edit(key);
            if (_byShape.Count >= MaxShapes) _byShape.Clear();
            _byShape[key] = known;
        }
        if (!known.xml.StartsWith(opening, StringComparison.Ordinal)) return edit(paragraphXml);
        if (NextMarker(known.xml, 0) < 0) return (string.Concat(tag, known.xml.Substring(opening.Length)), known.count);            // every text dropped
        var filled = new StringBuilder(known.xml.Length + paragraphXml.Length).Append(tag);
        int at = opening.Length, text = 0;
        for (int marker = NextMarker(known.xml, 0); marker >= 0; marker = NextMarker(known.xml, at))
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
