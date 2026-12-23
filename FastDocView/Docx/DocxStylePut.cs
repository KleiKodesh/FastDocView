using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.DocxHtml;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>
/// A paragraph style put on paragraphs as Word does it (measured: docs/EDIT-FIDELITY.md, "Paragraph styles"): their direct paragraph properties
/// go but the writing direction (which Word drops too; LibreOffice keeps it as an aspect of the language, sw/source/core/doc/docfmt.cxx
/// lcl_RstAttr, tdf#151857), and of the text's direct look what covers most of the first paragraph, each property on its own.
/// </summary>
internal sealed class DocxStylePut(string? styleId, Func<string?, string, string?> styleValue, Func<string, bool>? isOnByDefault = null)
{
    /// <summary>The run properties a style takes the place of. Word leaves the others: highlight, shading, border, superscript, text width, text effects, language, direction.</summary>
    private static readonly HashSet<string> Taken = new(StringComparer.Ordinal)
        { "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "u", "color", "spacing", "kern", "position", "em", "sz", "szCs", "rFonts" };
    private static readonly HashSet<string> Toggles = new(StringComparer.Ordinal)
        { "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint" };
    /// <summary>One face each: Word counts and drops them apart.</summary>
    private static readonly string[] Faces = ["ascii", "hAnsi", "eastAsia", "cs"];
    private static readonly Regex Attribute = new(@"([\w.:-]+)\s*=\s*(?:""([^""]*)""|'([^']*)')", RegexOptions.CultureInvariant | RegexOptions.Compiled);

    /// <summary>The value of each property that covers most of the first paragraph; null: no paragraph was counted yet.</summary>
    private Dictionary<string, string>? _most;
    private DocxParagraphShapeMemo? _memo;
    /// <summary>The style the paragraph being made had.</summary>
    private string? _before;

    /// <summary>The paragraph with the style; the first one given decides which looks go, from all of them.</summary>
    public string Apply(string paragraphXml)
    {
        _most ??= MostOf(paragraphXml);
        // the text itself is not read any more: paragraphs of one shape are made once
        return (_memo ??= new DocxParagraphShapeMemo(xml => (Put(xml), 0))).Apply(paragraphXml).xml;
    }

    /// <summary>The paragraph's own runs (a link's, a tracked change's, a content control's too; not a text box's): the run's tag and its w:rPr's, -1 for none.</summary>
    private static List<(int run, int properties)> RunsOf(List<DocxEditXmlTag> tags)
    {
        var runs = new List<(int, int)>();
        string prefix = tags[0].Prefix;
        for (int i = 1; i < tags.Count; i++)
        {
            if (tags[i].LocalName != "r" || tags[i].Prefix != prefix || tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            if (tags[i].Kind == DocxEditXmlTagKind.Empty) continue;
            int properties = -1;
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, i)) if (tags[child].LocalName == "rPr" && tags[child].Prefix == prefix) { properties = child; break; }
            runs.Add((i, properties));
            i = DocxEditXmlTags.CloseOf(tags, i);
        }
        return runs;
    }

    /// <summary>The value of each property the most characters have, when no fewer have it than have none of their own. The mark is a character, a field's marks and code too.</summary>
    private Dictionary<string, string> MostOf(string xml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        var most = new Dictionary<string, string>(StringComparer.Ordinal);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return most;
        string? before = DocxParagraphStyles.StyleIdOf(xml);
        // property -> value -> characters, in the text's order
        var counts = new Dictionary<string, List<(string value, int length)>>(StringComparer.Ordinal);
        int total = 0;
        bool hasProperties = false;
        void Count(int properties, int length)
        {
            total += length;
            if (length == 0 || properties < 0) return;
            foreach ((string name, string value) in ValuesOf(xml, tags, properties))
            {
                if (!counts.TryGetValue(name, out List<(string value, int length)>? values)) counts[name] = values = [];
                int at = values.FindIndex(known => known.value == value);
                if (at < 0) values.Add((value, length)); else values[at] = (value, values[at].length + length);
            }
        }
        foreach ((int run, int properties) in RunsOf(tags)) Count(properties, LengthOf(xml, tags, run));
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (tags[child].Prefix != tags[0].Prefix) continue;
            // to Word a link is a field: three marks and its code, unformatted
            else if (tags[child].LocalName == "hyperlink") total += 3 + " HYPERLINK \\l \"\" ".Length + (AttributesOf(xml, tags[child]).FirstOrDefault(held => held.name == "anchor").value?.Length ?? 0);
            else if (tags[child].LocalName == "pPr") { Count(MarkOf(tags, child), 1); hasProperties = true; }
        if (!hasProperties) total++;      // the mark, with no look of its own
        foreach (KeyValuePair<string, List<(string value, int length)>> counted in counts)
        {
            (string name, List<(string value, int length)> values) = (counted.Key, counted.Value);
            string? plain = styleValue(before, name);
            int others = total - values.Sum(value => value.length) + values.Where(value => value.value == plain).Sum(value => value.length);
            (string value, int length) longest = ("", others - 1);     // as many as have none is enough (style-count-tie)
            foreach ((string value, int length) held in values) if (held.value != plain && held.length > longest.length) longest = held;
            if (longest.value.Length > 0) most[name] = longest.value;
        }
        return most;
    }

    private static int MarkOf(List<DocxEditXmlTag> tags, int pPr)
    {
        if (tags[pPr].Kind != DocxEditXmlTagKind.Empty)
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, pPr)) if (tags[child].LocalName == "rPr" && tags[child].Prefix == tags[pPr].Prefix) return child;
        return -1;
    }

    /// <summary>The characters a run is to Word: its text, a field's code; one for a tab, a break, a mark, a picture.</summary>
    private static int LengthOf(string xml, List<DocxEditXmlTag> tags, int run)
    {
        int length = 0;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, run))
        {
            if (tags[child].LocalName is "rPr" or "lastRenderedPageBreak") continue;
            if (tags[child].LocalName is not ("t" or "delText" or "instrText" or "delInstrText")) { length++; continue; }
            if (tags[child].Kind != DocxEditXmlTagKind.Empty) length += DocxEditXmlText.Unescape(xml.Substring(tags[child].End, tags[DocxEditXmlTags.CloseOf(tags, child)].Start - tags[child].End)).Length;
        }
        return length;
    }

    private static IEnumerable<(string name, string value)> AttributesOf(string xml, DocxEditXmlTag tag)
    {
        foreach (Match match in Attribute.Matches(xml.Substring(tag.Start, tag.End - tag.Start)))
        {
            string name = match.Groups[1].Value;
            yield return (name.Substring(name.IndexOf(':') + 1), match.Groups[2].Success ? match.Groups[2].Value : match.Groups[3].Value);
        }
    }

    /// <summary>The properties of a w:rPr a style takes the place of, with their values as <see cref="Values"/> writes them.</summary>
    private static IEnumerable<(string name, string value)> ValuesOf(string xml, List<DocxEditXmlTag> tags, int properties)
    {
        if (tags[properties].Kind == DocxEditXmlTagKind.Empty) yield break;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, properties))
        {
            if (tags[child].Prefix != tags[properties].Prefix || !Taken.Contains(tags[child].LocalName)) continue;
            foreach ((string, string) held in Values(tags[child].LocalName, AttributesOf(xml, tags[child]))) yield return held;
        }
    }

    /// <summary>A property's names and values, whoever wrote it: on / off as "1" / "0", the fonts by face, the others' attributes in order.</summary>
    internal static IEnumerable<(string name, string value)> Values(string name, IEnumerable<(string name, string value)> attributes)
    {
        List<(string name, string value)> held = attributes.ToList();
        if (Toggles.Contains(name)) return [(name, held.FirstOrDefault(attribute => attribute.name == "val").value is { } value && !DocxOnOff.IsOn(value) ? "0" : "1")];
        if (name == "rFonts") return Faces.Select(face => ("rFonts " + face, ValueOfFace(held, face))).Where(face => face.Item2.Length > 0);
        return [(name, string.Join(" ", held.OrderBy(attribute => attribute.name, StringComparer.Ordinal).Select(attribute => attribute.name + "=" + attribute.value)))];
    }

    private static bool IsOfFace(string attribute, string face) => attribute == face || attribute == face + "Theme" || face == "cs" && attribute == "cstheme";
    private static string ValueOfFace(List<(string name, string value)> attributes, string face) => string.Join(" ", attributes.Where(held => IsOfFace(held.name, face)).Select(held => held.name + "=" + held.value));

    /// <summary>The style, no direct paragraph properties, and the looks gone that <see cref="IsGone"/> names.</summary>
    private string Put(string paragraphXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return DocxParagraphFormatter.SetStyle(paragraphXml, styleId);
        _before = DocxParagraphStyles.StyleIdOf(paragraphXml);
        var made = new StringBuilder(paragraphXml.Length);
        int copied = 0;
        void Replace(int tag, string with)
        {
            made.Append(paragraphXml, copied, tags[tag].Start - copied).Append(with);
            copied = tags[DocxEditXmlTags.CloseOf(tags, tag)].End;
        }
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != "pPr" || tags[child].Prefix != tags[0].Prefix) continue;
            Replace(child, ParagraphProperties(paragraphXml, tags, child));
            break;
        }
        foreach ((_, int properties) in RunsOf(tags))
            if (properties >= 0) Replace(properties, RunProperties(paragraphXml, tags, properties));
        return DocxParagraphFormatter.SetStyle(made.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString(), styleId);
    }

    private string ParagraphProperties(string xml, List<DocxEditXmlTag> tags, int pPr)
    {
        if (tags[pPr].Kind == DocxEditXmlTagKind.Empty) return "";
        var kept = new StringBuilder();
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, pPr))
        {
            if (tags[child].Prefix == tags[pPr].Prefix && tags[child].LocalName == "rPr") kept.Append(RunProperties(xml, tags, child));
            // the writing direction; the section's end and the tracked change; a table's conditions: not the paragraph's look
            else if (tags[child].Prefix != tags[pPr].Prefix || tags[child].LocalName is "bidi" or "sectPr" or "pPrChange" or "cnfStyle" or "divId") kept.Append(xml, tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
        }
        return kept.Length == 0 ? "" : $"<{tags[pPr].Name}>{kept}</{tags[pPr].Name}>";
    }

    /// <summary>The w:rPr tags[<paramref name="properties"/>] without what goes; whole when it has a character style (Word leaves such text its look), "" when nothing is left.</summary>
    private string RunProperties(string xml, List<DocxEditXmlTag> tags, int properties)
    {
        if (tags[properties].Kind == DocxEditXmlTagKind.Empty) return "";
        int close = DocxEditXmlTags.CloseOf(tags, properties);
        List<int> children = DocxEditXmlTags.ChildrenOf(tags, properties);
        string prefix = tags[properties].Prefix;
        if (children.Any(child => tags[child].LocalName == "rStyle" && tags[child].Prefix == prefix)) return xml.Substring(tags[properties].Start, tags[close].End - tags[properties].Start);
        var kept = new StringBuilder();
        foreach (int child in children)
        {
            string element = xml.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start), name = tags[child].LocalName;
            if (tags[child].Prefix != prefix || !Taken.Contains(name)) { kept.Append(element); continue; }
            List<(string name, string value)> attributes = AttributesOf(xml, tags[child]).ToList();
            List<string> gone = Values(name, attributes).Where(IsGone).Select(held => held.name).ToList();
            if (gone.Count == 0) kept.Append(element);
            else if (name == "rFonts")
            {
                List<string> left = Attribute.Matches(element).Cast<Match>().Where(match => !gone.Any(face => IsOfFace(match.Groups[1].Value.Substring(match.Groups[1].Value.IndexOf(':') + 1), face.Substring(7)))).Select(match => match.Value).ToList();
                if (left.Count > 0) kept.Append($"<{tags[child].Name} {string.Join(" ", left)}/>");
            }
        }
        return kept.Length == 0 ? "" : $"<{tags[properties].Name}>{kept}</{tags[properties].Name}>";
    }

    /// <summary>
    /// What most of the first paragraph had; what the new style gives itself; what the old one gave (Word does not even read a value that says what the
    /// paragraph's style says); a toggle turned off (style-bold-again), unless the document's defaults turn it on: then it stays, however much text has it (style-defaults-*).
    /// </summary>
    private bool IsGone((string name, string value) held) =>
        !(held.value == "0" && isOnByDefault?.Invoke(held.name) == true) && IsReplaced(held);

    private bool IsReplaced((string name, string value) held) =>
        _most!.TryGetValue(held.name, out string? most) && most == held.value || held.value == "0"
        || styleValue(styleId, held.name) == held.value || styleValue(_before, held.name) == held.value;

    /// <summary>Whether the document's defaults make text bold or italic (the other toggles there: not compared with Word).</summary>
    public static bool IsOnByDefault(DocxStyleCascade styles, string name) =>
        name is "b" or "bCs" ? styles.DocumentDefaults.RunFormatting.IsBold : name is "i" or "iCs" && styles.DocumentDefaults.RunFormatting.IsItalic;

    /// <summary>What a style's chain and the document's defaults give a run, written as <see cref="Values"/> writes it; "0" for a toggle nothing sets.</summary>
    public static string? ValueIn(DocxStyleCascade styles, string? styleId, string name)
    {
        XNamespace w = DocxStyleCascade.W;
        string element = name.StartsWith("rFonts ", StringComparison.Ordinal) ? "rFonts" : name;
        foreach ((_, XElement style) in Enumerable.Reverse(styles.ChainOf(styleId ?? styles.DefaultParagraphStyleId)))
            if (style.Element(w + "rPr")?.Element(w + element) is { } own)
                foreach ((string held, string value) in Values(element, own.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration).Select(attribute => (attribute.Name.LocalName, attribute.Value))))
                    if (held == name) return value;
        WordRunFormatting defaults = styles.DocumentDefaults.RunFormatting;
        return Toggles.Contains(name) ? "0"
            : name == "sz" && defaults.FontSizeHalfPoints > 0 ? "val=" + defaults.FontSizeHalfPoints
            : name == "szCs" && defaults.ComplexScriptFontSizeHalfPoints > 0 ? "val=" + defaults.ComplexScriptFontSizeHalfPoints : null;
    }
}
