using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Word's "Create a Style" (Home > Styles): a paragraph style named <paramref name="StyleName"/> with the look of the first text from
/// <paramref name="Offset"/> on (its paragraph's style and direct formatting, its first run's), put on this paragraph through
/// <paramref name="EndBlock"/>; the direct formatting the style now gives is taken off them, so a later change of the style shows.
/// One undo step. Refused (<see cref="DocxEditRefusal.StyleName"/>) when a style has the name or it is not one Word takes.
/// </summary>
/// <param name="EndOffset">Where the range ends in its last block (a caret: the same as <paramref name="Offset"/>).</param>
/// <param name="Format">A format pending at the caret (Bold pressed, nothing typed yet): part of the look.</param>
/// <param name="StyleId">The new style's id (the journal's, so a replay gives the same); null or taken: one never given before.</param>
public sealed record DocxParagraphCreateStyle(int EndBlock, string StyleName, int Offset, int EndOffset, DocxRunFormat? Format = null, string? StyleId = null) : DocxParagraphEdit;

/// <summary>The w:style of a paragraph's look, and the direct formatting a style makes needless; splices of the XML text.</summary>
internal static class DocxStyleFromText
{
    /// <summary>The paragraph's own matters, never a style's: its style, its list, its section, its frame, tracked changes, the mark's run.</summary>
    private static readonly HashSet<string> NotOfAStyle = new(StringComparer.Ordinal)
        { "pStyle", "numPr", "sectPr", "framePr", "cnfStyle", "divId", "pPrChange", "rPr" };

    /// <summary>
    /// Run properties of the text itself, left on it: tracked changes, fitted text, and highlight (from memory, not checked: Word
    /// draws no highlight from a style).
    /// </summary>
    private static readonly HashSet<string> OfTheText = new(StringComparer.Ordinal) { "highlight", "fitText", "ins", "del", "moveFrom", "moveTo" };

    /// <summary>A name Word takes: not empty, up to 253 characters, none of the characters that part names (a comma: aliases) or styles.</summary>
    public static bool IsName(string name) =>
        name.Length is > 0 and <= 253 && name == name.Trim() && !name.Any(c => char.IsControl(c) || c is ',' or ';' or '{' or '}' or '\\' or '\uFFFE' or '\uFFFF');

    /// <summary>
    /// The definition: based on the paragraph's style (<paramref name="defaultStyleId"/> when it has none or the document lacks it), its paragraph properties
    /// and, with <paramref name="format"/> over them, those of the run at <paramref name="offset"/> (a caret - <paramref name="atCaret"/> - in text: the run before it, as typing there looks).
    /// </summary>
    public static string Definition(string paragraphXml, int offset, bool atCaret, string name, string id, string? defaultStyleId, Func<string, bool> isParagraphStyle, DocxRunFormat? format = null)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        string prefix = tags[0].Prefix;
        if (prefix.Length == 0) throw new DocxEditRefusedException("The document's main namespace has no prefix: no style is made from its text.");
        string? basedOn = defaultStyleId;
        var paragraph = new StringBuilder();
        if (PropertiesOf(tags, 0, "pPr", prefix) is { } pPr)
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, pPr))
            {
                if (tags[child].LocalName == "pStyle" && tags[child].Prefix == prefix)
                {
                    if (ValueOf(Outer(paragraphXml, tags, child), prefix) is { } held && isParagraphStyle(held)) basedOn = held;
                }
                else if (IsOwn(paragraphXml, tags, child, prefix) && !NotOfAStyle.Contains(tags[child].LocalName))
                    paragraph.Append(Outer(paragraphXml, tags, child));
            }

        var run = new StringBuilder();
        string? runProperties = RunAt(paragraphXml, offset, atCaret) is { } runXml ? PropertiesText(runXml, DocxEditXmlTags.Read(runXml), 0, prefix)
            : PropertiesOf(tags, 0, "pPr", prefix) is { } markOwner ? PropertiesText(paragraphXml, tags, markOwner, prefix) : null;
        if (format is not null)      // put on as on any text: a paragraph of one letter with these properties
        {
            string letter = DocxParagraphFormatter.FormatRange($"<{prefix}p><{prefix}r>{runProperties}<{prefix}t>x</{prefix}t></{prefix}r></{prefix}p>", 0, 1, format);
            string lookXml = RunAt(letter, 0, true)!;
            runProperties = PropertiesText(lookXml, DocxEditXmlTags.Read(lookXml), 0, prefix);
        }
        if (runProperties is not null)
        {
            List<DocxEditXmlTag> runTags = DocxEditXmlTags.Read(runProperties);
            foreach (int child in DocxEditXmlTags.ChildrenOf(runTags, 0))
                if (IsOwn(runProperties, runTags, child, prefix) && !OfTheText.Contains(runTags[child].LocalName) && !DocxRunFormat.KeptByClear(runTags[child].LocalName, wordNamespace: true))
                    run.Append(Outer(runProperties, runTags, child));
        }

        string p = prefix;
        return $"<{p}style xmlns:{p.TrimEnd(':')}=\"{DocxHtml.DocxStyleCascade.W.NamespaceName}\" {p}type=\"paragraph\" {p}customStyle=\"1\" {p}styleId=\"{DocxEditXmlText.EscapeAttribute(id)}\">"
               + $"<{p}name {p}val=\"{DocxEditXmlText.EscapeAttribute(name)}\"/>"
               + (basedOn is null ? "" : $"<{p}basedOn {p}val=\"{DocxEditXmlText.EscapeAttribute(basedOn)}\"/>")
               + $"<{p}qFormat/>"
               + (paragraph.Length > 0 ? $"<{p}pPr>{paragraph}</{p}pPr>" : "") + (run.Length > 0 ? $"<{p}rPr>{run}</{p}rPr>" : "") + $"</{p}style>";
    }

    /// <summary>
    /// Toggle properties (ECMA-376 Part 1 17.7.3): set by the paragraph style and by a table or character style at once they cancel
    /// each other, so as direct formatting they stay in a table.
    /// </summary>
    private static readonly HashSet<string> Toggles = new(StringComparer.Ordinal)
        { "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "vanish" };

    /// <summary>
    /// The paragraph without the direct properties <paramref name="definition"/> (made by <see cref="Definition"/>) has in the same
    /// words: its own, its runs', its mark's. Kept where the look would change: a list item's indents and tabs (its list's level would
    /// win over the style's), toggles in a table, all of a run under a character style (it would win over the paragraph's).
    /// </summary>
    public static string WithoutWhatTheStyleGives(string paragraphXml, string definition, bool inTable)
    {
        List<DocxEditXmlTag> style = DocxEditXmlTags.Read(definition), tags = DocxEditXmlTags.Read(paragraphXml);
        string prefix = tags[0].Prefix;
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return paragraphXml;
        HashSet<string> Given(string properties) => PropertiesOf(style, 0, properties, prefix) is { } at
            ? new HashSet<string>(DocxEditXmlTags.ChildrenOf(style, at).Select(child => Outer(definition, style, child)), StringComparer.Ordinal)
            : [];
        HashSet<string> paragraphGiven = Given("pPr"), runGiven = Given("rPr");
        var dropped = new List<(int Start, int End)>();
        void Drop(int owner, string properties, HashSet<string> given)
        {
            if (given.Count == 0 || PropertiesOf(tags, owner, properties, prefix) is not { } at) return;
            List<int> children = DocxEditXmlTags.ChildrenOf(tags, at);
            bool isList = children.Any(child => tags[child].LocalName == "numPr");
            if (children.Any(child => tags[child].LocalName == "rStyle")) return;
            foreach (int child in children)
                if (given.Contains(Outer(paragraphXml, tags, child)) && !(isList && tags[child].LocalName is "ind" or "tabs") && !(inTable && Toggles.Contains(tags[child].LocalName))) dropped.Add((tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End));
        }
        Drop(0, "pPr", paragraphGiven);
        if (PropertiesOf(tags, 0, "pPr", prefix) is { } pPr) Drop(pPr, "rPr", runGiven);
        foreach (int run in DocxRunEditor.RunIndexes(paragraphXml, tags)) Drop(run, "rPr", runGiven);
        if (dropped.Count == 0) return paragraphXml;
        dropped.Sort();
        var result = new StringBuilder(paragraphXml.Length);
        int copied = 0;
        foreach ((int start, int end) in dropped)
        {
            result.Append(paragraphXml, copied, start - copied);
            copied = end;
        }
        return result.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString();
    }

    /// <summary>The run holding the text at <paramref name="offset"/> (at a caret: the text before it); without text the first run, null when there is none.</summary>
    private static string? RunAt(string paragraphXml, int offset, bool atCaret)
    {
        int position = 0;
        (int Start, int End)? last = null, empty = null;
        foreach ((int start, int end, string text) in DocxRunEditor.Runs(paragraphXml))
        {
            if (text.Length == 0) { empty ??= (start, end); continue; }      // a note's mark, a picture, a run left empty
            last = (start, end);
            position += text.Length;
            if (atCaret ? offset <= position : offset < position) break;
        }
        return (last ?? empty) is { } run ? paragraphXml.Substring(run.Start, run.End - run.Start) : null;
    }

    /// <summary>The whole w:rPr of the text a caret at <paramref name="offset"/> continues; null when that text has none.</summary>
    internal static string? RunPropertiesAt(string paragraphXml, int offset, string prefix) =>
        RunAt(paragraphXml, offset, atCaret: true) is { } run ? PropertiesText(run, DocxEditXmlTags.Read(run), 0, prefix) : null;

    /// <summary>The tag index of the owner's <paramref name="name"/> child ("pPr", "rPr"); null when it has none.</summary>
    private static int? PropertiesOf(List<DocxEditXmlTag> tags, int owner, string name, string prefix)
    {
        if (tags[owner].Kind == DocxEditXmlTagKind.Empty) return null;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, owner))
            if (tags[child].LocalName == name && tags[child].Prefix == prefix) return tags[child].Kind == DocxEditXmlTagKind.Empty ? null : child;
        return null;
    }

    /// <summary>The owner's whole w:rPr; null when it has none.</summary>
    private static string? PropertiesText(string xml, List<DocxEditXmlTag> tags, int owner, string prefix) =>
        PropertiesOf(tags, owner, "rPr", prefix) is { } at ? Outer(xml, tags, at) : null;

    private static string Outer(string xml, List<DocxEditXmlTag> tags, int open) => xml.Substring(tags[open].Start, tags[DocxEditXmlTags.CloseOf(tags, open)].End - tags[open].Start);

    /// <summary>Whether the element and all in it use the main namespace's prefix alone (another one is not declared where the style goes).</summary>
    private static bool IsOwn(string xml, List<DocxEditXmlTag> tags, int open, string prefix)
    {
        int close = DocxEditXmlTags.CloseOf(tags, open);
        for (int i = open; i <= close; i++)
        {
            if (tags[i].Prefix != prefix) return false;
            if (tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            string tag = xml.Substring(tags[i].Start, tags[i].End - tags[i].Start);
            foreach (System.Text.RegularExpressions.Match attribute in System.Text.RegularExpressions.Regex.Matches(tag, "\\s([^\\s=\"'<>/]+)\\s*=\\s*(\"[^\"]*\"|'[^']*')"))
                if (!attribute.Groups[1].Value.StartsWith(prefix, StringComparison.Ordinal)) return false;
        }
        return true;
    }

    private static string? ValueOf(string element, string prefix)
    {
        System.Text.RegularExpressions.Match value = System.Text.RegularExpressions.Regex.Match(element, "\\s" + System.Text.RegularExpressions.Regex.Escape(prefix) + "val\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')");
        return value.Success ? DocxEditXmlText.Unescape(value.Groups[1].Success ? value.Groups[1].Value : value.Groups[2].Value) : null;
    }
}
