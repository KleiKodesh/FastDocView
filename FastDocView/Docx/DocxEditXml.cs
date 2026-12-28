namespace FastDocView.Docx;

/// <summary>One tag of an XML fragment: its range [Start, End) in the text (End is just past '>'), qualified name and kind.</summary>
internal readonly record struct DocxEditXmlTag(int Start, int End, DocxEditXmlName QualifiedName, DocxEditXmlTagKind Kind)
{
    public string Name => QualifiedName.Name;
    public string LocalName => QualifiedName.LocalName;
    public string Prefix => QualifiedName.Prefix;
}

/// <summary>A tag's name and its parts ("w:r": "r", "w:"), made once per name: a document's millions of tags have some tens of names.</summary>
internal sealed class DocxEditXmlName
{
    public readonly string Name, LocalName, Prefix;
    [ThreadStatic] private static DocxEditXmlName?[]? _recent;

    private DocxEditXmlName(string name)
    {
        int colon = name.IndexOf(':');
        (Name, LocalName, Prefix) = (name, colon < 0 ? name : name.Substring(colon + 1), colon < 0 ? "" : name.Substring(0, colon + 1));
    }

    /// <summary>The name at xml[start, start + length): the last one made with its hash when it is the same, else a new one.</summary>
    public static DocxEditXmlName At(string xml, int start, int length)
    {
        DocxEditXmlName?[] recent = _recent ??= new DocxEditXmlName?[512];
        int hash = length;
        for (int i = start; i < start + length; i++) hash = hash * 31 + xml[i];
        ref DocxEditXmlName? slot = ref recent[hash & 511];
        if (slot is null || slot.Name.Length != length || string.CompareOrdinal(slot.Name, 0, xml, start, length) != 0) slot = new DocxEditXmlName(xml.Substring(start, length));
        return slot;
    }
}

internal enum DocxEditXmlTagKind : byte { Open, Close, Empty }

/// <summary>
/// The tags of an XML fragment with their positions, for edits that splice the raw text so every byte the edit
/// does not touch stays as it was (docs/EDITING-PLAN.md). Comments, CDATA, processing instructions and
/// declarations are skipped; quoted attribute values may hold '>' (XML 1.0 §3.1). Text between tags is left to
/// the caller (<see cref="DocxEditXmlText"/>).
/// </summary>
internal static class DocxEditXmlTags
{
    public static List<DocxEditXmlTag> Read(string xml) => Read(xml, onlyProperties: false);

    /// <summary>A paragraph's tags up to the end of its properties; all of them when it does not begin with any.</summary>
    public static List<DocxEditXmlTag> ReadProperties(string paragraphXml) => Read(paragraphXml, onlyProperties: true);

    private static List<DocxEditXmlTag> Read(string xml, bool onlyProperties)
    {
        var tags = new List<DocxEditXmlTag>(onlyProperties ? 32 : Math.Min(CountOf(xml, '<'), 4096));      // (as many as there are, or a few more: a comment's)
        int i = 0, depth = 0;
        while ((i = xml.IndexOf('<', i)) >= 0)
        {
            if (string.CompareOrdinal(xml, i, "<!--", 0, 4) == 0) { i = SkipPast(xml, i, "-->"); continue; }
            if (string.CompareOrdinal(xml, i, "<![CDATA[", 0, 9) == 0) { i = SkipPast(xml, i, "]]>"); continue; }
            if (string.CompareOrdinal(xml, i, "<?", 0, 2) == 0) { i = SkipPast(xml, i, "?>"); continue; }
            if (string.CompareOrdinal(xml, i, "<!", 0, 2) == 0) { i = SkipPast(xml, i, ">"); continue; }
            bool closing = i + 1 < xml.Length && xml[i + 1] == '/';
            int nameStart = i + (closing ? 2 : 1);
            int nameEnd = nameStart;
            while (nameEnd < xml.Length && !char.IsWhiteSpace(xml[nameEnd]) && xml[nameEnd] != '/' && xml[nameEnd] != '>') nameEnd++;
            int end = TagEnd(xml, nameEnd);
            DocxEditXmlTagKind kind = closing ? DocxEditXmlTagKind.Close
                                     : xml[end - 2] == '/' ? DocxEditXmlTagKind.Empty : DocxEditXmlTagKind.Open;
            tags.Add(new DocxEditXmlTag(i, end, DocxEditXmlName.At(xml, nameStart, nameEnd - nameStart), kind));
            i = end;
            if (!onlyProperties) continue;
            depth += kind == DocxEditXmlTagKind.Open ? 1 : kind == DocxEditXmlTagKind.Close ? -1 : 0;
            if (tags.Count > 1 && depth == 1 && tags[1].LocalName == "pPr") break;
        }
        return tags;
    }

    private static int CountOf(string text, char c)
    {
#if NETFRAMEWORK
        int count = 0;
        for (int i = text.IndexOf(c); i >= 0; i = text.IndexOf(c, i + 1)) count++;
        return count;
#else
        return text.AsSpan().Count(c);
#endif
    }

    /// <summary>The index of the tag that closes the element opened at <paramref name="openIndex"/> (itself when it is empty).</summary>
    public static int CloseOf(List<DocxEditXmlTag> tags, int openIndex)
    {
        if (tags[openIndex].Kind == DocxEditXmlTagKind.Empty) return openIndex;
        int depth = 0;
        for (int i = openIndex; i < tags.Count; i++)
        {
            if (tags[i].Kind == DocxEditXmlTagKind.Open) depth++;
            else if (tags[i].Kind == DocxEditXmlTagKind.Close && --depth == 0) return i;
        }
        throw new InvalidDataException($"Element <{tags[openIndex].Name}> is not closed.");
    }

    /// <summary>The direct children of the element opened at <paramref name="openIndex"/>: each child's open (or empty) tag index.</summary>
    public static List<int> ChildrenOf(List<DocxEditXmlTag> tags, int openIndex)
    {
        var children = new List<int>();
        int close = CloseOf(tags, openIndex);
        for (int i = openIndex + 1; i < close; i = CloseOf(tags, i) + 1) children.Add(i);
        return children;
    }

    private static int TagEnd(string xml, int from)
    {
        char quote = '\0';
        for (int i = from; i < xml.Length; i++)
        {
            char c = xml[i];
            if (quote != '\0') { if (c == quote) quote = '\0'; }
            else if (c == '"' || c == '\'') quote = c;
            else if (c == '>') return i + 1;
        }
        throw new InvalidDataException("Unterminated tag.");
    }

    private static int SkipPast(string xml, int from, string terminator)
    {
        int end = xml.IndexOf(terminator, from, StringComparison.Ordinal);
        if (end < 0) throw new InvalidDataException($"Unterminated '{terminator}'.");
        return end + terminator.Length;
    }
}

/// <summary>Character data escaping for element text (XML 1.0 §2.4, §4.6 predefined entities, §4.1 character references).</summary>
internal static class DocxEditXmlText
{
    public static string Escape(string text) => text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

    /// <summary>Escaping for a double-quoted attribute value (XML 1.0 §3.1: no raw &lt;, &amp; or ").</summary>
    public static string EscapeAttribute(string text) => Escape(text).Replace("\"", "&quot;");

    public static string Unescape(string raw)
    {
        if (raw.IndexOf('&') < 0) return raw;
        var builder = new System.Text.StringBuilder(raw.Length);
        for (int i = 0; i < raw.Length; i++)
        {
            if (raw[i] != '&') { builder.Append(raw[i]); continue; }
            int semicolon = raw.IndexOf(';', i);
            if (semicolon < 0) throw new InvalidDataException("Unterminated entity in text.");
            string entity = raw.Substring(i + 1, semicolon - i - 1);
            switch (entity)
            {
                case "amp": builder.Append('&'); break;
                case "lt": builder.Append('<'); break;
                case "gt": builder.Append('>'); break;
                case "quot": builder.Append('"'); break;
                case "apos": builder.Append('\''); break;
                default:
                    if (entity.Length < 2 || entity[0] != '#') throw new InvalidDataException($"Unknown entity '&{entity};'.");
                    int code = entity[1] is 'x' or 'X'
                        ? Convert.ToInt32(entity.Substring(2), 16)
                        : int.Parse(entity.Substring(1), System.Globalization.CultureInfo.InvariantCulture);
                    if (code < 0 || code > 0x10FFFF || (code >= 0xD800 && code <= 0xDFFF)) throw new InvalidDataException($"Bad character reference '&{entity};'.");
                    builder.Append(char.ConvertFromUtf32(code));
                    break;
            }
            i = semicolon;
        }
        return builder.ToString();
    }
}
