using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// Whether an edited document.xml can be written over a package another program (Word) saved since it was opened
/// ("keep my version"). Word rewrites styles, settings and properties on every save, so the other parts are never
/// byte-equal; what matters is what this document.xml refers to (ECMA-376 Part 1, 17.7 styles, 17.9 numbering, 17.11
/// notes, 17.13.4 comments; OPC Part 2, 9.3 relationships): every relationship id it uses must name the same type and
/// target as when editing began, and every style, list, note and comment it names must still be defined. Then the
/// package is valid with this body, whatever else Word changed. Read from the central directory and a few small
/// parts; the body is already held (small documents only). Relationship ids are found by the usual "r:" prefix only.
/// </summary>
internal static class DocxOverwriteReferences
{
    private static readonly Regex RelationshipReference = new(@"\br:[A-Za-z]+=""([^""]+)""", RegexOptions.CultureInvariant);
    private static readonly Regex StyleReference = new(@"<w:(?:pStyle|rStyle|tblStyle)\b[^>]*?\bw:val=""([^""]+)""", RegexOptions.CultureInvariant);
    private static readonly Regex NumberingReference = new(@"<w:numId\b[^>]*?\bw:val=""(\d+)""", RegexOptions.CultureInvariant);
    private static readonly Regex FootnoteReference = new(@"<w:footnoteReference\b[^>]*?\bw:id=""(-?\d+)""", RegexOptions.CultureInvariant);
    private static readonly Regex EndnoteReference = new(@"<w:endnoteReference\b[^>]*?\bw:id=""(-?\d+)""", RegexOptions.CultureInvariant);
    private static readonly Regex CommentReference = new(@"<w:comment(?:Reference|RangeStart|RangeEnd)\b[^>]*?\bw:id=""(-?\d+)""", RegexOptions.CultureInvariant);
    private static readonly Regex StyleDefinition = new(@"<w:style\b[^>]*?\bw:styleId=""([^""]+)""", RegexOptions.CultureInvariant);
    private static readonly Regex NumberingDefinition = new(@"<w:num\b[^>]*?\bw:numId=""(\d+)""", RegexOptions.CultureInvariant);
    private static readonly Regex NoteDefinition = new(@"<w:(?:footnote|endnote|comment)\b[^>]*?\bw:id=""(-?\d+)""", RegexOptions.CultureInvariant);

    /// <summary>The main part's relationships when editing began: id -> type, target, target mode.</summary>
    public static Dictionary<string, (string Type, string Target, string Mode)> Relationships(string packagePath, string mainPartName)
    {
        using FileStream source = WordDocumentFileStream.OpenShared(Path.GetFullPath(packagePath));
        using var zip = new ZipArchive(source, ZipArchiveMode.Read);
        return RelationshipsOf(zip, mainPartName);
    }

    /// <summary>
    /// Why <paramref name="body"/> cannot go over the package as it is now, or null when it can. <paramref name="addedStyleIds"/>:
    /// styles the save adds to the styles part itself (a style edit brought them), so they need not be there.
    /// </summary>
    public static string? Conflict(string packagePath, string mainPartName, byte[] body,
                                   IReadOnlyDictionary<string, (string Type, string Target, string Mode)> relationshipsBefore,
                                   IReadOnlyCollection<string>? addedStyleIds = null)
    {
        string xml;
        using (var reader = new StreamReader(new MemoryStream(body, writable: false), Encoding.UTF8, detectEncodingFromByteOrderMarks: true))
            xml = reader.ReadToEnd();     // a UTF-16 part (allowed by the format) read as such, not as no references
        using FileStream source = WordDocumentFileStream.OpenShared(Path.GetFullPath(packagePath));
        using var zip = new ZipArchive(source, ZipArchiveMode.Read);
        Dictionary<string, (string Type, string Target, string Mode)> now = RelationshipsOf(zip, mainPartName);

        foreach (string id in Values(RelationshipReference, xml))
        {
            if (!relationshipsBefore.TryGetValue(id, out var before)) continue;          // not a relationship of this part
            if (!now.TryGetValue(id, out var after) || after != before) return $"the relationship {id} ({before.Target}) changed";
        }
        string? missing = Missing(StyleReference, xml, zip, mainPartName, now, "/styles", StyleDefinition, "style", alsoDefined: addedStyleIds)
                          ?? Missing(NumberingReference, xml, zip, mainPartName, now, "/numbering", NumberingDefinition, "list", skip: "0")
                          ?? Missing(FootnoteReference, xml, zip, mainPartName, now, "/footnotes", NoteDefinition, "footnote")
                          ?? Missing(EndnoteReference, xml, zip, mainPartName, now, "/endnotes", NoteDefinition, "endnote")
                          ?? Missing(CommentReference, xml, zip, mainPartName, now, "/comments", NoteDefinition, "comment");
        return missing;
    }

    /// <summary>The first value <paramref name="reference"/> finds in the body that the related part does not define.</summary>
    private static string? Missing(Regex reference, string xml, ZipArchive zip, string mainPartName,
                                   Dictionary<string, (string Type, string Target, string Mode)> relationships, string typeSuffix,
                                   Regex definition, string what, string? skip = null, IReadOnlyCollection<string>? alsoDefined = null)
    {
        HashSet<string> used = Values(reference, xml);
        if (skip is not null) used.Remove(skip);
        if (used.Count == 0) return null;
        string? partName = relationships.Values
            .Where(relationship => relationship.Mode != "External" && relationship.Target.Length > 0
                                   && relationship.Type.EndsWith(typeSuffix, StringComparison.OrdinalIgnoreCase))
            .Select(relationship => DocxPackagePartNames.ResolveTarget(mainPartName, relationship.Target))
            .FirstOrDefault();
        string? part = partName is null ? null : ReadText(zip, partName);
        if (part is null) return $"the {what} part is gone";
        HashSet<string> defined = Values(definition, part);
        if (alsoDefined is not null) defined.UnionWith(alsoDefined);
        string? first = used.FirstOrDefault(value => !defined.Contains(value));
        return first is null ? null : $"the {what} {first} is not defined any more";
    }

    private static HashSet<string> Values(Regex regex, string text)
    {
        var values = new HashSet<string>(StringComparer.Ordinal);
        foreach (Match match in regex.Matches(text)) values.Add(match.Groups[1].Value);
        return values;
    }

    private static Dictionary<string, (string Type, string Target, string Mode)> RelationshipsOf(ZipArchive zip, string mainPartName)
    {
        var relationships = new Dictionary<string, (string, string, string)>(StringComparer.Ordinal);
        string? rels = ReadText(zip, DocxPackagePartNames.RelationshipsPartName(mainPartName));
        if (rels is null) return relationships;
        foreach (System.Xml.Linq.XElement relationship in System.Xml.Linq.XDocument.Parse(rels).Root!.Elements())
        {
            string? id = (string?)relationship.Attribute("Id");
            if (id is null) continue;
            relationships[id] = ((string?)relationship.Attribute("Type") ?? "", (string?)relationship.Attribute("Target") ?? "",
                                 (string?)relationship.Attribute("TargetMode") ?? "Internal");
        }
        return relationships;
    }

    private static string? ReadText(ZipArchive zip, string partName)
    {
        string name = partName.TrimStart('/');
        // part names are case-insensitive (OPC Part 2, 6.2.2.3); ZipArchive.GetEntry is not
        ZipArchiveEntry? entry = zip.GetEntry(name)
                                 ?? zip.Entries.FirstOrDefault(one => string.Equals(one.FullName, name, StringComparison.OrdinalIgnoreCase));
        if (entry is null) return null;
        using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }
}
