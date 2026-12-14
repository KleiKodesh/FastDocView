using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// Saving the notes a small document's edits made, changed or dropped (<see cref="DocxLiveBody.Notes"/>, references gone)
/// into real notes parts: footnotes.xml / endnotes.xml rewritten from the file's part as it is now, or a new footnotes.xml
/// (with its relationship and content type) when the document had none. Only at save time: the part is read once, the
/// notes the edits touched replaced, added or dropped, every other note kept as it was.
/// </summary>
public sealed partial class DocxWindowedDocument
{
    private const string FootnotesRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes";
    private const string FootnotesContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";
    private const string ContentTypesPartName = "[Content_Types].xml";

    /// <summary>The parts a save writes for the notes: replaced ones and added ones (empty when the notes did not change).</summary>
    private sealed class NotesSaveParts : IDisposable
    {
        public Dictionary<string, Stream> Replaced { get; } = new(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, Stream> Added { get; } = new(StringComparer.OrdinalIgnoreCase);
        public void Dispose()
        {
            foreach (Stream stream in Replaced.Values) stream.Dispose();
            foreach (Stream stream in Added.Values) stream.Dispose();
        }
    }

    /// <summary>
    /// The notes parts the held edits need, read from the file as it is now (after its stamp was checked by the caller's
    /// save). A note is written when the body references it and an edit holds it; a note the file referenced when it was
    /// opened and the body no longer references is dropped (Word: deleting the reference deletes the note). Notes the body
    /// never referenced (the separators, w:type) stay.
    /// </summary>
    private NotesSaveParts NotesPartsForSaveLocked(DocxLiveBody live, DocxRandomAccessIndex opened)
    {
        var result = new NotesSaveParts();
        try
        {
            foreach (WordDocumentNoteKind kind in new[] { WordDocumentNoteKind.Footnote, WordDocumentNoteKind.Endnote })
            {
                var now = new HashSet<int>(_index!.NoteReferences.Where(r => r.Kind == kind).Select(r => r.NoteId));
                var dropped = new HashSet<int>(opened.NoteReferences.Where(r => r.Kind == kind && !now.Contains(r.NoteId)).Select(r => r.NoteId));
                List<string> written = live.Notes.Where(n => n.Key.Kind == kind && now.Contains(n.Key.Id)).OrderBy(n => n.Key.Id).Select(n => n.Value).ToList();
                if (dropped.Count == 0 && written.Count == 0) continue;
                // a dropped note stays held: an undo across the save brings its reference back to it (the next save writes it)
                foreach (int id in dropped)
                    if (NoteXmlFromPartLocked(kind, id) is { } xml) live.Keep(kind, id, xml);
                string? partName = kind == WordDocumentNoteKind.Footnote ? _parts.PartNames.Footnotes : _parts.PartNames.Endnotes;
                if (partName is not null && _parts.HasPart(partName))
                {
                    result.Replaced[partName] = NotesPartWith(ReadPackagePart(partName), dropped, written);
                    continue;
                }
                if (written.Count == 0) continue;       // only references to notes the file never had went: no part to write
                if (kind == WordDocumentNoteKind.Endnote)
                    throw new DocxEditRefusedException("Endnotes were edited in a document without an endnotes part.");
                AddFootnotesPart(result, written, partName);
            }
            AddPastedListsLocked(result);
            return result;
        }
        catch
        {
            result.Dispose();
            throw;
        }
    }

    /// <summary>A part of the file as it is now, whole (a notes part, the content types, a relationships part).</summary>
    private byte[] ReadPackagePart(string partName)
    {
        using FileStream source = WordDocumentFileStream.OpenShared(Path.GetFullPath(FilePath));
        using var zip = new ZipArchive(source, ZipArchiveMode.Read);
        ZipArchiveEntry entry = zip.Entries.FirstOrDefault(e => string.Equals(e.FullName, partName, StringComparison.OrdinalIgnoreCase))
                                ?? throw new DocxEditRefusedException($"The part {partName} is gone: the notes cannot be saved.");
        using Stream data = entry.Open();
        var buffer = new MemoryStream();
        data.CopyTo(buffer);
        return buffer.ToArray();
    }

    /// <summary>
    /// A notes part with the <paramref name="dropped"/> notes taken out and the <paramref name="written"/> ones (whole note
    /// elements) put in place of the notes of their ids, or after the last note. The part's encoding and byte order mark kept.
    /// </summary>
    internal static MemoryStream NotesPartWith(byte[] part, IReadOnlyCollection<int> dropped, IReadOnlyList<string> written)
    {
        (XDocument document, Encoding encoding, bool hasPreamble) = ParsePart(part);
        XElement root = document.Root!;
        XNamespace w = root.Name.Namespace;
        // notes are made in the transitional namespace; a Strict part (ISO/IEC 29500 Strict) would get them in the wrong one
        if (written.Count > 0 && w != XNamespace.Get(DocxNoteEditor.WordNamespace))
            throw new DocxEditRefusedException("The notes part is not in the transitional WordprocessingML namespace: edited notes are not saved into it.");
        string noteName = root.Name.LocalName == "endnotes" ? "endnote" : "footnote";
        int IdOf(XElement note) => int.TryParse((string?)note.Attribute(w + "id"), out int id) ? id : int.MinValue;
        foreach (XElement note in root.Elements(w + noteName).Where(n => dropped.Contains(IdOf(n))).ToList()) note.Remove();
        foreach (string xml in written)
        {
            XElement note = XElement.Parse(xml);
            XAttribute? redundant = note.Attribute(XNamespace.Xmlns + "w");
            if (redundant is not null && root.GetPrefixOfNamespace(w) == "w") redundant.Remove();     // declared on the root already
            int id = IdOf(note);
            XElement? existing = root.Elements(w + noteName).FirstOrDefault(n => IdOf(n) == id);
            if (existing is not null) existing.ReplaceWith(note);
            else root.Add(note);
        }
        return WritePart(document, encoding, hasPreamble);
    }

    /// <summary>A new footnotes.xml beside document.xml: the two separators LibreOffice writes (ids 0 and 1), then the notes.</summary>
    /// <param name="namedPart">The footnotes part the document's relationships already name (missing from the package):
    /// written there, the relationship kept; null: footnotes.xml beside document.xml with a new relationship.</param>
    private void AddFootnotesPart(NotesSaveParts parts, IReadOnlyList<string> notes, string? namedPart)
    {
        string documentPart = _parts.PartNames.Document;
        int slash = documentPart.LastIndexOf('/');
        string folder = slash < 0 ? "" : documentPart.Substring(0, slash + 1);
        string partName = namedPart ?? folder + "footnotes.xml";
        var xml = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        xml.Append($"<w:footnotes xmlns:w=\"{DocxNoteEditor.WordNamespace}\">");
        // sw/source/filter/ww8/docxattributeoutput.cxx FootnotesEndnotes: separator id 0, continuationSeparator id 1
        xml.Append("<w:footnote w:type=\"separator\" w:id=\"0\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>");
        xml.Append("<w:footnote w:type=\"continuationSeparator\" w:id=\"1\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>");
        foreach (string note in notes) xml.Append(note.Replace($" xmlns:w=\"{DocxNoteEditor.WordNamespace}\"", ""));
        xml.Append("</w:footnotes>");
        parts.Added[partName] = new MemoryStream(new UTF8Encoding(false).GetBytes(xml.ToString()), writable: false);

        // its relationship from the main part (ECMA-376 Part 1 §11.3.7 footnotes part, from memory) and its content type
        AddFootnoteSettings(parts);
        if (namedPart is not null) { AddContentType(parts, partName, FootnotesContentType); return; }
        AddMainRelationship(parts, FootnotesRelationshipType, "footnotes.xml");
        AddContentType(parts, partName, FootnotesContentType);
    }

    /// <summary>A relationship from the main part to a new part beside it (its relationships part written, or made when it has none).</summary>
    private void AddMainRelationship(NotesSaveParts parts, string type, string target)
    {
        string relationshipsPart = DocxPackagePartNames.RelationshipsPartName(_parts.PartNames.Document);
        bool hasRelationships = _parts.HasPart(relationshipsPart);
        (XDocument relationships, Encoding relationshipsEncoding, bool relationshipsPreamble) = PartForSave(parts, relationshipsPart) is { } current
            ? ParsePart(current)
            : (new XDocument(new XElement(XNamespace.Get("http://schemas.openxmlformats.org/package/2006/relationships") + "Relationships")), new UTF8Encoding(false), false);
        XElement relationshipsRoot = relationships.Root!;
        XNamespace r = relationshipsRoot.Name.Namespace;
        var ids = new HashSet<string>(relationshipsRoot.Elements(r + "Relationship").Select(e => (string?)e.Attribute("Id") ?? ""), StringComparer.Ordinal);
        int number = 1;
        while (ids.Contains("rId" + number)) number++;
        relationshipsRoot.Add(new XElement(r + "Relationship", new XAttribute("Id", "rId" + number),
                                           new XAttribute("Type", type), new XAttribute("Target", target)));
        (hasRelationships ? parts.Replaced : parts.Added)[relationshipsPart] = WritePart(relationships, relationshipsEncoding, relationshipsPreamble);
    }

    /// <summary>A part as this save writes it so far (replaced or added by an earlier step), else as the file holds it; null when neither has it.</summary>
    private byte[]? PartForSave(NotesSaveParts parts, string partName)
    {
        if ((parts.Replaced.TryGetValue(partName, out Stream? written) || parts.Added.TryGetValue(partName, out written)) && written is MemoryStream memory)
            return memory.ToArray();
        return _parts.HasPart(partName) ? ReadPackagePart(partName) : null;
    }

    /// <summary>Whether the file as it is now holds the part.</summary>
    private bool FileHasPart(string partName)
    {
        using FileStream source = WordDocumentFileStream.OpenShared(Path.GetFullPath(FilePath));
        using var zip = new ZipArchive(source, ZipArchiveMode.Read);
        return zip.Entries.Any(e => string.Equals(e.FullName, partName, StringComparison.OrdinalIgnoreCase));
    }

    private const string NumberingRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
    private const string NumberingContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";

    /// <summary>
    /// The lists pastes added (<see cref="_addedLists"/>) into numbering.xml as the file holds it now: each w:abstractNum after the
    /// part's last one, each w:num after its last one (CT_Numbering: numPicBullet*, abstractNum*, num*, numIdMacAtCleanup?, ECMA-376
    /// Part 1 §17.9.17, from memory); one already there (an earlier save of this version wrote it) is not added again. A document
    /// without numbering gets a new numbering.xml beside document.xml, its relationship and content type.
    /// </summary>
    private void AddPastedListsLocked(NotesSaveParts parts)
    {
        if (_addedLists.Count == 0) return;
        XNamespace w = DocxStyleCascade.W;
        string? partName = _parts.PartNames.Numbering;
        // the file as it is now (an overwrite of a file changed outside reads its parts as they are now)
        bool exists = partName is not null && FileHasPart(partName);
        XDocument document;
        Encoding encoding = new UTF8Encoding(false);
        bool preamble = false;
        if (exists) (document, encoding, preamble) = ParsePart(ReadPackagePart(partName!));
        else document = new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), new XElement(w + "numbering", new XAttribute(XNamespace.Xmlns + "w", w.NamespaceName)));
        XElement root = document.Root!;
        if (root.Name.Namespace != w)
            throw new DocxEditRefusedException("The numbering part is not in the transitional WordprocessingML namespace: pasted lists are not saved into it.");
        var abstractIds = new HashSet<string>(root.Elements(w + "abstractNum").Select(e => (string?)e.Attribute(w + "abstractNumId") ?? ""), StringComparer.Ordinal);
        var numIds = new HashSet<string>(root.Elements(w + "num").Select(e => (string?)e.Attribute(w + "numId") ?? ""), StringComparer.Ordinal);
        foreach ((XElement abstractNum, XElement num) in _addedLists)
        {
            // an id the file holds that is not this paste's own list (another program added a list since): never reused
            XElement? held = root.Elements(w + "num").FirstOrDefault(e => (string?)e.Attribute(w + "numId") == (string?)num.Attribute(w + "numId"));
            if (held is not null && (string?)held.Element(w + "abstractNumId")?.Attribute(w + "val") != (string?)num.Element(w + "abstractNumId")?.Attribute(w + "val"))
                throw new DocxEditRefusedException("The file's numbering changed outside: the pasted lists' ids are taken, this version is not saved over it.");
            if (held is null && abstractIds.Contains((string?)abstractNum.Attribute(w + "abstractNumId") ?? ""))
                throw new DocxEditRefusedException("The file's numbering changed outside: the pasted lists' ids are taken, this version is not saved over it.");
            if (abstractIds.Add((string?)abstractNum.Attribute(w + "abstractNumId") ?? ""))
            {
                var copy = new XElement(abstractNum);
                copy.Attribute(XNamespace.Xmlns + "w")?.Remove();
                if (root.Elements(w + "abstractNum").LastOrDefault() is { } lastAbstract) lastAbstract.AddAfterSelf(copy);
                else if (root.Elements(w + "num").FirstOrDefault() is { } firstNum) firstNum.AddBeforeSelf(copy);
                else if (root.Element(w + "numIdMacAtCleanup") is { } cleanup) cleanup.AddBeforeSelf(copy);
                else root.Add(copy);
            }
            if (numIds.Add((string?)num.Attribute(w + "numId") ?? ""))
            {
                var copy = new XElement(num);
                copy.Attribute(XNamespace.Xmlns + "w")?.Remove();
                if (root.Elements(w + "num").LastOrDefault() is { } lastNum) lastNum.AddAfterSelf(copy);
                else if (root.Element(w + "numIdMacAtCleanup") is { } cleanup) cleanup.AddBeforeSelf(copy);
                else root.Add(copy);
            }
        }
        if (exists) { parts.Replaced[partName!] = WritePart(document, encoding, preamble); return; }
        string documentPart = _parts.PartNames.Document;
        int slash = documentPart.LastIndexOf('/');
        // a relationship that names a part the package lacks keeps its name; else numbering.xml beside document.xml, related anew
        string newPart = partName ?? (slash < 0 ? "" : documentPart.Substring(0, slash + 1)) + "numbering.xml";
        parts.Added[newPart] = WritePart(document, encoding, preamble);
        if (partName is null) AddMainRelationship(parts, NumberingRelationshipType, "numbering.xml");
        AddContentType(parts, newPart, NumberingContentType);
    }

    /// <summary>
    /// settings.xml's w:footnotePr for a document that gets its first footnotes: the list of the special notes (the two
    /// separators, ids 0 and 1), as LibreOffice writes it (sw/source/filter/ww8/docxexport.cxx WriteSettings, "Has Footnotes"
    /// -> docxattributeoutput.cxx WriteFootnoteEndnotePr with listtag XML_footnote: w:footnote w:id="0" and "1"; numFmt /
    /// numStart / numRestart only when not the defaults - none here). Placed where CT_Settings' order puts it: before the
    /// first of the elements that follow it (ECMA-376 Part 1 §17.15.1.78 settings order, from memory); kept when there is one
    /// already, nothing written when the document has no settings part.
    /// </summary>
    private void AddFootnoteSettings(NotesSaveParts parts)
    {
        string? settingsPart = _parts.PartNames.Settings;
        if (settingsPart is null || !_parts.HasPart(settingsPart)) return;
        (XDocument settings, Encoding encoding, bool preamble) = ParsePart(ReadPackagePart(settingsPart));
        XElement root = settings.Root!;
        XNamespace w = root.Name.Namespace;
        if (w != XNamespace.Get(DocxNoteEditor.WordNamespace) || root.Element(w + "footnotePr") is not null) return;
        var footnotePr = new XElement(w + "footnotePr",
            new XElement(w + "footnote", new XAttribute(w + "id", "0")),
            new XElement(w + "footnote", new XAttribute(w + "id", "1")));
        string[] after = ["endnotePr", "compat", "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang", "clrSchemeMapping",
                          "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown",
                          "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator"];
        XElement? next = root.Elements().FirstOrDefault(e => after.Contains(e.Name.LocalName));
        if (next is not null) next.AddBeforeSelf(footnotePr);
        else root.Add(footnotePr);
        parts.Replaced[settingsPart] = WritePart(settings, encoding, preamble);
    }

    /// <summary>The content type override of a new part (none added when one names it already).</summary>
    private void AddContentType(NotesSaveParts parts, string partName, string contentType)
    {
        (XDocument types, Encoding typesEncoding, bool typesPreamble) = ParsePart(PartForSave(parts, ContentTypesPartName) ?? ReadPackagePart(ContentTypesPartName));
        XElement typesRoot = types.Root!;
        XNamespace t = typesRoot.Name.Namespace;
        string overridden = "/" + partName;
        if (!typesRoot.Elements(t + "Override").Any(e => string.Equals((string?)e.Attribute("PartName"), overridden, StringComparison.OrdinalIgnoreCase)))
            typesRoot.Add(new XElement(t + "Override", new XAttribute("PartName", overridden), new XAttribute("ContentType", contentType)));
        parts.Replaced[ContentTypesPartName] = WritePart(types, typesEncoding, typesPreamble);
    }

    /// <summary>A part's XML, its encoding from the byte order mark (else UTF-8) and whether it starts with that mark.</summary>
    /// <remarks>Parsed by the XML reader itself: a byte order mark, else the declaration's encoding, else UTF-8 (XML 1.0 §4.3.3, Appendix F).</remarks>
    private static (XDocument document, Encoding encoding, bool hasPreamble) ParsePart(byte[] part)
    {
        XDocument document = XDocument.Load(new MemoryStream(part, writable: false), LoadOptions.PreserveWhitespace);
        Encoding encoding = part.Length >= 2 && part[0] == 0xFF && part[1] == 0xFE ? new UnicodeEncoding(false, true)
                          : part.Length >= 2 && part[0] == 0xFE && part[1] == 0xFF ? new UnicodeEncoding(true, true)
                          : document.Declaration?.Encoding is { } declared && declared.StartsWith("UTF-16", StringComparison.OrdinalIgnoreCase) ? new UnicodeEncoding(false, false)
                          : new UTF8Encoding(false);
        bool hasPreamble = part.Length >= 3 && part[0] == 0xEF && part[1] == 0xBB && part[2] == 0xBF
                           || part.Length >= 2 && (part[0] == 0xFF && part[1] == 0xFE || part[0] == 0xFE && part[1] == 0xFF);
        if (hasPreamble && encoding is UTF8Encoding) encoding = new UTF8Encoding(true);
        return (document, encoding, hasPreamble);
    }

    private static MemoryStream WritePart(XDocument document, Encoding encoding, bool hasPreamble)
    {
        var result = new MemoryStream();
        if (hasPreamble) { byte[] preamble = encoding.GetPreamble(); result.Write(preamble, 0, preamble.Length); }
        string name = encoding is UnicodeEncoding ? (encoding.CodePage == 1201 ? "UTF-16BE" : "UTF-16") : "UTF-8";
        string declaration = $"<?xml version=\"1.0\" encoding=\"{name}\" standalone=\"yes\"?>";
        byte[] encoded = encoding.GetBytes(declaration + document.Root!.ToString(SaveOptions.DisableFormatting));
        result.Write(encoded, 0, encoded.Length);
        result.Position = 0;
        return result;
    }
}
