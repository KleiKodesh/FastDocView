using System.Globalization;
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
    private const string EndnotesRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes";
    private const string EndnotesContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml";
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
                AddNotesPart(result, kind, written, partName);
            }
            if (_notePropertiesEdited) MirrorNotePropertiesInSettingsLocked(result);
            AddPastedListsLocked(live, result);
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

    /// <summary>
    /// A new footnotes.xml / endnotes.xml beside document.xml: the two separators LibreOffice writes (ids 0 and 1), then the
    /// notes (sw/source/filter/ww8/docxattributeoutput.cxx FootnotesEndnotes writes both parts the same way).
    /// </summary>
    /// <param name="namedPart">The notes part the document's relationships already name (missing from the package):
    /// written there, the relationship kept; null: the part beside document.xml with a new relationship.</param>
    private void AddNotesPart(NotesSaveParts parts, WordDocumentNoteKind kind, IReadOnlyList<string> notes, string? namedPart)
    {
        bool footnotes = kind == WordDocumentNoteKind.Footnote;
        string root = footnotes ? "footnotes" : "endnotes", element = footnotes ? "footnote" : "endnote";
        string documentPart = _parts.PartNames.Document;
        int slash = documentPart.LastIndexOf('/');
        string folder = slash < 0 ? "" : documentPart.Substring(0, slash + 1);
        string partName = namedPart ?? folder + root + ".xml";
        var xml = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        xml.Append($"<w:{root} xmlns:w=\"{DocxNoteEditor.WordNamespace}\">");
        // sw/source/filter/ww8/docxattributeoutput.cxx FootnotesEndnotes: separator id 0, continuationSeparator id 1
        xml.Append($"<w:{element} w:type=\"separator\" w:id=\"0\"><w:p><w:r><w:separator/></w:r></w:p></w:{element}>");
        xml.Append($"<w:{element} w:type=\"continuationSeparator\" w:id=\"1\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{element}>");
        foreach (string note in notes) xml.Append(note.Replace($" xmlns:w=\"{DocxNoteEditor.WordNamespace}\"", ""));
        xml.Append($"</w:{root}>");
        parts.Added[partName] = new MemoryStream(new UTF8Encoding(false).GetBytes(xml.ToString()), writable: false);

        // its relationship from the main part (ECMA-376 Part 1 §11.3.4 endnotes / §11.3.7 footnotes part, from memory) and its content type
        AddNoteSettings(parts, kind);
        string contentType = footnotes ? FootnotesContentType : EndnotesContentType;
        if (namedPart is not null) { AddContentType(parts, partName, contentType); return; }
        AddMainRelationship(parts, footnotes ? FootnotesRelationshipType : EndnotesRelationshipType, root + ".xml");
        AddContentType(parts, partName, contentType);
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
    /// The lists edits added (<see cref="_addedLists"/>) and paragraphs name into numbering.xml as the file holds it now: each w:abstractNum after the
    /// part's last one, each w:num after its last one (CT_Numbering: numPicBullet*, abstractNum*, num*, numIdMacAtCleanup?, ECMA-376
    /// Part 1 §17.9.17, from memory); one already there (an earlier save of this version wrote it) is not added again. A document
    /// without numbering gets a new numbering.xml beside document.xml, its relationship and content type.
    /// </summary>
    private void AddPastedListsLocked(DocxLiveBody live, NotesSaveParts parts)
    {
        if (_addedLists.Count == 0) return;
        XNamespace w = DocxStyleCascade.W;
        string? partName = _parts.PartNames.Numbering;
        // the file as it is now (an overwrite of a file changed outside reads its parts as they are now)
        bool exists = partName is not null && FileHasPart(partName);
        XDocument document;
        Encoding encoding = new UTF8Encoding(false);
        bool preamble = false;
        if (exists)
        {
            byte[] part = ReadPackagePart(partName!);
            try { (document, encoding, preamble) = ParsePart(part); }
            catch (System.Xml.XmlException)
            {
                parts.Replaced[partName!] = new MemoryStream(DamagedNumberingWithAddedLists(part, live), writable: false);
                return;
            }
        }
        else document = new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), new XElement(w + "numbering", new XAttribute(XNamespace.Xmlns + "w", w.NamespaceName)));
        XElement root = document.Root!;
        if (root.Name.Namespace != w)
            throw new DocxEditRefusedException("The numbering part is not in the transitional WordprocessingML namespace: pasted lists are not saved into it.");
        // the ones no paragraph names stay out of the file, and one an earlier save of this version wrote goes from it: a list numbered anew
        // time and again leaves none behind (LibreOffice writes only the used ones: wrtw8num.cxx MSWordExportBase::EnsureUsedNumberingTable).
        // They stay known here: an undo or redo that brings one back is saved with it.
        static string IdOf(XElement element, string name) => (string?)element.Attribute(DocxStyleCascade.W + name) ?? "";
        string AbstractOf(XElement num) => (string?)num.Element(w + "abstractNumId")?.Attribute(w + "val") ?? "";
        XElement? NumOf(string id) => root.Elements(w + "num").FirstOrDefault(e => IdOf(e, "numId") == id);
        XElement? AbstractNumOf(string id) => root.Elements(w + "abstractNum").FirstOrDefault(e => IdOf(e, "abstractNumId") == id);
        HashSet<string> used = AddedNumsInUseLocked(live);
        List<XElement> nums = _addedLists.Select(list => list.Num).Where(num => used.Contains(IdOf(num, "numId"))).ToList();
        // a list numbered anew may be the only one left on an abstractNum that came with another
        var usedAbstracts = new HashSet<string>(nums.Select(AbstractOf), StringComparer.Ordinal);
        List<XElement> abstractNums = _addedLists.Select(list => list.AbstractNum).OfType<XElement>().Where(abstractNum => usedAbstracts.Contains(IdOf(abstractNum, "abstractNumId"))).ToList();
        bool changed = false;
        foreach ((XElement? abstractNum, XElement num) in _addedLists)
        {
            if (!used.Contains(IdOf(num, "numId")) && NumOf(IdOf(num, "numId")) is { } written && AbstractOf(written) == AbstractOf(num))
            {
                written.Remove();
                changed = true;
            }
            if (abstractNum is null || usedAbstracts.Contains(AbstractOf(num)) || root.Elements(w + "num").Any(e => AbstractOf(e) == AbstractOf(num))) continue;
            if (AbstractNumOf(AbstractOf(num)) is not { } unused) continue;
            unused.Remove();
            changed = true;
        }
        // an id the file holds that is not this document's own list (another program added a list since): never reused
        const string Taken = "The file's numbering changed outside: the added lists' ids are taken, this version is not saved over it.";
        foreach (XElement num in nums)
            if (NumOf(IdOf(num, "numId")) is { } held && AbstractOf(held) != AbstractOf(num)) throw new DocxEditRefusedException(Taken);
        static XElement Copy(XElement element)
        {
            var copy = new XElement(element);
            copy.Attribute(XNamespace.Xmlns + "w")?.Remove();
            return copy;
        }
        foreach (XElement abstractNum in abstractNums)
        {
            string id = IdOf(abstractNum, "abstractNumId");
            if (AbstractNumOf(id) is not null)
            {
                // written by an earlier save: then a num of ours in the file names it
                if (!_addedLists.Any(list => AbstractOf(list.Num) == id && NumOf(IdOf(list.Num, "numId")) is not null)) throw new DocxEditRefusedException(Taken);
                continue;
            }
            if (root.Elements(w + "abstractNum").LastOrDefault() is { } lastAbstract) lastAbstract.AddAfterSelf(Copy(abstractNum));
            else if (root.Elements(w + "num").FirstOrDefault() is { } firstNum) firstNum.AddBeforeSelf(Copy(abstractNum));
            else if (root.Element(w + "numIdMacAtCleanup") is { } cleanup) cleanup.AddBeforeSelf(Copy(abstractNum));
            else root.Add(Copy(abstractNum));
            changed = true;
        }
        foreach (XElement num in nums)
        {
            if (NumOf(IdOf(num, "numId")) is not null) continue;
            if (root.Elements(w + "num").LastOrDefault() is { } lastNum) lastNum.AddAfterSelf(Copy(num));
            else if (root.Element(w + "numIdMacAtCleanup") is { } cleanup) cleanup.AddBeforeSelf(Copy(num));
            else root.Add(Copy(num));
            changed = true;
        }
        if (!changed) return;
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
    /// The w:numId of the added lists (<see cref="_addedLists"/>) that a paragraph of the body, a held note or a style the save writes names: the
    /// body read a stretch at a time, up to where every one was met.
    /// </summary>
    private HashSet<string> AddedNumsInUseLocked(DocxLiveBody live)
    {
        var added = new HashSet<string>(_addedLists.Select(list => (string?)list.Num.Attribute(DocxStyleCascade.W + "numId") ?? ""), StringComparer.Ordinal);
        var used = new HashSet<string>(StringComparer.Ordinal);
        void Read(ReadOnlySpan<byte> xml)
        {
            while (used.Count < added.Count && xml.IndexOf("numId"u8) is >= 0 and int at)
            {
                xml = xml.Slice(at + 5);
                int end = xml.IndexOf((byte)'>'), quote = end < 0 ? -1 : xml.Slice(0, end).IndexOfAny((byte)'"', (byte)'\'');
                if (quote < 0) continue;
                ReadOnlySpan<byte> value = xml.Slice(quote + 1);
                int close = value.IndexOf(xml[quote]);
                if (close is <= 0 or > 10) continue;
                string id = Encoding.ASCII.GetString(value.Slice(0, close).ToArray());
                if (added.Contains(id)) used.Add(id);
            }
        }
        foreach (string note in live.Notes.Values) Read(Encoding.UTF8.GetBytes(note));
        foreach (string? xml in live.Styles.Values)
            if (xml is not null) Read(Encoding.UTF8.GetBytes(xml));
        const int Stretch = 256 * 1024, Overlap = 256;       // a w:numId element is shorter than the overlap
        for (long at = 0; at < live.Length && used.Count < added.Count; at += Stretch) Read(live.Read(at, Math.Min(Stretch + Overlap, live.Length - at)));
        return used;
    }

    /// <summary>
    /// A numbering.xml that is not well-formed with the added lists put between its bytes, the damage kept as it is. The edit that made a
    /// list was refused when the part cannot be cut (<see cref="DocxNumberingDefinitions.Add"/>), so only a file changed outside since fails here.
    /// </summary>
    private byte[] DamagedNumberingWithAddedLists(byte[] part, DocxLiveBody live)
    {
        DocxNumberingPartSlices slices = DocxNumberingPartSlices.TryCut(part)
            ?? throw new DocxEditRefusedException("The file's numbering changed outside and is damaged: the new lists cannot be saved into it.", DocxEditRefusal.Lists);
        XNamespace w = DocxStyleCascade.W;
        int IdOf(XElement? element, string name) => DocxStyleCascade.TwipsAttribute(element, name) ?? -1;
        const string Taken = "The file's numbering changed outside: the added lists' ids are taken, this version is not saved over it.";
        int AbstractOf(XElement num) => IdOf(num.Element(w + "abstractNumId"), "val");
        XElement? HeldNum(XElement num) => slices.NumsById.TryGetValue(IdOf(num, "numId"), out List<DocxNumberingPartSlices.Slice>? held) ? slices.Parse(held[held.Count - 1]) : null;
        // those a paragraph names, as in a sound part; one an earlier save of this version wrote stays there, named or not
        HashSet<string> used = AddedNumsInUseLocked(live);
        List<XElement> inUse = _addedLists.Select(list => list.Num).Where(num => used.Contains(IdOf(num, "numId").ToString(CultureInfo.InvariantCulture))).ToList();
        List<XElement> abstractNums = [], nums = [];
        foreach (XElement num in inUse)
        {
            if (HeldNum(num) is not { } held) nums.Add(num);
            // an id of another list (another program added one since) is never reused
            else if (AbstractOf(held) != AbstractOf(num)) throw new DocxEditRefusedException(Taken);
        }
        foreach (XElement? abstractNum in _addedLists.Select(list => list.AbstractNum))
        {
            int id = IdOf(abstractNum, "abstractNumId");
            if (abstractNum is null || !inUse.Any(num => AbstractOf(num) == id)) continue;
            if (!slices.AbstractNumsById.ContainsKey(id)) abstractNums.Add(abstractNum);
            else if (!_addedLists.Any(list => AbstractOf(list.Num) == id && HeldNum(list.Num) is not null)) throw new DocxEditRefusedException(Taken);
        }
        return slices.With(abstractNums, nums);
    }

    /// <summary>The CT_Settings elements after w:endnotePr (ECMA-376 Part 1 §17.15.1.78 settings order, from memory).</summary>
    private static readonly string[] SettingsAfterEndnoteProperties =
        ["compat", "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang", "clrSchemeMapping",
         "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown",
         "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator"];

    /// <summary>
    /// settings.xml's w:footnotePr / w:endnotePr for a document that gets its first notes of a kind: the list of the special
    /// notes (the two separators, ids 0 and 1), as LibreOffice writes it (sw/source/filter/ww8/docxexport.cxx WriteSettings,
    /// "Has Footnotes" / "Has Endnotes" -> docxattributeoutput.cxx WriteFootnoteEndnotePr with listtag XML_footnote /
    /// XML_endnote: w:footnote w:id="0" and "1"; numFmt / numStart / numRestart only when not the defaults - none here).
    /// Placed where CT_Settings' order puts it: before the first of the elements that follow it; kept when there is one
    /// already, nothing written when the document has no settings part.
    /// </summary>
    private void AddNoteSettings(NotesSaveParts parts, WordDocumentNoteKind kind)
    {
        string? settingsPart = _parts.PartNames.Settings;
        if (settingsPart is null || !_parts.HasPart(settingsPart)) return;
        (XDocument settings, Encoding encoding, bool preamble) = ParsePart(PartForSave(parts, settingsPart)!);
        XElement root = settings.Root!;
        XNamespace w = root.Name.Namespace;
        string name = kind == WordDocumentNoteKind.Footnote ? "footnotePr" : "endnotePr", special = kind == WordDocumentNoteKind.Footnote ? "footnote" : "endnote";
        if (w != XNamespace.Get(DocxNoteEditor.WordNamespace) || root.Element(w + name) is not null) return;
        var properties = new XElement(w + name,
            new XElement(w + special, new XAttribute(w + "id", "0")),
            new XElement(w + special, new XAttribute(w + "id", "1")));
        PlaceInSettings(root, properties);
        parts.Replaced[settingsPart] = WritePart(settings, encoding, preamble);
    }

    /// <summary>A w:footnotePr / w:endnotePr put where CT_Settings' order puts it (w:footnotePr before w:endnotePr).</summary>
    private static void PlaceInSettings(XElement root, XElement properties)
    {
        IEnumerable<string> after = properties.Name.LocalName == "footnotePr" ? SettingsAfterEndnoteProperties.Prepend("endnotePr") : SettingsAfterEndnoteProperties;
        XElement? next = root.Elements().FirstOrDefault(e => after.Contains(e.Name.LocalName));
        if (next is not null) next.AddBeforeSelf(properties);
        else root.Add(properties);
    }

    /// <summary>The "Footnote and Endnote" dialog changed the sections' note properties in this document's life (a save mirrors them into settings.xml).</summary>
    private bool _notePropertiesEdited;

    /// <summary>
    /// The last section's w:footnotePr / w:endnotePr mirrored into settings.xml's (its w:pos, w:numFmt, w:numStart,
    /// w:numRestart; the special-note list it holds kept after them, CT_FtnDocProps order), as LibreOffice writes both from one
    /// setting (sw/source/filter/ww8/docxattributeoutput.cxx WriteFootnoteEndnotePr: settings.xml with the list, every
    /// w:sectPr without it). Word numbers by the sections' own (<see cref="WordDocumentNoteNumberRule"/>); the settings copy
    /// is what a reader without sections falls back to. Nothing written when the document has no settings part.
    /// </summary>
    private void MirrorNotePropertiesInSettingsLocked(NotesSaveParts parts)
    {
        string? settingsPart = _parts.PartNames.Settings;
        if (settingsPart is null || !_parts.HasPart(settingsPart) || _index!.SectionLastBlocks is not { Length: > 0 } ends) return;
        string lastSection = CurrentBlockXmlLocked(ends[ends.Length - 1]);
        (XDocument settings, Encoding encoding, bool preamble) = ParsePart(PartForSave(parts, settingsPart)!);
        XElement root = settings.Root!;
        XNamespace w = root.Name.Namespace;
        if (w != XNamespace.Get(DocxNoteEditor.WordNamespace)) return;
        bool changed = false;
        foreach (WordDocumentNoteKind kind in new[] { WordDocumentNoteKind.Footnote, WordDocumentNoteKind.Endnote })
        {
            if (DocxNoteEditor.NotePropertiesOf(lastSection, kind) is not { } now) continue;
            string name = kind == WordDocumentNoteKind.Footnote ? "footnotePr" : "endnotePr", special = kind == WordDocumentNoteKind.Footnote ? "footnote" : "endnote";
            XElement? existing = root.Element(w + name);
            string specialNotes = existing is null ? "" : string.Concat(existing.Elements(w + special).Select(e => e.ToString(SaveOptions.DisableFormatting)));
            var wanted = new DocxSetNoteProperties(kind, now.Position, now.Format, now.Start, now.Restart);
            XElement made = XElement.Parse($"<w:wrap xmlns:w=\"{DocxNoteEditor.WordNamespace}\">" + DocxNoteEditor.NotePropertiesXml("w:", wanted, specialNotes) + "</w:wrap>").Elements().First();
            made.Remove();
            foreach (XAttribute redundant in made.DescendantsAndSelf().Attributes().Where(a => a.IsNamespaceDeclaration).ToList()) redundant.Remove();
            if (existing is not null && XNode.DeepEquals(existing, made)) continue;
            // the same values as settings.xml has (a missing one is the default): nothing written - a dialog change undone
            // again leaves the file's settings as they were
            DocxNoteProperties had = DocxNoteEditor.NotePropertiesOf($"<w:sectPr xmlns:w=\"{DocxNoteEditor.WordNamespace}\">"
                + (existing is null ? "" : string.Concat(existing.Elements().Where(e => e.Name.LocalName != special).Select(e => e.ToString(SaveOptions.DisableFormatting))).Replace($" xmlns:w=\"{DocxNoteEditor.WordNamespace}\"", ""))
                .Insert(0, $"<w:{name}>") + $"</w:{name}></w:sectPr>", kind)!;
            if (had == now) continue;
            if (existing is not null) existing.ReplaceWith(made);
            else PlaceInSettings(root, made);
            changed = true;
        }
        if (changed) parts.Replaced[settingsPart] = WritePart(settings, encoding, preamble);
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
