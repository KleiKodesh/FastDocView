using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace FastDocView.Docx;

/// <summary>
/// An undo step over several places of the body and the parts beside it (settings.xml, comments.xml, a header made), undone and redone together.
/// The parts and elements a history touches are held (<see cref="DocxLiveBody.Parts"/>: of a part changed often, only the text and each step's
/// changed range), every other byte of the package is the file's; a save writes the held ones (<see cref="HeldPartsForSaveLocked"/>).
/// </summary>
public sealed partial class DocxWindowedDocument
{
    private const string SettingsRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
    private const string SettingsContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
    private const string EmptySettings = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<w:settings xmlns:w=\"" + DocxNoteEditor.WordNamespace + "\"></w:settings>";

    /// <summary>The changes the last undo or redo made, in their order (<see cref="UndoRedoRecord"/>).</summary>
    private readonly List<DocxLiveBody.AppliedChange> _applied = [];

    /// <summary>The settings asked for before anything was edited (then the live body holds them).</summary>
    private readonly Dictionary<DocxPartKey, DocxLiveBody.HeldPart> _settingsRead = [];

    // ---- Reading ----

    /// <summary>A setting as it stands: the whole child element of w:settings (its namespaces declared on it), also when it says off; null: none. Read once.</summary>
    private string? SettingLocked(string name)
    {
        var key = new DocxPartKey(SettingsPartName, name);
        if (_live is { } live && live.Parts.TryGetValue(key, out DocxLiveBody.HeldPart? held)) return held.Now;
        if (!_settingsRead.TryGetValue(key, out held)) _settingsRead[key] = held = ReadHeldPartLocked(key);
        return held.Now;
    }

    /// <summary>One element directly under a part's root as it stands; null: none.</summary>
    private string? ElementLocked(string partName, string elementName, string keyAttribute, string keyValue) =>
        HeldOrReadLocked(new DocxPartKey(partName, elementName, keyAttribute, keyValue)).Now;

    /// <summary>A part's whole text as it stands, with the elements set in it; null: no such part.</summary>
    private string? PartTextLocked(string partName)
    {
        string? text = HeldOrReadLocked(new DocxPartKey(partName)).Now;
        if (text is null || ElementsHeldOf(partName) is not { Count: > 0 } elements) return text;
        using MemoryStream part = DocxPartElements.With(new MemoryStream(Encoding.UTF8.GetBytes(text), writable: false),
                                                        elements.Select(element => ChangeOf(element.Key, element.Value, element.Value.Now)).ToList());
        return Encoding.UTF8.GetString(part.ToArray());
    }

    private DocxLiveBody.HeldPart HeldOrReadLocked(DocxPartKey key) =>
        _live is { } live && live.Parts.TryGetValue(key, out DocxLiveBody.HeldPart? held) ? held : ReadHeldPartLocked(key);

    /// <summary>Each part or element as it stands, those not held yet read with one read a part.</summary>
    private Dictionary<DocxPartKey, DocxLiveBody.HeldPart> HeldOrReadAllLocked(IEnumerable<DocxPartKey> keys)
    {
        var result = new Dictionary<DocxPartKey, DocxLiveBody.HeldPart>();
        var unread = new List<DocxPartKey>();
        foreach (DocxPartKey key in keys)
            if (_live is { } live && live.Parts.TryGetValue(key, out DocxLiveBody.HeldPart? held)) result[key] = held;
            else unread.Add(key);
        foreach (IGrouping<string, DocxPartKey> part in unread.GroupBy(key => key.PartName))      // (a new part: the file is not read for it)
            foreach (KeyValuePair<DocxPartKey, DocxLiveBody.HeldPart> one in _parts.HasPart(part.Key) ? ReadHeldPartsLocked(part.Key, part.ToList()) : part.Distinct().ToDictionary(key => key, _ => new DocxLiveBody.HeldPart(null, null)))
                result[one.Key] = one.Value;
        return result;
    }

    private List<KeyValuePair<DocxPartKey, DocxLiveBody.HeldPart>> ElementsHeldOf(string partName) =>
        _live is not { } live ? [] : live.Parts.Where(part => part.Key.IsElement && part.Key.PartName == partName).ToList();

    private static DocxPartElements.Change ChangeOf(DocxPartKey key, DocxLiveBody.HeldPart held, string? xml) => new(key, xml, held.After, held.IsFirst);

    /// <summary>A part or element as the file has it: from the very file that was opened (another one's would not fit the steps).</summary>
    private DocxLiveBody.HeldPart ReadHeldPartLocked(DocxPartKey key) => ReadHeldPartsLocked(key.PartName, [key])[key];

    /// <summary>
    /// The part itself, or elements of it, as the file has them: one read of the part for all of them. A part with an index of its elements
    /// (comments) reads them by it here.
    /// </summary>
    private Dictionary<DocxPartKey, DocxLiveBody.HeldPart> ReadHeldPartsLocked(string partName, IReadOnlyCollection<DocxPartKey> keys)
    {
        ThrowIfNotTheFileOpened();
        PartReadsForTest++;
        using FileStream source = WordDocumentFileStream.OpenShared(Path.GetFullPath(FilePath));
        using var zip = new ZipArchive(source, ZipArchiveMode.Read);
        ZipArchiveEntry? entry = zip.Entries.FirstOrDefault(one => string.Equals(one.FullName, partName, StringComparison.OrdinalIgnoreCase));
        if (entry is null) return keys.Distinct().ToDictionary(key => key, _ => new DocxLiveBody.HeldPart(null, null));
        var held = new Dictionary<DocxPartKey, DocxLiveBody.HeldPart>(keys.Count);
        foreach (DocxPartKey whole in keys.Where(key => !key.IsElement))
        {
            using Stream text = entry.Open();
            string now = TextOfPart(text, partName);
            held[whole] = new DocxLiveBody.HeldPart(now, now);
        }
        List<DocxPartKey> elements = [.. keys.Where(key => key.IsElement)];
        if (elements.Count == 0) return held;
        using Stream part = entry.Open();
        foreach (KeyValuePair<DocxPartKey, DocxPartElements.Found> one in DocxPartElements.FindAll(part, elements)) held[one.Key] = HeldOf(partName, one.Value);
        return held;
    }

    /// <summary>For tests: how often a part was read from the file for a step.</summary>
    internal static int PartReadsForTest;

    private static DocxLiveBody.HeldPart HeldOf(string partName, DocxPartElements.Found found)
    {
        // ISO/IEC 29500 Strict: other namespaces than what the edits write
        if (found.RootNamespace.StartsWith("http://purl.oclc.org/", StringComparison.Ordinal))
            throw new DocxEditRefusedException($"The part {partName} is in the Strict namespaces: it is not edited.");
        return new DocxLiveBody.HeldPart(found.Xml, found.Xml, null, found.After, found.IsFirst);
    }

    private void ThrowIfNotTheFileOpened()
    {
        DocxRandomAccessIndex opened = _openedIndex ?? _index ?? throw new DocxEditRefusedException("The document is still being indexed.");
        bool changed;
        try { changed = CurrentStamp() != (opened.SourceFileLength, opened.SourceLastWriteTicksUtc); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { changed = true; }
        if (changed) throw new DocxEditRefusedException("The file changed outside since it was opened: its other parts are not edited.", DocxEditRefusal.ChangedOutside);
    }

    private static readonly UTF8Encoding StrictUtf8 = new(false, throwOnInvalidBytes: true);

    /// <summary>A UTF-8 part's text (a byte order mark left out); any other encoding is refused, so what is written again is what was read.</summary>
    private static string TextOfPart(Stream part, string partName)
    {
        using var bytes = new MemoryStream();
        part.CopyTo(bytes);
        try
        {
            string text = StrictUtf8.GetString(bytes.GetBuffer(), 0, (int)bytes.Length);
            if (text.IndexOf('\0') < 0) return text.Length > 0 && text[0] == '\uFEFF' ? text.Substring(1) : text;
        }
        catch (DecoderFallbackException) { }
        throw new DocxEditRefusedException($"The part {partName} is not in UTF-8: it is not edited.");
    }

    // ---- Changing ----

    /// <summary>
    /// One undo step: each of <paramref name="splices"/> (blocks First..Last become Xml: numbers as they stand before the step, none over another; the
    /// body's closing w:sectPr is a block too) and <paramref name="parts"/>. The blocks are changed from the last to the first; the index follows
    /// block by block as long as nothing reaches other blocks, else the body is scanned again once. False: nothing to change, no step. A failure leaves
    /// the document as it was. An undo returns the first block it changed; of a step of parts alone, <paramref name="caretBlock"/>.
    /// </summary>
    /// <param name="continuesStep">A step of parts alone joins the last one, when that set the same parts at the same block and nothing was undone or saved since.</param>
    private bool StepLocked(DocxLiveBody live, int caretBlock, IReadOnlyList<(int First, int Last, string Xml)> splices, DocxStepParts? parts = null, bool continuesStep = false)
    {
        DocxLiveBody.PartChange[] set = PartChangesLocked(live, parts);
        // styles the edit brought are a change of their own, the step's first: they stand before anything names them, and go last at an undo
        DocxLiveBody.StyleChange[] styles = AddedStyles();
        if (splices.Count == 0)
        {
            if (set.Length == 0) return false;
            if (styles.Length > 0)
            {
                live.BeginStep();
                live.PushStyles(styles, caretBlock);
                live.PushParts(set, caretBlock, continuesStep: false);
                live.EndStep();
                _addedStyles.Clear();
                PartsChangedLocked(set);
                return true;
            }
            live.PushParts(set, caretBlock, continuesStep);
            PartsChangedLocked(set);
            return true;
        }
        // the byte ranges before anything changes: a change leaves those before it where they are
        (int First, int Last, long Start, long End, string Xml)[] ranges = splices.OrderByDescending(splice => splice.First)
            .Select(splice => (splice.First, splice.Last, _blocks.BlockStartOffset(splice.First), _blocks.BlockEndOffset(splice.Last), DocxLiveBody.TrimLeadingBodyWhitespace(splice.Xml))).ToArray();
        for (int i = 0; i < ranges.Length; i++)
        {
            if (ranges[i].Last < ranges[i].First || i > 0 && ranges[i].Last >= ranges[i - 1].First) throw new ArgumentException("A step's block ranges lie over one another.", nameof(splices));
            CheckTreeBounds(live, ranges[i].First, ranges[i].Last, ranges[i].Start, ranges[i].End, "step");
        }
        DocxRandomAccessIndex? indexBefore = _index;
        DocxBlockRecordTree? recordsBefore = indexBefore?.Records;
        long recordsVersion = recordsBefore?.Version ?? 0, versionBefore = live.Tree.Version;
        int countBefore = _blocks.BlockCount;
        live.BeginStep();
        _storiesToFollow = [];
        try
        {
            if (styles.Length > 0) live.PushStyles(styles, caretBlock);
            if (set.Length > 0) live.PushParts(set, caretBlock, continuesStep: false);
            bool isIndexStale = false;
            foreach ((int first, int last, long start, long end, string xml) in ranges)
            {
                long insertedLength = Encoding.UTF8.GetByteCount(xml);
                bool oldLists = false;
                string? openFields = null;
                CarriedSection[]? oldSections = null;
                bool isLocal = !isIndexStale && insertedLength > 0 && IsLocalLocked(live, first, last, end - start, insertedLength, out oldLists, out openFields, out oldSections);
                Telling? telling = isLocal ? TellBeforeLocked(live, first, last, start, end, null, xml) : null;
                live.Replace(start, end, xml, first, continuesStep: false, joinable: false);
                int blocks = last - first + 1;
                if (isLocal && TryIndexSpliceLocked(live, first, blocks, start, end, live.Slice(start, start + insertedLength), oldLists, openFields, oldSections) is { } added)
                {
                    live.MarkLastBlocks(blocks, added);
                    TellAfterLocked(live, telling);
                }
                else isIndexStale = true;
            }
            if (FailNextStepForTest) { FailNextStepForTest = false; throw new DocxEditRefusedException("Test: the step fails."); }
            if (isIndexStale)
            {
                ReindexLiveLocked();
                TellWholeLocked(countBefore);
            }
            else FollowStoriesLocked(_storiesToFollow);
            live.EndStep();
        }
        catch
        {
            live.AbortStep();
            if (ReferenceEquals(_index, indexBefore) && (recordsBefore is null || recordsBefore.Version == recordsVersion)) live.Tree.RestoreVersion(versionBefore);
            else
            {
                try { ReindexLiveLocked(); }
                catch (Exception again) when (again is not OutOfMemoryException) { }    // the file is gone or changed: the host reopens it
            }
            throw;
        }
        finally { _storiesToFollow = null; }
        _addedStyles.Clear();
        if (set.Length > 0) PartsChangedLocked(set);
        return true;
    }

    /// <summary>For tests: the next step over several places fails after its changes were made.</summary>
    internal static bool FailNextStepForTest;
    /// <summary>For tests: the undo or redo of a step fails once this many of its changes are made (-1: none).</summary>
    internal static int FailUndoAfterChangesForTest = -1;

    /// <summary>
    /// A setting set with no undo step (LibreOffice: the tracking switch, DocumentRedlineManager::SetRedlineFlags), logged for the crash journal: undo
    /// and redo go on past it, typing after it is a step of its own, and it is saved. False: it is so already.
    /// </summary>
    private bool SetSettingOutsideUndoLocked(string name, string? xml)
    {
        if (SetSettingOutsideUndoAloneLocked(name, xml) is not { } takeBack) return false;
        JournalOrTakeBack(new DocxEditJournalSettingOutsideUndo(name, xml), takeBack);
        return true;
    }

    /// <summary>The setting set, not logged; returns what takes it back, null when it was so already.</summary>
    private Action? SetSettingOutsideUndoAloneLocked(string name, string? xml)
    {
        DocxLiveBody live = LiveLocked() ?? throw new DocxEditRefusedException("The document's body is not held: its settings are not edited.");
        DocxLiveBody.PartChange[] set = PartChangesLocked(live, new DocxStepParts().SetSetting(name, xml));
        if (set.Length == 0) return null;
        Action[] takeBacks = set.Select(change => live.SetOutsideUndo(change.Key, change.Apply(live.Parts[change.Key].Now), change.Registration)).ToArray();
        PartsChangedLocked(set);
        return () =>
        {
            for (int i = takeBacks.Length - 1; i >= 0; i--) takeBacks[i]();
            PartsChangedLocked(set);
        };
    }

    private string DocumentFolder => _parts.PartNames.Document.Substring(0, _parts.PartNames.Document.LastIndexOf('/') + 1);

    /// <summary>The settings part, or the one a package without settings gets with its first setting.</summary>
    private string SettingsPartName => _parts.PartNames.Settings ?? DocumentFolder + "settings.xml";

    private bool HasPartNowLocked(DocxLiveBody live, string partName) =>
        live.Parts.TryGetValue(new DocxPartKey(partName), out DocxLiveBody.HeldPart? held) ? held.Now is not null : _parts.HasPart(partName);

    /// <summary>What <paramref name="parts"/> changes, each part and element held from now on; what is so already is left out.</summary>
    private DocxLiveBody.PartChange[] PartChangesLocked(DocxLiveBody live, DocxStepParts? parts)
    {
        if (parts is null || parts.IsEmpty) return [];
        List<DocxStepParts.Request> requests = [.. parts.Requests];
        if (parts.Settings.Any(setting => setting.Xml is not null) && !HasPartNowLocked(live, SettingsPartName) && !live.Parts.ContainsKey(new DocxPartKey(SettingsPartName)))
        {
            bool isNamed = _parts.PartNames.Settings is not null;
            DocxPartRegistration registration = new(isNamed ? "" : FreeRelationshipIdLocked(parts), SettingsRelationshipType, "settings.xml", SettingsContentType, OwnsRelationship: !isNamed);
            // the part is there as long as a setting is: made and undone with the last of them, whether that is a step's or set outside undo
            live.Hold(new DocxPartKey(SettingsPartName), new DocxLiveBody.HeldPart(null, null, registration, TextForElements: EmptySettings));
        }
        foreach ((string name, string? xml) in parts.Settings) requests.Add(new DocxStepParts.Request(new DocxPartKey(SettingsPartName, name), xml));

        var after = new Dictionary<DocxPartKey, (string? Text, DocxPartRegistration? Registration)>();
        foreach (DocxStepParts.Request request in requests)
        {
            CheckRequest(request);
            after[request.Key] = (request.Text, request.Registration);
            if (request.Key.IsElement || request.Text is not null) continue;
            // a part's own relationships go with it
            var relationships = new DocxPartKey(DocxPackagePartNames.RelationshipsPartName(request.Key.PartName));
            if (HeldOrReadLocked(relationships).Now is not null) after[relationships] = (null, null);
        }
        Dictionary<DocxPartKey, DocxLiveBody.HeldPart> read = HeldOrReadAllLocked(after.Keys);
        var changes = new List<DocxLiveBody.PartChange>();
        var held = new List<(DocxPartKey Key, DocxLiveBody.HeldPart Part)>();
        foreach (KeyValuePair<DocxPartKey, (string? Text, DocxPartRegistration? Registration)> one in after)
        {
            DocxPartKey key = one.Key;
            string? text = one.Value.Text;
            DocxPartRegistration? registration = one.Value.Registration;
            DocxLiveBody.HeldPart part = read[key];
            if (text == part.Now) continue;
            if (key.IsElement) ThrowUnlessElementsAreSet(live, after, key.PartName);
            else registration = RegistrationFor(live, key.PartName, part, text, registration);
            held.Add((key, part));
            changes.Add(DocxLiveBody.PartChange.Between(key, part.Now, text, registration));
        }
        foreach ((DocxPartKey key, DocxLiveBody.HeldPart part) in held) live.Hold(key, part);     // every check passed
        return changes.ToArray();
    }

    /// <summary>A part is changed as a whole text or element by element, not both: one would write over the other.</summary>
    private void ThrowUnlessElementsAreSet(DocxLiveBody live, Dictionary<DocxPartKey, (string? Text, DocxPartRegistration? Registration)> after, string partName)
    {
        var whole = new DocxPartKey(partName);
        if (live.Parts.TryGetValue(whole, out DocxLiveBody.HeldPart? follows) && follows.TextForElements is not null) return;
        if (!(after.TryGetValue(whole, out var made) ? made.Text is not null : HasPartNowLocked(live, partName)))
            throw new DocxEditRefusedException($"The part {partName} is gone: it is not edited.");
        if (live.Parts.TryGetValue(whole, out DocxLiveBody.HeldPart? text) && text.Registration is null)
            throw new InvalidOperationException($"The part {partName} is edited as a whole text: its elements are not set one by one.");
    }

    /// <summary>The registration a change of a whole part holds: needed where the part comes or goes.</summary>
    private DocxPartRegistration? RegistrationFor(DocxLiveBody live, string partName, DocxLiveBody.HeldPart part, string? text, DocxPartRegistration? given)
    {
        bool isRelationships = partName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase);
        if (text is null) return isRelationships ? null : part.Registration ?? RegistrationOfFilePart(partName);
        if (part.Now is null)
            return given ?? part.Registration ?? (isRelationships ? null : throw new InvalidOperationException($"There is no part {partName}: a new one is made with AddPartLocked."));
        if (live.Parts.Keys.Any(other => other.IsElement && other.PartName == partName))
            throw new InvalidOperationException($"The part {partName} is edited element by element: its whole text is not set.");
        return null;
    }

    /// <summary>Parts the body's own editing writes are not set this way; an element is one whole element of its key.</summary>
    private void CheckRequest(DocxStepParts.Request request)
    {
        DocxPackagePartNames names = _parts.PartNames;
        string part = request.Key.PartName;
        bool Is(string? other) => string.Equals(part, other, StringComparison.OrdinalIgnoreCase);
        if (Is(names.Document) || Is(names.Styles) || Is(names.Numbering) || Is(names.Footnotes) || Is(names.Endnotes) || Is(ContentTypesPartName)
            || Is(DocxPackagePartNames.RelationshipsPartName(names.Document)) || Is(SettingsPartName) && !request.Key.IsElement)
            throw new InvalidOperationException($"The part {part} is not set as a part of a step.");
        if (request.Text is not { } text) return;
        XElement root;
        try { root = request.Key.IsElement ? XElement.Parse(text) : XDocument.Parse(text).Root!; }
        catch (System.Xml.XmlException exception) { throw new DocxEditRefusedException($"What is set in {part} is not well-formed: {exception.Message}"); }
        if (request.Key.IsElement && (root.Name.LocalName != request.Key.Element
            || request.Key.Attribute is { } attribute && root.Attributes().FirstOrDefault(one => !one.IsNamespaceDeclaration && one.Name.LocalName == attribute)?.Value != request.Key.Value))
            throw new InvalidOperationException($"The element set in {part} is not the one of its key.");
    }

    /// <summary>How a part the file has belongs to the document: what a save after an undo of its removal writes again.</summary>
    private DocxPartRegistration RegistrationOfFilePart(string partName)
    {
        string document = _parts.PartNames.Document;
        foreach (KeyValuePair<string, (string Type, string Target, string Mode)> relationship in DocxOverwriteReferences.Relationships(FilePath, document))
        {
            if (relationship.Value.Mode == "External" || !string.Equals(DocxPackagePartNames.ResolveTarget(document, relationship.Value.Target), partName, StringComparison.OrdinalIgnoreCase)) continue;
            string? contentType = ParsePart(ReadPackagePart(ContentTypesPartName)).document.Root!.Elements()
                .Where(type => IsContentTypeOf(type, partName)).Select(type => (string?)type.Attribute("ContentType")).FirstOrDefault();
            return new DocxPartRegistration(relationship.Key, relationship.Value.Type, relationship.Value.Target, contentType ?? "");      // "": the extension's default says it
        }
        throw new DocxEditRefusedException($"The document has no relationship to {partName}: it is not taken out.");
    }

    private static bool IsContentTypeOf(XElement type, string partName) =>
        type.Name.LocalName == "Override" && string.Equals((string?)type.Attribute("PartName"), "/" + partName, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// A new part for <paramref name="step"/> beside document.xml, its name and relationship id free in the file, in the history (steps undone too) and in the
    /// step. "{n}" in <paramref name="fileName"/> is the first free number (header{n}.xml). A name without it is the document's only part of the type: one made
    /// before and undone is made again, and a relationship that names one the package lacks keeps its name and id.
    /// </summary>
    private (string PartName, string RelationshipId) AddPartLocked(DocxStepParts step, string fileName, string relationshipType, string contentType, string text)
    {
        ThrowIfNotTheFileOpened();
        string document = _parts.PartNames.Document;
        bool IsTaken(string partName) => _parts.HasPart(partName)
            || step.Requests.Any(request => string.Equals(request.Key.PartName, partName, StringComparison.OrdinalIgnoreCase))
            || _live is { } live && live.Parts.Keys.Any(key => string.Equals(key.PartName, partName, StringComparison.OrdinalIgnoreCase));
        (string, string) Made(string partName, DocxPartRegistration registration)
        {
            step.Add(partName, text, registration);
            return (partName, registration.RelationshipId);
        }
        string target = fileName;
        if (fileName.Contains("{n}"))
        {
            int number = step.NextNumbers.TryGetValue(fileName, out int next) ? next : 1;
            do target = fileName.Replace("{n}", (number++).ToString(CultureInfo.InvariantCulture)); while (IsTaken(DocumentFolder + target));
            step.NextNumbers[fileName] = number;
        }
        else
        {
            foreach ((string known, DocxPartRegistration registration) in _live?.Registrations() ?? [])
                if (registration.RelationshipType == relationshipType && _live!.Parts[new DocxPartKey(known)].Now is null) return Made(known, registration);
            foreach (KeyValuePair<string, (string Type, string Target, string Mode)> relationship in DocxOverwriteReferences.Relationships(FilePath, document))
                if (relationship.Value.Type == relationshipType && relationship.Value.Mode != "External" && DocxPackagePartNames.ResolveTarget(document, relationship.Value.Target) is { } named)
                    return IsTaken(named) ? throw new InvalidOperationException($"The document has the part {named}.")
                        : Made(named, new DocxPartRegistration(relationship.Key, relationshipType, relationship.Value.Target, contentType, OwnsRelationship: false));
            if (IsTaken(DocumentFolder + target)) throw new InvalidOperationException($"The document has the part {DocumentFolder + target}.");
        }
        return Made(DocumentFolder + target, new DocxPartRegistration(FreeRelationshipIdLocked(step), relationshipType, target, contentType));
    }

    private string FreeRelationshipIdLocked(DocxStepParts step)
    {
        if (step.TakenIds is not { } taken)
        {
            taken = step.TakenIds = new HashSet<string>(DocxOverwriteReferences.Relationships(FilePath, _parts.PartNames.Document).Keys, StringComparer.Ordinal);
            foreach ((_, DocxPartRegistration registration) in _live?.Registrations() ?? []) taken.Add(registration.RelationshipId);
            foreach (DocxStepParts.Request request in step.Requests) if (request.Registration is { } registration) taken.Add(registration.RelationshipId);
        }
        int number = step.NextNumbers.TryGetValue("rId", out int next) ? next : 1;
        while (!taken.Add("rId" + number)) number++;
        step.NextNumbers["rId"] = number + 1;
        return "rId" + number;
    }

    /// <summary>Parts or elements changed (null: any may have): what was drawn from them is drawn again.</summary>
    private void PartsChangedLocked(DocxLiveBody.PartChange[]? changes)
    {
        // a header's text, or a setting that says which header a page shows; an element of many (a comment) is in neither
        if (changes is not null && changes.All(change => change.Key.Attribute is not null)) return;
        if (changes is not null && changes.All(change => !change.Key.IsElement) && _index is { } index)
        {
            // whole parts alone: only the headers and footers that are among them (with their relationships)
            var changed = new HashSet<string>(changes.Select(change => change.Key.PartName), StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < index.HeaderFooterParts.Length; i++)
            {
                string part = index.HeaderFooterParts[i], relationships = DocxPackagePartNames.RelationshipsPartName(part);
                if (!changed.Contains(part) && !changed.Contains(relationships)
                    || !_headerFooterHtmlCache.TryGetValue(i + 1, out DrawnStory? drawn)) continue;
                _headerFooterHtmlCache.Remove(i + 1);
                _headerFooterHtmlCacheCharacters -= drawn.Html.Length;
            }
            return;
        }
        _headerFooterHtmlCache.Clear();
        _headerFooterHtmlCacheCharacters = 0;
    }

    // ---- Undo, redo and replay ----

    /// <summary>
    /// What this history held when the journal began that the file does not tell: parts and ids given out and undone, a part that follows its elements,
    /// elements the save left out. Written before the journal's first record (null: none, or written), so that a replay gives out the same names and ids.
    /// </summary>
    private IEnumerable<DocxEditJournalRecord> WithHeldAtStart(IEnumerable<DocxEditJournalRecord> records) =>
        _live is { HeldAtJournalStart: { Length: > 0 } held } ? records.Prepend(new DocxEditJournalPartsHeld(held)) : records;

    /// <summary>An edit whose changes the index did not follow: the document is told whole.</summary>
    private void TellWholeLocked(int countBefore)
    {
        if (_told is not { } told) return;
        told.Clear();
        told.Add(WholeChange(countBefore, _blocks.BlockCount));
    }

    private static DocxBlocksChange WholeChange(int countBefore, int count) => new(0, Math.Max(0, countBefore - 1), Math.Max(0, count - 1)) { IsWhole = true };

    /// <summary>What a step of several changes, or of parts, undone or redone last told; null: <see cref="_undoRedoChange"/> alone has it.</summary>
    private (DocxBlocksChange[] Blocks, string[] Parts, (DocxCaret Caret, DocxCaret? From)? InStory, DocxStepText Text)? _undoneStep;

    /// <summary>What the last undo / redo did, for the host; null: there was nothing to do.</summary>
    private DocxUndoneChange? UndoneLocked()
    {
        if (_undoneStep is not { } step)
        {
            if (_undoRedoChange is not { } made) return null;
            step = ([made], [], null, _undoRedoText);
        }
        bool isBesideText = step.Blocks.Length == 0 ? step.Parts.Length > 0 : step.Blocks.All(change => change.HasOtherHeaders && !change.IsWhole && change.NewLast == change.OldLast);
        return new DocxUndoneChange(step.Blocks, step.Parts) { Caret = _undoRedoCaret, SelectedFrom = isBesideText ? null : _undoRedoSelectedFrom, KeepsCaret = isBesideText, InStory = step.InStory, Text = step.Text };
    }

    /// <summary>The next step undone or redone, all its changes; a failure on the way leaves the document as it was.</summary>
    private int? UndoOrRedoStepLocked(DocxLiveBody live, bool undo)
    {
        _applied.Clear();
        _undoneStep = null;
        int? Apply()
        {
            if (_applied.Count == FailUndoAfterChangesForTest) { FailUndoAfterChangesForTest = -1; throw new IOException("Test: the step's undo fails."); }
            int? block = undo ? live.Undo() : live.Redo();
            if (block is not null) _applied.Add(live.LastApplied);
            return block;
        }
        DocxLiveBody.Splice? Next() => (undo ? live.NextUndo : live.NextRedo) is { } next ? live.OfWholeBlocks(next, isDone: undo) : null;
        DocxLiveBody.Splice[] step = undo ? live.NextUndoStep : live.NextRedoStep;
        if (step.Length == 0) return null;
        if (step.Length == 1 && !step[0].ChangesPartsOnly)
            return UndoOrRedoInTableLocked(live, step[0], undo, Apply, out int? inTable, out RowsUndone? inRows) ? inTable : UndoOrRedoToldLocked(live, Next(), undo, Apply, inRows);
        // the caret: where the change that was named says, else at the first block changed
        static bool HasBlocks(DocxLiveBody.Splice change) => !change.ChangesNoBlocks && !change.ChangesStylesOnly;
        int caretAt = 0;
        for (int i = 1; i < step.Length; i++)
        {
            bool isNamed = NamesPlace(step[i], undo), isNamedBefore = NamesPlace(step[caretAt], undo);
            if (isNamed != isNamedBefore ? isNamed : !HasBlocks(step[caretAt]) || HasBlocks(step[i]) && step[i].CaretBlock < step[caretAt].CaretBlock) caretAt = i;
        }
        DocxLiveBody.Splice caretOf = step[caretAt];
        string? textBefore = !HasBlocks(caretOf) || NamesPlace(caretOf, undo) ? null : CaretTextLocked(caretOf.CaretBlock);
        int countBefore = _blocks.BlockCount;
        var told = new List<DocxBlocksChange>();
        DocxStepText text = DocxStepText.None;
        _storiesToFollow = [];
        try
        {
            if (step.Any(change => change.ChangesStylesOnly ? ChangesOthers(change.Styles!) : change.Styles is not null || HasBlocks(change) && change.InsertedBlocks == 0))
            {
                // a change the index cannot follow: all of them made, then the body scanned once
                foreach (DocxLiveBody.Splice _ in step) Apply();
                NoteContentChangedLocked();
                PartsChangedLocked(null);
                ReindexLiveLocked();
                told.Add(WholeChange(countBefore, _blocks.BlockCount));
                text = DocxStepText.Unknown;
            }
            else
            {
                foreach (DocxLiveBody.Splice change in step)
                {
                    if (change.ChangesPartsOnly || change.ChangesStylesOnly) { UndoOrRedoLocked(live, change, undo, Apply); continue; }
                    if (!UndoOrRedoInTableLocked(live, undo ? live.NextUndo : live.NextRedo, undo, Apply, out _, out RowsUndone? rows)) UndoOrRedoToldLocked(live, Next(), undo, Apply, rows, tellsCaret: false);
                    // (set or cleared by both of the calls above: never the one of the change before)
                    if (_undoRedoChange is not { } made) continue;
                    DocxBlocksChange.Add(told, made);
                    text = text.Then(_undoRedoText, told.All(one => one.NewLast == one.OldLast));
                }
                FollowStoriesLocked(_storiesToFollow);
            }
        }
        catch
        {
            // the changes made of it taken back (each that failed is as before it): in proportion to the step, not to the document
            live.TakeBackHalfStep(_applied.Count, undo);
            _applied.Clear();
            NoteContentChangedLocked();
            PartsChangedLocked(null);
            try { ReindexLiveLocked(); }
            catch (Exception again) when (again is not OutOfMemoryException) { }        // the file is gone or changed: the host reopens it
            throw;
        }
        finally { _storiesToFollow = null; }
        TellCaretLocked(caretOf, undo, () => !HasBlocks(caretOf) ? new DocxCaret(caretOf.CaretBlock, 0) : EndOfChange(caretOf.CaretBlock, textBefore, CaretTextLocked(caretOf.CaretBlock)));
        _undoneStep = (told.ToArray(), step.SelectMany(change => change.Parts ?? []).Select(part => part.Key.PartName).Distinct(StringComparer.Ordinal).ToArray(), CaretInStoryLocked(step, undo), text);
        return caretOf.CaretBlock;
    }

    /// <summary>A journal's change of parts made again (an undo or redo into the history before the journal), the redo stack kept.</summary>
    private void ReplayPartsChangeLocked(DocxLiveBody live, DocxEditJournalPartsChange change)
    {
        var held = new List<(DocxPartKey Key, DocxLiveBody.HeldPart Part)>();
        Dictionary<DocxPartKey, DocxLiveBody.HeldPart> read = HeldOrReadAllLocked(change.Changes.Select(one => one.Key));
        foreach (DocxLiveBody.PartChange one in change.Changes)
        {
            DocxLiveBody.HeldPart part = read[one.Key];
            bool isRange = !one.Key.IsElement && one.Removed is not null && one.Inserted is not null;
            if (isRange ? part.Now is not { } text || one.Start < 0 || one.Start + one.Removed!.Length > text.Length || string.CompareOrdinal(text, one.Start, one.Removed, 0, one.Removed.Length) != 0
                        : part.Now != one.Removed)
                throw new InvalidDataException($"A journal's change of {one.Key.PartName} does not fit it.");
            held.Add((one.Key, part));
        }
        foreach ((DocxPartKey key, DocxLiveBody.HeldPart part) in held) live.Hold(key, part);
        live.PushParts(change.Changes, change.CaretBlock, continuesStep: false, keepRedo: true);
        PartsChangedLocked(change.Changes);
    }

    // ---- Saving ----

    /// <summary>
    /// The held parts and elements that are not as the file has them, into <paramref name="save"/>: a new part with its relationship and content type, one
    /// taken out without them, a changed one, and changed elements put into their part's own bytes. Refused when the file changed outside where they go.
    /// </summary>
    private void HeldPartsForSaveLocked(NotesSaveParts save, DocxLiveBody live)
    {
        foreach ((_, DocxPartRegistration registration) in live.Registrations()) save.ReservedIds.Add(registration.RelationshipId);
        foreach (IGrouping<string, KeyValuePair<DocxPartKey, DocxLiveBody.HeldPart>> held in live.Parts.ToArray().GroupBy(part => part.Key.PartName).OrderBy(part => part.Key, StringComparer.Ordinal))
        {
            string partName = held.Key;
            DocxLiveBody.HeldPart? whole = held.Where(part => !part.Key.IsElement).Select(part => part.Value).FirstOrDefault();
            List<KeyValuePair<DocxPartKey, DocxLiveBody.HeldPart>> elements = held.Where(part => part.Key.IsElement).ToList();
            if (whole is { Now: null })
            {
                if (whole.InFile is not null) RemovePart(save, partName, whole.Registration);
                continue;       // its elements go with it
            }
            if (whole is { InFile: null })
            {
                if (FileHasPart(partName)) throw ChangedOutside(partName);
                save.Added[partName] = PartOf(whole.Now!, elements.Where(element => element.Value.Now is not null).Select(element => ChangeOf(element.Key, element.Value, element.Value.Now)).ToList());
                if (whole.Registration is not { } registration) continue;
                if (registration.OwnsRelationship) AddMainRelationship(save, registration.RelationshipType, registration.Target, registration.RelationshipId);
                if (registration.ContentType.Length > 0) AddContentType(save, partName, registration.ContentType);
                continue;
            }
            if (whole is not null && whole.Now != whole.InFile)
            {
                if (!FileHasPart(partName) || TextOfPart(new MemoryStream(ReadPackagePart(partName), writable: false), partName) != whole.InFile) throw ChangedOutside(partName);
                save.Replaced[partName] = PartOf(whole.Now!, []);
                continue;
            }
            List<DocxPartElements.Change> changed = elements.Where(element => element.Value.Now != element.Value.InFile).Select(element => ChangeOf(element.Key, element.Value, element.Value.Now)).ToList();
            if (changed.Count == 0) continue;
            if (!FileHasPart(partName)) throw ChangedOutside(partName);
            save.Replaced[partName] = DocxPartElements.With(new MemoryStream(ReadPackagePart(partName), writable: false), changed);
        }

        static DocxEditRefusedException ChangedOutside(string partName) =>
            new($"The part {partName} changed outside: this version is not saved over it.", DocxEditRefusal.ChangedOutside);
        static MemoryStream PartOf(string text, List<DocxPartElements.Change> elements)
        {
            var part = new MemoryStream(StrictUtf8.GetBytes(text), writable: false);
            return elements.Count == 0 ? part : DocxPartElements.With(part, elements);
        }
    }

    /// <summary>A part left out of the save, its relationship from the main part and its content type with it.</summary>
    private void RemovePart(NotesSaveParts save, string partName, DocxPartRegistration? registration)
    {
        if (!FileHasPart(partName)) return;     // gone already
        save.Removed.Add(partName);
        if (registration is null) return;
        if (registration.OwnsRelationship)
        {
            string relationshipsPart = DocxPackagePartNames.RelationshipsPartName(_parts.PartNames.Document);
            (XDocument relationships, Encoding encoding, bool preamble) = ParsePart(PartForSave(save, relationshipsPart) ?? throw new DocxEditRefusedException("The document's relationships are gone."));
            relationships.Root!.Elements().Where(one => (string?)one.Attribute("Id") == registration.RelationshipId && (string?)one.Attribute("Target") == registration.Target).Remove();
            save.Replaced[relationshipsPart] = WritePart(relationships, encoding, preamble);
        }
        (XDocument types, Encoding typesEncoding, bool typesPreamble) = ParsePart(PartForSave(save, ContentTypesPartName) ?? ReadPackagePart(ContentTypesPartName));
        types.Root!.Elements().Where(type => IsContentTypeOf(type, partName)).Remove();
        save.Replaced[ContentTypesPartName] = WritePart(types, typesEncoding, typesPreamble);
    }

    // ---- For tests ----

    /// <summary>For tests: a step as a command makes it, logged as the changes it made. <paramref name="parts"/> fills the step's parts, adding new ones by its second argument.</summary>
    internal bool ApplyStepForTest(int caretBlock, IReadOnlyList<(int First, int Last, string Xml)> splices,
                                   Action<DocxStepParts, Func<string, string, string, string, (string PartName, string RelationshipId)>>? parts = null, bool continuesStep = false)
    {
        lock (_readLock)
        {
            DocxLiveBody live = LiveLocked() ?? throw new InvalidOperationException("No live body.");
            var step = new DocxStepParts();
            parts?.Invoke(step, (fileName, type, contentType, text) => AddPartLocked(step, fileName, type, contentType, text));
            _told = [];
            try
            {
                if (!StepLocked(live, caretBlock, splices, step, continuesStep)) return false;
                ToldByStepForTest = _told.ToArray();
            }
            finally { _told = null; }
            List<DocxLiveBody.AppliedChange> made = Enumerable.Reverse(live.NextUndoStep)
                .Select(change => new DocxLiveBody.AppliedChange(change.Start, change.Removed.Length, change.Inserted, change.CaretBlock, change.Id, change.Note, change.Styles, Parts: change.Parts)).ToList();
            JournalOrTakeBack(RecordsOf(made, DocxEditJournalStepKind.Made), TakeBackLastLocked);
            return true;
        }
    }

    /// <summary>For tests: what the last <see cref="ApplyStepForTest"/> told.</summary>
    internal DocxBlocksChange[] ToldByStepForTest = [];

    internal bool SetSettingOutsideUndoForTest(string name, string? xml) { lock (_readLock) return SetSettingOutsideUndoLocked(name, xml); }
    internal string? SettingForTest(string name) { lock (_readLock) return SettingLocked(name); }
    internal string? PartTextForTest(string partName) { lock (_readLock) return PartTextLocked(partName); }
    internal string? ElementForTest(string partName, string element, string attribute, string value) { lock (_readLock) return ElementLocked(partName, element, attribute, value); }
    internal string HistoryFingerprintForTest() { lock (_readLock) return _live?.HistoryFingerprint() ?? ""; }
}
