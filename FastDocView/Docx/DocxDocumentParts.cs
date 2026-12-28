using FastDocView.Html;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// The small parts of a .docx that are loaded whole (styles, theme, settings, numbering) — a few hundred KB at
/// most, unlike the body. Read through ZipArchive over any seekable stream, so it works the same
/// on a file-system host and in the browser.
/// </summary>
/// <summary>
/// A package some of whose relationships and parts are resolved when they are looked up instead of being listed at open
/// (Word 2003 XML: hyperlinks and pictures are found in the body as its blocks are read, not by a pass over the whole file).
/// The relationship parts list the rest as usual; these answer for the ids and part names they leave out.
/// </summary>
internal interface IDocxOnDemandRelationships
{
    /// <summary>The external target of a hyperlink relationship id, or null.</summary>
    string? HyperlinkTarget(string relationshipId);
    /// <summary>The package part name of a picture relationship id, or null.</summary>
    string? ImagePart(string relationshipId);
    /// <summary>The bytes of an on-demand part; null when <paramref name="partName"/> is not one (or its data is not found).</summary>
    byte[]? ReadOnDemandPart(string partName);
}

/// <summary>
/// A relationship map read from a .rels part, with the ids it does not list resolved on demand. Nothing is remembered: a
/// resolution is a pure function of the id (cheap: a base64 decode), and the map is read from several threads at once
/// (picture lookups run outside the document's read lock), so it never changes after it is made.
/// </summary>
internal sealed class DocxRelationshipMapWithFallback<TValue>(Dictionary<string, TValue> listed, DocxRelationshipMapWithFallback<TValue>.Resolver resolve)
    : IReadOnlyDictionary<string, TValue>
{
    public delegate bool Resolver(string relationshipId, out TValue value);

    public bool TryGetValue(string key, out TValue value) => listed.TryGetValue(key, out value!) || resolve(key, out value);

    public TValue this[string key] => TryGetValue(key, out TValue? value) ? value : throw new KeyNotFoundException(key);
    public bool ContainsKey(string key) => TryGetValue(key, out _);
    // enumeration covers what is listed: an on-demand id is known only when it is asked for
    public IEnumerable<string> Keys => listed.Keys;
    public IEnumerable<TValue> Values => listed.Values;
    public int Count => listed.Count;
    public IEnumerator<KeyValuePair<string, TValue>> GetEnumerator() => listed.GetEnumerator();
    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
}

public sealed class DocxDocumentParts
{
    public DocxStyleCascade Styles { get; }
    /// <summary>The main part's hyperlink relationships: r:id → target (external URLs as written). Small; read at open.</summary>
    public IReadOnlyDictionary<string, string> HyperlinkTargets { get; }
    /// <summary>footnotes.xml's and endnotes.xml's own hyperlink relationships (a note's r:id points there, not into document.xml.rels).</summary>
    public IReadOnlyDictionary<string, string> FootnoteHyperlinkTargets { get; }
    public IReadOnlyDictionary<string, string> EndnoteHyperlinkTargets { get; }

    /// <summary>
    /// The relationship maps of the main and note parts and the embedded fonts, read on first use (a rendered link, picture,
    /// drawing or font; a search reaching a drawing) instead of at open - the index pass reads none of them, and a
    /// search-only open of a file without drawings never does. Same values as at open: read in one pass under
    /// <see cref="ReadLock"/> (the document's read lock: the package stream is shared), and a file changed since the open
    /// is not read (<see cref="WordDocumentSourceChangedException"/>, the host reopens).
    /// </summary>
    private sealed class DeferredParts
    {
        public IReadOnlyDictionary<string, string> HyperlinkTargets = null!, FootnoteHyperlinkTargets = null!, EndnoteHyperlinkTargets = null!;
        public IReadOnlyDictionary<string, string> ImageParts = null!, FootnoteImageParts = null!, EndnoteImageParts = null!;
        public IReadOnlyDictionary<string, (string Type, string PartName)> RelatedParts = null!, FootnoteRelatedParts = null!, EndnoteRelatedParts = null!;
        public DocxEmbeddedFonts EmbeddedFonts = DocxEmbeddedFonts.None;
    }

    private volatile DeferredParts? _deferred;
    private readonly object _ownReadLock = new();

    /// <summary>The lock the package stream is read under (the document sets its read lock); the parts' own until then.</summary>
    internal object? ReadLock { get; set; }

    private DeferredParts Deferred
    {
        get
        {
            if (_deferred is { } loaded) return loaded;
            lock (ReadLock ?? _ownReadLock)
            {
                if (_deferred is { } raced) return raced;
                if (_package is WordDocumentFileStream file && file.HasSourceChanged) throw new WordDocumentSourceChangedException(file.WatchedPath);
                long position = _package.Position;
                try { return _deferred = LoadDeferred(); }
                finally
                {
                    _package.Position = position;
                    (_package as WordDocumentFileStream)?.Release();     // no handle kept (a read inside a window reopens it)
                }
            }
        }
    }

    /// <summary>Reads the deferred parts now - before a package stream that cannot be read again is disposed.</summary>
    internal void LoadDeferredNow() => _ = Deferred;

    /// <summary>A relationship map handed out at open whose content is read on first lookup.</summary>
    private sealed class DeferredMap<TValue>(Func<IReadOnlyDictionary<string, TValue>> load) : IReadOnlyDictionary<string, TValue>
    {
        public bool TryGetValue(string key, out TValue value) => load().TryGetValue(key, out value!);
        public TValue this[string key] => load()[key];
        public bool ContainsKey(string key) => load().ContainsKey(key);
        public IEnumerable<string> Keys => load().Keys;
        public IEnumerable<TValue> Values => load().Values;
        public int Count => load().Count;
        public IEnumerator<KeyValuePair<string, TValue>> GetEnumerator() => load().GetEnumerator();
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }

    /// <summary>
    /// One .rels part's three maps from one parse (it was parsed once per map; document.xml.rels a fourth time for the index
    /// pass's header / footer references): hyperlinks (r:id -> target as written), pictures and every internal relationship
    /// (r:id -> resolved part name). Each map keeps its own filter.
    /// </summary>
    private sealed class RelationshipSet
    {
        public readonly Dictionary<string, string> HyperlinkTargets = new(StringComparer.Ordinal);
        public readonly Dictionary<string, string> ImageParts = new(StringComparer.Ordinal);
        public readonly Dictionary<string, (string Type, string PartName)> RelatedParts = new(StringComparer.Ordinal);
        public static readonly RelationshipSet Empty = new();
    }

    private static RelationshipSet LoadRelationshipSet(ZipArchive zip, string? sourcePartName)
    {
        XElement? root = sourcePartName is null ? null : LoadPart(zip, DocxPackagePartNames.RelationshipsPartName(sourcePartName))?.Root;
        if (root is null) return new RelationshipSet();
        var set = new RelationshipSet();
        foreach (XElement relationship in root.Elements())
        {
            string? type = (string?)relationship.Attribute("Type"), id = (string?)relationship.Attribute("Id"), target = (string?)relationship.Attribute("Target");
            if (id is not null && target is not null && type is not null && type.EndsWith("/hyperlink", StringComparison.OrdinalIgnoreCase)) set.HyperlinkTargets[id] = target;
            if (id is null || string.IsNullOrEmpty(target) || type is null || (string?)relationship.Attribute("TargetMode") == "External") continue;
            string partName = DocxPackagePartNames.ResolveTarget(sourcePartName!, target!);
            if (type.EndsWith("/image", StringComparison.OrdinalIgnoreCase)) set.ImageParts[id] = partName;
            set.RelatedParts[id] = (type, partName);
        }
        return set;
    }

    private static Dictionary<string, string> LoadHyperlinkTargets(ZipArchive zip, string relationshipsPartName) => HyperlinkTargetsIn(LoadPart(zip, relationshipsPartName)?.Root);

    /// <summary>The external hyperlink targets a .rels' root holds.</summary>
    internal static Dictionary<string, string> HyperlinkTargetsIn(XElement? root)
    {
        var targets = new Dictionary<string, string>(StringComparer.Ordinal);
        if (root is null) return targets;
        foreach (XElement relationship in root.Elements())
        {
            string? type = (string?)relationship.Attribute("Type"), id = (string?)relationship.Attribute("Id"), target = (string?)relationship.Attribute("Target");
            if (id is not null && target is not null && type is not null && type.EndsWith("/hyperlink", StringComparison.OrdinalIgnoreCase)) targets[id] = target;
        }
        return targets;
    }

    /// <summary>The picture relationships of the main part and the note parts: r:id -> package part name (resolved). Small; read at open.</summary>
    public IReadOnlyDictionary<string, string> ImageParts { get; }
    public IReadOnlyDictionary<string, string> FootnoteImageParts { get; }
    public IReadOnlyDictionary<string, string> EndnoteImageParts { get; }

    /// <summary>Every internal relationship of the main part and the note parts: r:id -> (type, package part name). Small; read at open.
    /// The drawing parts a drawing names (chart, diagram data / drawing) are read from here on demand, when the block is rendered.</summary>
    public IReadOnlyDictionary<string, (string Type, string PartName)> RelatedParts { get; }
    public IReadOnlyDictionary<string, (string Type, string PartName)> FootnoteRelatedParts { get; }
    public IReadOnlyDictionary<string, (string Type, string PartName)> EndnoteRelatedParts { get; }

    /// <summary>The internal relationships of any part (its .rels), read now: r:id -> (type, resolved part name).</summary>
    public Dictionary<string, (string Type, string PartName)> ReadRelationshipsOf(string? sourcePartName)
    {
        ZipArchive zip = Zip;
        return LoadRelatedParts(zip, sourcePartName);
    }

    private static Dictionary<string, (string Type, string PartName)> LoadRelatedParts(ZipArchive zip, string? sourcePartName) =>
        RelatedPartsIn(sourcePartName is null ? null : LoadPart(zip, DocxPackagePartNames.RelationshipsPartName(sourcePartName))?.Root, sourcePartName);

    /// <summary>The internal relationships the root of <paramref name="sourcePartName"/>'s .rels holds.</summary>
    internal static Dictionary<string, (string Type, string PartName)> RelatedPartsIn(XElement? root, string? sourcePartName)
    {
        var parts = new Dictionary<string, (string, string)>(StringComparer.Ordinal);
        if (root is null) return parts;
        foreach (XElement relationship in root.Elements())
        {
            string? type = (string?)relationship.Attribute("Type"), id = (string?)relationship.Attribute("Id"), target = (string?)relationship.Attribute("Target");
            if (id is null || string.IsNullOrEmpty(target) || type is null || (string?)relationship.Attribute("TargetMode") == "External") continue;
            parts[id] = (type, DocxPackagePartNames.ResolveTarget(sourcePartName!, target!));
        }
        return parts;
    }

    /// <summary>A package part parsed (a chart or diagram part a drawing names), read on demand; null when absent.</summary>
    public XDocument? ReadPartXml(string partName)
    {
        ZipArchive zip = Zip;
        return LoadPart(zip, partName);
    }

    /// <summary>Whether the package has a part of this name (zip entry names matched case-insensitively, as the package writer does).</summary>
    public bool HasPart(string partName) => Zip.Entries.Any(entry => string.Equals(entry.FullName, partName, StringComparison.OrdinalIgnoreCase));

    /// <summary>A picture part's bytes, read on demand when the host asks for that picture (never kept); null when absent.</summary>
    public byte[]? ReadPartBytes(string partName)
    {
        if (_package is IDocxOnDemandRelationships onDemand && onDemand.ReadOnDemandPart(partName) is { } bytesOnDemand) return bytesOnDemand;
        ZipArchive zip = Zip;
        ZipArchiveEntry? entry = zip.GetEntry(partName);
        if (entry is null) return null;
        using Stream data = entry.Open();
        var bytes = new MemoryStream(entry.Length is > 0 and < int.MaxValue ? (int)entry.Length : 0);
        data.CopyTo(bytes);
        return bytes.ToArray();
    }

    /// <summary>The fonts embedded in the package (fontTable.xml's w:embed* parts): names and part names, read at open.</summary>
    public DocxEmbeddedFonts EmbeddedFonts => Deferred.EmbeddedFonts;

    /// <summary>settings.xml w:compat options the renderer follows.</summary>
    public DocxCompatibilitySettings Compatibility { get; }
    /// <summary>theme1.xml fonts and colors with settings.xml's clrSchemeMapping / themeFontLang; always present (empty without a theme part).</summary>
    public DocxTheme Theme { get; }
    /// <summary>Where the main document, notes, styles… live — from the package relationships.</summary>
    public DocxPackagePartNames PartNames { get; }

    /// <summary>
    /// numbering.xml is read on first use (the first list paragraph counted), and then only the lists asked for are
    /// parsed (<see cref="DocxNumberingDefinitions"/>'s lazy source) — a big document's part is a megabyte for hundreds
    /// of lists, of which a window uses a few; parsing it whole cost the first window ~75 ms.
    /// </summary>
    public DocxNumberingDefinitions Numbering => _numbering ??= LoadNumbering();

    private readonly Stream _package;
    private volatile ZipArchive? _zip;
    /// <summary>
    /// The package's zip, its central directory read once for the document: every part read (styles, numbering, relationships,
    /// charts, pictures) looks entries up in it instead of re-reading the directory. Holds no handle (the stream is left open
    /// and a save is still detected by it); a race builds two, both correct. The directory is read before the archive is shared,
    /// so later lookups only read it.
    /// </summary>
    private ZipArchive Zip => _zip ??= ReadDirectory(new ZipArchive(_package, ZipArchiveMode.Read, leaveOpen: true));

    private static ZipArchive ReadDirectory(ZipArchive zip)
    {
        _ = zip.Entries.Count;
        return zip;
    }
    private DocxNumberingDefinitions? _numbering;

    public DocxDocumentParts(Stream package)
    {
        _package = package;
        PartNames = DocxPackagePartNames.Resolve(package);
        ZipArchive zip = Zip;
        XDocument? settings = LoadPart(zip, PartNames.Settings);          // parsed once: theme mapping, compatibility (note numbering is per section: Word ignores settings.xml footnotePr / endnotePr)
        Theme = new DocxTheme(LoadPart(zip, PartNames.Theme), settings);
        Compatibility = new DocxCompatibilitySettings(settings);
        Styles = StylesPartSlices(zip, PartNames.Styles) is { } slices
            ? new DocxStyleCascade(slices, Theme) { Compatibility = Compatibility }
            : new DocxStyleCascade(LoadStyles(zip, PartNames.Styles), Theme) { Compatibility = Compatibility };
        HyperlinkTargets = new DeferredMap<string>(() => Deferred.HyperlinkTargets);
        FootnoteHyperlinkTargets = new DeferredMap<string>(() => Deferred.FootnoteHyperlinkTargets);
        EndnoteHyperlinkTargets = new DeferredMap<string>(() => Deferred.EndnoteHyperlinkTargets);
        ImageParts = new DeferredMap<string>(() => Deferred.ImageParts);
        FootnoteImageParts = new DeferredMap<string>(() => Deferred.FootnoteImageParts);
        EndnoteImageParts = new DeferredMap<string>(() => Deferred.EndnoteImageParts);
        RelatedParts = new DeferredMap<(string Type, string PartName)>(() => Deferred.RelatedParts);
        FootnoteRelatedParts = new DeferredMap<(string Type, string PartName)>(() => Deferred.FootnoteRelatedParts);
        EndnoteRelatedParts = new DeferredMap<(string Type, string PartName)>(() => Deferred.EndnoteRelatedParts);
    }

    private DeferredParts LoadDeferred()
    {
        ZipArchive zip = Zip;
        RelationshipSet document = DocumentRelationships(zip);
        RelationshipSet footnoteSet = PartNames.Footnotes is { } footnotes ? LoadRelationshipSet(zip, footnotes) : RelationshipSet.Empty;
        RelationshipSet endnoteSet = PartNames.Endnotes is { } endnotes ? LoadRelationshipSet(zip, endnotes) : RelationshipSet.Empty;
        IReadOnlyDictionary<string, string> hyperlinkTargets = document.HyperlinkTargets;
        IReadOnlyDictionary<string, string> footnoteHyperlinkTargets = footnoteSet.HyperlinkTargets;
        IReadOnlyDictionary<string, string> endnoteHyperlinkTargets = endnoteSet.HyperlinkTargets;
        IReadOnlyDictionary<string, string> imageParts = document.ImageParts;
        IReadOnlyDictionary<string, string> footnoteImageParts = footnoteSet.ImageParts;
        IReadOnlyDictionary<string, string> endnoteImageParts = endnoteSet.ImageParts;
        IReadOnlyDictionary<string, (string Type, string PartName)> relatedParts = document.RelatedParts;
        IReadOnlyDictionary<string, (string Type, string PartName)> footnoteRelatedParts = footnoteSet.RelatedParts;
        IReadOnlyDictionary<string, (string Type, string PartName)> endnoteRelatedParts = endnoteSet.RelatedParts;
        DocxEmbeddedFonts embeddedFonts = relatedParts.Values.FirstOrDefault(p => p.Type.EndsWith("/fontTable", StringComparison.OrdinalIgnoreCase)).PartName is { } fontTable
            ? DocxEmbeddedFonts.Read(LoadPart(zip, fontTable), LoadRelatedParts(zip, fontTable).Where(r => r.Value.Type.EndsWith("/font", StringComparison.OrdinalIgnoreCase)).ToDictionary(r => r.Key, r => r.Value.PartName))
            : DocxEmbeddedFonts.None;
        if (_package is IDocxOnDemandRelationships onDemand)
        {
            // the ids the relationship parts leave out (Word 2003 XML body hyperlinks and pictures) resolve when looked up
            bool Link(string id, out string target) => (target = onDemand.HyperlinkTarget(id)!) is not null;
            bool Image(string id, out string part) => (part = onDemand.ImagePart(id)!) is not null;
            bool ImageRelated(string id, out (string Type, string PartName) related)
            {
                related = onDemand.ImagePart(id) is { } part ? ("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", part) : default;
                return related.PartName is not null;
            }
            IReadOnlyDictionary<string, string> Links(IReadOnlyDictionary<string, string> listed)
                => new DocxRelationshipMapWithFallback<string>((Dictionary<string, string>)listed, Link);
            IReadOnlyDictionary<string, string> Images(IReadOnlyDictionary<string, string> listed)
                => new DocxRelationshipMapWithFallback<string>((Dictionary<string, string>)listed, Image);
            IReadOnlyDictionary<string, (string Type, string PartName)> Related(IReadOnlyDictionary<string, (string Type, string PartName)> listed)
                => new DocxRelationshipMapWithFallback<(string Type, string PartName)>((Dictionary<string, (string Type, string PartName)>)listed, ImageRelated);
            hyperlinkTargets = Links(hyperlinkTargets); footnoteHyperlinkTargets = Links(footnoteHyperlinkTargets); endnoteHyperlinkTargets = Links(endnoteHyperlinkTargets);
            imageParts = Images(imageParts); footnoteImageParts = Images(footnoteImageParts); endnoteImageParts = Images(endnoteImageParts);
            relatedParts = Related(relatedParts); footnoteRelatedParts = Related(footnoteRelatedParts); endnoteRelatedParts = Related(endnoteRelatedParts);
        }
        return new DeferredParts
        {
            HyperlinkTargets = hyperlinkTargets, FootnoteHyperlinkTargets = footnoteHyperlinkTargets, EndnoteHyperlinkTargets = endnoteHyperlinkTargets,
            ImageParts = imageParts, FootnoteImageParts = footnoteImageParts, EndnoteImageParts = endnoteImageParts,
            RelatedParts = relatedParts, FootnoteRelatedParts = footnoteRelatedParts, EndnoteRelatedParts = endnoteRelatedParts,
            EmbeddedFonts = embeddedFonts,
        };
    }

    private DocxNumberingDefinitions LoadNumbering()
    {
        ZipArchive zip = Zip;
        ZipArchiveEntry? entry = PartNames.Numbering is null ? null : zip.GetEntry(PartNames.Numbering);
        byte[]? bytes = null;
        if (entry is not null)
        {
            using Stream stream = entry.Open();
            var buffer = new MemoryStream(entry.Length > 0 && entry.Length < int.MaxValue ? (int)entry.Length : 0);
            stream.CopyTo(buffer);
            bytes = buffer.ToArray();
        }
        return new DocxNumberingDefinitions(bytes, styleId => Styles.NumberingOf(styleId).numId);
    }

    /// <summary>The list numbering of one pass: it counts the list paragraphs, makes their labels, and exports its counter state (stored per checkpoint by the compact index).</summary>
    public DocxListLabeller CreateListLabeller() => new(Numbering, Styles, PartNames.Numbering, IsShowableNumberingPicture);

    private Dictionary<string, (string Type, string PartName)>? _numberingRelationships;
    private volatile RelationshipSet? _documentRelationships;

    /// <summary>document.xml.rels parsed once, for the index pass (headers / footers) and the deferred maps alike (never changed after).</summary>
    private RelationshipSet DocumentRelationships(ZipArchive zip) => _documentRelationships ??= LoadRelationshipSet(zip, PartNames.Document);

    /// <summary>
    /// The package part a w:headerReference / w:footerReference r:id names (the index pass's hook), or null. document.xml.rels
    /// alone is read, on the first reference (a few KB; the other relationship maps stay deferred). By id alone, as LibreOffice
    /// resolves a header stream (writerfilter ooxml OOXMLDocumentImpl.cxx:440-484 getSubStream(rId)).
    /// </summary>
    public string? HeaderFooterPartOf(string relationshipId)
    {
        RelationshipSet? relationships = _documentRelationships;
        if (relationships is null)
        {
            ZipArchive zip = Zip;
            relationships = DocumentRelationships(zip);
        }
        return relationships.RelatedParts.TryGetValue(relationshipId, out var target) ? target.PartName : null;
    }

    /// <summary>The external hyperlink targets of any part's relationships (a header's links), read now.</summary>
    public Dictionary<string, string> ReadHyperlinkTargetsOf(string sourcePartName)
    {
        ZipArchive zip = Zip;
        return LoadHyperlinkTargets(zip, DocxPackagePartNames.RelationshipsPartName(sourcePartName));
    }

    /// <summary>A numbering.xml r:id that names an image a browser shows (the same test DocxWindowedDocument.PartPictureId makes).</summary>
    private bool IsShowableNumberingPicture(string relationshipId)
    {
        Dictionary<string, (string Type, string PartName)> relationships = _numberingRelationships ??= ReadRelationshipsOf(PartNames.Numbering);
        return relationships.TryGetValue(relationshipId, out var target) && target.Type.EndsWith("/image", StringComparison.OrdinalIgnoreCase)
               && WordPictureHtml.ContentTypeOf(target.PartName) is not null;
    }

    /// <summary>
    /// Counts list paragraphs along one pass over the body (<see cref="Count"/> is the scanner's hook; <see cref="LabelOf"/>
    /// makes a label from the counters it gave, when one is asked for). A later pass counts on from a checkpoint instead of block 0 (<see cref="StartAt"/>).
    /// </summary>
    public sealed class DocxListLabeller
    {
        private readonly DocxNumberingDefinitions _numbering;
        private readonly DocxStyleCascade _styles;
        // made on the first list paragraph: a document without numbering may get a list while it is edited (a pasted list)
        private DocxListCounter? _counter;
        // keyed by the definition object (one per level, never rebuilt): a record's value hash would hash its strings per paragraph
        private readonly Dictionary<DocxNumberingDefinitions.LevelDefinition, string> _levelCss = new(LevelDefinitionReference.Instance);
        private readonly Dictionary<DocxNumberingDefinitions.LevelDefinition, string> _levelParagraphXml = new(LevelDefinitionReference.Instance);   // serialising the level pPr per paragraph cost more than the scan

        private sealed class LevelDefinitionReference : IEqualityComparer<DocxNumberingDefinitions.LevelDefinition>
        {
            public static readonly LevelDefinitionReference Instance = new();
            public bool Equals(DocxNumberingDefinitions.LevelDefinition? x, DocxNumberingDefinitions.LevelDefinition? y) => ReferenceEquals(x, y);
            public int GetHashCode(DocxNumberingDefinitions.LevelDefinition definition) => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(definition);
        }

        private readonly string? _numberingPartName;

        private readonly Func<string, bool>? _isShowablePicture;

        internal DocxListLabeller(DocxNumberingDefinitions numbering, DocxStyleCascade styles, string? numberingPartName = null, Func<string, bool>? isShowablePicture = null)
        {
            _numberingPartName = numberingPartName;
            _isShowablePicture = isShowablePicture;
            _numbering = numbering;
            _styles = styles;
        }

        private DocxListCounter? Counter => _counter ??= _numbering.IsEmpty ? null : new DocxListCounter(_numbering, _start);
        private IDocxListStart? _start;

        /// <summary>Counts on from <paramref name="start"/>, before the first paragraph is counted.</summary>
        internal void StartAt(IDocxListStart start)
        {
            if (_counter is not null) throw new InvalidOperationException("Paragraphs were counted already.");
            _start = start;
        }

        /// <summary>Counts a run of paragraphs that are not met one by one: what they do to their lists is known.</summary>
        internal void Pass(byte[] run)
        {
            if (run.Length > 0) Counter?.Pass(run);
        }

        /// <summary>Makes the functions of a run of paragraphs this labeller's document counts.</summary>
        internal DocxListRun.Builder NewRun() => new(_numbering);

        internal int? ListOf(int numId) => _numbering.AbstractIdOf(numId);

        /// <summary>The deeper levels (a bit each) an item restarts (<see cref="DocxListCounter.Restarts"/>).</summary>
        internal int LevelsRestartedBy(int numId, int level)
        {
            if (_numbering.AbstractIdOf(numId) is not { } listId) return 0;
            level = DocxListCounter.LevelInRange(level);
            DocxNumberingDefinitions.LevelDefinition?[] levels = _numbering.LevelsOf(numId, listId);
            int restarted = 0;
            for (int deeper = level + 1; deeper < DocxListCounter.MaxLevels; deeper++)
                if (DocxListCounter.Restarts(levels[deeper], level)) restarted |= 1 << deeper;
            return restarted;
        }

        /// <summary>The next label of the paragraph's list (its style and direct numPr, numId -1 when absent), or null when it is not a list item.</summary>
        public DocxListLabel? Resolve(string? styleId, int numId, int level)
            => Count(styleId, ref numId, ref level) is { } counters ? LabelOf(numId, level, counters) : null;

        /// <summary>
        /// Counts a paragraph without making its label: its list's counters (null: not a list item; the array changes with the next
        /// call), and the list and level its style gave when it names none itself.
        /// </summary>
        public int[]? Count(string? styleId, ref int numId, ref int level)
        {
            if (Counter is not { } counter) return null;
            if (numId < 0 && styleId is not null)
                (numId, level) = _styles.NumberingOf(styleId);
            return counter.Count(numId, level);
        }

        /// <summary>The label of a list paragraph <see cref="Count"/> counted, from the counters it returned then.</summary>
        public DocxListLabel LabelOf(int numId, int level, int[] counters)
        {
            (string label, DocxNumberingDefinitions.LevelDefinition? definition) next = Counter!.LabelOf(numId, level, counters);
            DocxNumberingDefinitions.LevelDefinition? definition = next.definition;
            string label = next.label, counted = next.label;
            bool isBulletMapped = false;
            // w:lvlPicBulletId (17.9.10): the picture of a numPicBullet, read through the numbering part's relationships (the "x:"
            // picture id); a missing picture or one a browser cannot show keeps the level's text bullet (resolved below)
            if (definition is { PictureBulletId: { } pictureBulletId } && _numberingPartName is not null
                && _numbering.PictureBulletOf(pictureBulletId) is { } picture && _isShowablePicture?.Invoke(picture.RelationshipId) == true)
                label = WordListLabelHtml.PictureLabel("x:" + _numberingPartName + "#" + picture.RelationshipId,
                                                       picture.WidthPt > 0 ? picture.WidthPt : 1, picture.HeightPt > 0 ? picture.HeightPt : 1);
            else if (definition is { Format: "bullet" } && label.Length > 0)        // no w:lvlText: no bullet (DocxNumberingDefinitions.ReadLevel)
            {
                (label, bool keepsFont) = WordSymbolFontBullet.Resolve(label, DocxNumberingDefinitions.FontOf(definition.RunProperties));
                isBulletMapped = !keepsFont;
            }
            string css = "";
            if (definition is not null && !_levelCss.TryGetValue(definition, out css!))
                _levelCss[definition] = css = _styles.LevelRunCss(definition.RunProperties, isBulletMapped);
            string paragraphXml = "";
            if (definition is not null && !_levelParagraphXml.TryGetValue(definition, out paragraphXml!))
                _levelParagraphXml[definition] = paragraphXml = definition.ParagraphProperties?.ToString(SaveOptions.DisableFormatting) ?? "";
            return new DocxListLabel(label, DocxListLabel.SuffixOf(definition?.Suffix), css, paragraphXml, DocxListLabel.AlignmentOf(definition?.Justification),
                                     Counter!.ContextStringOf(numId, level, counted, counters), definition?.Legacy)
            {
                ListId = _numbering.AbstractIdOf(numId),
                CountedLevels = DocxListLabel.CountedLevelsOf(definition?.Text),
                IsOnBaseline = definition?.RunProperties?.Elements().FirstOrDefault(e => e.Name.LocalName == "vertAlign")?.Attributes().FirstOrDefault(a => a.Name.LocalName == "val")?.Value == "baseline",
            };
        }
    }

    /// <summary>styles.xml cut into its styles without parsing it (<see cref="DocxStylesPartSlices"/>); null when absent or not cuttable (parsed whole then).</summary>
    private static DocxStylesPartSlices? StylesPartSlices(ZipArchive zip, string? name)
    {
        ZipArchiveEntry? entry = name is null ? null : zip.GetEntry(name);
        if (entry is null) return null;
        using Stream stream = entry.Open();
        var bytes = new MemoryStream(entry.Length is > 0 and < int.MaxValue ? (int)entry.Length : 0);
        stream.CopyTo(bytes);
        return DocxStylesPartSlices.TryCut(bytes.ToArray());
    }

    /// <summary>
    /// styles.xml through a forward-only reader keeping only w:docDefaults and the w:style elements:
    /// w:latentStyles (often most of the part — hundreds of built-in style switches) is skipped
    /// without building nodes. Same XDocument shape for DocxStyleCascade, a fraction of the cost.
    /// </summary>
    private static XDocument? LoadStyles(ZipArchive zip, string? name)
    {
        try { return ReadStyles(zip, name); }
        catch (XmlException)
        {
            // malformed: what precedes the first error, the same elements the streaming path keeps
            XDocument? whole = WordDocumentXml.LoadPartKeepingContentBeforeFirstError(() => zip.GetEntry(name!)!.Open());
            if (whole?.Root is not { } root || root.Name != DocxStyleCascade.W + "styles") return null;
            root.DescendantNodes().OfType<XComment>().Remove();   // the streaming path ignores comments
            return new XDocument(new XElement(root.Name, root.Elements().Where(element => element.Name == DocxStyleCascade.W + "docDefaults" || element.Name == DocxStyleCascade.W + "style")));
        }
    }

    private static XDocument? ReadStyles(ZipArchive zip, string? name)
    {
        ZipArchiveEntry? entry = name is null ? null : zip.GetEntry(name);
        if (entry is null) return null;
        using Stream stream = entry.Open();
        using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true, DtdProcessing = DtdProcessing.Ignore });
        if (!reader.ReadToFollowing("styles", DocxStyleCascade.W.NamespaceName)) return null;
        var root = new XElement(DocxStyleCascade.W + "styles");
        if (reader.IsEmptyElement) return new XDocument(root);
        reader.Read();
        while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == 0))
        {
            if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1
                && reader.NamespaceURI == DocxStyleCascade.W.NamespaceName && reader.LocalName is "docDefaults" or "style")
                root.Add(XNode.ReadFrom(reader));                 // advances past the element
            else if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1) reader.Skip();   // latentStyles and anything else
            else reader.Read();
        }
        return new XDocument(root);
    }

    private static XDocument? LoadPart(ZipArchive zip, string? name)
    {
        ZipArchiveEntry? entry = name is null ? null : zip.GetEntry(name);
        if (entry is null) return null;
        return WordDocumentXml.LoadPartKeepingContentBeforeFirstError(entry.Open);
    }
}
