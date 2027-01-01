using System.Xml.Linq;
using FastDocView.Html;

namespace FastDocView.Odt;

/// <summary>
/// An OpenDocument text (.odt / .ott package, or flat .fodt) opened for windowed rendering, behind
/// the same <see cref="IWordWindowedDocument"/> contract as .docx and .doc.
///   • package, in-memory mode (small): one pass inflates content.xml and keeps it for the session;
///   • package, sidecar mode: content.xml checkpoints + the index are saved; reopen reads no body;
///   • flat: the file is the random-access view; the index (sidecar when big) only saves the pass.
/// A sidecar first open with <see cref="WordIndexPolicy.IndexesOnDemand"/> returns after the first
/// <see cref="OnDemandFirstBlockCount"/> blocks and extends the index as blocks are asked for
/// (<see cref="OdtIncrementalIndexBuilder"/>); the finished index is saved when the scan completes.
/// </summary>
public sealed class OdtWindowedDocument : IWordWindowedDocument, IWordDocumentSearchScan, IWordDocumentRendersNoteKeys, IWordDocumentNoteTextScan, IOdtFieldLookups, IWordDocumentWithPageAnchors, IWordDocumentWithHeadersFooters, IWordDocumentWithPageSides, IWordDocumentWithParagraphSpacing
{
    public const int OnDemandFirstBlockCount = 100;

    private OdtRandomAccessIndex? _index;                // null while an on-demand open is still scanning
    private OdtIncrementalIndexBuilder? _builder;
    private IOdtBlockTable _blocks;
    private readonly string? _sidecarPathToSave;
    private readonly OdtBlockXmlReader _reader;
    private readonly OdtStyleCascade _styles;
    private readonly OdtBlockHtmlRenderer _renderer;
    private WordDocumentBlockRenderGuard? _blockRenderGuardField;
    private WordDocumentBlockRenderGuard _blockRenderGuard => _blockRenderGuardField ??= new WordDocumentBlockRenderGuard(FilePath);
    private readonly object _readLock = new();
    private int _footnoteCount, _endnoteCount, _noteReferencesCounted;
    private WordDocumentFileStream? _releasableFile;   // set by Open(path): released after every window
    private bool _isReadingFromFile;                    // false when content.xml was inflated in memory (small package)
    // The document information fields show (meta.xml / office:meta) and the tab-stop setting (settings.xml): read on first
    // use (a render, a search, ReadProperties), not at open - a search-only pass over a folder rarely needs either. Same
    // values as an eager read: a file that changed since the open is not read (the host reopens).
    private OdtDocumentSettings _documentSettings;
    // The header / footer stories (office:master-styles), read when the paged view first asks for one (never at open)
    private readonly OdtStorySource _storySource;
    private OdtDocumentMeta _meta => DocumentSettingsLocked().Meta;
    private OdtConnectedShapesState _connectedShapes;

    public string FilePath { get; }

    /// <summary>The blocks known so far while an on-demand index is scanning (only grows), exact once complete.</summary>
    public int BlockCount => KnownBlockCount;

    public int ScanAhead(int blocks)
    {
        lock (_readLock)
        {
            if (_builder is not { } builder) return _index!.BlockCount + UnreadableRestBlocks;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                builder.AdvanceUntilKnown((int)Math.Min(int.MaxValue, (long)builder.KnownBlockCount + Math.Max(1, blocks)));
                if (builder.IsEveryBlockKnown) CompleteIndexLocked();
                else CountNewNoteReferences();
                return _builder?.KnownBlockCount ?? _index!.BlockCount + UnreadableRestBlocks;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    public bool IsIndexComplete => _index is not null;

    public int KnownBlockCount
    {
        get { lock (_readLock) return _builder?.KnownBlockCount ?? _index!.BlockCount + UnreadableRestBlocks; }
    }

    /// <summary>1 when the body broke off (<see cref="OdtRandomAccessIndex.HasUnreadableRest"/>): one more block, the "could not be read" placeholder, follows the last one.</summary>
    private int UnreadableRestBlocks => _index is { HasUnreadableRest: true } ? 1 : 0;

    /// <summary>Mirrored margins (<see cref="OdtRandomAccessIndex.HasMirrorMargins"/>); false until the index is complete.</summary>
    public bool HasMirrorMargins => _index?.HasMirrorMargins ?? false;

    public bool HasSourceChanged => _releasableFile?.HasSourceChanged ?? false;
    public bool IsRightToLeft { get; }
    public string Stylesheet => _stylesheet ??= WordDocumentHtmlStylesheet.Build(_styles.DefaultParagraph.Formatting.RunFormatting, IsRightToLeft);
    private string? _stylesheet;
    public WordIndexDecision Decision { get; }

    /// <summary>The finished index. Throws while an on-demand open is still scanning (see <see cref="CompleteIndex"/>).</summary>
    public OdtRandomAccessIndex Index
    {
        get
        {
            OdtRandomAccessIndex index = _index ?? throw new InvalidOperationException("The index is still being built on demand; call CompleteIndex() first.");
            lock (_readLock)                                    // a saved index holds the connected shapes
            {
                try { EnsureConnectedShapes(); }
                finally { _releasableFile?.Release(); }
            }
            return index;
        }
    }

    /// <summary>Uncompressed body size: content.xml (package) or the whole file (flat).</summary>
    public static long TextBytes(Stream file, bool isFlat) => isFlat ? file.Length : OdtPackage.LocateContentEntry(file).UncompressedSize;

    public static WordIndexDecision Decide(string filePath, WordIndexPolicy policy, bool isFlat)
    {
        using FileStream file = OpenRead(filePath);
        bool hasCachedIndex = OdtRandomAccessIndex.TryLoad(policy.IndexPathFor(filePath), filePath) is not null;
        return policy.Decide(filePath, TextBytes(file, isFlat), hasCachedIndex);
    }

    public static OdtWindowedDocument Open(string filePath, bool isFlat, WordIndexPolicy? policy = null,
                                           IProgress<WordDocumentIndexProgress>? progress = null, CancellationToken cancellation = default)
    {
        policy ??= WordIndexPolicy.Default;
        var info = new FileInfo(filePath);
        string indexPath = policy.IndexPathFor(filePath);
        OdtRandomAccessIndex? cached = OdtRandomAccessIndex.TryLoad(indexPath, filePath);
        var file = new WordDocumentFileStream(filePath);
        try
        {
            WordIndexDecision decision = policy.Decide(filePath, TextBytes(file, isFlat), cached is not null);
            bool isOnDemand = decision.Mode == WordIndexMode.Sidecar && cached is null && policy.IndexesOnDemand;
            OdtWindowedDocument document = isOnDemand
                ? OpenOnDemand(file, filePath, isFlat, decision, info.Length, info.LastWriteTimeUtc.Ticks, progress, indexPath)
                : OpenFromStream(file, filePath, isFlat, decision, cached, info.Length, info.LastWriteTimeUtc.Ticks, progress, cancellation);
            if (!isOnDemand && decision.Mode == WordIndexMode.Sidecar && cached is null)
            {
                try { document.Index.Save(indexPath); }
                catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }   // the sidecar is a cache; the open document stands
            }
            document._releasableFile = file;
            document._isReadingFromFile = isFlat || decision.Mode == WordIndexMode.Sidecar
                                          || (cached is not null && cached.MatchesSource(info.Length, info.LastWriteTimeUtc.Ticks));
            file.Release();                                   // no handle on the file between windows (Word / LibreOffice must be able to save it)
            return document;
        }
        catch
        {
            file.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Host-agnostic entry. <paramref name="file"/> must be seekable; the document takes ownership: it
    /// stays open for the document's lifetime and is disposed with it, except in package in-memory
    /// mode, where it is read and disposed during this call.
    /// </summary>
    public static OdtWindowedDocument OpenFromStream(Stream file, string displayPath, bool isFlat, WordIndexDecision decision,
                                                     OdtRandomAccessIndex? cachedIndex, long sourceLength, long sourceLastWriteTicksUtc,
                                                     IProgress<WordDocumentIndexProgress>? progress = null, CancellationToken cancellation = default)
    {
        if (!isFlat) OdtPackage.ThrowWhenEncrypted(file);
        if (cachedIndex is not null && cachedIndex.MatchesSource(sourceLength, sourceLastWriteTicksUtc) && cachedIndex.IsFlat == isFlat)
            return OverIndex(displayPath, file, cachedIndex, decision);

        // the index pass needs every style (list styles for the labels); the session keeps only what rendering needs
        OdtStyleCascade indexingStyles = IndexingStyles(file, isFlat);

        if (isFlat)
            return OverIndex(displayPath, file, OdtRandomAccessIndexBuilder.BuildFromFlat(file, indexingStyles, sourceLength, sourceLastWriteTicksUtc, progress, cancellation), decision,
                             OdtStyleCascade.ForRendering(indexingStyles));

        if (decision.Mode == WordIndexMode.InMemory)
        {
            var content = new MemoryStream();
            OdtRandomAccessIndex index = OdtRandomAccessIndexBuilder.BuildFromPackage(file, indexingStyles, sourceLength, sourceLastWriteTicksUtc, progress, long.MaxValue, content, cancellation);
            // a file stream reopens the file on a later read; any other stream is read now, before it is disposed
            OdtDocumentSettings settings = file is WordDocumentFileStream ? OdtDocumentSettings.Later(file, isFlat: false) : OdtDocumentSettings.Now(file, isFlat: false);
            OdtStorySource stories = file is WordDocumentFileStream ? OdtStorySource.Later(file, isFlat: false) : OdtStorySource.Now(file, isFlat: false);
            file.Dispose();
            return new OdtWindowedDocument(displayPath, index, null, OdtBlockXmlReader.OverBytes(content.ToArray(), index),
                                           OdtStyleCascade.ForRendering(indexingStyles), decision, sidecarPathToSave: null, settings, stories);
        }

        OdtRandomAccessIndex built = OdtRandomAccessIndexBuilder.BuildFromPackage(file, indexingStyles, sourceLength, sourceLastWriteTicksUtc, progress,
                                                                                OdtRandomAccessIndexBuilder.DefaultCheckpointSpanBytes, null, cancellation);
        return OverIndex(displayPath, file, built, decision, OdtStyleCascade.ForRendering(indexingStyles));
    }

    private static OdtStyleCascade IndexingStyles(Stream file, bool isFlat)
    {
        var styles = new OdtStyleCascade();
        if (isFlat) styles.PageSetup = OdtPackage.ReadPageSetup(file, isFlat: true);
        else OdtPackage.ReadStyles(file, styles);          // one pass: named styles, list styles, page setup
        return styles;
    }

    /// <param name="styles">The rendering cascade; null = from the index's saved sections (a reopen never touches styles.xml).</param>
    private static OdtWindowedDocument OverIndex(string displayPath, Stream file, OdtRandomAccessIndex index, WordIndexDecision decision,
                                                 OdtStyleCascade? styles = null)
        => new(displayPath, index, null, index.IsFlat ? OdtBlockXmlReader.OverFlatFile(file, index) : OdtBlockXmlReader.OverPackage(file, index),
               styles ?? RenderingStyles(index.RootOpenTag, index.StyleSections), decision, sidecarPathToSave: null, OdtDocumentSettings.Later(file, index.IsFlat),
               OdtStorySource.Later(file, index.IsFlat));

    /// <summary>
    /// Returns once the first blocks are known; the rest of the index is scanned as blocks are asked
    /// for. The style sections the renderer needs (font faces, automatic styles) precede office:body,
    /// so they are complete by the time the first block is.
    /// </summary>
    private static OdtWindowedDocument OpenOnDemand(Stream file, string displayPath, bool isFlat, WordIndexDecision decision, long sourceLength,
                                                    long sourceLastWriteTicksUtc, IProgress<WordDocumentIndexProgress>? progress, string sidecarPathToSave)
    {
        if (!isFlat) OdtPackage.ThrowWhenEncrypted(file);
        OdtStyleCascade indexingStyles;
        using (WordDocumentRereads.Structure()) indexingStyles = IndexingStyles(file, isFlat);     // styles, not text (IndexWithText counts it apart)
        var builder = new OdtIncrementalIndexBuilder(file, isFlat, indexingStyles, sourceLength, sourceLastWriteTicksUtc, progress);
        builder.AdvanceUntilKnown(OnDemandFirstBlockCount);
        if (builder.KnownBlockCount == 0)
        {
            // an empty or malformed body: the one-go rules decide (keep the complete blocks, or throw)
            OdtWindowedDocument whole = OverIndex(displayPath, file, builder.Complete(), decision);
            try { whole.Index.Save(sidecarPathToSave); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }
            return whole;
        }
        var document = new OdtWindowedDocument(displayPath, null, builder, OdtBlockXmlReader.OverIncrementalBuild(file, builder),
                                               builder.StylesForRendering(), decision, sidecarPathToSave, OdtDocumentSettings.Later(file, isFlat),
                                               OdtStorySource.Later(file, isFlat));
        document._isBuiltThisOpen = true;
        if (builder.IsEveryBlockKnown) document.CompleteIndexLocked();   // a short body: done already
        return document;
    }

    /// <summary>The cascade from captured style sections (no list styles) — a reopen never touches styles.xml.</summary>
    private static OdtStyleCascade RenderingStyles(string rootOpenTag, string[] styleSections)
    {
        var styles = new OdtStyleCascade();
        foreach (string section in styleSections) styles.AddSection(OdtBodyBlockScanner.ParseSection(rootOpenTag, section));
        return styles;
    }

    private OdtWindowedDocument(string filePath, OdtRandomAccessIndex? index, OdtIncrementalIndexBuilder? builder, OdtBlockXmlReader reader,
                                OdtStyleCascade styles, WordIndexDecision decision, string? sidecarPathToSave, OdtDocumentSettings documentSettings,
                                OdtStorySource storySource)
    {
        _storySource = storySource;
        FilePath = filePath;
        _index = index;
        _builder = builder;
        _blocks = index is not null ? reader.Table : builder!;
        _sidecarPathToSave = sidecarPathToSave;
        _reader = reader;
        _styles = styles;
        _documentSettings = documentSettings;
        _renderer = new OdtBlockHtmlRenderer(styles);
        _renderer.Fields = new OdtFieldComputer(this);
        Decision = decision;
        CountNewNoteReferences();
        IsRightToLeft = styles.IsDocumentRightToLeft;
        if (index is not null) _connectedShapes = OdtConnectedShapesState.ToRecord;
        if (WordWindowedDocumentOpener.LoadsEverythingAtOpen)
        {
            DocumentSettingsLocked();
            EnsureConnectedShapes();
            _ = Stylesheet;
        }
    }

    /// <summary>
    /// settings.xml AddParaTableSpacing false: two paragraphs the larger of their spacings apart, as LibreOffice lays them
    /// (<see cref="IWordDocumentWithParagraphSpacing"/>); absent or true: their sum.
    /// </summary>
    public bool UsesLargerParagraphSpacing
    {
        get
        {
            lock (_readLock)
            {
                try { return DocumentSettingsLocked().AddsParagraphSpacing == false; }
                finally { _releasableFile?.Release(); }
            }
        }
    }

    /// <summary>
    /// The document settings, read once (call under the read lock) and handed to the renderer (generator, tab stops) before
    /// anything renders or computes a field. A file that changed since the open is not read: the host reopens.
    /// </summary>
    private OdtDocumentSettings DocumentSettingsLocked()
    {
        if (!_documentSettings.IsRead)
        {
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            using (WordDocumentRereads.Structure()) _documentSettings = _documentSettings.Read();
        }
        if (!_isRendererSet)
        {
            _renderer.Generator = _documentSettings.Meta.Generator;
            _renderer.AreTabStopsRelativeToIndent = _documentSettings.AreTabStopsRelativeToIndent;
            _renderer.LeavesObjectsOffPage = _documentSettings.LeavesObjectsOffPage;
            _renderer.UsesLargerParagraphSpacing = _documentSettings.AddsParagraphSpacing == false;
            _isRendererSet = true;
        }
        return _documentSettings;
    }
    private bool _isRendererSet;

    private enum OdtConnectedShapesState { None, ToRecord, Recorded }

    /// <summary>The connected-shape table of a complete index, recorded before the first render (or save) instead of at open. Call under the read lock.</summary>
    private void EnsureConnectedShapes()
    {
        if (_connectedShapes != OdtConnectedShapesState.ToRecord || _index is not { } index) return;
        DocumentSettingsLocked();
        RecordConnectedShapes(index);
        _connectedShapes = OdtConnectedShapesState.Recorded;
    }

    /// <summary>What an open reads from the document beside its body (meta.xml, settings.xml), read now or on first use.</summary>
    private readonly struct OdtDocumentSettings
    {
        private readonly Stream? _file;
        private readonly bool _isFlat;
        public bool IsRead { get; }
        public OdtDocumentMeta Meta { get; }
        public bool AreTabStopsRelativeToIndent { get; }
        /// <summary>settings.xml AddParaTableSpacing (<see cref="OdtPackage.ReadSettingFlags"/>); null when absent.</summary>
        public bool? AddsParagraphSpacing { get; }
        /// <summary>settings.xml DoNotCaptureDrawObjsOnPage (<see cref="OdtPackage.ReadSettingFlags"/>).</summary>
        public bool LeavesObjectsOffPage { get; }

        private OdtDocumentSettings(Stream? file, bool isFlat, bool isRead, OdtDocumentMeta meta, bool areTabStopsRelativeToIndent, bool? addsParagraphSpacing, bool leavesObjectsOffPage)
        {
            _file = file; _isFlat = isFlat; IsRead = isRead; Meta = meta; AreTabStopsRelativeToIndent = areTabStopsRelativeToIndent;
            AddsParagraphSpacing = addsParagraphSpacing; LeavesObjectsOffPage = leavesObjectsOffPage;
        }

        public static OdtDocumentSettings Now(Stream file, bool isFlat)
        {
            (bool tabs, bool? adds, bool leaves) = OdtPackage.ReadSettingFlags(file, isFlat);
            return new(null, isFlat, true, OdtPackage.ReadMeta(file, isFlat), tabs, adds, leaves);
        }

        public static OdtDocumentSettings Later(Stream file, bool isFlat) => new(file, isFlat, false, OdtDocumentMeta.Empty, true, null, false);

        public OdtDocumentSettings Read() => IsRead ? this : Now(_file!, _isFlat);
    }

    /// <summary>
    /// Index time, once the blocks are final: the geometry of every shape with an id (snap rectangle, glue points), read from the few blocks
    /// that hold one (block by block, windowed), so a connector glued to a shape in another block routes without reading that block.
    /// </summary>
    private void RecordConnectedShapes(OdtRandomAccessIndex index)
    {
        if (index.ConnectedShapes is null)
        {
            var shapes = new Dictionary<string, OdtConnectedShape>(StringComparer.Ordinal);
            _renderer.RootOpenTag ??= _blocks.RootOpenTag;
            _renderer.Pictures ??= ReadPicture;
            try
            {
                foreach (int blockIndex in index.ConnectedShapeBlocks)
                    foreach ((int read, XElement element) in _reader.ReadBlocks(blockIndex, 1))
                        _renderer.RecordConnectedShapes(element, read, shapes);
            }
            finally { _releasableFile?.Release(); }
            index.ConnectedShapes = new OdtConnectedShapeTable(shapes);
        }
        _renderer.ConnectedShapes = index.ConnectedShapes.Find;
    }

    /// <inheritdoc/>
    /// <remarks>
    /// "p:" ids: the package entry, read from the file by path on a short shared open (never blocks Word / LibreOffice) -
    /// only an entry with a picture extension a browser shows, so no other part of the package can be asked for. "b:" ids
    /// (flat files): the one block is read again and its n-th office:binary-data picture decoded.
    /// </remarks>
    public WordDocumentPicture? ReadPicture(string pictureId)
    {
        if (pictureId is null) return null;
        if (pictureId.StartsWith(OdtBlockHtmlRenderer.PackagePicturePrefix, StringComparison.Ordinal))
        {
            string partName = pictureId.Substring(OdtBlockHtmlRenderer.PackagePicturePrefix.Length);
            if (WordPictureHtml.ContentTypeOf(partName) is null || !File.Exists(FilePath)) return null;
            lock (_readLock)
            {
                using FileStream file = WordDocumentFileStream.OpenShared(FilePath);
                if (OdtPackage.IsFlatOpenDocumentText(file)) return null;
                file.Position = 0;
                using var zip = new System.IO.Compression.ZipArchive(file, System.IO.Compression.ZipArchiveMode.Read, leaveOpen: true);
                System.IO.Compression.ZipArchiveEntry? entry = zip.GetEntry(partName);
                if (entry is null) return null;
                using Stream data = entry.Open();
                var bytes = new MemoryStream();
                data.CopyTo(bytes);
                return WordPictureHtml.Picture(partName, bytes.ToArray());
            }
        }
        if (pictureId.StartsWith(OdtBlockHtmlRenderer.FillImagePrefix, StringComparison.Ordinal))
        {
            // a fill image stored in the styles (draw:fill-image office:binary-data): the kept style holds it
            XElement? image = _styles.DrawingStyle("fill-image", pictureId.Substring(OdtBlockHtmlRenderer.FillImagePrefix.Length));
            if (image?.Element(OdtStyleCascade.Office + "binary-data") is not { } data || OdtBlockHtmlRenderer.BinaryPictureBytes(data) is not { } fill) return null;
            return WordPictureHtml.ExtensionOf(fill).Length > 0 ? WordPictureHtml.Picture(WordPictureHtml.ExtensionOf(fill), fill) : null;
        }
        if (!pictureId.StartsWith(OdtBlockHtmlRenderer.BinaryPicturePrefix, StringComparison.Ordinal)) return null;
        string[] parts = pictureId.Substring(OdtBlockHtmlRenderer.BinaryPicturePrefix.Length).Split(':');
        if (parts.Length != 2 || !int.TryParse(parts[0], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int blockIndex)
            || !int.TryParse(parts[1], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int ordinal))
            return null;
        lock (_readLock)
        {
            if (blockIndex >= _blocks.BlockCount) return null;
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                foreach ((_, XElement element) in _reader.ReadBlocks(blockIndex, 1))
                {
                    XElement? image = OdtBlockHtmlRenderer.BinaryPictureImages(element).Skip(ordinal).FirstOrDefault();
                    if (image?.Element(OdtStyleCascade.Office + "binary-data") is not { } binary || OdtBlockHtmlRenderer.BinaryPictureBytes(binary) is not { } bytes) return null;
                    return WordPictureHtml.Picture(WordPictureHtml.ExtensionOf(bytes), bytes);
                }
                return null;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private static readonly byte[] ObjectElementBytes = System.Text.Encoding.ASCII.GetBytes(":object");

    /// <summary>Where a "prefix:object" start tag begins in raw block bytes (the name followed by white space, "/" or ">"), or -1.</summary>
    private static int ObjectElementAt(ReadOnlySpan<byte> bytes)
    {
        for (int at = 0; at < bytes.Length;)
        {
            int found = bytes.Slice(at).IndexOf(ObjectElementBytes);
            if (found < 0) return -1;
            int end = at + found + ObjectElementBytes.Length;
            if (end < bytes.Length && bytes[end] is 0x20 or 0x09 or 0x0D or 0x0A or 0x2F or 0x3E) return at + found;
            at += found + 1;
        }
        return -1;
    }

    /// <summary>The block whose bytes hold an offset of the part (the last block of [first, end) starting at or before it).</summary>
    private static int BlockAtOffset(IOdtBlockTable blocks, long offset, int first, int end)
    {
        int low = first, high = end - 1;
        while (low < high)
        {
            int middle = low + (high - low + 1) / 2;
            if (blocks.BlockStartOffset(middle) <= offset) low = middle; else high = middle - 1;
        }
        return low;
    }

    /// <summary>A block's chart texts fed to the matcher, its hits added to the batch's (merged with the block's own text hits).</summary>
    private void FeedChartTexts(int blockIndex, WordDocumentSearchMatcher matcher, List<int> hits, List<int> counts)
    {
        int at = hits.BinarySearch(blockIndex);
        matcher.Reset();
        if (matcher.IsCapturingText && at >= 0) matcher.ResumeCapture(counts[at]);   // the charts' text joins the block's own
        foreach ((_, XElement element) in _reader.ReadBlocks(blockIndex, 1))
            foreach (string text in ChartTexts(element))
            {
                matcher.Separator();
                matcher.Feed(text.AsSpan());
            }
        int count = matcher.Count;
        matcher.Reset();
        if (count == 0) return;
        if (at >= 0) { if (!matcher.IsCapturingText) counts[at] += count; }
        else { hits.Insert(~at, blockIndex); counts.Insert(~at, count); }
    }

    // ── charts: an embedded chart sub-document read when its block is rendered or searched ──

    private const int ChartCacheSize = 16;
    private readonly Dictionary<string, DocxHtml.DocxChart?> _charts = new(StringComparer.Ordinal);

    /// <summary>
    /// The chart of a draw:object (<see cref="OdtChart"/>): a flat file's inline office:document, else the package's
    /// "Object N/content.xml" the xlink:href names, read on a short shared open only when the block is rendered or searched
    /// (a few recent ones kept). Null when the object is not a chart (a formula, a spreadsheet: their preview picture shows).
    /// </summary>
    internal DocxHtml.DocxChart? ReadChart(XElement embedded)
    {
        if (embedded.Element(OdtStyleCascade.Office + "document") is { } inline) return OdtChart.Read(inline);
        if ((string?)embedded.Attribute(OdtBlockHtmlRenderer.XlinkNs + "href") is not { Length: > 0 } href || href.Contains(':')) return null;
        string folder = (href.StartsWith("./", StringComparison.Ordinal) ? href.Substring(2) : href).TrimEnd('/');
        if (folder.Length == 0 || folder.Contains("..")) return null;
        lock (_readLock)
        {
            // a replaced file: its charts are stale, so the cache goes and the host reopens (as for every other read)
            if (_releasableFile is not null && _releasableFile.HasSourceChanged)
            {
                _charts.Clear();
                throw new WordDocumentSourceChangedException(FilePath);
            }
            if (_charts.TryGetValue(folder, out DocxHtml.DocxChart? known)) return known;
            DocxHtml.DocxChart? chart = null;
            // a damaged sub-document (bad zip entry, malformed XML) shows the preview picture instead of failing the block or the search
            try
            {
            if (File.Exists(FilePath))
            {
                using FileStream file = WordDocumentFileStream.OpenShared(FilePath);
                if (!OdtPackage.IsFlatOpenDocumentText(file))
                {
                    file.Position = 0;
                    using var zip = new System.IO.Compression.ZipArchive(file, System.IO.Compression.ZipArchiveMode.Read, leaveOpen: true);
                    if (zip.GetEntry(folder + "/content.xml") is { } entry && IsChartContent(entry))
                    {
                        using Stream data = entry.Open();
                        var settings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null };
                        using var xml = System.Xml.XmlReader.Create(data, settings);
                        if (XDocument.Load(xml).Root is { } root) chart = OdtChart.Read(root);
                    }
                }
            }
            }
            catch (Exception exception) when (exception is InvalidDataException or System.Xml.XmlException or FormatException or OverflowException) { chart = null; }
            if (_charts.Count >= ChartCacheSize) _charts.Clear();
            _charts[folder] = chart;
            return chart;
        }
    }

    /// <summary>True when a sub-document's office:body holds office:chart (read up to the body's first child, so a spreadsheet or formula is never loaded).</summary>
    private static bool IsChartContent(System.IO.Compression.ZipArchiveEntry entry)
    {
        using Stream data = entry.Open();
        var settings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null };
        using var xml = System.Xml.XmlReader.Create(data, settings);
        string office = OdtStyleCascade.Office.NamespaceName;
        bool inBody = false;
        while (xml.Read())
        {
            if (xml.NodeType != System.Xml.XmlNodeType.Element) continue;
            if (!inBody) { inBody = xml.LocalName == "body" && xml.NamespaceURI == office; continue; }
            return xml.LocalName == "chart" && xml.NamespaceURI == office;
        }
        return false;
    }

    /// <summary>The texts of a block's charts (title, axis titles, categories, legend, data labels) and formulas, for search; empty when it has none.</summary>
    private IEnumerable<string> ChartTexts(XElement block)
    {
        foreach (XElement embedded in block.Descendants(OdtBlockHtmlRenderer.DrawNs + "object"))
        {
            if (ReadFormula(embedded) is { } formula) { yield return WordMathMlHtml.Text(formula); continue; }
            if (embedded.Element(OdtStyleCascade.Office + "document") is null && ReadChart(embedded) is { } chart)
                foreach (string text in chart.Texts()) yield return text;
        }
    }

    // ── formulas: an embedded LibreOffice Math object's MathML, read when its block is rendered or searched ──

    private readonly Dictionary<string, XElement?> _formulas = new(StringComparer.Ordinal);

    /// <summary>
    /// The MathML math:math of a formula object: a flat file's inline math:math inside the draw:object, else the package's
    /// "Object N/content.xml" (its root is math:math - LibreOffice's Math export, starmath/source/mathml/mathmlexport.cxx),
    /// read on a short shared open only when the block is rendered or searched (a few recent ones kept). Null: not a formula.
    /// </summary>
    internal XElement? ReadFormula(XElement embedded)
    {
        if (embedded.Elements().FirstOrDefault(e => e.Name.LocalName == "math" && e.Name.NamespaceName == WordMathMlHtml.MathMlNamespace) is { } inline) return inline;
        if (embedded.Element(OdtStyleCascade.Office + "document") is not null) return null;
        if ((string?)embedded.Attribute(OdtBlockHtmlRenderer.XlinkNs + "href") is not { Length: > 0 } href || href.Contains(':')) return null;
        string folder = (href.StartsWith("./", StringComparison.Ordinal) ? href.Substring(2) : href).TrimEnd('/');
        if (folder.Length == 0 || folder.Contains("..")) return null;
        lock (_readLock)
        {
            if (_formulas.TryGetValue(folder, out XElement? known)) return known;
            XElement? formula = null;
            try
            {
                if (File.Exists(FilePath))
                {
                    using FileStream file = WordDocumentFileStream.OpenShared(FilePath);
                    if (!OdtPackage.IsFlatOpenDocumentText(file))
                    {
                        file.Position = 0;
                        using var zip = new System.IO.Compression.ZipArchive(file, System.IO.Compression.ZipArchiveMode.Read, leaveOpen: true);
                        if (zip.GetEntry(folder + "/content.xml") is { } entry && IsFormulaContent(entry))
                        {
                            using Stream data = entry.Open();
                            var settings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore, XmlResolver = null };
                            using var xml = System.Xml.XmlReader.Create(data, settings);
                            formula = XDocument.Load(xml).Root;
                        }
                    }
                }
            }
            catch (Exception exception) when (exception is InvalidDataException or System.Xml.XmlException or FormatException or OverflowException) { formula = null; }
            if (_formulas.Count >= ChartCacheSize) _formulas.Clear();
            _formulas[folder] = formula;
            return formula;
        }
    }

    /// <summary>True when a sub-document's root element is MathML math:math (read up to the root only).</summary>
    private static bool IsFormulaContent(System.IO.Compression.ZipArchiveEntry entry)
    {
        using Stream data = entry.Open();
        var settings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore, XmlResolver = null };
        using var xml = System.Xml.XmlReader.Create(data, settings);
        while (xml.Read())
            if (xml.NodeType == System.Xml.XmlNodeType.Element) return xml.LocalName == "math" && xml.NamespaceURI == WordMathMlHtml.MathMlNamespace;
        return false;
    }

    private IReadOnlyList<OdtNoteReference> KnownNoteReferences => (IReadOnlyList<OdtNoteReference>?)_index?.NoteReferences ?? _builder!.KnownNoteReferences;

    /// <summary>Adds the note references found since the last call to the per-kind counts.</summary>
    private void CountNewNoteReferences()
    {
        IReadOnlyList<OdtNoteReference> references = KnownNoteReferences;
        for (; _noteReferencesCounted < references.Count; _noteReferencesCounted++)
            if (references[_noteReferencesCounted].Kind == WordDocumentNoteKind.Footnote) _footnoteCount++; else _endnoteCount++;
    }

    /// <summary>
    /// Finishes an on-demand index now (scans the rest of the body) and saves the sidecar when the
    /// document was opened from a path. No-op when already complete.
    /// </summary>
    public OdtRandomAccessIndex CompleteIndex()
    {
        lock (_readLock) return CompleteIndexLocked();
    }

    private OdtRandomAccessIndex CompleteIndexLocked()
    {
        if (_index is not null) return _index;
        OdtRandomAccessIndex index = _builder!.Complete();
        // Swap the scan's live tables for the finished index (same offsets, same checkpoints) and free the scanner.
        _index = index;
        _blocks = _reader.SwitchToIndex(index);
        _builder = null;
        _knownNoteReferences.Clear(); _knownNoteReferences.TrimExcess(); _knownNoteReferencesSnapshot = null;   // the index answers from now on
        DocumentSettingsLocked();
        RecordConnectedShapes(index);
        _connectedShapes = OdtConnectedShapesState.Recorded;
        _noteReferences = null;
        CountNewNoteReferences();
        if (_sidecarPathToSave is not null)
        {
            try { index.Save(_sidecarPathToSave); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { /* reading goes on; the next open rebuilds */ }
        }
        return index;
    }

    /// <summary>Past the end (a count read before the index completed) it answers 0 instead of throwing.</summary>
    public int EstimatedTextLength(int blockIndex)
    {
        lock (_readLock)
        {
            if (_builder is { } builder) return blockIndex < builder.KnownBlockCount ? builder.BlockTextLengthOf(blockIndex) : builder.AverageTextLength;
            // exact once the block's span has been rescanned (a window near it was read), else its 64-block group's average
            return blockIndex < _index!.BlockCount ? ((OdtCompactBlockTable)_blocks).KnownTextLength(blockIndex) ?? _index.EstimatedTextLength(blockIndex) : 0;
        }
    }

    /// <summary>The block's list label as the index pass counted it (null when not a numbered list paragraph) - rescanned from its span.</summary>
    public string? ListLabelOf(int blockIndex) { lock (_readLock) return WithFileReleased(() => _blocks.ListLabelOf(blockIndex)); }
    /// <summary>The list depth (0-based) of a list paragraph, or -1.</summary>
    public int ListLevelOf(int blockIndex) { lock (_readLock) return WithFileReleased(() => _blocks.ListLevelOf(blockIndex)); }
    public WordDocumentBlockKind BlockKindOf(int blockIndex) { lock (_readLock) return WithFileReleased(() => _blocks.BlockKindOf(blockIndex)); }

    private T WithFileReleased<T>(Func<T> lookup)
    {
        if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
        try { return lookup(); }
        finally { _releasableFile?.Release(); }
    }

    public IReadOnlyList<WordDocumentBlockHtml> RenderBlocks(int firstBlockIndex, int count)
    {
        lock (_readLock)
        {
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                if (_builder is { } builder)
                {
                    builder.AdvanceUntilKnown(firstBlockIndex + count + 1);     // (and the one after them: ParagraphBeside) the on-demand scan reopens the released file like any read
                    if (builder.IsEveryBlockKnown) CompleteIndexLocked();
                    else CountNewNoteReferences();
                }
                IReadOnlyList<WordDocumentBlockHtml> blocks = _blockRenderGuard.Render(firstBlockIndex, count, _blocks.BlockCount, RenderBlocksLocked, _blocks.BlockKindOf);
                if (UnreadableRestBlocks == 0 || firstBlockIndex > _index!.BlockCount || (long)firstBlockIndex + count <= _index.BlockCount) return blocks;
                return [.. blocks, new WordDocumentBlockHtml(_index.BlockCount, WordDocumentBlockKind.Paragraph, WordDocumentBlockRenderGuard.PlaceholderHtml, [])];
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The paragraph block right above (-1) or below (1) the one being drawn: its style and list level (-1: in none); null: none, a table, or an edge of a section between the two (LibreOffice flowfrm.cxx lcl_IdenticalStyles: another section frame).</summary>
    private (string? StyleName, int ListLevel)? ParagraphBeside(int direction)
    {
        int block = _renderer.CurrentBlockIndex, beside = block + direction;
        if (beside < 0 || beside >= _blocks.BlockCount || _blocks.BlockKindOf(beside) != WordDocumentBlockKind.Paragraph || _blocks.IsBeforeSectionEdge(Math.Min(block, beside))) return null;
        return (_blocks.StyleNameOf(beside), _blocks.ListLevelOf(beside));
    }

    private List<WordDocumentBlockHtml> RenderBlocksLocked(int firstBlockIndex, int count)
    {
        DocumentSettingsLocked();
        EnsureConnectedShapes();
        var result = new List<WordDocumentBlockHtml>(Math.Max(0, count));
        foreach ((int blockIndex, XElement element) in _reader.ReadBlocks(firstBlockIndex, count))
        {
            _renderer.CurrentBlockIndex = blockIndex;
            _renderer.ColumnWidthPt = WordDocumentPageSetup.TextWidthPointsAt(Sections, blockIndex);
            _renderer.ColumnLeftPt = WordDocumentPageSetup.ColumnLeftPointsAt(Sections, blockIndex);
            _renderer.PageBox = WordDocumentPageSetup.ColumnPageBoxAt(Sections, blockIndex);
            _renderer.RootOpenTag ??= _blocks.RootOpenTag;
            _renderer.Pictures ??= ReadPicture;
            _renderer.Charts ??= ReadChart;
            _renderer.Formulas ??= ReadFormula;
            _renderer.ListStyles ??= _blocks.ListStyleNamed;
            _renderer.ParagraphBeside ??= ParagraphBeside;
            _renderer.ResetProvisional();
            OdtFieldComputer fields = _renderer.Fields!;
            fields.UsedIncompleteIndex = false;
            fields.BeginBlock(blockIndex, element, _blocks.FieldStateOf(blockIndex));
            (string html, IReadOnlyList<WordDocumentNoteHtml> notes) = _renderer.Render(element, _blocks.ListLabelOf(blockIndex), _blocks.ListLevelOf(blockIndex), _blocks.ListLabelLayoutOf(blockIndex),
                                                                                       _blocks.NoteReferencesInBlocks(blockIndex, blockIndex));
            fields.EndBlock();
            result.Add(new WordDocumentBlockHtml(blockIndex, _blocks.BlockKindOf(blockIndex), WordWholeWords.Mark(WordPictureLines.Mark(html), WordDocumentPageSetup.OneColumnWidthPointsAt(Sections, blockIndex), _styles.DefaultParagraph.Formatting.RunFormatting), notes, _renderer.LastBlockIsProvisional || fields.UsedIncompleteIndex));
        }
        return result;
    }

    /// <summary>
    /// Scans blocks [fromBlock, fromBlock + maxBlocksToScan): one contiguous read of their bytes, each block's paragraph
    /// text fed to the matcher straight from the bytes (no XElement, no rendering). Notes are inline in ODF
    /// (text:note-body) and are skipped: the block's HTML shows only the note's mark. An on-demand
    /// index is extended as far as asked, as <see cref="RenderBlocks"/> does.
    /// </summary>
    public WordDocumentSearchBatch Search(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan)
        => ((IWordDocumentSearchScan)this).ScanBlocks(new WordDocumentSearchMatcher(query, options), fromBlock, maxBlocksToScan);

    /// <summary>The product block scan, shared with <see cref="WordDocumentText"/> (one text path, <see cref="IWordDocumentSearchScan"/>).</summary>
    WordDocumentSearchBatch IWordDocumentSearchScan.ScanBlocks(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan)
        => SearchWith(matcher, fromBlock, maxBlocksToScan, OdtSearchTextMode.Bytes);

    /// <summary>How a search batch reads block text: the byte scanner (the product) or the XmlReader reference over the index ranges (golden checks).</summary>
    internal enum OdtSearchTextMode { Bytes, ReferenceXmlReader }

    /// <summary>Blocks per raw search read: bounds the bytes one read holds whatever the batch size.</summary>
    private const int SearchPieceBlocks = 1000;

    internal WordDocumentSearchBatch Search(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan, OdtSearchTextMode mode)
        => SearchWith(new WordDocumentSearchMatcher(query, options), fromBlock, maxBlocksToScan, mode);

    /// <summary>The same scan with a caller's matcher (<see cref="WordDocumentText"/> captures the text through it).</summary>
    internal WordDocumentSearchBatch SearchWith(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan, OdtSearchTextMode mode)
    {
        if (matcher.IsEmpty) return WordDocumentSearchBatch.Nothing;
        fromBlock = Math.Max(0, fromBlock);
        lock (_readLock)
        {
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                _searchFieldsBlock = -1;               // computed values may have changed (the index grew)
                DocumentSettingsLocked();
                // the index was built by this open and is complete: these blocks are read again from it - a known re-read (IndexWithText counts it)
                using WordDocumentRereads.Scope reread = _isBuiltThisOpen && _builder is null ? WordDocumentRereads.Reread()
                                                       : !_isBuiltThisOpen ? WordDocumentRereads.Pass() : default;     // a kept index: the one read
                int wantedEnd = (int)Math.Min(int.MaxValue, (long)fromBlock + Math.Max(1, maxBlocksToScan));
                // the batch that ends the scan still reads its blocks from the scan's held bytes; the index completes after it
                bool completesAfterBatch = false;
                if (_builder is { } builder)
                {
                    builder.AdvanceUntilKnown(wantedEnd);
                    CountNewNoteReferences();
                    completesAfterBatch = builder.IsEveryBlockKnown;
                }
                int end = Math.Min(_blocks.BlockCount, wantedEnd);
                var hits = new List<int>();
                var counts = new List<int>();
                var objectBlocks = new SortedSet<int>();   // blocks holding a draw:object: their charts' texts are searched after the scan
                _searchProvisional = new SortedSet<int>();   // computed fields that read the partial index (RenderBlocks' IsProvisional)
                if (fromBlock < end)
                {
                    _searchText ??= new OdtSearchTextScanner(_blocks.RootOpenTag);
                    _searchText.ComputedFieldText = SearchFieldText;     // what is shown: computed fields searched by their shown text
                    _searchText.ParagraphHidden = IsSearchParagraphHidden;   // and a paragraph a text:hidden-paragraph hides is not searched
                    _searchText.NoteTextSink = _noteTextSink is null ? null : (block, place, text) => HandNoteText(block, place, text, _noteTextSink);
                    _searchText.NoteLabel = NoteLabelAt;
                    long pieceStartOffset = -1;            // a byte piece's start in the part while it is scanned: hit block starts are recorded
                    var pieceHitStarts = new List<long>();  // to verify the scanner's numbering if the piece fails
                    void BlockEnded(int blockIndex)
                    {
                        if (matcher.Count > 0)
                        {
                            hits.Add(blockIndex);
                            counts.Add(matcher.Count);
                            if (pieceStartOffset >= 0) pieceHitStarts.Add(pieceStartOffset + _searchText!.CurrentBlockStart);
                        }
                        matcher.Reset();
                    }
                    void FeedRanges(int first, int stop)
                    {
                        (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) = _reader.ReadBlockBytes(first, stop - first);
                        if (mode == OdtSearchTextMode.ReferenceXmlReader) _referenceSearchText ??= new WordXmlSearchText(_blocks.RootOpenTag);
                        foreach ((int blockIndex, int start, int length) in blocks)
                        {
                            matcher.Reset();
                            if (mode == OdtSearchTextMode.ReferenceXmlReader)
                            {
                                _referenceSearchText!.FeedOdf(bytes, start, length, matcher, ordinal => SearchFieldText(blockIndex, ordinal), OdtBlockHtmlRenderer.ComputedFieldElementNames,
                                                              ordinal => IsSearchParagraphHidden(blockIndex, ordinal));
                            }
                            else
                            {
                                _searchBlockBytes = (bytes, start, length, blockIndex);
                                try { _searchText.Feed(bytes, start, length, matcher, blockIndex); }
                                finally { _searchBlockBytes = null; }
                            }
                            BlockEnded(blockIndex);
                            if (ObjectElementAt(bytes.AsSpan(start, length)) >= 0) objectBlocks.Add(blockIndex);
                        }
                    }
                    int scanFrom = fromBlock;
                    // the finished index: the scanner finds the block boundaries in raw reads (no span scan), a bounded
                    // piece at a time so a huge batch never holds more than a piece's bytes
                    if (_blocks is OdtCompactBlockTable compact && mode == OdtSearchTextMode.Bytes)
                    {
                        while (scanFrom < end)
                        {
                            if (compact.SearchStart(scanFrom, out long startOffset) is not { } frames)
                            {
                                // not where a byte run can start (a batch begun out of order): per-block ranges up to the next anchor
                                int anchorBlock = Math.Min(end, compact.NextSearchStart(scanFrom));
                                FeedRanges(scanFrom, anchorBlock);
                                scanFrom = anchorBlock;
                                continue;
                            }
                            int pieceEnd = Math.Min(end, scanFrom + SearchPieceBlocks);
                            (byte[] buffer, int start, int length) = compact.ReadSearchBytes(startOffset, pieceEnd, out bool isEndExact);
                            int hitsBefore = hits.Count;
                            pieceHitStarts.Clear();
                            pieceStartOffset = startOffset;
                            matcher.Reset();
                            _searchPiece = (buffer, start, length);
                            WordSearchBlocksResult result;
                            long stoppedAt;
                            try { result = _searchText.FeedBlocks(buffer.AsSpan(start, length), scanFrom, pieceEnd, frames, matcher, BlockEnded, out stoppedAt); }
                            finally { _searchPiece = null; }
                            pieceStartOffset = -1;
                            // chart objects in the piece's own blocks (bytes past pieceEnd's start belong to later batches); collected
                            // before the verdict, so a fallen-back or redone piece keeps them (the set has each block once)
                            // a scan that stopped at pieceEnd says where it starts (no span rescan for its offset: that re-read the bytes)
                            long pieceBytes = result == WordSearchBlocksResult.Stopped ? Math.Min(length, stoppedAt)
                                            : pieceEnd < _blocks.BlockCount ? Math.Min(length, compact.BlockStartOffset(pieceEnd) - startOffset) : length;
                            for (int at = 0, found; at < pieceBytes && (found = ObjectElementAt(buffer.AsSpan(start + at, (int)pieceBytes - at))) >= 0; at += found + 1)
                                objectBlocks.Add(BlockAtOffset(compact, startOffset + at + found, scanFrom, pieceEnd));
                            WordSearchPieceVerdict verdict = WordSearchPiece.Judge(result, isEndExact, stoppedAt, length);
                            if (verdict == WordSearchPieceVerdict.FallBackFromFailedBlock)
                            {
                                // the rest block by block, from the index's ranges; hits the scan reported from that block on are dropped.
                                // The hits before it stand only when the scanner's numbering agrees with the index there (the failing
                                // block and every hit block start where the index says); a drift redoes the whole piece.
                                scanFrom = WordSearchPiece.FallBackBlock(scanFrom, (int)stoppedAt, startOffset + _searchText.CurrentBlockStart,
                                                                         hits, pieceHitStarts, hitsBefore, compact.BlockStartOffset);
                                int keep = hits.FindIndex(hitsBefore, hit => hit >= scanFrom);
                                if (keep >= 0) { hits.RemoveRange(keep, hits.Count - keep); counts.RemoveRange(keep, counts.Count - keep); }
                                break;
                            }
                            if (verdict == WordSearchPieceVerdict.RedoPiece)
                            {
                                // the scanner's blocks are not the index's: redo the piece the slow way, so no hit is mis-numbered
                                hits.RemoveRange(hitsBefore, hits.Count - hitsBefore);
                                counts.RemoveRange(hitsBefore, counts.Count - hitsBefore);
                                break;
                            }
                            if (result == WordSearchBlocksResult.Stopped) compact.RememberSearchResume(pieceEnd, startOffset + stoppedAt, _searchText.StoppedFrames());
                            BlocksSearchedFromRawBytes += pieceEnd - scanFrom;
                            scanFrom = pieceEnd;
                        }
                    }
                    if (scanFrom < end) FeedRanges(scanFrom, end);
                    foreach (int blockIndex in objectBlocks) FeedChartTexts(blockIndex, matcher, hits, counts);
                }
                if (completesAfterBatch && end >= _blocks.BlockCount) CompleteIndexLocked();   // the last blocks read: complete (an earlier batch leaves the held bytes for the next)
                return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromBlock), _index is not null, _blocks.BlockCount, _searchProvisional);
            }
            finally
            {
                (_blocks as OdtCompactBlockTable)?.ShrinkSearchBuffer();   // a batch that needed an oversize buffer drops back to the normal size
                _releasableFile?.Release();
            }
        }
    }
    private OdtSearchTextScanner? _searchText;

    /// <summary><see cref="WordWindowedDocumentHostExtensions.RenderBlocks(IWordWindowedDocument, int, int, bool)"/> without the note
    /// bodies: each block's notes carry their keys (kind, number, label) and an empty body - nothing of a note is rendered.</summary>
    IReadOnlyList<WordDocumentBlockHtml> IWordDocumentRendersNoteKeys.RenderBlocksWithNoteKeys(int firstBlockIndex, int count)
    {
        lock (_readLock)
        {
            _renderer.RendersNoteBodies = false;
            try { return RenderBlocks(firstBlockIndex, count); }
            finally { _renderer.RendersNoteBodies = true; }
        }
    }
    private bool _isBuiltThisOpen;     // the index was built by this open (not loaded from a sidecar)

    bool IWordDocumentNoteTextScan.NotesReadByIndexPass => true;     // notes are inline: the block reads read them first

    // -- the notes' direct text (IWordDocumentNoteTextScan): note bodies read by the block scanner from the blocks' own bytes

    private Action<int, string, bool>? _noteTextSink;

    /// <summary>The note (index among the known references) at a place among its block's notes; -1 when the index does not list it.</summary>
    private int NoteIndexAt(int block, int place)
    {
        IReadOnlyList<OdtNoteReference> references = KnownNoteReferences;
        int low = 0, high = references.Count;
        while (low < high) { int middle = (low + high) / 2; if (references[middle].BlockIndex < block) low = middle + 1; else high = middle; }
        int note = low + place;
        return note < references.Count && references[note].BlockIndex == block ? note : -1;
    }

    private string? NoteLabelAt(int block, int place) => NoteIndexAt(block, place) is >= 0 and var note ? KnownNoteReferences[note].Label : null;

    /// <summary>A note body the block scan read: handed with its note index; provisional when its block's computed fields read the partial index.</summary>
    private void HandNoteText(int block, int place, string text, Action<int, string, bool> onNote)
    {
        if (NoteIndexAt(block, place) is >= 0 and var note) onNote(note, text, _searchProvisional?.Contains(block) == true);
    }

    bool IWordDocumentNoteTextScan.CaptureNotesDuringIndex(Action<int, string, bool>? onNote)
    {
        lock (_readLock) _noteTextSink = onNote;
        return true;      // the block reads (the scan's own bytes while it builds) read the note bodies too
    }

    WordDocumentSearchBatch IWordDocumentNoteTextScan.ScanNotes(WordDocumentSearchMatcher matcher, int fromNote, int maxNotes)
    {
        fromNote = Math.Max(0, fromNote);
        lock (_readLock)
        {
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                DocumentSettingsLocked();
                IReadOnlyList<OdtNoteReference> references = KnownNoteReferences;
                int end = (int)Math.Min(references.Count, (long)fromNote + Math.Max(1, maxNotes));
                var texts = new Dictionary<int, (string text, bool isProvisional)>();
                var scanner = new OdtSearchTextScanner(_blocks.RootOpenTag)
                {
                    ComputedFieldText = SearchFieldText, ParagraphHidden = IsSearchParagraphHidden, NoteLabel = NoteLabelAt,
                };
                _searchProvisional = new SortedSet<int>();
                _searchFieldsBlock = -1;
                scanner.NoteTextSink = (block, place, text) => HandNoteText(block, place, text, (note, noteText, isProvisional) =>
                {
                    if (note >= fromNote && note < end) texts[note] = (noteText, isProvisional);
                });
                for (int note = fromNote; note < end;)
                {
                    int block = references[note].BlockIndex;
                    (byte[] bytes, List<(int blockIndex, int start, int length)> blocks) = _reader.ReadBlockBytes(block, 1);
                    foreach ((int blockIndex, int start, int length) in blocks)
                    {
                        _searchBlockBytes = (bytes, start, length, blockIndex);
                        try { scanner.Feed(bytes, start, length, WordDocumentSearchMatcher.ForTextCapture(), blockIndex); }
                        finally { _searchBlockBytes = null; }
                    }
                    while (note < end && references[note].BlockIndex == block) note++;
                }
                var hits = new List<int>();
                var counts = new List<int>();
                var provisional = new SortedSet<int>();
                for (int note = fromNote; note < end; note++)
                {
                    matcher.Reset();
                    if (texts.TryGetValue(note, out (string text, bool isProvisional) read))
                    {
                        WordDocumentText.FeedLines(matcher, read.text);
                        if (read.isProvisional) provisional.Add(note);
                    }
                    if (matcher.Count > 0) { hits.Add(note); counts.Add(matcher.Count); }
                }
                return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromNote), _index is not null, references.Count, provisional);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The notes search, apart from the blocks' (see <see cref="IWordWindowedDocument.SearchNotes"/>).</summary>
    public WordDocumentSearchBatch SearchNotes(string query, WordDocumentSearchOptions options, int fromNote, int maxNotesToScan)
        => WordDocumentNoteSearch.Search(this, query, options, fromNote, maxNotesToScan);
    /// <summary>Blocks the byte scanner read from raw runs (not per-block ranges) - the tests check the fast path ran.</summary>
    internal long BlocksSearchedFromRawBytes { get; private set; }
    private WordXmlSearchText? _referenceSearchText;

    /// <summary>Headings of the known blocks while an on-demand index is scanning; all of them once complete.</summary>
    public IReadOnlyList<WordDocumentHeading> Headings
    {
        get { lock (_readLock) return _builder is { } builder ? builder.KnownHeadings.ToArray() : _index!.Headings; }
    }

    // -- search over computed fields: the shown text of a block's computed fields, by ordinal (OdtSearchTextScanner.ComputedFieldText)

    private OdtFieldComputer? _searchFields;
    private int _searchFieldsBlock = -1;
    private SortedSet<int>? _searchProvisional;   // the running batch's blocks whose computed fields read the partial index
    private string?[] _searchFieldTexts = [];
    private bool[] _searchParagraphHidden = [];   // by paragraph ordinal in the block (text:p / text:h in document order, the block itself 0)

    private void ComputeSearchFields(int blockIndex)
    {
        if (_searchFieldsBlock == blockIndex) return;
        _searchFieldsBlock = blockIndex;
        _searchFieldTexts = [];
        _searchParagraphHidden = [];
        if ((uint)blockIndex >= (uint)_blocks.BlockCount || SearchBlockElement(blockIndex) is not { } block) return;
        _searchFields ??= new OdtFieldComputer(this);
        _searchFields.UsedIncompleteIndex = false;
        _searchFields.BeginBlock(blockIndex, block, _blocks.FieldStateOf(blockIndex));
        try
        {
            IReadOnlyCollection<string> names = OdtBlockHtmlRenderer.ComputedFieldElementNames;
            _searchFieldTexts = block.Descendants().Where(e => e.Name.Namespace == OdtStyleCascade.Text && names.Contains(e.Name.LocalName)).Select(_searchFields.Compute).ToArray();
            // the renderer's own test (OdtBlockHtmlRenderer: IsParagraphHidden per paragraph), for every paragraph of the block,
            // a table's cells included; only paragraphs with a text:hidden-paragraph field can be hidden
            if (block.DescendantsAndSelf(OdtStyleCascade.Text + "hidden-paragraph").Any())
                _searchParagraphHidden = block.DescendantsAndSelf().Where(e => e.Name == OdtStyleCascade.Text + "p" || e.Name == OdtStyleCascade.Text + "h")
                                              .Select(_searchFields.IsParagraphHidden).ToArray();
        }
        finally
        {
            _searchFields.EndBlock();
            if (_searchFields.UsedIncompleteIndex) _searchProvisional?.Add(blockIndex);
        }
    }

    // the bytes the running search batch feeds the scanner: a block's computed fields are read from them, never read again
    private (byte[] bytes, int start, int length, int block)? _searchBlockBytes;      // a per-block range
    private (byte[] bytes, int start, int length)? _searchPiece;                       // a raw run (the scanner finds the blocks)
    private byte[]? _rootOpenTagBytes;

    /// <summary>The block being searched as an element, parsed from the batch's own bytes (a raw run: from where the scanner says the
    /// block starts to its end tag); read from the index only when those bytes do not hold it.</summary>
    private XElement? SearchBlockElement(int blockIndex)
    {
        byte[]? bytes = null;
        int start = 0, length = 0;
        if (_searchBlockBytes is { } block && block.block == blockIndex) (bytes, start, length) = (block.bytes, block.start, block.length);
        else if (_searchPiece is { } piece && _searchText is not null)
        {
            int blockStart = (int)_searchText.CurrentBlockStart;
            int blockEnd = OdtXmlFragment.ElementEnd(piece.bytes.AsSpan(piece.start, piece.length), blockStart);
            if (blockEnd > blockStart) (bytes, start, length) = (piece.bytes, piece.start + blockStart, blockEnd - blockStart);
        }
        if (bytes is null) return _reader.ReadBlocks(blockIndex, 1) is { Count: 1 } read ? read[0].element : null;
        _rootOpenTagBytes ??= System.Text.Encoding.UTF8.GetBytes(_blocks.RootOpenTag);
        return OdtXmlFragment.Parse(_rootOpenTagBytes, OdtXmlFragment.RootElementName(_blocks.RootOpenTag), bytes, start, length);
    }

    private string? SearchFieldText(int blockIndex, int ordinal)
    {
        ComputeSearchFields(blockIndex);
        return (uint)ordinal < (uint)_searchFieldTexts.Length ? _searchFieldTexts[ordinal] : null;
    }

    private bool IsSearchParagraphHidden(int blockIndex, int paragraphOrdinal)
    {
        ComputeSearchFields(blockIndex);
        return (uint)paragraphOrdinal < (uint)_searchParagraphHidden.Length && _searchParagraphHidden[paragraphOrdinal];
    }

    // -- field lookups (OdtFieldComputer): called under _readLock while a window renders; a target not known yet is not scanned for

    bool IOdtFieldLookups.IsIndexComplete => _index is not null;
    int? IOdtFieldLookups.KnownTargetBlock(string name) => _index is { } index ? index.Bookmarks.BlockOf(name) : _builder!.FindKnownBookmark(name);
    XElement? IOdtFieldLookups.ReadBlock(int blockIndex)
        => (uint)blockIndex < (uint)_blocks.BlockCount && _reader.ReadBlocks(blockIndex, 1) is { Count: 1 } blocks ? blocks[0].element : null;
    OdtFieldState IOdtFieldLookups.FieldStateOf(int blockIndex) => _blocks.FieldStateOf(blockIndex);
    string? IOdtFieldLookups.ListLabelOf(int blockIndex) => _blocks.ListLabelOf(blockIndex);
    int IOdtFieldLookups.ListLevelOf(int blockIndex) => _blocks.ListLevelOf(blockIndex);
    IReadOnlyList<WordDocumentHeading> IOdtFieldLookups.KnownHeadings => _builder is { } builder ? builder.KnownHeadings : _index!.Headings;
    IReadOnlyList<OdtNoteReference> IOdtFieldLookups.NotesIn(int blockIndex) => _blocks.NoteReferencesInBlocks(blockIndex, blockIndex).ToArray();
    /// <inheritdoc/>
    /// <remarks>meta.xml (a package) or the office:meta before a .fodt's body, already read at open: no file access.</remarks>
    public WordDocumentProperties ReadProperties()
    {
        lock (_readLock)
        {
            try { return _meta.Document; }
            finally { _releasableFile?.Release(); }
        }
    }

    OdtDocumentMeta IOdtFieldLookups.Meta => _meta;
    OdtStyleCascade IOdtFieldLookups.Styles => _styles;
    OdtListStyle? IOdtFieldLookups.ListStyleNamed(string name) => _blocks.ListStyleNamed(name);

    /// <summary>Page text width per section (master pages, see <see cref="OdtPageSetup"/>); the known ones while scanning.</summary>
    public int? FindBookmark(string name)
    {
        lock (_readLock)
        {
            if (_index is { } index) return index.Bookmarks.BlockOf(name);
            OdtIncrementalIndexBuilder builder = _builder!;
            try
            {
                // scan on only until the bookmark turns up (a target near the start costs nothing more)
                while (true)
                {
                    if (builder.FindKnownBookmark(name) is { } block) return block;
                    if (!builder.AdvanceOne()) break;
                }
                return CompleteIndexLocked().Bookmarks.BlockOf(name);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    public IReadOnlyList<WordDocumentSection> Sections
    {
        get
        {
            lock (_readLock)
            {
                if (_builder is { } builder) return WordDocumentPageSetup.FromSectionStarts(builder.KnownSectionStarts);
                OdtRandomAccessIndex index = _index!;
                return _sections ??= WordDocumentPageSetup.FromSectionStarts(index.SectionStarts);
            }
        }
    }
    private IReadOnlyList<WordDocumentSection>? _sections;

    // ── headers and footers (the paged view): master page stories, read on demand ──

    /// <summary>Even pages have their own header or footer in a section (a master page with a shown style:header-left / style:footer-left).</summary>
    public bool HasEvenAndOddHeaders
        => Sections.Any(section => section.Headers.HeaderEven != section.Headers.HeaderDefault || section.Headers.FooterEven != section.Headers.FooterDefault);

    private const int HeaderFooterCacheSize = 16;
    private readonly Dictionary<int, WordDocumentHeaderFooterHtml> _headerFooters = new();
    private OdtBlockHtmlRenderer? _headerFooterRenderer;

    /// <summary>
    /// Story <paramref name="id"/> (<see cref="WordDocumentSection.Headers"/>): its paragraphs and tables rendered as body blocks
    /// are, through the same cascade - it holds the styles of styles.xml (office:styles and its automatic styles, which LibreOffice
    /// names with an "M" prefix: xmloff impastpl.cxx:350-353, so they never clash with content.xml's) and of the body. Page fields
    /// are placeholders; the other fields show their saved text (no body position to compute them from). The last few are cached.
    /// </summary>
    public WordDocumentHeaderFooterHtml? RenderHeaderFooter(int id)
    {
        if (id <= 0) return null;
        lock (_readLock)
        {
            if (_headerFooters.TryGetValue(id, out WordDocumentHeaderFooterHtml? cached)) return cached;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                if (!_storySource.Stories().TryGetValue(id, out XElement? story)) return null;
                var rendered = new WordDocumentHeaderFooterHtml(id, RenderStoryLocked(id, story));
                if (_headerFooters.Count >= HeaderFooterCacheSize) _headerFooters.Clear();
                _headerFooters[id] = rendered;
                return rendered;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private string RenderStoryLocked(int id, XElement story)
    {
        OdtDocumentSettings settings = DocumentSettingsLocked();
        OdtBlockHtmlRenderer renderer = _headerFooterRenderer ??= new OdtBlockHtmlRenderer(_styles)
        {
            Pictures = ReadPicture, Charts = ReadChart, Formulas = ReadFormula, ListStyles = _blocks.ListStyleNamed,
        };
        renderer.RootOpenTag ??= _blocks.RootOpenTag;
        renderer.Generator = settings.Meta.Generator;
        renderer.AreTabStopsRelativeToIndent = settings.AreTabStopsRelativeToIndent;
        renderer.LeavesObjectsOffPage = settings.LeavesObjectsOffPage;
        renderer.UsesLargerParagraphSpacing = settings.AddsParagraphSpacing == false;
        // the story spans the text width of a page that shows it
        WordDocumentSection section = Sections.FirstOrDefault(candidate => IsStoryOf(candidate.Headers, id));
        renderer.ColumnWidthPt = (section.TextWidthTwips > 0 ? section.TextWidthTwips : WordDocumentPageSetup.DefaultTextWidthTwips) / 20.0;
        renderer.ColumnLeftPt = section.ColumnLeftTwips >= 0 ? section.ColumnLeftTwips / 20.0 : -1;
        renderer.PageBox = Html.WordPageBox.Of(section);
        renderer.CurrentBlockIndex = -1;
        renderer.BeginStory();
        var html = new System.Text.StringBuilder();
        foreach (XElement child in story.Elements())
        {
            renderer.ResetProvisional();
            (string blockHtml, _) = renderer.Render(child, null, -1, "", ReadOnlySpan<OdtNoteReference>.Empty);
            html.Append(blockHtml);
        }
        // (the whole story is one formatting context: an object of one paragraph stands beside the next one's text too)
        return WordWholeWords.Mark(WordPictureLines.Mark(html.ToString()), renderer.ColumnWidthPt, _styles.DefaultParagraph.Formatting.RunFormatting);
    }

    private static bool IsStoryOf(WordDocumentHeaderFooterSet set, int id)
        => set.HeaderDefault == id || set.HeaderFirst == id || set.HeaderEven == id || set.FooterDefault == id || set.FooterFirst == id || set.FooterEven == id;

    /// <summary>Where the stories are read from: the file when first asked for, or read already (a stream the open could not keep).</summary>
    private sealed class OdtStorySource
    {
        private readonly Stream? _file;
        private readonly bool _isFlat;
        private Dictionary<int, XElement>? _stories;

        private OdtStorySource(Stream? file, bool isFlat, Dictionary<int, XElement>? stories) { _file = file; _isFlat = isFlat; _stories = stories; }

        public static OdtStorySource Later(Stream file, bool isFlat) => new(file, isFlat, null);
        public static OdtStorySource Now(Stream file, bool isFlat) => new(null, isFlat, OdtHeaderFooterStories.Read(file, isFlat));

        /// <summary>The stories by id, read once: a document's master pages are few and small, and the HTML cache is bounded.</summary>
        public Dictionary<int, XElement> Stories() => _stories ??= OdtHeaderFooterStories.Read(_file!, _isFlat);
    }

    /// <summary>The page starts LibreOffice saved (text:soft-page-break, see OdtBodyBlockScanner.PageAnchors); the known ones while scanning.</summary>
    public IReadOnlyList<WordDocumentPageAnchor> PageAnchors
    {
        get
        {
            lock (_readLock)
            {
                if (_builder is { } builder) return builder.KnownPageAnchors;
                return _index!.PageAnchors;
            }
        }
    }

    public (int footnotes, int endnotes) NoteCounts
    {
        get { lock (_readLock) return (_footnoteCount, _endnoteCount); }
    }

    public IReadOnlyList<WordDocumentNoteReference> NoteReferences
    {
        get
        {
            lock (_readLock)
            {
                if (_builder is not null)
                {
                    // while the on-demand scan runs: only the references found since the last call are converted, and a new
                    // snapshot is made only when the count grew (not every known reference on every call)
                    List<WordDocumentNoteReference> known = KnownNoteReferencesConverted();
                    if (_knownNoteReferencesSnapshot is null || _knownNoteReferencesSnapshot.Length != known.Count) _knownNoteReferencesSnapshot = known.ToArray();
                    return _knownNoteReferencesSnapshot;
                }
                return _noteReferences ??= _index!.NoteReferences.Select(r => new WordDocumentNoteReference(r.Kind, r.Number, r.BlockIndex)).ToArray();
            }
        }
    }
    private WordDocumentNoteReference[]? _noteReferences, _knownNoteReferencesSnapshot;
    private readonly List<WordDocumentNoteReference> _knownNoteReferences = new();

    /// <summary>The references known so far, converted once each (the builder's list only grows). Call under the read lock.</summary>
    private List<WordDocumentNoteReference> KnownNoteReferencesConverted()
    {
        OdtIncrementalIndexBuilder builder = _builder!;
        for (int i = _knownNoteReferences.Count, count = builder.KnownNoteReferenceCount; i < count; i++)
        {
            OdtNoteReference reference = builder.KnownNoteReferenceAt(i);
            _knownNoteReferences.Add(new WordDocumentNoteReference(reference.Kind, reference.Number, reference.BlockIndex));
        }
        return _knownNoteReferences;
    }

    /// <summary>
    /// Notes are inline in ODF (text:note-body): only the blocks holding the window's notes are rendered. The window lies in
    /// the known references, so the on-demand scan is not extended.
    /// </summary>
    public IReadOnlyList<WordDocumentNoteHtml> RenderNotes(int firstNoteIndex, int count)
    {
        lock (_readLock)
        {
            // all of the window's runs under one lock, one source check and one file open (not one per run)
            IReadOnlyList<WordDocumentNoteReference> references = _builder is not null ? KnownNoteReferencesConverted() : NoteReferences;
            if (_releasableFile is not null && _isReadingFromFile && _releasableFile.HasSourceChanged)
                throw new WordDocumentSourceChangedException(FilePath);
            _renderer.IsNotesOnly = true;
            try { return WordDocumentNoteWindow.RenderFromBlocks(references, firstNoteIndex, count, RenderBlocksLocked); }
            finally
            {
                _renderer.IsNotesOnly = false;
                _releasableFile?.Release();
            }
        }
    }

    private static FileStream OpenRead(string path) => WordDocumentFileStream.OpenShared(path);     // Word / LibreOffice may hold the file open

    public void Dispose() => _reader.Dispose();
}
