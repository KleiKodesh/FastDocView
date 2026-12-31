using System.Text;
using FastDocView.Html;

namespace FastDocView.Markup;

/// <summary>
/// A plain-text file (read as HTML: tags render, h1-h6 become the outline, one block per line), a
/// Word web archive (MHTML: the HTML part, one block per paragraph-level element) behind the same
/// <see cref="IWordWindowedDocument"/> contract as the Word formats. Like a flat .fodt the file itself
/// is the random-access view: the index pass records block offsets (and, for MHTML, transfer-decoder
/// resume points); a window reads only its own bytes. The index is a sidecar when the file is big.
/// A sidecar first open with <see cref="WordIndexPolicy.IndexesOnDemand"/> returns after the first
/// <see cref="OnDemandFirstBlockCount"/> blocks; <see cref="ScanAhead"/> feeds the same one pass on
/// (<see cref="MarkupIncrementalIndexBuilder"/>), windows read the known blocks from the partial index, and the finished
/// index is saved when the pass ends.
/// </summary>
public sealed class MarkupWindowedDocument : IWordWindowedDocument, IWordDocumentSearchScan, IWordDocumentFollowsIndexPass, IWordDocumentWithTitle
{
    /// <summary>Text and web archives carry no page setup: Word's default text width.</summary>
    /// <summary>
    /// Torat Emet: a place by the program's anchor - "&lt;heading text&gt;" or "&lt;heading text&gt;-{&lt;label&gt;}" ("דברים פרק-ו-{ז}", the target of a
    /// cross-book reference, <see cref="ToratEmetReference"/>): the heading's block, then the label's block under it (before the next heading of the
    /// same or a higher level). The index is built on only until the heading shows. Null when the book has no such heading; other formats: none.
    /// </summary>
    public int? FindBookmark(string name)
    {
        if (ToratEmet is null || string.IsNullOrWhiteSpace(name)) return null;
        string heading = name, label = "";
        int cut = name.LastIndexOf("-{", StringComparison.Ordinal);
        if (cut > 0 && name.EndsWith("}", StringComparison.Ordinal)) { heading = name.Substring(0, cut); label = name.Substring(cut + 1); }
        string wanted = AnchorText(heading);
        WordDocumentHeading? found = null;
        int seen = 0;
        while (found is null)
        {
            IReadOnlyList<WordDocumentHeading> headings = Headings;
            for (; seen < headings.Count && found is null; seen++) if (AnchorText(headings[seen].Text) == wanted) found = headings[seen];
            if (found is not null || IsIndexComplete) break;
            int known = KnownBlockCount;
            if (ScanAhead(4096) <= known && !IsIndexComplete) break;     // no progress: never spin
        }
        if (found is null) return null;
        if (label.Length == 0) return found.BlockIndex;
        string wantedLabel = AnchorText(label);
        for (int from = found.BlockIndex + 1; from < found.BlockIndex + 20_000; from += 256)
        {
            ToratEmetInterleaveAlignment.EnsureKnown(this, from + 255);
            IReadOnlyList<(string Content, string OpenTags)> lines = ReadToratEmetLines(from, 256);
            if (lines.Count == 0) break;
            for (int i = 0; i < lines.Count; i++)
            {
                string line = lines[i].Content.TrimStart();
                if (!ToratEmetFormat.HasMark(line, out int level)) continue;
                if (level > 0 && level <= found.Level) return found.BlockIndex;      // the next section: the label is not in this one
                if (level < 0)
                {
                    string rest = line.Substring(2);
                    int end = rest.IndexOfAny(['\r', '\n', ' ']);
                    if (AnchorText(end < 0 ? rest : rest.Substring(0, end)) == wantedLabel) return from + i;
                }
            }
        }
        return found.BlockIndex;
    }

    /// <summary>A heading or label as anchors compare it: no nikud or cantillation, white space collapsed.</summary>
    private static string AnchorText(string text)
    {
        var plain = new StringBuilder(text.Length);
        bool isSpace = false;
        foreach (char c in text)
        {
            if (c is >= '֑' and <= 'ׇ' && c != '־') continue;
            if (char.IsWhiteSpace(c)) { isSpace = plain.Length > 0; continue; }
            if (isSpace) { plain.Append(' '); isSpace = false; }
            plain.Append(c);
        }
        return plain.ToString();
    }
    /// <summary>
    /// A web archive's picture by the id its &lt;img&gt; carries ("mh:" + src): the archive part whose Content-Location is the src
    /// (Word writes "file:///.../name_files/image001.png" for src "name_files/image001.png", so a location ending in "/" + src
    /// matches too), or whose Content-ID is a "cid:" src. Only part headers are read until it, then that one body (RFC 2557 §8).
    /// Plain text has no pictures.
    /// </summary>
    public WordDocumentPicture? ReadPicture(string pictureId)
    {
        if (!pictureId.StartsWith(MarkupBlockRenderer.WebArchivePicturePrefix, StringComparison.Ordinal)) return null;
        string source = pictureId.Substring(MarkupBlockRenderer.WebArchivePicturePrefix.Length);
        lock (_readLock)
        {
            if (_index.Kind != MarkupSourceKind.WebArchive) return null;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                bool isContentId = source.StartsWith("cid:", StringComparison.OrdinalIgnoreCase);
                string wanted = isContentId ? source.Substring(4).Trim('<', '>') : NormalizedLocation(source);
                if (wanted.Length == 0) return null;
                // An exact Content-Location first; only when none is exact, a location ending in "/" + src (Word's relative srcs).
                string contentType = "", partLocation = "";
                byte[]? bytes = isContentId
                    ? WebArchiveContainer.ReadPart(_file, headers => headers.TryGetValue("content-id", out string? id)
                          && id.Trim().Trim('<', '>').Equals(wanted, StringComparison.OrdinalIgnoreCase), out contentType, out partLocation)
                    : WebArchiveContainer.ReadPart(_file, headers => headers.TryGetValue("content-location", out string? location)
                          && NormalizedLocation(location) == wanted, out contentType, out partLocation)
                      ?? WebArchiveContainer.ReadPart(_file, headers => headers.TryGetValue("content-location", out string? location)
                          && NormalizedLocation(location).EndsWith("/" + wanted, StringComparison.Ordinal), out contentType, out partLocation);
                if (bytes is null) return null;
                string extension = Path.GetExtension(NormalizedLocation(partLocation.Length > 0 ? partLocation : source));
                if (WordPictureHtml.ContentTypeOf(extension) is null) extension = contentType switch
                {
                    "image/png" => ".png", "image/jpeg" or "image/jpg" or "image/pjpeg" => ".jpg", "image/gif" => ".gif",
                    "image/bmp" => ".bmp", "image/webp" => ".webp", "image/svg+xml" => ".svg", _ => WordPictureHtml.ExtensionOf(bytes),
                };
                return WordPictureHtml.Picture(extension, bytes);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>A location compared case-insensitively with '%' escapes decoded, '\' as '/', and no leading "./".</summary>
    private static string NormalizedLocation(string location)
    {
        string value;
        try { value = Uri.UnescapeDataString(location.Trim()); } catch (UriFormatException) { value = location.Trim(); }
        value = value.Replace('\\', '/');
        while (value.StartsWith("./", StringComparison.Ordinal)) value = value.Substring(2);
        int query = value.IndexOfAny(['?', '#']);
        return (query < 0 ? value : value.Substring(0, query)).ToLowerInvariant();
    }

    /// <summary>None: a text file or web archive has no page width of its own, so the host sizes the column itself
    /// (the app: the book view's reading-column width) instead of a made-up Letter page.</summary>
    public IReadOnlyList<WordDocumentSection> Sections => [];

    private const int ReadChunkBytes = 1 << 16;

    public const int OnDemandFirstBlockCount = 100;

    private MarkupRandomAccessIndex _indexField;
    private MarkupCompactBlockTable _tableField;
    private MarkupIncrementalIndexBuilder? _builder;       // null once the index is complete
    private bool _isIndexStale;                            // the builder knows more blocks than _indexField
    private readonly string? _sidecarPathToSave;
    private readonly Stream _file;
    private readonly Encoding _encoding;
    private WordDocumentBlockRenderGuard? _blockRenderGuardField;
    private WordDocumentBlockRenderGuard _blockRenderGuard => _blockRenderGuardField ??= new WordDocumentBlockRenderGuard(FilePath);
    private readonly object _readLock = new();
    private WordDocumentFileStream? _releasableFile;

    public string FilePath { get; }
    /// <summary>The blocks known so far while an on-demand index is scanning (only grows), exact once complete.</summary>
    public int BlockCount => KnownBlockCount;
    public bool IsIndexComplete { get { lock (_readLock) return _builder is null; } }
    public int KnownBlockCount { get { lock (_readLock) return _builder?.KnownBlockCount ?? _indexField.BlockCount; } }
    /// <inheritdoc/>
    /// <remarks>Plain text and web archives store no document properties Word reads (a web archive's HTML head is not read).</remarks>
    public WordDocumentProperties ReadProperties() => WordDocumentProperties.None;

    public bool HasSourceChanged => _releasableFile?.HasSourceChanged ?? false;
    public bool IsRightToLeft { get; }                     // fixed at open (an on-demand open: from the first 64 KB of text)
    public string Stylesheet { get; }
    public WordIndexDecision Decision { get; }
    /// <summary>A .txt in the Torat Emet book format: its metadata (block 0 is the hidden head, drawn as a header, when it has metadata); null for any other text.</summary>
    public ToratEmetHead? ToratEmet => _indexField.ToratEmet;
    /// <summary>A Torat Emet book's tab title: its first title heading (full title), else ForcedBookName; null when it has neither (the file name stays).</summary>
    public string? DocumentTitle => _indexField.ToratEmet is { } head ? ToratEmetFormat.TitleOf(head, Headings) : null;

    /// <summary>The finished index. Throws while an on-demand open is still scanning.</summary>
    public MarkupRandomAccessIndex Index { get { lock (_readLock) return _builder is null ? _indexField : throw new InvalidOperationException("The index is still being built on demand."); } }

    /// <summary>The index of the blocks known so far (a partial index is re-made only after the scan moved on).</summary>
    private MarkupRandomAccessIndex _index
    {
        get
        {
            if (_isIndexStale && IsRefreshDue()) RefreshIndex(_builder!.CreatePartialIndex());
            return _indexField;
        }
    }

    private MarkupCompactBlockTable _table
    {
        get
        {
            if (_isIndexStale && IsRefreshDue()) RefreshIndex(_builder!.CreatePartialIndex());
            return _tableField;
        }
    }

    // Re-making the partial index copies its tables (O(known blocks)), so it is re-made only when the known blocks doubled or
    // half a second passed - a scan interleaved with window reads stays linear - and at once when a window or search needs blocks
    // past it (CoverKnownBlocks).
    private long _refreshedAtTicks = System.Diagnostics.Stopwatch.GetTimestamp();
    private bool IsRefreshDue() => _builder!.KnownBlockCount >= 2L * Math.Max(1, _indexField.BlockCount)
                                   || System.Diagnostics.Stopwatch.GetTimestamp() - _refreshedAtTicks > System.Diagnostics.Stopwatch.Frequency / 2;

    /// <summary>The partial index covers blocks before <paramref name="end"/> (or every known block).</summary>
    private void CoverKnownBlocks(long end)
    {
        if (_isIndexStale && end > _indexField.BlockCount) RefreshIndex(_builder!.CreatePartialIndex());
    }

    private void RefreshIndex(MarkupRandomAccessIndex index)
    {
        _isIndexStale = false;
        _refreshedAtTicks = System.Diagnostics.Stopwatch.GetTimestamp();
        _indexField = index;
        _tableField = new MarkupCompactBlockTable(index, _file);
    }

    /// <summary>Feeds the index pass on by up to <paramref name="blocks"/> blocks (nothing rendered); saves the sidecar when it ends.</summary>
    public int ScanAhead(int blocks)
    {
        lock (_readLock)
        {
            if (_builder is not { } builder) return _indexField.BlockCount;
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                builder.AdvanceUntilKnown((int)Math.Min(int.MaxValue, (long)builder.KnownBlockCount + Math.Max(1, blocks)));
                if (builder.IsEveryBlockKnown) CompleteIndexLocked();
                else _isIndexStale = true;
                return _builder?.KnownBlockCount ?? _indexField.BlockCount;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private void CompleteIndexLocked()
    {
        MarkupRandomAccessIndex index = _builder!.Complete();
        _builder = null;
        RefreshIndex(index);
        if (_sidecarPathToSave is null) return;
        try { index.Save(_sidecarPathToSave); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }   // the sidecar is a cache
    }
    public Encoding TextEncoding => _encoding;

    public static WordIndexDecision Decide(string filePath, WordIndexPolicy policy, MarkupSourceKind kind)
    {
        bool hasCachedIndex = MarkupRandomAccessIndex.TryLoad(policy.IndexPathFor(filePath), filePath, kind) is not null;
        return policy.Decide(filePath, new FileInfo(filePath).Length, hasCachedIndex, WordIndexPolicy.PlainTextSidecarThresholdBytes);
    }

    public static MarkupWindowedDocument Open(string filePath, MarkupSourceKind kind, WordIndexPolicy? policy = null,
                                              IProgress<WordDocumentIndexProgress>? progress = null, CancellationToken cancellation = default)
    {
        policy ??= WordIndexPolicy.Default;
        var info = new FileInfo(filePath);
        string indexPath = policy.IndexPathFor(filePath);
        MarkupRandomAccessIndex? cached = MarkupRandomAccessIndex.TryLoad(indexPath, filePath, kind);
        var file = new WordDocumentFileStream(filePath);
        try
        {
            WordIndexDecision decision = policy.Decide(filePath, file.Length, cached is not null, WordIndexPolicy.PlainTextSidecarThresholdBytes);
            bool isOnDemand = decision.Mode == WordIndexMode.Sidecar && cached is null && policy.IndexesOnDemand;
            MarkupWindowedDocument document = isOnDemand
                ? OpenOnDemand(file, filePath, kind, decision, info.Length, info.LastWriteTimeUtc.Ticks, progress, cancellation, indexPath)
                : OpenFromStream(file, filePath, kind, decision, cached, info.Length, info.LastWriteTimeUtc.Ticks, progress, cancellation);
            if (!isOnDemand && decision.Mode == WordIndexMode.Sidecar && cached is null)
            {
                try { document._index.Save(indexPath); }
                catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }   // the sidecar is a cache
            }
            document._releasableFile = file;
            file.Release();                                    // no handle between windows
            return document;
        }
        catch
        {
            file.Dispose();
            throw;
        }
    }

    /// <summary>
    /// A source book of a Torat Emet interleave file (<see cref="ToratEmetInterleaveDocument"/>): its saved index when there is one, else an
    /// on-demand first open whatever its size (the interleave view reads each source only as far as its windows reach), saved when the scan ends.
    /// <see cref="WordIndexMode.InMemory"/> forced by the policy: one in-memory pass, nothing saved.
    /// </summary>
    internal static MarkupWindowedDocument OpenInterleaveSource(string filePath, WordIndexPolicy policy, CancellationToken cancellation)
    {
        var info = new FileInfo(filePath);
        string indexPath = policy.IndexPathFor(filePath);
        bool isInMemory = policy.ForcedMode == WordIndexMode.InMemory;
        MarkupRandomAccessIndex? cached = isInMemory ? null : MarkupRandomAccessIndex.TryLoad(indexPath, filePath, MarkupSourceKind.PlainText);
        var file = new WordDocumentFileStream(filePath);
        try
        {
            var decision = new WordIndexDecision(filePath, isInMemory ? WordIndexMode.InMemory : WordIndexMode.Sidecar, cached is not null, info.Length, 0, "Torat Emet interleave source");
            MarkupWindowedDocument document = isInMemory || cached is not null
                ? OpenFromStream(file, filePath, MarkupSourceKind.PlainText, decision, cached, info.Length, info.LastWriteTimeUtc.Ticks, null, cancellation)
                : OpenOnDemand(file, filePath, MarkupSourceKind.PlainText, decision, info.Length, info.LastWriteTimeUtc.Ticks, null, cancellation, indexPath);
            document._releasableFile = file;
            file.Release();
            return document;
        }
        catch
        {
            file.Dispose();
            throw;
        }
    }

    /// <summary>One request of an interleave view: the file handle stays open until <see cref="EndHold"/> (never between requests).</summary>
    internal void BeginHold() { lock (_readLock) _releasableFile?.BeginHold(); }
    internal void EndHold() { lock (_readLock) _releasableFile?.EndHold(); }

    /// <summary>
    /// The characters of blocks [first, first + count) as <see cref="RenderBlocks"/> decodes them (the same <c>DecodeBlock</c>: note lines out, bracket runs
    /// collapsed with this book's own rules), clamped to the known blocks - for the interleave index pass, which reads each block's mark and label.
    /// </summary>

    internal IReadOnlyList<string> ReadBlockContents(int first, int count)
    {
        lock (_readLock)
        {
            CoverKnownBlocks(first + (long)Math.Max(0, count));
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                int from = Math.Max(0, first), end = (int)Math.Min(_index.BlockCount, first + (long)Math.Max(0, count));
                var contents = new List<string>(Math.Max(0, end - from));
                if (from >= end) return contents;
                byte[] text = ReadText(from, end, out long textStart);
                for (int block = from; block < end; block++) contents.Add(DecodeBlock(text, textStart, block, appliesDisplayRules: false));     // the structure (labels, chapters) as the file writes it
                return contents;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// The lines of blocks [first, first + count) as the file writes them (note lines out, no bracket collapse, no display rules) with the tags
    /// still open from earlier lines - for an interleave view, which draws its source books with the interleave file's own display rules.
    /// </summary>
    internal IReadOnlyList<(string Content, string OpenTags)> ReadToratEmetLines(int first, int count)
    {
        lock (_readLock)
        {
            CoverKnownBlocks(first + (long)Math.Max(0, count));
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                int from = Math.Max(0, first), end = (int)Math.Min(_index.BlockCount, first + (long)Math.Max(0, count));
                var lines = new List<(string, string)>(Math.Max(0, end - from));
                if (from >= end) return lines;
                byte[] text = ReadText(from, end, out long textStart);
                for (int block = from; block < end; block++) lines.Add((DecodeBlockBytes(text, textStart, block), _table.OpenTags(block)));
                return lines;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>Host-agnostic entry: <paramref name="file"/> must be seekable; the document owns it.</summary>
    public static MarkupWindowedDocument OpenFromStream(Stream file, string displayPath, MarkupSourceKind kind, WordIndexDecision decision,
                                                        MarkupRandomAccessIndex? cachedIndex, long sourceLength, long sourceLastWriteTicksUtc,
                                                        IProgress<WordDocumentIndexProgress>? progress = null, CancellationToken cancellation = default)
    {
        MarkupRandomAccessIndex index = cachedIndex is not null && cachedIndex.Kind == kind && cachedIndex.MatchesSource(sourceLength, sourceLastWriteTicksUtc)
            ? cachedIndex
            : kind switch
            {
                MarkupSourceKind.PlainText => MarkupRandomAccessIndexBuilder.BuildPlainText(file, sourceLength, sourceLastWriteTicksUtc, progress, cancellation, ToratEmetPathRule.Applies(displayPath), displayPath),
                _ => MarkupRandomAccessIndexBuilder.BuildWebArchive(file, sourceLength, sourceLastWriteTicksUtc, progress, cancellation),
            };
        return new MarkupWindowedDocument(displayPath, file, index, null, decision, sidecarPathToSave: null);
    }

    /// <summary>
    /// Returns once the first blocks are known (MHTML: and the 64 KB of body text the direction is read from); the rest of the
    /// index is fed by <see cref="ScanAhead"/>.
    /// </summary>
    private static MarkupWindowedDocument OpenOnDemand(Stream file, string displayPath, MarkupSourceKind kind, WordIndexDecision decision, long sourceLength,
                                                       long sourceLastWriteTicksUtc, IProgress<WordDocumentIndexProgress>? progress,
                                                       CancellationToken cancellation, string sidecarPathToSave)
    {
        var builder = new MarkupIncrementalIndexBuilder(kind, file, sourceLength, sourceLastWriteTicksUtc, progress, cancellation,
                                                        isToratEmetByPath: kind == MarkupSourceKind.PlainText && ToratEmetPathRule.Applies(displayPath), sourcePath: displayPath);
        builder.AdvanceUntilKnown(OnDemandFirstBlockCount);
        while (!builder.HasDirectionSample) builder.AdvanceUntilKnown(builder.KnownBlockCount + 1);
        if (builder.IsEveryBlockKnown)
        {
            MarkupRandomAccessIndex whole = builder.Complete();
            try { whole.Save(sidecarPathToSave); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }
            // a short text: the pass is complete already; it is kept (its held bytes, at most the 256 KB open hold) until the first
            // read, so a reader taking the whole text in order reads it from there and not from the file again
            return new MarkupWindowedDocument(displayPath, file, whole, null, decision, sidecarPathToSave: null) { _completedPass = builder, _isBuiltThisOpen = true };
        }
        builder.ClearCancellation();       // the open's cancellation stops the open only; later steps run under the host's own calls
        return new MarkupWindowedDocument(displayPath, file, builder.CreatePartialIndex(), builder, decision, sidecarPathToSave) { _isBuiltThisOpen = true };
    }

    private MarkupWindowedDocument(string filePath, Stream file, MarkupRandomAccessIndex index, MarkupIncrementalIndexBuilder? builder,
                                   WordIndexDecision decision, string? sidecarPathToSave)
    {
        FilePath = filePath;
        _file = file;
        _builder = builder;
        _sidecarPathToSave = sidecarPathToSave;
        _indexField = index;
        _tableField = new MarkupCompactBlockTable(index, file);
        _encoding = MarkupTextEncoding.FromCodePage(index.CodePage);
        Decision = decision;
        IsRightToLeft = index.IsRightToLeft;
        _webArchiveStylesheet = index.DocumentCss.Length == 0 ? WebArchiveStylesheet.Empty : WebArchiveStylesheet.ParseShared(index.DocumentCss);
        Stylesheet = WordDocumentHtmlStylesheet.Build(new WordRunFormatting(), index.IsRightToLeft)
                     // a web page's cell: its width and height leave the margins out, as in a browser (paged-view PAGED_FLOW_CSS; a Word document's hold them)
                     + "\n.word-document { --cell-sizing: content-box; --cell-margins: 1pt 4pt; }"
                     + "\n.word-document .text-line { white-space: pre-wrap; overflow-wrap: anywhere; min-height: 1em; }"
                     + "\n.word-document .image-placeholder { color: #999; font-style: italic; }\n"
                     + (index.ToratEmet is not null ? ToratEmetFormat.Stylesheet : index.Kind == MarkupSourceKind.PlainText ? MarkupBlockRenderer.PlainTextHeadingStylesheet : "")
                     + (_webArchiveStylesheet.RootCss.Length > 0 ? "\n.word-document { " + _webArchiveStylesheet.RootCss + " }\n" : "")
                     + _webArchiveStylesheet.PseudoElementCss;
    }

    /// <summary>A web archive's head sheet, checked and parsed once; its rules become each element's inline style (MarkupBlockRenderer.Render).</summary>
    private readonly WebArchiveStylesheet _webArchiveStylesheet;

    public int EstimatedTextLength(int blockIndex)
    {
        lock (_readLock) return _table.KnownTextLength(blockIndex) ?? _index.EstimatedTextLength(blockIndex);
    }

    /// <summary>A block's text range (text coordinates) and the element stack open at its start - rescanned from its span.</summary>
    public long BlockStartOf(int blockIndex) => WithTable(() => _table.BlockStart(blockIndex));
    public long BlockEndOf(int blockIndex) => WithTable(() => _table.BlockEnd(blockIndex));
    public string OpenTagsOf(int blockIndex) => WithTable(() => _table.OpenTags(blockIndex));
    public int StackIdOf(int blockIndex) => WithTable(() => _table.StackId(blockIndex));

    private T WithTable<T>(Func<T> read)
    {
        lock (_readLock)
        {
            try { return read(); }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The notes search, apart from the blocks' (see <see cref="IWordWindowedDocument.SearchNotes"/>).</summary>
    public WordDocumentSearchBatch SearchNotes(string query, WordDocumentSearchOptions options, int fromNote, int maxNotesToScan)
        => WordDocumentNoteSearch.Search(this, query, options, fromNote, maxNotesToScan);

    /// <summary>
    /// Scans blocks [fromBlock, fromBlock + maxBlocksToScan) with one read of their bytes (an MHTML decode from the first
    /// block's resume point). A .txt line is matched as its characters; an MHTML block is HTML, walked exactly as the
    /// app's search walks a line's HTML (tags skipped, an entity one character). No rendering; nothing kept.
    /// </summary>
    public WordDocumentSearchBatch Search(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan)
        => ((IWordDocumentSearchScan)this).ScanBlocks(new WordDocumentSearchMatcher(query, options), fromBlock, maxBlocksToScan);

    /// <summary>The product block scan, shared with <see cref="WordDocumentText"/> (one text path, <see cref="IWordDocumentSearchScan"/>).</summary>
    WordDocumentSearchBatch IWordDocumentSearchScan.ScanBlocks(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan)
        => SearchWith(matcher, fromBlock, maxBlocksToScan);

    /// <summary>The same scan with a caller's matcher (<see cref="WordDocumentText"/> captures the text through it).</summary>
    internal WordDocumentSearchBatch SearchWith(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan)
    {
        if (matcher.IsEmpty) return WordDocumentSearchBatch.Nothing;
        fromBlock = Math.Max(0, fromBlock);
        lock (_readLock)
        {
            long wantedEnd = fromBlock + (long)Math.Max(1, maxBlocksToScan);
            if (_followsPass && (_builder ?? _completedPass) is { } following && TryScanFollowingPass(following, matcher, fromBlock, (int)Math.Min(int.MaxValue, wantedEnd)) is { } followed) return followed;
            // the scan extends the index as far as asked (IWordWindowedDocument): without it a batch past the known blocks
            // returns no progress and GetText loops forever on a document still indexing
            if (_builder is { } builder && builder.KnownBlockCount < wantedEnd)
                ScanAhead((int)Math.Min(int.MaxValue, wantedEnd - builder.KnownBlockCount));
            CoverKnownBlocks(wantedEnd);
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try
            {
                int end = (int)Math.Min(_index.BlockCount, (long)fromBlock + Math.Max(1, maxBlocksToScan));
                var hits = new List<int>();
                var counts = new List<int>();
                var provisional = new SortedSet<int>();   // shown text that used an end not indexed yet (RenderBlocks' IsProvisional)
                if (fromBlock < end)
                {
                    byte[] text;
                    long textStart;
                    // the index was built by this open: its pass read these bytes already - a known re-read (IndexWithText counts it)
                    using (_isBuiltThisOpen ? WordDocumentRereads.Reread() : WordDocumentRereads.Pass()) text = ReadText(fromBlock, end, out textStart);     // a kept index: the one read
                    for (int block = fromBlock; block < end; block++)
                        FeedSearchBlock(matcher, block, DecodeBlock(text, textStart, block), () => _table.OpenTags(block), () => _table.Structure(block), () => NextBlockOf(block), hits, counts, provisional);
                }
                return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromBlock), isIndexComplete: _builder is null, _index.BlockCount, provisional);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    private bool _followsPass;
    private MarkupIncrementalIndexBuilder? _completedPass;    // a short text's pass, complete at the open: held for the first reading
    private bool _isBuiltThisOpen;                            // the index was built by this open (not loaded from a sidecar)

    /// <summary>Set by <see cref="WordDocumentIndexing.IndexWithText"/> for its reading: search batches read through the pass (it holds
    /// each batch's bytes); cleared after it, so a viewer's search never makes the pass hold anything.</summary>
    bool IWordDocumentFollowsIndexPass.FollowsIndexPass
    {
        get { lock (_readLock) return _followsPass; }
        set
        {
            lock (_readLock)
            {
                _followsPass = value;
                if (!value && _builder is { } builder) builder.RetainFrom = int.MaxValue;
                if (!value) _completedPass = null;
            }
        }
    }

    /// <summary>One block's search text (one path with the drawn HTML) into the matcher.</summary>
    private void FeedSearchBlock(WordDocumentSearchMatcher matcher, int block, string content, Func<string> openTags, Func<string> structure,
                                 Func<MarkupBlockRenderer.NextBlock> next, List<int> hits, List<int> counts, SortedSet<int> provisional)
    {
        matcher.Reset();
        if (_index.ToratEmet is not null && _index.Kind == MarkupSourceKind.PlainText)
        {
            if (block > 0 || !_index.ToratEmet.HasHead) matcher.Feed(ToratEmetFormat.ShownText(content).AsSpan());     // the drawn text: a "<" or ">" that is no tag is text, as drawn     // block 0 is the hidden metadata head
        }
        else if (_index.Kind == MarkupSourceKind.PlainText) matcher.Feed(content.AsSpan());
        else
        {
            // what the block shows (one path with the drawn HTML): hidden elements out, generated content in
            var shown = new StringBuilder(content.Length);
            MarkupBlockRenderer.Render(MarkupBlockRenderer.WithStructure(openTags(), structure()), content, drawsPictures: true, _webArchiveStylesheet, next(), shown, _index.ElementEnds, out bool usedUnknownEnds);
            if (usedUnknownEnds) provisional.Add(block);
            matcher.FeedHtml(shown.ToString());
        }
        if (matcher.Count > 0) { hits.Add(block); counts.Add(matcher.Count); }
    }

    /// <summary>
    /// While the index is building: a batch read through the pass itself (one read - <see cref="WordDocumentIndexing.IndexWithText"/>).
    /// The pass keeps the batch's block values and text bytes (<see cref="MarkupIncrementalIndexBuilder.RetainFrom"/>), so neither a
    /// span rescan nor a second read of the file is needed, and no partial index is re-made. Null when the pass no longer holds the
    /// batch's first block (the caller reads the usual way).
    /// </summary>
    private WordDocumentSearchBatch? TryScanFollowingPass(MarkupIncrementalIndexBuilder builder, WordDocumentSearchMatcher matcher, int fromBlock, int wantedEnd)
    {
        if (!builder.TryRecentBlock(fromBlock, out _, out _, out _, out _) && fromBlock < builder.KnownBlockCount) return null;
        if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
        try
        {
            builder.RetainFrom = fromBlock;
            builder.AdvanceUntilKnown(wantedEnd);
            int end = Math.Min(builder.KnownBlockCount, wantedEnd);
            var hits = new List<int>();
            var counts = new List<int>();
            var provisional = new SortedSet<int>();
            if (fromBlock < end)
            {
                if (!builder.TryRecentBlock(fromBlock, out long textStart, out _, out _, out _) || !builder.TryRecentBlock(end - 1, out _, out long textEnd, out _, out _))
                    return null;
                var text = new byte[checked((int)(textEnd - textStart))];
                if (!builder.TryCopyHeld(textStart, text)) return null;     // read the usual way; the pass holds from here on
                for (int block = fromBlock; block < end; block++)
                {
                    builder.TryRecentBlock(block, out long start, out long blockEnd, out string openTags, out string structure);
                    MarkupBlockRenderer.NextBlock next = !_webArchiveStylesheet.NeedsEnds ? MarkupBlockRenderer.NextBlock.Unknown
                        : builder.TryRecentBlock(block + 1, out _, out _, out string nextTags, out _) ? MarkupBlockRenderer.NextBlockFrom(nextTags)
                        : builder.IsEveryBlockKnown && block + 1 >= builder.KnownBlockCount ? MarkupBlockRenderer.NextBlock.None : MarkupBlockRenderer.NextBlock.Unknown;
                    FeedSearchBlock(matcher, block, DecodeBlock(text, textStart, block, start, blockEnd), () => openTags, () => structure, () => next, hits, counts, provisional);
                }
            }
            builder.RetainFrom = end;
            bool isLastRead = builder.IsEveryBlockKnown && end >= builder.KnownBlockCount;
            if (ReferenceEquals(builder, _builder))
            {
                _isIndexStale = true;
                if (isLastRead) { builder.RetainFrom = int.MaxValue; CompleteIndexLocked(); }      // the last blocks read: complete
            }
            else if (isLastRead) _completedPass = null;                                           // a short text read whole
            return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromBlock), isIndexComplete: _builder is null, _builder?.KnownBlockCount ?? _index.BlockCount, provisional);
        }
        finally { _releasableFile?.Release(); }
    }

    public IReadOnlyList<WordDocumentBlockHtml> RenderBlocks(int firstBlockIndex, int count)
    {
        lock (_readLock)
        {
            _completedPass = null;            // a viewer: the short text's held pass is not needed
            CoverKnownBlocks(firstBlockIndex + (long)Math.Max(0, count));
            if (_releasableFile is not null && _releasableFile.HasSourceChanged) throw new WordDocumentSourceChangedException(FilePath);
            try { return _blockRenderGuard.Render(firstBlockIndex, count, _index.BlockCount, RenderBlocksLocked, _ => WordDocumentBlockKind.Paragraph); }
            finally { _releasableFile?.Release(); }
        }
    }

    private List<WordDocumentBlockHtml> RenderBlocksLocked(int firstBlockIndex, int count)
    {
        int first = Math.Max(0, firstBlockIndex);
        int last = Math.Min(_index.BlockCount, firstBlockIndex + Math.Max(0, count));     // exclusive
        var result = new List<WordDocumentBlockHtml>(Math.Max(0, last - first));
        if (first >= last) return result;
        byte[] text = ReadText(first, last, out long textStart);
        for (int block = first; block < last; block++)
        {
            string content = DecodeBlock(text, textStart, block);
            string openTags = _table.OpenTags(block);
            bool usedUnknownEnds = false;
            string html = _index.Kind != MarkupSourceKind.PlainText ? MarkupBlockRenderer.Render(MarkupBlockRenderer.WithStructure(openTags, _table.Structure(block)), content, drawsPictures: true, _webArchiveStylesheet, NextBlockOf(block), shown: null, _index.ElementEnds, out usedUnknownEnds)
                        : _index.ToratEmet is { } toratEmet ? (block == 0 && toratEmet.HasHead ? ToratEmetFormat.RenderHeader(toratEmet, FirstTitle(_index))
                                                                : content.Length == 0 && ToratEmetFormat.IsIndexWriteOnly(DecodeBlockBytes(text, textStart, block)) ? ToratEmetFormat.HiddenLine
                                                                : ToratEmetFormat.RenderLine(openTags, content, toratEmet.DisplayRules))
                        : MarkupBlockRenderer.RenderLine(openTags, content);
            WordDocumentBlockKind kind = content.TrimStart().StartsWith("<table", StringComparison.OrdinalIgnoreCase) ? WordDocumentBlockKind.Table : WordDocumentBlockKind.Paragraph;
            // an end the sheet needs that the index has not reached yet: drawn again once the index is final (the same refresh as notes / fields)
            result.Add(new WordDocumentBlockHtml(block, kind, html, [], IsProvisional: usedUnknownEnds && _builder is not null));
        }
        return result;
    }

    /// <summary>
    /// What the block after <paramref name="block"/> reopens (its stack's drawn depth), for the elements that end at this block's
    /// end: none after the last block of a complete index; not known while the index still grows past the known blocks.
    /// Only a sheet that has rules depending on an element's end (pseudo-elements, later-sibling pseudo-classes) asks.
    /// </summary>
    private MarkupBlockRenderer.NextBlock NextBlockOf(int block)
    {
        if (!_webArchiveStylesheet.NeedsEnds) return MarkupBlockRenderer.NextBlock.Unknown;
        if (block + 1 < _index.BlockCount) return MarkupBlockRenderer.NextBlockFrom(_table.OpenTags(block + 1));
        return _builder is null ? MarkupBlockRenderer.NextBlock.None : MarkupBlockRenderer.NextBlock.Unknown;
    }

    /// <summary>The characters of one block: its bytes, without the note lines of a Torat Emet book that lie in them (the header shows those; the scanner gave them no block).</summary>
    /// <summary>Torat Emet (never the head): runs of one bracket show one, then the book's CosmeticsType display rules - drawing, search and text all read this.
    /// Collapse first: it never touches a rule's brackets, and the rules' own output (" (" next to a "(") is drawn as the book's program draws it.</summary>
    private string DecodeBlock(byte[] text, long textStart, int block, bool appliesDisplayRules = true)
        => DecodeBlock(text, textStart, block, _table.BlockStart(block), _table.BlockEnd(block), appliesDisplayRules);

    private string DecodeBlock(byte[] text, long textStart, int block, long blockStart, long blockEnd, bool appliesDisplayRules = true)
    {
        string content = DecodeBlockBytes(text, textStart, blockStart, blockEnd);
        if (_index.ToratEmet is not { } head || _index.Kind != MarkupSourceKind.PlainText || (block == 0 && head.HasHead)) return content;
        content = ToratEmetFormat.WithoutIndexWrites(content);
        return appliesDisplayRules ? head.DisplayRules.Decode(content) : ToratEmetFormat.CollapseBracketRuns(content, head.RuleBrackets);
    }

    private string DecodeBlockBytes(byte[] text, long textStart, int block)
        => DecodeBlockBytes(text, textStart, _table.BlockStart(block), _table.BlockEnd(block));

    private string DecodeBlockBytes(byte[] text, long textStart, long blockStart, long blockEnd)
    {
        int from = (int)(blockStart - textStart);
        int length = Math.Min((int)(blockEnd - blockStart), text.Length - from);
        if (_index.ToratEmet is not { Notes.Count: > 0 } toratEmet || _index.Kind != MarkupSourceKind.PlainText || blockStart >= toratEmet.Notes[toratEmet.Notes.Count - 1].End)
            return _encoding.GetString(text, from, length);
        var content = new StringBuilder();
        int at = from, end = from + length;
        foreach (ToratEmetNote note in toratEmet.Notes)
        {
            int noteStart = (int)Math.Min(end, Math.Max(at, note.Start - textStart)), noteEnd = (int)Math.Min(end, Math.Max(at, note.End - textStart));
            if (noteEnd == noteStart) continue;
            content.Append(_encoding.GetString(text, at, noteStart - at));
            at = noteEnd;
        }
        return content.Append(_encoding.GetString(text, at, end - at)).ToString();
    }

    private static string? FirstTitle(MarkupRandomAccessIndex index)
    {
        foreach (WordDocumentHeading heading in index.Headings) if (heading.Level == 1) return heading.Text;
        return null;
    }

    /// <summary>
    /// The text bytes of blocks [first, last). The span rescans that find the blocks' bounds pass these very bytes, so they
    /// are scanned in order and copied from what the scans collected (one read). Only when the bounds were already known
    /// (a span scanned earlier and its bytes no longer held) are they read again: a plain read for .txt, a decode from the
    /// first block's resume point for MHTML.
    /// </summary>
    private byte[] ReadText(int first, int last, out long textStart)
    {
        for (int block = first; block < last; block++) _table.ScanThrough(block);   // in order: the collected range stays one piece
        textStart = _table.BlockStart(first);
        int need = checked((int)(_table.BlockEnd(last - 1) - textStart));
        var output = new byte[need];
        if (_table.TryCopyCollected(textStart, output)) return output;
        if (_index.Kind != MarkupSourceKind.WebArchive)
        {
            _file.Position = textStart;
            int total = 0;
            while (total < need)
            {
                int read = _file.Read(output, total, need - total);
                if (read <= 0) break;
                total += read;
            }
            return output;
        }

        long resume = _table.Resume(first);
        int skip = MimeTransferDecoder.SkipOf(resume);
        long encodedAt = MimeTransferDecoder.EncodedOffsetOf(resume);
        var decoder = new MimeTransferDecoder(_index.TransferEncoding);
        var encoded = new byte[ReadChunkBytes];
        var decoded = new byte[need + skip + ReadChunkBytes + 4];
        int produced = 0;
        _file.Position = encodedAt;
        while (produced < need + skip && encodedAt < _index.EncodedEnd)
        {
            int want = (int)Math.Min(encoded.Length, _index.EncodedEnd - encodedAt);
            int read = _file.Read(encoded, 0, want);
            if (read <= 0) break;
            decoder.Feed(encoded, 0, read, encodedAt, decoded, null, ref produced);
            encodedAt += read;
        }
        Buffer.BlockCopy(decoded, skip, output, 0, Math.Max(0, Math.Min(need, produced - skip)));
        return output;
    }

    public IReadOnlyList<WordDocumentHeading> Headings { get { lock (_readLock) return _index.Headings; } }
    public (int footnotes, int endnotes) NoteCounts => (0, 0);
    public IReadOnlyList<WordDocumentNoteReference> NoteReferences => [];
    public IReadOnlyList<WordDocumentNoteHtml> RenderNotes(int firstNoteIndex, int count) => [];

    public void Dispose() => _file.Dispose();
}
