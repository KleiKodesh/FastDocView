using FastDocView.Docx;
using FastDocView.Odt;
using FastDocView.DocxHtml;
using SeekableDeflate;

namespace FastDocView;

/// <summary>
/// Every hit of a file, as a folder search needs it: where each is and the text of its paragraph / note - with NO index.
/// <para>
/// .docx family: one streaming read of the main part (the search's own byte scanner, <see cref="DocxSearchTextScanner"/>,
/// finding the block boundaries itself with the index pass's rule - every element that starts at body level begins a
/// block). Fields are followed in the stream (<see cref="DocxSearchFields"/> over a field context of this file: document
/// properties, variables, file name); SmartArt / chart drawings feed their related parts' text after their block, as the
/// index search does. Nothing is built, cached or written; the file is opened shared
/// (<see cref="WordDocumentFileStream.OpenShared"/>) and closed before returning.
/// </para>
/// <para>
/// Everything the stream cannot decide by itself goes through today's path - open + every <see cref="IWordWindowedDocument.Search"/>
/// batch + every <see cref="IWordWindowedDocument.SearchNotes"/> batch - so the answer is always that path's answer, decided
/// as soon as it is met (the read stops there): a note reference (the notes search reads rendered note HTML); a field that
/// reads the index (REF / PAGEREF / STYLEREF / TOC / INDEX / NOTEREF ... - any bookmark, list, heading, style or entry
/// lookup); a field still open at a block's end or a counted field (SEQ / AUTONUM / LISTNUM: the index search restores those
/// from the index at its pieces); field markup in skipped markup (the index records it, the search does not follow it);
/// markup the scanner stops in; a second w:body; any other format.
/// </para>
/// </summary>
public static class WordDocumentQuickSearch
{
    private const int FallbackBlocksPerBatch = 2000;
    private const int FallbackNotesPerBatch = 500;
    private const int MaxBlockBytes = 64 << 20;   // bounded memory: a body block bigger than this is searched through the index

    /// <summary>
    /// Every hit, in order: the body blocks, then the notes (the order and set of today's search, all batches). Hits are
    /// reported once the file is decided (a file that turns out to need the index reports today's path's hits, never a mix).
    /// </summary>
    public static void AllHits(string filePath, string query, WordDocumentSearchOptions? options, Action<WordDocumentQuickHit> onHit,
                               CancellationToken cancellation = default, WordIndexPolicy? policy = null)
    {
        foreach (WordDocumentQuickHit hit in Find(filePath, query, options ?? WordDocumentSearchOptions.Default, cancellation, policy).hits) onHit(hit);
    }

    /// <summary>How a file was answered (harness and timing).</summary>
    internal enum Route { Quick, QuickWithFieldStates, FullOpen, WarmIndex }

    /// <summary>Harness switch: false = the quick read even when the file has an index sidecar (equality checks compare the read itself).</summary>
    internal static bool UsesWarmIndex { get; set; } = true;

    /// <summary>Why a .docx-family file went the full way (harness statistics).</summary>
    internal static string LastFallbackReason => _lastFallbackReason ?? "";

    [ThreadStatic] private static string? _lastFallbackReason;

    internal static (List<WordDocumentQuickHit> hits, Route route) Find(string filePath, string query, WordDocumentSearchOptions options,
                                                                        CancellationToken cancellation, WordIndexPolicy? policy)
    {
        _lastFallbackReason = null;
        if (new WordDocumentSearchMatcher(query, options).IsEmpty) return ([], Route.Quick);
        List<WordDocumentQuickHit>? hits;
        string? reason;
        bool secondPass = false;
        // a file with its index sidecar already built: the open loads it and searches block windows, no whole-part inflate -
        // faster than this read on a large file (QuickSearchTest.Time, "largest ... today warm sidecar"); same hits (--cold-warm)
        if (UsesWarmIndex && HasIndexSidecar(filePath, policy))
        {
            _lastFallbackReason = null;
            return (FullSearch(filePath, query, options, cancellation, policy), Route.WarmIndex);
        }
        try
        {
            hits = TryQuick(filePath, query, options, cancellation, withFieldStates: false, out reason);
            // fields open across blocks / counted: read again with the index scanner alongside, for the fields open at each block
            if (hits is null && reason is FieldStateNeed or NotesNearFieldsNeed or BookmarkTextNeed or ListLabelNeed or ListContextNeed or StyleNeed or NoteMarkNeed or BookmarkNeed or SkippedFieldMarkupNeed or BookmarkListNeed or HeadingsNeed or IndexEntriesNeed)
            {
                secondPass = true;
                hits = TryQuick(filePath, query, options, cancellation, withFieldStates: true, out reason);
                if (reason is not null) reason = "with field states: " + reason;
            }
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception exception) when (exception is not OperationCanceledException)
        {
            hits = null;     // the open reports what is wrong with the file, exactly as today
            reason = "quick read error: " + exception.GetType().Name;
        }
        _lastFallbackReason = reason;
        return hits is not null ? (hits, secondPass ? Route.QuickWithFieldStates : Route.Quick) : (FullSearch(filePath, query, options, cancellation, policy), Route.FullOpen);
    }

    private static bool HasIndexSidecar(string filePath, WordIndexPolicy? policy)
    {
        try { return File.Exists((policy ?? WordIndexPolicy.Default).IndexPathFor(filePath)); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException) { return false; }
    }

    /// <summary>Today's path: open, the body search batch by batch, then the notes search batch by batch; each hit's text through the search's own capture.
    /// A block / note a batch names provisional (a field read the index while it was still being built) is searched again once the
    /// index is complete - as the book view's search does - so a first (cold) search gives the same hits as a later (warm) one.</summary>
    internal static List<WordDocumentQuickHit> FullSearch(string filePath, string query, WordDocumentSearchOptions options,
                                                          CancellationToken cancellation, WordIndexPolicy? policy)
    {
        var hits = new List<WordDocumentQuickHit>();
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(filePath, policy, cancellation: cancellation);
        bool canCapture = document is IWordDocumentSearchScan;
        int from = 0;
        WordDocumentQuickHit BodyHit(int block)
            => new(block, -1, CaptureText(matcher => ((IWordDocumentSearchScan)document).ScanBlocks(matcher, block, 1), canCapture));
        var provisionalBlocks = new List<int>();   // searched over the partial index (a field read it): searched again once it is complete
        bool anyProvisional = false;
        while (true)
        {
            cancellation.ThrowIfCancellationRequested();
            WordDocumentSearchBatch batch = document.Search(query, options, from, FallbackBlocksPerBatch);
            // a final hit's text is captured now, while the batch's blocks are still near (the window cache / inflate state):
            // captured after the whole body, every capture re-reads its block from a checkpoint (0b2c6d9: 2886 -> 3462 ms)
            int[] provisional = batch.ProvisionalBlocks;
            foreach (int block in batch.HitBlocks)
                if (provisional.Length == 0 || Array.IndexOf(provisional, block) < 0) hits.Add(BodyHit(block));
            if (provisional.Length > 0) { provisionalBlocks.AddRange(provisional); anyProvisional = true; }
            if (batch.ReachedEnd || batch.NextBlock < 0) break;
            from = batch.NextBlock;
        }
        // the body search reached its end, so the index is complete: a provisional block's text is final now
        foreach (int block in provisionalBlocks.Distinct())
        {
            cancellation.ThrowIfCancellationRequested();
            if (document.Search(query, options, block, 1).HitBlocks.Contains(block)) hits.Add(BodyHit(block));
        }
        if (anyProvisional) hits.Sort((a, b) => a.BlockIndex.CompareTo(b.BlockIndex));
        int fromNote = 0;
        var noteHits = new SortedSet<int>();
        var provisionalNotes = new List<int>();
        while (true)
        {
            cancellation.ThrowIfCancellationRequested();
            WordDocumentSearchBatch batch = document.SearchNotes(query, options, fromNote, FallbackNotesPerBatch);
            noteHits.UnionWith(batch.HitBlocks);
            provisionalNotes.AddRange(batch.ProvisionalBlocks);
            if (batch.ReachedEnd || batch.NextBlock < 0) break;
            // the notes are known only as far as the index reaches, and the notes search does not extend it - extend it, as GetNotes does
            if (batch.NextBlock == fromNote && !document.IsIndexComplete) document.ScanAhead(FallbackBlocksPerBatch);
            fromNote = batch.NextBlock;
        }
        foreach (int note in provisionalNotes)
        {
            cancellation.ThrowIfCancellationRequested();
            noteHits.Remove(note);
            if (document.SearchNotes(query, options, note, 1).HitBlocks.Contains(note)) noteHits.Add(note);
        }
        foreach (int note in noteHits)
        {
            WordDocumentNoteReference? reference = note < document.NoteReferences.Count ? document.NoteReferences[note] : null;
            // the mark as the document shows it ("3", "iv", "*"): only the note's render knows it
            string label = "";
            foreach (WordDocumentNoteHtml rendered in document.RenderNotes(note, 1)) label = rendered.Label;
            hits.Add(new WordDocumentQuickHit(reference?.BlockIndex ?? -1, note, CaptureText(matcher => WordDocumentNoteSearch.Search(document, matcher, note, 1), true))
            {
                NoteKind = reference?.Kind ?? WordDocumentNoteKind.Footnote,
                NoteLabel = label,
            });
        }
        return hits;
    }

    private static string CaptureText(Func<WordDocumentSearchMatcher, WordDocumentSearchBatch> scan, bool canCapture)
    {
        if (!canCapture) return "";
        WordDocumentSearchMatcher capture = WordDocumentSearchMatcher.ForTextCapture();
        WordDocumentSearchBatch batch = scan(capture);
        return batch.HitCounts.Length > 0 ? capture.CapturedText(batch.HitCounts[batch.HitCounts.Length - 1]) : "";
    }

    // ── the byte read ──

    private static readonly byte[] BodyOpenBytes = "<w:body"u8.ToArray();

    /// <summary>Thrown inside the stream when the file needs today's path; the reason goes to the harness.</summary>
    private sealed class NeedsIndexException(string reason) : Exception(reason);

    /// <summary>
    /// What fields and drawings read beyond the main part: the package parts (settings, properties, relationships, theme),
    /// opened on first use only, and a field context whose index lookups end the quick read.
    /// </summary>
    private sealed class FileParts(string filePath) : IDisposable
    {
        private FileStream? _stream;
        private DocxDocumentParts? _parts;
        private readonly Dictionary<string, System.Xml.Linq.XDocument?> _relatedParts = new(StringComparer.Ordinal);

        /// <summary>Set when a field asked the index (a bookmark, list, heading, style or entry lookup).</summary>
        public string? IndexNeed { get; private set; }

        public DocxDocumentParts Parts => _parts ??= new DocxDocumentParts(_stream = WordDocumentFileStream.OpenShared(filePath));

        /// <summary>The package stream the parts read (opened with them).</summary>
        public Stream Package { get { _ = Parts; return _stream!; } }

        /// <summary>With the index scanner alongside (<paramref name="bookmarks"/>): a bookmark it has met answers REF's block lookup as the
        /// finished index does (the first bookmark of the name, DocxRandomAccessIndex.BlockOfBookmark); one not met yet still needs the index.</summary>
        public Fields.WordFieldContext CreateFieldContext(DocxBodyBlockScanner? bookmarks = null)
        {
            // the field evaluator keeps a field's saved result when a lookup throws: the lookup notes the need instead, and
            // the read ends at the block's end (what the lookup returns is never used)
            T NeedsIndex<T>(string what) { IndexNeed ??= "field reads the index (" + what + ")"; return default!; }
            Fields.WordFieldContext? made = null;
            made = DocxFieldProperties.Context(() => new DocxFieldProperties(Parts.ReadPartXml, Parts.PartNames.Settings), filePath,
                name => bookmarks is null || BlockXml is null ? NeedsIndex<string?>("bookmark text")
                        : FirstBookmarkBlock(bookmarks, name) is { } block ? BookmarkText(bookmarks, Math.Min(block, Math.Max(0, bookmarks.BlockStartOffsets.Count - 1)), name, made) : null,
                new FieldLookups(name => bookmarks is null ? NeedsIndex<int?>("bookmark") : FirstBookmarkBlock(bookmarks, name) is { } block ? Math.Min(block, Math.Max(0, bookmarks.BlockStartOffsets.Count - 1)) : null,
                                 () => bookmarks is not null || NeedsIndex<bool>("bookmark list"),
                                 // a block's list label as DocxWindowedDocument's lookup reads it (the scanner's labels are the index's)
                                 (block, paragraph) => bookmarks is null ? NeedsIndex<string?>("list label")
                                        : ListLabelOf(bookmarks, block, paragraph)?.Text is { } text ? Html.WordListLabelHtml.PictureOf(text) is not null ? "\u2022" : text : null,
                                 name => bookmarks is null ? NeedsIndex<string?>("note mark") : NoteMarkOfBookmark(bookmarks, name), (styleName, from, forward) => bookmarks is null || BlockXml is null ? NeedsIndex<(int block, string text)?>("style") : StyledParagraph(bookmarks, styleName, from, forward),
                                 () => bookmarks is not null ? bookmarks.Headings : NeedsIndex<IReadOnlyList<WordDocumentHeading>>("headings"),
                                 () => bookmarks is not null ? bookmarks.IndexEntries.Select(FieldLookups.ParseEntry).ToList() : NeedsIndex<IReadOnlyList<(int block, string code)>>("index entries"),
                                 (block, paragraph) => bookmarks is null ? NeedsIndex<string?>("list context") : ListLabelOf(bookmarks, block, paragraph)?.Context,
                                 name => bookmarks is null || BlockXml is null ? NeedsIndex<int?>("bookmark's paragraph")
                                         : FirstBookmarkBlock(bookmarks, name) is { } block && Math.Min(block, Math.Max(0, bookmarks.BlockStartOffsets.Count - 1)) is var at
                                           && bookmarks.BlockKinds[at] != WordDocumentBlockKind.Paragraph && BlockXml(at) is { } element ? DocxHtml.DocxBlockParagraphs.OfBookmark(element, name) : null,
                                 (item, itemParagraph, block, paragraph) => bookmarks is null || Math.Max(item, block) >= bookmarks.BlockListStarts.Count ? NeedsIndex<string?>("list before a field")
                                         : bookmarks.ListContextBefore(item, itemParagraph, block, paragraph)));
            made.CounterAtBookmark = (counter, name) =>
            {
                if (bookmarks is null || BlockXml is null) return NeedsIndex<int?>("counter at a bookmark");
                if (FirstBookmarkBlock(bookmarks, name) is not { } found) return null;
                int block = Math.Min(found, Math.Max(0, bookmarks.BlockStartOffsets.Count - 1));
                if (BlockXml(block) is not { } element) return null;
                DocxWindowedDocument.ReadBookmark(element, name, block, bookmarks.OpenFieldsAt(block), made, out var counters);
                return counters?.ValueOf(counter);
            };
            return made;
        }

        /// <summary>With the index scanner alongside: a block's XML read through the prescan's checkpoints (REF's bookmark text,
        /// as DocxWindowedDocument.BookmarkText reads it from the finished index).</summary>
        public Func<int, System.Xml.Linq.XElement?>? BlockXml { get; set; }

        private Dictionary<(WordDocumentNoteKind kind, int id), DocxNoteReference>? _noteNumbers;
        private WordDocumentNoteNumbering? _noteNumbering;

        /// <summary>NOTEREF as DocxWindowedDocument.NoteMarkOfBookmark: the label of the first note referenced in the bookmark's
        /// block, numbered by the sections' rules over the scanner's references (the finished index's).</summary>
        private string? NoteMarkOfBookmark(DocxBodyBlockScanner scanner, string name)
        {
            if (FirstBookmarkBlock(scanner, name) is not { } found) return null;
            int block = Math.Min(found, Math.Max(0, scanner.BlockStartOffsets.Count - 1));
            List<DocxNoteReference> references = scanner.NoteReferences;
            if (_noteNumbers is null)
            {
                _noteNumbers = new();
                foreach (DocxNoteReference reference in references) _noteNumbers[(reference.Kind, reference.NoteId)] = reference;
                var firstBlocks = new List<int>(scanner.SectionLastBlocks.Count);
                for (int i = 0; i < scanner.SectionLastBlocks.Count; i++) firstBlocks.Add(i == 0 ? 0 : scanner.SectionLastBlocks[i - 1] + 1);
                _noteNumbering = new WordDocumentNoteNumbering(firstBlocks, scanner.SectionFootnoteRules, scanner.SectionEndnoteRules);
            }
            int NotesBefore(WordDocumentNoteKind kind, int at)
            {
                int low = 0, high = references.Count;
                while (low < high) { int middle = (low + high) >> 1; if (references[middle].BlockIndex < at) low = middle + 1; else high = middle; }
                for (int i = low - 1; i >= 0; i--)
                    if (references[i].Kind == kind && references[i].Number > 0) return references[i].Number;
                return 0;
            }
            foreach (DocxNoteReference first in references)
            {
                if (first.BlockIndex < block) continue;
                if (first.BlockIndex > block) break;
                if (!_noteNumbers.TryGetValue((first.Kind, first.NoteId), out DocxNoteReference numbered)) return null;
                return _noteNumbering!.Label(numbered.Kind, numbered.Number, numbered.BlockIndex, NotesBefore);
            }
            return null;
        }

        /// <summary>STYLEREF as DocxWindowedDocument.StyledParagraph finds it: the nearest block in the style (the scanner's
        /// per-block style ids are the index's), backward from a block or forward after it, its plain text.</summary>
        private (int block, string text)? StyledParagraph(DocxBodyBlockScanner scanner, string styleName, int from, bool forward)
        {
            if (Parts.Styles.StyleIdByName(styleName) is not { } styleId) return null;
            int count = scanner.BlockStartOffsets.Count;
            for (int block = forward ? from + 1 : Math.Min(from, count - 1); forward ? block < count : block >= 0; block += forward ? 1 : -1)
            {
                short id = scanner.BlockStyleIds[block];
                if (id < 0 || scanner.StyleIdTable[id] != styleId) continue;
                return BlockXml!(block) is { } element ? (block, DocxHtml.DocxBlockHtmlRenderer.PlainText(element)) : null;
            }
            return null;
        }

        private string? BookmarkText(DocxBodyBlockScanner scanner, int block, string name, Fields.WordFieldContext? context)
            => BlockXml!(block) is { } element ? DocxWindowedDocument.BookmarkTextIn(element, name, block, scanner.OpenFieldsAt(block), context) : null;

        private DocxListLabel? ListLabelOf(DocxBodyBlockScanner scanner, int block, int? paragraph)
        {
            // (the evaluator swallows a throwing lookup: the need is noted instead and ends the read)
            if (block < 0 || block >= scanner.BlockListStarts.Count) { IndexNeed ??= "field reads the index (list label past the scanner)"; return null; }
            if (paragraph is null && scanner.BlockKinds[block] != WordDocumentBlockKind.Paragraph) return null;
            return scanner.ListLabels.LabelsOf(scanner.BlockListStarts[block], scanner.ListItemsEnd(block), paragraph ?? 0, (paragraph ?? 0) + 1) is { Length: > 0 } labels ? labels[0].Label : null;
        }

        private readonly Dictionary<string, int> _firstBookmarkBlocks = new(StringComparer.Ordinal);
        private int _bookmarksRecorded;

        private int? FirstBookmarkBlock(DocxBodyBlockScanner scanner, string name)
        {
            for (; _bookmarksRecorded < scanner.BookmarkNames.Count; _bookmarksRecorded++)
                if (!_firstBookmarkBlocks.ContainsKey(scanner.BookmarkNames[_bookmarksRecorded]))
                    _firstBookmarkBlocks[scanner.BookmarkNames[_bookmarksRecorded]] = scanner.BookmarkBlocks[_bookmarksRecorded];
            return _firstBookmarkBlocks.TryGetValue(name, out int block) ? block : null;
        }

        /// <summary>A SmartArt / chart drawing's text, fed after its block's own text (DocxWindowedDocument.FeedDrawing).</summary>
        public void FeedDrawing(string relationshipId, WordDocumentSearchMatcher matcher)
        {
            if (DocxDrawingParts.SearchText(ReadRelatedPart, relationshipId, Parts.Styles.Theme) is not { Length: > 0 } text) return;
            foreach (string line in text.Split('\n'))
            {
                matcher.Separator();
                matcher.Feed(line.AsSpan());
            }
        }

        private (string Type, string PartName, System.Xml.Linq.XDocument Xml)? ReadRelatedPart(string relationshipId)
        {
            if (!Parts.RelatedParts.TryGetValue(relationshipId, out var related)) return null;
            if (!_relatedParts.TryGetValue(related.PartName, out System.Xml.Linq.XDocument? xml))
                _relatedParts[related.PartName] = xml = Parts.ReadPartXml(related.PartName);
            return xml is null ? null : (related.Type, related.PartName, xml);
        }

        private FileStream? _viewPackage;
        private Stream? _view;

        /// <summary>A seekable view of the main part over its own handle (disposed with the parts).</summary>
        public Stream OwnView(ZipEntryLocation entry, IReadOnlyList<DeflateCheckpoint> checkpoints)
            => _view = DocxEntryInflation.OpenView(_viewPackage = WordDocumentFileStream.OpenShared(filePath), entry, checkpoints);

        public void Dispose()
        {
            _stream?.Dispose();
            _view?.Dispose();
            _viewPackage?.Dispose();
        }
    }

    private const string SkippedFieldMarkupNeed = "field markup in skipped markup";
    private const string BookmarkListNeed = "field reads the index (bookmark list)";
    private const string HeadingsNeed = "field reads the index (headings)";
    private const string IndexEntriesNeed = "field reads the index (index entries)";
    private const string BookmarkNeed = "field reads the index (bookmark)";
    private const string BookmarkTextNeed = "field reads the index (bookmark text)";
    private const string NoteMarkNeed = "field reads the index (note mark)";
    private const string StyleNeed = "field reads the index (style)";
    private const string ListLabelNeed = "field reads the index (list label)";
    private const string ListContextNeed = "field reads the index (list context)";
    private const string FieldStateNeed = "field open across blocks or counted";
    private const string NotesNearFieldsNeed = "notes: note reference in a block with fields";

    /// <summary>Blocks per piece of the index search (DocxWindowedDocument.SearchPieceBlocks): it restores the fields from the index at each piece's first block.</summary>
    private const int IndexSearchPieceBlocks = 1000;

    private static List<WordDocumentQuickHit>? TryQuick(string filePath, string query, WordDocumentSearchOptions options, CancellationToken cancellation,
                                                        bool withFieldStates, out string? reason)
    {
        reason = null;
        // the format by signature, as WordWindowedDocumentOpener.DetectFormat picks it: a zip that is not OpenDocument
        if (Path.GetExtension(filePath).Equals(".txt", StringComparison.OrdinalIgnoreCase)) { reason = "not .docx"; return null; }
        using FileStream file = WordDocumentFileStream.OpenShared(filePath);
        var header = new byte[2];
        if (file.Read(header, 0, 2) < 2 || header[0] != (byte)'P' || header[1] != (byte)'K') { reason = "not .docx"; return null; }
        if (OdtPackage.IsOpenDocumentTextPackage(file)) { reason = "not .docx"; return null; }
        DocxPackagePartNames names = DocxPackagePartNames.Resolve(file);
        ZipEntryLocation? entry = DocxRandomAccessIndexBuilder.LocateTextEntry(file, names.Document);
        if (entry is null || !(entry.IsDeflate || entry.IsStored)) { reason = "no main part"; return null; }

        using var fileParts = new FileParts(filePath);
        // with field states: the index's own scanner over the same bytes gives the fields open where each block starts
        // (DocxBodyBlockScanner.OpenFieldStacks, what the index search restores)
        DocxBodyBlockScanner? indexScanner = null;
        if (withFieldStates)
        {
            DocxDocumentParts parts = fileParts.Parts;
            indexScanner = new DocxBodyBlockScanner(parts.CreateListLabeller(), parts.Styles.HeadingLevelOf, parts.Compatibility);
            // a first pass over the whole part, as the index builds it: every bookmark known (a missing one is missing), every block's fields
            // (checkpoints kept as the index keeps them: a bookmark's block is read back for REF's text)
            var prescan = new DocxEntryInflationCursor(file, entry, DocxRandomAccessIndexBuilder.DefaultCheckpointSpanBytes);
            for (int read; (read = prescan.ReadNextChunk()) > 0;)
            {
                cancellation.ThrowIfCancellationRequested();
                indexScanner.Feed(prescan.Chunk, read);
            }
            indexScanner.Finish();
            DocxBodyBlockScanner scanned = indexScanner;
            byte[] rootTagBytes = System.Text.Encoding.UTF8.GetBytes(scanned.RootOpenTag);
            string rootName = DocxXmlFragment.RootElementName(scanned.RootOpenTag);
            Stream view = fileParts.OwnView(entry, prescan.Checkpoints);
            fileParts.BlockXml = block =>
            {
                if (block < 0 || block >= scanned.BlockStartOffsets.Count || scanned.BlockKinds[block].IsControlEdge()) return null;
                long start = scanned.BlockStartOffsets[block];
                long end = block + 1 < scanned.BlockStartOffsets.Count ? scanned.BlockStartOffsets[block + 1] : scanned.BodyEndOffset;
                byte[] bytes = DocxXmlFragment.ReadRange(view, start, end);
                return DocxXmlFragment.Parse(rootTagBytes, rootName, bytes, 0, bytes.Length, $"Body block {block}");
            };
        }
        var cursor = new DocxEntryInflationCursor(file, entry, long.MaxValue);
        string? OpenFieldsAt(int block)
        {
            if (block >= indexScanner!.BlockOpenFieldIds.Count) throw new NeedsIndexException("field state: index scanner behind the read");
            return indexScanner.OpenFieldsAt(block);
        }
        byte[] buffer = new byte[DocxEntryInflation.ChunkSize * 2];
        int length = 0;          // bytes held
        int window = 0;          // where the unread window starts (a block start once the body is found)
        bool partEnded = false;

        bool ReadMore()
        {
            cancellation.ThrowIfCancellationRequested();
            if (partEnded) return false;
            if (window > 0)
            {
                Buffer.BlockCopy(buffer, window, buffer, 0, length - window);
                length -= window;
                window = 0;
            }
            int read = cursor.ReadNextChunk();
            if (read == 0) { partEnded = true; return false; }
            if (buffer.Length < length + read) Array.Resize(ref buffer, Math.Max(buffer.Length * 2, length + read));
            Buffer.BlockCopy(cursor.Chunk, 0, buffer, length, read);
            length += read;
            return true;
        }

        try
        {
            // the prolog: the root's open tag (its namespace declarations) and the first <w:body ...> after it
            string? rootOpenTag = null;
            while (true)
            {
                if (length > MaxBlockBytes || !ReadMore()) { reason = "no body"; return null; }
                if (TryFindBody(buffer.AsSpan(0, length), out rootOpenTag, out int bodyContentStart, out bool isUndecidable))
                {
                    if (isUndecidable) { reason = "prolog"; return null; }
                    window = bodyContentStart;
                    break;
                }
                if (isUndecidable) { reason = "prolog"; return null; }
            }

            Fields.WordFieldContext fieldContext = fileParts.CreateFieldContext(indexScanner);
            var fields = new DocxSearchFields(fieldContext);
            var scanner = new DocxSearchTextScanner(rootOpenTag!) { Fields = fields };
            var matcher = new WordDocumentSearchMatcher(query, options);
            var hits = new List<WordDocumentQuickHit>();
            int nextBlock = 0;
            int windowAtFeed = 0;
            int pendingHit = -1;          // a hit block whose end (the next block's start) is not known yet
            int pendingHitStart = 0;      // its start in the buffer
            List<string>? pendingDrawings = null;
            Fields.WordFieldStack? fieldsAtNextBlock = null;
            var notes = new DocxQuickNoteScan();
            int noteScanBlock = -1;       // the last block whose end is not known yet: its note references / sections are read at its end
            int noteScanStart = 0;

            void ScanNotes(int end)
            {
                if (noteScanBlock >= 0) notes.Block(noteScanBlock, buffer.AsSpan(noteScanStart, end - noteScanStart));
                noteScanBlock = -1;
            }

            void CaptureHit(int end)
            {
                int? readTo = fieldContext.CurrentBlock;
                fieldContext.CurrentBlock = pendingHit;      // its text is read when the block after it has ended: a STYLEREF in it looks from itself
                hits.Add(new WordDocumentQuickHit(pendingHit, -1, BlockText(rootOpenTag!, buffer, pendingHitStart, end - pendingHitStart, fieldContext, pendingDrawings, fileParts,
                                                                     indexScanner is null ? null : OpenFieldsAt(pendingHit))));
                fieldContext.CurrentBlock = readTo;
                pendingHit = -1;
                pendingDrawings = null;
            }

            IEnumerator<(int Block, int Level)>? headings = indexScanner?.HeadingsIn(1, int.MaxValue).GetEnumerator();       // as the index search tells its counters of them
            if (headings?.MoveNext() == false) headings = null;

            void BlockEnded(int block)
            {
                if (headings?.Current.Block == block + 1)
                {
                    fields.Heading(headings.Current.Level);
                    if (!headings.MoveNext()) headings = null;
                }
                int blockStart = windowAtFeed + (int)scanner.CurrentBlockStart;
                if (pendingHit >= 0) CaptureHit(blockStart);
                ScanNotes(blockStart);
                noteScanBlock = block;
                noteScanStart = blockStart;
                List<string>? drawings = null;
                if (scanner.DrawingRelationshipIds.Count > 0)
                {
                    drawings = new List<string>(scanner.DrawingRelationshipIds);
                    foreach (string drawing in drawings) fileParts.FeedDrawing(drawing, matcher);
                    scanner.DrawingRelationshipIds.Clear();
                }
                if (fileParts.IndexNeed is { } need) throw new NeedsIndexException(need);
                // the index scanner records fields the search does not follow there: the index's field states are needed
                if (scanner.SawSkippedFieldMarkup && indexScanner is null) throw new NeedsIndexException(SkippedFieldMarkupNeed);
                if (indexScanner is null) { if (!fields.IsFresh) throw new NeedsIndexException(FieldStateNeed); }
                else
                {
                    if ((block + 1) % IndexSearchPieceBlocks == 0) fields.Restore(OpenFieldsAt(block + 1));   // a piece of the index search starts there
                    // the streamed state where the next block starts: an unfinished block is scanned again from it
                    fieldsAtNextBlock = fields.Snapshot() ?? throw new NeedsIndexException("field state: text box open at a block end");
                }
                fieldContext.CurrentBlock = block + 1;
                nextBlock = block + 1;
                if (matcher.Count > 0)
                {
                    pendingHit = block;
                    pendingHitStart = blockStart;
                    pendingDrawings = drawings;
                }
                matcher.Reset();
            }

            while (true)
            {
                matcher.Reset();
                windowAtFeed = window;
                // the window starts at a block start: the fields are fresh there (else the read has ended), and an unfinished
                // block scanned before is scanned again from its start
                if (indexScanner is null) fields.Restore((string?)null);
                else if (fieldsAtNextBlock is null || nextBlock % IndexSearchPieceBlocks == 0) fields.Restore(OpenFieldsAt(nextBlock));
                else fields.Restore(fieldsAtNextBlock);
                scanner.DrawingRelationshipIds.Clear();
                fieldContext.CurrentBlock = nextBlock;
                WordSearchBlocksResult result = scanner.FeedBodyWindow(buffer.AsSpan(window, length - window), nextBlock, matcher, BlockEnded, out long stoppedAt);
                if (result == WordSearchBlocksResult.Failed) { reason = "scanner failed"; return null; }
                // NeedsMore: stopped at the unfinished block's start; Done: at the body's close tag
                if (pendingHit >= 0) CaptureHit(window + (int)stoppedAt);
                ScanNotes(window + (int)stoppedAt);
                if (fileParts.IndexNeed is { } need) { reason = need; return null; }
                if (result == WordSearchBlocksResult.Done)
                {
                    // a second w:body (the index reads every body's children) - the rest of the part, bounded reads
                    int bodyEnd = window + (int)stoppedAt;
                    window = bodyEnd;
                    while (true)
                    {
                        if (buffer.AsSpan(window, length - window).IndexOf(BodyOpenBytes) >= 0) { reason = "second body"; return null; }
                        window = Math.Max(window, length - BodyOpenBytes.Length);
                        if (!ReadMore()) break;
                    }
                    if (notes.References.Count == 0 && !notes.SawNoteBytes) return hits;
                    if (notes.Undecidable is { } undecidable) { reason = "notes: " + undecidable; return null; }
                    if (notes.HasNotesNearFields)
                    {
                        if (indexScanner is null) { reason = NotesNearFieldsNeed; return null; }
                        notes.UseReferences(indexScanner.NoteReferences);
                    }
                    if (!SearchNotes(fileParts, notes, indexScanner, query, options, hits, cancellation)) { reason = "notes: " + fileParts.IndexNeed; return null; }
                    return hits;
                }
                // NeedsMore: keep the unfinished block, read on
                window += (int)stoppedAt;
                // no block finished: double what is held before scanning again (a huge block is rescanned log n times, not per chunk);
                // a block past MaxBlockBytes (or one the scanner cannot read, which never finishes) goes the full way
                int held = length - window;
                if (held > MaxBlockBytes) { reason = "block over 64 MB or unreadable"; return null; }
                if (!ReadMore()) { reason = "part ended inside the body"; return null; }
                if (stoppedAt == 0) while (length - window < 2 * held && ReadMore()) { }
            }
        }
        catch (NeedsIndexException needs) { reason = needs.Message; return null; }
    }

    /// <summary>
    /// The notes, after the body: each note rendered as the notes search renders it over a complete index
    /// (<see cref="DocxQuickNoteRenderer"/>), searched and captured from that HTML. False when a note's field asked the index.
    /// </summary>
    private static bool SearchNotes(FileParts fileParts, DocxQuickNoteScan notes, DocxBodyBlockScanner? indexScanner, string query, WordDocumentSearchOptions options,
                                    List<WordDocumentQuickHit> hits, CancellationToken cancellation)
    {
        if (notes.References.Count == 0) return true;
        using var renderer = new DocxQuickNoteRenderer(fileParts.Package, fileParts.Parts, notes, fileParts.CreateFieldContext(indexScanner));
        var matcher = new WordDocumentSearchMatcher(query, options);
        for (int note = 0; note < notes.References.Count; note++)
        {
            cancellation.ThrowIfCancellationRequested();
            (string label, string html) = renderer.Render(note);
            if (fileParts.IndexNeed is not null) return false;
            matcher.Reset();
            matcher.FeedHtml(html, separatesParagraphs: true);
            if (matcher.Count == 0) continue;
            WordDocumentSearchMatcher capture = WordDocumentSearchMatcher.ForTextCapture();
            capture.FeedHtml(html, separatesParagraphs: true);
            DocxNoteReference reference = notes.References[note];
            hits.Add(new WordDocumentQuickHit(reference.BlockIndex, note, capture.Count > 0 ? capture.CapturedText(capture.Count) : "")
            {
                NoteKind = reference.Kind,
                NoteLabel = label,
            });
        }
        return true;
    }

    /// <summary>The hit block's text as the search reads it (separators = line breaks): its fields from a fresh state, then its drawings' text - as the index search captures it.</summary>
    private static string BlockText(string rootOpenTag, byte[] buffer, int start, int length, Fields.WordFieldContext fieldContext,
                                    List<string>? drawings, FileParts fileParts, string? openFields)
    {
        var capture = WordDocumentSearchMatcher.ForTextCapture();
        var fields = new DocxSearchFields(fieldContext);
        fields.Restore(openFields);
        new DocxSearchTextScanner(rootOpenTag) { Fields = fields }.Feed(buffer, start, length, capture);
        if (drawings is not null) foreach (string drawing in drawings) fileParts.FeedDrawing(drawing, capture);
        return capture.Count > 0 ? capture.CapturedText(capture.Count) : "";
    }

    /// <summary>
    /// The root element's open tag and where the first w:body's content starts. False: more bytes needed.
    /// <paramref name="isUndecidable"/>: a DOCTYPE, an empty body, or a body tag this read does not take.
    /// </summary>
    private static bool TryFindBody(ReadOnlySpan<byte> xml, out string? rootOpenTag, out int bodyContentStart, out bool isUndecidable)
    {
        rootOpenTag = null;
        bodyContentStart = 0;
        isUndecidable = false;
        int position = 0;
        if (xml.Length >= 2 && (xml[0] == 0xFE && xml[1] == 0xFF || xml[0] == 0xFF && xml[1] == 0xFE)) { isUndecidable = true; return false; }   // UTF-16
        if (xml.Length >= 3 && xml[0] == 0xEF && xml[1] == 0xBB && xml[2] == 0xBF) position = 3;
        int rootEnd;
        while (true)
        {
            int open = xml.Slice(position).IndexOf((byte)'<');
            if (open < 0 || position + open + 1 >= xml.Length) return false;
            position += open;
            if (xml[position + 1] == (byte)'?')
            {
                int close = xml.Slice(position).IndexOf("?>"u8);
                if (close < 0) return false;
                position += close + 2;
                continue;
            }
            if (xml[position + 1] == (byte)'!')
            {
                if (!xml.Slice(position).StartsWith("<!--"u8)) { isUndecidable = true; return false; }   // DOCTYPE
                int close = xml.Slice(position).IndexOf("-->"u8);
                if (close < 0) return false;
                position += close + 3;
                continue;
            }
            rootEnd = TagEnd(xml, position);
            if (rootEnd < 0) return false;
            rootOpenTag = System.Text.Encoding.UTF8.GetString(xml.Slice(position, rootEnd + 1 - position).ToArray());
            break;
        }
        int from = rootEnd + 1;
        while (true)
        {
            int at = xml.Slice(from).IndexOf(BodyOpenBytes);
            if (at < 0 || from + at + BodyOpenBytes.Length >= xml.Length) return false;
            at += from;
            byte after = xml[at + BodyOpenBytes.Length];
            if (!(after == (byte)'>' || after == (byte)'/' || WordXmlBytes.IsSpace(after))) { from = at + 1; continue; }
            int end = TagEnd(xml, at);
            if (end < 0) return false;
            if (xml[end - 1] == (byte)'/') { isUndecidable = true; return true; }   // <w:body/>
            if (xml.Slice(rootEnd + 1, at - rootEnd - 1).IndexOf("<!"u8) >= 0) { isUndecidable = true; return true; }   // a comment / CDATA before the body
            bodyContentStart = end + 1;
            return true;
        }
    }

    /// <summary>The '>' ending the tag that starts at <paramref name="start"/> (quoted values skipped); -1 when not in the bytes.</summary>
    private static int TagEnd(ReadOnlySpan<byte> xml, int start)
    {
        int cursor = start + 1;
        while (true)
        {
            int found = xml.Slice(cursor).IndexOfAny((byte)'>', (byte)'"', (byte)'\'');
            if (found < 0) return -1;
            cursor += found;
            if (xml[cursor] == (byte)'>') return cursor;
            int closeQuote = xml.Slice(cursor + 1).IndexOf(xml[cursor]);
            if (closeQuote < 0) return -1;
            cursor += 1 + closeQuote + 1;
        }
    }
}

/// <summary>
/// One hit of a file (<see cref="WordDocumentQuickSearch.AllHits"/>). <see cref="BlockIndex"/>: the body block
/// (for a note hit, the block whose text references the note; -1 if unknown). <see cref="NoteIndex"/>: -1 for a body hit,
/// else the note's index in <see cref="IWordWindowedDocument.NoteReferences"/>. <see cref="Text"/>: the paragraph's / note's
/// plain text as the search read it (separators as line breaks, marks and quote glyphs as written).
/// </summary>
public sealed record WordDocumentQuickHit(int BlockIndex, int NoteIndex, string Text)
{
    public bool IsNote => NoteIndex >= 0;
    /// <summary>A note hit: footnote or endnote.</summary>
    public WordDocumentNoteKind NoteKind { get; init; }
    /// <summary>A note hit: its mark as the document shows it ("3", "iv", "*").</summary>
    public string NoteLabel { get; init; } = "";
}
