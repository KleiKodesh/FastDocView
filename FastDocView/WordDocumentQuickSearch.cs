using FastDocView.Docx;
using FastDocView.Odt;
using SeekableDeflate;

namespace FastDocView;

/// <summary>
/// The first hit of a file, as a folder search needs it: where it is and the text of its paragraph / note - with NO index.
/// <para>
/// .docx family: one streaming read of the main part (the search's own byte scanner, <see cref="DocxSearchTextScanner"/>,
/// finding the block boundaries itself with the index pass's rule - every element that starts at body level begins a
/// block), stopping at the end of the first block with a hit. Nothing is built, cached or written; the file is opened
/// shared (<see cref="WordDocumentFileStream.OpenShared"/>) and closed before returning.
/// </para>
/// <para>
/// Everything the byte read cannot decide by itself goes through today's path - open + <see cref="IWordWindowedDocument.Search"/>
/// + <see cref="IWordWindowedDocument.SearchNotes"/> - so the answer is always that path's answer: a field (its shown text
/// may be computed from document state) or a SmartArt / chart drawing (text from a related part) in the blocks read up to
/// the decision; no body hit while the body references notes (the notes search reads rendered note HTML: open, notes
/// only); markup the scanner stops in; a second w:body; any other format.
/// </para>
/// </summary>
public static class WordDocumentQuickSearch
{
    private const int FallbackBlocksPerBatch = 2000;
    private const int FallbackNotesPerBatch = 500;
    private const int MaxBlockBytes = 64 << 20;   // bounded memory: a body block bigger than this is searched through the index

    /// <summary>The first hit (body first, then notes - the order of today's search), or null when the file has none.</summary>
    public static WordDocumentQuickHit? FirstHit(string filePath, string query, WordDocumentSearchOptions? options = null,
                                                 CancellationToken cancellation = default, WordIndexPolicy? policy = null)
        => Find(filePath, query, options ?? WordDocumentSearchOptions.Default, cancellation, policy).hit;

    /// <summary>How a file was answered (harness and timing).</summary>
    internal enum Route { Quick, FullOpen, NotesOnlyOpen }

    /// <summary>Why a .docx-family file went the full way (harness statistics).</summary>
    internal static string LastFallbackReason => _lastFallbackReason ?? "";

    [ThreadStatic] private static string? _lastFallbackReason;

    internal static (WordDocumentQuickHit? hit, Route route) Find(string filePath, string query, WordDocumentSearchOptions options,
                                                                   CancellationToken cancellation, WordIndexPolicy? policy)
    {
        _lastFallbackReason = null;
        if (new WordDocumentSearchMatcher(query, options).IsEmpty) return (null, Route.Quick);
        QuickOutcome outcome;
        string? reason;
        try { outcome = TryQuick(filePath, query, options, cancellation, out reason); }
        catch (OperationCanceledException) { throw; }
        catch (Exception exception) when (exception is not OperationCanceledException)
        {
            outcome = QuickOutcome.Undecided;     // the open reports what is wrong with the file, exactly as today
            reason = "quick read error: " + exception.GetType().Name;
        }
        _lastFallbackReason = reason;
        return outcome.Kind switch
        {
            QuickKind.Hit => (outcome.Hit, Route.Quick),
            QuickKind.None => (null, Route.Quick),
            QuickKind.NotesOnly => (FullSearch(filePath, query, options, cancellation, policy, bodyFirst: false), Route.NotesOnlyOpen),
            _ => (FullSearch(filePath, query, options, cancellation, policy, bodyFirst: true), Route.FullOpen),
        };
    }

    /// <summary>Today's path: open, the body search batch by batch, then the notes search; the hit's text through the search's own capture.</summary>
    internal static WordDocumentQuickHit? FullSearch(string filePath, string query, WordDocumentSearchOptions options,
                                                     CancellationToken cancellation, WordIndexPolicy? policy, bool bodyFirst = true)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(filePath, policy, cancellation: cancellation);
        if (bodyFirst)
        {
            int from = 0;
            while (true)
            {
                cancellation.ThrowIfCancellationRequested();
                WordDocumentSearchBatch batch = document.Search(query, options, from, FallbackBlocksPerBatch);
                if (batch.HitBlocks.Length > 0)
                {
                    int block = batch.HitBlocks[0];
                    return new WordDocumentQuickHit(block, -1, CaptureText(matcher => ((IWordDocumentSearchScan)document).ScanBlocks(matcher, block, 1), document is IWordDocumentSearchScan));
                }
                if (batch.ReachedEnd || batch.NextBlock < 0) break;
                from = batch.NextBlock;
            }
        }
        int fromNote = 0;
        while (true)
        {
            cancellation.ThrowIfCancellationRequested();
            WordDocumentSearchBatch batch = document.SearchNotes(query, options, fromNote, FallbackNotesPerBatch);
            if (batch.HitBlocks.Length > 0)
            {
                int note = batch.HitBlocks[0];
                int referencing = note < document.NoteReferences.Count ? document.NoteReferences[note].BlockIndex : -1;
                return new WordDocumentQuickHit(referencing, note, CaptureText(matcher => WordDocumentNoteSearch.Search(document, matcher, note, 1), true));
            }
            if (batch.ReachedEnd || batch.NextBlock < 0) return null;
            // the notes are known only as far as the index reaches, and the notes search does not extend it: with no body
            // search before it (the notes-only route) it would ask for the same notes forever - extend it, as GetNotes does
            if (batch.NextBlock == fromNote && !document.IsIndexComplete) document.ScanAhead(FallbackBlocksPerBatch);
            fromNote = batch.NextBlock;
        }
    }

    private static string CaptureText(Func<WordDocumentSearchMatcher, WordDocumentSearchBatch> scan, bool canCapture)
    {
        if (!canCapture) return "";
        WordDocumentSearchMatcher capture = WordDocumentSearchMatcher.ForTextCapture();
        WordDocumentSearchBatch batch = scan(capture);
        return batch.HitCounts.Length > 0 ? capture.CapturedText(batch.HitCounts[batch.HitCounts.Length - 1]) : "";
    }

    // ── the byte read ──

    private enum QuickKind { Hit, None, NotesOnly, Undecided }

    private readonly record struct QuickOutcome(QuickKind Kind, WordDocumentQuickHit? Hit = null)
    {
        public static readonly QuickOutcome Undecided = new(QuickKind.Undecided);
    }

    private static readonly byte[] NoteReferenceBytes = "noteReference"u8.ToArray();
    private static readonly byte[] BodyOpenBytes = "<w:body"u8.ToArray();

    private static QuickOutcome TryQuick(string filePath, string query, WordDocumentSearchOptions options, CancellationToken cancellation, out string? reason)
    {
        reason = null;
        // the format by signature, as WordWindowedDocumentOpener.DetectFormat picks it: a zip that is not OpenDocument
        if (Path.GetExtension(filePath).Equals(".txt", StringComparison.OrdinalIgnoreCase)) { reason = "not .docx"; return QuickOutcome.Undecided; }
        using FileStream file = WordDocumentFileStream.OpenShared(filePath);
        var header = new byte[2];
        if (file.Read(header, 0, 2) < 2 || header[0] != (byte)'P' || header[1] != (byte)'K') { reason = "not .docx"; return QuickOutcome.Undecided; }
        if (OdtPackage.IsOpenDocumentTextPackage(file)) { reason = "not .docx"; return QuickOutcome.Undecided; }
        DocxPackagePartNames names = DocxPackagePartNames.Resolve(file);
        ZipEntryLocation? entry = DocxRandomAccessIndexBuilder.LocateTextEntry(file, names.Document);
        if (entry is null || !(entry.IsDeflate || entry.IsStored)) { reason = "no main part"; return QuickOutcome.Undecided; }
        var cursor = new DocxEntryInflationCursor(file, entry, long.MaxValue);

        byte[] buffer = new byte[DocxEntryInflation.ChunkSize * 2];
        int length = 0;          // bytes held
        int window = 0;          // where the unread window starts (a block start once the body is found)
        bool partEnded = false;
        bool sawNoteReference = false;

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
            int lookFrom = Math.Max(0, length - NoteReferenceBytes.Length);
            length += read;
            if (!sawNoteReference && buffer.AsSpan(lookFrom, length - lookFrom).IndexOf(NoteReferenceBytes) >= 0) sawNoteReference = true;
            return true;
        }

        // the prolog: the root's open tag (its namespace declarations) and the first <w:body ...> after it
        string? rootOpenTag = null;
        while (true)
        {
            if (length > MaxBlockBytes || !ReadMore()) { reason = "no body"; return QuickOutcome.Undecided; }
            if (TryFindBody(buffer.AsSpan(0, length), out rootOpenTag, out int bodyContentStart, out bool isUndecidable))
            {
                if (isUndecidable) { reason = "prolog"; return QuickOutcome.Undecided; }
                window = bodyContentStart;
                break;
            }
            if (isUndecidable) { reason = "prolog"; return QuickOutcome.Undecided; }
        }

        var scanner = new DocxSearchTextScanner(rootOpenTag!);
        var matcher = new WordDocumentSearchMatcher(query, options);
        int nextBlock = 0;
        int hitBlock = -1;
        long hitStart = 0;       // in the buffer
        bool tainted = false;
        int windowAtFeed = 0;
        void BlockEnded(int block)
        {
            if (scanner.SawFieldMarkup || scanner.DrawingRelationshipIds.Count > 0) tainted = true;
            nextBlock = block + 1;
            if (matcher.Count > 0 && hitBlock < 0)
            {
                hitBlock = block;
                hitStart = windowAtFeed + scanner.CurrentBlockStart;
                scanner.StopRequested = true;
            }
            matcher.Reset();
        }

        while (true)
        {
            matcher.Reset();
            windowAtFeed = window;
            WordSearchBlocksResult result = scanner.FeedBodyWindow(buffer.AsSpan(window, length - window), nextBlock, matcher, BlockEnded, out long stoppedAt);
            if (result == WordSearchBlocksResult.Failed) { reason = "scanner failed"; return QuickOutcome.Undecided; }
            if (hitBlock >= 0)
            {
                if (tainted) { reason = "field or drawing"; return QuickOutcome.Undecided; }
                // Stopped: at the next block's start; Done: at the body's close tag
                int hitEnd = window + (int)stoppedAt;
                string text = BlockText(rootOpenTag!, buffer, (int)hitStart, hitEnd - (int)hitStart);
                return new QuickOutcome(QuickKind.Hit, new WordDocumentQuickHit(hitBlock, -1, text));
            }
            if (result == WordSearchBlocksResult.Done)
            {
                if (tainted) { reason = "field or drawing"; return QuickOutcome.Undecided; }
                // a second w:body (the index reads every body's children) - the rest of the part, bounded reads
                int bodyEnd = window + (int)stoppedAt;
                window = bodyEnd;
                while (true)
                {
                    if (buffer.AsSpan(window, length - window).IndexOf(BodyOpenBytes) >= 0) { reason = "second body"; return QuickOutcome.Undecided; }
                    window = Math.Max(window, length - BodyOpenBytes.Length);
                    if (!ReadMore()) break;
                }
                if (sawNoteReference) { reason = "notes"; return new QuickOutcome(QuickKind.NotesOnly); }
                return new QuickOutcome(QuickKind.None);
            }
            // NeedsMore: keep the unfinished block, read on
            window += (int)stoppedAt;
            // no block finished: double what is held before scanning again (a huge block is rescanned log n times, not per chunk);
            // a block past MaxBlockBytes (or one the scanner cannot read, which never finishes) goes the full way
            int held = length - window;
            if (held > MaxBlockBytes) { reason = "block over 64 MB or unreadable"; return QuickOutcome.Undecided; }
            if (!ReadMore()) { reason = "part ended inside the body"; return QuickOutcome.Undecided; }
            if (stoppedAt == 0) while (length - window < 2 * held && ReadMore()) { }
        }
    }

    /// <summary>The hit block's text as the search reads it (separators = line breaks).</summary>
    private static string BlockText(string rootOpenTag, byte[] buffer, int start, int length)
    {
        var capture = WordDocumentSearchMatcher.ForTextCapture();
        new DocxSearchTextScanner(rootOpenTag).Feed(buffer, start, length, capture);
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
/// A file's first hit (<see cref="WordDocumentQuickSearch.FirstHit"/>). <see cref="BlockIndex"/>: the body block
/// (for a note hit, the block whose text references the note; -1 if unknown). <see cref="NoteIndex"/>: -1 for a body hit,
/// else the note's index in <see cref="IWordWindowedDocument.NoteReferences"/>. <see cref="Text"/>: the paragraph's / note's
/// plain text as the search read it (separators as line breaks, marks and quote glyphs as written).
/// </summary>
public sealed record WordDocumentQuickHit(int BlockIndex, int NoteIndex, string Text)
{
    public bool IsNote => NoteIndex >= 0;
}
