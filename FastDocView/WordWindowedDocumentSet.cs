using System.Diagnostics;

namespace FastDocView;

/// <summary>
/// The documents a host keeps open, by id - what a service or dev server needs around
/// <see cref="WordWindowedDocumentOpener"/>, so the host is a few lines:
/// <code>
/// using var documents = new WordWindowedDocumentSet(cacheDirectory);
/// string id = documents.Open(path);
/// var blocks = documents.Use(id, document => document.RenderBlocks(0, 50));
/// </code>
/// Every call on a document runs under that document's lock (a document is single-threaded). A document
/// nobody used for <see cref="IdleCloseAfter"/> is closed; a later call with its id, or a call after the file
/// changed on disk, throws <see cref="WordDocumentClosedException"/> and the host reopens it - quickly, because
/// the sidecar index stays in the cache directory.
/// </summary>
public sealed class WordWindowedDocumentSet : IDisposable
{
    private sealed class OpenDocument
    {
        public readonly IWordWindowedDocument Document;
        public readonly object Gate = new();
        public long LastUsedTicks = Stopwatch.GetTimestamp();
        /// <summary>Requests waiting for <see cref="Gate"/>: a long find ends its step for them (<see cref="Docx.DocxWindowedDocument.IsWaitedFor"/>).</summary>
        public int Waiting;

        public OpenDocument(IWordWindowedDocument document)
        {
            Document = document;
            if (document is Docx.DocxWindowedDocument docx) docx.IsWaitedFor = () => Volatile.Read(ref Waiting) > 0;
        }
    }

    private readonly Dictionary<string, OpenDocument> _documents = new(StringComparer.Ordinal);
    private readonly object _documentsGate = new();
    private readonly WordIndexPolicy _policy;
    private readonly Timer _idleTimer;

    public TimeSpan IdleCloseAfter { get; }

    /// <param name="cacheDirectory">Where sidecar indexes live (created if missing); shared by every process using it.</param>
    /// <param name="idleCloseAfter">Close a document unused this long (default 10 minutes).</param>
    /// <param name="policy">Index policy; its cache directory is replaced by <paramref name="cacheDirectory"/>.
    /// Default: indexes build on demand, so a first open of a big file returns after its first blocks.</param>
    public WordWindowedDocumentSet(string cacheDirectory, TimeSpan? idleCloseAfter = null, WordIndexPolicy? policy = null)
    {
        Html.WindowsFontFamilies.Begin();
        Directory.CreateDirectory(cacheDirectory);
        _policy = policy is null
            ? new WordIndexPolicy { CacheDirectory = cacheDirectory, IndexesOnDemand = true }
            : new WordIndexPolicy
            {
                CacheDirectory = cacheDirectory,
                IndexesOnDemand = policy.IndexesOnDemand,
                ForcedMode = policy.ForcedMode,
                SidecarThresholdBytes = policy.SidecarThresholdBytes,
            };
        IdleCloseAfter = idleCloseAfter ?? TimeSpan.FromMinutes(10);
        _idleTimer = new Timer(_ => CloseIdle(), null, TimeSpan.FromMinutes(1), TimeSpan.FromMinutes(1));
    }

    /// <summary>Documents open now.</summary>
    public int Count { get { lock (_documentsGate) return _documents.Count; } }

    /// <summary>The policy every open uses (its <see cref="WordIndexPolicy.IndexPathFor"/> names a file's sidecar).</summary>
    public WordIndexPolicy Policy => _policy;

    /// <summary>Opens the file and returns its new id.</summary>
    /// <param name="forcedMode">Overrides the size decision for this open (null = decide by size).</param>
    /// <param name="progress">Index-building progress, for a host that shows it.</param>
    /// <param name="cancellation">Stops the open's own work (the index pass of a format without an on-demand open, or the
    /// first blocks of one with it): the host cancels when the page closes or replaces the open before it returned.</param>
    /// <exception cref="OperationCanceledException">The open was cancelled; nothing stays open.</exception>
    public string Open(string filePath, WordIndexMode? forcedMode = null, IProgress<WordDocumentIndexProgress>? progress = null,
                       CancellationToken cancellation = default)
    {
        WordIndexPolicy policy = forcedMode is null ? _policy : new WordIndexPolicy
        {
            CacheDirectory = _policy.CacheDirectory,
            IndexesOnDemand = _policy.IndexesOnDemand,
            SidecarThresholdBytes = _policy.SidecarThresholdBytes,
            ForcedMode = forcedMode,
        };
        IWordWindowedDocument document = WordWindowedDocumentOpener.Open(filePath, policy, progress, cancellation);
        if (cancellation.IsCancellationRequested)
        {
            document.Dispose();                     // cancelled after the open's last check: the page has gone, nobody would close it
            cancellation.ThrowIfCancellationRequested();
        }
        string id = Guid.NewGuid().ToString("N");
        lock (_documentsGate) _documents[id] = new OpenDocument(document);
        return id;
    }

    /// <summary>Runs <paramref name="action"/> on the document under its lock.</summary>
    /// <exception cref="WordDocumentClosedException">The id is not open (closed, idle-closed) or the file changed on disk.</exception>
    public T Use<T>(string documentId, Func<IWordWindowedDocument, T> action)
    {
        OpenDocument? open;
        lock (_documentsGate) _documents.TryGetValue(documentId ?? "", out open);
        if (open is null) throw new WordDocumentClosedException("the document is not open");
        Interlocked.Increment(ref open.Waiting);
        bool isWaiting = true, isTaken = false;
        try
        {
            Monitor.Enter(open.Gate, ref isTaken);
            Interlocked.Decrement(ref open.Waiting);
            isWaiting = false;
            Interlocked.Exchange(ref open.LastUsedTicks, Stopwatch.GetTimestamp());
            try { return action(open.Document); }
            catch (WordDocumentSourceChangedException exception) when (open.Document is Docx.DocxWindowedDocument { HasEdits: true })
            {
                // Unsaved edits are held: the copy stays open, so nothing is lost; the host asks the user to keep this
                // version (save over the file) or take the file's.
                throw new WordDocumentChangedOutsideException("the file changed on disk while it had unsaved edits", exception);
            }
            catch (WordDocumentSourceChangedException exception)
            {
                Close(documentId!);
                throw new WordDocumentClosedException("the file changed on disk", exception);
            }
            catch (ObjectDisposedException exception)
            {
                throw new WordDocumentClosedException("the document was closed", exception);
            }
        }
        finally
        {
            if (isWaiting) Interlocked.Decrement(ref open.Waiting);
            if (isTaken) Monitor.Exit(open.Gate);
        }
    }

    public void Close(string documentId)
    {
        OpenDocument? open;
        lock (_documentsGate)
        {
            if (!_documents.TryGetValue(documentId ?? "", out open)) return;
            _documents.Remove(documentId!);
        }
        lock (open.Gate) open.Document.Dispose();
    }

    /// <summary>
    /// Closes every other open copy of the same file as <paramref name="documentId"/> that is being edited (journal
    /// attached; a copy with edits but no journal is never closed, its edits are nowhere else): one a page that reloaded or went away left behind. Its journal stays on disk with what it
    /// held unsaved (closing never deletes a non-empty journal), and the remaining copy then attaches and replays it.
    /// Read-only copies of the file stay open - other views hold them; their holders close them, or idle close does.
    /// <paramref name="documentId"/> itself is never closed. Returns how many were closed.
    /// </summary>
    /// <param name="beforeClose">Sees to it that the edits a copy holds are somewhere else too; when it throws, that copy stays open and the error goes to the caller.</param>
    public int CloseOtherEditingCopiesOf(string documentId, Action<Docx.DocxWindowedDocument>? beforeClose = null)
    {
        var others = new List<string>();
        lock (_documentsGate)
        {
            if (!_documents.TryGetValue(documentId ?? "", out OpenDocument? open)) return 0;
            string path = Path.GetFullPath(open.Document.FilePath);
            foreach (KeyValuePair<string, OpenDocument> entry in _documents)
                if (entry.Key != documentId
                    && entry.Value.Document is Docx.DocxWindowedDocument other
                    && string.Equals(Path.GetFullPath(other.FilePath), path, StringComparison.OrdinalIgnoreCase))
                    others.Add(entry.Key);
        }
        int closed = 0;
        foreach (string id in others)
        {
            OpenDocument? other;
            lock (_documentsGate) _documents.TryGetValue(id, out other);
            if (other is null) continue;
            bool editing;
            lock (other.Gate) editing = other.Document is Docx.DocxWindowedDocument { IsEditing: true };
            if (!editing) continue;
            beforeClose?.Invoke((Docx.DocxWindowedDocument)other.Document);
            Close(id);
            closed++;
        }
        return closed;
    }

    private void CloseIdle()
    {
        long now = Stopwatch.GetTimestamp();
        long idleTicks = (long)(IdleCloseAfter.TotalSeconds * Stopwatch.Frequency);
        var idle = new List<string>();
        lock (_documentsGate)
        {
            foreach (KeyValuePair<string, OpenDocument> entry in _documents)
                // a document being edited stays: its undo history and unsaved edits live in it
                if (now - Interlocked.Read(ref entry.Value.LastUsedTicks) > idleTicks && entry.Value.Document is not Docx.DocxWindowedDocument { IsEditing: true })
                    idle.Add(entry.Key);
        }
        foreach (string id in idle) Close(id);
    }

    public void CloseAll()
    {
        List<string> ids;
        lock (_documentsGate) ids = [.. _documents.Keys];
        foreach (string id in ids) Close(id);
    }

    public void Dispose()
    {
        _idleTimer.Dispose();
        CloseAll();
    }
}

/// <summary>The file changed on disk while its open copy holds unsaved edits: the copy is kept open (see <see cref="WordWindowedDocumentSet.Use"/>).</summary>
public sealed class WordDocumentChangedOutsideException(string message, Exception? inner = null) : IOException(message, inner);
/// <summary>The host must reopen the document: its id is not open (closed or idle-closed) or the file changed on disk.</summary>

public sealed class WordDocumentClosedException : IOException
{
    public WordDocumentClosedException(string message, Exception? inner = null) : base(message, inner) { }
}

/// <summary>Host helpers every service needs on top of <see cref="IWordWindowedDocument"/>.</summary>
public static class WordWindowedDocumentHostExtensions
{
    /// <summary>
    /// The version of the block index this document is read with. What a host keeps by block number (a saved page layout, a reading
    /// position) belongs to it: another version may count the blocks differently, so it goes into the name such data is saved under.
    /// </summary>
    public static int IndexFormatVersion(this IWordWindowedDocument document) => document switch
    {
        Docx.DocxWindowedDocument => Docx.DocxRandomAccessIndex.FormatVersion,
        DocBinary.DocBinaryWindowedDocument => DocBinary.DocBinaryBlockIndex.FormatVersion,
        Rtf.RtfWindowedDocument => Rtf.RtfRandomAccessIndex.FormatVersion,
        Odt.OdtWindowedDocument => Odt.OdtRandomAccessIndex.FormatVersion,
        Markup.ToratEmetInterleaveDocument => Markup.ToratEmetInterleaveAlignment.FormatVersion,
        Markup.MarkupWindowedDocument => Markup.MarkupRandomAccessIndex.FormatVersion,
        _ => throw new NotSupportedException($"{document.GetType().Name} has no index version."),
    };

    /// <summary>
    /// Extends an on-demand index by up to <paramref name="maxBlocks"/> blocks, stopping once <paramref name="timeBudget"/>
    /// is spent (checked every <paramref name="stepBlocks"/> blocks), so a host holding the document's lock never makes a
    /// screen fetch wait long. Returns <see cref="IWordWindowedDocument.KnownBlockCount"/>; the host calls again until
    /// <see cref="IWordWindowedDocument.IsIndexComplete"/>.
    /// </summary>
    public static int ScanFor(this IWordWindowedDocument document, int maxBlocks, TimeSpan timeBudget, int stepBlocks = 64)
    {
        int target = (int)Math.Min(int.MaxValue, (long)document.KnownBlockCount + Math.Max(1, maxBlocks));
        long budgetTicks = (long)(timeBudget.TotalSeconds * Stopwatch.Frequency);
        long started = Stopwatch.GetTimestamp();
        while (!document.IsIndexComplete && document.KnownBlockCount < target)
        {
            document.ScanAhead(Math.Min(stepBlocks, target - document.KnownBlockCount));
            if (Stopwatch.GetTimestamp() - started >= budgetTicks) break;
        }
        return document.KnownBlockCount;
    }

    /// <summary>
    /// The blocks as a viewer shows them: <see cref="IWordWindowedDocument.RenderBlocks"/> with every block and note HTML
    /// through <see cref="Html.WordHtmlColor.ThemeAwareMarkup"/> (explicit colours readable in a light and a dark theme).
    /// THE output path for hosts (the app's service, the dev server): render with this, never with RenderBlocks directly.
    /// The renderers themselves keep the document's plain colours - that raw output is what the fidelity harness checks
    /// against Word, and theming is a display concern applied once, here.
    /// </summary>
    public static IReadOnlyList<WordDocumentBlockHtml> RenderBlocksForDisplay(this IWordWindowedDocument document, int firstBlockIndex, int count)
        => RenderBlocksForDisplay(document, firstBlockIndex, count, withNoteBodies: true);

    /// <summary><see cref="RenderBlocksForDisplay(IWordWindowedDocument, int, int)"/>; with <paramref name="withNoteBodies"/> false each
    /// block's notes are keys only (kind, number, label, empty body: <see cref="RenderBlocks(IWordWindowedDocument, int, int, bool)"/>) -
    /// for a host whose notes pane reads the bodies through <see cref="RenderNotesForDisplay"/>.</summary>
    public static IReadOnlyList<WordDocumentBlockHtml> RenderBlocksForDisplay(this IWordWindowedDocument document, int firstBlockIndex, int count, bool withNoteBodies)
    {
        IReadOnlyList<WordDocumentBlockHtml> blocks = document.RenderBlocks(firstBlockIndex, count, withNoteBodies);
        var result = new List<WordDocumentBlockHtml>(blocks.Count);
        foreach (WordDocumentBlockHtml block in blocks)
            result.Add(block with { Html = global::FastDocView.Html.WordHtmlColor.ThemeAwareMarkup(block.Html), Notes = NotesForDisplay(block.Notes) });
        return result;
    }

    /// <summary>
    /// Blocks [first, first + count) with their notes as keys only when <paramref name="withNoteBodies"/> is false: each block's
    /// <see cref="WordDocumentBlockHtml.Notes"/> keeps every note's kind, number and label, with an empty body - for a host that
    /// shows note bodies elsewhere (a notes pane reading <see cref="IWordWindowedDocument.RenderNotes"/>) and would throw the bodies
    /// away. A format without notes, or another implementation, renders as <see cref="IWordWindowedDocument.RenderBlocks"/>.
    /// </summary>
    public static IReadOnlyList<WordDocumentBlockHtml> RenderBlocks(this IWordWindowedDocument document, int firstBlockIndex, int count, bool withNoteBodies)
        => !withNoteBodies && document is IWordDocumentRendersNoteKeys keys ? keys.RenderBlocksWithNoteKeys(firstBlockIndex, count)
                                                                             : document.RenderBlocks(firstBlockIndex, count);

    /// <summary>The notes as a viewer shows them; see <see cref="RenderBlocksForDisplay"/>.</summary>
    public static IReadOnlyList<WordDocumentNoteHtml> RenderNotesForDisplay(this IWordWindowedDocument document, int firstNoteIndex, int count)
        => NotesForDisplay(document.RenderNotes(firstNoteIndex, count));

    private static IReadOnlyList<WordDocumentNoteHtml> NotesForDisplay(IReadOnlyList<WordDocumentNoteHtml> notes)
    {
        if (notes.Count == 0) return notes;
        var result = new List<WordDocumentNoteHtml>(notes.Count);
        foreach (WordDocumentNoteHtml note in notes) result.Add(note with { Html = global::FastDocView.Html.WordHtmlColor.ThemeAwareMarkup(note.Html) });
        return result;
    }

    /// <summary>The estimated text length of every block known so far (index-time data, no file access).</summary>
    public static int[] EstimatedTextLengths(this IWordWindowedDocument document)
    {
        if (document is IWordDocumentListsTextLengths lists) return lists.EstimatedTextLengths();
        var lengths = new int[document.BlockCount];
        for (int index = 0; index < lengths.Length; index++) lengths[index] = document.EstimatedTextLength(index);
        return lengths;
    }
}

/// <summary>A format that lists every block's estimated text length in one step (else each is asked for alone, a lock and a lookup a block).</summary>
internal interface IWordDocumentListsTextLengths
{
    int[] EstimatedTextLengths();
}

/// <summary>A format that can render blocks with their notes as keys only (<see cref="WordWindowedDocumentHostExtensions.RenderBlocks(IWordWindowedDocument, int, int, bool)"/>).</summary>
internal interface IWordDocumentRendersNoteKeys
{
    IReadOnlyList<WordDocumentBlockHtml> RenderBlocksWithNoteKeys(int firstBlockIndex, int count);
}
