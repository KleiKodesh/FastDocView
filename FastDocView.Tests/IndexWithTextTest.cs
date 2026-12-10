using System.Diagnostics;
using SeekableDeflate;

namespace FastDocView.Tests;

/// <summary>
/// <see cref="WordDocumentIndexing.IndexWithText"/> against the two-pass path it replaces (complete the index with
/// ScanAhead, then <see cref="WordDocumentText.ReadBlocks"/> / <see cref="WordDocumentText.ReadNotes"/> over everything):
/// the same entries (kind, index, one-line text), and what each costs - ms, peak managed heap, bytes inflated, file bytes read.
/// A second IndexWithText run reuses the kept sidecar.
/// </summary>
public static class IndexWithTextTest
{
    /// <summary>Big synthetic files of every streaming format (version suffix: bump with the generators).</summary>
    public static IEnumerable<string> SyntheticFiles()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "index-text-v1");
        Directory.CreateDirectory(folder);
        string Make(string name, Action<string> write)
        {
            string path = Path.Combine(folder, name);
            if (!File.Exists(path)) write(path);
            return path;
        }
        yield return Make("notes.docx", path => SyntheticDocxGenerator.Write(path, 150_000, noteFillerCharacters: 400));
        yield return Make("notes.rtf", path => SyntheticRtfGenerator.Write(path, 150_000));
        yield return Make("notes.odt", path => SyntheticOdtGenerator.WritePackage(path, 150_000));
        yield return Make("notes.fodt", path => SyntheticOdtGenerator.WriteFlat(path, 150_000));
        yield return Make("lines.txt", path => SyntheticMarkupGenerator.WriteText(path, 300_000, new System.Text.UTF8Encoding(false), withBom: false, "\r\n"));
        yield return Make("page.mht", path => SyntheticMarkupGenerator.WriteMhtml(path, 100_000, FastDocView.Markup.MimeTransferEncoding.QuotedPrintable));
    }

    /// <summary>
    /// Notes inside field results (a REF to a later bookmark, a dirty DATE whose result is recomputed) and fields inside notes, near
    /// the start (read by span rescans) and after 1000 paragraphs (read by the followed pass): the index pass is context-free, the
    /// search reads fields with their context - IndexWithText must give the two-pass entries all the same.
    /// </summary>
    private static void WriteFieldNotesRtf(string path)
    {
        var rtf = new System.Text.StringBuilder(@"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}");
        void FieldNotes(int round)
        {
            rtf.Append(@"\pard Before {\field{\*\fldinst REF late}{\fldrslt cached ").Append(round)
               .Append(@" {\super\chftn}{\footnote\pard\plain {\super\chftn} note inside a field result}}} after.\par");
            rtf.Append(@"\pard Plain{\super\chftn}{\footnote\pard\plain {\super\chftn} plain note {\field{\*\fldinst PAGE}{\fldrslt 7}} end} text.\par");
            rtf.Append(@"\pard Dirty {\field\flddirty{\*\fldinst DATE}{\fldrslt old{\super\chftn}{\footnote\pard {\super\chftn} dirty note}}} x\par");
            rtf.Append(@"\pard Simple{\super\chftn}{\footnote\pard {\super\chftn} simple note ").Append(round).Append(@"} y\par");
        }
        FieldNotes(1);
        for (int i = 0; i < 1000; i++) rtf.Append(@"\pard Filler paragraph ").Append(i).Append(@"\par");
        FieldNotes(2);
        rtf.Append(@"\pard {\*\bkmkstart late}Target words{\*\bkmkend late}\par}");
        File.WriteAllText(path, rtf.ToString(), System.Text.Encoding.ASCII);
    }

    public static void Run(IEnumerable<string> paths)
    {
        // always: notes in and around fields (small; the index pass is context-free, the search is not)
        string fieldNotes = Path.Combine(TestReport.OutputDirectory, "index-text-v1", "field-notes-v1.rtf");
        Directory.CreateDirectory(Path.GetDirectoryName(fieldNotes)!);
        if (!File.Exists(fieldNotes)) WriteFieldNotesRtf(fieldNotes);
        paths = paths.Append(fieldNotes);
        foreach (string path in paths)
        {
            string name = Path.GetFileName(path);
            TestReport.Step($"Index with text: {name}");
            string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-index-text");
            var policy = new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.Sidecar };
            DeleteSidecar(policy, path);
            // measured with an order-free digest of the entries (nothing kept: the heap is the readers' own)
            EntryDigest before = Measure($"{name}: two passes (ScanAhead + ReadBlocks + ReadNotes)", () => Digest(sink => TwoPasses(path, policy, sink)), () => DeleteSidecar(policy, path));
            Cost twoPasses = _last;
            DeleteSidecar(policy, path);
            EntryDigest after = Measure($"{name}: IndexWithText, new sidecar", () => Digest(sink => OnePass(path, policy, sink)), () => DeleteSidecar(policy, path));
            Cost built = _last;
            var builtRun = WordDocumentIndexing.LastRun;
            TestReport.Check(File.Exists(policy.IndexPathFor(path)), $"{name}: the sidecar is kept");
            EntryDigest reused = Measure($"{name}: IndexWithText, sidecar reused", () => Digest(sink => OnePass(path, policy, sink)));
            CheckOneRead(name, path, built, builtRun, _last, WordDocumentIndexing.LastRun);
            CheckNoteKeys(name, path, policy);
            (int differing, int notes, string firstNote) = NoteParity(path, policy);
            if (differing > 0) Console.WriteLine($"   note parity: {differing} of {notes} notes read directly differ from the rendered notes (first: {firstNote})");
            Compare(name, path, policy, "new sidecar", before, after, deleteSidecarFirst: true);
            Compare(name, path, policy, "sidecar reused", before, reused, deleteSidecarFirst: false);
        }
    }

    /// <summary>
    /// The corpus run (CI): every file of a list / folder - IndexWithText (a new sidecar, then the kept one) against the two-pass
    /// path: the same entries, or the same clear error - the same exception type - (a broken file must fail with an <see cref="IOException"/>,
    /// <see cref="InvalidDataException"/> or <see cref="NotSupportedException"/> - anything else is a crash). Progress every 100 files.
    /// </summary>
    public static void RunCorpus(string listOrFolder)
    {
        List<string> files = SearchOpenTest.FilesOf(listOrFolder).ToList();
        TestReport.Step($"Index with text, corpus: {files.Count} files");
        string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-index-text-corpus");
        var policy = new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.Sidecar };
        int same = 0, bothFailed = 0, crashes = 0, different = 0, done = 0;
        var watch = Stopwatch.StartNew();
        foreach (string path in files)
        {
            string name = Path.GetFileName(path);
            (EntryDigest? digest, Exception? error) Try(Action<Action<WordDocumentIndexTextEntry>> run)
            {
                try { return (Digest(run), null); }
                catch (Exception exception) { return (null, exception); }
            }
            static bool IsClear(Exception exception) => exception is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException;
            DeleteSidecar(policy, path);
            var before = Try(sink => TwoPasses(path, policy, sink));
            DeleteSidecar(policy, path);
            var built = Try(sink => OnePass(path, policy, sink, quiet: true));
            var reused = built.error is null ? Try(sink => OnePass(path, policy, sink, quiet: true)) : built;
            DeleteSidecar(policy, path);
            foreach ((string what, Exception? error) in new[] { ("the two-pass path", before.error), ("IndexWithText", built.error), ("IndexWithText over the kept index", reused.error) })
                if (error is not null && !IsClear(error))
                {
                    crashes++;
                    TestReport.Check(false, $"{path}: {what} crashed: {error.GetType().Name}: {error.Message}");
                }
            if (before.error is not null && built.error is not null && before.error.GetType() == built.error.GetType()) bothFailed++;
            else if (before.digest is { } expected && built.digest == expected && reused.digest == expected) same++;
            else
            {
                different++;
                TestReport.Check(false, $"{path}: IndexWithText differs from the two-pass path (two passes: {Describe(before)}; new sidecar: {Describe(built)}; kept: {Describe(reused)})");
            }
            if (++done % 100 == 0) Console.WriteLine($"   {done:N0} / {files.Count:N0} files, {watch.Elapsed.TotalSeconds:F0} s");
        }
        Console.WriteLine($"   {same:N0} identical, {bothFailed:N0} failed both ways with a clear error, {different:N0} different, {crashes:N0} crashes");
        TestReport.Check(crashes == 0 && different == 0, $"corpus: {files.Count:N0} files, no crash, IndexWithText = the two-pass path");
    }

    private static string Describe((EntryDigest? digest, Exception? error) run)
        => run.error is { } error ? error.GetType().Name : $"{run.digest!.Value.Blocks} blocks, {run.digest.Value.Notes} notes";

    /// <summary>RenderBlocksForDisplay(..., withNoteBodies: false): the same blocks and note keys (kind, number, label) as with bodies, every body empty.</summary>
    private static void CheckNoteKeys(string name, string path, WordIndexPolicy policy)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
        while (!document.IsIndexComplete) document.ScanAhead(1000);
        int count = Math.Min(document.BlockCount, 2000);
        IReadOnlyList<WordDocumentBlockHtml> full = document.RenderBlocksForDisplay(0, count);
        IReadOnlyList<WordDocumentBlockHtml> keys = document.RenderBlocksForDisplay(0, count, withNoteBodies: false);
        bool same = full.Count == keys.Count && full.Zip(keys).All(pair => pair.First.Html == pair.Second.Html
            && pair.First.Notes.Select(note => (note.Kind, note.Number, note.Label)).SequenceEqual(pair.Second.Notes.Select(note => (note.Kind, note.Number, note.Label)))
            && pair.Second.Notes.All(note => note.Html.Length == 0));
        int notes = keys.Sum(block => block.Notes.Count);
        TestReport.Check(same, $"{name}: blocks with note keys only = the full render's blocks and note keys ({notes} notes in the first {count} blocks, bodies empty)");
    }

    /// <summary>Count + order-free hash of entries (FNV-1a per entry, summed); a note's tab counts as a space (see <see cref="IsTabAsSpace"/>).</summary>
    private readonly record struct EntryDigest(long Blocks, long Notes, ulong Hash);

    private static EntryDigest Digest(Action<Action<WordDocumentIndexTextEntry>> run)
    {
        long blocks = 0, notes = 0;
        ulong sum = 0;
        run(entry =>
        {
            if (entry.Kind == WordDocumentIndexTextKind.Block) blocks++; else notes++;
            sum += EntryHash(entry);
        });
        return new EntryDigest(blocks, notes, sum);
    }

    private static ulong EntryHash(WordDocumentIndexTextEntry entry)
    {
        ulong hash = 14695981039346656037UL;
        void Mix(int value) { hash ^= (uint)value; hash *= 1099511628211UL; }
        Mix((int)entry.Kind);
        Mix(entry.Index);
        foreach (char c in entry.Text) Mix(entry.Kind == WordDocumentIndexTextKind.Note && c == '\t' ? ' ' : c);
        return hash;
    }

    private static void Compare(string name, string path, WordIndexPolicy policy, string what, EntryDigest expected, EntryDigest actual, bool deleteSidecarFirst)
    {
        string detail = "";
        if (expected != actual)
        {
            // the first difference, from kept lists (only on a failure)
            var a = new List<WordDocumentIndexTextEntry>();
            var b = new List<WordDocumentIndexTextEntry>();
            if (deleteSidecarFirst) DeleteSidecar(policy, path);
            TwoPasses(path, policy, a.Add);
            if (deleteSidecarFirst) DeleteSidecar(policy, path);
            OnePass(path, policy, b.Add);
            a = a.OrderBy(e => e.Kind).ThenBy(e => e.Index).ToList();
            b = b.OrderBy(e => e.Kind).ThenBy(e => e.Index).ToList();
            int firstDiff = -1;
            for (int i = 0; i < Math.Min(a.Count, b.Count); i++) if (a[i] != b[i] && !IsTabAsSpace(a[i], b[i])) { firstDiff = i; break; }
            detail = firstDiff < 0 ? $", counts {a.Count} / {b.Count}"
                : $", first difference at {a[firstDiff].Kind} {a[firstDiff].Index} / {b[firstDiff].Kind} {b[firstDiff].Index} (lengths {a[firstDiff].Text.Length} / {b[firstDiff].Text.Length}{Where(a[firstDiff].Text, b[firstDiff].Text)})";
        }
        TestReport.Check(expected == actual, $"{name}: {what} gives the two-pass entries ({actual.Blocks} blocks, {actual.Notes} notes{detail})");
    }

    /// <summary>What one run read: bytes inflated by index scans (cursors), by random access (checkpoint resumes), read from the file.</summary>
    private readonly record struct Cost(long Scanned, long RandomAccess, long FileRead, long HeldMisses = 0);
    private static Cost _last;



    /// <summary>
    /// The one-read proof, exact per file: what a run read = the document once + exactly the re-reads the library counted where it
    /// knowingly reads again (<see cref="WordDocumentRereads"/>: provisional blocks / notes, notes read after the pass, a batch read
    /// again for its fields, text read back after an open that completed the index at once). No allowance: any other read fails.
    /// .docx / .odt: the index scan's cursors inflate exactly the text parts / content.xml, random access only the counted re-reads, and
    /// no block read of the build missed the held bytes; files read directly (.rtf, .fodt, .txt, .mht): the file once + the counted
    /// re-reads (+ the structure reads the library counts apart: styles, settings, binary tables); .doc: the kept-index text read + the counted re-reads.
    /// </summary>
    private static void CheckOneRead(string name, string path, Cost built, (int provisionalBlocks, int capturedNotes, int notesReadAfter, long passFile, long rereadFile, long rereadInflated, long structureFile) builtRun,
                                     Cost reused, (int provisionalBlocks, int capturedNotes, int notesReadAfter, long passFile, long rereadFile, long rereadInflated, long structureFile) reusedRun)
    {
        string counted = $"{builtRun.provisionalBlocks} provisional blocks, {builtRun.notesReadAfter} notes after the pass: file {builtRun.rereadFile:N0} B, inflated {builtRun.rereadInflated:N0} B; structure {builtRun.structureFile:N0} B";
        switch (WordWindowedDocumentOpener.DetectFormat(path))
        {
            case WordWindowedDocumentOpener.WordFileFormat.Docx:
            {
                long parts;
                using (FileStream file = WordDocumentFileStream.OpenShared(path)) parts = FastDocView.Docx.DocxRandomAccessIndexBuilder.TextPartsBytes(file);
                TestReport.Check(built.HeldMisses == 0, $"{name}: every block read during the build came from the scan's held bytes ({built.HeldMisses} misses)");
                TestReport.Check(built.Scanned == parts, $"{name}: the index pass inflates every text part once ({built.Scanned:N0} = {parts:N0} bytes)");
                TestReport.Check(built.RandomAccess == builtRun.rereadInflated, $"{name}: random access = the counted re-reads ({built.RandomAccess:N0} B; {counted})");
                break;
            }
            case WordWindowedDocumentOpener.WordFileFormat.OpenDocument:
            {
                long content;
                using (FileStream file = WordDocumentFileStream.OpenShared(path)) content = FastDocView.Odt.OdtPackage.LocateContentEntry(file).UncompressedSize;
                TestReport.Check(built.Scanned == content, $"{name}: the index pass inflates content.xml once ({built.Scanned:N0} = {content:N0} bytes)");
                TestReport.Check(built.RandomAccess == builtRun.rereadInflated, $"{name}: random access = the counted re-reads ({built.RandomAccess:N0} B; {counted})");
                TestReport.Check(reused.RandomAccess <= content + reusedRun.rereadInflated, $"{name}: kept index: content.xml read once ({reused.RandomAccess:N0} bytes; re-reads {reusedRun.rereadInflated:N0} B)");
                break;
            }
            case WordWindowedDocumentOpener.WordFileFormat.RichText or WordWindowedDocumentOpener.WordFileFormat.FlatOpenDocument
                 or WordWindowedDocumentOpener.WordFileFormat.PlainText or WordWindowedDocumentOpener.WordFileFormat.WebArchive:
            {
                // every byte read is the pass's, a counted re-read or structure - exactly; the pass reads the file once (a web archive:
                // up to its HTML part's end, at most the file)
                long length = new FileInfo(path).Length;
                bool isArchive = WordWindowedDocumentOpener.DetectFormat(path) == WordWindowedDocumentOpener.WordFileFormat.WebArchive;
                TestReport.Check(built.FileRead == builtRun.passFile + builtRun.rereadFile + builtRun.structureFile,
                    $"{name}: every byte read with the index build is counted ({built.FileRead:N0} = pass {builtRun.passFile:N0} + {counted})");
                TestReport.Check(isArchive ? builtRun.passFile <= length : builtRun.passFile == length, $"{name}: the pass reads the file once ({builtRun.passFile:N0} of {length:N0} bytes)");
                TestReport.Check(reused.FileRead == reusedRun.passFile + reusedRun.rereadFile + reusedRun.structureFile,
                    $"{name}: kept index: every byte read is counted ({reused.FileRead:N0} = text {reusedRun.passFile:N0} + re-reads {reusedRun.rereadFile:N0} + structure {reusedRun.structureFile:N0})");
                TestReport.Check(reusedRun.passFile <= length, $"{name}: kept index: the text read once ({reusedRun.passFile:N0} of {length:N0} bytes)");
                break;
            }
            case WordWindowedDocumentOpener.WordFileFormat.DocBinary:
                TestReport.Check(built.FileRead == builtRun.passFile + builtRun.rereadFile + builtRun.structureFile,
                    $"{name}: every byte read with the index build is counted ({built.FileRead:N0} = pass {builtRun.passFile:N0} + {counted})");
                TestReport.Check(builtRun.passFile <= reusedRun.passFile, $"{name}: the pass reads the text once ({builtRun.passFile:N0}; the kept index's text read {reusedRun.passFile:N0})");
                break;
        }
    }

    /// <summary>
    /// The one known difference: a rendered note (the two-pass path reads notes from their HTML) keeps a tab character where the
    /// direct read - like every body block's search text - reads a space (DocxSearchTextScanner: w:tab is ' ').
    /// </summary>
    private static bool IsTabAsSpace(WordDocumentIndexTextEntry html, WordDocumentIndexTextEntry direct)
        => html.Kind == WordDocumentIndexTextKind.Note && html.Kind == direct.Kind && html.Index == direct.Index
           && html.Text.Replace('\t', ' ') == direct.Text;

    /// <summary>Where two texts part, as code points only (no document text in the log).</summary>
    private static string Where(string a, string b)
    {
        int at = 0;
        while (at < a.Length && at < b.Length && a[at] == b[at]) at++;
        static string Codes(string text, int from) => string.Join(" ", text.Skip(Math.Max(0, from - 2)).Take(8).Select(c => ((int)c).ToString("X4")));
        return $", from char {at}: [{Codes(a, at)}] / [{Codes(b, at)}]";
    }

    private static void OnePass(string path, WordIndexPolicy policy, Action<WordDocumentIndexTextEntry> sink, bool quiet = false)
    {
        using IWordWindowedDocument document = WordDocumentIndexing.IndexWithText(path, policy, batch => { foreach (WordDocumentIndexTextEntry entry in batch.Entries) sink(entry); });
        (int provisionalBlocks, int capturedNotes, int notesReadAfter, long passFile, long rereadFile, long rereadInflated, long structureFile) = WordDocumentIndexing.LastRun;
        if (!quiet) Console.WriteLine($"   after the pass: {provisionalBlocks} provisional blocks re-read; notes {capturedNotes} captured in the pass, {notesReadAfter} read after it; pass read {passFile:N0} B; counted re-reads: file {rereadFile:N0} B, inflated {rereadInflated:N0} B; structure read {structureFile:N0} B");
    }

    /// <summary>
    /// The two-pass reference: complete the index (OpenWithKeptIndex), then every block (ReadBlocks) and every note - read with the
    /// same note reader IndexWithText uses (ReadNoteTexts: the note's own text, no HTML), or with <paramref name="renderedNotes"/> the
    /// rendered note (ReadNotes, the host's path before IndexWithText; compared apart: <see cref="NoteParity"/>).
    /// </summary>
    private static void TwoPasses(string path, WordIndexPolicy policy, Action<WordDocumentIndexTextEntry> sink, bool renderedNotes = false)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
        while (!document.IsIndexComplete) document.ScanAhead(1000);
        for (int from = 0; ;)
        {
            WordDocumentTextBatch batch = WordDocumentText.ReadBlocks(document, from, 1000);
            foreach (WordDocumentEntryText entry in batch.Entries) Add(sink, WordDocumentIndexTextKind.Block, entry);
            if (batch.ReachedEnd || batch.Next < 0 || batch.Next <= from) break;
            from = batch.Next;
        }
        for (int first = 0; first < document.NoteReferences.Count; first += 200)
            foreach (WordDocumentEntryText entry in (renderedNotes ? WordDocumentText.ReadNotes(document, first, 200) : WordDocumentText.ReadNoteTexts(document, first, 200)).Entries)
                Add(sink, WordDocumentIndexTextKind.Note, entry);
    }

    /// <summary>
    /// How the notes read directly (no HTML) compare with the rendered notes (the host's text before): the count of notes whose text
    /// differs beyond a tab drawn as a space, and the first one as code points. Informational: the direct reader follows the
    /// format's search rules (as every body block does), the rendered note shows what the notes pane draws (list labels, collapsed
    /// white space, a mark drawn once).
    /// </summary>
    private static (int differing, int notes, string first) NoteParity(string path, WordIndexPolicy policy)
    {
        var direct = new List<WordDocumentIndexTextEntry>();
        var rendered = new List<WordDocumentIndexTextEntry>();
        TwoPasses(path, policy, entry => { if (entry.Kind == WordDocumentIndexTextKind.Note) direct.Add(entry); });
        TwoPasses(path, policy, entry => { if (entry.Kind == WordDocumentIndexTextKind.Note) rendered.Add(entry); }, renderedNotes: true);
        var byIndex = rendered.ToDictionary(entry => entry.Index);
        int differing = 0;
        string first = "";
        foreach (WordDocumentIndexTextEntry entry in direct)
        {
            if (byIndex.Remove(entry.Index, out WordDocumentIndexTextEntry html) && IsTabAsSpace(html, entry) || byIndex.Count >= 0 && html == entry) continue;
            if (differing++ == 0) first = $"note {entry.Index}{Where(html.Text ?? "", entry.Text)}";
        }
        differing += byIndex.Count;
        return (differing, Math.Max(direct.Count, rendered.Count), first);
    }

    private static void Add(Action<WordDocumentIndexTextEntry> sink, WordDocumentIndexTextKind kind, WordDocumentEntryText entry)
    {
        string line = WordDocumentText.ToIndexLine(entry.Text);
        if (line.Length > 0) sink(new WordDocumentIndexTextEntry(kind, entry.Index, line));
    }

    private static void DeleteSidecar(WordIndexPolicy policy, string path)
    {
        string sidecar = policy.IndexPathFor(path);
        if (File.Exists(sidecar)) File.Delete(sidecar);
    }

    /// <summary>Runs <paramref name="action"/> twice - timed alone, then with the live-heap sampler (its forced collections would
    /// inflate the time) - after <paramref name="prepare"/> each time; bytes are counted on the timed run.</summary>
    private static T Measure<T>(string what, Func<T> action, Action? prepare = null)
    {
        prepare?.Invoke();
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        long baseline = GC.GetTotalMemory(true), peak = baseline;
        long misses = FastDocView.Docx.DocxIncrementalIndexBuilder.ProcessHeldMisses;
        long scanned = FastDocView.Docx.DocxEntryInflationCursor.ProcessBytesInflated, inflated = DeflateRandomAccessStream.ProcessBytesInflated, read = WordDocumentFileStream.ProcessBytesRead;
        var watch = Stopwatch.StartNew();
        T result = action();
        watch.Stop();
        _last = new Cost(FastDocView.Docx.DocxEntryInflationCursor.ProcessBytesInflated - scanned, DeflateRandomAccessStream.ProcessBytesInflated - inflated, WordDocumentFileStream.ProcessBytesRead - read,
                         FastDocView.Docx.DocxIncrementalIndexBuilder.ProcessHeldMisses - misses);
        Cost cost = _last;
        prepare?.Invoke();
        GC.Collect();
        GC.WaitForPendingFinalizers();
        baseline = GC.GetTotalMemory(true);
        peak = baseline;
        using var stop = new CancellationTokenSource();
        // live heap (a full collection per sample, every 100 ms): what the readers hold, not the garbage between collections
        var sampler = new Thread(() => { while (!stop.IsCancellationRequested) { long now = GC.GetTotalMemory(true); if (now > peak) peak = now; Thread.Sleep(100); } }) { IsBackground = true };
        sampler.Start();
        action();
        stop.Cancel();
        sampler.Join();
        _last = cost;
        Console.WriteLine($"   {what}: {watch.ElapsedMilliseconds:N0} ms, peak live heap +{(peak - baseline) / 1048576.0:F1} MB, "
                          + $"inflated by the index scan {cost.Scanned / 1048576.0:F1} MB + random access {cost.RandomAccess / 1048576.0:F1} MB, file read {cost.FileRead / 1048576.0:F1} MB");
        return result;
    }
}
