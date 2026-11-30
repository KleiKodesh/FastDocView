// Times today's search path of one FastDocView commit on a corpus, so several commits can be compared in one job.
//   FastDocView.Tests.exe time  <label> <corpus>...   one round: warm-up, then every mode x query, parallel 2 x cores, cache emptied per pass
//   FastDocView.Tests.exe stats <label> <corpus>...   hits and provisional blocks / notes per query (cold cache)
// Modes (each a full pass over the corpus):
//   full    = WordDocumentQuickSearch.FullSearch of this commit (what the harness's "today's path" times)
//   core    = open + every Search batch + every SearchNotes batch (ScanAhead when stuck), nothing else - the same code at every commit
//   core+P  = core + each provisional block / note searched again after the end (0b2c6d9's addition)
//   core+R  = core + RenderNotes(note, 1) for each note hit (f9adf77's label)
//   core+X  = core + each hit's text captured (ScanBlocks / WordDocumentNoteSearch with a capture matcher)
using System.Collections.Concurrent;
using System.Diagnostics;
using FastDocView;

string command = args[0], label = args[1];
string[] docx = [".docx", ".docm", ".dotx", ".dotm"];
List<string> files = args.Skip(2).SelectMany(dir => Directory.EnumerateFiles(dir, "*", SearchOption.AllDirectories))
    .Where(path => docx.Contains(Path.GetExtension(path).ToLowerInvariant())).Distinct().Order(StringComparer.Ordinal).ToList();
string[] queries = ["של", "zzqqxx", "בְּרֵאשִׁית"];
var options = new WordDocumentSearchOptions(MatchCase: false);
string cacheRoot = Path.Combine(AppContext.BaseDirectory, "bench-cache");
WordIndexPolicy Fresh()
{
    try { if (Directory.Exists(cacheRoot)) Directory.Delete(cacheRoot, true); } catch (IOException) { }
    return new WordIndexPolicy { CacheDirectory = cacheRoot, IndexesOnDemand = true };
}
int parallel = Environment.ProcessorCount * 2;

// open + Search + SearchNotes; the extras switched on by the mode. Returns (hits, provisional blocks, provisional notes).
(int hits, int provBlocks, int provNotes) Core(string path, string query, WordIndexPolicy policy, bool reSearch, bool render, bool capture)
{
    using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
    var bodyHits = new SortedSet<int>(); var provBlocks = new List<int>();
    int from = 0;
    while (true)
    {
        WordDocumentSearchBatch batch = document.Search(query, options, from, 2000);
        bodyHits.UnionWith(batch.HitBlocks); provBlocks.AddRange(batch.ProvisionalBlocks);
        if (batch.ReachedEnd || batch.NextBlock < 0) break;
        from = batch.NextBlock;
    }
    if (reSearch)
        foreach (int block in provBlocks) { bodyHits.Remove(block); if (document.Search(query, options, block, 1).HitBlocks.Contains(block)) bodyHits.Add(block); }
    var noteHits = new SortedSet<int>(); var provNotes = new List<int>();
    int fromNote = 0;
    while (true)
    {
        WordDocumentSearchBatch batch = document.SearchNotes(query, options, fromNote, 500);
        noteHits.UnionWith(batch.HitBlocks); provNotes.AddRange(batch.ProvisionalBlocks);
        if (batch.ReachedEnd || batch.NextBlock < 0) break;
        if (batch.NextBlock == fromNote && !document.IsIndexComplete) document.ScanAhead(2000);
        fromNote = batch.NextBlock;
    }
    if (reSearch)
        foreach (int note in provNotes) { noteHits.Remove(note); if (document.SearchNotes(query, options, note, 1).HitBlocks.Contains(note)) noteHits.Add(note); }
    if (render) foreach (int note in noteHits) foreach (var _ in document.RenderNotes(note, 1)) { }
    if (capture)
    {
        if (document is IWordDocumentSearchScan scan)
            foreach (int block in bodyHits) scan.ScanBlocks(WordDocumentSearchMatcher.ForTextCapture(), block, 1);
        foreach (int note in noteHits) WordDocumentNoteSearch.Search(document, WordDocumentSearchMatcher.ForTextCapture(), note, 1);
    }
    return (bodyHits.Count + noteHits.Count, provBlocks.Count, provNotes.Count);
}

int errors = 0;
double Pass(string mode, string query, IReadOnlyList<string> set)
{
    WordIndexPolicy policy = Fresh();
    var watch = Stopwatch.StartNew();
    Parallel.ForEach(set, new ParallelOptions { MaxDegreeOfParallelism = parallel }, path =>
    {
        try
        {
            switch (mode)
            {
                case "full": WordDocumentQuickSearch.FullSearch(path, query, options, default, policy); break;
                case "core": Core(path, query, policy, false, false, false); break;
                case "core+P": Core(path, query, policy, true, false, false); break;
                case "core+R": Core(path, query, policy, false, true, false); break;
                case "core+X": Core(path, query, policy, false, false, true); break;
            }
        }
        catch (Exception) { Interlocked.Increment(ref errors); }
    });
    return watch.Elapsed.TotalMilliseconds;
}

string[] modes = ["full", "core", "core+P", "core+R", "core+X"];
if (command == "time")
{
    foreach (string query in queries) Pass("full", query, files.Take(300).ToList());   // JIT warm-up, not counted
    foreach (string query in queries)
        foreach (string mode in modes)
            Console.WriteLine($"TIME\t{label}\t{Esc(query)}\t{mode}\t{Pass(mode, query, files):0}");
    Console.WriteLine($"ERRORS\t{label}\t{errors}");
}
else
{
    Console.WriteLine($"{label}: {files.Count} files, {Environment.ProcessorCount} cores, parallel {parallel}");
    foreach (string query in queries)
    {
        WordIndexPolicy policy = Fresh();
        int fullHits = 0, fullNotes = 0, coreHits = 0, provBlocks = 0, provNotes = 0, filesWithProv = 0;
        var top = new ConcurrentBag<(int, string)>();
        Parallel.ForEach(files, new ParallelOptions { MaxDegreeOfParallelism = parallel }, path =>
        {
            try
            {
                var (hits, pb, pn) = Core(path, query, policy, true, false, false);
                Interlocked.Add(ref coreHits, hits); Interlocked.Add(ref provBlocks, pb); Interlocked.Add(ref provNotes, pn);
                if (pb + pn > 0) { Interlocked.Increment(ref filesWithProv); top.Add((pb + pn, Path.GetFileName(path))); }
            }
            catch (Exception) { }
        });
        policy = Fresh();
        Parallel.ForEach(files, new ParallelOptions { MaxDegreeOfParallelism = parallel }, path =>
        {
            try
            {
                var list = WordDocumentQuickSearch.FullSearch(path, query, options, default, policy);
                Interlocked.Add(ref fullHits, list.Count); Interlocked.Add(ref fullNotes, list.Count(hit => hit.IsNote));
            }
            catch (Exception) { }
        });
        Console.WriteLine($"STATS\t{label}\t{Esc(query)}\tfull hits {fullHits} (notes {fullNotes})\tcore+P hits {coreHits}\tprovisional blocks {provBlocks}, notes {provNotes}, in {filesWithProv} files"
                          + $"\ttop: {string.Join(", ", top.OrderByDescending(t => t.Item1).Take(5).Select(t => $"{t.Item2} {t.Item1}"))}");
    }
}

static string Esc(string text) => string.Concat(text.Select(c => c < 128 ? c.ToString() : $"\\u{(int)c:X4}"));
