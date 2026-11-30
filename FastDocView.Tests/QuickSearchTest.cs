using System.Collections.Concurrent;
using System.Diagnostics;

namespace FastDocView.Tests;

/// <summary>
/// The no-index first hit of a folder search (<see cref="WordDocumentQuickSearch.FirstHit"/>) against today's path (open +
/// Search + SearchNotes, first hit).
/// <list type="bullet">
/// <item><c>--quick-search &lt;list|folder&gt;...</c>: every .docx-family file, every query x match case: same hit / no hit,
/// same block (or note) index, same exception type; the quick text holds the query (matched the search's way). 0 differences.</item>
/// <item><c>--quick-search-time &lt;list|folder&gt;...</c>: total ms quick vs today's path, alternated, sequential and 2 x cores
/// parallel files (the app's folder search), and per query for the largest file.</item>
/// </list>
/// </summary>
public static class QuickSearchTest
{
    private static readonly string[] DocxFamily = [".docx", ".docm", ".dotx", ".dotm"];

    // Hebrew plain (shel), pointed (shel, bereishit), two words (et ha), English, absent, one letter (Hebrew alef, English a)
    private static readonly string[] Queries =
    [
        "של", "שֶׁל", "בְּרֵאשִׁית", "את ה",
        "the", "The", "Lorem", "zzqqxx", "a", "א",
    ];

    public static List<string> FilesOf(IEnumerable<string> listsOrFolders)
        => listsOrFolders.SelectMany(item => Directory.Exists(item)
                ? Directory.EnumerateFiles(item, "*", SearchOption.AllDirectories)
                : File.Exists(item) && DocxFamily.Contains(Path.GetExtension(item).ToLowerInvariant()) ? [item]
                : File.ReadAllLines(item).Where(line => line.Length > 0))
            .Where(path => DocxFamily.Contains(Path.GetExtension(path).ToLowerInvariant()))
            .Distinct().Order(StringComparer.Ordinal).ToList();

    private static WordIndexPolicy NewPolicy(string name) => new() { CacheDirectory = Path.Combine(TestReport.OutputDirectory, name), IndexesOnDemand = true };

    private static string Describe(Func<WordDocumentQuickHit?> run)
    {
        try { return run() is { } hit ? (hit.IsNote ? $"note {hit.NoteIndex} (block {hit.BlockIndex})" : $"block {hit.BlockIndex}") : "none"; }
        catch (Exception exception) { return "threw " + exception.GetType().Name; }
    }

    public static void Compare(List<string> files)
    {
        TestReport.Step($"Quick first hit vs open + Search + SearchNotes: {files.Count} .docx-family files x {Queries.Length} queries x match case");
        var policy = NewPolicy("quick-search-reference");
        int checks = 0, differences = 0, textMisses = 0, hits = 0;
        var routes = new ConcurrentDictionary<string, int>();
        var reasons = new ConcurrentDictionary<string, int>();
        var watch = Stopwatch.StartNew();
        int done = 0;
        // Watchdog: every 30 s, the files still being checked after 30 s (a hang names its file even if the step is killed).
        var inFlight = new ConcurrentDictionary<string, Stopwatch>();
        using var watchdog = new Timer(_ =>
        {
            foreach (var pair in inFlight.Where(pair => pair.Value.Elapsed.TotalSeconds > 30))
                Console.WriteLine($"   STUCK? {pair.Key} ({new FileInfo(pair.Key).Length / 1024} KB) running {pair.Value.Elapsed.TotalSeconds:0} s");
            Console.WriteLine($"   [watchdog] {done}/{files.Count} files, {watch.Elapsed.TotalSeconds:0} s");
        }, null, 30000, 30000);
        // Files in parallel (2 x cores, as the app's folder search); each file stays on one thread (one cache sidecar
        // writer per file). A file slower than 10 s is named, so a pathological file shows up in the log.
        Parallel.ForEach(files, new ParallelOptions { MaxDegreeOfParallelism = Environment.ProcessorCount * 2 }, path =>
        {
            var fileWatch = Stopwatch.StartNew();
            inFlight[path] = fileWatch;
            foreach (string query in Queries)
                foreach (bool matchCase in new[] { false, true })
                {
                    var options = new WordDocumentSearchOptions(MatchCase: matchCase);
                    WordDocumentQuickHit? quickHit = null;
                    string route = "";
                    string quick = Describe(() =>
                    {
                        (quickHit, WordDocumentQuickSearch.Route r) = WordDocumentQuickSearch.Find(path, query, options, default, policy);
                        route = r.ToString();
                        return quickHit;
                    });
                    string reason = WordDocumentQuickSearch.LastFallbackReason;
                    string reference = Describe(() => WordDocumentQuickSearch.FullSearch(path, query, options, default, policy));
                    Interlocked.Increment(ref checks);
                    routes.AddOrUpdate(route, 1, (_, n) => n + 1);
                    if (reason.Length > 0) reasons.AddOrUpdate(reason, 1, (_, n) => n + 1);
                    if (quick != reference)
                    {
                        Interlocked.Increment(ref differences);
                        Console.WriteLine($"   DIFF {path} [{Escaped(query)} case {matchCase}] quick {quick} ({route} {reason}) vs today {reference}");
                    }
                    if (quickHit is not null)
                    {
                        Interlocked.Increment(ref hits);
                        if (!TextHolds(quickHit.Text, query, options))
                        {
                            Interlocked.Increment(ref textMisses);
                            Console.WriteLine($"   TEXT {path} [{Escaped(query)} case {matchCase}] {quick} ({route}): \"{Shorten(quickHit.Text)}\"");
                        }
                    }
                }
            if (fileWatch.Elapsed.TotalSeconds > 10)
                Console.WriteLine($"   SLOW {path} ({new FileInfo(path).Length / 1024} KB): {fileWatch.Elapsed.TotalSeconds:0} s for {Queries.Length * 2} checks");
            inFlight.TryRemove(path, out _);
            int n = Interlocked.Increment(ref done);
            if (n % 100 == 0) Console.WriteLine($"   ... {n}/{files.Count} files, {differences} differences, {watch.Elapsed.TotalSeconds:0} s");
        });
        Console.WriteLine($"   routes: {string.Join(", ", routes.Select(pair => $"{pair.Key} {pair.Value}"))}");
        Console.WriteLine($"   why the full way: {string.Join(", ", reasons.OrderByDescending(pair => pair.Value).Select(pair => $"{pair.Key} {pair.Value}"))}");
        TestReport.Check(differences == 0, $"quick-search: same first hit as today's path ({files.Count} files, {checks} checks, {differences} differences)");
        TestReport.Check(textMisses == 0, $"quick-search: the hit's text holds the query ({hits} hits, {textMisses} misses)");
    }

    private static bool TextHolds(string text, string query, WordDocumentSearchOptions options)
    {
        var matcher = new WordDocumentSearchMatcher(query, options);
        foreach (string line in text.Split('\n'))
        {
            matcher.Separator();
            matcher.Feed(line.AsSpan());
        }
        return matcher.Count > 0;
    }

    private static string Escaped(string text) => string.Concat(text.Select(c => c < 128 ? c.ToString() : $"\\u{(int)c:X4}"));
    private static string Shorten(string text) => Escaped(text.Length > 80 ? text[..80] + "..." : text);

    /// <summary>Quick vs today's path ms, alternated in one process: sequential and 2 x cores parallel; per query for the largest file.</summary>
    public static void Time(List<string> files)
    {
        string[] timed = ["של", "zzqqxx", "בְּרֵאשִׁית"];   // frequent, absent, rare (pointed)
        var options = new WordDocumentSearchOptions(MatchCase: false);
        int parallel = Environment.ProcessorCount * 2;
        Console.WriteLine($"   {files.Count} files, {Environment.ProcessorCount} cores, parallel = {parallel}; today's path: cache folder emptied before each of its passes (a first folder search)");
        string cacheRoot = Path.Combine(TestReport.OutputDirectory, "quick-search-time");
        WordIndexPolicy FreshPolicy()
        {
            try { if (Directory.Exists(cacheRoot)) Directory.Delete(cacheRoot, true); } catch (IOException) { }
            return new WordIndexPolicy { CacheDirectory = cacheRoot, IndexesOnDemand = true };
        }

        double Pass(bool quick, string query, bool inParallel, List<string> set, WordIndexPolicy policy)
        {
            var watch = Stopwatch.StartNew();
            void One(string path)
            {
                try
                {
                    if (quick) WordDocumentQuickSearch.FirstHit(path, query, options, default, policy);
                    else WordDocumentQuickSearch.FullSearch(path, query, options, default, policy);
                }
                catch (Exception) { }
            }
            if (inParallel) Parallel.ForEach(set, new ParallelOptions { MaxDegreeOfParallelism = parallel }, One);
            else foreach (string path in set) One(path);
            return watch.Elapsed.TotalMilliseconds;
        }

        // warm-up (JIT), not counted
        foreach (string query in timed) { Pass(true, query, false, files, FreshPolicy()); Pass(false, query, false, files, FreshPolicy()); }

        foreach (bool inParallel in new[] { false, true })
            foreach (string query in timed)
            {
                var quickRounds = new List<double>(); var fullRounds = new List<double>();
                for (int round = 0; round < 3; round++)
                {
                    fullRounds.Add(Pass(false, query, inParallel, files, FreshPolicy()));
                    quickRounds.Add(Pass(true, query, inParallel, files, FreshPolicy()));
                }
                Console.WriteLine($"   {(inParallel ? "parallel  " : "sequential")} [{Escaped(query)}] today {string.Join(" / ", fullRounds.Select(ms => ms.ToString("0")))} ms"
                                  + $"  quick {string.Join(" / ", quickRounds.Select(ms => ms.ToString("0")))} ms  (best {fullRounds.Min() / Math.Max(1, quickRounds.Min()):0.0}x)");
            }

        // routes of the timed queries (how many files the quick read answered alone)
        foreach (string query in timed)
        {
            var routes = new ConcurrentDictionary<string, int>();
            foreach (string path in files)
            {
                try { routes.AddOrUpdate(WordDocumentQuickSearch.Find(path, query, options, default, FreshPolicy()).route.ToString(), 1, (_, n) => n + 1); }
                catch (Exception) { routes.AddOrUpdate("threw", 1, (_, n) => n + 1); }
            }
            Console.WriteLine($"   routes [{Escaped(query)}]: {string.Join(", ", routes.OrderBy(pair => pair.Key).Select(pair => $"{pair.Key} {pair.Value}"))}");
        }

        // the largest file alone, per query: cold (no sidecar) and warm (sidecar from the cold pass) for today's path
        string largest = files.OrderByDescending(path => new FileInfo(path).Length).First();
        Console.WriteLine($"   largest: {largest} ({new FileInfo(largest).Length / 1048576.0:0.0} MB)");
        foreach (string query in timed)
        {
            var cold = new List<double>(); var warm = new List<double>(); var quick = new List<double>();
            WordDocumentQuickHit? hit = null;
            for (int round = 0; round < 3; round++)
            {
                WordIndexPolicy policy = FreshPolicy();
                var watch = Stopwatch.StartNew();
                WordDocumentQuickSearch.FullSearch(largest, query, options, default, policy);
                cold.Add(watch.Elapsed.TotalMilliseconds);
                watch.Restart();
                WordDocumentQuickSearch.FullSearch(largest, query, options, default, policy);
                warm.Add(watch.Elapsed.TotalMilliseconds);
                watch.Restart();
                hit = WordDocumentQuickSearch.FirstHit(largest, query, options, default, policy);
                quick.Add(watch.Elapsed.TotalMilliseconds);
            }
            Console.WriteLine($"   largest [{Escaped(query)}] today cold {string.Join(" / ", cold.Select(ms => ms.ToString("0")))} ms, today warm sidecar {string.Join(" / ", warm.Select(ms => ms.ToString("0")))} ms,"
                              + $" quick {string.Join(" / ", quick.Select(ms => ms.ToString("0")))} ms; hit {(hit is null ? "none" : hit.IsNote ? "note " + hit.NoteIndex : "block " + hit.BlockIndex)}"
                              + $" ({WordDocumentQuickSearch.LastFallbackReason})");
        }
    }
}
