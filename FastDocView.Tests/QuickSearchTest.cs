using System.Collections.Concurrent;
using System.Diagnostics;

namespace FastDocView.Tests;

/// <summary>
/// The no-index search of a folder search (<see cref="WordDocumentQuickSearch.AllHits"/>) against today's path (open +
/// every Search batch + every SearchNotes batch, each hit's text captured).
/// <list type="bullet">
/// <item><c>--quick-search &lt;list|folder&gt;...</c>: every .docx-family file, every query x match case: the same list of
/// (block | note, index) hits, the same exception type, and each hit's text equal to today's captured text. 0 differences.</item>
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

    private static string Key(WordDocumentQuickHit hit) => hit.IsNote ? $"n{hit.NoteIndex}(b{hit.BlockIndex},{hit.NoteKind},{hit.NoteLabel})" : $"b{hit.BlockIndex}";

    /// <summary>The hits as one comparable line ("threw X" for an exception) and the hits themselves.</summary>
    private static (string keys, List<WordDocumentQuickHit> hits) Describe(Func<List<WordDocumentQuickHit>> run)
    {
        try
        {
            List<WordDocumentQuickHit> hits = run();
            return (hits.Count == 0 ? "none" : string.Join(" ", hits.Select(Key)), hits);
        }
        catch (Exception exception) { return ("threw " + exception.GetType().Name, []); }
    }

    private static string FirstDifference(string a, string b)
    {
        string[] x = a.Split(' '), y = b.Split(' ');
        int i = 0;
        while (i < x.Length && i < y.Length && x[i] == y[i]) i++;
        return $"{x.Length} vs {y.Length} entries, first difference at {i}: {(i < x.Length ? x[i] : "-")} vs {(i < y.Length ? y[i] : "-")}";
    }

    public static void Compare(List<string> files, string[]? queries = null)
    {
        queries ??= Queries;
        WordDocumentQuickSearch.UsesWarmIndex = false;   // compare the read itself, also on files whose sidecar the reference pass built
        TestReport.Step($"Quick all hits vs open + every Search + SearchNotes batch: {files.Count} .docx-family files x {queries.Length} queries x match case");
        var policy = NewPolicy("quick-search-reference");
        int checks = 0, differences = 0, textDifferences = 0, hits = 0;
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
            foreach (string query in queries)
                foreach (bool matchCase in new[] { false, true })
                {
                    var options = new WordDocumentSearchOptions(MatchCase: matchCase);
                    string route = "";
                    (string quick, List<WordDocumentQuickHit> quickHits) = Describe(() =>
                    {
                        (List<WordDocumentQuickHit> found, WordDocumentQuickSearch.Route r) = WordDocumentQuickSearch.Find(path, query, options, default, policy);
                        route = r.ToString();
                        return found;
                    });
                    string reason = WordDocumentQuickSearch.LastFallbackReason;
                    (string reference, List<WordDocumentQuickHit> referenceHits) = Describe(() => WordDocumentQuickSearch.FullSearch(path, query, options, default, policy));
                    Interlocked.Increment(ref checks);
                    routes.AddOrUpdate(route, 1, (_, n) => n + 1);
                    if (reason.Length > 0) reasons.AddOrUpdate(reason, 1, (_, n) => n + 1);
                    if (quick != reference)
                    {
                        Interlocked.Increment(ref differences);
                        Console.WriteLine($"   DIFF {path} [{Escaped(query)} case {matchCase}] ({route} {reason}) {FirstDifference(quick, reference)}");
                        continue;
                    }
                    Interlocked.Add(ref hits, quickHits.Count);
                    for (int i = 0; i < quickHits.Count; i++)
                        if (quickHits[i].Text != referenceHits[i].Text)
                        {
                            Interlocked.Increment(ref textDifferences);
                            Console.WriteLine($"   TEXT {path} [{Escaped(query)} case {matchCase}] {Key(quickHits[i])} ({route} {reason}): quick \"{Shorten(quickHits[i].Text)}\" vs today \"{Shorten(referenceHits[i].Text)}\"");
                            break;
                        }
                }
            if (fileWatch.Elapsed.TotalSeconds > 10)
                Console.WriteLine($"   SLOW {path} ({new FileInfo(path).Length / 1024} KB): {fileWatch.Elapsed.TotalSeconds:0} s for {queries.Length * 2} checks");
            inFlight.TryRemove(path, out _);
            int n = Interlocked.Increment(ref done);
            if (n % 100 == 0) Console.WriteLine($"   ... {n}/{files.Count} files, {differences} differences, {watch.Elapsed.TotalSeconds:0} s");
        });
        Console.WriteLine($"   routes: {string.Join(", ", routes.Select(pair => $"{pair.Key} {pair.Value}"))}");
        Console.WriteLine($"   why the full way: {string.Join(", ", reasons.OrderByDescending(pair => pair.Value).Select(pair => $"{pair.Key} {pair.Value}"))}");
        TestReport.Check(differences == 0, $"quick-search: same hits as today's path ({files.Count} files, {checks} checks, {differences} differences)");
        TestReport.Check(textDifferences == 0, $"quick-search: every hit's text equals today's capture ({hits} hits, {textDifferences} checks with a text difference)");
    }

    /// <summary><c>--cold-warm</c>: today's path on an empty cache folder (index built while searching) and again on the
    /// finished sidecar: identical hit lists for every query x match case. Files in parallel, each with its own cache folder.</summary>
    public static void ColdWarm(List<string> files)
    {
        TestReport.Step($"Cold (index built on demand) vs warm (index sidecar) open + Search + SearchNotes: {files.Count} files x {Queries.Length} queries x match case");
        string root = Path.Combine(TestReport.OutputDirectory, "cold-warm");
        int checks = 0, differences = 0, done = 0, fileNumber = 0;
        Parallel.ForEach(files, new ParallelOptions { MaxDegreeOfParallelism = Environment.ProcessorCount * 2 }, path =>
        {
            string cache = Path.Combine(root, Interlocked.Increment(ref fileNumber).ToString());
            foreach (string query in Queries)
                foreach (bool matchCase in new[] { false, true })
                {
                    var options = new WordDocumentSearchOptions(MatchCase: matchCase);
                    try { if (Directory.Exists(cache)) Directory.Delete(cache, true); } catch (IOException) { }
                    var policy = new WordIndexPolicy { CacheDirectory = cache, IndexesOnDemand = true };
                    string cold = Describe(() => WordDocumentQuickSearch.FullSearch(path, query, options, default, policy)).keys;
                    string warm = Describe(() => WordDocumentQuickSearch.FullSearch(path, query, options, default, policy)).keys;
                    Interlocked.Increment(ref checks);
                    if (cold != warm)
                    {
                        Interlocked.Increment(ref differences);
                        Console.WriteLine($"   COLD/WARM {path} [{Escaped(query)} case {matchCase}] {FirstDifference(cold, warm)}");
                    }
                }
            try { Directory.Delete(cache, true); } catch (IOException) { }
            int n = Interlocked.Increment(ref done);
            if (n % 100 == 0) Console.WriteLine($"   ... {n}/{files.Count} files, {differences} differences");
        });
        TestReport.Check(differences == 0, $"cold-warm: same hits with the index built on demand and with the finished index ({files.Count} files, {checks} checks, {differences} differences)");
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

        int errors = 0;
        string lastError = "";
        double Pass(bool quick, string query, bool inParallel, List<string> set, WordIndexPolicy policy)
        {
            var watch = Stopwatch.StartNew();
            void One(string path)
            {
                try
                {
                    if (quick) WordDocumentQuickSearch.AllHits(path, query, options, _ => { }, default, policy);
                    else WordDocumentQuickSearch.FullSearch(path, query, options, default, policy);
                }
                catch (Exception exception) { Interlocked.Increment(ref errors); lastError = exception.GetType().Name + " " + path; }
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

        // a second folder search (every sidecar built by the first): the quick read itself vs the warm-index route
        // (WordDocumentQuickSearch.UsesWarmIndex), same files and policy, alternated
        foreach (string query in timed)
        {
            WordIndexPolicy warmPolicy = FreshPolicy();
            Pass(false, query, true, files, warmPolicy);      // builds the sidecars
            var readRounds = new List<double>(); var warmRounds = new List<double>();
            for (int round = 0; round < 3; round++)
            {
                WordDocumentQuickSearch.UsesWarmIndex = false;
                readRounds.Add(Pass(true, query, true, files, warmPolicy));
                WordDocumentQuickSearch.UsesWarmIndex = true;
                warmRounds.Add(Pass(true, query, true, files, warmPolicy));
            }
            Console.WriteLine($"   sidecars built, parallel [{Escaped(query)}] quick read {string.Join(" / ", readRounds.Select(ms => ms.ToString("0")))} ms"
                              + $"  warm-index route {string.Join(" / ", warmRounds.Select(ms => ms.ToString("0")))} ms");
        }

        Console.WriteLine($"   files that threw in the timed passes (both paths, every round): {errors}{(errors > 0 ? ", last: " + lastError : "")}");

        // routes of the timed queries (how many files the quick read answered alone)
        foreach (string query in timed)
        {
            var routes = new ConcurrentDictionary<string, int>();
            var reasons = new ConcurrentDictionary<string, int>();
            foreach (string path in files)
            {
                try
                {
                    routes.AddOrUpdate(WordDocumentQuickSearch.Find(path, query, options, default, FreshPolicy()).route.ToString(), 1, (_, n) => n + 1);
                    if (WordDocumentQuickSearch.LastFallbackReason is { Length: > 0 } reason) reasons.AddOrUpdate(reason, 1, (_, n) => n + 1);
                }
                catch (Exception exception) { routes.AddOrUpdate("threw " + exception.GetType().Name, 1, (_, n) => n + 1); }
            }
            Console.WriteLine($"   routes [{Escaped(query)}]: {string.Join(", ", routes.OrderBy(pair => pair.Key).Select(pair => $"{pair.Key} {pair.Value}"))}");
            Console.WriteLine($"   why the full way [{Escaped(query)}]: {string.Join(", ", reasons.OrderByDescending(pair => pair.Value).Select(pair => $"{pair.Key} {pair.Value}"))}");
        }

        // the largest file alone, per query: cold (no sidecar) and warm (sidecar from the cold pass) for today's path
        string largest = files.OrderByDescending(path => new FileInfo(path).Length).First();
        Console.WriteLine($"   largest: {largest} ({new FileInfo(largest).Length / 1048576.0:0.0} MB)");
        foreach (string query in timed)
        {
            var cold = new List<double>(); var warm = new List<double>(); var quick = new List<double>();
            int hitCount = 0;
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
                WordDocumentQuickSearch.UsesWarmIndex = false;
                hitCount = WordDocumentQuickSearch.Find(largest, query, options, default, policy).hits.Count;
                WordDocumentQuickSearch.UsesWarmIndex = true;
                quick.Add(watch.Elapsed.TotalMilliseconds);
            }
            Console.WriteLine($"   largest [{Escaped(query)}] today cold {string.Join(" / ", cold.Select(ms => ms.ToString("0")))} ms, today warm sidecar {string.Join(" / ", warm.Select(ms => ms.ToString("0")))} ms,"
                              + $" quick {string.Join(" / ", quick.Select(ms => ms.ToString("0")))} ms; {hitCount} hits"
                              + $" ({WordDocumentQuickSearch.LastFallbackReason})");
        }
    }
}
