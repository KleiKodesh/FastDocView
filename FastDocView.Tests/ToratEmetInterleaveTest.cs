using System.Diagnostics;
using System.Text.RegularExpressions;
using FastDocView.Markup;

namespace FastDocView.Tests;

/// <summary>
/// Torat Emet interleave files ("combined view"): one stream, verse by verse, from the source books. Synthetic fixtures written by
/// scripts/make-torat-emet-interleave-fixtures.py (\u escapes): test-data/torat-emet-interleave/*-v1.txt. Optional real sample (read only):
/// the Torat Emet Books folder, its interleave files opened on demand with a temporary index folder.
/// </summary>
public static class ToratEmetInterleaveTest
{
    private const string Book = "\u05e1\u05e4\u05e8";
    private const string View = "\u05ea\u05e6\u05d5\u05d2\u05d4 \u05de\u05e9\u05d5\u05dc\u05d1\u05ea";
    private const string ChapterAlef = Book + " \u05e4\u05e8\u05e7-\u05d0", ChapterGimel = Book + " \u05e4\u05e8\u05e7-\u05d2";

    private static readonly string[] Expected =
    [
        View,                                      // header: the view's name (its title is the base book's)
        "MISSING",
        Book,
        "parasha",
        ChapterAlef,
        "{\u05d0} base one (b1)",                  // base: its label shown once, the bracket run collapsed
        "targum targum one (T) x",                 // a part: its title box, no label, its Suffix (a link's text stays, the link not)
        "{\u05d1} base two",
        "targum targum two (T) x",
        "comm comm two {kept} (once) comm two more (C)",   // the VIEW's rules (none here), never comm's own {{ rule; its two lines are one part
        ChapterGimel,
        "{\u05d0} base three",
        "targum targum three (T) x",               // comm's next verse is in the orphan chapter (bet): it holds comm back, as the program does
    ];

    public static void Run(string? realFolder)
    {
        TestReport.Step("Torat Emet interleave files: one stream from the source books");
        string folder = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "torat-emet-interleave");
        string combined = Path.Combine(folder, "combined-v1.txt");
        string cache = Path.Combine(Path.GetTempPath(), "fdv-torat-interleave-" + Environment.ProcessId);
        try
        {
            TestReport.Check(ToratEmetInterleaveFile.IsInterleaveFile(combined), "the combined file is recognised");
            TestReport.Check(!ToratEmetInterleaveFile.IsInterleaveFile(Path.Combine(folder, "base-v1.txt")), "a source book is not");
            ToratEmetInterleaveFile file = ToratEmetInterleaveFile.TryRead(combined)!;
            TestReport.Check(file.Sources.Count == 4 && file.Sources[2].Reshape == 1 && file.CommonPrefix == "<BR>" && file.Sources[1].Prefix.Contains("style=''color"),
                             "INI: four [FileN] sections, Reshape, CommonPrefix, a doubled quote kept as written (the frame makes it a double quote)");
            var policies = new (string label, WordIndexPolicy policy)[]
            {
                ("in memory", new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.InMemory }),
                ("on demand", new WordIndexPolicy { CacheDirectory = cache, IndexesOnDemand = true }),
                ("reopened", new WordIndexPolicy { CacheDirectory = cache, IndexesOnDemand = true }),
            };
            foreach ((string label, WordIndexPolicy policy) in policies)
            {
                using IWordWindowedDocument opened = WordWindowedDocumentOpener.Open(combined, policy);
                var document = opened as ToratEmetInterleaveDocument;
                TestReport.Check(document is not null, $"{label}: opened as an interleave view");
                if (document is null) continue;
                if (label == "reopened") TestReport.Check(document.Decision.HasCachedIndex, "reopened: the saved alignment is used");
                while (!document.IsIndexComplete) document.ScanAhead(3);
                var blocks = document.RenderBlocks(0, document.BlockCount);
                var shown = blocks.Select(b => Shown(b.Html)).ToArray();
                shown[1] = shown[1].Contains("missing-v1.txt") ? "MISSING" : shown[1];
                TestReport.Check(shown.SequenceEqual(Expected), $"{label}: the stream ({string.Join(" | ", shown.Select(Ascii))})");
                string html = string.Concat(blocks.Select(b => b.Html));
                TestReport.Check(!Regex.IsMatch(html, "script|onclick|javascript|FONT\\d|font-size:1%", RegexOptions.IgnoreCase),
                                 $"{label}: frames sanitized (no script, handler, script URL, FONTn placeholder, 1% size)");
                TestReport.Check(!html.Contains("#3377cc") && html.Contains("font-size:61%") && html.Contains("font-size:80%") && html.Contains("font-size:1.8em")
                                 && html.Contains("background-color:#709fdb;color:#ffffff") && html.Contains("color:rgb(51,119,204)") && html.Contains("background-color:#a45ef3")
                                 && html.Contains("&nbsp;targum&nbsp;") && Regex.Matches(html, "\\{\u05d0\\}").Count == 2,
                                 $"{label}: the program's frame: color= dropped, :1% = 61% inside the 180% verse, title boxes and part colours, a verse label once per verse");
                string headings = string.Join("|", document.Headings.Select(h => h.BlockIndex + ":" + h.Level));
                TestReport.Check(headings == "2:1|3:3|4:4|10:4", $"{label}: contents = the base book's headings at their stream blocks ({headings})");
                TestReport.Check(document.DocumentTitle == Book + " - " + View, $"{label}: title = base title - view name");
                foreach ((string query, int[] hits) in new[] { ("comm two more", new[] { 9 }), ("(T)", new[] { 6, 8, 12 }), ("kept", new[] { 9 }), ("(b1)", new[] { 5 }), ("((", Array.Empty<int>()) })
                {
                    int[] found = document.Search(query, WordDocumentSearchOptions.Default, 0, document.BlockCount).HitBlocks.ToArray();
                    TestReport.Check(found.SequenceEqual(hits), $"{label}: search \"{query}\" -> {string.Join(",", found)}");
                }
                string text = WordDocumentText.GetText(document);
                TestReport.Check(Expected.Skip(2).All(line => Regex.Replace(text, @"\s+", "").Contains(Regex.Replace(line, @"\s+", ""))) && !text.Contains("((") && !text.Contains("orphan") && !text.Contains("intro"),
                                 $"{label}: GetText = the drawn text (white space aside: a Suffix's tag is no space)");
            }

            string lonely = Path.Combine(cache, "nothing-v1.txt");
            Directory.CreateDirectory(cache);
            File.WriteAllText(lonely, File.ReadAllText(combined, System.Text.Encoding.Latin1).Replace("FileName=\"", "FileName=\"none-"), System.Text.Encoding.Latin1);
            try
            {
                using IWordWindowedDocument nothing = WordWindowedDocumentOpener.Open(lonely, new WordIndexPolicy { CacheDirectory = cache });
                TestReport.Check(false, "every source missing: a clear error");
            }
            catch (FileNotFoundException exception) { TestReport.Check(exception.Message.Contains("none-base-v1.txt"), "every source missing: a clear error naming the books"); }
        }
        finally { try { Directory.Delete(cache, true); } catch (IOException) { } catch (UnauthorizedAccessException) { } }

        realFolder ??= @"C:\Users\Admin\Documents\ToratEmetInstall\Books";
        if (Directory.Exists(realFolder)) RunReal(realFolder);
        else Console.WriteLine("  " + "real Torat Emet Books folder not found: real sample skipped");
    }

    private static void RunReal(string folder)
    {
        string cache = Path.Combine(Path.GetTempPath(), "fdv-torat-interleave-real-" + Environment.ProcessId);
        try
        {
            string[] files = Directory.GetFiles(folder, "*nterleave*.txt", SearchOption.AllDirectories).OrderBy(f => f, StringComparer.OrdinalIgnoreCase).ToArray();
            TestReport.Check(files.All(ToratEmetInterleaveFile.IsInterleaveFile), $"real: all {files.Length} interleave files recognised");
            string genesis = files.FirstOrDefault(f => f.EndsWith(Path.Combine("01_BERESHIT", "z_Interleave.txt"), StringComparison.OrdinalIgnoreCase)) ?? files[0];
            var policy = new WordIndexPolicy { CacheDirectory = cache, IndexesOnDemand = true };
            foreach (string pass in new[] { "first open", "reopen" })
            {
                var clock = Stopwatch.StartNew();
                using var document = (ToratEmetInterleaveDocument)WordWindowedDocumentOpener.Open(genesis, policy);
                double open = clock.Elapsed.TotalMilliseconds;
                var window = document.RenderBlocks(0, 40);
                double paint = clock.Elapsed.TotalMilliseconds;
                Console.WriteLine("  " + $"real {Path.GetFileName(genesis)} {pass}: open {open:0.0} ms, first 40 blocks {paint - open:0.0} ms ({document.KnownBlockCount} blocks known)");
                TestReport.Check(document.MissingSources.Count == 0 && window.Count == 40, $"real {pass}: every source found, a full first window");
                int parts = window.Count(b => b.Html.Contains("te-interleave-part"));
                TestReport.Check(parts >= 20 && window.Any(b => b.Html.Contains("data-te-source=\"2\"")) && window.Any(b => b.Html.Contains("data-te-source=\"4\"")),
                                 $"real {pass}: verse parts from the targum (File2) and Rashi (File4) in the first window ({parts} parts)");
                if (pass == "first open")
                {
                    clock.Restart();
                    while (!document.IsIndexComplete) document.ScanAhead(2000);
                    Console.WriteLine("  " + $"real: rest of the alignment {clock.ElapsedMilliseconds} ms, {document.BlockCount} blocks, {document.Headings.Count} headings");
                }
            }
            foreach (string file in files.Where((_, i) => i % 15 == 0))
            {
                using var document = (ToratEmetInterleaveDocument)WordWindowedDocumentOpener.Open(file, new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.InMemory });
                var all = document.RenderBlocks(0, document.BlockCount);
                int parts = all.Count(b => b.Html.Contains("te-interleave-part"));
                TestReport.Check(document.MissingSources.Count == 0 && parts > document.Headings.Count && !all.Any(b => b.Html.Contains("<script", StringComparison.OrdinalIgnoreCase)),
                                 $"real {Rel(folder, file)}: {document.BlockCount} blocks, {parts} parts, {document.Headings.Count} headings");
            }
        }
        finally { try { Directory.Delete(cache, true); } catch (IOException) { } catch (UnauthorizedAccessException) { } }
    }

    private static string Rel(string folder, string file) => Ascii(file.Substring(folder.Length).TrimStart('\\', '/'));

    private static string Shown(string html)
    {
        string text = Regex.Replace(html, "<br\\s*/?>", " ", RegexOptions.IgnoreCase);
        text = Regex.Replace(text, "<[^>]*>", " ");
        return Regex.Replace(System.Net.WebUtility.HtmlDecode(text).Replace("\u200b", ""), "\\s+", " ").Trim();
    }

    private static string Normal(string text) => Regex.Replace(text, "\\s+", " ");

    private static string Ascii(string text) => Regex.Replace(text, "[^\\x20-\\x7e]", m => "\\u" + ((int)m.Value[0]).ToString("x4"));
}
