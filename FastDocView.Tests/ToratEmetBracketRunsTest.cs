using System.Text.RegularExpressions;
using FastDocView.Markup;

namespace FastDocView.Tests;

/// <summary>Torat Emet: a run of one bracket shows one bracket - drawn text, search, GetText and the contents (heading text) agree.
/// Fixture written by Python with \u escapes: test-data/torat-emet-brackets/torat-emet-brackets-v1.txt.</summary>
public static class ToratEmetBracketRunsTest
{
    private static readonly string[] Expected =
    [
        "T(it)le",
        "Sec [x] {y}",
        "p1 a(b) c(d) e(f)",
        "p2 [g] [h] {i} {j}",
        "p3 < k > <ג> x<bold>y <>",          // <k> is a tag in the format: "<<k>>" was and stays "<" + a dropped tag + ">"
        "p4 ﴾m﴿ （n） ［o］ ｛p｝ ＜q＞",
        "p5 ([{< r >}]) (s) [t] {u} )( ][ א(ב)",
        "p6 (v) w z",
        "p7 (",
        "p8 )tail",
        "(h) 1",                 // a ~ heading: the mark goes, the text collapses
        "{{v}} w(x)",            // a ! label keeps its {verse} as written; the merged text collapses
        "{y} z[1]",
    ];

    public static void Run()
    {
        TestReport.Step("Torat Emet: bracket runs collapse to one bracket");
        string source = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "torat-emet-brackets", "torat-emet-brackets-v1.txt");
        string directory = Path.Combine(Path.GetTempPath(), "fdv-torat-brackets-" + Environment.ProcessId);
        Directory.CreateDirectory(directory);
        try
        {
            foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
            {
                var policy = new WordIndexPolicy { CacheDirectory = Path.Combine(directory, "index-cache"), ForcedMode = mode };
                for (int pass = 0; pass < (mode == WordIndexMode.Sidecar ? 2 : 1); pass++)
                {
                    string label = mode + (pass == 1 ? " reopened" : "");
                    using var document = (MarkupWindowedDocument)WordWindowedDocumentOpener.Open(source, policy);
                    TestReport.Check(document.ToratEmet is not null, $"{label}: read as Torat Emet");
                    var shown = document.RenderBlocks(1, document.BlockCount - 1).Select(b => Shown(b.Html)).ToArray();
                    TestReport.Check(shown.SequenceEqual(Expected), $"{label}: drawn lines collapse every bracket run, single brackets and tags untouched ({string.Join(" | ", shown.Select(Ascii))})");
                    string headings = string.Join(" | ", document.Headings.Select(h => h.Text));
                    TestReport.Check(headings == "T(it)le | Sec [x] {y} | (h) 1", $"{label}: contents text collapsed as drawn ({Ascii(headings)})");
                    string text = WordDocumentText.GetText(document);
                    string textLines = string.Join("|", text.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries).Select(l => l.Trim()));
                    TestReport.Check(textLines.EndsWith(string.Join("|", Expected.Skip(2))) && !text.Contains("((") && !text.Contains("]]") && !text.Contains("））"),
                                     $"GetText = the drawn text ({Ascii(textLines)})");
                    foreach ((string query, int block) in new[] { ("a(b) c(d)", 3), ("e(f)", 3), ("[h] {i}", 4), ("א(ב)", 7), ("(v)", 8), ("x<bold>y", 5), ("< k > <ג>", 5) })
                    {
                        WordDocumentSearchBatch batch = document.Search(query, WordDocumentSearchOptions.Default, 0, document.BlockCount);
                        TestReport.Check(batch.HitBlocks.Contains(block), $"{label}: search \"{Ascii(query)}\" finds block {block} across a collapsed run ({string.Join(",", batch.HitBlocks)})");
                    }
                    TestReport.Check(document.Search("((", WordDocumentSearchOptions.Default, 0, document.BlockCount).HitBlocks.Length == 0, $"{label}: search for a doubled bracket finds nothing (not shown)");
                }
            }
            // a book whose CosmeticsType "#rep" rules name a bracket run: those brackets keep their runs (the rules then draw them: "[[" -> "  ("), the others collapse
            string rules = Path.Combine(Path.GetDirectoryName(source)!, "torat-emet-brackets-rules-v1.txt");
            using (var document = (MarkupWindowedDocument)WordWindowedDocumentOpener.Open(rules, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
            {
                string[] shown = document.RenderBlocks(1, document.BlockCount - 1).Select(b => Shown(b.Html)).ToArray();
                TestReport.Check(document.ToratEmet?.RuleBrackets == "[]{}" && shown.SequenceEqual(["Rule   (t) (u)", "q1   (a)   b {{c}} (d) <א>"])
                                 && document.Headings[0].Text == "Rule (t) (u)" && WordDocumentText.GetText(document).Contains("(a)   b {{c}} (d) <א>"),
                                 $"#rep rule brackets keep their runs for the rules (applied after the collapse), others collapse ({document.ToratEmet?.RuleBrackets} / {string.Join(" | ", shown.Select(Ascii))})");
            }
        }
        finally { try { Directory.Delete(directory, recursive: true); } catch (IOException) { } }
    }

    private static string Shown(string html) => System.Net.WebUtility.HtmlDecode(Regex.Replace(html, "<[^>]*>", "")).Trim();

    private static string Ascii(string text) => Regex.Replace(text, @"[^ -~]", m => "U+" + ((int)m.Value[0]).ToString("X4"));
}
