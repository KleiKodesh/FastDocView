using System.Text.RegularExpressions;
using FastDocView.Markup;

namespace FastDocView.Tests;

/// <summary>Torat Emet CosmeticsType display rules (#repN passes, _nbsp, doubled apostrophe, removal, chained BB/EE, heading frame / size): drawn text,
/// search, GetText and the contents agree; bracket runs of other brackets still collapse (first). Fixture: scripts/make-torat-emet-display-rules-fixture.py.</summary>
public static class ToratEmetDisplayRulesTest
{
    private const string Nbsp = " ";

    private static readonly string[] Expected =
    [
        "Rules",
        "H   " + Nbsp + "(n)",
        "a   " + Nbsp + "(word) b",
        "c (x) d",                    // {{{{ -> BB (#rep), BB -> <b>( (#rep7): a later key rewrites an earlier key's output
        "q-r",                        // <<<<= removes
        "z",                          // the script in the TO is gone with its text
        "' nine zz c",                // '' = ', #rep9 before #rep10, #rep20xxx ignored, a # colour inside a TO is no option
        "(p)   " + Nbsp + "((q))",     // ((p)) collapses (no rule for "("); the rule's own " (" next to "(" is drawn as written
        "{{1}} t   " + Nbsp + "(u)",   // the ! {verse} label is syntax: copied as is
    ];

    public static void Run()
    {
        TestReport.Step("Torat Emet: CosmeticsType display rules");
        string source = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "torat-emet-display-rules", "torat-emet-display-rules-v1.txt");
        string directory = Path.Combine(Path.GetTempPath(), "fdv-torat-rules-" + Environment.ProcessId);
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
                    var blocks = document.RenderBlocks(1, document.BlockCount - 1);
                    string[] shown = blocks.Select(b => Shown(b.Html)).ToArray();
                    TestReport.Check(shown.SequenceEqual(Expected), $"{label}: drawn lines follow the rules ({string.Join(" | ", shown.Select(Ascii))})");
                    TestReport.Check(blocks[3].Html.Contains("<b>(x)</b>") && blocks[5].Html.Contains("<small>") && !blocks[5].Html.Contains("Expand"),
                                     $"{label}: rule HTML through the tag whitelist ({Ascii(blocks[3].Html)} / {Ascii(blocks[5].Html)})");
                    string heading = blocks[1].Html;
                    TestReport.Check(heading.Contains("te-rule") && heading.Contains("text-align:center") && heading.Contains("font-size:2.4375em") && heading.IndexOf("<br>") < heading.IndexOf("<h2"),
                                     $"{label}: #pr4 / #su4 / #bs4 frame the hash heading (bs4=24 with #nik=1: floor(24 x 1.3 x 1.25) = 39 px) ({Ascii(heading)})");
                    TestReport.Check(!blocks[0].Html.Contains("te-rule") && !blocks[0].Html.Contains("font-size"), $"{label}: the dollar title has no frame (no #pr1 / #bs1)");
                    string headings = string.Join(" | ", document.Headings.Select(h => h.Text));
                    TestReport.Check(headings == "Rules | H (n)", $"{label}: contents text after the rules ({Ascii(headings)})");
                    string text = WordDocumentText.GetText(document);
                    TestReport.Check(text.Contains("(word) b") && text.Contains("' nine zz c") && !text.Contains("{{w") && !text.Contains("BB") && !text.Contains("Expand"),
                                     $"{label}: GetText = the drawn text ({Ascii(text)})");
                    foreach ((string query, int block) in new[] { ("(word) b", 3), ("c (x) d", 4), ("q-r", 5), ("nine", 7), ("((q))", 8) })
                    {
                        WordDocumentSearchBatch batch = document.Search(query, WordDocumentSearchOptions.Default, 0, document.BlockCount);
                        TestReport.Check(batch.HitBlocks.Contains(block), $"{label}: search \"{query}\" finds block {block} ({string.Join(",", batch.HitBlocks)})");
                    }
                    foreach (string hidden in new[] { "{{word", "BB", "XX", "<<<<" })
                        TestReport.Check(document.Search(hidden, WordDocumentSearchOptions.Default, 0, document.BlockCount).HitBlocks.Length == 0, $"{label}: search \"{hidden}\" finds nothing (not shown)");
                }
            }
            ToratEmetDisplayRules none = ToratEmetDisplayRules.Compile(null);
            TestReport.Check(ReferenceEquals(none, ToratEmetDisplayRules.None) && none.Apply("{{a}}") == "{{a}}", "no CosmeticsType: text unchanged");
        }
        finally { try { Directory.Delete(directory, recursive: true); } catch (IOException) { } }
    }

    private static string Shown(string html) => System.Net.WebUtility.HtmlDecode(Regex.Replace(html, "<[^>]*>", "")).Trim();

    private static string Ascii(string text) => Regex.Replace(text, @"[^ -~]", m => "U+" + ((int)m.Value[0]).ToString("X4"));
}
