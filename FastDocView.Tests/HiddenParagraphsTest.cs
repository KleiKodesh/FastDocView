using System.Text.RegularExpressions;
using FastDocView.Html;

namespace FastDocView.Tests;

/// <summary>
/// A paragraph whose text and mark are both hidden is not there, without a line and without its spaces; one whose mark is not hidden keeps its line (Word 16: scripts/word-hidden-paragraphs-probe.ps1, its .pdf, .doc and .rtf of
/// test-data/paged-spacing/hidden-paragraphs-v1.docx). An .odt does not know of the mark: nothing is left of either (LibreOffice 24.2). In the body, a cell and a header.
/// </summary>
public static class HiddenParagraphsTest
{
    public static void Run()
    {
        TestReport.Step("Paragraphs with hidden text");
        foreach (string name in (string[])["hidden-paragraphs-v1.docx", "hidden-paragraphs-word-v1.doc", "hidden-paragraphs-word-v1.rtf", "hidden-paragraphs-v1.odt"])
        {
            string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-spacing", name));
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-hidden-paragraphs") });
            string header = string.Concat(Enumerable.Range(1, 6).Select(id => ((IWordDocumentWithHeadersFooters)document).RenderHeaderFooter(id)?.Html));
            // (one in a cell or a header has a place without a line, for the edits)
            string html = WithoutHiddenPlaces(header + string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html)));
            foreach (char place in "ach")
            {
                // between two lines stand as many paragraphs: text and mark hidden 0, the text alone 1 (.odt 0), two hidden ones 0, hidden ones among spaces 0
                int Between(string from, string to)
                {
                    Match found = Regex.Match(html, ">" + from + "</(?:span></)?p>(.*?)<p[^>]*>(?:<span[^>]*>)?(?:<span[^>]*>X</span>)*(?:<span[^>]*>)?" + to + "<", RegexOptions.Singleline);
                    return found.Success ? Regex.Matches(found.Groups[1].Value, "<p[ >]").Count : -1;
                }
                foreach ((int from, int wanted) in ((int, int)[])[(0, 0), (1, name.EndsWith(".odt", StringComparison.Ordinal) ? 0 : 1), (2, 0), (5, 0), (8, 0)])
                {
                    if (from == 2 && name.EndsWith(".odt", StringComparison.Ordinal)) continue;         // (without text: its style hides it, there it is without height)
                        TestReport.Check(Between($"{place}{from}", $"{place}{from + 1}") == wanted, $"{name}: {wanted} paragraphs between {place}{from} and {place}{from + 1} ({Between($"{place}{from}", $"{place}{from + 1}")})");
                }
            }
        }
        // hidden by a style, as Word's "z-Top of Form"; a shown mark keeps its line, and nothing is left before, between and after tables (Word 16, the same probe)
        {
            string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-spacing", "hidden-style-paragraphs-v1.docx"));
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-hidden-paragraphs") });
            string html = Regex.Replace(WithoutHiddenPlaces(string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html))), "<span style=\"[^\"]*display:none[^>]*>[^<]*</span>", "");
            string lines = string.Join(" ", Regex.Matches(html, "<(?:p|table)[ >].*?(?=<p[ >]|<table[ >]|$)", RegexOptions.Singleline).Cast<Match>().Select(line => (line.Value.StartsWith("<t") ? "table" : "") + Regex.Replace(line.Value, "<[^>]*>", "") + ";"));
            TestReport.Check(lines == "s0; s1; shown; s2; ; s3; s4; s5; s6; end; table; t0; table; t1; t2; Head. ; body;", $"hidden by a style: {lines}");
        }
        // an .odt's text hidden by its paragraph's style is not seen (LibreOffice)
        foreach ((string name, string unseen) in ((string, string)[])[("ooxmlexport/data/tdf158044.odt", "Parastyle Hidden chars and"), ("layout/data/tdf138039.odt", "BIG SCARY TEXT AT PAGETOP")])
        {
            string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "libreoffice", "sw", "qa", "extras", name));
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-hidden-paragraphs") });
            string html = Regex.Replace(string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html)), "<span style=\"[^\"]*display:none[^>]*>[^<]*</span>", ""), text = Regex.Replace(html, "<[^>]*>", "");
            TestReport.Check(!text.Contains(unseen) && html.Length > 0, $"{name}: \"{unseen}\" is not seen");
        }
        TestReport.Check(WordDrawnHtmlCheck(), "hidden text is not seen, a picture and a letter are");
    }

    private static string WithoutHiddenPlaces(string html) => Regex.Replace(html, "<p class=\"hidden-paragraph\".*?</p>", "", RegexOptions.Singleline);

    private static bool WordDrawnHtmlCheck()
        => !WordDrawnHtml.DrawsSomething("<span style=\"display:none;\">X<b>y</b></span><span class=\"bookmark\" id=\"b\"></span>") && WordDrawnHtml.DrawsSomething("<span style=\"display:none;\">X</span>y")
           && WordDrawnHtml.DrawsSomething("<span><img src=\"x\"></span>");
}
