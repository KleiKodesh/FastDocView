using System.Text.RegularExpressions;

namespace FastDocView.Tests;

/// <summary>
/// Where a paragraph's "auto" space before and after (w:beforeAutospacing, w:afterAutospacing) counts for nothing: test-data/paged-spacing/auto-space-v1.docx, against LibreOffice 24.2 and Word 16
/// (scripts/word-auto-space-probe.ps1): the first and the last paragraph of a cell, in a content control too, but for the space after a numbered one, and between two of a list.
/// </summary>
public static class AutoSpaceTest
{
    public static void Run()
    {
        TestReport.Step("Paragraphs with \"auto\" space in cells");
        // Word's own .doc and .rtf of the first
        foreach (string name in (string[])["auto-space-v1.docx", "auto-space-v1-word.doc", "auto-space-v1-word.rtf"]) Check(name);
        // a document that adds two spaces up: the lower of two paragraphs in a cell holds both (Word 16 and LibreOffice: 21.5 pt from line to line), the first of a cell its own, one below a nested table its own
        foreach (string name in (string[])["auto-space-off-v1.docx", "auto-space-off-v1-word.doc", "auto-space-off-v1-word.rtf"])
        {
            string html = HtmlOf(name);
            foreach ((string text, string space) in ((string, string)[])[("one", "5pt"), ("two", "5pt"), ("twoB", "10pt"), ("nestedB", "5pt"), ("controlsB", "10pt"), ("emptyB", "10pt"), ("after", "5pt")])
            {
                string style = StyleOf(html, text);
                TestReport.Check(style.Contains($"margin-top:{space};") && style.Contains("margin-bottom:5pt"), $"{name}, \"{text}\": {space} over it ({style})");
            }
        }
    }

    private static string HtmlOf(string name)
    {
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-spacing", name));
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-auto-space") });
        return string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html));
    }

    private static string StyleOf(string html, string text) => Regex.Match(html, "<p[^>]*style=\"([^\"]*)\"[^>]*>(?:<(?!p[ >])[^>]*>|[0-9]+\\.)*" + text + "<").Groups[1].Value;

    private static void Check(string name)
    {
        string html = HtmlOf(name);
        // the paragraph, whether it has space before, after ("first" is the document's own first, "nestedB" stands behind a table in its cell)
        foreach ((string text, bool before, bool after) in ((string, bool, bool)[])[("first", false, true), ("second", true, true), ("one", false, false), ("two", false, true), ("twoB", true, false), ("list", false, true),
                                                                                     ("lists", false, false), ("listsB", false, true), ("mark", false, false), ("nested", false, false), ("nestedB", true, false),
                                                                                     ("control", false, false), ("controls", false, true), ("controlsB", true, false), ("emptyB", true, true)])
        {
            string style = StyleOf(html, text);
            bool isBefore = style.Contains("margin-top:14pt"), isAfter = style.Contains("margin-bottom:14pt");
            TestReport.Check(style.Length > 0 && isBefore == before && isAfter == after, $"{name}, \"{text}\": 14 pt before {before}, after {after} ({style})");
        }
    }
}
