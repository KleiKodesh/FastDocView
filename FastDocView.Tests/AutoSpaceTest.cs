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
        CheckBoxes("space-add-boxes-v1.docx", ["shapeone", "shapetwo", "groupone", "grouptwo", "cellone", "celltwo"]);
        // (a header's paragraphs, each a block of its own there, stand in one box too: 27.5 pt from line to line in Word 16 and LibreOffice)
        foreach (string format in (string[])["docx", "doc", "rtf", "odt"]) CheckBoxes($"../paged-tables/header-spaces-v1.{format}", ["head"]);
        // contextual spacing between them: nothing of the two spaces is left (LibreOffice: 11.5 pt from line to line, and 21.5 to the last one, which has it not)
        foreach (string format in (string[])["docx", "doc", "rtf", "odt"])
        {
            string html = HtmlOf($"../paged-tables/header-contextual-v1.{format}");
            foreach ((string text, string? before, string? after) in ((string, string?, string?)[])[("headA", "10pt", null), ("headB", null, null), ("headC", null, null), ("headD", "10pt", "20pt")])
            {
                string style = StyleOf(html, text);
                TestReport.Check(style.Length > 0 && style.Contains($"margin-top:{before ?? "x"};") == before is not null && style.Contains("margin-top:") == before is not null && style.Contains("margin-bottom:") == after is not null,
                                 $"header-contextual-v1.{format}, \"{text}\": {before ?? "nothing"} over it, {after ?? "nothing"} under it ({style})");
            }
        }
        // an object placed from a paragraph, here a frame LibreOffice wrote as one of the next paragraph, stands where the space after of the paragraph above ends, over the other's own 10 pt (LibreOffice: 31.6 pt below that text, and
        // its own 10); a .docx frame stands between the two, and the text's spaces add up over it
        foreach (string format in (string[])["doc", "rtf", "odt"])
        {
            string frame = Regex.Match(HtmlOf($"../paged-tables/header-frame-v1.{format}"), "<span class=\"(?:text-box|word-shape)\"[^>]*[;\"]margin(?:-top)?:(-[0-9.]+pt)").Groups[1].Value;
            TestReport.Check(Regex.IsMatch(frame, "^-(9\\.9[0-9]*|10)pt$"), $"header-frame-v1.{format}: the frame 10 pt above the text it is in ({frame})");
        }
        TestReport.Check(StyleOf(HtmlOf("../paged-tables/header-frame-v1.docx"), "headB").Contains("margin-top:30pt;"), "header-frame-v1.docx: two spaces added up over the frame between them");
        // paragraphs of the same borders in one box, another colour in one of its own: how far the text is from the line above it, and which have that line
        foreach (string format in (string[])["docx", "doc", "rtf", "odt"])
        {
            string html = HtmlOf($"../paged-tables/header-borders-v1.{format}");
            foreach ((string text, bool above, bool below) in ((string, bool, bool)[])[("headA", true, false), ("headB", false, true), ("headC", true, true), ("headD", false, false)])
            {
                string style = StyleOf(html, text);
                TestReport.Check(style.Length > 0 && style.Contains("border-top:") == above && style.Contains("border-bottom:") == below && (text == "headD" || style.Contains("padding:") && style.Contains(" 6pt ")),
                                 $"header-borders-v1.{format}, \"{text}\": a line above {above}, below {below} ({style})");
            }
        }
        CheckBoxes("space-add-boxes-v1.odt", ["boxone", "boxtwo", "cellbox", "note"]);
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

    /// <summary>Two paragraphs, 6 pt before and 10 after, in each text box of space-add-boxes-v1: the first has its own 6, whatever box or paragraph was drawn before it, the second both.</summary>
    private static void CheckBoxes(string name, string[] pairs)
    {
        string html = HtmlOf(name);
        foreach (string pair in pairs)
            foreach ((string text, string space) in ((string, string)[])[(pair + "A", "6pt"), (pair + "B", "16pt")])
            {
                string style = Regex.Match(html, "<(?:p|span)[^>]*style=\"([^\"]*margin-bottom[^\"]*)\"[^>]*>(?:<(?!p[ >])[^>]*>|1)*" + text + "<").Groups[1].Value;
                TestReport.Check(style.Contains($"margin-top:{space};"), $"{name}, \"{text}\": {space} over it ({style})");
            }
    }

    private static string HtmlOf(string name)
    {
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-spacing", name));
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-auto-space") });
        string header = document is IWordDocumentWithHeadersFooters stories ? string.Concat(Enumerable.Range(1, 6).Select(id => stories.RenderHeaderFooter(id)?.Html)) : "";
        return header + string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html + string.Concat(block.Notes.Select(note => note.Html))));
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
