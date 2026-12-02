using FastDocView;
namespace FastDocView.Tests;

/// <summary>
/// Auto line spacing is a multiple of the single line of the text's faces (hhea ascender - descender + line gap), not a fixed
/// 1.15 em: Word's PDF of test-data/line-height/line-height-fonts-v1.docx (word-pdf.yml, 2026-12-02) spaces single lines at
/// Times New Roman / Arial 1.150 em, Calibri 1.221, David 0.984, and David text in a Calibri-mark paragraph at 0.984 (the
/// text's face, not the mark's). hon-yosef.doc's body (13 pt David, line 276 auto) is 1.15 x 0.9839 = 1.131: Word's 14.7 pt.
/// </summary>
internal static class LineHeightTest
{
    public static void Run()
    {
        TestReport.Step("Line height of auto line spacing: the text's faces");
        string data = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data"));
        // the .rtf / .odt are LibreOffice's saves of the .docx
        foreach (string extension in new[] { ".docx", ".rtf", ".odt" })
        {
            string fonts = Path.Combine(data, "line-height", "line-height-fonts-v1" + extension);
            if (!File.Exists(fonts)) { TestReport.Check(false, $"test-data/line-height/line-height-fonts-v1{extension} present"); continue; }
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(fonts, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            // the paragraphs with text are blocks 0, 2, 4, 6, 8 (an empty paragraph after each)
            // the text's line: its run's own line-height when the runs have one (WordParagraphLineBoxes), else the paragraph's
            string got = string.Join(" ", new[] { 0, 2, 4, 6, 8 }.Select(i => document.RenderBlocks(i, 1)[0].Html).Select(html =>
                System.Text.RegularExpressions.Regex.Match(html, "<span style=\"line-height:([0-9.]+)") is { Success: true } run ? run.Groups[1].Value
                : System.Text.RegularExpressions.Regex.Match(html, "line-height:([0-9.]+)").Groups[1].Value));
            TestReport.Check(got == "1.15 1.15 1.221 0.984 0.984", $"{extension}: single lines of Times New Roman, Arial, Calibri, David, David text in a Calibri paragraph as Word spaces them (got [{got}])");
        }
        string honYosef = Path.Combine(data, "paged-real", "hon-yosef.doc");
        if (!File.Exists(honYosef)) TestReport.Check(false, "test-data/paged-real/hon-yosef.doc present");
        else
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(honYosef, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            string html = document.RenderBlocks(4, 1)[0].Html;
            TestReport.Check(html.Contains("line-height:1.131;"), ".doc: David text at 1.15 lines in a Calibri paragraph: 1.131 (Word's 14.7 pt at 13 pt)");
            // Word's PDF, page 13: block 98 (10 pt David runs and one bare 13 pt Calibri dot in a 13 pt Calibri paragraph) has 11.3 pt
            // lines and only the dot's line taller; block 97 ends in a 16 pt space and its last line stays 14.8 pt
            string mixed = document.RenderBlocks(98, 1)[0].Html, trailing = document.RenderBlocks(97, 1)[0].Html;
            TestReport.Check(mixed.StartsWith("<p ") && mixed.Substring(0, mixed.IndexOf('>')).Contains("line-height:0.87;")
                             && mixed.Contains("<span style=\"line-height:1.131;font-size:10pt;font-family:'David';\">")
                             && mixed.Contains("<span style=\"line-height:1.404;\">&#183;</span>"),
                ".doc: runs of other faces and sizes: each run its own line (10 pt David 1.131, the bare Calibri dot 1.404), the paragraph's strut the smallest (0.87 x 13 pt = 11.3 pt)");
            TestReport.Check(trailing.Contains("<span style=\"line-height:0;font-size:16pt;font-family:'David';\"> </span></p>"),
                ".doc: a paragraph's trailing 16 pt space adds no line (line-height 0)");
        }
        // a list label is part of its first line like a run: Bug51834.doc block 44, a 12 pt Times New Roman paragraph whose label and
        // text are 10 pt Tahoma - the label's own line, the paragraph's strut 1.15 x 10 / 12
        string labelled = Path.Combine(data, "apache-poi", "Bug51834.doc");
        if (!File.Exists(labelled)) TestReport.Check(false, "test-data/apache-poi/Bug51834.doc present");
        else
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(labelled, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            string html = document.RenderBlocks(44, 1)[0].Html;
            TestReport.Check(html.Contains("line-height:0.958;") && html.Contains("<span class=\"list-marker\" style=\"line-height:1.15;font-weight:bold;font-size:10pt;font-family:'Tahoma';"),
                ".doc: a list label in a paragraph of other sizes gets its own line (1.15 at 10 pt Tahoma), the paragraph's strut 0.958");
        }
        string honYosefDocx = Path.Combine(data, "paged-real", "hon-yosef-libreoffice.docx");
        if (!File.Exists(honYosefDocx)) TestReport.Check(false, "test-data/paged-real/hon-yosef-libreoffice.docx present");
        else
        {
            // LibreOffice's .docx of hon-yosef.doc: the same paragraph (block 97; its spaces are Calibri runs, which set no line)
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(honYosefDocx, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            string mixed = document.RenderBlocks(97, 1)[0].Html;
            TestReport.Check(mixed.Substring(0, mixed.IndexOf('>')).Contains("line-height:0.87;")
                             && mixed.Contains("<span style=\"line-height:1.131;font-size:10pt;font-family:'David';\">")
                             && mixed.Contains("<span style=\"font-size:10pt;\"> </span>"),
                ".docx: runs of other faces and sizes: each run its own line, the paragraph's strut the smallest, white-space runs none");
        }
    }
}
