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
            string got = string.Join(" ", new[] { 0, 2, 4, 6, 8 }.Select(i => System.Text.RegularExpressions.Regex.Match(document.RenderBlocks(i, 1)[0].Html, "line-height:([0-9.]+)").Groups[1].Value));
            TestReport.Check(got == "1.15 1.15 1.221 0.984 0.984", $"{extension}: single lines of Times New Roman, Arial, Calibri, David, David text in a Calibri paragraph as Word spaces them (got [{got}])");
        }
        string honYosef = Path.Combine(data, "paged-real", "hon-yosef.doc");
        if (!File.Exists(honYosef)) TestReport.Check(false, "test-data/paged-real/hon-yosef.doc present");
        else
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(honYosef, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            string html = document.RenderBlocks(4, 1)[0].Html;
            TestReport.Check(html.Contains("line-height:1.131;"), ".doc: David text at 1.15 lines in a Calibri paragraph: 1.131 (Word's 14.7 pt at 13 pt)");
        }
    }
}
