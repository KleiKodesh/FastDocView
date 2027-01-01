using FastDocView.Html;

namespace FastDocView.Tests;

/// <summary>
/// Line spacing rules (LibreOffice PDF comparison, NOTES.md): auto spacing counts 240ths of the font's single line height
/// (1.15 em for Times New Roman / Arial), exact is the stated height, at least never drops below a single line.
/// </summary>
public static class LineSpacingTest
{
    public static void Run()
    {
        TestReport.Step("Line spacing: auto multiple of the single line, exact, at least");
        static string Css(int value, bool auto, bool exact) => new WordParagraphFormatting { LineSpacingTwipsOrAuto = value, IsLineSpacingAuto = auto, IsLineSpacingExact = exact }.ToCss();
        TestReport.Check(Css(240, true, false).Contains("line-height:1.15;"), "auto 240: one single line (1.15 em)");
        TestReport.Check(Css(480, true, false).Contains("line-height:2.3;"), "auto 480: two single lines");
        TestReport.Check(Css(360, false, true).Contains("line-height:18pt;"), "exact: the stated height");
        TestReport.Check(Css(200, false, false).Contains("line-height:max(1.15em,10pt);"), "at least: never below a single line");
        // the paragraphs of test-data/paged-spacing/space-limits.*, 17 with the space after and 17 with it before, and Word's own points for them
        string samples = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-spacing");
        double[] docx = [0, 10, 1584, 1584.05, 1600, 1638.35, 1638.4, 2000, 0, 0, 10, 0, 0, 3266.8, 1692.8, 1638.4, 1276.8];
        double[] rtf = [0, 10, 1584, 1584.05, 0, 0, 0, 0, 0, 0, 0, 0, 0, 3266.8, 1692.8, 0, 0];
        foreach ((string file, double[] points) in new[] { ("space-limits.docx", docx), ("space-limits.doc", docx), ("space-limits.rtf", rtf) })
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(Path.Combine(samples, file));
            var blocks = document.RenderBlocks(0, 34);
            var wrong = new List<string>();
            for (int i = 0; i < 34; i++)
            {
                string property = i < 17 ? "margin-bottom:" : "margin-top:";
                // (a style holds tenths of a point)
                int at = blocks[i].Html.IndexOf(property, StringComparison.Ordinal);
                double drawn = at < 0 ? 0 : double.Parse(blocks[i].Html.Substring(at + property.Length).Replace("min(", "").Split("pt")[0], System.Globalization.CultureInfo.InvariantCulture);
                if (Math.Abs(drawn - points[i % 17]) > 0.051) wrong.Add($"{(i < 17 ? "after" : "before")} {i % 17}: {drawn}, Word {points[i % 17]}");
            }
            TestReport.Check(blocks.Count == 34 && wrong.Count == 0, $"{file}: spaces around Word's limits as in Word {string.Join("; ", wrong)}");
        }
        // a paragraph with contextual spacing has no space beside one of its style, however long; the space inside a box is capped too (space-contextual.docx)
        using (IWordWindowedDocument document = WordWindowedDocumentOpener.Open(Path.Combine(samples, "space-contextual.docx")))
        {
            const string space = "min(2000pt,var(--paged-body-height,2000pt))";
            string[] html = document.RenderBlocks(0, 6).Select(block => block.Html).ToArray();
            TestReport.Check(!html[0].Contains("margin-") && !html[1].Contains("margin-") && !html[2].Contains("margin-top:") && html[2].Contains($"margin-bottom:{space};") && html[4].Contains($"margin-bottom:{space};") && html[4].Contains("padding:4pt 4pt 0pt;"),
                "space-contextual.docx: a space past Word's limits is capped where it stands, is none between paragraphs of one style with contextual spacing, and ends the page inside a box");
        }
        TestReport.Check(WordDocumentIndexing.TextVersionOf("a.ODT") == 1 && WordDocumentIndexing.TextVersionOf("a.docx") == 0 && new[] { "a.doc", "a.DOT", "a.rtf" }.All(name => WordDocumentIndexing.TextVersionOf(name) == WordDocumentIndexing.TextVersion),
            "text version: the OpenDocument files' blocks changed first, then those of .doc and .rtf");
        // Word's limits in an .rtf, 31681 both ways (space-bounds.rtf, one value a paragraph): past them the space is 0, also over a \\sa200 before it
        using (IWordWindowedDocument document = WordWindowedDocumentOpener.Open(Path.Combine(samples, "space-bounds.rtf")))
        {
            var spaced = document.RenderBlocks(0, 27).Select((block, index) => (block.Html, index)).Where(block => block.Html.Contains("margin-bottom:") || block.Html.Contains("margin-top:")).Select(block => block.index).ToList();
            TestReport.Check(spaced.SequenceEqual([10]), $"space-bounds.rtf: a space only at -31681, as in Word ({string.Join(",", spaced)})");
        }
        // numbers past 32 bits in an .rtf: Math.Abs throws on int.MinValue
        string extreme = Path.Combine(TestReport.OutputDirectory, "extreme-numbers-v1.rtf");
        File.WriteAllText(extreme, @"{\rtf1\ansi\pard\sl-4294967295 exact\par\pard\sl-4294967295\slmult1 multiple\par\pard\li-4294967295\fi4294967295 indent\par}");
        using (IWordWindowedDocument document = WordWindowedDocumentOpener.Open(extreme))
        {
            TestReport.Check(string.Concat(document.RenderBlocks(0, 3).Select(block => block.Html)) is var drawn && drawn.Contains(">exact<") && drawn.Contains(">multiple<") && drawn.Contains(">indent<"), "numbers past 32 bits in an .rtf do not stop it");
            TestReport.Check(document.IndexFormatVersion() == FastDocView.Rtf.RtfRandomAccessIndex.FormatVersion, "a document says its index's version");
        }
        var formatting = new WordParagraphFormatting();
        byte[] grpprl = [0x12, 0x64, 0x98, 0xFE, 0, 0];      // sprmPDyaLine: dyaLine -360, fMultLinespace 0
        FastDocView.DocBinary.DocBinaryPropertyModifiers.ApplyParagraphSprms(formatting, grpprl, 0, grpprl.Length);
        TestReport.Check(formatting.IsLineSpacingExact && formatting.LineSpacingTwipsOrAuto == 360, ".doc negative dyaLine is exact");
    }
}
