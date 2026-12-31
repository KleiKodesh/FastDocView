using FastDocView;
namespace FastDocView.Tests;

/// <summary>
/// Auto line spacing is a multiple of the single line of the text's faces (hhea ascender - descender + line gap), not a fixed
/// 1.15 em: Word's PDF of test-data/line-height/line-height-fonts-v1.docx (word-pdf.yml, 2026-12-02) spaces single lines at
/// Times New Roman / Arial 1.150 em, Calibri 1.221, David 0.984, and David text in a Calibri-mark paragraph at 0.984 (the
/// text's face, not the mark's). hon-yosef.doc's body (13 pt David, line 276 auto) is 1.15 x 0.9839 = 1.1315 (4 decimals, WordParagraphFormatting.LineHeightEmFormat): Word's 14.71 pt.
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
            TestReport.Check(got == (extension == ".odt" ? "1.15 1.15 1.2207 0.9839 0.9839" : "1.1499 1.1499 1.2207 0.9839 0.9839"), $"{extension}: single lines of Times New Roman, Arial, Calibri, David, David text in a Calibri paragraph as Word spaces them (got [{got}])");
        }
        string honYosef = Path.Combine(data, "paged-real", "hon-yosef.doc");
        if (!File.Exists(honYosef)) TestReport.Check(false, "test-data/paged-real/hon-yosef.doc present");
        else
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(honYosef, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            string html = document.RenderBlocks(4, 1)[0].Html;
            TestReport.Check(html.Contains("line-height:1.1315;"), ".doc: David text at 1.15 lines in a Calibri paragraph: 1.1315 (Word's 14.71 pt at 13 pt)");
            // Word's PDF, page 13: block 97 (10 pt David runs and one bare 13 pt Calibri dot in a 13 pt Calibri paragraph) has 11.3 pt
            // lines and only the dot's line taller; block 96 ends in a 16 pt space and its last line stays 14.8 pt
            string mixed = document.RenderBlocks(97, 1)[0].Html, trailing = document.RenderBlocks(96, 1)[0].Html;
            TestReport.Check(mixed.StartsWith("<p ") && mixed.Substring(0, mixed.IndexOf('>')).Contains("line-height:0;")
                             && mixed.Contains("<span style=\"line-height:1.1315;font-size:10pt;font-family:'David';\">")
                             && mixed.Contains("<span style=\"line-height:1.4038;\">&#183;</span>"),
                ".doc: runs of other faces and sizes: each run its own line (10 pt David 1.1315, the bare Calibri dot 1.4038), no strut (line-height 0: a strut of another face sticks out)");
            // exact spacing with runs of another face: Word's notes are exactly 10 pt apart - the paragraph keeps its 10pt strut and
            // every run, white space too, line-height 0 (runs of 10pt each stood David and Calibri boxes on one baseline: 10.3 pt
            // lines with Windows' fonts)
            string note = document.RenderNotes(0, 1)[0].Html;
            TestReport.Check(note.Substring(0, note.IndexOf('>')).Contains("line-height:10pt;") && note.Contains("<span style=\"line-height:0;font-size:9pt;font-family:'David';\">")
                             && !note.Contains("<span style=\"font-size"),
                $".doc: exact line spacing in a note of another face: the tag 10pt, every run 0 (got {note.Substring(0, Math.Min(500, note.Length))})");
            // an empty paragraph is its mark's line: block 1, right to left with a Calibri mark whose complex-script font is David - Word's
            // 14.71 pt (David's 1.1315 at 13 pt)
            TestReport.Check(document.RenderBlocks(1, 1)[0].Html.Contains("line-height:1.1315;"), ".doc: an empty right-to-left paragraph is its mark's complex-script line (David 1.1315)");
            TestReport.Check(trailing.Contains("<span style=\"line-height:0;font-size:16pt;font-family:'David';\"> </span></p>"),
                ".doc: a paragraph's trailing 16 pt space adds no line (line-height 0)");
        }
        // RTF {\*\ftnsep} kept as a story (index format 35) and rendered with \chftnsep as a zero-width character in its run
        string rtfSeparator = Path.Combine(data, "word-math", "math-v2.rtf");
        if (File.Exists(rtfSeparator))
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(rtfSeparator, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            string? html = (document as IWordDocumentWithNoteSeparator)?.RenderFootnoteSeparator();
            TestReport.Check(html is not null && html.Contains("\u200B"), $".rtf: the {{\\*\\ftnsep}} footnote separator is rendered (got {html})");
        }
        // a list label is part of its first line like a run: Bug51834.doc block 44, a 12 pt Times New Roman paragraph whose label and
        // text are 10 pt Tahoma - the label's own line (Tahoma's 1.207: Word spaces its 10 pt lines 12 pt apart), no strut
        string labelled = Path.Combine(data, "apache-poi", "Bug51834.doc");
        if (!File.Exists(labelled)) TestReport.Check(false, "test-data/apache-poi/Bug51834.doc present");
        else
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(labelled, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            string html = document.RenderBlocks(44, 1)[0].Html;
            TestReport.Check(html.Substring(0, html.IndexOf('>')).Contains("line-height:0;") && html.Contains("<span class=\"list-marker\" style=\"line-height:1.207;font-weight:bold;font-size:10pt;font-family:'Tahoma';"),
                $".doc: a list label in a paragraph of other sizes gets its own line (1.207 at 10 pt Tahoma), no strut (got {html.Substring(0, Math.Min(400, html.Length))})");
        }
        // .docx: a list label in a paragraph without a strut gets its own line-height (apache-poi/delins.docx)
        string docxLabels = Path.Combine(data, "apache-poi", "delins.docx");
        if (File.Exists(docxLabels))
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(docxLabels, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            while (!document.IsIndexComplete) document.ScanAhead(1000);
            bool hasLabelLine = Enumerable.Range(0, Math.Min(200, document.BlockCount)).Select(i => document.RenderBlocks(i, 1)[0].Html)
                                      .Any(html => html.Contains("<span class=\"list-marker\" style=\"line-height:") && html.Substring(0, html.IndexOf('>')).Contains("line-height:0;"));
            TestReport.Check(hasLabelLine, ".docx: a list label in a paragraph without a strut carries its own line-height");
        }
        // exact lines stay exact beside a label of another face, also where the text is all in the paragraph's own (LibreOffice: SwTextFormatter::CalcRealHeight, Fix)
        string bullets = Path.Combine(data, "libreoffice", "sw", "qa", "extras", "ooxmlexport", "data", "tdf81345.docx");
        using (IWordWindowedDocument document = WordWindowedDocumentOpener.Open(bullets, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            string[] labels = document.RenderBlocks(0, 1)[0].Html.Split(["<span class=\"list-marker\""], StringSplitOptions.None).Skip(1).ToArray();
            TestReport.Check(labels.Length == 5 && labels.All(label => label.StartsWith(" style=\"line-height:0;")), $".docx: the {labels.Length} bullets in a cell's exact 12 pt lines add nothing to them");
        }
        string rtfBullets = Path.Combine(Path.GetTempPath(), $"fastdocview-exact-label-{Guid.NewGuid():N}.rtf");
        try
        {
            File.WriteAllText(rtfBullets, @"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}{\f1 Symbol;}}\pard\plain\f0\fs20\sl-240\slmult0\fi-360\li360{\listtext\f1\fs28 \'b7\tab}one item\par\pard\plain\f0\fs20\fi-360\li360{\listtext\f1\fs28 \'b7\tab}another\par}");
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(rtfBullets, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            string exact = document.RenderBlocks(0, 1)[0].Html, single = document.RenderBlocks(1, 1)[0].Html;
            TestReport.Check(exact.Contains("list-marker\" style=\"line-height:0;") && single.Contains("list-marker") && !single.Contains("list-marker\" style=\"line-height:0;"),
                             $".rtf: a bullet adds nothing to an exact line, and has its own line where the spacing is single (got {exact} {single})");
        }
        finally { File.Delete(rtfBullets); }
        // blanks between runs of two sizes: a portion of blanks alone sets no line, and runs of one look are one portion (LibreOffice porlay.cxx SwLineLayout::CalcLine, thints.cxx SwpHints::MergePortions)
        static string Run(string text, string look = "") => $"<w:r><w:rPr>{look}</w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
        const string Big = "<w:sz w:val=\"40\"/><w:szCs w:val=\"40\"/>", Red = "<w:color w:val=\"C00000\"/>" + Big;
        string[] spaced = [Run("a") + Run(" ", Big) + Run("b", Big), Run("a", Big) + Run(" ", Big) + Run(" ", Big) + Run("b"), Run("a") + Run(" ", Big) + Run("b"), Run("a", Big) + Run(" ", Red) + Run("b"), Run("a") + Run("b", Big) + Run(" ", Big), Run("a") + Run("b", Big) + Run(" ", Red)];
        using (IWordWindowedDocument document = WordWindowedDocumentOpener.Open(DocxFormatEditTest.WritePackage("line-height-blanks-v1.docx", "", string.Concat(spaced.Select(runs => $"<w:p>{runs}</w:p>"))), new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            string got = string.Join(" ", Enumerable.Range(0, spaced.Length).Select(i => string.Join("+", System.Text.RegularExpressions.Regex.Matches(document.RenderBlocks(i, 1)[0].Html, "<span style=\"([^\"]*)\"> </span>").Cast<System.Text.RegularExpressions.Match>()
                .Select(blank => System.Text.RegularExpressions.Regex.Match(blank.Groups[1].Value, "line-height:([0-9.]+)") is { Success: true } line ? line.Groups[1].Value == "0" ? "0" : "line" : "none"))));
            TestReport.Check(got == "line line+line none none line 0", $".docx: blanks that look as the run beside them have its line, others none, at the paragraph's end 0 (got {got})");
        }
        string honYosefDocx = Path.Combine(data, "paged-real", "hon-yosef-libreoffice.docx");
        if (!File.Exists(honYosefDocx)) TestReport.Check(false, "test-data/paged-real/hon-yosef-libreoffice.docx present");
        else
        {
            // LibreOffice's .docx of hon-yosef.doc: the same paragraph (block 97; its spaces are Calibri runs, which set no line)
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(honYosefDocx, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            string mixed = DocxFidelityTest.AsShown(document.RenderBlocks(97, 1)[0].Html);
            TestReport.Check(mixed.Substring(0, mixed.IndexOf('>')).Contains("line-height:0;")
                             && mixed.Contains("<span style=\"line-height:1.1315;font-size:10pt;font-family:'David';\">")
                             && mixed.Contains("<span style=\"font-size:10pt;\"> </span>"),
                ".docx: runs of other faces and sizes: each run its own line, no strut, white-space runs none");
            // pBdr bottom w:space="4": the line 4 pt below the text, nothing above (Word's heading, word-pdf.yml paragraphInfo)
            string heading = Enumerable.Range(0, 10).Select(i => document.RenderBlocks(i, 1)[0].Html).FirstOrDefault(html => html.Contains("border-bottom:")) ?? "";
            // the footnotes part's separator note (w:type="separator"), drawn by the paged view: kept in the index and rendered
            string? separator = (document as IWordDocumentWithNoteSeparator)?.RenderFootnoteSeparator();
            TestReport.Check(separator is not null && separator.Contains("\u200B"), $".docx: the footnote separator note is rendered (got {separator})");
            TestReport.Check(heading.Contains("padding:0pt 0pt 4pt;"), $".docx: a paragraph border's w:space pads its side, a side without a line none (got {heading.Substring(0, Math.Min(300, heading.Length))})");
        }
    }
}
