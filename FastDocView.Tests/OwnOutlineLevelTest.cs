using System.IO.Compression;
using System.Text;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A paragraph with an outline level of its own (w:outlineLvl, sprmPOutLvl) is a heading of the navigation pane, as in Word; a heading
/// style's level stays whatever the paragraph says; a TOC lists the own levels with \u only, and SEQ \s does not begin again at them.
/// The answers are Word 16's (word-open run 52808617612). Files: test-data/outline-levels.
/// </summary>
public static class OwnOutlineLevelTest
{
    public static void Run()
    {
        TestReport.Step("Headings by the paragraph's own outline level");
        string folder = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "outline-levels"));
        string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-outline-levels");
        if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
        // (Epsilon, in a content control, is not listed yet: one block, whatever is in it)
        foreach (string file in new[] { "outline-levels-v1.docx", "outline-levels-v1.doc" })
            foreach (string time in new[] { "first opened", "from its saved index" })
            {
                using var set = new WordWindowedDocumentSet(cache);
                string id = set.Open(Path.Combine(folder, file), WordIndexMode.Sidecar, null, default);
                string headings = set.Use(id, document => { document.ScanAhead(int.MaxValue); return Listed(document); });
                TestReport.Check(headings is "1:2:Beta:own|2:1:Gamma|3:1:Delta" or "1:2:Beta:own|2:1:Gamma|3:1:Delta|4:2:Epsilon", $"{file}, {time}: {headings}");
            }

        const string Heading = "<w:pStyle w:val=\"Heading1\"/>";
        string Paragraph(string properties, string content) => $"<w:p><w:pPr>{properties}</w:pPr>{content}</w:p>";
        string Text(string text) => $"<w:r><w:t>{text}</w:t></w:r>";
        string Field(string code) => $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        string path = Path.Combine(TestReport.OutputDirectory, "outline-levels-cases-v1.docx");
        File.Copy(Path.Combine(folder, "outline-levels-v1.docx"), path, overwrite: true);
        WriteBody(path, Paragraph(Heading, Text("Styled")) + Paragraph("", Field("SEQ Figure \\s 1"))
                        + Paragraph("<w:outlineLvl w:val=\"0\"/>", Text("Own")) + Paragraph("", Field("SEQ Figure \\s 1"))
                        + Paragraph(Heading + "<w:outlineLvl w:val=\"9\"/>", Text("Styled body text")) + Paragraph(Heading + "<w:outlineLvl w:val=\"3\"/>", Text("Styled fourth"))
                        + Paragraph("<w:outlineLvl w:val=\"9\"/>", Text("Body text")) + Paragraph("<w:outlineLvl w:val=\"3\"/>", Text("Fourth"))
                        + Paragraph("<w:pPrChange w:id=\"1\" w:author=\"a\"><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:pPrChange>", Text("Was a heading"))
                        + "<w:tbl><w:tr><w:tc>" + Paragraph("<w:outlineLvl w:val=\"0\"/>", Text("In a cell")) + "</w:tc></w:tr></w:tbl>"
                        + Paragraph("", Field("TOC \\o \"1-9\"")) + Paragraph("", Field("TOC \\o \"1-9\" \\u")));
        using DocxWindowedDocument cases = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        cases.ScanAhead(int.MaxValue);
        const string Styled = "0:1:Styled|2:1:Own:own|4:1:Styled body text|5:1:Styled fourth|7:4:Fourth:own";
        TestReport.Check(Listed(cases) == Styled, "the levels as Word reads them: " + Listed(cases));
        string[] html = cases.RenderBlocks(0, cases.BlockCount).Select(block => block.Html).ToArray();
        string Plain(int block) => System.Text.RegularExpressions.Regex.Replace(html[block], "<[^>]+>", "").Trim();
        TestReport.Check(Plain(1) == "1" && Plain(3) == "2", $"SEQ \\s 1 goes on after an own level: {Plain(1)}, {Plain(3)}");
        TestReport.Check(!html[10].Contains("Own") && !html[10].Contains("Fourth") && html[10].Contains("Styled fourth"), "TOC \\o lists the styled headings alone: " + html[10]);
        TestReport.Check(html[11].Contains("Own") && html[11].Contains("Fourth") && html[11].Contains("Styled fourth"), "TOC \\u lists the own levels too: " + html[11]);

        cases.ApplyParagraphEdit(2, new DocxParagraphReplaceText(3, 0, "ed"));
        TestReport.Check(Listed(cases) == Styled.Replace("Own:", "Owned:"), "typed in: " + Listed(cases));
        cases.ApplyParagraphEdit(2, new DocxParagraphReplaceText(0, 5, ""));
        TestReport.Check(Listed(cases) == Styled.Replace("2:1:Own:own|", ""), "emptied: " + Listed(cases));

        // a new paragraph is like the one the match begins in, its own level too: one text put in place of three paragraphs leaves three
        WriteBody(path, Paragraph("<w:outlineLvl w:val=\"0\"/>", Text("a x")) + Paragraph("", Text("y")) + Paragraph("<w:outlineLvl w:val=\"2\"/>", Text("z b")) + Paragraph("", Text("end")));
        using DocxWindowedDocument replaced = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        replaced.ScanAhead(int.MaxValue);
        var find = new DocxExpressionFind(@"x\ny\nz", true, false);
        replaced.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue);
        replaced.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 3, int.MaxValue, find, new DocxReplaceText(@"x\nw\nq", true, false)));
        bool isFresh = replaced.LiveIndexMatchesFreshScan(out string problem);
        TestReport.Check(isFresh && Listed(replaced).Contains("1:1:w:own"), $"new paragraphs with the first one's level: {Listed(replaced)} {problem}");
        replaced.Undo();
        TestReport.Check(replaced.LiveIndexMatchesFreshScan(out problem) && Listed(replaced) == "0:1:a x:own|2:3:z b:own", $"undone: {Listed(replaced)} {problem}");
    }

    private static string Listed(IWordWindowedDocument document) =>
        string.Join("|", document.Headings.Select(heading => $"{heading.BlockIndex}:{heading.Level}:{heading.Text}{(heading.HasOwnLevel ? ":own" : "")}"));

    private static void WriteBody(string path, string body)
    {
        using ZipArchive package = ZipFile.Open(path, ZipArchiveMode.Update);
        ZipArchiveEntry entry = package.GetEntry("word/document.xml")!;
        string xml;
        using (var reader = new StreamReader(entry.Open(), Encoding.UTF8)) xml = reader.ReadToEnd();
        int start = xml.IndexOf("<w:body>", StringComparison.Ordinal) + "<w:body>".Length, end = xml.LastIndexOf("<w:sectPr", StringComparison.Ordinal);
        entry.Delete();
        using var writer = new StreamWriter(package.CreateEntry("word/document.xml").Open(), new UTF8Encoding(false));
        writer.Write(xml.Substring(0, start) + body + xml.Substring(end));
    }
}
