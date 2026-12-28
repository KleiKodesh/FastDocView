using System.IO.Compression;

namespace FastDocView.Tests;

/// <summary>A run that draws nothing has no element (WordEmptyRunHtml): it made its line as high as its own size, and an empty paragraph with one had no line at all. One in a paragraph that draws nothing stays: what is typed goes into it.</summary>
public static class EmptyRunsTest
{
    public static void Run()
    {
        TestReport.Step("Runs that draw nothing");
        const string big = "<w:rPr><w:sz w:val=\"40\"/></w:rPr>", empty = "<w:r>" + big + "</w:r>";
        static string Text(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
        static string Big(string content) => $"<w:r>{big}{content}</w:r>";
        (string Xml, string Inner, string What)[] cases = [
            (empty + Text("ab"), "ab", "at the start"),
            (Text("ab") + empty + Text("cd"), "abcd", "in the middle"),
            (Text("ab") + Big("<w:t></w:t>") + Big("<w:lastRenderedPageBreak/>"), "ab", "an empty w:t and a layout hint, at the end"),
            (empty, "<span style=\"font-size:20pt;\"></span>", "alone: the letter typed next goes into it"),
            ("<w:pPr><w:rPr><w:b/><w:u w:val=\"single\"/></w:rPr></w:pPr>", "<span style=\"font-weight:bold;\"><span style=\"text-decoration:underline;\"></span></span>", "none: the letter typed next has the mark's look"),
            ("<w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r/>", "", "a plain one, in a paragraph with a mark of another look"),
            (Text("ab") + Big("<w:fldChar w:fldCharType=\"begin\"/>") + Big("<w:instrText> QUOTE x </w:instrText>") + Big("<w:fldChar w:fldCharType=\"separate\"/>") + Text("cd") + Big("<w:fldChar w:fldCharType=\"end\"/>"), "ab<span class=\"range-field\">cd</span>", "a field's marks and code"),
            ("<w:hyperlink w:anchor=\"b\">" + empty + Text("ab") + "</w:hyperlink>", "<a class=\"link\" href=\"#bookmark-b\">ab</a>", "in a link"),
            (Text("ab") + "<w:bookmarkStart w:id=\"1\" w:name=\"b\"/>" + empty + "<w:bookmarkEnd w:id=\"1\"/>" + Text("cd"), "ab<span class=\"bookmark\" id=\"bookmark-b\"></span>cd", "in a bookmark"),
            ("<w:pPr><w:jc w:val=\"both\"/></w:pPr>" + Text("ab") + Big("<w:t>c</w:t><w:br/>") + Text("de"),
                "<span class=\"after-justified-lines\" style=\"display:block;text-indent:0\"><span style=\"line-height:1.15;\">de</span></span>", "a run that ends with the last break of a justified paragraph"),
        ];
        string docx = Path.Combine(TestReport.OutputDirectory, "empty-runs-v2.docx");
        File.Delete(docx);
        using (ZipArchive zip = ZipFile.Open(docx, ZipArchiveMode.Create))
        {
            void Part(string name, string xml) { using var writer = new StreamWriter(zip.CreateEntry(name).Open()); writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + xml); }
            Part("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            Part("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Part("word/document.xml", "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" + string.Concat(cases.Select(one => "<w:p>" + one.Xml + "</w:p>")) + "<w:sectPr/></w:body></w:document>");
        }
        string odt = Path.Combine(TestReport.OutputDirectory, "empty-runs-v1.fodt");
        File.WriteAllText(odt, "<?xml version=\"1.0\"?><office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" office:mimetype=\"application/vnd.oasis.opendocument.text\"><office:automatic-styles><style:style style:name=\"T1\" style:family=\"text\"><style:text-properties fo:font-size=\"20pt\"/></style:style></office:automatic-styles><office:body><office:text>"
            + "<text:p>ab<text:span text:style-name=\"T1\"/>cd</text:p><text:p>ab<text:span text:style-name=\"T1\"><text:bookmark text:name=\"b\"/></text:span>cd</text:p><text:p><text:span text:style-name=\"T1\"><text:span text:style-name=\"T1\"/></text:span></text:p></office:text></office:body></office:document>");
        using var set = new WordWindowedDocumentSet(Path.Combine(TestReport.OutputDirectory, "index-cache-empty-runs"));
        string[] Inner(string file, int count) => set.Use(set.Open(file, WordIndexMode.InMemory, null, default), document =>
        {
            document.ScanAhead(int.MaxValue);
            return document.RenderBlocks(0, count).Select(block => System.Text.RegularExpressions.Regex.Replace(block.Html, "^<p[^>]*>|</p>$", "")).ToArray();
        });
        string[] html = Inner(docx, cases.Length);
        for (int i = 0; i < cases.Length; i++) TestReport.Check(html[i].Substring(Math.Max(0, html[i].IndexOf("<span class=\"after-justified", StringComparison.Ordinal))) == cases[i].Inner, $".docx, {cases[i].What}: {html[i]}");
        string[] spans = Inner(odt, 3), drawn = ["abcd", "ab<span class=\"bookmark\" id=\"bookmark-b\"></span>cd", ""];
        for (int i = 0; i < 3; i++) TestReport.Check(spans[i] == drawn[i], $".odt, paragraph {i}: {spans[i]}");
    }
}
