using System.IO.Compression;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// What the edits of the body do to Word's comments (w:commentRangeStart / End, the w:commentReference run) and what a save leaves in
/// comments.xml. The same document and the same edits as scripts/word-comments-probe.ps1 makes in real Word, printed in the same short
/// form, so the two lists are read side by side.
/// </summary>
public static class DocxCommentMarksTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    private static string Run(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
    private static string Start(int id) => $"<w:commentRangeStart w:id=\"{id}\"/>";
    private static string End(int id) => $"<w:commentRangeEnd w:id=\"{id}\"/><w:r><w:rPr><w:rStyle w:val=\"CommentReference\"/></w:rPr><w:commentReference w:id=\"{id}\"/></w:r>";
    private static string Line(string content) => $"<w:p>{content}</w:p>";

    private static readonly string Body =
        Line(Run("alpha ") + Start(0) + Start(1) + Start(2) + Run("bravo") + End(0) + End(1) + End(2) + Run(" charlie delta"))
        + Line(Start(3) + Run("echo") + End(3) + Run(" foxtrot golf"))
        + Line(Run("hotel india ") + Start(4) + Run("juliet") + End(4))
        + Line(Run("kilo ") + Start(5) + Run("lima"))
        + Line(Run("mike") + End(5) + Run(" november"))
        + Line(Start(6) + Run("oscar") + End(6))
        + Line(Run("papa ") + Start(7) + Start(8) + Run("quebec") + End(7) + End(8))
        + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid>"
        + $"<w:tr><w:tc><w:tcPr/>{Line(Start(9) + Run("sierra") + End(9))}</w:tc><w:tc><w:tcPr/>{Line(Run("tango"))}</w:tc></w:tr>"
        + $"<w:tr><w:tc><w:tcPr/>{Line(Run("uniform"))}</w:tc><w:tc><w:tcPr/>{Line(Run("victor"))}</w:tc></w:tr></w:tbl>"
        + Line(Run("romeo"));

    private static DocxParagraphReplaceRange Replace(int offset, int endBlock, int endOffset, params string[] lines) => new(offset, endBlock, endOffset, lines);

    /// <summary>Each edit: its name in the Word probe, the block it is made on and the edits in turn.</summary>
    private static readonly (string Name, int Block, DocxParagraphEdit[] Edits)[] Cases =
    [
        ("type at the start of bravo", 0, [new DocxParagraphReplaceText(6, 0, "X")]),
        ("type at the end of bravo", 0, [new DocxParagraphReplaceText(11, 0, "X")]),
        ("type at the paragraph start echo", 1, [new DocxParagraphReplaceText(0, 0, "X")]),
        ("type at the paragraph end juliet", 2, [new DocxParagraphReplaceText(18, 0, "X")]),
        ("delete bravo", 0, [new DocxParagraphReplaceText(6, 5, "")]),
        ("Shift+Right bravo and a space", 0, [new DocxParagraphReplaceText(6, 6, "")]),
        ("five Delete keys at bravo", 0, Enumerable.Repeat<DocxParagraphEdit>(new DocxParagraphReplaceText(6, 1, ""), 5).ToArray()),
        ("five Backspace keys after bravo", 0, Enumerable.Range(0, 5).Select(i => (DocxParagraphEdit)new DocxParagraphReplaceText(10 - i, 1, "")).ToArray()),
        ("type over bravo", 0, [new DocxParagraphReplaceText(6, 5, "X")]),
        ("delete alpha to bra", 0, [new DocxParagraphReplaceText(0, 9, "")]),
        ("delete vo to char", 0, [new DocxParagraphReplaceText(9, 7, "")]),
        ("delete alpha to charlie", 0, [new DocxParagraphReplaceText(0, 19, "")]),
        ("type over alpha to charlie", 0, [new DocxParagraphReplaceText(0, 19, "X")]),
        ("delete the text of oscar", 5, [new DocxParagraphReplaceText(0, 5, "")]),
        ("delete the text of oscar, then type", 5, [new DocxParagraphReplaceText(0, 5, ""), new DocxParagraphReplaceText(0, 0, "X")]),
        ("delete the line of oscar", 5, [Replace(0, 6, 0, "")]),
        ("Enter at the start of bravo", 0, [Replace(6, 0, 6, "", "")]),
        ("Enter in bravo", 0, [Replace(9, 0, 9, "", "")]),
        ("Enter at the end of bravo", 0, [Replace(11, 0, 11, "", "")]),
        ("Enter at the end of juliet", 2, [Replace(18, 2, 18, "", "X")]),
        ("Enter at the start of echo", 1, [Replace(0, 1, 0, "", "")]),
        ("paste three lines at the end of juliet", 2, [Replace(18, 2, 18, "one", "two", "three")]),
        ("join lima and mike", 3, [Replace(9, 4, 0, "")]),
        ("delete the line of kilo", 3, [Replace(0, 4, 0, "")]),
        ("delete the line of mike", 4, [Replace(0, 5, 0, "")]),
        ("delete golf to nov", 1, [Replace(13, 4, 8, "")]),
        ("delete quebec", 6, [new DocxParagraphReplaceText(5, 6, "")]),
        ("replace all bravo", 0, [new DocxParagraphReplaceEach(0, [new DocxTextChange(0, 6, 0, 11, "X")])]),
        ("replace all bravo with nothing", 0, [new DocxParagraphReplaceEach(0, [new DocxTextChange(0, 6, 0, 11, "")])]),
        ("bold the first line", 0, [new DocxParagraphFormatRange(0, 0, 25, new DocxRunFormat(Bold: true))]),
        ("clear the formatting of line one", 0, [new DocxParagraphFormatRange(0, 0, 25, new DocxRunFormat(Clear: true))]),
        ("delete the text of a cell", 7, [new DocxParagraphReplaceText(0, 6, "")]),
        ("delete a cell's row", 7, [new DocxTableEdit(0, 0, DocxTableCommand.DeleteRows)]),
        ("delete a column", 7, [new DocxTableEdit(0, 0, DocxTableCommand.DeleteColumns)]),
        ("delete the table", 7, [new DocxTableEdit(0, 0, DocxTableCommand.DeleteTable)]),
        ("select all, delete", 0, [Replace(0, 8, 5, "")]),
    ];

    /// <summary>Every edit made on the document (a Word-saved one when <paramref name="source"/> is given), printed as the probe prints Word's.</summary>
    public static void Show(string? source)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "comments");
        Directory.CreateDirectory(folder);
        string made = Path.Combine(folder, "comment-marks-v1.docx");
        if (source is null) WritePackage(made, Body); else File.Copy(source, made, true);
        string[] before = Short(Part(made, "word/document.xml")!);
        for (int i = 0; i < Cases.Length; i++)
        {
            (string name, int block, DocxParagraphEdit[] edits) = Cases[i];
            string path = Path.Combine(folder, $"edit-{i + 1:00}.docx");
            File.Copy(made, path, true);
            Console.WriteLine($"===== EDIT {i + 1} {name}");
            try
            {
                using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                document.ScanAhead(int.MaxValue);
                foreach (DocxParagraphEdit edit in edits) document.ApplyParagraphEdit(block, edit);
                document.SaveEdits();
            }
            catch (Exception exception) { Console.WriteLine($"   FAILED: {exception.GetType().Name}: {exception.Message}"); continue; }
            string body = Part(path, "word/document.xml")!;
            foreach (string line in Short(body).Where(line => !before.Contains(line))) Console.WriteLine(line);
            var named = Ids(body, "commentReference");
            Console.WriteLine($"   comments.xml: {string.Join(",", Ids(Part(path, "word/comments.xml")!, "comment"))}; named in the body: {string.Join(",", named)}"
                + $"; starts {string.Join(",", Ids(body, "commentRangeStart"))}; ends {string.Join(",", Ids(body, "commentRangeEnd"))}");
        }
    }

    private static int[] Ids(string xml, string element) =>
        Regex.Matches(xml, $@"<w:{element} [^>]*?w:id=""(-?\d+)""").Select(match => int.Parse(match.Groups[1].Value)).ToArray();

    private static string? Part(string path, string name)
    {
        using ZipArchive zip = ZipFile.OpenRead(path);
        if (zip.GetEntry(name) is not { } entry) return null;
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    /// <summary>The body's lines in the probe's short form (Short-Body there).</summary>
    private static string[] Short(string xml)
    {
        string body = Regex.Match(xml, "(?s)<w:body>(.*)<w:sectPr").Groups[1].Value;
        body = Regex.Replace(body, @" (w:rsid\w*|w14:paraId|w14:textId|xml:space)=""[^""]*""", "");
        body = Regex.Replace(body, "(?s)<w:tblPr>.*?</w:tblPr>|<w:tblPr/>|<w:tblGrid>.*?</w:tblGrid>|<w:tcPr>.*?</w:tcPr>|<w:tcPr/>", "");
        body = Regex.Replace(body, @"<w:commentRangeStart w:id=""(-?\d+)""/>", "[S$1]");
        body = Regex.Replace(body, @"<w:commentRangeEnd w:id=""(-?\d+)""/>", "[E$1]");
        body = Regex.Replace(body, @"<w:commentReference w:id=""(-?\d+)""/>", "{REF$1}");
        return Regex.Replace(body, "</?w:t>", "").Replace("</w:p>", "</w:p>\n").Split('\n');
    }

    private static void WritePackage(string path, string body)
    {
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + text);
        }
        const string types = "application/vnd.openxmlformats-officedocument.wordprocessingml.", relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        Entry("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + $"<Override PartName=\"/word/document.xml\" ContentType=\"{types}document.main+xml\"/><Override PartName=\"/word/comments.xml\" ContentType=\"{types}comments+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"{types}styles+xml\"/></Types>");
        Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}comments\" Target=\"comments.xml\"/><Relationship Id=\"rId2\" Type=\"{relations}styles\" Target=\"styles.xml\"/></Relationships>");
        Entry("word/styles.xml", $"<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"character\" w:styleId=\"CommentReference\"><w:name w:val=\"annotation reference\"/><w:rPr><w:sz w:val=\"16\"/><w:szCs w:val=\"16\"/></w:rPr></w:style></w:styles>");
        Entry("word/comments.xml", $"<w:comments {W}>" + string.Concat(Enumerable.Range(0, 10).Select(id =>
            $"<w:comment w:id=\"{id}\" w:author=\"Dana Writer\" w:date=\"2026-12-23T20:00:00Z\" w:initials=\"DW\">{Line("<w:r><w:annotationRef/></w:r>" + Run("remark " + id))}</w:comment>")) + "</w:comments>");
        Entry("word/document.xml", $"<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
    }
}
