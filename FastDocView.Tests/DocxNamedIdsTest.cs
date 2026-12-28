using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Lists and styles a document names without having them: such a paragraph has no number and keeps its id, and a list or style an edit makes never takes
/// the id (<see cref="DocxNamedIds"/>; Word: scripts/word-dangling-ids-probe.ps1).
/// </summary>
public static class DocxNamedIdsTest
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Declared = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string Types = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string Normal = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>";
    private const string Filler = "<w:p><w:r><w:t>p</w:t></w:r></w:p>";
    private const string Bullets = "ListBullet";

    private static string Numbered(int id) => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{id}\"/></w:numPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>";
    private static readonly string Styled = $"<w:p><w:pPr><w:pStyle w:val=\"{Bullets}\"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>";
    private static string List(int id) => "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"upperRoman\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum>"
        + $"<w:num w:numId=\"{id}\"><w:abstractNumId w:val=\"0\"/></w:num>";

    private static readonly string[] Places = ["the body", "a cell", "a control", "a text box", "a tracked change", "a footnote", "an endnote", "a header", "a footer", "a comment", "a style"];

    public static void Run()
    {
        TestReport.Step("Docx: lists and styles named without a definition");
        foreach (string place in Places)
            foreach (string mode in new[] { "held", "big", "big, its index read again" }) RunPlace(place, mode);
        RunHighest();
        RunOutOfTheText();
        RunBeforeTheIndex();
    }

    /// <summary>A document whose <paramref name="dangling"/> paragraphs stand in <paramref name="place"/>, two plain ones after them in the body.</summary>
    private static string Write(string name, string place, string dangling, int list = 1)
    {
        string body = place switch
        {
            "the body" => dangling,
            "a cell" => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{dangling}</w:tc></w:tr></w:tbl>",
            "a control" => $"<w:sdt><w:sdtPr/><w:sdtContent>{dangling}</w:sdtContent></w:sdt>",
            "a text box" => $"<w:p><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:150pt;height:60pt\"><v:textbox><w:txbxContent>{dangling}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>",
            "a tracked change" => dangling.Replace("<w:pPr>", "<w:pPr><w:pPrChange w:id=\"9\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"><w:pPr>").Replace("</w:pPr>", "</w:pPr></w:pPrChange></w:pPr>"),
            _ => "",
        };
        string styles = place != "a style" ? "" : "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Mine\"><w:name w:val=\"Mine\"/>"
            + $"<w:basedOn w:val=\"{Bullets}\"/><w:pPr><w:numPr><w:numId w:val=\"2\"/></w:numPr></w:pPr></w:style>";
        string header = $"<w:p><w:pPr><w:sectPr><w:headerReference xmlns:r=\"{Types.TrimEnd('/')}\" w:type=\"default\" r:id=\"rId12\"/></w:sectPr></w:pPr></w:p>";
        string path = DocxFormatEditTest.WritePackage(name, Normal + styles, body + Filler + Filler + header + Filler, List(list));
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Update);
        void Part(string part, string type, int id, string root, string text)
        {
            using (var writer = new StreamWriter(zip.CreateEntry("word/" + part).Open(), new UTF8Encoding(false))) writer.Write($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:{root} {Declared}>{text}</w:{root}>");
            Change("word/_rels/document.xml.rels", "</Relationships>", $"<Relationship Id=\"rId{id}\" Type=\"{Types}{type}\" Target=\"{part}\"/></Relationships>");
            Change("[Content_Types].xml", "</Types>", $"<Override PartName=\"/word/{part}\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.{type}+xml\"/></Types>");
        }
        void Change(string entry, string old, string made)
        {
            string text;
            using (var reader = new StreamReader(zip.GetEntry(entry)!.Open())) text = reader.ReadToEnd();
            zip.GetEntry(entry)!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new UTF8Encoding(false));
            writer.Write(text.Replace(old, made));
        }
        string In(string of) => place == of ? dangling : Filler;
        Part("footnotes.xml", "footnotes", 10, "footnotes", $"<w:footnote w:id=\"2\">{In("a footnote")}</w:footnote>");
        Part("endnotes.xml", "endnotes", 11, "endnotes", $"<w:endnote w:id=\"2\">{In("an endnote")}</w:endnote>");
        Part("header1.xml", "header", 12, "hdr", In("a header"));
        Part("footer1.xml", "footer", 13, "ftr", In("a footer"));
        Part("comments.xml", "comments", 14, "comments", $"<w:comment w:id=\"0\" w:author=\"a\">{In("a comment")}</w:comment>");
        return path;
    }

    private static DocxWindowedDocument Open(string path, bool isBig, string? cache = null)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy
        {
            ForcedMode = isBig ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = isBig, CacheDirectory = cache ?? Fresh("named-ids-index"),
        });
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static string Fresh(string name)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, name);
        if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        Directory.CreateDirectory(folder);
        return folder;
    }

    private static DocxParagraphSetFormat Decimal(int block) => new(block, new DocxParagraphFormat { List = "number:decimal:%1." });

    /// <summary>The w:num ids and the style ids of the saved file.</summary>
    private static (int[] Lists, string[] Styles) Defined(string path)
    {
        using ZipArchive zip = ZipFile.OpenRead(path);
        XElement Root(string part) { using Stream stream = zip.GetEntry(part)!.Open(); return XDocument.Load(stream).Root!; }
        return (Root("word/numbering.xml").Elements(W + "num").Select(num => (int)num.Attribute(W + "numId")!).ToArray(),
                Root("word/styles.xml").Elements(W + "style").Select(style => (string)style.Attribute(W + "styleId")!).ToArray());
    }

    private static int BlockOf(DocxWindowedDocument document, string text) => Enumerable.Range(0, document.BlockCount).First(block => document.BlockXml(block).StartsWith("<w:p>", StringComparison.Ordinal) && document.ParagraphText(block) == text);

    private static void RunPlace(string place, string mode)
    {
        string path = Write("named-ids.docx", place, Numbered(2) + Styled), cache = Fresh("named-ids-index");
        if (mode.EndsWith("again", StringComparison.Ordinal)) { using DocxWindowedDocument first = Open(path, true, cache); }
        string what;
        using (DocxWindowedDocument document = Open(path, mode != "held", cache))
        {
            int block = BlockOf(document, "p");
            document.ApplyParagraphEdit(block, Decimal(block));
            document.ApplyParagraphEdit(block + 1, new DocxParagraphSetStyle(block + 1, "List Bullet"));
            bool isFresh = document.LiveIndexMatchesFreshScan(out string problem);
            document.SaveEdits();
            (int[] lists, string[] styles) = Defined(path);
            bool isFree = lists.Length == 3 && !lists.Contains(2) && !styles.Contains(Bullets) && styles.Contains(Bullets + "n2");
            what = $"{(isFree && isFresh ? "" : "NOT ")}free: lists {string.Join(" ", lists)}, styles {string.Join(" ", styles)} {problem}";
        }
        TestReport.Check(!what.StartsWith("NOT", StringComparison.Ordinal), $"named in {place}, {mode}: {what}");
    }

    /// <summary>The highest id an int holds, defined or only named: the next list gets the lowest free one.</summary>
    private static void RunHighest()
    {
        foreach (bool isDefined in new[] { true, false })
        {
            string path = Write("named-ids-highest.docx", "the body", Numbered(int.MaxValue) + Numbered(2), isDefined ? int.MaxValue : 1);
            using DocxWindowedDocument document = Open(path, isBig: false);
            int block = BlockOf(document, "p");
            document.ApplyParagraphEdit(block, Decimal(block));
            document.SaveEdits();
            int made = Defined(path).Lists.Last();
            TestReport.Check(made == (isDefined ? 1 : 3), $"the highest id {(isDefined ? "defined" : "named")}: the new list is {made}");
        }
    }

    /// <summary>The paragraph deleted before the list is made, over a save too, comes back with an undo: still no item of it.</summary>
    private static void RunOutOfTheText()
    {
        foreach (bool isBig in new[] { false, true })
            foreach (string place in new[] { "the body", "a header" })
            {
                string path = Write("named-ids-undone.docx", place, Numbered(2));
                DocxEditHistory? history;
                using (DocxWindowedDocument document = Open(path, isBig))
                {
                    if (place == "a header") document.ApplyParagraphEdit(0, new DocxEditHeaderFooter("word/header1.xml", [new DocxNoteStep(0, Decimal(0) with { Format = new DocxParagraphFormat { List = "none" } })]));
                    else document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, 1, 0, [""]));
                    document.SaveEdits();
                    history = document.TakeEditHistory();
                }
                using (ZipArchive zip = ZipFile.OpenRead(path))
                using (var reader = new StreamReader(zip.GetEntry(place == "a header" ? "word/header1.xml" : "word/document.xml")!.Open()))
                    TestReport.Check(!reader.ReadToEnd().Contains("w:numId w:val=\"2\""), $"{place}, {(isBig ? "big" : "held")}: the saved file names it no more");
                using DocxWindowedDocument saved = Open(path, isBig);
                saved.AdoptEditHistory(history!);
                int block = BlockOf(saved, "p");
                saved.ApplyParagraphEdit(block, Decimal(block));
                string made = saved.BlockXml(block);
                TestReport.Check(!made.Contains("w:numId w:val=\"2\"") && made.Contains("w:numId w:val=\"3\""), $"named in {place} before a save, {(isBig ? "big" : "held")}: the list made after it is another ({made})");
            }
    }

    /// <summary>A book still being read for its first index: what it names is not known yet, and a list or a style is not made till it is.</summary>
    private static void RunBeforeTheIndex()
    {
        string path = Write("named-ids-early.docx", "the body", string.Concat(Enumerable.Repeat(Filler, 50_000)) + Numbered(2) + Styled);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true, CacheDirectory = Fresh("named-ids-index") });
        string Refused(DocxParagraphEdit edit)
        {
            try { document.ApplyParagraphEdit(0, edit); return "made"; }
            catch (DocxEditRefusedException refused) { return refused.Reason.ToString(); }
        }
        bool isEarly = !document.IsIndexComplete;
        string list = Refused(Decimal(0)), style = Refused(new DocxParagraphSetStyle(0, "List Bullet"));
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, Decimal(0));
        string made = document.BlockXml(0);
        TestReport.Check(isEarly && list == "Indexing" && style == "Indexing" && made.Contains("w:numId w:val=\"3\""), $"before the index is whole ({(isEarly ? "not yet" : "it is")}): a list {list}, a style {style}; after it: {made}");
    }
}
