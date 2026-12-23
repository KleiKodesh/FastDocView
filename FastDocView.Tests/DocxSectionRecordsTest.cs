using System.IO.Compression;
using System.Text;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Section breaks put in, taken out and changed anywhere in a body: after each step, its undo and its redo the index equals a fresh
/// scan's (section ends, layouts, headers inherited from the section before, note rules) and the body was not scanned whole again.
/// </summary>
public static class DocxSectionRecordsTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
    private const int HeaderParts = 4;

    public static void Run()
    {
        Console.WriteLine("== section records (breaks put in, taken out and changed)");
        string folder = Path.Combine(TestReport.OutputDirectory, "section-records");
        Directory.CreateDirectory(folder);
        Inheritance(Path.Combine(folder, "inherit-v1.docx"));
        BoundedWork(Path.Combine(folder, "bounded-v1.docx"));
        var failures = new List<string>();
        int steps = 0;
        for (int seed = 1; seed <= 40; seed++) steps += RandomSteps(Path.Combine(folder, $"random-{seed}-v1.docx"), seed, failures);
        TestReport.Check(failures.Count == 0, $"{steps} random steps on 40 files, each undone and made again: the index equals a fresh scan, no whole rescan: {string.Join(" ;; ", failures.Take(4))}");
    }

    /// <summary>What a section takes from the one before it follows a break put in before it, or a change of that one.</summary>
    private static void Inheritance(string path)
    {
        const string landscape = "<w:pgSz w:w=\"15840\" w:h=\"12240\" w:orient=\"landscape\"/>", portrait = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>";
        string Lines(int count) => string.Concat(Enumerable.Range(0, count).Select(i => Paragraph($"line {i}")));
        WritePackage(path, Lines(20) + Paragraph("end one", "<w:headerReference w:type=\"default\" r:id=\"rIdH1\"/>" + portrait) + Lines(20)
                           + Paragraph("end two", "<w:type w:val=\"continuous\"/>" + portrait) + Lines(20), "<w:type w:val=\"continuous\"/>" + portrait, 12);
        using DocxWindowedDocument document = Open(path);
        int rescans = DocxWindowedDocument.WholeRescansForTest;
        Same(document, "opened");
        document.SpliceBlocksForTest(5, 5, Paragraph("line 5", "<w:headerReference w:type=\"default\" r:id=\"rIdH2\"/>" + portrait));
        Same(document, "a break before section 1, which has its own header");
        TestReport.Check(document.Sections.Count == 4, "four sections: " + document.Sections.Count);
        document.SpliceBlocksForTest(41, 41, Paragraph("end two", "<w:headerReference w:type=\"default\" r:id=\"rIdH3\"/><w:type w:val=\"continuous\"/>" + landscape));
        Same(document, "section 3 turned, with a header new to the document: the section after it starts a page and shows that header");
        TestReport.Check(document.Sections[document.Sections.Count - 1].Start == WordDocumentSectionStart.NextPage, "continuous after another orientation: a new page");
        document.SpliceBlocksForTest(20, 20, Paragraph("end one"));
        Same(document, "a break taken out");
        while (document.Undo() is not null) Same(document, "undo");
        while (document.Redo() is not null) Same(document, "redo");
        TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, $"no whole rescan ({DocxWindowedDocument.WholeRescansForTest - rescans})");
    }

    /// <summary>A break put in before 2,000 sections that each have their own header reads only the sections beside it, not those after.</summary>
    private static void BoundedWork(string path)
    {
        var body = new StringBuilder();
        for (int i = 0; i < 2000; i++) body.Append(Paragraph($"a {i}")).Append(Paragraph($"b {i}", $"<w:headerReference w:type=\"default\" r:id=\"rIdH{1 + i % HeaderParts}\"/>"));
        WritePackage(path, body.ToString(), "", 15);
        using DocxWindowedDocument document = Open(path);
        int read = DocxWindowedDocument.SectionsReadForTest, rescans = DocxWindowedDocument.WholeRescansForTest;
        document.SpliceBlocksForTest(10, 10, Paragraph("a 5", "<w:type w:val=\"continuous\"/>"));
        document.Undo();
        TestReport.Check(DocxWindowedDocument.SectionsReadForTest - read <= 6 && DocxWindowedDocument.WholeRescansForTest == rescans,
                         $"a break and its undo before 2,000 sections: {DocxWindowedDocument.SectionsReadForTest - read} other sections read");
        Same(document, "after the undo");
    }

    private static int RandomSteps(string path, int seed, List<string> failures)
    {
        var random = new Random(seed);
        var blocks = new StringBuilder();
        for (int i = 0; i < 80; i++)
            blocks.Append(random.Next(10) switch { 0 => Table(i), 1 or 2 => Paragraph($"line {i}", SectionProperties(random)), _ => Paragraph($"line {i}") });
        WritePackage(path, blocks.Append(Paragraph("last")).ToString(), random.Next(4) == 0 ? null : SectionProperties(random), random.Next(2) == 0 ? 15 : 12);
        using DocxWindowedDocument document = Open(path);
        int rescans = DocxWindowedDocument.WholeRescansForTest, made = 0;
        for (int step = 0; step < 25; step++)
        {
            int first = random.Next(document.BlockCount - 1), last = Math.Min(document.BlockCount - 2, first + random.Next(4));
            string xml = string.Concat(Enumerable.Range(0, 1 + random.Next(4)).Select(i => random.Next(7) switch
            {
                0 => Table(i), 1 or 2 or 3 => Paragraph($"new {step}.{i}", SectionProperties(random)), _ => Paragraph($"new {step}.{i}"),
            }));
            document.SpliceBlocksForTest(first, last, xml);
            made++;
            foreach (string stage in new[] { "made", "undone", "made again" })
            {
                if (stage == "undone") document.Undo(); else if (stage == "made again") document.Redo();
                if (!document.LiveIndexMatchesFreshScan(out string problem)) { failures.Add($"seed {seed} step {step} {stage}: {problem}"); return made; }
            }
        }
        while (document.Undo() is not null) { }
        if (!document.LiveIndexMatchesFreshScan(out string end)) failures.Add($"seed {seed} all undone: {end}");
        if (DocxWindowedDocument.WholeRescansForTest != rescans) failures.Add($"seed {seed}: {DocxWindowedDocument.WholeRescansForTest - rescans} whole rescans");
        return made;
    }

    private static void Same(DocxWindowedDocument document, string what) =>
        TestReport.Check(document.LiveIndexMatchesFreshScan(out string problem), what + ": the index equals a fresh scan: " + problem);

    private static DocxWindowedDocument Open(string path)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static string Paragraph(string text, string? sectionProperties = null) =>
        $"<w:p>{(sectionProperties is null ? "" : $"<w:pPr><w:sectPr>{sectionProperties}</w:sectPr></w:pPr>")}<w:r><w:t>{text}</w:t></w:r></w:p>";

    private static string Table(int i) => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell {i}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";

    /// <summary>A w:sectPr's children in CT_SectPr's order.</summary>
    private static string SectionProperties(Random random)
    {
        var xml = new StringBuilder();
        foreach (string kind in new[] { "header", "footer" })
            foreach (string type in new[] { "even", "default", "first" })
                if (random.Next(6) == 0) xml.Append($"<w:{kind}Reference w:type=\"{type}\" r:id=\"rIdH{1 + random.Next(HeaderParts)}\"/>");
        if (random.Next(4) == 0) xml.Append($"<w:footnotePr><w:numRestart w:val=\"{(random.Next(2) == 0 ? "eachSect" : "continuous")}\"/></w:footnotePr>");
        if (random.Next(5) is var start and > 0) xml.Append($"<w:type w:val=\"{new[] { "continuous", "nextColumn", "evenPage", "nextPage" }[start - 1]}\"/>");
        xml.Append(random.Next(3) == 0 ? "<w:pgSz w:w=\"15840\" w:h=\"12240\" w:orient=\"landscape\"/>" : "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>");
        if (random.Next(3) == 0) xml.Append($"<w:pgNumType w:start=\"{random.Next(9)}\"/>");
        if (random.Next(2) == 0) xml.Append($"<w:cols w:num=\"{1 + random.Next(3)}\" w:space=\"720\"/>");
        if (random.Next(3) == 0) xml.Append("<w:titlePg/>");
        if (random.Next(6) == 0) xml.Append("<w:sectPrChange w:id=\"1\" w:author=\"a\"><w:sectPr><w:pgSz w:w=\"9000\" w:h=\"9000\"/></w:sectPr></w:sectPrChange>");
        return xml.ToString();
    }

    private static void WritePackage(string path, string body, string? sectPr, int compatibilityMode)
    {
        const string head = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>", types = "application/vnd.openxmlformats-officedocument.wordprocessingml.",
                     relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new UTF8Encoding(false));
            writer.Write(head + text);
        }
        IEnumerable<int> parts = Enumerable.Range(1, HeaderParts);
        Entry("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
            + $"<Override PartName=\"/word/document.xml\" ContentType=\"{types}document.main+xml\"/><Override PartName=\"/word/settings.xml\" ContentType=\"{types}settings+xml\"/>"
            + string.Concat(parts.Select(i => $"<Override PartName=\"/word/header{i}.xml\" ContentType=\"{types}header+xml\"/>")) + "</Types>");
        Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}settings\" Target=\"settings.xml\"/>"
            + string.Concat(parts.Select(i => $"<Relationship Id=\"rIdH{i}\" Type=\"{relations}header\" Target=\"header{i}.xml\"/>")) + "</Relationships>");
        Entry("word/settings.xml", $"<w:settings {W}><w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{compatibilityMode}\"/></w:compat></w:settings>");
        foreach (int i in parts) Entry($"word/header{i}.xml", $"<w:hdr {W}><w:p><w:r><w:t>header {i}</w:t></w:r></w:p></w:hdr>");
        Entry("word/document.xml", $"<w:document {W}><w:body>{body}{(sectPr is null ? "" : $"<w:sectPr>{sectPr}</w:sectPr>")}</w:body></w:document>");
    }
}
