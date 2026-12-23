using System.IO.Compression;
using System.Text;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The text of headers and footers edited (DocxWindowedDocument.HeaderFooterEditing.cs) in a document of two sections with default, first and even
/// parts: typing, Enter, joins, bold; in a table, a content control and beside a page number; undo, redo, a crash, a save. Small and big documents.
/// </summary>
public static class DocxHeaderFooterEditTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string Relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string ContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";
    private const string PageField = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
    private const string Main = "word/header1.xml", First = "word/header2.xml", Even = "word/header3.xml", Foot = "word/footer1.xml";

    public static void Run()
    {
        TestReport.Step("Headers and footers edited");
        RunKeptReferences();
        foreach (bool big in new[] { false, true })
        {
            RunText(big);
            RunTypingIsOneStep(big);
            RunCrash(big);
            RunStyle(big);
            RunRefused(big);
        }
    }

    /// <summary>Which references a command adds so that later sections show what they showed. A section is written "start [title] | slot=id ...".</summary>
    private static void RunKeptReferences()
    {
        static DocxSectionReferenceState State(bool even, params string[] sections) => new(sections.Select(text =>
        {
            string[] words = text.Split([' '], StringSplitOptions.RemoveEmptyEntries);
            var ids = new string?[DocxSectionReferences.Slots];
            foreach (string word in words.Where(word => word.Contains('='))) ids[word[0] - '0'] = word.Substring(2);
            return new DocxSectionReferenceSet(words.Contains("continuous") ? WordDocumentSectionStart.Continuous : WordDocumentSectionStart.NextPage, words.Contains("title"), ids);
        }).ToList(), even);
        static void Check(string what, DocxSectionReferenceState before, int fromBefore, DocxSectionReferenceState after, int fromAfter, string expected)
        {
            string added = string.Join(" ", DocxSectionReferences.KeepShown(before, fromBefore, after, fromAfter).Select(one => $"{one.Section}:{one.Slot}={one.Id ?? "empty"}"));
            TestReport.Check(added == expected, $"{what} ({(added.Length == 0 ? "nothing" : added)})");
        }
        // a break between a and b deleted, the section left shows a
        Check("the section after a deleted break keeps what it showed", State(false, "0=a", "0=b", ""), 2, State(false, "0=a", ""), 1, "1:0=b");
        Check("a header put on in a section: the one after shows none still, by an empty part", State(false, "", "", ""), 2, State(false, "", "0=n", ""), 2, "2:0=empty");
        Check("a continuous one goes along, the next one does not", State(false, "0=a", "continuous", "", ""), 1, State(false, "0=n", "continuous", "", ""), 1, "2:0=a");
        Check("a continuous one with a reference of its own does not go along", State(false, "0=a", "continuous 3=f", ""), 1, State(false, "0=n", "continuous 3=f", ""), 1, "1:0=a");
        Check("one with its own reference ends the search", State(false, "0=a", "0=b", ""), 1, State(false, "0=n", "0=b", ""), 1, "");
        Check("a first header changed: only a section that shows one gets it", State(false, "title 1=f", "", "title"), 1, State(false, "title 1=n", "", "title"), 1, "2:1=f");
        Check("an even header changed with the setting off adds nothing", State(false, "2=e", ""), 1, State(false, "2=n", ""), 1, "");
        Check("even pages switched on show the default they showed", State(false, "0=a", "0=b"), 1, State(true, "0=a 2=n", "0=b"), 1, "1:2=b");
        Check("what follows alike needs one reference", State(false, "0=a", "", ""), 1, State(false, "0=n", "", ""), 1, "1:0=a");
        Check("nothing changed, nothing added", State(true, "title 0=a 1=f 2=e", "title", ""), 1, State(true, "title 0=a 1=f 2=e", "title", ""), 1, "");
    }

    private static string P(string text) => $"<w:p><w:pPr><w:pStyle w:val=\"Header\"/></w:pPr><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

    /// <summary>Section 1: default (paragraph, table, content control), first and even header, a footer with the page number. Section 2: none of its own.</summary>
    private static string Write(string name)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, name);
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text) { using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new UTF8Encoding(false)); writer.Write(text); }
        string Type(string part, string type) => $"<Override PartName=\"/word/{part}.xml\" ContentType=\"{ContentType}{type}+xml\"/>";
        string Relates(int id, string type, string target) => $"<Relationship Id=\"rId{id}\" Type=\"{Relationship}{type}\" Target=\"{target}\"/>";
        const string Relationships = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
        Entry("[Content_Types].xml", Head + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + Type("document", "document.main") + Type("styles", "styles") + Type("settings", "settings") + Type("header1", "header") + Type("header2", "header") + Type("header3", "header") + Type("footer1", "footer") + "</Types>");
        Entry("_rels/.rels", Head + Relationships + Relates(1, "officeDocument", "word/document.xml") + "</Relationships>");
        Entry("word/_rels/document.xml.rels", Head + Relationships + Relates(1, "styles", "styles.xml") + Relates(2, "settings", "settings.xml") + Relates(3, "header", "header1.xml")
            + Relates(4, "header", "header2.xml") + Relates(5, "header", "header3.xml") + Relates(6, "footer", "footer1.xml") + "</Relationships>");
        Entry("word/styles.xml", $"{Head}<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Header\"><w:name w:val=\"header\"/><w:basedOn w:val=\"Normal\"/></w:style></w:styles>");
        Entry("word/settings.xml", $"{Head}<w:settings {W}><w:evenAndOddHeaders/></w:settings>");
        Entry(Main, $"{Head}<w:hdr {W}>{P("main top")}<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>{P("left cell")}</w:tc>"
            + $"<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>{P("right cell")}</w:tc></w:tr></w:tbl><w:sdt><w:sdtPr><w:id w:val=\"7\"/></w:sdtPr><w:sdtContent>{P("in a control")}</w:sdtContent></w:sdt></w:hdr>");
        Entry(First, $"{Head}<w:hdr {W}>{P("first top")}</w:hdr>");
        Entry(Even, $"{Head}<w:hdr {W}>{P("even top")}</w:hdr>");
        Entry(Foot, $"{Head}<w:ftr {W}><w:p><w:r><w:t xml:space=\"preserve\">page </w:t></w:r>{PageField}<w:r><w:t xml:space=\"preserve\"> end</w:t></w:r></w:p></w:ftr>");
        string Body(int from, int to) => string.Concat(Enumerable.Range(from, to - from).Select(i => $"<w:p><w:r><w:t>paragraph {i}</w:t></w:r></w:p>"));
        Entry("word/document.xml", $"{Head}<w:document {W} xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:body>{Body(0, 1500)}<w:p><w:pPr><w:sectPr>"
            + "<w:headerReference w:type=\"default\" r:id=\"rId3\"/><w:headerReference w:type=\"first\" r:id=\"rId4\"/><w:headerReference w:type=\"even\" r:id=\"rId5\"/><w:footerReference w:type=\"default\" r:id=\"rId6\"/><w:titlePg/></w:sectPr></w:pPr></w:p>"
            + $"{Body(1500, 3000)}<w:sectPr/></w:body></w:document>");
        return path;
    }

    private sealed class Sample
    {
        private readonly WordIndexPolicy _policy;
        public string Path { get; }
        private readonly string _journals;

        public Sample(string check, bool big)
        {
            string name = $"header-edit-{check}-{(big ? "big" : "small")}";
            Path = Write(name + "-v1.docx");
            string Fresh(string folder)
            {
                folder = System.IO.Path.Combine(TestReport.OutputDirectory, "package-save", folder);
                if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
                return folder;
            }
            _policy = new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Fresh(name + "-index") };
            _journals = Fresh(name + "-journals");
        }

        public DocxWindowedDocument Open()
        {
            DocxWindowedDocument document = DocxWindowedDocument.Open(Path, _policy);
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(_journals);
            return document;
        }

        public Dictionary<string, string> Parts()
        {
            using ZipArchive zip = ZipFile.OpenRead(Path);
            return zip.Entries.ToDictionary(entry => entry.FullName, entry => { using var reader = new StreamReader(entry.Open()); return reader.ReadToEnd(); });
        }
    }

    private static bool Throws<T>(Action action) where T : Exception { try { action(); return false; } catch (T) { return true; } }
    private static DocxNoteStep Replace(int paragraph, int offset, int endParagraph, int endOffset, params string[] lines) => new(paragraph, new DocxParagraphReplaceRange(offset, endParagraph, endOffset, lines));
    private static string Texts(DocxWindowedDocument document, int id) => string.Join("|", document.HeaderFooterForEditing(id).Paragraphs.Select(text => text ?? "(not edited)"));

    private static void RunText(bool big)
    {
        var sample = new Sample("text", big);
        Dictionary<string, string> file = sample.Parts();
        using (DocxWindowedDocument document = sample.Open())
        {
            WordDocumentHeaderFooterSet stories = document.Sections[0].Headers;
            const string before = "main top|left cell|right cell|in a control";
            TestReport.Check(Texts(document, stories.HeaderDefault) == before && document.HeaderFooterForEditing(stories.HeaderDefault).PartName == Main, $"big {big}: a header's paragraphs, in its table and content control too");
            TestReport.Check(Texts(document, stories.FooterDefault) == $"page {DocxNoteFields.FieldCharacter} end", "a page number counts as one character");
            string drawn = document.RenderHeaderFooter(stories.HeaderDefault)!.Html, body = document.RenderBlocks(3, 1)[0].Html;

            document.ApplyParagraphEdit(3, new DocxEditHeaderFooter(Main, [Replace(0, 4, 0, 4, " new"), Replace(1, 4, 1, 4, "", "")]));
            TestReport.Check(Texts(document, stories.HeaderDefault) == "main new top|left| cell|right cell|in a control", "text typed, and Enter in a cell");
            TestReport.Check(document.RenderHeaderFooter(stories.HeaderDefault)!.Html is var html && html.Contains("main new top") && html != drawn && document.RenderBlocks(3, 1)[0].Html == body, "the header is drawn anew, the body as before");
            document.ApplyParagraphEdit(3, new DocxEditHeaderFooter(Main, [Replace(1, 4, 2, 0, "")]));
            TestReport.Check(Texts(document, stories.HeaderDefault) == "main new top|left cell|right cell|in a control", "joined again");
            document.ApplyParagraphEdit(3, new DocxEditHeaderFooter(Main, [new DocxNoteStep(3, new DocxParagraphFormatRange(0, 3, 2, new DocxRunFormat { Bold = true }))]));
            TestReport.Check(document.PartTextForTest(Main)!.Contains("<w:b/>"), "bold in a content control");
            document.ApplyParagraphEdit(1700, new DocxEditHeaderFooter(Foot, [Replace(0, 6, 0, 10, " of the book")]));
            TestReport.Check(Texts(document, stories.FooterDefault) == $"page {DocxNoteFields.FieldCharacter} of the book" && document.PartTextForTest(Foot)!.Contains(PageField), "typed after the page number, which stays as it was");
            TestReport.Check(document.Sections[1].Headers.HeaderDefault == stories.HeaderDefault, "the section after shows the same part");
            TestReport.Check(document.EditSteps(10).Undo.Length == 4 && document.EditSteps(1).Undo[0].Kind == DocxEditStepKind.HeaderFooter, "each edit one step, named");
            TestReport.Check(document.Undo() == 1700 && Texts(document, stories.FooterDefault) == $"page {DocxNoteFields.FieldCharacter} end", "undone, back to its page");
            document.Undo(); document.Undo(); document.Undo();
            TestReport.Check(!document.HasEdits && document.RenderHeaderFooter(stories.HeaderDefault)!.Html == drawn, "all undone: drawn as at first, nothing to save");
            document.Redo(); document.Redo(); document.Redo(); document.Redo();
            document.SaveEdits();
        }
        Dictionary<string, string> saved = sample.Parts();
        TestReport.Check(saved[Main].Contains("main new top") && saved[Foot].Contains(" of the book"), "redone and saved");
        TestReport.Check(file.All(part => part.Key is Main or Foot || saved[part.Key] == part.Value) && saved.Count == file.Count, "every other part byte for byte, the first and even headers too");
        using (DocxWindowedDocument document = sample.Open())
            TestReport.Check(Texts(document, document.Sections[1].Headers.HeaderDefault) == "main new top|left cell|right cell|in a control", "read back, by the section after");
    }

    private static void RunTypingIsOneStep(bool big)
    {
        var sample = new Sample("typing", big);
        using DocxWindowedDocument document = sample.Open();
        int id = document.Sections[0].Headers.HeaderEven;
        for (int i = 0; i < 5; i++) document.ApplyParagraphEdit(20, new DocxEditHeaderFooter(Even, [Replace(0, 4 + i, 0, 4 + i, "x")], ContinuesUndoStep: i > 0));
        document.ApplyParagraphEdit(20, new DocxEditHeaderFooter(First, [Replace(0, 0, 0, 0, "y")], ContinuesUndoStep: true));
        TestReport.Check(document.EditSteps(10).Undo.Length == 2, $"big {big}: typing is one step, in another header a new one");
        document.Undo();
        document.Undo();
        TestReport.Check(Texts(document, id) == "even top" && !document.CanUndo, "undone at once");
        document.Redo();
        TestReport.Check(Texts(document, id) == "evenxxxxx top", "and redone");
    }

    private static void RunCrash(bool big)
    {
        var sample = new Sample("crash", big);
        string first, even;
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyParagraphEdit(20, new DocxEditHeaderFooter(Even, [Replace(0, 0, 0, 4, "a")]));
            document.ApplyParagraphEdit(20, new DocxEditHeaderFooter(Even, [Replace(0, 1, 0, 1, "b", "c")], ContinuesUndoStep: true));
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(First, [new DocxNoteStep(0, new DocxParagraphFormatRange(0, 0, 5, new DocxRunFormat { Italic = true }))]));
            (first, even) = (document.PartTextForTest(First)!, document.PartTextForTest(Even)!);
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument document = sample.Open())
        {
            TestReport.Check(document.PartTextForTest(First) == first && document.PartTextForTest(Even) == even && document.EditSteps(10).Undo.Length == 2, $"big {big}: after a crash the headers are as they were, in the same steps");
            document.Undo(); document.Undo();
            TestReport.Check(!document.HasEdits && Texts(document, document.Sections[0].Headers.HeaderEven) == "even top", "and are undone");
        }
    }

    private static void RunStyle(bool big)
    {
        var sample = new Sample("style", big);
        using DocxWindowedDocument document = sample.Open();
        document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [new DocxNoteStep(1, new DocxParagraphSetStyle(1, null)), new DocxNoteStep(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { Alignment = "center" }))]));
        string text = document.PartTextForTest(Main)!;
        TestReport.Check(text.Split(["pStyle"], StringSplitOptions.None).Length == 4 && text.Contains("<w:jc w:val=\"center\"/>"), $"big {big}: a cell's paragraph loses its style, the first one is centred, in one step");
        TestReport.Check(document.HeaderFooterParagraphLooks(Main, 0).Alignment == "center" && document.EditSteps(5).Undo.Length == 1, "its look is told");
        document.Undo();
        TestReport.Check(!document.HasEdits, "undone");
    }

    private static void RunRefused(bool big)
    {
        var sample = new Sample("refused", big);
        using DocxWindowedDocument document = sample.Open();
        TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter("word/header9.xml", [Replace(0, 0, 0, 0, "x")]))), $"big {big}: a part no section shows is refused");
        TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [Replace(1, 0, 2, 0, "x")]))), "text over two cells is refused");
        TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(First, [Replace(0, 0, 0, 0, "x"), Replace(5, 0, 5, 0, "x")]))), "a paragraph it does not have is refused");
        TestReport.Check(!document.HasEdits && !document.CanUndo, "and nothing is changed, the step before the refused one neither");
    }
}
