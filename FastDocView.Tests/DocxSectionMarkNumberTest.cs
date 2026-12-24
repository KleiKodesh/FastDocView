using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A list paragraph that ends a section: counted and labelled only when something is in it. The labels are Word's
/// (scripts/word-section-mark-probe.ps1, run 51504212731, the case of the same name; every case there is this body: "one", the
/// paragraph, "three", "four"). Then edits before and in such a paragraph, a break put in and taken out, each against a fresh scan.
/// </summary>
public static class DocxSectionMarkNumberTest
{
    private const string Numbering = "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>";
    private const string Section = "<w:sectPr><w:type w:val=\"continuous\"/><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr>";
    private const string By = "w:id=\"9\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"";
    private const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
        + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Counted\"><w:name w:val=\"Counted\"/><w:pPr>" + Numbering + "</w:pPr></w:style>";
    private const string List = "<w:abstractNum w:abstractNumId=\"1\"><w:multiLevelType w:val=\"multilevel\"/>"
        + "<w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl>"
        + "<w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%2.\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"1\"/></w:num>";
    private const string Table = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";

    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };

    public static void Run()
    {
        TestReport.Step("Docx: a list paragraph that ends a section is counted only when something is in it, as Word does");
        RunWordCases();
        RunWordSavedDocAndRtf();
        RunStoredIndexOfBefore();
        RunSearch();
        RunEditChecks();
        RunRandomEdits();
    }

    private static string Item(string text, int level = 0) => $"<w:p><w:pPr>{Leveled(level)}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
    private static string Mark(string content = "", string? numbering = null, string markProperties = "") =>
        $"<w:p><w:pPr>{numbering ?? Numbering}{(markProperties.Length > 0 ? $"<w:rPr>{markProperties}</w:rPr>" : "")}{Section}</w:pPr>{content}</w:p>";
    private static string Leveled(int level) => Numbering.Replace("ilvl w:val=\"0\"", $"ilvl w:val=\"{level}\"");
    private static string Around(string middle) => Item("one") + middle + Item("three") + Item("four");
    private static string Run(string content, string properties = "") => $"<w:r>{(properties.Length > 0 ? $"<w:rPr>{properties}</w:rPr>" : "")}{content}</w:r>";
    private static string Field(string code, string result) => Run("<w:fldChar w:fldCharType=\"begin\"/>") + Run($"<w:instrText>{code}</w:instrText>") + Run("<w:fldChar w:fldCharType=\"separate\"/>")
                                                             + result + Run("<w:fldChar w:fldCharType=\"end\"/>");

    /// <summary>The label drawn at every block ("-": none), the body's own last w:sectPr left out.</summary>
    private static string Labels(DocxWindowedDocument document) => Labels(document.RenderBlocks(0, document.BlockCount - 1).Select(block => block.Html));

    private static string Labels(IEnumerable<string> blocks) =>
        string.Join(" ", blocks.Select(html =>
            Regex.Match(html, "<span class=\"list-marker\"[^>]*>(.*?)</span>", RegexOptions.Singleline) is { Success: true } marker ? Regex.Replace(marker.Groups[1].Value, "<[^>]*>|\\s", "") : "-"));

    private static void RunWordCases()
    {
        (string Case, string Body, string Labels)[] cases =
        [
            ("empty-continuous-mode-15", Around(Mark()), "1. - 2. 3."),
            ("empty-by-style", Around(Mark(numbering: "<w:pStyle w:val=\"Counted\"/>")), "1. - 2. 3."),
            ("empty-no-list", Around(Mark(numbering: "")), "1. - 2. 3."),
            ("empty-paragraph-no-section", Around($"<w:p><w:pPr>{Numbering}</w:pPr></w:p>"), "1. 2. 3. 4."),
            ("empty-level-2", Item("one") + Mark(numbering: Leveled(1)) + Item("sub", 1) + Item("four"), "1. - 1. 2."),
            ("empty-level-1-between-level-2", Item("one") + Item("sub", 1) + Mark() + Item("sub", 1) + Item("four"), "1. 1. - 2. 2."),
            ("first-in-document", Mark() + Item("two") + Item("three"), "- 1. 2."),
            ("only-in-its-section", Item("one") + Mark() + Mark() + Item("three"), "1. - - 2."),
            ("after-table", Around(Table + Mark()), "1. - - 2. 3."),
            ("before-table", Item("one") + Mark() + Table + Item("four"), "1. - - 2."),
            ("text", Around(Mark(Run("<w:t>two</w:t>"))), "1. 2. 3. 4."),
            ("empty-run", Around(Mark("<w:r/>")), "1. - 2. 3."),
            ("empty-text", Around(Mark(Run("<w:t></w:t>", "<w:b/>"))), "1. - 2. 3."),
            ("space", Around(Mark(Run("<w:t xml:space=\"preserve\"> </w:t>"))), "1. 2. 3. 4."),
            ("tab", Around(Mark(Run("<w:tab/>"))), "1. 2. 3. 4."),
            ("line-break", Around(Mark(Run("<w:br/>"))), "1. 2. 3. 4."),
            ("page-break", Around(Mark(Run("<w:br w:type=\"page\"/>"))), "1. 2. 3. 4."),
            ("column-break", Around(Mark(Run("<w:br w:type=\"column\"/>"))), "1. 2. 3. 4."),
            ("bookmark", Around(Mark("<w:bookmarkStart w:id=\"1\" w:name=\"here\"/><w:bookmarkEnd w:id=\"1\"/>")), "1. - 2. 3."),
            ("picture-inline", Around(Mark(Run("<w:drawing/>"))), "1. 2. 3. 4."),
            ("field-empty", Around(Mark(Field("QUOTE \"\"", ""))), "1. 2. 3. 4."),
            ("field-shown", Around(Mark(Field("PAGE", Run("<w:t>1</w:t>")))), "1. 2. 3. 4."),
            ("field-hidden-entry", Around(Mark(Run("<w:fldChar w:fldCharType=\"begin\"/>") + Run("<w:instrText>XE \"entry\"</w:instrText>") + Run("<w:fldChar w:fldCharType=\"end\"/>"))), "1. 2. 3. 4."),
            ("soft-hyphen", Around(Mark(Run("<w:softHyphen/>"))), "1. 2. 3. 4."),
            ("hidden-text", Around(Mark(Run("<w:t>two</w:t>", "<w:vanish/>"))), "1. 2. 3. 4."),
            ("inserted-text", Around(Mark($"<w:ins {By}>{Run("<w:t>two</w:t>")}</w:ins>")), "1. 2. 3. 4."),
            ("deleted-text", Around(Mark($"<w:del {By}>{Run("<w:delText>two</w:delText>")}</w:del>")), "1. 2. 3. 4."),
            ("inserted-mark", Around(Mark(markProperties: $"<w:ins {By}/>")), "1. - 2. 3."),
        ];
        var wrong = new List<string>();
        foreach ((string name, string body, string word) in cases)
        {
            string path = DocxFormatEditTest.WritePackage($"section-mark-{name}.docx", Styles, body, List);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            document.ScanAhead(int.MaxValue);
            string labels = Labels(document);
            // the label itself may not be drawn at a paragraph that shows nothing (hidden or deleted text): what counts is the items after
            bool same = labels == word || name is "hidden-text" or "deleted-text" && labels.Split(' ').Skip(2).SequenceEqual(word.Split(' ').Skip(2));
            if (!same) wrong.Add($"{name}: '{labels}', Word '{word}'");
            // the scanner reads a byte at a time as it does whole chunks
            byte[] xml = Encoding.UTF8.GetBytes($"<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
            if (CountedByChunks(document, xml, 1) != CountedByChunks(document, xml, xml.Length)) wrong.Add($"{name}: read a byte at a time it counts otherwise");
        }
        TestReport.Check(wrong.Count == 0, $"{cases.Length} bodies numbered as Word numbers them{string.Concat(wrong.Select(one => "\n      " + one))}");
    }

    /// <summary>Three of the probe's cases as Word saved them to .doc and .rtf (test-data/word-section-mark): each format counts by a way of its own.</summary>
    private static void RunWordSavedDocAndRtf()
    {
        string folder = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "word-section-mark");
        foreach ((string name, string word) in new[] { ("empty-mode-15", "1. - 2. 3."), ("after-table", "1. - - 2. 3."), ("text", "1. 2. 3. 4.") })
        {
            using (var doc = DocBinary.DocBinaryWindowedDocument.Open(Path.Combine(folder, name + ".doc"), InMemory)) Shows(doc, ".doc");
            using (var rtf = Rtf.RtfWindowedDocument.Open(Path.Combine(folder, name + ".rtf"), InMemory)) Shows(rtf, ".rtf");
            void Shows(IWordWindowedDocument document, string format)
            {
                document.ScanAhead(int.MaxValue);
                string labels = Labels(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html));
                TestReport.Check(labels == word, $"{name}{format}: {labels} (Word {word})");
            }
        }
    }

    /// <summary>
    /// An index stored with the version before (its labels counted the empty paragraph) is not read: it is built again and stored with
    /// this version. The same file with this version's number is read (so it is the number that decides).
    /// </summary>
    private static void RunStoredIndexOfBefore()
    {
        string cases = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "word-section-mark");
        string docx = DocxFormatEditTest.WritePackage("section-mark-stored.docx", Styles, Around(Mark()), List);
        string folder = Path.Combine(Path.GetDirectoryName(docx)!, "section-mark-indexes");
        if (Directory.Exists(folder)) Directory.Delete(folder, true);
        foreach ((string path, int version) in new[] { (docx, DocxRandomAccessIndex.FormatVersion),
                     (Path.Combine(cases, "empty-mode-15.doc"), DocBinary.DocBinaryBlockIndex.FormatVersion), (Path.Combine(cases, "empty-mode-15.rtf"), Rtf.RtfRandomAccessIndex.FormatVersion) })
        {
            var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = folder };
            string index = policy.IndexPathFor(path), format = Path.GetExtension(path);
            (bool wasStored, string first) = Opened();
            byte[] stored = File.ReadAllBytes(index);
            int at = 1 + stored[0];                                              // the magic (a length byte and its letters), then the version
            bool isVersion = BitConverter.ToInt32(stored, at) == version;
            (bool isRead, _) = Opened();
            BitConverter.GetBytes(version - 1).CopyTo(stored, at);
            File.WriteAllBytes(index, stored);
            (bool isOldRead, string labels) = Opened();
            bool isNew = BitConverter.ToInt32(File.ReadAllBytes(index), at) == version;
            TestReport.Check(!wasStored && isVersion && isRead && !isOldRead && isNew && labels == first && labels.StartsWith("1. - 2. 3."),
                             $"{format}: an index stored as version {version - 1} is built anew: {labels} (this version read {isRead}, the old one read {isOldRead}, stored anew {isNew})");

            (bool HasStored, string Labels) Opened()
            {
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
                document.ScanAhead(int.MaxValue);
                WordIndexDecision decision = document switch
                {
                    DocxWindowedDocument word => word.Decision,
                    DocBinary.DocBinaryWindowedDocument doc => doc.Decision,
                    _ => ((Rtf.RtfWindowedDocument)document).Decision,
                };
                return (decision.HasCachedIndex, Labels(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html)));
            }
        }
    }

    /// <summary>
    /// The search without an index reads numbers by a scan of its own: over Word's files, and over a reference to the number of the item
    /// after the break (REF \r with no stored result: worked out from the list), it finds what the opened document shows.
    /// </summary>
    private static void RunSearch()
    {
        string folder = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "word-section-mark");
        string three = Item("three").Replace("<w:r>", "<w:bookmarkStart w:id=\"1\" w:name=\"here\"/><w:r>").Replace("</w:p>", "<w:bookmarkEnd w:id=\"1\"/></w:p>");
        string Referring(string mark) => Item("one") + mark + three + "<w:p>" + Run("<w:t xml:space=\"preserve\">see </w:t>") + Field("REF here \\r", "") + "</w:p>";
        string empty = DocxFormatEditTest.WritePackage("section-mark-search-empty.docx", Styles, Referring(Mark()), List);
        string full = DocxFormatEditTest.WritePackage("section-mark-search-full.docx", Styles, Referring(Mark(Run("<w:t>two</w:t>"))), List);
        List<string> files = QuickSearchTest.FilesOf([folder, empty, full]);
        TestReport.Check(files.Count >= 11, $"{files.Count} files to search");
        QuickSearchTest.Compare(files, ["three", "four", "2", "3", "see 2", "see 3", "o"]);
        int Hits(string path, string query) => WordDocumentQuickSearch.Find(path, query, new WordDocumentSearchOptions(MatchCase: false), default, InMemory).Item1.Count;
        TestReport.Check(Hits(empty, "see 2") == 1 && Hits(empty, "see 3") == 0 && Hits(full, "see 3") == 1 && Hits(full, "see 2") == 0,
                         $"a reference to the item after the break is searched as 2 when the paragraph is empty ({Hits(empty, "see 2")}, {Hits(empty, "see 3")}), 3 when it holds text ({Hits(full, "see 3")}, {Hits(full, "see 2")})");
    }

    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    private static string CountedByChunks(DocxWindowedDocument document, byte[] xml, int chunk)
    {
        var scanner = new DocxBodyBlockScanner(document.ListLabellerForTest());
        for (int at = 0; at < xml.Length; at += chunk) scanner.Feed(xml.AsSpan(at, Math.Min(chunk, xml.Length - at)).ToArray(), Math.Min(chunk, xml.Length - at));
        scanner.Finish();
        return string.Join(" ", scanner.BlockListLabelIds.Select(id => id >= 0 ? scanner.ListLabels[id].Text : "-"));
    }

    private static void RunEditChecks()
    {
        foreach (string numbering in new[] { Numbering, "<w:pStyle w:val=\"Counted\"/>" })
        {
            // no list item: it makes the body big enough for an edit to be worth taking locally (IsWorthLocal)
            string filler = $"<w:p><w:r><w:t>{new string('x', 20_000)}</w:t></w:r></w:p>";
            string how = numbering == Numbering ? "numbered itself" : "numbered by its style";
            string path = DocxFormatEditTest.WritePackage("section-mark-edits.docx", Styles, Around(Mark(numbering: numbering)) + filler, List);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            document.ScanAhead(int.MaxValue);
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            void Shows(string what, string labels, bool mayRescan = false)
            {
                int scanned = DocxWindowedDocument.WholeRescansForTest - rescans;
                bool fresh = document.LiveIndexMatchesFreshScan(out string problem);
                string shown = Labels(document);
                labels += " -";
                TestReport.Check(shown == labels && fresh, $"{how}, {what}: {shown} (expected {labels}) {problem}");
                if (!mayRescan) TestReport.Check(scanned == 0, $"{how}, {what}: the body is not scanned again ({scanned})");
                rescans = DocxWindowedDocument.WholeRescansForTest;
            }
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "o"));      // the first edit may make the records
            Shows("a letter in the item before", "1. - 2. 3.", mayRescan: true);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "a"));
            Shows("its first letter typed", "1. 2. 3. 4.");
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 1, ""));
            Shows("its last letter deleted", "1. - 2. 3.");
            document.Undo();
            Shows("undone", "1. 2. 3. 4.");
            document.Undo();
            Shows("undone to the empty paragraph", "1. - 2. 3.");
            document.Redo();
            Shows("redone", "1. 2. 3. 4.");
            document.Undo();
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "b"));
            document.ApplyParagraphEdit(0, new DocxParagraphSplit(0, 3));
            Shows("Enter in the item before", "1. 2. - 3. 4.");
            document.SpliceBlocksForTest(2, 2, "");
            Shows("the break deleted", "1. 2. 3. 4.", mayRescan: true);       // a section end come or gone scans the body again
            document.SpliceBlocksForTest(2, 2, Mark(numbering: numbering) + document.BlockXmlForTest(2));
            Shows("a break put in at an item's start", "1. 2. - 3. 4.", mayRescan: true);
            document.SpliceBlocksForTest(2, 2, document.BlockXmlForTest(2).Replace(Section, ""));
            Shows("its section end taken out, the empty item left", "1. 2. 3. 4. 5.", mayRescan: true);
        }
    }

    /// <summary>A list over several anchor spans with a section end every 40 items: the states the anchors keep must follow.</summary>
    private static void RunRandomEdits()
    {
        const int items = 6000, edits = 150;
        var body = new StringBuilder();
        for (int i = 0; i < items; i++) body.Append(i % 40 == 20 ? Mark() : i % 40 == 30 ? Mark(Run("<w:t>the end</w:t>")) : Item($"item {i} with some ordinary words to fill the line", i % 7 == 3 ? 1 : 0));
        string path = DocxFormatEditTest.WritePackage("section-mark-random.docx", Styles, body.ToString(), List);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        // Replace All that takes the only text out of every paragraph that ends a section: texts alone changed, the numbers after them too
        string?[] texts = document.FindTexts(0, int.MaxValue).Texts;
        DocxTextChange[] gone = Enumerable.Range(0, texts.Length).Where(i => texts[i] == "the end").Select(i => new DocxTextChange(i, 0, i, 7, "")).ToArray();
        string before = LastLabel();
        document.ApplyParagraphEdit(gone[0].Block, new DocxParagraphReplaceEach(gone[^1].Block, gone));
        bool replaced = document.LiveIndexMatchesFreshScan(out string replaceProblem);
        string after = LastLabel();
        document.Undo();
        bool undone = document.LiveIndexMatchesFreshScan(out string undoProblem);
        TestReport.Check(gone.Length == items / 40 && replaced && undone && after != before && LastLabel() == before,
                         $"Replace All empties {gone.Length} paragraphs that end a section: the last item {before} is {after}, undone {LastLabel()} {replaceProblem} {undoProblem}");
        string LastLabel() => Labels(document.RenderBlocks(items - 1, 1).Select(block => block.Html));
        var random = new Random(20261224);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "a"));
        int anchors = document.CurrentIndex.AnchorCount, typed = 0, emptied = 0, inserted = 0, deleted = 0;
        string wrong = "";
        for (int edit = 0; edit < edits && wrong.Length == 0; edit++)
        {
            int block = 1 + random.Next(document.BlockCount - 3);
            while (random.Next(4) != 0 && block < document.BlockCount - 2 && !document.BlockXmlForTest(block).Contains("<w:sectPr")) block++;
            string xml = document.BlockXmlForTest(block);
            bool endsSection = xml.Contains("<w:sectPr"), isEmpty = document.ParagraphText(block) is null or "";
            string what;
            if (endsSection && isEmpty && random.Next(2) == 0) { what = "typed"; typed++; document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "x")); }
            else if (endsSection && !isEmpty) { what = "emptied"; emptied++; document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, document.ParagraphText(block)!.Length, "")); }
            else if (endsSection) { what = "break deleted"; deleted++; document.SpliceBlocksForTest(block, block, ""); }
            else if (random.Next(5) == 0) { what = "undone"; document.Undo(); }
            else { what = "break put in"; inserted++; document.SpliceBlocksForTest(block, block, Mark() + xml); }
            if (!document.LiveIndexMatchesFreshScan(out string problem)) wrong = $"edit {edit} ({what} at {block}): {problem}";
        }
        TestReport.Check(wrong.Length == 0 && anchors >= 3 && typed > 0 && emptied > 0 && inserted > 0 && deleted > 0,
                         $"{edits} edits at section ends of one list over {anchors} spans, each as a fresh scan: {typed} typed in, {emptied} emptied, {inserted} put in, {deleted} deleted {wrong}");
    }
}
