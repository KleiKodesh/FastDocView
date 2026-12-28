using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A list paragraph that ends a section: counted and labelled only when something is in it. The labels are Word's
/// (scripts/word-section-mark-probe.ps1, runs named in NOTES.md, the case of the same name; every case there is this body: "one", the
/// paragraph, "three", "four"). Then edits before and in such a paragraph, a break put in and taken out, each against a fresh scan.
/// </summary>
public static class DocxSectionMarkNumberTest
{
    private const string Numbering = "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>";
    private const string Section = "<w:sectPr><w:type w:val=\"continuous\"/><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr>";
    private const string By = "w:id=\"9\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"";
    private const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
        + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Counted\"><w:name w:val=\"Counted\"/><w:pPr>" + Numbering + "</w:pPr></w:style>"
        + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Unlisted\"><w:name w:val=\"Unlisted\"/></w:style>";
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
        RunScannerCases();
        RunEditChecks();
        RunRandomEdits();
        RunToldRenumbering();
        RunEnterJoinAndPaste();
        RunManySectionEndsOutsideLists();
        RunManySectionEndItems();
        RunSectionEndHeadings();
        RunRangeAndStyle();
        RunBigDelete();
        RunBlockOverlays();
        RunFirstLetterCost();
    }

    private const string MathNames = "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"";
    private const string Frame = "<w:framePr w:w=\"2000\" w:h=\"600\" w:hRule=\"exact\" w:hSpace=\"180\" w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"page\" w:x=\"8000\" w:y=\"1\"/>";
    private static string Item(string text, int level = 0) => $"<w:p><w:pPr>{Leveled(level)}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
    private static string Mark(string content = "", string? numbering = null, string markProperties = "") =>
        $"<w:p><w:pPr>{numbering ?? Numbering}{(markProperties.Length > 0 ? $"<w:rPr>{markProperties}</w:rPr>" : "")}{Section}</w:pPr>{content}</w:p>";
    private static string Leveled(int level) => Numbering.Replace("ilvl w:val=\"0\"", $"ilvl w:val=\"{level}\"");
    private static string Around(string middle) => Item("one") + middle + Item("three") + Item("four");
    private static string Run(string content, string properties = "") => $"<w:r>{(properties.Length > 0 ? $"<w:rPr>{properties}</w:rPr>" : "")}{content}</w:r>";
    private static string Link(string content) => $"<w:hyperlink w:anchor=\"here\">{content}</w:hyperlink>";
    private static string Field(string code, string result) => Run("<w:fldChar w:fldCharType=\"begin\"/>") + Run($"<w:instrText>{code}</w:instrText>") + Run("<w:fldChar w:fldCharType=\"separate\"/>")
                                                             + result + Run("<w:fldChar w:fldCharType=\"end\"/>");

    /// <summary>The label drawn at every block ("-": none), the body's own last w:sectPr left out.</summary>
    private static string Labels(DocxWindowedDocument document) => Labels(document.RenderBlocks(0, document.BlockCount - 1).Select(block => block.Html));

    /// <summary>The first block after the changed ones whose list number is told to be another; null: none.</summary>
    private static int? From(DocxBlocksChange? change) => change?.Renumbered is [var one, ..] ? one.First : null;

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
            // a framed paragraph before it: LibreOffice counts it, Word does not (run 51682135614)
            ("after-framed", $"<w:p><w:pPr>{Frame}{Numbering}</w:pPr>{Run("<w:t>one</w:t>")}</w:p>" + Mark() + Item("three") + Item("four"), "1. - 2. 3."),
            ("after-framed-no-list", Item("one") + $"<w:p><w:pPr>{Frame}</w:pPr>{Run("<w:t>framed</w:t>")}</w:p>" + Mark() + Item("three") + Item("four"), "1. - - 2. 3."),
            ("before-table", Item("one") + Mark() + Table + Item("four"), "1. - - 2."),
            ("text", Around(Mark(Run("<w:t>two</w:t>"))), "1. 2. 3. 4."),
            ("empty-run", Around(Mark("<w:r/>")), "1. - 2. 3."),
            ("empty-text", Around(Mark(Run("<w:t></w:t>", "<w:b/>"))), "1. - 2. 3."),
            ("space", Around(Mark(Run("<w:t xml:space=\"preserve\"> </w:t>"))), "1. 2. 3. 4."),
            ("space-not-preserved", Around(Mark(Run("<w:t> </w:t>"))), "1. - 2. 3."),
            ("text-spaces-not-preserved", Around(Mark(Run("<w:t> two </w:t>") + Run("<w:t>x</w:t>"))), "1. 2. 3. 4."),
            ("tab", Around(Mark(Run("<w:tab/>"))), "1. 2. 3. 4."),
            ("line-break", Around(Mark(Run("<w:br/>"))), "1. 2. 3. 4."),
            ("page-break", Around(Mark(Run("<w:br w:type=\"page\"/>"))), "1. 2. 3. 4."),
            ("column-break", Around(Mark(Run("<w:br w:type=\"column\"/>"))), "1. 2. 3. 4."),
            ("bookmark", Around(Mark("<w:bookmarkStart w:id=\"1\" w:name=\"here\"/><w:bookmarkEnd w:id=\"1\"/>")), "1. - 2. 3."),
            ("picture-inline", Around(Mark(Run("<w:drawing/>"))), "1. 2. 3. 4."),
            ("picture-anchored", Around(Mark(Run("<w:drawing><wp:anchor xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"/></w:drawing>"))), "1. 2. 3. 4."),
            ("field-empty", Around(Mark(Field("QUOTE \"\"", ""))), "1. 2. 3. 4."),
            ("field-shown", Around(Mark(Field("PAGE", Run("<w:t>1</w:t>")))), "1. 2. 3. 4."),
            ("field-hidden-entry", Around(Mark(Run("<w:fldChar w:fldCharType=\"begin\"/>") + Run("<w:instrText>XE \"entry\"</w:instrText>") + Run("<w:fldChar w:fldCharType=\"end\"/>"))), "1. 2. 3. 4."),
            ("soft-hyphen", Around(Mark(Run("<w:softHyphen/>"))), "1. 2. 3. 4."),
            ("hidden-text", Around(Mark(Run("<w:t>two</w:t>", "<w:vanish/>"))), "1. 2. 3. 4."),
            ("inserted-text", Around(Mark($"<w:ins {By}>{Run("<w:t>two</w:t>")}</w:ins>")), "1. 2. 3. 4."),
            ("deleted-text", Around(Mark($"<w:del {By}>{Run("<w:delText>two</w:delText>")}</w:del>")), "1. 2. 3. 4."),
            ("inserted-mark", Around(Mark(markProperties: $"<w:ins {By}/>")), "1. - 2. 3."),
            ("deleted-mark", Around(Mark(markProperties: $"<w:del {By}/>")), "1. - 2. 3."),
            ("hidden-mark", Around(Mark(markProperties: "<w:vanish/>")), "1. - 2. 3."),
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
        string folder = Path.Combine(TestReport.DataDirectory, "word-section-mark");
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
        string cases = Path.Combine(TestReport.DataDirectory, "word-section-mark");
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
        string folder = Path.Combine(TestReport.DataDirectory, "word-section-mark");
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
        return string.Join(" ", scanner.BlockListStarts.Select((id, block) => id < scanner.ListItemsEnd(block) ? scanner.ListLabels[id].Text : "-"));
    }

    /// <summary>
    /// What counts as something in the paragraph is what stands in a run that is open: the same after a run that closed or was empty
    /// from the start. Not Word's cases: how the bytes are read (the last case is the probe's, not run in Word yet).
    /// </summary>
    private static void RunScannerCases()
    {
        const string bookmark = "<w:bookmarkStart w:id=\"1\" w:name=\"x\"/><w:bookmarkEnd w:id=\"1\"/>";
        (string Content, bool Counts)[] cases =
        [
            // Word counts a link, a simple field and a content control whatever is in them, a tag, custom XML and a tracked change by what is (run 51682902882)
            ("<w:hyperlink w:anchor=\"x\"/>", true), ("<w:hyperlink r:id=\"rId5\"></w:hyperlink>", true), ("<w:hyperlink><w:r/></w:hyperlink>", true),
            ("<w:hyperlink w:anchor=\"x\">" + bookmark + "</w:hyperlink>", true), ("<w:r/><w:hyperlink w:anchor=\"x\">" + bookmark + "</w:hyperlink>", true),
            ("<w:smartTag><w:hyperlink/></w:smartTag>", true),
            ("<w:fldSimple w:instr=\"\"/>", true), ("<w:fldSimple w:instr=\" QUOTE \"><w:r/></w:fldSimple>", true),
            ("<w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>", true), ("<w:sdt><w:sdtContent>" + bookmark + "</w:sdtContent></w:sdt>", true),
            .. new[] { ("smartTag", ""), ("customXml", ""), ("ins", By), ("moveTo", By) }.SelectMany(tag => new[] { "", "<w:r/>", bookmark }.SelectMany(held =>
                new[] { "", "<w:r/>", "<w:r></w:r>" }.Select(run => ($"{run}<w:{tag.Item1} {tag.Item2}>{held}</w:{tag.Item1}>", false)))),
            ("<w:smartTag>" + Run("<w:t>two</w:t>") + "</w:smartTag>", true),
            // an equation by what is in it, a comment by its mark (run 51683550771)
            ($"<m:oMath {MathNames}/>", false), ($"<m:oMathPara {MathNames}><m:oMathParaPr><m:jc m:val=\"left\"/></m:oMathParaPr><m:oMath></m:oMath></m:oMathPara>", false),
            ($"<m:oMath {MathNames}><m:r><m:t>x</m:t></m:r></m:oMath>", true), ($"<m:oMathPara {MathNames}><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>", true),
            ("<w:commentRangeStart w:id=\"0\"/><w:commentRangeEnd w:id=\"0\"/>", false), (Run("<w:commentReference w:id=\"0\"/>"), true),
            (Run("<w:footnoteReference w:id=\"1\"/>"), true), (Run("<w:sym w:font=\"Symbol\" w:char=\"F0B7\"/>"), true),
            ("<w:r/>" + bookmark, false),
            (Run("", "<w:b/>") + "<w:ins " + By + "><w:bookmarkStart w:id=\"1\" w:name=\"x\"/></w:ins>", false),
            ("<w:r/><w:smartTag><w:smartTagPr/></w:smartTag>", false),
            ("<w:r/><w:hyperlink w:anchor=\"x\">" + Run("<w:t>two</w:t>") + "</w:hyperlink>", true),
            ("<w:r/><w:hyperlink w:anchor=\"x\">" + Run("<w:tab/>") + "</w:hyperlink>", true),
            ("<w:r></w:r>" + Run("<w:tab/>"), true),
            (Run("<w:lastRenderedPageBreak/>") + bookmark, false),
            (Run("<w:t> </w:t>"), false),
            ("<w:r xml:space=\"preserve\"><w:t> </w:t></w:r>", false),
            ($"<w:del {By}>" + Run("<w:delText> </w:delText>") + "</w:del>", false),
            ($"<w:del {By}>" + Run("<w:delText></w:delText>") + Run("<w:delText/>") + "</w:del>", false),
            ($"<w:del {By}>" + Run("<w:delText xml:space=\"preserve\"> </w:delText>") + "</w:del>", true),
            ($"<w:del {By}>" + Run("<w:delText xml:space=\"preserve\"/>\n") + "</w:del>", false),       // the line end is the file's, not the text's
            ($"<w:del {By}>" + Run("<w:delText>two</w:delText>") + "</w:del>", true),
            (Run("<w:t>\u00A0</w:t>"), true), (Run("<w:t>\u3000</w:t>"), true), (Run("<w:t>\u2003</w:t>"), true),
            (Run("<w:t>\t\r\n </w:t>") + Run("<w:t xml:space=\"default\"> </w:t>"), false),
            (Run("<w:t>&#32;&#x9;&#xA;&#13;</w:t>"), false),
            (Run("<w:t> a </w:t>"), true),
            (Run("<w:t> </w:t>") + Run("<w:t xml:space=\"preserve\"> </w:t>"), true),
            (Run("<w:t xml:space='preserve'> </w:t>"), true),
            (Run("<w:t>&amp;</w:t>"), true),
            (Run("<w:t>&#x20AC;</w:t>"), true),
            (Run("<w:t>&#97;</w:t>"), true),
        ];
        var wrong = new List<string>();
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("section-mark-scanner.docx", Styles, Around(Mark()), List), InMemory);
        foreach ((string content, bool counts) in cases)
        {
            byte[] xml = Encoding.UTF8.GetBytes($"<w:document {W}><w:body>{Around(Mark(content))}<w:sectPr/></w:body></w:document>");
            string expected = (counts ? "1. 2. 3. 4." : "1. - 2. 3.") + " -";      // and the body's own w:sectPr
            foreach (int chunk in new[] { 1, 7, xml.Length })
                if (CountedByChunks(document, xml, chunk) is var counted && counted != expected) wrong.Add($"{content}: {counted}, not {expected} (read by {chunk})");
        }
        TestReport.Check(wrong.Count == 0, $"{cases.Length} contents of runs and links read as something or nothing{string.Concat(wrong.Select(one => "\n      " + one))}");
    }

    /// <summary>Text that makes the body big enough for an edit to be worth taking locally (IsWorthLocal); no list item.</summary>
    private static readonly string Filler = $"<w:p><w:r><w:t>{new string('x', 20_000)}</w:t></w:r></w:p>";

    /// <summary>
    /// Many paragraphs that each end a section and leave their list by one replace, over most of the body, and come back by its undo: told from
    /// the first of them, the body never scanned, the numbers as a fresh scan's.
    /// </summary>
    private static void RunManySectionEndItems()
    {
        var body = new StringBuilder();
        for (int i = 0; i < 400; i++) body.Append(i % 10 == 7 ? Mark(Run("<w:t>gone</w:t>")) : Item(i % 50 == 3 ? "gone and more" : $"item {i} {new string('x', 1500)}"));
        (string What, DocxParagraphEdit Edit, int Left)[] edits =
        [
            ("Replace All", new DocxParagraphReplacePlain(0, 399, int.MaxValue, new DocxPlainFind("gone", true, false), new DocxReplaceText("", false, false)), 40),
            ("edit at places", new DocxParagraphReplaceEach(397, [new DocxTextChange(7, 0, 7, 4, ""), new DocxTextChange(397, 0, 397, 4, "")]), 2),
            ("replace of a query's matches", new DocxParagraphReplaceFound(399, new DocxParagraphSearch("gone"), ""), 40),
            ("replace at places of a query's matches", new DocxParagraphReplaceSpans(399, [new DocxReplacedPlaces(7, [0, 4]), new DocxReplacedPlaces(397, [0, 4])], ""), 2),
        ];
        foreach ((string what, DocxParagraphEdit edit, int left) in edits)
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("section-mark-many-items.docx", Styles, body.ToString(), List), InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "o"));
            string before = Labels(document);
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, edit);
            bool isFresh = document.LiveIndexMatchesFreshScan(out string problem);
            string after = Labels(document);
            document.Undo(out DocxUndoneChange? undone);
            bool isFreshAgain = document.LiveIndexMatchesFreshScan(out string problemAgain);
            string back = Labels(document);
            document.Redo(out DocxUndoneChange? redone);
            bool isFreshRedone = document.LiveIndexMatchesFreshScan(out string problemRedone);
            int counted = after.Split(' ').Count(label => label == "-"), scans = DocxWindowedDocument.WholeRescansForTest - rescans;
            TestReport.Check(outcome.Told is [var told] && From(told) == 8 && From(undone?.Blocks[0]) == 8 && From(redone?.Blocks[0]) == 8 && counted == left && back == before && Labels(document) == after
                             && isFresh && isFreshAgain && isFreshRedone && scans == 0,
                             $"{counted} section ends left their list by one {what}, undone, redone: told {string.Join(" ", outcome.Told)}, {undone?.Blocks[0]}, {redone?.Blocks[0]}; {scans} scans of the body {problem}{problemAgain}{problemRedone}");
        }
    }

    /// <summary>Two headings that each end a section lose their text by one edit, and get it back: more than texts change (the contents list), still no scan of the body.</summary>
    private static void RunSectionEndHeadings()
    {
        const string heading = "<w:pStyle w:val=\"Head\"/>";
        string styles = Styles + "<w:style w:type=\"paragraph\" w:styleId=\"Head\"><w:name w:val=\"heading 1\"/><w:pPr>" + Numbering + "<w:outlineLvl w:val=\"0\"/></w:pPr></w:style>";
        string body = Item("one") + Mark(Run("<w:t>two</w:t>"), heading) + Item("three") + Mark(Run("<w:t>two</w:t>"), heading) + Item("five") + Filler;
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("section-mark-headings.docx", styles, body, List), InMemory);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(0, 0, "o"));
        string before = Labels(document);
        int rescans = DocxWindowedDocument.WholeRescansForTest, headings = document.Headings.Count;
        DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 4, int.MaxValue, new DocxPlainFind("two", true, false), new DocxReplaceText("", false, false)));
        bool isFresh = document.LiveIndexMatchesFreshScan(out string problem);
        string after = Labels(document);
        int count = document.BlockCount;
        document.Undo();
        bool isFreshAgain = document.LiveIndexMatchesFreshScan(out string problemAgain);
        int scans = DocxWindowedDocument.WholeRescansForTest - rescans;
        TestReport.Check(headings == 2 && outcome.Told is [{ First: <= 1, NewLast: >= 3, ChangedBlocks: null, Renumbered: [var moved] } told] && moved.First == told.NewLast + 1 && moved.End == count && Labels(document) == before && before.StartsWith("1. 2. 3. 4. 5.", StringComparison.Ordinal) && after.StartsWith("1. - 2. - 3.", StringComparison.Ordinal)
                         && isFresh && isFreshAgain && scans == 0,
                         $"two headings that end sections emptied by one edit and undone: {before} -> {after}, told {string.Join(" ", outcome.Told)}, {scans} scans of the body, {headings} headings {problem}{problemAgain}");
    }

    /// <summary>A range that gives a paragraph another list place, and a numbered style: told, as their undo tells it.</summary>
    private static void RunRangeAndStyle()
    {
        string levels = Item("one") + Item("two") + Item("sub", 1) + Item("three") + Item("four") + Filler, plain = Item("one") + "<w:p><w:r><w:t>two</w:t></w:r></w:p>" + Item("three") + Item("four") + Filler;
        Check("two paragraphs replaced by two lines", levels, 1, new DocxParagraphReplaceRange(1, 2, 1, ["q", "z"]), 3);
        Check("two paragraphs of one level replaced by two lines", Around(Item("two")) + Filler, 1, new DocxParagraphReplaceRange(1, 2, 1, ["q", "z"]), null);
        Check("a numbered style given", plain, 1, new DocxParagraphSetStyle(1, "Counted"), 2);
        Check("a numbered style given to the last block", Filler + Item("one") + "<w:p><w:r><w:t>two</w:t></w:r></w:p>", 2, new DocxParagraphSetStyle(2, "Counted"), 3);
        string styled = Item("one") + "<w:p><w:pPr><w:pStyle w:val=\"Counted\"/></w:pPr><w:r><w:t>two</w:t></w:r></w:p>" + Item("three") + Item("four") + Filler;
        // LibreOffice (textsh1.cxx FN_FORMAT_RESET, docfmt.cxx SwDoc::ResetAttrs, lcl_RstAttr) takes the paragraph's attributes and never its style: the number stays
        var clearAll = new DocxParagraphFormatRange(0, 1, 3, new DocxRunFormat(Clear: true), ResetParagraphs: true);
        Check("all formatting cleared of a centred paragraph numbered by its style", styled.Replace("<w:pStyle w:val=\"Counted\"/>", "<w:pStyle w:val=\"Counted\"/><w:jc w:val=\"center\"/>"), 1, clearAll, null);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("section-mark-range-style.docx", Styles, styled, List), InMemory))
        {
            document.ScanAhead(int.MaxValue);
            string before = document.BlockXml(1), labels = Labels(document);
            DocxEditOutcome outcome = document.ApplyParagraphEdit(1, clearAll);
            TestReport.Check(!outcome.Changed && outcome.Told is null or [] && !document.CanUndo && document.BlockXml(1) == before && Labels(document) == labels && labels.StartsWith("1. 2. 3. 4.", StringComparison.Ordinal),
                             $"all formatting cleared of a paragraph that has only its numbered style: nothing changed ({labels}), no undo step");
        }
        Check("all formatting cleared of a paragraph in no list", plain, 1, new DocxParagraphFormatRange(0, 1, 3, new DocxRunFormat(Clear: true, Bold: true), ResetParagraphs: true), null);
        Check("a numbered paragraph made bold", styled, 1, new DocxParagraphFormatRange(0, 1, 3, new DocxRunFormat(Bold: true)), null);
        Check("items of two levels sorted", Item("one") + Item("zeta") + Item("alpha", 1) + Item("sub", 1) + Item("four") + Filler, 1, new DocxParagraphSort(2), 3);
        Check("items of one level sorted", Around(Item("zeta") + Item("alpha")) + Filler, 1, new DocxParagraphSort(2), null);
        Check("a style without numbering given", plain, 1, new DocxParagraphSetStyle(1, "Unlisted"), null);

        static void Check(string what, string body, int block, DocxParagraphEdit edit, int? from)
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("section-mark-range-style.docx", Styles, body, List), InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "o"));
            string before = Labels(document);
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            DocxEditOutcome outcome = document.ApplyParagraphEdit(block, edit);
            string after = Labels(document);
            document.Undo(out DocxUndoneChange? undone);
            // both draw the range again with the blocks beside it when paragraph properties changed, and tell from after that (nothing after it: nothing)
            DocxBlocksChange? told = outcome.Told is [var one] ? one : null, back = undone?.Blocks[0];
            int count = document.BlockCount;
            bool IsRight(DocxBlocksChange? change) => change is { } made && From(made) == (from is null || made.NewLast + 1 >= count ? null : made.NewLast + 1) && !(made.NewLast + 1 < from);
            int scans = DocxWindowedDocument.WholeRescansForTest - rescans;
            TestReport.Check(IsRight(told) && IsRight(back) && Labels(document) == before && scans == 0, $"{what}: {before} -> {after}, told {told} (undo {back}), {scans} scans of the body");
        }
    }

    /// <summary>
    /// A delete of many list items beside an empty one that ends a section, before and after its first letter: no scan, the index's records put back by the undo, the numbers a
    /// fresh scan's. One over the section's end is refused; blocks that hold it taken out below that, and put back by the undo, leave the numbers a fresh scan's too.
    /// </summary>
    private static void RunBigDelete()
    {
        const int End = 201;
        var body = new StringBuilder();
        for (int i = 0; i < 420; i++) body.Append(i == End ? Mark() : Item($"item {i} {new string('x', 1500)}"));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("section-mark-big-delete.docx", Styles, body.ToString(), List), InMemory);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "o"));
        string before = Labels(document), problems = "";
        int rescans = DocxWindowedDocument.WholeRescansForTest, back = DocxWindowedDocument.BlocksPutBackForTest;
        void Fresh(string what) { if (!document.LiveIndexMatchesFreshScan(out string problem)) problems += $" {what}: {problem}"; }

        DocxUndoneChange? cutUndone = null;
        document.ApplyParagraphEdit(End, new DocxParagraphReplaceText(0, 0, "a"));
        string lettered = Labels(document);
        document.ApplyParagraphEdit(10, new DocxParagraphReplaceRange(0, End - 1, 0, [""]));
        Fresh("deleted");
        string deleted = Labels(document);
        document.Undo(out cutUndone);
        Fresh("undone");
        bool isBack = Labels(document) == lettered;
        document.Undo();
        Fresh("the letter undone");
        isBack &= Labels(document) == before;
        document.Redo();
        document.Redo();
        Fresh("both redone");
        isBack &= Labels(document) == deleted;
        document.Undo();
        document.Undo();
        Fresh("both undone");
        isBack &= Labels(document) == before;
        int scans = DocxWindowedDocument.WholeRescansForTest - rescans, put = DocxWindowedDocument.BlocksPutBackForTest - back;
        DocxBlocksChange? told = cutUndone?.Blocks[0];
        TestReport.Check(problems.Length == 0 && isBack && lettered != before && scans == 0 && put == 2 && told is { IsWhole: false } && From(told) == told?.NewLast + 1,
                         $"191 items deleted before a section's end, its first letter before them, undone and redone: {scans} scans of the body, records put back {put} times, told {told}{problems}");

        DocxEditOutcome bold = document.ApplyParagraphEdit(10, new DocxParagraphFormatRange(0, 150, 3, new DocxRunFormat(Bold: true)));
        document.Undo(out DocxUndoneChange? boldUndone);
        Fresh("a format undone");
        TestReport.Check(problems.Length == 0 && bold is { Changed: true, Told: [{ Renumbered: null }] } && boldUndone?.Blocks is [{ Renumbered: null }] && Labels(document) == before,
                         $"141 items made bold: no numbers move, by the edit ({string.Join(" ", bold.Told)}) nor by its undo ({boldUndone?.Blocks[0]}){problems}");

        int refused = 0;
        try { document.CheckDelete(10, 0, End + 4, 0); } catch (DocxEditRefusedException) { refused++; }
        try { document.ApplyParagraphEdit(10, new DocxParagraphReplaceRange(0, End + 4, 0, [""])); } catch (DocxEditRefusedException) { refused++; }
        Fresh("refused");
        TestReport.Check(refused == 2 && Labels(document) == before && problems.Length == 0, $"a delete over the section's end is refused, asked first and made ({refused} of 2), nothing changed{problems}");

        document.SpliceBlocksForTest(10, End + 4, Item("left"));
        Fresh("the section's end taken out");
        string without = Labels(document);
        document.Undo(out DocxUndoneChange? endUndone);
        Fresh("put back");
        isBack = Labels(document) == before;
        document.Redo();
        Fresh("taken out again");
        isBack &= Labels(document) == without;
        document.Undo();
        Fresh("put back again");
        TestReport.Check(problems.Length == 0 && isBack && Labels(document) == before && !without.Contains('-', StringComparison.Ordinal) && endUndone?.Blocks[0].IsWhole == true,
                         $"196 blocks with the item that ends a section taken out, put back, and both again: told whole {endUndone?.Blocks[0].IsWhole}{problems}");
    }

    /// <summary>
    /// Every way an edit can put the first thing into the paragraph, or take the last out: the edit tells from which block the numbers
    /// follow, the body is not scanned again, and the same edit tells nothing when the paragraph is no list item, or held text before and after.
    /// </summary>
    private static void RunToldRenumbering()
    {
        DocxPlainFind two = new("two", true, false);
        (string What, string Content, DocxParagraphEdit Edit, bool Changes, int Block)[] edits =
        [
            ("first letter typed", "", new DocxParagraphReplaceText(0, 0, "a"), true, 1),
            ("first letter typed with a format", "", new DocxParagraphReplaceText(0, 0, "a", Format: new DocxRunFormat(Bold: true)), true, 1),
            ("a tab typed", "", new DocxParagraphReplaceText(0, 0, "\t"), true, 1),
            ("last letters deleted", "two", new DocxParagraphReplaceText(0, 3, ""), true, 1),
            ("a letter typed beside a space Word drops", " ", new DocxParagraphReplaceText(1, 0, "a"), true, 1),
            ("a space Word drops deleted", " ", new DocxParagraphReplaceText(0, 1, ""), false, 1),
            ("Replace All, a space Word drops with text", " ", new DocxParagraphReplacePlain(0, 4, int.MaxValue, new DocxPlainFind(" ", true, false), new DocxReplaceText("x", false, false)), true, 0),
            ("a letter typed into a content control", "<w:sdt><w:sdtContent>" + Run("<w:t> </w:t>") + "</w:sdtContent></w:sdt>", new DocxParagraphReplaceText(0, 0, "a"), false, 1),
            ("a note put in", "", new DocxParagraphInsertNote(0, WordDocumentNoteKind.Footnote), true, 1),
            ("a note put in beside text", "two", new DocxParagraphInsertNote(0, WordDocumentNoteKind.Footnote), false, 1),
            ("a letter typed", "two", new DocxParagraphReplaceText(1, 0, "a"), false, 1),
            ("one letter deleted", "two", new DocxParagraphReplaceText(1, 1, ""), false, 1),
            ("all replaced by a letter", "two", new DocxParagraphReplaceText(0, 3, "a"), false, 1),
            ("a range put in", "", new DocxParagraphReplaceRange(0, 1, 0, ["new"]), true, 1),
            ("a range taken out", "two", new DocxParagraphReplaceRange(0, 1, 3, [""]), true, 1),
            ("a range replaced", "two", new DocxParagraphReplaceRange(0, 1, 3, ["new"]), false, 1),
            ("text pasted", "", new DocxParagraphReplaceRangeFormatted(0, 1, 0, [new DocxPastedParagraph([new DocxPastedRun("new")])]), true, 1),
            ("changes at places", "two", new DocxParagraphReplaceEach(1, [new DocxTextChange(0, 0, 0, 1, "a"), new DocxTextChange(1, 0, 1, 3, "")]), true, 0),
            ("changes at places, text left", "two", new DocxParagraphReplaceEach(1, [new DocxTextChange(0, 0, 0, 1, "a"), new DocxTextChange(1, 0, 1, 2, "")]), false, 0),
            ("a change put in", "", new DocxParagraphReplaceEach(1, [new DocxTextChange(1, 0, 1, 0, "new")]), true, 1),
            ("Replace All with nothing", "two", new DocxParagraphReplacePlain(0, 4, int.MaxValue, two, new DocxReplaceText("", false, false)), true, 0),
            ("Replace All with text", "two", new DocxParagraphReplacePlain(0, 4, int.MaxValue, two, new DocxReplaceText("new", false, false)), false, 0),
            ("a query's match replaced with nothing", "two", new DocxParagraphReplaceFound(1, new DocxParagraphSearch("two"), ""), true, 1),
            ("a query's match replaced", "two", new DocxParagraphReplaceFound(1, new DocxParagraphSearch("two"), "new"), false, 1),
            // a link left without text goes, its element was something in the paragraph (LookForContent)
            ("a link's text deleted", Link(Run("<w:t>two</w:t>")), new DocxParagraphReplaceText(0, 3, ""), true, 1),
            ("a link's text deleted, a bookmark in it stays", Link("<w:bookmarkStart w:id=\"1\" w:name=\"here\"/>" + Run("<w:t>two</w:t>") + "<w:bookmarkEnd w:id=\"1\"/>"), new DocxParagraphReplaceText(0, 3, ""), true, 1),
            ("a link's tab deleted", Link(Run("<w:tab/>")), new DocxParagraphReplaceText(0, 1, ""), true, 1),
            ("a range that is a link taken out", Link(Run("<w:t>two</w:t>")), new DocxParagraphReplaceRange(0, 1, 3, [""]), true, 1),
            ("one of two links deleted", Link(Run("<w:t>two</w:t>")) + Link(Run("<w:t>too</w:t>")), new DocxParagraphReplaceText(0, 3, ""), false, 1),
            ("a link's text replaced", Link(Run("<w:t>two</w:t>")), new DocxParagraphReplaceText(0, 3, "a"), false, 1),
            ("a change taking a link's text", Link(Run("<w:t>two</w:t>")), new DocxParagraphReplaceEach(1, [new DocxTextChange(1, 0, 1, 3, "")]), true, 1),
            ("Replace All with nothing, in a link", Link(Run("<w:t>two</w:t>")), new DocxParagraphReplacePlain(0, 4, int.MaxValue, two, new DocxReplaceText("", false, false)), true, 0),
            ("a query's match in a link replaced with nothing", Link(Run("<w:t>two</w:t>")), new DocxParagraphReplaceFound(1, new DocxParagraphSearch("two"), ""), true, 1),
        ];
        foreach ((string how, string numbering) in new[] { ("numbered itself", Numbering), ("numbered by its style", "<w:pStyle w:val=\"Counted\"/>"), ("no list item", "") })
        {
            var wrong = new List<string>();
            foreach ((string what, string content, DocxParagraphEdit edit, bool changes, int block) in edits)
            {
                string runs = content.StartsWith("<", StringComparison.Ordinal) ? content : content.Length > 0 ? Run($"<w:t>{content}</w:t>") : "";
                using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("section-mark-told.docx", Styles, Around(Mark(runs, numbering)) + Filler, List), InMemory);
                document.ScanAhead(int.MaxValue);
                document.ApplyParagraphEdit(4, new DocxParagraphReplaceText(0, 0, "o"));      // the first edit makes the records
                int rescans = DocxWindowedDocument.WholeRescansForTest;
                string[] before = Labels(document).Split(' ');
                DocxEditOutcome outcome = document.ApplyParagraphEdit(block, edit);
                bool isLocal = DocxWindowedDocument.WholeRescansForTest == rescans, isFresh = document.LiveIndexMatchesFreshScan(out string problem);
                string[] after = Labels(document).Split(' ');
                int? expected = changes && numbering.Length > 0 ? 2 : null;
                bool moved = before[2] != after[2];
                int? notes = edit is DocxParagraphInsertNote ? 2 : null;       // a note put in or taken back: the later notes' numbers follow, whatever the lists do
                if (outcome.Told is not [var told] || From(told) != expected || told.NotesFrom != notes || moved != expected.HasValue || !isLocal || !isFresh)
                    wrong.Add($"{what}: told {string.Join(" ", outcome.Told)}, expected {expected}; the numbers {string.Join(" ", before)} became {string.Join(" ", after)}; local {isLocal} {problem}");
                document.Undo(out DocxUndoneChange? undone);
                if (undone?.Blocks is not [var toldBack] || From(toldBack) != expected || toldBack.NotesFrom != notes || string.Join(" ", before) != Labels(document))
                    wrong.Add($"{what}, undone: told {undone?.Blocks.FirstOrDefault()}, expected {expected}; {Labels(document)}");
            }
            TestReport.Check(wrong.Count == 0, $"{how}: {edits.Length} edits tell from where the numbers follow, or that none do, as their undo{string.Concat(wrong.Select(one => "\n      " + one))}");
        }
    }

    /// <summary>Enter in such a paragraph, empty and at the start, middle and end of its text; joined with its neighbours; copied and pasted.</summary>
    private static void RunEnterJoinAndPaste()
    {
        Check("Enter in the empty one", "", document => document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(0, 1, 0, ["", ""])), "1. 2. - 3. 4. -", 2);
        Check("Enter at its start", "two", document => document.ApplyParagraphEdit(1, new DocxParagraphSplit(0, 0)), "1. 2. 3. 4. 5. -", 2);
        Check("Enter in its middle", "two", document => document.ApplyParagraphEdit(1, new DocxParagraphSplit(0, 1)), "1. 2. 3. 4. 5. -", 2);
        Check("Enter at its end", "two", document => document.ApplyParagraphEdit(1, new DocxParagraphSplit(0, 3)), "1. 2. - 3. 4. -", 2);
        // a section break is not moved by a join, with either neighbour (DocxParagraphEditor.JoinedContent, JoinContents refuse it), empty or not
        foreach (string content in new[] { "", "two" })
        {
            string same = content.Length > 0 ? "1. 2. 3. 4. -" : "1. - 2. 3. -";
            Check($"not joined with the item before, holding '{content}'", content, document => Refused(document, 0, new DocxParagraphJoinNext()), same, 1);
            Check($"not joined with the item after, holding '{content}'", content, document => Refused(document, 1, new DocxParagraphJoinNext()), same, 1);
            Check($"not replaced with the item before, holding '{content}'", content, document => Refused(document, 0, new DocxParagraphReplaceRange(1, 1, content.Length, ["a", "b"])), same, 1);
        }
        foreach (string content in new[] { "", "two" })
        {
            // copied with the first letters of the next, and pasted at the start of "four": the section stays where it is
            string? text = null, html = null;
            Check($"holding '{content}', copied and pasted into the last item", content, document =>
            {
                text = document.SelectionText(1, 0, 2, 2);
                html = document.SelectionHtml(1, 0, 2, 2);
                document.ApplyParagraphEdit(3, new DocxParagraphReplaceRange(0, 3, 0, text.Split('\n')));
            }, content.Length > 0 ? "1. 2. 3. 4. 5. -" : "1. - 2. 3. 4. -", 1);
            TestReport.Check(text == content + "\nth" && html is not null && !html.Contains("sectPr") && html.Contains("<li") && html.Contains(content),
                             $"holding '{content}': copied as the text '{text?.Replace("\n", "\\n")}' and a list item");
        }

        static void Refused(DocxWindowedDocument document, int block, DocxParagraphEdit edit)
        {
            try { document.ApplyParagraphEdit(block, edit); }
            catch (DocxEditRefusedException) { return; }
            throw new InvalidOperationException($"{edit} was made: a section break is moved now, so check the numbers after it here.");
        }

        static void Check(string what, string content, Action<DocxWindowedDocument> edit, string labels, int sectionEnd)
        {
            string runs = content.Length > 0 ? Run($"<w:t>{content}</w:t>") : "";
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("section-mark-enter.docx", Styles, Around(Mark(runs)) + Filler, List), InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(4, new DocxParagraphReplaceText(0, 0, "o"));
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            string before = Labels(document);
            edit(document);
            bool isLocal = DocxWindowedDocument.WholeRescansForTest == rescans, isFresh = document.LiveIndexMatchesFreshScan(out string problem);
            string shown = Labels(document);
            int[] ends = Enumerable.Range(0, document.BlockCount).Where(block => document.BlockXmlForTest(block).Contains("<w:sectPr>")).ToArray();
            if (shown != before) document.Undo();
            string undone = Labels(document);
            TestReport.Check(shown == labels && isLocal && isFresh && ends.SequenceEqual([sectionEnd]) && undone == before,
                             $"{what}: {shown} (expected {labels}), the section ends at {string.Join(",", ends)} (expected {sectionEnd}), local {isLocal}, undone {undone} {problem}");
        }
    }

    /// <summary>
    /// A Replace All that empties paragraphs that end a section and are in no list changes no number: the index follows from the texts
    /// alone, though the change is over most of the body (a splice of it would scan the body again).
    /// </summary>
    private static void RunManySectionEndsOutsideLists()
    {
        var body = new StringBuilder();
        for (int i = 0; i < 400; i++) body.Append(i % 2 == 0 ? Item($"item {i}") : Mark(Run("<w:t>gone</w:t>"), ""));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("section-mark-no-list.docx", Styles, body.ToString(), List), InMemory);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "o"));
        string before = Labels(document);
        int rescans = DocxWindowedDocument.WholeRescansForTest;
        DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxPlainFind("gone", true, false), new DocxReplaceText("", false, false)));
        document.Undo();
        document.Redo();
        int scanned = DocxWindowedDocument.WholeRescansForTest - rescans;
        bool isFresh = document.LiveIndexMatchesFreshScan(out string problem);
        TestReport.Check(outcome is { Replaced: 200, Told: [{ Renumbered: null }] } && scanned == 0 && isFresh && Labels(document) == before,
                         $"{outcome.Replaced} paragraphs that end a section outside a list emptied, undone and redone: {scanned} scans of the body, told {string.Join(" ", outcome.Told)} {problem}");
    }

    /// <summary>
    /// A run edit of a big document is held as a block overlay, which moves no other block's number. One that puts the first text into the
    /// paragraph, or takes the last out, goes into the edited body instead: right before the save, and after it and a reopen (a save from the
    /// edited body stores no index, SaveLiveLocked: it is built on open; one from overlays moves the stored one on, SaveRebasedIndexLocked).
    /// </summary>
    private static void RunBlockOverlays()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save", "section-mark-overlay-indexes");
        if (Directory.Exists(folder)) Directory.Delete(folder, true);
        foreach ((string what, string content, DocxRunEdit edit, bool changes, string labels) in new (string, string, DocxRunEdit, bool, string)[]
                 { ("first letter", "<w:r/>", new DocxRunInsertText(0, 0, "a"), true, "1. 2. 3. 4. -"),
                   ("last letters", Run("<w:t>two</w:t>"), new DocxRunDeleteText(0, 0, 3), true, "1. - 2. 3. -"),
                   ("a letter", Run("<w:t>two</w:t>"), new DocxRunInsertText(0, 0, "a"), false, "1. 2. 3. 4. -") })
        {
            string path = DocxFormatEditTest.WritePackage($"section-mark-overlay-{what.Replace(' ', '-')}.docx", Styles, Around(Mark(content)) + Filler, List);
            var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = folder };
            string edited, saved;
            bool isOverlay, isInBody;
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
            {
                document.ScanAhead(int.MaxValue);
                document.ApplyEdit(4, new DocxRunInsertText(0, 0, "o"));       // an overlay held already
                isOverlay = !document.HasLiveBodyForTest;
                document.ApplyEdit(1, edit);
                isInBody = document.HasLiveBodyForTest;
                edited = Labels(document);
                document.SaveEdits();
            }
            bool wasStored;
            using (DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy))
            {
                wasStored = reopened.Decision.HasCachedIndex;
                reopened.ScanAhead(int.MaxValue);
                saved = Labels(reopened);
            }
            TestReport.Check(isOverlay && isInBody == changes && wasStored == !changes && edited == labels && saved == labels,
                             $"{what} by a run edit of a document read through its stored index: {edited}, saved and opened again {saved} (expected {labels}; in the edited body {isInBody}, the index stored {wasStored})");
        }
    }

    /// <summary>
    /// What the first letter in such a paragraph reads does not grow with the document: one list of 1,000 and of 50,000 paragraphs, the
    /// letter typed at paragraph 500, then the 40 blocks from it drawn; undone, and drawn again.
    /// </summary>
    private static void RunFirstLetterCost()
    {
        const int at = 500, shown = 40;
        var costs = new List<(int Paragraphs, long Fed, int ListSpans, int Rescans, string Labels, double Milliseconds, string Stages)>();
        foreach (int paragraphs in new[] { 1_000, 50_000 })
        {
            var body = new StringBuilder();
            for (int i = 0; i < paragraphs; i++) body.Append(i == at ? Mark() : Item($"item {i % 1000:000} with some ordinary words to fill the line"));
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"section-mark-cost-{paragraphs}.docx", Styles, body.ToString(), List), InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "o"));
            document.RenderBlocks(at, shown);
            long fed = DocxCompactBlockTable.FedBytesForTest;
            int listSpans = DocxCompactBlockTable.ListSpansReadForTest, rescans = DocxWindowedDocument.WholeRescansForTest;
            var watch = System.Diagnostics.Stopwatch.StartNew();
            DocxEditOutcome outcome = document.ApplyParagraphEdit(at, new DocxParagraphReplaceText(0, 0, "a"));
            double milliseconds = watch.Elapsed.TotalMilliseconds;
            string stages = document.LastEditStages;
            string typed = Labels(document.RenderBlocks(at, shown).Select(block => block.Html));
            document.Undo();
            string undone = Labels(document.RenderBlocks(at, shown).Select(block => block.Html));
            costs.Add((paragraphs, DocxCompactBlockTable.FedBytesForTest - fed, DocxCompactBlockTable.ListSpansReadForTest - listSpans, DocxWindowedDocument.WholeRescansForTest - rescans,
                       $"{From(outcome.Told[0])} {typed} | {undone}", milliseconds, stages));
            string Numbers(int first) => string.Join(" ", Enumerable.Range(first, shown - 1).Select(number => number + "."));
            TestReport.Check(outcome.Told is [var told] && From(told) == at + 1 && told.Renumbered![0].End == document.BlockCount && typed == $"{at + 1}. {Numbers(at + 2)}" && undone == $"- {Numbers(at + 1)}",
                             $"{paragraphs} paragraphs: the numbers on the screen after the first letter and after its undo ({typed.Substring(0, 20)}..., {undone.Substring(0, 20)}...)");
        }
        // two spans of the index, whatever the document's size: a short document's last one is not full, so the bytes have a bound and are not compared
        TestReport.Check(costs[1].Rescans == 0 && costs[0].Rescans == 0 && costs.All(cost => cost.ListSpans <= 2 && cost.Fed <= 3 * DocxRandomAccessIndex.AnchorSpanBytes) && costs[0].Labels == costs[1].Labels,
                         $"the first letter, its undo and {shown} blocks drawn after each read {string.Join(" and ", costs.Select(cost => $"{cost.Fed:N0} bytes ({cost.ListSpans} list spans, {cost.Rescans} scans of the body) in {cost.Paragraphs:N0} paragraphs, the letter {cost.Milliseconds:0.0} ms ({cost.Stages.Trim()})"))}");
    }

    private static void RunEditChecks()
    {
        foreach (string numbering in new[] { Numbering, "<w:pStyle w:val=\"Counted\"/>" })
        {
            string how = numbering == Numbering ? "numbered itself" : "numbered by its style";
            string path = DocxFormatEditTest.WritePackage("section-mark-edits.docx", Styles, Around(Mark(numbering: numbering)) + Filler, List);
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
        int anchors = document.CurrentIndex.AnchorCount, typed = 0, emptied = 0, inserted = 0, deleted = 0, scans = 0;
        bool wasStructural = false;      // the last step put a break in or took one out (its undo does too): the body is scanned again
        string wrong = "";
        for (int edit = 0; edit < edits && wrong.Length == 0; edit++)
        {
            int block = 1 + random.Next(document.BlockCount - 3);
            while (random.Next(4) != 0 && block < document.BlockCount - 2 && !document.BlockXmlForTest(block).Contains("<w:sectPr")) block++;
            string xml = document.BlockXmlForTest(block);
            bool endsSection = xml.Contains("<w:sectPr"), isEmpty = document.ParagraphText(block) is null or "";
            string what;
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            bool isStructural = false;
            if (endsSection && isEmpty && random.Next(2) == 0) { what = "typed"; typed++; document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "x")); }
            else if (endsSection && !isEmpty) { what = "emptied"; emptied++; document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, document.ParagraphText(block)!.Length, "")); }
            else if (endsSection) { what = "break deleted"; isStructural = true; deleted++; document.SpliceBlocksForTest(block, block, ""); }
            else if (random.Next(5) == 0) { what = "undone"; isStructural = wasStructural; document.Undo(); }
            else { what = "break put in"; isStructural = true; inserted++; document.SpliceBlocksForTest(block, block, Mark() + xml); }
            // which step an undo after an undo takes back is not followed: those may scan
            if (!isStructural && what != "undone" && DocxWindowedDocument.WholeRescansForTest != rescans) scans++;
            wasStructural = isStructural || what == "undone";
            if (!document.LiveIndexMatchesFreshScan(out string problem)) wrong = $"edit {edit} ({what} at {block}): {problem}";
        }
        TestReport.Check(wrong.Length == 0 && anchors >= 3 && typed > 0 && emptied > 0 && inserted > 0 && deleted > 0,
                         $"{edits} edits at section ends of one list over {anchors} spans, each as a fresh scan: {typed} typed in, {emptied} emptied, {inserted} put in, {deleted} deleted {wrong}");
        TestReport.Check(scans == 0, $"a letter typed or the text deleted at a section end of {items} items never scans the body again ({scans} of {typed + emptied})");
    }
}
