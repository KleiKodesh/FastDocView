using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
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
            RunUndoneCaret(big);
            RunCrash(big);
            RunStyle(big);
            RunRefused(big);
            RunLists(big);
            RunSwitches(big);
            RunSectionEndEdited(big);
            RunCopied(big);
            RunLinked(big);
            RunFields(big);
            RunDirections(big);
            RunBreaks(big);
            RunStylesBrought(big);
        }
        RunRanges();
        RunRangeEdges();
        RunRangesAsInTheBody();
        RunNextStyle();
        RunSelectionCopied();
        RunCost();
        RunManySections();
        RunForWord();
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

    /// <summary>
    /// A document of sections, each written "[continuous] [title] main=text first=text even=text": its own headers; a footer "foot=text". 40 paragraphs a section
    /// (3,000 when <paramref name="big"/>). "none": the body has no section properties at all.
    /// </summary>
    private static void WriteSections(string path, bool big, bool even, string mainXml, params string[] sections)
    {
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text) { using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new UTF8Encoding(false)); writer.Write(text); }
        const string Relationships = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
        string Type(string part, string type) => $"<Override PartName=\"/word/{part}\" ContentType=\"{ContentType}{type}+xml\"/>";
        var types = new StringBuilder(Type("document.xml", "document.main") + Type("styles.xml", "styles") + Type("settings.xml", "settings"));
        var relationships = new StringBuilder($"<Relationship Id=\"rId1\" Type=\"{Relationship}styles\" Target=\"styles.xml\"/><Relationship Id=\"rId2\" Type=\"{Relationship}settings\" Target=\"settings.xml\"/>");
        var body = new StringBuilder();
        int part = 0;
        for (int i = 0; i < sections.Length; i++)
        {
            int pages = sections[i].Split(' ').FirstOrDefault(word => word.StartsWith("pages=")) is { } count ? int.Parse(count.Substring(6)) : 0;
            for (int j = 0; j < (pages > 0 ? pages : big ? 3000 : 40); j++)
                body.Append($"<w:p>{(pages > 0 && j > 0 ? "<w:r><w:br w:type=\"page\"/></w:r>" : "")}<w:r><w:t>section {i} paragraph {j}</w:t></w:r></w:p>");
            if (sections[i] == "none") break;
            string references = "", rest = "";
            foreach (string word in sections[i].Split([' '], StringSplitOptions.RemoveEmptyEntries))
            {
                if (word == "title") { rest += "<w:titlePg/>"; continue; }
                if (word.StartsWith("pages=")) continue;
                if (word is "evenPage" or "oddPage") { rest = $"<w:type w:val=\"{word}\"/>" + rest; continue; }
                if (word == "continuous") { rest = "<w:type w:val=\"continuous\"/>" + rest; continue; }
                string[] pair = word.Split('=');
                string name = pair[0] == "foot" ? "footer" : "header", file = $"{name}{++part}.xml", root = name == "footer" ? "ftr" : "hdr";
                references += $"<w:{name}Reference w:type=\"{(pair[0] is "main" or "foot" ? "default" : pair[0])}\" r:id=\"rId{part + 10}\"/>";
                relationships.Append($"<Relationship Id=\"rId{part + 10}\" Type=\"{Relationship}{name}\" Target=\"{file}\"/>");
                types.Append(Type(file, name));
                Entry("word/" + file, $"{Head}<w:{root} {W} xmlns:r=\"{Relationship.TrimEnd('/')}\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\">{(pair[0] == "main" && mainXml.Length > 0 ? mainXml : P(pair[1]))}</w:{root}>");
            }
            string properties = $"<w:sectPr>{references}{rest}</w:sectPr>";
            body.Append(i + 1 < sections.Length ? $"<w:p><w:pPr>{properties}</w:pPr></w:p>" : properties);
        }
        if (mainXml.Length > 0) Entry("word/_rels/header1.xml.rels", $"{Head}{Relationships}<Relationship Id=\"rId7\" Type=\"{Relationship}hyperlink\" Target=\"https://example.com/a\" TargetMode=\"External\"/><Relationship Id=\"rId8\" Type=\"{Relationship}image\" Target=\"media/dot.png\"/></Relationships>");
        if (mainXml.Length > 0) using (Stream picture = zip.CreateEntry("word/media/dot.png").Open()) picture.Write(Dot, 0, Dot.Length);
        Entry("[Content_Types].xml", $"{Head}<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/>{types}</Types>");
        Entry("_rels/.rels", $"{Head}{Relationships}<Relationship Id=\"rId1\" Type=\"{Relationship}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", $"{Head}{Relationships}{relationships}</Relationships>");
        Entry("word/styles.xml", $"{Head}<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Header\"><w:name w:val=\"header\"/><w:basedOn w:val=\"Normal\"/></w:style></w:styles>");
        Entry("word/settings.xml", $"{Head}<w:settings {W}><w:defaultTabStop w:val=\"720\"/>{(even ? "<w:evenAndOddHeaders/>" : "")}</w:settings>");
        Entry("word/document.xml", $"{Head}<w:document {W} xmlns:r=\"{Relationship.TrimEnd('/')}\"><w:body>{body}</w:body></w:document>");
    }

    /// <summary>What the pages of each section show: "main/first/even" headers, then the footer's when there is one; "-" none, "0" an empty part.</summary>
    private static string Shown(DocxWindowedDocument document)
    {
        string Text(int id) => id == 0 ? "-" : string.Concat(document.HeaderFooterForEditing(id).Paragraphs) is { Length: > 0 } text ? text : "0";
        return string.Join(" | ", document.SectionLayoutsForTest().Select(section =>
        {
            WordDocumentHeaderFooterSet h = section.Headers;
            string One(int main, int first, int even) => $"{Text(main)}/{Text(section.HasTitlePage ? first : main)}/{Text(document.HasEvenAndOddHeaders ? even : main)}";
            string foot = One(h.FooterDefault, h.FooterFirst, h.FooterEven);
            return One(h.HeaderDefault, h.HeaderFirst, h.HeaderEven) + (foot == "-/-/-" ? "" : " foot " + foot);
        }));
    }

    /// <summary>Each switch in a document of its own: what the pages show before and after, the index as a fresh scan has it, undone, redone after a crash, saved.</summary>
    private static void RunSwitches(bool big)
    {
        const DocxHeaderFooterSwitch Header = DocxHeaderFooterSwitch.Header, Footer = DocxHeaderFooterSwitch.Footer, FirstPage = DocxHeaderFooterSwitch.DifferentFirstPage, OddEven = DocxHeaderFooterSwitch.DifferentOddAndEven;
        int number = 0;
        void Check(string what, bool even, string[] sections, int section, DocxSwitchHeaderFooter command, string before, string after, bool changes = true)
        {
            var sample = new Sample($"switch-{++number}", big);
            WriteSections(sample.Path, big, even, "", sections);
            string problem = "";
            using (DocxWindowedDocument document = sample.Open())
            {
                string opened = Shown(document);
                document.ApplyParagraphEdit(3, new DocxParagraphReplaceText(0, 0, "x"));       // the body is held from here on
                int rescans = DocxWindowedDocument.WholeRescansForTest;
                Dictionary<int, string> drawn = Drawn(document);
                DocxEditOutcome outcome = document.ApplyParagraphEdit(section * ((big ? 3000 : 40) + 1) + 5, command);
                bool changed = outcome.Changed;
                CheckTold(document, drawn, outcome.Parts, "made");
                drawn = Drawn(document);
                string shown = Shown(document);
                TestReport.Check(opened == before && shown == after && changed == changes, $"big {big}: {what}: {opened} -> {shown}{(changed ? "" : ", nothing changed")}");
                if (!changed) { TestReport.Check(document.EditSteps(9).Undo.Length == 1, "no undo step"); return; }
                TestReport.Check(document.LiveIndexMatchesFreshScan(out problem), $"the index as a fresh scan has it {problem}");
                TestReport.Check(sections.Contains("none") || DocxWindowedDocument.WholeRescansForTest == rescans, "the body is not scanned again");
                TestReport.Check(document.Undo(out DocxUndoneChange? undone) is not null && Shown(document) == before && document.EditSteps(9).Undo.Length == 1 && document.LiveIndexMatchesFreshScan(out problem), $"undone in one step {problem}");
                CheckTold(document, drawn, undone!.Parts, "undone");
                bool hasSections = undone.Blocks.Length > 0, isTold = sections.Contains("none") || !undone.Blocks.Any(change => change.IsWhole) && undone.Blocks.All(change => change.HasOtherHeaders) && (hasSections || undone.Parts.Contains("word/settings.xml"));
                TestReport.Check(sections.Contains("none") || undone.KeepsCaret, "its undo leaves the body's caret where it is");
                TestReport.Check(isTold, "its undo tells the sections' ends and that the headers are others, never the whole document");
                document.Redo();
                TestReport.Check(Shown(document) == after && document.LiveIndexMatchesFreshScan(out problem), $"redone {problem}");
            }
            using (DocxWindowedDocument document = sample.Open())
            {
                TestReport.Check(Shown(document) == after && document.HasEdits, $"there after a crash: {Shown(document)}");
                document.SaveEdits();
            }
            using (DocxWindowedDocument document = sample.Open()) TestReport.Check(Shown(document) == after, $"saved and read back: {Shown(document)}");
        }
        // the headers the sections show, as they are drawn; a view reads again only those a step tells and those it had not
        static Dictionary<int, string> Drawn(DocxWindowedDocument document) => document.SectionLayoutsForTest().Select(section => section.Headers)
            .SelectMany(h => new[] { h.HeaderDefault, h.HeaderFirst, h.HeaderEven, h.FooterDefault, h.FooterFirst, h.FooterEven }).Where(id => id > 0).Distinct().ToDictionary(id => id, id => document.RenderHeaderFooter(id)?.Html ?? "");
        static void CheckTold(DocxWindowedDocument document, Dictionary<int, string> before, string[] parts, string how)
        {
            int[]? told = document.HeaderFootersOf(parts).Stories;
            int[] untold = Drawn(document).Where(one => before.TryGetValue(one.Key, out string? was) && was != one.Value && told?.Contains(one.Key) == false).Select(one => one.Key).ToArray();
            TestReport.Check(untold.Length == 0, $"{how}: the headers whose text changed are told ({string.Join(',', told ?? [-1])}; parts {string.Join(' ', parts)}); not told: {string.Join(',', untold)}");
        }
        static DocxSwitchHeaderFooter On(DocxHeaderFooterSwitch what, bool whole = false) => new(what, true, whole);
        static DocxSwitchHeaderFooter Off(DocxHeaderFooterSwitch what, bool whole = false) => new(what, false, whole);
        // LibreOffice ChangeHeaderOrFooter, on: an empty one, in the section named alone
        Check("header on in the second of three", false, ["", "", ""], 1, On(Header), "-/-/- | -/-/- | -/-/-", "-/-/- | 0/0/0 | 0/0/0");
        Check("header on everywhere", false, ["", "", ""], 1, On(Header, true), "-/-/- | -/-/- | -/-/-", "0/0/0 | 0/0/0 | 0/0/0");
        Check("header on without section properties", false, ["none"], 0, On(Header), "", "0/0/0");
        Check("header on where one is: kept", false, ["main=a", ""], 1, On(Header), "a/a/a | a/a/a", "a/a/a | a/a/a", false);
        Check("header on, first page and even pages told apart: all three", true, ["title"], 0, On(Header), "-/-/-", "0/0/0");
        Check("header on where only the first is missing", false, ["title main=a"], 0, On(Header), "a/-/a", "a/0/a");
        Check("footer on leaves the headers", false, ["main=a"], 0, On(Footer), "a/a/a", "a/a/a foot 0/0/0");
        // off: all three go, the sections after keep theirs
        Check("header off in the first: the others keep it", true, ["title main=a first=b even=c", "title", ""], 0, Off(Header), "a/b/c | a/b/c | a/a/c", "-/-/- | a/b/c | a/a/c");
        Check("header off in the second: an empty part there, the third keeps it", false, ["main=a", "", ""], 1, Off(Header), "a/a/a | a/a/a | a/a/a", "a/a/a | 0/0/0 | a/a/a");
        Check("header off everywhere", false, ["title main=a first=b", "main=c foot=f", ""], 1, Off(Header, true), "a/b/a | c/c/c foot f/f/f | c/c/c foot f/f/f", "-/-/- | -/-/- foot f/f/f | -/-/- foot f/f/f");
        Check("header off where there is none", false, ["foot=f"], 0, Off(Header), "-/-/- foot f/f/f", "-/-/- foot f/f/f", false);
        // different first page: a copy of the default; one that is there comes back; off leaves it in the file
        Check("first page on: copies, header and footer", false, ["main=a foot=f", ""], 0, On(FirstPage), "a/a/a foot f/f/f | a/a/a foot f/f/f", "a/a/a foot f/f/f | a/a/a foot f/f/f");
        Check("first page on: the one there comes back", false, ["main=a first=b", ""], 0, On(FirstPage), "a/a/a | a/a/a", "a/b/a | a/a/a");
        Check("first page on where nothing is: nothing made", false, ["", ""], 1, On(FirstPage), "-/-/- | -/-/-", "-/-/- | -/-/-");
        Check("first page off", false, ["title main=a first=b", "title"], 0, Off(FirstPage), "a/b/a | a/b/a", "a/a/a | a/b/a");
        Check("first page on in the second", false, ["title main=a", "main=b", "title"], 1, On(FirstPage), "a/-/a | b/b/b | b/-/b", "a/-/a | b/b/b | b/0/b");
        // odd and even, the whole document: each section's own default copied, a section that follows goes on following
        Check("odd and even on: A and B on even pages", false, ["main=a", "main=b", ""], 0, On(OddEven), "a/a/a | b/b/b | b/b/b", "a/a/a | b/b/b | b/b/b");
        Check("odd and even on: the ones there come back", false, ["main=a even=c", "main=b"], 0, On(OddEven), "a/a/a | b/b/b", "a/a/c | b/b/c");
        Check("odd and even off", true, ["main=a even=c", "main=b"], 1, Off(OddEven), "a/a/c | b/b/c", "a/a/a | b/b/b");
        // a continuous section without references shares the page style
        Check("header off at a continuous section: its page's", false, ["main=a", "continuous", ""], 1, Off(Header), "a/a/a | a/a/a | a/a/a", "-/-/- | -/-/- | a/a/a");
    }

    /// <summary>
    /// The paragraph that ends a section typed in, then a header switched there or in the section it follows, then typed in again: undone and redone one by one, twice,
    /// the index at each state as a fresh scan has it. The section's record then lies among the edited ones, where the switch gives it its other header.
    /// </summary>
    private static void RunSectionEndEdited(bool big)
    {
        foreach ((string what, int at) in new[] { ("switched in that section", 1), ("switched in the section before, which it follows", 0) })
            foreach (DocxSwitchHeaderFooter command in new[] { new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.Header, false), new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.DifferentFirstPage, true), new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.Footer, true, IsWholeDocument: true) })
            {
                var sample = new Sample("section-end", big);
                WriteSections(sample.Path, big, false, "", "main=a", "", "");
                using DocxWindowedDocument document = sample.Open();
                int length = (big ? 3000 : 40) + 1, end = 2 * length - 1;
                var states = new List<string>();
                string problem = "";
                bool isRight = document.BlockXmlForTest(end).Contains("sectPr");
                int rescans = DocxWindowedDocument.WholeRescansForTest;
                string State() => Shown(document) + string.Concat(document.SectionLayoutsForTest().Select(section => section.HasTitlePage ? " title" : " -")) + document.ParagraphText(end) + document.ParagraphText(end + 1);
                void At(int state, string step)
                {
                    if (states.Count == state) states.Add(State());
                    if (State() == states[state] && document.LiveIndexMatchesFreshScan(out string wrong)) return;
                    isRight = false;
                    problem += $" {step} {state}: {State()}";
                }
                states.Add(State());
                document.ApplyParagraphEdit(end, new DocxParagraphReplaceText(0, 0, "typed"));
                At(1, "made");
                document.ApplyParagraphEdit(at * length + 3, command);
                At(2, "made");
                document.ApplyParagraphEdit(end, new DocxParagraphReplaceText(5, 0, " after"));
                At(3, "made");
                for (int round = 0; round < 2; round++)
                {
                    for (int state = 2; state >= 0; state--) { document.Undo(); At(state, "undone"); }
                    for (int state = 1; state <= 3; state++) { document.Redo(); At(state, "redone"); }
                }
                TestReport.Check(isRight && states.Distinct().Count() == 4 && !document.CanRedo && DocxWindowedDocument.WholeRescansForTest == rescans, $"big {big}: a section's last paragraph typed in, {command.What} {what}, typed in again: undone and redone twice, the index as a fresh scan has it{problem}");
            }
    }

    /// <summary>A first page's header copied from the default: its link and bookmark, ids of its own, edited apart from it; the default left as it was.</summary>
    private static readonly byte[] Dot = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    private static void RunCopied(bool big)
    {
        const string main = "<w:p w14:paraId=\"00AB12CD\"><w:bookmarkStart w:id=\"3\" w:name=\"place\"/><w:r><w:t>main</w:t></w:r><w:bookmarkEnd w:id=\"3\"/><w:hyperlink r:id=\"rId7\"><w:r><w:t> link</w:t></w:r></w:hyperlink></w:p>"
            + "<w:sdt><w:sdtPr><w:id w:val=\"7\"/><w:tag w:val=\"t\"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>control</w:t></w:r></w:p></w:sdtContent></w:sdt>"
            + Picture
            + VmlBox;
        var sample = new Sample("copied", big);
        WriteSections(sample.Path, big, false, main, "main=m");
        string part;
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyParagraphEdit(3, new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.DifferentFirstPage, true));
            WordDocumentHeaderFooterSet stories = document.SectionLayoutsForTest()[0].Headers;
            part = document.HeaderFooterForEditing(stories.HeaderFirst).PartName;
            string copy = document.PartTextForTest(part)!;
            TestReport.Check(stories.HeaderFirst != stories.HeaderDefault && copy.Contains("w:name=\"place_Copy_1\"") && !copy.Contains("paraId") && !copy.Contains("w:val=\"7\"") && copy.Contains("<w:tag w:val=\"t\"/>")
                && !copy.Contains("docPr id=\"3\"") && System.Text.RegularExpressions.Regex.IsMatch(copy, "docPr id=\"\\d{9,10}\" name=\"dot\"") && copy.Contains("id=\"_x0000_s2050\" o:spid=\"_x0000_s2050\"") && copy.Contains("type=\"#_x0000_t202\""),
                $"big {big}: a copy, its bookmark numbered, no paragraph's, control's, picture's or shape's id twice");
            TestReport.Check(document.RenderHeaderFooter(stories.HeaderFirst)!.Html.Contains("https://example.com/a"), "its link leads where the default's does");
            string picture = $"x:{part}#rId8";
            TestReport.Check(document.RenderHeaderFooter(stories.HeaderFirst)!.Html.Contains(System.Net.WebUtility.UrlEncode(picture)) || document.RenderHeaderFooter(stories.HeaderFirst)!.Html.Contains(picture), "its picture is drawn, named by the copy");
            TestReport.Check(document.ReadPicture(picture)?.Bytes.Length == Dot.Length, "its picture is read");
            document.ApplyParagraphEdit(3, new DocxEditHeaderFooter(part, [Replace(0, 0, 0, 4, "first")]));
            TestReport.Check(Shown(document) == "main linkcontrol/first linkcontrol/main linkcontrol", $"edited apart from the default ({Shown(document)})");
            document.SaveEdits();
        }
        Dictionary<string, string> saved = sample.Parts();
        TestReport.Check(saved["word/header1.xml"].Contains(main) && saved[part].Contains("first") && saved.TryGetValue(DocxPackagePartNames.RelationshipsPartName(part), out string? links) && links == saved["word/_rels/header1.xml.rels"]
            && saved["[Content_Types].xml"].Contains("/" + part), "saved: the default as it was, the copy with its relationships and content type");
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyParagraphEdit(3, new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.Header, false));
            document.SaveEdits();
        }
        saved = sample.Parts();
        TestReport.Check(!saved.Keys.Any(name => name.Contains("header")) && !saved["[Content_Types].xml"].Contains("header") && !saved["word/_rels/document.xml.rels"].Contains("header"), "taken out and saved: no part, relationship or content type of it left");
    }

    private const string Picture = "<w:p><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"914400\" cy=\"457200\"/><wp:docPr id=\"3\" name=\"dot\"/><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
        + "<pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:nvPicPr><pic:cNvPr id=\"3\" name=\"dot\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rId8\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>";
    private const string VmlBox = "<w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\"><v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>"
        + "<v:shape id=\"_x0000_s2049\" o:spid=\"_x0000_s2049\" type=\"#_x0000_t202\" style=\"width:90pt;height:30pt\"><v:textbox><w:txbxContent><w:p><w:r><w:t>boxed</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>";

    /// <summary>Linked to the section before, or not: an own copy that is edited apart, and back.</summary>
    private static void RunLinked(bool big)
    {
        var sample = new Sample("linked", big);
        WriteSections(sample.Path, big, false, "", "main=a foot=f", "", "", "continuous");
        int second = (big ? 3000 : 40) + 1 + 5;
        DocxLinkHeaderFooter Link(bool isLinked) => new(DocxHeaderFooterKind.Default, false, isLinked);
        using (DocxWindowedDocument document = sample.Open())
        {
            const string opened = "a/a/a foot f/f/f | a/a/a foot f/f/f | a/a/a foot f/f/f | a/a/a foot f/f/f";
            TestReport.Check(!document.ApplyParagraphEdit(3, Link(false)).Changed && !document.ApplyParagraphEdit(second, Link(true)).Changed && !document.HasEdits, $"big {big}: the first section has none before it; linked already: nothing changed");
            string State(int block) => document.HeaderFooterState(block) is var state ? $"{state.Section} {state.HasDifferentFirstPage} {state.HasDifferentOddAndEven} {string.Join("", state.IsLinked.Select(one => one ? 'L' : 'o'))} {state.Shown.HeaderDefault > 0} {state.Shown.HeaderEven > 0}" : "";
            TestReport.Check(State(0) == "0 False False oLLoLL True False" && State(second) == "1 False False LLLLLL True False", $"what the buttons show ({State(0)} | {State(second)})");
            document.ApplyParagraphEdit(second, Link(false));
            TestReport.Check(State(second) == "1 False False oLLLLL True False" && State(document.BlockCount - 1).StartsWith("3 "), $"and after it ({State(second)})");
            TestReport.Check(Shown(document) == opened, "not linked: a copy, every section shows what it showed");
            string part = document.HeaderFooterForEditing(document.SectionLayoutsForTest()[1].Headers.HeaderDefault).PartName;
            document.ApplyParagraphEdit(second, new DocxEditHeaderFooter(part, [Replace(0, 0, 0, 1, "own")]));
            const string own = "a/a/a foot f/f/f | own/own/own foot f/f/f | a/a/a foot f/f/f | a/a/a foot f/f/f";
            TestReport.Check(Shown(document) == own && document.LiveIndexMatchesFreshScan(out _), $"edited alone, footer still linked ({Shown(document)})");
            document.ApplyParagraphEdit(second, Link(true));
            TestReport.Check(Shown(document) == opened && document.PartTextForTest(part) is null && document.LiveIndexMatchesFreshScan(out _), "linked again: the part goes");
            document.Undo();
            TestReport.Check(Shown(document) == own, "undone: the own text is back");
            document.Undo(); document.Undo();
            TestReport.Check(Shown(document) == opened && !document.HasEdits, "all undone");
            document.Redo(); document.Redo(); document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument document = sample.Open())
        {
            TestReport.Check(Shown(document).Contains("own/own/own"), "there after a crash");
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = sample.Open()) TestReport.Check(Shown(document) == "a/a/a foot f/f/f | own/own/own foot f/f/f | a/a/a foot f/f/f | a/a/a foot f/f/f", "saved and read back");
    }

    /// <summary>What is typed in a header waits at its end for what comes behind it, and goes there with it, as in the body (<see cref="DocxTextDirectionTest"/>).</summary>
    private static void RunDirections(bool big)
    {
        foreach ((string what, DocxParagraphEdit then, bool goesOver) in new (string, DocxParagraphEdit, bool)[]
        {
            ("nothing", new DocxParagraphFormatRange(0, 0, 4, new DocxRunFormat { Bold = true }), false), ("a letter", new DocxParagraphReplaceRange(12, 0, 12, ["x"]), true),
            ("two lines pasted", new DocxParagraphReplaceRange(12, 0, 12, ["x", "y"]), true), ("a page number", new DocxInsertField(12, "PAGE", "1"), true),
        })
        {
            using DocxWindowedDocument document = new Sample("directions", big).Open();
            int at = 8;
            foreach (char key in " של ") { document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [new DocxNoteStep(0, new DocxParagraphReplaceRange(at, 0, at, [key.ToString()]))])); at++; }
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [new DocxNoteStep(0, then)]));
            string first = System.Text.RegularExpressions.Regex.Match(document.PartTextForTest(Main)!, "<w:p[ >].*?</w:p>").Value;
            TestReport.Check(first.Contains(">של </w:t>") == !goesOver && first.Contains(">של<") == goesOver, $"big {big}: a space typed after Hebrew in a header, then {what} ({first})");
        }
    }

    /// <summary>A field put into a header: page number, number of pages, date and time.</summary>
    private static void RunFields(bool big)
    {
        var sample = new Sample("fields", big);
        const char Field = DocxNoteFields.FieldCharacter;
        using (DocxWindowedDocument document = sample.Open())
        {
            int id = document.Sections[0].Headers.HeaderDefault;
            void Put(int paragraph, int offset, string code, string result, int endOffset = -1) => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [new DocxNoteStep(paragraph, new DocxInsertField(offset, code, result, endOffset < 0 ? -1 : paragraph, Math.Max(endOffset, 0)))]));
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [new DocxNoteStep(0, new DocxParagraphFormatRange(0, 0, 4, new DocxRunFormat { Bold = true }))]));
            Put(0, 2, "PAGE  \\* MERGEFORMAT", "1");
            string xml = document.PartTextForTest(Main)!;
            TestReport.Check(Texts(document, id).StartsWith($"ma{Field}in top|") && System.Text.RegularExpressions.Regex.Matches(xml, "<w:r><w:rPr><w:b/>(<w:bCs/>)?</w:rPr><w:(fldChar|instrText)").Count == 4, $"big {big}: a page number in a bold word, bold itself, one character ({Texts(document, id)})");
            Put(0, 3, "NUMPAGES", "7");
            TestReport.Check(Texts(document, id).StartsWith($"ma{Field}{Field}in top|"), "the number of pages right after it");
            Put(1, 0, "DATE \\@ \"d/M/yyyy\"", "24/12/2026", 4);
            TestReport.Check(Texts(document, id).Contains($"|{Field} cell|"), "a date in place of a word, in a table cell");
            Put(3, 2, "TIME", "4:00 AM");
            TestReport.Check(document.RenderHeaderFooter(id)!.Html.Contains("page-field") || document.RenderHeaderFooter(id)!.Html.Contains("PAGE"), "the page number is drawn as one the page fills in");
            TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [new DocxNoteStep(0, new DocxInsertField(0, "PAGE"))]))) && Throws<DocxEditRefusedException>(() => Put(0, 0, " ", "x")) , "refused: a field without a result, one without a code");
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [Replace(0, 2, 0, 3, "")]));
            TestReport.Check(Texts(document, id).StartsWith($"ma{Field}in top|") && document.EditSteps(20).Undo.Length == 6, "deleted as one character");
            document.Undo();
            xml = document.PartTextForTest(Main)!;
            document.FlushJournalToDisk();
            using DocxWindowedDocument _ = document;
            TestReport.Check(Texts(document, id).StartsWith($"ma{Field}{Field}in top|"), "undone");
            for (int i = 0; i < 5; i++) document.Undo();
            TestReport.Check(!document.HasEdits, "all undone");
            for (int i = 0; i < 5; i++) document.Redo();
            TestReport.Check(document.PartTextForTest(Main) == xml, "redone, byte for byte");
        }
        using (DocxWindowedDocument document = sample.Open())
        {
            string text = Texts(document, document.Sections[0].Headers.HeaderDefault);
            TestReport.Check(text == $"ma{Field}{Field}in top|{Field} cell|right cell|in{Field} a control", $"there after a crash ({text})");
            document.SaveEdits();
        }
    }

    /// <summary>
    /// A page break in a header (Word's break character, and its "page break before"): kept, edited beside, taken along by a copy. It starts no page:
    /// LibreOffice flowfrm.cxx SwFlowFrame::IsPageBreak needs IsInDocBody; Word keeps one page too (run 51456381298).
    /// </summary>
    private static void RunBreaks(bool big)
    {
        const string main = "<w:p><w:r><w:t>before</w:t></w:r><w:r><w:br w:type=\"page\"/></w:r><w:r><w:t>after</w:t></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>next</w:t></w:r></w:p>";
        var sample = new Sample("breaks", big);
        WriteSections(sample.Path, big, false, main, "main=m", "");
        using (DocxWindowedDocument document = sample.Open())
        {
            string[] Broken() => document.HeaderFooterForEditing(document.SectionLayoutsForTest()[0].Headers.HeaderDefault).Paragraphs!;
            string before = Broken()[0];
            document.ApplyParagraphEdit(3, new DocxEditHeaderFooter(Main, [Replace(0, 0, 0, 6, "text"), Replace(0, 4, 0, 4, "", "")]));
            TestReport.Check(before.StartsWith("before") && Broken().Length == 3 && Broken()[0] == "text" && Broken()[1].EndsWith("after"), $"big {big}: typed and Enter beside the break ({string.Join("|", Broken())})");
            string xml = document.PartTextForTest(Main)!;
            TestReport.Check(xml.Contains("<w:br w:type=\"page\"/>") && xml.Contains("<w:pageBreakBefore/>"), "both breaks kept");
            document.ApplyParagraphEdit(3, new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.DifferentFirstPage, true));
            document.ApplyParagraphEdit(3, new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.DifferentOddAndEven, true));
            string first = document.PartTextForTest(document.HeaderFooterForEditing(document.SectionLayoutsForTest()[0].Headers.HeaderFirst).PartName)!;
            TestReport.Check(first.Contains("<w:br w:type=\"page\"/>") && first.Contains("<w:pageBreakBefore/>") && document.LiveIndexMatchesFreshScan(out _), "a copy takes them along");
            document.SaveEdits();
        }
        File.Copy(sample.Path, WordFolder($"headers-break-{(big ? "big" : "small")}.docx"), overwrite: true);
    }

    private static string WordFolder(string name)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "headers-word");
        Directory.CreateDirectory(folder);
        return Path.Combine(folder, name);
    }

    /// <summary>Files for real Word and LibreOffice (scripts/word-headers-check.ps1), with what each page's header and footer must show: headers-expected.txt.</summary>
    private static void RunForWord()
    {
        const DocxHeaderFooterSwitch Header = DocxHeaderFooterSwitch.Header, Footer = DocxHeaderFooterSwitch.Footer, FirstPage = DocxHeaderFooterSwitch.DifferentFirstPage, OddEven = DocxHeaderFooterSwitch.DifferentOddAndEven;
        var expected = new List<string>();
        int[] ends = [];      // each section's last block
        void Make(string name, string mainXml, string[] sections, Action<DocxWindowedDocument> edit, params string[] pages)
        {
            string path = WordFolder(name + ".docx");
            WriteSections(path, false, false, mainXml, sections);
            int block = -1;      // the pages' paragraphs, and one that holds the section's properties, but for the last
            ends = sections.Select(section => block += int.Parse(section.Substring(6).Split(' ')[0]) + 1).ToArray();
            ends[ends.Length - 1]--;
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory })) { edit(document); document.SaveEdits(); }
            expected.Add(name + ".docx|" + string.Join("|", pages));
        }
        int BlockOf(int section) => ends[section];
        void Write(DocxWindowedDocument document, int section, Func<WordDocumentHeaderFooterSet, int> of, string text, int length) =>
            document.ApplyParagraphEdit(BlockOf(section), new DocxEditHeaderFooter(document.HeaderFooterForEditing(of(document.SectionLayoutsForTest()[section].Headers)).PartName, [Replace(0, 0, 0, length, text)]));
        void Switch(DocxWindowedDocument document, int section, DocxHeaderFooterSwitch what, bool isOn = true, bool whole = false) => document.ApplyParagraphEdit(BlockOf(section), new DocxSwitchHeaderFooter(what, isOn, whole));

        // three sections with page breaks: A and B on their even pages, a first page of its own in the second, "page n of 11" below
        Make("headers-odd-even", "", ["pages=4 main=headA", "pages=4 main=headB", "pages=3"], document =>
        {
            Switch(document, 0, OddEven);
            Write(document, 0, set => set.HeaderEven, "evenA", 5);
            Switch(document, 1, FirstPage);
            Write(document, 1, set => set.HeaderFirst, "firstB", 5);
            Write(document, 1, set => set.HeaderEven, "evenB", 5);
            Switch(document, 0, Footer, whole: true);
            WordDocumentHeaderFooterSet[] sets = document.SectionLayoutsForTest().Select(layout => layout.Headers).ToArray();
            foreach (int id in sets.SelectMany(set => new[] { set.FooterDefault, set.FooterFirst, set.FooterEven }).Where(id => id > 0).Distinct())
                document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(document.HeaderFooterForEditing(id).PartName,
                    [Replace(0, 0, 0, 0, "foot  of "), new DocxNoteStep(0, new DocxInsertField(9, "NUMPAGES  \\* MERGEFORMAT", "1")), new DocxNoteStep(0, new DocxInsertField(5, "PAGE  \\* MERGEFORMAT", "1"))]));
        }, "headA foot 1 of 11", "evenA foot 2 of 11", "headA foot 3 of 11", "evenA foot 4 of 11", "firstB foot 5 of 11", "evenB foot 6 of 11", "headB foot 7 of 11", "evenB foot 8 of 11", "headB foot 9 of 11", "evenB foot 10 of 11", "headB foot 11 of 11");
        Make("headers-off-in-second", "", ["pages=1 main=headA", "pages=2", "pages=1"], document => Switch(document, 1, Header, isOn: false), "headA", "-", "-", "headA");
        Make("headers-own-in-second", "", ["pages=1 main=headA", "pages=1", "pages=1"], document =>
        {
            document.ApplyParagraphEdit(BlockOf(1), new DocxLinkHeaderFooter(DocxHeaderFooterKind.Default, false, false));
            Write(document, 1, set => set.HeaderDefault, "headB", 5);
        }, "headA", "headB", "headA");
        Make("headers-even-page-start", "", ["pages=1 main=headA", "pages=2 evenPage main=headB"], document =>
        {
            Switch(document, 0, OddEven);
            Write(document, 1, set => set.HeaderEven, "evenB", 5);
        }, "headA", "evenB", "headB");
        // a picture and a text box in the default header, copied for the first and the even pages: no id twice, opened without repair
        const string picture = "<w:p><w:r><w:t>headA</w:t></w:r></w:p>" + Picture + VmlBox;
        Make("headers-drawings", picture, ["pages=3 main=m"], document =>
        {
            Switch(document, 0, FirstPage);
            Switch(document, 0, OddEven);
        }, "headA boxed", "headA boxed", "headA boxed");
        // breaks in a header start no page
        Make("headers-breaks", "<w:p><w:r><w:t>headA</w:t></w:r><w:r><w:br w:type=\"page\"/></w:r><w:r><w:t>firstB</w:t></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>evenB</w:t></w:r></w:p>", ["pages=2 main=m"],
            document => Switch(document, 0, FirstPage), "headA firstB evenB", "headA firstB evenB");
        // ranges over cells, out of a table and into a content control, and a new list over all of it: what is left, each paragraph with its number
        Make("headers-ranges", Plain("headA gone") + Table(Plain("gone") + Plain("goneevenA"), Plain("gone"), Plain(""), Plain("gone"), Plain(""), Plain("firstA gone")) + Plain("gone") + Control(Plain("gonefirstB") + Plain("evenB")) + Plain("headB"),
            ["pages=1 main=m"], document =>
            {
                document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [Replace(7, 6, 9, 4, "")]));
                document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [Replace(3, 0, 5, 2, "")]));
                document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [Replace(0, 5, 2, 4, "")]));
                document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [new DocxNoteStep(0, new DocxParagraphSetFormat(10, new DocxParagraphFormat { List = "number:decimal:%1." }))]));
                TestReport.Check(Short(document.PartTextForTest(Main)!) == "#headA|{#evenA/#/#/#/#/#firstA}|#|<#firstB,#evenB>|#headB", $"the ranges for Word ({Short(document.PartTextForTest(Main)!)})");
            }, "1. headA 2. evenA 3. 4. 5. 6. 7. firstA 8. 9. firstB 10. evenB 11. headB");
        File.WriteAllLines(WordFolder("headers-expected.txt"), expected);
        TestReport.Check(expected.Count == 7, "files for Word and LibreOffice written");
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

        public DocxWindowedDocument Open(DocxEditHistory? history = null)
        {
            DocxWindowedDocument document = DocxWindowedDocument.Open(Path, _policy);
            if (history is not null) document.AdoptEditHistory(history);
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

    /// <summary>A selection in a header, a footer or a note for the clipboard: as one in the body (DocxCellSelectionTest), a field with what the page shows.</summary>
    private static void RunSelectionCopied()
    {
        var sample = new Sample("selection-copied", false);
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyParagraphEdit(3, new DocxEditHeaderFooter(Main, [new DocxNoteStep(0, new DocxParagraphFormatRange(5, 0, 7, new DocxRunFormat { BidiBold = true, SetsApart = true }))]));
            (string text, string html) = document.HeaderFooterSelection(Main, new DocxStorySelection(0, 1, 0, 8));
            string plain = System.Net.WebUtility.HtmlDecode(html);
            TestReport.Check(text == "ain top" && Regex.IsMatch(plain, "<!--StartFragment--><span style=\"[^>]*>ain <span style=\"mso-bidi-font-weight:bold;\">to</span>p</span><!--EndFragment-->"), $"a part of a header's paragraph: its letters, both looks ({text}; {plain})");
            (text, html) = document.HeaderFooterSelection(Main, new DocxStorySelection(0, 5, 2, 5));
            TestReport.Check(text == "top\nleft cell\nright" && Regex.Matches(html, "<p ").Count == 3, $"over its cells: a paragraph for each ({text})");
            (text, html) = document.HeaderFooterSelection(Foot, new DocxStorySelection(0, 0, 0, 10, ShownFields: [["37"]]));
            TestReport.Check(text == "page 37 end" && html.Contains("page 37 end"), $"a page number as its page shows it ({text})");
            TestReport.Check(document.HeaderFooterSelection(Foot, new DocxStorySelection(0, 5, 0, 6)).Text == "1" && document.HeaderFooterSelection(Foot, new DocxStorySelection(0, 6, 0, 10, ShownFields: [["37"]])).Text == " end", "none told: the file's; and one that is not selected");
        }
        string path = Path.Combine(TestReport.OutputDirectory, "package-save", "note-selection-copied.docx");
        const string Note = "<w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> alpha </w:t></w:r><w:r><w:rPr><w:sz w:val=\"30\"/><w:szCs w:val=\"40\"/></w:rPr><w:t>beta</w:t></w:r>";
        DocxNoteEditTest.WritePackage(path, "<w:p><w:r><w:t>one</w:t></w:r><w:r><w:footnoteReference w:id=\"2\"/></w:r></w:p>", $"<w:footnote w:id=\"2\"><w:p>{Note}</w:p><w:p><w:r><w:t>second</w:t></w:r></w:p></w:footnote>");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            (string text, string html) = document.NoteSelection(0, 0, (WordDocumentNoteKind.Footnote, 2), new DocxStorySelection(0, 5, 0, 9));
            TestReport.Check(text == "a be" && Regex.IsMatch(html, "a <span style=\"font-size:15pt;mso-bidi-font-size:20pt;\">be</span></span>"), $"a part of a note's paragraph ({text}; {html})");
            TestReport.Check(document.NoteSelection(0, 0, (WordDocumentNoteKind.Footnote, 2), new DocxStorySelection(0, 7, 1, 3)).Text == "beta\nsec", "over a note's paragraphs");
            bool isRefused = false;
            try { document.NoteSelection(0, 0, (WordDocumentNoteKind.Endnote, 2), new DocxStorySelection(0, 0, 0, 1)); } catch (DocxEditRefusedException) { isRefused = true; }
            TestReport.Check(isRefused, "another note is there by now: refused");
        }
    }

    /// <summary>
    /// An undo (a redo) says where in the header's own text the caret goes, as LibreOffice's (unins.cxx SwUndoInsert::UndoImpl, undobj.cxx SwUndRng::SetPaM, unattr.cxx SwUndoAttr::UndoImpl):
    /// what was typed taken out, where it began; what was deleted back, its end; a look on a range, that range selected.
    /// </summary>
    private static void RunUndoneCaret(bool big)
    {
        var sample = new Sample("undone-caret", big);
        void Check(string what, string undone, string redone, params DocxNoteStep[][] edits)
        {
            using DocxWindowedDocument document = sample.Open();
            for (int i = 0; i < edits.Length; i++) document.ApplyParagraphEdit(20, new DocxEditHeaderFooter(Main, edits[i], ContinuesUndoStep: i > 0));
            static string Of(DocxUndoneChange? change) => change is not { KeepsCaret: true, Caret: { Block: 20 }, SelectedFrom: null } ? "the body's" : change.InStory is not { } at ? "none"
                : $"{(at.From is { } from ? $"{from.Block}:{from.Offset}-" : "")}{at.Caret.Block}:{at.Caret.Offset}";
            document.Undo(out DocxUndoneChange? one);
            document.Redo(out DocxUndoneChange? again);
            TestReport.Check(!document.CanRedo && document.EditSteps(9).Undo.Length == 1 && Of(one) == undone && Of(again) == redone, $"big {big}: {what}: undone {Of(one)}, redone {Of(again)}");
            while (document.CanUndo) document.Undo();
            document.SaveEdits();
        }
        // "main top" | "left cell" | "right cell" | "in a control"
        Check("typed", "0:4", "0:6", [Replace(0, 4, 0, 4, "xy")]);
        Check("typed on, one step", "0:4", "0:7", [Replace(0, 4, 0, 4, "x")], [Replace(0, 5, 0, 5, "y")], [Replace(0, 6, 0, 6, "z")]);
        Check("deleted", "0:4", "0:1", [Replace(0, 1, 0, 4, "")]);
        Check("an Enter", "0:4", "1:0", [Replace(0, 4, 0, 4, "", "")]);
        Check("in a cell", "2:5", "2:8", [Replace(2, 0, 2, 5, "other"), Replace(2, 5, 2, 5, "abc")]);
        Check("bold on a range: selected", "3:3-3:6", "3:3-3:6", [new DocxNoteStep(3, new DocxParagraphFormatRange(3, 3, 6, new DocxRunFormat { Bold = true }))]);
        Check("bold to the text's end", "0:2-0:8", "0:2-0:8", [new DocxNoteStep(0, new DocxParagraphFormatRange(2, 0, int.MaxValue, new DocxRunFormat { Bold = true }))]);
        Check("typed in bold", "0:4", "0:6", [Replace(0, 4, 0, 4, "xy"), new(0, new DocxParagraphFormatRange(4, 0, 6, new DocxRunFormat { Bold = true }))]);
        Check("a field", "0:4", "0:5", [new DocxNoteStep(0, new DocxInsertField(4, "PAGE", "1"))]);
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

    /// <summary>A style the document has not: an empty footer's own, and one put on a header's paragraph, on the command's step; undone, redone, saved, undone past the save, there after a crash.</summary>
    private static void RunStylesBrought(bool big)
    {
        foreach (string way in new[] { "an empty footer", "a header's paragraph styled" })
        {
            var sample = new Sample("styles-" + way.Split(' ').Last(), big);
            WriteSections(sample.Path, big, false, "", "main=a", "");
            bool isFooter = way == "an empty footer";
            string name = isFooter ? "footer" : "heading 2", id = isFooter ? "Footer" : "Heading2";
            DocxParagraphEdit command = isFooter ? new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.Footer, true) : new DocxEditHeaderFooter(Main, [new DocxNoteStep(0, new DocxParagraphSetStyle(0, name))]);
            string Part(DocxWindowedDocument of) => isFooter ? of.PartTextForTest(Foot) ?? "" : of.PartTextForTest(Main)!;
            bool IsThere(DocxWindowedDocument of) => of.HasStyleForTest(id) && Part(of).Contains($"<w:pStyle w:val=\"{id}\"");
            bool IsGone(DocxWindowedDocument of) => !of.HasStyleForTest(id) && !Part(of).Contains($"<w:pStyle w:val=\"{id}\"");
            string problem;
            DocxEditHistory history;
            using (DocxWindowedDocument document = sample.Open())
            {
                int rescans = DocxWindowedDocument.WholeRescansForTest;
                TestReport.Check(!document.HasStyleForTest(id) && document.ApplyParagraphEdit(3, command).Changed && IsThere(document) && document.EditSteps(5).Undo.Length == 1, $"big {big}: {way}: the style \"{name}\" made with it, one step");
                document.Undo();
                TestReport.Check(IsGone(document) && !document.HasEdits, "undone, the style too");
                document.Redo();
                TestReport.Check(IsThere(document) && document.LiveIndexMatchesFreshScan(out problem) && DocxWindowedDocument.WholeRescansForTest == rescans, "redone, the body never scanned again");
                document.FlushJournalToDisk();
            }
            using (DocxWindowedDocument document = sample.Open())
            {
                TestReport.Check(IsThere(document), "there after a crash");
                document.SaveEdits();
                TestReport.Check(sample.Parts()["word/styles.xml"].Contains($"w:val=\"{name}\""), "saved with its style");
                history = document.TakeEditHistory()!;
            }
            using (DocxWindowedDocument document = sample.Open(history))
            {
                document.Undo();
                TestReport.Check(IsGone(document), "undone past the save");
                document.FlushJournalToDisk();
            }
            using (DocxWindowedDocument document = sample.Open())
            {
                TestReport.Check(IsGone(document), "undone after a crash too");
                document.SaveEdits();
            }
            using (DocxWindowedDocument document = sample.Open()) TestReport.Check(IsGone(document), "and once saved");
        }
    }

    /// <summary>What the commands read and scan does not grow with the document.</summary>
    private static void RunCost()
    {
        foreach ((string what, DocxParagraphEdit command) in new (string, DocxParagraphEdit)[]
        {
            ("typing in a header", new DocxEditHeaderFooter(Main, [Replace(0, 0, 0, 0, "x")])), ("header off", new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.Header, false)),
            ("first page on", new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.DifferentFirstPage, true)), ("odd and even on", new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.DifferentOddAndEven, true)),
            ("a header of its own", new DocxLinkHeaderFooter(DocxHeaderFooterKind.Default, false, false)),
        })
        {
            var costs = new List<string>();
            string times = "";
            foreach (int paragraphs in new[] { 1_000, 50_000 })
            {
                var sample = new Sample("cost", big: false);
                string third = "pages=" + paragraphs / 3;
                WriteSections(sample.Path, false, false, "", $"main=a {third}", third, third);
                using DocxWindowedDocument document = sample.Open();
                document.ApplyParagraphEdit(3, new DocxParagraphReplaceText(0, 0, "x"));
                string counts = "";
                void Count(string way, Action make)
                {
                    long scanned = DocxWindowedDocument.BlocksScannedForTest;
                    int rescans = DocxWindowedDocument.WholeRescansForTest;
                    var watch = System.Diagnostics.Stopwatch.StartNew();
                    make();
                    times += $"{watch.Elapsed.TotalMilliseconds:0.0} ";
                    counts += $"{way} {DocxWindowedDocument.BlocksScannedForTest - scanned} blocks, {DocxWindowedDocument.WholeRescansForTest - rescans} scans of the body; ";
                }
                Count("made", () => document.ApplyParagraphEdit(paragraphs / 2, command));
                Count("undone", () => document.Undo());
                Count("redone", () => document.Redo());
                costs.Add(counts);
                times += "| ";
            }
            TestReport.Check(costs[0] == costs[1] && costs[0].Split(new[] { " 0 scans of the body" }, StringSplitOptions.None).Length == 4, $"{what}: the same in 1,000 and 50,000 paragraphs: {costs[0]}{(costs[0] == costs[1] ? "" : costs[1])}({times}ms)");
        }
    }

    /// <summary>A document of many sections: a command in one of them, and in all.</summary>
    private static void RunManySections()
    {
        var sample = new Sample("many-sections", big: false);
        WriteSections(sample.Path, false, false, "", Enumerable.Range(0, 2000).Select(i => i % 2 == 0 ? "pages=2 main=a" : "pages=2").ToArray());
        using DocxWindowedDocument document = sample.Open();
        document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "x"));
        string times = "", problem = "";
        bool isRight = true;
        foreach (DocxSwitchHeaderFooter command in new[] { new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.Footer, true), new DocxSwitchHeaderFooter(DocxHeaderFooterSwitch.Footer, true, IsWholeDocument: true) })
        {
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            var watch = System.Diagnostics.Stopwatch.StartNew();
            document.ApplyParagraphEdit(3000, command);
            times += $"{(command.IsWholeDocument ? "all" : "one")} {watch.ElapsedMilliseconds} ms, ";
            isRight &= document.LiveIndexMatchesFreshScan(out problem);
            watch.Restart();
            document.Undo();
            times += $"undone {watch.ElapsedMilliseconds} ms; ";
            isRight &= document.LiveIndexMatchesFreshScan(out problem) && DocxWindowedDocument.WholeRescansForTest == rescans;
        }
        TestReport.Check(isRight, $"2,000 sections, a footer put on: {times}{problem}");
    }

    // ---- Ranges over cells and content controls, lists ----

    private static string Plain(string text) => $"<w:p><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";
    private static string Cell(string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc>";
    private static string Table(params string[] cells) => "<w:tbl><w:tblPr><w:tblW w:w=\"8000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid>"
        + string.Concat(Enumerable.Range(0, cells.Length / 2).Select(row => $"<w:tr>{Cell(cells[row * 2])}{Cell(cells[row * 2 + 1])}</w:tr>")) + "</w:tbl>";
    private static string Control(string content) => $"<w:sdt><w:sdtPr><w:id w:val=\"77\"/><w:tag w:val=\"T\"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>";

    /// <summary>The document scripts/word-header-ranges-probe.ps1 asks Word about: paragraphs 0 first, 1-2 a cell, 3-5 a cell each, 6 middle, 7-9 in a control, 10 last.</summary>
    private static readonly string Blocks = Plain("first") + Table(Plain("a one") + Plain("a two"), Plain("b one"), Plain("c one"), Plain("d one")) + Plain("middle") + Control(Plain("k one") + Plain("k two") + Plain("k three")) + Plain("last");
    private const string BlocksShort = "first|{a one,a two/b one/c one/d one}|middle|<k one,k two,k three>|last";

    /// <summary>A header's blocks: "|" between two, a table {cell/cell}, a control &lt;...&gt;, "," between two paragraphs in one; a list item "#", bold "*" (a run, or the paragraph's mark), centred "^", a bookmark's ends "[" and "]".</summary>
    private static string Short(string xml)
    {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        string Of(XElement one) => one.Name.LocalName switch
        {
            "tbl" => "{" + string.Join("/", one.Elements(w + "tr").Elements(w + "tc").Select(cell => Inside(cell))) + "}",
            "sdt" => "<" + Inside(one.Element(w + "sdtContent")!) + ">",
            "bookmarkStart" => "[", "bookmarkEnd" => "]",
            _ => (one.Element(w + "pPr")?.Element(w + "numPr") is null ? "" : "#") + (one.Element(w + "pPr")?.Element(w + "jc") is null ? "" : "^")
                + string.Concat(one.Descendants().Where(inner => inner.Name.LocalName is "t" or "b" or "bookmarkStart" or "bookmarkEnd" or "instrText").Select(inner => inner.Name.LocalName switch
                    { "b" => "*", "bookmarkStart" => "[", "bookmarkEnd" => "]", "instrText" => "(" + inner.Value.Trim() + ")", _ => inner.Value })),
        };
        string Inside(XElement parent) => string.Join(",", parent.Elements().Where(one => one.Name.LocalName is "p" or "tbl" or "sdt").Select(Of));
        return string.Join("|", XElement.Parse(xml).Elements().Select(Of));
    }

    /// <summary>One edit of a header made of <paramref name="blocks"/>: what it becomes, undone, redone, the page's paragraphs counted as the file's.</summary>
    private static void OneEdit(string blocks, string what, string expected, params DocxNoteStep[] steps)
    {
        var sample = new Sample("one-range", false);
        WriteSections(sample.Path, false, false, blocks, "main=m");
        using DocxWindowedDocument document = sample.Open();
        string before = document.PartTextForTest(Main) ?? sample.Parts()[Main], made;
        try { document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, steps)); made = Short(document.PartTextForTest(Main) ?? before); }
        catch (DocxEditRefusedException exception) { made = "refused: " + exception.Message; }
        bool isBack = true;
        if (document.CanUndo)
        {
            string after = document.PartTextForTest(Main)!;
            document.Undo();
            isBack = !document.HasEdits && Short(document.PartTextForTest(Main) ?? before) == Short(before);
            document.Redo();
            isBack &= document.PartTextForTest(Main) == after && document.EditSteps(5).Undo.Length == 1;
        }
        TestReport.Check(made == expected && isBack, $"{what}{(made == expected ? isBack ? "" : ": not undone and redone alike" : $": {made}, expected {expected}")}");
    }

    /// <summary>
    /// A range over cells, into and out of a table, over an end of a content control. As in the body: covered cells are emptied and stay, a table taken whole goes; the paragraphs on both sides of a
    /// control's end are not joined, as Word leaves them (LibreOffice has a control in each paragraph of its own and joins them).
    /// </summary>
    private static void RunRanges()
    {
        TestReport.Check(Short($"<w:hdr {W}>{Blocks}</w:hdr>") == BlocksShort, "the header the ranges are in");
        foreach ((int from, int at, int to, int end, string deleted, string? typed) in new (int, int, int, int, string, string?)[]
        {
            (1, 3, 3, 3, "first|{//c one/d one}|middle|<k one,k two,k three>|last", "first|{/Q/c one/d one}|middle|<k one,k two,k three>|last"),
            (3, 3, 4, 3, "first|{///}|middle|<k one,k two,k three>|last", null),
            (1, 0, 5, 5, "first|{///}|middle|<k one,k two,k three>|last", "first|{///Q}|middle|<k one,k two,k three>|last"),
            (0, 2, 2, 3, "fi|{wo/b one/c one/d one}|middle|<k one,k two,k three>|last", "fiQ|{wo/b one/c one/d one}|middle|<k one,k two,k three>|last"),
            (0, 2, 4, 3, "fi|{//ne/d one}|middle|<k one,k two,k three>|last", null),
            (3, 3, 6, 3, "first|{a one,a two/b o//}|dle|<k one,k two,k three>|last", "first|{a one,a two/b oQ//}|dle|<k one,k two,k three>|last"),
            (0, 2, 6, 3, "fidle|<k one,k two,k three>|last", "fiQdle|<k one,k two,k three>|last"),
            (1, 0, 6, 3, "first|dle|<k one,k two,k three>|last", "first|Qdle|<k one,k two,k three>|last"),
            (0, 5, 5, 5, "first|middle|<k one,k two,k three>|last", "firstQ|middle|<k one,k two,k three>|last"),
            (0, 2, 10, 2, "fist", "fiQst"),
            (6, 3, 7, 3, "first|{a one,a two/b one/c one/d one}|mid|<ne,k two,k three>|last", "first|{a one,a two/b one/c one/d one}|midQ|<ne,k two,k three>|last"),
            (6, 3, 8, 3, "first|{a one,a two/b one/c one/d one}|mid|<wo,k three>|last", null),
            (8, 3, 10, 2, "first|{a one,a two/b one/c one/d one}|middle|<k one,k t>|st", "first|{a one,a two/b one/c one/d one}|middle|<k one,k tQ>|st"),
            (9, 4, 10, 2, "first|{a one,a two/b one/c one/d one}|middle|<k one,k two,k th>|st", null),
            (6, 3, 10, 2, "first|{a one,a two/b one/c one/d one}|midst", "first|{a one,a two/b one/c one/d one}|midQst"),
            (7, 3, 9, 4, "first|{a one,a two/b one/c one/d one}|middle|<k oree>|last", null),
            (5, 3, 8, 3, "first|{a one,a two/b one/c one/d o}||<wo,k three>|last", null),
        })
        {
            OneEdit(Blocks, $"from {from}:{at} to {to}:{end} deleted", deleted, Replace(from, at, to, end, ""));
            if (typed is not null) OneEdit(Blocks, "and typed over", typed, Replace(from, at, to, end, "Q"));
        }
        OneEdit(Blocks, "two lines over cells: into each", "first|{Q,R/Q,R/c one/d one}|middle|<k one,k two,k three>|last", Replace(1, 3, 3, 3, "Q", "R"));
        DocxPastedTable cells = DocxPastedCellsTest.Small;      // (bold 1, 2 / 3 and 33, 4)
        OneEdit(Blocks, "copied cells from a caret on, a row added", "first|{a one,a two/b one/*1/2/3,33/4}|middle|<k one,k two,k three>|last", new DocxNoteStep(4, new DocxPasteTable(0, 4, 0, cells)));
        OneEdit(Blocks, "over selected cells", "first|{*1/b one/3,33/d one}|middle|<k one,k two,k three>|last", new DocxNoteStep(1, new DocxPasteTable(0, 4, 2, cells)));
        OneEdit(Blocks, "in a cell's second paragraph, a table of its own", "first|{a one,a,{*1/2/3,33/4}, two/b one/c one/d one}|middle|<k one,k two,k three>|last", new DocxNoteStep(2, new DocxPasteTable(1, 2, 1, cells)));
        OneEdit(Blocks, "outside a table: not yet", "refused: Cells are pasted this way only inside one table.", new DocxNoteStep(0, new DocxPasteTable(1, 0, 1, cells)));
        OneEdit(Blocks, "a page number over cells", "first|{/(PAGE)1/c one/d one}|middle|<k one,k two,k three>|last", new DocxNoteStep(1, new DocxInsertField(3, "PAGE", "1", 3, 3)));
        string held = Control(Plain("k") + Table(Plain("a"), Plain("b"), Plain("c"), Plain("d"), Plain("e"), Plain("f")));      // (paragraphs 0 k, 1-6 the cells)
        OneEdit(held, "a column of a table in a control deleted", "<k,{a//c//e/}>", Replace(2, 0, 6, 1, ""));
        OneEdit(held, "and bold", "<k,{a/**b/c/**d/e/**f}>", new DocxNoteStep(2, new DocxParagraphFormatRange(0, 6, 1, new DocxRunFormat { Bold = true })));
        OneEdit(Blocks, "bold from a cell into the control", "first|{a one,a two/b one/c one/*d *one}|**middle|<**k one,*k two,k three>|last", new DocxNoteStep(5, new DocxParagraphFormatRange(2, 8, 5, new DocxRunFormat { Bold = true })));
        OneEdit(Blocks, "centred from the first into the control", "^first|{^a one,^a two/^b one/^c one/^d one}|^middle|<^k one,k two,k three>|last", new DocxNoteStep(0, new DocxParagraphSetFormat(7, new DocxParagraphFormat { Alignment = "center" })));
    }

    /// <summary>What stands between the paragraphs of a range: marks with an end outside stay, fields whole or not, content that is no paragraph; a place outside a paragraph.</summary>
    private static void RunRangeEdges()
    {
        const string Start = "<w:bookmarkStart w:id=\"5\" w:name=\"b\"/>", End = "<w:bookmarkEnd w:id=\"5\"/>";
        const string Begin = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> TITLE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", Ends = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        static string Q(string content) => $"<w:p>{content}</w:p>";
        static string R(string text) => $"<w:r><w:t>{text}</w:t></w:r>";
        OneEdit(Plain("one") + Table(Q(Start + R("a")), Plain("b")) + Q(R("two") + End) + Plain("z"), "a bookmark that begins in a table taken whole stays", "o[wo]|z", Replace(0, 1, 3, 1, ""));
        OneEdit(Plain("one") + Table(Q(Start + R("a") + End), Plain("b")) + Plain("two"), "one all in it goes", "owo", Replace(0, 1, 3, 1, ""));
        OneEdit(Plain("one") + Start + Plain("mid") + End + Plain("two"), "one between the paragraphs goes with its text", "owo", Replace(0, 1, 2, 1, ""));
        OneEdit(Plain("one") + Control(Q(Begin + R("t") + Ends)) + Plain("two"), "a control with a whole field goes", "owo", Replace(0, 1, 2, 1, ""));
        OneEdit(Plain("one") + Control(Q(R("k") + Begin + R("t"))) + Q(R("u") + Ends + R("two")), "one with half a field: refused",
            "refused: A field that begins in a paragraph before ends here.", Replace(0, 1, 2, 1, ""));
        OneEdit(Plain("one") + Control(Q(R("k") + Begin.Replace(" TITLE ", " HYPERLINK \"https://example.com\" ") + R("t"))) + Q(R("u") + Ends) + Plain("two"), "half a link's field, the other half between: refused",
            "refused: A table or content control holding one end of a field is not deleted: the field's other end would stay.", Replace(0, 1, 3, 1, ""));
        OneEdit(Plain("one") + "<w:customXml w:element=\"e\">" + Plain("x") + "</w:customXml>" + Plain("two"), "content of another kind between: refused",
            "refused: Content that is not a paragraph lies in the range: it is not replaced.", Replace(0, 1, 2, 1, ""));
        OneEdit(Table(Plain("a"), Plain("b")) + Table(Plain("c"), Plain("d")) + Plain("z"), "tables only: a paragraph stays in their place", "Q|z", Replace(0, 0, 3, 1, "Q"));
        OneEdit(Plain("one") + Table(Plain("a") + Table(Plain("n"), Plain("m")) + Plain("e"), Plain("b")) + Plain("two"), "a table in a cell: its cells emptied, as in the body",
            "one|{a,{/},/b}|two", Replace(1, 1, 4, 1, ""));
        OneEdit(Plain("one") + Control(Table(Plain("a"), Plain("b"))) + Plain("two"), "a table alone in a control the range begins in: emptied", "one|<{/}>|wo", Replace(1, 0, 3, 1, ""));
        var sample = new Sample("range-edges", false);
        WriteSections(sample.Path, false, false, Blocks, "main=m");
        using DocxWindowedDocument document = sample.Open();
        TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [Replace(0, 9, 3, 1, "")]))) && Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [Replace(0, 1, 3, 9, "")])))
            && !document.HasEdits, "a place outside the paragraph is refused, nothing changed");
    }

    private static void Rewrite(string path, string part, Func<string, string> change)
    {
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Update);
        string text;
        using (var reader = new StreamReader(zip.GetEntry(part)!.Open())) text = reader.ReadToEnd();
        zip.GetEntry(part)!.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(part).Open(), new UTF8Encoding(false));
        writer.Write(change(text));
    }

    /// <summary>
    /// Enter at the end of a paragraph whose style names another for what follows, in the body, a header, a cell and a content control of it, and a footnote: the next style, the direct
    /// properties kept (LibreOffice: one function for all, ndtxt.cxx SwTextNode::SplitContentNode, MakeNewTextNode); inside the text the same style. The same after a crash.
    /// </summary>
    private static void RunNextStyle()
    {
        static string Titled(string text) => $"<w:p><w:pPr><w:pStyle w:val=\"Q\"/><w:jc w:val=\"center\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        static string Made(string xml) => string.Join(" ", System.Text.RegularExpressions.Regex.Matches(xml, "<w:p>.*?</w:p>").Cast<System.Text.RegularExpressions.Match>().Select(one =>
            (System.Text.RegularExpressions.Regex.Match(one.Value, "<w:pStyle w:val=\"([^\"]+)\"") is { Success: true } id ? id.Groups[1].Value : "-") + (one.Value.Contains("<w:jc ") ? "^" : "") + string.Concat(DocxRunEditor.RunTexts(one.Value))));
        var sample = new Sample("next-style", false);
        WriteSections(sample.Path, false, false, Titled("top") + Table(Titled("cell"), Plain("x")) + Control(Titled("kept")) + Titled("last"), "main=m");
        Rewrite(sample.Path, "word/document.xml", text => text.Replace("<w:body>", "<w:body>" + Titled("body")));
        Rewrite(sample.Path, "word/styles.xml", text => text.Replace("</w:styles>", "<w:style w:type=\"paragraph\" w:styleId=\"Q\"><w:name w:val=\"Question\"/><w:next w:val=\"A\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"A\"><w:name w:val=\"Answer\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"N\"><w:name w:val=\"footnote text\"/><w:next w:val=\"A\"/></w:style></w:styles>"));
        string header;
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(4, 0, 4, ["", ""]));
            TestReport.Check(Made(document.BlockXmlForTest(0) + document.BlockXmlForTest(1)) == "Q^body A^", "Enter at a title's end in the body: the next style");
            document.Undo();
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [Replace(4, 4, 4, 4, "", ""), Replace(3, 4, 3, 4, "", ""), Replace(1, 4, 1, 4, "one", "two"), Replace(0, 1, 0, 1, "", "")]));
            header = document.PartTextForTest(Main)!;
            TestReport.Check(Made(header) == "Q^t Q^op Q^cellone A^two -x Q^kept A^ Q^last A^", $"in a header, a cell and a control the same, inside a title two titles ({Made(header)})");
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [Replace(0, 0, 2, 7, "z", "")]));
            TestReport.Check(Made(document.PartTextForTest(Main)!).StartsWith("Q^z A^ Q^ A^two -x", StringComparison.Ordinal), $"typed over from before a table into its cell's end ({Made(document.PartTextForTest(Main)!)})");
            document.Undo();
            document.ApplyParagraphEdit(0, new DocxParagraphInsertNote(4, WordDocumentNoteKind.Footnote));
            document.ApplyParagraphEdit(0, new DocxParagraphEditNote(0, [new DocxNoteStep(0, new DocxParagraphReplaceRange(0, 0, 0, ["n"])), new DocxNoteStep(0, new DocxParagraphReplaceRange(2, 0, 2, ["", ""]))]));
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument document = sample.Open())
        {
            TestReport.Check(document.PartTextForTest(Main) == header, "the same after a crash");
            document.SaveEdits();
        }
        string note = Made(sample.Parts()["word/footnotes.xml"]);
        TestReport.Check(note.EndsWith("Nn  A", StringComparison.Ordinal), $"in a footnote too, at the end of its text and the space after its mark ({note})");
    }

    /// <summary>
    /// The same blocks in a header and in the body (no content control: the body's ranges do not end in one yet), every range between two of their paragraphs from the start, the middle and the
    /// end of each, deleted, typed over and made bold: the same blocks in both, but for what the body holds after them.
    /// </summary>
    private static void RunRangesAsInTheBody()
    {
        string blocks = Plain("first") + Table(Plain("a one") + Plain("a two"), Plain("b one"), Plain("c one"), "<w:p/>") + Plain("middle") + Table(Plain("e one"), Plain("f one")) + Plain("last");
        (int Block, int Start, int Length)[] places = [(0, 0, 5), (1, 0, 5), (1, 6, 5), (1, 12, 5), (1, 18, 5), (1, 24, 0), (2, 0, 6), (3, 0, 5), (3, 6, 5), (4, 0, 4)];
        var sample = new Sample("as-body", false);
        WriteSections(sample.Path, false, false, blocks, "main=m");
        Rewrite(sample.Path, "word/document.xml", text => text.Replace("<w:body>", "<w:body>" + blocks));
        using DocxWindowedDocument document = sample.Open();
        string Body(int added) => Short($"<w:body {W}>{string.Concat(Enumerable.Range(0, 5 + added).Select(document.BlockXmlForTest))}</w:body>");
        int compared = 0;
        var wrong = new List<string>();
        void Compare(string what, int from, int at, int to, int end, Func<int, int, int, DocxParagraphEdit> edit)
        {
            int count = document.BlockCount;
            string Made(Action act, Func<string> read) { try { act(); } catch (DocxEditRefusedException) { return "refused"; } string made = read(); if (document.CanUndo) document.Undo(); return made; }
            string body = Made(() => document.ApplyParagraphEdit(places[from].Block, edit(places[from].Start + at, places[to].Block, places[to].Start + end)), () => Body(document.BlockCount - count));
            string header = Made(() => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [new DocxNoteStep(from, edit(at, to, end))])), () => Short(document.PartTextForTest(Main) ?? $"<w:hdr {W}>{blocks}</w:hdr>"));
            compared++;
            if (body != header) wrong.Add($"{what} {from}:{at}-{to}:{end}: header {header}, body {body}");
        }
        for (int from = 0; from < places.Length; from++)
            for (int to = from; to < places.Length; to++)
                foreach (int at in new[] { 0, places[from].Length / 2, places[from].Length }.Distinct())
                    foreach (int end in new[] { 0, places[to].Length / 2, places[to].Length }.Distinct())
                    {
                        if (from == to && end < at) continue;
                        Compare("deleted", from, at, to, end, (offset, block, endOffset) => new DocxParagraphReplaceRange(offset, block, endOffset, [""]));
                        Compare("typed over", from, at, to, end, (offset, block, endOffset) => new DocxParagraphReplaceRange(offset, block, endOffset, ["Q", "R"]));
                        if (from < to || end > at) Compare("bold", from, at, to, end, (offset, block, endOffset) => new DocxParagraphFormatRange(offset, block, endOffset, new DocxRunFormat { Bold = true }));
                    }
        TestReport.Check(wrong.Count == 0, $"{compared} ranges alike in a header and in the body{(wrong.Count == 0 ? "" : $", {wrong.Count} not: {string.Join("; ", wrong.Take(12))}")}");
    }

    /// <summary>A new list in a header: drawn, one step with its definition and style, continued by the next paragraph, there after a crash and in the saved file; in cells too, as in the body.</summary>
    private static void RunLists(bool big)
    {
        var sample = new Sample("lists", big);
        WriteSections(sample.Path, big, false, Plain("1. one") + Plain("two") + Table(Plain("a"), Plain("b")) + Plain("three"), "main=m");
        static DocxNoteStep List(int from, int to, string? list, int marker = 0) => new(from, new DocxParagraphSetFormat(to, new DocxParagraphFormat { List = list, DeleteTextStart = marker }));
        string text;
        using (DocxWindowedDocument document = sample.Open())
        {
            int id = document.Sections[0].Headers.HeaderDefault;
            string Drawn() => System.Text.RegularExpressions.Regex.Replace(document.RenderHeaderFooter(id)!.Html, "<[^>]*>", "|");
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [List(0, 0, "number:decimal:%1.", 3)]));
            TestReport.Check(Short(document.PartTextForTest(Main)!) == "#one|two|{a/b}|three" && Drawn().Contains("1."), $"big {big}: a marker typed becomes a numbered item ({Drawn()})");
            // pressed as a button: by every paragraph of the range, those in cells too, as in the body (LibreOffice ednumber.cxx SwEditShell::SelectionHasNumber)
            string before = Short(document.PartTextForTest(Main)!);
            void Pressed(int from, int to, string wanted)
            {
                document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [new DocxNoteStep(from, new DocxParagraphSetFormat(to, new DocxParagraphFormat { List = "number:decimal:%1.", Toggle = "number" }))]));
                TestReport.Check(Short(document.PartTextForTest(Main)!) == wanted, $"big {big}: numbers pressed on {from} to {to}: {Short(document.PartTextForTest(Main)!)} (wanted {wanted})");
            }
            Pressed(0, 2, "#one|#two|{#a/b}|three");
            Pressed(0, 2, "one|two|{a/b}|three");
            document.Undo(); document.Undo();
            TestReport.Check(Short(document.PartTextForTest(Main)!) == before, $"big {big}: undone: {Short(document.PartTextForTest(Main)!)}");
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [List(1, 4, "number:decimal:%1.")]));
            text = document.PartTextForTest(Main)!;
            string[] numbers = [.. System.Text.RegularExpressions.Regex.Matches(text, "<w:numId w:val=\"(\\d+)\"").Cast<System.Text.RegularExpressions.Match>().Select(match => match.Groups[1].Value)];
            TestReport.Check(Short(text) == "#one|#two|{#a/#b}|#three" && numbers.Length == 5 && numbers.Distinct().Count() == 1 && Drawn().Contains("5."), $"the next ones go on in its list, those in cells too ({Drawn()})");
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [List(2, 3, "bullet:\u2022")]));
            string cells = Drawn();
            document.Undo();
            TestReport.Check(cells.Contains("\u2022") && cells.Contains("3.") && !cells.Contains("4.") && document.PartTextForTest(Main) == text, $"in cells alone: another list there, the numbers after them go on ({cells})");
            TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [List(0, 0, "bullet:\u2022"), Replace(0, 0, 0, 0, "x")]))) && document.PartTextForTest(Main) == text, "and with a step after it");
            document.Undo(); document.Undo();
            TestReport.Check(!document.HasEdits && !Drawn().Contains("3.|"), "undone in two steps");
            document.Redo(); document.Redo();
            TestReport.Check(document.PartTextForTest(Main) == text, "redone");
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument document = sample.Open())
        {
            TestReport.Check(document.PartTextForTest(Main) == text, "there after a crash");
            document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(Main, [List(1, 1, "none")]));
            TestReport.Check(Short(document.PartTextForTest(Main)!) == "#one|two|{#a/#b}|#three", "one taken out of the list");
            document.SaveEdits();
        }
        Dictionary<string, string> saved = sample.Parts();
        string number = System.Text.RegularExpressions.Regex.Match(saved[Main], "<w:numId w:val=\"(\\d+)\"").Groups[1].Value;
        TestReport.Check(number.Length > 0 && saved.TryGetValue("word/numbering.xml", out string? lists) && lists.Contains($"<w:num w:numId=\"{number}\"") && saved["word/styles.xml"].Contains("\"List Paragraph\"")
            && saved["[Content_Types].xml"].Contains("/word/numbering.xml") && saved["word/_rels/document.xml.rels"].Contains("numbering.xml"), "saved with its definition and the style of its paragraphs");
        using (DocxWindowedDocument document = sample.Open())
            TestReport.Check(document.RenderHeaderFooter(document.Sections[0].Headers.HeaderDefault)!.Html.Contains("2."), "and drawn when read back");
    }

    private static void RunRefused(bool big)
    {
        var sample = new Sample("refused", big);
        using DocxWindowedDocument document = sample.Open();
        TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter("word/header9.xml", [Replace(0, 0, 0, 0, "x")]))), $"big {big}: a part no section shows is refused");
        TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(0, new DocxEditHeaderFooter(First, [Replace(0, 0, 0, 0, "x"), Replace(5, 0, 5, 0, "x")]))), "a paragraph it does not have is refused");
        TestReport.Check(!document.HasEdits && !document.CanUndo, "and nothing is changed, the step before the refused one neither");
    }
}
