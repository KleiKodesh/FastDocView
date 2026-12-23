using System.IO.Compression;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Restart at 1, set the number, continue the previous list. The expected lists and numbers are Word's own (scripts/word-indent-probe.ps1
/// -Part numbers); scripts/word-list-check.ps1 asks Word for the numbers of the files saved here.
/// </summary>
internal static class DocxListNumberingTest
{
    private static readonly WordIndexPolicy Policy = new() { ForcedMode = WordIndexMode.InMemory };
    private static int _files;

    /// <summary>Lists 4 and 5 (nine levels each), 41 a restarted one of 4's, 6 bullets.</summary>
    private static string Numbering()
    {
        string Levels(bool bullet) => string.Concat(Enumerable.Range(0, 9).Select(level => $"<w:lvl w:ilvl=\"{level}\"><w:start w:val=\"1\"/><w:numFmt w:val=\"{(bullet ? "bullet" : new[] { "decimal", "lowerLetter", "lowerRoman" }[level % 3])}\"/><w:lvlText w:val=\"{(bullet ? "•" : $"%{level + 1}.")}\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"{720 * (level + 1)}\" w:hanging=\"360\"/></w:pPr></w:lvl>"));
        string Abstract(int id, bool bullet = false) => $"<w:abstractNum w:abstractNumId=\"{id}\"><w:nsid w:val=\"1A2B3C0{id}\"/><w:multiLevelType w:val=\"hybridMultilevel\"/><w:tmpl w:val=\"5D6E7F0{id}\"/>{Levels(bullet)}</w:abstractNum>";
        string Num(int id) => $"<w:num w:numId=\"{id}\"><w:abstractNumId w:val=\"{id}\"/></w:num>";
        return Abstract(4) + Abstract(5) + Abstract(6, bullet: true) + Num(4) + Num(5) + Num(6)
            + "<w:num w:numId=\"41\"><w:abstractNumId w:val=\"4\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"1\"/></w:lvlOverride></w:num>";
    }

    private const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
        + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"LN\"><w:name w:val=\"LN\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr></w:style>"
        + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"LI\"><w:name w:val=\"LI\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr><w:ind w:left=\"2500\"/></w:pPr></w:style>";

    /// <summary>"4", "4.1" (list.level), "-" plain, "T" plain with an item of list 4 in its text box, "E" the same with an empty w:pPr, "LN" a style that names list 4, "[ 4 4 ]" one row's cells.</summary>
    private static string Body(string spec)
    {
        static string P(string item)
        {
            if (item == "-") return "<w:p><w:r><w:t>plain</w:t></w:r></w:p>";
            if (item == "T") return $"<w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:shape style=\"width:100pt;height:40pt\"><v:textbox><w:txbxContent>{P("4")}</w:txbxContent></v:textbox></v:shape></w:pict></w:r><w:r><w:t>plain</w:t></w:r></w:p>";
            if (item == "E") return "<w:p><w:pPr/>" + P("T").Substring("<w:p>".Length);
            if (item[0] == 'L') return $"<w:p><w:pPr><w:pStyle w:val=\"{item}\"/></w:pPr><w:r><w:t>item</w:t></w:r></w:p>";
            string[] parts = item.Split('.');
            return $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{(parts.Length > 1 ? parts[1] : "0")}\"/><w:numId w:val=\"{parts[0]}\"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>";
        }
        return string.Concat(Regex.Matches(spec, @"\[[^\]]*\]|\S+").Cast<Match>().Select(match => match.Value[0] != '[' ? P(match.Value)
            : "<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid>" + string.Concat(Items(match.Value).Select(_ => "<w:gridCol w:w=\"2000\"/>")) + "</w:tblGrid><w:tr>"
              + string.Concat(Items(match.Value).Select(item => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{P(item)}</w:tc>")) + "</w:tr></w:tbl>")) + "<w:p/>";
        static string[] Items(string cells) => cells.Trim('[', ']').Split([' '], StringSplitOptions.RemoveEmptyEntries);
    }

    private static DocxWindowedDocument Open(string path)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, Policy);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static string Write(string body, string? name = null) => DocxFormatEditTest.WritePackage(name ?? $"list-numbers-{_files++}-v1.docx", Styles, body, Numbering());

    private static void Set(DocxWindowedDocument document, int first, int last, string list) =>
        document.ApplyParagraphEdit(first, new DocxParagraphSetFormat(last, new DocxParagraphFormat { List = list }));

    private static string Label(DocxWindowedDocument document, int block)
    {
        while (document.FoldListNumbering(100)) { }
        return Regex.Match(document.RenderBlocks(block, 1)[0].Html, "class=\"list-marker[^>]*>(?:<[^>]*>)*([^<]*)").Groups[1].Value.Trim();
    }

    /// <summary>Each paragraph's number and list ("1.4": number 1. of list 4, "a.4.1" level 1), a table's cells without their numbers.</summary>
    private static string Lists(DocxWindowedDocument document, int blocks) => string.Join(" ", Enumerable.Range(0, blocks).Select(block =>
    {
        string xml = document.BlockXml(block);
        IEnumerable<string> lists = Regex.Matches(xml, "<w:p[ >].*?</w:p>").Cast<Match>().Select(p => Regex.Match(p.Value, "<w:numId w:val=\"(\\d+)\"").Groups[1].Value is { Length: > 0 } id
            ? id + (Regex.Match(p.Value, "<w:ilvl w:val=\"([1-9])\"").Groups[1].Value is { Length: > 0 } level ? "." + level : "") : p.Value.Contains("w:pStyle") ? "style" : "-");
        return xml.StartsWith("<w:tbl", StringComparison.Ordinal) ? "[" + string.Join(" ", lists) + "]" : lists.First() == "-" ? "-" : Label(document, block) + lists.First();
    }));

    public static void Run()
    {
        TestReport.Step("Docx list numbering: restart, set the number, continue the previous list");
        RunWordCases();
        RunUndoSaveChecks();
        RunStyleChecks();
        RunRefusals();
        RunTextBoxChecks();
        RunDefaultStyleChecks();
        RunJournalChecks();
        RunListParagraphChecks();
        RunMixedRangeChecks();
        File.WriteAllLines(Path.Combine(Path.GetDirectoryName(_expectedFolder)!, "list-numbers-expected.txt"), Expected);
    }

    /// <summary>For scripts/word-list-check.ps1: each saved file and the number of each paragraph outside a table ("-": none).</summary>
    private static readonly List<string> Expected = [];
    private static string _expectedFolder = "";
    private static void ExpectInWord(string path, IEnumerable<string> labels)
    {
        _expectedFolder = path;
        Expected.Add(Path.GetFileName(path) + "|" + string.Join("|", labels.Select(label => label.Length == 0 ? "-" : label)));
    }

    private static string Properties(DocxWindowedDocument document, int block) =>
        Regex.Match(document.BlockXml(block), "<w:pPr>(.*?)</w:pPr>").Groups[1].Value.Replace("w:", "").Replace("\"", "");

    /// <summary>
    /// The style List Paragraph: given with a list to paragraphs of the default style, taken off with it (Word, scripts/word-indent-probe.ps1
    /// -Part more and numbers). Each paragraph's text names the indents Word must show (scripts/word-indent-check.ps1).
    /// </summary>
    private static void RunListParagraphChecks()
    {
        const string Level = "left 720 right 0 first -360";
        static string P(string pPr, string text) => $"<w:p>{(pPr.Length == 0 ? "" : $"<w:pPr>{pPr}</w:pPr>")}<w:r><w:t>{text}</w:t></w:r></w:p>";
        // the document's own style, East Asian Word's: units the level does not turn off
        const string Own = "<w:style w:type=\"paragraph\" w:styleId=\"a3\"><w:name w:val=\"List Paragraph\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:ind w:left=\"720\" w:firstLineChars=\"200\" w:firstLine=\"420\"/><w:contextualSpacing/></w:pPr></w:style>";
        string body = P("", Level) + P("<w:pStyle w:val=\"Normal\"/>", Level) + P("<w:pStyle w:val=\"X\"/>", Level) + P("<w:ind w:left=\"1000\"/>", "left 1360 right 0 first -360") + "<w:p/>";
        foreach ((string name, string styles, string id, string units) in new[] { ("list-paragraph-v1.docx", Styles, "ListParagraph", ""), ("list-paragraph-own-v1.docx", Styles + Own, "a3", "<ind hangingChars=0/>") })
        {
            string path = DocxFormatEditTest.WritePackage(name, styles + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"X\"><w:name w:val=\"X\"/></w:style>", body, Numbering());
            string made;
            using (DocxWindowedDocument document = Open(path))
            {
                string All() => string.Join(" ", Enumerable.Range(0, 4).Select(document.BlockXml));
                string before = All();
                document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(3, new DocxParagraphFormat { List = "number:decimal:%1." }));
                string num = "<numPr><ilvl val=0/><numId val=42/></numPr>", style = $"<pStyle val={id}/>";
                made = All();
                TestReport.Check(Properties(document, 0) == style + num + units && Properties(document, 1) == style + num + units && Properties(document, 2) == "<pStyle val=X/>" + num
                                 && Properties(document, 3).StartsWith(style + num + "<ind left=1360", StringComparison.Ordinal), $"{name}: the default style's paragraphs get it, another's do not: {string.Join(" ; ", Enumerable.Range(0, 4).Select(block => Properties(document, block)))}");
                document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(3, new DocxParagraphFormat { List = "bullet:•" }));
                TestReport.Check(Properties(document, 0).StartsWith(style, StringComparison.Ordinal), "another list: it stays");
                document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(3, new DocxParagraphFormat { List = "none" }));
                TestReport.Check(string.Join(" ; ", Enumerable.Range(0, 4).Select(block => Properties(document, block))) == " ;  ; <pStyle val=X/> ; <ind left=1000/>", "the list taken off, the style with it: " + string.Join(" ; ", Enumerable.Range(0, 4).Select(block => Properties(document, block))));
                document.Undo();
                document.Undo();
                TestReport.Check(All() == made, "undone twice");
                document.Undo();
                TestReport.Check(All() == before && document.QuickStyles().Any(quick => quick.Name == "List Paragraph") == false, "undone: no style List Paragraph left behind");
                document.Redo();
                TestReport.Check(All() == made && document.ParagraphLooks(0).IndentStart == 720, "redone");
                ExpectInWord(path, Enumerable.Range(0, 4).Select(block => Label(document, block)));
                document.SaveEdits();
            }
            using DocxWindowedDocument reopened = Open(path);
            TestReport.Check(Properties(reopened, 0).StartsWith($"<pStyle val={id}/>", StringComparison.Ordinal) && Label(reopened, 3) == "4.", "saved and reopened");
        }
    }

    /// <summary>Increase / Decrease Indent over list items and plain paragraphs together: Word moves every indent, and no level (scripts/word-indent-probe.ps1 -Part numbers).</summary>
    private static void RunMixedRangeChecks()
    {
        static string P(string spec)
        {
            string[] parts = spec.Split('/');
            string list = parts[0].Length == 0 ? "" : $"<w:numPr><w:ilvl w:val=\"{parts[0]}\"/><w:numId w:val=\"4\"/></w:numPr>", indent = parts[1].Length == 0 ? "" : $"<w:ind w:left=\"{parts[1]}\"/>";
            return $"<w:p><w:pPr>{list}{indent}</w:pPr><w:r><w:t>a</w:t></w:r></w:p>";
        }
        // level/left of each paragraph; the steps; Word's starts
        foreach ((string body, int steps, string wanted) in new[]
        {
            ("0/ /1000", 1, "1080 1360"), ("/1000 0/", 1, "1440 1160"), ("1/ /1000 /300", 1, "1800 1360 660"), ("0/1000 /1000", 1, "1080 1080"), ("0/ /1000", -1, "360 640"), ("1/ /1000 /300", -1, "1360 920 220"), ("/1000 0/", -1, "720 440"),
        })
        {
            string[] specs = body.Split(' ');
            using DocxWindowedDocument document = Open(Write(string.Concat(specs.Select(P)) + "<w:p/>"));
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(specs.Length - 1, new DocxParagraphFormat { IndentSteps = steps }));
            string got = string.Join(" ", Enumerable.Range(0, specs.Length).Select(block => document.ParagraphLooks(block).IndentStart));
            bool levels = Enumerable.Range(0, specs.Length).All(block => specs[block][0] == '/' || document.ParagraphLooks(block).ListLevel == specs[block][0] - '0');
            document.Undo();
            TestReport.Check(got == wanted && levels && !document.CanUndo, $"[{body}] {steps}: {got} (Word: {wanted}), levels kept, one undo step");
        }
    }

    private static void RunWordCases()
    {
        // the body; the edits (first-last:list); Word's lists and numbers. A new list is 42, then 43
        foreach ((string body, string edits, string wanted) in new[]
        {
            ("4 4 - 4 4 - - 4", "1-1:restart", "1.4 1.42 - 2.42 3.42 - - 4.42"), ("4 4 5 4 4", "1-1:restart", "1.4 1.42 1.5 2.42 3.42"), ("4 4 41 4 4", "1-1:restart", "1.4 1.42 1.41 2.42 3.42"),
            ("4 4 4.1 4.1 4 4.1", "1-1:restart", "1.4 1.42 a.42.1 b.42.1 2.42 a.42.1"), ("4 4.1 - 4.1 4 4.1", "1-1:restart", "1.4 a.42.1 - b.42.1 2.4 a.4.1"), ("4 [4 4] 4", "0-0:restart", "1.42 [42 42] 2.42"),
            ("4 4 4 4", "1-2:restart", "1.4 1.42 2.42 3.42"), ("4 4 - 4 4", "1-1:restart 1-1:restart", "1.4 1.43 - 2.43 3.43"), ("4 4 4", "1-1:restart=5", "1.4 5.42 6.42"), ("4 4 4", "1-1:restart=0", "1.4 0.42 1.42"),
            ("4 4 - 4", "1-1:previous", "1.4 2.4 - 3.4"), ("4 4 41 4 4", "1-1:previous", "1.4 2.4 1.41 2.4 3.4"), ("4 - - 41 - 41 4", "3-3:previous", "1.4 - - 2.4 - 3.4 4.4"), ("4 5 41 41", "2-2:previous", "1.4 1.5 2.4 3.4"),
            ("4 4 - 5 - 5", "3-3:previous", "1.4 2.4 - 3.4 - 4.4"), ("4 4.1 - 5", "3-3:previous", "1.4 a.4.1 - 2.4"), ("4.1 - 5.1", "2-2:previous", "a.4.1 - b.4.1"), ("4.2 5.1", "1-1:previous", "i.4.2 a.5.1"), ("4 41 41 41", "1-2:previous", "1.4 2.4 3.4 4.4"),
            ("4 4 - 4 4 - - 4", "1-1:restart 1-1:previous", "1.4 2.4 - 3.4 4.4 - - 5.4"), ("4 4 5 4 4", "1-1:restart 1-1:previous", "1.4 2.4 1.5 3.4 4.4"), ("4 4 5 4 4", "1-1:restart 3-3:previous", "1.4 1.42 1.5 2.42 3.42"),
            // Word leaves the items under the joined one on the restarted list (c. in the end): here they go with it
            ("4 4 4.1 4.1 4 4.1", "1-1:restart 1-1:previous", "1.4 2.4 a.4.1 b.4.1 3.4 a.4.1"), ("- 6 4 - 4", "1-4:restart", "- •6 1.42 - 2.42"),
        })
        {
            int blocks = Regex.Matches(body, @"\[[^\]]*\]|\S+").Count;
            string path = Write(Body(body));
            string saved;
            using (DocxWindowedDocument document = Open(path))
            {
                string before = Lists(document, blocks);
                string[] all = edits.Split(' ');
                foreach (string edit in all)
                {
                    Match match = Regex.Match(edit, @"^(\d+)-(\d+):(.*)$");
                    Set(document, int.Parse(match.Groups[1].Value), int.Parse(match.Groups[2].Value), match.Groups[3].Value);
                }
                saved = Lists(document, blocks);
                TestReport.Check(saved == wanted, $"[{body}] {edits}: {saved} (Word: {wanted})");
                while (document.CanUndo) document.Undo();
                bool undone = Lists(document, blocks) == before;
                while (document.CanRedo) document.Redo();
                TestReport.Check(undone && Lists(document, blocks) == saved, "undone and redone");
                document.SaveEdits();
            }
            using DocxWindowedDocument reopened = Open(path);
            // Word counts a table's cells too; the page's numbers do not (a list label is a block's): there Word's own are named
            ExpectInWord(path, body.Contains('[') ? ["1.", "4."] : Enumerable.Range(0, blocks).Select(block => Label(reopened, block)));
            TestReport.Check(Lists(reopened, blocks) == saved, "saved and reopened: " + Lists(reopened, blocks));
        }
    }

    /// <summary>
    /// --list-speed: 50,000 paragraphs, every second one an item. The first item's restart takes the 25,000 after it along; that of a list with
    /// one item only looks for others (the scan alone); each with its undo and redo, and the bytes the edit allocates.
    /// </summary>
    public static void RunSpeed()
    {
        TestReport.Step("List numbering: 50,000 paragraphs");
        const int Count = 50_000;
        string Item(int list, int i) => $"<w:p w14:paraId=\"{0x10000000 + i * 7:X8}\" w14:textId=\"77777777\"><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{list}\"/></w:numPr></w:pPr><w:r><w:t>item number {i} with a line of text in it</w:t></w:r></w:p>".Replace("w14:", "w:");
        string Plain(int i) => $"<w:p><w:r><w:t>paragraph number {i} with a line of text in it</w:t></w:r></w:p>";
        foreach ((string name, Func<int, string> paragraph, int at, string list, int bound) in new (string, Func<int, string>, int, string, int)[]
        {
            ("restart, 25,000 followers", i => i % 2 == 0 ? Item(4, i) : Plain(i), 0, "restart", 1500),
            ("restart, one item, 25,000 of another list", i => i == 0 ? Item(5, i) : i % 2 == 0 ? Item(4, i) : Plain(i), 0, "restart", 300),
            ("restart, one item, no other list", i => i == 0 ? Item(5, i) : Plain(i), 0, "restart", 300),
            ("continue, 25,000 followers", i => i == 0 ? Item(4, i) : i % 2 == 0 ? Item(5, i) : Plain(i), 2, "previous", 1500),
            ("continue, the only list, from the end", i => i % 2 == 0 && i >= Count - 4 ? Item(41, i) : Plain(i), Count - 2, "previous", 300),
            ("the default style's list, restart, 49,999 followers", Plain, 0, "restart", 3000),
        })
        {
            using DocxWindowedDocument document = Open(DocxFormatEditTest.WritePackage("list-speed-v1.docx", name.StartsWith("the default", StringComparison.Ordinal) ? DefaultStyleList : Styles,
                string.Concat(Enumerable.Range(0, Count).Select(paragraph)), Numbering()));
            var edits = new List<double>();
            var undos = new List<double>();
            string times = "";
            for (int round = 0; round < 6; round++)
            {
                double Time(Action act) { var watch = System.Diagnostics.Stopwatch.StartNew(); act(); return watch.Elapsed.TotalMilliseconds; }
                long allocated = GC.GetAllocatedBytesForCurrentThread();
                double edit = Time(() => Set(document, at, at, list));
                allocated = GC.GetAllocatedBytesForCurrentThread() - allocated;
                edits.Add(edit);
                if (!document.CanUndo) { times += $" {edit:0.0} (no change, {allocated >> 20} MB)"; continue; }
                double undo = Time(() => document.Undo()), redo = Time(() => document.Redo()), shown = Time(() => document.RenderBlocks(at, 40));
                document.Undo();
                undos.Add(Math.Max(undo, redo));
                times += $" {edit:0.0}/{undo:0.0}/{redo:0.0}/{shown:0.0} ({allocated >> 20} MB)";
            }
            // the middle round, far above what is measured: a step that grows with the square of the document, or reads it whole again, passes it
            static double Middle(List<double> rounds) => rounds.Count == 0 ? 0 : rounds.OrderBy(time => time).ElementAt(rounds.Count / 2);
            TestReport.Check(Middle(edits) < bound && Middle(undos) < 500, $"{name}: edit {Middle(edits):0.0} ms, under {bound}; undo / redo {Middle(undos):0.0} ms, under 500; six rounds of edit/undo/redo/40 paragraphs drawn:{times}");
        }
    }

    private static string NumberingOf(string path)
    {
        using ZipArchive zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry("word/numbering.xml")!.Open());
        return reader.ReadToEnd();
    }

    private static string Nums(string path) => string.Join(" ", Regex.Matches(NumberingOf(path), "<w:num w:numId=\"(\\d+)\"").Cast<Match>().Select(match => match.Groups[1].Value));

    /// <summary>One undo step each, the lists the file keeps after many restarts and undos, across saves.</summary>
    private static void RunUndoSaveChecks()
    {
        string path = Write(Body("4 4 4 4"));
        DocxWindowedDocument document = Open(path);
        // saved, and opened on the saved file with its undo steps, as the host does
        void Save()
        {
            document.SaveEdits();
            DocxEditHistory history = document.TakeEditHistory()!;
            document.Dispose();
            document = Open(path);
            document.AdoptEditHistory(history);
        }
        try
        {
            for (int i = 0; i < 20; i++) Set(document, 1, 1, "restart");
            Save();
            TestReport.Check(Nums(path) == "4 5 6 41 61" && Lists(document, 4) == "1.4 1.61 2.61 3.61", "twenty restarts leave one list in the file: " + Nums(path));
            TestReport.Check(NumberingOf(path).Replace(" />", "/>").Contains("<w:num w:numId=\"61\"><w:abstractNumId w:val=\"4\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"1\"/></w:lvlOverride></w:num>"), "written as Word writes a restart");
            document.Undo();
            TestReport.Check(Lists(document, 4) == "1.4 1.60 2.60 3.60", "one undone after the save: the list left out of the file is back: " + Lists(document, 4));
            for (int i = 0; i < 19; i++) document.Undo();
            TestReport.Check(!document.CanUndo && Lists(document, 4) == "1.4 2.4 3.4 4.4", "each restart one undo step");
            Save();
            TestReport.Check(Nums(path) == "4 5 6 41", "undone and saved: numbering.xml has its own lists alone: " + Nums(path));
            document.Redo();
            Save();
            TestReport.Check(Nums(path) == "4 5 6 41 42" && Lists(document, 4) == "1.4 1.42 2.42 3.42", "redone after the save: the list is written again: " + Nums(path));
        }
        finally { document.Dispose(); }
        using (DocxWindowedDocument reopened = Open(path))
        {
            Set(reopened, 0, 0, "restart=7");
            TestReport.Check(Lists(reopened, 4) == "7.43 1.42 2.42 3.42", "reopened, the first item set to 7: " + Lists(reopened, 4));
            // a list made here, numbered anew: its own w:num goes, its w:abstractNum stays under the new one's
            reopened.ApplyParagraphEdit(4, new DocxParagraphSetFormat(4, new DocxParagraphFormat { List = "new:number:decimal:%1)" }));
            Set(reopened, 4, 4, "restart=3");
            reopened.SaveEdits();
            TestReport.Check(Nums(path) == "4 5 6 41 42 43 45" && NumberingOf(path).Contains("w:val=\"%1)\"") && Label(reopened, 4) == "3)", "an added list numbered anew keeps its look: " + Nums(path));
        }
        using (DocxWindowedDocument reopened = Open(path)) TestReport.Check(Label(reopened, 4) == "3)", "and after a reopen");
        // a big document hands its steps on, not its body: the lists its steps name go with them
        path = Write(Body("4 4 4 4") + string.Concat(Enumerable.Range(0, 12000).Select(i => $"<w:p><w:r><w:t>paragraph {i} of the text</w:t></w:r></w:p>")), "list-numbers-big-v1.docx");
        DocxEditHistory? history;
        using (DocxWindowedDocument big = Open(path))
        {
            for (int i = 0; i < 3; i++) Set(big, 1, 1, "restart");
            big.SaveEdits();
            history = big.TakeEditHistory();
        }
        using DocxWindowedDocument saved = Open(path);
        saved.AdoptEditHistory(history!);
        string kept = Lists(saved, 4);
        saved.Undo();
        TestReport.Check(kept == "1.4 1.44 2.44 3.44" && Lists(saved, 4) == "1.4 1.43 2.43 3.43", $"a big document's undo past the save brings the list back: {kept}, then {Lists(saved, 4)}");
    }

    /// <summary>Items by their style: the list becomes the paragraph's own, where it stood.</summary>
    private static void RunStyleChecks()
    {
        string path = Write(Body("LN LI - LI LN"), "list-numbers-styles-v1.docx");
        using DocxWindowedDocument document = Open(path);
        int[] places = [0, 1, 3, 4];
        string Shown() => string.Join(" ", places.Select(block => $"{Label(document, block)}{document.ParagraphLooks(block).ListKind}"));
        string before = string.Join(" ", places.Select(document.BlockXml));
        Set(document, 1, 1, "restart");
        string got = string.Join(" ", places.Select(block => Regex.Match(document.BlockXml(block), "<w:pPr>(.*?)</w:pPr>").Groups[1].Value.Replace("w:", "").Replace("\"", "")));
        TestReport.Check(got == "<pStyle val=LN/> <pStyle val=LI/><numPr><ilvl val=0/><numId val=42/></numPr><ind left=2500/> <pStyle val=LI/><numPr><ilvl val=0/><numId val=42/></numPr><ind left=2500/> <pStyle val=LN/><numPr><ilvl val=0/><numId val=42/></numPr>"
                         && Shown() == "1.number 1.number 2.number 3.number", $"items of styles: {got}; {Shown()}");
        document.Undo();
        TestReport.Check(string.Join(" ", places.Select(document.BlockXml)) == before && Shown() == "1.number 2.number 3.number 4.number", "undone: the styles' list again");
        document.Redo();
        document.SaveEdits();
    }

    /// <summary>A plain paragraph whose text box holds an item: the paragraph is no item, before one of the same properties and after it.</summary>
    private static void RunTextBoxChecks()
    {
        foreach ((string body, int first, int last, string list, string wanted) in new[]
        {
            ("4 T E 4", 0, 0, "restart", "42 plain plain 42"), ("T 4 4", 0, 1, "restart", "plain 42 42"), ("E 4 T 4", 0, 1, "restart", "plain 42 plain 42"), ("4 T 41 E 41", 2, 2, "previous", "4 plain 4 plain 4"),
        })
        {
            int blocks = body.Split(' ').Length;
            using DocxWindowedDocument document = Open(Write(Body(body)));
            string Got() => string.Join(" ", Enumerable.Range(0, blocks).Select(document.BlockXml).Select(xml => xml.Contains("w:txbxContent")
                ? Regex.Matches(xml, "w:numId ").Count == 1 && xml.Contains("<w:numId w:val=\"4\"/>") ? "plain" : "changed" : Regex.Match(xml, "<w:numId w:val=\"(\\d+)\"").Groups[1].Value));
            Set(document, first, last, list);
            string got = Got();
            TestReport.Check(got == wanted, $"[{body}] {first}-{last}:{list}: an item in a text box is not its paragraph's: {got}");
        }
    }

    private static readonly string DefaultStyleList = Styles.Replace("<w:name w:val=\"Normal\"/></w:style>", "<w:name w:val=\"Normal\"/><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr></w:style>");

    /// <summary>The default paragraph style names the list: a paragraph that names no style is an item too (Word: scripts/word-list-check.ps1).</summary>
    private static void RunDefaultStyleChecks()
    {
        string styles = DefaultStyleList
            + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Off\"><w:name w:val=\"Off\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:numPr><w:numId w:val=\"0\"/></w:numPr></w:pPr></w:style>";
        string path = DocxFormatEditTest.WritePackage("list-default-style-v1.docx", styles, Body("- - LOff - - 4").Replace("<w:p/>", "<w:p><w:pPr><w:pStyle w:val=\"Off\"/></w:pPr></w:p>").Replace("\"LOff\"", "\"Off\""), Numbering());
        string Labels(DocxWindowedDocument document) => string.Join(" ", Enumerable.Range(0, 6).Select(block => Label(document, block) is { Length: > 0 } label ? label : "-"));
        using (DocxWindowedDocument document = Open(path))
        {
            string before = Labels(document);
            TestReport.Check(before == "1. 2. - 3. 4. 5." && document.ParagraphLooks(1).ListKind == "number" && document.ParagraphLooks(2).ListKind is null, "a list of the default style is every plain paragraph's: " + before);
            Set(document, 1, 1, "restart");
            string restarted = Labels(document);
            TestReport.Check(restarted == "1. 1. - 2. 3. 4.", "restarted there, the ones after it too: " + restarted);
            document.Undo();
            TestReport.Check(Labels(document) == before, "undone");
            document.Redo();
            document.SaveEdits();
        }
        using DocxWindowedDocument reopened = Open(path);
        TestReport.Check(Labels(reopened) == "1. 1. - 2. 3. 4.", "saved and reopened");
        ExpectInWord(path, Enumerable.Range(0, 6).Select(block => Label(reopened, block)));
    }

    private static void RunRefusals()
    {
        using DocxWindowedDocument document = Open(Write(Body("4 - 6 [4 4] 4")));
        bool Refuses(int block, string list)
        {
            try { Set(document, block, block, list); return false; }
            catch (DocxEditRefusedException) { return !document.CanUndo; }
        }
        bool IsBad(DocxParagraphFormat format)
        {
            try { format.Validate(); return false; }
            catch (ArgumentException) { return true; }
        }
        TestReport.Check(Refuses(1, "restart") && Refuses(2, "restart") && Refuses(3, "restart") && Refuses(2, "previous"), "a plain paragraph, a bullet and a table have no number to change");
        TestReport.Check(document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { List = "previous" })) is { Changed: false } && !document.CanUndo, "nothing above to continue: no undo step");
        TestReport.Check(IsBad(new DocxParagraphFormat { List = "restart=40000" }) && IsBad(new DocxParagraphFormat { List = "restart", IndentSteps = 1 }) && IsBad(new DocxParagraphFormat { List = "restarted" }), "bad specs");
    }

    private static void RunJournalChecks()
    {
        string path = Write(Body("4 4 - 4 4")), journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        string made;
        using (DocxWindowedDocument document = Open(path))
        {
            document.AttachJournal(journals);
            Set(document, 1, 1, "restart=3");
            Set(document, 3, 3, "restart");
            Set(document, 3, 3, "previous");
            Set(document, 4, 4, "restart");
            document.Undo();
            made = Lists(document, 5);
            document.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = Open(path);
        TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && Lists(recovered, 5) == made && made.StartsWith("1.4 3.42", StringComparison.Ordinal), "recovered from the journal: " + Lists(recovered, 5) + " (was " + made + ")");
        recovered.SaveEdits();
        RunJournalAcrossSave(isBig: false);
        RunJournalAcrossSave(isBig: true);
        RunDamagedNumbering();
    }

    /// <summary>A numbering.xml that is not well-formed: a restarted list goes between its bytes, one undone does not.</summary>
    private static void RunDamagedNumbering()
    {
        const string Damage = "<w:num w:numId=\"9\"><w:abstractNumId w:val=\"4\"/><w:broken></w:num>";
        string path = DocxFormatEditTest.WritePackage("list-numbers-damaged-v1.docx", Styles, Body("4 4 4"), Numbering() + Damage);
        using (DocxWindowedDocument document = Open(path))
        {
            Set(document, 0, 0, "restart=8");
            document.Undo();
            Set(document, 1, 1, "restart=3");
            document.SaveEdits();
        }
        using DocxWindowedDocument reopened = Open(path);
        string numbering = NumberingOf(path);
        TestReport.Check(Lists(reopened, 3) == "1.4 3.43 4.43" && numbering.Contains("<w:broken>") && !numbering.Contains("w:val=\"8\"/></w:lvlOverride>"), $"a damaged numbering.xml takes a restarted list: {Lists(reopened, 3)}, lists {Nums(path)}");
    }

    /// <summary>
    /// A list the save left out, brought back by an undo after it, then the app killed: the journal has the list, and one made after it its number.
    /// </summary>
    private static void RunJournalAcrossSave(bool isBig)
    {
        string path = Write(Body("4 4 4 4") + (isBig ? string.Concat(Enumerable.Range(0, 12000).Select(i => $"<w:p><w:r><w:t>paragraph {i} of the text</w:t></w:r></w:p>")) : ""), $"list-numbers-killed-{(isBig ? "big" : "small")}-v1.docx");
        string journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        DocxEditHistory history;
        using (DocxWindowedDocument document = Open(path))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            for (int i = 0; i < 3; i++) Set(document, 1, 1, "restart");
            document.SaveEdits();
            history = document.TakeEditHistory()!;
        }
        // twice: the second document's journal starts afresh after a save that wrote one of the lists (43) and left another out (42)
        foreach ((string wanted, string lists, string file) in new[] { ("1.4 1.43 2.43 5.45", "42 43", "4 5 6 41 44 43 45"), ("1.4 1.44 2.44 5.46", "42", "4 5 6 41 44 43 45 46") })
        {
            using (DocxWindowedDocument document = Open(path))
            {
                document.AdoptEditHistory(history);
                document.ScanAhead(int.MaxValue);
                document.AttachJournal(journals);
                document.Undo();
                if (wanted.Contains(".44")) document.Undo();        // the item set to 5 first, then the undo the journal replayed
                Set(document, 3, 3, "restart=5");
                TestReport.Check(Lists(document, 4) == wanted, $"undone past the save and set to 5: {Lists(document, 4)}");
                document.FlushJournalToDisk();
            }
            using (DocxWindowedDocument recovered = Open(path))
            {
                recovered.ScanAhead(int.MaxValue);
                bool isRecovered = recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable;
                string journaled = recovered.JournalForTest!.FoundRecords.First() is DocxEditJournalLists first ? string.Join(" ", first.Lists.Select(list => Regex.Match(list.Num, "w:numId=\"(\\d+)\"").Groups[1].Value)) : "none";
                TestReport.Check(isRecovered && Lists(recovered, 4) == wanted, $"killed after it: {Lists(recovered, 4)}");
                TestReport.Check(journaled == lists, $"the journal starts with the lists the file lacks: {journaled}");
                // saved from the copy the journal made; its own steps go on over the save
                recovered.SaveEdits();
                history = recovered.TakeEditHistory()!;
            }
            using DocxWindowedDocument reopened = Open(path);
            TestReport.Check(Lists(reopened, 4) == wanted && Nums(path) == file, $"recovered, saved, reopened: {Lists(reopened, 4)}, lists {Nums(path)}");
        }
    }
}
