using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// List items in table cells and content controls: counted with the body's, in document order, and drawn with their labels. The numbers are those of
/// Word 16 (scripts/word-cell-lists-probe.ps1) and LibreOffice 24.2, which agree but for the items of a cell merged away: LibreOffice's rule is taken.
/// </summary>
public static class DocxCellListsTest
{
    private const string By = "w:id=\"9\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"";
    private const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
        + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Counted\"><w:name w:val=\"Counted\"/><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style>";
    private const string List = "<w:abstractNum w:abstractNumId=\"1\"><w:multiLevelType w:val=\"multilevel\"/>"
        + "<w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl>"
        + "<w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.%2.\"/></w:lvl></w:abstractNum>"
        + "<w:abstractNum w:abstractNumId=\"2\"><w:multiLevelType w:val=\"singleLevel\"/><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerLetter\"/><w:lvlText w:val=\"%1)\"/></w:lvl></w:abstractNum>"
        + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"1\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"2\"/></w:num>";
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };

    private static string P(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";
    private static string L(string text, int level = 0, int list = 1) =>
        $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"{list}\"/></w:numPr></w:pPr>{(text.Length > 0 ? $"<w:r><w:t>{text}</w:t></w:r>" : "")}</w:p>";
    private static string Cell(string content, string more = "") => $"<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/>{more}</w:tcPr>{content}</w:tc>";
    private static string Row(params string[] cells) => $"<w:tr>{string.Concat(cells)}</w:tr>";
    private static string Table(params string[] rows) => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>{string.Concat(rows)}</w:tbl>";
    private static string Control(string content) => $"<w:sdt><w:sdtPr/><w:sdtContent>{content}</w:sdtContent></w:sdt>";
    private const string Restart = "<w:vMerge w:val=\"restart\"/>", Away = "<w:vMerge/>";
    private static readonly string Box = "<w:p><w:r><w:t>holds</w:t></w:r><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:150pt;height:60pt\"><v:textbox><w:txbxContent>"
        + L("boxed") + Table(Row(Cell(L("boxed too"), Away))) + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>";

    public static void Run()
    {
        TestReport.Step("Docx: list items in table cells and content controls");
        RunCounted();
        RunCommands();
        foreach (int seed in new[] { 1, 2, 3, 4 }) RunKept(seed, 400);
        RunReferences();
        RunNumbers(1000);
        RunCost();
    }

    /// <summary>The paragraphs as drawn, each its label and its text.</summary>
    private static string Shown(IEnumerable<string> html) => string.Join(" ", html.SelectMany(block => Regex.Matches(block, "<p[ >].*?</p>", RegexOptions.Singleline).Cast<Match>())
        .Select(p => Regex.Match(p.Value, "<span class=\"list-marker\"[^>]*>(.*?)</span>", RegexOptions.Singleline) is { Success: true } marker
            ? Plain(marker.Value) + Plain(p.Value.Replace(marker.Value, "")) : Plain(p.Value)).Where(text => text.Length > 0));

    private static string Plain(string html) => Regex.Replace(html, "<[^>]*>|\\s", "");

    private static string Shown(DocxWindowedDocument document) => Shown(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html));

    private static readonly string?[] Modes = [null, "12", "14", "15"];
    private static string? Mode(string? mode) => mode is null ? null : $"<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{mode}\"/></w:compat>";

    private static void RunCounted()
    {
        (string Case, string Body, string Shown)[] cases =
        [
            ("through cells", L("p") + Table(Row(Cell(L("a") + L("b")), Cell(L("c"))), Row(Cell(L("d")), Cell(P("plain")))) + L("q"), "1.p 2.a 3.b 4.c 5.d plain 6.q"),
            ("levels through cells", L("p") + Table(Row(Cell(L("a", 1)), Cell(L("b", 1) + L("c")))) + L("d", 1) + L("q"), "1.p 1.1.a 1.2.b 2.c 2.1.d 3.q"),
            ("empty items", L("p") + Table(Row(Cell(L("")), Cell(L("") + L("b")))) + L("") + L("q"), "1.p 2. 3. 4.b 5. 6.q"),
            // Word gives the hidden one 4, the next ones 5 and 6
            ("merged away", L("p") + Table(Row(Cell(L("a"), Restart), Cell(L("b"))), Row(Cell(L("hidden"), Away), Cell(L("d")))) + L("q"), "1.p 2.a 3.b 4.d 5.q"),
            ("merged away, continue said", L("p") + Table(Row(Cell(L("a"), Restart), Cell(L("b"))), Row(Cell(L("hidden") + Table(Row(Cell(L("hidden too")), Cell(L("and it"), Restart))) + L("x"), "<w:vMerge w:val=\"continue\"/>"), Cell(L("d")))) + L("q"), "1.p 2.a 3.b 4.d 5.q"),
            ("merged before, not now", L("p") + Table(Row(Cell(L("a"), $"<w:tcPrChange {By}><w:tcPr><w:vMerge/></w:tcPr></w:tcPrChange>"), Cell(L("b")))) + L("q"), "1.p 2.a 3.b 4.q"),
            ("a deleted row", L("p") + Table(Row(Cell(L("a")), Cell(L("b"))), $"<w:tr><w:trPr><w:del {By}/></w:trPr>{Cell(L("c"))}{Cell(L("d"))}</w:tr>", Row(Cell(L("e")), Cell(L("f")))) + L("q"), "1.p 2.a 3.b 6.e 7.f 8.q"),
            ("a table in a cell", L("p") + Table(Row(Cell(L("a") + Table(Row(Cell(L("in")), Cell(L("on")))) + L("z")), Cell(L("b")))) + L("q"), "1.p 2.a 3.in 4.on 5.z 6.b 7.q"),
            ("a control", L("p") + Control(L("a") + P("plain") + L("b")) + L("q"), "1.p 2.a plain 3.b 4.q"),
            ("a control in a cell, a table in a control", L("p") + Control(L("k") + Table(Row(Cell(Control(L("c"))), Cell(L("d")))) + P("end")) + L("q"), "1.p 2.k 3.c 4.d end 5.q"),
            ("a control round a cell and a row", L("p") + Table($"<w:sdt><w:sdtContent>{Row(Cell(L("a")), Cell(L("b")))}</w:sdtContent></w:sdt>", Row(Cell(L("c")), Cell(L("d")))) + L("q"), "1.p 4.c 5.d 6.q"),
            ("two lists", L("p") + L("x", 0, 2) + Table(Row(Cell(L("a") + L("y", 0, 2)), Cell(L("z", 0, 2) + L("b")))) + L("w", 0, 2) + L("q"), "1.p a)x 2.a b)y c)z 3.b d)w 4.q"),
            ("numbered by its style", L("p") + Table(Row(Cell("<w:p><w:pPr><w:pStyle w:val=\"Counted\"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>"), Cell(P("b")))) + L("q"), "1.p 2.a b 3.q"),
            ("a change of its properties", L("p") + Table(Row(Cell($"<w:p><w:pPr><w:pPrChange {By}><w:pPr><w:pStyle w:val=\"Counted\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>a</w:t></w:r></w:p>"), Cell(L("b")))) + L("q"), "1.p a 2.b 3.q"),
            ("a paragraph of a cell without properties after an item", Table(Row(Cell(L("a") + P("b") + "<w:p/>" + "<w:p><w:pPr/></w:p>" + L("c")), Cell(P("d")))) + L("q"), "1.a b 2.c d 3.q"),
            ("a mark deleted in a cell", L("p") + Table(Row(Cell(L("a").Replace("</w:pPr>", $"<w:rPr><w:del {By}/></w:rPr></w:pPr>") + L("b")), Cell(L("c")))) + L("q"), "1.p 3.ab 4.c 5.q"),
            ("a section ended in a control", Control(L("a") + $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:sectPr/></w:pPr></w:p>" + L("b")) + L("q"), "1.a 2.b 3.q"),
        ];
        var wrong = new List<string>();
        string? settings = null;
        foreach ((string name, string body, string expected) in Modes.SelectMany(mode => cases.Select(one => ($"{one.Case} (mode {mode ?? "none"})", one.Body, one.Shown, mode))).Select(one => { settings = Mode(one.mode); return (one.Item1, one.Body, one.Shown); }))
        {
            string path = DocxFormatEditTest.WritePackage("cell-lists.docx", Styles, body, List, settings);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            string whileIndexing = Shown(document);
            document.ScanAhead(int.MaxValue);
            if (Shown(document) is var shown && shown != expected) wrong.Add($"{name}: {shown}, not {expected}");
            if (whileIndexing != expected) wrong.Add($"{name}: {whileIndexing} before the index is there, not {expected}");
            byte[] xml = Encoding.UTF8.GetBytes($"<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
            if (Scanned(document, xml, 1) != Scanned(document, xml, xml.Length)) wrong.Add($"{name}: read a byte at a time it counts otherwise");
        }
        // the text box's items: a story of its own in Word, neither counted here nor labelled; its own merged cell ends nothing outside it
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("cell-lists-box.docx", Styles, L("p") + Box + Table(Row(Cell(Box + L("a")), Cell(L("b")))) + L("q"), List), InMemory))
        {
            document.ScanAhead(int.MaxValue);
            string labels = string.Join(" ", document.RenderBlocks(0, document.BlockCount).SelectMany(block => Regex.Matches(block.Html, "<span class=\"list-marker\"[^>]*>(.*?)</span>").Cast<Match>()).Select(marker => Plain(marker.Value)));
            if (labels != "1. 2. 3. 4.") wrong.Add($"text boxes: {labels}");
        }
        TestReport.Check(wrong.Count == 0, $"{cases.Length + 1} bodies with lists in cells and controls numbered, in documents of modes none, 12, 14 and 15{string.Concat(wrong.Select(one => "\n      " + one))}");
    }

    private static string Scanned(DocxWindowedDocument document, byte[] xml, int chunk)
    {
        var scanner = new DocxBodyBlockScanner(document.ListLabellerForTest());
        for (int at = 0; at < xml.Length; at += chunk) scanner.Feed(xml.AsSpan(at, Math.Min(chunk, xml.Length - at)).ToArray(), Math.Min(chunk, xml.Length - at));
        scanner.Finish();
        return string.Join(" ", scanner.BlockListStarts.Select((id, block) => string.Join(",", scanner.ListLabels.LabelsOf(id, scanner.ListItemsEnd(block)).Select(one => $"{one.Paragraph}:{one.Label.Text}"))));
    }

    private const string Decimal = "number:decimal:%1.";
    private static DocxParagraphSetFormat ListFrom(int endBlock, string list, int from = 0, int to = int.MaxValue) => new(endBlock, new DocxParagraphFormat { List = list }) { Offset = from, EndOffset = to };

    /// <summary>
    /// The list commands: LibreOffice's rule for what they reach (ednumber.cxx SwEditShell::SetCurNumRule: every paragraph of the range) and for the list a new one goes on with
    /// (docnum.cxx SwDoc::SearchNumRule: the nearest item above, in whatever cell, over empty paragraphs, not over text).
    /// </summary>
    private static void RunCommands()
    {
        string grid = Table(Row(Cell(P("a")), Cell(P("b") + P(""))), Row(Cell(P("c")), Cell(P("d"))));
        (string Case, string Body, int Block, DocxParagraphEdit Edit, string Shown)[] cases =
        [
            ("a table alone", P("p") + grid + P("q"), 1, ListFrom(1, Decimal), "p 1.a 2.b 3. 4.c 5.d q"),
            ("one cell", P("p") + grid + P("q"), 1, ListFrom(1, Decimal, 2, 2), "p a 1.b c d q"),
            ("from the body over a table and a control", P("p") + grid + Control(P("k") + P("l")) + P("q"), 0, ListFrom(3, Decimal), "1.p 2.a 3.b 4. 5.c 6.d 7.k 8.l 9.q"),
            ("a control alone, its second paragraph", P("p") + Control(P("k") + P("l")) + P("q"), 1, ListFrom(1, Decimal, 2, 3), "p k 1.l q"),
            ("a table in a control", Control(P("k") + grid) + P("q"), 0, ListFrom(0, Decimal), "1.k 2.a 3.b 4. 5.c 6.d q"),
            ("goes on with the item in the cell before", Table(Row(Cell(L("a")), Cell(P("b")))) + P("q"), 0, ListFrom(0, Decimal, 2, 2), "1.a 2.b q"),
            ("goes on with a table's item over empty paragraphs", Table(Row(Cell(P("a")), Cell(L("b")))) + P("") + "<w:p/>" + P("q"), 3, ListFrom(3, Decimal), "a 1.b 2.q"),
            ("goes on over an anchored picture's paragraph, a page break and an empty cell", L("p") + "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" + Table(Row(Cell(P("")), Cell(P("b")))) + P("q"), 2, ListFrom(2, Decimal, 1, 1), "1.p 2.b q"),
            ("not over text", L("p") + P("x") + P("q"), 2, ListFrom(2, Decimal), "1.p x 1.q"),
            ("not over a line break", L("p") + "<w:p><w:r><w:br/></w:r></w:p>" + P("q"), 2, ListFrom(2, Decimal), "1.p 1.q"),
            ("not over an item of another kind", L("p") + L("x", 0, 2) + P("q"), 2, ListFrom(2, Decimal), "1.p a)x 1.q"),
            ("off in cells", L("p") + Table(Row(Cell(L("a") + L("b")), Cell(L("c")))) + L("q"), 1, ListFrom(1, "none"), "1.p a b c 2.q"),
            ("off in one cell", L("p") + Table(Row(Cell(L("a") + L("b")), Cell(L("c")))) + L("q"), 1, ListFrom(1, "none", 2, 2), "1.p 2.a b 3.c 4.q"),
            ("a level down in a cell", L("p") + Table(Row(Cell(L("a") + L("b")), Cell(L("c")))) + L("q"), 1, new DocxParagraphSetFormat(1, new DocxParagraphFormat { IndentSteps = 1, ListItemsOnly = true }) { Offset = 2, EndOffset = 2 }, "1.p 2.a 2.1.b 3.c 4.q"),
            ("a row put in", L("p") + Table(Row(Cell(L("a")), Cell(L("b")))) + L("q"), 1, new DocxTableEdit(0, 0, DocxTableCommand.InsertRowBelow), "1.p 2.a 3.b 4. 5. 6.q"),
            ("a row deleted", L("p") + Table(Row(Cell(L("a")), Cell(L("b"))), Row(Cell(P("c")), Cell(L("d")))) + L("q"), 1, new DocxTableEdit(0, 0, DocxTableCommand.DeleteRows), "1.p c 2.d 3.q"),
            ("the text of an item that ends a section in a control replaced by none", L("p") + Control(P("keep") + $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:sectPr/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>") + L("q"), 0,
                new DocxParagraphReplacePlain(0, 2, 1, new DocxPlainFind("x", false, false), new DocxReplaceText("", false, false)), "1.p keep 2.q"),
            ("Enter in a cell", L("p") + Table(Row(Cell(L("ab")), Cell(L("c"))), Row(Cell(P("d")), Cell(L("e")))) + L("q"), 1, new DocxParagraphReplaceRange(1, 1, 1, ["", ""]), "1.p 2.a 3.b 4.c d 5.e 6.q"),
        ];
        var wrong = new List<string>();
        foreach ((string name, string body, int block, DocxParagraphEdit edit, string expected) in cases)
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("cell-lists-commands.docx", Styles, body, List), InMemory);
            document.ScanAhead(int.MaxValue);
            string before = Shown(document);
            try { document.ApplyParagraphEdit(block, edit); }
            catch (DocxEditRefusedException refused) { wrong.Add($"{name}: refused, {refused.Message}"); continue; }
            if (Shown(document) is var shown && shown != expected) wrong.Add($"{name}: {shown}, not {expected}");
            if (!document.LiveIndexMatchesFreshScan(out string problem)) wrong.Add($"{name}: {problem}");
            document.Undo();
            if (Shown(document) != before || !document.LiveIndexMatchesFreshScan(out problem)) wrong.Add($"{name}: undone {Shown(document)} {problem}");
            document.Redo();
            if (Shown(document) != expected || !document.LiveIndexMatchesFreshScan(out problem)) wrong.Add($"{name}: done again {Shown(document)} {problem}");
        }
        TestReport.Check(wrong.Count == 0, $"{cases.Length} commands on lists in cells and controls, each undone and done again{string.Concat(wrong.Select(one => "\n      " + one))}");
    }

    /// <summary>Random edits in tables and controls full of items: a page that keeps every block it is not told of shows what a fresh read gives, and the index is a fresh scan's.</summary>
    private static void RunKept(int seed, int steps)
    {
        var random = new Random(seed);
        string Any(string text) => random.Next(5) switch { 0 => L(text, random.Next(2)), 1 => L(text, 0, 2), 2 => L(""), 3 => L(text), _ => P(text) };
        var body = new StringBuilder();
        for (int i = 0; i < 60; i++)
            body.Append((i % 6) switch
            {
                1 => Table(Enumerable.Range(0, 1 + random.Next(6)).Select(row => Row(Cell(Any($"a{i}.{row}") + (random.Next(3) == 0 ? Any("more") : ""), random.Next(4) == 0 ? row == 0 ? Restart : Away : ""), Cell(Any($"b{i}.{row}")))).ToArray()),
                4 => Control(Any($"k{i}") + (random.Next(2) == 0 ? Table(Row(Cell(Any("in")), Cell(Any("on")))) : "") + Any("l")),
                _ => Any($"p{i}"),
            });
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"cell-lists-random-{seed}.docx", Styles, body.ToString(), List), InMemory);
        document.ScanAhead(int.MaxValue);
        string? wrong = null;
        int done = 0, refused = 0, rescans = DocxWindowedDocument.WholeRescansForTest;
        WordDocumentBlockHtml[] drawn = DocxUndoRangeTest.Drawn(document);
        for (int step = 0; step < steps && wrong is null; step++)
        {
            int block = random.Next(document.BlockCount), end = random.Next(3) == 0 ? Math.Min(document.BlockCount - 1, block + random.Next(4)) : block;
            string xml = document.BlockXml(block).TrimStart();
            if (xml.StartsWith("<w:sectPr", StringComparison.Ordinal)) continue;
            int length = xml.StartsWith("<w:p", StringComparison.Ordinal) ? DocxParagraphEditor.Text(xml, keepsCodes: true).Length : DocxTableText.Read(xml, keepsCodes: true).Text.Length, from = random.Next(length + 1), to = end == block ? from + random.Next(length - from + 1) : random.Next(4) == 0 ? int.MaxValue : 0;
            string what = "";
            IReadOnlyList<DocxBlocksChange> told;
            try
            {
                int kind = random.Next(12);
                if (kind < 3)
                {
                    what = kind < 2 ? "undo" : "redo";
                    if ((kind < 2 ? document.Undo(out DocxUndoneChange? change) : document.Redo(out change)) is null) continue;
                    told = [.. change?.Blocks ?? []];
                }
                else
                {
                    DocxParagraphEdit edit = kind switch
                    {
                        3 or 4 => ListFrom(end, random.Next(3) == 0 ? "none" : random.Next(2) == 0 ? Decimal : "bullet:-", from, to),
                        5 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { IndentSteps = random.Next(2) * 2 - 1, ListItemsOnly = random.Next(2) == 0 }) { Offset = from, EndOffset = to },
                        6 or 7 => new DocxParagraphReplaceRange(from, block, from, ["", ""]),
                        8 => new DocxParagraphReplaceText(from, end == block ? to - from : 0, random.Next(2) == 0 ? "t" : ""),
                        9 => new DocxParagraphReplaceRange(from, end, to == int.MaxValue ? 0 : to, random.Next(2) == 0 ? [""] : ["x", "y"]),
                        _ => new DocxTableEdit(from, from, (DocxTableCommand)random.Next(2, 10)),
                    };
                    what = $"{edit}";
                    told = document.ApplyParagraphEdit(block, edit).Told;
                }
            }
            catch (Exception exception) when (exception is DocxEditRefusedException or ArgumentException) { refused++; continue; }
            done++;
            WordDocumentBlockHtml[] now = DocxUndoRangeTest.Drawn(document);
            if (DocxUndoRangeTest.Difference(DocxUndoRangeTest.Followed(drawn, told), now) is { } differs) wrong = $"step {step}, {what} at {block}: {differs}; told {string.Join(" ", told)}";
            else if (!document.LiveIndexMatchesFreshScan(out string problem)) wrong = $"step {step}, {what} at {block}: {problem}";
            drawn = now;
        }
        rescans = DocxWindowedDocument.WholeRescansForTest - rescans;
        TestReport.Check(wrong is null && done > steps / 3 && rescans == 0, $"seed {seed}: {done} edits, undos and redos ({refused} refused) in cells and controls of items, {rescans} whole rescans {wrong}");
    }

    /// <summary>A table of many items after an item that is put in: the numbers of the rows a page shows, asked for alone, are the ones a drawing of the whole table gives.</summary>
    private static void RunNumbers(int rows)
    {
        string body = L("p") + Table(Enumerable.Range(0, rows).Select(row => Row(Cell(L($"a{row}")), Cell(P("b") + L($"c{row}", 1)))).ToArray()) + L("q");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("cell-lists-numbers.docx", Styles, body, List), InMemory);
        document.ScanAhead(int.MaxValue);
        static (int, string)[] Drawn(DocxWindowedDocument of, int block) => Regex.Matches(of.RenderBlocks(block, 1).Single().Html, "<span class=\"list-marker\"[^>]* data-paragraph=\"(\\d+)\"[^>]*>(.*?)</span>")
            .Cast<Match>().Select(one => (int.Parse(one.Groups[1].Value), Plain(one.Groups[2].Value))).ToArray();
        (int, string)[] before = Drawn(document, 1);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(1, 0, 1, ["", ""]));
        var watch = System.Diagnostics.Stopwatch.StartNew();
        (int, string)[] shown = document.ListNumbers(2, 1500, 1560).ToArray();
        double first = watch.Elapsed.TotalMilliseconds;
        watch.Restart();
        for (int i = 0; i < 100; i++) document.ListNumbers(2, 1500, 1560);
        double asked = watch.Elapsed.TotalMilliseconds / 100;
        watch.Restart();
        (int, string)[] whole = Drawn(document, 2);
        double drawn = watch.Elapsed.TotalMilliseconds;
        string[] twice = Regex.Matches(document.RenderBlocks(0, document.BlockCount).Aggregate("", (all, one) => all + one.Html), "<span class=\"list-marker\"[^>]*>").Cast<Match>().Select(one => one.Value)
            .Where(tag => Regex.Matches(tag, " style=").Count != 1).Take(3).ToArray();
        TestReport.Check(twice.Length == 0, $"each label's tag has one style {string.Join(" ", twice)}");
        TestReport.Check(before.Length == 2 * rows && whole.Length == 2 * rows && shown.SequenceEqual(whole.Where(one => one.Item1 is >= 1500 and < 1560)) && shown[0].Item2 != before.First(one => one.Item1 == 1500).Item2,
            $"the numbers of 20 of {rows} rows asked for alone after an Enter before the table ({shown[0]}): {first:F2} ms the first time, {asked:F3} ms again; the whole table drawn {drawn:F1} ms");
    }

    /// <summary>What an edit of items in a table's row costs, in a small and in a big table: the rows read do not grow; the numbers after them are counted over the table's bytes again.</summary>
    private static void RunCost()
    {
        var read = new List<string>();
        var told = new StringBuilder();
        foreach (int rows in new[] { 100, 20000 })
        {
            string body = L("p") + Table(Enumerable.Range(0, rows).Select(row => Row(Cell(L($"a{row}")), Cell(P("b") + L($"c{row}", 1)))).ToArray()) + L("q");
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"cell-lists-cost-{rows}.docx", Styles, body, List), InMemory);
            document.ScanAhead(int.MaxValue);
            int place = document.ParagraphText(1)!.IndexOf($"a{rows / 2}", StringComparison.Ordinal);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(place, 0, "t"));      // the edited body made
            var counts = new List<int>();
            var times = new List<string>();
            foreach (DocxParagraphEdit edit in new DocxParagraphEdit[] { new DocxParagraphReplaceText(place, 0, "t"), new DocxParagraphReplaceRange(place + 1, 1, place + 1, ["", ""]), ListFrom(1, "none", place, place), ListFrom(1, Decimal, place, place) })
            {
                int before = document.TableRowsReadForTest;
                var watch = System.Diagnostics.Stopwatch.StartNew();
                document.ApplyParagraphEdit(1, edit);
                times.Add($"{watch.Elapsed.TotalMilliseconds:F1}");
                counts.Add(document.TableRowsReadForTest - before);
            }
            if (!document.LiveIndexMatchesFreshScan(out string problem)) counts.Add(-1);
            read.Add(string.Join(" ", counts));
            told.Append($"; {rows} rows: a letter, Enter, list off, list on {string.Join(" / ", times)} ms {problem}");
        }
        // LibreOffice looks back over every empty paragraph (docnum.cxx SwDoc::SearchNumRule); here they are read in pieces
        var looked = new StringBuilder();
        foreach (int empty in new[] { 100, 20000 })
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"cell-lists-empty-{empty}.docx", Styles, L("p") + string.Concat(Enumerable.Repeat("<w:p/>", empty)) + P("q"), List), InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(empty + 1, new DocxParagraphReplaceText(0, 0, "t"));
            var watch = System.Diagnostics.Stopwatch.StartNew();
            document.ApplyParagraphEdit(empty + 1, ListFrom(empty + 1, Decimal));
            looked.Append($"; a list below {empty} empty paragraphs {watch.Elapsed.TotalMilliseconds:F1} ms");
            string joined = Shown(document.RenderBlocks(empty + 1, 1).Select(block => block.Html));
            if (joined != "2.tq") read[1] += $" (below {empty} empty paragraphs: {joined}, not 2.tq)";
        }
        told.Append(looked);
        TestReport.Check(read[0] == read[1], $"rows read for a letter, Enter, list off and on in a cell, in 100 and in 20,000 rows: {read[0]} | {read[1]}{told}");
    }

    private static string Marked(string item, string name, int id) => item.Replace("<w:r>", $"<w:bookmarkStart w:id=\"{id}\" w:name=\"{name}\"/><w:r>").Replace("</w:p>", $"<w:bookmarkEnd w:id=\"{id}\"/></w:p>");
    private static string Reference(string code) => $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>saved</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
    private static string With(string item, params string[] codes) => item.Replace("</w:p>", string.Join("<w:r><w:t xml:space=\"preserve\"> / </w:t></w:r>", codes.Select(Reference)) + "</w:p>");

    /// <summary>REF \n \r \w to items in cells and controls, and from fields in them, as Word 16 gives them (scripts/word-cell-refs-probe.ps1): drawn, searched (both readers), before the index is there and after.</summary>
    private static void RunReferences()
    {
        string[] all = ["REF deep \\n", "REF deep \\r", "REF deep \\w"];
        string body = With(P("out "), all) + With(P("control "), "REF held \\n") + L("one") + L("two")
            + Table(Row(Cell(P("plain") + L("under", 1)), Cell(With(L("beside ", 1), all))), $"<w:tr><w:trPr><w:del {By}/></w:trPr>{Cell(L("gone", 1))}{Cell(P("x"))}</w:tr>",
                    Row(Cell(Box + Marked(L("target", 1), "deep", 5)), Cell(With(P("in a cell "), all) + With(L("above "), "REF deep \\r"))))
            + With(P("after three "), all)
            + Control(P("first") + Marked(L("held"), "held", 6)) + With(L("last ", 1), "REF held \\r", "REF deep \\r") + With(P("end "), all);
        string path = DocxFormatEditTest.WritePackage("cell-lists-references.docx", Styles, body, Apart);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        string[] drawn = Regex.Matches(document.RenderBlocks(0, document.BlockCount).Aggregate("", (text, one) => text + one.Html), "<p[ >].*?</p>", RegexOptions.Singleline).Cast<Match>()
            .Select(one => System.Net.WebUtility.HtmlDecode(Regex.Replace(one.Value, "<[^>]*>", "")).Trim()).Where(text => text.Contains('/') || text.StartsWith("control")).ToArray();
        TestReport.Check(string.Join(" | ", drawn) == ExpectedReferences, $"list numbers referred to in cells and controls: {string.Join(" | ", drawn)}");
        int[] Found(DocxWindowedDocument.DocxSearchTextMode mode, string text) => document.Search(text, WordDocumentSearchOptions.Default, 0, document.BlockCount, mode).HitBlocks.ToArray();
        string[] sought = drawn.Select(text => text.Substring(text.IndexOf(' ') < 0 ? 0 : Regex.Match(text, "(out|control|beside|in a cell|after three|last|end) ").Index)).ToArray();
        string[] missed = sought.Where(text => Found(DocxWindowedDocument.DocxSearchTextMode.Bytes, text).Length != 1 || Found(DocxWindowedDocument.DocxSearchTextMode.ReferenceXmlReader, text).Length != 1).ToArray();
        TestReport.Check(missed.Length == 0, $"the search reads those numbers as drawn, both readers {string.Join(" | ", missed)}");
    }

    /// <summary>A list whose labels hold their own level only, so that \n, \r and \w differ.</summary>
    private static readonly string Apart = "<w:abstractNum w:abstractNumId=\"1\"><w:multiLevelType w:val=\"multilevel\"/><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1)\"/><w:lvlJc w:val=\"left\"/></w:lvl>"
        + "<w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerLetter\"/><w:lvlText w:val=\"%2)\"/><w:lvlJc w:val=\"left\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"1\"/></w:num>";
    private const string ExpectedReferences = "out d) / 2)d) / 2)d) | control 4) | b)beside d) / d) / 2)d) | in a cell d) / d) / 2)d) | after three d) / 2)d) / 2)d) | a)last 4) / 2)d) | end d) / 2)d) / 2)d)";
}
