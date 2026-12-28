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
        foreach (int seed in new[] { 1, 2, 3 }) RunHeld(seed, 300);
        RunFirstUse();
        RunDefinitions();
        RunLetGo();
        RunReferences();
        RunNumbers(1000);
        RunCost();
        foreach (int seed in new[] { 1, 2, 3 }) RunBesideControls(seed, 150);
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
            ("from the body over a table and a control", P("p") + grid + Control(P("k") + P("l")) + P("q"), 0, ListFrom(6, Decimal), "1.p 2.a 3.b 4. 5.c 6.d 7.k 8.l 9.q"),
            ("a control alone, its second paragraph", P("p") + Control(P("k") + P("l")) + P("q"), 3, ListFrom(3, Decimal), "p k 1.l q"),
            ("a table in a control", Control(P("k") + grid) + P("q"), 1, ListFrom(2, Decimal), "1.k 2.a 3.b 4. 5.c 6.d q"),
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
                new DocxParagraphReplacePlain(0, 3, 1, new DocxPlainFind("x", false, false), new DocxReplaceText("", false, false)), "1.p keep 2.q"),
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
            int length = xml.StartsWith("<w:sdt", StringComparison.Ordinal) || xml.StartsWith("</w:sdt", StringComparison.Ordinal) ? 0 : xml.StartsWith("<w:p", StringComparison.Ordinal) ? DocxParagraphEditor.Text(xml, keepsCodes: true).Length : DocxTableText.Read(xml, keepsCodes: true).Text.Length, from = random.Next(length + 1), to = end == block ? from + random.Next(length - from + 1) : random.Next(4) == 0 ? int.MaxValue : 0;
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

    /// <summary>
    /// Random edits in one table of many rows, whose rows are held: what they do to their lists, joined, is a fresh scan's. Items of nums with a start override of their own stand in
    /// several rows, the first use of one in a row that is deleted, emptied, or put back by an undo; cells merged away, deleted rows, rows put in and taken out.
    /// </summary>
    private static void RunHeld(int seed, int steps)
    {
        const string nums = "<w:num w:numId=\"3\"><w:abstractNumId w:val=\"1\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"7\"/></w:lvlOverride></w:num>"
            + "<w:num w:numId=\"4\"><w:abstractNumId w:val=\"1\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"20\"/></w:lvlOverride><w:lvlOverride w:ilvl=\"1\"><w:startOverride w:val=\"5\"/></w:lvlOverride></w:num>"
            + "<w:num w:numId=\"5\"><w:abstractNumId w:val=\"2\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"3\"/></w:lvlOverride></w:num>";
        var random = new Random(seed);
        string Any(string text) => random.Next(6) switch { 0 => L(text, random.Next(2), 3), 1 => L(text, random.Next(2), 4), 2 => L(text, 0, 5), 3 => L(text, random.Next(2)), _ => P(text) };
        string Of(int row)
        {
            string cells = Cell((row == 70 ? string.Concat(Enumerable.Range(0, 80).Select(i => Any($"m{i}"))) : Any($"a{row}")) + (random.Next(3) == 0 ? Any("") : ""), random.Next(4) == 0 ? random.Next(2) == 0 ? Restart : Away : "") + Cell(row % 9 == 0 ? Table(Row(Cell(Any("in")), Cell(Any("on")))) + P("") : Any($"b{row}"));
            return row % 11 == 0 ? $"<w:tr><w:trPr><w:del {By}/></w:trPr>{cells}</w:tr>" : row % 13 == 0 ? Row(cells) + Control(Row(Cell(Any("wrapped")), Cell(P("w")))) : Row(cells);
        }
        string body = Any("p") + L("before", 0, 3) + Table(Enumerable.Range(0, 150).Select(Of).ToArray()) + L("after", 0, 4) + Any("q") + Table(Row(Cell(Any("x")), Cell(Any("y")))) + Any("r");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"cell-lists-held-{seed}.docx", Styles, body, List + nums), InMemory);
        document.ScanAhead(int.MaxValue);
        string? wrong = null;
        int done = 0, refused = 0, held = 0;
        for (int step = 0; step < steps && wrong is null; step++)
        {
            string text = document.ParagraphText(2)!;
            // half of the edits near the table's start, where the overrides are used first
            int from = random.Next(2) == 0 ? random.Next(Math.Min(40, text.Length)) : random.Next(text.Length + 1), to = Math.Min(text.Length, from + random.Next(8)), kind = random.Next(14);
            string what = "";
            try
            {
                if (kind < 5)
                {
                    what = kind < 3 ? "undo" : "redo";
                    if ((kind < 3 ? document.Undo() : document.Redo()) is null) continue;
                }
                else
                {
                    DocxParagraphEdit edit = kind switch
                    {
                        5 or 6 => ListFrom(2, random.Next(2) == 0 ? "none" : Decimal, from, to),
                        7 or 8 => new DocxParagraphReplaceRange(from, 2, from, ["", ""]),
                        9 => new DocxParagraphReplaceText(from, to - from, random.Next(2) == 0 ? "t" : ""),
                        10 or 11 => new DocxTableEdit(from, from, DocxTableCommand.DeleteRows),
                        12 => new DocxParagraphSetFormat(2, new DocxParagraphFormat { IndentSteps = random.Next(2) * 2 - 1, ListItemsOnly = true }) { Offset = from, EndOffset = to },
                        _ => new DocxTableEdit(from, from, random.Next(2) == 0 ? DocxTableCommand.InsertRowsAbove : DocxTableCommand.InsertRowBelow),
                    };
                    what = $"{edit}";
                    // now and then in the paragraph before the table (the block count stays: Enter there is another check's)
                    int block = kind is 5 or 9 && random.Next(3) == 0 ? 1 : 2;
                    if (block == 1) edit = kind == 5 ? ListFrom(1, random.Next(2) == 0 ? "none" : Decimal, 0, 0) : new DocxParagraphReplaceText(0, 0, "t");
                    document.ApplyParagraphEdit(block, edit);
                }
            }
            catch (Exception exception) when (exception is DocxEditRefusedException or ArgumentException) { refused++; continue; }
            done++;
            if (document.HoldsTableRowsForTest)
            {
                held++;
                if (!document.TableRowsMatchFreshRead(2, out _)) wrong = $"step {step}, {what}: the rows held are not a fresh read's";
            }
            if (wrong is null && !document.LiveIndexMatchesFreshScan(out string problem)) wrong = $"step {step}, {what}: {problem}";
        }
        TestReport.Check(wrong is null && done > steps / 2 && held > done / 2, $"seed {seed}: {done} edits, undos and redos ({refused} refused) in one table with start overrides, its rows held after {held} of them {wrong}");
    }

    /// <summary>The numbers of the table's first items, and of the item after it.</summary>
    private static string Numbers(DocxWindowedDocument document, int table, int items) =>
        string.Join(" ", document.ListNumbers(table, 0, items).Select(one => Plain(one.Text))) + " | " + Shown(document.RenderBlocks(table + 1, 1).Select(block => block.Html));

    /// <summary>The item that uses a start override first is emptied, deleted, moved, or no item any more: the next item of its w:num takes the override, in a table whose rows are held and beside one known without them.</summary>
    private static void RunFirstUse()
    {
        const string num = "<w:num w:numId=\"3\"><w:abstractNumId w:val=\"1\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"7\"/></w:lvlOverride></w:num>";
        var told = new StringBuilder();
        void Expect(DocxWindowedDocument document, string what, string expected)
        {
            string shown = Numbers(document, 1, 4), problem = "";
            if (shown != expected) told.Append($" [{what}: {shown}, not {expected}]");
            if (!document.LiveIndexMatchesFreshScan(out problem)) told.Append($" [{what}: {problem}]");
            if (document.HoldsTableRowsForTest && !document.TableRowsMatchFreshRead(1, out _)) told.Append($" [{what}: the rows held are not a fresh read's]");
        }
        // before the table 1; in it an item without the override, then the override's three; one after it
        string Body(string before, int more) => before + Table([Row(Cell(L("a"))), .. new[] { "b", "c", "d" }.Select(text => Row(Cell(L(text, 0, 3)))), .. Enumerable.Range(0, more).Select(i => Row(Cell(P("plain " + i))))]) + L("q", 0, 3);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("cell-lists-first-use.docx", Styles, Body(L("p"), 0), List + num), InMemory))
        {
            document.ScanAhead(int.MaxValue);
            const string whole = "2. 7. 8. 9. | 10.q";
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "t"));
            Expect(document, "a letter", whole);
            int At(string text) => document.ParagraphText(1)!.IndexOf(text, StringComparison.Ordinal);
            void Changed(string what, DocxParagraphEdit edit, string expected)
            {
                document.ApplyParagraphEdit(1, edit);
                Expect(document, what, expected);
                if (!document.HoldsTableRowsForTest) told.Append($" [{what}: the rows are not held]");
                document.Undo();
                Expect(document, what + ", undone", whole);
                document.Redo();
                Expect(document, what + ", done again", expected);
                document.Undo();
                Expect(document, what + ", undone again", whole);
            }
            Changed("its text deleted", new DocxParagraphReplaceText(At("b"), 1, ""), whole);
            Changed("no item any more", ListFrom(1, "none", At("b"), At("b")), "2. 7. 8. | 9.q");
            Changed("its row deleted", new DocxTableEdit(At("b"), At("b"), DocxTableCommand.DeleteRows), "2. 7. 8. | 9.q");
            Changed("the rows of all but the last deleted", new DocxTableEdit(At("b"), At("c"), DocxTableCommand.DeleteRows), "2. 7. | 8.q");
            Changed("all of its rows deleted", new DocxTableEdit(At("b"), At("d"), DocxTableCommand.DeleteRows), "2. | 7.q");
            Changed("an item put before it by Enter", new DocxParagraphReplaceRange(At("b"), 1, At("b"), ["", ""]), "2. 7. 8. 9. | 11.q");
            Changed("a row before it, an item too", new DocxTableEdit(At("b"), At("b"), DocxTableCommand.InsertRowsAbove), "2. 7. 8. 9. | 11.q");
            Changed("the text up to the next item's deleted, over the cells", new DocxParagraphReplaceRange(At("b"), 1, At("c"), [""]), whole);
        }
        TestReport.Check(told.Length == 0, $"the first use of a start override emptied, deleted, moved and taken from its list, each undone and done again: the next item takes it{told}");

        // the first use stands before the table, whose rows are not held and which is passed over
        told.Clear();
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("cell-lists-first-use-before.docx", Styles, Body(L("p", 0, 3), 3000), List + num), InMemory))
        {
            document.ScanAhead(int.MaxValue);
            const string whole = "8. 9. 10. 11. | 12.q", without = "1. 7. 8. 9. | 10.q";
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "t"));
            Expect(document, "a letter", whole);
            for (int i = 0; i < 2; i++)
            {
                document.ApplyParagraphEdit(0, ListFrom(0, "none"));
                Expect(document, "no item any more", without);
                document.Undo();
                Expect(document, "undone", whole);
                document.Redo();
                Expect(document, "done again", without);
                document.Undo();
            }
            if (document.HoldsTableRowsForTest || document.KnownTablesForTest.Count != 1) told.Append(" [the table is not known without its rows]");
        }
        TestReport.Check(told.Length == 0, $"the first use of a start override before a big table, no item any more and one again: the table's first item takes it{told}");
    }

    /// <summary>A command given on one paragraph that changes a style's list: what is held of the tables' lists is let go of, and made anew.</summary>
    private static void RunDefinitions()
    {
        static string Styled(string text) => $"<w:p><w:pPr><w:pStyle w:val=\"Counted\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        foreach (bool isHeld in new[] { true, false })
        {
            string body = L("p") + Table([Row(Cell(Styled("a"))), Row(Cell(L("b"))), Row(Cell(Styled("c"))), .. Enumerable.Range(0, 3000).Select(i => Row(Cell(P("plain " + i))))]) + L("q");
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"cell-lists-definitions-{isHeld}.docx", Styles, body, List), InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "t"));
            document.ApplyParagraphEdit(0, ListFrom(0, "none"));
            document.Undo();
            _ = Numbers(document, 1, 5);
            if (isHeld) document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "t"));
            bool isThere = isHeld ? document.HoldsTableRowsForTest : document.KnownTablesForTest.Count == 1;
            var told = new StringBuilder();
            void Expect(string what, string expected)
            {
                bool isLetGo = !document.HoldsTableRowsForTest && document.KnownTablesForTest.Count == 0;
                string shown = Numbers(document, 1, 5);
                if (!isLetGo) told.Append($" [{what}: kept]");
                if (shown != expected) told.Append($" [{what}: {shown}, not {expected}]");
                if (!document.LiveIndexMatchesFreshScan(out string problem)) told.Append($" [{what}: {problem}]");
            }
            document.ApplyParagraphEdit(0, new DocxDeleteStyle("Counted"));
            Expect("the style deleted", "2. | 3.q");
            document.Undo();
            Expect("undone", "2. 3. 4. | 5.q");
            document.Redo();
            Expect("done again", "2. | 3.q");
            TestReport.Check(isThere && told.Length == 0, $"a style with a list deleted from the paragraph before a table {(isHeld ? "whose rows are held" : "known without its rows")}: its items are counted anew{told}{(isThere ? "" : " (nothing was held)")}");
        }
    }

    /// <summary>A range from the paragraph before a table into it only asks where its texts are: the table is not scanned for rows let go of with it. Rows edited after a mere check of it are.</summary>
    private static void RunLetGo()
    {
        string body = L("p") + Table(Enumerable.Range(0, 3000).Select(row => Row(Cell(L("a" + row)))).ToArray()) + L("q");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("cell-lists-let-go.docx", Styles, body, List), InMemory);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "t"));
        document.CheckDelete(0, 1, 1, 1);
        bool isPlain = document.HoldsTableRowsForTest && !document.TableRowsMatchFreshRead(1, out _);
        int read = document.TablesReadForTest;
        document.ApplyParagraphEdit(1, ListFrom(1, "none", 0, 0));
        bool isMade = document.TablesReadForTest == read + 1 && document.TableRowsMatchFreshRead(1, out _);
        bool isFresh = document.LiveIndexMatchesFreshScan(out string problem);
        string shown = Numbers(document, 1, 2);
        TestReport.Check(isPlain && isMade && isFresh && shown == "2. | 3001.q",
                         $"a delete into a table checked, then an item in it taken off its list: not scanned for the check ({isPlain}), read for the edit ({isMade}), the numbers after it {shown}{(isFresh ? "" : "; " + problem)}");
    }

    /// <summary>
    /// Random edits of the paragraphs beside three tables, each in a content control, longer than a span, which a scan passes over once it read them (<see cref="DocxKnownTables"/>), and of what is in them (Replace All), with undo and redo:
    /// every number is a fresh scan's after each.
    /// </summary>
    private static void RunBesideControls(int seed, int steps)
    {
        const string num = "<w:num w:numId=\"3\"><w:abstractNumId w:val=\"1\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"7\"/></w:lvlOverride></w:num>";
        var random = new Random(seed);
        string Many(string name) => Control(Table(Row(Cell(string.Concat(Enumerable.Range(0, 2000).Select(i => i % 500 == 250 ? P($"{name} plain word{i}") : L($"{name} item word{i} {new string('x', 20)}", i % 7 == 3 ? 1 : 0, i > 1000 && i % 450 == 0 ? 3 : i % 11 == 5 ? 2 : 1)))))));
        string body = P("first") + L("a") + L("b", 1) + Many("one") + L("c", 0, 3) + P("between") + L("d") + Many("two") + L("e") + Many("three") + L("f", 0, 2);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"cell-lists-beside-controls-{seed}.docx", Styles, body, List + num), InMemory);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "t"));
        var last = new Queue<string>();
        string problem = "";
        int known = 0, inside = 0, undos = 0;
        for (int step = 0; step < steps && problem.Length == 0; step++)
        {
            string what;
            int[] paragraphs = document.RenderBlocks(0, document.BlockCount).Select((block, i) => (block.Kind, i)).Where(one => one.Kind == WordDocumentBlockKind.Paragraph).Select(one => one.i).ToArray();
            int block = paragraphs[random.Next(paragraphs.Length)], length = document.ParagraphText(block)!.Length;
            switch (random.Next(9))
            {
                case 0 or 1: what = $"Enter in {block}"; document.ApplyParagraphEdit(block, new DocxParagraphSplit(0, random.Next(length + 1))); break;
                case 2: what = $"list off in {block}"; document.ApplyParagraphEdit(block, ListFrom(block, "none")); break;
                case 3: what = $"list on in {block}"; document.ApplyParagraphEdit(block, ListFrom(block, Decimal)); break;
                case 4: what = $"a letter in {block}"; document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(random.Next(length + 1), 0, "k")); break;
                case 5:
                    string with = random.Next(2) == 0 ? @"$1\n$2" : "$2";
                    string word = $"({new[] { "one", "two", "three" }[random.Next(3)]} item word{random.Next(2000)})( |$)";      // (in one of them: less than half the body, so the index is changed where it stands)
                    what = $"/{word}/ to {with}";
                    int before = DocxWindowedDocument.WholeRescansForTest, replaced = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(word, true, false), new DocxReplaceText(with, true, false))).Replaced;
                    if (DocxWindowedDocument.WholeRescansForTest == before) inside += replaced;
                    break;
                case 6 or 7: what = "undo"; if (document.Undo() is not null) undos++; break;
                default: what = "redo"; document.Redo(); break;
            }
            last.Enqueue(what);
            if (last.Count > 6) last.Dequeue();
            if (!document.LiveIndexMatchesFreshScan(out problem)) problem += " after " + string.Join(", ", last);
            if (document.KnownTablesForTest.Count > 0) known++;
        }
        TestReport.Check(problem.Length == 0 && known > steps / 2 && inside > 5 && undos > 0,
                         $"{steps} random edits beside and in three big tables in content controls (seed {seed}; {known} times one was known, {inside} places changed in them with the index kept, {undos} undos): the numbers are a fresh scan's {problem}");
    }

    /// <summary>What an edit of items in a table's row costs, in a small and in a big table, at its start and at its end: the rows read, and the bytes scanned for the numbers after them and for those shown, do not grow.</summary>
    private static void RunCost()
    {
        var read = new List<string>();
        var told = new StringBuilder();
        int most = 0;
        foreach (int rows in new[] { 100, 1000, 20000 })
        {
            string body = L("p") + Table(Enumerable.Range(0, rows).Select(row => Row(Cell(L($"a{row:D5}")), Cell(P("b") + L($"c{row:D5}", 1)))).ToArray()) + L("q");
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"cell-lists-cost-{rows}.docx", Styles, body, List), InMemory);
            document.ScanAhead(int.MaxValue);
            var counts = new List<string>();
            foreach (int row in new[] { 1, rows - 2 })
            {
                int place = document.ParagraphText(1)!.IndexOf($"a{row:D5}", StringComparison.Ordinal);
                document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(place, 0, "t"));      // the edited body made
                var times = new List<string>();
                void Counted(Action act)
                {
                    (int before, long fed, long composed) = (document.TableRowsReadForTest, DocxCompactBlockTable.FedBytesForTest, DocxTableRowItems.ComposedForTest);
                    var watch = System.Diagnostics.Stopwatch.StartNew();
                    act();
                    times.Add($"{watch.Elapsed.TotalMilliseconds:F1}");
                    counts.Add($"{document.TableRowsReadForTest - before}+{DocxCompactBlockTable.FedBytesForTest - fed}");
                    most = Math.Max(most, (int)(DocxTableRowItems.ComposedForTest - composed));
                }
                int numbers = 0;
                foreach (DocxParagraphEdit edit in new DocxParagraphEdit[] { new DocxParagraphReplaceText(place, 0, "t"), new DocxParagraphReplaceRange(place + 1, 1, place + 1, ["", ""]), ListFrom(1, "none", place, place), ListFrom(1, Decimal, place, place) })
                    Counted(() => document.ApplyParagraphEdit(1, edit));
                for (int i = 0; i < 3; i++) Counted(() => document.Undo());
                for (int i = 0; i < 3; i++) Counted(() => document.Redo());
                Counted(() => numbers = document.ListNumbers(1, row * 3 - 3, row * 3 + 3).Count);
                counts.Add($"{numbers} numbers");
                if (!document.LiveIndexMatchesFreshScan(out string problem) || !document.TableRowsMatchFreshRead(1, out _)) counts.Add(problem + " rows held");
                document.TableRowsMatchFreshRead(1, out double held);
                told.Append($"\n      {rows} rows, at row {row}: a letter, Enter, list off, list on, 3 undos, 3 redos, numbers: {string.Join(" / ", times)} ms; {held:F0} bytes held a row");
            }
            read.Add(string.Join(" ", counts));
        }
        // (a table of 100 rows shares its span with the paragraph before it, which is scanned with a letter: 107 bytes)
        TestReport.Check(read[0].Replace("1+107", "1+0") == read[1] && read[1] == read[2], $"rows read + bytes scanned for edits of items in a cell are the same in 100, 1,000 and 20,000 rows: {string.Join("\n      | ", read.Distinct())}{told}");
        TestReport.Check(most is > 0 and < 250, $"at most {most} joinings of what rows do to their lists for one of them");

        // each row a num of its own that starts anew: what all the rows do names every such num, as the spans' runs do (DocxListSpans)
        var restarts = new StringBuilder();
        foreach (int rows in new[] { 1000, 5000 })
        {
            string nums = string.Concat(Enumerable.Range(10, rows).Select(num => $"<w:num w:numId=\"{num}\"><w:abstractNumId w:val=\"1\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"1\"/></w:lvlOverride></w:num>"));
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"cell-lists-restarts-{rows}.docx", Styles, L("p") + Table(Enumerable.Range(0, rows).Select(row => Row(Cell(L($"a{row:D5}", 0, row + 10) + L("x", 0, row + 10)), Cell(P("b")))).ToArray()) + L("q"), List + nums), InMemory);
            document.ScanAhead(int.MaxValue);
            int place = document.ParagraphText(1)!.IndexOf($"a{rows / 2:D5}", StringComparison.Ordinal);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(place, 0, "t"));
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(place + 1, 1, place + 1, ["", ""]));
            var times = new List<double>();
            for (int i = 0; i < 9; i++)
            {
                var watch = System.Diagnostics.Stopwatch.StartNew();
                if (i % 2 == 0) document.Undo(); else document.Redo();
                times.Add(watch.Elapsed.TotalMilliseconds);
            }
            bool isFresh = document.TableRowsMatchFreshRead(1, out double held);
            restarts.Append($"; {rows} rows: an undo of Enter {times.Order().ElementAt(4):F1} ms, {held:F0} bytes held a row{(isFresh && document.LiveIndexMatchesFreshScan(out string problem) ? "" : " WRONG")}");
        }
        TestReport.Check(!restarts.ToString().Contains("WRONG"), $"every row a list that starts anew{restarts}");

        // the paragraphs beside a big table, in its span: an edit of them does not read it, whether its rows are held (the caret was in it) or not
        var beside = new List<string>();
        var besideTold = new StringBuilder();
        foreach (int rows in new[] { 5000, 20000 })
        foreach (bool isHeld in new[] { false, true })
        {
            string body = L("p") + Table(Enumerable.Range(0, rows).Select(row => Row(Cell(L($"a{row:D5}")), Cell(P("b") + L($"c{row:D5}", 1)))).ToArray()) + L("q");
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"cell-lists-beside-{rows}.docx", Styles, body, List), InMemory);
            document.ScanAhead(int.MaxValue);
            if (isHeld) document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "t"));
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "t"));
            // the first change of an item since the book was opened reads the span once, the table with it when its rows are not held
            long first = DocxCompactBlockTable.FedBytesForTest;
            document.ApplyParagraphEdit(0, ListFrom(0, "none", 0, 0));
            document.RenderBlocks(document.BlockCount - 1, 1);
            first = DocxCompactBlockTable.FedBytesForTest - first;
            document.ApplyParagraphEdit(0, ListFrom(0, Decimal, 0, 0));
            document.RenderBlocks(document.BlockCount - 1, 1);
            var counts = new List<string>();
            var times = new List<string>();
            foreach (Action act in new Action[] { () => document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(1, 0, 1, ["", ""])), () => document.ApplyParagraphEdit(0, ListFrom(0, "none", 0, 0)), () => document.Undo(), () => document.Undo(), () => document.Redo(), () => document.Redo() })
            {
                long fed = DocxCompactBlockTable.FedBytesForTest;
                var watch = System.Diagnostics.Stopwatch.StartNew();
                act();
                document.RenderBlocks(document.BlockCount - 1, 1);
                times.Add($"{watch.Elapsed.TotalMilliseconds:F1}");
                counts.Add($"{DocxCompactBlockTable.FedBytesForTest - fed}");
            }
            bool isFresh = document.LiveIndexMatchesFreshScan(out string problem) && document.HoldsTableRowsForTest == isHeld;
            beside.Add(string.Join(" ", counts) + (isFresh ? "" : " WRONG " + problem));
            besideTold.Append($"\n      {rows} rows{(isHeld ? ", held" : "")}: Enter, list off, 2 undos, 2 redos, each with the item after the table drawn: {string.Join(" / ", times)} ms (the first change: {first} bytes scanned); {document.KnownTablesForTest.Bytes} bytes for {document.KnownTablesForTest.Count} known table");
        }
        TestReport.Check(beside.Distinct().Count() == 1 && !beside[0].Contains("WRONG"), $"bytes scanned for edits of the item before a table are the same at 5,000 and 20,000 rows, its rows held or not: {string.Join(" | ", beside.Distinct())}{besideTold}");

        // without items nothing is held of them, and nothing is scanned
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("cell-lists-none.docx", Styles, P("p") + Table(Enumerable.Range(0, 20000).Select(row => Row(Cell(P($"a{row}")), Cell(P("b")))).ToArray()) + P("q"), List), InMemory))
        {
            document.ScanAhead(int.MaxValue);
            int place = document.ParagraphText(1)!.IndexOf("a15000", StringComparison.Ordinal);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(place, 0, "t"));
            long fed = DocxCompactBlockTable.FedBytesForTest;
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(place + 1, 1, place + 1, ["", ""]));
            document.Undo();
            fed = DocxCompactBlockTable.FedBytesForTest - fed;
            bool isFresh = document.TableRowsMatchFreshRead(1, out double held);
            TestReport.Check(fed == 0 && isFresh && held < 9.4, $"20,000 rows without items: Enter and its undo scan {fed} bytes, {held:F2} bytes held a row");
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
            TestReport.Check(joined == "2.tq", $"a list below {empty} empty paragraphs goes on with the one above them: {joined}");
        }
        TestReport.Check(looked.Length > 0, $"times{looked}");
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
