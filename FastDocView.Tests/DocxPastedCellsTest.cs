using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Copied cells pasted where a table is (<see cref="DocxPasteTable"/>), part of --cell-selection: what LibreOffice 24.2.7.2 made of each case of test-data/cell-selection/libreoffice-pasted-cells.txt
/// (scripts/libreoffice-paste-cells.py asked it; the notation of a table is explained there), and what the file does not hold: the journal, headers, locked controls, the rows read.
/// </summary>
internal static class DocxPastedCellsTest
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Centred = "<w:jc w:val=\"center\"/>", Shaded = "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FF0000\"/>";
    /// <summary>A copied cell that is merged into the one above holds nothing here; LibreOffice, which has no cell of that kind on its clipboard, puts its hidden text into the table.</summary>
    private const string HiddenText = "x";

    // ---- the notation ----

    private static List<string> Split(string text, char mark)
    {
        var parts = new List<string>();
        int depth = 0, at = 0;
        for (int i = 0; i < text.Length; i++)
        {
            depth += text[i] == '{' ? 1 : text[i] == '}' ? -1 : 0;
            if (text[i] == mark && depth == 0) { parts.Add(text.Substring(at, i - at)); at = i + 1; }
        }
        parts.Add(text.Substring(at));
        return parts;
    }

    private static string ParagraphXml(string text)
    {
        if (text.StartsWith("{", StringComparison.Ordinal)) return TableXml(text.Substring(1, text.Length - 2));
        string look = text.Contains('*') ? "<w:rPr><w:b/></w:rPr>" : "", words = text.Trim('_', '*');
        return $"<w:p><w:pPr>{(text.Contains('_') ? Centred : "")}</w:pPr>{(words.Length > 0 ? $"<w:r>{look}<w:t>{words}</w:t></w:r>" : "")}</w:p>";
    }

    internal static string TableXml(string text)
    {
        List<List<string>> rows = [.. Split(text, '/').Select(row => Split(row, '|'))];
        int columns = rows.Max(row => row.Sum(cell => cell.Split('{')[0].Contains("[2]") ? 2 : 1));
        var xml = new StringBuilder("<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid>" + string.Concat(Enumerable.Repeat("<w:gridCol w:w=\"2000\"/>", columns)) + "</w:tblGrid>");
        foreach (List<string> row in rows)
        {
            xml.Append("<w:tr>");
            foreach (string cell in row)
            {
                string marks = Regex.Match(cell, @"^(\[.\])*").Value;
                xml.Append($"<w:tc><w:tcPr><w:tcW w:w=\"{(marks.Contains("[2]") ? 4000 : 2000)}\" w:type=\"dxa\"/>{(marks.Contains("[2]") ? "<w:gridSpan w:val=\"2\"/>" : "")}"
                    + $"{(marks.Contains("[v]") ? "<w:vMerge w:val=\"restart\"/>" : marks.Contains("[^]") ? "<w:vMerge/>" : "")}{(marks.Contains("[x]") ? Shaded : "")}</w:tcPr>"
                    + $"{string.Concat(Split(cell.Substring(marks.Length), ',').Select(ParagraphXml))}</w:tc>");
            }
            xml.Append("</w:tr>");
        }
        return xml.Append("</w:tbl>").ToString();
    }

    private static string Written(string xml) => Written(XElement.Parse(xml.Replace("<w:tbl>", $"<w:tbl xmlns:w=\"{W}\">")));
    private static string Written(XElement table) => string.Join("/", table.Elements(W + "tr").Select(row => string.Join("|", row.Elements(W + "tc").Select(cell =>
    {
        XElement given = cell.Element(W + "tcPr")!;
        return (given.Element(W + "gridSpan") is { } span ? $"[{(string?)span.Attribute(W + "val")}]" : "")
            + (given.Element(W + "vMerge") is not { } merge ? "" : (string?)merge.Attribute(W + "val") == "restart" ? "[v]" : "[^]") + ((string?)given.Element(W + "shd")?.Attribute(W + "fill") == "FF0000" ? "[x]" : "")
            + string.Join(",", cell.Elements().Where(part => part.Name == W + "p" || part.Name == W + "tbl").Select(part => part.Name == W + "tbl" ? "{" + Written(part) + "}"
                : ((string?)part.Element(W + "pPr")?.Element(W + "jc")?.Attribute(W + "val") == "center" ? "_" : "")
                  + (part.Value.Length > 0 && part.Elements(W + "r").Any(run => run.Element(W + "rPr")?.Element(W + "b") is not null) ? "*" : "") + part.Value));
    }))));

    // ---- a copy ----

    /// <summary>The cells between two of a table as the clipboard brings them: which ones is the selection's own rule.</summary>
    private static DocxPastedTable Copied(string source, string from, string to)
    {
        DocxTableText table = ReadText(TableXml(source));
        DocxTableText.Cell first = CellOf(table, from), last = CellOf(table, to);
        int FirstIn(DocxTableText.Cell cell) => table.FirstParagraphAfter(cell.Start);
        List<DocxTableText.Cell> cells = ReferenceEquals(first, last) ? [first] : DocxTableEditor.CellsBetween(table, Math.Min(FirstIn(first), FirstIn(last)), Math.Max(FirstIn(first), FirstIn(last)))!.Cells.ToList();
        int left = cells.Min(cell => cell.Column);
        XElement root = XElement.Parse(TableXml(source).Replace("<w:tbl>", $"<w:tbl xmlns:w=\"{W}\">"));
        List<XElement> rows = [.. root.Elements(W + "tr")];
        return new DocxPastedTable([.. cells.GroupBy(cell => cell.Row).Select(row => new DocxPastedRow([.. row.Select(cell =>
            new DocxPastedCell(Content(rows[table.Root.Rows.IndexOf(cell.Row)].Elements(W + "tc").ElementAt(cell.Row.Cells.IndexOf(cell))), cell.Span, !cell.IsDrawn))], row.First().Column - left))]);
    }

    private static DocxPastedBlock[] Content(XElement cell) => cell.Element(W + "tcPr")?.Element(W + "vMerge") is { } merge && (string?)merge.Attribute(W + "val") != "restart" ? [] :
        [.. cell.Elements().Where(part => part.Name != W + "tcPr").Select(part => part.Name == W + "tbl"
            ? new DocxPastedBlock(null, new DocxPastedTable([.. part.Elements(W + "tr").Select(row => new DocxPastedRow([.. row.Elements(W + "tc").Select(one => new DocxPastedCell(Content(one)))]))]))
            : new DocxPastedBlock(new DocxPastedParagraph([.. part.Elements(W + "r").Select(run => new DocxPastedRun(run.Value, new DocxRunFormat(Bold: run.Element(W + "rPr") is null ? null : true, Clear: true)))])))];

    private static DocxTableText ReadText(string xml)
    {
        DocxTableText table = DocxTableText.Read(xml);
        _ = table.Text;      // (the places in it are found with it)
        return table;
    }

    private static DocxTableText.Cell CellOf(DocxTableText table, string name) => table.Root.Rows[name[1] - '1'].Cells[name[0] - 'A'];

    /// <summary>A place of the cases: its two offsets, and whether cells are selected.</summary>
    private static (int From, int To, bool IsCells) PlaceOf(DocxTableText table, string place)
    {
        int Start(string name) => table.Paragraphs[table.FirstParagraphAfter(CellOf(table, name).Start)].TextStart;
        int End(string name) { DocxTableText.Paragraph last = table.Paragraphs.FindLast(paragraph => ReferenceEquals(paragraph.Cell, CellOf(table, name)))!; return last.TextStart + last.TextLength; }
        if (place == "inner") return (0, 0, false);
        if (place == "after") { int after = table.Paragraphs.Find(paragraph => ReferenceEquals(paragraph.Cell, CellOf(table, "A1")))!.TextStart; return (after, after, false); }
        if (place.Contains(':')) return (Start(place.Split(':')[0]), End(place.Split(':')[1]), true);
        string[] words = place.Split(' ');
        return words[0] switch { "text" => (Start(words[1]), End(words[1]), false), "end" or "second" => (End(words[1]), End(words[1]), false), _ => (Start(place), Start(place), false) };
    }

    // ---- the checks ----

    public static void Run(string?[] modes, Func<string, string?, DocxWindowedDocument> open)
    {
        foreach (string? mode in modes) RunLibreOffice(mode, body => open(body, mode));
        foreach (string? mode in modes) RunBody(mode, body => open(body, mode));
        RunLeftOut(body => open(body, null));
        RunLooks(body => open(body, null));
        RunTableLooks(body => open(body, null));
        RunRefused(body => open(body, null));
        foreach (int seed in new[] { 1, 2, 3 }) RunBodyRandom(seed, body => open(body, null));
    }

    private static string CasesFile(string name = "libreoffice-pasted-cells.txt")
    {
        string root = AppContext.BaseDirectory;
        while (!Directory.Exists(Path.Combine(root, "test-data"))) root = Path.GetDirectoryName(root)!;
        return Path.Combine(root, "test-data", "cell-selection", name);
    }

    private static void RunLibreOffice(string? mode, Func<string, DocxWindowedDocument> open)
    {
        var wrong = new List<string>();
        int cases = 0;
        foreach (string line in File.ReadLines(CasesFile()).Where(line => line.Length > 0 && line[0] != '#'))
        {
            string[] parts = [.. line.Split(';').Select(part => part.Trim())];
            (string name, string source, string[] copied, string target, string place, string expected) = (parts[0], parts[1], parts[2].Split(':'), parts[3], parts[4], parts[5]);
            if (source.Contains("[^]" + HiddenText)) expected = expected.Replace(HiddenText, "");
            cases++;
            foreach (bool pointIsStart in new[] { false, true })
            {
                using DocxWindowedDocument document = open(TableXml(target) + "<w:p/>");
                string before = document.BlockXmlForTest(0);
                (int from, int to, bool isCells) = PlaceOf(ReadText(before), place);
                DocxEditOutcome outcome;
                try { outcome = document.ApplyParagraphEdit(0, new DocxPasteTable(from, 0, to, Copied(source, copied[0], copied[1])) { OfSelection = from != to, PointIsStart = pointIsStart }); }
                catch (Exception e) { wrong.Add($"{name}: {e.GetType().Name} {e.Message}"); break; }
                string after = document.BlockXmlForTest(0), made = Written(after);
                // (a table put into a cell has the look of a new one, not yet the shading of the copied cells, and an empty paragraph parts it from one before it: Word reads two tables with
                // nothing between them as one)
                // (alignment is not on our clipboard yet: a pasted paragraph has that of the one it takes the place of. NOTES.md)
                if (place is "after" or "second A1") expected = expected.Replace("[x]", "").Replace("{i1},{", "{i1},,{");
                if (made.Replace("_", "") != expected.Replace("_", "")) wrong.Add($"{name}: {made}, not {expected}");
                // the caret back at the cell's start, after a table put into it, or the same cells selected again
                DocxTableText now = ReadText(after);
                string where = "";
                if (isCells)
                {
                    int one = now.Paragraphs[now.FirstParagraphAfter(CellOf(now, place.Split(':')[0]).Start)].TextStart, other = now.Paragraphs[now.FirstParagraphAfter(CellOf(now, place.Split(':')[1]).Start)].TextStart;
                    if ((outcome.CaretOffset, outcome.SelectedFrom) != (pointIsStart ? (one, other) : (other, one))) where = $"selected {outcome.SelectedFrom} to {outcome.CaretOffset}, not {one} and {other}";
                }
                else if (place is "after" or "second A1") { if (now.Paragraphs[now.ParagraphAt(outcome.CaretOffset)] is var at && (at.TextStart != outcome.CaretOffset || !ReferenceEquals(at.Cell, CellOf(now, "A1")) || outcome.SelectedFrom >= 0)) where = $"caret {outcome.CaretOffset}"; }
                else if (outcome.CaretOffset != (place == "inner" ? 0 : PlaceOf(now, place.Split(' ').Last()).From) || outcome.SelectedFrom >= 0) where = $"caret {outcome.CaretOffset}, selected {outcome.SelectedFrom}";
                document.Undo(out DocxUndoneChange? undone);
                if (document.BlockXmlForTest(0) != before || (undone!.Caret.Offset, undone.SelectedFrom?.Offset ?? -1) != (from == to ? (from, -1) : pointIsStart ? (from, to) : (to, from))) where += $" undone {undone!.Caret} {undone.SelectedFrom}";
                document.Redo(out DocxUndoneChange? redone);
                if (document.BlockXmlForTest(0) != after || (redone!.Caret.Offset, redone.SelectedFrom?.Offset ?? -1) != (outcome.CaretOffset, outcome.SelectedFrom)) where += $" redone {redone!.Caret} {redone.SelectedFrom}";
                if (!document.LiveIndexMatchesFreshScan(out string problem) || !document.LiveTreeMatchesIndex(out problem)) where += problem;
                if (where.Length > 0) wrong.Add($"{name}: {where}");
                if (!isCells) break;
            }
        }
        TestReport.Check(cases == 40 && wrong.Count == 0, $"mode {mode ?? "none"}: {cases} pastes of copied cells, each as LibreOffice's, undone and redone{string.Concat(wrong.Select(one => "\n      " + one))}");
    }

    // ---- in the body ----

    /// <summary>Blocks in the notation of body-pastes.txt.</summary>
    private static string BodyXml(string text) => string.Concat(Split(text, ' ').Select(block => block[0] == '{' ? ParagraphXml(block)
        : ParagraphXml(block.Trim('-', '^')).Replace("<w:pPr>", block[0] == '^' ? "<w:pPr><w:pageBreakBefore/>" : "<w:pPr>")));

    private static string BodyWritten(DocxWindowedDocument document) => string.Join(" ", Enumerable.Range(0, document.BlockCount).Select(i => document.BlockXmlForTest(i)).Where(xml => xml.StartsWith("<w:p", StringComparison.Ordinal) || xml.StartsWith("<w:tbl", StringComparison.Ordinal))
        .Select(xml =>
        {
            if (xml.StartsWith("<w:tbl", StringComparison.Ordinal)) return "{" + (xml.Contains("pageBreakBefore") ? "^" : "") + Written(xml) + "}";
            XElement paragraph = XElement.Parse(xml.Insert(4, $" xmlns:w=\"{W}\""));
            return (xml.Contains("<w:jc w:val=\"center\"/>") ? "_" : "") + (xml.Contains("pageBreakBefore") ? "^" : "") + (paragraph.Value.Length > 0 ? paragraph.Value : "-");
        }));

    private static DocxPastedBlock[] Clipboard(string text) => [.. Split(text, ' ').Select(block => block[0] == '{' ? new DocxPastedBlock(null, new DocxPastedTable(
        [.. Split(block.Substring(1, block.Length - 2), '/').Select(row => new DocxPastedRow([.. Split(row, '|').Select(cell => new DocxPastedCell([new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun(cell, null)], "Normal"))]))]))]))
        : new DocxPastedBlock(new DocxPastedParagraph(block == "-" ? [] : [new DocxPastedRun(block, null)], "Normal")))];

    private static void RunBody(string? mode, Func<string, DocxWindowedDocument> open)
    {
        var wrong = new List<string>();
        int cases = 0;
        foreach (string line in File.ReadLines(CasesFile("body-pastes.txt")).Where(line => line.Length > 0 && line[0] != '#'))
        {
            string[] parts = [.. line.Split(';').Select(part => part.Trim())];
            (string name, string body, string expected) = (parts[0], parts[2], parts[4]);
            (int Block, int Offset) Place(string text) => (int.Parse(text.Split('.')[0]), int.Parse(text.Split('.')[1]));
            string[] ends = parts[3].Split('-');
            ((int Block, int Offset) from, (int Block, int Offset) to, (int Block, int Offset) caret) = (Place(ends[0]), Place(ends[ends.Length - 1]), Place(parts[5]));
            cases++;
            foreach (bool pointIsStart in new[] { false, true })
            {
                using DocxWindowedDocument document = open(BodyXml(body));
                string before = BodyWritten(document), where = "";
                string[] xml = [.. Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest)];
                DocxEditOutcome outcome;
                try { outcome = document.ApplyParagraphEdit(from.Block, new DocxPasteBlocks(from.Offset, to.Block, to.Offset, Clipboard(parts[1])) { OfSelection = from != to, PointIsStart = pointIsStart }); }
                catch (Exception e) { wrong.Add($"{name}: {e}"); break; }
                string made = BodyWritten(document);
                if (made != expected) where += $" {made}, not {expected}";
                if ((outcome.CaretBlock, outcome.CaretOffset) != caret) where += $" caret {outcome.CaretBlock}.{outcome.CaretOffset}, not {caret.Block}.{caret.Offset}";
                document.Undo(out DocxUndoneChange? undone);
                if (!xml.SequenceEqual(Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest))) where += $" undone to {BodyWritten(document)}";
                (int, int) at = (undone!.Caret.Block, undone.Caret.Offset);
                if (at != (pointIsStart ? from : to) || from != to && undone.SelectedFrom is { } other && (other.Block, other.Offset) != (pointIsStart ? to : from)) where += $" undone at {at}, selected {undone.SelectedFrom}";
                document.Redo(out DocxUndoneChange? redone);
                if (BodyWritten(document) != made || (redone!.Caret.Block, redone.Caret.Offset) != (outcome.CaretBlock, outcome.CaretOffset)) where += $" redone {BodyWritten(document)} at {redone!.Caret}";
                if (!document.LiveIndexMatchesFreshScan(out string problem) || !document.LiveTreeMatchesIndex(out problem)) where += " " + problem;
                if (where.Length > 0) wrong.Add($"{name}:{where}");
                if (from == to) break;
            }
        }
        TestReport.Check(cases == 24 && wrong.Count == 0, $"mode {mode ?? "none"}: {cases} pastes with a table into the body, undone and redone{string.Concat(wrong.Select(one => "\n      " + one))}");
    }

    /// <summary>Random pastes with tables over random ranges of paragraphs and tables: what is held is a fresh read's after each, and all of it undone.</summary>
    private static void RunBodyRandom(int seed, Func<string, DocxWindowedDocument> open)
    {
        var random = new Random(seed);
        string[] copies = ["{a|b/c|d}", "s {a|b} e", "{a} - {5|6} e", "s {a,{x|y}|b}", "one two", "- {a}"];
        using DocxWindowedDocument document = open(BodyXml(string.Join(" ", Enumerable.Range(0, 40).Select(i => i % 5 == 2 ? "{q|w,e/r|t}" : i % 7 == 0 ? "-" : "text" + i))));
        string[] original = [.. Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest)];
        int made = 0, refused = 0;
        string wrong = "";
        for (int step = 0; step < 150 && wrong.Length == 0; step++)
        {
            string what = "undo";
            if (random.Next(4) == 0 && document.CanUndo) document.Undo();
            else
            {
                int blocks = document.BlockXmlForTest(document.BlockCount - 1).StartsWith("<w:sectPr", StringComparison.Ordinal) ? document.BlockCount - 1 : document.BlockCount;
                int block = random.Next(blocks), last = Math.Min(blocks - 1, block + random.Next(3));
                int from = random.Next(document.ParagraphText(block).Length + 1), to = random.Next(document.ParagraphText(last).Length + 1);
                if (last == block && to < from) (from, to) = (to, from);
                var edit = new DocxPasteBlocks(from, last, to, Clipboard(copies[random.Next(copies.Length)])) { OfSelection = true, PointIsStart = random.Next(2) == 0 };
                what = $"{block}.{from}-{last}.{to}";
                try
                {
                    DocxEditOutcome outcome = document.ApplyParagraphEdit(block, edit);
                    made++;
                    if (outcome.CaretBlock < 0 || outcome.CaretBlock >= document.BlockCount || outcome.CaretOffset > document.ParagraphText(outcome.CaretBlock).Length) wrong = $"step {step}, {what}: a caret that is nowhere ({outcome.CaretBlock}.{outcome.CaretOffset})";
                }
                catch (DocxEditRefusedException) { refused++; }
            }
            if (!document.LiveIndexMatchesFreshScan(out string problem) || !document.LiveTreeMatchesIndex(out problem)) wrong = $"step {step}, {what}: {problem}";
        }
        while (document.CanUndo) document.Undo();
        TestReport.Check(wrong.Length == 0 && made > 80 && original.SequenceEqual(Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest)), $"seed {seed}: random pastes with tables, all undone ({made} made, {refused} refused) {wrong}");
    }

    /// <summary>A table's own look, pasted: what WordprocessingML has is written as it came, in its order, and what it has not is left out.</summary>
    private static void RunTableLooks(Func<string, DocxWindowedDocument> open)
    {
        static string Border(string side) => $"<w:{side} w:val=\"double\" w:sz=\"6\" w:space=\"0\" w:color=\"00FF00\"/>";
        const string style = "<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"Mine\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:name w:val=\"My &amp; table\"/><w:basedOn w:val=\"Under\"/>"
            + "<w:tblPr><w:tblStyleRowBandSize w:val=\"1\"/></w:tblPr><w:tblStylePr w:type=\"firstRow\"><w:rPr><w:b/></w:rPr><w:tcPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"0000FF\"/></w:tcPr></w:tblStylePr></w:style>";
        string under = style.Replace("Mine", "Under").Replace("My &amp; table", "Under it").Replace("<w:basedOn w:val=\"Under\"/>", "").Replace("0000FF", "00FFFF");
        const string head = "<w:trPr><w:cantSplit/><w:trHeight w:val=\"567\" w:hRule=\"exact\"/><w:tblHeader/></w:trPr>";
        string look = $"<w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/><w:tcBorders>{Border("top")}</w:tcBorders>{Shaded}<w:tcMar><w:left w:w=\"200\" w:type=\"dxa\"/></w:tcMar><w:vAlign w:val=\"center\"/></w:tcPr>";
        DocxPastedCell Looking(string text) => Text(text) with { Properties = look };
        DocxPastedTable copied = Of(new DocxPastedRow([Looking("1"), Text("2")]) { Properties = head }, new DocxPastedRow([Text("3"), Text("4")])) with
        {
            Properties = $"<w:tblPr><w:tblStyle w:val=\"My &amp; table\"/><w:jc w:val=\"center\"/><w:tblBorders>{Border("insideH")}</w:tblBorders><w:tblLook w:val=\"04A0\"/></w:tblPr>", Widths = [1000, 3000], Styles = [under, style],
        };
        using DocxWindowedDocument document = open(BodyXml("x abcd y"));
        document.ApplyParagraphEdit(1, new DocxPasteBlocks(2, 1, 2, [new DocxPastedBlock(null, copied), new DocxPastedBlock(null, copied)]));
        string xml = document.BlockXmlForTest(2);
        TestReport.Check(xml.StartsWith("<w:tbl><w:tblPr><w:tblStyle w:val=\"Mine\"/><w:tblW w:w=\"0\" w:type=\"auto\"/><w:jc w:val=\"center\"/><w:tblBorders>" + Border("insideH") + "</w:tblBorders><w:tblLook w:val=\"04A0\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr>" + head + "<w:tc>" + look, StringComparison.Ordinal)
            && xml.Contains("<w:tcW w:w=\"3000\" w:type=\"dxa\"/>") && document.BlockXmlForTest(4) == xml, $"a pasted table has its own style, widths, borders, shading, margins, height and header row {(xml.Contains("Mine") ? "" : xml)}");
        document.Undo();
        document.Redo();
        TestReport.Check(document.BlockXmlForTest(2) == xml, "undone and redone");

        DocxPastedTable bad = Of(new DocxPastedRow([Text("1") with { Properties = "<w:tcPr><w:vAlign w:val=\"up\"/><w:gridSpan w:val=\"9\"/><w:cnfStyle w:val=\"1\"/><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"red\"/><w:hideMark/></w:tcPr>" }]) { Properties = "<w:trPr><w:gridBefore w:val=\"7\"/><w:ins w:id=\"1\"/>" })
            with { Properties = "<w:tblPr><w:tblLook w:val=\"04A0\"/><w:x/><w:jc w:val=\"middle\"/><w:tblStyle w:val=\"Nobody's\"/></w:tblPr>", Widths = [1, 2, 3], Styles = ["<w:style/>", "no xml"] };
        using DocxWindowedDocument other = open(BodyXml("x"));
        other.ApplyParagraphEdit(0, new DocxPasteBlocks(0, 0, 0, [new DocxPastedBlock(null, bad)]));
        string clean = other.BlockXmlForTest(0);
        TestReport.Check(clean.StartsWith("<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblLook w:val=\"04A0\"/></w:tblPr><w:tblGrid><w:gridCol ", StringComparison.Ordinal) && Regex.IsMatch(clean, "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"\\d+\" w:type=\"dxa\"/><w:shd w:val=\"clear\" w:color=\"auto\"/><w:hideMark/></w:tcPr>"),
            $"what is none of WordprocessingML's is left out ({clean})");
    }

    private static DocxPastedCell Text(params string[] lines) => new([.. lines.Select(line => new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun(line, null)])))]);
    private static DocxPastedTable Of(params DocxPastedRow[] rows) => new(rows);
    private const string Nine = "a|b|c/d|e|f/g|h|i";

    private static void RunLeftOut(Func<string, DocxWindowedDocument> open)
    {
        using DocxWindowedDocument document = open(TableXml(Nine) + "<w:p/>");
        int At(string text) => document.ParagraphText(0).IndexOf(text, StringComparison.Ordinal);
        DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxPasteTable(At("f"), 0, At("f"), Copied("1|2|3/4|5|6", "A1", "C2")));
        TestReport.Check(Written(document.BlockXmlForTest(0)) == "a|b|c/d|e|1/g|h|4" && outcome.CellsLeftOut == 4, $"cells past the last column are left out and counted ({outcome.CellsLeftOut})");
    }

    /// <summary>What copied paragraphs bring, as an ordinary paste's: styles, one list for the paste, colours; the cell's own properties stay.</summary>
    private static void RunLooks(Func<string, DocxWindowedDocument> open)
    {
        using DocxWindowedDocument document = open(TableXml("[x]_*a|b/c|d") + "<w:p/>");
        DocxPastedCell Item(string text) => new([new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun(text, new DocxRunFormat(Color: "FF0000"))], ListKind: "number"))]);
        var heading = new DocxPastedCell([new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun("head", null)], "heading 1", "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/></w:style>"))]);
        document.ApplyParagraphEdit(0, new DocxPasteTable(0, 0, 0, Of(new DocxPastedRow([Item("one"), Item("two")]), new DocxPastedRow([heading, Text("p", "q")]))));
        string xml = document.BlockXmlForTest(0);
        string[] lists = [.. Regex.Matches(xml, "<w:numId w:val=\"(\\d+)\"/>").Cast<Match>().Select(match => match.Groups[1].Value)];
        TestReport.Check(lists.Length == 2 && lists[0] == lists[1], $"numbered paragraphs of two cells are one list ({string.Join(", ", lists)})");
        TestReport.Check(Regex.Matches(xml, "<w:color w:val=\"FF0000\"/>").Count >= 2 && xml.Contains("<w:pStyle w:val=\"Heading1\"/>") && xml.Contains(Shaded), $"colours, a style, and the cell's own shading {(xml.Contains("Heading1") ? "" : xml)}");
        document.Undo();
        document.Redo();
        TestReport.Check(document.BlockXmlForTest(0) == xml, "undone and redone");
        using DocxWindowedDocument shaded = open(TableXml("a|b|c/[x]_*d|e|_*f") + "<w:p/>");
        int at = shaded.ParagraphText(0).IndexOf('e');
        shaded.ApplyParagraphEdit(0, new DocxPasteTable(at, 0, at, Copied("1|2/3|4", "A1", "B2")));
        TestReport.Check(Written(shaded.BlockXmlForTest(0)) == "a|b|c/[x]_*d|1|_2/[x]_|3|_4", $"an added row has the shading and the alignment of the last one ({Written(shaded.BlockXmlForTest(0))})");
    }

    private static void RunRefused(Func<string, DocxWindowedDocument> open)
    {
        string locked = TableXml(Nine).Replace("<w:p><w:pPr></w:pPr><w:r><w:t>e</w:t></w:r></w:p>", "<w:sdt><w:sdtPr><w:lock w:val=\"sdtLocked\"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>e</w:t></w:r></w:p></w:sdtContent></w:sdt>");
        using DocxWindowedDocument document = open(locked + "<w:p/>");
        string before = document.BlockXmlForTest(0);
        int At(string text) => document.ParagraphText(0).IndexOf(text, StringComparison.Ordinal);
        bool Refused<T>(DocxParagraphEdit edit) where T : Exception
        {
            try { document.ApplyParagraphEdit(0, edit); return false; } catch (T) { return document.BlockXmlForTest(0) == before && !document.CanUndo; }
        }
        DocxPastedTable two = Copied("1|2/3|4", "A1", "B2");
        // (the cells before the locked one are filled first: the list of their paragraphs is not left in the file)
        var item = new DocxPastedParagraph([new DocxPastedRun("item", null)], ListKind: "number");
        int lists = document.ListCountForTest;
        TestReport.Check(Refused<DocxEditRefusedException>(new DocxPasteTable(0, 0, At("e"), Of(new DocxPastedRow([new DocxPastedCell([new DocxPastedBlock(item)])]))))
                         && Refused<DocxEditRefusedException>(new DocxParagraphReplaceRangeFormatted(0, 0, At("e"), [item, item])) && document.ListCountForTest == lists, "and no list of the refused text stays");
        TestReport.Check(before.Contains("sdtLocked") && Refused<DocxEditRefusedException>(new DocxPasteTable(0, 0, 0, two)) && Refused<DocxEditRefusedException>(new DocxPasteTable(0, 0, At("e"), two))
                         && Refused<DocxEditRefusedException>(new DocxParagraphReplaceRange(0, 0, At("e"), ["x", "y"])), "a locked content control in a cell it goes over: nothing is pasted at all");
        TestReport.Check(Refused<DocxEditRefusedException>(new DocxPasteTable(0, 1, 0, two)), "refused: a selection that ends outside the table");
        TestReport.Check(Refused<ArgumentException>(new DocxPasteTable(0, 0, 0, Of(new DocxPastedRow([]))))
                         && Refused<ArgumentException>(new DocxPasteTable(0, 0, 0, Of(new DocxPastedRow([Text("good"), new DocxPastedCell([new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun("x", new DocxRunFormat(Color: "no colour"))]))])])))),
            "a table without cells and a format that is none: thrown before anything changes");
        document.ApplyParagraphEdit(0, new DocxPasteTable(At("f"), 0, At("f"), Of(new DocxPastedRow([Text("new")]))));
        TestReport.Check(document.BlockXmlForTest(0).Contains("sdtLocked") && document.ParagraphText(0).Contains("new"), "beside it: pasted");
    }

    /// <summary>A small table for the other tests of the cell selection.</summary>
    internal static DocxPastedTable Small => Copied("[x]_*1|2/3,33|4", "A1", "B2");
    internal static DocxPastedTable Rich => Of(new DocxPastedRow([new DocxPastedCell([.. Text("in").Content, new DocxPastedBlock(null, Of(new DocxPastedRow([Text("deep")])))], 2), new DocxPastedCell([], IsCovered: true)], 0),
        new DocxPastedRow([new DocxPastedCell([new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun("item", new DocxRunFormat(Bold: true))], ListKind: "bullet", ListLevel: 1))])], 1));
}
