using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Copied cells pasted where a table is (<see cref="DocxPasteTable"/>), part of --cell-selection: what LibreOffice made of each case of test-data/cell-selection/libreoffice-pasted-cells.txt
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

    private static string Written(string xml) => Written(XElement.Parse(xml.Replace("<w:tbl>", $"<w:tbl xmlns:w=\"{W}\" xmlns:w14=\"w14\">")));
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
        RunManyColumns(body => open(body, null));
        RunInnerLook(body => open(body, null));
        RunTracked(body => open(body, null));
        RunLocks(body => open(body, null));
        RunPageBreaks(body => open(body, null));
        RunDeep(body => open(body, null));
        RunValues(body => open(body, null));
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

    // ---- what stands in the way (Word: scripts/word-paste-review-probe.ps1, word-paste-review-probe2.ps1, run) ----

    private static string Try(Action what) { try { what(); return ""; } catch (Exception e) { return $"{e.GetType().Name}: {e.Message}"; } }
    private static DocxPastedRow Wide(int columns, string name) => new([.. Enumerable.Range(1, columns).Select(i => Text(name + i))]);

    /// <summary>Word's tables have 63 columns: what a copy has past them goes into the last cell, its first paragraph joined to what is there.</summary>
    private static void RunManyColumns(Func<string, DocxWindowedDocument> open)
    {
        static string Ends(DocxWindowedDocument document, int block) => string.Join(" / ", Written(document.BlockXmlForTest(block)).Trim('{', '}').Split('/').Select(row => row.Split('|')).Select(row => $"{row.Length}: {string.Join("|", row.Skip(row.Length - 2))}"));
        using (DocxWindowedDocument document = open(BodyXml("x abcd y")))
        {
            string wrong = Try(() => document.ApplyParagraphEdit(1, new DocxPasteBlocks(2, 1, 2, [new DocxPastedBlock(null, Of(Wide(70, "a"), Wide(3, "b")) with { Widths = [.. Enumerable.Repeat(100, 70)] })])));
            string made = wrong.Length > 0 ? wrong : Ends(document, 2);
            TestReport.Check(made == "63: a62|a63a64a65a66a67a68a69a70 / 3: b2|b3" && Regex.Matches(document.BlockXmlForTest(2), "<w:gridCol ").Count == 63, $"70 columns pasted into the text are 63, the rest in the last cell ({made})");
        }
        using (DocxWindowedDocument document = open(BodyXml("x abcd y")))
        {
            DocxPastedCell[] many = [.. Enumerable.Range(1, 61).Select(i => Text("."))];
            DocxPastedTable inner = Of(new DocxPastedRow([Text("in")]));
            string wrong = Try(() => document.ApplyParagraphEdit(1, new DocxPasteBlocks(2, 1, 2, [new DocxPastedBlock(null, Of(
                new DocxPastedRow([.. many, Text("c"), Text("d1", "d2"), Text("e1", "e2"), Text("f")]),
                new DocxPastedRow([.. many, Text("c"), Text("d") with { Span = 3 }, Text("f"), new DocxPastedCell([])]),
                new DocxPastedRow([.. many, Text("c"), Text("d"), new DocxPastedCell([.. Text("e").Content, new DocxPastedBlock(null, inner), .. Text("g").Content]), Text("f")])))])));
            string made = wrong.Length > 0 ? wrong : Ends(document, 2);
            TestReport.Check(made == "63: c|d1,d2e1,e2f / 63: c|df / 63: c|de,{in},gf", $"paragraphs, a cell over the edge and a table among them, as Word joins them ({made})");
        }
        using (DocxWindowedDocument document = open(TableXml("a,b|c") + "<w:p/>"))
        {
            string wrong = Try(() => document.ApplyParagraphEdit(0, new DocxPasteTable(2, 0, 2, Of(Wide(70, "a")))));
            string made = wrong.Length > 0 ? wrong : Regex.Matches(document.BlockXmlForTest(0), "<w:t[ >]").Count + " " + Written(document.BlockXmlForTest(0));
            TestReport.Check(made.StartsWith("66 a,{a1|", StringComparison.Ordinal) && made.EndsWith("|a63a64a65a66a67a68a69a70},b|c", StringComparison.Ordinal), $"the same in a cell's later paragraph ({made})");
            document.Undo();
            wrong = Try(() => document.ApplyParagraphEdit(0, new DocxPasteTable(0, 0, 0, Of(new DocxPastedRow([new DocxPastedCell([new DocxPastedBlock(null, Of(Wide(64, "a")))])])))));
            made = wrong.Length > 0 ? wrong : Written(document.BlockXmlForTest(0));
            TestReport.Check(made.EndsWith("|a63a64},|c", StringComparison.Ordinal), $"and of a table in a copied cell ({made})");
            document.Undo();
            int leftOut = 0;
            wrong = Try(() => leftOut = document.ApplyParagraphEdit(0, new DocxPasteTable(0, 0, 0, Of(Wide(70, "a")))).CellsLeftOut);
            TestReport.Check(wrong.Length == 0 && Written(document.BlockXmlForTest(0)) == "a1|a2" && leftOut == 68, $"cell by cell the others are left out and counted ({wrong}{leftOut})");
        }
    }

    /// <summary>What the cells of a new table have of the paragraph they are put at: nothing where the copy has its own look, with Merge Formatting its style, alignment and letters (Word, run), no list, page break or id.</summary>
    private static void RunInnerLook(Func<string, DocxWindowedDocument> open)
    {
        const string place = "<w:p w14:paraId=\"1A2B3C4D\" w14:textId=\"77777777\"><w:pPr><w:pStyle w:val=\"Normal\"/><w:keepNext/><w:pageBreakBefore/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>b</w:t></w:r></w:p>";
        static DocxPastedTable Styled(string? style) => Of(new DocxPastedRow([.. new[] { "1", "2" }.Select(text => new DocxPastedCell([new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun(text, null)], style))]))]));
        foreach ((string where, string body, int offset) in new[] { ("a cell's later paragraph", TableXml("a|c").Replace("</w:tc><w:tc>", place + "</w:tc><w:tc>") + "<w:p/>", 2), ("a paragraph", place + "<w:p/>", 0) })
            foreach (string? style in new[] { null, "Normal" })
            {
                using DocxWindowedDocument document = open(body);
                string wrong = Try(() => document.ApplyParagraphEdit(0, offset > 0 ? new DocxPasteTable(offset, 0, offset, Styled(style)) : new DocxPasteBlocks(0, 0, 0, [new DocxPastedBlock(null, Styled(style))])));
                string xml = document.BlockXmlForTest(0), table = wrong.Length > 0 ? wrong : xml.Substring(xml.LastIndexOf("<w:tbl>", StringComparison.Ordinal));
                string[] cells = [.. Regex.Matches(table, "</w:tcPr>(.*?)</w:tc>").Cast<Match>().Select(match => match.Groups[1].Value).Take(2)];
                bool isRight = cells.Length == 2 && !string.Concat(cells).Contains("numPr") && !string.Concat(cells).Contains("paraId") && !string.Concat(cells).Contains("textId")
                    && !cells[1].Contains("pageBreakBefore") && (offset == 0 || !cells[0].Contains("pageBreakBefore")) && Regex.Matches(xml, "paraId").Count <= 1
                    && cells.All(cell => cell.Contains("<w:jc w:val=\"center\"/>") == (style is null) && cell.Contains("<w:b/>") == (style is null));
                TestReport.Check(isRight, $"a table at {where}, {(style is null ? "merged" : "its own look")}: no list, page break or id in its cells {(isRight ? "" : string.Join(" ", cells) + wrong)}");
            }
        // a copied table in a cell that is filled: the same
        using DocxWindowedDocument filled = open(TableXml("a|c").Replace("<w:p><w:pPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>", place) + "<w:p/>");
        string put = Try(() => filled.ApplyParagraphEdit(0, new DocxPasteTable(0, 0, 0, Of(new DocxPastedRow([new DocxPastedCell([new DocxPastedBlock(null, Styled(null)), .. Text("t").Content, new DocxPastedBlock(null, Styled(null))])])))));
        string now = filled.BlockXmlForTest(0);
        TestReport.Check(put.Length == 0 && Written(now) == "{_*1|_*2},_*t,{_*1|_*2},_|c" && Regex.Matches(now, "paraId").Count == 1 && Regex.Matches(now, "<w:tbl>((?!</?w:tbl>).)*</w:tbl>") is { Count: 2 } inner && !inner.Cast<Match>().Any(match => match.Value.Contains("numPr")), $"tables in a cell pasted over: one id, no list in them ({put}{Written(now)} {Regex.Matches(now, "paraId").Count})");
    }

    /// <summary>Tracked text in cells that are emptied or filled goes with the rest, change tracking being off (Word, run; LibreOffice tblcpy.cxx lcl_CpyBox deletes the box's nodes).</summary>
    private static void RunTracked(Func<string, DocxWindowedDocument> open)
    {
        const string by = "w:id=\"9\" w:author=\"x\" w:date=\"2026-01-01T00:00:00Z\"";
        string tracked = TableXml(Nine).Replace("<w:p><w:pPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>", $"<w:p><w:pPr><w:rPr><w:ins {by}/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r><w:ins {by}><w:r><w:t>zz</w:t></w:r></w:ins></w:p>")
            .Replace("<w:p><w:pPr></w:pPr><w:r><w:t>b</w:t></w:r></w:p>", $"<w:p><w:r><w:t>b</w:t></w:r><w:del {by}><w:r><w:delText>gone</w:delText></w:r></w:del></w:p><w:p><w:moveFromRangeStart {by} w:name=\"m\"/><w:moveFrom {by}><w:r><w:t>yy</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id=\"9\"/></w:p>") + "<w:p/>";
        var edits = new (string Name, string Expected, Func<int, int, DocxParagraphEdit> Edit)[]
        {
            ("cells pasted over", "1|2|c/3|4|f/g|h|i", (from, to) => new DocxPasteTable(from, 0, to, Copied("1|2/3|4", "A1", "B2"))),
            ("Delete", "||c/||f/g|h|i", (from, to) => new DocxParagraphReplaceRange(from, 0, to, [""])),
            ("typing", "||c/|Q|f/g|h|i", (from, to) => new DocxParagraphReplaceText(from, to - from, "Q")),
            ("text pasted", "Q|Q|c/Q|Q|f/g|h|i", (from, to) => new DocxParagraphReplaceRangeFormatted(from, 0, to, [new DocxPastedParagraph([new DocxPastedRun("Q", null)])])),
        };
        foreach ((string name, string expected, Func<int, int, DocxParagraphEdit> edit) in edits)
        {
            using DocxWindowedDocument document = open(tracked);
            string text = document.ParagraphText(0), before = document.BlockXmlForTest(0);
            int from = 0, to = text.IndexOf('e');
            string wrong = Try(() => document.ApplyParagraphEdit(0, edit(from, to) with { OfSelection = true })), xml = document.BlockXmlForTest(0);
            bool isRight = wrong.Length == 0 && Written(xml) == expected && !Regex.IsMatch(xml, "<w:(ins|del|moveFrom|delText|moveFromRange)");
            document.Undo();
            TestReport.Check(isRight && document.BlockXmlForTest(0) == before, $"{name} over tracked text: nothing of it stays, all back with undo ({wrong}{Written(xml)}{(Regex.IsMatch(xml, "<w:(ins|del|moveFrom)") ? ", marks stay" : "")})");
        }
    }

    /// <summary>A content control that is not to be deleted (w:lock) refuses whatever would take it with its cell; one whose content alone is locked goes (Word, run).</summary>
    private static void RunLocks(Func<string, DocxWindowedDocument> open)
    {
        var wrong = new List<string>();
        foreach (bool isWhole in new[] { false, true })
            foreach ((string? value, bool isRefused) in new (string?, bool)[] { (null, false), ("unlocked", false), ("contentLocked", false), ("sdtLocked", true), ("sdtContentLocked", true) })
                foreach (string what in new[] { "Delete", "typing", "cells", "text" })
                {
                    string head = $"<w:sdt><w:sdtPr>{(value is null ? "" : $"<w:lock w:val=\"{value}\"/>")}</w:sdtPr><w:sdtContent>";
                    using DocxWindowedDocument document = open(TableXml(Nine).Replace("<w:p><w:pPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>", isWhole ? head + "<w:p><w:r><w:t>a</w:t></w:r></w:p></w:sdtContent></w:sdt>"
                        : "<w:p>" + head + "<w:r><w:t>a</w:t></w:r></w:sdtContent></w:sdt></w:p>") + "<w:p/>");
                    string before = document.BlockXmlForTest(0);
                    int to = document.ParagraphText(0).IndexOf('e');
                    DocxParagraphEdit edit = what switch
                    {
                        "Delete" => new DocxParagraphReplaceRange(0, 0, to, [""]), "typing" => new DocxParagraphReplaceText(0, to, "Q"), "cells" => new DocxPasteTable(0, 0, to, Copied("1|2/3|4", "A1", "B2")),
                        _ => new DocxParagraphReplaceRange(0, 0, to, ["x", "y"]),
                    };
                    bool refused = false;
                    string other = Try(() => { try { document.ApplyParagraphEdit(0, edit with { OfSelection = true }); } catch (DocxEditRefusedException) { refused = true; } });
                    string xml = document.BlockXmlForTest(0);
                    if (other.Length > 0 || refused != isRefused || (refused ? xml != before : xml.Contains("w:sdt"))) wrong.Add($"{value ?? "none"}{(isWhole ? " around the paragraph" : "")}, {what}: {(refused ? "refused" : "made")} {other}");
                }
        TestReport.Check(wrong.Count == 0, $"locked content controls in selected cells, 40 cases as Word's{string.Concat(wrong.Select(one => "\n      " + one))}");
    }

    private static void RunPageBreaks(Func<string, DocxWindowedDocument> open)
    {
        const string head = "<w:p w:rsidR=\"00AB12CD\" w:rsidRDefault=\"00AB12CD\"><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>text</w:t></w:r></w:p>";
        DocxPastedBlock[] pasted = [new DocxPastedBlock(null, Copied("1|2", "A1", "B1"))];
        static string Breaks(string xml) => string.Join(" ", Regex.Matches(xml, "<w:p[ >].*?</w:p>").Cast<Match>().Select(match => (match.Value.Contains("pageBreakBefore") ? "^" : "") + Regex.Replace(match.Value, "<[^>]*>", "")));
        using (DocxWindowedDocument document = open(head + "<w:p/>"))
        {
            string wrong = Try(() => document.ApplyParagraphEdit(0, new DocxPasteBlocks(0, 0, 0, pasted)));
            TestReport.Check(wrong.Length == 0 && Breaks(document.BlockXmlForTest(0)) == "^1 2" && Breaks(document.BlockXmlForTest(1)) == "text", $"a page break of a paragraph with attributes goes to the table before it ({wrong}{Breaks(document.BlockXmlForTest(0))})");
            document.Undo();
            wrong = Try(() => document.ApplyParagraphEdit(0, new DocxInsertTable(0, 1, 2)));
            TestReport.Check(wrong.Length == 0 && Breaks(document.BlockXmlForTest(0)).StartsWith("^", StringComparison.Ordinal) && Breaks(document.BlockXmlForTest(1)) == "text", $"to a new table too ({wrong}{Breaks(document.BlockXmlForTest(0))})");
        }
        // ndtbl.cxx lcl_transferTableBreaks: a table in a table has the break of the one around it when it is the first thing in its first cell, and no paragraph's
        foreach ((string cell, string expected) in new[] { ("a", "^  text c"), ("c", "a   ^text") })
        {
            using DocxWindowedDocument document = open(TableXml("a|c").Replace($"<w:p><w:pPr></w:pPr><w:r><w:t>{cell}</w:t></w:r></w:p>", head) + "<w:p/>");
            string wrong = Try(() => document.ApplyParagraphEdit(0, new DocxInsertTable(cell == "a" ? 0 : 2, 1, 2)));
            TestReport.Check(wrong.Length == 0 && Breaks(document.BlockXmlForTest(0)) == expected, $"a new table in the {(cell == "a" ? "first" : "second")} cell, before a paragraph with a page break ({wrong}{Breaks(document.BlockXmlForTest(0))})");
        }
        using DocxWindowedDocument pastedIn = open(TableXml("a|c").Replace("<w:p><w:pPr></w:pPr><w:r><w:t>c</w:t></w:r></w:p>", head) + "<w:p/>");
        string put = Try(() => pastedIn.ApplyParagraphEdit(0, new DocxPasteBlocks(2, 0, 2, [.. pasted, .. Text("e").Content])));
        TestReport.Check(put.Length == 0 && Breaks(pastedIn.BlockXmlForTest(0)) == "a 1 2 ^etext", $"and a pasted one ({put}{Breaks(pastedIn.BlockXmlForTest(0))})");
        // the page starts with a table in the first cell, which goes: with whatever then stands first there
        foreach ((string what, DocxPastedTable copy, string expected) in new[] { ("text", Of(new DocxPastedRow([Text("e", "f")])), "^e f e f"),
            ("a table", Of(new DocxPastedRow([new DocxPastedCell([.. pasted, .. Text("e").Content])])), "^1 2 e 1 2 e") })
        {
            using DocxWindowedDocument document = open(TableXml("{x|y},a|c").Replace("<w:p><w:pPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>", head) + "<w:p/>");
            string before = Breaks(document.BlockXmlForTest(0));
            int a = document.ParagraphText(0).IndexOf('a'), c = document.ParagraphText(0).IndexOf('c');
            string wrong = Try(() => document.ApplyParagraphEdit(0, new DocxPasteTable(a, 0, c, copy) { OfSelection = true }));
            TestReport.Check(before == "^text y a c" && wrong.Length == 0 && Breaks(document.BlockXmlForTest(0)) == expected, $"the first cell begins with a table that has the page break, {what} over it ({before}; {wrong}{Breaks(document.BlockXmlForTest(0))})");
        }
        // a copied cell that begins with a table, put over the cell the page starts with, and over another one
        DocxPastedTable begins = Of(new DocxPastedRow([new DocxPastedCell([.. pasted, .. Text("e").Content])])), ends = Of(new DocxPastedRow([new DocxPastedCell([.. Text("e").Content, .. pasted])]));
        foreach ((string cell, DocxPastedTable copy, string expected) in new[] { ("a", begins, "^1 2 e c"), ("c", begins, "a 1 2 ^e"), ("a", ends, "^e 1 2  c") })
        {
            using DocxWindowedDocument document = open(TableXml("a|c").Replace($"<w:p><w:pPr></w:pPr><w:r><w:t>{cell}</w:t></w:r></w:p>", head) + "<w:p/>");
            int at = cell == "a" ? 0 : 2;
            string wrong = Try(() => document.ApplyParagraphEdit(0, new DocxPasteTable(at, 0, at, copy)));
            TestReport.Check(wrong.Length == 0 && Breaks(document.BlockXmlForTest(0)) == expected, $"the {(cell == "a" ? "first" : "second")} cell, with a page break, filled with a copy that {(copy == begins ? "begins" : "ends")} with a table ({wrong}{Breaks(document.BlockXmlForTest(0))})");
        }
    }

    /// <summary>Tables in one another past what is written: the text of the inner ones goes into the last one's cell.</summary>
    private static void RunDeep(Func<string, DocxWindowedDocument> open)
    {
        DocxPastedTable deep = Of(new DocxPastedRow([Text("t60"), Text("u60")]));
        for (int i = 59; i > 0; i--) deep = Of(new DocxPastedRow([new DocxPastedCell([.. Text("t" + i).Content, new DocxPastedBlock(null, deep)])]));
        foreach (bool isInTable in new[] { false, true })
        {
            using DocxWindowedDocument document = open((isInTable ? TableXml("a|b") : "") + "<w:p/>");
            string wrong = Try(() => document.ApplyParagraphEdit(0, isInTable ? new DocxPasteTable(0, 0, 0, deep) : new DocxPasteBlocks(0, 0, 0, [new DocxPastedBlock(null, deep)]))), xml = document.BlockXmlForTest(0);
            string[] texts = [.. Regex.Matches(xml, "<w:t[^>]*>([tu]\\d+)</w:t>").Cast<Match>().Select(match => match.Groups[1].Value)];
            TestReport.Check(wrong.Length == 0 && texts.SequenceEqual([.. Enumerable.Range(1, 60).Select(i => "t" + i), "u60"]) && Regex.Matches(xml, "<w:tbl>").Count == 32, $"60 tables in one another: 32 tables, all of the text ({wrong}{texts.Length} texts, {Regex.Matches(xml, "<w:tbl>").Count} tables)");
        }
    }

    /// <summary>
    /// Values at and past the edge of what the schema (ECMA-376 wml.xsd, element by element) and Word (scripts/word-table-limits-probe.ps1, run) take. All that are taken are written to one file, which
    /// the schema check goes over (docx-package-save.yml: FastDocView.SchemaCheck).
    /// </summary>
    private static void RunValues(Func<string, DocxWindowedDocument> open)
    {
        // (in which properties; the element; what is taken; what is not)
        const string width = "0 5 31680 5%", noWidth = "-5 31681 1e3 5px 700% 0x5 -5%";
        (string In, string Element, string Taken, string LeftOut)[] values =
        [
            ("tblPr", "<w:tblW w:w=\"#\" w:type=\"dxa\"/>", width, noWidth), ("tblPr", "<w:tblW w:w=\"5\" w:type=\"#\"/>", "nil pct dxa auto", "px 5"),
            ("tblPr", "<w:tblInd w:w=\"#\" w:type=\"dxa\"/>", "-31680 -5 0 31680", "-31681 31681"), ("tblPr", "<w:tblCellSpacing w:w=\"#\" w:type=\"dxa\"/>", "0 20", "-20 31681"),
            ("tblPr", "<w:jc w:val=\"#\"/>", "left center right start end", "both distribute middle"), ("trPr", "<w:jc w:val=\"#\"/>", "left center right start end", "both"),
            ("tblPr", "<w:tblLook w:val=\"#\"/>", "04A0 0000 ffff", "A 4A0 004A0 000004A0 04G0"), ("tblPr", "<w:tblLayout w:type=\"#\"/>", "fixed autofit", "auto"),
            ("tblPr", "<w:tblOverlap w:val=\"#\"/>", "never overlap", "always"), ("tblPr", "<w:bidiVisual w:val=\"#\"/>", "0 1 true false on off", "yes 2"),
            ("tblPr", "<w:tblpPr w:tblpX=\"#\"/>", "-31680 5", "5% 31681 -31681"), ("tblPr", "<w:tblpPr w:leftFromText=\"#\"/>", "0 180", "-5 5% 31681"),
            ("tblPr", "<w:tblpPr w:tblpXSpec=\"#\"/>", "left center right inside outside", "top inline"), ("tblPr", "<w:tblpPr w:tblpYSpec=\"#\"/>", "inline top center bottom inside outside", "left"),
            ("tblPr", "<w:tblpPr w:horzAnchor=\"#\"/>", "text margin page", "cell"), ("tblPr", "<w:tblStyleRowBandSize w:val=\"#\"/>", "1 3", "-1 1.5 5% 1pt"),
            ("tblPr", "<w:tblCellMar><w:left w:w=\"#\" w:type=\"dxa\"/></w:tblCellMar>", "0 108 31680", "-100 31681"),
            ("tblPr", "<w:tblBorders><w:top w:val=\"#\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/></w:tblBorders>", "nil none single thinThickThinSmallGap dashSmallGap inset", "apples solid"),
            ("trPr", "<w:trHeight w:val=\"#\"/>", "0 5 31680", "-5 5% 31681"), ("trPr", "<w:trHeight w:val=\"5\" w:hRule=\"#\"/>", "auto exact atLeast", "least"), ("trPr", "<w:cantSplit w:val=\"#\"/>", "0 on", "-1"),
            ("tcPr", "<w:tcW w:w=\"#\" w:type=\"dxa\"/>", width, noWidth), ("tcPr", "<w:tcMar><w:left w:w=\"#\" w:type=\"dxa\"/></w:tcMar>", "0 108", "-100 31681"),
            ("tcPr", "<w:tcBorders><w:top w:val=\"single\" w:sz=\"#\" w:space=\"0\" w:color=\"auto\"/></w:tcBorders>", "0 2 96 255", "-1 256 5pt 1.5"),
            ("tcPr", "<w:tcBorders><w:tl2br w:val=\"single\" w:space=\"#\"/></w:tcBorders>", "0 31", "-1 32 2pt"), ("tcPr", "<w:tcBorders><w:top w:val=\"single\" w:color=\"#\"/></w:tcBorders>", "auto 00ff00", "red 0F0 #00FF00"),
            ("tcPr", "<w:tcBorders><w:top w:val=\"single\" w:themeColor=\"#\"/></w:tcBorders>", "accent1 text2", "accent9"), ("tcPr", "<w:tcBorders><w:top w:val=\"single\" w:themeColor=\"accent1\" w:themeTint=\"#\"/></w:tcBorders>", "99 0f", "9 099 G0"),
            ("tcPr", "<w:shd w:val=\"#\" w:color=\"auto\" w:fill=\"00FF00\"/>", "nil clear pct12 thinDiagCross", "pct11 grey"), ("tcPr", "<w:shd w:val=\"clear\" w:fill=\"#\"/>", "auto AABBCC", "red"),
            ("tcPr", "<w:shd w:val=\"clear\" w:themeFill=\"accent1\" w:themeFillTint=\"#\"/>", "33", "9"), ("tcPr", "<w:vAlign w:val=\"#\"/>", "top center both bottom", "middle"),
            ("tcPr", "<w:textDirection w:val=\"#\"/>", "lrTb tbRl btLr lrTbV tbRlV tbLrV", "sideways"),
            ("pPr", "<w:jc w:val=\"#\"/>", "left center right start end both", "middle"), ("pPr", "<w:spacing w:before=\"#\"/>", "0 240", "-5 5% 31681"), ("pPr", "<w:spacing w:line=\"#\" w:lineRule=\"auto\"/>", "240 -240", "5% 31681"),
            ("pPr", "<w:spacing w:beforeLines=\"#\"/>", "0 100", "1.5 5% 1pt"), ("pPr", "<w:ind w:left=\"#\"/>", "-720 720", "5% 31681"), ("pPr", "<w:ind w:hanging=\"#\"/>", "0 360", "-360 5%"), ("pPr", "<w:ind w:leftChars=\"#\"/>", "-100 100", "1.5 1cm"),
            ("rPr", "<w:sz w:val=\"#\"/>", "2 24 3276", "-2 0 5% 3277 1.5"), ("rPr", "<w:spacing w:val=\"#\"/>", "-20 20", "5% 31681"), ("rPr", "<w:color w:val=\"#\"/>", "auto 00FF00", "red"),
            ("rPr", "<w:u w:val=\"#\"/>", "single words none wavyDouble", "line"), ("rPr", "<w:vertAlign w:val=\"#\"/>", "baseline superscript subscript", "sub"),
            ("rPr", "<w:rFonts w:asciiTheme=\"#\"/>", "minorHAnsi majorBidi", "minor"), ("rPr", "<w:b w:val=\"#\"/>", "0 1", "yes"),
        ];
        var wrong = new List<string>();
        foreach ((string given, string expected) in new[] { ("<w:tcPr><w:tcW w:w=\"12.5pt\" w:type=\"dxa\"/></w:tcPr>", "<w:tcW w:w=\"250\" w:type=\"dxa\"/>"), ("<w:trPr><w:trHeight w:val=\"1in\"/></w:trPr>", "<w:trHeight w:val=\"1440\"/>"),
            ("<w:tblPr><w:tblInd w:w=\"-1cm\" w:type=\"dxa\"/><w:tblCaption w:val=\"5cm\"/></w:tblPr>", "<w:tblInd w:w=\"-567\" w:type=\"dxa\"/><w:tblCaption w:val=\"5cm\"/>"), ("<w:tcPr><w:tcW w:w=\"900in\" w:type=\"dxa\"/></w:tcPr>", "") })
            if (string.Concat(DocxPastedProperties.Read(given, "w:").Select(one => one.Xml)) is var measured && measured != expected) wrong.Add($"{given}: {measured}");
        var taken = new List<DocxPastedBlock>();
        var styles = new List<string>();
        foreach ((string within, string element, string good, string bad) in values)
        {
            Match own = Regex.Match(element, "w:(\\w+)=\"#\"");
            string of = Regex.Match(element, "<w:(\\w+)[^<>]*#").Groups[1].Value;
            foreach (string value in (good + " " + bad).Split(' '))
            {
                string xml = $"<w:{within}>{element.Replace("#", value)}</w:{within}>", made;
                bool isGood = good.Split(' ').Contains(value);
                if (within is "pPr" or "rPr") made = DocxPastedProperties.Style($"<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"V{styles.Count}\"><w:name w:val=\"V{styles.Count}\"/>{xml}</w:style>") ?? "";
                else made = string.Concat(DocxPastedProperties.Read(xml, "w:").Select(one => one.Xml));
                // (what is not taken goes with its element or alone, never as another value; what is taken stands as it came)
                Match stands = Regex.Match(made, $"<w:{of}(?=[ />])[^>]* w:{own.Groups[1].Value}=\"([^\"]*)\"");
                if (isGood ? stands.Groups[1].Value != value : stands.Success) { wrong.Add($"{within} {element.Replace("#", value)}: {(isGood ? "left out" : "taken")}"); }
                // (the schema has them, the Open XML SDK's validator does not: older)
                if (isGood && (element.Contains("bidiVisual") || element.Contains("cantSplit")) && value is not ("on" or "off") || element.Contains("BandSize") || within != "pPr" && value is "start" or "end" || element.Contains("vAlign") && value == "both") continue;
                if (within is "pPr" or "rPr") { styles.Add(made); continue; }
                DocxPastedTable table = Of(new DocxPastedRow([Text("v") with { Properties = within == "tcPr" ? xml : null }]) { Properties = within == "trPr" ? xml : null }) with { Properties = within == "tblPr" ? xml : "<w:tblPr></w:tblPr>" };
                taken.Add(new DocxPastedBlock(null, table));
            }
        }
        for (int i = 0; i < styles.Count; i++) taken.Add(new DocxPastedBlock(null, Of(new DocxPastedRow([Text("s")])) with { Properties = $"<w:tblPr><w:tblStyle w:val=\"V{i}\"/></w:tblPr>", Styles = [styles[i]] }));
        TestReport.Check(wrong.Count == 0, $"{values.Sum(one => (one.Taken + " " + one.LeftOut).Split(' ').Length)} values of a table's properties, each taken or left out as the schema and Word have it{string.Concat(wrong.Select(one => "\n      " + one))}");
        string path = DocxFormatEditTest.WritePackage("pasted-properties.docx", "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>", "<w:p/>");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxPasteBlocks(0, 0, 0, [.. taken]));
            document.SaveEdits();
        }
        TestReport.Check(new FileInfo(path).Length > 0, $"all {taken.Count} pasted into one file, for the schema check: {path}");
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
