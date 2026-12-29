using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Editing tables (<see cref="DocxInsertTable"/>, <see cref="DocxTableEdit"/>, text and formatting in cells): the table's text as the
/// page draws it, every edit one undo step that gives the bytes back, the index kept locally, journal replay, save + reopen.
/// </summary>
public static class DocxTableEditTest
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string RtlDefaults = "<w:docDefaults><w:pPrDefault><w:pPr><w:bidi/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"H1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>";
    /// <summary>Known to the document, a table put in adds no style. (The first one in a document without it does; its undo makes the index anew.)</summary>
    private const string GridStyle = "<w:style w:type=\"table\" w:styleId=\"TableGrid\"><w:name w:val=\"Table Grid\"/></w:style>";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };

    public static void Run()
    {
        TestReport.Step("Docx tables: insert, type and format in cells, rows, delete, undo, journal, save");
        RunInsertAndType();
        RunPlaces();
        RunCellsOfThePlace();
        RunExistingTable();
        RunRanges();
        RunCellContents();
        RunNewCellsHoldNothing();
        RunDeletedBesideTrackedRows();
        RunRowsAndColumns();
        RunDeletedColumnWidths();
        RunMergedRowsAndColumns();
        RunMergeAndSplit();
        RunBigDocument();
        RunBytesPerKey();
        RunBigTable();
        RunTableOver4MB();
        RunRowsReadPerKey();
        RunSmallCutAtTableEdge();
        RunRowsReadPerCommand();
        RunRowsInControls();
        RunMergeOverDeletedRow();
        RunCellMargins();
        RunWrappedRowsFirst();
        foreach (int seed in new[] { 1, 2, 3, 4 }) RunRandomInRows(seed, hasWrappedFirst: false);
        foreach (int seed in new[] { 5, 6, 7, 8 }) RunRandomInRows(seed, hasWrappedFirst: true);
        foreach (int seed in new[] { 1, 2, 3, 4, 5, 6 }) RunRowsAsWhole(seed, hasWrappedRows: seed % 3 == 0);
        // (a split that gives the rows as they were)
        foreach (int seed in new[] { 118, 216, 246, 252, 310 }) RunRowsAsWhole(seed, hasWrappedRows: true);
        foreach (int seed in new[] { 11, 12, 13, 14 }) RunRowsAsWhole(seed, hasWrappedRows: true, hasWrappedFirst: true);
        RunEditedRowsSaved();
        RunOnlyDeletedNotSaved();
        RunRowsSavedForWord();
    }

    private static string P(string text, string properties = "") => $"<w:p>{(properties.Length > 0 ? $"<w:pPr>{properties}</w:pPr>" : "")}<w:r><w:t>{text}</w:t></w:r></w:p>";

    /// <summary>The block's text read from its HTML, marks put as the page puts them: what the page compares with <see cref="DocxWindowedDocument.ParagraphText"/>.</summary>
    private static string DrawnText(DocxWindowedDocument document, int block)
    {
        string html = document.RenderBlocks(block, 1)[0].Html;
        var text = new StringBuilder();
        var cells = new Stack<int>();
        int cell = 0, lastCell = -1;
        foreach (Match tag in Regex.Matches(html, @"<(/?)(td|p|h[1-6])\b[^>]*>"))
        {
            bool isClose = tag.Groups[1].Length > 0;
            if (tag.Groups[2].Value == "td") { if (isClose) cells.Pop(); else cells.Push(++cell); continue; }
            if (isClose) continue;
            if (lastCell >= 0) text.Append(lastCell == cells.Peek() ? '\r' : '\x07');
            lastCell = cells.Peek();
            int start = tag.Index + tag.Length, end = html.IndexOf("</" + tag.Groups[2].Value + ">", start, StringComparison.Ordinal);
            text.Append(System.Net.WebUtility.HtmlDecode(Regex.Replace(html.Substring(start, end - start), "<[^>]*>", "")));
        }
        return text.ToString();
    }

    private static DocxWindowedDocument OpenTable(int rows, out string table, int fillerLength = 0, WordIndexPolicy? policy = null)
    {
        table = "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>"
                + string.Concat(Enumerable.Range(0, rows).Select(row => $"<w:tr><w:tc>{P("אב " + row + new string('x', fillerLength))}</w:tc><w:tc>{P("aaaa")}</w:tc></w:tr>")) + "</w:tbl>";
        DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"table-{rows}-rows{(fillerLength > 0 ? "-long" : "")}-v1.docx", RtlDefaults + GridStyle, P("before") + table + P("after")), policy ?? InMemory);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "x"));      // the live body made
        document.Undo();
        return document;
    }

    /// <summary>Each key in a cell writes the same bytes in a table of 10 rows and of 2,000: what the key changed, never the table.</summary>
    private static void RunBytesPerKey()
    {
        var written = new List<string>();
        foreach (int rows in new[] { 10, 2000 })
        {
            using DocxWindowedDocument document = OpenTable(rows, out _);
            int cell = document.ParagraphText(1).IndexOf("aaaa", StringComparison.Ordinal);
            var keys = new List<long>();
            string named = "";
            void Key(DocxParagraphEdit edit, bool turns = false)
            {
                long before = document.BytesWrittenForTest;
                document.ApplyParagraphEdit(1, edit);
                keys.Add(document.BytesWrittenForTest - before);
                (long removed, long inserted) = document.LastChangeBytesForTest;
                // a letter of the other direction than its run's gets a run of its own (DocxTextDirection), written with it
                if (removed + inserted > (turns ? 100 : 32)) named = $"{removed} + {inserted} bytes";
            }
            for (int i = 0; i < 6; i++) Key(new DocxParagraphReplaceText(cell + 2 + i, 0, "b", ContinuesUndoStep: i > 0));
            Key(new DocxParagraphReplaceText(cell + 7, 1, "", ContinuesUndoStep: true));      // Backspace
            Key(new DocxParagraphReplaceText(1, 0, "ג"), turns: true);                                     // another cell
            Key(new DocxParagraphReplaceText(2, 0, "&", ContinuesUndoStep: true), turns: true);      // (joined to the letter's step)
            CheckIndex(document, $"typed in a table of {rows} rows");
            written.Add(string.Join(" ", keys));
            TestReport.Check(keys.Where((_, key) => key != 7).All(bytes => bytes <= 16) && keys[7] <= 100, $"no key writes more than a few bytes, a letter of the other direction its run, in a table of {rows} rows");
            TestReport.Check(named == "", $"and its undo step names no more than it changed {named}");
        }
        TestReport.Check(written[0] == written[1], $"bytes written by each key in a table of 10 rows ({written[0]}) and of 2,000 ({written[1]}): the same");
    }

    /// <summary>Typing in the cells of a table of about 500 KB, in many places: the bytes are right, a run of typing is one undo step, and only the letters are written.</summary>
    private static void RunBigTable()
    {
        const int typed = 300;
        using DocxWindowedDocument document = OpenTable(2000, out string table);
        string original = Body(document), text = document.ParagraphText(1);
        long before = document.BytesWrittenForTest;
        var random = new Random(20261224);
        int runs = 0, turned = 0;
        var times = new List<double>();
        for (int done = 0; done < typed; runs++)
        {
            int at = text.IndexOf('a', random.Next(text.Length / 2)) + random.Next(4);
            bool goesOn = false;
            for (int letters = random.Next(1, 6); letters > 0 && done < typed; letters--, done++, at++)
            {
                string letter = random.Next(3) switch { 0 => "a", 1 => "ג", _ => "&" };      // the letter beside it, two bytes, an entity
                var watch = Stopwatch.StartNew();
                document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(at, 0, letter, ContinuesUndoStep: goesOn));
                times.Add(watch.Elapsed.TotalMilliseconds);
                goesOn = true;
                if (letter == "ג") turned++;
                text = text.Insert(at, letter);
            }
        }
        long written = document.BytesWrittenForTest - before;
        string edited = Body(document);
        TestReport.Step(FormattableString.Invariant($"a key in a table of 2,000 rows, median: {times.OrderBy(time => time).ElementAt(times.Count / 2):0.0} ms (longest {times.Max():0.0}, {times.Count} keys)"));
        TestReport.Check(document.ParagraphText(1) == text, $"{typed} letters typed in {runs} places of a table of {table.Length / 1024} KB are where they were typed");
        TestReport.Check(turned > 0 && written <= typed * 5 + turned * 180, $"they write {written} bytes: the letters, 5 bytes at most each, and for {turned} of the other direction than their run a run each and the rest of the one cut");
        CheckIndex(document, "a big table typed in");
        int undone = 0;
        while (document.CanUndo) { document.Undo(); undone++; }
        TestReport.Check(undone == runs && Body(document) == original, $"one undo step a place ({undone} of {runs}), and the bytes as they were");
        while (document.CanRedo) document.Redo();
        TestReport.Check(Body(document) == edited, "redone: the typed bytes again");
        CheckIndex(document, "a big table typed in, undone and redone");
    }

    /// <summary>A table over 4 MB typed in at more places than it has pieces: each key writes its letter, at the last place as at the first.</summary>
    private static void RunTableOver4MB()
    {
        const int places = 100;
        using DocxWindowedDocument document = OpenTable(2000, out string table, fillerLength: 2300);
        string text = document.ParagraphText(1), original = Body(document);
        long before = document.BytesWrittenForTest;
        for (int i = 0, at = 0; i < places; i++)
        {
            at = text.IndexOf("aaaa", at + 1, StringComparison.Ordinal);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(at + 2 + i, 0, "b"));       // each letter before moved the text by one
        }
        long written = document.BytesWrittenForTest - before;
        TestReport.Check(Encoding.UTF8.GetByteCount(table) > 4 << 20 && written <= places, $"{places} places typed in, in a table of {Encoding.UTF8.GetByteCount(table) >> 10} KB: {written} bytes written");
        while (document.CanUndo) document.Undo();
        TestReport.Check(Body(document) == original, "all undone: the bytes as they were");
        CheckIndex(document, "a table over 4 MB typed in and undone");
    }

    /// <summary>A key in a cell, its undo and its redo read one row, in a table of 10 rows as in one of 20,000: the table is read whole once, when the caret comes into it.</summary>
    private static void RunRowsReadPerKey()
    {
        foreach (int rows in new[] { 10, 2000, 20000 })
        {
            using DocxWindowedDocument document = OpenTable(rows, out _);
            var watch = Stopwatch.StartNew();
            string text = document.ParagraphText(1);
            double entry = watch.Elapsed.TotalMilliseconds;
            int tables = document.TablesReadForTest, most = 0;
            var times = new List<double>();
            void Read(Action action)
            {
                int before = document.TableRowsReadForTest;
                watch.Restart();
                action();
                times.Add(watch.Elapsed.TotalMilliseconds);
                most = Math.Max(most, document.TableRowsReadForTest - before);
            }
            // the first row's last cell, one in the middle, the last row's
            foreach (int cell in new[] { text.IndexOf("aaaa", StringComparison.Ordinal), text.IndexOf("aaaa", text.Length / 2, StringComparison.Ordinal), text.Length - 4 })
            {
                for (int i = 0; i < 5; i++) Read(() => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(cell + i, 0, "b", ContinuesUndoStep: i > 0)));
                Read(() => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(cell + 4, 1, "", ContinuesUndoStep: true)));
                Read(() => document.Undo());
                Read(() => document.Redo());
                Read(() => document.Undo());
            }
            bool isFresh = document.TableRowsMatchFreshRead(1, out double held);
            TestReport.Check(document.TablesReadForTest == tables && most == 1 && isFresh, $"{rows} rows: a key, an undo and a redo read {most} row, the table {document.TablesReadForTest - tables} times");
            TestReport.Check(held < 13, FormattableString.Invariant($"and {held:0.0} bytes are held for a row"));
            TestReport.Step(FormattableString.Invariant($"{rows} rows: the read when the caret comes in {entry:0.0} ms, a key's median {times.OrderBy(time => time).ElementAt(times.Count / 2):0.00} ms (longest {times.Max():0.0})"));
            document.ParagraphText(2);
            TestReport.Check(document.HoldsTableRowsForTest, "the caret in the paragraph after the table: its rows stay held");
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "b"));
            TestReport.Check(document.TablesReadForTest == tables && document.TableRowsMatchFreshRead(1, out _), "and a key in it then reads its row alone");
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "b"));
            TestReport.Check(document.HoldsTableRowsForTest && document.TableRowsMatchFreshRead(1, out _), "an edit of another block keeps them");
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, 0, 0, ["", ""]));
            TestReport.Check(document.HoldsTableRowsForTest && document.TableRowsMatchFreshRead(2, out _), "a new paragraph before the table moves them with it");
        }
    }

    /// <summary>
    /// A small cut out of a table's last cell into the paragraph after it, or out of a paragraph into a table's first row: the same rows read and the same bytes written in a table of 10 rows
    /// as in one of 2,000, what the whole table's way gives, undone and made again; the next key in the table the cut began in reads its row, not the table.
    /// </summary>
    private static void RunSmallCutAtTableEdge()
    {
        var costs = new Dictionary<bool, (int Rows, long Bytes)>();
        foreach (int rows in new[] { 10, 2000 })
            foreach (bool startsInTable in new[] { true, false })
            {
                string what = $"{rows} rows, a cut {(startsInTable ? "from the last cell into the paragraph after" : "from the paragraph before into the first row")}";
                using DocxWindowedDocument document = OpenTable(rows, out _);
                string text = document.ParagraphText(1), original = Body(document);
                (int block, DocxParagraphReplaceRange cut) = startsInTable
                    ? (1, new DocxParagraphReplaceRange(text.Length - 2, 2, 2, [""]))
                    : (0, new DocxParagraphReplaceRange(2, 1, 1, [""]));
                document.ParagraphText(1);      // the caret in the table: its rows are held
                (int read, long written, int tables) = (document.TableRowsReadForTest, document.BytesWrittenForTest, document.TablesReadForTest);
                document.ApplyParagraphEdit(block, cut);
                (int Rows, long Bytes) cost = (document.TableRowsReadForTest - read, document.BytesWrittenForTest - written);
                string made = Body(document);
                TestReport.Check(made != original && document.TablesReadForTest == tables, $"{what}: made, the table read whole {document.TablesReadForTest - tables} times");
                if (!costs.TryGetValue(startsInTable, out (int Rows, long Bytes) small)) costs[startsInTable] = cost;
                else TestReport.Check(cost.Rows == small.Rows && Math.Abs(cost.Bytes - small.Bytes) <= 16, $"{what}: {cost.Rows} rows read and {cost.Bytes} bytes written, as in 10 rows ({small.Rows}, {small.Bytes})");
                CheckIndex(document, what);
                document.Undo();
                TestReport.Check(Body(document) == original, $"{what}, undone: the bytes as they were");
                document.Redo();
                TestReport.Check(Body(document) == made, $"{what}, made again: the same");
                document.Undo();
                DocxWindowedDocument.ReadsAllRowsForTest = true;
                try { document.ApplyParagraphEdit(block, cut); } finally { DocxWindowedDocument.ReadsAllRowsForTest = false; }
                TestReport.Check(Body(document) == made, $"{what}: from the whole table the same");
                document.Undo();
                if (!startsInTable) continue;
                document.ParagraphText(1);
                document.ApplyParagraphEdit(block, cut);
                (read, tables) = (document.TableRowsReadForTest, document.TablesReadForTest);
                document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(text.Length - 2, 0, "b"));
                TestReport.Check(document.TablesReadForTest == tables && document.TableRowsReadForTest - read <= 1 && document.TableRowsMatchFreshRead(1, out _), $"{what}: the next key there reads {document.TableRowsReadForTest - read} row, the table {document.TablesReadForTest - tables} times");
            }
    }

    /// <summary>
    /// A big document whose file another program changed: of a table edited, the rows changed are saved whole to the new file, the others not, with only something
    /// deleted in them too; of the paragraphs, those edited, bold put in the middle of one among its changes. What was undone is not there. The file's bytes held for that are those rows' and that paragraph's.
    /// </summary>
    private static void RunEditedRowsSaved()
    {
        using DocxWindowedDocument document = OpenTable(2000, out _, policy: new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar });
        string Text() => document.ParagraphText(1);
        void Type(string row, int at, int length, string text) => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(Text().IndexOf(row, StringComparison.Ordinal) + at, length, text));
        Type("אב 700\a", 3, 0, "typed ");
        // the end of one row's text and the start of the next one's; the last row; one typed in and undone
        Type("אב 900\a", 9, 6, "over");
        Type("אב 1999\a", 8, 0, "last ");
        Type("אב 702\a", 3, 0, "undone ");
        document.Undo();
        // only deleted: the end of a cell's text, its middle, all of another; one undone
        Type("אב 800\a", 3, 3, "");
        Type("אב 850\a", 4, 1, "");
        Type("אב 860\a", 7, 4, "");
        Type("אב 704\a", 3, 1, "");
        document.Undo();
        long held = document.HeldOfFileBytesForTest;
        document.ApplyParagraphEdit(2, new DocxParagraphFormatRange(1, 2, 3, new DocxRunFormat(Bold: true)));
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(3, 3, ""));
        string path = document.FilePath, copy = Path.Combine(Path.GetDirectoryName(path)!, "table-edited-rows-copy.docx");
        File.Delete(copy);
        DateTime written = File.GetLastWriteTimeUtc(path);
        File.SetLastWriteTimeUtc(path, written.AddHours(1));
        string saved;
        try { document.SaveEditedTextAsCopy(copy); }
        finally { File.SetLastWriteTimeUtc(path, written); }
        using (var zip = System.IO.Compression.ZipFile.OpenRead(copy))
        using (Stream part = zip.GetEntry("word/document.xml")!.Open())
            saved = string.Join("|", XDocument.Load(part).Descendants(W + "p").Select(paragraph => string.Concat(paragraph.Descendants(W + "t").Select(text => text.Value))));
        const string expected = "bef|אב typed 700|aaaa|אב |aaaa|אב 80|aaaa|אב 860||||over||אב 1999|last aaaa|after";
        TestReport.Check(saved == expected, $"the file changed outside: the rows changed and the paragraphs edited are saved whole ({saved})");
        TestReport.Check(held is > 0 and < 4000, $"{held} bytes of the table are held for it");
    }

    /// <summary>All the text of some paragraphs of a big document deleted: there is none to save beside the file another program changed: told, and no file; with a letter typed elsewhere there is one.</summary>
    private static void RunOnlyDeletedNotSaved()
    {
        string body = string.Concat(Enumerable.Range(0, 200).Select(i => P($"line {i}")));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("only-deleted-v1.docx", RtlDefaults, body), new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar });
        document.ScanAhead(int.MaxValue);
        string path = document.FilePath, copy = Path.Combine(Path.GetDirectoryName(path)!, "only-deleted-copy.docx");
        File.Delete(copy);
        bool Saved()
        {
            DateTime written = File.GetLastWriteTimeUtc(path);
            File.SetLastWriteTimeUtc(path, written.AddHours(1));
            try { return document.SaveEditedTextAsCopy(copy); }
            finally { File.SetLastWriteTimeUtc(path, written); }
        }
        document.ApplyParagraphEdit(20, new DocxParagraphReplaceRange(0, 22, 7, [""]));
        TestReport.Check(document.ParagraphText(20).Length == 0 && document.ParagraphText(21) == "line 23" && !Saved() && !File.Exists(copy), "all of three paragraphs deleted: nothing to save, and no empty file");
        document.ApplyParagraphEdit(40, new DocxParagraphReplaceText(0, 0, "typed "));
        TestReport.Check(Saved() && File.Exists(copy), "a letter typed: the file is written");
    }

    /// <summary>
    /// A document read from its file and saved by the ranges of it that changed: in a table of 60 rows, a cell typed in, one with its end deleted, rows put in, rows deleted, cells
    /// merged and one split. Read back it is what was edited; the file is the one Word opens (docx-package-save.yml).
    /// </summary>
    private static void RunRowsSavedForWord()
    {
        static string Cell(string text) => $"<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>{P(text)}</w:tc>";
        string table = "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>"
                       + string.Concat(Enumerable.Range(1, 60).Select(row => $"<w:tr>{Cell($"a{row}")}{Cell($"b{row}")}{Cell($"c{row}")}</w:tr>")) + "</w:tbl>";
        string path = DocxFormatEditTest.WritePackage("table-rows-saved-v1.docx", RtlDefaults, P("before") + table + P("after")), expected;
        var bySidecar = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar };
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, bySidecar))
        {
            document.ScanAhead(int.MaxValue);
            int At(string cell) => document.ParagraphText(1).IndexOf(cell + "\a", StringComparison.Ordinal);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(At("b5"), 0, "typed "));
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(At("c52") + 1, 2, ""));
            document.ApplyParagraphEdit(1, new DocxTableEdit(At("b10"), At("b10"), DocxTableCommand.InsertRowsBelow));
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(At("c10") + 4, 0, "new"));
            document.ApplyParagraphEdit(1, new DocxTableEdit(At("a20"), At("a22"), DocxTableCommand.DeleteRows));
            document.ApplyParagraphEdit(1, new DocxTableEdit(At("a30"), At("b30"), DocxTableCommand.MergeCells));
            document.ApplyParagraphEdit(1, new DocxTableEdit(At("c40"), At("c41"), DocxTableCommand.MergeCells));
            document.ApplyParagraphEdit(1, new DocxSplitCell(At("a45"), At("a45"), 2, 1));
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(document.ParagraphText(1).Length, 0, " last"));
            TestReport.Check(document.HeldOfFileBytesForTest > 0, "the body is read from the file: saved by ranges of it");
            expected = Body(document);
            document.SaveEdits();
        }
        using DocxWindowedDocument saved = DocxWindowedDocument.Open(path, bySidecar);
        saved.ScanAhead(int.MaxValue);
        TestReport.Check(Body(saved) == expected, "a table's rows typed in, put in, deleted, merged and split, saved by ranges of the file: read back as edited");
        XElement[] rows = Table(saved, 1).Elements(W + "tr").ToArray();
        TestReport.Check(rows.Length == 59 && rows.Any(row => string.Concat(row.Descendants(W + "t").Select(text => text.Value)) == "new"), $"60 rows, one put in, three deleted, one more by the split: {rows.Length}");
    }

    /// <summary>A table with all that rows may hold: saved page breaks before all text, merged and deleted cells, a table in a cell, rows in a content control, a bookmark in a cell and one over rows, a counted field, tracked insertions.</summary>
    /// <param name="hasWrappedFirst">Two rows in content controls stand first too: a saved page break before all text, then text before the empty rows with page breaks.</param>
    private static string MixedTable(bool hasWrappedRows = true, bool hasWrappedFirst = false)
    {
        static string Cell(string content, string properties = "") => $"<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/>{properties}</w:tcPr>{content}</w:tc>";
        static string Inserted(int id, string text) => $"<w:ins w:id=\"{id}\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:ins>";
        string Row(int row) => row switch
        {
            30 when !hasWrappedRows => $"<w:tr>{Cell(P("not wrapped"))}{Cell(P("aaaa"))}</w:tr>",
            0 or 1 or 2 => $"<w:tr>{Cell("<w:p><w:r><w:lastRenderedPageBreak/><w:t></w:t></w:r></w:p>")}{Cell("<w:p><w:r></w:r></w:p>")}</w:tr>",
            4 => $"<w:tr>{Cell(P("one") + P("two"))}{Cell("<w:p><w:bookmarkStart w:id=\"1\" w:name=\"mark\"/><w:r><w:t>marked</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>")}</w:tr>",
            6 => $"<w:tr>{Cell("<w:p><w:r><w:t>Table </w:t></w:r><w:fldSimple w:instr=\" SEQ Table \"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>")}{Cell(P("caption"))}</w:tr>",
            8 => $"<w:tr>{Cell(P("outer") + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"900\"/></w:tblGrid><w:tr>" + Cell(P("inner")) + "</w:tr><w:tr>" + Cell(P("in 2")) + "</w:tr></w:tbl>" + P("after"))}{Cell(P("beside"))}</w:tr>",
            10 => $"<w:tr>{Cell(P("merged"), "<w:vMerge w:val=\"restart\"/>")}{Cell(P("right"))}</w:tr>",
            11 => $"<w:tr>{Cell(P("hidden"), "<w:vMerge/>")}{Cell(P("right"))}</w:tr>",
            20 => $"<w:tr><w:trPr><w:del w:id=\"9\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"/></w:trPr>{Cell(P("deleted"))}{Cell(P("deleted"))}</w:tr>",
            30 => $"<w:sdt><w:sdtContent><w:tr>{Cell(P("wrapped"))}</w:tr></w:sdtContent></w:sdt><w:bookmarkStart w:id=\"2\" w:name=\"between\"/><w:bookmarkEnd w:id=\"2\"/>\n",
            40 => $"<w:tr>{Cell("<w:p>" + Inserted(11, "all of it") + "</w:p>")}{Cell("<w:p><w:r><w:t>before </w:t></w:r>" + Inserted(12, "put in") + "<w:r><w:t> after</w:t></w:r></w:p>")}</w:tr>",
            45 => $"<w:tr>{Cell("<w:p><w:bookmarkStart w:id=\"3\" w:name=\"overRows\"/><w:r><w:t>from here</w:t></w:r></w:p>")}{Cell(P("aaaa"))}</w:tr>",
            47 => $"<w:tr>{Cell("<w:p><w:r><w:t>to here</w:t></w:r><w:bookmarkEnd w:id=\"3\"/></w:p>")}{Cell(P("aaaa"))}</w:tr>",
            90 => $"<w:tr>{Cell("<w:p><w:r><w:lastRenderedPageBreak/><w:t>on the next page</w:t></w:r></w:p>")}{Cell(P("גדול &amp; קטן"))}</w:tr>",
            _ => $"<w:tr>{Cell(P("cell " + row))}{Cell(P("aaaa"))}</w:tr>",
        };
        return "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>"
               + (hasWrappedFirst ? string.Concat(new[] { "<w:p><w:r><w:lastRenderedPageBreak/><w:t></w:t></w:r></w:p>", P("wrapped first") }.Select(content => $"<w:sdt><w:sdtContent><w:tr>{Cell(content)}</w:tr></w:sdtContent></w:sdt>")) : "")
               + string.Concat(Enumerable.Range(0, 140).Select(Row)) + "</w:tbl>";
    }

    /// <summary>
    /// Rows and cells in content controls and custom XML are drawn and typed in as any (LibreOffice does: run, NOTES.md "Rows in a content control"): what is drawn is the text, a letter there reads
    /// its row alone and matches a fresh scan, undo gives the bytes back, and what stands around them is saved as it was.
    /// </summary>
    private static void RunRowsInControls()
    {
        static string Cell(string text) => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{P(text)}</w:tc>";
        static string Row(params string[] cells) => $"<w:tr>{string.Concat(cells)}</w:tr>";
        static string Control(string content, string properties = "") => $"<w:sdt><w:sdtPr>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>";
        static string Xml(string content) => $"<w:customXml w:element=\"x\">{content}</w:customXml>";
        (string Name, string Rows, string Text)[] cases =
        [
            ("rows in a control", Row(Cell("a1"), Cell("b1")) + Control(Row(Cell("a2"), Cell("b2")) + Row(Cell("a3"), Cell("b3"))) + Row(Cell("a4"), Cell("b4")), "a1|b1|a2|b2|a3|b3|a4|b4"),
            ("cells in a control", Row(Cell("a1"), Control(Cell("b1"))) + Row(Control(Cell("a2")), Cell("b2")), "a1|b1|a2|b2"),
            ("a control in a control, first", Control(Control(Row(Cell("a1"), Cell("b1")))) + Row(Cell("a2"), Cell("b2")), "a1|b1|a2|b2"),
            ("a control last", Row(Cell("a1"), Cell("b1")) + Control(Row(Cell("a2"), Cell("b2"))), "a1|b1|a2|b2"),
            ("controls beside one another, one in another, with bookmarks between", Row(Cell("a1"), Cell("b1")) + Control("<w:bookmarkStart w:id=\"1\" w:name=\"k\"/>" + Row(Cell("a2"), Cell("b2")) + Control(Row(Cell("a3"), Cell("b3")) + Row(Cell("a4"), Cell("b4"))) + "<w:bookmarkEnd w:id=\"1\"/>" + Row(Cell("a5"), Cell("b5")))
                + Control("") + Control(Control(Row(Cell("a6"), Cell("b6"))) + Xml(Row(Cell("a7"), Cell("b7")) + Row(Cell("a8"), Cell("b8")))) + Row(Cell("a9"), Cell("b9")), "a1|b1|a2|b2|a3|b3|a4|b4|a5|b5|a6|b6|a7|b7|a8|b8|a9|b9"),
            ("an empty control first in a control, two rows in it", Control(Control("") + Row(Cell("a1"), Cell("b1")) + Row(Cell("a2"), Cell("b2"))) + Row(Cell("a3"), Cell("b3")), "a1|b1|a2|b2|a3|b3"),
            ("the same after a row", Row(Cell("a1"), Cell("b1")) + Control(Control("") + Row(Cell("a2"), Cell("b2")) + Row(Cell("a3"), Cell("b3"))) + Row(Cell("a4"), Cell("b4")), "a1|b1|a2|b2|a3|b3|a4|b4"),
            ("the same after a row, in a control more", Row(Cell("a1"), Cell("b1")) + Control(Control(Control("") + Row(Cell("a2"), Cell("b2"))) + Row(Cell("a3"), Cell("b3"))) + Row(Cell("a4"), Cell("b4")), "a1|b1|a2|b2|a3|b3|a4|b4"),
            ("an empty control first in a control in a control", Control(Control(Control("") + Row(Cell("a1"), Cell("b1"))) + Row(Cell("a2"), Cell("b2"))), "a1|b1|a2|b2"),
            ("empty custom XML first in custom XML, after a row", Row(Cell("a1"), Cell("b1")) + Xml(Xml("") + Row(Cell("a2"), Cell("b2")) + Row(Cell("a3"), Cell("b3"))), "a1|b1|a2|b2|a3|b3"),
            ("custom XML", Row(Cell("a1"), Cell("b1")) + Xml(Row(Cell("a2"), Xml(Cell("b2")))), "a1|b1|a2|b2"),
            ("a control with a table in its cell", Control(Row($"<w:tc>{P("a1")}<w:tbl><w:tr>{Cell("in")}</w:tr></w:tbl>{P("end")}</w:tc>", Cell("b1"))) + Row(Cell("a2"), Cell("b2")), "a1|in|end|b1|a2|b2"),
        ];
        var random = new Random(20261229);
        (string, string, string) Nested(int number)
        {
            int count = 0;
            string Some(int depth) => string.Concat(Enumerable.Range(0, random.Next(depth == 0 ? 2 : 0, 4)).Select(_ => random.Next(depth > 3 ? 1 : 3) == 0 ? Row(Cell($"a{++count}"), Cell($"b{count}")) : random.Next(2) == 0 ? Control(Some(depth + 1)) : Xml(Some(depth + 1))));
            string rows = Some(0) + Row(Cell($"a{++count}"), Cell($"b{count}"));
            return ($"nested at random {number}", rows, string.Join("|", Enumerable.Range(1, count).Select(row => $"a{row}|b{row}")));
        }
        var bySidecar = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar };
        foreach ((string name, string rows, string text) in cases.Concat(Enumerable.Range(0, 60).Select(Nested)))
        {
            string table = $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>{rows}</w:tbl>";
            string path = DocxFormatEditTest.WritePackage("table-rows-in-controls-v1.docx", RtlDefaults, P("before") + table + P("after")), wrong = "", problem;
            {
                string[] shown = text.Split('|');
                // over several cells: made, or refused by name where a row read has a control around it (LibreOffice makes them)
                using DocxWindowedDocument ranges = DocxWindowedDocument.Open(path, bySidecar);
                ranges.ScanAhead(int.MaxValue);
                int[] starts = new int[shown.Length];
                for (int i = 1; i < shown.Length; i++) starts[i] = starts[i - 1] + shown[i - 1].Length + 1;
                var made = new List<string>();
                foreach (int first in Enumerable.Range(0, shown.Length))
                    foreach (int last in Enumerable.Range(first, shown.Length - first))
                        foreach ((string what, DocxParagraphEdit edit) in new (string, DocxParagraphEdit)[] { ("bold", new DocxParagraphFormatRange(starts[first], 1, starts[last] + 1, new DocxRunFormat(Bold: true))),
                            ("centred", new DocxParagraphSetFormat(1, new DocxParagraphFormat { Alignment = "center" }, starts[first], starts[last] + 1)), ("deleted", new DocxParagraphReplaceRange(starts[first], 1, starts[last] + 1, [""])),
                                ("a row put in below", new DocxTableEdit(starts[first], starts[last], DocxTableCommand.InsertRowBelow)), ("rows deleted", new DocxTableEdit(starts[first], starts[last], DocxTableCommand.DeleteRows)) })
                            try
                            {
                                ranges.ApplyParagraphEdit(1, edit);
                                if (!ranges.LiveIndexMatchesFreshScan(out problem) || ranges.BlockXml(1).StartsWith("<w:tbl>", StringComparison.Ordinal) && !ranges.TableRowsMatchFreshRead(1, out _)) wrong = $"{what} {first}-{last}: {problem}";
                                ranges.Undo();
                                if (ranges.BlockXml(1) != table) wrong = $"{what} {first}-{last}: undone, other bytes";
                                made.Add($"{what} {first}-{last}");
                            }
                            catch (DocxEditRefusedException exception) when (exception.Message is "Rows in a content control are not edited yet." or "The selection starts in one table and ends in another." or "The selection reaches past the table.") { }
                            catch (Exception exception) { wrong = $"{what} {first}-{last}: {exception.GetType().Name} {exception.Message}"; }
                TestReport.Check(wrong.Length == 0, $"{name}: bold, centred, deleted from every cell to every cell, made ({made.Count}) or refused by name {wrong}");
            }
            string expected = table;
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, bySidecar))
            {
                document.ScanAhead(int.MaxValue);
                string Drawn() => string.Join("|", XElement.Parse(document.RenderBlocks(1, 1)[0].Html.Replace("&nbsp;", " ")).Descendants("p").Select(paragraph => paragraph.Value));
                string original = document.BlockXml(1);
                TestReport.Check(Drawn() == text, $"{name}: all drawn: {Drawn()}");
                TestReport.Check(document.ParagraphText(1).Replace('\a', '|').Replace('\r', '|') == text, $"{name}: all in the table's text: {document.ParagraphText(1).Replace('\a', '|')}");
                string[] cells = text.Split('|');
                for (int i = 0, at = 0; i < cells.Length && wrong.Length == 0; at += cells[i].Length + 2, i++)
                    foreach (Action edit in new Action[] { () => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(at, 0, "xy")), () => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(at, 1, "")) })
                        try
                        {
                            edit();
                            if (!document.LiveIndexMatchesFreshScan(out problem) || !document.LiveTreeMatchesIndex(out problem) || !document.TableRowsMatchFreshRead(1, out _)) wrong = $"typed in {cells[i]}: {problem}";
                        }
                        catch (Exception exception) { wrong = $"typed in {cells[i]}: {exception.GetType().Name} {exception.Message}"; }
                TestReport.Check(wrong.Length == 0 && Drawn() == "y" + text.Replace("|", "|y"), $"{name}: typed and deleted in every cell, each as a fresh scan: {Drawn()} {wrong}");
                foreach (string cell in cells) expected = expected.Replace($">{cell}<", $">y{cell}<");
                TestReport.Check(XNode.DeepEquals(XElement.Parse(Named(document.BlockXml(1))), XElement.Parse(Named(expected))), $"{name}: what stands around the rows stays");
                while (document.CanUndo) { document.Undo(); if (!document.LiveIndexMatchesFreshScan(out problem)) wrong = $"undo: {problem}"; }
                TestReport.Check(document.BlockXml(1) == original && wrong.Length == 0, $"{name}: undone, the bytes are back {wrong}");
                while (document.CanRedo) document.Redo();
                document.SaveEdits();
            }
            using DocxWindowedDocument saved = DocxWindowedDocument.Open(path, bySidecar);
            saved.ScanAhead(int.MaxValue);
            TestReport.Check(XNode.DeepEquals(XElement.Parse(Named(saved.BlockXml(1))), XElement.Parse(Named(expected))), $"{name}: saved as edited");
        }

        // a letter reads its row, not the control around all of them; rows put in and deleted above move the control
        var read = new List<(int Rows, long Characters)>();
        foreach (int count in new[] { 20, 2000 })
        {
            string rows = Row(Cell("top"), Cell("t")) + Row(Cell("above"), Cell("t")) + Row(Cell("beside"), Cell("t")) + Control(string.Concat(Enumerable.Range(0, count).Select(i => Row(Cell("a"), Cell("b")))));
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("table-rows-in-one-control-v1.docx", RtlDefaults, P("before") + $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>{rows}</w:tbl>" + P("after")), InMemory);
            document.ScanAhead(int.MaxValue);
            string original = document.BlockXml(1), wrong = "", problem;
            void Do(string what, Action edit)
            {
                edit();
                if (wrong.Length == 0 && (!document.LiveIndexMatchesFreshScan(out problem) || !document.TableRowsMatchFreshRead(1, out _))) wrong = what;
            }
            int end = document.ParagraphText(1).Length;
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(end, 0, "x"));
            (int before, long characters) = (document.TableRowsReadForTest, DocxTableText.CharactersReadForTest);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(end / 2, 0, "y"));
            read.Add((document.TableRowsReadForTest - before, DocxTableText.CharactersReadForTest - characters));
            Do("a row put in above", () => document.ApplyParagraphEdit(1, new DocxTableEdit(0, 0, DocxTableCommand.InsertRowsAbove)));
            Do("typed after it", () => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(document.ParagraphText(1).Length - 1, 0, "z")));
            Do("the row deleted", () => document.ApplyParagraphEdit(1, new DocxTableEdit(0, 0, DocxTableCommand.DeleteRows)));
            Do("typed after that", () => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(document.ParagraphText(1).Length - 1, 0, "z")));
            while (document.CanUndo) Do("undo", () => document.Undo());
            TestReport.Check(wrong.Length == 0 && document.BlockXml(1) == original, $"{count} rows in one control: rows put in and deleted above, letters in it, undo: each as a fresh read {wrong}");
        }
        TestReport.Check(read[0] == read[1] && read[0].Rows == 1, $"a letter in a control around 20 and around 2,000 rows reads one row: {read[0]}, {read[1]}");

        static string Named(string xml) => xml.IndexOf("xmlns:w=", StringComparison.Ordinal) >= 0 ? xml : xml.Insert("<w:tbl".Length, $" xmlns:w=\"{W}\"");
    }

    /// <summary>A cell merged down over rows of which one is deleted (tracked): it is as many rows high as are drawn.</summary>
    private static void RunMergeOverDeletedRow()
    {
        static string Cell(string text, string merge = "") => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/>{merge}</w:tcPr>{P(text)}</w:tc>";
        const string begin = "<w:vMerge w:val=\"restart\"/>", on = "<w:vMerge/>", deleted = "<w:trPr><w:del w:id=\"1\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"/></w:trPr>";
        string first = Cell("m", begin) + Cell("b1"), next = Cell("", on) + Cell("b"), gone = deleted + Cell("", on) + Cell("gone"), last = Cell("a4") + Cell("b4");
        foreach ((string name, string[] rows, int expected) in new (string, string[], int)[]
        {
            ("the middle one", [first, gone, next, last], 2), ("the last one", [first, next, gone, last], 2), ("the only other", [first, gone, last], 1), ("one with a cell of its own there", [first, deleted + last, next, last], 2), ("none", [first, next, next, last], 3),
        })
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("table-merge-deleted-v1.docx", RtlDefaults, P("before")
                + $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>{string.Concat(rows.Select(row => $"<w:tr>{row}</w:tr>"))}</w:tbl>" + P("after")), InMemory);
            string html = document.RenderBlocks(1, 1)[0].Html;
            int span = Regex.Match(html, "rowspan=\"([0-9]+)\"") is { Success: true } match ? int.Parse(match.Groups[1].Value) : 1;
            TestReport.Check(span == expected && !html.Contains("gone"), $"a merged cell with a deleted row under it ({name}): {span} rows high, {expected} drawn");
        }
    }

    /// <summary>Cell margins: w:left at the page's left in either direction, w:start by the table's; a cell's own sides over the table's, the others the table's.</summary>
    private static void RunCellMargins()
    {
        static string Margins(string name, params (string Side, int Twips)[] sides) => $"<w:{name}>{string.Concat(sides.Select(side => $"<w:{side.Side} w:w=\"{side.Twips}\" w:type=\"dxa\"/>"))}</w:{name}>";
        string[] Of(bool isRightToLeft, string table, string cell)
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("table-cell-margins-v1.docx", RtlDefaults, P("before")
                + $"<w:tbl><w:tblPr>{(isRightToLeft ? "<w:bidiVisual/>" : "")}{table}</w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:tcPr>{cell}</w:tcPr>{P("a")}</w:tc></w:tr></w:tbl>" + P("after")), InMemory);
            // as a browser reads it: the last of a side
            var sides = new SortedDictionary<string, string>(StringComparer.Ordinal);
            foreach (Match match in Regex.Matches(Regex.Match(document.RenderBlocks(1, 1)[0].Html, "<td[^>]*>").Value, "padding-([a-z-]+):([0-9.]+)pt")) sides[match.Groups[1].Value] = match.Groups[2].Value;
            return [.. sides.Select(side => side.Key + " " + side.Value)];
        }
        foreach (bool isRightToLeft in new[] { false, true })
        {
            string direction = isRightToLeft ? "right-to-left" : "left-to-right";
            void Check(string what, string[] sides, params string[] expected) => TestReport.Check(sides.SequenceEqual(expected), $"cell margins, {direction}, {what}: {string.Join(", ", sides)}");
            Check("left and right of the table", Of(isRightToLeft, Margins("tblCellMar", ("left", 200), ("right", 40)), ""), "left 10", "right 2");
            Check("left and right of the cell", Of(isRightToLeft, "", Margins("tcMar", ("left", 200), ("right", 40))), "left 10", "right 2");
            Check("start and end", Of(isRightToLeft, Margins("tblCellMar", ("start", 200), ("end", 40)), ""), isRightToLeft ? ["left 2", "right 10"] : ["left 10", "right 2"]);
            Check("the cell's left over the table's", Of(isRightToLeft, Margins("tblCellMar", ("top", 100), ("left", 200), ("right", 40)), Margins("tcMar", ("left", 0))), "left 0", "right 2", "top 5");
        }
    }

    /// <summary>
    /// Rows in a content control at the table's top. Text there: a page break in an empty row below is not before all text, whatever is typed above it. None there: it is, and typing moves it.
    /// </summary>
    private static void RunWrappedRowsFirst()
    {
        const string page = "<w:p><w:r><w:lastRenderedPageBreak/><w:t></w:t></w:r></w:p>";
        static string Row(string content) => $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc></w:tr>";
        foreach ((string name, string wrapped) in new[] { ("text", P("wrapped")), ("no text", P("")), ("a page break", page), ("a page break and text", page.Replace("<w:t></w:t>", "<w:t>wrapped</w:t>")) })
        {
            string table = $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:sdt><w:sdtContent>{Row(wrapped)}</w:sdtContent></w:sdt>{Row(P(""))}{Row(page)}{Row(P("text"))}</w:tbl>", problem = "";
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("table-wrapped-first-v1.docx", RtlDefaults, P("before") + table + P("after")), InMemory);
            document.ScanAhead(int.MaxValue);
            string original = document.BlockXml(1);
            string? wrong = null;
            int row = document.ParagraphText(1).Length - "\a\atext".Length, tables = 0;
            foreach ((string what, Action edit) in new (string, Action)[]
            {
                ("typed", () => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(row, 0, "x"))),
                ("deleted", () => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(row, 1, ""))),
                ("undo", () => document.Undo()), ("undo", () => document.Undo()), ("redo", () => document.Redo()), ("redo", () => document.Redo()), ("undo", () => document.Undo()),
                ("typed below", () => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(row + 2, 0, "y"))), ("undo", () => document.Undo()), ("undo", () => document.Undo()),
            })
            {
                try { edit(); }
                catch (Exception exception) { wrong ??= $"{what}: {exception.GetType().Name} {exception.Message}"; break; }
                if (!document.LiveIndexMatchesFreshScan(out problem) || !document.LiveTreeMatchesIndex(out problem)) wrong ??= $"{what}: {problem}";
                if (what == "typed") tables = document.TablesReadForTest;
            }
            TestReport.Check(wrong is null && document.BlockXml(1) == original && document.TablesReadForTest == tables, $"a first row in a content control with {name}: typing in the empty row below it, deleting, undo and redo match a fresh scan, the table read once {wrong}");
        }
    }

    /// <summary>
    /// The text after typing over cells, by the columns of <see cref="MixedTable"/> alone (each row a cell a column): every row between the two ends in the columns between them, the text in
    /// the last. Null: refused, or with a table in one of the cells (<see cref="DocxCellSelectionTest"/>).
    /// </summary>
    private static string? OverCells(string xml, int from, int to, string typed)
    {
        DocxTableText table = DocxTableText.Read(xml);
        DocxTableText.Cell first = table.Paragraphs[table.ParagraphAt(from)].Cell, last = table.Paragraphs[table.ParagraphAt(to)].Cell;
        if (!ReferenceEquals(first.Row.Table, table.Root) || !ReferenceEquals(last.Row.Table, table.Root) || table.Root.HasWrappedRows) return null;
        int top = table.Root.Rows.IndexOf(first.Row), bottom = table.Root.Rows.IndexOf(last.Row), left = Math.Min(first.Column, last.Column), right = Math.Max(first.Column, last.Column);
        var text = new System.Text.StringBuilder();
        DocxTableText.Cell? before = null;
        foreach (DocxTableText.Paragraph paragraph in table.Paragraphs)
        {
            DocxTableText.Cell cell = paragraph.Cell;
            bool isSelected = ReferenceEquals(cell.Row.Table, table.Root) && table.Root.Rows.IndexOf(cell.Row) is var row && row >= top && row <= bottom && cell.Column >= left && cell.Column <= right;
            if (!ReferenceEquals(cell.Row.Table, table.Root) && table.Root.Rows.IndexOf(cell.Row.Table.Parent!.Row) is var outer && outer >= top && outer <= bottom && left == 0) return null;
            if (isSelected && ReferenceEquals(cell, before)) continue;
            if (before is not null) text.Append(ReferenceEquals(cell, before) ? '\r' : '\x07');
            before = cell;
            text.Append(!isSelected ? table.Text.Substring(paragraph.TextStart, paragraph.TextLength) : ReferenceEquals(cell, last) ? typed : "");
        }
        return text.ToString();
    }

    /// <summary>
    /// Random typing, deletes over cells and rows, undo and redo in a table with all that rows may hold (<see cref="MixedTable"/>): the text is a model's, the rows held what a
    /// fresh read gives, the index what a fresh scan gives.
    /// </summary>
    private static void RunRandomInRows(int seed, bool hasWrappedFirst)
    {
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("table-random-rows-v1.docx", RtlDefaults, P("before") + MixedTable(hasWrappedFirst: hasWrappedFirst) + P("after")), InMemory);
        document.ScanAhead(int.MaxValue);
        var random = new Random(seed);
        string original = document.BlockXml(1), problem = "";
        string? wrong = null;
        var states = new List<string> { document.ParagraphText(1) };
        int at = 0, inRows = 0, steps = 0;
        for (; steps < 250 && wrong is null; steps++)
        {
            int choice = random.Next(10), tables = document.TablesReadForTest;
            if (choice >= 8 && !document.CanRedo || choice is 6 or 7 && !document.CanUndo) continue;
            string text = states[at], made;
            if (choice < 6)
            {
                // near the start as often as anywhere: the rows with page breaks before all text
                int from = random.Next(random.Next(2) == 0 ? 12 : text.Length + 1), to = Math.Min(text.Length, from + random.Next(3) switch { 0 => 0, 1 => 1 + random.Next(4), _ => random.Next(40) });
                string typed = random.Next(4) switch { 0 => "a", 1 => "ג", 2 => "&", _ => "" }, taken = text.Substring(from, to - from);
                if (taken.Contains('\r') && !taken.Contains('\x07')) continue;       // (paragraphs joined: other tests)
                made = text.Substring(0, from) + typed + text.Substring(to);
                if (taken.Contains('\x07') && OverCells(document.BlockXml(1), from, to, typed) is var overCells) { if (overCells is null) continue; made = overCells; }
                if (made == text) continue;
                document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(from, to - from, typed));
                states.RemoveRange(at + 1, states.Count - at - 1);
                states.Add(made);
                at++;
            }
            else if (choice < 8) { document.Undo(); at--; }
            else { document.Redo(); at++; }
            if (document.TablesReadForTest == tables) inRows++;
            // (asked with its codes: read without the rows being made anew)
            if (document.ParagraphText(1, keepsCodes: true) != states[at]) wrong = $"step {steps} (choice {choice}): not the model's text";
            else if (document.HoldsTableRowsForTest && !document.TableRowsMatchFreshRead(1, out _)) wrong = $"step {steps} (choice {choice}): the rows held are not a fresh read's";
            else if (!document.LiveIndexMatchesFreshScan(out problem) || !document.LiveTreeMatchesIndex(out problem)) wrong = $"step {steps} (choice {choice}): {problem}";
        }
        TestReport.Check(wrong is null && inRows > steps / 4, $"seed {seed}: random edits in rows match a model, a fresh read and a fresh scan ({inRows} of {steps} without the table read) {wrong}");
        while (document.CanUndo) document.Undo();
        TestReport.Check(document.BlockXml(1) == original && document.LiveIndexMatchesFreshScan(out problem), $"seed {seed}: all undone, the table's bytes as they were {problem}");
    }

    /// <summary>
    /// Random edits of every kind in <see cref="MixedTable"/>, made in one document from the rows they are about and in another from the whole table: the same bytes, the same
    /// caret, refused alike; and the rows held and the index are what a fresh read and a fresh scan give, after undo and redo too.
    /// </summary>
    private static void RunRowsAsWhole(int seed, bool hasWrappedRows, bool hasWrappedFirst = false)
    {
        DocxWindowedDocument Opened(string name)
        {
            DocxWindowedDocument opened = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage(name, RtlDefaults, P("before") + MixedTable(hasWrappedRows, hasWrappedFirst) + P("after")), InMemory);
            opened.ScanAhead(int.MaxValue);
            return opened;
        }
        using DocxWindowedDocument byRows = Opened("table-by-rows-v1.docx"), byWhole = Opened("table-by-whole-v1.docx");
        var random = new Random(seed);
        string original = byRows.BlockXml(1), problem = "";
        string? wrong = null;
        int made = 0, refused = 0, wrapped = 0, inRows = 0;

        static (DocxEditOutcome? Outcome, Exception? Refused) Applied(DocxWindowedDocument document, DocxParagraphEdit edit, bool whole)
        {
            DocxWindowedDocument.ReadsAllRowsForTest = whole;
            try { return (document.ApplyParagraphEdit(1, edit), null); }
            catch (Exception exception) when (exception is DocxEditRefusedException or DocxPlaceOutsideParagraphException) { return (null, exception); }
            finally { DocxWindowedDocument.ReadsAllRowsForTest = false; }
        }
        DocxParagraphEdit Edit(int length)
        {
            int from = random.Next(random.Next(3) == 0 ? Math.Min(length, 40) : length + 1), to = Math.Min(length, from + random.Next(4) switch { 0 or 1 => 0, 2 => random.Next(8), _ => random.Next(40) });
            return random.Next(22) switch
            {
                0 or 1 => new DocxParagraphReplaceRange(from, 1, to, ["", ""]),
                2 => new DocxParagraphReplaceRange(from, 1, to, ["one", "two", "three"]),
                3 => new DocxParagraphReplaceRange(from, 1, to, [""]),
                4 => new DocxParagraphReplaceRangeFormatted(from, 1, to, [new DocxPastedParagraph([new DocxPastedRun("rich", new DocxRunFormat(Bold: true))]), new DocxPastedParagraph([new DocxPastedRun("paste")])]),
                5 or 6 => new DocxParagraphFormatRange(from, 1, to, new DocxRunFormat(Bold: random.Next(2) == 0)),
                7 => new DocxParagraphFormatRange(from, 1, random.Next(3) == 0 ? int.MaxValue : to, new DocxRunFormat { GrowSteps = 1 }),
                8 => new DocxParagraphSetFormat(1, new DocxParagraphFormat { Alignment = random.Next(2) == 0 ? "center" : "right" }, from, random.Next(5) == 0 ? int.MaxValue : to),
                9 => new DocxParagraphSetStyle(1, random.Next(2) == 0 ? "heading 1" : null, null, from, to),
                10 => new DocxInsertTable(from, 2, 2),
                11 => new DocxSplitCell(from, to, 2, 1),
                12 => new DocxSplitCell(from, to, 1, 2),
                13 => new DocxTableEdit(from, to, DocxTableCommand.MergeCells),
                14 => new DocxTableEdit(from, to, DocxTableCommand.DeleteRows),
                15 => new DocxTableEdit(from, to, DocxTableCommand.InsertRowsAbove),
                16 => new DocxTableEdit(from, to, DocxTableCommand.InsertRowsBelow),
                17 => new DocxTableEdit(from, to, DocxTableCommand.InsertRowBelow),
                18 => new DocxTableEdit(from, to, random.Next(2) == 0 ? DocxTableCommand.InsertColumnsAfter : DocxTableCommand.DeleteColumns),
                19 => new DocxParagraphReplaceEach(1, to > from ? [new DocxTextChange(1, from, 1, from, "x"), new DocxTextChange(1, to, 1, to, "y\nz")] : [new DocxTextChange(1, from, 1, from, "w")]),
                _ => new DocxParagraphReplaceText(from, to - from, "k"),
            };
        }
        for (int step = 0; step < 400 && wrong is null; step++)
        {
            string what;
            int tables = byRows.TablesReadForTest;
            if (random.Next(4) == 0 && byRows.CanUndo) { what = "undo"; byRows.Undo(); byWhole.Undo(); }
            else if (random.Next(8) == 0 && byRows.CanRedo) { what = "redo"; byRows.Redo(); byWhole.Redo(); }
            else
            {
                DocxParagraphEdit edit = Edit(byRows.ParagraphText(1, keepsCodes: true).Length);
                what = edit.ToString()!;
                (DocxEditOutcome? outcome, Exception? no) = Applied(byRows, edit, whole: false);
                (DocxEditOutcome? expected, Exception? noWhole) = Applied(byWhole, edit, whole: true);
                // a command is refused for rows in a content control only when it reads them
                if (hasWrappedRows && outcome is not null && noWhole is DocxEditRefusedException && noWhole.Message.Contains("content control"))
                {
                    wrapped++;
                    if (!outcome.Value.Changed) continue;
                    // taken back; what could be redone is gone in this one only, so the same letter is typed in both: nothing to redo in either
                    byRows.Undo();
                    foreach (DocxWindowedDocument document in new[] { byRows, byWhole }) document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "r"));
                    continue;
                }
                if (outcome is null || expected is null) { refused++; if (no?.GetType() != noWhole?.GetType()) wrong = $"step {step} ({what}): refused by rows '{no?.Message}', whole '{noWhole?.Message}'"; }
                else
                {
                    made++;
                    if ((outcome.Value.Changed, outcome.Value.CaretBlock, outcome.Value.CaretOffset) != (expected.Value.Changed, expected.Value.CaretBlock, expected.Value.CaretOffset))
                        wrong = $"step {step} ({what}): the caret or what is told differs: {outcome} / {expected}";
                }
            }
            if (byRows.TablesReadForTest == tables) inRows++;
            if (wrong is not null) break;
            if (byRows.BlockXml(1) != byWhole.BlockXml(1)) wrong = $"step {step} ({what}): other bytes than from the whole table";
            else if (byRows.HoldsTableRowsForTest && !byRows.TableRowsMatchFreshRead(1, out _)) wrong = $"step {step} ({what}): the rows held are not a fresh read's";
            else if (!byRows.LiveIndexMatchesFreshScan(out problem) || !byRows.LiveTreeMatchesIndex(out problem)) wrong = $"step {step} ({what}): {problem}";
        }
        TestReport.Check(wrong is null && made > 100 && inRows > 100, $"seed {seed}: edits made from their rows are those made from the whole table ({made} made, {refused} refused, {wrapped} only from the whole, {inRows} without the table read) {wrong}");
        while (byRows.CanUndo) byRows.Undo();
        TestReport.Check(byRows.BlockXml(1) == original && byRows.LiveIndexMatchesFreshScan(out problem), $"seed {seed}: all undone, the table's bytes as they were {problem}");
    }

    /// <summary>Enter, a paste, formatting and the commands on rows, their undo and redo: as many rows read in a table of 10 rows as in one of 20,000, and never the table.</summary>
    private static void RunRowsReadPerCommand()
    {
        var read = new List<string>();
        foreach (int rows in new[] { 10, 2000, 20000 })
        {
            using DocxWindowedDocument document = OpenTable(rows, out _);
            string text = document.ParagraphText(1), original = document.BlockXml(1);
            int at = text.IndexOf("aaaa", text.Length / 2, StringComparison.Ordinal), next = text.IndexOf("aaaa", at + 1, StringComparison.Ordinal), tables = document.TablesReadForTest;
            var counts = new List<string>();
            var times = new List<string>();
            string readBy = "";
            foreach ((string name, DocxParagraphEdit edit) in new (string, DocxParagraphEdit)[]
            {
                ("Enter", new DocxParagraphReplaceRange(at + 2, 1, at + 2, ["", ""])),
                ("paste", new DocxParagraphReplaceRange(at + 2, 1, at + 3, ["one", "two", "three"])),
                ("delete", new DocxParagraphReplaceRange(at + 1, 1, next + 1, [""])),
                ("replace", new DocxParagraphReplaceEach(1, [new DocxTextChange(1, at, 1, at + 2, "b")])),
                ("bold", new DocxParagraphFormatRange(at, 1, at + 2, new DocxRunFormat(Bold: true))),
                ("align", new DocxParagraphSetFormat(1, new DocxParagraphFormat { Alignment = "center" }, at, at + 2)),
                ("style", new DocxParagraphSetStyle(1, "heading 1", null, at, at + 2)),
                ("table in a cell", new DocxInsertTable(at, 2, 2)),
                ("row above", new DocxTableEdit(at, at, DocxTableCommand.InsertRowsAbove)),
                ("row below", new DocxTableEdit(at, at, DocxTableCommand.InsertRowsBelow)),
                ("delete rows", new DocxTableEdit(at, next, DocxTableCommand.DeleteRows)),
                ("delete the last row", new DocxTableEdit(text.Length - 1, text.Length - 1, DocxTableCommand.DeleteRows)),
                ("merge", new DocxTableEdit(at, next, DocxTableCommand.MergeCells)),
                ("split", new DocxSplitCell(at, at, 2, 1)),
            })
            {
                int before = document.TableRowsReadForTest;
                var watch = Stopwatch.StartNew();
                DocxEditOutcome outcome = document.ApplyParagraphEdit(1, edit);
                double time = watch.Elapsed.TotalMilliseconds;
                int done = document.TableRowsReadForTest - before;
                document.Undo();
                document.Redo();
                document.Undo();
                if (document.TablesReadForTest != tables) (readBy, tables) = ($"{readBy} {name}", document.TablesReadForTest);
                if (document.BlockXml(1) != original) readBy += $" ({name}: not undone)";
                counts.Add($"{name} {done}+{document.TableRowsReadForTest - before - done}{(outcome.Changed ? "" : " nothing done")}");
                times.Add(FormattableString.Invariant($"{name} {time:0.0}"));
            }
            read.Add(string.Join(", ", counts));
            TestReport.Check(readBy == "", $"{rows} rows: no command, undo or redo reads the table, and undone it is as it was {readBy}");
            TestReport.Check(document.TableRowsMatchFreshRead(1, out _), $"{rows} rows: and the rows held are a fresh read's");
            CheckIndex(document, $"{rows} rows, every command undone");
            TestReport.Step($"{rows} rows, ms: {string.Join(", ", times)}");
        }
        TestReport.Check(read[0] == read[1] && read[1] == read[2] && !read[0].Contains("nothing done"), $"rows read by each command + its undo, redo and undo: the same in 10 rows ({read[0]}), 2,000 ({read[1]}) and 20,000 ({read[2]})");
    }

    /// <summary>
    /// For scripts/word-table-probe.ps1: each of Word's files (<paramref name="pattern"/>) edited by us at its cell "MARK" and saved as &lt;name&gt;-ours.docx: a long word typed there
    /// (grid-*), a row put in under it (bands-*).
    /// </summary>
    public static int WriteProbeEdits(string folder, string pattern)
    {
        int made = 0;
        foreach (string source in Directory.GetFiles(folder, pattern).Where(file => !Path.GetFileNameWithoutExtension(file).Contains("-ours")).OrderBy(file => file, StringComparer.Ordinal))
        {
            string copy = Path.Combine(folder, Path.GetFileNameWithoutExtension(source) + "-ours.docx");
            File.Copy(source, copy, overwrite: true);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(copy, InMemory);
            document.ScanAhead(int.MaxValue);
            int table = Enumerable.Range(0, document.BlockCount).First(block => document.BlockXml(block).StartsWith("<w:tbl", StringComparison.Ordinal));
            int at = document.ParagraphText(table).IndexOf("MARK", StringComparison.Ordinal);
            if (at < 0) throw new InvalidOperationException($"No MARK in {source}.");
            document.ApplyParagraphEdit(table, Path.GetFileName(source).StartsWith("bands", StringComparison.Ordinal)
                ? new DocxTableEdit(at, at, DocxTableCommand.InsertRowsBelow) : new DocxParagraphReplaceText(at + 4, 0, "Averylongwordthatneedsroom"));
            document.SaveEdits();
            Console.WriteLine($"our edit: {Path.GetFileName(copy)}");
            made++;
        }
        return made > 0 ? 0 : 1;
    }

    private static string Body(DocxWindowedDocument document) => string.Join("\n", Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));

    private static void CheckIndex(DocxWindowedDocument document, string what)
    {
        bool scan = document.LiveIndexMatchesFreshScan(out string problem);
        bool tree = document.LiveTreeMatchesIndex(out string treeProblem);
        TestReport.Check(scan && tree, $"{what}: the index is what a fresh scan gives. {problem}{treeProblem}");
    }

    private static XElement Table(DocxWindowedDocument document, int block) =>
        XElement.Parse(new Regex("<w:tbl").Replace(document.BlockXml(block).Trim(), $"<w:tbl xmlns:w=\"{W.NamespaceName}\"", 1));

    /// <summary>What a new table takes from the paragraph it is put in, as Word writes it (word-edit-fidelity, `table-in-*`).</summary>
    private static void RunCellsOfThePlace()
    {
        const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/></w:style>";
        string[] bodies =
        [
            P("headed words", "<w:pStyle w:val=\"Heading1\"/>"),
            P("indented words", "<w:pageBreakBefore/><w:spacing w:before=\"120\" w:after=\"200\"/><w:ind w:left=\"720\" w:firstLine=\"200\"/>"),
            P("turned words", "<w:bidi/>"),
            "<w:p><w:pPr><w:rPr><w:b/><w:bCs/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>heavy words</w:t></w:r></w:p>",
            P("plain words"),
        ];
        string[] cells = ["<w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>", "<w:pPr><w:spacing w:before=\"120\" w:after=\"200\"/></w:pPr>", "<w:pPr><w:bidi/><w:rPr><w:rtl/></w:rPr></w:pPr>",
                          "<w:pPr><w:rPr><w:b/><w:bCs/></w:rPr></w:pPr>", ""];
        string path = DocxFormatEditTest.WritePackage("table-place-v1.docx", Styles, string.Concat(bodies));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        string original = Body(document);
        int full = 0;
        for (int i = bodies.Length - 1; i >= 0; i--)
        {
            document.ApplyParagraphEdit(i, new DocxInsertTable(3, 2, 2));
            string xml = document.BlockXml(i + 1);
            string[] made = Regex.Matches(xml, "<w:p>(<w:pPr>.*?</w:pPr>)?<w:r>").Cast<Match>().Select(m => m.Groups[1].Value).ToArray();
            TestReport.Check(made.Length == 4 && made.All(found => found == cells[i]), $"the cells of a table in paragraph {i} have its properties and look: {string.Join(" ", made.Take(1))}");
            int width = Table(document, i + 1).Element(W + "tblGrid")!.Elements().Sum(c => (int)c.Attribute(W + "w")!);
            if (i == bodies.Length - 1) full = width;
            TestReport.Check(xml.Contains("<w:tblInd w:w=\"720\" w:type=\"dxa\"/><w:tblLook") == (i == 1) && xml.Contains("tblInd") == (i == 1) && width == full - (i == 1 ? 720 : 0), $"the left indent of paragraph {i} is the table's: {width} of {full}");
            document.ApplyParagraphEdit(i + 1, new DocxParagraphReplaceText(0, 0, "typed"));
            TestReport.Check(document.BlockXml(i + 1).Contains("<w:b/><w:bCs/></w:rPr><w:t>typed") == (i == 3), $"text typed in it has the look of the place: paragraph {i}");
            document.Undo();
            document.Undo();
        }
        TestReport.Check(Body(document) == original, "undone");
    }

    private static void RunInsertAndType()
    {
        string path = DocxFormatEditTest.WritePackage("table-insert-v1.docx", RtlDefaults, P("before after") + P("next") + P("Head", "<w:pStyle w:val=\"H1\"/>"));
        string journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        string expected;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            string original = Body(document);
            DocxEditOutcome inserted = document.ApplyParagraphEdit(0, new DocxInsertTable(7, 2, 3));
            TestReport.Check(inserted is { Changed: true, CaretBlock: 1, CaretOffset: 0 } && document.ParagraphText(0) == "before " && document.ParagraphText(2) == "after"
                             && document.ParagraphText(1) == "\x07\x07\x07\x07\x07", "insert in a paragraph: split, the table between, the caret in its first cell");
            XElement table = Table(document, 1);
            int[] grid = table.Element(W + "tblGrid")!.Elements().Select(c => (int)c.Attribute(W + "w")!).ToArray();
            TestReport.Check(table.Elements().Select(e => e.Name.LocalName).SequenceEqual(["tblPr", "tblGrid", "tr", "tr"])
                             && table.Element(W + "tblPr")!.Elements().Select(e => e.Name.LocalName).SequenceEqual(["tblStyle", "bidiVisual", "tblW", "tblLook"])
                             && grid.Length == 3 && grid.Sum() == 9360 + 2 * 108, "w:tblPr in CT_TblPrBase order, right-to-left as the paragraph, columns over the text width and, before Word 2013's layout, the cells' margins: " + string.Join("+", grid));
            string html = document.RenderBlocks(1, 1)[0].Html;
            TestReport.Check(html.Contains("dir=\"rtl\"") && Regex.Matches(html, "<td").Count == 6 && html.Contains("border"), "drawn at once: six cells with lines, right-to-left: " + html.Substring(0, Math.Min(300, html.Length)));
            CheckIndex(document, "insert table");
            document.Undo();
            TestReport.Check(Body(document) == original && !document.CanUndo, "one undo step gives the body back");
            CheckIndex(document, "undo insert table");
            document.Redo();

            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "א"));
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(1, 0, "ב", ContinuesUndoStep: true));
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(3, 0, "cell two"));
            TestReport.Check(document.ParagraphText(1) == "אב\x07" + "cell two\x07\x07\x07\x07" && DrawnText(document, 1) == document.ParagraphText(1), "typing in two cells, the page's text the same: " + DrawnText(document, 1).Replace('\x07', '|'));
            document.Undo();
            document.Undo();
            TestReport.Check(document.ParagraphText(1) == "\x07\x07\x07\x07\x07", "typing on in a cell is one undo step");
            document.Redo();
            document.Redo();

            int end = document.ParagraphText(1).Length;
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(end, 0, "last"));
            end += 4;
            DocxEditOutcome row = document.ApplyParagraphEdit(1, new DocxTableEdit(end, end, DocxTableCommand.InsertRowBelow));
            TestReport.Check(row.CaretOffset == end + 1 && document.ParagraphText(1).EndsWith("last\x07\x07\x07", StringComparison.Ordinal) && Table(document, 1).Elements(W + "tr").Count() == 3,
                             "Tab in the last cell: a third row, the caret in its first cell");
            CheckIndex(document, "row added");
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(3, 1, 3, ["one", "two", ""]));
            TestReport.Check(document.ParagraphText(1).StartsWith("אב\x07one\rtwo\rcell two\x07", StringComparison.Ordinal) && DrawnText(document, 1) == document.ParagraphText(1), "Enter / paste in a cell: paragraphs of the same cell: " + document.ParagraphText(1).Replace('\r', '/').Replace('\x07', '|'));
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(6, 1, 7, [""]));
            TestReport.Check(document.ParagraphText(1).StartsWith("אב\x07onetwo\rcell two\x07", StringComparison.Ordinal), "Backspace at a paragraph's start in a cell joins the two");
            document.ApplyParagraphEdit(1, new DocxParagraphFormatRange(0, 1, 6, new DocxRunFormat(Bold: true)));
            XElement[] cells = Table(document, 1).Descendants(W + "tc").ToArray();
            string BoldOf(XElement cell) => string.Concat(cell.Descendants(W + "r").Where(r => r.Element(W + "rPr")?.Element(W + "b") is not null).Select(r => r.Value));
            TestReport.Check(BoldOf(cells[0]) == "אב" && BoldOf(cells[1]) == "onetwocell two", $"bold over two cells, whole: \"{BoldOf(cells[0])}\", \"{BoldOf(cells[1])}\"");
            document.ApplyParagraphEdit(1, new DocxParagraphSetFormat(1, new DocxParagraphFormat { Alignment = "center" }, Offset: 3, EndOffset: 3));
            TestReport.Check(document.ParagraphLooks(1, 3).Alignment == "center" && document.ParagraphLooks(1, 0).Alignment != "center" && document.ParagraphLooks(1, 10).Alignment != "center", "centered: the caret's paragraph only");
            document.ApplyParagraphEdit(1, new DocxParagraphSetStyle(1, "heading 1", null, Offset: 0, EndOffset: 1));
            TestReport.Check(document.ParagraphLooks(1, 0).StyleId == "H1" && document.ParagraphLooks(1, 3).StyleId != "H1" && DrawnText(document, 1) == document.ParagraphText(1), "a style on a cell's paragraph");
            CheckIndex(document, "a heading in a cell");
            document.ApplyParagraphEdit(1, new DocxParagraphSetFormat(1, new DocxParagraphFormat { List = "number:decimal:%1." }, Offset: 3, EndOffset: 3));
            TestReport.Check(Table(document, 1).Descendants(W + "numId").Count() == 1 && document.RenderBlocks(1, 1).Single().Html.Contains(">1.<"), "a list in a cell: its paragraph alone, drawn with its number");
            // each list's id is the same here and in the journal's replay
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { List = "number:decimal:%1)" }));
            TestReport.Check(document.BlockXml(0).Contains("<w:numId w:val=\"2\"/>"), "the next list, of another kind, is number 2: " + document.BlockXml(0));
            TestReport.Check(document.SelectionText(1, 1, 1, 6) == "אב\nonetwo\ncell two", "copy of two cells: all of both: " + document.SelectionText(1, 1, 1, 6).Replace('\n', '/'));
            expected = Body(document);
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, InMemory))
        {
            recovered.ScanAhead(int.MaxValue);
            TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && Body(recovered) == expected, "every table edit replays from the journal to the same body");
            recovered.SaveEdits();
        }
        using (DocxWindowedDocument saved = DocxWindowedDocument.Open(path, InMemory))
        {
            saved.ScanAhead(int.MaxValue);
            TestReport.Check(Body(saved) == expected && saved.RenderBlocks(1, 1)[0].Html.Contains("border"), "saved and opened again: the same body, the Table Grid style in styles.xml");
            using (System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.OpenRead(path))
            using (var reader = new StreamReader(zip.GetEntry("word/styles.xml")!.Open()))
                TestReport.Check(Regex.Matches(reader.ReadToEnd(), "w:val=\"Table Grid\"").Count == 1, "one Table Grid style written");
            using (System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.OpenRead(path))
            using (var reader = new StreamReader(zip.GetEntry("word/styles.xml")!.Open()))
            {
                string styles = reader.ReadToEnd();
                TestReport.Check(Regex.Matches(styles, "w:val=\"Normal Table\"").Count == 1 && Regex.IsMatch(styles, "<w:basedOn w:val=\"TableNormal\" ?/>"), "with the Normal Table it is based on, which the document lacked");
            }
            saved.ApplyParagraphEdit(3, new DocxInsertTable(0, 1, 1));
            TestReport.Check(!Body(saved).Contains("TableGrid1"), "a second table uses the style the file has");
        }
    }

    private static bool Refused(Action action)
    {
        try { action(); return false; }
        catch (DocxEditRefusedException) { return true; }
    }

    private static void RunPlaces()
    {
        string path = DocxFormatEditTest.WritePackage("table-places-v1.docx", RtlDefaults,
            P("one") + P("") + P("ltr", "<w:bidi w:val=\"0\"/><w:jc w:val=\"center\"/>") + P("Head", "<w:pStyle w:val=\"H1\"/>") + P("end"));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        string original = Body(document);
        document.ApplyParagraphEdit(0, new DocxInsertTable(0, 1, 2));
        TestReport.Check(document.BlockXml(0).StartsWith("<w:tbl>", StringComparison.Ordinal) && document.ParagraphText(1) == "one", "at a paragraph's start: the table before it, no empty paragraph");
        DocxEditOutcome second = document.ApplyParagraphEdit(1, new DocxInsertTable(0, 1, 2));
        TestReport.Check(second.CaretBlock == 2 && document.ParagraphText(1) == "" && document.BlockXml(2).StartsWith("<w:tbl>", StringComparison.Ordinal) && document.ParagraphText(3) == "one", "right after a table: an empty paragraph keeps the two apart");
        CheckIndex(document, "two tables");
        document.Undo();
        document.Undo();
        TestReport.Check(Body(document) == original, "undone");
        document.ApplyParagraphEdit(2, new DocxInsertTable(3, 1, 1));
        TestReport.Check(!document.BlockXml(3).Contains("bidiVisual") && document.BlockXml(3).Contains("<w:pPr><w:bidi w:val=\"0\"/><w:jc w:val=\"center\"/></w:pPr>") && document.ParagraphText(4) == "", "at a paragraph's end, left-to-right: the table so too, a paragraph after it");
        document.Undo();
        document.ApplyParagraphEdit(3, new DocxInsertTable(4, 1, 1));
        TestReport.Check(Regex.Matches(document.BlockXml(4), "<w:pStyle w:val=\"H1\"/>").Count == 1, "in a heading: the cell is one, as Word writes it");
        // nested: a table in a cell
        document.ApplyParagraphEdit(4, new DocxParagraphReplaceText(0, 0, "xy"));
        DocxEditOutcome nested = document.ApplyParagraphEdit(4, new DocxInsertTable(1, 1, 2));
        TestReport.Check(nested is { CaretBlock: 4, CaretOffset: 2 } && document.ParagraphText(4) == "x\x07\x07\x07y" && DrawnText(document, 4) == document.ParagraphText(4), "a table in a cell: " + document.ParagraphText(4).Replace('\x07', '|'));
        document.ApplyParagraphEdit(4, new DocxParagraphReplaceText(3, 0, "in"));
        DocxEditOutcome row = document.ApplyParagraphEdit(4, new DocxTableEdit(5, 5, DocxTableCommand.InsertRowBelow));
        TestReport.Check(row.CaretOffset == 6 && document.ParagraphText(4) == "x\x07\x07in\x07\x07\x07y" && DrawnText(document, 4) == document.ParagraphText(4), "a row in the inner table");
        DocxEditOutcome deleted = document.ApplyParagraphEdit(4, new DocxTableEdit(3, 3, DocxTableCommand.DeleteTable));
        TestReport.Check(deleted.CaretOffset == 2 && document.ParagraphText(4) == "x\ry", "the inner table deleted, the cell's text stays");
        DocxEditOutcome outer = document.ApplyParagraphEdit(4, new DocxTableEdit(0, 0, DocxTableCommand.DeleteTable));
        TestReport.Check(outer is { CaretBlock: 4, CaretOffset: 0 } && document.ParagraphText(4) == "" && document.ParagraphText(5) == "end", "the table deleted: the paragraph after it in its place");
        CheckIndex(document, "deleted tables");
        while (document.CanUndo) document.Undo();
        TestReport.Check(Body(document) == original, "all undone: the first body");
        while (document.CanRedo) document.Redo();
        CheckIndex(document, "all redone");

        string brokenPath = DocxFormatEditTest.WritePackage("table-page-break-v1.docx", RtlDefaults, P("one") + P("two", "<w:pageBreakBefore/><w:ind w:left=\"300\" w:right=\"400\"/>") + P("three", "<w:pageBreakBefore w:val=\"0\"/>"));
        using DocxWindowedDocument broken = DocxWindowedDocument.Open(brokenPath, InMemory);
        broken.ScanAhead(int.MaxValue);
        broken.ApplyParagraphEdit(1, new DocxInsertTable(0, 2, 2));
        string table = broken.BlockXml(1);
        TestReport.Check(Regex.IsMatch(table, "^<w:tbl>.*?</w:tcPr><w:p><w:pPr><w:pageBreakBefore/><w:ind w:right=\"400\"/>") && Regex.Matches(table, "pageBreakBefore").Count == 1 && Regex.Matches(table, "<w:ind w:right=\"400\"/>").Count == 4
                         && broken.ParagraphText(2) == "two" && !broken.BlockXml(2).Contains("pageBreakBefore"), "a page break before the paragraph is the table's put there, on its first paragraph alone; the cells keep the right indent");
        broken.Undo();
        broken.ApplyParagraphEdit(2, new DocxInsertTable(0, 1, 1));
        TestReport.Check(!broken.BlockXml(2).Contains("pageBreakBefore") && broken.BlockXml(3).Contains("<w:pageBreakBefore w:val=\"0\"/>"), "one turned off stays where it is");

        // a style made from a cell's text has what the table's style gives it, but what its own style sets and toggles; a note in a character style's text has that style's look
        string styledPath = DocxFormatEditTest.WritePackage("table-style-look-v1.docx", RtlDefaults
            + "<w:style w:type=\"paragraph\" w:styleId=\"Tight\"><w:name w:val=\"Tight\"/><w:pPr><w:spacing w:line=\"300\"/></w:pPr></w:style><w:style w:type=\"character\" w:styleId=\"Strong\"><w:name w:val=\"Strong\"/><w:rPr><w:b/><w:bCs/><w:color w:val=\"C00000\"/></w:rPr></w:style>"
            + "<w:style w:type=\"table\" w:styleId=\"Held\"><w:name w:val=\"Held\"/><w:pPr><w:spacing w:after=\"0\" w:line=\"240\"/></w:pPr><w:rPr><w:i/><w:sz w:val=\"28\"/></w:rPr></w:style>",
            P("one") + "<w:tbl><w:tblPr><w:tblStyle w:val=\"Held\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:p><w:pPr><w:pStyle w:val=\"Tight\"/><w:jc w:val=\"center\"/></w:pPr><w:r><w:t>held</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
            + "<w:p><w:r><w:rPr><w:rStyle w:val=\"Strong\"/><w:color w:val=\"0070C0\"/></w:rPr><w:t>styled</w:t></w:r></w:p>");
        using DocxWindowedDocument styledLook = DocxWindowedDocument.Open(styledPath, InMemory);
        styledLook.ScanAhead(int.MaxValue);
        styledLook.ApplyParagraphEdit(1, new DocxParagraphCreateStyle(1, "Of the cell", 0, 4));
        string madeStyle = styledLook.StyleDefinitionForTest(Regex.Match(styledLook.BlockXml(1), "<w:pStyle w:val=\"([^\"]+)\"").Groups[1].Value) ?? "";
        TestReport.Check(Regex.IsMatch(madeStyle, "<w:pPr><w:spacing w:after=\"0\" ?/><w:jc w:val=\"center\" ?/></w:pPr><w:rPr><w:sz w:val=\"28\" ?/></w:rPr>") && !styledLook.BlockXml(1).Contains("<w:jc"), "a style made in a cell has the table style's look: " + madeStyle);
        styledLook.ApplyParagraphEdit(2, new DocxParagraphInsertNote(3));
        TestReport.Check(Regex.IsMatch(styledLook.BlockXml(2), "<w:r><w:rPr>(<w:rStyle w:val=\"FootnoteReference\"/>)?<w:b/><w:bCs/><w:color w:val=\"0070C0\"/>(<w:vertAlign w:val=\"superscript\"/>)?</w:rPr><w:footnoteReference"), "a note in a character style's text has its look, the text's own over it: " + styledLook.BlockXml(2));
        TestReport.Check(Throws(() => document.ApplyParagraphEdit(0, new DocxInsertTable(0, 0, 2))) && Throws(() => document.ApplyParagraphEdit(0, new DocxInsertTable(0, 2, 64))), "no rows, or more than 63 columns, are refused");
    }

    private static bool Throws(Action action)
    {
        try { action(); return false; }
        catch (ArgumentException) { return true; }
    }

    private const string Existing =
        "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>"
        + "<w:tr w14:paraId=\"1\" w14:textId=\"2\"><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/><w:vMerge w:val=\"restart\"/><w:vAlign w:val=\"center\"/></w:tcPr><w:p><w:bookmarkStart w:id=\"1\" w:name=\"b\"/><w:r><w:rPr><w:b/></w:rPr><w:t>merged</w:t></w:r></w:p><w:bookmarkEnd w:id=\"1\"/><w:p><w:r><w:t>more</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>b1</w:t></w:r></w:p></w:tc></w:tr>"
        + "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>hidden</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>b2 &amp; &lt;</w:t></w:r></w:p></w:tc></w:tr>"
        + "<w:tr><w:trPr><w:del w:id=\"9\" w:author=\"a\"/></w:trPr><w:tc><w:p><w:r><w:t>gone</w:t></w:r></w:p></w:tc></w:tr>"
        + "<w:tr><w:tc><w:p><w:r><w:t>a3</w:t></w:r></w:p></w:tc><w:tc><w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>control</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p/></w:tc></w:tr></w:tbl>";

    private static void RunExistingTable()
    {
        string body = P("a") + Existing + P("item", "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>") + P("Head", "<w:pStyle w:val=\"H1\"/>");
        string path = DocxFormatEditTest.WritePackage("table-existing-v1.docx", RtlDefaults, body.Replace("w14:paraId=\"1\" w14:textId=\"2\"", "w:rsidR=\"00A\""));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        string original = Body(document);
        string text = document.ParagraphText(1);
        TestReport.Check(text == "merged\rmore\x07" + "b1\x07" + "b2 & <\x07" + "a3\x07" + "control\r" && DrawnText(document, 1) == text, "merged, deleted and controlled content as the page draws it: " + DrawnText(document, 1).Replace('\r', '/').Replace('\x07', '|'));
        document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(3, 1, 8, ["X"]));
        TestReport.Check(document.ParagraphText(1).StartsWith("merXore\x07", StringComparison.Ordinal) && document.BlockXml(1).Contains("<w:bookmarkEnd w:id=\"1\"/>"), "two paragraphs of a cell joined over a bookmark's end, which stays");
        document.Undo();
        DocxEditOutcome row = document.ApplyParagraphEdit(1, new DocxTableEdit(0, 0, DocxTableCommand.InsertRowBelow));
        XElement[] rows = Table(document, 1).Elements(W + "tr").ToArray();
        TestReport.Check(rows.Length == 5 && rows[1].Element(W + "trPr") is null or { HasElements: false } && rows[1].Elements(W + "tc").First().Element(W + "tcPr")!.Elements().Select(e => e.Name.LocalName).SequenceEqual(["tcW", "vMerge", "vAlign"])
                         && (string?)rows[1].Descendants(W + "vMerge").Single().Attribute(W + "val") is null && document.ParagraphText(1).StartsWith("merged\rmore\x07" + "b1\x07\x07" + "b2", StringComparison.Ordinal) && DrawnText(document, 1) == document.ParagraphText(1),
                         "a row inside a merged cell: the merge runs on through it, the repeated header is not copied");
        TestReport.Check(row.CaretOffset == 15, $"the caret in the new row's first drawn cell ({row.CaretOffset})");
        CheckIndex(document, "row in an existing table");
        document.Undo();
        int end = text.Length;
        document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(7, end - 7, "new"));
        TestReport.Check(document.ParagraphText(1) == "\x07\x07\x07\x07new" && DrawnText(document, 1) == document.ParagraphText(1), "typing over many cells: each emptied, the text in the last: " + document.ParagraphText(1).Replace('\r', '/').Replace('\x07', '|'));
        document.Undo();
        TestReport.Check(Body(document) == original, "undone to the same bytes");
        document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 2, 4, new DocxRunFormat(Italic: true)));
        TestReport.Check(Regex.Matches(document.BlockXml(1), "<w:i/>").Count == 13 && !Regex.IsMatch(document.BlockXml(1), "<w:i/>[^/]*/></w:rPr><w:t>(hidden|gone)"), "a format over text and table formats the drawn cells, their 6 runs and 7 marks: " + Regex.Matches(document.BlockXml(1), "<w:i/>").Count);
        document.Undo();
        TestReport.Check(Body(document) == original, "undone");
    }

    private static void RunRanges()
    {
        string path = DocxFormatEditTest.WritePackage("table-ranges-v1.docx", RtlDefaults, P("start") + P("mid"));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(1, new DocxInsertTable(0, 1, 2));
        document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "aa"));
        document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(3, 0, "bb"));
        string original = Body(document);
        void Check(int block, int offset, int endBlock, int endOffset, string[] lines, string[] expected, string what)
        {
            document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(offset, endBlock, endOffset, lines));
            string[] found = Enumerable.Range(0, document.BlockCount).Where(b => document.BlockXml(b).TrimStart() is { } xml && (xml.StartsWith("<w:p>") || xml.StartsWith("<w:tbl>"))).Select(document.ParagraphText).ToArray();
            TestReport.Check(found.SequenceEqual(expected), $"{what}: " + string.Join(" ¶ ", found).Replace('\x07', '|'));
            CheckIndex(document, what);
            document.Undo();
            TestReport.Check(Body(document) == original, what + ": undone");
        }
        Check(0, 2, 2, 1, ["X"], ["stXid"], "from text over a whole table into text: the table goes");
        Check(0, 2, 1, 1, ["X", "Y"], ["stX", "Y", "a\x07" + "bb", "mid"], "from text into a table: the covered cell text goes, the cells stay");
        Check(1, 1, 2, 1, ["X"], ["start", "aX\x07", "id"], "from a table into text: the new text in the first cell");
        Check(1, 0, 2, 1, [""], ["start", "id"], "from a table's start into text: the table goes");
        Check(0, 0, 2, 3, [""], [""], "select all, delete: one empty paragraph");
        Check(0, 5, 1, 5, [""], ["start", "mid"], "a whole table covered from the text before it");
    }

    /// <summary>What a cell may hold that its text does not count (a note's reference) and a link, row exceptions, a list style.</summary>
    private static void RunCellContents()
    {
        static string Cell(string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc>";
        static string Note(int id) => $"<w:r><w:footnoteReference w:id=\"{id}\"/></w:r>";
        string table = "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>"
            + "<w:tr><w:tblPrEx><w:tblCellMar><w:left w:w=\"10\" w:type=\"dxa\"/></w:tblCellMar></w:tblPrEx><w:trPr><w:cantSplit/></w:trPr>"
            + Cell("<w:p><w:r><w:t xml:space=\"preserve\">see </w:t></w:r><w:hyperlink w:anchor=\"x\"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>")
            + Cell($"<w:p>{Note(3)}</w:p>") + Cell($"<w:p><w:r><w:t>b</w:t></w:r>{Note(2)}</w:p>") + "</w:tr></w:tbl>";
        string path = DocxFormatEditTest.WritePackage("table-contents-v1.docx", RtlDefaults + "<w:style w:type=\"paragraph\" w:styleId=\"Plain\"><w:name w:val=\"Plain\"/></w:style>", table + $"<w:p>{Note(4)}<w:r><w:t>after</w:t></w:r></w:p>");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        string original = Body(document);
        TestReport.Check(document.ParagraphText(0) == "see link\x07\x07" + "b", "a link's text is in the cell's text");
        TestReport.Check(document.SelectionText(0, 0, 0, 9) == "see link", "copy of a part of a table keeps the link's text: " + document.SelectionText(0, 0, 0, 9).Replace('\n', '/'));
        TestReport.Check(document.SelectionText(0, 2, 0, 40).Contains('b') && document.SelectionText(0, 30, 0, 40) == "", "places past the table's text are its end");
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(8, 0, 11, [""]));
        TestReport.Check(document.ParagraphText(0) == "\x07\x07" && !document.BlockXml(0).Contains("w:id=\"3\"") && !document.BlockXml(0).Contains("w:id=\"2\""), "deleting over cells takes the notes of every cell of them: " + document.BlockXml(0));
        document.Undo();
        TestReport.Check(Body(document) == original, "undone");
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, 0, 9, [""]));
        TestReport.Check(document.BlockXml(0).Contains("w:id=\"2\"") && !document.BlockXml(0).Contains("w:id=\"3\""), "a range that ends before a cell's text takes that cell with its note, not the next one");
        document.Undo();
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(11, 1, 2, [""]));
        TestReport.Check(!document.BlockXml(1).Contains("footnoteReference") && document.ParagraphText(1) == "ter", "from a table into the text after it: the reference at that text's start goes too: " + document.BlockXml(1));
        document.Undo();
        document.ApplyParagraphEdit(0, new DocxTableEdit(11, 11, DocxTableCommand.InsertRowBelow));
        XElement[] rows = Table(document, 0).Elements(W + "tr").ToArray();
        TestReport.Check(rows.Length == 2 && rows[1].Elements().Take(2).Select(e => e.Name.LocalName).SequenceEqual(["tblPrEx", "trPr"]), "a new row keeps the row's own table properties, before w:trPr");
        document.Undo();
        TestReport.Check(Body(document) == original, "undone");
    }

    /// <summary>A new cell takes a cell's look alone: whatever the document has once is there once after every command, and what a new cell must not have it has not.</summary>
    private static void RunNewCellsHoldNothing()
    {
        const string By = "w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"";
        static string Cell(int id, string content) => $"<w:tc w:id=\"cell{id}\"><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/><w:tcPrChange w:id=\"{70 + id}\" {By}><w:tcPr/></w:tcPrChange></w:tcPr>{content}</w:tc>";
        static string Note(int id, string kind = "footnote") => $"<w:r><w:rPr><w:rStyle w:val=\"NoteMark\"/></w:rPr><w:{kind}Reference w:id=\"{id}\"/></w:r>";
        const string Mark = "<w:pPr><w:keepNext/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/><w:ins w:id=\"60\" " + By + "/></w:numPr><w:jc w:val=\"center\"/><w:rPr><w:ins w:id=\"61\" " + By + "/><w:b/><w:rPrChange w:id=\"62\" " + By + "><w:rPr/></w:rPrChange></w:rPr>"
            + "<w:pPrChange w:id=\"63\" " + By + "><w:pPr/></w:pPrChange></w:pPr>";
        string table = "<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr>"
            + Cell(1, $"<w:p w:rsidR=\"00AA00AA\">{Mark}<w:bookmarkStart w:id=\"9\" w:name=\"here\"/><w:commentRangeStart w:id=\"8\"/><w:r><w:rPr><w:i/></w:rPr><w:t>a</w:t></w:r>{Note(2)}<w:commentRangeEnd w:id=\"8\"/><w:r><w:commentReference w:id=\"8\"/></w:r><w:bookmarkEnd w:id=\"9\"/></w:p>")
            + Cell(2, $"<w:p>{Note(3, "endnote")}</w:p>")
            + Cell(3, "<w:p><w:pPr><w:pageBreakBefore/><w:sectPr/></w:pPr><w:r><w:t>c</w:t></w:r><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"9525\" cy=\"9525\"/><wp:docPr id=\"5\" name=\"p\"/></wp:inline></w:drawing></w:r></w:p>")
            + "</w:tr></w:tbl>";
        string path = DocxFormatEditTest.WritePackage("table-new-cells-v1.docx", RtlDefaults, table + P("after"));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        string original = Body(document);
        static string OnlyOnce(string body) => string.Join(" ", Regex.Matches(body, "<w:(footnoteReference|endnoteReference|commentReference|bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|drawing|sectPr|pageBreakBefore|ins|rPrChange|pPrChange|tc w:id)\\b[^>]*>").Select(match => match.Value));
        string once = OnlyOnce(original);
        int length = document.ParagraphText(0).Length;
        foreach (int at in new[] { 0, 2, 3 })
        {
            TestReport.Check(at <= length, "the three cells' places");
            foreach (DocxParagraphEdit command in new DocxParagraphEdit[] { new DocxTableEdit(at, at, DocxTableCommand.InsertRowBelow), new DocxTableEdit(at, at, DocxTableCommand.InsertRowsAbove), new DocxTableEdit(at, at, DocxTableCommand.InsertRowsBelow),
                new DocxTableEdit(at, at, DocxTableCommand.InsertColumnsBefore), new DocxTableEdit(at, at, DocxTableCommand.InsertColumnsAfter), new DocxSplitCell(at, at, 1, 2), new DocxSplitCell(at, at, 2, 1), new DocxSplitCell(at, at, 3, 3) })
            {
                document.ApplyParagraphEdit(0, command);
                string found = OnlyOnce(Body(document));
                TestReport.Check(found == once && Regex.Matches(Body(document), "<w:tcPrChange").Count == 3, $"{command}: what the document has once is there once: {found}");
                document.Undo();
                TestReport.Check(Body(document) == original, $"{command}: undone");
            }
        }
        document.ApplyParagraphEdit(0, new DocxTableEdit(0, 0, DocxTableCommand.InsertColumnsBefore));
        XElement made = Table(document, 0).Descendants(W + "tc").First().Element(W + "p")!;
        XElement look = new(W + "p", new XElement(W + "pPr", new XElement(W + "keepNext"), new XElement(W + "numPr", new XElement(W + "ilvl", new XAttribute(W + "val", 0)), new XElement(W + "numId", new XAttribute(W + "val", 1))),
            new XElement(W + "jc", new XAttribute(W + "val", "center")), new XElement(W + "rPr", new XElement(W + "b"))), new XElement(W + "r", new XElement(W + "rPr", new XElement(W + "b"))));
        static string Bare(XElement element) => $"<{element.Name.LocalName}{string.Concat(element.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration).Select(attribute => $" {attribute.Name.LocalName}={attribute.Value}"))}>{string.Concat(element.Elements().Select(Bare))}";
        TestReport.Check(Bare(made) == Bare(look), "the new cell's paragraph is as the other's, with its mark's look and not its runs' (LibreOffice InsTableBox): " + made);
        document.Undo();
    }

    /// <summary>Rows deleted beside rows that are deleted as a tracked change, which the page does not draw: the caret goes to the next drawn row, else the one before, else under the table.</summary>
    private static void RunDeletedBesideTrackedRows()
    {
        static string Row(string text, bool isDeleted = false) => $"<w:tr>{(isDeleted ? "<w:trPr><w:del w:id=\"7\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"/></w:trPr>" : "")}<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>{P(text)}</w:tc></w:tr>";
        static string Of(string rows) => "<w:tbl><w:tblPr><w:tblW w:w=\"3000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>" + string.Concat(rows.Select(row => Row(row.ToString(), char.IsUpper(row)))) + "</w:tbl>";
        // (a capital: a row deleted as a tracked change)
        void Check(string name, string rows, int from, int to, string left, int caretBlock, int caret, bool isNested = false)
        {
            string table = isNested ? "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"5000\" w:type=\"dxa\"/></w:tcPr>" + P("x") + Of(rows) + P("y") + "</w:tc></w:tr></w:tbl>" : Of(rows);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"table-tracked-rows-{name}-v1.docx", RtlDefaults, table + P("after")), InMemory);
            document.ScanAhead(int.MaxValue);
            string original = Body(document);
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxTableEdit(from, to, DocxTableCommand.DeleteRows));
            string edited = Body(document), found = string.Concat(Regex.Matches(document.BlockXml(0), "<w:t>(.)</w:t>").Select(match => match.Groups[1].Value));
            TestReport.Check(found == left && outcome.CaretBlock == caretBlock && outcome.CaretOffset == caret, $"{name}: rows {found}, caret {outcome.CaretBlock}:{outcome.CaretOffset}, wanted {left}, {caretBlock}:{caret}");
            CheckIndex(document, name);
            document.Undo();
            TestReport.Check(Body(document) == original, name + ": undone");
            document.Redo();
            TestReport.Check(Body(document) == edited, name + ": redone");
        }
        Check("only-deleted-left", "aB", 0, 0, "B", 1, 0);
        Check("deleted-on-both-sides", "AbC", 0, 0, "AC", 1, 0);
        Check("next-drawn", "aBcd", 0, 0, "Bcd", 0, 0);
        Check("next-drawn-far", "xaBCDEFGe", 2, 2, "xBCDEFGe", 0, 2);
        Check("before", "abCD", 2, 2, "aCD", 0, 0);
        // a merged cell whose first row is tracked-deleted goes on in the only row left: the drawn cell beside it
        {
            static string Cell(string text, string merge) => $"<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/>{merge}</w:tcPr>{P(text)}</w:tc>";
            const string Tracked = "<w:trPr><w:del w:id=\"7\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"/></w:trPr>";
            string table = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr>" + Tracked + Cell("a", "<w:vMerge w:val=\"restart\"/>") + Cell("b", "") + "</w:tr><w:tr>" + Cell("", "<w:vMerge/>") + Cell("c", "")
                + "</w:tr><w:tr>" + Cell("d", "") + Cell("e", "") + "</w:tr></w:tbl>";
            using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("table-tracked-rows-merged-v1.docx", RtlDefaults, table + P("after")), InMemory);
            document.ScanAhead(int.MaxValue);
            int at = document.ParagraphText(0).IndexOf('d');
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxTableEdit(at, at, DocxTableCommand.DeleteRows));
            TestReport.Check(outcome.CaretBlock == 0 && outcome.CaretOffset == document.ParagraphText(0).IndexOf('c'), $"a merge begun in a tracked-deleted row: the caret in the drawn cell beside it, {outcome.CaretBlock}:{outcome.CaretOffset}");
        }
        Check("nested", "aB", 2, 2, "xBy", 0, 2, isNested: true);
    }

    /// <summary>Rows and columns put in and taken out of a plain 3 x 3 table: the texts, the widths, the caret, the journal.</summary>
    private static void RunRowsAndColumns()
    {
        string path = DocxFormatEditTest.WritePackage("table-structure-v1.docx", RtlDefaults, P("before") + P("after"));
        string journals = Path.Combine(TestReport.OutputDirectory, "table-structure-journal");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        string expected;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(1, new DocxInsertTable(0, 3, 3));
            for (int i = 8; i >= 0; i--) document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(i, 0, ((char)('a' + i)).ToString()));
            string original = Body(document);
            static string Rows(DocxWindowedDocument document, int block) => string.Join("/", Table(document, block).Elements(W + "tr").Select(row => string.Join("|", row.Elements(W + "tc").Select(cell => cell.Value))));
            static int Sum(DocxWindowedDocument document) => Table(document, 1).Element(W + "tblGrid")!.Elements(W + "gridCol").Sum(column => (int)column.Attribute(W + "w")!);
            TestReport.Check(Rows(document, 1) == "a|b|c/d|e|f/g|h|i", "the table to start from: " + Rows(document, 1));
            int width = Sum(document);
            // offsets: a 0, b 2, c 4, d 6, e 8, f 10, g 12, h 14, i 16
            void Check(DocxTableCommand command, int from, int to, string rows, int caret, bool keepsWidth, string what)
            {
                DocxEditOutcome outcome = document.ApplyParagraphEdit(1, new DocxTableEdit(from, to, command));
                string found = Rows(document, 1);
                XElement table = Table(document, 1);
                int[] grid = table.Element(W + "tblGrid")!.Elements(W + "gridCol").Select(column => (int)column.Attribute(W + "w")!).ToArray();
                bool widthsMatch = table.Elements(W + "tr").All(row => row.Elements(W + "tc").Select(cell => (int)cell.Element(W + "tcPr")!.Element(W + "tcW")!.Attribute(W + "w")!).SequenceEqual(grid));
                TestReport.Check(found == rows && outcome.CaretOffset == caret && widthsMatch && Sum(document) == width == keepsWidth && DrawnText(document, 1) == document.ParagraphText(1),
                    $"{what}: {found}, caret {outcome.CaretOffset}, width {Sum(document)} of {width}");
                CheckIndex(document, what);
                document.Undo();
                TestReport.Check(Body(document) == original, what + ": undone");
            }
            Check(DocxTableCommand.InsertRowsAbove, 8, 8, "a|b|c/||/d|e|f/g|h|i", 6, true, "a row above the caret's");
            Check(DocxTableCommand.InsertRowsBelow, 8, 8, "a|b|c/d|e|f/||/g|h|i", 12, true, "a row below");
            Check(DocxTableCommand.InsertRowsBelow, 2, 8, "a|b|c/d|e|f/||/||/g|h|i", 12, true, "two rows selected: two rows below");
            Check(DocxTableCommand.InsertColumnsBefore, 8, 8, "a||b|c/d||e|f/g||h|i", 9, true, "a column before the caret's");
            Check(DocxTableCommand.InsertColumnsAfter, 10, 10, "a|b|c|/d|e|f|/g|h|i|", 13, true, "a column after the last");
            Check(DocxTableCommand.InsertColumnsBefore, 0, 8, "||a|b|c/||d|e|f/||g|h|i", 0, true, "two columns selected: two before");
            Check(DocxTableCommand.DeleteRows, 8, 8, "a|b|c/g|h|i", 6, true, "the caret's row deleted: the next row's first cell");
            Check(DocxTableCommand.DeleteRows, 8, 12, "a|b|c", 4, true, "the last two rows deleted: the last cell of the row before");
            Check(DocxTableCommand.DeleteColumns, 8, 8, "a|c/d|f/g|i", 6, true, "the caret's column deleted");
            Check(DocxTableCommand.DeleteColumns, 2, 10, "a/d/g", 0, true, "the last two columns deleted");
            foreach (DocxTableCommand command in new[] { DocxTableCommand.DeleteRows, DocxTableCommand.DeleteColumns })
            {
                document.ApplyParagraphEdit(1, new DocxTableEdit(0, 16, command));
                TestReport.Check(document.BlockCount == 3 && !Body(document).Contains("<w:tbl>"), $"{command} over the whole table: the table goes");
                document.Undo();
                TestReport.Check(Body(document) == original, "undone");
            }
            TestReport.Check(Refused(() => { for (int i = 0; i < 61; i++) document.ApplyParagraphEdit(1, new DocxTableEdit(0, 0, DocxTableCommand.InsertColumnsAfter)); }), "a 64th column is refused");
            while (Body(document) != original) document.Undo();
            foreach (DocxTableCommand command in new[] { DocxTableCommand.InsertRowsAbove, DocxTableCommand.InsertRowsBelow, DocxTableCommand.InsertColumnsBefore, DocxTableCommand.InsertColumnsAfter })
                document.ApplyParagraphEdit(1, new DocxTableEdit(0, 0, command));
            document.ApplyParagraphEdit(1, new DocxTableEdit(0, 0, DocxTableCommand.DeleteRows));
            document.ApplyParagraphEdit(1, new DocxTableEdit(0, 0, DocxTableCommand.DeleteColumns));
            expected = Body(document);
            document.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, InMemory);
        recovered.ScanAhead(int.MaxValue);
        TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && Body(recovered) == expected, "every row and column edit replays from the journal to the same body");
        recovered.SaveEdits();
    }

    /// <summary>A deleted column's room goes to its neighbours, half each, at the table's edge to the one (swnewtable.cxx PrepareDeleteCol): the grid, the cells, spans, a share of the page and automatic widths.</summary>
    private static void RunDeletedColumnWidths()
    {
        static string Cell(string text, string width, int span = 1) => $"<w:tc><w:tcPr>{width}{(span > 1 ? $"<w:gridSpan w:val=\"{span}\"/>" : "")}</w:tcPr>{P(text)}</w:tc>";
        static string Twips(int width) => $"<w:tcW w:w=\"{width}\" w:type=\"dxa\"/>";
        static string Grid(string tableWidth, string rows) => $"<w:tbl><w:tblPr>{tableWidth}</w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid>{rows}</w:tbl>";
        string first = "<w:tr>" + Cell("a", Twips(2000)) + Cell("b", Twips(3000)) + Cell("c", Twips(1000)) + Cell("d", Twips(4000)) + "</w:tr>";
        string rows = first + "<w:tr>" + Cell("e", Twips(5000), 2) + Cell("f", Twips(5000), 2) + "</w:tr><w:tr>" + Cell("g", Twips(10000), 4) + "</w:tr>";
        void Deleted(string tableWidth, string table, int from, int to, string expected, string what)
        {
            string path = DocxFormatEditTest.WritePackage("table-delete-column-v1.docx", RtlDefaults, Grid(tableWidth, table) + P("after"));
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxTableEdit(from, to, DocxTableCommand.DeleteColumns));
            XElement made = Table(document, 0);
            string Width(XElement? of) => of is null ? "-" : (string?)of.Attribute(W + "type") == "dxa" ? (string)of.Attribute(W + "w")! : (string)of.Attribute(W + "type")!;
            string found = Width(made.Element(W + "tblPr")!.Element(W + "tblW")) + ":" + string.Join(",", made.Element(W + "tblGrid")!.Elements().Select(column => (string)column.Attribute(W + "w")!)) + ":"
                + string.Join("/", made.Elements(W + "tr").Select(row => string.Join("|", row.Elements(W + "tc").Select(cell => cell.Value + Width(cell.Element(W + "tcPr")?.Element(W + "tcW"))))));
            TestReport.Check(found == expected, $"{what}: {found}");
        }
        const string Fixed = "<w:tblW w:w=\"10000\" w:type=\"dxa\"/>", Auto = "<w:tblW w:w=\"0\" w:type=\"auto\"/>", Share = "<w:tblW w:w=\"5000\" w:type=\"pct\"/>", CellAuto = "<w:tcW w:w=\"0\" w:type=\"auto\"/>";
        Deleted(Fixed, rows, 2, 2, "10000:3500,2500,4000:a3500|c2500|d4000/e3500|f6500/g10000", "one between: half to each side");
        Deleted(Fixed, rows, 0, 0, "10000:5000,1000,4000:b5000|c1000|d4000/e5000|f5000/g10000", "the first: all to the next");
        Deleted(Fixed, rows, 6, 6, "10000:2000,3000,5000:a2000|b3000|c5000/e5000|f5000/g10000", "the last: all to the one before");
        Deleted(Fixed, rows, 2, 4, "10000:4000,6000:a4000|d6000/e4000|f6000/g10000", "two between, under two spans");
        Deleted(Fixed, rows, 0, 4, "10000:10000:d10000/f10000/g10000", "one left: as wide as the table was");
        Deleted(Auto, rows, 2, 2, "auto:3500,2500,4000:a3500|c2500|d4000/e3500|f6500/g10000", "an automatic table width stays");
        Deleted(Share, first, 2, 2, "pct:3500,2500,4000:a3500|c2500|d4000", "a share of the page stays");
        Deleted(Auto, first.Replace(Twips(2000), CellAuto).Replace(Twips(1000), CellAuto), 2, 2, "auto:3500,2500,4000:aauto|cauto|d4000", "an automatic cell width stays");
    }

    /// <summary>Every command from every cell to every later one of a table with spans, cells merged down and skipped columns: what holds for any table after it.</summary>
    private static void RunMergedRowsAndColumns()
    {
        static string Cell(string text, int span = 1, string merge = "") => $"<w:tc><w:tcPr><w:tcW w:w=\"{1000 * span}\" w:type=\"dxa\"/>{(span > 1 ? $"<w:gridSpan w:val=\"{span}\"/>" : "")}{(merge.Length > 0 ? $"<w:vMerge w:val=\"{merge}\"/>" : "")}</w:tcPr><w:p>{(text.Length > 0 ? $"<w:r><w:t>{text}</w:t></w:r>" : "")}</w:p></w:tc>";
        static string Grid(int columns, string rows) => $"<w:tbl><w:tblPr><w:tblW w:w=\"{1000 * columns}\" w:type=\"dxa\"/></w:tblPr><w:tblGrid>" + string.Concat(Enumerable.Repeat("<w:gridCol w:w=\"1000\"/>", columns)) + "</w:tblGrid>"
            + rows + "</w:tbl>";
        string main = "<w:tr>" + Cell("a", 2) + Cell("b", 1, "restart") + Cell("c") + "</w:tr>"
            + "<w:tr>" + Cell("d") + Cell("e") + Cell("", 1, "continue") + Cell("f") + "</w:tr>"
            + "<w:tr><w:trPr><w:gridBefore w:val=\"1\"/><w:wBefore w:w=\"1000\" w:type=\"dxa\"/></w:trPr>" + Cell("g") + Cell("", 1, "continue") + Cell("h") + "</w:tr>"
            + "<w:tr><w:trPr><w:gridAfter w:val=\"1\"/><w:wAfter w:w=\"1000\" w:type=\"dxa\"/></w:trPr>" + Cell("i", 3) + "</w:tr>";
        const string Before = "<w:trPr><w:gridBefore w:val=\"1\"/><w:wBefore w:w=\"1000\" w:type=\"dxa\"/></w:trPr>", After = "<w:trPr><w:gridAfter w:val=\"1\"/><w:wAfter w:w=\"1000\" w:type=\"dxa\"/></w:trPr>";
        // a row that skips the column a new one goes beside, its cell there merged down
        RunEveryCommand("table-skipped-after-v1.docx", Grid(3, "<w:tr>" + Cell("a", 1, "restart") + Cell("b") + Cell("c") + "</w:tr><w:tr>" + After + Cell("", 1, "continue") + Cell("d") + "</w:tr>"));
        RunEveryCommand("table-skipped-before-v1.docx", Grid(2, "<w:tr>" + Cell("a") + Cell("b", 1, "restart") + "</w:tr><w:tr>" + Before + Cell("", 1, "continue") + "</w:tr>"));
        RunEveryCommand("table-merged-v1.docx", Grid(4, main), document =>
        {
            document.ApplyParagraphEdit(0, new DocxTableEdit(2, 2, DocxTableCommand.DeleteRows));
            XElement[] second = Table(document, 0).Elements(W + "tr").First().Elements(W + "tc").ToArray();
            TestReport.Check((string?)second[2].Element(W + "tcPr")!.Element(W + "vMerge")!.Attribute(W + "val") == "restart", "the row a merge starts in deleted: it starts in the next row");
            // the file Word opens (docx-package-save.yml): the merge kept through a new column and a new row
            document.ApplyParagraphEdit(0, new DocxTableEdit(0, 0, DocxTableCommand.InsertColumnsAfter));
            document.ApplyParagraphEdit(0, new DocxTableEdit(0, 0, DocxTableCommand.InsertRowsBelow));
            TestReport.Check(Table(document, 0).Elements(W + "tr").Count() == 4 && Table(document, 0).Element(W + "tblGrid")!.Elements().Count() == 5, "4 rows, 5 columns to save");
            document.SaveEdits();
        });
        // repeated header rows stay the table's first rows
        const string Header = "<w:trPr><w:tblHeader/></w:trPr>";
        string headers = DocxFormatEditTest.WritePackage("table-headers-v1.docx", RtlDefaults, Grid(1, "<w:tr>" + Header + Cell("a") + "</w:tr><w:tr>" + Header + Cell("b") + "</w:tr><w:tr>" + Cell("c") + "</w:tr>") + P("after"));
        using DocxWindowedDocument headed = DocxWindowedDocument.Open(headers, InMemory);
        headed.ScanAhead(int.MaxValue);
        foreach ((int at, DocxTableCommand command, string rows) in new[] { (0, DocxTableCommand.InsertRowsAbove, "1110"), (0, DocxTableCommand.InsertRowsBelow, "1110"), (2, DocxTableCommand.InsertRowsBelow, "1100"), (4, DocxTableCommand.InsertRowsAbove, "1100") })
        {
            headed.ApplyParagraphEdit(0, new DocxTableEdit(at, at, command));
            string found = string.Concat(Table(headed, 0).Elements(W + "tr").Select(row => row.Element(W + "trPr")?.Element(W + "tblHeader") is null ? "0" : "1"));
            TestReport.Check(found == rows, $"{command} at {at} of a table with two header rows: {found}");
            headed.Undo();
        }
    }

    /// <summary>Cells merged and split in a plain 3 x 3 table: the texts, the spans, the rows and columns made and gone, the journal, the file Word opens.</summary>
    private static void RunMergeAndSplit()
    {
        string path = DocxFormatEditTest.WritePackage("table-merge-split-v1.docx", RtlDefaults, P("before") + P("after"));
        string journals = Path.Combine(TestReport.OutputDirectory, "table-merge-split-journal");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        string expected;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(1, new DocxInsertTable(0, 3, 3));
            for (int i = 8; i >= 0; i--) document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(i, 0, ((char)('a' + i)).ToString()));
            string original = Body(document);
            // a cell: its paragraphs' texts joined by '+', its columns when more than one, ^ the first and v the others merged down
            static string Shape(DocxWindowedDocument document) => string.Join("/", Table(document, 1).Elements(W + "tr").Select(row => string.Join("|", row.Elements(W + "tc").Select(cell =>
            {
                XElement properties = cell.Element(W + "tcPr")!;
                XElement? merge = properties.Element(W + "vMerge");
                return string.Join("+", cell.Elements(W + "p").Select(p => p.Value)) + ((string?)properties.Element(W + "gridSpan")?.Attribute(W + "val") ?? "")
                       + (merge is null ? "" : (string?)merge.Attribute(W + "val") == "restart" ? "^" : "v");
            }))));
            static int Columns(DocxWindowedDocument document) => Table(document, 1).Element(W + "tblGrid")!.Elements().Count();
            void Check(DocxParagraphEdit edit, string shape, int columns, int caret, string what, bool undoes = true)
            {
                string before = Body(document);
                DocxEditOutcome outcome = document.ApplyParagraphEdit(1, edit);
                string found = Shape(document);
                TestReport.Check(found == shape && Columns(document) == columns && outcome.CaretOffset == caret && DrawnText(document, 1) == document.ParagraphText(1),
                    $"{what}: {found}, {Columns(document)} columns, caret {outcome.CaretOffset}");
                CheckIndex(document, what);
                if (!undoes) return;
                document.Undo();
                TestReport.Check(Body(document) == before, what + ": undone in one step");
            }
            static DocxTableEdit Merge(int from, int to) => new(from, to, DocxTableCommand.MergeCells);
            // offsets: a 0, b 2, c 4, d 6, e 8, f 10, g 12, h 14, i 16
            Check(Merge(8, 10), "a|b|c/d|e+f2/g|h|i", 3, 8, "two cells of a row merged");
            Check(Merge(8, 14), "a|b|c/d|e+h^|f/g|v|i", 3, 8, "two cells of a column merged");
            Check(Merge(0, 8), "a+b+d+e2^|c/2v|f/g|h|i", 3, 0, "two by two merged");
            Check(Merge(6, 16), "a|b|c/d+e+f+g+h+i3", 3, 6, "two whole rows merged: the second goes");
            Check(Merge(0, 16), "a+b+c+d+e+f+g+h+i3", 3, 0, "the whole table merged: one cell");
            TestReport.Check(Refused(() => document.ApplyParagraphEdit(1, Merge(8, 9))), "one cell is not merged");
            Check(new DocxSplitCell(8, 8, 1, 2), "a|b2|c/d|e||f/g|h2|i", 4, 8, "a cell split into two columns");
            Check(new DocxSplitCell(8, 8, 2, 1), "a|b|c/d^|e|f^/v||v/g|h|i", 3, 8, "a cell split into two rows");
            Check(new DocxSplitCell(8, 8, 3, 2), "a|b2|c/d^|e||f^/v|||v/v|||v/g|h2|i", 4, 8, "a cell split into three rows, two columns");
            Check(new DocxSplitCell(0, 8, 1, 2), "a+b+d+e^|^|c/v|v|f/g|h|i", 3, 0, "several cells: merged, then split");
            TestReport.Check(!document.ApplyParagraphEdit(1, new DocxSplitCell(8, 8, 1, 1)).Changed && Body(document) == original, "a cell split into one: nothing");
            TestReport.Check(Refused(() => document.ApplyParagraphEdit(1, new DocxSplitCell(8, 8, 1, 62))), "a split past 63 columns is refused");
            // a merged cell split to what it was made of: the same rows, columns and widths
            document.ApplyParagraphEdit(1, Merge(0, 8));
            Check(new DocxSplitCell(0, 0, 2, 2), "a+b+d+e||c/||f/g|h|i", 3, 0, "a merged cell split back: no new row or column");
            document.Undo();
            // empty cells give no paragraph; an empty first cell takes the next one's
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 1, ""));
            Check(Merge(0, 3), "b+c3/d|e|f/g|h|i", 3, 0, "an empty first cell gives nothing");
            document.Undo();
            TestReport.Check(Body(document) == original, "undone");
            // what is saved: a merged block in the middle, a cell split both ways
            Check(Merge(8, 16), "a|b|c/d|e+f+h+i2^/g|2v", 3, 8, "the last four merged", undoes: false);
            Check(new DocxSplitCell(0, 0, 2, 2), "a||b^|c^/||v|v/d2|e+f+h+i2^/g2|2v", 4, 0, "the first cell split two by two", undoes: false);
            document.ApplyParagraphEdit(1, new DocxSplitCell(0, 0, 1, 3));
            document.ApplyParagraphEdit(1, Merge(0, 4));
            expected = Body(document);
            document.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, InMemory);
        recovered.ScanAhead(int.MaxValue);
        TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && Body(recovered) == expected, "merges and splits replay from the journal to the same body");
        recovered.Undo();
        recovered.Undo();
        recovered.SaveEdits();      // (docx-package-save.yml: Word opens it)

        // what stands around the texts: lines, a bookmark, a nested table, a repeated header, a set height
        static string Cell(string properties, string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/>{properties}</w:tcPr>{content}</w:tc>";
        static string Lines(string color) => "<w:tcBorders>" + string.Concat(new[] { "top", "left", "bottom", "right" }.Select(side => $"<w:{side} w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"{color}\"/>")) + "</w:tcBorders>";
        const string Nested = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"500\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>n</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>";
        string odd = "<w:tbl><w:tblPr><w:tblW w:w=\"2000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val=\"900\" w:hRule=\"exact\"/><w:tblHeader/></w:trPr>"
            + Cell(Lines("111111"), P("a")) + Cell("<w:vMerge/>" + Lines("222222"), "<w:p><w:bookmarkStart w:id=\"7\" w:name=\"here\"/><w:bookmarkEnd w:id=\"7\"/></w:p>") + "</w:tr><w:tr>"
            + Cell("", P("b")) + Cell(Lines("333333"), Nested) + "</w:tr></w:tbl>";
        string oddPath = DocxFormatEditTest.WritePackage("table-merge-odd-v1.docx", RtlDefaults, odd.Replace("<w:vMerge/>", "") + P("after"));
        using DocxWindowedDocument held = DocxWindowedDocument.Open(oddPath, InMemory);
        held.ScanAhead(int.MaxValue);
        held.ApplyParagraphEdit(0, new DocxTableEdit(0, 7, DocxTableCommand.MergeCells));
        XElement one = Table(held, 0).Elements(W + "tr").Single().Elements(W + "tc").Single();
        string Line(string side) => (string)one.Element(W + "tcPr")!.Element(W + "tcBorders")!.Element(W + side)!.Attribute(W + "color")!;
        TestReport.Check(Line("top") == "111111" && Line("left") == "111111" && Line("right") == "333333" && Line("bottom") == "333333", "the merged cell's lines: the first cell's top and start, the last one's end and bottom");
        TestReport.Check(one.Descendants(W + "bookmarkStart").Count() == 1 && one.Descendants(W + "bookmarkEnd").Count() == 1 && one.Elements().Last().Name == W + "p" && one.Elements(W + "tbl").Count() == 1, "a bookmark of an empty cell and a nested table stay: " + one);
        held.Undo();
        // a merged cell that starts with a nested table: it is split, not the table in it
        const string Comment = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc>{0}</w:tc><w:tc><w:p><w:bookmarkStart w:id=\"9\" w:name=\"over\"/><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr>"
            + "<w:tr><w:tc><w:p><w:r><w:t>c</w:t></w:r><w:bookmarkEnd w:id=\"9\"/></w:p></w:tc><w:tc><w:p><w:r><w:t>d</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        using DocxWindowedDocument around = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("table-merge-nested-v1.docx", RtlDefaults, Comment.Replace("{0}", Nested) + P("after")), InMemory);
        around.ScanAhead(int.MaxValue);
        TestReport.Check(around.ParagraphText(0) == "n\x07\x07" + "b\x07" + "c\x07" + "d", "the nested table's text first: " + around.ParagraphText(0).Replace('\x07', '|'));
        around.ApplyParagraphEdit(0, new DocxSplitCell(2, 3, 1, 2));
        XElement outer = Table(around, 0);
        TestReport.Check(outer.Elements(W + "tr").First().Elements(W + "tc").Count() == 2 && outer.Descendants(W + "tbl").Single().Elements(W + "tr").Single().Elements(W + "tc").Count() == 1, "cells starting with a nested table merged and split: the outer cell is split: " + outer);
        around.Undo();
        // a range from a cell between into a merged one: never backwards
        around.ApplyParagraphEdit(0, new DocxTableEdit(2, 6, DocxTableCommand.MergeCells));
        string ranged = around.BlockXml(0);
        TestReport.Check(ranged.Contains("bookmarkStart") && ranged.IndexOf("bookmarkStart", StringComparison.Ordinal) < ranged.IndexOf("bookmarkEnd", StringComparison.Ordinal), "a bookmark from the second cell into one merged into the first stays in order: " + ranged);
        held.ApplyParagraphEdit(0, new DocxSplitCell(0, 0, 3, 1));
        XElement[] headers = Table(held, 0).Elements(W + "tr").Take(3).ToArray();
        TestReport.Check(headers.All(row => row.Element(W + "trPr")!.Element(W + "tblHeader") is not null && (string)row.Element(W + "trPr")!.Element(W + "trHeight")!.Attribute(W + "val")! == "300"
            && (string)row.Element(W + "trPr")!.Element(W + "trHeight")!.Attribute(W + "hRule")! == "exact"), "a repeated header row of a set height split in three: three header rows, a third of the height each");
        // cells merged across the older way (w:hMerge): a merge that touches one takes them all, a split makes them one first, and widths in shares of the table stay when no column is added
        string across = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr>"
            + Cell("", P("a")) + Cell("<w:hMerge w:val=\"restart\"/>", P("b")) + Cell("<w:hMerge/>", P("c")) + "</w:tr><w:tr>" + Cell("", P("d")).Replace("w:w=\"1000\" w:type=\"dxa\"", "w:w=\"1666\" w:type=\"pct\"") + Cell("", P("e")) + Cell("", P("f")) + "</w:tr></w:tbl>";
        using DocxWindowedDocument older = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("table-merge-across-v1.docx", RtlDefaults, across + P("after")), InMemory);
        older.ScanAhead(int.MaxValue);
        older.ApplyParagraphEdit(0, new DocxTableEdit(0, 2, DocxTableCommand.MergeCells));
        XElement[] whole = Table(older, 0).Elements(W + "tr").First().Elements(W + "tc").ToArray();
        TestReport.Check(whole.Length == 1 && string.Join("+", whole[0].Elements(W + "p").Select(p => p.Value)) == "a+b+c" && !Table(older, 0).Descendants(W + "hMerge").Any(), "a merge into cells merged by w:hMerge takes them whole");
        older.Undo();
        older.ApplyParagraphEdit(0, new DocxSplitCell(2, 2, 2, 1));
        TestReport.Check(Table(older, 0).Elements(W + "tr").Count() == 3 && Table(older, 0).Elements(W + "tr").First().Elements(W + "tc").Count() == 2 && !Table(older, 0).Descendants(W + "hMerge").Any(), "a cell of w:hMerge split: one cell first, then split");
        older.Undo();
        older.ApplyParagraphEdit(0, new DocxSplitCell(6, 6, 2, 1));
        TestReport.Check(Table(older, 0).Elements(W + "tr").Skip(1).All(row => (string?)row.Elements(W + "tc").First().Descendants(W + "tcW").Single().Attribute(W + "type") == "pct"), "a cell split into rows only keeps its width as it was written");
        // rows merged away under a row of exact height: the height they had goes to it
        static string Row(string height, params string[] cells) => $"<w:tr>{(height.Length > 0 ? $"<w:trPr><w:trHeight {height}/></w:trPr>" : "")}{string.Concat(cells)}</w:tr>";
        static string TwoColumns(params string[] rows) => "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid>" + string.Concat(rows) + "</w:tbl>";
        DocxWindowedDocument MergedIn(string name, string table, int from, int to)
        {
            DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage(name, RtlDefaults, table + P("after")), InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxTableEdit(from, to, DocxTableCommand.MergeCells));
            return document;
        }
        foreach ((string below, string height, string rule) in new[] { ("w:val=\"300\" w:hRule=\"exact\"", "700", "exact"), ("w:val=\"300\"", "700", "atLeast"), ("", "400", "atLeast") })
        {
            using DocxWindowedDocument high = MergedIn("table-merge-height-v1.docx", TwoColumns(Row("w:val=\"400\" w:hRule=\"exact\"", Cell("", P("a")), Cell("", P("b"))), Row(below, Cell("", P("c")), Cell("", P("d")))), 0, 6);
            XElement set = Table(high, 0).Elements(W + "tr").Single().Element(W + "trPr")!.Element(W + "trHeight")!;
            TestReport.Check((string?)set.Attribute(W + "val") == height && (string?)set.Attribute(W + "hRule") == rule, $"a row of height '{below}' merged away under an exact one: {set}");
        }
        // two bookmarks of one id, each in order: neither is moved
        static string Marked(string name, string text) => $"<w:p><w:bookmarkStart w:id=\"5\" w:name=\"{name}\"/><w:r><w:t>{text}</w:t></w:r><w:bookmarkEnd w:id=\"5\"/></w:p>";
        using (DocxWindowedDocument twice = MergedIn("table-merge-ids-v1.docx", TwoColumns(Row("", Cell("", Marked("one", "a")), Cell("", Marked("two", "b")))), 0, 2))
            TestReport.Check(string.Join(",", Table(twice, 0).Descendants().Where(e => e.Name.LocalName is "bookmarkStart" or "bookmarkEnd" or "t").Select(e => (string?)e.Attribute(W + "name") ?? (e.Name.LocalName == "t" ? e.Value : "end"))) == "one,a,end,two,b,end", "two bookmarks of one id stay where they were");
        // a first row's cell continued from nothing becomes the merged cell: the bookmark's end in it stays
        string orphan = TwoColumns(Row("", Cell("", P("a")), Cell("", P("b"))), Row("", Cell("", P("c")), Cell("", P("d")))).Replace("<w:tr><w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>a</w:t></w:r></w:p>",
            "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/><w:vMerge/></w:tcPr><w:p><w:bookmarkStart w:id=\"8\" w:name=\"hidden\"/><w:bookmarkEnd w:id=\"8\"/></w:p>");
        using (DocxWindowedDocument kept = MergedIn("table-merge-orphan-v1.docx", orphan, 0, 2))      // text: b, c, d
            TestReport.Check(Table(kept, 0).Descendants(W + "bookmarkStart").Count() == 1 && Table(kept, 0).Descendants(W + "bookmarkEnd").Count() == 1 && kept.ParagraphText(0).Contains("b"), "the marks of a first cell continued from nothing stay: " + kept.BlockXml(0));
    }

    private static void RunEveryCommand(string name, string table, Action<DocxWindowedDocument>? then = null)
    {
        string path = DocxFormatEditTest.WritePackage(name, RtlDefaults, table + P("after"));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        string original = Body(document);
        int length = document.ParagraphText(0).Length, done = 0, refused = 0;
        static string LettersOf(string text) => new(text.Where(char.IsLetter).OrderBy(letter => letter).ToArray());      // (a merge puts a cell's text before another's)
        string failure = "", lettersBefore = LettersOf(document.ParagraphText(0));
        int Val(XElement? parent, string name, int absent) => (int?)parent?.Element(W + name)?.Attribute(W + "val") ?? absent;
        string Wrong(XElement edited)
        {
            int[] grid = edited.Element(W + "tblGrid")!.Elements(W + "gridCol").Select(column => (int)column.Attribute(W + "w")!).ToArray();
            if ((int)edited.Element(W + "tblPr")!.Element(W + "tblW")!.Attribute(W + "w")! != grid.Sum()) return "the table's width is not its columns'";
            var above = new Dictionary<int, (int Span, string Merge)>();
            foreach (XElement row in edited.Elements(W + "tr"))
            {
                XElement[] cells = row.Elements(W + "tc").ToArray();
                if (cells.Length == 0) return "a row without cells";
                var here = new Dictionary<int, (int Span, string Merge)>();
                int column = Val(row.Element(W + "trPr"), "gridBefore", 0);
                foreach (XElement cell in cells)
                {
                    XElement properties = cell.Element(W + "tcPr")!;
                    int span = Val(properties, "gridSpan", 1);
                    string merge = (string?)properties.Element(W + "vMerge")?.Attribute(W + "val") ?? (properties.Element(W + "vMerge") is null ? "" : "continue");
                    if (column + span > grid.Length) return "cells past the grid";
                    if ((int)properties.Element(W + "tcW")!.Attribute(W + "w")! != grid.Skip(column).Take(span).Sum()) return "a cell's width is not its columns'";
                    if (merge == "continue" && !(above.TryGetValue(column, out var up) && up.Span == span && up.Merge.Length > 0)) return "a merged cell without the one it continues";
                    if (cell.Elements().Last().Name != W + "p") return "a cell that does not end with a paragraph";
                    here[column] = (span, merge);
                    column += span;
                }
                if (column + Val(row.Element(W + "trPr"), "gridAfter", 0) != grid.Length) return $"a row of {column} columns in a grid of {grid.Length}";
                above = here;
            }
            return "";
        }
        for (int from = 0; from <= length && failure.Length == 0; from++)
            for (int to = from; to <= length && failure.Length == 0; to++)
                foreach (DocxParagraphEdit command in new[] { DocxTableCommand.InsertRowBelow, DocxTableCommand.InsertRowsAbove, DocxTableCommand.InsertRowsBelow, DocxTableCommand.InsertColumnsBefore, DocxTableCommand.InsertColumnsAfter, DocxTableCommand.DeleteRows, DocxTableCommand.DeleteColumns, DocxTableCommand.MergeCells }
                    .Select(command => (DocxParagraphEdit)new DocxTableEdit(from, to, command))
                    .Concat([new DocxSplitCell(from, to, 1, 2), new DocxSplitCell(from, to, 2, 1), new DocxSplitCell(from, to, 2, 2), new DocxSplitCell(from, to, 3, 3), new DocxSplitCell(from, to, 5, 1)]))
                {
                    DocxEditOutcome outcome;
                    // (a range that is no rectangle - skipped columns in it - or one cell: not merged)
                    try { outcome = document.ApplyParagraphEdit(0, command); } catch (DocxEditRefusedException) when (command is DocxSplitCell or DocxTableEdit { Command: DocxTableCommand.MergeCells }) { refused++; continue; }
                    string wrong = "";
                    if (document.BlockXml(0).StartsWith("<w:tbl>", StringComparison.Ordinal))
                    {
                        wrong = Wrong(Table(document, 0));
                        if (wrong.Length == 0 && DrawnText(document, 0) != document.ParagraphText(0)) wrong = "the drawn text is not the table's text";
                        if (wrong.Length == 0 && outcome.CaretOffset > document.ParagraphText(0).Length) wrong = "the caret is past the text";
                        string letters = LettersOf(document.ParagraphText(0));
                        if (wrong.Length == 0 && command is not DocxTableEdit { Command: DocxTableCommand.DeleteRows or DocxTableCommand.DeleteColumns } && letters != lettersBefore) wrong = "text was lost: " + letters;
                    }
                    if (wrong.Length > 0) { failure = $"{command} {from}..{to}: {wrong}: {document.BlockXml(0)}"; break; }
                    // made from the whole table: the same
                    (string byRows, int caret) = (Body(document), outcome.CaretOffset);
                    document.Undo();
                    DocxWindowedDocument.ReadsAllRowsForTest = true;
                    try { outcome = document.ApplyParagraphEdit(0, command); } finally { DocxWindowedDocument.ReadsAllRowsForTest = false; }
                    if (Body(document) != byRows || outcome.CaretOffset != caret) { failure = $"{command} {from}..{to}: the rows alone gave another table than the whole: {byRows} (caret {caret}) / {Body(document)} ({outcome.CaretOffset})"; break; }
                    document.Undo();
                    if (Body(document) != original) { failure = $"{command} {from}..{to}: not undone"; break; }
                    done++;
                }
        TestReport.Check(failure.Length == 0, $"{name}: every command over every range ({done} edits, {refused} refused){failure}");
        then?.Invoke(document);
    }

    /// <summary>50,000 paragraphs: every table edit stays local (no scan of the body) and its time is printed.</summary>
    private static void RunBigDocument()
    {
        const int Paragraphs = 50000;
        var body = new StringBuilder();
        for (int i = 0; i < Paragraphs; i++) body.Append(i % 500 == 0 ? P("Head " + i, "<w:pStyle w:val=\"H1\"/>") : P($"paragraph {i} of the long document, with some words in it"));
        string path = DocxFormatEditTest.WritePackage("table-big-v1.docx", RtlDefaults, body.ToString());
        foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = mode });
            document.ScanAhead(int.MaxValue);
            int at = Paragraphs / 2;
            document.ApplyParagraphEdit(at, new DocxParagraphReplaceText(0, 0, "x"));       // the first edit makes the edited body
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            var times = new List<string>();
            void Time(string what, Action action)
            {
                var watch = Stopwatch.StartNew();
                action();
                times.Add($"{what} {watch.Elapsed.TotalMilliseconds:0.0} ms");
            }
            Time("insert 8x10", () => document.ApplyParagraphEdit(at, new DocxInsertTable(3, 8, 10)));
            Time("type", () => document.ApplyParagraphEdit(at + 1, new DocxParagraphReplaceText(40, 0, "a")));
            Time("type again", () => document.ApplyParagraphEdit(at + 1, new DocxParagraphReplaceText(41, 0, "b")));
            Time("new row", () => document.ApplyParagraphEdit(at + 1, new DocxTableEdit(81, 81, DocxTableCommand.InsertRowBelow)));
            foreach (DocxTableCommand command in new[] { DocxTableCommand.InsertRowsAbove, DocxTableCommand.InsertColumnsAfter, DocxTableCommand.DeleteColumns, DocxTableCommand.DeleteRows })
                Time(command.ToString(), () => document.ApplyParagraphEdit(at + 1, new DocxTableEdit(10, 10, command)));
            Time("merge 3 cells", () => document.ApplyParagraphEdit(at + 1, new DocxTableEdit(10, 12, DocxTableCommand.MergeCells)));
            Time("split 2x3", () => document.ApplyParagraphEdit(at + 1, new DocxSplitCell(10, 10, 2, 3)));
            Time("undo merge and split", () => { document.Undo(); document.Undo(); });
            Time("bold in cells", () => document.ApplyParagraphEdit(at + 1, new DocxParagraphFormatRange(0, at + 1, 60, new DocxRunFormat(Bold: true))));
            Time("delete table", () => document.ApplyParagraphEdit(at + 1, new DocxTableEdit(0, 0, DocxTableCommand.DeleteTable)));
            Time("undo delete", () => document.Undo());
            Time("undo row + bold", () => { document.Undo(); document.Undo(); });
            Time("undo 4 row and column edits", () => { for (int i = 0; i < 4; i++) document.Undo(); });
            TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, $"{Paragraphs} paragraphs, {mode}: no table edit scans the body ({string.Join(", ", times)})");
            CheckIndex(document, $"{mode}, after the edits");
        }
    }
}
