using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A selection whose two places are in different cells of one table: the cells between them, whole. What each command does with them is what LibreOffice did when run
/// (NOTES.md, "Selecting table cells"); test-data/cell-selection/libreoffice-cells.txt holds the cells it took for every two cells of fourteen tables.
/// </summary>
public static class DocxCellSelectionTest
{
    private const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>";
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };
    private static readonly string?[] Modes = [null, "12", "14", "15"];
    private static string? Mode(string? mode) => mode is null ? null : $"<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{mode}\"/></w:compat>";

    private const string Centre = "<w:pPr><w:jc w:val=\"center\"/></w:pPr>", Right = "<w:pPr><w:jc w:val=\"right\"/></w:pPr>", Bold = "<w:rPr><w:b/></w:rPr>", Restart = "<w:vMerge w:val=\"restart\"/>", Away = "<w:vMerge/>";
    private static string P(string text, string properties = "", string look = "") => $"<w:p>{properties}{(text.Length > 0 ? $"<w:r>{look}<w:t>{text}</w:t></w:r>" : "")}</w:p>";
    private static string Cell(string content, string more = "") => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/>{more}</w:tcPr>{content}</w:tc>";
    private static string Row(params string[] cells) => $"<w:tr>{string.Concat(cells)}</w:tr>";
    private static string Table(params string[] rows) => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>{string.Concat(rows)}</w:tbl>";

    /// <summary>a (two paragraphs, the first right-aligned and bold), b, c / d, e, f / g, h, i.</summary>
    private static readonly string Plain = Table(Row(Cell(P("a", Right, Bold) + P("a2")), Cell(P("b")), Cell(P("c"))), Row(Cell(P("d")), Cell(P("e")), Cell(P("f"))), Row(Cell(P("g")), Cell(P("h")), Cell(P("i"))));

    public static void Run()
    {
        TestReport.Step("Docx: cells selected in a table");
        RunWhichCells();
        RunDrawnGrid();
        foreach (string? mode in Modes) RunCommands(mode);
        foreach (string? mode in Modes) RunCellsTold(mode);
        RunContents();
        RunHalfMarks();
        RunMuchText();
        RunMergedAndNested();
        RunCopied();
        DocxPastedCellsTest.Run(Modes, (body, mode) => Open(body, mode));
        RunJournal();
        RunBesideSymbol();
        RunTextChanges();
        foreach (int seed in new[] { 1, 2, 3 }) RunRandom(seed);
        RunRowsRead();
        RunFound();
        foreach (int seed in new[] { 1, 2 }) RunFoundRandom(seed);
        RunFoundInMany();
        RunSaved();
        RunCopiedForWord();
        RunCopiedParagraphsForWord();
        RunCellsToldTrue();
        RunScopeStaysOnItsCell();
    }

    /// <summary>An edit, its undo and its redo tell how many cells came and went (<see cref="DocxBlocksChange.Cells"/>): the page's find in selected cells knows by it which cell is which, whatever their texts.</summary>
    private static void RunCellsTold(string? mode)
    {
        string one = Row(Cell(P("1")), Cell(P("1")), Cell(P("1"))), table = Table(one, one, one);
        using DocxWindowedDocument document = Open(table + P("end"), mode, "cell-selection-told.docx");
        int Cells() => document.BlockXml(0).Contains("tbl>") ? document.ParagraphText(0).Split('\x07').Length : 0;
        int steps = 0;
        void Tells(string what, IReadOnlyList<DocxBlocksChange> told, int before, int added, int removed, bool isTold)
        {
            TestReport.Check((isTold ? told.Sum(change => change.Cells?.Added) == added && told.Sum(change => change.Cells?.Removed) == removed : told.Any(change => change.Cells is null)) && Cells() - before == added - removed,
                             $"{what} tells its cells: {before} -> {Cells()}, told {string.Join(" ", told)}");
        }
        // (`isTold` false: cells came or went and a text beside them changed: not known)
        void Made(string what, DocxParagraphEdit edit, int more, bool isTold = true)
        {
            int before = Cells();
            Tells(what, document.ApplyParagraphEdit(0, edit).Told, before, Math.Max(0, more), Math.Max(0, -more), isTold);
            document.Undo(out DocxUndoneChange? undone);
            Tells($"{what}, undone", undone!.Blocks, before + more, Math.Max(0, -more), Math.Max(0, more), isTold);
            document.Redo(out DocxUndoneChange? redone);
            Tells($"{what}, made again", redone!.Blocks, before, Math.Max(0, more), Math.Max(0, -more), isTold);
            steps++;
        }
        Made("a letter", new DocxParagraphReplaceText(2, 1, "2"), 0);
        Made("a longer text", new DocxParagraphReplaceText(2, 1, "111"), 0);
        document.Undo(); document.Undo(); steps = 0;
        Made("a column before", new DocxTableEdit(2, 2, DocxTableCommand.InsertColumnsBefore), 3);
        Made("a column after", new DocxTableEdit(0, 0, DocxTableCommand.InsertColumnsAfter), 3);
        Made("a column gone", new DocxTableEdit(0, 0, DocxTableCommand.DeleteColumns), -3);
        Made("a row above", new DocxTableEdit(0, 0, DocxTableCommand.InsertRowsAbove), 4);
        Made("a row below", new DocxTableEdit(0, 0, DocxTableCommand.InsertRowsBelow), 4);
        Made("a row gone", new DocxTableEdit(0, 0, DocxTableCommand.DeleteRows), -4);
        Made("cells side by side merged", new DocxTableEdit(0, 1, DocxTableCommand.MergeCells), -1, isTold: false);
        Made("cells below one another merged", new DocxTableEdit(document.ParagraphText(0).Length, document.ParagraphText(0).Length, DocxTableCommand.InsertRowsBelow), 4);
        int last = document.ParagraphText(0).Length;
        Made("cells below one another merged", new DocxTableEdit(last - 4, last, DocxTableCommand.MergeCells), -1, isTold: false);
        var pasted = new DocxPastedRow([new DocxPastedCell([new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun("1")]))])]);
        Made("a cell pasted over the last", new DocxPasteTable(document.ParagraphText(0).Length, 0, document.ParagraphText(0).Length, new DocxPastedTable([pasted])), 0);
        Made("cells pasted over the last and into a new row", new DocxPasteTable(document.ParagraphText(0).Length, 0, document.ParagraphText(0).Length, new DocxPastedTable([pasted, pasted])), 0 + LastRow(), isTold: false);
        int LastRow() { document.ApplyParagraphEdit(0, new DocxTableEdit(document.ParagraphText(0).Length, document.ParagraphText(0).Length, DocxTableCommand.InsertRowsBelow)); int more = Cells(); document.Undo(); return more - Cells(); }
        Made("a cell split", new DocxSplitCell(0, 0, 1, 3), 2);
        for (int i = 0; i < steps; i++) document.Undo();
        TestReport.Check(document.ParagraphText(0) == string.Join("\x07", Enumerable.Repeat("1", 9)), "all undone: " + document.ParagraphText(0).Replace('\x07', '|'));
    }

    /// <summary>
    /// What an edit, an undo or a redo tells of cells is true (<see cref="DocxCellsMoved"/>): random ones on tables with every cell a letter of its own. None told: each letter is in the cell it was in. Cells only came, or only
    /// went: the letters keep their order, and there are more cells, or fewer. Both, or not known: nothing is promised (the page's find then ends: it never replaces in a cell that was not selected).
    /// </summary>
    private static void RunCellsToldTrue()
    {
        int edits = 0, promised = 0;
        var wrong = new List<string>();
        for (int seed = 1; seed <= 1500; seed++)
        {
            var random = new Random(seed);
            int letter = 0, rows = 3 + seed % 2, columns = 3 + seed / 2 % 2;
            bool isMerged = seed % 3 == 1, isNested = seed % 3 == 2;
            string Letter() => ((char)(0x4E00 + letter++)).ToString();
            string One(int row, int column)
            {
                string merge = !isMerged || column != 1 || row > 1 ? "" : row == 0 ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>";
                string nested = isNested && row == column ? Table(Row(Cell(P(Letter())), Cell(P(Letter())))) + P(Letter()) : "";
                return $"<w:tc><w:tcPr><w:tcW w:w=\"900\" w:type=\"dxa\"/>{merge}</w:tcPr>{P(merge == "<w:vMerge/>" ? "" : Letter())}{nested}</w:tc>";
            }
            string grid = string.Concat(Enumerable.Repeat("<w:gridCol w:w=\"900\"/>", columns));
            using DocxWindowedDocument document = Open(P("top") + $"<w:tbl><w:tblPr/><w:tblGrid>{grid}</w:tblGrid>{string.Concat(Enumerable.Range(0, rows).Select(row => $"<w:tr>{string.Concat(Enumerable.Range(0, columns).Select(column => One(row, column)))}</w:tr>"))}</w:tbl>" + P("end"));
            for (int step = 0; step < 8 && document.BlockXml(1).Contains("tbl>"); step++)
            {
                string[] before = document.ParagraphText(1).Split('\x07');
                int length = document.ParagraphText(1).Length, at = random.Next(length + 1), to = Math.Min(length, at + random.Next(6)), kind = random.Next(17), high = 1 + random.Next(3), wide = 1 + random.Next(3);
                var cell = new DocxPastedCell([new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun("f")]))]);
                var pasted = new DocxPastedTable([.. Enumerable.Range(0, high).Select(_ => new DocxPastedRow([.. Enumerable.Repeat(cell, wide)]))]);
                DocxParagraphEdit? edit = kind switch
                {
                    < 7 => new DocxTableEdit(at, to, (DocxTableCommand)(kind + 2)), < 9 => new DocxSplitCell(at, to, high, wide), 9 => new DocxParagraphReplaceText(at, 0, "f"), 10 => new DocxInsertTable(at, high, wide),
                    11 => new DocxPasteTable(at, 1, at, pasted), 12 => new DocxPasteBlocks(at, 1, to, [new DocxPastedBlock(null, pasted)]), 13 => new DocxParagraphReplaceRange(at, 1, to, [""]), _ => null,
                };
                IReadOnlyList<DocxBlocksChange> told;
                DocxUndoneChange? step2 = null;
                try
                {
                    if (edit is null && (kind < 16 ? document.Undo(out step2) : document.Redo(out step2)) is null) continue;
                    told = edit is null ? step2!.Blocks : document.ApplyParagraphEdit(1, edit).Told;
                }
                catch (Exception exception) when (exception is DocxEditRefusedException or DocxPlaceOutsideParagraphException) { continue; }
                edits++;
                if (!document.BlockXml(1).Contains("tbl>") || told.Any(change => change.Cells is null)) continue;
                (int added, int removed) = (told.Sum(change => change.Cells!.Value.Added), told.Sum(change => change.Cells!.Value.Removed));
                if (added > 0 && removed > 0) continue;
                promised++;
                string[] after = document.ParagraphText(1).Split('\x07');
                // (a text goes on behind a table in its cell: a stretch more for each)
                string? fault = Math.Sign(after.Length - before.Length) != Math.Sign(added - removed) ? $"{before.Length} -> {after.Length} cells" : null;
                for (int was = 0, last = -1; was < before.Length; was++)
                    foreach (char one in before[was].Where(one => one >= 0x4E00))
                        if (Array.FindIndex(after, text => text.Contains(one)) is >= 0 and int now)
                        {
                            if (added + removed == 0 ? now != was : now < last) fault ??= $"the letter of cell {was} is in {now}";
                            last = now;
                        }
                if (fault is not null) wrong.Add($"seed {seed}: {(edit is null ? kind < 16 ? "undo" : "redo" : edit is DocxTableEdit command ? $"{command.Command} {at}-{to}" : $"{edit.GetType().Name} {at}-{to} {high}x{wide}")}, told +{added} -{removed}: {fault}");
            }
        }
        TestReport.Check(wrong.Count == 0 && promised > edits / 2, $"what {edits} random edits, undos and redos tell of cells is true, {promised} of them say which cells came or went{string.Concat(wrong.Take(8).Select(one => "\n      " + one))}{(wrong.Count > 8 ? $"\n      and {wrong.Count - 8} more" : "")}");
    }

    /// <summary>
    /// A scope of one cell stays on it or ends, never goes to another, where cells read alike: random edits on two documents of the same shape, one with a letter of its own in every cell, which says where each cell went, and one
    /// of f and g alone, where the page's rule (vsCodeFindPlaces.ts, movedCells, the same here) goes by what is told.
    /// </summary>
    private static void RunScopeStaysOnItsCell()
    {
        int edits = 0, kept = 0, ended = 0;
        var wrong = new List<string>();
        var faults = new SortedDictionary<string, int>();
        for (int seed = 1; seed <= 3000; seed++)
        {
            var random = new Random(seed);
            int letter = 0, rows = 2 + seed % 2, columns = 2 + seed / 2 % 2;
            bool isMerged = seed % 3 == 1, isNested = seed % 3 == 2;
            string own = "", alike = "";
            void Both(string xml) { own += xml; alike += xml; }
            void Text()
            {
                bool isEmpty = random.Next(6) == 0;
                own += P(isEmpty ? "" : ((char)(0x4E00 + letter++)).ToString());
                alike += P(isEmpty ? "" : random.Next(3) > 0 ? "f" : "g");
            }
            void One(int row, int column)
            {
                string merge = !isMerged || column != 1 || row > 1 ? "" : row == 0 ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>";
                Both($"<w:tc><w:tcPr><w:tcW w:w=\"900\" w:type=\"dxa\"/>{merge}</w:tcPr>");
                if (merge == "<w:vMerge/>") Both(P("")); else Text();
                if (isNested && row == column) { Both("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"300\"/><w:gridCol w:w=\"300\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>"); Text(); Both("</w:tc><w:tc><w:tcPr/>"); Text(); Both("</w:tc></w:tr></w:tbl>"); Text(); }
                Both("</w:tc>");
            }
            Both(P("top") + $"<w:tbl><w:tblPr/><w:tblGrid>{string.Concat(Enumerable.Repeat("<w:gridCol w:w=\"900\"/>", columns))}</w:tblGrid>");
            for (int row = 0; row < rows; row++) { Both("<w:tr>"); for (int column = 0; column < columns; column++) One(row, column); Both("</w:tr>"); }
            Both("</w:tbl>" + P("end"));
            using DocxWindowedDocument marked = Open(own, name: "cell-selection-own.docx"), document = Open(alike);
            for (int step = 0; step < 8 && document.BlockXml(1).Contains("tbl>"); step++)
            {
                string[] owns = marked.ParagraphText(1).Split('\x07'), before = document.ParagraphText(1).Split('\x07');
                int length = document.ParagraphText(1).Length, at = random.Next(length + 1), to = Math.Min(length, at + random.Next(8)), kind = random.Next(19), high = 1 + random.Next(3), wide = 1 + random.Next(3);
                var pasted = new DocxPastedTable([.. Enumerable.Range(0, high).Select(_ => new DocxPastedRow([.. Enumerable.Range(0, wide).Select(_ => new DocxPastedCell([new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun(random.Next(3) > 0 ? "f" : "g")]))]))]))]);
                DocxParagraphEdit? edit = kind switch
                {
                    < 8 => new DocxTableEdit(at, to, (DocxTableCommand)(kind + 1 + (kind + 1 >= 2 ? 1 : 0))), 8 => new DocxTableEdit(at, to, DocxTableCommand.InsertRowBelow), 9 => new DocxSplitCell(at, to, high, wide),
                    10 => new DocxInsertTable(at, high, wide), 11 => new DocxPasteTable(at, 1, at, pasted), 12 => new DocxPasteTable(at, 1, to, pasted), 13 => new DocxPasteBlocks(at, 1, to, [new DocxPastedBlock(null, pasted)]),
                    14 => new DocxParagraphReplaceRange(at, 1, to, ["f"]), 15 => new DocxParagraphReplaceRange(at, 1, to, [""]), _ => null,
                };
                IReadOnlyList<DocxBlocksChange>? Made(DocxWindowedDocument one)
                {
                    try
                    {
                        if (edit is not null) return one.ApplyParagraphEdit(1, edit).Told;
                        return (kind < 18 ? one.Undo(out DocxUndoneChange? undone) : one.Redo(out undone)) is null ? null : undone!.Blocks;
                    }
                    catch (Exception exception) when (exception is DocxEditRefusedException or DocxPlaceOutsideParagraphException) { return null; }
                }
                IReadOnlyList<DocxBlocksChange>? told = Made(document), toldOfOwn = Made(marked);
                if (told is null || toldOfOwn is null) { if (told is not null || toldOfOwn is not null) break; continue; }
                if (!document.BlockXml(1).Contains("tbl>")) break;
                edits++;
                string what = edit is null ? kind < 18 ? "undo" : "redo" : edit is DocxTableEdit command ? $"{command.Command}" : edit.GetType().Name;
                bool isKnown = told.All(change => change.Cells is not null);
                (int added, int removed) = isKnown ? (told.Sum(change => change.Cells!.Value.Added), told.Sum(change => change.Cells!.Value.Removed)) : (1, 1);
                string[] ownsNow = marked.ParagraphText(1).Split('\x07'), after = document.ParagraphText(1).Split('\x07');
                if (ownsNow.Length != after.Length) break;      // (text replaced by the same text in one of them: no step to undo there)
                for (int cell = 0; cell < before.Length; cell++)
                {
                    if (MovedCell(cell, before, after, added, removed) is not { } now) { ended++; continue; }
                    kept++;
                    char[] letters = [.. owns[cell].Where(one => one >= 0x4E00)];
                    if (letters.Length == 0 || added + removed == 0 && letters.All(one => !ownsNow.Any(text => text.Contains(one)))) continue;
                    if (letters.Any(one => now < ownsNow.Length && ownsNow[now].Contains(one))) continue;
                    faults[what] = faults.TryGetValue(what, out int count) ? count + 1 : 1;
                    if (faults[what] <= 2) wrong.Add($"seed {seed}: {what} {at}-{to} {high}x{wide}, told +{added} -{removed}: cell {cell} is taken for {now}: {string.Join("|", owns)} / {string.Join("|", before)} -> {string.Join("|", ownsNow)} / {string.Join("|", after)}".Replace('\r', '~'));
                    break;
                }
            }
        }
        TestReport.Check(wrong.Count == 0 && kept > edits, $"{edits} random edits, undos and redos where cells read alike: a scope stays on its cell ({kept}) or ends ({ended}){string.Concat(faults.Select(one => $"\n      {one.Key}: {one.Value}"))}{string.Concat(wrong.Select(one => "\n      " + one))}");
    }

    /// <summary>movedCells of the page (vsCodeFindPlaces.ts) for a scope of one cell.</summary>
    private static int? MovedCell(int cell, string[] old, string[] now, int added, int removed)
    {
        if (added > 0 && removed > 0) return null;
        if (old.SequenceEqual(now)) return cell;
        if (added == 0 && removed == 0) return now.Length == old.Length ? cell : null;
        if (now.Length == old.Length) return cell;
        if (now.Length < old.Length ? added > 0 : removed > 0) return null;
        (string[] few, string[] many) = now.Length > old.Length ? (old, now) : (now, old);
        int[]? Among(bool isLate)
        {
            int[] places = new int[few.Length];
            int step = isLate ? -1 : 1, at = isLate ? many.Length - 1 : 0;
            for (int i = isLate ? few.Length - 1 : 0; i >= 0 && i < few.Length; i += step, at += step)
            {
                while (at >= 0 && at < many.Length && many[at] != few[i]) at += step;
                if (at < 0 || at >= many.Length) return null;
                places[i] = at;
            }
            return places;
        }
        if (Among(false) is not { } early || Among(true) is not { } late) return null;
        int place = few == old ? cell : Array.IndexOf(early, cell);
        return place < 0 || early[place] != late[place] ? null : few == old ? early[place] : place;
    }

    /// <summary>Find and Replace All in the selected cells: LibreOffice's own, run (NOTES.md, "Find in selected cells"): table xa|xb|xc / xd|xe xe|xf / xg|xh|xi.</summary>
    private static void RunFound()
    {
        string body = P("xa") + Table(Row(Cell(P("xa")), Cell(P("xb")), Cell(P("xc"))), Row(Cell(P("xd")), Cell(P("xe xe")), Cell(P("xf"))), Row(Cell(P("xg")), Cell(P("xh")), Cell(P("xi")))) + P("xz");
        var x = new DocxPlainFind("x", false, false);
        foreach ((string from, string to, DocxTextFind find, string expected) in new (string, string, DocxTextFind, string)[]
        {
            ("xa", "xe", x, "Qa|Qb|xc/Qd|Qe Qe|xf/xg|xh|xi"), ("xb", "xd", x, "Qa|Qb|xc/Qd|Qe Qe|xf/xg|xh|xi"), ("xb", "xf", x, "xa|Qb|Qc/xd|Qe Qe|Qf/xg|xh|xi"), ("xa", "xi", x, "Qa|Qb|Qc/Qd|Qe Qe|Qf/Qg|Qh|Qi"), ("xb", "xe", x, "xa|Qb|xc/xd|Qe Qe|xf/xg|xh|xi"),
            ("xa", "xe", new DocxExpressionFind("^x", false, false), "Qa|Qb|xc/Qd|Qe xe|xf/xg|xh|xi"), ("xb", "xf", new DocxExpressionFind("^x", false, false), "xa|Qb|Qc/xd|Qe xe|Qf/xg|xh|xi"),
        })
        {
            using DocxWindowedDocument document = Open(body);
            int first = At(document, from, 1), last = At(document, to, 1) + 2;
            var cells = new DocxFindCells(first, last, false);
            int[] places = document.CellPlaces(1, cells);
            string was = Short(document, 1);
            int found = document.FindPlain(find, 1, places[0], 1, places[places.Length - 1], int.MaxValue, 10_000, cells: cells).Places.Length / 2;
            int replaced = document.ApplyParagraphEdit(1, new DocxParagraphReplacePlain(places[0], 1, places[places.Length - 1], find, new DocxReplaceText("Q", false, false)) { Cells = cells }).Replaced;
            string now = Regex.Replace(Short(document, 1), @"\{[^}]*\}", "");
            document.Undo();
            TestReport.Check(now == expected && found == replaced && expected.Count(c => c == 'Q') == replaced && Short(document, 1) == was, $"{find.Key.Replace('\n', ' ')} in the cells from {from} to {to}: {now}, {found} found, {replaced} replaced");
        }
    }

    /// <summary>In a table of 5,000 rows of 3: the matches outside the cells take no room from those in them, and are not looked for. Times are told, not checked.</summary>
    private static void RunFoundInMany()
    {
        const int Rows = 5000;
        using DocxWindowedDocument document = Open(P("first") + Table([.. Enumerable.Range(0, Rows).Select(row => Row(Cell(P($"n{row} abc")), Cell(P("w w w w")), Cell(P("w w w w"))))]));
        int length = document.ParagraphText(1).Length;
        (double Ms, T Value) Timed<T>(Func<T> work)
        {
            work();
            long began = System.Diagnostics.Stopwatch.GetTimestamp();
            T value = work();
            return ((System.Diagnostics.Stopwatch.GetTimestamp() - began) * 1000.0 / System.Diagnostics.Stopwatch.Frequency, value);
        }
        foreach (string state in new[] { "read from the file", "after a change of the document" })
        {
            if (state[0] == 'a') document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "x"));
            string text = document.ParagraphText(1);
            foreach ((string what, int first, int last, int cells) in new[] { ("one column", 0, Rows - 1, Rows), ("3 cells at the top", 0, 2, 3), ("3 cells at the end", Rows - 3, Rows - 1, 3) })
            {
                var selected = new DocxFindCells(text.IndexOf($"n{first} ", StringComparison.Ordinal), text.IndexOf($"n{last} ", StringComparison.Ordinal) + 1, false);
                (double placesMs, int[] places) = Timed(() => document.CellPlaces(1, selected));
                int searched = Enumerable.Range(0, places.Length / 2).Sum(i => places[2 * i + 1] - places[2 * i]);
                foreach (DocxTextFind[] pair in new DocxTextFind[][] { [new DocxPlainFind("abc", false, false), new DocxPlainFind("w", false, false)], [new DocxExpressionFind("ab.", false, false), new DocxExpressionFind("w", false, false)] })
                {
                    // `limit` is far below the matches outside the cells
                    (double ms, DocxPlainMatches found) = Timed(() => document.FindPlain(pair[0], 1, places[0], 1, places[places.Length - 1], cells, 10_000, cells: selected));
                    DocxPlainMatches none = document.FindPlain(pair[1], 1, places[0], 1, places[places.Length - 1], 1, 10_000, cells: selected), more = document.FindPlain(new DocxExpressionFind("abc|w", false, false), 1, places[0], 1, places[places.Length - 1], cells, 10_000, cells: selected);
                    double whole = Timed(() => document.FindPlain(pair[0], 1, 0, 1, int.MaxValue, int.MaxValue, 10_000)).Ms;
                    TestReport.Check(found.Places.Length == 2 * cells && more.Places.SequenceEqual(found.Places) && none.Places.Length == 0 && searched < 12 * cells,
                        $"15,000 cells, {what}, {pair[0].Key.Replace('\n', ' ')}, {state}: {found.Places.Length / 2} found, none of the {2 * 4 * Rows} outside, {searched} of {length} characters searched; places {placesMs:0.0} ms, found {ms:0.0} ms, the whole table {whole:0.0} ms");
                }
            }
        }
    }

    /// <summary>In random tables, merged cells and tables in cells among them: what is found in the selected cells is what each of them has by itself, whatever is looked for and wherever a step begins.</summary>
    private static void RunFoundRandom(int seed)
    {
        var random = new Random(seed);
        string Text() => new([.. Enumerable.Range(0, random.Next(5)).Select(_ => "ab \u00AD"[random.Next(4)])]);
        string Content(bool nests) => string.Concat(Enumerable.Range(0, 1 + random.Next(3)).Select(_ => P(Text()))) + (nests && random.Next(6) == 0 ? Table(Row(Cell(P(Text())), Cell(P(Text())))) + P(Text()) : "");
        int wrong = 0, asked = 0, found = 0, left = 0, outside = 0;
        for (int round = 0; round < 60; round++)
        {
            int rows = 2 + random.Next(3);
            bool[] merged = [random.Next(3) == 0, random.Next(3) == 0, random.Next(3) == 0];
            string body = P("ab") + Table([.. Enumerable.Range(0, rows).Select(row => Row([.. Enumerable.Range(0, 3).Select(column => Cell(Content(nests: true), !merged[column] || row > 1 ? "" : row == 0 ? Restart : Away))]))]) + P("ab");
            using DocxWindowedDocument document = Open(body);
            if (round % 2 == 0) document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "x"));      // (from now on rows alone are read)
            string text = document.ParagraphText(1);
            for (int pick = 0; pick < 8; pick++)
            {
                int from = random.Next(text.Length), to = from + 1 + random.Next(text.Length - from);
                bool isCell = random.Next(4) == 0;
                var cells = new DocxFindCells(from, to, isCell);
                DocxTableText table = DocxTableText.Read(document.BlockXmlForTest(1));
                _ = table.Text;
                DocxTableEditor.SelectedCells? selected;
                try { selected = DocxTableEditor.CellsOf(table, from, to) ?? (isCell ? DocxTableEditor.CellAt(table, from) : null); } catch (DocxEditRefusedException) { continue; }
                if (selected is null) continue;
                asked++;
                int[] places = document.CellPlaces(1, cells);
                bool IsIn(int at, int end) => table.Paragraphs.Any(own => own.TextStart <= at && at <= own.TextEnd && selected.Hold(own.Start)) && table.Paragraphs.Any(own => own.TextStart <= end && end <= own.TextEnd && selected.Hold(own.Start));
                foreach (DocxTextFind find in new DocxTextFind[] { new DocxPlainFind("ab", false, false), new DocxExpressionFind("^a?", false, false), new DocxExpressionFind("b*$", false, false), new DocxExpressionFind("a\\n", false, false), new DocxExpressionFind("(?<=\\n)[ab]", false, false) })
                {
                    static string Places(DocxPlainMatches all, Func<int, int, bool> isTaken) => string.Join(" ", Enumerable.Range(0, all.Places.Length / 2).Select(i => (Start: all.Places[2 * i + 1], End: all.Ends is { Length: > 0 } ends ? ends[2 * i + 1] : all.Places[2 * i + 1] + (all.Lengths is { Length: > 0 } lengths ? lengths[i] : 2)))
                        .Where(one => isTaken(one.Start, one.End)).Select(one => $"{one.Start}-{one.End}"));
                    DocxPlainMatches all = document.FindPlain(find, 1, 0, 1, int.MaxValue, int.MaxValue, 10_000);
                    // the first one alone too, as find next asks
                    string wanted = Places(all, IsIn), got = Places(document.FindPlain(find, 1, places[0], 1, places[places.Length - 1], int.MaxValue, 10_000, cells: cells), (_, _) => true);
                    string one = Places(document.FindPlain(find, 1, places[0], 1, places[places.Length - 1], 1, 10_000, seesLines: true, start: new DocxFindStart(1, 0, false), cells: cells), (_, _) => true);
                    if (wanted.Length > 0) found++;
                    if (wanted.Split(' ').Length < all.Places.Length / 2) outside++;
                    if (wanted != got || !(got + " ").StartsWith(one.Split(' ')[0], StringComparison.Ordinal) || (one.Length == 0) != (got.Length == 0)) { if (wrong++ < 3) Console.WriteLine($"      {find.Key} in {from}-{to}: '{got}', first '{one}', each cell by itself '{wanted}'"); continue; }
                    // replaced: the text outside the cells is the same
                    string before = document.BlockXmlForTest(1);
                    int replaced = document.ApplyParagraphEdit(1, new DocxParagraphReplacePlain(places[0], 1, places[places.Length - 1], find, new DocxReplaceText("Q", false, false)) { Cells = cells }).Replaced;
                    int expected = wanted.Length == 0 ? 0 : wanted.Split(' ').Length, made = document.ParagraphText(1).Count(c => c == 'Q');
                    if (replaced != expected || made != expected) { if (left++ < 3) Console.WriteLine($"      {find.Key} in {from}-{to} replaced: {replaced}, {made} in the text, of {expected}"); }
                    if (replaced > 0) document.Undo();
                    if (document.BlockXmlForTest(1) != before) left++;
                }
            }
        }
        TestReport.Check(wrong == 0 && left == 0 && found > 100 && outside > 100, $"seed {seed}: found and replaced in {asked} random selections of cells as in each cell by itself: {wrong} wrong, {left} replaced otherwise ({found} with a match, {outside} with one outside)");
    }

    /// <summary>A copied table with a style the document lacks, widths, a header row and a cell of its own look.</summary>
    private static DocxPastedTable Look => new([new DocxPastedRow([Pasted("h1") with { Properties = "<w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"00FF00\"/></w:tcPr>" }, Pasted("h2")]) { Properties = "<w:trPr><w:tblHeader/></w:trPr>" },
        new DocxPastedRow([Pasted("p"), Pasted("q")])])
    {
        Properties = "<w:tblPr><w:tblStyle w:val=\"Brought\"/><w:tblW w:w=\"0\" w:type=\"auto\"/><w:jc w:val=\"center\"/><w:tblLook w:val=\"04A0\"/></w:tblPr>", Widths = [1000, 3000],
        Styles = ["<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"Brought\"><w:name w:val=\"Brought\"/><w:tblPr><w:tblBorders><w:top w:val=\"double\" w:sz=\"6\" w:space=\"0\" w:color=\"FF0000\"/></w:tblBorders></w:tblPr></w:style>"],
    };
    private static DocxPastedCell Pasted(string text) => new([new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun(text, null)]))]);

    /// <summary>A file with edits of every kind over cells, for Word (scripts/word-cell-selection-check.ps1, docx-package-save.yml).</summary>
    private static void RunSaved()
    {
        string path = DocxFormatEditTest.WritePackage("cell-selection-saved.docx", Styles, Plain + P("between") + Table(Row(Cell(P("a"), Restart), Cell(P("b")), Cell(P("c"))), Row(Cell(P("hid"), Away), Cell(P("e")), Cell(P("f")))) + P("after"));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
        {
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(At(document, "b"), At(document, "e") + 1 - At(document, "b"), "typed"));
            document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(At(document, "c"), 0, At(document, "i"), new DocxRunFormat(Bold: true)));
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(At(document, "g"), 0, At(document, "h"), ["one", "two"]));
            document.ApplyParagraphEdit(2, new DocxPasteTable(At(document, "f", 2), 2, At(document, "f", 2), DocxPastedCellsTest.Small));
            document.ApplyParagraphEdit(2, new DocxParagraphReplaceRange(0, 2, At(document, "b", 2), [""]));
            document.ApplyParagraphEdit(2, new DocxPasteTable(At(document, "33", 2), 2, At(document, "33", 2), DocxPastedCellsTest.Rich));
            // a table with a look of its own, in the middle of a paragraph and right at the end of the one before it
            document.ApplyParagraphEdit(3, new DocxPasteBlocks(2, 3, 2, [new DocxPastedBlock(null, Look)]));
            document.ApplyParagraphEdit(1, new DocxPasteBlocks(7, 1, 7, [new DocxPastedBlock(null, Look)]));
            document.SaveEdits();
        }
        using DocxWindowedDocument saved = DocxWindowedDocument.Open(path, InMemory);
        saved.ScanAhead(int.MaxValue);
        TestReport.Check(Short(saved) == ">*a,a2||*c/d|typed|*f/one,two|one,two|*i" && Short(saved, 4) == "||c/~||*1/||3,{in,{deep},|/*item},33", $"saved and read back: {Short(saved)} and {Short(saved, 4)}");
        string made = string.Join(" ", Enumerable.Range(1, saved.BlockCount - 2).Select(i => saved.BlockXmlForTest(i).Contains("<w:tbl>") ? "T" : saved.ParagraphText(i) is { Length: > 0 } text ? text : "-")), look = saved.BlockXmlForTest(6);
        TestReport.Check(made == "between T - T af T ter" && look == saved.BlockXmlForTest(2) && look.Contains("<w:tblStyle w:val=\"Brought\"/>") && look.Contains("<w:gridCol w:w=\"3000\"/>") && look.Contains("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"00FF00\"/>"),
            $"and the tables pasted into the text: {made}, {look}");
    }

    /// <summary>Two tables with a look, and the HTML a copy of each puts on the clipboard, for Word to paste (scripts/word-paste-ours-check.ps1 holds what Word makes of it against the table Word reads in the file).</summary>
    private static void RunCopiedForWord()
    {
        static string Box(string side, string look) => $"<w:{side} {look}/>";
        const string thin = "w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"";
        string all = string.Concat(new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(side => Box(side, thin)));
        string style = $"<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:tblPr><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style><w:style w:type=\"table\" w:styleId=\"TableGrid\"><w:name w:val=\"Table Grid\"/><w:basedOn w:val=\"TableNormal\"/><w:tblPr><w:tblBorders>{all}</w:tblBorders></w:tblPr></w:style>";
        string grid = "<w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>";
        static string Wide(int width, string content, string more = "") => $"<w:tc><w:tcPr><w:tcW w:w=\"{width}\" w:type=\"dxa\"/>{more}</w:tcPr>{content}</w:tc>";
        string Rows(string right) => $"<w:tr><w:trPr><w:trHeight w:val=\"800\" w:hRule=\"exact\"/><w:tblHeader/></w:trPr>{Wide(3000, P("head", Centre, Bold), "<w:gridSpan w:val=\"2\"/><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFCC00\"/><w:vAlign w:val=\"center\"/>")}{Wide(3000, P("top right", right))}</w:tr>"
            + $"<w:tr>{Wide(1000, P("tall"), Restart)}{Wide(2000, P("one") + P("two", "", "<w:rPr><w:i/><w:color w:val=\"0000FF\"/><w:sz w:val=\"32\"/></w:rPr>"), $"<w:tcBorders>{Box("left", "w:val=\"dotted\" w:sz=\"8\" w:space=\"0\" w:color=\"0000FF\"")}{Box("bottom", "w:val=\"double\" w:sz=\"12\" w:space=\"0\" w:color=\"FF0000\"")}</w:tcBorders><w:tcMar><w:left w:w=\"300\" w:type=\"dxa\"/></w:tcMar>")}{Wide(3000, P("z"))}</w:tr>"
            + $"<w:tr>{Wide(1000, P(""), Away)}{Wide(2000, P("low"))}{Wide(3000, P(""))}</w:tr>";
        string left = $"<w:tbl><w:tblPr><w:tblStyle w:val=\"TableGrid\"/><w:tblW w:w=\"0\" w:type=\"auto\"/><w:jc w:val=\"center\"/></w:tblPr>{grid}{Rows(Right)}</w:tbl>";
        string hebrew = $"<w:tbl><w:tblPr><w:tblStyle w:val=\"TableGrid\"/><w:bidiVisual/><w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblCellMar><w:left w:w=\"200\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>{grid}{Rows("<w:pPr><w:bidi/></w:pPr>")}</w:tbl>".Replace("<w:t>top right", "<w:rPr><w:rtl/></w:rPr><w:t>ראש הטבלה").Replace("<w:t>low", "<w:rPr><w:rtl/></w:rPr><w:t>שורה");
        string path = DocxFormatEditTest.WritePackage("cell-selection-copied.docx", Styles + style, left + P("between") + hebrew + P("after"));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        foreach ((string name, int block) in new[] { ("left", 0), ("hebrew", 2) })
        {
            string html = document.SelectionHtml(block, 0, block, document.ParagraphText(block).Length);
            TestReport.Check(html.Contains("<!--StartFragment--><table") && html.Contains("data-word-properties"), $"the copy of a table with a look ({name})");
            File.WriteAllText(Path.Combine(Path.GetDirectoryName(path)!, $"cell-selection-copied-{name}.html"), html);
        }
    }

    /// <summary>
    /// A copied paragraph says what its indents, line spacing and alignment are beside its style's, and the copy's style sheet all of the style, as Word reads them (scripts/word-copied-indents-probe.ps1, word-copied-sheet-probe.ps1, run). The copy is also written beside the file:
    /// scripts/word-paste-ours-check.ps1 pastes it in real Word and compares each paragraph with the file's.
    /// </summary>
    private static void RunCopiedParagraphsForWord()
    {
        const string look = "<w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Tahoma\"/><w:b/><w:color w:val=\"C00000\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"34\"/></w:rPr>";
        string styles = "<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>" + Styles + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:spacing w:before=\"240\" w:line=\"300\" w:lineRule=\"auto\"/><w:ind w:left=\"200\"/><w:jc w:val=\"center\"/><w:outlineLvl w:val=\"0\"/></w:pPr>" + look + "</w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Item\"><w:name w:val=\"Item\"/><w:basedOn w:val=\"Normal\"/>" + look + "</w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Chapter\"><w:name w:val=\"\u05E4\u05E8\u05E7 &quot;1&quot; &lt;a\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>";
        static string Level(int level, int left, int hanging) => $"<w:lvl w:ilvl=\"{level}\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%{level + 1}.\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"{left}\" w:hanging=\"{hanging}\"/></w:pPr></w:lvl>";
        string numbering = $"<w:abstractNum w:abstractNumId=\"0\">{Level(0, 720, 360)}{Level(1, 1440, 500)}</w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>";
        const string item = "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", deeper = "<w:numPr><w:ilvl w:val=\"1\"/><w:numId w:val=\"1\"/></w:numPr>";
        // the properties before and after w:bidi (CT_PPr's order), and what the copy says left to right; null: only compared in Word
        (string Before, string After, string Says)[] cases =
        [
            ("", "<w:ind w:left=\"720\" w:right=\"300\" w:firstLine=\"360\"/>", " style=\"margin-left:36pt;margin-right:15pt;text-indent:18pt;\""),
            ("", "<w:ind w:left=\"720\" w:hanging=\"360\"/>", " style=\"margin-left:36pt;text-indent:-18pt;\""),
            ("", "<w:ind w:left=\"-200\"/>", "margin-left:-10pt;"),
            ("", "<w:spacing w:line=\"360\" w:lineRule=\"auto\"/>", " style=\"line-height:150%;\""),
            ("", "<w:spacing w:after=\"160\" w:line=\"259\" w:lineRule=\"auto\"/>", "margin-bottom:8pt;line-height:107.92%;"),
            ("", "<w:spacing w:line=\"400\" w:lineRule=\"exact\"/>", "line-height:20pt;mso-line-height-rule:exactly;"),
            ("", "<w:spacing w:line=\"400\" w:lineRule=\"atLeast\"/>", "line-height:20pt;"),
            ("<w:keepNext/>", "", "<p class=\"MsoNormal\" dir=\"ltr\">"),
            ("<w:pStyle w:val=\"Heading1\"/>", "", "<h1 dir=\"ltr\">"),
            ("<w:pStyle w:val=\"Heading1\"/>", "<w:spacing w:before=\"240\" w:after=\"60\" w:line=\"240\" w:lineRule=\"auto\"/><w:ind w:left=\"0\"/><w:jc w:val=\"both\"/>", " style=\"text-align:justify;margin-bottom:3pt;margin-left:0pt;line-height:100%;\""),
            ("<w:pStyle w:val=\"Item\"/>", "", "<p class=\"fdv-style-3\" dir=\"ltr\">"),
            ("", "<w:spacing w:before=\"100\" w:beforeAutospacing=\"1\"/>", " style=\"mso-margin-top-alt:auto;\""),
            ("<w:pStyle w:val=\"Chapter\"/>", "", "<p class=\"fdv-style-4\" dir=\"ltr\">"),
            (item, "", "<ol><li class=\"MsoNormal\" dir=\"ltr\">"),
            (item, "<w:spacing w:line=\"360\" w:lineRule=\"auto\"/><w:ind w:left=\"1440\" w:hanging=\"500\"/>", "margin-left:36pt;mso-text-indent-alt:-25pt;line-height:150%;"),
            (item, "<w:ind w:left=\"0\" w:firstLine=\"0\"/>", "margin-left:-35.95pt;mso-text-indent-alt:0.05pt;"),
            (item, "<w:spacing w:before=\"80\" w:after=\"160\"/>", " style=\"margin-top:4pt;margin-bottom:8pt;\""),
            (deeper, "", " style=\"mso-text-indent-alt:-25pt;\""),
            ("<w:pStyle w:val=\"Item\"/>" + deeper, "<w:ind w:right=\"400\"/>", " style=\"margin-right:20pt;mso-text-indent-alt:-25pt;\""),
        ];
        foreach (bool rightToLeft in new[] { false, true })
        {
            string text = rightToLeft ? "\u05D0\u05D1" : "ab", name = "cell-selection-copied-" + (rightToLeft ? "lines-hebrew" : "lines-left");
            string path = DocxFormatEditTest.WritePackage(name + ".docx", styles, string.Concat(cases.Select(one => P(text, $"<w:pPr>{one.Before}{(rightToLeft ? "<w:bidi/>" : "")}{one.After}</w:pPr>", rightToLeft ? "<w:rPr><w:rtl/></w:rPr>" : ""))), numbering);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            document.ScanAhead(int.MaxValue);
            for (int i = 0; i < cases.Length; i++)
            {
                string html = WithItsMark(document, i), says = cases[i].Says;
                if (rightToLeft) says = Regex.Replace(says, "margin-(left|right)", side => side.Value == "margin-left" ? "margin-right" : "margin-left").Replace("\"ltr\"", "\"rtl\"");
                // (a rule's margins stay on its sides: right to left the paragraph says both, as Word's own copy)
                if (rightToLeft && says.StartsWith("<h1", StringComparison.Ordinal)) says = "<h1 dir=\"rtl\" style=\"margin-right:10pt;margin-left:0pt;\">";
                else if (rightToLeft && says.Contains("justify")) says = says.Replace("margin-right", "margin-left");
                TestReport.Check(html.Contains(says.Replace("fdv-style-3", "fdv-style-2").Replace("fdv-style-4", "fdv-style-2")), $"a copied paragraph says where it stands, for Word ({cases[i].Before}{cases[i].After}, {name}): {html}");
            }
            string all;
            File.WriteAllText(Path.Combine(Path.GetDirectoryName(path)!, name + ".html"), all = document.SelectionHtml(0, 0, cases.Length - 1, text.Length));
            const string letters = "font-family:\"Arial\";mso-bidi-font-family:\"Tahoma\";font-size:14pt;mso-bidi-font-size:17pt;font-weight:bold;mso-bidi-font-weight:normal;font-style:normal;text-decoration:none;color:#C00000;";
            TestReport.Check(all.Contains("p.MsoNormal, li.MsoNormal {margin-top:0pt;margin-bottom:0pt;margin-left:0pt;margin-right:0pt;line-height:100%;") && all.Split(["p.MsoNormal"], StringSplitOptions.None).Length == 2
                             && all.Contains("p.fdv-style-4, li.fdv-style-4 {mso-style-name:\"\u05E4\u05E8\u05E7 \\00221\\0022 \\003Ca\";") && all.Contains("h1 {margin-top:12pt;margin-bottom:0pt;margin-left:10pt;margin-right:0pt;line-height:125%;" + letters + "text-align:center;mso-outline-level:1;}")
                             && all.Contains("li.fdv-style-3 {mso-style-name:\"Item\";margin-top:0pt;margin-bottom:0pt;margin-left:0pt;margin-right:0pt;line-height:100%;" + letters + "}"), $"each style once in the copy's sheet, all of its look ({name}): {all}");
        }
        string runsPath = DocxFormatEditTest.WritePackage("cell-selection-copied-runs.docx", styles, string.Concat(new[] { "Item", "Heading1" }.Select(style => $"<w:p><w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr><w:r><w:rPr><w:b w:val=\"0\"/></w:rPr><w:t>ab</w:t></w:r><w:r><w:rPr><w:b/><w:sz w:val=\"20\"/><w:szCs w:val=\"40\"/><w:rtl/></w:rPr><w:t>\u05D0</w:t></w:r></w:p>")));
        using DocxWindowedDocument runs = DocxWindowedDocument.Open(runsPath, InMemory);
        runs.ScanAhead(int.MaxValue);
        string heading = WithItsMark(runs, 1);
        TestReport.Check(heading.Contains("--><h1 dir=\"ltr\"><span style=\"font-weight:normal;\">ab</span><span dir=\"rtl\" style=\"mso-ansi-font-weight:bold;font-size:20pt;mso-ansi-font-size:10pt;\">\u05D0</span></h1><!--"), $"a heading's letters: {heading}");
        string both = WithItsMark(runs, 0);
        TestReport.Check(both.Contains("<span style=\"font-weight:normal;\">ab</span>") && both.Contains("<span dir=\"rtl\" style=\"mso-ansi-font-weight:bold;font-size:20pt;mso-ansi-font-size:10pt;\">\u05D0</span>"), $"letters say what they take off, and right-to-left ones what they show (szCs, bCs): {both}");
        RunCopiedLettersForWord();
        RunCopiedPartOfParagraph();
        RunWordCopiedInBigTable();
    }

    /// <summary>A word copied in a cell reads its row once, for the text and the HTML, in a table of any length, before the document's first change as after it; two cells their rows.</summary>
    private static void RunWordCopiedInBigTable()
    {
        foreach (bool isSidecar in new[] { false, true })
        {
            var read = new List<string>();
            foreach (int rows in new[] { 20, 20_000 })
            {
                string body = P("before") + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid>" + string.Concat(Enumerable.Range(0, rows).Select(row => $"<w:tr><w:tc>{P($"word{row % 10} a")}</w:tc><w:tc>{P("beside it")}</w:tc></w:tr>")) + "</w:tbl>" + P("after");
                using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("cell-selection-big.docx", Styles, body), isSidecar ? new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar } : InMemory);
                document.ScanAhead(int.MaxValue);
                int row = rows / 2, start = row * ("word0 a".Length + "beside it".Length + 2);
                document.ParagraphText(1);      // (the caret came into the table)
                string Copied(int from, int to)
                {
                    (int before, int tables, long characters) = (document.TableRowsReadForTest, document.TablesReadForTest, DocxTableText.CharactersReadForTest);
                    var watch = System.Diagnostics.Stopwatch.StartNew();
                    (string text, string html) = document.SelectionCopy(1, from, 1, to);
                    double took = watch.Elapsed.TotalMilliseconds;
                    string work = $"{document.TableRowsReadForTest - before} rows, {document.TablesReadForTest - tables} tables, {DocxTableText.CharactersReadForTest - characters} characters";
                    Console.WriteLine($"   {rows} rows{(isSidecar ? ", sidecar" : "")}: {text.Replace('\n', '|')} copied in {took:0.00} ms, {work}");
                    TestReport.Check(text == document.SelectionText(1, from, 1, to) && html == document.SelectionHtml(1, from, 1, to), $"{rows} rows: the text and the HTML of a copy are those asked for apart");
                    return $"{text}: {work}";
                }
                string word = Copied(start, start + 5), cells = Copied(start, start + 12);
                document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "x"));
                read.Add(string.Join("; ", word, cells, Copied(start, start + 5)));
            }
            TestReport.Check(read[0] == read[1] && read[0].StartsWith("word0: 1 rows, 0 tables", StringComparison.Ordinal), $"a word and two cells copied read the same in 20 and in 20,000 rows: {read[0]} and {read[1]}");
        }
    }

    /// <summary>
    /// A part of one paragraph is copied as its letters alone, with all of the look they have there (scripts/word-pasted-line-probe.ps1, run: a p, of a word too, parts the line it is pasted into, a span goes into it), in a
    /// table's cell too; and pasted, only what the place does not give anyway is written (scripts/word-pasted-same-look-probe.ps1, run).
    /// </summary>
    private static void RunCopiedPartOfParagraph()
    {
        string styles = "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"David\"/><w:sz w:val=\"24\"/><w:szCs w:val=\"28\"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>" + Styles
            + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"Big\"><w:name w:val=\"Big\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:rPr><w:bCs/><w:color w:val=\"C00000\"/><w:sz w:val=\"40\"/><w:szCs w:val=\"44\"/></w:rPr></w:style>"
            + "<w:style w:type=\"character\" w:styleId=\"Strongly\"><w:name w:val=\"Strongly\"/><w:rPr><w:i/><w:iCs/><w:color w:val=\"0000FF\"/></w:rPr></w:style>"
            + "<w:style w:type=\"table\" w:styleId=\"Lit\"><w:name w:val=\"Lit\"/><w:rPr><w:sz w:val=\"36\"/></w:rPr></w:style><w:style w:type=\"table\" w:styleId=\"Headed\"><w:name w:val=\"Headed\"/><w:tblStylePr w:type=\"firstRow\"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>";
        static string Of(string style) => $"<w:tbl><w:tblPr><w:tblStyle w:val=\"{style}\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc>{P("cell text")}{P("second")}</w:tc></w:tr></w:tbl>";
        using DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("cell-selection-part.docx", styles,
            P("plain words here") + "<w:p><w:pPr><w:pStyle w:val=\"Big\"/></w:pPr><w:r><w:t xml:space=\"preserve\">one </w:t></w:r><w:r><w:rPr><w:rStyle w:val=\"Strongly\"/><w:b/></w:rPr><w:t>two</w:t></w:r><w:r><w:rPr><w:rtl/></w:rPr><w:t>\u05D0\u05D1</w:t></w:r></w:p>"
            + "<w:p><w:r><w:t xml:space=\"preserve\">see </w:t></w:r><w:hyperlink w:anchor=\"there\"><w:r><w:t>the </w:t></w:r><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>place</w:t></w:r></w:hyperlink><w:r><w:t>.</w:t></w:r></w:p>"
            + Of("Lit") + P("") + Of("Headed") + P("end")
            + "<w:p><w:pPr><w:pStyle w:val=\"Big\"/></w:pPr><w:r><w:t xml:space=\"preserve\">red </w:t></w:r><w:r><w:rPr><w:color w:val=\"auto\"/></w:rPr><w:t>auto</w:t></w:r></w:p>"), InMemory);
        document.ScanAhead(int.MaxValue);
        const string normal = "font-family:\"Arial\";mso-bidi-font-family:\"David\";font-size:12pt;mso-bidi-font-size:14pt;font-weight:normal;font-style:normal;text-decoration:none;color:windowtext;",
            big = "font-family:\"Arial\";mso-bidi-font-family:\"David\";font-size:20pt;mso-bidi-font-size:22pt;font-weight:normal;mso-bidi-font-weight:bold;font-style:normal;text-decoration:none;color:#C00000;";
        void Copied(int block, int from, int to, string text, string says)
        {
            string html = System.Net.WebUtility.HtmlDecode(document.SelectionHtml(block, from, block, to)), all = $"<!--StartFragment-->{says}<!--EndFragment-->";
            TestReport.Check(document.SelectionText(block, from, block, to) == text && html.Contains(all), $"a part of one paragraph is copied as its letters ({block}, {from}-{to}): {all} in {html}");
        }
        void All()
        {
            Copied(0, 6, 11, "words", $"<span style=\"{normal}\">words</span>");
            Copied(0, 0, 16, "plain words here", $"<span style=\"{normal}\">plain words here</span>");
            Copied(1, 1, 8, "ne two\u05D0", $"<span style=\"{big}\">ne <span style=\"font-style:italic;color:#0000FF;\"><span style=\"font-weight:bold;\">two</span></span><span dir=\"rtl\">\u05D0</span></span>");
            Copied(3, 0, 4, "cell", $"<span style=\"{normal.Replace("size:12pt", "size:18pt")}\">cell</span>");
            Copied(3, 0, 9, "cell text", $"<span style=\"{normal.Replace("size:12pt", "size:18pt")}\">cell text</span>");
            Copied(3, 10, 16, "second", $"<span style=\"{normal.Replace("size:12pt", "size:18pt")}\">second</span>");
        }
        All();
        string link = System.Net.WebUtility.HtmlDecode(document.SelectionHtml(2, 0, 2, document.ParagraphText(2).Length));
        TestReport.Check(link.Contains("see <a href=\"#there\">the <span style=\"font-weight:bold;\">place</span></a>.</span>"), $"a copied link says where it leads: {link}");
        TestReport.Check(document.SelectionHtml(7, 0, 7, 8).Contains("red <span style=\"color:windowtext;\">auto</span>") && WithItsMark(document, 7).Contains("red <span style=\"color:windowtext;\">auto</span>")
                         && !document.SelectionHtml(0, 0, 0, 5).Contains("<span style=\"color:windowtext;\">"), $"the automatic colour over a style's is said in a copy: {WithItsMark(document, 7)}");
        // for scripts/word-pasted-own-letters-probe.ps1
        string folder = Path.Combine(TestReport.OutputDirectory, "copied-letters");
        Directory.CreateDirectory(folder);
        foreach ((string name, int block, int from, int to) in new[] { ("words", 0, 6, 11), ("styled", 1, 1, 9), ("link", 2, 1, 12), ("cell", 3, 0, 4) })
            File.WriteAllText(Path.Combine(folder, name + ".html"), document.SelectionHtml(block, from, block, to));

        // pasted as the page sends it: what the place gives is not written, the rest is
        var ofNormal = new DocxRunFormat(Clear: true, Bold: false, FontSizeHalfPoints: 24) { SetsApart = true, FontName = "Arial", BidiFontName = "David", BidiBold = true, BidiFontSizeHalfPoints = 28 };
        void Pasted(int block, int at, DocxRunFormat format, string says)
        {
            document.ApplyParagraphEdit(block, new DocxParagraphReplaceRangeFormatted(at, block, at, [new DocxPastedParagraph([new DocxPastedRun("new", format)], "Normal")]));
            string xml = document.BlockXml(block), run = Regex.Match(xml, "<w:r>(?:(?!</w:r>).)*new.*?</w:r>").Value;
            TestReport.Check(says.Length == 0 ? !run.Contains("<w:rPr>") : run.Contains($"<w:rPr>{says}</w:rPr>"), $"a paste writes what the place does not give ({block}, {format}): \"{says}\" in {xml}");
            document.Undo();
        }
        Pasted(0, 5, ofNormal, "<w:bCs/>");
        Pasted(0, 5, ofNormal with { BidiBold = false }, "");
        Pasted(0, 5, new DocxRunFormat(Clear: true, FontSizeHalfPoints: 28, Color: "FF0000"), "<w:color w:val=\"FF0000\"/><w:sz w:val=\"28\"/>");
        Pasted(1, 2, ofNormal with { BidiBold = false }, "<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"David\"/><w:b w:val=\"0\"/><w:bCs w:val=\"0\"/><w:sz w:val=\"24\"/><w:szCs w:val=\"28\"/>");      // (a character style in the paragraph: all of it)
        Pasted(3, 2, ofNormal, "<w:bCs/><w:sz w:val=\"24\"/>");
        Pasted(0, 5, new DocxRunFormat(Clear: true, Color: "auto"), "");
        Pasted(7, 2, new DocxRunFormat(Clear: true, Color: "auto"), "<w:color w:val=\"auto\"/>");
        Pasted(5, 2, ofNormal with { BidiBold = false }, "<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"David\"/><w:b w:val=\"0\"/><w:bCs w:val=\"0\"/><w:sz w:val=\"24\"/><w:szCs w:val=\"28\"/>");
        All();      // the document edited: from its live rows
    }

    /// <summary>
    /// Word keeps two sets of letters, Latin and right-to-left, for the font, the size, bold and italic (user, 2026-12-29: "Word has the font and font-bi quirk"): a file that says one of them, both the same or both other, on a style and
    /// on a run, Hebrew and Latin. The copy says the set Word would take otherwise (scripts/word-pasted-letters-probe.ps1, run); the document and its copy are left for scripts/word-paste-ours-check.ps1. The fonts are ones every
    /// Windows has, with Hebrew letters: for Hebrew text in a font that is not there Word puts another, in its own copy too.
    /// </summary>
    private static void RunCopiedLettersForWord()
    {
        const string bold = "font-weight:", italic = "font-style:", size = "font-size:";
        // the w:rPr; what a run of it says in Normal, Latin and Hebrew
        (string Properties, string Latin, string Hebrew)[] cases =
        [
            ("<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/>", "font-family:'Arial';mso-bidi-font-family:'Times New Roman';", "mso-ascii-font-family:'Arial';mso-hansi-font-family:'Arial';"),
            ("<w:rFonts w:cs=\"Tahoma\"/>", "mso-bidi-font-family:'Tahoma';", "font-family:'Tahoma';mso-ascii-font-family:'Times New Roman';mso-hansi-font-family:'Times New Roman';mso-bidi-font-family:'Tahoma';"),
            ("<w:rFonts w:ascii=\"Tahoma\" w:hAnsi=\"Tahoma\" w:cs=\"Tahoma\"/>", "font-family:'Tahoma';mso-bidi-font-family:'Tahoma';", "font-family:'Tahoma';mso-bidi-font-family:'Tahoma';"),
            ("<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Tahoma\"/>", "font-family:'Arial';mso-bidi-font-family:'Tahoma';", "font-family:'Tahoma';mso-ascii-font-family:'Arial';mso-hansi-font-family:'Arial';mso-bidi-font-family:'Tahoma';"),
            ("<w:b/>", bold + "bold;mso-bidi-" + bold + "normal;", "mso-ansi-" + bold + "bold;"),
            ("<w:bCs/>", "mso-bidi-" + bold + "bold;", bold + "bold;mso-ansi-" + bold + "normal;"),
            ("<w:b/><w:bCs/>", bold + "bold;", bold + "bold;"),
            ("<w:i/>", italic + "italic;mso-bidi-" + italic + "normal;", "mso-ansi-" + italic + "italic;"),
            ("<w:iCs/>", "mso-bidi-" + italic + "italic;", italic + "italic;mso-ansi-" + italic + "normal;"),
            ("<w:i/><w:iCs/>", italic + "italic;", italic + "italic;"),
            ("<w:sz w:val=\"28\"/>", size + "14pt;mso-bidi-" + size + "10pt;", "mso-ansi-" + size + "14pt;"),
            ("<w:szCs w:val=\"34\"/>", "mso-bidi-" + size + "17pt;", size + "17pt;mso-ansi-" + size + "10pt;"),
            ("<w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/>", size + "14pt;", size + "14pt;"),
            ("<w:sz w:val=\"28\"/><w:szCs w:val=\"34\"/>", size + "14pt;mso-bidi-" + size + "17pt;", size + "17pt;mso-ansi-" + size + "14pt;"),
        ];
        // a style of its own for each, and one that has every other look, whose runs take a set off or change it
        const string all = "<w:rFonts w:ascii=\"Verdana\" w:hAnsi=\"Verdana\" w:cs=\"Courier New\"/><w:b/><w:iCs/><w:sz w:val=\"40\"/><w:szCs w:val=\"44\"/>";
        static string Style(string id, string name, string properties) => $"<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"{id}\"><w:name w:val=\"{name}\"/><w:basedOn w:val=\"Normal\"/><w:rPr>{properties}</w:rPr></w:style>";
        string styles = "<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>" + Styles + Style("All", "All of it", all) + string.Concat(cases.Select((one, i) => Style("L" + i, "Letters " + i, one.Properties)));
        // (w:rtl stands after the size, w:b and the like before it: CT_RPr's order)
        static string Paragraph(string style, string properties, bool isHebrew) => $"<w:p><w:pPr>{(style.Length > 0 ? $"<w:pStyle w:val=\"{style}\"/>" : "")}{(isHebrew ? "<w:bidi/>" : "")}</w:pPr><w:r><w:rPr>{properties}{(isHebrew ? "<w:rtl/>" : "")}</w:rPr><w:t>{(isHebrew ? "\u05D0\u05D1" : "ab")}</w:t></w:r></w:p>";
        var paragraphs = new List<(string Xml, string? Says)>();
        for (int i = 0; i < cases.Length; i++)
            foreach (bool isHebrew in new[] { false, true })
            {
                paragraphs.Add((Paragraph("", cases[i].Properties, isHebrew), $"<span style=\"{(isHebrew ? cases[i].Hebrew : cases[i].Latin).Replace("'", "&#39;")}\">"));
                paragraphs.Add((Paragraph("L" + i, "", isHebrew), null));
                paragraphs.Add((Paragraph("All", cases[i].Properties, isHebrew), null));
                paragraphs.Add((Paragraph("All", cases[i].Properties.Replace("<w:b/>", "<w:b w:val=\"0\"/>").Replace("<w:iCs/>", "<w:iCs w:val=\"0\"/>"), isHebrew), null));
            }
        string path = DocxFormatEditTest.WritePackage("cell-selection-copied-letters.docx", styles, string.Concat(paragraphs.Select(one => one.Xml)));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        for (int i = 0; i < paragraphs.Count; i++)
            if (paragraphs[i].Says is { } says)
                TestReport.Check(WithItsMark(document, i) is var html && html.Contains(says), $"a run's two sets of letters in the copy ({paragraphs[i].Xml}): {says} in {html.Substring(html.IndexOf("--><p", StringComparison.Ordinal))}");
        string copied = document.SelectionHtml(0, 0, paragraphs.Count - 1, 2);
        File.WriteAllText(Path.ChangeExtension(path, ".html"), copied);
        TestReport.Check(Regex.Matches(copied, @"\{[^}]*font-family:(""[^""]*"");(?:mso-ascii-font-family:[^;]*;mso-hansi-font-family:[^;]*;)?mso-bidi-font-family:").Count == cases.Length + 2, "every style's rule names the font of both kinds of letters");
    }

    /// <summary>The copy of a paragraph with its end (up to the next one's start, or from the end of the one before the last): without it the letters alone are copied.</summary>
    private static string WithItsMark(DocxWindowedDocument document, int block) => block + 1 < document.BlockCount ? document.SelectionHtml(block, 0, block + 1, 0)
        : document.SelectionHtml(block - 1, document.ParagraphText(block - 1).Length, block, document.ParagraphText(block).Length);

    private static DocxWindowedDocument Open(string body, string? mode = null, string name = "cell-selection.docx")
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage(name, Styles, body, settings: Mode(mode)), InMemory);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    /// <summary>The table: rows by "/", cells by "|", paragraphs by ",", a table in a cell in braces; "*" a bold text or empty bold run, ">" right-aligned, "^" centred, "~" a cell merged away.</summary>
    private static string Short(DocxWindowedDocument document, int block = 0) => Short(XElement.Parse(document.BlockXmlForTest(block).Replace("<w:tbl>", $"<w:tbl xmlns:w=\"{W}\">")));
    private static string Short(XElement table) => string.Join("/", table.Elements(W + "tr").Select(row => string.Join("|", row.Elements(W + "tc").Select(cell =>
        (cell.Element(W + "tcPr")?.Element(W + "vMerge") is { } merge && (string?)merge.Attribute(W + "val") != "restart" ? "~" : "")
        + string.Join(",", cell.Elements().Where(one => one.Name == W + "p" || one.Name == W + "tbl").Select(one => one.Name == W + "tbl" ? "{" + Short(one) + "}"
            : ((string?)one.Element(W + "pPr")?.Element(W + "jc")?.Attribute(W + "val") switch { "right" => ">", "center" => "^", _ => "" })
              + string.Concat(one.Descendants(W + "r").Select(run => (run.Element(W + "rPr")?.Element(W + "b") is null ? "" : "*") + run.Value))))))));

    private static int At(DocxWindowedDocument document, string text, int block = 0) => document.ParagraphText(block).IndexOf(text, StringComparison.Ordinal);

    private static bool Refused(Action act) { try { act(); return false; } catch (DocxEditRefusedException) { return true; } }

    /// <summary>For every two cells of each table LibreOffice was asked about, the cells it emptied. Fourteen pairs lie exactly on the line the rule draws: it rounds the edges its own way there.</summary>
    private static void RunWhichCells()
    {
        string root = AppContext.BaseDirectory;
        while (!Directory.Exists(Path.Combine(root, "test-data"))) root = Path.GetDirectoryName(root)!;
        string file = Path.Combine(root, "test-data", "cell-selection", "libreoffice-cells.txt");
        DocxTableText? table = null;
        int same = 0, pairs = 0;
        var other = new List<string>();
        foreach (string line in File.ReadLines(file))
        {
            if (line.StartsWith("table ", StringComparison.Ordinal)) { table = DocxTableText.Read(line.Substring(6)); continue; }
            string[] parts = line.Split(": "), ends = parts[0].Split(' ');
            int Of(string text) => table!.Paragraphs.FindIndex(paragraph => table.Text.Substring(paragraph.TextStart, paragraph.TextLength) == text);
            int from = Math.Min(Of(ends[0]), Of(ends[1])), to = Math.Max(Of(ends[0]), Of(ends[1]));
            DocxTableEditor.SelectedCells cells = DocxTableEditor.CellsBetween(table!, from, to)!;
            string taken = string.Join(" ", table!.Paragraphs.Where(paragraph => cells.Hold(paragraph.Start)).Select(paragraph => table.Text.Substring(paragraph.TextStart, paragraph.TextLength)));
            pairs++;
            if (taken == string.Join(" ", parts[1].Split(' ').OrderBy(Of))) same++; else other.Add($"{parts[0]}: {taken}, not {parts[1]}");
        }
        TestReport.Check(pairs == 1116 && same >= 1102, $"the cells between two cells: LibreOffice's in {same} of {pairs} pairs{string.Concat(other.Skip(14).Take(5).Select(one => "\n      " + one))}");
    }

    /// <summary>What the page reads a table's grid from: the columns' widths on it, and a cell's column where the cells drawn before it in the row do not tell it.</summary>
    private static void RunDrawnGrid()
    {
        void Check(string what, string body, string expected)
        {
            using DocxWindowedDocument document = Open(body, null);
            string html = document.RenderBlocks(0, 1)[0].Html;
            string drawn = string.Join(" ", Regex.Matches(html, "data-(?:grid|column)=\"[^\"]*\"").Select(match => match.Value));
            TestReport.Check(drawn == expected, $"{what}: {drawn}");
        }
        Check("a plain table: its widths alone", Plain, "data-grid=\"2000 2000 2000\"");
        Check("below a merged cell: the column of the cell after it", Table(Row(Cell(P("a")), Cell(P("b"), Restart), Cell(P("c"))), Row(Cell(P("d")), Cell(P(""), Away), Cell(P("f")))), "data-grid=\"2000 2000 2000\" data-column=\"2\"");
        Check("widths missing in the grid: the cells', else the others' average", "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid>" + Row(Cell(P("a")), Cell(P("b")), Cell(P("c"), "<w:gridSpan w:val=\"2\"/>")) + "</w:tbl>",
            "data-grid=\"1000 2000 1500 1500\"");
    }

    /// <summary>One edit over cells: what the table becomes, where the caret goes, undone with the selection as it was, and redone.</summary>
    private static void OneEdit(string what, string body, string? mode, string from, string to, Func<int, int, DocxParagraphEdit> edit, string expected, int caret, bool pointIsStart = false)
    {
        using DocxWindowedDocument document = Open(body, mode);
        string before = document.BlockXmlForTest(0);
        int start = At(document, from), end = At(document, to) + 1;
        DocxEditOutcome outcome = document.ApplyParagraphEdit(0, edit(start, end) with { OfSelection = true, PointIsStart = pointIsStart });
        string made = Short(document), after = document.BlockXmlForTest(0);
        document.Undo(out DocxUndoneChange? undone);
        bool isBack = document.BlockXmlForTest(0) == before && (undone!.Caret.Offset, undone.SelectedFrom?.Offset ?? -1) == (pointIsStart ? start : end, pointIsStart ? end : start);
        document.Redo();
        isBack &= document.BlockXmlForTest(0) == after && document.LiveIndexMatchesFreshScan(out _) && document.LiveTreeMatchesIndex(out _);
        TestReport.Check(made == expected && isBack && (caret < 0 || outcome.CaretOffset == caret), $"mode {mode ?? "none"}: {what}: {made}{(made == expected ? "" : ", expected " + expected)}, caret {outcome.CaretOffset}{(isBack ? "" : $"; not undone and redone alike ({undone.Caret}, {undone.SelectedFrom})")}");
    }

    private static void RunCommands(string? mode)
    {
        const string e = "e";
        foreach (bool isStart in new[] { false, true })
        {
            string way = isStart ? " (moved up)" : "";
            OneEdit("deleted" + way, Plain, mode, "a", e, (from, to) => new DocxParagraphReplaceRange(from, 0, to, [""]), ">*||c/||f/g|h|i", isStart ? 0 : 5, isStart);
            // typed text goes into the last cell, whichever way the cells were selected
            OneEdit("typed over" + way, Plain, mode, "a", e, (from, to) => new DocxParagraphReplaceText(from, to - from, "x"), ">*||c/|x|f/g|h|i", 6, isStart);
            OneEdit("Enter" + way, Plain, mode, "a", e, (from, to) => new DocxParagraphReplaceRange(from, 0, to, ["", ""]), isStart ? ">*,>*||c/||f/g|h|i" : ">*||c/|,|f/g|h|i", isStart ? 1 : 6, isStart);
            // pasted text goes into every one (LibreOffice, run; Word 16 too)
            OneEdit("two lines pasted" + way, Plain, mode, "a", e, (from, to) => new DocxParagraphReplaceRange(from, 0, to, ["x", "yz"]), ">*x,>*yz|x,yz|c/x,yz|x,yz|f/g|h|i", isStart ? 4 : 21, isStart);
            OneEdit("a formatted word pasted" + way, Plain, mode, "a", e, (from, to) => new DocxParagraphReplaceRangeFormatted(from, 0, to, [new DocxPastedParagraph([new DocxPastedRun("w", new DocxRunFormat(Bold: true))])]), ">*w|*w|c/*w|*w|f/g|h|i", isStart ? 1 : 9, isStart);
        }
        OneEdit("a column's cells, not those between in the text", Plain, mode, "b", "h", (from, to) => new DocxParagraphReplaceRange(from, 0, to, [""]), ">*a,a2||c/d||f/g||i", -1);
        OneEdit("the other corners: the same cells", Plain, mode, "c", "d", (from, to) => new DocxParagraphReplaceRange(from, 0, to, [""]), ">*||/||/g|h|i", -1);
        OneEdit("bold", Plain, mode, "b", "h", (from, to) => new DocxParagraphFormatRange(from, 0, to, new DocxRunFormat(Bold: true)), ">*a,a2|*b|c/d|*e|f/g|*h|i", -1);
        OneEdit("centred", Plain, mode, "a", "d", (from, to) => new DocxParagraphSetFormat(0, new DocxParagraphFormat { Alignment = "center" }, from, to), "^*a,^a2|b|c/^d|e|f/g|h|i", -1);
        // pressed as a button: by the selected cells alone, not those between them in the text
        const string Under = "<w:pPr><w:pBdr><w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/></w:pBdr></w:pPr>";
        foreach (bool isOn in new[] { true, false })
        {
            string own = isOn ? Under : "", other = isOn ? "" : Under;
            using DocxWindowedDocument document = Open(Table(Row(Cell(P("a", own)), Cell(P("b", other)), Cell(P("c", other))), Row(Cell(P("d", own)), Cell(P("e", other)), Cell(P("f", other)))), mode);
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { Borders = "bottom+", Toggle = "borders" }, At(document, "a"), At(document, "d") + 1) { OfSelection = true });
            string bordered = string.Concat(XElement.Parse(document.BlockXmlForTest(0).Trim().Insert("<w:tbl".Length, $" xmlns:w=\"{W}\"")).Descendants(W + "p").Where(one => one.Descendants(W + "bottom").Any(line => (string?)line.Attribute(W + "val") == "single")).Select(one => one.Value));
            TestReport.Check(bordered == (isOn ? "" : "abcdef"), $"mode {mode ?? "none"}: a line under a column's cells pressed, {(isOn ? "all" : "none")} of them having it: under \"{bordered}\"");
        }
    }

    /// <summary>Text of several lines goes into each selected cell, up to a limit; past it nothing changes. One cell takes any.</summary>
    private static void RunMuchText()
    {
        var wrong = new List<string>();
        void Case(string what, string to, bool isRefused, Func<DocxWindowedDocument, int, DocxParagraphEdit> edit)
        {
            using DocxWindowedDocument document = Open(Table(Row(Cell(P("a")), Cell(P("b")), Cell(P("c"))), Row(Cell(P("d")), Cell(P("e")), Cell(P("f"))), Row(Cell(P("g")), Cell(P("h")), Cell(P("i")))) + P("z"));
            string before = document.BlockXmlForTest(0);
            DocxEditRefusal? refused = null;
            try { document.ApplyParagraphEdit(0, edit(document, At(document, to) + (to == "a" ? 1 : 0))); }
            catch (DocxEditRefusedException refusal) { refused = refusal.Reason; }
            if (refused != (isRefused ? DocxEditRefusal.TooMuchPasted : null) || (document.BlockXmlForTest(0) == before) != isRefused) wrong.Add($"{what} to {to}: {refused}");
        }
        DocxPastedBlock Line() => new(new DocxPastedParagraph([new DocxPastedRun("t", null)]));
        DocxPastedTable Rows(int rows) => new([.. Enumerable.Range(0, rows).Select(_ => new DocxPastedRow([Pasted("x"), Pasted("y"), Pasted("z")]))]);
        foreach ((string to, int lines, bool isRefused) in new[] { ("i", 11_111, false), ("i", 11_112, true), ("a", 100_001, false) })
        {
            Case($"{lines} lines", to, isRefused, (_, end) => new DocxParagraphReplaceRange(0, 0, end, [.. Enumerable.Repeat("t", lines)]));
            Case($"a cell of {lines} paragraphs", to, isRefused, (_, end) => new DocxPasteTable(0, 0, end, new DocxPastedTable([new DocxPastedRow([new DocxPastedCell([.. Enumerable.Repeat(0, lines).Select(_ => Line())])])])));
        }
        // a line, 3,703 rows of three and the paragraph after them: 11,111
        foreach ((string to, int rows, bool isRefused) in new[] { ("i", 3_703, false), ("i", 3_704, true), ("a", 33_334, false) })
            Case($"a line and {rows} rows", to, isRefused, (_, end) => new DocxPasteBlocks(0, 0, end, [Line(), new DocxPastedBlock(null, Rows(rows))]));
        TestReport.Check(wrong.Count == 0, $"lines, a copied cell of many paragraphs and a copy with a table over nine cells: 99,999 paragraphs go in, more do not and nothing changes, over 100,000 into one cell do {string.Join("; ", wrong)}");
    }

    /// <summary>The ends of a tracked move and of tracked custom XML, in cells and paragraphs that go: one whose other end stays, stays; both go together (Word: scripts/word-cells-marks-probe.ps1, run).</summary>
    private static void RunHalfMarks()
    {
        var wrong = new List<string>();
        int cases = 0;
        foreach (string kind in new[] { "moveFrom", "moveTo", "customXmlIns", "customXmlDel", "customXmlMoveFrom", "customXmlMoveTo" })
        {
            const string by = "w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"";
            string start = $"<w:{kind}RangeStart w:id=\"11\" {by}{(kind.StartsWith("move", StringComparison.Ordinal) ? " w:name=\"m\"" : "")}/>", end = $"<w:{kind}RangeEnd w:id=\"11\"/>";
            static string Held(string marks, string text = "") => $"<w:p>{marks}{(text.Length > 0 ? $"<w:r><w:t>{text}</w:t></w:r>" : "")}</w:p>";
            void Case(string what, string body, Action<DocxWindowedDocument> act, bool isKept)
            {
                cases++;
                using DocxWindowedDocument document = Open(body);
                act(document);
                string xml = string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest));
                int starts = Regex.Matches(xml, $"<w:{kind}RangeStart ").Count, ends = Regex.Matches(xml, $"<w:{kind}RangeEnd ").Count;
                if (starts != ends || starts != (isKept ? 1 : 0)) wrong.Add($"{kind}, {what}: {starts} starts, {ends} ends");
            }
            string Three(string a, string b, string c) => Table(Row(Cell(a), Cell(b), Cell(c))) + P("z");
            foreach ((string how, Action<DocxWindowedDocument, string, string> act) in new (string, Action<DocxWindowedDocument, string, string>)[]
            {
                ("deleted", (document, from, to) => document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(At(document, from), 0, At(document, to), [""]))),
                ("typed over", (document, from, to) => document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(At(document, from), At(document, to) - At(document, from), "Q") { OfSelection = true })),
                ("cells pasted over", (document, from, to) => document.ApplyParagraphEdit(0, new DocxPasteTable(At(document, from), 0, At(document, to), DocxPastedCellsTest.Small) { OfSelection = true })),
            })
            {
                Case($"the start in what is {how}", Three(Held(start, "a"), P("b"), Held(end, "c")), document => act(document, "a", "b"), isKept: true);
                Case($"the end in what is {how}", Three(Held(start, "a"), P("b"), Held(end, "c")), document => act(document, "b", "c"), isKept: true);
                Case($"both in one cell {how}", Three(Held(start + "<w:r><w:t>a</w:t></w:r>" + end), P("b"), P("c")), document => act(document, "a", "b"), isKept: false);
            }
            void Text(DocxWindowedDocument document) => document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(1, 2, 1, [""]));
            Case("the start in paragraphs that go", P("xx") + Held(start, "a") + P("yy") + Held(end, "zz"), Text, isKept: true);
            Case("both in paragraphs that go", P("xx") + Held(start + "<w:r><w:t>a</w:t></w:r>" + end) + P("yy"), Text, isKept: false);
            Case("the start in a table that goes", P("xx") + Table(Row(Cell(Held(start, "a")), Cell(P("b")))) + P("yy") + Held(end, "zz"), Text, isKept: true);
        }
        // a content control put in with tracking on, as Word writes it (scripts/word-tracked-control-probe.ps1, run; the other kinds the same way, by us): one pair of marks around its start, one around its end, never one of a pair in another cell
        foreach (string kind in new[] { "customXmlIns", "customXmlDel", "customXmlMoveFrom", "customXmlMoveTo" })
        {
            string Mark(int id, string end) => $"<w:{kind}Range{end} w:id=\"{id}\"{(end == "Start" ? " w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"" : "")}/>";
            string Control(string held) => $"{Mark(1, "Start")}<w:sdt><w:sdtPr><w:id w:val=\"7\"/></w:sdtPr><w:sdtContent>{Mark(1, "End")}{held}{Mark(2, "Start")}</w:sdtContent></w:sdt>{Mark(2, "End")}";
            static string Letters(string text) => $"<w:r><w:t>{text}</w:t></w:r>";
            foreach ((string place, string row) in new[]
            {
                ("in the line of a cell", Row(Cell($"<w:p>{Letters("a")}{Control(Letters("n"))}{Letters("e")}</w:p>" + P("t")), Cell(P("b")), Cell(P("c")))),
                ("around a paragraph of a cell", Row(Cell(Control(P("a")) + P("t")), Cell(P("b")), Cell(P("c")))),
                ("around a cell's content", Row(Cell(Control(P("a") + P("t"))), Cell(P("b")), Cell(P("c")))),
            })
                foreach ((string from, string to) in new[] { ("a", "b"), ("b", "c") })
                    foreach (string how in new[] { "deleted", "typed over", "cells pasted over" })
                    {
                        cases++;
                        using DocxWindowedDocument document = Open(Table(row) + P("z"));
                        int start = At(document, from), end = At(document, to);
                        document.ApplyParagraphEdit(0, how == "deleted" ? new DocxParagraphReplaceRange(start, 0, end, [""]) : how == "typed over" ? new DocxParagraphReplaceText(start, end - start, "Q") { OfSelection = true }
                            : new DocxPasteTable(start, 0, end, DocxPastedCellsTest.Small) { OfSelection = true });
                        string xml = string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest));
                        int marks = Regex.Matches(xml, $"<w:{kind}Range").Count, controls = Regex.Matches(xml, "<w:sdt>").Count, left = from == "a" ? 0 : 1;
                        if (controls != left || marks != left * 4) wrong.Add($"{kind} {place}, {from} to {to} {how}: {marks} ends, {controls} controls");
                    }
        }
        TestReport.Check(wrong.Count == 0, $"half a move's or custom XML's marks is never left, {cases} cases{string.Concat(wrong.Select(one => "\n      " + one))}");
    }

    /// <summary>What is in a cell: fields, notes, marks with an end outside, a content control; a place inside the text of a cell takes all of it.</summary>
    private static void RunContents()
    {
        const string Field = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        using DocxWindowedDocument document = Open(Table(Row(Cell($"<w:p>{Field}</w:p>"), Cell(P("bbb")), Cell("<w:p><w:bookmarkStart w:id=\"1\" w:name=\"over\"/><w:r><w:t>c</w:t></w:r></w:p>")),
            Row(Cell($"<w:sdt><w:sdtContent>{P("d")}</w:sdtContent></w:sdt>"), Cell("<w:p><w:bookmarkStart w:id=\"2\" w:name=\"in\"/><w:r><w:t>e</w:t></w:r><w:bookmarkEnd w:id=\"2\"/></w:p>"), Cell(P("f"))),
            Row(Cell("<w:p><w:r><w:t>g</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>"), Cell(P("h")), Cell(P("i")))) + P("after"));
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, 0, At(document, "f"), [""]));
        string xml = document.BlockXmlForTest(0);
        TestReport.Check(Short(document) == "||/||/g|h|i" && !xml.Contains("instrText") && !xml.Contains("w:sdt") && xml.Contains("w:name=\"over\"") && !xml.Contains("w:name=\"in\"") && !xml.Contains("w:id=\"2\""),
            $"a field, a control and a bookmark all in a cell go, a bookmark that ends elsewhere stays ({Short(document)})");
        document.Undo();
        document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(At(document, "bbb") + 1, 0, At(document, "e"), new DocxRunFormat(Bold: true)));
        TestReport.Check(Short(document).Contains("7|*bbb|c/") && Short(document).Contains("|*e|f/g"), $"from the middle of a text to before another: both cells whole ({Short(document)})");
        using DocxWindowedDocument half = Open(Table(Row(Cell("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:t>a</w:t></w:r></w:p>"), Cell(P("b")), Cell("<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>"))) + P("z"));
        TestReport.Check(Refused(() => half.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, 0, half.ParagraphText(0).IndexOf('b'), [""]))) && !half.HasEdits, "one end of a field in a cell: refused");
    }

    private static void RunMergedAndNested()
    {
        string merged = Table(Row(Cell(P("a"), Restart), Cell(P("b")), Cell(P("c"))), Row(Cell(P("hid"), Away), Cell(P("e")), Cell(P("f"))), Row(Cell(P("g")), Cell(P("h")), Cell(P("i")))) + P("z");
        OneEdit("a merged end reaches its last row, the cell merged away too", merged, null, "a", "b", (from, to) => new DocxParagraphReplaceRange(from, 0, to, [""]), "||c/~||f/g|h|i", 1);
        OneEdit("and is formatted", merged, null, "a", "b", (from, to) => new DocxParagraphFormatRange(from, 0, to, new DocxRunFormat(Bold: true)), "*a|*b|c/~*hid|*e|f/g|h|i", -1);
        OneEdit("and centred", merged, null, "a", "b", (from, to) => new DocxParagraphSetFormat(0, new DocxParagraphFormat { Alignment = "center" }, from, to), "^a|^b|c/~^hid|^e|f/g|h|i", -1);
        string inner = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"900\"/><w:gridCol w:w=\"900\"/></w:tblGrid>" + Row(Cell(P("m")), Cell(P("n"))) + "</w:tbl>";
        OneEdit("a table a cell begins with stays, emptied, and one paragraph", Table(Row(Cell(P("a")), Cell(inner + P("t", Right) + P("u")), Cell(P("c")))) + P("z"), null, "a", "c",
            (from, to) => new DocxParagraphReplaceRange(from, 0, to, [""]), "|{|},>|", -1);
        OneEdit("one further on goes", Table(Row(Cell(P("a")), Cell(P("t", Right) + inner + P("u")), Cell(P("c")))) + P("z"), null, "a", "c", (from, to) => new DocxParagraphReplaceRange(from, 0, to, [""]), "|>|", 2);
        OneEdit("cells of the inner one", Table(Row(Cell(P("a")), Cell(P("t") + inner + P("u")), Cell(P("c")))) + P("z"), null, "m", "n", (from, to) => new DocxParagraphReplaceText(from, to - from, "x"), "a|t,{|x},u|c", -1);
        using DocxWindowedDocument document = Open(Table(Row(Cell(P("a")), Cell(P("t") + inner + P("u")), Cell(P("c") + inner.Replace(">m<", ">j<").Replace(">n<", ">k<") + P("v")))) + P("z"));
        string before = document.BlockXmlForTest(0);
        foreach ((string from, string to) in new[] { ("a", "m"), ("t", "n"), ("m", "u"), ("n", "j"), ("k", "v") })
        {
            int start = At(document, from), end = At(document, to) + 1;
            bool all = new DocxParagraphEdit[] { new DocxParagraphReplaceRange(start, 0, end, [""]), new DocxParagraphReplaceText(start, end - start, "x"), new DocxParagraphFormatRange(start, 0, end, new DocxRunFormat(Bold: true)),
                new DocxParagraphSetFormat(0, new DocxParagraphFormat { Alignment = "center" }, start, end), new DocxTableEdit(start, end, DocxTableCommand.DeleteRows) }.All(edit => Refused(() => document.ApplyParagraphEdit(0, edit)))
                && document.SelectionText(0, start, 0, end) is var copied && copied.StartsWith(from) && copied.EndsWith(to) && document.SelectionHtml(0, start, 0, end).Contains($">{to}<");
            TestReport.Check(all && document.BlockXmlForTest(0) == before && !document.CanUndo, $"from {from} to {to}, places in two tables: every command refused, nothing changed, and a copy is their text");
        }
    }

    private static void RunCopied()
    {
        using DocxWindowedDocument document = Open(Plain + P("after"));
        for (int round = 0; round < 2; round++)
        {
            int from = At(document, "b"), to = At(document, "h");
            string html = document.SelectionHtml(0, from, 0, to);
            TestReport.Check(document.SelectionText(0, from, 0, to) == "b\ne\nh", $"{(round == 0 ? "before any edit" : "after one")}: a column's cells copied as text: {document.SelectionText(0, from, 0, to).Replace('\n', '/')}");
            TestReport.Check(Regex.Matches(html, "<table").Count == 1 && Regex.Matches(html, "<tr>").Count == 3 && Regex.Matches(html, "<td").Count == 3 && Regex.Replace(html, "<style.*?</style>|<[^>]*>|\\s", "", RegexOptions.Singleline).EndsWith("beh", StringComparison.Ordinal), "and as a table of them");
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "x"));
        }
        TestReport.Check(!document.SelectionHtml(0, At(document, "b"), 0, At(document, "b") + 1).Contains("<table"), "a text in one cell is copied as text");
        string alone = document.SelectionHtml(0, At(document, "b"), 0, At(document, "b") + 1, isCell: true);
        TestReport.Check(Regex.Matches(alone, "<tr>").Count == 1 && Regex.Matches(alone, "<td").Count == 1 && alone.Contains(">b<") && document.SelectionText(0, At(document, "b"), 0, At(document, "b") + 1, isCell: true) == "b",
            "one cell selected as a cell is copied as a table of it");
        // all cells: whichever way round and by whichever corners, also of a table in a cell; a cut then takes the table
        bool Whole(DocxWindowedDocument of, string from, string to, bool isCell = false) => of.IsWholeTable(0, At(of, from), At(of, to) + (from == to ? 1 : 0), isCell);
        TestReport.Check(Whole(document, "a", "i") && Whole(document, "c", "g") && !Whole(document, "a", "h") && !Whole(document, "b", "i") && !Whole(document, "a", "f") && !Whole(document, "d", "i") && !Whole(document, "a", "a", isCell: true),
            "the whole table is selected with its first and last cell");
        using DocxWindowedDocument single = Open(Table(Row(Cell(P("only")))) + P("z"));
        TestReport.Check(Whole(single, "only", "only", isCell: true) && !Whole(single, "only", "only") && !single.IsWholeTable(1, 0, 1), "a table of one cell: when it is selected as a cell");
        using DocxWindowedDocument outer = Open(Table(Row(Cell(P("a") + Table(Row(Cell(P("x")), Cell(P("y")))) + P("q")), Cell(P("b"))), Row(Cell(P("c")), Cell(P("d")))) + P("z"));
        TestReport.Check(Whole(outer, "x", "y") && !Whole(outer, "a", "b") && Whole(outer, "a", "d"), "a table in a cell is one of its own");
        // the cut of it, taken back: the cells are selected again, the way round they were
        foreach (bool isBackwards in new[] { false, true })
            foreach ((string from, string to) in new[] { ("x", "y"), ("a", "d") })
            {
                (int start, int end) = (At(outer, from), At(outer, to));
                outer.ApplyParagraphEdit(0, new DocxTableEdit(start, end, DocxTableCommand.DeleteTable) { OfSelection = true, PointIsStart = isBackwards });
                outer.Undo(out DocxUndoneChange? undone);
                TestReport.Check(undone is { } back && back.Caret == new DocxCaret(0, isBackwards ? start : end) && back.SelectedFrom == new DocxCaret(0, isBackwards ? end : start), $"a cut table ({from} to {to}{(isBackwards ? ", backwards" : "")}) taken back is selected again");
            }
        // uneven: the wide cell counts as two, the merged one as two rows, and where a row has none of them an empty one
        using DocxWindowedDocument uneven = Open(Table(Row(Cell(P("a"), Restart), Cell(P("b"), "<w:gridSpan w:val=\"2\"/>")), Row(Cell(P("hid"), Away), Cell(P("e")), Cell(P("f"))), Row(Cell(P("g"), "<w:gridSpan w:val=\"3\"/>"))) + P("z"));
        string copied = uneven.SelectionHtml(0, 0, 0, At(uneven, "f") + 1);
        TestReport.Check(copied.Contains("rowspan=\"2\"") && copied.Contains("colspan=\"2\"") && !copied.Contains("hid") && Regex.Matches(copied, "<td").Count == 4, "a merged and a wide cell keep their size");
        // the grid row of e has no cell first: its room is marked, so a paste knows it is no cell
        using DocxWindowedDocument shorter = Open(Table(Row(Cell(P("a")), Cell(P("b"))), "<w:tr><w:trPr><w:gridBefore w:val=\"1\"/></w:trPr>" + Cell(P("d")) + "</w:tr>") + P("z"));
        string withRoom = shorter.SelectionHtml(0, 0, 0, At(shorter, "d") + 1);
        TestReport.Check(Regex.Matches(withRoom, "mso-cell-special:placeholder").Count == 1 && Regex.Matches(withRoom, "<td").Count == 4, $"the room before a shorter row is marked ({withRoom})");
        RunCopiedLook();
    }

    /// <summary>A copied table's look, for other programs and exactly; and a whole table selected with the text around it.</summary>
    private static void RunCopiedLook()
    {
        string bordered = "<w:tbl><w:tblPr><w:tblStyle w:val=\"TableX\"/><w:bidiVisual/><w:tblW w:w=\"5000\" w:type=\"pct\"/><w:tblInd w:w=\"100\" w:type=\"dxa\"/><w:tblBorders><w:top w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"FF0000\"/><w:insideH w:val=\"dotted\" w:sz=\"4\" w:space=\"0\" w:color=\"0000FF\"/></w:tblBorders>"
            + "<w:tblPrChange w:id=\"1\" w:author=\"a\"><w:tblPr/></w:tblPrChange></w:tblPr><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val=\"400\" w:hRule=\"exact\"/><w:tblHeader/></w:trPr>"
            + Cell(P("one"), "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"00FF00\"/><w:tcMar><w:left w:w=\"200\" w:type=\"dxa\"/></w:tcMar><w:vAlign w:val=\"center\"/>") + Cell(P("two")) + "</w:tr>" + Row(Cell(P("three")), Cell(P("four"))) + "</w:tbl>";
        using DocxWindowedDocument document = Open(P("before") + bordered + P("after"));
        string html = document.SelectionHtml(0, 2, 2, 3);
        string Attribute(string tag, string name) => System.Net.WebUtility.HtmlDecode(Regex.Match(html, $"<{tag}[^>]* {name}=\"([^\"]*)\"").Groups[1].Value);
        TestReport.Check(html.IndexOf("fore", StringComparison.Ordinal) is var first and >= 0 && html.IndexOf("<table", StringComparison.Ordinal) > first && html.IndexOf("aft", StringComparison.Ordinal) > html.IndexOf("</table>", StringComparison.Ordinal), "a table selected with the text around it is copied as a table");
        TestReport.Check(Attribute("table", "data-word-grid") == "1000 3000" && Attribute("table", "data-word-properties") is var own && own.Contains("<w:bidiVisual/><w:tblW w:w=\"5000\" w:type=\"pct\"/><w:tblInd") && !own.Contains("Change") && !own.Contains("tblStyle")
                         && Attribute("tr", "data-word-properties") == "<w:trPr><w:trHeight w:val=\"400\" w:hRule=\"exact\"/><w:tblHeader/></w:trPr>" && Attribute("td", "data-word-properties").EndsWith("<w:vAlign w:val=\"center\"/></w:tcPr>", StringComparison.Ordinal), $"its properties as the file has them, a style there is none of left out ({html})");
        string css = Attribute("td", "style");
        TestReport.Check(Attribute("table", "style") == "border-collapse:collapse;mso-padding-alt:0pt 5.4pt 0pt 5.4pt;margin-right:5pt;" && Attribute("tr", "style") == "height:20pt;mso-height-rule:exactly;" && html.Contains("<thead><tr") && html.Contains("</tr></thead><tr>")
                         && css.Contains("width:50pt;border-top:1pt solid #FF0000;border-bottom:0.5pt dotted #0000FF;") && css.Contains("padding:0pt 5.4pt 0pt 10pt;") && css.Contains("vertical-align:middle;") && css.Contains("background:"), $"and as CSS ({css})");
        TestReport.Check(!document.SelectionHtml(0, 2, 1, 5).Contains("<table"), "cells of it are copied as text there");
    }

    /// <summary>A table pasted beside a symbol (it has no length in the text) goes on the side of it the caret is on, in the text and in a cell; undone, redone and read again from the journal.</summary>
    private static void RunBesideSymbol()
    {
        const string symbol = "<w:r><w:sym w:font=\"Wingdings\" w:char=\"F04A\"/></w:r>";
        string before = P("ab").Replace("<w:r>", symbol + "<w:r>"), after = P("ab").Replace("</w:p>", symbol + "</w:p>");
        static string Read(string xml) => string.Concat(Regex.Matches(xml, "<w:tbl>|</w:tbl>|</w:p>|<w:sym |(?<=<w:t[^>]*>)[^<]+").Cast<Match>().Select(one => one.Value switch { "<w:tbl>" => "{", "</w:tbl>" => "}", "</w:p>" => ".", "<w:sym " => "*", var text => text }));
        static string All(DocxWindowedDocument document) => string.Concat(Enumerable.Range(0, document.BlockCount).Select(i => Read(document.BlockXmlForTest(i))));
        DocxPastedBlock[] table = [new DocxPastedBlock(null, new DocxPastedTable([new DocxPastedRow([Pasted("n")])]))];
        foreach ((string paragraph, int at, int places, string wanted, string inCell) in new[]
        {
            (before, 0, 0, "{n.}*ab.", "{n.}*ab."), (before, 0, 1, "*.{n.}ab.", "*.{n.}ab."),
            // (at a paragraph's end the text goes on in the next one, in a cell an empty one ends it)
            (after, 2, 0, "ab.{n.}*.", "ab.{n.}*."), (after, 2, 1, "ab*.{n.}", "ab*.{n.}."),
        })
            foreach (bool isInCell in new[] { false, true })
            {
                string path = DocxFormatEditTest.WritePackage("cell-selection-symbol.docx", Styles, (isInCell ? Table(Row(Cell(paragraph))) : paragraph) + P("next")), journals = Path.Combine(Path.GetDirectoryName(path)!, "cell-selection-symbol-journals");
                if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
                string wants = isInCell ? "{" + inCell + "}next." : wanted + "next.", start, made, again;
                DocxUndoneChange? undone;
                using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
                {
                    document.ScanAhead(int.MaxValue);
                    document.AttachJournal(journals);
                    start = All(document);
                    document.ApplyParagraphEdit(0, new DocxPasteBlocks(at, 0, at, table) { PlacesBefore = places });
                    made = All(document);
                    document.Undo(out undone);
                    bool isBack = All(document) == start;
                    document.Redo();
                    again = isBack ? All(document) : "not undone";
                    document.FlushJournalToDisk();
                }
                using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, InMemory);
                recovered.ScanAhead(int.MaxValue);
                recovered.AttachJournal(journals);
                TestReport.Check(made == wants && again == made && All(recovered) == made && undone?.Caret == new DocxCaret(0, at, places), $"a table pasted {(places == 0 ? "before" : "behind")} a symbol{(isInCell ? " in a cell" : "")}: {made}, wanted {wants}, again {again}, from the journal {All(recovered)}, undone to {undone?.Caret}");
            }
    }

    private static void RunJournal()
    {
        string path = DocxFormatEditTest.WritePackage("cell-selection-journal.docx", Styles, Plain + P("after")), journals = Path.Combine(Path.GetDirectoryName(path)!, "cell-selection-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        string made;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, 0, At(document, "e"), ["x", "y"]) { OfSelection = true, PointIsStart = true });
            document.ApplyParagraphEdit(0, new DocxPasteTable(At(document, "i"), 0, At(document, "i"), DocxPastedCellsTest.Rich));
            document.ApplyParagraphEdit(0, new DocxPasteTable(0, 0, At(document, "h"), DocxPastedCellsTest.Rich) { OfSelection = true, PointIsStart = true });
            document.ApplyParagraphEdit(1, new DocxPasteBlocks(2, 1, 3, [new DocxPastedBlock(null, DocxPastedCellsTest.Rich with { Properties = "<w:tblPr><w:jc w:val=\"center\"/></w:tblPr>", Widths = [500, 700, 900], Styles = ["<none/>"] })]) { OfSelection = true });
            made = Short(document) + document.BlockXmlForTest(2);
            document.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, InMemory);
        recovered.ScanAhead(int.MaxValue);
        bool isRead = recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && Short(recovered) + recovered.BlockXmlForTest(2) == made && made.Contains("<w:gridCol w:w=\"700\"/>");
        recovered.Undo();
        recovered.Undo();
        recovered.Undo();
        recovered.Undo(out DocxUndoneChange? undone);
        TestReport.Check(isRead && undone!.Caret.Offset == 0 && undone.SelectedFrom?.Offset == At(recovered, "e"), $"after a crash: the same cells, the selection the way round it was ({made}, {undone.Caret}, {undone.SelectedFrom})");
    }

    /// <summary>A text with the changes an edit told.</summary>
    private static string Changed(string text, DocxCellsTextChange[] changes)
    {
        for (int i = changes.Length - 1; i >= 0; i--) text = text.Substring(0, changes[i].Offset) + changes[i].Text + text.Substring(changes[i].Offset + changes[i].Length);
        return text;
    }

    /// <summary>What an edit over cells says it did to the table's text: each cell by itself, so that a place in another one stays in it.</summary>
    private static void RunTextChanges()
    {
        void Check(string what, string body, Func<DocxWindowedDocument, DocxParagraphEdit> edit, string expected)
        {
            using DocxWindowedDocument document = Open(body);
            string was = document.ParagraphText(0);
            DocxCellsTextChange[]? told = document.ApplyParagraphEdit(0, edit(document)).TextChanges;
            string made = told is null ? "not told" : string.Join(" ", told.Select(one => $"{one.Offset}+{one.Length}:{one.Text.Replace('\r', '/').Replace('\x07', '|')}{(one.IsBehind ? "<" : "")}{(one is { PlacesBefore: 0, EndPlacesBefore: 0, Things: 0 } ? "" : $"@{one.PlacesBefore}-{one.EndPlacesBefore}+{one.Things}")}"));
            TestReport.Check(made == expected && (told is null || Changed(was, told) == document.ParagraphText(0)), $"{what}: {made}{(made == expected ? "" : $", not {expected}")}");
        }
        DocxParagraphReplaceText Typed(DocxWindowedDocument document, string from, string to, string text) => new(At(document, from), At(document, to) - At(document, from), text);
        DocxPastedTable One(string text) => new([new DocxPastedRow([Pasted(text)])]);
        string two = Table(Row(Cell(P("aa")), Cell(P("bb"))), Row(Cell(P("cc")), Cell(P("dd"))), Row(Cell(P("ee")), Cell(P("ff"))));      // aa|bb|cc|dd|ee|ff
        Check("a column deleted", two, document => Typed(document, "aa", "cc", ""), "0+2: 6+2:");
        Check("typed over a column", two, document => Typed(document, "aa", "cc", "X"), "0+2: 6+2:X");
        Check("Enter over a column", two, document => new DocxParagraphReplaceRange(0, 0, 6, ["", ""]), "0+2: 6+2:/");
        Check("a cell pasted over four", two, document => new DocxPasteTable(0, 0, 9, One("X")), "0+2:X 3+2:X 6+2:X 9+2:X");
        Check("what a cell says already is no change", two, document => new DocxPasteTable(0, 0, 9, One("bb")), "0+2:bb 6+2:bb 9+2:bb");
        Check("rows added by a paste", two, document => new DocxPasteTable(12, 0, 12, new DocxPastedTable([new DocxPastedRow([Pasted("X")]), new DocxPastedRow([Pasted("Y")])])), "12+2:X 17+0:|Y|<");
        Check("a table pasted in a cell's text", two, document => new DocxPasteBlocks(4, 0, 4, [new DocxPastedBlock(null, One("X"))]), "4+0:|X|");
        Check("text over two paragraphs of a cell", Plain, document => new DocxParagraphReplaceText(0, 4, "X"), "0+4:X");
        Check("over a merged cell", Table(Row(Cell(P("aa"), Restart), Cell(P("bb"))), Row(Cell(P("hid"), Away), Cell(P("dd"))), Row(Cell(P("ee")), Cell(P("ff")))), document => Typed(document, "aa", "ee", ""), "0+2: 9+2:");
        string nested = Table(Row(Cell(P("o") + two + P("p")), Cell(P("q"))), Row(Cell(P("r")), Cell(P("s"))));      // o|aa|bb|cc|dd|ee|ff|p|q|r|s
        Check("cells of a table in a cell", nested, document => Typed(document, "aa", "cc", "X"), "2+2: 8+2:X");
        Check("rows added in a table in a cell", nested, document => new DocxPasteTable(At(document, "ee"), 0, At(document, "ee"), new DocxPastedTable([new DocxPastedRow([Pasted("X")]), new DocxPastedRow([Pasted("Y")])])), "14+2:X 19+0:|Y|<");
        Check("a cell with a table in it, between text", nested, document => Typed(document, "o", "r", ""), "0+1: 1+20: 24+1:");
        Check("text of one cell over a whole table in it", nested, document => new DocxParagraphReplaceRange(0, 0, At(document, "p") + 1, ["X"]), "0+1:X 2+2: 5+2: 8+2: 11+2: 14+2: 17+2: 20+1:");
        Check("the same typed", nested, document => new DocxParagraphReplaceText(0, At(document, "p") + 1, "X"), "0+1:X 2+2: 5+2: 8+2: 11+2: 14+2: 17+2: 20+1:");
        string first = Table(Row(Cell(two + P("p")), Cell(P("q"))), Row(Cell(P("r")), Cell(P("s"))));      // aa|bb|cc|dd|ee|ff|p|q|r|s
        // what stands in the text without a length: told with the change, so that a caret beside it in another view follows
        const string sym = "<w:r><w:sym w:font=\"Wingdings\" w:char=\"F04A\"/></w:r>";
        string With(string text, string end) => P(text).Replace("</w:p>", end + "</w:p>");
        string held = Table(Row(Cell(With("", sym)), Cell(With("bb", sym + sym))), Row(Cell(With("cc", sym)), Cell(P("dd"))));      // |bb|cc|dd
        Check("cells that end with symbols, one holding nothing else, deleted", held, document => new DocxParagraphReplaceText(0, 7, ""), "0+0:@0-1+0 1+2:@0-2+0 4+2:@0-1+0 7+2:");
        Check("the same typed over", held, document => new DocxParagraphReplaceText(0, 1, "X"), "0+0:@0-1+0 1+2:X@0-2+0");
        Check("a cell pasted over one that says the same and holds a symbol", held, document => new DocxPasteTable(4, 0, 7, One("cc")), "4+2:cc@0-1+0 7+2:cc");
        Check("rows added behind a cell that ends with a symbol", Table(Row(Cell(With("aa", sym)))), document => new DocxPasteTable(0, 0, 0, new DocxPastedTable([new DocxPastedRow([Pasted("X")]), new DocxPastedRow([Pasted("Y")])])), "0+2:X@0-1+0 2+0:|Y<@1-1+0");
        string twoOfOne = Table(Row(Cell(With("aa", sym + sym) + With("bb", sym + sym)), Cell(P("q"))));      // aa/bb|q
        Check("text over two paragraphs of a cell, from between two symbols to between two", twoOfOne, document => new DocxParagraphReplaceText(2, 3, "X") { PlacesBefore = 1, EndPlacesBefore = 1 }, "2+3:X@1-1+0");
        using (DocxWindowedDocument document = Open(twoOfOne))
        {
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(2, 3, "X") { PlacesBefore = 1, EndPlacesBefore = 1 });
            int symbols = document.BlockXmlForTest(0).Split(["<w:sym "], StringSplitOptions.None).Length - 1;
            TestReport.Check(symbols == 2 && document.ParagraphText(0) == "aaX\aq", $"the two symbols between go, the ones outside stay: {symbols}, {document.ParagraphText(0)}");
        }
        // a copy writes text and HTML: the cells come whole, what has no letter is in neither
        using (DocxWindowedDocument document = Open(Table(Row(Cell(With("", sym)), Cell(With("bb", "<w:r><w:footnoteReference w:id=\"2\"/></w:r>" + sym))), Row(Cell(With("cc", sym)), Cell(P("dd"))))))
        {
            string text = document.SelectionText(0, 0, 0, 7).Replace("\n", "/"), html = document.SelectionHtml(0, 0, 0, 7);
            string shape = string.Concat(System.Text.RegularExpressions.Regex.Matches(html, "</?(?:table|tr|td|sup|img|span|a)\\b|(?<=>)[^<>]+").Select(part => part.Value.Trim('<')));
            TestReport.Check(text == "/bb/cc/dd" && shape == "tabletrtd/tdtdbb/td/trtrtdcc/tdtddd/td/tr/table", $"cells holding symbols and a note's mark copied: {text}, {shape}");
        }
        Check("a cell that begins with a table, which stays", first, document => Typed(document, "p", "r", ""), "0+2: 3+2: 6+2: 9+2: 12+2: 15+2: 18+1: 22+1:");
    }

    /// <summary>Random edits over cells, from the rows they are about and from the whole table: the same bytes, the same caret, all undone.</summary>
    private static void RunRandom(int seed)
    {
        var random = new Random(seed);
        string Uneven(int row) => (random.Next(4)) switch
        {
            0 => Row(Cell(P($"r{row}a"), "<w:gridSpan w:val=\"2\"/>"), Cell(P($"r{row}b") + P("more"))),
            1 => Row(Cell(P($"r{row}a"), random.Next(2) == 0 ? Restart : Away), Cell(P($"r{row}b"), random.Next(2) == 0 ? Restart : Away), Cell(P($"r{row}c"))),
            2 => Row(Cell(P($"r{row}a", Right, Bold)), Cell(P($"r{row}b"), "<w:gridSpan w:val=\"2\"/>")),
            _ => Row(Cell(P($"r{row}a"), Away), Cell(P($"r{row}b")), Cell("<w:p/>")),
        };
        string body = Table([.. Enumerable.Range(0, 60).Select(Uneven)]) + P("after");
        using DocxWindowedDocument byRows = Open(body, name: "cell-selection-rows.docx"), byWhole = Open(body, name: "cell-selection-whole.docx");
        string original = byRows.BlockXmlForTest(0);
        string? wrong = null;
        int made = 0, refused = 0;
        for (int step = 0; step < 300 && wrong is null; step++)
        {
            if (random.Next(5) == 0 && byRows.CanUndo) { byRows.Undo(); byWhole.Undo(); }
            else
            {
                int length = byRows.ParagraphText(0).Length, from = random.Next(length + 1), to = Math.Min(length, from + random.Next(60));
                DocxParagraphEdit edit = random.Next(7) switch
                {
                    0 => new DocxParagraphReplaceRange(from, 0, to, [""]),
                    1 => new DocxParagraphReplaceRange(from, 0, to, ["one", "two"]) { PointIsStart = true },
                    2 => new DocxParagraphFormatRange(from, 0, to, new DocxRunFormat(Bold: random.Next(2) == 0)),
                    4 => new DocxPasteTable(from, 0, random.Next(2) == 0 ? from : to, random.Next(3) == 0 ? DocxPastedCellsTest.Rich : DocxPastedCellsTest.Small),
                    6 => new DocxPasteBlocks(from, 0, to, [new DocxPastedBlock(new DocxPastedParagraph([new DocxPastedRun("s", null)])), new DocxPastedBlock(null, DocxPastedCellsTest.Small)]),
                    3 => new DocxParagraphSetFormat(0, new DocxParagraphFormat { Alignment = "center" }, from, to),
                    _ => new DocxParagraphReplaceText(from, to - from, "k"),
                };
                object Applied(DocxWindowedDocument document, bool whole)
                {
                    DocxWindowedDocument.ReadsAllRowsForTest = whole;
                    string was = document.ParagraphText(0);
                    try
                    {
                        DocxEditOutcome outcome = document.ApplyParagraphEdit(0, edit);
                        if (outcome.TextChanges is { } changes && Changed(was, changes) != document.ParagraphText(0)) wrong ??= $"step {step} ({edit}): the changes told make other text";
                        if (outcome.TextChanges is null && (outcome.IsOfCells || edit is DocxPasteBlocks or DocxPasteTable)) wrong ??= $"step {step} ({edit}): no changes told";
                        return (outcome.Changed, outcome.CaretBlock, outcome.CaretOffset);
                    }
                    catch (DocxEditRefusedException) { return "refused"; }
                    finally { DocxWindowedDocument.ReadsAllRowsForTest = false; }
                }
                object rows = Applied(byRows, false), all = Applied(byWhole, true);
                if (rows is string) refused++; else made++;
                if (!rows.Equals(all)) wrong = $"step {step} ({edit}): {rows} by rows, {all} from the whole";
            }
            string problem = "";
            if (byRows.BlockXmlForTest(0) != byWhole.BlockXmlForTest(0)) wrong ??= $"step {step}: other bytes than from the whole table";
            else if (byRows.HoldsTableRowsForTest && !byRows.TableRowsMatchFreshRead(0, out _) || !byRows.LiveIndexMatchesFreshScan(out problem) || !byRows.LiveTreeMatchesIndex(out problem)) wrong ??= $"step {step}: what is held is not a fresh read's {problem}";
        }
        while (byRows.CanUndo) byRows.Undo();
        TestReport.Check(wrong is null && made > 100 && byRows.BlockXmlForTest(0) == original, $"seed {seed}: random edits over cells by rows as from the whole table ({made} made, {refused} refused) {wrong}");
    }

    /// <summary>Two cells side by side: as many rows read in a table of 100 rows as in one of 20,000.</summary>
    private static void RunRowsRead()
    {
        var read = new List<string>();
        foreach (int rows in new[] { 100, 20000 })
        {
            using DocxWindowedDocument document = Open(Table([.. Enumerable.Range(0, rows).Select(row => Row(Cell(P($"r{row}a")), Cell(P($"r{row}b")), Cell(P($"r{row}c"))))]) + P("after"), name: $"cell-selection-{rows}.docx");
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "w"));      // (the first change after opening reads the table once: NOTES.md)
            int from = At(document, "r50a"), to = At(document, "r50b"), tables = document.TablesReadForTest;
            long before = document.TableRowsReadForTest;
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(from, 0, to, [""]));
            document.Undo();
            document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(from, 0, to, new DocxRunFormat(Bold: true)));
            _ = document.SelectionText(0, from, 0, to);
            document.ApplyParagraphEdit(0, new DocxPasteTable(from, 0, from, DocxPastedCellsTest.Small));
            document.Undo();
            document.ApplyParagraphEdit(0, new DocxPasteTable(from, 0, to, DocxPastedCellsTest.Small));
            read.Add($"{document.TableRowsReadForTest - before} rows, {document.TablesReadForTest - tables} tables");
        }
        using (DocxWindowedDocument document = Open(Table([.. Enumerable.Range(0, 20000).Select(row => Row(Cell(P($"r{row}a")), Cell(P($"r{row}b")), Cell(P($"r{row}c"))))]) + P("after"), name: "cell-selection-column.docx"))
        {
            int from = At(document, "r0b"), to = At(document, "r19999b") + 1;
            var watch = System.Diagnostics.Stopwatch.StartNew();
            int length = document.SelectionHtml(0, from, 0, to).Length;
            double copied = watch.Elapsed.TotalMilliseconds;
            watch.Restart();
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(from, 0, to, [""]));
            double deleted = watch.Elapsed.TotalMilliseconds;
            bool isColumn = Regex.Matches(document.ParagraphText(0), "r\\d+b").Count == 0 && Regex.Matches(document.ParagraphText(0), "r\\d+[ac]").Count == 40000;
            watch.Restart();
            document.Undo();
            double undone = watch.Elapsed.TotalMilliseconds;
            watch.Restart();
            document.ApplyParagraphEdit(0, new DocxPasteTable(from, 0, to, DocxPastedCellsTest.Small));
            double pasted = watch.Elapsed.TotalMilliseconds;
            TestReport.Check(Regex.Matches(document.ParagraphText(0), "r\\d+b").Count == 0, $"two rows pasted over a column of 20,000 cells, again and again, in {pasted:0} ms");
            document.Undo();
            TestReport.Check(isColumn && Regex.Matches(document.ParagraphText(0), "r\\d+b").Count == 20000, $"a column of 20,000 cells emptied and undone (copied in {copied:0} ms, {length} characters; emptied in {deleted:0} ms, undone in {undone:0} ms)");
        }
        TestReport.Check(read[0] == read[1] && read[0].EndsWith(" 0 tables", StringComparison.Ordinal), $"a delete, its undo, a format, a copy and two pastes of two cells of 100 and of 20,000 rows read: {string.Join(" / ", read)}");
    }
}
