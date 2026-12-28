using System.Diagnostics;
using System.Text;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A host that keeps every block it drew, and after each edit, undo and redo throws away only what they tell (<see cref="DocxBlocksChange.Reaches"/>): what it
/// keeps is always what a fresh read gives. The things a refresh of all blocks after the edit used to hide, each alone; where a list counts as before again; and
/// what one Enter costs in a list of 1,000 and of 50,000 items.
/// </summary>
internal static class DocxToldEditTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };

    public static void Run(int paragraphs = 50000)
    {
        TestReport.Step("What an edit tells: the blocks it changed, and which kept ones read otherwise");
        RunNeighbour();
        RunNotes();
        RunCountedFields();
        RunContentsList();
        RunDrawnInNext();
        RunWhereItEnds();
        foreach (int seed in new[] { 1, 2, 3, 20261225 }) RunKept(seed, 400);
        RunEnterCost(paragraphs);
    }

    private static string P(string text, string properties = "", string more = "") => $"<w:p>{(properties.Length > 0 ? $"<w:pPr>{properties}</w:pPr>" : "")}<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>{more}</w:p>";
    private static string Item(string text, int level = 0, int num = 1) => P(text, $"<w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"{num}\"/></w:numPr>");
    private static string Field(string code) => $"<w:fldSimple w:instr=\" {code} \"><w:r><w:t>0</w:t></w:r></w:fldSimple>";
    private const string Border = "<w:pBdr><w:top w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/><w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/></w:pBdr>";

    /// <summary>
    /// Nums 1 and 2 share a list (2 starts its first level at 40), 3 is of the same list with overrides on two levels; 4: level 1 is never restarted (w:lvlRestart 0);
    /// 5: level 2 restarts by the first level alone (w:lvlRestart 1); 6: bullets.
    /// </summary>
    private static string Lists()
    {
        static string Level(int level, string restart = "", string format = "decimal") => $"<w:lvl w:ilvl=\"{level}\"><w:start w:val=\"1\"/><w:numFmt w:val=\"{format}\"/>{restart}<w:lvlText w:val=\""
            + (format == "bullet" ? "-" : string.Concat(Enumerable.Range(1, level + 1).Select(n => $"%{n}."))) + "\"/></w:lvl>";
        static string Num(int id, int list, params (int Level, int Start)[] starts) => $"<w:num w:numId=\"{id}\"><w:abstractNumId w:val=\"{list}\"/>"
            + string.Concat(starts.Select(one => $"<w:lvlOverride w:ilvl=\"{one.Level}\"><w:startOverride w:val=\"{one.Start}\"/></w:lvlOverride>")) + "</w:num>";
        return $"<w:abstractNum w:abstractNumId=\"0\">{Level(0)}{Level(1)}{Level(2)}</w:abstractNum>"
               + $"<w:abstractNum w:abstractNumId=\"1\">{Level(0)}{Level(1, "<w:lvlRestart w:val=\"0\"/>")}{Level(2)}</w:abstractNum>"
               + $"<w:abstractNum w:abstractNumId=\"2\">{Level(0)}{Level(1)}{Level(2, "<w:lvlRestart w:val=\"1\"/>")}</w:abstractNum>"
               + $"<w:abstractNum w:abstractNumId=\"3\">{Level(0, format: "bullet")}{Level(1, format: "bullet")}{Level(2, format: "bullet")}</w:abstractNum>"
               + Num(1, 0) + Num(2, 0, (0, 40)) + Num(3, 0, (0, 7), (1, 5)) + Num(4, 1) + Num(5, 2) + Num(6, 3);
    }

    private static string Write(string name, string body, int notes)
    {
        string path = DocxFormatEditTest.WritePackage(name, "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>", body, Lists());
        if (notes == 0) return path;
        using System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Update);
        void Put(string entry, Func<string, string> with)
        {
            string text = "";
            if (zip.GetEntry(entry) is { } old) { using (var reader = new StreamReader(old.Open())) text = reader.ReadToEnd(); old.Delete(); }
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new UTF8Encoding(false));
            writer.Write(with(text));
        }
        Put("word/footnotes.xml", _ => $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:footnotes {W}><w:footnote w:type=\"separator\" w:id=\"-1\"><w:p/></w:footnote>"
                                       + string.Concat(Enumerable.Range(1, notes).Select(id => $"<w:footnote w:id=\"{id}\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>note {id}</w:t></w:r></w:p></w:footnote>")) + "</w:footnotes>");
        Put("[Content_Types].xml", text => text.Replace("</Types>", "<Override PartName=\"/word/footnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/></Types>"));
        Put("word/_rels/document.xml.rels", text => text.Replace("</Relationships>", "<Relationship Id=\"rId9\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes\" Target=\"footnotes.xml\"/></Relationships>"));
        return path;
    }

    private static DocxWindowedDocument Open(string name, string body, int notes = 0)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(Write(name, body, notes), InMemory);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static string NoteMark(int id) => $"<w:r><w:footnoteReference w:id=\"{id}\"/></w:r>";

    /// <summary>
    /// One edit that adds or takes blocks, its undo and its redo: <paramref name="reached"/> (a block as numbered before the edit) draws otherwise after it and is
    /// told; without <paramref name="without"/>, the part of the telling the case is about, it would be kept as it was.
    /// </summary>
    private static void Check(string what, DocxWindowedDocument document, int block, DocxParagraphEdit edit, int reached, Func<DocxBlocksChange, DocxBlocksChange> without)
    {
        using (document)
        {
            var wrong = new List<string>();
            WordDocumentBlockHtml[] before = DocxUndoRangeTest.Drawn(document);
            DocxEditOutcome outcome = document.ApplyParagraphEdit(block, edit);
            Look("the edit", before, outcome.Told, reached);
            WordDocumentBlockHtml[] edited = DocxUndoRangeTest.Drawn(document);
            int moved = reached > block ? reached + edited.Length - before.Length : reached;
            document.Undo(out DocxUndoneChange? undone);
            Look("its undo", edited, undone!.Blocks, moved);
            WordDocumentBlockHtml[] back = DocxUndoRangeTest.Drawn(document);
            document.Redo(out DocxUndoneChange? redone);
            Look("its redo", back, redone!.Blocks, reached);
            TestReport.Check(wrong.Count == 0, $"{what}: told by the edit ({string.Join(" ", outcome.Told)}), its undo and its redo {string.Join("; ", wrong)}");

            void Look(string step, WordDocumentBlockHtml[] was, DocxBlocksChange[] told, int at)
            {
                WordDocumentBlockHtml[] now = DocxUndoRangeTest.Drawn(document);
                int then = at > block ? at + now.Length - was.Length : at;
                if (now.Length == was.Length) wrong.Add($"{step} kept the number of blocks: nothing was tested");
                if (DocxUndoRangeTest.Text(was[at]) == DocxUndoRangeTest.Text(now[then])) wrong.Add($"{step}: block {at} draws as before, nothing was tested");
                if (DocxUndoRangeTest.Difference(DocxUndoRangeTest.Followed(was, told), now) is { } untold) wrong.Add($"{step}: {untold}, told {string.Join(" ", told)}");
                if (DocxUndoRangeTest.Difference(DocxUndoRangeTest.Followed(was, told.Select(without).ToArray()), now) is null) wrong.Add($"{step}: right without this part of it too, nothing was tested");
            }
        }
    }

    /// <summary>A plain paragraph between two in the same border joined to the first: the one after it stands under a border like its own now.</summary>
    private static void RunNeighbour() =>
        Check("the paragraph beside a join", Open("told-neighbour.docx", P("zero") + P("one", Border) + P("two") + P("three", Border) + P("four") + P("five")), 1, new DocxParagraphJoinNext(), 3,
              told => new DocxBlocksChange(told.First, told.OldLast - 1, told.NewLast - 1));

    private static void RunNotes() =>
        Check("the numbers of the notes after one deleted with its paragraph", Open("told-notes.docx", string.Concat(Enumerable.Range(0, 12).Select(i => P($"text {i}", "", i % 3 == 1 ? NoteMark(i / 3 + 1) : ""))), 4),
              3, new DocxParagraphReplaceRange(1, 5, 1, [""]), 7, told => told with { NotesFrom = null });

    /// <summary>A heading that starts a sequence over (SEQ \s 1) deleted. (The field of a paragraph deleted whole is kept by the editor: a count does not go down that way.)</summary>
    private static void RunCountedFields() =>
        Check("the counted fields after a heading that starts them over, deleted", Open("told-counted.docx", string.Concat(Enumerable.Range(0, 12).Select(i => P($"text {i} ", i == 4 ? "<w:pStyle w:val=\"Heading1\"/>" : "", i % 3 == 1 && i != 4 ? Field("SEQ Figure \\s 1") : "")))),
              3, new DocxParagraphReplaceRange(1, 5, 1, [""]), 7, told => told with { Counted = null });

    /// <summary>A contents list at the top over a heading after the edit: the block its line gives the page of has another number, though the field stands before the edit.</summary>
    private static void RunContentsList()
    {
        string body = P("contents ", "", "<w:fldSimple w:instr=\" TOC \\o &quot;1-1&quot; \"/>") + string.Concat(Enumerable.Range(1, 8).Select(i => P($"text {i}"))) + P("there", "<w:pStyle w:val=\"Heading1\"/>") + P("end");
        using DocxWindowedDocument document = Open("told-contents.docx", body);
        var wrong = new List<string>();
        WordDocumentBlockHtml[] was = DocxUndoRangeTest.Drawn(document);
        DocxEditOutcome outcome = document.ApplyParagraphEdit(4, new DocxParagraphSplit(0, 2));
        Look("the edit", outcome.Told);
        document.Undo(out DocxUndoneChange? undone);
        Look("its undo", undone!.Blocks);
        document.Redo(out DocxUndoneChange? redone);
        Look("its redo", redone!.Blocks);
        TestReport.Check(wrong.Count == 0, $"the block a contents line points at, the list before the edit: read again after it ({string.Join(" ", outcome.Told)}), its undo and its redo {string.Join("; ", wrong)}");

        void Look(string step, DocxBlocksChange[] told)
        {
            WordDocumentBlockHtml[] now = DocxUndoRangeTest.Drawn(document);
            if (DocxUndoRangeTest.Text(was[0]) == DocxUndoRangeTest.Text(now[0])) wrong.Add($"{step}: the contents list draws as before, nothing was tested: {was[0].Html}");
            if (DocxUndoRangeTest.Difference(DocxUndoRangeTest.Followed(was, told), now) is { } untold) wrong.Add($"{step}: {untold}");
            if (DocxUndoRangeTest.Difference(DocxUndoRangeTest.Followed(was.Select(block => block with { ReadsOtherBlocks = false }), told), now) is null) wrong.Add($"{step}: right without the block's mark too, nothing was tested");
            was = now;
        }
    }

    /// <summary>
    /// Letters drawn in the paragraph after theirs (a drop cap, a deleted mark, two deleted marks in a row): typed, replaced alone and by a Replace All, undone and
    /// redone, that paragraph is told; where the replace changed far fewer blocks than its range, no others.
    /// </summary>
    private static void RunDrawnInNext()
    {
        const string Frame = "<w:framePr w:dropCap=\"drop\" w:lines=\"3\" w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"text\"/>";
        static string Deleted(int id) => $"<w:rPr><w:del w:id=\"{id}\" w:author=\"a\"/></w:rPr>";
        // 3: a drop cap over 4; 7: a deleted mark over 8; 10 and 11: two over 12, 16 and 17 over 18
        string body = P("zero") + P("one") + P("two") + P("D", Frame) + P("rop cap") + P("five") + P("six") + P("cut", Deleted(901)) + P("eight") + P("nine")
                      + P("first cut", Deleted(902)) + P("second", Deleted(903)) + P("twelve") + P("thirteen") + P("fourteen") + P("fifteen") + P("sixteen", Deleted(904)) + P("mark", Deleted(905)) + P("eighteen") + P("nineteen");
        foreach ((string what, int noted) in new[] { ("a drop cap", 3), ("a paragraph with a deleted mark", 7), ("the first of two such", 10) })
        {
            using DocxWindowedDocument document = Open("told-drawn-in-next.docx", body);
            document.ApplyParagraphEdit(noted, new DocxParagraphInsertNote(1, WordDocumentNoteKind.Footnote));
            WordDocumentBlockHtml[] was = DocxUndoRangeTest.Drawn(document);
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphInsertNote(1, WordDocumentNoteKind.Footnote));
            WordDocumentBlockHtml[] now = DocxUndoRangeTest.Drawn(document);
            string? untold = DocxUndoRangeTest.Difference(DocxUndoRangeTest.Followed(was, outcome.Told), now);
            TestReport.Check(untold is null && now.Count(block => block.Html.Contains("data-note-number=\"2\"")) == 1, $"a note put in before {what} that holds one: the paragraph that draws its number is told {untold}");
        }
        DocxParagraphEdit Replace(string text, int to) => new DocxParagraphReplacePlain(0, to, int.MaxValue, new DocxPlainFind(text, true, false), new DocxReplaceText("E", false, false));
        foreach ((string what, int block, DocxParagraphEdit edit, int drawnIn, int[]? blocks) in new (string, int, DocxParagraphEdit, int, int[]?)[]
        {
            ("a drop cap's letter replaced", 3, Replace("D", 3), 4, null),
            ("a drop cap's letter replaced, the range longer", 0, Replace("D", 19), 4, null),
            ("the text of a paragraph with a deleted mark replaced", 7, Replace("cut", 7), 8, null),
            ("Replace All over two of them", 0, Replace("cut", 19), 12, [7, 8, 10, 12]),
            ("Replace All in the second of two deleted marks", 0, Replace("mark", 19), 18, null),
            ("a letter typed in the first of two deleted marks", 10, new DocxParagraphReplaceText(0, 0, "x"), 12, null),
            ("a letter typed in the second of them", 11, new DocxParagraphReplaceText(0, 0, "x"), 12, null),
        })
        {
            using DocxWindowedDocument document = Open("told-drawn-in-next.docx", body);
            var wrong = new List<string>();
            WordDocumentBlockHtml[] was = DocxUndoRangeTest.Drawn(document);
            DocxEditOutcome outcome = document.ApplyParagraphEdit(block, edit);
            Look("the edit", outcome.Told);
            document.Undo(out DocxUndoneChange? undone);
            Look("its undo", undone!.Blocks);
            document.Redo(out DocxUndoneChange? redone);
            Look("its redo", redone!.Blocks);
            TestReport.Check(wrong.Count == 0, $"{what}: the paragraph that draws it is told ({string.Join(" ", outcome.Told)}), by its undo and its redo too {string.Join("; ", wrong)}");

            void Look(string step, DocxBlocksChange[] told)
            {
                WordDocumentBlockHtml[] now = DocxUndoRangeTest.Drawn(document);
                if (DocxUndoRangeTest.Text(was[drawnIn]) == DocxUndoRangeTest.Text(now[drawnIn])) wrong.Add($"{step}: block {drawnIn} draws as before, nothing was tested");
                if (DocxUndoRangeTest.Difference(DocxUndoRangeTest.Followed(was, told), now) is { } untold) wrong.Add($"{step}: {untold}, told {string.Join(" ", told)}");
                if (blocks is not null && !(told is [{ ChangedBlocks: { } only }] && only.SequenceEqual(blocks))) wrong.Add($"{step}: told {string.Join(" ", told)}, not blocks {string.Join(",", blocks)}");
                was = now;
            }
        }
    }

    /// <summary>An Enter in an item of the second level: told up to the next item of the first level, near or many stretches of the index away, and no further.</summary>
    private static void RunWhereItEnds()
    {
        foreach (int between in new[] { 3, 6000 })
        {
            const int At = 2;
            string body = Item("first") + string.Concat(Enumerable.Range(0, between).Select(i => Item($"second level {i} with some words after it", 1))) + Item("next of the first") + Item("under it", 1) + Item("and one", 1) + Item("last");
            using DocxWindowedDocument document = Open($"told-end-{between}.docx", body);
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "o"));
            WordDocumentBlockHtml[] before = DocxUndoRangeTest.Drawn(document);
            int spans = DocxCompactBlockTable.ListSpansReadForTest;
            DocxEditOutcome outcome = document.ApplyParagraphEdit(At, new DocxParagraphSplit(0, 3));
            spans = DocxCompactBlockTable.ListSpansReadForTest - spans;
            // (the item that restarts the level is at 1 + between, one further now; from after it on all count as before)
            DocxListRenumbered expected = new(0, 1 << 1, At + 2, 1 + between + 1 + 1);
            string? wrong = DocxUndoRangeTest.Difference(DocxUndoRangeTest.Followed(before, outcome.Told), DocxUndoRangeTest.Drawn(document));
            TestReport.Check(outcome.Told is [{ First: At, OldLast: At, NewLast: At + 1, NotesFrom: null, RenumbersFrom: null, Renumbered: [var one] }] && one == expected && wrong is null && spans <= 2,
                             $"an Enter in a second level of {between} items: told {string.Join(" ", outcome.Told)}, expected {expected}; {spans} list spans read {wrong}");
        }
    }

    /// <summary>
    /// Random edits, undos and redos in a document of six nums over four lists, tables, notes, counted fields, references to numbers, texts and pages: after each,
    /// what was kept is what a fresh read gives. Some blocks are not drawn (as in a window), and are drawn later.
    /// </summary>
    private static void RunKept(int seed, int steps)
    {
        var random = new Random(seed);
        var body = new StringBuilder();
        int notes = 0;
        const int Blocks = 220;
        for (int i = 0; i < Blocks; i++)
            body.Append(random.Next(20) switch
            {
                < 10 => Item($"item {i}", random.Next(3), 1 + random.Next(6)),
                10 => P($"text {i} ", "", NoteMark(++notes)),
                11 => P($"figure {i} ", "", Field("SEQ Figure")),
                12 => P($"see {i} ", "", Field($"REF mark{random.Next(6)} {(random.Next(2) == 0 ? "\\\\w" : "\\\\r")}").Replace("\\\\", "\\")),
                13 => P($"page {i} ", "", Field($"PAGEREF mark{random.Next(6)}")),
                14 => P($"part {i}", "<w:pStyle w:val=\"Heading1\"/>"),
                15 => P($"bordered {i}", Border),
                16 => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc>{Item($"cell {i}", random.Next(2), 1 + random.Next(5))}{P("cell")}</w:tc></w:tr></w:tbl>",
                _ => P($"text {i}"),
            });
        for (int mark = 0; mark < 6; mark++)
            body.Append($"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{mark % 3}\"/><w:numId w:val=\"{1 + mark % 5}\"/></w:numPr></w:pPr><w:bookmarkStart w:id=\"{mark}\" w:name=\"mark{mark}\"/><w:r><w:t>marked {mark}</w:t></w:r><w:bookmarkEnd w:id=\"{mark}\"/></w:p>").Append(Item($"after {mark}", mark % 2));
        using DocxWindowedDocument document = Open($"told-kept-{seed}.docx", body.ToString(), Math.Max(1, notes));
        List<WordDocumentBlockHtml?> kept = DocxUndoRangeTest.Drawn(document).ToList<WordDocumentBlockHtml?>();
        int made = 0, refused = 0;
        long keptBlocks = 0, allBlocks = 0;
        string? wrong = null;
        for (int step = 0; step < steps && wrong is null; step++)
        {
            int choice = random.Next(10), block = random.Next(document.BlockCount);
            DocxBlocksChange[] told = [];
            string what;
            if (choice < 6)
            {
                int end = Math.Min(document.BlockCount - 1, block + random.Next(6));
                DocxParagraphEdit edit = random.Next(13) switch
                {
                    0 or 1 or 2 => new DocxParagraphSplit(0, random.Next(4)),
                    3 => new DocxParagraphJoinNext(),
                    4 or 5 => new DocxParagraphReplaceRange(1, end, 1, Enumerable.Range(0, 1 + random.Next(4)).Select(line => $"line {line}").ToArray()),
                    6 => new DocxParagraphReplaceText(0, 0, "typed "),
                    7 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { List = random.Next(2) == 0 ? "none" : "number:decimal:%1." }),
                    8 => new DocxParagraphSetFormat(end, new DocxParagraphFormat { IndentSteps = random.Next(2) == 0 ? 1 : -1 }),
                    9 => new DocxParagraphInsertNote(1),
                    10 => new DocxParagraphSetStyle(end, random.Next(2) == 0 ? "heading 1" : "Normal"),
                    11 => new DocxInsertTable(1, 2, 2),
                    _ => new DocxParagraphSort(end),
                };
                what = $"{edit.GetType().Name} at {block} to {end}";
                try { told = document.ApplyParagraphEdit(block, edit).Told; }
                catch (Exception exception) when (exception is DocxEditRefusedException or ArgumentException or DocxPlaceOutsideParagraphException) { refused++; continue; }
            }
            else
            {
                bool undo = choice < 9;
                what = undo ? "undo" : "redo";
                if (undo ? !document.CanUndo : !document.CanRedo) continue;
                DocxUndoneChange? change;
                if (undo) document.Undo(out change); else document.Redo(out change);
                told = change?.Blocks ?? [];
            }
            made++;
            kept = DocxUndoRangeTest.Followed(kept, told).ToList();
            WordDocumentBlockHtml[] fresh = DocxUndoRangeTest.Drawn(document);
            if (DocxUndoRangeTest.Difference(kept.ToArray(), fresh) is { } difference) { wrong = $"step {step}, {what}: {difference}; told {string.Join(" ", told)}"; break; }
            keptBlocks += kept.Count(one => one is not null);
            allBlocks += kept.Count;
            // some of what went is drawn again, the rest later
            for (int i = 0; i < kept.Count; i++) if (kept[i] is null && random.Next(4) > 0) kept[i] = fresh[i];
        }
        TestReport.Check(wrong is null && made > steps / 3, $"what is kept is what a fresh read gives, {made} edits, undos and redos ({refused} refused, seed {seed}): {100.0 * keptBlocks / Math.Max(1, allBlocks):0} % of the blocks kept by each {wrong}");
    }

    /// <summary>
    /// One Enter near the top of a list where every paragraph is an item, every tenth one plain: the blocks told and those a window's cache reads again are the same
    /// in a short and in a long document, and so is what is read for it.
    /// </summary>
    private static void RunEnterCost(int paragraphs)
    {
        const int Shown = 300, At = 21;
        var costs = new List<(int Paragraphs, string Told, int ReadAgain, int Spans, long Bytes, double Milliseconds)>();
        foreach (int count in new[] { 1000, paragraphs })
        {
            using DocxWindowedDocument document = Open($"told-cost-{count}.docx", string.Concat(Enumerable.Range(0, count).Select(i => i % 10 == 9 ? P($"plain paragraph {i % 1000:000}") : Item($"item {i % 1000:000} with some ordinary words to fill the line"))));
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "o"));
            document.ApplyParagraphEdit(At, new DocxParagraphSplit(0, 3));
            document.Undo();                                                                        // (everything made once)
            WordDocumentBlockHtml[] drawn = document.RenderBlocks(0, Shown).ToArray();
            int spans = DocxCompactBlockTable.ListSpansReadForTest;
            long bytes = DocxCompactBlockTable.FedBytesForTest;
            var watch = Stopwatch.StartNew();
            DocxEditOutcome outcome = document.ApplyParagraphEdit(At, new DocxParagraphSplit(0, 3));
            double milliseconds = watch.Elapsed.TotalMilliseconds;
            WordDocumentBlockHtml?[] kept = DocxUndoRangeTest.Followed(drawn, outcome.Told);
            DocxBlocksChange told = outcome.Told[0];
            costs.Add((count, $"{told.First}-{told.OldLast}>{told.NewLast}, {outcome.Told.Length} change, {told.Renumbered?.Length} list", kept.Count(one => one is null),
                       DocxCompactBlockTable.ListSpansReadForTest - spans, DocxCompactBlockTable.FedBytesForTest - bytes, milliseconds));
            // the plain ones and the items before it stay: the items after it alone are read again
            int items = Enumerable.Range(At + 1, Shown - At - 1).Count(i => i % 10 != 9);
            TestReport.Check(kept.Count(one => one is null) == items + 2 && DocxUndoRangeTest.Difference(kept, document.RenderBlocks(0, Shown + 1).ToArray()) is null,
                             $"an Enter in {count:N0} paragraphs: of {Shown} blocks drawn {kept.Count(one => one is null)} go, the two made and the {items} items after them");
        }
        TestReport.Check(costs[0].Told == costs[1].Told && costs[0].ReadAgain == costs[1].ReadAgain && costs.All(cost => cost.Spans <= 2) && costs[1].Bytes <= 2 * Math.Max(costs[0].Bytes, 1 << 20),
                         $"one Enter: {string.Join("; ", costs.Select(cost => $"{cost.Paragraphs:N0} paragraphs: told {cost.Told}, {cost.ReadAgain} drawn blocks read again, {cost.Spans} list spans and {cost.Bytes / 1024:N0} KB read, {cost.Milliseconds:0.0} ms"))}");
    }
}
