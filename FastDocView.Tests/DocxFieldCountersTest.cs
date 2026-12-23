using System.Diagnostics;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The records of counted fields (<see cref="DocxCounterStates"/>): an edit in a document with a caption is local, the numbers after it are told
/// only where they changed, and the counters at every block are what a fresh scan finds.
/// </summary>
public static class DocxFieldCountersTest
{
    private const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"H1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>"
                                  + "<w:style w:type=\"paragraph\" w:styleId=\"H2\"><w:name w:val=\"heading 2\"/><w:pPr><w:outlineLvl w:val=\"1\"/></w:pPr></w:style>";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory }, Sidecar = new() { ForcedMode = WordIndexMode.Sidecar };

    public static void Run()
    {
        TestReport.Step("Docx counted fields: edits stay local, numbers told where they changed");
        RunLocal();
        RunNumbersMoved();
        RunKeptStates();
        RunAtRandom();
        RunEdits();
        RunIndexFile();
        RunCost();
    }

    private static string P(string text, string style = "") => $"<w:p>{(style.Length > 0 ? $"<w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr>" : "")}<w:r><w:t>{text}</w:t></w:r></w:p>";

    private static string Field(string code, string result = "0") => "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> " + System.Net.WebUtility.HtmlEncode(code)
        + $" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>{result}</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static string Counted(string code, string before = "", string after = "", string style = "") =>
        $"<w:p>{(style.Length > 0 ? $"<w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr>" : "")}{(before.Length > 0 ? $"<w:r><w:t xml:space=\"preserve\">{before}</w:t></w:r>" : "")}{Field(code)}{(after.Length > 0 ? $"<w:r><w:t>{after}</w:t></w:r>" : "")}</w:p>";

    private static DocxWindowedDocument Open(string name, string body)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"field-counters-{name}.docx", Styles, body), InMemory);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static string Shown(DocxWindowedDocument document, int block) =>
        System.Net.WebUtility.HtmlDecode(Regex.Replace(document.RenderBlocks(block, 1)[0].Html, "<[^>]*>", ""));

    private static List<int> TakeTold(DocxWindowedDocument document)
    {
        var changed = new List<(int FirstBlock, int BlockCount)>();
        do document.FoldListNumbering(0, changed); while (document.HasListNumberingToFold);
        return changed.SelectMany(range => Enumerable.Range(range.FirstBlock, range.BlockCount)).ToList();
    }

    private static string Told(DocxWindowedDocument document) => string.Join(" ", TakeTold(document));

    private static void CheckIndex(DocxWindowedDocument document, string what)
    {
        bool scan = document.LiveIndexMatchesFreshScan(out string problem);
        bool tree = document.LiveTreeMatchesIndex(out string treeProblem);
        TestReport.Check(scan && tree, $"{what}: the index is what a fresh scan gives. {problem}{treeProblem}");
    }

    /// <summary>One caption near the top: an edit far below it, whatever its paragraph holds, reads the body no more.</summary>
    private static void RunLocal()
    {
        string body = P("first") + Counted("SEQ Figure \\* ARABIC", "Figure ", ": a title") + string.Concat(Enumerable.Range(0, 300).Select(i => P("text " + i)))
                      + P("Head", "H1") + Counted("REF Mark \\h", "see ") + Counted("SEQ Figure \\* ARABIC", "Figure ", ": last") + P("end");
        using DocxWindowedDocument document = Open("local", body);
        int heading = 302, last = document.BlockCount - 2;        // the last block is the section's end: changing that one is a new scan by design
        document.ReplaceBlockXmlForTest(last, P("ends"));        // the first edit makes the live body
        TakeTold(document);
        void Local(string what, Action edit)
        {
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            edit();
            int read = DocxWindowedDocument.WholeRescansForTest - rescans;
            string told = Told(document);
            TestReport.Check(read == 0 && told.Length == 0, $"{what}: the body read again {read} times, told: '{told}'");
        }
        Local("a letter in a heading after a caption", () => document.ReplaceBlockXmlForTest(heading, P("Heads", "H1")));
        Local("a letter beside a reference", () => document.ReplaceBlockXmlForTest(heading + 1, Counted("REF Mark \\h", "sees ")));
        Local("a letter in a caption", () => document.ReplaceBlockXmlForTest(heading + 2, Counted("SEQ Figure \\* ARABIC", "Figure ", ": lasts")));
        Local("a letter in the first caption", () => document.ReplaceBlockXmlForTest(1, Counted("SEQ Figure \\* ARABIC", "Figure ", ": titles")));
        Local("a new heading", () => document.ReplaceBlockXmlForTest(5, P("a", "H1") + P("b", "H2")));
        Local("undone", () => document.Undo());
        Local("made again", () => document.Redo());
        CheckIndex(document, "edits after a caption");
    }

    /// <summary>Which blocks are to be drawn again after an edit moved the numbers: the fields showing another one, no others, up to where all is as before.</summary>
    private static void RunNumbersMoved()
    {
        string body = P("a") + Counted("SEQ A") + P("x") + Counted("SEQ B") + Counted("SEQ A") + P("Head", "H1") + Counted("SEQ A \\r 5") + Counted("SEQ A") + Counted("SEQ B \\s 1")
                      + P("Head", "H1") + Counted("SEQ B") + Counted("SEQ A");
        using DocxWindowedDocument document = Open("moved", body);
        document.ReplaceBlockXmlForTest(2, P("xy"));
        TakeTold(document);
        int rescans = DocxWindowedDocument.WholeRescansForTest;
        document.ReplaceBlockXmlForTest(0, Counted("SEQ A"));
        string told = Told(document);
        TestReport.Check(told == "1 4", "one more A before: the A's up to the one that sets its number: " + told);
        document.ReplaceBlockXmlForTest(2, Counted("SEQ C"));
        told = Told(document);
        TestReport.Check(told == "", "a counter of its own moves no other: " + told);
        document.ReplaceBlockXmlForTest(2, Counted("SEQ B"));
        told = Told(document);
        TestReport.Check(told == "3 8", "one more B: up to the heading that starts it over: " + told);
        document.ReplaceBlockXmlForTest(2, P("x"));
        document.ReplaceBlockXmlForTest(0, P("a"));
        told = Told(document);
        TestReport.Check(new[] { 1, 3, 4, 8 }.All(told.Split(' ').Select(int.Parse).Contains), "two edits before the host asked: all it does not know are told: " + told);
        TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, $"the body is not read again for a counted field ({DocxWindowedDocument.WholeRescansForTest - rescans} times)");
        CheckIndex(document, "numbers moved");
    }

    /// <summary>10,000 captions on 50,000 paragraphs: how far a question walks, and what is asked while the count still waits.</summary>
    private static void RunKeptStates()
    {
        const int Captions = 10_000;
        string body = string.Concat(Enumerable.Range(0, Captions).Select(i => (i == Captions / 2 ? Counted("SEQ Figure \\r 3") : Counted("SEQ Figure")) + P("a") + P("b", i % 10 == 0 ? "H2" : "") + P("c") + P("d")));
        long heapBefore = GC.GetTotalMemory(forceFullCollection: true);
        var opening = Stopwatch.StartNew();
        using DocxWindowedDocument document = Open("many", body);
        Console.WriteLine($"   {Captions} captions on {document.BlockCount} paragraphs opened in {opening.ElapsedMilliseconds} ms, holds {(GC.GetTotalMemory(forceFullCollection: true) - heapBefore) / 1024} KB");
        document.ReplaceBlockXmlForTest(1, P("aa"));
        TakeTold(document);
        long Walked(Action asks) { long before = DocxCounterStates.WalkedForTest; asks(); return DocxCounterStates.WalkedForTest - before; }
        int end = 5 * (Captions - 1);
        Shown(document, end);
        long far = Walked(() => { Shown(document, 5_000); Shown(document, 40_000); Shown(document, 20_000); });
        TestReport.Check(far <= 3 * 2 * DocxCounterStates.Span, $"a state is kept every {DocxCounterStates.Span} fields: three places asked for walk {far}");
        var watch = Stopwatch.StartNew();
        document.ReplaceBlockXmlForTest(6, Counted("SEQ Figure"));
        double edit = watch.Elapsed.TotalMilliseconds;
        string near = "", half = "";
        long asked = Walked(() => near = Shown(document, 10));
        TestReport.Check(near == "4" && asked <= 2 * DocxCounterStates.Span, $"a caption put in at the top: the next one drawn right at once, {asked} fields walked: {near}");
        watch.Restart();
        long whole = Walked(() => half = Shown(document, end));
        double jump = watch.Elapsed.TotalMilliseconds;
        TestReport.Check(half == (3 + Captions / 2 - 1).ToString() && whole <= Captions * 1.2, $"the last one asked for while the count waits is right: {half} ({whole} fields walked, {jump:0.0} ms)");
        document.Undo();
        TakeTold(document);
        document.ReplaceBlockXmlForTest(6, Counted("SEQ Figure"));
        watch.Restart();
        int steps = 0;
        double longest = 0;
        var changed = new List<(int, int)>();
        do { long began = Stopwatch.GetTimestamp(); document.FoldListNumbering(1, changed); longest = Math.Max(longest, (Stopwatch.GetTimestamp() - began) * 1000.0 / Stopwatch.Frequency); steps++; } while (document.HasListNumberingToFold);
        TestReport.Check(changed.Count == Captions / 2 - 2, $"told: the captions up to the one that sets its number: {changed.Count}");
        long after = Walked(() => Shown(document, end));
        TestReport.Check(after <= 2 * DocxCounterStates.Span, $"counted on when idle: the states after the numbers are as before again still hold ({after} fields walked for the last)");
        Console.WriteLine($"   the edit {edit:0.00} ms, the count {watch.Elapsed.TotalMilliseconds:0.0} ms in {steps} steps, the longest {longest:0.0} ms");
        long unmoved = Walked(() => { document.ReplaceBlockXmlForTest(1, P("a", "H1")); Shown(document, end); });
        TestReport.Check(unmoved <= 3 * DocxCounterStates.Span && !document.HasListNumberingToFold, $"a heading put in, no counter starts over at it: the states after it hold ({unmoved} fields walked)");
        CheckIndex(document, "many captions");
    }

    private static readonly string[] Codes = ["SEQ A", "SEQ B", "seq a", "SEQ A \\c", "SEQ B \\r 3", "SEQ A \\s 1", "SEQ B \\s 2", "SEQ A \\h", "AUTONUM", "LISTNUM", "LISTNUM \\l 2", "LISTNUM \\l 1 \\s 4", "PAGE", "SEQ A Mark", "SEQ"];

    /// <summary>Random counted fields, headings and tables, random edits, undo and redo: at every block the counters a fresh scan finds; every block showing another number is told, no other.</summary>
    private static void RunAtRandom()
    {
        for (int seed = 1; seed <= 12; seed++)
        {
            var random = new Random(seed);
            string Paragraph() => random.Next(9) switch
            {
                0 => P("Head", "H1"),
                1 => "<w:p><w:pPr><w:pStyle w:val=\"H2\"/></w:pPr></w:p>",
                2 => Counted(Codes[random.Next(Codes.Length)], style: random.Next(2) == 0 ? "H1" : "H2"),
                3 => P("text"),
                4 => $"<w:p><w:fldSimple w:instr=\"{Codes[random.Next(Codes.Length)]}\"><w:r><w:t>0</w:t></w:r></w:fldSimple></w:p>",
                5 => $"<w:p><w:del w:id=\"1\" w:author=\"a\"><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:delInstrText> SEQ A </w:delInstrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:del>{Field("SEQ A")}</w:p>",
                _ => Counted(Codes[random.Next(Codes.Length)]),
            };
            string Cell(string content) => $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"4680\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc></w:tr>";
            string Block() => random.Next(12) == 0
                ? $"<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid>{Cell(Paragraph() + Paragraph())}{Cell(Paragraph())}</w:tbl>" : Paragraph();
            using DocxWindowedDocument document = Open("random-" + seed, string.Concat(Enumerable.Range(0, 700).Select(_ => Block())) + P("end"));
            document.ReplaceBlockXmlForTest(document.BlockCount - 2, P("ends"));        // not the last: the section's end
            string problem = "";
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            bool isTold = true;
            string read = "";
            string[] before = Texts(document);
            for (int step = 0; step < 40 && problem.Length == 0; step++)
            {
                int at = random.Next(document.BlockCount - 2), blocks = document.BlockCount;
                string what;
                switch (random.Next(5))
                {
                    case 0 when document.CanUndo: what = "undo"; document.Undo(); break;
                    case 1 when document.CanRedo: what = "redo"; document.Redo(); break;
                    default: what = $"block {at}"; document.ReplaceBlockXmlForTest(at, string.Concat(Enumerable.Range(0, random.Next(1, 4)).Select(_ => Block()))); break;
                }
                if (DocxWindowedDocument.WholeRescansForTest > rescans && read.Length == 0) read = $"(first at step {step}, {what})";
                if (!document.LiveIndexMatchesFreshScan(out string scan)) problem = $"step {step}, {what}: {scan}";
                // now and then the host does not ask between two edits: then more may be told, never less
                bool isAsked = random.Next(3) > 0;
                if (!isAsked) { isTold = false; continue; }
                HashSet<int> told = [.. TakeTold(document)];
                string[] now = Texts(document);
                if (isTold && what is not ("undo" or "redo"))
                    for (int block = at + now.Length - blocks + 1; block < now.Length && problem.Length == 0; block++)
                        if ((now[block] != before[block - now.Length + blocks]) != told.Contains(block))
                            problem = $"step {step}, {what}: block {block} '{before[block - now.Length + blocks]}' -> '{now[block]}', told: {told.Contains(block)}, {document.BlockXml(block)}";
                before = now;
                isTold = true;
            }
            TestReport.Check(problem.Length == 0 && DocxWindowedDocument.WholeRescansForTest == rescans, $"counters at random, seed {seed}, the body read again {DocxWindowedDocument.WholeRescansForTest - rescans} times {read}. {problem}");
        }
    }

    private static string[] Texts(DocxWindowedDocument document) => document.RenderBlocks(0, document.BlockCount).Select(block => Regex.Replace(block.Html, "<[^>]*>", "")).ToArray();

    /// <summary>The records in the index file: opened from it, every block shows what the first opening showed.</summary>
    private static void RunIndexFile()
    {
        string body = string.Concat(Enumerable.Range(0, 600).Select(i => i % 7 == 0 ? P("Head", "H1") : Counted(Codes[i % Codes.Length])));
        string path = DocxFormatEditTest.WritePackage("field-counters-file.docx", Styles, body);
        using DocxWindowedDocument first = DocxWindowedDocument.Open(path, Sidecar);
        first.ScanAhead(int.MaxValue);
        string[] shown = Texts(first);
        using DocxWindowedDocument again = DocxWindowedDocument.Open(path, Sidecar);
        TestReport.Check(Texts(again).SequenceEqual(shown) && shown.Count(text => text.Length > 0) > 400, "the counted fields come back from the index file");
        // one of the version before (33: the counters as text at each block): not read, made again
        string cache = Fresh("field-counters-old-index");
        WordIndexPolicy own = new() { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = cache };
        using (DocxWindowedDocument made = DocxWindowedDocument.Open(path, own)) made.ScanAhead(int.MaxValue);
        string[] files = Directory.GetFiles(cache, "*", SearchOption.AllDirectories).Where(file => VersionPlace(File.ReadAllBytes(file)) >= 0).ToArray();
        if (files.Length != 1) { TestReport.Check(false, $"one index file in the cache: {files.Length}"); return; }
        byte[] bytes = File.ReadAllBytes(files[0]);
        int place = VersionPlace(bytes), version = BitConverter.ToInt32(bytes, place);
        BitConverter.GetBytes(version - 1).CopyTo(bytes, place);
        DateTime written = File.GetLastWriteTimeUtc(files[0]);
        File.WriteAllBytes(files[0], bytes);
        File.SetLastWriteTimeUtc(files[0], written);
        string[] after;
        using (DocxWindowedDocument renewed = DocxWindowedDocument.Open(path, own)) { renewed.ScanAhead(int.MaxValue); after = Texts(renewed); }
        int now = File.Exists(files[0]) ? BitConverter.ToInt32(File.ReadAllBytes(files[0]), place) : -1;
        TestReport.Check(after.SequenceEqual(shown) && now == version && version == 34, $"an index of version {version - 1} is made again: version {now}");

        static int VersionPlace(byte[] file)
        {
            byte[] magic = System.Text.Encoding.ASCII.GetBytes("KHWORDIDX");
            return file.Length > 14 && file.Skip(1).Take(magic.Length).SequenceEqual(magic) ? 1 + magic.Length : -1;
        }
    }

    private static string Fresh(string name)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save", name);
        if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        Directory.CreateDirectory(folder);
        return folder;
    }

    /// <summary>
    /// The editor's own edits at random - typing, Enter, join, paste, headings made, removed and changed in level, undo, redo, saves - in a held document and
    /// in one over its file: after each one the index is what a fresh scan gives, a block after the edit that shows another number is in the range the
    /// edit tells, and typing (in headings, captions and paragraphs with a field too) reads the body again 0 times.
    /// </summary>
    private static void RunEdits()
    {
        for (int seed = 1; seed <= 8; seed++)
        {
            bool isBig = seed % 2 == 0;
            var random = new Random(1000 + seed);
            // half of them as w:fldSimple: a paragraph with a w:fldChar field refuses typing as yet (DocxRunEditor; RunLocal puts such a paragraph's new XML in instead)
            string Caption(string code, string text, string after, string style = "") => random.Next(2) == 0 ? Counted(code, text, after, style)
                : $"<w:p>{(style.Length > 0 ? $"<w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr>" : "")}<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r><w:fldSimple w:instr=\" {code} \"><w:r><w:t>0</w:t></w:r></w:fldSimple><w:r><w:t>{after}</w:t></w:r></w:p>";
            string Paragraph(int i) => random.Next(8) switch
            {
                0 => P("Head " + i, "H1"),
                1 => P("Sub " + i, "H2"),
                2 => Caption("SEQ A \\s 1", "Table ", ": title " + i),
                3 => Caption("SEQ B \\r 3", "Set ", " to three"),
                4 => Caption(random.Next(2) == 0 ? "AUTONUM" : "LISTNUM \\l 2", "n ", " auto"),
                5 => Caption("REF Mark \\h", "see ", " there"),
                6 => P("plain text " + i),
                _ => Caption("SEQ Figure \\* ARABIC", "Figure ", ": title " + i, random.Next(4) == 0 ? "H2" : ""),
            };
            string path = DocxFormatEditTest.WritePackage($"field-counters-edits-{seed}.docx", Styles, string.Concat(Enumerable.Range(0, isBig ? 3000 : 250).Select(Paragraph)) + P("end"));
            string cache = Fresh("field-counters-edits-index");
            WordIndexPolicy policy = new() { ForcedMode = isBig ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = isBig, CacheDirectory = cache };
            DocxWindowedDocument Opened(DocxEditHistory? history)
            {
                DocxWindowedDocument opened = DocxWindowedDocument.Open(path, policy);
                if (history is not null) opened.AdoptEditHistory(history);
                opened.ScanAhead(int.MaxValue);
                return opened;
            }
            DocxWindowedDocument document = Opened(null);
            string problem = "", scans = "";
            int refused = 0, refusedForField = 0, saves = 0, made = 0, moved = 0, typedInHeading = 0, typedInField = 0;
            try
            {
                string[] before = Texts(document);
                for (int step = 0; step < 300 && problem.Length == 0; step++)
                {
                    int at = random.Next(document.BlockCount - 3), length = document.ParagraphText(at, keepsCodes: true).Length, kind = random.Next(12), blocks = document.BlockCount;
                    int rescans = DocxWindowedDocument.WholeRescansForTest;
                    string what = $"block {at}";
                    DocxEditOutcome outcome = default;
                    bool isEdit = true;
                    try
                    {
                        switch (kind)
                        {
                            case 0 or 1 or 2: what = "typing in " + what; outcome = document.ApplyParagraphEdit(at, new DocxParagraphReplaceText(random.Next(2) == 0 ? 0 : length, 0, "x")); break;
                            case 3: what = "Enter in " + what; outcome = document.ApplyParagraphEdit(at, new DocxParagraphSplit(0, random.Next(2))); break;
                            case 4: what = "join after " + what; outcome = document.ApplyParagraphEdit(at, new DocxParagraphJoinNext()); break;
                            case 5: what = "paste over " + what; outcome = document.ApplyParagraphEdit(at, new DocxParagraphReplaceRange(random.Next(length + 1), at + 2, 0, ["one", "two", "three"])); break;
                            case 6: what = "paste with headings in " + what; outcome = document.ApplyParagraphEdit(at, new DocxParagraphReplaceRangeFormatted(length, at, length, [new([new("a")]), new([new("Pasted")], "heading 1"), new([new("b")])])); break;
                            case 7: what = "heading made at " + what; outcome = document.ApplyParagraphEdit(at, new DocxParagraphSetStyle(at, random.Next(2) == 0 ? "heading 1" : "heading 2")); break;
                            case 8: what = "headings taken off from " + what; outcome = document.ApplyParagraphEdit(at, new DocxParagraphSetStyle(at + 1, null)); break;
                            case 9 when document.CanUndo: what = "undo"; isEdit = false; document.Undo(); break;
                            case 10 when document.CanRedo: what = "redo"; isEdit = false; document.Redo(); break;
                            case 11 when document.HasEdits && random.Next(3) == 0:
                                document.SaveEdits();
                                DocxEditHistory? history = document.TakeEditHistory();
                                document.Dispose();
                                document = Opened(history);
                                saves++;
                                if (!Texts(document).SequenceEqual(before)) problem = $"step {step}: the numbers after a save are not those before it";
                                continue;
                            default: continue;
                        }
                    }
                    catch (Exception exception) when (exception is DocxEditRefusedException or DocxPlaceOutsideParagraphException) { refused++; if (exception is DocxEditRefusedException { Reason: DocxEditRefusal.Field }) refusedForField++; continue; }
                    made++;
                    if (isEdit && kind <= 2)
                    {
                        string typed = document.BlockXml(at);
                        if (typed.Contains("w:val=\"H1\"") || typed.Contains("w:val=\"H2\"")) typedInHeading++;
                        if (typed.Contains("w:fldSimple")) typedInField++;
                    }
                    int read = DocxWindowedDocument.WholeRescansForTest - rescans;
                    if (read > 0) scans += $" {what} (step {step})";
                    string[] now = Texts(document);
                    if (isEdit)
                    {
                        // the blocks after the edit, from the end back: another text only from where the edit says
                        int delta = now.Length - blocks, editEnd = at + 3 + Math.Max(0, delta);
                        if (outcome.RenumbersFrom is not null) moved++;
                        for (int block = now.Length - 1; block > editEnd && problem.Length == 0; block--)
                            if (now[block] != before[block - delta] && !(outcome.RenumbersFrom <= block)) problem = $"step {step}, {what}: block {block} '{before[block - delta]}' -> '{now[block]}', told from {outcome.RenumbersFrom}";
                        if (kind <= 2 && outcome.RenumbersFrom is not null) problem = $"step {step}, {what}: a letter tells other numbers from {outcome.RenumbersFrom}";
                    }
                    if (problem.Length == 0 && !document.LiveIndexMatchesFreshScan(out string scan)) problem = $"step {step}, {what}: {scan}";
                    before = now;
                }
            }
            finally { document.Dispose(); }
            TestReport.Check(problem.Length == 0 && scans.Length == 0 && made > 60 && moved > 3 && typedInHeading > 3 && typedInField > 3,
                $"edits at random, {(isBig ? "over the file" : "held")}, seed {seed}: {made} made ({moved} moved numbers), typed {typedInHeading} times in a heading, {typedInField} beside a field, {refused} refused ({refusedForField} for a w:fldChar field), {saves} saves; the body read again:{(scans.Length == 0 ? " never" : scans)}. {problem}");
        }
    }

    /// <summary>What the list of counts costs the scan and Find: 10,000 captions, and the same bytes with a field that does not count (no limit checked: read the numbers).</summary>
    private static void RunCost()
    {
        string Body(string name) => string.Concat(Enumerable.Range(0, 10_000).Select(i => Counted(name + " Figure \\* ARABIC", "Figure ", ": title") + P("text of a paragraph") + P("another one", i % 10 == 0 ? "H2" : "") + P("more") + P("and more")));
        string counting = DocxFormatEditTest.WritePackage("field-counters-cost-with.docx", Styles, Body("SEQ")), without = DocxFormatEditTest.WritePackage("field-counters-cost-without.docx", Styles, Body("SEZ"));
        double[] open = [double.MaxValue, double.MaxValue], find = [double.MaxValue, double.MaxValue], held = new double[2];
        int[] hits = new int[2];
        for (int round = 0; round < 7; round++)
            for (int one = 0; one < 2; one++)
            {
                long heap = GC.GetTotalMemory(forceFullCollection: true);
                long began = Stopwatch.GetTimestamp();
                using DocxWindowedDocument document = DocxWindowedDocument.Open(one == 0 ? counting : without, InMemory);
                document.ScanAhead(int.MaxValue);
                open[one] = Math.Min(open[one], (Stopwatch.GetTimestamp() - began) * 1000.0 / Stopwatch.Frequency);
                held[one] = (GC.GetTotalMemory(forceFullCollection: true) - heap) / 1024.0;
                began = Stopwatch.GetTimestamp();
                hits[one] = document.Search("more", WordDocumentSearchOptions.Default, 0, int.MaxValue).HitBlocks.Length;
                find[one] = Math.Min(find[one], (Stopwatch.GetTimestamp() - began) * 1000.0 / Stopwatch.Frequency);
            }
        TestReport.Check(hits[0] == 20_000 && hits[1] == 20_000, $"Find beside counted fields: {hits[0]} and {hits[1]} blocks");
        Console.WriteLine($"   cost of 10,000 counted fields and 1,000 headings among 50,000 blocks (the fastest of 7, counted / not counted): scan {open[0]:0.0} / {open[1]:0.0} ms, held {held[0]:0} / {held[1]:0} KB, Find {find[0]:0.0} / {find[1]:0.0} ms");
    }
}
