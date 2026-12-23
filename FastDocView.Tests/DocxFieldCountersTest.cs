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
        RunIndexFile();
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
        int heading = 302, last = document.BlockCount - 1;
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

    private static readonly string[] Codes = ["SEQ A", "SEQ B", "seq a", "SEQ A \\c", "SEQ B \\r 3", "SEQ A \\s 1", "SEQ B \\s 2", "SEQ A \\h", "AUTONUM", "LISTNUM", "LISTNUM \\l 2", "LISTNUM \\l 1 \\s 4", "PAGE"];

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
            document.ReplaceBlockXmlForTest(document.BlockCount - 1, P("ends"));
            string problem = "";
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            bool isTold = true;
            string read = "";
            string[] before = Texts(document);
            for (int step = 0; step < 40 && problem.Length == 0; step++)
            {
                int at = random.Next(document.BlockCount - 1), blocks = document.BlockCount;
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
    }
}
