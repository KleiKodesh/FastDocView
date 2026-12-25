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
        RunReferences();
        RunInNotes(1_000);
        RunInNotes(50_000);
        RunRecords();
        RunWordCases();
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

    /// <summary>A host that keeps the blocks it drew and reads again those a change names, no others.</summary>
    private sealed class Host(DocxWindowedDocument document)
    {
        private WordDocumentBlockHtml[] _drawn = DocxUndoRangeTest.Drawn(document);

        public string[] Texts => [.. _drawn.Select(TextOf)];

        /// <summary>A kept block that reads otherwise now: never.</summary>
        public string? Untold { get; private set; }

        /// <summary>The blocks beside the change that are read again.</summary>
        public List<int> Follow(DocxBlocksChange[] told)
        {
            WordDocumentBlockHtml?[] kept = DocxUndoRangeTest.Followed(_drawn, told);
            _drawn = DocxUndoRangeTest.Drawn(document);
            if (DocxUndoRangeTest.Difference(kept, _drawn) is { } untold) Untold ??= $"{untold}, told {string.Join(" ", told)}";
            if (told.Any(change => change.IsWhole || change.RenumbersFrom is not null)) Untold ??= $"more told than counted fields: {string.Join(" ", told)}";
            return Enumerable.Range(0, kept.Length).Where(block => kept[block] is null && !told.Any(change => block >= change.First && block <= change.NewLast)).ToList();
        }

        /// <summary>Of those, the ones read again for a counter's number.</summary>
        public string Counted(DocxBlocksChange[] told) => string.Join(" ", Follow(told).Where(block => _drawn[block].ShowsCounter && told.Any(change => change.Counted is { } counted && block >= counted.First && block < counted.End)));

        public DocxBlocksChange[] Undo() { document.Undo(out DocxUndoneChange? undone); return undone?.Blocks ?? []; }
        public DocxBlocksChange[] Redo() { document.Redo(out DocxUndoneChange? redone); return redone?.Blocks ?? []; }
    }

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
        var host = new Host(document);
        void Local(string what, Func<DocxBlocksChange[]> edit)
        {
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            DocxBlocksChange[] change = edit();
            int read = DocxWindowedDocument.WholeRescansForTest - rescans;
            string told = host.Counted(change);
            TestReport.Check(read == 0 && told.Length == 0 && change.All(one => one.Counted is null) && host.Untold is null, $"{what}: the body read again {read} times, told: '{told}' {host.Untold}");
        }
        Local("a letter in a heading after a caption", () => document.ReplaceBlockXmlForTest(heading, P("Heads", "H1")));
        Local("a letter beside a reference", () => document.ReplaceBlockXmlForTest(heading + 1, Counted("REF Mark \\h", "sees ")));
        Local("a letter in a caption", () => document.ReplaceBlockXmlForTest(heading + 2, Counted("SEQ Figure \\* ARABIC", "Figure ", ": lasts")));
        Local("a letter in the first caption", () => document.ReplaceBlockXmlForTest(1, Counted("SEQ Figure \\* ARABIC", "Figure ", ": titles")));
        Local("a new heading", () => document.ReplaceBlockXmlForTest(5, P("a", "H1") + P("b", "H2")));
        Local("undone", host.Undo);
        Local("made again", host.Redo);
        CheckIndex(document, "edits after a caption");
    }

    /// <summary>Which blocks are to be drawn again after an edit moved the numbers: the counted fields from the first that shows another one to the last, none after it.</summary>
    private static void RunNumbersMoved()
    {
        string body = P("a") + Counted("SEQ A") + P("x") + Counted("SEQ B") + Counted("SEQ A") + P("Head", "H1") + Counted("SEQ A \\r 5") + Counted("SEQ A") + Counted("SEQ B \\s 1")
                      + P("Head", "H1") + Counted("SEQ B") + Counted("SEQ A");
        using DocxWindowedDocument document = Open("moved", body);
        document.ReplaceBlockXmlForTest(2, P("xy"));
        var host = new Host(document);
        int rescans = DocxWindowedDocument.WholeRescansForTest;
        string told = host.Counted(document.ReplaceBlockXmlForTest(0, Counted("SEQ A")));
        TestReport.Check(told == "1 3 4", "one more A before: the A's up to the one that sets its number: " + told);
        told = host.Counted(document.ReplaceBlockXmlForTest(2, Counted("SEQ C")));
        TestReport.Check(told == "", "a counter of its own moves no other: " + told);
        told = host.Counted(document.ReplaceBlockXmlForTest(2, Counted("SEQ B")));
        TestReport.Check(told == "3", "one more B: up to the one after a heading, which starts over: " + told);
        var both = new List<DocxBlocksChange>();
        foreach (DocxBlocksChange change in document.ReplaceBlockXmlForTest(2, P("x")).Concat(document.ReplaceBlockXmlForTest(0, P("a")))) DocxBlocksChange.Add(both, change);
        told = host.Counted(both.ToArray());
        TestReport.Check(told == "3 4" && host.Untold is null, $"two edits told as one, blocks 0 to 2: what both moved: {told} ({string.Join(" ", both)}) {host.Untold}");
        TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, $"the body is not read again for a counted field ({DocxWindowedDocument.WholeRescansForTest - rescans} times)");
        CheckIndex(document, "numbers moved");
    }

    private static string Marked(string name, string content, int id = 1) => $"<w:p><w:bookmarkStart w:id=\"{id}\" w:name=\"{name}\"/>{content}<w:bookmarkEnd w:id=\"{id}\"/><w:r><w:t>: title</w:t></w:r></w:p>";
    private static string Run(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    /// <summary>References to a caption show its counted number, not the saved one, and are told when it moves - above the edit too, and no other references.</summary>
    private static void RunReferences()
    {
        RunAtBookmark();
        string body = Counted("REF Fig \\h", "see ") + P("a") + Counted("REF Other") + Counted("SEQ Figure", "Figure ") + Marked("Other", Run("Figure ") + Field("SEQ Figure")) + P("b")
                      + Marked("Fig", Run("Figure ") + "<w:fldSimple w:instr=\"SEQ Figure\"><w:r><w:t>0</w:t></w:r></w:fldSimple>") + Counted("REF Fig") + Counted("Fig")
                      + Marked("Round", Run("a ") + Field("REF Round", "saved")) + Counted("REF Round") + Marked("Outer", Field("REF Fig")) + Counted("REF Outer") + Counted("REF Fig \\p") + P("end");
        using DocxWindowedDocument document = Open("references", body);
        string All() => string.Join(" | ", new[] { 0, 2, 7, 8, 10, 12 }.Select(block => Shown(document, block)));
        TestReport.Check(All() == "see Figure 3 | Figure 2 | Figure 3 | Figure 3 | a a saved | Figure 3", "references show the counted numbers: " + All());
        int hits = document.Search("Figure 3", WordDocumentSearchOptions.Default, 0, int.MaxValue).HitBlocks.Length;
        TestReport.Check(hits == 6, $"Find finds the shown numbers in the references: {hits} blocks");
        document.ReplaceBlockXmlForTest(1, P("aa"));
        var host = new Host(document);
        List<int> told = host.Follow(document.ReplaceBlockXmlForTest(5, Counted("SEQ Figure")));
        TestReport.Check(new[] { 0, 6, 7, 8, 11 }.All(told.Contains) && !told.Contains(3) && !told.Contains(14) && host.Untold is null, "a caption put in before one: it, and the references to it, above too: " + string.Join(" ", told));
        TestReport.Check(All() == "see Figure 4 | Figure 2 | Figure 4 | Figure 4 | a a saved | Figure 4", "they show the new number: " + All());
        told = host.Follow(document.ReplaceBlockXmlForTest(4, Marked("Other", Run("Figure ") + Field("SEQ Figure \\r 9"))));
        TestReport.Check(told.Contains(2) && Shown(document, 2) == "Figure 9", $"the caption itself given another number: its reference is told ({string.Join(" ", told)}, {Shown(document, 2)})");
        string none = host.Counted(document.ReplaceBlockXmlForTest(1, Counted("SEQ Label")));
        TestReport.Check(none.Length == 0 && Shown(document, 1) == "1", $"a label no other field has moves none: '{none}'");
        host.Follow(document.ReplaceBlockXmlForTest(5, Counted("SEQ Label")));
        TestReport.Check(Shown(document, 5) == "2", $"the next one of it counts on: {Shown(document, 5)}");
        told = host.Follow(document.ReplaceBlockXmlForTest(1, P("a")));
        TestReport.Check(Shown(document, 5) == "1" && told.Contains(5) && host.Untold is null, "and is told when the first one goes: " + Shown(document, 5));
        CheckIndex(document, "references");
    }

    /// <summary>A counter shown at a bookmark, above the only field that counts it: told when that one goes, comes back and goes again, by a key, over blocks and in a paragraph's place.</summary>
    private static void RunAtBookmark()
    {
        string body = Counted("SEQ A M1", "see ") + P("a") + P("b") + Counted("SEQ A", "cap ") + Marked("M1", Run("here")) + P("end");
        foreach ((string what, int block, DocxParagraphEdit edit) in new (string, int, DocxParagraphEdit)[]
                 {
                     ("its number deleted by a key", 3, new DocxParagraphReplaceText(4, 1, "")),
                     ("typed over blocks with it", 2, new DocxParagraphReplaceRange(0, 3, 5, ["x"])),
                 })
        {
            using DocxWindowedDocument document = Open("at-bookmark", body);
            var host = new Host(document);
            string before = Shown(document, 0);
            host.Follow(document.ApplyParagraphEdit(block, edit).Told);
            string gone = Shown(document, 0);
            List<int> undone = host.Follow(host.Undo()), redone = host.Follow(host.Redo());
            TestReport.Check(before == "see 1" && gone == "see 0" && host.Untold is null && undone.Contains(0) && redone.Contains(0), $"SEQ A M1, the only SEQ A {what}: {before}, {gone}; {host.Untold}");
            CheckIndex(document, "a counter at a bookmark");
        }
        using DocxWindowedDocument letters = Open("at-bookmark-letters", body);
        var kept = new Host(letters);
        List<int> told = kept.Follow(letters.ApplyParagraphEdit(3, new DocxParagraphReplaceText(0, 0, "x")).Told);
        TestReport.Check(told.Count == 0 && kept.Untold is null, "a letter in the caption moves no number: nothing else is read again: " + string.Join(" ", told));
    }

    /// <summary>
    /// A REF and a counter at a bookmark in footnotes: a caption put in before the one they name is told as read elsewhere, and the notes a host keeps say
    /// whether they read the body. Read again after it: those notes, no other, however long the document.
    /// </summary>
    private static void RunInNotes(int paragraphs)
    {
        const int notes = 100;
        static string Note(int id, string content) => $"<w:footnote w:id=\"{id}\"><w:p>{content}</w:p></w:footnote>";
        string Refers(int id) => $"<w:p>{Run("text")}<w:r><w:footnoteReference w:id=\"{id + 2}\"/></w:r></w:p>";
        string body = P("start") + Marked("Fig", Run("Figure ") + Field("SEQ Figure")) + string.Concat(Enumerable.Range(0, notes).Select(Refers))
                      + string.Concat(Enumerable.Repeat(P("text of a paragraph"), paragraphs));
        string texts = string.Concat(Enumerable.Range(0, notes).Select(i => Note(i + 2, i == 3 ? Run("see ") + Field("REF Fig \\h") : i == 7 ? Run("at ") + Field("SEQ Figure Fig") : Run("own note"))));
        string path = DocxHeadersFootersTest.WritePackage($"counters-in-notes-{paragraphs}", body,
            [("rIdN", "word/footnotes.xml", $"<?xml version=\"1.0\"?><w:footnotes xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{texts}</w:footnotes>", [])], null);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        WordDocumentNoteHtml[] kept = [.. document.RenderNotes(0, notes)];
        string Text(WordDocumentNoteHtml note) => Regex.Replace(note.Html, "<[^>]*>", "").Trim();
        int[] readers = [.. Enumerable.Range(0, notes).Where(i => kept[i].ReadsOtherBlocks)];
        TestReport.Check(readers.SequenceEqual([3, 7]) && Text(kept[3]).EndsWith("see Figure 1") && Text(kept[7]).EndsWith("at 1"), $"{paragraphs} paragraphs, the notes that read the body: {string.Join(" ", readers)}; {Text(kept[3])}, {Text(kept[7])}");
        TestReport.Check(document.RenderNotes(0, notes).SequenceEqual(kept) && document.RenderNotes(3, 1)[0].ReadsOtherBlocks && !document.RenderNotes(4, 1)[0].ReadsOtherBlocks, "the notes kept drawn say the same");

        void After(string what, string see, string at, Func<DocxBlocksChange[]> edit, bool isTold = true)
        {
            DocxBlocksChange[] told = edit();
            int before = document.StoriesDrawnForTest;
            bool isReadElsewhere = told.Any(change => change.IsReadElsewhere || change.OldLast != change.NewLast);
            if (isReadElsewhere) foreach (int i in readers) kept[i] = document.RenderNotes(i, 1)[0];
            int drawn = document.StoriesDrawnForTest - before;
            TestReport.Check(isReadElsewhere == isTold && drawn == (isTold ? 2 : 0) && Text(kept[3]).EndsWith(see) && Text(kept[7]).EndsWith(at) && document.RenderNotes(0, notes).SequenceEqual(kept),
                             $"{what}: {drawn} notes of {notes} drawn again; {Text(kept[3])}, {Text(kept[7])}; {string.Join(" ", told)}");
        }
        After("a letter in a plain paragraph", "see Figure 1", "at 1", () => document.ApplyParagraphEdit(paragraphs, new DocxParagraphReplaceText(0, 0, "x")).Told, isTold: false);
        After("a caption in place of a paragraph above", "see Figure 2", "at 2", () => document.ReplaceBlockXmlForTest(0, Counted("SEQ Figure", "Figure ")));
        After("its number deleted by a key", "see Figure 1", "at 1", () => document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(7, 1, "")).Told);
        After("undone", "see Figure 2", "at 2", () => { document.Undo(out DocxUndoneChange? undone); return undone!.Blocks; });
    }

    /// <summary>What Word 16 showed in word-automation-probe run 51491980241 (each case by its name there), in the window, in Find and in the quick search.</summary>
    private static void RunWordCases()
    {
        const string Heading3 = "<w:style w:type=\"paragraph\" w:styleId=\"H3\"><w:name w:val=\"heading 3\"/></w:style>";
        // a line: its heading level (0: none), its fields apart by '#'
        string Line(string line) => $"<w:p>{(line[0] == '0' ? "" : $"<w:pPr><w:pStyle w:val=\"H{line[0]}\"/></w:pPr>")}{string.Join(Run(","), line.Substring(2).Split('#').Select(code => code.Length == 0 ? Run("h") : Field(code, "OLD")))}</w:p>";
        void Case(string name, string body, string expected)
        {
            string path = DocxFormatEditTest.WritePackage($"field-counters-word-{name}.docx", Styles + Heading3, body + P("end"));
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            document.ScanAhead(int.MaxValue);
            string[] shown = Texts(document);
            string got = string.Join(" | ", shown.Take(shown.Length - 2));         // without "end" and the section's end
            TestReport.Check(got == expected, $"{name} as Word: {got}");
            // Find reads the numbers drawn: the bytes in one piece, the reference reader block by block
            foreach (string number in (expected + "9").Where(char.IsDigit).Distinct().Select(digit => digit.ToString()))
            {
                int[] drawn = shown.Select((text, block) => (text, block)).Where(b => b.text.Contains(number)).Select(b => b.block).ToArray();
                int[] found = [.. document.Search(number, WordDocumentSearchOptions.Default, 0, int.MaxValue).HitBlocks];
                int[] quick = [.. QuickHits(path, number)];
                TestReport.Check(drawn.SequenceEqual(found) && drawn.SequenceEqual(quick), $"{name}: '{number}' drawn in {string.Join(" ", drawn)}, found in {string.Join(" ", found)}, quickly in {string.Join(" ", quick)}");
            }
            document.ReplaceBlockXmlForTest(0, document.BlockXml(0) is { } first && first.StartsWith("<w:tbl", StringComparison.Ordinal) ? P("in") : P("in", "H1"));
            CheckIndex(document, name);
        }
        static List<int> QuickHits(string path, string number)
        {
            var hits = new List<int>();
            WordDocumentQuickSearch.AllHits(path, number, WordDocumentSearchOptions.Default, hit => { if (hit.NoteIndex < 0) hits.Add(hit.BlockIndex); });
            return hits;
        }
        string Lines(params string[] lines) => string.Concat(lines.Select(Line));

        Case("seq-in-heading", Lines("1:SEQ A \\s 1", "0:SEQ A \\s 1", "1:SEQ A \\s 1", "0:SEQ A \\s 1", "0:SEQ A \\s 1"), "1 | 2 | 1 | 2 | 3");
        Case("seq-in-heading-after-captions", Lines("0:SEQ A \\s 1", "0:SEQ A \\s 1", "1:SEQ A \\s 1#SEQ A \\s 1", "0:SEQ A \\s 1", "1:", "0:SEQ A \\s 1", "0:SEQ A \\s 1"), "1 | 2 | 1,2 | 3 | h | 1 | 2");
        Case("seq-levels", Lines("1:", "0:SEQ A \\s 1#SEQ B \\s 2", "2:SEQ A \\s 1#SEQ B \\s 2", "0:SEQ A \\s 1#SEQ B \\s 2", "3:", "0:SEQ A \\s 1#SEQ B \\s 2", "1:", "0:SEQ A \\s 1#SEQ B \\s 2"),
             "h | 1,1 | 2,1 | 3,2 | h | 4,3 | h | 1,1");
        Case("seq-level-of-one-field", Lines("0:SEQ A \\s 1", "0:SEQ A", "1:", "0:SEQ A", "0:SEQ A \\s 1", "0:SEQ A", "1:", "0:SEQ A \\s 1", "0:SEQ A \\s 1 \\c", "1:", "0:SEQ A \\s 1 \\c", "0:SEQ A \\s 1"),
             "1 | 2 | h | 3 | 4 | 5 | h | 1 | 2 | h | 1 | 2");
        string Hidden(string code) => "<w:p>" + Field(code, "") + "</w:p>";
        Case("seq-hidden", string.Concat(new[] { "SEQ A \\h", "SEQ A \\h \\* ARABIC", "SEQ A \\h \\* MERGEFORMAT", "SEQ A \\* MERGEFORMAT \\h", "SEQ A \\h \\* hebrew1", "SEQ A \\h \\* CHARFORMAT", "SEQ A \\h \\r 9", "SEQ A \\h \\r 20 \\* ARABIC", "SEQ A" }.Select(Hidden)),
             " | 2 |  |  | ה |  |  | 20 | 21");
        string Row(string content, string properties = "") => $"<w:tr>{properties}<w:tc><w:tcPr><w:tcW w:w=\"4680\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc></w:tr>";
        const string DeletedRow = "<w:trPr><w:del w:id=\"7\" w:author=\"a\"/></w:trPr>";
        string Table(string rows) => $"<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid>{rows}</w:tbl>";
        // Word kept showing the deleted row, its saved 2; here it is not drawn
        Case("seq-in-deleted-row", Table(Row(Line("0:SEQ A")) + Row(Line("0:SEQ A") + Table(Row(Line("0:SEQ A"))) + P("9"), DeletedRow) + Row(Line("0:SEQ A"))) + Line("0:SEQ A"), "12 | 3");
        Case("seq-after-deleted-heading", Lines("0:SEQ A \\s 1", "0:SEQ A \\s 1")
             + "<w:p><w:pPr><w:pStyle w:val=\"H1\"/><w:rPr><w:del w:id=\"8\" w:author=\"a\"/></w:rPr></w:pPr><w:del w:id=\"9\" w:author=\"a\"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>" + Lines("0:SEQ A \\s 1", "0:SEQ A \\s 1"),
             "1 | 2 |  | 3 | 4");
        string At(string name, int id) => "<w:p>" + Field("SEQ A").Replace("<w:r><w:t>0</w:t></w:r>", $"<w:bookmarkStart w:id=\"{id}\" w:name=\"{name}\"/><w:r><w:t>0</w:t></w:r><w:bookmarkEnd w:id=\"{id}\"/>") + "</w:p>";
        Case("counter-at-bookmark", Lines("0:SEQ A") + At("Mark", 1) + Lines("0:SEQ A", "0:SEQ A Mark", "0:SEQ A", "0:SEQ B Mark", "0:SEQ B", "0:SEQ A Late", "0:SEQ A Nowhere") + Line("0:SEQ A Nowhere").Replace("<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>OLD</w:t></w:r>", "") + Lines("0:SEQ A") + At("Late", 2),       // no such bookmark: the saved text, Word's where there is none
             "1 | 2 | 3 | 2 | 4 | 0 | 1 | 6 | OLD | Error! Bookmark not defined. | 5 | 6");
        using DocxWindowedDocument edited = Open("counter-at-bookmark-edited", Counted("SEQ A Mark") + P("a") + P("b") + At("Mark", 1) + Counted("SEQ A"));
        TestReport.Check(new Host(edited).Follow(edited.ReplaceBlockXmlForTest(2, Counted("SEQ A"))).Contains(0) && Shown(edited, 0) == "2", "a counter shown at a bookmark follows it: " + Shown(edited, 0));
    }

    /// <summary>A counter record of a damaged index file is refused as damaged, never something else.</summary>
    private static void RunRecords()
    {
        const char Apart = '\u0003';
        foreach (string code in Codes.Append("REF Mark \\h").Append("SEQ A \\r -2"))
            if (Fields.WordFieldCount.Of(Fields.WordFieldInstruction.Parse(code)) is { } count)
                TestReport.Check(Fields.WordFieldCount.Parse(count.Serialize()) == count, $"the record of '{code}' comes back");
        TestReport.Check(Fields.WordFieldCount.Parse(Fields.WordFieldCount.OfHeading(2).Serialize()) == Fields.WordFieldCount.OfHeading(2), "a heading's record comes back");
        string[] damaged = ["", "X", "H", $"H{Apart}{Apart}{Apart}", $"L{Apart}{Apart}3{Apart}", $"SA{Apart}x{Apart}{Apart}", $"SA{Apart}{Apart}99999999999{Apart}", $"SA{Apart}1.5{Apart}{Apart}", $"H{Apart}1{Apart}{Apart}{Apart}", $"Z{Apart}{Apart}{Apart}", $"H{Apart}r{Apart}{Apart}"];
        foreach (string text in damaged)
        {
            string got = "read";
            try { Fields.WordFieldCount.Parse(text); } catch (Exception exception) { got = exception.GetType().Name; }
            TestReport.Check(got == nameof(InvalidDataException), $"damaged record '{text.Replace(Apart, '|')}': {got}");
        }
    }

    /// <summary>10,000 captions on 50,000 paragraphs: how far a question walks, and what an edit looks at.</summary>
    private static void RunKeptStates()
    {
        const int Captions = 10_000;
        string body = string.Concat(Enumerable.Range(0, Captions).Select(i => (i == Captions / 2 ? Counted("SEQ Figure \\r 3") : Counted("SEQ Figure")) + P("a") + P("b", i % 10 == 0 ? "H2" : "") + P("c") + P("d")));
        long heapBefore = GC.GetTotalMemory(forceFullCollection: true);
        var opening = Stopwatch.StartNew();
        using DocxWindowedDocument document = Open("many", body);
        Console.WriteLine($"   {Captions} captions on {document.BlockCount} paragraphs opened in {opening.ElapsedMilliseconds} ms, holds {(GC.GetTotalMemory(forceFullCollection: true) - heapBefore) / 1024} KB");
        document.ReplaceBlockXmlForTest(1, P("aa"));
        long Walked(Action asks) { long before = DocxCounterStates.WalkedForTest; asks(); return DocxCounterStates.WalkedForTest - before; }
        int end = 5 * (Captions - 1);
        Shown(document, end);
        long far = Walked(() => { Shown(document, 5_000); Shown(document, 40_000); Shown(document, 20_000); });
        TestReport.Check(far <= 3 * 2 * DocxCounterStates.Span, $"a state is kept every {DocxCounterStates.Span} fields: three places asked for walk {far}");
        var watch = Stopwatch.StartNew();
        DocxBlocksChange[] told = document.ReplaceBlockXmlForTest(6, Counted("SEQ Figure"));
        double edit = watch.Elapsed.TotalMilliseconds;
        TestReport.Check(told is [{ Counted: (10, var toldTo) }] && toldTo == document.BlockCount, $"no end within {DocxCounterStates.MostLookedAt} fields: told to the end ({string.Join(" ", told)})");
        string near = "", half = "";
        long asked = Walked(() => near = Shown(document, 10));
        TestReport.Check(near == "4" && asked <= 2 * DocxCounterStates.Span, $"a caption put in at the top: the next one drawn right at once, {asked} fields walked: {near}");
        watch.Restart();
        long whole = Walked(() => half = Shown(document, end));
        double jump = watch.Elapsed.TotalMilliseconds;
        TestReport.Check(half == (3 + Captions / 2 - 1).ToString() && whole <= Captions * 1.2, $"the last one asked for right after is right: {half} ({whole} fields walked, {jump:0.0} ms)");
        long after = Walked(() => { Shown(document, 40_000); Shown(document, end); });
        TestReport.Check(after <= 4 * DocxCounterStates.Span, $"and its states are kept again ({after} fields walked for two far apart)");
        Console.WriteLine($"   the edit {edit:0.00} ms, the last caption right after it {jump:0.0} ms");
        // the caption that sets its number, some fields after the edit: the ones after it count as before
        told = document.ReplaceBlockXmlForTest(5 * (Captions / 2 - 100) + 1, Counted("SEQ Figure"));
        TestReport.Check(told is [{ Counted: (var from, var to) }] && from == 5 * (Captions / 2 - 99) && to == 5 * (Captions / 2 - 1) + 1, $"told: the captions up to the one that sets its number ({string.Join(" ", told)})");
        document.Undo();
        Shown(document, end);
        long unmoved = Walked(() => { document.ReplaceBlockXmlForTest(1, P("a", "H1")); Shown(document, end); });
        TestReport.Check(unmoved <= 3 * DocxCounterStates.Span, $"a heading put in, no counter starts over at it: the states after it hold ({unmoved} fields walked)");
        document.ReplaceBlockXmlForTest(5, Counted("SEQ Figure \\s 1"));
        TestReport.Check(Shown(document, 5) == "1", "the first \\s of a counter starts over at a heading put in before it: " + Shown(document, 5));
        document.Undo();
        CheckIndex(document, "many captions");
    }

    private static readonly string[] Codes = ["SEQ A", "SEQ B", "seq a", "SEQ A \\c", "SEQ B \\r 3", "SEQ A \\s 1", "SEQ B \\s 2", "SEQ A \\h", "AUTONUM", "LISTNUM", "LISTNUM \\l 2", "LISTNUM \\l 1 \\s 4", "PAGE", "SEQ A Mark", "SEQ", "SEQ A \\s 1 \\c", "SEQ A \\h \\* ARABIC", "SEQ A M1"];

    /// <summary>Random counted fields, headings and tables, random edits, undo and redo: at every block the counters a fresh scan finds; every block showing another number is told.</summary>
    private static void RunAtRandom()
    {
        for (int seed = 1; seed <= 12; seed++)
        {
            var random = new Random(seed);
            string Paragraph() => random.Next(11) switch
            {
                9 => Marked("M" + random.Next(4), Field(Codes[random.Next(9)])),
                10 => Counted("REF M" + random.Next(4)),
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
            string read = "";
            var host = new Host(document);
            for (int step = 0; step < 40 && problem.Length == 0; step++)
            {
                int at = random.Next(document.BlockCount - 2);
                string what;
                DocxBlocksChange[] told;
                switch (random.Next(5))
                {
                    case 0 when document.CanUndo: what = "undo"; told = host.Undo(); break;
                    case 1 when document.CanRedo: what = "redo"; told = host.Redo(); break;
                    default: what = $"block {at}"; told = document.ReplaceBlockXmlForTest(at, string.Concat(Enumerable.Range(0, random.Next(1, 4)).Select(_ => Block()))); break;
                }
                if (DocxWindowedDocument.WholeRescansForTest > rescans && read.Length == 0) read = $"(first at step {step}, {what})";
                if (!document.LiveIndexMatchesFreshScan(out string scan)) problem = $"step {step}, {what}: {scan}";
                host.Follow(told);
                if (problem.Length == 0 && host.Untold is { } untold) problem = $"step {step}, {what}: {untold}";
            }
            TestReport.Check(problem.Length == 0 && DocxWindowedDocument.WholeRescansForTest == rescans, $"counters at random, seed {seed}, the body read again {DocxWindowedDocument.WholeRescansForTest - rescans} times {read}. {problem}");
        }
    }

    private static string[] Texts(DocxWindowedDocument document) => document.RenderBlocks(0, document.BlockCount).Select(TextOf).ToArray();
    private static string TextOf(WordDocumentBlockHtml block) => Regex.Replace(block.Html, "<[^>]*>", "");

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
        // one of the version before (the counters as text at each block): not read, made again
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
        TestReport.Check(after.SequenceEqual(shown) && now == version && version == 36, $"an index of version {version - 1} is made again: version {now}");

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
    /// in one over its file: after each one the index is what a fresh scan gives, a block that shows another number is one the
    /// edit tells, and typing (in headings, captions and paragraphs with a field too) reads the body again 0 times.
    /// </summary>
    private static void RunEdits()
    {
        for (int seed = 1; seed <= 8; seed++)
        {
            bool isBig = seed % 2 == 0;
            var random = new Random(1000 + seed);
            // half of them as w:fldSimple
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
            string path = DocxFormatEditTest.WritePackage($"field-counters-edits-{seed}.docx", Styles, string.Concat(Enumerable.Range(0, isBig ? 1500 : 250).Select(Paragraph)) + P("end"));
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
                var host = new Host(document);
                for (int step = 0; step < (isBig ? 200 : 300) && problem.Length == 0; step++)
                {
                    int at = random.Next(document.BlockCount - 3), length = document.ParagraphText(at, keepsCodes: true).Length, kind = random.Next(12);
                    int rescans = DocxWindowedDocument.WholeRescansForTest;
                    string what = $"block {at}";
                    DocxEditOutcome outcome = default;
                    DocxBlocksChange[] told = [];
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
                            case 9 when document.CanUndo: what = "undo"; isEdit = false; told = host.Undo(); break;
                            case 10 when document.CanRedo: what = "redo"; isEdit = false; told = host.Redo(); break;
                            case 11 when document.HasEdits && random.Next(3) == 0:
                                document.SaveEdits();
                                DocxEditHistory? history = document.TakeEditHistory();
                                document.Dispose();
                                document = Opened(history);
                                saves++;
                                if (!Texts(document).SequenceEqual(host.Texts)) problem = $"step {step}: the numbers after a save are not those before it";
                                host = new Host(document);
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
                        if (typed.Contains("w:fldSimple") || typed.Contains("w:fldChar")) typedInField++;
                    }
                    int read = DocxWindowedDocument.WholeRescansForTest - rescans;
                    if (read > 0) scans += $" {what} (step {step})";
                    if (isEdit) told = outcome.Told;
                    if (told.Any(change => change.Counted is not null)) moved++;
                    host.Follow(told);
                    if (host.Untold is { } untold) problem = $"step {step}, {what}: {untold}";
                    if (isEdit && kind <= 2 && told.Any(change => change.Counted is not null)) problem = $"step {step}, {what}: a letter tells other numbers: {string.Join(" ", told)}";
                    if (problem.Length == 0 && !document.LiveIndexMatchesFreshScan(out string scan)) problem = $"step {step}, {what}: {scan}";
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
