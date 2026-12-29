using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Step 2b of editing (docs/EDITING-PLAN.md): paragraph split / join on the XML (<see cref="DocxParagraphEditor"/>) and in a
/// small document's live body (block count changes, the index scanned again, undo / redo, journal replay, save, reopen).
/// Writes TestOutput/package-save/paragraph-v1.docx for the Word / LibreOffice workflow: one paragraph split in two,
/// <see cref="MarkerA"/> in the first half, <see cref="MarkerB"/> in the second.
/// </summary>
public static class DocxParagraphEditTest
{
    public const string MarkerA = "FDV-SPLIT-A-v1";
    private static readonly DocxRunFormat
        TwoSets = new(Bold: true, Italic: false, Color: "C00000", FontSizeHalfPoints: 28, Clear: true) { SetsApart = true, FontName = "Verdana", BidiFontName = "Tahoma", BidiBold = false, BidiItalic = true, BidiFontSizeHalfPoints = 34 },
        OneOfTwoSets = new(Clear: true) { SetsApart = true, BidiBold = true, BidiFontName = "David" };
    private const string
        TwoSetsXml = "<w:rPr><w:rFonts w:ascii=\"Verdana\" w:hAnsi=\"Verdana\" w:cs=\"Tahoma\"/><w:b/><w:bCs w:val=\"0\"/><w:i w:val=\"0\"/><w:iCs/><w:color w:val=\"C00000\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"34\"/></w:rPr>",
        OneOfTwoSetsXml = "<w:rPr><w:rFonts w:cs=\"David\"/><w:bCs/></w:rPr>";
    private static string _pastedApart = "";
    public const string MarkerB = "FDV-SPLIT-B-v1";
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"";

    public static void Run()
    {
        TestReport.Step("Docx paragraph edits: split / join; live body of a small document, undo / redo, journal, save, reopen");
        RunUnitChecks();
        RunDocumentChecks();
        RunJoinKeepsBodyMarkupCheck();
        RunUndoAcrossSaveCheck(journalPartBytes: null);
        // the same with the undo past the save written in parts of 64 bytes (a change bigger than a part: never one array)
        RunUndoAcrossSaveCheck(journalPartBytes: 64);
        RunBigChangeInPartsReplay();
        RunShiftedIndexCheck("word-fields/fields-v1.docx");
        RunShiftedIndexCheck("apache-poi/saut_page.docx");
    }

    /// <summary>
    /// Typing shifts the index instead of scanning the body: every block's XML, drawing and text length and the headings
    /// after a run of text edits (one a heading's) equal those of the saved file opened and scanned afresh.
    /// </summary>
    private static void RunShiftedIndexCheck(string relative)
    {
        string root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
        string source = Path.Combine(root, "test-data", relative);
        if (!File.Exists(source)) { TestReport.Check(false, relative + " present"); return; }
        string folder = Path.Combine(root, "TestOutput", "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "shifted-" + Path.GetFileName(relative));
        File.Copy(source, path, overwrite: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        string[] xml, html;
        int[] lengths;
        string headings;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            int block = LongParagraph(document);
            if (block < 0) { TestReport.Check(false, relative + ": a paragraph to type in"); return; }
            int heading = document.Headings.Select(h => h.BlockIndex).FirstOrDefault(b => b != block, -1);
            var times = new List<double>();
            for (int i = 0; i < 20; i++)
            {
                var watch = System.Diagnostics.Stopwatch.StartNew();
                document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(3 + i, 0, "q", ContinuesUndoStep: i > 0));
                times.Add(watch.Elapsed.TotalMilliseconds);
            }
            document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(3, 5, ""));
            // the host's undo list: the delete, then the typing as one step with its whole text; undone steps move to the redo list
            TestReport.Check(document.EditSteps(100) is { Undo: [{ Kind: DocxEditStepKind.Delete }, { Kind: DocxEditStepKind.Typing } typedStep], Redo: [] }
                && typedStep.Text == new string('q', 20), relative + ": the undo list names its steps");
            document.Undo();
            TestReport.Check(document.EditSteps(100) is { Undo: [{ Kind: DocxEditStepKind.Typing }], Redo: [{ Kind: DocxEditStepKind.Delete }] },
                relative + ": an undone step is in the redo list");
            document.Redo();
            // a place past the paragraph's text: refused with its code and the block it was in, nothing changed
            DocxPlaceOutsideParagraphException? past = null;
            try { document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(document.ParagraphText(block).Length + 1, 0, "x")); }
            catch (DocxPlaceOutsideParagraphException exception) { past = exception; }
            TestReport.Check(past is { } p && p.Block == block && p.Message.StartsWith($"{DocxPlaceOutsideParagraphException.Marker}:{block}:", StringComparison.Ordinal),
                relative + ": a place past the text is refused with its code and its block");
            DocxPlaceOutsideParagraphException? pastRange = null;
            int next = block + 1 < document.BlockCount ? block + 1 : -1;
            bool rangeRefused = false;      // the block after is not a paragraph: the range is refused for that, not checked here
            if (next >= 0)
            {
                try { document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(0, next, document.ParagraphText(next).Length + 5, [""])); }
                catch (DocxPlaceOutsideParagraphException exception) { pastRange = exception; }
                catch (DocxEditRefusedException) { rangeRefused = true; }
                if (!rangeRefused)
                    TestReport.Check(pastRange?.Block == next, relative + ": a range past its last paragraph's text is told with that paragraph's block");
            }
            if (heading >= 0) document.ApplyParagraphEdit(heading, new DocxParagraphReplaceText(0, 0, "Heading "));
            var split = System.Diagnostics.Stopwatch.StartNew();
            document.ApplyParagraphEdit(block, new DocxParagraphSplit(0, 1));
            double splitMs = split.Elapsed.TotalMilliseconds;
            document.Undo();
            times.Sort();
            Console.WriteLine($"   {relative}: {document.BlockCount} blocks; typing edit median {times[times.Count / 2]:F2} ms, worst {times[^1]:F2} ms; split (body scanned) {splitMs:F2} ms");
            int count = document.BlockCount;
            xml = Enumerable.Range(0, count).Select(document.BlockXml).ToArray();
            html = document.RenderBlocks(0, count).Select(b => b.Html).ToArray();
            lengths = Enumerable.Range(0, count).Select(document.EstimatedTextLength).ToArray();
            headings = string.Join("|", document.Headings.Select(h => $"{h.BlockIndex}:{h.Level}:{h.Text}"));
            document.SaveEdits();
        }
        using DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy);
        reopened.ScanAhead(int.MaxValue);
        int blocks = reopened.BlockCount;
        TestReport.Check(blocks == xml.Length && Enumerable.Range(0, blocks).All(b => reopened.BlockXml(b) == xml[b]),
                         relative + ": every block where a full scan finds it after typing");
        TestReport.Check(reopened.RenderBlocks(0, blocks).Select(b => b.Html).SequenceEqual(html), relative + ": every block drawn the same");
        TestReport.Check(Enumerable.Range(0, blocks).Select(reopened.EstimatedTextLength).SequenceEqual(lengths), relative + ": text lengths the same");
        TestReport.Check(string.Join("|", reopened.Headings.Select(h => $"{h.BlockIndex}:{h.Level}:{h.Text}")) == headings, relative + ": headings the same");
    }

    /// <summary>A join keeps body-level markup between the two paragraphs (here a bookmark's end): a hand-made package.</summary>
    private static void RunJoinKeepsBodyMarkupCheck()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "join-gap-v1.docx");
        File.Delete(path);
        using (System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create))
        {
            void Entry(string name, string text)
            {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
                writer.Write(text);
            }
            Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry("word/document.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>"
                + "<w:p><w:bookmarkStart w:id=\"5\" w:name=\"keep\"/><w:r><w:t>one</w:t></w:r></w:p><w:bookmarkEnd w:id=\"5\"/>"
                + "<w:p><w:r><w:t>two</w:t></w:r></w:p><w:sectPr/></w:body></w:document>");
        }
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        int blocks = document.BlockCount;
        document.ApplyParagraphEdit(0, new DocxParagraphJoinNext());
        document.SaveEdits();
        using System.IO.Compression.ZipArchive saved = System.IO.Compression.ZipFile.OpenRead(path);
        using var reader = new StreamReader(saved.GetEntry("word/document.xml")!.Open());
        string xml = reader.ReadToEnd();
        TestReport.Check(document.BlockCount == blocks - 2 && xml.Contains("<w:t>one</w:t></w:r><w:bookmarkEnd w:id=\"5\"/><w:r><w:t>two</w:t></w:r></w:p>"), "join keeps the bookmark end between the paragraphs, where they meet");
    }

    private static void RunUnitChecks()
    {
        // an empty paragraph written as one tag, white space or a comment after it in its block: the text joined goes inside its tags
        const string Rich = "<w:p><w:pPr><w:jc w:val=\"both\"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>";
        string after = DocxParagraphEditor.Join("<w:p w:rsidR=\"1\" />\n  ", Rich), marked = DocxParagraphEditor.Join("<w:p/><!-- c </w:p> -->", "<w:p><w:bookmarkEnd w:id=\"1\"/></w:p>");
        TestReport.Check(after == "<w:p w:rsidR=\"1\"><w:pPr><w:jc w:val=\"both\"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>\n  " && marked == "<w:p><w:bookmarkEnd w:id=\"1\"/></w:p><!-- c </w:p> -->",
                         $"joined to an empty paragraph with something after it: {after.TrimEnd()} | {marked}");
        string paragraph = $"<w:p {W} w14:paraId=\"1A2B3C4D\" w14:textId=\"77777777\"><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Hello world</w:t></w:r><w:bookmarkStart w:id=\"1\" w:name=\"m\"/><w:r><w:t>Tail</w:t></w:r></w:p>";
        (string first, string second) = DocxParagraphEditor.Split(paragraph, 0, 5);
        TestReport.Check(Texts(first) == "Hello" && Texts(second) == " world|Tail", "split inside a run: text on both sides");
        TestReport.Check(first.Contains("<w:jc w:val=\"right\"/>") && second.Contains("<w:jc w:val=\"right\"/>"), "split copies the paragraph properties");
        TestReport.Check(first.Contains("w14:paraId=\"1A2B3C4D\"") && !second.Contains("paraId") && !second.Contains("textId"), "new paragraph drops Word's paragraph ids");
        TestReport.Check(second.Contains("<w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\"> world</w:t>"), "second half keeps the run properties");
        TestReport.Check(second.Contains("<w:bookmarkStart"), "content after the place goes to the second half");

        (string atEnd, string empty) = DocxParagraphEditor.Split(paragraph, 1, 4);
        TestReport.Check(Texts(atEnd) == "Hello world|Tail" && Texts(empty) == "" && DocxRunEditor.RunTexts(empty).Count == 1, "Enter at the end: an empty paragraph with one run to type in");
        TestReport.Check(DocxRunEditor.RunTexts(DocxRunEditor.Apply(empty, new DocxRunInsertText(0, 0, "x")))[0] == "x", "the empty paragraph takes typing");
        (string emptyFirst, string whole) = DocxParagraphEditor.Split(paragraph, 0, 0);
        TestReport.Check(Texts(emptyFirst) == "" && Texts(whole) == "Hello world|Tail" && emptyFirst.Contains("<w:b/>"), "Enter at the start: empty paragraph before, with the first run's properties");

        TestReport.Check(DocxParagraphEditor.Join(first, second) is { } joined && Texts(joined) == "Hello| world|Tail"
                         && joined.Contains("paraId") && CountOf(joined, "<w:pPr>") == 1, "join: one paragraph, first's properties, both contents");
        string section = $"<w:p {W}><w:pPr><w:sectPr/></w:pPr><w:r><w:t>End</w:t></w:r></w:p>";
        TestReport.Check(Throws<DocxEditRefusedException>(() => DocxParagraphEditor.Join(section, paragraph)), "join across a section break refused");
        (string sectionFirst, string sectionSecond) = DocxParagraphEditor.Split(section, 0, 1);
        TestReport.Check(!sectionFirst.Contains("sectPr") && sectionSecond.Contains("<w:sectPr/>"), "split leaves the section break on the second half");

        string bare = $"<w:p {W}/>";
        TestReport.Check(DocxRunEditor.RunTexts(DocxRunEditor.Apply(bare, new DocxRunInsertText(0, 0, "typed")))[0] == "typed", "typing into a paragraph without runs");
        string withProperties = $"<w:p {W}><w:pPr><w:jc w:val=\"center\"/></w:pPr></w:p>";
        string typed = DocxRunEditor.Apply(withProperties, new DocxRunInsertText(0, 0, "typed"));
        TestReport.Check(typed.Contains("</w:pPr><w:r><w:t>typed</w:t></w:r></w:p>"), "the new run goes after the paragraph properties");
        TestReport.Check(Throws<DocxEditRefusedException>(() => DocxParagraphEditor.Split($"<w:tbl {W}/>", 0, 0)), "non-paragraph refused");

        string two = $"<w:p {W}><w:r><w:rPr><w:b/></w:rPr><w:t>abc</w:t></w:r><w:r><w:t>def</w:t></w:r></w:p>";
        TestReport.Check(DocxParagraphEditor.RunAt(two, 3) == (0, 3) && DocxParagraphEditor.RunAt(two, 0) == (0, 0) && DocxParagraphEditor.RunAt(two, 4) == (1, 1),
                         "text offset to run: the run the place ends");
        string across = DocxParagraphEditor.ReplaceText(two, 2, 2, "XY");
        TestReport.Check(DocxParagraphEditor.Text(across) == "abXYef" && DocxRunEditor.RunTexts(across)[0] == "abXY", "replace across two runs: new text joins the run before");
        TestReport.Check(DocxParagraphEditor.Text(DocxParagraphEditor.ReplaceText(two, 6, 0, "!")) == "abcdef!", "type at the end");
        TestReport.Check(DocxParagraphEditor.Text(DocxParagraphEditor.ReplaceText(two, 0, 6, "")) == "", "delete all");
        TestReport.Check(DocxParagraphEditor.Text(DocxParagraphEditor.ReplaceText(bare, 0, 0, "first")) == "first", "type into a paragraph without runs");
        TestReport.Check(Throws<ArgumentOutOfRangeException>(() => DocxParagraphEditor.ReplaceText(two, 5, 2, "")), "range past the end refused");
        string abc = $"<w:p {W}><w:r><w:t>abc</w:t></w:r></w:p>", def = $"<w:p {W}><w:r><w:t>def</w:t></w:r></w:p>";
        TestReport.Check(DocxParagraphEditor.ReplaceRange([abc, def], 1, 2, ["X", "Y", "Z"]).Select(DocxParagraphEditor.Text).SequenceEqual(["aX", "Y", "Zf"]),
                         "range replace: over two paragraphs, three lines in");
        TestReport.Check(DocxParagraphEditor.ReplaceRange([abc, def], 1, 2, [""]).Select(DocxParagraphEditor.Text).SequenceEqual(["af"]),
                         "range replace: a delete over two paragraphs leaves one");
        TestReport.Check(DocxParagraphEditor.ReplaceRange([abc], 3, 3, ["", ""]).Select(DocxParagraphEditor.Text).SequenceEqual(["abc", ""]),
                         "range replace: a pasted line end is an Enter");
    }

    private static void RunDocumentChecks()
    {
        string root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
        string source = Path.Combine(root, "test-data", "word-fields", "fields-v1.docx");
        if (!File.Exists(source)) { TestReport.Check(false, "fields-v1.docx present"); return; }
        string folder = Path.Combine(root, "TestOutput", "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "paragraph-v1.docx");
        File.Copy(source, path, overwrite: true);
        string journals = Path.Combine(folder, "paragraph-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);

        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        int block, count;
        string text;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.EditsParagraphs, "a small document edits paragraphs");
            document.AttachJournal(journals);
            count = document.BlockCount;
            block = LongParagraph(document);
            TestReport.Check(block >= 0, "a paragraph with a long first run found");
            if (block < 0) return;
            text = document.RunTexts(block)[0];
            string after = document.BlockXml(block + 1);

            document.ApplyEdit(block, new DocxRunInsertText(0, 0, MarkerA + " "));
            int splitAt = MarkerA.Length + 1 + text.Length / 2;
            TestReport.Timed($"split + index scanned again ({count} blocks)", () => document.ApplyParagraphEdit(block, new DocxParagraphSplit(0, splitAt)));
            document.ApplyEdit(block + 1, new DocxRunInsertText(0, 0, MarkerB + " "));
            TestReport.Check(document.BlockCount == count + 1, "split adds a block");
            TestReport.Check(document.RenderBlocks(block, 1)[0].Html.Contains(MarkerA) && !document.RenderBlocks(block, 1)[0].Html.Contains(MarkerB)
                             && document.RenderBlocks(block + 1, 1)[0].Html.Contains(MarkerB), "the halves render in their own blocks");
TestReport.Check(document.BlockXml(block + 2) == after, "the next paragraph moved down one block, unchanged");

            document.Undo();
            document.Undo();
            TestReport.Check(document.BlockCount == count && document.RunTexts(block)[0] == MarkerA + " " + text, "undo of the split restores one paragraph");
            document.Redo();
            document.Redo();
            TestReport.Check(document.BlockCount == count + 1 && document.RunTexts(block + 1)[0].StartsWith(MarkerB, StringComparison.Ordinal), "redo splits again");

            document.ApplyParagraphEdit(block, new DocxParagraphJoinNext());
            TestReport.Check(document.BlockCount == count && string.Concat(document.RunTexts(block)) == MarkerA + " " + text.Substring(0, text.Length / 2) + MarkerB + " " + text.Substring(text.Length / 2),
                             "join makes one paragraph of the two");
            document.Undo();
            TestReport.Check(document.BlockCount == count + 1, "undo of the join splits again");
        }

        // A crash: the journal replays the session (edits, split, undo / redo, join, undo) onto the same file.
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable, "journal found after the crash");
            TestReport.Check(recovered.BlockCount == count + 1 && recovered.RunTexts(block + 1)[0].StartsWith(MarkerB, StringComparison.Ordinal), "journal replays the paragraph edits");

            // A paste of three lines: one change, one undo step, kept by the journal (checked below, after the crash).
            int pasteBlocks = recovered.BlockCount;
            recovered.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(0, block, 0, ["p1", "p2", "p3"]));
            TestReport.Check(recovered.BlockCount == pasteBlocks + 2 && recovered.ParagraphText(block + 1) == "p2", "a pasted line is a paragraph");
            recovered.Undo();
            TestReport.Check(recovered.BlockCount == pasteBlocks, "one undo takes back the whole paste");
            recovered.Redo();
            recovered.Undo();

            // A rich paste (Keep Source Formatting): runs with their formatting, one change, one undo step, in the journal.
            string richBefore = recovered.ParagraphText(block);
            recovered.ApplyParagraphEdit(block, new DocxParagraphReplaceRangeFormatted(0, block, 0,
            [
                new DocxPastedParagraph([new DocxPastedRun("r1 "), new DocxPastedRun("bold", new DocxRunFormat(Bold: true, Clear: true))]),
                new DocxPastedParagraph([new DocxPastedRun("red", new DocxRunFormat(Color: "C00000", Italic: true, Clear: true))]),
            ]));
            string richFirst = recovered.BlockXml(block), richSecond = recovered.BlockXml(block + 1);
            TestReport.Check(recovered.BlockCount == pasteBlocks + 1 && recovered.ParagraphText(block) == "r1 bold" && recovered.ParagraphText(block + 1) == "red" + richBefore
                             && richFirst.Contains("<w:b/>") && richSecond.Contains("w:val=\"C00000\"") && richSecond.Contains("<w:i/>"),
                             "a rich paste makes its paragraphs with each run's formatting");
            recovered.Undo();
            TestReport.Check(recovered.BlockCount == pasteBlocks && recovered.ParagraphText(block) == richBefore, "one undo takes back the whole rich paste");

            // the Latin letters' formatting and the right-to-left ones' apart; undone and done again; left for the journal's replay
            recovered.ApplyParagraphEdit(block, new DocxParagraphReplaceRangeFormatted(0, block, 0, [new DocxPastedParagraph([new DocxPastedRun("ab", TwoSets), new DocxPastedRun("cd", OneOfTwoSets)]), new DocxPastedParagraph([])]));
            string apart = recovered.BlockXml(block);
            TestReport.Check(apart.Contains(TwoSetsXml) && apart.Contains(OneOfTwoSetsXml), "a rich paste keeps the two sets of letters apart" + (apart.Contains(TwoSetsXml) ? "" : ": " + apart));
            recovered.Undo();
            TestReport.Check(recovered.BlockCount == pasteBlocks && recovered.ParagraphText(block) == richBefore, "undone");
            recovered.Redo();
            TestReport.Check(recovered.BlockXml(block) == apart, "done again");
            _pastedApart = apart;
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && recovered.BlockXml(block) == _pastedApart, "the journal keeps the two sets apart");
            recovered.Undo();
            recovered.ApplyParagraphEdit(block, new DocxParagraphReplaceRangeFormatted(0, block, 0, [new DocxPastedParagraph([new DocxPastedRun("ab", TwoSets with { Clear = true })]), new DocxPastedParagraph([])]));
            recovered.Undo();
            foreach (DocxRunFormat wrong in new[] { new DocxRunFormat { BidiBold = true }, new DocxRunFormat { SetsApart = true }, new DocxRunFormat { SetsApart = true, BidiFontName = new string('a', 32) }, new DocxRunFormat { SetsApart = true, BidiFontSizeHalfPoints = 1 } })
            {
                string refused = "";
                try { wrong.Validate(); } catch (ArgumentException exception) { refused = exception.Message; }
                TestReport.Check(refused.Length > 0, "a wrong format of one set is refused");
            }
            string Formatted(string properties, DocxRunFormat format) => DocxParagraphFormatter.FormatRange($"<w:p><w:r><w:rPr>{properties}</w:rPr><w:t>ab</w:t></w:r></w:p>", 0, 2, format);
            foreach ((string had, DocxRunFormat format, string wanted) in new[]
            {
                ("<w:rFonts w:asciiTheme=\"minorHAnsi\" w:hAnsiTheme=\"minorHAnsi\" w:cs=\"David\"/>", new DocxRunFormat { SetsApart = true, FontName = "Arial" }, "<w:rFonts w:cs=\"David\" w:ascii=\"Arial\" w:hAnsi=\"Arial\"/>"),
                ("<w:rFonts w:ascii=\"Arial\" w:cstheme=\"minorBidi\"/>", new DocxRunFormat { SetsApart = true, BidiFontName = "David" }, "<w:rFonts w:ascii=\"Arial\" w:cs=\"David\"/>"),
                ("<w:rFonts w:cs=\"David\"/><w:sz w:val=\"20\"/>", new DocxRunFormat { SetsApart = true, BidiFontName = "", BidiFontSizeHalfPoints = 30 }, "<w:sz w:val=\"20\"/><w:szCs w:val=\"30\"/>"),
                ("<w:b/><w:bCs/><w:iCs/>", new DocxRunFormat(Bold: false) { SetsApart = true, BidiItalic = false }, "<w:b w:val=\"0\"/><w:bCs/><w:iCs w:val=\"0\"/>"),
            })
            {
                string made = Formatted(had, format);
                TestReport.Check(made.Contains($"<w:rPr>{wanted}</w:rPr>"), $"one set over what stands: {had}" + (made.Contains(wanted) ? "" : ": " + made));
            }

                        // Typing as the notebook editor sends it: three edits, the last two continuing the undo step.
            string before = recovered.ParagraphText(block);
            recovered.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "x"));
            recovered.ApplyParagraphEdit(block, new DocxParagraphReplaceText(1, 0, "y", ContinuesUndoStep: true));
            recovered.ApplyParagraphEdit(block, new DocxParagraphReplaceText(2, 0, "z", ContinuesUndoStep: true));
            recovered.Undo();
            TestReport.Check(recovered.ParagraphText(block) == before, "one undo takes back a run of typing");
            recovered.Redo();
            TestReport.Check(recovered.ParagraphText(block) == "xyz" + before, "one redo makes it again");
            recovered.ApplyParagraphEdit(block + 1, new DocxParagraphReplaceText(0, 0, "w", ContinuesUndoStep: true));
            recovered.Undo();
            TestReport.Check(recovered.ParagraphText(block) == "xyz" + before && !recovered.ParagraphText(block + 1).StartsWith('w'),
                             "typing in another paragraph is its own undo step");
        }

        // Another crash: the journal replays the joined undo step as one.
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            recovered.AttachJournal(journals);
            string typed = recovered.ParagraphText(block);
            recovered.Undo();
            TestReport.Check(typed.StartsWith("xyz", StringComparison.Ordinal) && recovered.ParagraphText(block) == typed[3..],
                             "the journal keeps a run of typing as one undo step");
            recovered.SaveEdits();
        }

        using (DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy))
        {
            reopened.ScanAhead(int.MaxValue);
            TestReport.Check(reopened.BlockCount == count + 1, "the saved file has the extra paragraph");
            TestReport.Check(reopened.RenderBlocks(block, 1)[0].Html.Contains(MarkerA) && reopened.RenderBlocks(block + 1, 1)[0].Html.Contains(MarkerB), "the saved file holds both halves");
            TestReport.Check(reopened.AttachJournal(journals) == DocxEditJournalState.Empty, "the journal is empty after the save");
        }
    }

    /// <summary>
    /// Undo goes on across a save (VS Code): the history moves to the copy opened on the saved file; undoing past the
    /// save makes the document edited again, is journaled as the change it made (the journal cannot undo what it does
    /// not hold) and comes back after a crash; undoing back to the saved point leaves no edits.
    /// </summary>
    private static void RunUndoAcrossSaveCheck(int? journalPartBytes)
    {
        int partBytesBefore = DocxWindowedDocument.JournalPartBytes;
        if (journalPartBytes is { } part) DocxWindowedDocument.JournalPartBytes = part;
        try { RunUndoAcrossSave(journalPartBytes is not null); }
        finally { DocxWindowedDocument.JournalPartBytes = partBytesBefore; }
    }

    /// <summary>
    /// A redo past a save of a paragraph of about 400 KB, journaled in 16 KB parts, replayed: each part goes into the tree's
    /// buffers as it is read (no list of parts, no joined copy), the blocks found by scanning those buffers.
    /// </summary>
    private static void RunBigChangeInPartsReplay()
    {
        string root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
        string source = Path.Combine(root, "test-data", "word-fields", "fields-v1.docx");
        if (!File.Exists(source)) { TestReport.Check(false, "fields-v1.docx present"); return; }
        string folder = Path.Combine(root, "TestOutput", "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "big-change-parts-v1.docx");
        File.Copy(source, path, overwrite: true);
        string journals = Path.Combine(folder, "big-change-parts-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        int partBytesBefore = DocxWindowedDocument.JournalPartBytes;
        DocxWindowedDocument.JournalPartBytes = 16 << 10;
        try
        {
            string big = string.Concat(Enumerable.Repeat("a line of plain test text, ", 15000));
            int block;
            string edited;
            DocxEditHistory? history;
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
            {
                document.ScanAhead(int.MaxValue);
                block = LongParagraph(document);
                document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, big));
                edited = document.ParagraphText(block);
                document.SaveEdits();
                history = document.TakeEditHistory();
            }
            using (DocxWindowedDocument saved = DocxWindowedDocument.Open(path, policy))
            {
                saved.ScanAhead(int.MaxValue);
                saved.AdoptEditHistory(history!);
                saved.AttachJournal(journals);
                saved.Undo();
                saved.Redo();       // the big paragraph back: a body change of about 400 KB, in parts
            }
            using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy);
            recovered.ScanAhead(int.MaxValue);
            int partsBefore = DocxWindowedDocument.ReplayedChangesInPartsForTest;
            DocxEditJournal.LargestReadForTest = 0;
            long allocatedBefore = GC.GetAllocatedBytesForCurrentThread();
            DocxEditJournalState state = recovered.AttachJournal(journals);
            long allocated = GC.GetAllocatedBytesForCurrentThread() - allocatedBefore;
            TestReport.Check(state == DocxEditJournalState.Recoverable && recovered.ParagraphText(block) == edited
                             && DocxWindowedDocument.ReplayedChangesInPartsForTest >= partsBefore + 1,
                             $"a change of about 400 KB journaled in 16 KB parts replays (undo, redo) ({state}, {recovered.ParagraphText(block).Length} chars, {edited.Length} expected, {DocxWindowedDocument.ReplayedChangesInPartsForTest - partsBefore} in parts)");
            TestReport.Check(DocxEditJournal.LargestReadForTest < 20 << 10,
                             $"its parts are read one at a time (largest read {DocxEditJournal.LargestReadForTest} bytes)");
            Console.WriteLine($"   replay of the changes in parts: {allocated / 1024} KB allocated in all for {big.Length / 1024} KB in the big change");
        }
        finally { DocxWindowedDocument.JournalPartBytes = partBytesBefore; }
    }

    private static void RunUndoAcrossSave(bool inParts)
    {
        string label = inParts ? " (journal record in parts)" : "";
        string root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
        string source = Path.Combine(root, "test-data", "word-fields", "fields-v1.docx");
        if (!File.Exists(source)) { TestReport.Check(false, "fields-v1.docx present"); return; }
        string folder = Path.Combine(root, "TestOutput", "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, inParts ? "undo-across-save-parts-v1.docx" : "undo-across-save-v1.docx");
        File.Copy(source, path, overwrite: true);
        string journals = Path.Combine(folder, inParts ? "undo-across-save-parts-journals" : "undo-across-save-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };

        if (inParts)
        {
            // a step names only the bytes it changed: for its undo to be several parts long, the edit takes a long text out
            using DocxWindowedDocument longer = DocxWindowedDocument.Open(path, policy);
            longer.ScanAhead(int.MaxValue);
            longer.ApplyParagraphEdit(LongParagraph(longer), new DocxParagraphReplaceText(0, 0, string.Concat(Enumerable.Repeat("a line of plain test text, ", 24))));
            longer.SaveEdits();
        }
        int block;
        string original, edited;
        DocxEditHistory? history;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            block = LongParagraph(document);
            original = document.ParagraphText(block);
            int taken = inParts ? 600 : 0;
            edited = "AB" + original.Substring(taken);
            document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, taken, "AB"));
            document.SaveEdits();
            history = document.TakeEditHistory();
        }
        TestReport.Check(history is not null, "a saved small document hands its undo history on");
        using (DocxWindowedDocument saved = DocxWindowedDocument.Open(path, policy))
        {
            saved.ScanAhead(int.MaxValue);
            saved.AdoptEditHistory(history!);
            saved.AttachJournal(journals);
            TestReport.Check(!saved.HasEdits && saved.CanUndo, "the saved file's copy can undo the edit before the save");
            saved.Undo();
            TestReport.Check(saved.HasEdits && saved.ParagraphText(block) == original, "undo past the save takes the edit back");
            saved.Redo();
            TestReport.Check(!saved.HasEdits && saved.ParagraphText(block) == edited, "redo back to the saved point: no edits");
            if (inParts)
            {
                // a journal write that fails halfway through the change's parts: the change is taken back and the
                // journal cut back to before it (all or nothing), so what is held matches what is logged
                string journalFile = Directory.GetFiles(journals).Single();
                long lengthBefore = new FileInfo(journalFile).Length;
                DocxEditJournal.FailWriteAfterBytesForTest = 200;
                bool failed = false;
                try { saved.Undo(); }
                catch (IOException) { failed = true; }
                finally { DocxEditJournal.FailWriteAfterBytesForTest = -1; }
                TestReport.Check(failed && !saved.HasEdits && saved.ParagraphText(block) == edited && saved.CanUndo,
                                 "a journal write failing halfway through a change's parts takes the change back");
                TestReport.Check(new FileInfo(journalFile).Length == lengthBefore,
                                 $"the journal is cut back to before the failed change ({new FileInfo(journalFile).Length} bytes, was {lengthBefore})");
            }
            saved.Undo();
        }
        if (inParts)
        {
            // a crash halfway through the last change's parts (the file torn inside them): on open the torn change is cut
            // off whole, the changes before it replay
            string journalFile = Directory.GetFiles(journals).Single();
            string whole = journalFile + ".whole";
            File.Copy(journalFile, whole, overwrite: true);
            long fullLength = new FileInfo(journalFile).Length;
            using (var torn = new FileStream(journalFile, FileMode.Open)) torn.SetLength(fullLength - 150);
            using (DocxWindowedDocument tornOpen = DocxWindowedDocument.Open(path, policy))
            {
                tornOpen.ScanAhead(int.MaxValue);
                DocxEditJournal.LargestReadForTest = 0;
                DocxEditJournalState tornState = tornOpen.AttachJournal(journals);
                TestReport.Check(tornState == DocxEditJournalState.Recoverable && tornOpen.ParagraphText(block) == edited,
                                 $"a change torn inside its parts is not replayed; the changes before it are ({tornState}, edits {tornOpen.HasEdits}, starts '{tornOpen.ParagraphText(block).Substring(0, 2)}')");
                TestReport.Check(DocxEditJournal.LargestReadForTest > 0 && DocxEditJournal.LargestReadForTest < fullLength / 2,
                                 $"the journal is read one record at a time (largest read {DocxEditJournal.LargestReadForTest} bytes of {fullLength})");
            }
            long cutLength = new FileInfo(journalFile).Length;
            TestReport.Check(cutLength < fullLength - 150, $"the torn change is cut off the journal on open ({cutLength} bytes of {fullLength - 150})");
            File.Copy(whole, journalFile, overwrite: true);
            File.Delete(whole);
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            int rescansBeforeReplay = DocxWindowedDocument.WholeRescansForTest;
            int partsBefore = DocxWindowedDocument.ReplayedChangesInPartsForTest;
            TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable
                             && recovered.ParagraphText(block) == original, "the journal brings back an undo past the save" + label);
            TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescansBeforeReplay,
                             $"the journal's body change is replayed through the tree, the index updated locally ({DocxWindowedDocument.WholeRescansForTest - rescansBeforeReplay} whole rescans)");
            if (inParts) TestReport.Check(DocxWindowedDocument.ReplayedChangesInPartsForTest > partsBefore, "the undo past the save was journaled in parts and replayed from them");
            recovered.SaveEdits();
        }
        using (DocxWindowedDocument roundTrip = DocxWindowedDocument.Open(path, policy))
        {
            roundTrip.ScanAhead(int.MaxValue);
            TestReport.Check(roundTrip.ParagraphText(block) == original, "the replayed change, saved and reopened, is in the file" + label);
            TestReport.Check(typeof(DocxWindowedDocument).GetProperty(nameof(DocxWindowedDocument.Index)) is null
                             && roundTrip.ReadIndex(index => index.BlockCount) == roundTrip.BlockCount,
                             "the index is handed out only under the read lock (ReadIndex); the Index property is not public");
        }
        using (DocxWindowedDocument changed = DocxWindowedDocument.Open(path, policy))
        {
            changed.ScanAhead(int.MaxValue);
            changed.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "C"));
            changed.SaveEdits();
            DocxEditHistory? other = changed.TakeEditHistory();
            File.Copy(source, path, overwrite: true);            // the file changed in between
            using DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy);
            reopened.ScanAhead(int.MaxValue);
            TestReport.Check(Throws<DocxEditRefusedException>(() => reopened.AdoptEditHistory(other!)),
                             "a history is refused by a file that is not the one it was saved to");
        }
    }

    /// <summary>A plain paragraph with one long first run: room for a split in the middle.</summary>
    private static int LongParagraph(DocxWindowedDocument document)
    {
        for (int block = 0; block + 2 < document.BlockCount; block++)
        {
            try
            {
                IReadOnlyList<string> runs = document.RunTexts(block);
                if (runs.Count > 0 && runs[0].Length >= 10 && runs[0].IndexOf('\n') < 0 && runs[0].IndexOf('\t') < 0
                    && document.BlockXml(block + 1).Length > 0) return block;
            }
            catch (DocxEditRefusedException) { }
        }
        return -1;
    }

    private static string Texts(string paragraph) => string.Join("|", DocxRunEditor.RunTexts(paragraph));

    private static int CountOf(string text, string part)
    {
        int count = 0;
        for (int i = text.IndexOf(part, StringComparison.Ordinal); i >= 0; i = text.IndexOf(part, i + part.Length, StringComparison.Ordinal)) count++;
        return count;
    }

    private static bool Throws<T>(Action action) where T : Exception
    {
        try { action(); return false; }
        catch (T) { return true; }
    }
}
