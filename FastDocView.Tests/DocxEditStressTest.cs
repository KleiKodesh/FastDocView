using System.Diagnostics;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Editing cost on a big held body (in-memory mode forced): typing at the start / middle / end, Enter, Backspace join,
/// undo / redo of typing, a pasted range, select-all bold, save, journal size. Prints the times; checks that undo and
/// redo of typing cost about what typing does (no scan of the body), so a regression shows.
/// Run: FastDocView.Tests --edit-stress [paragraphs] (default 50000).
/// </summary>
public static class DocxEditStressTest
{
    private const int HeadingBlock = 9, PageBreakBlock = 12;

    /// <summary>
    /// A real file, opened as the app opens it (its own index mode: a big one gets a sidecar index): open, typing at the
    /// start / middle / end, undo, Enter (refused in sidecar mode), save. Times only; the file is copied first.
    /// Run: FastDocView.Tests --edit-stress-file &lt;a .docx&gt;.
    /// </summary>
    /// <summary>
    /// Runs a range edit and checks that it held what it changed once: the managed heap kept after it (full collections
    /// before and after) grows by at most 1.25 x the bytes it put in + 16 MB (the change's new bytes are held once, in its
    /// buffers; the undo step keeps piece references, never a copy of the removed or inserted bytes). Prints both.
    /// </summary>
    internal static void MemoryBounded(DocxWindowedDocument document, string what, Action action)
    {
        long before = GC.GetTotalMemory(true);
        long allocatedBefore = GC.GetTotalAllocatedBytes(true);
        action();
        long allocated = GC.GetTotalAllocatedBytes(true) - allocatedBefore;
        long kept = GC.GetTotalMemory(true) - before;
        var (removed, inserted) = document.LastChangeBytesForTest;
        double mb = 1024.0 * 1024;
        Console.WriteLine($"   {what}: heap kept {kept / mb:F1} MB, allocated {allocated / mb:F1} MB (took out {removed / mb:F1} MB, put in {inserted / mb:F1} MB)");
        TestReport.Check(kept <= inserted * 5 / 4 + (16L << 20), $"{what}: the heap kept {kept / mb:F1} MB <= 1.25 x the {inserted / mb:F1} MB put in + 16 MB");
    }

    public static void RunFile(string source)
    {
        TestReport.Step($"Docx edit stress on a real file: {Path.GetFileName(source)} ({new FileInfo(source).Length / 1024} KB)");
        string folder = Path.Combine(TestReport.OutputDirectory, "edit-stress");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "real-" + Path.GetFileName(source));
        File.Copy(source, path, overwrite: true);
        void Line(string what, double ms) => Console.WriteLine($"   {what,-44} {ms,10:F2}");
        var watch = Stopwatch.StartNew();
        DocxWindowedDocument document = DocxWindowedDocument.Open(path);
        document.ScanAhead(int.MaxValue);
        Line($"open + whole index ({document.BlockCount} blocks)", watch.Elapsed.TotalMilliseconds);
        string Holding()
        {
            var (whole, bytes) = document.BodyHoldingForTest;
            return $"{(whole ? "body held whole in memory" : "body read from the file in windows")}, {bytes / (1024.0 * 1024):F1} MB";
        }
        Console.WriteLine($"   body at open: {Holding()}");
        int Paragraph(int from)
        {
            for (int block = from; block < document.BlockCount; block++)
                try { if (document.ParagraphText(block).Length > 3) return block; } catch (DocxEditRefusedException) { }
            return -1;
        }
        foreach ((string where, int at) in new[] { ("start", 0), ("middle", document.BlockCount / 2), ("end", Math.Max(0, document.BlockCount - 50)) })
        {
            int block = Paragraph(at);
            if (block < 0) continue;
            var times = new List<double>();
            for (int i = 0; i < 11; i++)
            {
                watch.Restart();
                // sidecar mode takes run edits only (the page's paragraph edits are refused there: no body held)
                if (document.EditsParagraphs) document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(i, 0, "x", ContinuesUndoStep: i > 0));
                else document.ApplyEdit(block, new DocxRunInsertText(0, 0, "x"));
                times.Add(watch.Elapsed.TotalMilliseconds);
            }
            times.Sort();
            Line($"typing per key, {where} (median of 11{(document.EditsParagraphs ? "" : ", run edit")})", times[5]);
            watch.Restart();
            document.Undo();
            Line($"undo typing, {where}", watch.Elapsed.TotalMilliseconds);
            watch.Restart();
            try
            {
                document.ApplyParagraphEdit(block, new DocxParagraphSplit(0, 1));
                Line($"Enter, {where}", watch.Elapsed.TotalMilliseconds);
                watch.Restart();
                document.Undo();
                Line($"undo Enter, {where}", watch.Elapsed.TotalMilliseconds);
            }
            catch (DocxEditRefusedException refused) { Console.WriteLine($"   Enter, {where}: refused ({refused.Message})"); }
        }
        if (document.EditsParagraphs)
        {
            int middle = Paragraph(document.BlockCount / 2);
            void Timed(string what, Action action)
            {
                watch.Restart();
                try { action(); Line(what, watch.Elapsed.TotalMilliseconds); }
                catch (DocxEditRefusedException refused) { Console.WriteLine($"   {what}: refused ({refused.Message})"); }
            }
            Timed("join (Backspace at a paragraph start), middle", () => document.ApplyParagraphEdit(middle, new DocxParagraphJoinNext()));
            Timed("undo join", () => document.Undo());
            string[] pasted = Enumerable.Range(0, 10000).Select(i => "pasted line " + i + " of about a hundred bytes of ordinary text for the stress run here").ToArray();
            Timed("paste 10k lines (~1 MB), middle", () => document.ApplyParagraphEdit(middle, new DocxParagraphReplaceRange(0, middle, 0, pasted)));
            Timed("undo paste", () => document.Undo());
            string[] big = Enumerable.Range(0, 100000).Select(i => "pasted line " + i + " of about a hundred bytes of ordinary text for the stress run here").ToArray();
            Timed("paste 100k lines (~10 MB), middle", () => document.ApplyParagraphEdit(middle, new DocxParagraphReplaceRange(0, middle, 0, big)));
            if (document.CanUndo) document.Undo();
            Timed("memory of the 10 MB paste", () => MemoryBounded(document, "paste 10 MB", () => document.ApplyParagraphEdit(middle, new DocxParagraphReplaceRange(0, middle, 0, big))));
            Timed("undo 10 MB paste", () => document.Undo());
            DocxPastedParagraph[] rich = RichPaste(10000);
            Timed("rich paste 10k paragraphs (~1 MB), middle", () => document.ApplyParagraphEdit(middle, new DocxParagraphReplaceRangeFormatted(0, middle, 0, rich)));
            Timed("undo rich paste", () => document.Undo());
            DocxPastedParagraph[] bigRich = RichPaste(100000);
            Timed("rich paste 100k paragraphs (~10 MB), middle", () => document.ApplyParagraphEdit(middle, new DocxParagraphReplaceRangeFormatted(0, middle, 0, bigRich)));
            Timed("undo rich 10 MB paste", () => document.Undo());
            int lastParagraph = Enumerable.Range(0, document.BlockCount).Reverse().First(b => { try { document.ParagraphText(b); return true; } catch (DocxEditRefusedException) { return false; } });
            bool bolded = false;
            Timed("select-all bold", () => { document.ApplyParagraphEdit(Paragraph(0), new DocxParagraphFormatRange(0, lastParagraph, 0, new DocxRunFormat(Bold: true))); bolded = true; });
            if (bolded)
            {
                // only a bold that was made is undone (a refused one changed nothing)
                Timed("undo bold", () => document.Undo());
                Timed("memory of select-all bold", () => MemoryBounded(document, "select-all bold", () => document.ApplyParagraphEdit(Paragraph(0), new DocxParagraphFormatRange(0, lastParagraph, 0, new DocxRunFormat(Bold: true)))));
                Timed("undo bold", () => document.Undo());
            }
            // Home > Font's newer kinds over the whole document (one edit each, one undo step)
            foreach ((string name, DocxRunFormat font) in new (string, DocxRunFormat)[]
            {
                ("strikethrough", new DocxRunFormat { Strike = true }),
                ("superscript", new DocxRunFormat { VertAlign = "superscript" }),
                ("grow font", new DocxRunFormat { GrowSteps = 1 }),
                ("font name", new DocxRunFormat { FontName = "David" }),
                ("change case upper", new DocxRunFormat { ChangeCase = "upper" }),
            })
            {
                bool made = false;
                Timed($"select-all {name}", () => { made = document.ApplyParagraphEdit(Paragraph(0), new DocxParagraphFormatRange(0, lastParagraph, 0, font)).Changed; });
                if (made) Timed($"undo {name}", () => document.Undo());
            }
            document.ApplyParagraphEdit(Paragraph(0), new DocxParagraphReplaceText(0, 0, "y"));
        }
        else document.ApplyEdit(Paragraph(0), new DocxRunInsertText(0, 0, "y"));
        int blocksBeforeSave = document.BlockCount;
        int firstBlock = Paragraph(0);
        string firstText = document.ParagraphText(firstBlock);
        watch.Restart();
        document.SaveEdits();
        Line("save (after the edits above)", watch.Elapsed.TotalMilliseconds);
        var process = System.Diagnostics.Process.GetCurrentProcess();
        process.Refresh();
        Console.WriteLine($"   body after the edits: {Holding()}");
        Line("process memory: peak working set (MB)", process.PeakWorkingSet64 / 1048576.0);
        Line("process memory: private bytes now (MB)", process.PrivateMemorySize64 / 1048576.0);
        Line("managed heap now (MB)", GC.GetTotalMemory(false) / 1048576.0);
        document.Dispose();
        using DocxWindowedDocument reopened = DocxWindowedDocument.Open(path);
        reopened.ScanAhead(int.MaxValue);
        TestReport.Check(reopened.BlockCount == blocksBeforeSave && reopened.ParagraphText(firstBlock) == firstText,
                         $"the saved file reopens with the edited document's {blocksBeforeSave} blocks ({reopened.BlockCount}) and its first edit");
    }

    public static void Run(int paragraphs)
    {
        TestReport.Step($"Docx edit stress: {paragraphs} paragraphs");
        string folder = Path.Combine(TestReport.OutputDirectory, "edit-stress");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "stress.docx");
        File.Delete(path);
        using (var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create))
        {
            void Entry(string name, string text)
            {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
                writer.Write(text);
            }
            Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/></Types>");
            Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
            // Normal and heading 1 (Home > Styles' select-all timing)
            Entry("word/styles.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:qFormat/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:rPr><w:b/><w:sz w:val=\"32\"/></w:rPr></w:style></w:styles>");
            Entry("word/numbering.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
            Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            var body = new System.Text.StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>");
            for (int i = 0; i < paragraphs; i++)
                if (i == HeadingBlock) body.Append("<w:p><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:r><w:t>A heading here</w:t></w:r></w:p>");
                else if (i is >= 14 and <= 18 or >= 40 and <= 45 || i % 997 == 500)
                    body.Append("<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>List item ").Append(i).Append("</w:t></w:r></w:p>");
                else if (i == PageBreakBlock) body.Append("<w:p><w:r><w:t>before</w:t></w:r><w:r><w:br w:type=\"page\"/><w:t>after the break</w:t></w:r></w:p>");
                else body.Append("<w:p><w:r><w:t xml:space=\"preserve\">Paragraph ").Append(i).Append(" with some ordinary text to type in and edit.</w:t></w:r></w:p>");
            body.Append("<w:sectPr/></w:body></w:document>");
            Entry("word/document.xml", body.ToString());
        }
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        var results = new List<(string, double)>();
        var treeProblems = new List<string>();
        DocxWindowedDocument? opened = null;
        double Time(string what, Action action)
        {
            long forEdit = DocxRandomAccessIndex.RecordsForEditTicks, replace = DocxRandomAccessIndex.RecordsReplaceTicks,
                 index = DocxRandomAccessIndex.WithBlocksReplacedTicks, rescan = DocxWindowedDocument.WholeRescanTicksForTest;
            var watch = Stopwatch.StartNew();
            action();
            double ms = watch.Elapsed.TotalMilliseconds;
            results.Add((what, ms));
            static double Ms(long ticks) => ticks * 1000.0 / Stopwatch.Frequency;
            Console.WriteLine($"   {what,-40} {ms,10:F2}   (index update {Ms(DocxRandomAccessIndex.WithBlocksReplacedTicks - index):F2}: RecordsForEdit {Ms(DocxRandomAccessIndex.RecordsForEditTicks - forEdit):F2}, records.Replace {Ms(DocxRandomAccessIndex.RecordsReplaceTicks - replace):F2}; whole rescan {Ms(DocxWindowedDocument.WholeRescanTicksForTest - rescan):F2})");
            // after every step: the live body's piece tree has the index's blocks (not timed)
            if (opened is not null && !opened.LiveTreeMatchesIndex(out string treeProblem)) treeProblems.Add($"{what}: {treeProblem}");
            // and the index answers as a fresh scan of the body does (list labels, notes, anchors; not timed)
            if (opened is not null && opened.HasLiveBodyForTest && !opened.LiveIndexMatchesFreshScan(out string scanProblem)) treeProblems.Add($"{what}: {scanProblem}");
            return ms;
        }
        string journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        Time("open (in-memory, whole index)", () => { opened = DocxWindowedDocument.Open(path, policy); opened.ScanAhead(int.MaxValue); });
        using (DocxWindowedDocument document = opened!)
        {
            document.AttachJournal(journals);
            int n = document.BlockCount - 1;
            Time("first edit (start)", () => document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "a")));
            double typing = 0;
            foreach ((string where, int block) in new[] { ("start", 1), ("middle", n / 2), ("end", n - 1) })
            {
                var times = new List<double>();
                for (int i = 0; i < 20; i++)
                {
                    var watch = Stopwatch.StartNew();
                    document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(i, 0, "x", ContinuesUndoStep: i > 0));
                    times.Add(watch.Elapsed.TotalMilliseconds);
                }
                times.Sort();
                results.Add(($"typing per key, {where} (median)", times[10]));
                typing = Math.Max(typing, times[10]);
            }
            var undos = new List<double>();
            var redos = new List<double>();
            for (int i = 0; i < 11; i++)
            {
                var watch = Stopwatch.StartNew();
                document.Undo();
                undos.Add(watch.Elapsed.TotalMilliseconds);
                watch.Restart();
                document.Redo();
                redos.Add(watch.Elapsed.TotalMilliseconds);
            }
            undos.Sort();
            redos.Sort();
            double undo = undos[5], redo = redos[5];
            results.Add(("undo typing (median of 11)", undo));
            results.Add(("redo typing (median of 11)", redo));
            var splits = new List<double>();
            var joins = new List<double>();
            var undoJoins = new List<double>();
            var splitIndexUpdates = new List<double>();
            for (int i = 0; i < 11; i++)
            {
                int at = n / 4 + i * (n / 25);
                long ticks = DocxRandomAccessIndex.WithBlocksReplacedTicks;
                var watch = Stopwatch.StartNew();
                document.ApplyParagraphEdit(at, new DocxParagraphSplit(0, 3));
                splits.Add(watch.Elapsed.TotalMilliseconds);
                splitIndexUpdates.Add((DocxRandomAccessIndex.WithBlocksReplacedTicks - ticks) * 1000.0 / Stopwatch.Frequency);
                watch.Restart();
                document.ApplyParagraphEdit(at, new DocxParagraphJoinNext());
                joins.Add(watch.Elapsed.TotalMilliseconds);
                watch.Restart();
                document.Undo();
                undoJoins.Add(watch.Elapsed.TotalMilliseconds);
            }
            foreach ((string what, List<double> times) in new[] { ("Enter (split) (median of 11)", splits), ("Enter: index update alone, WithBlocksReplaced (median of 11)", splitIndexUpdates), ("Backspace join (median of 11)", joins), ("undo join (median of 11)", undoJoins) })
            {
                times.Sort();
                results.Add((what, times[5]));
                Console.WriteLine($"   {what,-40} {times[5],10:F2}");
            }
            string[] pasted = Enumerable.Range(0, 10000).Select(i => "pasted line " + i + " of about a hundred bytes of ordinary text for the stress run here").ToArray();
            Time("paste 10k lines (~1 MB), middle", () => document.ApplyParagraphEdit(n / 2, new DocxParagraphReplaceRange(0, n / 2, 0, pasted)));
            Time("undo paste", () => document.Undo());
            string[] big = Enumerable.Range(0, 100000).Select(i => "pasted line " + i + " of about a hundred bytes of ordinary text for the stress run here").ToArray();
            Time("paste 100k lines (~10 MB), middle", () => document.ApplyParagraphEdit(n / 2, new DocxParagraphReplaceRange(0, n / 2, 0, big)));
            Time("undo 10 MB paste", () => document.Undo());
            DocxPastedParagraph[] rich = RichPaste(10000);
            Time("rich paste 10k paragraphs (~1 MB), middle", () => document.ApplyParagraphEdit(n / 2, new DocxParagraphReplaceRangeFormatted(0, n / 2, 0, rich)));
            Time("undo rich paste", () => document.Undo());
            DocxPastedParagraph[] bigRich = RichPaste(100000);
            Time("rich paste 100k paragraphs (~10 MB), middle", () => document.ApplyParagraphEdit(n / 2, new DocxParagraphReplaceRangeFormatted(0, n / 2, 0, bigRich)));
            Time("undo rich 10 MB paste", () => document.Undo());
            MemoryBounded(document, "paste 10 MB", () => document.ApplyParagraphEdit(n / 2, new DocxParagraphReplaceRange(0, n / 2, 0, big)));
            document.Undo();
            MemoryBounded(document, "select-all bold", () => document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, document.BlockCount - 2, 1, new DocxRunFormat(Bold: true))));
            document.Undo();
            // the cost of the harness's tree-bounds checks (every splice and index swap against the piece tree), off and on
            bool verifies = DocxWindowedDocument.VerifiesTreeBoundsForTest;
            foreach (bool on in new[] { false, true, false, true })     // twice each, alternating: the first pass also warms up
            {
                DocxWindowedDocument.VerifiesTreeBoundsForTest = on;
                var keys = new List<double>();
                var bolds = new List<double>();
                for (int i = 0; i < 11; i++)
                {
                    var watch = Stopwatch.StartNew();
                    document.ApplyParagraphEdit(n / 2, new DocxParagraphReplaceText(0, 0, "k"));
                    keys.Add(watch.Elapsed.TotalMilliseconds);
                    document.Undo();
                }
                for (int i = 0; i < 5; i++)
                {
                    var watch = Stopwatch.StartNew();
                    document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, document.BlockCount - 2, 1, new DocxRunFormat(Bold: true)));
                    bolds.Add(watch.Elapsed.TotalMilliseconds);
                    document.Undo();
                }
                keys.Sort();
                bolds.Sort();
#if DEBUG
                const string build = "Debug build: the checks are always on, off means nothing";
#else
                const string build = "Release build";
#endif
                Console.WriteLine($"   tree-bounds checks {(on ? "on " : "off")} ({build}): typing per key {keys[5]:F2} ms, select-all bold {bolds[2]:F2} ms (medians)");
            }
            DocxWindowedDocument.VerifiesTreeBoundsForTest = verifies;
            int scannedChecks = DocxWindowedDocument.TreeMatchFromScannedStartsForTest;
            Time("select-all bold", () => document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, document.BlockCount - 2, 1, new DocxRunFormat(Bold: true))));
            TestReport.Check(DocxWindowedDocument.TreeMatchFromScannedStartsForTest > scannedChecks,
                             "select-all bold checks the tree against the rescan's own block starts (no span scan)");
            // on the bolded text: the clears change every paragraph (each undone before the next; the bold undone last)
            Time("select-all clear character formatting", () => document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, document.BlockCount - 2, 1, new DocxRunFormat(Clear: true))));
            Time("undo clear character formatting", () => document.Undo());
            Time("select-all clear all formatting", () => document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, document.BlockCount - 2, 1, new DocxRunFormat(Clear: true), ResetParagraphs: true)));
            Time("undo clear all formatting", () => document.Undo());
            Time("undo bold", () => document.Undo());
            // Home > Font: Grow Font (Ctrl+Shift+>) over every paragraph, one edit, one undo step
            Time("select-all grow font", () => document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, document.BlockCount - 2, 1, new DocxRunFormat { GrowSteps = 1 })));
            Time("undo grow font", () => document.Undo());
            // Home > Paragraph: select-all alignment and bullets (paragraph properties of every paragraph, one edit, one undo step)
            Time("select-all align center", () => document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(document.BlockCount - 2, new DocxParagraphFormat { Alignment = "center" })));
            Time("undo align center", () => document.Undo());
            Time("select-all bullets", () => document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(document.BlockCount - 2, new DocxParagraphFormat { List = "bullet:\u2022" })));
            Time("undo bullets", () => document.Undo());
            // Home > Styles: a style from the gallery on every paragraph (one edit, one undo step)
            Time("select-all style heading 1", () => document.ApplyParagraphEdit(0, new DocxParagraphSetStyle(document.BlockCount - 2, "heading 1")));
            Time("undo style heading 1", () => document.Undo());
            int last = document.BlockCount - 2;
            Time("select-all delete", () => document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, last, document.ParagraphText(last).Length, [""])));
            Time("undo select-all delete", () => document.Undo());
            // find / replace (the page's find widget): a whole-document find in the page's steps, Replace All of every
            // "ordinary" (one per plain paragraph) as one edit, its undo, and a regex Replace All
            var find = new DocxFindOptions("ordinary", WholeWord: true);
            int hitBlocks = 0, matchesFound = 0;
            Time("find whole doc (2000-block steps)", () =>
            {
                for (int from = 0; from >= 0;)
                {
                    DocxFindStep step = document.FindInParagraphs(from, 2000, find);
                    hitBlocks += step.HitBlocks.Length;
                    matchesFound += step.HitCounts.Sum();
                    from = step.NextBlock;
                }
            });
            Console.WriteLine($"   ({hitBlocks} hit paragraphs, {matchesFound} matches)");
            int lastBlock = document.BlockCount - 2;
            DocxEditOutcome replacedAll = default;
            Time("Replace All (one edit)", () => replacedAll = document.ApplyParagraphEdit(0, new DocxParagraphReplaceMatches(lastBlock, find, "plain")));
            Time("undo Replace All", () => document.Undo());
            Time("redo Replace All", () => document.Redo());
            Time("undo Replace All again", () => document.Undo());
            DocxEditOutcome regexAll = default;
            Time("regex Replace All (Paragraph (\\d+))", () => regexAll = document.ApplyParagraphEdit(0,
                new DocxParagraphReplaceMatches(lastBlock, new DocxFindOptions(@"Paragraph (\d+)", MatchCase: true, IsRegex: true), "P$1")));
            Time("undo regex Replace All", () => document.Undo());
            DocxEditOutcome replacedOne = default;
            int oneAt = document.FindInParagraphs(n / 2, 2000, find).HitBlocks[0];
            Time("Replace one (middle)", () => replacedOne = document.ApplyParagraphEdit(oneAt, new DocxParagraphReplaceMatches(oneAt, find, "plain", Occurrence: 0)));
            {
                // a paragraph holding a bookmark, a PAGE field and an XE entry put in (range items carried by the block records)
                int at = document.BlockCount / 2;
                string ranged = "<w:p><w:bookmarkStart w:id=\"901\" w:name=\"stressMark\"/><w:r><w:t xml:space=\"preserve\">Marked text </w:t></w:r><w:bookmarkEnd w:id=\"901\"/>"
                    + "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"
                    + "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> XE \"stress\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
                string blockBefore = document.BlockXmlForTest(at);
                Time("bookmark + field + XE paragraph put in (middle)", () => document.SpliceBlocksForTest(at, at, blockBefore + ranged));
                DocxRandomAccessIndex placed = document.CurrentIndex;
                TestReport.Check(placed.BlockOfBookmark("stressMark") == at + 1 && placed.IndexEntries.Any(e => e.EndsWith("\u0001 XE \"stress\" ", StringComparison.Ordinal) && e.StartsWith((at + 1) + "\u0001", StringComparison.Ordinal))
                                 && placed.OpenFieldsAt(at + 1) is null && placed.OpenFieldsAt(at + 2) is null,
                                 $"the bookmark is at block {at + 1} ({placed.BlockOfBookmark("stressMark")}), its XE entry there, no field left open after it");
                Time("undo bookmark + field paragraph", () => document.Undo());
                Time("the same paragraph put in again (warm)", () => document.SpliceBlocksForTest(at, at, blockBefore + ranged.Replace("stressMark", "stressMarkAgain")));
                Time("undo it", () => document.Undo());
            }
            document.Undo();
            TestReport.Check(replacedAll.Replaced == matchesFound && replacedAll.Replaced > 0 && regexAll.Replaced > 0 && replacedOne.Replaced == 1,
                             $"Replace All replaced every match the find counted ({replacedAll.Replaced} of {matchesFound}); regex {regexAll.Replaced}; one {replacedOne.Replaced}");
            long JournalBytes() => Directory.GetFiles(journals, "*", SearchOption.AllDirectories).Sum(f => new FileInfo(f).Length);
            long before = JournalBytes();
            var tenThousand = Stopwatch.StartNew();
            for (int i = 0; i < 10000; i++)
            {
                int block = 3 + i % 1000 * (n / 1000);
                if (i % 100 == 99) document.ApplyParagraphEdit(block, new DocxParagraphSplit(0, 2));
                else document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "k"));
            }
            results.Add(("10k edits (1% Enter), total ms", tenThousand.Elapsed.TotalMilliseconds));
            results.Add(("journal growth over 10k edits, KB", (JournalBytes() - before) / 1024.0));
            var afterTenThousand = new List<double>();
            for (int i = 0; i < 21; i++)
            {
                var watch = Stopwatch.StartNew();
                document.ApplyParagraphEdit(n / 2, new DocxParagraphReplaceText(i, 0, "y", ContinuesUndoStep: i > 0));
                afterTenThousand.Add(watch.Elapsed.TotalMilliseconds);
            }
            afterTenThousand.Sort();
            results.Add(("typing per key after the 10k edits, middle (median)", afterTenThousand[10]));
            var undosAfter = new List<double>();
            for (int i = 0; i < 11; i++)
            {
                document.ApplyParagraphEdit(n / 3 + i * 7, new DocxParagraphReplaceText(0, 0, "u"));
                var watch = Stopwatch.StartNew();
                document.Undo();
                undosAfter.Add(watch.Elapsed.TotalMilliseconds);
                document.Redo();
            }
            undosAfter.Sort();
            results.Add(($"undo after the 10k edits ({document.LivePieceCountForTest()} pieces, median of 11)", undosAfter[5]));
            TestReport.Check(document.LiveTreeMatchesIndex(out string afterProblem), $"the piece tree has the index's blocks after the 10k edits {afterProblem}");
            Time("save after the 10k edits", () => document.SaveEdits());
            foreach ((string what, double value) in results) Console.WriteLine($"   {what,-40} {value,10:F2}");
            TestReport.Check(treeProblems.Count == 0, $"the piece tree has the index's blocks after every timed step {string.Join("; ", treeProblems.Take(3))}");
            TestReport.Check(undo < Math.Max(5, typing * 10) && redo < Math.Max(5, typing * 10),
                             $"undo / redo of typing local (undo {undo:F1} ms, redo {redo:F1} ms, typing {typing:F2} ms)");
        }
        CheckShiftedUndoRedo(path, policy);
        RunNotes(paragraphs, folder, policy);
    }

    /// <summary>
    /// Footnote editing on a big held body with a note every 10th paragraph: insert at the start (every later note numbered
    /// again), middle and end, its undo / redo, the note's text, delete; each against a whole scan of the body.
    /// </summary>
    private static void RunNotes(int paragraphs, string folder, WordIndexPolicy policy)
    {
        TestReport.Step($"Docx footnote edit stress: {paragraphs} paragraphs, a note every 10th");
        string path = Path.Combine(folder, "stress-notes-v1.docx");
        File.Delete(path);
        const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        using (var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create))
        {
            void Entry(string name, string text)
            {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
                writer.Write(text);
            }
            Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/footnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/></Types>");
            Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes\" Target=\"footnotes.xml\"/></Relationships>");
            var body = new System.Text.StringBuilder($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>");
            var notes = new System.Text.StringBuilder($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:footnotes {W}><w:footnote w:type=\"separator\" w:id=\"0\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type=\"continuationSeparator\" w:id=\"1\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>");
            int id = 2;
            for (int i = 0; i < paragraphs; i++)
            {
                body.Append("<w:p><w:r><w:t xml:space=\"preserve\">Paragraph ").Append(i).Append(" with some ordinary text to type in and edit.</w:t></w:r>");
                if (i % 10 == 5)
                {
                    body.Append("<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"").Append(id).Append("\"/></w:r>");
                    notes.Append("<w:footnote w:id=\"").Append(id).Append("\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> note of paragraph ").Append(i).Append("</w:t></w:r></w:p></w:footnote>");
                    id++;
                }
                body.Append("</w:p>");
            }
            body.Append("<w:sectPr/></w:body></w:document>");
            notes.Append("</w:footnotes>");
            Entry("word/document.xml", body.ToString());
            Entry("word/footnotes.xml", notes.ToString());
        }
        var watch = Stopwatch.StartNew();
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        double open = watch.Elapsed.TotalMilliseconds;
        Console.WriteLine($"   {"open + whole index (" + document.CurrentIndex.NoteReferences.Length + " notes)",-44} {open,10:F2}");
        document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "a"));     // the live body made (first edit)
        double Median(Func<int, Action> make, string what)
        {
            var times = new List<double>();
            for (int i = 0; i < 11; i++)
            {
                // the edit before this one against a fresh scan of the body (not timed)
                if (!document.LiveIndexMatchesFreshScan(out string problem)) TestReport.Check(false, $"{what}, step {i}: {problem}");
                Action action = make(i);
                var timer = Stopwatch.StartNew();
                action();
                times.Add(timer.Elapsed.TotalMilliseconds);
            }
            times.Sort();
            Console.WriteLine($"   {what + " (median of 11)",-44} {times[5],10:F2}");
            return times[5];
        }
        int n = document.BlockCount - 1;
        double insertStart = 0;
        foreach ((string where, int block) in new[] { ("start", 2), ("middle", n / 2), ("end", n - 2) })
        {
            double insert = Median(_ => () => { document.ApplyParagraphEdit(block, new DocxParagraphInsertNote(3)); document.Undo(); }, $"insert note + undo, {where}");
            if (where == "start") insertStart = insert;
        }
        int before = document.CurrentIndex.NoteReferences.Length;
        Median(i => () => document.ApplyParagraphEdit(2 + i, new DocxParagraphInsertNote(0)), "insert note at the start (renumbers all)");
        int lastNumber = document.CurrentIndex.NoteReferences[^1].Number;
        Median(_ => () => document.Undo(), "undo insert");
        Median(_ => () => document.Redo(), "redo insert");
        Median(i => () => document.ApplyParagraphEdit(n / 2 - n / 2 % 10 + 5, new DocxParagraphSetNoteText(0, ["edited note " + i])), "note text edit, middle");
        Median(_ => () => document.Undo(), "undo note text");
        Median(i => () => document.ApplyParagraphEdit(15 + i * 10, new DocxParagraphDeleteNote(0)), "delete note (renumbers the rest)");
        TestReport.Check(lastNumber == before + 11 && document.CurrentIndex.NoteReferences.Length == before, $"numbers counted on: last {lastNumber} after 11 inserts over {before}");
        TestReport.Check(insertStart < open / 4, $"inserting a note is local: {insertStart:F2} ms with undo, a whole open + index {open:F0} ms");
        Median(i => () => document.ApplyParagraphEdit(4 + i * 3, new DocxParagraphSplit(0, 0)), "Enter before the notes (moves them all)");
        TestReport.Check(document.LiveIndexMatchesFreshScan(out string notesProblem),
                         $"after note inserts / deletes / undo / Enter: note references, numbers, anchors as a fresh scan finds them {notesProblem}");
        watch.Restart();
        document.SaveEdits();
        Console.WriteLine($"   {"save (footnotes.xml rewritten)",-44} {watch.Elapsed.TotalMilliseconds,10:F2}");
    }

    /// <summary>Every block drawn in windows of its own (each read from its span's anchor, as scrolling reads them).</summary>
    private static string[] Windows(DocxWindowedDocument document, int count)
    {
        var html = new List<string>();
        for (int first = 0; first < count; first += 300)
            html.AddRange(document.RenderBlocks(first, Math.Min(300, count - first)).Select(b => b.Html));
        return html.ToArray();
    }

    /// <summary>After typing, undo and redo (the index shifted, not scanned) every block reads as a fresh scan of the saved file finds it.</summary>
    private static void CheckShiftedUndoRedo(string path, WordIndexPolicy policy)
    {
        string[] xml, html;
        int[] lengths;
        string headings, pages;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            // a plain byte-array model of the body: every change the live body makes is applied to it too
            byte[] model = [];
            model = document.ObserveLiveBodyForTest((start, removed, inserted) =>
            {
                var next = new byte[model!.Length - removed + inserted.Length];
                Buffer.BlockCopy(model, 0, next, 0, (int)start);
                Buffer.BlockCopy(inserted, 0, next, (int)start, inserted.Length);
                Buffer.BlockCopy(model, (int)start + removed, next, (int)start + inserted.Length, model.Length - (int)start - removed);
                model = next;
            });
            int steps = 0;
            void TreeMatches(DocxWindowedDocument document, string step)
            {
                if (!document.LiveTreeMatchesIndex(out string problem)) TestReport.Check(false, $"piece tree vs index after {step}: {problem}");
                // every 3 steps: the body against the model, and a fresh scan of the model against the index
                if (++steps % 3 == 0 && !document.LiveMatchesModel(model, out string modelProblem)) TestReport.Check(false, $"body vs model after {step}: {modelProblem}");
            }
            for (int i = 0; i < 5; i++) document.ApplyParagraphEdit(7, new DocxParagraphReplaceText(i, 0, "typed", ContinuesUndoStep: i > 0));
            TreeMatches(document, "for (int i = 0; i < 5; i++) document.ApplyParagraphEdit(7, n");
            document.ApplyParagraphEdit(3, new DocxParagraphReplaceText(0, 4, ""));
            TreeMatches(document, "document.ApplyParagraphEdit(3, new DocxParagraphReplaceText(");
            document.Undo();
            TreeMatches(document, "document.Undo();");
            document.Undo();
            TreeMatches(document, "document.Undo();");
            document.Redo();
            TreeMatches(document, "document.Redo();");
            // blocks come and go (split, join, paste, delete, bold), around a heading and a page break, then undo / redo
            int middle = document.BlockCount / 2;
            document.ApplyParagraphEdit(middle, new DocxParagraphSplit(0, 4));
            TreeMatches(document, "document.ApplyParagraphEdit(middle, new DocxParagraphSplit(0");
            document.ApplyParagraphEdit(1, new DocxParagraphSplit(0, 2));
            TreeMatches(document, "document.ApplyParagraphEdit(1, new DocxParagraphSplit(0, 2))");
            document.ApplyParagraphEdit(HeadingBlock, new DocxParagraphSplit(0, 3));
            TreeMatches(document, "document.ApplyParagraphEdit(HeadingBlock, new DocxParagraphS");
            document.ApplyParagraphEdit(middle, new DocxParagraphJoinNext());
            TreeMatches(document, "document.ApplyParagraphEdit(middle, new DocxParagraphJoinNex");
            document.ApplyParagraphEdit(5, new DocxParagraphFormatRange(1, 4000, 3, new DocxRunFormat(Bold: true)));
            TreeMatches(document, "document.ApplyParagraphEdit(5, new DocxParagraphFormatRange(");
            document.ApplyParagraphEdit(100, new DocxParagraphReplaceRange(1, 2500, 2, [""]));
            TreeMatches(document, "document.ApplyParagraphEdit(100, new DocxParagraphReplaceRan");
            document.Undo();
            TreeMatches(document, "document.Undo();");
            document.Undo();
            TreeMatches(document, "document.Undo();");
            document.Redo();
            TreeMatches(document, "document.Redo();");
            // raw pasted XML with body-level whitespace before its first block: trimmed once, body and index alike
            document.SpliceBlocksForTest(60, 60, "\r\n  <w:p><w:r><w:t>pasted after whitespace</w:t></w:r></w:p>\n<w:p><w:r><w:t>second</w:t></w:r></w:p>");
            TreeMatches(document, "paste with leading whitespace");
            bool pasteMatches = document.LiveMatchesModel(model, out string pasteProblem);
            TestReport.Check(document.ParagraphText(60) == "pasted after whitespace" && document.ParagraphText(61) == "second" && pasteMatches
                             && document.LiveBytesAtBlockForTest(60, 5) == "<w:p>",
                             $"a paste with leading whitespace: blocks, body and index agree, block 60 starts at its <w:p> {pasteProblem}");
            document.Undo();
            TreeMatches(document, "undo paste with leading whitespace");
            // the single-block path (typing's ReplaceLiveBlockLocked) trims the same whitespace
            document.ReplaceBlockXmlForTest(62, "\r\n\t <w:p><w:r><w:t>typed after whitespace</w:t></w:r></w:p>");
            TreeMatches(document, "single block with leading whitespace");
            bool singleMatches = document.LiveMatchesModel(model, out string singleProblem);
            TestReport.Check(document.ParagraphText(62) == "typed after whitespace" && singleMatches && document.LiveBytesAtBlockForTest(62, 5) == "<w:p>",
                             $"one block replaced with leading whitespace: trimmed, body and index agree {singleProblem}");
            document.Undo();
            TreeMatches(document, "undo single block with leading whitespace");
            // last: a big paste whose new span anchors must carry the list state from before it (items 14-18 count on after it)
            int item40 = Enumerable.Range(0, document.BlockCount).First(b => document.ParagraphText(b) == "List item 40");
            document.ApplyParagraphEdit(item40 - 4, new DocxParagraphReplaceRange(2, item40 - 2, 5, Enumerable.Range(0, 12000).Select(i => "pasted line number " + i).ToArray()));
            TreeMatches(document, "document.ApplyParagraphEdit(item40 - 4, new DocxParagraphRep");
            document.ApplyParagraphEdit(PageBreakBlock + 1, new DocxParagraphJoinNext());
            TreeMatches(document, "document.ApplyParagraphEdit(PageBreakBlock + 1, new DocxPara");
            document.ApplyParagraphEdit(PageBreakBlock + 1, new DocxParagraphSplit(0, 1));
            TreeMatches(document, "document.ApplyParagraphEdit(PageBreakBlock + 1, new DocxPara");
            document.Undo();
            TreeMatches(document, "document.Undo();");
            TestReport.Check(document.LiveRestoreRoundTrip(() =>
                {
                    document.ApplyParagraphEdit(20, new DocxParagraphSplit(0, 3));
                    document.ApplyParagraphEdit(30, new DocxParagraphReplaceText(0, 0, "restored away"));
                    document.ApplyParagraphEdit(30, new DocxParagraphJoinNext());
                    document.Undo();
                }, out string restoreProblem), $"the live body's state put back after edits reads as before, the tree with the index's blocks {restoreProblem}");
            TestReport.Check(document.LiveMatchesModel(model, out string finalModelProblem), $"the body reads as a plain model of every change, a fresh scan of it as the index {finalModelProblem}");
            // two indexes sharing the block records: after an edit changed them in place, the older index refuses to answer
            document.ApplyParagraphEdit(40, new DocxParagraphSplit(0, 2));
            DocxRandomAccessIndex older = document.CurrentIndex;
            document.ApplyParagraphEdit(44, new DocxParagraphSplit(0, 2));
            DocxRandomAccessIndex newer = document.CurrentIndex;
            static bool Refuses(Action read) { try { read(); return false; } catch (InvalidOperationException) { return true; } }
            TestReport.Check(!ReferenceEquals(older, newer) && Refuses(() => _ = older.TextLengthGroupTotals) && Refuses(() => older.EstimatedTextLength(5))
                             && Refuses(() => _ = older.Headings) && !Refuses(() => _ = newer.TextLengthGroupTotals) && !Refuses(() => newer.EstimatedTextLength(5)),
                             "an index older than the shared block records refuses to answer; the current one answers");
            // an undo failing inside the tree (after its delete) leaves body, notes and index as they were, the stacks dropped
            document.ApplyParagraphEdit(20, new DocxParagraphSplit(0, 3));
            TestReport.Check(document.UndoFailingInTreeKeepsStateForTest(out string failProblem) && document.LiveMatchesModel(model, out failProblem),
                             $"an undo failing halfway in the tree changes nothing but the stacks {failProblem}");
            int count = document.BlockCount;
            xml = Enumerable.Range(0, count).Select(document.BlockXml).ToArray();
            lengths = document.CurrentIndex.TextLengthGroupTotals.ToArray();      // the group totals the index keeps (EstimatedTextLength also reads scanned spans)
            html = Windows(document, count);
            headings = string.Join("|", document.Headings.Select(h => $"{h.BlockIndex}:{h.Level}:{h.Text}"));
            pages = string.Join("|", document.PageAnchors.Select(p => $"{p.BlockIndex}:{p.IsAtBlockStart}:{p.PageIndex}"));
            TestReport.Check(document.LiveTreeMatchesIndex(out string treeProblem),
                             $"the live body's piece tree has the index's blocks after splits, joins, paste, undo / redo {treeProblem}");
            document.SaveEdits();
        }
        using DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy);
        reopened.ScanAhead(int.MaxValue);
        int blocks = reopened.BlockCount;
        TestReport.Check(blocks == xml.Length && Enumerable.Range(0, blocks).All(b => reopened.BlockXml(b) == xml[b])
                         && reopened.CurrentIndex.TextLengthGroupTotals.SequenceEqual(lengths),
                         "after typing, splits, joins, paste, bold, delete, undo / redo: every block and text length as a fresh scan finds them");
        TestReport.Check(string.Join("|", reopened.Headings.Select(h => $"{h.BlockIndex}:{h.Level}:{h.Text}")) == headings
                         && string.Join("|", reopened.PageAnchors.Select(p => $"{p.BlockIndex}:{p.IsAtBlockStart}:{p.PageIndex}")) == pages,
                         "headings and page breaks as a fresh scan finds them");
        TestReport.Check(Windows(reopened, blocks).SequenceEqual(html), "every block drawn as a fresh scan draws it (list numbers included)");
    }

    /// <summary>A rich paste as Word's clipboard gives it: per paragraph a plain run, a bold one, an italic coloured one (~100 bytes).</summary>
    private static DocxPastedParagraph[] RichPaste(int count) => Enumerable.Range(0, count).Select(i => new DocxPastedParagraph(
    [
        new DocxPastedRun("pasted paragraph " + i + " with ", new DocxRunFormat(Clear: true)),
        new DocxPastedRun("bold words", new DocxRunFormat(Bold: true, Clear: true)),
        new DocxPastedRun(" and italic coloured text for the stress run of rich paste", new DocxRunFormat(Italic: true, Color: "C00000", Clear: true)),
    ])).ToArray();
}
