using System.IO.Compression;
using System.Text;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// One undo step over several places of the body and the parts beside it (DocxWindowedDocument.PartSteps.cs): settings, elements of a part, a part
/// made, changed or taken out; undo, redo, a save between them, a crash, a torn or failing step. Each check in a small document and a big one's mode.
/// </summary>
public static class DocxPartStepsTest
{
    private const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string W = "xmlns:w=\"" + Word + "\"";
    private const string Relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string ContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    private const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";
    private const string TrackRevisions = "<w:trackRevisions " + W + "/>", EvenAndOdd = "<w:evenAndOddHeaders " + W + "/>";
    private const int Paragraphs = 3000;

    public static void Run()
    {
        TestReport.Step("Undo steps over several places and parts");
        RunManyElements();
        RunCost();
        RunKilled();
        foreach (bool big in new[] { false, true })
        {
            RunStep(big);
            RunToldInOrder(big);
            RunElementsAndSettings(big);
            RunPartsMadeAndTakenOut(big);
            RunOutsideUndo(big);
            RunAcrossSave(big);
            RunCrash(big);
            RunRedoOverLostSteps(big);
            RunFailures(big);
            RunSettingInAPartAStepMade(big);
            RunNamesAcrossSaveAndCrash(big);
            RunOrder(big);
            RunRandom(big);
            RunBackToTheFile(big);
            RunNotesPastASave(big);
            RunSavedAs(big);
        }
    }

    private static string P(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";
    private static string Comment(int id, string text) => $"<w:comment {W} w:id=\"{id}\" w:author=\"Writer\">{P(text)}</w:comment>";
    private static string Header(string text) => $"{Head}<w:hdr {W}>{P(text)}</w:hdr>";

    /// <summary>A document with settings, two comments and a header, or with none of them.</summary>
    private static string Write(string name, bool withParts = true, int paragraphs = Paragraphs)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, name);
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text) { using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new UTF8Encoding(false)); writer.Write(text); }
        string Type(string part, string type) => $"<Override PartName=\"/word/{part}.xml\" ContentType=\"{ContentType}{type}+xml\"/>";
        string Relates(int id, string type, string target) => $"<Relationship Id=\"rId{id}\" Type=\"{Relationship}{type}\" Target=\"{target}\"/>";
        const string Relationships = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
        Entry("[Content_Types].xml", Head + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + Type("document", "document.main") + Type("styles", "styles") + (withParts ? Type("settings", "settings") + Type("comments", "comments") + Type("header1", "header") : "") + "</Types>");
        Entry("_rels/.rels", Head + Relationships + Relates(1, "officeDocument", "word/document.xml") + "</Relationships>");
        Entry("word/_rels/document.xml.rels", Head + Relationships + Relates(1, "styles", "styles.xml")
            + (withParts ? Relates(2, "settings", "settings.xml") + Relates(3, "comments", "comments.xml") + Relates(4, "header", "header1.xml") : "") + "</Relationships>");
        Entry("word/styles.xml", $"{Head}<w:styles {W}/>");
        if (withParts)
        {
            Entry("word/settings.xml", $"{Head}<w:settings {W}><w:zoom w:percent=\"100\"/>\r\n  <w:defaultTabStop w:val=\"720\"/><w:compat/></w:settings>");
            Entry("word/comments.xml", $"{Head}<w:comments {W}><w:comment w:id=\"0\" w:author=\"Writer\">{P("first")}</w:comment>\n<w:comment w:id=\"1\" w:author=\"Writer\">{P("second")}</w:comment></w:comments>");
            Entry("word/header1.xml", Header("top"));
            Entry("word/_rels/header1.xml.rels", Head + Relationships + "</Relationships>");
        }
        Entry("word/document.xml", $"{Head}<w:document {W} xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:body>"
            + string.Concat(Enumerable.Range(0, paragraphs).Select(i => P($"paragraph {i}"))) + "<w:sectPr/></w:body></w:document>");
        return path;
    }

    private static string Fresh(string name)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save", name);
        if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        return folder;
    }

    /// <summary>A sample of its own for a check, and how it is opened.</summary>
    private sealed class Sample(string check, bool big, bool withParts = true)
    {
        private readonly string _name = $"part-steps-{check}-{(big ? "big" : "small")}-v1";
        private readonly WordIndexPolicy _policy = new() { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Fresh($"part-steps-{check}-{(big ? "big" : "small")}-index") };
        public string Path { get; } = Write($"part-steps-{check}-{(big ? "big" : "small")}-v1.docx", withParts);
        private string? _journals;
        public string Journals => _journals ??= Fresh(_name + "-journals");

        public DocxWindowedDocument Open(DocxEditHistory? history = null)
        {
            DocxWindowedDocument document = DocxWindowedDocument.Open(Path, _policy);
            if (history is not null) document.AdoptEditHistory(history);
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(Journals);
            return document;
        }

        /// <summary>Every part's text by its name.</summary>
        public Dictionary<string, string> Parts()
        {
            using ZipArchive zip = ZipFile.OpenRead(Path);
            return zip.Entries.ToDictionary(entry => entry.FullName, entry => { using var reader = new StreamReader(entry.Open()); return reader.ReadToEnd(); });
        }
    }

    private static bool Same(Dictionary<string, string> one, Dictionary<string, string> other) => one.Count == other.Count && one.All(part => other.TryGetValue(part.Key, out string? text) && text == part.Value);
    private static bool Throws<T>(Action action) where T : Exception { try { action(); return false; } catch (T) { return true; } }
    private static string Whole(DocxWindowedDocument document) =>
        string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest));
    private static string? Set(DocxWindowedDocument document) =>
        $"{document.SettingForTest("trackRevisions")}|{document.SettingForTest("evenAndOddHeaders")}|{document.PartTextForTest("word/header1.xml")}|{document.PartTextForTest("word/header2.xml")}|"
        + string.Join("|", Enumerable.Range(0, 6).Select(id => document.ElementForTest("word/comments.xml", "comment", "id", id.ToString())));

    /// <summary>Several places, one of them the body's closing section, and a setting: one step, undone and redone as one.</summary>
    private static void RunStep(bool big)
    {
        var sample = new Sample("step", big);
        using DocxWindowedDocument document = sample.Open();
        string before = Whole(document);
        int rescans = DocxWindowedDocument.WholeRescansForTest;
        document.ApplyStepForTest(5, [(2900, 2900, P("near the end")), (5, 6, P("one for two")), (100, 100, P("a") + P("b") + P("c"))], (parts, _) => parts.SetSetting("evenAndOddHeaders", EvenAndOdd));
        string after = Whole(document);
        TestReport.Check(document.BlockCount == Paragraphs + 1 + 1 && document.ParagraphText(5) == "one for two" && document.ParagraphText(99) == "a" && document.ParagraphText(101) == "c"
                         && document.ParagraphText(2901) == "near the end" && document.SettingForTest("evenAndOddHeaders") == EvenAndOdd, $"big {big}: three places and a setting are changed by one step ({document.BlockCount} blocks)");
        TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, "the body is not scanned again for it");
        TestReport.Check(document.EditSteps(10).Undo.Length == 1, "it is one step to undo");
        int? block = document.Undo();
        TestReport.Check(block == 5 && Whole(document) == before && document.SettingForTest("evenAndOddHeaders") is null && !document.CanUndo && !document.HasEdits, "one undo takes all of it back, to the first place");
        block = document.Redo();
        TestReport.Check(block == 5 && Whole(document) == after && document.SettingForTest("evenAndOddHeaders") == EvenAndOdd && !document.CanRedo && DocxWindowedDocument.WholeRescansForTest == rescans, "one redo makes all of it again, with no scan of the body");
        document.Undo();
        int section = document.BlockCount - 1;
        document.ApplyStepForTest(0, [(section, section, "<w:sectPr><w:titlePg/></w:sectPr>"), (0, 0, P("start"))]);
        TestReport.Check(document.BlockXmlForTest(section).Contains("titlePg") && document.ParagraphText(0) == "start", "the body's closing section is changed in a step");
        document.Undo();
        TestReport.Check(Whole(document) == before, "and undone");
        // a section inside the text reaches the blocks before it: the body is scanned, once
        rescans = DocxWindowedDocument.WholeRescansForTest;
        document.ApplyStepForTest(20, [(20, 20, "<w:p><w:pPr><w:sectPr><w:cols w:num=\"2\"/></w:sectPr></w:pPr></w:p>"), (30, 31, P("other"))], (parts, _) => parts.SetSetting("evenAndOddHeaders", EvenAndOdd));
        string scanned = Whole(document);
        document.Undo();
        TestReport.Check(Whole(document) == before && document.SettingForTest("evenAndOddHeaders") is null && document.BlockCount == Paragraphs + 1, $"a step that reaches other blocks is undone with its parts ({DocxWindowedDocument.WholeRescansForTest - rescans} scans)");
        document.Redo();
        TestReport.Check(Whole(document) == scanned && document.SettingForTest("evenAndOddHeaders") == EvenAndOdd, "and redone");
        document.Undo();
        TestReport.Check(!document.ApplyStepForTest(0, [], (parts, _) => parts.SetSetting("trackRevisions", null)) && document.CanRedo, "a step that changes nothing is no step, redo stays");
    }

    /// <summary>
    /// Two places, the first with another number of blocks: what an undo and a redo tell, taken in its order as a view takes it (each by the numbering the ones before
    /// it left), leaves the blocks of the document as it is now.
    /// </summary>
    private static void RunToldInOrder(bool big)
    {
        using DocxWindowedDocument document = new Sample("told-order", big).Open();
        string[] Blocks() => Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest).ToArray();
        string[] first = Blocks();
        document.ApplyStepForTest(5, [(100, 100, P("other")), (5, 5, P("a") + P("b") + P("c"))]);
        string[] second = Blocks();
        void Check(string what, DocxUndoneChange told, string[] before, string[] now, string expected)
        {
            var view = new List<string?>(before);
            foreach (DocxBlocksChange change in told.Blocks)
            {
                view.RemoveRange(change.First, change.OldLast - change.First + 1);
                view.InsertRange(change.First, new string?[change.NewLast - change.First + 1]);        // drawn anew from the document as it is at the end
            }
            bool isRight = view.Count == now.Length && view.Select((block, i) => block is null || block == now[i]).All(same => same);
            string said = string.Join(", ", told.Blocks.Select(change => $"{change.First}-{change.OldLast}>{change.NewLast}"));
            TestReport.Check(isRight && said == expected, $"big {big}: {what}: {said}; the kept blocks are the document's");
        }
        document.Undo(out DocxUndoneChange? undone);
        Check("undone, the first place first, so the second counts without its two more blocks", undone!, second, first, "5-7>5, 100-100>100");
        document.Redo(out DocxUndoneChange? redone);
        Check("redone, the last place first, so both count as before the step", redone!, first, second, "100-100>100, 5-5>7");
    }

    /// <summary>
    /// One step over three places and two parts, its undo and its redo, near the start of 1,000 and of 50,000 paragraphs: the same blocks scanned, told and drawn again,
    /// and nothing of the rest. Another whose places lie apart as far as the document goes: the same too.
    /// </summary>
    private static void RunCost()
    {
        const int Shown = 40;
        foreach (bool isSpread in new[] { false, true })
        {
            var costs = new List<(string Counts, string Times)>();
            long mostFed = 0;
            foreach (int paragraphs in new[] { 1_000, 50_000 })
            {
                string name = $"part-steps-cost-{paragraphs}";
                using DocxWindowedDocument document = DocxWindowedDocument.Open(Write(name + ".docx", paragraphs: paragraphs), new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory, CacheDirectory = Fresh(name + "-index") });
                document.ScanAhead(int.MaxValue);
                int[] places = isSpread ? [5, paragraphs / 2, paragraphs - 5] : [5, 20, 30];
                void Step() => document.ApplyStepForTest(5, [(places[0], places[0] + 1, P("one for two")), (places[1], places[1], P("b") + P("c")), (places[2], places[2], P("d"))],
                    (parts, _) => parts.SetSetting("evenAndOddHeaders", EvenAndOdd).SetText("word/header1.xml", Header("changed")));
                Step();
                document.Undo();        // everything made once
                string counts = "", times = "";
                void Count(string what, Func<DocxBlocksChange[]> make)
                {
                    WordDocumentBlockHtml[] drawn = document.RenderBlocks(0, Shown).ToArray();
                    long scanned = DocxWindowedDocument.BlocksScannedForTest, fed = DocxCompactBlockTable.FedBytesForTest;
                    int rescans = DocxWindowedDocument.WholeRescansForTest, parts = DocxWindowedDocument.PartReadsForTest;
                    var watch = System.Diagnostics.Stopwatch.StartNew();
                    DocxBlocksChange[] told = make();
                    double milliseconds = watch.Elapsed.TotalMilliseconds;
                    int toldBlocks = told.Sum(change => change.IsWhole ? document.BlockCount : change.ChangedBlocks is { } pairs ? Enumerable.Range(0, pairs.Length / 2).Sum(k => pairs[2 * k + 1] - pairs[2 * k] + 1) : change.NewLast - change.First + 1);
                    int drawnAgain = isSpread ? 0 : DocxUndoRangeTest.Followed(drawn, told).Take(Shown).Count(block => block is null);
                    counts += $"{what}: {DocxWindowedDocument.BlocksScannedForTest - scanned} blocks scanned, {DocxWindowedDocument.WholeRescansForTest - rescans} scans of the body, {DocxWindowedDocument.PartReadsForTest - parts} parts read, {toldBlocks} blocks told, {drawnAgain} drawn again; ";
                    fed = DocxCompactBlockTable.FedBytesForTest - fed;
                    mostFed = Math.Max(mostFed, fed);
                    times += $"{what} {milliseconds:0.0} ms, {fed / 1024} KB read for block starts, ";
                }
                Count("made", () => { Step(); return document.ToldByStepForTest; });
                Count("undone", () => { document.Undo(out DocxUndoneChange? change); return change!.Blocks; });
                Count("redone", () => { document.Redo(out DocxUndoneChange? change); return change!.Blocks; });
                costs.Add((counts, $"{paragraphs:N0} paragraphs: {times}"));
            }
            // the block starts near each place are found by reading on from the index's anchor before it: up to a span a place, whatever the document's size
            TestReport.Check(mostFed <= 3 * DocxRandomAccessIndex.AnchorSpanBytes && costs[0].Counts == costs[1].Counts && !costs[0].Counts.Contains(" 0 blocks told") && costs[0].Counts.Split("0 scans of the body").Length == 4,
                             $"a step's work is the same in 1,000 and 50,000 paragraphs ({(isSpread ? "places far apart" : "places near")}): {costs[0].Counts}{(costs[0].Counts == costs[1].Counts ? "" : "| " + costs[1].Counts)}{string.Join("; ", costs.Select(cost => cost.Times))}");
        }
    }

    /// <summary>The program killed in the middle of a step, for real: in the journal's write of it, at many places, made anew or undone past a save. The step is there whole or not at all.</summary>
    private static void RunKilled()
    {
        foreach (string way in new[] { "made", "undone" })
        {
            int kills = 0, wrong = 0, whole = 0;
            for (int after = 0; ; after += 41)
            {
                var sample = new Sample("killed-" + way, big: true);
                string untouched, stepped;
                using (DocxWindowedDocument document = sample.Open())
                {
                    untouched = Whole(document) + Set(document);
                    KilledStep(document);
                    stepped = Whole(document) + Set(document);
                    document.DiscardJournal();
                }
                string journals = sample.Journals;
                int exit = DocxSwapCrashTest.RunSelf("--part-steps-child", sample.Path, journals, way, after.ToString());
                if (exit == 0) { whole++; }
                else kills++;
                using (DocxWindowedDocument document = sample.Open())
                {
                    string now = Whole(document) + Set(document);
                    // made: the letter typed before it stands; undone past a save: the file has the step
                    string before = way == "made" ? untouched.Replace(P("paragraph 1") + P("paragraph 2"), P("typed paragraph 1") + P("paragraph 2")) : stepped;
                    string done = way == "made" ? stepped.Replace(P("paragraph 1") + P("paragraph 2"), P("typed paragraph 1") + P("paragraph 2")) : untouched;
                    if (now != (exit == 0 ? done : before)) wrong++;
                    // and what came back is edited, undone and saved on
                    document.ApplyParagraphEdit(3, new DocxParagraphReplaceText(0, 0, "on "));
                    document.Undo();
                    if (Whole(document) + Set(document) != now) wrong++;
                    if (exit == 0) { document.Undo(); if (Whole(document) + Set(document) != before) wrong++; }
                }
                if (exit == 0 || kills > 100) break;
            }
            TestReport.Check(kills > 5 && whole == 1 && wrong == 0, $"a step being {way}, the program killed at {kills} places of its write and once after it: whole or not there ({wrong} wrong)");
        }
    }

    private static void KilledStep(DocxWindowedDocument document) =>
        document.ApplyStepForTest(5, [(5, 6, P("one for two")), (2000, 2000, P("b") + P("c")), (2900, 2900, P("d"))],
                                  (parts, _) => parts.SetSetting("evenAndOddHeaders", EvenAndOdd).SetText("word/header1.xml", Header("changed")));

    /// <summary>The child of <see cref="RunKilled"/>: ends itself after that many bytes of the step's records.</summary>
    public static void RunChild(string path, string journals, string way, long after)
    {
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true, CacheDirectory = Path.Combine(journals, "child-index") };
        DocxWindowedDocument Open() { DocxWindowedDocument opened = DocxWindowedDocument.Open(path, policy); return opened; }
        DocxWindowedDocument document = Open();
        document.ScanAhead(int.MaxValue);
        document.AttachJournal(journals);
        if (way == "made") document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "typed "));
        else
        {
            KilledStep(document);
            document.SaveEdits();
            DocxEditHistory history = document.TakeEditHistory()!;
            document.Dispose();
            document = Open();
            document.AdoptEditHistory(history);
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
        }
        document.FlushJournalToDisk();
        DocxEditJournal.HalfWrittenForTest = () => { System.Diagnostics.Process.GetCurrentProcess().Kill(); Thread.Sleep(Timeout.Infinite); };
        DocxEditJournal.FailWriteAfterBytesForTest = after;
        if (way == "made") KilledStep(document); else document.Undo();
        document.FlushJournalToDisk();
        Environment.Exit(0);
    }

    private static void RunElementsAndSettings(bool big)
    {
        var sample = new Sample("elements", big);
        Dictionary<string, string> file = sample.Parts();
        using DocxWindowedDocument document = sample.Open();
        document.ApplyStepForTest(3, [(3, 3, P("commented"))], (parts, _) => parts.SetElement("word/comments.xml", "comment", "id", "2", Comment(2, "third")).SetElement("word/comments.xml", "comment", "id", "0", null));
        document.ApplyStepForTest(3, [], (parts, _) => parts.SetElement("word/comments.xml", "comment", "id", "2", Comment(2, "third a")));
        document.ApplyStepForTest(3, [], (parts, _) => parts.SetElement("word/comments.xml", "comment", "id", "2", Comment(2, "third ab")), continuesStep: true);
        TestReport.Check(document.EditSteps(10).Undo.Length == 2, $"big {big}: typing in a comment goes on in its step");
        document.ApplyStepForTest(4, [], (parts, _) => parts.SetSetting("trackRevisions", TrackRevisions));
        document.SaveEdits();
        Dictionary<string, string> saved = sample.Parts();
        string settings = saved["word/settings.xml"], comments = saved["word/comments.xml"];
        TestReport.Check(settings.IndexOf("w:zoom", StringComparison.Ordinal) < settings.IndexOf("w:trackRevisions", StringComparison.Ordinal) && settings.IndexOf("w:trackRevisions", StringComparison.Ordinal) < settings.IndexOf("w:defaultTabStop", StringComparison.Ordinal),
                         "a setting is saved where the schema's order puts it");
        TestReport.Check(!comments.Contains("first") && comments.Contains("second") && comments.Contains("third ab") && comments.IndexOf("second", StringComparison.Ordinal) < comments.IndexOf("third", StringComparison.Ordinal), "a comment made, one taken out, the others kept");
        TestReport.Check(file.Where(part => part.Key is not ("word/settings.xml" or "word/comments.xml" or "word/document.xml")).All(part => saved[part.Key] == part.Value), "every other part is the file's");
        DocxEditHistory history = document.TakeEditHistory()!;
        document.Dispose();
        using DocxWindowedDocument reopened = sample.Open(history);
        while (reopened.CanUndo) reopened.Undo();
        TestReport.Check(reopened.PartTextForTest("word/styles.xml") is not null && reopened.ElementForTest("word/comments.xml", "comment", "id", "2") is null && reopened.ElementForTest("word/comments.xml", "comment", "id", "0")!.Contains("first"), "undone after the save: the comments are as they were");
        reopened.SaveEdits();
        Dictionary<string, string> undone = sample.Parts();
        TestReport.Check(undone.All(part => part.Key == "word/comments.xml" ? part.Value.Replace("\n", "") == file[part.Key].Replace("\n", "") : part.Value == file[part.Key]) && undone.Count == file.Count,
                         "saved again: every part byte for byte as at first (comments.xml but for a line break between two comments)");
    }

    private static void RunPartsMadeAndTakenOut(bool big)
    {
        var sample = new Sample("parts", big);
        Dictionary<string, string> file = sample.Parts();
        using (DocxWindowedDocument document = sample.Open())
        {
            (string PartName, string RelationshipId) made = default;
            int section = document.BlockCount - 1;
            document.ApplyStepForTest(0, [], (parts, add) => { made = add("header{n}.xml", Relationship + "header", ContentType + "header+xml", Header("new")); });
            TestReport.Check(made == ("word/header2.xml", "rId5"), $"big {big}: a new header takes the next free name and id ({made})");
            document.Undo();
            document.ApplyStepForTest(0, [(section, section, "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId6\"/></w:sectPr>")],
                (parts, add) => { made = add("header{n}.xml", Relationship + "header", ContentType + "header+xml", Header("newer")); parts.SetText("word/header1.xml", Header("top changed")); });
            TestReport.Check(made == ("word/header3.xml", "rId6"), $"the name and id of one undone are not given again ({made})");
            document.SaveEdits();
            Dictionary<string, string> saved = sample.Parts();
            TestReport.Check(saved["word/header3.xml"] == Header("newer") && !saved.ContainsKey("word/header2.xml") && saved["word/header1.xml"] == Header("top changed")
                             && saved["word/_rels/document.xml.rels"].Contains("Id=\"rId6\"") && saved["[Content_Types].xml"].Contains("/word/header3.xml"), "the new part is saved with its relationship and content type");
            DocxEditHistory history = document.TakeEditHistory()!;
            document.Dispose();
            using DocxWindowedDocument reopened = sample.Open(history);
            reopened.Undo();
            reopened.SaveEdits();
            history = reopened.TakeEditHistory()!;
            reopened.Dispose();
            Dictionary<string, string> undone = sample.Parts();
            TestReport.Check(!undone.ContainsKey("word/header3.xml") && !undone["[Content_Types].xml"].Contains("header3") && !undone["word/_rels/document.xml.rels"].Contains("rId6")
                             && undone["word/document.xml"] == file["word/document.xml"] && undone["word/header1.xml"] == file["word/header1.xml"], "undone and saved: the part, its relationship and its content type are gone");
            using DocxWindowedDocument again = sample.Open(history);
            again.Redo();
            again.SaveEdits();
            TestReport.Check(Same(sample.Parts(), saved), "redone and saved: all of it is there again");
        }
        sample = new Sample("removed", big);
        file = sample.Parts();
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyStepForTest(0, [], (parts, _) => parts.Remove("word/header1.xml"));
            TestReport.Check(document.PartTextForTest("word/header1.xml") is null, "a part is taken out");
            document.SaveEdits();
            Dictionary<string, string> saved = sample.Parts();
            TestReport.Check(saved.Keys.All(name => !name.Contains("header1")) && !saved["[Content_Types].xml"].Contains("header1") && !saved["word/_rels/document.xml.rels"].Contains("header1"), "saved without it, its relationships, its relationship and its content type");
            DocxEditHistory history = document.TakeEditHistory()!;
            document.Dispose();
            using DocxWindowedDocument reopened = sample.Open(history);
            reopened.Undo();
            reopened.SaveEdits();
            Dictionary<string, string> undone = sample.Parts();
            TestReport.Check(undone["word/header1.xml"] == file["word/header1.xml"] && undone["word/_rels/header1.xml.rels"] == file["word/_rels/header1.xml.rels"]
                             && undone["word/_rels/document.xml.rels"].Contains("Id=\"rId4\"") && undone["[Content_Types].xml"].Contains("/word/header1.xml"), "undone after the save: it is back under its id");
        }
        sample = new Sample("bare", big, withParts: false);
        file = sample.Parts();
        using (DocxWindowedDocument document = sample.Open())
        {
            (string PartName, string RelationshipId) made = default;
            document.ApplyStepForTest(0, [], (parts, add) =>
            {
                parts.SetSetting("trackRevisions", TrackRevisions);
                made = add("comments.xml", Relationship + "comments", ContentType + "comments+xml", $"{Head}<w:comments {W}></w:comments>");
                parts.SetElement(made.PartName, "comment", "id", "0", Comment(0, "only"));
            });
            document.SaveEdits();
            Dictionary<string, string> saved = sample.Parts();
            TestReport.Check(saved["word/settings.xml"].Contains("trackRevisions") && saved["word/comments.xml"].Contains("only") && saved["word/_rels/document.xml.rels"].Contains("settings.xml") && saved["word/_rels/document.xml.rels"].Contains("comments.xml")
                             && saved["[Content_Types].xml"].Contains("/word/settings.xml") && saved["[Content_Types].xml"].Contains("/word/comments.xml"), "a document with neither gets its settings and its comments part");
            DocxEditHistory history = document.TakeEditHistory()!;
            document.Dispose();
            using DocxWindowedDocument reopened = sample.Open(history);
            TestReport.Check(reopened.SettingForTest("trackRevisions") == TrackRevisions, "read back after the save");
            reopened.Undo();
            reopened.SaveEdits();
            TestReport.Check(sample.Parts().Keys.OrderBy(name => name).SequenceEqual(file.Keys.OrderBy(name => name)), "undone and saved: neither is left");
        }
    }

    private static void RunOutsideUndo(bool big)
    {
        var sample = new Sample("outside", big);
        string fingerprint;
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "x"));
            TestReport.Check(document.SetSettingOutsideUndoForTest("trackRevisions", TrackRevisions) && !document.SetSettingOutsideUndoForTest("trackRevisions", TrackRevisions), $"big {big}: a setting is set outside undo, once");
            document.Undo();
            TestReport.Check(document.SettingForTest("trackRevisions") == TrackRevisions && !document.CanUndo && document.HasEdits, "undo goes past it and leaves it; it is still to be saved");
            document.Redo();
            fingerprint = document.HistoryFingerprintForTest();
            DocxEditJournal.FailWriteAfterBytesForTest = 4;
            bool failed;
            try { failed = Throws<IOException>(() => document.SetSettingOutsideUndoForTest("evenAndOddHeaders", EvenAndOdd)); }
            finally { DocxEditJournal.FailWriteAfterBytesForTest = -1; }
            TestReport.Check(failed && document.SettingForTest("evenAndOddHeaders") is null && document.HistoryFingerprintForTest() == fingerprint, "one that cannot be logged is not set");
            document.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = sample.Open();
        TestReport.Check(recovered.SettingForTest("trackRevisions") == TrackRevisions && recovered.HistoryFingerprintForTest() == fingerprint, "after a crash it is set again");
        recovered.SaveEdits();
        TestReport.Check(!recovered.HasEdits && sample.Parts()["word/settings.xml"].Contains("trackRevisions"), "and saved");
    }

    private static void RunAcrossSave(bool big)
    {
        var sample = new Sample("across", big);
        Dictionary<string, string> file = sample.Parts();
        DocxEditHistory history;
        string after;
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyStepForTest(10, [(10, 12, P("x")), (2000, 2000, P("y") + P("z"))], (parts, _) => parts.SetSetting("evenAndOddHeaders", EvenAndOdd).SetText("word/header1.xml", Header("changed")));
            after = Whole(document) + Set(document);
            document.SaveEdits();
            history = document.TakeEditHistory()!;
        }
        using (DocxWindowedDocument document = sample.Open(history))
        {
            TestReport.Check(document.EditSteps(10).Undo.Length == 1 && !document.HasEdits, $"big {big}: after a save the step is one step");
            document.Undo();
            TestReport.Check(document.BlockCount == Paragraphs + 1 && document.PartTextForTest("word/header1.xml") == file["word/header1.xml"] && document.HasEdits, "undone past the save");
            document.FlushJournalToDisk();
        }
        // the history died with the program: the journal holds the undo as the changes it made
        using (DocxWindowedDocument document = sample.Open())
        {
            TestReport.Check(document.BlockCount == Paragraphs + 1 && document.PartTextForTest("word/header1.xml") == file["word/header1.xml"] && document.SettingForTest("evenAndOddHeaders") is null, "after a crash the undo past the save is made again");
            TestReport.Check(document.EditSteps(10).Undo.Length == 1, "as one step");
            document.Undo();
            TestReport.Check(Whole(document) + Set(document) == after, "undone, the document is as it was saved");
            document.Redo();
            document.SaveEdits();
            TestReport.Check(Same(sample.Parts(), file), "saved: every part byte for byte as at first");
        }
    }

    private static void RunCrash(bool big)
    {
        var sample = new Sample("crash", big);
        string text, fingerprint;
        long whole, head;
        string journal = DocxEditJournal.PathFor(sample.Journals, sample.Path);
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "before "));
            text = Whole(document) + Set(document);
            fingerprint = document.HistoryFingerprintForTest();
            document.FlushJournalToDisk();
            head = Length(journal);
            document.ApplyStepForTest(5, [(5, 5, P("a")), (50, 50, P("b"))], (parts, _) => parts.SetElement("word/comments.xml", "comment", "id", "5", Comment(5, "five")));
            document.FlushJournalToDisk();
            whole = Length(journal);
        }
        byte[] records = File.ReadAllBytes(journal);
        using (DocxWindowedDocument document = sample.Open())
        {
            TestReport.Check(document.ParagraphText(50) == "b" && document.ElementForTest("word/comments.xml", "comment", "id", "5") is not null && document.EditSteps(10).Undo.Length == 2, $"big {big}: a step comes back whole after a crash");
            document.Undo();
            TestReport.Check(Whole(document) + Set(document) == text, "and is undone whole");
        }
        int wrong = 0, cuts = 0;
        for (long cut = head + 1; cut < whole; cut += Math.Max(1, (whole - head) / 12), cuts++)
        {
            File.WriteAllBytes(journal, records.AsSpan(0, (int)cut).ToArray());
            using DocxWindowedDocument document = sample.Open();
            if (Whole(document) + Set(document) != text || document.HistoryFingerprintForTest() != fingerprint) wrong++;
        }
        TestReport.Check(cuts > 8 && wrong == 0, $"a step torn at {cuts} places in the journal is not made at all ({wrong} wrong)");
        File.WriteAllBytes(journal, records);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(sample.Path, new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Fresh("part-steps-crash-index-2") }))
        {
            document.ScanAhead(int.MaxValue);
            document.FailNextReplayRecordForTest = true;
            int stopped = DocxWindowedDocument.ReplayRecordsNotAppliedForTest;
            document.AttachJournal(sample.Journals);
            TestReport.Check(document.ParagraphText(50) == "paragraph 50" && DocxWindowedDocument.ReplayRecordsNotAppliedForTest == stopped + 1, "a replay that fails leaves no part of a step");
            Interlocked.Decrement(ref DocxWindowedDocument.ReplayRecordsNotAppliedForTest);     // this one failed as asked: Program.cs counts the others
        }
    }

    /// <summary>A step made after a save and undone, then one from before the save undone, then a crash: the first is not there to redo over the wrong text.</summary>
    private static void RunRedoOverLostSteps(bool big)
    {
        var sample = new Sample("lost-redo", big);
        DocxEditHistory history;
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(0, 9, 0, [""]));
            document.SaveEdits();
            history = document.TakeEditHistory()!;
        }
        string text;
        using (DocxWindowedDocument document = sample.Open(history))
        {
            document.ApplyParagraphEdit(50, new DocxParagraphReplaceText(0, 0, "after the save "));
            document.Undo();
            document.Undo();
            text = Whole(document);
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument document = sample.Open())
        {
            TestReport.Check(Whole(document) == text && !document.CanRedo, $"big {big}: after a crash a redo step whose place was in a lost step is not offered");
            document.Redo();
            TestReport.Check(Whole(document) == text, "and redo changes nothing");
        }
    }

    private static long Length(string path) { using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete); return file.Length; }

    /// <summary>The history but for the next free id: ids are names, those of a change taken back are not given again (as with one change, TakeBackLast).</summary>
    private static string History(DocxWindowedDocument document) => System.Text.RegularExpressions.Regex.Replace(document.HistoryFingerprintForTest(), @" next \d+", "");

    private static void RunFailures(bool big)
    {
        var sample = new Sample("failures", big);
        using DocxWindowedDocument document = sample.Open();
        document.ApplyStepForTest(1, [(1, 1, P("one"))]);
        document.ApplyStepForTest(2, [(2, 2, P("two"))]);
        document.Undo();        // a redo to be kept
        string text = Whole(document) + Set(document), fingerprint = History(document);
        bool IsAsBefore() => Whole(document) + Set(document) == text && History(document) == fingerprint && document.CanRedo;
        Action<DocxStepParts, Func<string, string, string, string, (string, string)>> parts = (step, _) => step.SetElement("word/comments.xml", "comment", "id", "0", Comment(0, "changed"));
        DocxWindowedDocument.FailNextStepForTest = true;
        TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyStepForTest(5, [(5, 5, P("a") + P("b")), (50, 51, P("c"))], parts)) && IsAsBefore(), $"big {big}: a step that fails half made is taken back, redo kept");
        // two steps of one command, the second one failing: the first stands, as the command's own to take back
        document.ApplyStepForTest(5, [], parts);
        string first = Whole(document) + Set(document);
        DocxWindowedDocument.FailNextStepForTest = true;
        TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyStepForTest(5, [(7, 7, P("second"))], (step, _) => step.SetElement("word/comments.xml", "comment", "id", "1", null))) && Whole(document) + Set(document) == first && document.EditSteps(5).Undo.Length == 2,
                         "a second step that fails after its parts were set leaves the first one whole");
        document.Undo();
        document.Undo();
        document.Redo();
        document.Undo();
        document.ApplyStepForTest(1, [(1, 1, P("one"))]);
        document.ApplyStepForTest(2, [(2, 2, P("two"))]);
        document.Undo();
        (text, fingerprint) = (Whole(document) + Set(document), History(document));
        DocxEditJournal.FailWriteAfterBytesForTest = 30;
        bool failed;
        try { failed = Throws<IOException>(() => document.ApplyStepForTest(5, [(5, 5, P("a") + P("b")), (50, 51, P("c"))], parts)); }
        finally { DocxEditJournal.FailWriteAfterBytesForTest = -1; }
        TestReport.Check(failed && IsAsBefore(), "one that cannot be logged is taken back whole");
        TestReport.Check(Throws<ArgumentException>(() => document.ApplyStepForTest(5, [(5, 8, P("a")), (8, 9, P("b"))])) && IsAsBefore(), "places over one another are refused");
        TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyStepForTest(5, [], (step, _) => step.SetText("word/header1.xml", "<w:hdr>"))) && IsAsBefore(), "text that is not well-formed is refused");
        TestReport.Check(Throws<InvalidOperationException>(() => document.ApplyStepForTest(5, [], (step, _) => step.SetText("word/styles.xml", $"<w:styles {W}/>"))) && IsAsBefore(), "a part the body's editing writes is not set this way");
        TestReport.Check(Throws<InvalidOperationException>(() => document.ApplyStepForTest(5, [], (step, _) => step.SetText("word/header9.xml", Header("x")))) && IsAsBefore(), "a part that is not there is not set");
        for (int made = 0; made < 3; made++)
            foreach (bool undo in new[] { true, false })
            {
                if (undo) document.ApplyStepForTest(5, [(5, 5, P("a") + P("b")), (50, 51, P("c"))], parts);
                (text, fingerprint) = (Whole(document) + Set(document), History(document));
                DocxWindowedDocument.FailUndoAfterChangesForTest = made;
                TestReport.Check(Throws<IOException>(() => _ = undo ? document.Undo() : document.Redo()) && Whole(document) + Set(document) == text && History(document) == fingerprint, $"{(undo ? "an undo" : "a redo")} that fails after {made} changes of its step leaves all as it was");
                document.Undo();
            }
        // the parts are not the opened file's any more
        File.SetLastWriteTimeUtc(sample.Path, DateTime.UtcNow.AddMinutes(5));
        TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyStepForTest(5, [], (step, _) => step.SetText("word/header1.xml", Header("y")))), "a file changed outside: a part not read yet is not edited");
    }

    /// <summary>A setting set outside undo in a settings part that a step made: undoing the step leaves it, in the file too.</summary>
    private static void RunSettingInAPartAStepMade(bool big)
    {
        foreach (string way in new[] { "undone", "redone", "after a save", "after a crash", "set first" })
        {
            var sample = new Sample("made-settings-" + way.Replace(' ', '-'), big, withParts: false);
            Dictionary<string, string> file = sample.Parts();
            DocxWindowedDocument document = sample.Open();
            try
            {
                void Step() => document.ApplyStepForTest(0, [], (parts, _) => parts.SetSetting("evenAndOddHeaders", EvenAndOdd));
                if (way == "set first") { document.SetSettingOutsideUndoForTest("trackRevisions", TrackRevisions); Step(); }
                else { Step(); document.SetSettingOutsideUndoForTest("trackRevisions", TrackRevisions); }
                if (way == "after a save")
                {
                    document.SaveEdits();
                    DocxEditHistory history = document.TakeEditHistory()!;
                    document.Dispose();
                    document = sample.Open(history);
                }
                document.Undo();
                if (way == "redone") { document.Redo(); document.Undo(); }
                if (way is "after a crash" or "after a save") { document.FlushJournalToDisk(); document.Dispose(); document = sample.Open(); }
                bool isOn = document.SettingForTest("trackRevisions") == TrackRevisions && document.SettingForTest("evenAndOddHeaders") is null;
                document.SaveEdits();
                Dictionary<string, string> saved = sample.Parts();
                TestReport.Check(isOn && saved.TryGetValue("word/settings.xml", out string? settings) && settings.Contains("trackRevisions") && !settings.Contains("evenAndOdd")
                                 && saved["word/_rels/document.xml.rels"].Contains("settings.xml") && saved["[Content_Types].xml"].Contains("/word/settings.xml"), $"big {big}: tracking set in a settings part a step made stays when the step is undone ({way})");
            }
            finally { document.Dispose(); }
        }
        // the part goes with its last setting
        var last = new Sample("made-settings-gone", big, withParts: false);
        Dictionary<string, string> first = last.Parts();
        using (DocxWindowedDocument document = last.Open())
        {
            document.SetSettingOutsideUndoForTest("trackRevisions", TrackRevisions);
            document.SetSettingOutsideUndoForTest("trackRevisions", null);
            TestReport.Check(!document.HasEdits, "set and taken out again: nothing to save");
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "x"));
            document.SaveEdits();
            TestReport.Check(!last.Parts().ContainsKey("word/settings.xml") && last.Parts().Count == first.Count, "and no settings part is made");
        }
    }

    /// <summary>After a save, an undo and a crash the names and ids given out before are still not given again; a step from before a save is not joined.</summary>
    private static void RunNamesAcrossSaveAndCrash(bool big)
    {
        var sample = new Sample("names", big);
        (string PartName, string RelationshipId) made = default;
        DocxEditHistory history;
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyStepForTest(0, [], (parts, add) => add("header{n}.xml", Relationship + "header", ContentType + "header+xml", Header("undone")));
            document.Undo();
            document.ApplyStepForTest(3, [], (parts, _) => parts.SetElement("word/comments.xml", "comment", "id", "1", Comment(1, "a")));
            document.Undo();
            document.Undo();        // nothing more to undo
            document.Redo();
            document.SaveEdits();
            history = document.TakeEditHistory()!;
        }
        using (DocxWindowedDocument document = sample.Open(history))
        {
            document.ApplyStepForTest(3, [], (parts, _) => parts.SetElement("word/comments.xml", "comment", "id", "1", Comment(1, "ab")), continuesStep: true);
            TestReport.Check(document.EditSteps(10).Undo.Length == 2, $"big {big}: typing in a comment after a save is a step of its own");
            document.FlushJournalToDisk();
        }
        // the replay of a command gives out names itself: the journal tells it those of the lost history
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyStepForTest(0, [], (parts, add) => made = add("header{n}.xml", Relationship + "header", ContentType + "header+xml", Header("new")));
            TestReport.Check(made == ("word/header3.xml", "rId6"), $"after a crash a name given out before the save and undone is not given again ({made})");
        }
    }

    /// <summary>10,000 comments, 5,000 of them taken out by one step and put back: one read of the part, work by the element and not by element times change.</summary>
    private static void RunManyElements()
    {
        const int count = 10_000;
        var sample = new Sample("many", big: false);
        string comments = $"{Head}<w:comments {W}>" + string.Concat(Enumerable.Range(0, count).Select(id => $"<w:comment w:id=\"{id}\" w:author=\"Writer\">{P("c" + id)}</w:comment>")) + "</w:comments>";
        using (ZipArchive zip = ZipFile.Open(sample.Path, ZipArchiveMode.Update))
        {
            zip.GetEntry("word/comments.xml")!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("word/comments.xml").Open(), new UTF8Encoding(false));
            writer.Write(comments);
        }
        DocxEditHistory history;
        using (DocxWindowedDocument document = sample.Open())
        {
            int reads = DocxWindowedDocument.PartReadsForTest;
            TestReport.Timed("5,000 of 10,000 comments taken out", () => document.ApplyStepForTest(0, [], (parts, _) => { for (int id = 2500; id < 7500; id++) parts.SetElement("word/comments.xml", "comment", "id", id.ToString(), null); }));
            TestReport.Check(DocxWindowedDocument.PartReadsForTest == reads + 1, "a step of 5,000 elements reads their part once");
            TestReport.Timed("saved", () => document.SaveEdits());
            history = document.TakeEditHistory()!;
        }
        TestReport.Check(DocxPartElements.ComparisonsForTest <= 4 * count, $"their save looks up each element, not each change for each element ({DocxPartElements.ComparisonsForTest} comparisons)");
        using (DocxWindowedDocument document = sample.Open(history))
        {
            TestReport.Timed("undone", () => document.Undo());
            TestReport.Timed("saved", () => document.SaveEdits());
        }
        TestReport.Check(DocxPartElements.ComparisonsForTest <= 4 * count && sample.Parts()["word/comments.xml"] == comments, $"undone and saved: all back in order, byte for byte ({DocxPartElements.ComparisonsForTest} comparisons)");
    }

    /// <summary>Neighbours taken out and both put back, and a settings part with extensions: order and the others' bytes.</summary>
    private static void RunOrder(bool big)
    {
        var sample = new Sample("order", big);
        const string settings = Head + "<w:settings " + W + " xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14 w15\">"
            + "<w:zoom w:percent=\"100\"/><mc:AlternateContent><mc:Choice Requires=\"w14\"><w14:other/></mc:Choice><mc:Fallback/></mc:AlternateContent><w:defaultTabStop  w:val='720' /><!-- kept --><w:compat/><w14:docId w14:val=\"11111111\"/><w15:chartTrackingRefBased/></w:settings>";
        string comments = $"{Head}<w:comments {W}>" + string.Concat(Enumerable.Range(0, 5).Select(id => $"<w:comment w:id=\"{id}\" w:author=\"Writer\">{P("c" + id)}</w:comment>")) + "</w:comments>";
        using (ZipArchive zip = ZipFile.Open(sample.Path, ZipArchiveMode.Update))
            foreach ((string name, string text) in new[] { ("word/settings.xml", settings), ("word/comments.xml", comments) })
            {
                zip.GetEntry(name)!.Delete();
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(text);
            }
        DocxEditHistory history;
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyStepForTest(0, [], (parts, _) => parts.SetElement("word/comments.xml", "comment", "id", "2", null).SetElement("word/comments.xml", "comment", "id", "1", null)
                .SetElement("word/comments.xml", "comment", "id", "3", Comment(3, "changed")).SetSetting("evenAndOddHeaders", EvenAndOdd));
            document.SaveEdits();
            history = document.TakeEditHistory()!;
        }
        Dictionary<string, string> saved = sample.Parts();
        TestReport.Check(saved["word/settings.xml"].Replace("<w:evenAndOddHeaders/>", "") == settings && saved["word/settings.xml"].Contains("<w:defaultTabStop  w:val='720' /><!-- kept --><w:evenAndOddHeaders/><w:compat/>"),
                         $"big {big}: a setting goes in its place among extensions, every other byte as it was");
        TestReport.Check(!saved["word/comments.xml"].Contains("c1") && !saved["word/comments.xml"].Contains("c2") && saved["word/comments.xml"].Contains("changed"), "two comments beside each other are taken out");
        using (DocxWindowedDocument document = sample.Open(history))
        {
            document.Undo();
            document.SaveEdits();
        }
        TestReport.Check(sample.Parts()["word/comments.xml"] == comments && sample.Parts()["word/settings.xml"] == settings, "undone after the save: both back in order, both parts byte for byte");
    }

    /// <summary>
    /// Random steps and typing over saves, then all undone and all redone: what is saved at each state met before is byte for byte what was saved there the first time,
    /// and with all undone the file is the first one.
    /// </summary>
    private static void RunBackToTheFile(bool big)
    {
        var sample = new Sample("back", big);
        var random = new Random(big ? 5 : 6);
        static Dictionary<string, string> Of(Dictionary<string, string> parts) => parts.ToDictionary(part => part.Key, part => part.Key == "word/comments.xml" ? part.Value.Replace("\n", "") : part.Value);
        var files = new Dictionary<int, Dictionary<string, string>> { [0] = Of(sample.Parts()) };
        DocxWindowedDocument document = sample.Open();
        string? wrong = null;
        int compared = 0;
        void SaveAndOpen()
        {
            document.SaveEdits();
            DocxEditHistory? history = document.TakeEditHistory();
            document.Dispose();
            document = sample.Open(history);
        }
        try
        {
            for (int i = 0; i < 60; i++)
            {
                int block = random.Next(900), second = block + 5 + random.Next(1500);
                if (i % 3 == 2) document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, $"typed {i} "));
                else
                    document.ApplyStepForTest(block, [(block, block + random.Next(4), P($"a{i}") + P($"b{i}")), (second, second + random.Next(4), P($"c{i}"))], (parts, _) =>
                    {
                        if (i % 4 == 0) parts.SetElement("word/comments.xml", "comment", "id", (i % 5).ToString(), Comment(i % 5, $"c{i}"));
                        if (i % 5 == 0) parts.SetSetting("evenAndOddHeaders", document.SettingForTest("evenAndOddHeaders") is null ? EvenAndOdd : null);
                        if (i % 6 == 0) parts.SetText("word/header1.xml", Header($"h{i}"));
                    });
                if (i % 10 == 9) { SaveAndOpen(); files[document.EditSteps(int.MaxValue).Undo.Length] = Of(sample.Parts()); }
            }
            foreach (bool undo in new[] { true, false })
                while (wrong is null && (undo ? document.CanUndo : document.CanRedo))
                {
                    if (undo) document.Undo(); else document.Redo();
                    int at = document.EditSteps(int.MaxValue).Undo.Length;
                    if (!files.TryGetValue(at, out Dictionary<string, string>? known)) continue;
                    if (document.HasEdits) SaveAndOpen();
                    compared++;
                    if (!Same(Of(sample.Parts()), known))
                        wrong = $"{(undo ? "undone" : "redone")} to {at}: " + string.Join(", ", Of(sample.Parts()).Where(part => !known.TryGetValue(part.Key, out string? text) || text != part.Value).Select(part => part.Key));
                }
        }
        finally { document.Dispose(); }
        TestReport.Check(wrong is null && compared >= 12, $"big {big}: 60 random steps undone and redone, saved at {compared} states: each file is the one saved there first, the last undo gives the first file {wrong}");
    }

    /// <summary>A step takes out paragraphs with footnotes at several places, is saved (the notes leave the file), undone, and the program crashes: the notes are there again.</summary>
    private static void RunNotesPastASave(bool big)
    {
        string path = DocxUndoRangeTest.WriteDocument($"part-steps-notes-{big}.docx", 200), name = $"part-steps-notes-{big}-journals";
        string Drawn(DocxWindowedDocument document) => string.Join("\n", DocxUndoRangeTest.Drawn(document).Select(DocxUndoRangeTest.Text));
        string before, after;
        int[] noted;
        DocxEditHistory history;
        using (DocxWindowedDocument document = DocxUndoRangeTest.Opened(path, big, DocxUndoRangeTest.Fresh(name), null))
        {
            before = Drawn(document);
            noted = DocxUndoRangeTest.Drawn(document).Select((block, i) => (block, i)).Where(one => one.block.Notes.Count > 0 && !document.BlockXml(one.i).Contains("sectPr")).Select(one => one.i).ToArray();
            // the first and a later place grow, one between them shrinks: each change stands elsewhere once the others are made
            document.ApplyStepForTest(noted[0], [(noted[0], noted[0], P("a") + P("b") + P("longer than it was, to move what follows it")), (noted[2], noted[2] + 1, P("c")), (noted[5], noted[5], P("d") + P("e"))]);
            after = Drawn(document);
            document.SaveEdits();
            history = document.TakeEditHistory()!;
        }
        string journals = Path.Combine(TestReport.OutputDirectory, "package-save", name);
        using (DocxWindowedDocument document = DocxUndoRangeTest.Opened(path, big, journals, history))
        {
            document.Undo();
            TestReport.Check(noted.Length > 5 && Drawn(document) == before, $"big {big}: notes taken out at three places are back by an undo past the save");
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument document = DocxUndoRangeTest.Opened(path, big, journals, null))
        {
            TestReport.Check(Drawn(document) == before, "and after a crash, text and numbers");
            document.Undo();
            bool isUndone = Drawn(document) == after;
            document.Redo();
            document.SaveEdits();
            TestReport.Check(isUndone, "the undo of that is the file");
        }
        using (DocxWindowedDocument document = DocxUndoRangeTest.Opened(path, big, journals, null)) TestReport.Check(Drawn(document) == before, "saved: the notes are in the file again");
    }

    /// <summary>A step with parts, then Save As: the copy goes on with the step's undo; this document keeps its own.</summary>
    private static void RunSavedAs(bool big)
    {
        var sample = new Sample("saved-as", big);
        Dictionary<string, string> file = sample.Parts();
        string copy = sample.Path.Replace(".docx", "-copy.docx");
        File.Delete(copy);
        DocxEditHistory history;
        using (DocxWindowedDocument document = sample.Open())
        {
            document.ApplyStepForTest(5, [(5, 5, P("a")), (50, 50, P("b") + P("c"))], (parts, add) =>
            {
                parts.SetSetting("evenAndOddHeaders", EvenAndOdd).SetText("word/header1.xml", Header("changed"));
                add("header{n}.xml", Relationship + "header", ContentType + "header+xml", Header("new"));
            });
            document.SaveEditsAsCopy(copy);
            history = document.CopyEditHistory(copy)!;
            document.Undo();
            TestReport.Check(!document.HasEdits, $"big {big}: after Save As the document's own undo is its file again");
            document.DiscardJournal();
        }
        File.Copy(copy, sample.Path, overwrite: true);      // the copy, where the sample opens
        TestReport.Check(sample.Parts().ContainsKey("word/header2.xml") && sample.Parts()["word/header1.xml"] == Header("changed"), "the copy has the step's parts");
        using (DocxWindowedDocument document = sample.Open(history))
        {
            bool isClean = !document.HasEdits;
            document.Undo();
            document.SaveEdits();
            // the two lists of the package's parts are written anew when a part comes or goes: the same entries, other white space
            static string Of(KeyValuePair<string, string> part) => part.Key is "[Content_Types].xml" or "word/_rels/document.xml.rels" ? System.Xml.Linq.XElement.Parse(part.Value).ToString() : part.Value;
            TestReport.Check(isClean && Same(sample.Parts().ToDictionary(part => part.Key, Of), file.ToDictionary(part => part.Key, Of)), "undone in the copy and saved: the first file's parts, byte for byte but for the lists of them");
        }
    }

    /// <summary>Random steps, typing, undo, redo, saves and crashes beside a model of every state.</summary>
    private static void RunRandom(bool big)
    {
        var sample = new Sample("random", big);
        Dictionary<string, string> file = sample.Parts();
        var random = new Random(big ? 41 : 17);
        DocxWindowedDocument document = sample.Open();
        string State() => Whole(document) + Set(document);
        string? wrong = null;
        int saves = 0, crashes = 0;
        try
        {
            var states = new List<string> { State() };
            int at = 0;
            for (int i = 0; i < 120 && wrong is null; i++)
            {
                int choice = random.Next(12);
                if (choice < 5)
                {
                    var splices = new List<(int, int, string)>();
                    for (int block = random.Next(900); block < document.BlockCount - 20 && splices.Count < 4; block += 1 + random.Next(900))
                    {
                        int last = block + random.Next(4);
                        splices.Add((block, last, string.Concat(Enumerable.Range(0, 1 + random.Next(4)).Select(line => P($"s{i}.{line}")))));
                        block = last;
                    }
                    int kind = random.Next(6);
                    bool changed = document.ApplyStepForTest(7, splices, (parts, add) =>
                    {
                        if (kind == 0) parts.SetSetting("trackRevisions", document.SettingForTest("trackRevisions") is null ? TrackRevisions : null);
                        if (kind is 1 or 2) parts.SetElement("word/comments.xml", "comment", "id", random.Next(6) is var id ? id.ToString() : "", random.Next(3) == 0 ? null : Comment(id, $"c{i}"));
                        if (kind == 3 && document.PartTextForTest("word/header1.xml") is not null) parts.SetText("word/header1.xml", Header($"h{i}"));
                        if (kind == 4 && document.PartTextForTest("word/header1.xml") is not null) parts.Remove("word/header1.xml");
                    });
                    if (changed) { states.RemoveRange(at + 1, states.Count - at - 1); states.Add(State()); at++; }
                }
                else if (choice < 7 && document.CanUndo) { document.Undo(); at--; }
                else if (choice < 9 && document.CanRedo) { document.Redo(); at++; }
                else if (choice < 11 && document.HasEdits)
                {
                    document.SaveEdits();
                    DocxEditHistory? history = document.TakeEditHistory();
                    document.Dispose();
                    document = sample.Open(history);
                    saves++;
                }
                else if (choice == 11)
                {
                    // a crash: what was done since the last save comes back, the history before it is lost
                    document.FlushJournalToDisk();
                    document.Dispose();
                    document = sample.Open();
                    crashes++;
                    if (State() != states[at]) { wrong = $"crash at {i}"; break; }
                    var known = new List<string> { State() };
                    int undone = 0, redone = 0;
                    while (document.CanUndo) { document.Undo(); undone++; known.Insert(0, State()); }
                    for (int step = 0; step < undone; step++) document.Redo();
                    while (document.CanRedo) { document.Redo(); redone++; known.Add(State()); }
                    for (int step = 0; step < redone; step++) document.Undo();
                    (states, at) = (known, undone);
                }
                if (wrong is null && (at < 0 || at >= states.Count || State() != states[at])) wrong = $"step {i} (choice {choice}, {saves} saves, {crashes} crashes)";
                else if (wrong is null && document.EditSteps(int.MaxValue) is var steps && (steps.Undo.Length != at || steps.Redo.Length != states.Count - 1 - at))
                    wrong = $"step {i}: {steps.Undo.Length} to undo, {steps.Redo.Length} to redo, expected {at} and {states.Count - 1 - at}";
            }
        }
        finally { document.Dispose(); }
        TestReport.Check(wrong is null && saves > 5 && crashes > 3, $"big {big}: random steps, undos and redos over {saves} saves and {crashes} crashes match a model {wrong}");
        TestReport.Check(file.Keys.Where(name => name is "word/styles.xml" or "_rels/.rels").All(name => sample.Parts()[name] == file[name]), "parts no step touched are the file's");
    }
}
