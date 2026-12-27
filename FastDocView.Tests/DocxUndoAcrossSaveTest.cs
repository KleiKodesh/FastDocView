using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Undo goes on across every save, for a document and a step of any size (<see cref="DocxEditHistory"/>), as in VS Code and
/// LibreOffice: a big document's steps read the file the save replaces, so they are carried over to the saved one.
/// </summary>
public static class DocxUndoAcrossSaveTest
{
    public static void Run()
    {
        TestReport.Step("Undo across a save: big documents");
        RunBigPaste();
        RunPageSetup();
        RunTypingGoesOn();
        RunNothingChanged();
        RunIsHeadingBlock();
        RunDeletedText();
        RunDeletedBlocks();
        RunRandom();
        foreach (int seed in new[] { 1, 2, 3 }) RunRandomInBlocks(seed);
        RunRefusals();
        RunMemory();
        RunUntouched();
        RunSaveAs();
        RunChangedOutside();
        RunWrittenAgainAsItWas();
        RunAutosaveCost();
    }

    /// <summary>
    /// The first thing after a save is an edit that changes nothing (a paragraph centered already): it makes no step, and the last step of before the save keeps
    /// its name and its caret.
    /// </summary>
    private static void RunNothingChanged()
    {
        const string centered = "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:t>paragraph 1 of the text</w:t></w:r></w:p>";
        foreach (bool big in new[] { true, false })
        {
            string of = big ? "big" : "held", path = DocxFormatEditTest.WritePackage("undo-nothing-changed-v1.docx", "", Paragraphs(1) + centered + Paragraphs(3000));
            string journals = Fresh("undo-nothing-changed-journals");
            var policy = new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Fresh("undo-nothing-changed-index") };
            DocxEditHistory? history;
            using (DocxWindowedDocument document = Opened(path, policy, journals, null))
            {
                document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(5, 0, "XYZ"));
                document.SaveEdits();
                history = document.TakeEditHistory();
            }
            using DocxWindowedDocument saved = Opened(path, policy, journals, history);
            bool isChanged = saved.ApplyParagraphEdit(1, new DocxParagraphSetFormat(1, new DocxParagraphFormat { Alignment = "center" })).Changed;
            DocxEditStep[] steps = saved.EditSteps(10).Undo;
            saved.Undo(out DocxUndoneChange? change);
            TestReport.Check(!isChanged && steps is [{ Kind: DocxEditStepKind.Typing, Text: "XYZ" }] && change?.Caret == new DocxCaret(0, 5) && change.SelectedFrom is null,
                $"{of}: centered already, right after a save: the step before it is still the typing ({string.Join(", ", steps)}; undone, the caret at {change?.Caret})");
            // a selection to the document's end that holds nothing
            int last = saved.BlockCount - 1;
            while (saved.BlockXml(last).StartsWith("<w:sectPr", StringComparison.Ordinal)) last--;
            int end = saved.ParagraphText(last).Length;
            saved.ApplyParagraphEdit(last, new DocxParagraphReplaceRange(end, last, DocxParagraphReplaceRange.DocumentEdge, ["x"]) { OfSelection = true });
            saved.Undo(out change);
            TestReport.Check(change?.Caret == new DocxCaret(last, end) && change.SelectedFrom is null, $"{of}: typed over nothing at the document's end, undone: a bare caret ({change?.SelectedFrom}-{change?.Caret})");
            saved.DiscardJournal();
        }
    }

    /// <summary>
    /// A delete of more blocks than its undo step keeps the index's records of (<see cref="DocxWindowedDocument.KeepsTakenFrom"/>): undone after a save, whose index is another,
    /// and undone after the journal gave it back.
    /// </summary>
    private static void RunDeletedBlocks()
    {
        foreach (bool big in new[] { true, false })
        {
            string of = big ? "big" : "held", path = DocxFormatEditTest.WritePackage("undo-deleted-blocks-v1.docx", "", Paragraphs(3000)), journals = Fresh("undo-deleted-blocks-journals");
            var policy = new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Fresh("undo-deleted-blocks-index") };
            static string TextOf(DocxWindowedDocument document) => string.Join("|", Enumerable.Range(0, document.BlockCount - 1).Select(document.ParagraphText));
            string before, deleted;
            DocxEditHistory? kept;
            using (DocxWindowedDocument document = Opened(path, policy, journals, null))
            {
                before = TextOf(document);
                document.ApplyParagraphEdit(100, new DocxParagraphReplaceRange(3, 1500, 3, [""]));
                deleted = TextOf(document);
                document.SaveEdits();
                kept = document.TakeEditHistory();
            }
            string problem = "";
            using (DocxWindowedDocument saved = Opened(path, policy, journals, kept))
            {
                bool isDeleted = TextOf(saved) == deleted;
                saved.Undo();
                TestReport.Check(isDeleted && TextOf(saved) == before && saved.LiveIndexMatchesFreshScan(out problem), $"{of}: 1,400 blocks deleted, saved, undone: all back {problem}");
                saved.Redo();
                saved.Undo();
                TestReport.Check(TextOf(saved) == before && saved.LiveIndexMatchesFreshScan(out problem), $"{of}: redone and undone again {problem}");
                saved.ApplyParagraphEdit(100, new DocxParagraphReplaceRange(3, 1500, 3, [""]));
                saved.FlushJournalToDisk();
            }
            using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy);
            recovered.ScanAhead(int.MaxValue);
            DocxEditJournalState state = recovered.AttachJournal(journals);
            bool isReplayed = TextOf(recovered) == deleted;
            recovered.Undo();
            TestReport.Check(state == DocxEditJournalState.Recoverable && isReplayed && TextOf(recovered) == before && recovered.LiveIndexMatchesFreshScan(out problem), $"{of}: deleted, given back by the journal, undone: all back {problem}");
            recovered.DiscardJournal();
        }
    }

    /// <summary>IsHeadingBlock says what the list of headings says, for every block, before and after edits.</summary>
    private static void RunIsHeadingBlock()
    {
        foreach (bool big in new[] { true, false })
        {
            string of = big ? "big" : "held", path = DocxFormatEditTest.WritePackage("is-heading-block-v2.docx",
                "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>", string.Concat(Enumerable.Range(0, 400).Select(i =>
                "<w:p>" + (i % 7 == 3 ? "<w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>" : "") + (i % 14 == 3 ? "" : $"<w:r><w:t>text {i}</w:t></w:r>") + "</w:p>")));
            var policy = new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Fresh("is-heading-block-index") };
            using DocxWindowedDocument document = Opened(path, policy, Fresh("is-heading-block-journals"), null);
            string Wrong()
            {
                var listed = document.Headings.Select(heading => heading.BlockIndex).ToHashSet();
                return $"{listed.Count} headings, wrong: " + string.Join(",", Enumerable.Range(-1, document.BlockCount + 2).Where(block => document.IsHeadingBlock(block) != listed.Contains(block)).Take(5));
            }
            string opened = Wrong();
            bool wasHeading = document.IsHeadingBlock(17);
            document.ApplyParagraphEdit(17, new DocxParagraphReplaceText(0, 0, "typed"));      // an empty one of a heading style: a heading once it has text
            string typed = Wrong();
            document.ApplyParagraphEdit(4, new DocxParagraphSplit(0, 2));
            document.ApplyParagraphEdit(10, new DocxParagraphReplaceText(0, document.ParagraphText(10).Length, ""));
            string moved = Wrong();
            TestReport.Check(!opened.StartsWith("0 ") && opened.EndsWith("wrong: ") && typed.EndsWith("wrong: ") && moved.EndsWith("wrong: "), $"{of}: IsHeadingBlock is what the list of headings says (opened {opened}; typed {typed}; moved {moved})");
            TestReport.Check(!wasHeading && document.IsHeadingBlock(18), $"{of}: an empty paragraph of a heading style becomes a heading with its first letter");
        }
    }

    /// <summary>
    /// Typing that goes on in the same place after a save is a step of its own (VS Code textFileEditorModel.ts doSave: pushStackElement): one
    /// undo comes back to the saved text, and a journal replayed after a crash gives the text and the steps of the live document.
    /// </summary>
    private static void RunTypingGoesOn()
    {
        foreach (bool big in new[] { true, false })
        {
            string of = big ? "big" : "held", path = DocxFormatEditTest.WritePackage("undo-typing-goes-on-v1.docx", "", Paragraphs(3000));
            string journals = Fresh("undo-typing-goes-on-journals");
            var policy = new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Fresh("undo-typing-goes-on-index") };
            DocxWindowedDocument Typed(DocxEditHistory? history, int at, params string[] keys)
            {
                DocxWindowedDocument document = Opened(path, policy, journals, history);
                foreach (string key in keys) document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(at++, 0, key, ContinuesUndoStep: true));
                return document;
            }
            static DocxEditHistory? Saved(DocxWindowedDocument document)
            {
                document.SaveEdits();
                DocxEditHistory? history = document.TakeEditHistory();
                document.Dispose();
                return history;
            }
            DocxEditHistory? kept = Saved(Typed(null, 0, "a", "b"));
            string live;
            using (DocxWindowedDocument document = Typed(kept, 2, "c", "d"))
            {
                TestReport.Check(document.EditSteps(10).Undo.Length == 2, $"{of}: typing after a save is a step of its own ({document.EditSteps(10).Undo.Length} steps)");
                document.Undo();
                live = document.ParagraphText(5);
                TestReport.Check(live == "abparagraph 5 of the text" && !document.HasEdits, $"{of}: one undo comes back to the saved text, nothing unsaved ({live})");
                document.FlushJournalToDisk();
            }
            // the document let go of without a save: its journal is what a crash leaves
            using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
            {
                recovered.ScanAhead(int.MaxValue);
                DocxEditJournalState state = recovered.AttachJournal(journals);
                TestReport.Check(state == DocxEditJournalState.Recoverable && recovered.ParagraphText(5) == live && !recovered.CanUndo && recovered.EditSteps(10).Redo.Length == 1,
                    $"{of}: replayed after a crash, the text and the step to redo are the live document's ({state}, {recovered.ParagraphText(5)})");
                recovered.Redo();
                TestReport.Check(recovered.ParagraphText(5) == "abcdparagraph 5 of the text", $"{of}: the redo after the replay types it again ({recovered.ParagraphText(5)})");
                kept = Saved(recovered);
            }
            // undone past the save, then typed at that place
            using (DocxWindowedDocument again = Typed(kept, 4, "e"))
            {
                again.Undo();
                again.Undo();
                again.ApplyParagraphEdit(5, new DocxParagraphReplaceText(2, 0, "x", ContinuesUndoStep: true));
                string text = again.ParagraphText(5);
                TestReport.Check(text == "abxparagraph 5 of the text" && again.EditSteps(10).Undo.Length == 1, $"{of}: undone past the save, then typed: a step of its own ({text}, {again.EditSteps(10).Undo.Length})");
                again.DiscardJournal();
            }
            // a save that fails (the file changed outside, put back after) is no save: typing goes on in the same step
            using (DocxWindowedDocument unsaved = Typed(null, 4, "e", "f"))
            {
                DateTime written = File.GetLastWriteTimeUtc(path);
                File.SetLastWriteTimeUtc(path, written.AddMinutes(1));
                bool isRefused = false;
                try { unsaved.SaveEdits(); } catch (Exception refused) when (refused is WordDocumentSourceChangedException or DocxEditRefusedException) { isRefused = true; }      // the second: a big document
                File.SetLastWriteTimeUtc(path, written);
                unsaved.ApplyParagraphEdit(5, new DocxParagraphReplaceText(6, 0, "g", ContinuesUndoStep: true));
                int held = unsaved.EditSteps(10).Undo.Length;
                unsaved.Undo();
                TestReport.Check(isRefused && held == 1 && unsaved.ParagraphText(5) == "abcdparagraph 5 of the text" && !unsaved.HasEdits,
                    $"{of}: after a save that failed typing goes on in its step (refused {isRefused}, {held} steps, {unsaved.ParagraphText(5)})");
                unsaved.DiscardJournal();
            }
            // typed before a journal is attached: its replay does not know that step, so typing on does not join it
            using DocxWindowedDocument late = DocxWindowedDocument.Open(path, policy);
            late.ScanAhead(int.MaxValue);
            late.ApplyParagraphEdit(5, new DocxParagraphReplaceText(4, 0, "e"));
            late.AttachJournal(Fresh("undo-typing-goes-on-late-journals"));
            late.ApplyParagraphEdit(5, new DocxParagraphReplaceText(5, 0, "f", ContinuesUndoStep: true));
            late.ApplyParagraphEdit(5, new DocxParagraphReplaceText(6, 0, "g", ContinuesUndoStep: true));
            int steps = late.EditSteps(10).Undo.Length;
            late.Undo();
            TestReport.Check(steps == 2 && late.ParagraphText(5) == "abcdeparagraph 5 of the text", $"{of}: typing after a journal is attached does not join the typing before it ({steps} steps, {late.ParagraphText(5)})");
        }
    }

    /// <summary>notebook-live 51193182698: 40,000 paragraphs pasted into a big document, saved, then Ctrl+Z, which did nothing.</summary>
    private static void RunBigPaste()
    {
        const int count = 12000, pastedCount = 40000;
        string path = DocxFormatEditTest.WritePackage("undo-across-save-big-v1.docx", "", Paragraphs(count));
        string journals = Fresh("undo-across-save-big-journals");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true, CacheDirectory = Fresh("undo-across-save-big-index") };
        byte[] original = BodyOf(path);
        DocxEditHistory? history;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(6000, new DocxParagraphReplaceRangeFormatted(3, 6000, 3, Enumerable.Range(0, pastedCount).Select(i => new DocxPastedParagraph(
                [new DocxPastedRun($"pasted {i} "), new DocxPastedRun("bold", new DocxRunFormat(Bold: true))])).ToArray()));
            document.SaveEdits();
            history = document.TakeEditHistory();
        }
        TestReport.Check(history is not null, "a saved big document hands its undo history on");
        if (history is null) return;
        using (DocxWindowedDocument saved = DocxWindowedDocument.Open(path, policy))
        {
            saved.AdoptEditHistory(history);        // as the service does, right after the open: the file not indexed yet
            TestReport.Check(saved.CanUndo && !saved.HasEdits && saved.EditSteps(5).Undo.Length == 1, "before the saved file is indexed, the step is there to undo");
            saved.ScanAhead(int.MaxValue);
            saved.AttachJournal(journals);
            int? block = saved.Undo();
            TestReport.Check(block == 6000 && saved.BlockCount == count + 1 && saved.HasEdits && saved.ParagraphText(6000) == "paragraph 6000 of the text", $"undo after the save takes the big paste back ({saved.BlockCount} blocks)");
            saved.Redo();
            TestReport.Check(saved.BlockCount == count + pastedCount && !saved.HasEdits, $"redo puts it in again: no edits ({saved.BlockCount} blocks)");
            saved.Undo();
            saved.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy);
        recovered.ScanAhead(int.MaxValue);
        TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && recovered.BlockCount == count + 1, "the undo past the save replays from the journal after a crash");
        recovered.SaveEdits();
        TestReport.Check(BodyOf(path).AsSpan().SequenceEqual(original), "saved again: the document.xml it was before the paste, byte for byte");
    }

    /// <summary>A page setup and columns, saved, then undone: the first undo and redo past the save tell the step's kind, or the pages keep the paper undone.</summary>
    private static void RunPageSetup()
    {
        string path = DocxFormatEditTest.WritePackage("undo-across-save-page-setup-v1.docx", "", Paragraphs(12000));
        string journals = Fresh("undo-across-save-page-setup-journals");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true, CacheDirectory = Fresh("undo-across-save-page-setup-index") };
        DocxEditHistory history;
        using (DocxWindowedDocument document = Opened(path, policy, journals, null))
        {
            document.ApplyParagraphEdit(0, new DocxSetPageSetup(0, 15840, 12240, true, 720, 720, 720, 720, 720, 720, 0));
            document.SaveEdits();
            history = document.TakeEditHistory()!;
        }
        using (DocxWindowedDocument document = Opened(path, policy, journals, history))
        {
            document.Undo();
            TestReport.Check(document.LastUndoRedoKind == DocxEditStepKind.PageSetup && document.PageSetup(0) == DocxPageSetup.Default, $"the first undo after the save tells a page setup ({document.LastUndoRedoKind})");
            document.Redo();
            TestReport.Check(document.LastUndoRedoKind == DocxEditStepKind.PageSetup && document.PageSetup(0).IsLandscape, $"and its redo ({document.LastUndoRedoKind})");
            document.Undo();
            document.SaveEdits();
            history = document.TakeEditHistory()!;
        }
        using (DocxWindowedDocument document = Opened(path, policy, journals, history))
        {
            document.Redo();
            TestReport.Check(document.LastUndoRedoKind == DocxEditStepKind.PageSetup && document.PageSetup(0).IsLandscape, $"a redo that comes first after a save too ({document.LastUndoRedoKind})");
        }
    }

    private static string Paragraphs(int count) => string.Concat(Enumerable.Range(0, count).Select(i => $"<w:p><w:r><w:t>paragraph {i} of the text</w:t></w:r></w:p>"));

    private static string Fresh(string name)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save", name);
        // Windows deletes no file that is open, Linux does: a file an earlier case left open is told on both
        if (Directory.Exists("/proc/self/fd"))
        {
            string[] open = Directory.GetFiles("/proc/self/fd").Select(link => { try { return File.ResolveLinkTarget(link, false)?.FullName ?? ""; } catch (IOException) { return ""; } })
                .Where(file => file.StartsWith(folder + Path.DirectorySeparatorChar, StringComparison.Ordinal)).ToArray();
            TestReport.Check(open.Length == 0, $"{name}: nothing of an earlier case is open ({string.Join(", ", open.Select(Path.GetFileName))})");
        }
        if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        return folder;
    }

    private static byte[] BodyOf(string path)
    {
        using ZipArchive zip = ZipFile.OpenRead(path);
        using Stream part = zip.GetEntry("word/document.xml")!.Open();
        var bytes = new MemoryStream();
        part.CopyTo(bytes);
        return bytes.ToArray();
    }

    /// <summary>
    /// Old text the saved file no longer has: a short one stays in memory, a long one in a file beside the journal of just its size, gone
    /// when the document closes. Steps from before one save are undone after the next.
    /// </summary>
    private static void RunDeletedText()
    {
        const int count = 12000;
        string path = DocxFormatEditTest.WritePackage("undo-across-save-deleted-v1.docx", "", Paragraphs(count));
        string journals = Fresh("undo-across-save-deleted-journals");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true, CacheDirectory = Fresh("undo-across-save-deleted-index") };
        byte[] original = BodyOf(path);
        int memoryBefore = DocxCarriedHistory.HeldInMemoryBytes;
        DocxCarriedHistory.HeldInMemoryBytes = 128 << 10;
        try
        {
            DocxEditHistory history;
            using (DocxWindowedDocument document = Opened(path, policy, journals, null))
            {
                document.ApplyParagraphEdit(10, new DocxParagraphReplaceRange(0, 11, 0, [""]));
                document.SaveEdits();
                history = document.TakeEditHistory()!;
            }
            TestReport.Check(HistoryFiles(journals) == 0, "one deleted paragraph is held in memory: no file");
            using (DocxWindowedDocument document = Opened(path, policy, journals, history))
            {
                document.ApplyParagraphEdit(1000, new DocxParagraphReplaceRange(0, 9000, 0, [""]));
                document.SaveEdits();
                history = document.TakeEditHistory()!;
            }
            using (DocxWindowedDocument document = Opened(path, policy, journals, history))
            {
                long removed = 8000L * 60;
                long length = Directory.GetFiles(journals, "*.undo-*").Sum(file => new FileInfo(file).Length);
                TestReport.Check(HistoryFiles(journals) == 1 && length < removed * 2, $"8,000 deleted paragraphs are held in one file beside the journal, of their size ({length} bytes, the document {original.Length})");
                document.Undo();
                TestReport.Check(document.ParagraphText(8000) == "paragraph 8001 of the text", "undo after the save brings the deleted paragraphs back");
                document.SaveEdits();       // the redo steps too are carried over
                history = document.TakeEditHistory()!;
            }
            using (DocxWindowedDocument document = Opened(path, policy, journals, history))
            {
                TestReport.Check(HistoryFiles(journals) == 0, "text the saved file has again is held no more");
                TestReport.Check(document.CanRedo && document.CanUndo, "redo and undo both go on across the save");
                document.Redo();
                TestReport.Check(document.ParagraphText(1000) == "paragraph 9001 of the text", "redo after the save deletes them again");
                (long held, long inFile) = document.HeldHistoryForTest;
                TestReport.Check(held is > 0 and < 128 << 10 && inFile == 0, $"the saves' old texts are one short text in memory ({held} bytes)");
                document.Undo();
                document.Undo();
                TestReport.Check(!document.CanUndo && document.BlockCount == count + 1, "a step from two saves before is undone");
                document.SaveEdits();
                history = document.TakeEditHistory()!;
            }
            history.Dispose();
            TestReport.Check(BodyOf(path).AsSpan().SequenceEqual(original), "all undone and saved: the first document.xml, byte for byte");
            TestReport.Check(HistoryFiles(journals) == 0, "no history file is left");
        }
        finally { DocxCarriedHistory.HeldInMemoryBytes = memoryBefore; }
    }

    /// <summary>
    /// Random edits, undos, redos and saves, the document going between big (over the file) and small (held) at any save: after each step the
    /// text is a model's, and at the end undoing everything gives the first document.xml back.
    /// </summary>
    private static void RunRandom()
    {
        const int count = 300;
        string path = DocxFormatEditTest.WritePackage("undo-across-save-random-v1.docx", "", Paragraphs(count));
        string journals = Fresh("undo-across-save-random-journals"), index = Fresh("undo-across-save-random-index");
        byte[] original = BodyOf(path);
        var random = new Random(20261223);
        int memoryBefore = DocxCarriedHistory.HeldInMemoryBytes;
        DocxCarriedHistory.HeldInMemoryBytes = 2000;
        int saves = 0, grew = 0, shrank = 0;
        string? wrong = null;
        try
        {
            WordIndexPolicy Policy(bool big) => new() { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = index };
            bool isBig = true;
            DocxWindowedDocument document = Opened(path, Policy(true), journals, null);
            try
            {
                string Text() => string.Join("\n", Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
                var states = new List<string> { Text() };       // the document.xml at each step of the history; at: where it stands
                int at = 0;
                for (int i = 0; i < 400 && wrong is null; i++)
                {
                    int choice = random.Next(10);
                    if (choice < 4)
                    {
                        int first = random.Next(document.BlockCount - 1), last = Math.Min(document.BlockCount - 2, first + random.Next(12));
                        int from = random.Next(document.ParagraphText(first).Length + 1);
                        int to = random.Next(document.ParagraphText(last).Length + 1);
                        if (first == last && to < from) to = from;
                        if (random.Next(3) == 0 && (first < last || to > from))
                            document.ApplyParagraphEdit(first, new DocxParagraphFormatRange(from, last, to, new DocxRunFormat(Bold: random.Next(2) == 0)));
                        else document.ApplyParagraphEdit(first, new DocxParagraphReplaceRange(from, last, to, Enumerable.Range(0, 1 + random.Next(20)).Select(line => $"new {i}.{line}").ToArray()));
                        states.RemoveRange(at + 1, states.Count - at - 1);
                        // a format that changed nothing makes no step
                        if (document.EditSteps(int.MaxValue).Undo.Length > at) { states.Add(Text()); at++; }
                    }
                    else if (choice < 6 && document.CanUndo) { document.Undo(); at--; }
                    else if (choice < 8 && document.CanRedo) { document.Redo(); at++; }
                    else if (choice >= 8 && document.HasEdits)
                    {
                        document.SaveEdits();
                        DocxEditHistory? history = document.TakeEditHistory();
                        document.Dispose();
                        if (history is null) { wrong = $"no history at save {saves}"; break; }
                        bool nextBig = random.Next(3) > 0;
                        if (nextBig && !isBig) grew++; else if (isBig && !nextBig) shrank++;
                        document = Opened(path, Policy(isBig = nextBig), journals, history);
                        saves++;
                    }
                    if (at < 0 || at >= states.Count || Text() != states[at]) wrong = $"step {i} (choice {choice}, big {isBig}, {saves} saves)";
                    else if (document.EditSteps(int.MaxValue) is var steps && (steps.Undo.Length != at || steps.Redo.Length != states.Count - 1 - at))
                        wrong = $"step {i}: {steps.Undo.Length} to undo, {steps.Redo.Length} to redo, expected {at} and {states.Count - 1 - at}";
                }
                while (wrong is null && document.CanUndo) document.Undo();
                if (wrong is null && document.HasEdits) document.SaveEdits();
            }
            finally { document.Dispose(); }
            TestReport.Check(wrong is null && saves > 20 && grew > 3 && shrank > 3, $"random edits, undos and redos over {saves} saves ({grew} from held to over the file, {shrank} back) match a model {wrong}");
            TestReport.Check(BodyOf(path).AsSpan().SequenceEqual(original), "all undone and saved: the first document.xml, byte for byte");
            TestReport.Check(HistoryFiles(journals) == 0, "no history file is left");
        }
        finally { DocxCarriedHistory.HeldInMemoryBytes = memoryBefore; }
    }

    /// <summary>
    /// Random edits inside a table and a paragraph, whose undo steps name only what changed: typing that goes on in the step before (at another place of the block too),
    /// deletes, formats, undo, redo and saves. After each step the text is a model's and the index what a fresh scan gives; then the document is let go of unsaved, and
    /// its journal gives the same text back, and all of it undone the saved file's.
    /// </summary>
    private static void RunRandomInBlocks(int seed)
    {
        string table = "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>"
                       + string.Concat(Enumerable.Range(0, 12).Select(row => $"<w:tr><w:tc>{Paragraphs(1)}</w:tc><w:tc>{Paragraphs(1 + row % 3)}</w:tc></w:tr>")) + "</w:tbl>";
        string path = DocxFormatEditTest.WritePackage("undo-random-in-blocks-v1.docx", "", Paragraphs(60) + table + Paragraphs(60));
        string journals = Fresh("undo-random-in-blocks-journals"), index = Fresh("undo-random-in-blocks-index");
        var random = new Random(seed);
        int memoryBefore = DocxCarriedHistory.HeldInMemoryBytes, saves = 0, joins = 0;
        DocxCarriedHistory.HeldInMemoryBytes = 200;
        string? wrong = null;
        string problem = "";
        static string TextOf(DocxWindowedDocument document) => string.Join("\n", Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
        WordIndexPolicy Policy(bool big) => new() { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = index };
        try
        {
            bool isBig = seed % 2 == 0;
            string saved, last;
            DocxWindowedDocument document = Opened(path, Policy(isBig), journals, null);
            try
            {
                saved = TextOf(document);
                var states = new List<string> { saved };
                int at = 0;
                for (int i = 0; i < 300 && wrong is null; i++)
                {
                    bool isLast = i >= 298, changed = false;       // the last two end unsaved: the journal has something to give back
                    int choice = isLast ? 0 : random.Next(20), block = random.Next(3) == 0 ? 30 : 60;
                    string text = document.ParagraphText(block);
                    int from = random.Next(text.Length + 1), length = Math.Min(text.Length - from, random.Next(6));
                    if (choice < 13)
                    {
                        // the same letter as beside it, two bytes, a pair, an entity: where the bytes differ is not always where it was typed
                        string typed = random.Next(6) switch { 0 => "a", 1 => "\u05d2", 2 => "\U0001d11e", 3 => "&", 4 => "", _ => text.Length > from ? text.Substring(from, 1) : "p" };
                        if (typed.Length == 1 && (char.IsSurrogate(typed[0]) || typed[0] is '\r' or '\x07')) typed = "p";
                        if (isLast) (typed, length) = ("z", 0);
                        while (from > 0 && from < text.Length && char.IsLowSurrogate(text[from])) from--;
                        length = Math.Min(length, text.Length - from);
                        if (from + length < text.Length && char.IsLowSurrogate(text[from + length])) length++;
                        if (choice < 10 || length == 0) document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(from, random.Next(2) * length, typed, ContinuesUndoStep: random.Next(3) > 0));
                        else document.ApplyParagraphEdit(block, new DocxParagraphFormatRange(from, block, from + length, new DocxRunFormat(Bold: random.Next(2) == 0)));
                        string now = TextOf(document);
                        int steps = document.EditSteps(int.MaxValue).Undo.Length;
                        changed = now != states[at] || steps > at;
                        if (changed)
                        {
                            states.RemoveRange(at + 1, states.Count - at - 1);
                            if (steps > at) { states.Add(now); at++; }
                            else { states[at] = now; joins++; }
                        }
                    }
                    else if (choice < 16 && document.CanUndo) { document.Undo(); at--; changed = true; }
                    else if (choice < 19 && document.CanRedo) { document.Redo(); at++; changed = true; }
                    else if (choice == 19 && document.HasEdits)
                    {
                        saved = states[at];
                        document.SaveEdits();
                        DocxEditHistory? history = document.TakeEditHistory();
                        document.Dispose();
                        document = Opened(path, Policy(isBig = random.Next(2) == 0), journals, history);
                        saves++;
                    }
                    if (at < 0 || at >= states.Count || TextOf(document) != states[at]) wrong = $"step {i} (choice {choice}, block {block}, big {isBig}, {saves} saves): not the model's text";
                    else if (changed && !document.LiveIndexMatchesFreshScan(out problem)) wrong = $"step {i} (choice {choice}): {problem}";
                }
                last = TextOf(document);
                document.FlushJournalToDisk();
            }
            finally { document.Dispose(); }
            TestReport.Check(wrong is null && saves > 3 && joins > 10, $"seed {seed}: random edits inside a table and a paragraph over {saves} saves, {joins} joined steps, match a model {wrong}");
            using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, Policy(isBig));
            recovered.ScanAhead(int.MaxValue);
            DocxEditJournalState state = recovered.AttachJournal(journals);
            bool isReplayed = TextOf(recovered) == last && recovered.LiveIndexMatchesFreshScan(out problem);
            int undone = 0;
            while (recovered.CanUndo) { recovered.Undo(); undone++; }
            bool isSaved = TextOf(recovered) == saved && recovered.LiveIndexMatchesFreshScan(out problem);
            for (int i = 0; i < undone; i++) recovered.Redo();
            TestReport.Check(state == DocxEditJournalState.Recoverable && isReplayed && isSaved && TextOf(recovered) == last,
                $"seed {seed}: the journal gives the text back ({state}, {isReplayed}), its {undone} steps undone the saved file's ({isSaved}), redone the same again {problem}");
            recovered.DiscardJournal();
        }
        finally { DocxCarriedHistory.HeldInMemoryBytes = memoryBefore; }
    }

    /// <summary>A file changed by another program, a full history file, a failed save, a file a power cut left.</summary>
    private static void RunRefusals()
    {
        const int count = 3000;
        string path = DocxFormatEditTest.WritePackage("undo-across-save-refused-v1.docx", "", Paragraphs(count));
        string journals = Fresh("undo-across-save-refused-journals");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true, CacheDirectory = Fresh("undo-across-save-refused-index") };
        Directory.CreateDirectory(journals);
        string left = Path.Combine(journals, "other.journal.undo-left"), used = Path.Combine(journals, "other.journal.undo-used");
        File.WriteAllText(left, "x");
        int memoryBefore = DocxCarriedHistory.HeldInMemoryBytes;
        long fileBefore = DocxCarriedHistory.HeldInFileBytes;
        DocxCarriedHistory.HeldInMemoryBytes = 1000;
        try
        {
            DocxEditHistory? history;
            using (new FileStream(used, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (DocxWindowedDocument reader = DocxWindowedDocument.Open(path, policy))
            using (DocxWindowedDocument document = Opened(path, policy, journals, null))
            {
                TestReport.Check(!File.Exists(left) && File.Exists(used), "a history file a crash left is deleted at the next edit, one in use is not");
                document.ApplyParagraphEdit(100, new DocxParagraphReplaceRange(0, 600, 0, [""]));
                document.SaveEdits();       // while another copy of the file is open to read
                history = document.TakeEditHistory();
                TestReport.Check(history is not null, "saved while another window reads the file: the history goes on");
            }
            File.Delete(used);
            using (DocxWindowedDocument document = Opened(path, policy, journals, history))
            {
                ReplaceOutside(path, "paragraph 2000 of", "another paragraph 2000 of", CompressionLevel.Fastest);
                TestReport.Check(IsUndoRefused(document, path), "the file replaced outside after the save: no undo over it");
            }
            TestReport.Check(HistoryFiles(journals) == 0, "its history file is gone with it");
            // a part stored as it is (the save copies it so): one word of it for another and its CRC are a file of the same length, told by its directory
            const string style = "<w:style w:type=\"paragraph\" w:styleId=\"S\"><w:name w:val=\"First\"/></w:style>";
            string sameLength = DocxFormatEditTest.WritePackage("undo-replaced-same-length-v1.docx", style, Paragraphs(count));
            ReplaceOutside(sameLength, "", "", CompressionLevel.NoCompression);
            using (DocxWindowedDocument document = Opened(sameLength, policy, journals, null))
            {
                document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(0, 0, "a"));
                document.SaveEdits();
                history = document.TakeEditHistory();
            }
            using (DocxWindowedDocument document = Opened(sameLength, policy, journals, history))
            {
                long length = new FileInfo(sameLength).Length;
                bool isReplaced = ReplaceStoredPart(sameLength, "word/styles.xml", "First", "Other") && new FileInfo(sameLength).Length == length;
                TestReport.Check(isReplaced && document.CanUndo && IsUndoRefused(document, sameLength), "the file replaced outside by another of the same length: no undo over it");
            }
            using (DocxWindowedDocument document = Opened(path, policy, Fresh("undo-across-save-refused-journals"), null))
            {
                document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "a"));
                document.SaveEdits();
                history = document.TakeEditHistory();
            }
            File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddMinutes(10));
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
            {
                bool refused = false;
                try { document.AdoptEditHistory(history!); } catch (DocxEditRefusedException) { refused = true; }
                TestReport.Check(refused && !document.CanUndo, "a file that is not the one saved takes no history");
            }
            DocxCarriedHistory.HeldInFileBytes = 10000;
            using (DocxWindowedDocument document = Opened(path, policy, journals, null))
            {
                document.ApplyParagraphEdit(100, new DocxParagraphReplaceRange(0, 600, 0, [""]));
                document.SaveEdits();
                TestReport.Check(document.TakeEditHistory() is null && HistoryFiles(journals) == 0, "over the file's limit (as on a full disk): saved, no history, no file left");
            }
            using (DocxWindowedDocument document = Opened(path, policy, journals, null))
                TestReport.Check(document.ParagraphText(100) == "paragraph 1100 of the text", "that save is whole");
        }
        finally { (DocxCarriedHistory.HeldInMemoryBytes, DocxCarriedHistory.HeldInFileBytes) = (memoryBefore, fileBefore); }
    }

    /// <summary>The package written again, as another program does it, one text of its body for another.</summary>
    private static void ReplaceOutside(string path, string from, string to, CompressionLevel level)
    {
        var parts = new List<(string Name, string Text)>();
        using (ZipArchive zip = ZipFile.OpenRead(path))
            foreach (ZipArchiveEntry entry in zip.Entries)
                using (var reader = new StreamReader(entry.Open())) parts.Add((entry.FullName, reader.ReadToEnd()));
        DateTime written = File.GetLastWriteTimeUtc(path);
        using (var file = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete))
        using (var zip = new ZipArchive(file, ZipArchiveMode.Create))
            foreach ((string name, string text) in parts)
                using (var writer = new StreamWriter(zip.CreateEntry(name, level).Open(), new System.Text.UTF8Encoding(false)))
                    writer.Write(from.Length > 0 && name == "word/document.xml" ? text.Replace(from, to) : text);
        File.SetLastWriteTimeUtc(path, written.AddMinutes(5));
    }

    /// <summary>A part stored without compression changed in the file's own bytes, with its CRC in both places of the zip that name it. False: not found so.</summary>
    private static bool ReplaceStoredPart(string path, string part, string from, string to)
    {
        byte[] text;
        using (ZipArchive zip = ZipFile.OpenRead(path))
        using (Stream stream = zip.GetEntry(part)!.Open())
        using (var copy = new MemoryStream()) { stream.CopyTo(copy); text = copy.ToArray(); }
        byte[] changed = System.Text.Encoding.UTF8.GetBytes(System.Text.Encoding.UTF8.GetString(text).Replace(from, to)), file = File.ReadAllBytes(path);
        int replaced = Put(text, changed), crcs = Put(CrcOf(text), CrcOf(changed));
        DateTime written = File.GetLastWriteTimeUtc(path);
        File.WriteAllBytes(path, file);
        File.SetLastWriteTimeUtc(path, written.AddMinutes(5));
        return replaced == 1 && crcs == 2 && changed.Length == text.Length;

        int Put(byte[] old, byte[] now)
        {
            int count = 0;
            for (int at = 0, found; (found = file.AsSpan(at).IndexOf(old)) >= 0; at += found + now.Length, count++) now.CopyTo(file, at + found);
            return count;
        }
        static byte[] CrcOf(byte[] bytes)
        {
            DocxPackageCrc32 crc = DocxPackageCrc32.Start();
            crc.Append(bytes, 0, bytes.Length);
            return BitConverter.GetBytes(crc.Value);
        }
    }

    /// <summary>Undo is refused and the file stays as it is.</summary>
    private static bool IsUndoRefused(DocxWindowedDocument document, string path)
    {
        byte[] before = File.ReadAllBytes(path);
        try { document.Undo(); return false; }
        catch (Exception exception) when (exception is DocxEditRefusedException or WordDocumentSourceChangedException) { return File.ReadAllBytes(path).AsSpan().SequenceEqual(before); }
    }

    /// <summary>What a long history keeps in memory: no document it came from, and no old text when a small document grew big.</summary>
    private static void RunMemory()
    {
        string path = DocxFormatEditTest.WritePackage("undo-across-save-memory-v1.docx", "", Paragraphs(3000));
        string journals = Fresh("undo-across-save-memory-journals"), index = Fresh("undo-across-save-memory-index");
        WordIndexPolicy Policy(bool big) => new() { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = index };
        var documents = new List<WeakReference>();
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        DocxEditHistory? EditAndSave(DocxEditHistory? before, bool big, int number)
        {
            using DocxWindowedDocument document = Opened(path, Policy(big), journals, before);
            documents.Add(new WeakReference(document));
            document.ApplyParagraphEdit(number * 7, new DocxParagraphReplaceText(0, 1, "x"));
            document.SaveEdits();
            return document.TakeEditHistory();
        }
        DocxEditHistory? history = null;
        for (int i = 0; i < 20; i++) history = EditAndSave(history, big: i % 7 != 3, i);
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        int alive = documents.Count(document => document.IsAlive);
        TestReport.Check(history is not null && alive == 0, $"after {documents.Count} saves the history keeps no closed document in memory ({alive} alive)");
        GC.KeepAlive(history);
        history!.Dispose();

        int memoryBefore = DocxCarriedHistory.HeldInMemoryBytes;
        long fileBefore = DocxCarriedHistory.HeldInFileBytes;
        DocxCarriedHistory.HeldInMemoryBytes = 10000;
        try
        {
            DocxEditHistory GrownHistory()
            {
                using DocxWindowedDocument document = Opened(path, Policy(false), journals, null);
                document.ApplyParagraphEdit(100, new DocxParagraphReplaceRange(0, 2100, 0, [""]));
                document.SaveEdits();
                return document.TakeEditHistory()!;
            }
            string deleted;
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, Policy(false))) deleted = document.ParagraphText(1500);
            history = GrownHistory();
            using (DocxWindowedDocument document = Opened(path, Policy(true), journals, history))
            {
                TestReport.Check(HistoryFiles(journals) == 1, "a held document opened over the file: its old text goes to the history's file, not into memory");
                document.Undo();
                TestReport.Check(document.ParagraphText(1500) == deleted && document.HeldHistoryForTest is var held && held.Bytes == held.InFile, "and undo reads it there");
                document.SaveEdits();
            }
            history = GrownHistory();
            DocxCarriedHistory.HeldInFileBytes = 20000;
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, Policy(true)))
            {
                bool refused = false;
                try { document.AdoptEditHistory(history); } catch (DocxEditRefusedException) { refused = true; }
                TestReport.Check(refused && !document.CanUndo && HistoryFiles(journals) == 0, "over the file's limit there: refused (the host tells the user), no file left");
            }
        }
        finally { (DocxCarriedHistory.HeldInMemoryBytes, DocxCarriedHistory.HeldInFileBytes) = (memoryBefore, fileBefore); }
    }

    /// <summary>A save of a copy not edited since it took the history over.</summary>
    private static void RunUntouched()
    {
        string path = DocxFormatEditTest.WritePackage("undo-across-save-untouched-v1.docx", "", Paragraphs(3000));
        string journals = Fresh("undo-across-save-untouched-journals");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true, CacheDirectory = Fresh("undo-across-save-untouched-index") };
        DocxEditHistory? history;
        using (DocxWindowedDocument document = Opened(path, policy, journals, null))
        {
            document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(0, 9, "x"));
            document.SaveEdits();
            history = document.TakeEditHistory();
        }
        using (DocxWindowedDocument document = Opened(path, policy, journals, history))
        {
            document.SaveEdits();
            history = document.TakeEditHistory();
        }
        TestReport.Check(history is not null, "saved again with nothing edited: the history that waits goes on");
        using (DocxWindowedDocument document = Opened(path, policy, journals, history))
        {
            if (document.CanUndo) document.Undo();
            TestReport.Check(document.ParagraphText(5) == "paragraph 5 of the text", "and undoes past both saves");
        }
    }

    /// <summary>Typing with an autosave after each edit in a big book: what the history adds to a save, at the start and after many steps.</summary>
    private static void RunAutosaveCost()
    {
        const int count = 50000, saves = 200;
        string path = DocxFormatEditTest.WritePackage("undo-across-save-cost-v1.docx", "", Paragraphs(count));
        string journals = Fresh("undo-across-save-cost-journals");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true, CacheDirectory = Fresh("undo-across-save-cost-index") };
        var save = new double[saves];
        var carry = new double[saves];
        DocxEditHistory? history = null;
        for (int i = 0; i < saves; i++)
        {
            long carryBefore = DocxWindowedDocument.CarryTicksForTest;
            using DocxWindowedDocument document = Opened(path, policy, journals, history);
            for (int key = 0; key < 20; key++) document.ApplyParagraphEdit((i * 7919 + key) % count, new DocxParagraphReplaceText(0, 1, "x"));
            var watch = System.Diagnostics.Stopwatch.StartNew();
            document.SaveEdits();
            save[i] = watch.Elapsed.TotalMilliseconds;
            carry[i] = (DocxWindowedDocument.CarryTicksForTest - carryBefore) * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
            history = document.TakeEditHistory();
        }
        static double Median(IEnumerable<double> values) => values.OrderBy(v => v).ElementAt(values.Count() / 2);
        Console.WriteLine($"   autosave medians, saves 11-50: save {Median(save.Skip(10).Take(40)):0.0} ms, the history made ready and taken over {Median(carry.Skip(10).Take(40)):0.00} ms");
        Console.WriteLine($"   autosave medians, saves {saves - 39}-{saves} ({saves * 20} steps): save {Median(save.Skip(saves - 40)):0.0} ms, the history made ready and taken over {Median(carry.Skip(saves - 40)):0.00} ms");
        using DocxWindowedDocument last = Opened(path, policy, journals, history);
        TestReport.Check(last.EditSteps(int.MaxValue).Undo.Length == saves * 20, $"{saves} autosaves: every step is still there");
        TestReport.Check(Median(carry.Skip(saves - 40)) < Median(save.Skip(saves - 40)) / 4, "the history is a small part of a save, after thousands of steps too");
        while (last.CanUndo) last.Undo();
        TestReport.Check(last.ParagraphText(0) == "paragraph 0 of the text" && last.ParagraphText(7919) == "paragraph 7919 of the text", "and undone back past the first save");
    }

    /// <summary>
    /// A file another program changed while nothing was unsaved is noticed before an edit or undo, a held body's too (which reads nothing from it), and opened again
    /// with nothing of the old one; typing after a save, or with edits unsaved, notices nothing here.
    /// </summary>
    private static void RunChangedOutside()
    {
        foreach (bool big in new[] { true, false })
        {
            string of = big ? "big" : "held", path = DocxFormatEditTest.WritePackage("undo-changed-outside-v1.docx", "", Paragraphs(3000)), journals = Fresh("undo-changed-outside-journals");
            var policy = new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Fresh("undo-changed-outside-index") };
            byte[] older = File.ReadAllBytes(path);
            DocxEditHistory? history;
            using (DocxWindowedDocument document = Opened(path, policy, journals, null))
            {
                document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(0, 0, "a"));
                TestReport.Check(!IsTold(document), $"{of}: edits held, the file as it was: nothing told");
                document.SaveEdits();
                history = document.TakeEditHistory();
            }
            using (DocxWindowedDocument document = Opened(path, policy, journals, history))
            {
                TestReport.Check(!IsTold(document), $"{of}: saved by ourselves: nothing told");
                // an edit undone: nothing unsaved, but the journal has records
                document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(1, 0, "b"));
                document.Undo();
                File.WriteAllBytes(path, older);
                TestReport.Check(!document.HasEdits && document.CanUndo && IsTold(document), $"{of}: an older version put back is noticed before an undo");
            }
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
            {
                if (!document.IsIndexComplete) document.ScanAhead(int.MaxValue);
                TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Empty, $"{of}: no unsaved edits are told of when it is opened again");
                document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(0, 0, "c"));
                TestReport.Check(document.ParagraphText(5) == "cparagraph 5 of the text", $"{of}: the edit is made on the text the file has now");
                File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddMinutes(1));
                TestReport.Check(!IsTold(document), $"{of}: with edits unsaved it is the user's to decide, as before");
                document.DiscardJournal();
            }
            // the history of a save, for a copy that was opened before it
            using (DocxWindowedDocument before = DocxWindowedDocument.Open(path, policy))
            {
                if (!before.IsIndexComplete) before.ScanAhead(int.MaxValue);
                using (DocxWindowedDocument document = Opened(path, policy, journals, null))
                {
                    document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(0, 0, "d"));
                    document.SaveEdits();
                    history = document.TakeEditHistory()!;
                }
                bool isRefused = false;
                try { before.AdoptEditHistory(history); } catch (DocxEditRefusedException) { isRefused = true; }
                TestReport.Check(isRefused, $"{of}: a copy opened before the save does not take its history");
            }
        }
    }

    private static bool IsTold(DocxWindowedDocument document)
    {
        try { document.ThrowIfChangedOutsideUnedited(); return false; }
        catch (WordDocumentSourceChangedException) { return true; }
    }

    /// <summary>
    /// A sync or a backup writes the file again as it was: only its time is another. With nothing unsaved nothing is told, undo and redo stay, are journaled, and a save goes
    /// over it; a file of the same length with one part's CRC another is a change.
    /// </summary>
    private static void RunWrittenAgainAsItWas()
    {
        foreach (bool big in new[] { true, false })
        {
            string of = big ? "big" : "held", path = DocxFormatEditTest.WritePackage("undo-written-again-v1.docx", "", Paragraphs(3000)), journals = Fresh("undo-written-again-journals");
            var policy = new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = Fresh("undo-written-again-index") };
            const string text = "paragraph 5 of the text";
            void Again(int hours) => File.SetLastWriteTimeUtc(path, File.GetLastWriteTimeUtc(path).AddHours(hours));
            DocxEditHistory? history;
            using (DocxWindowedDocument document = Opened(path, policy, journals, null))
            {
                document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(0, 0, "a"));
                document.SaveEdits();
                history = document.TakeEditHistory();
            }
            using (DocxWindowedDocument document = Opened(path, policy, journals, history))
            {
                Again(1);
                TestReport.Check(!IsTold(document) && document.CanUndo, $"{of}: written again as it was: not told, undo stays");
                document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(1, 0, "b"));
                document.Undo();
                Again(1);
                TestReport.Check(!document.HasSourceChanged && document.RenderBlocks(2000, 1)[0].Html.Contains("paragraph 2000 "), $"{of}: and after an edit taken back; what is shown next is read from it");
                document.Undo();
                bool isUndone = document.ParagraphText(5) == text;
                document.Redo();
                document.Redo();
                TestReport.Check(isUndone && document.ParagraphText(5) == "ab" + text, $"{of}: undo and redo go over it");
                document.FlushJournalToDisk();
            }
            using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
            {
                recovered.ScanAhead(int.MaxValue);
                TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && recovered.ParagraphText(5) == "ab" + text, $"{of}: closed without a save, the journal brings the redo back");
                recovered.SaveEdits();
            }
            using (DocxWindowedDocument document = Opened(path, policy, journals, null))
            {
                Again(1);
                IsTold(document);
                document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(0, 0, "c"));
                document.SaveEdits();
            }
            using (DocxWindowedDocument document = Opened(path, policy, journals, null))
            {
                TestReport.Check(document.ParagraphText(5) == "cab" + text, $"{of}: a save goes over the file written again");
                byte[] other = File.ReadAllBytes(path);
                int entry = other.AsSpan().LastIndexOf("PK\u0001\u0002"u8);
                other[entry + 16] ^= 1;
                DateTime written = File.GetLastWriteTimeUtc(path);
                File.WriteAllBytes(path, other);
                File.SetLastWriteTimeUtc(path, written.AddHours(1));
                TestReport.Check(IsTold(document) && document.HasSourceChanged, $"{of}: a file of the same length whose part has another CRC is told");
            }
        }
    }

    /// <summary>
    /// Save As goes on in the new file with its undo (LibreOffice's rule), while the document it was made from keeps its own edits and history:
    /// each is undone and redone on its own, whichever closes first, over the file and held, its old text in memory and in a file.
    /// </summary>
    private static void RunSaveAs()
    {
        int memoryBefore = DocxCarriedHistory.HeldInMemoryBytes;
        DocxCarriedHistory.HeldInMemoryBytes = 32 << 10;
        try
        {
            foreach (bool big in new[] { true, false })
                foreach (bool sourceStays in new[] { true, false })
                {
                    string name = $"{(big ? "big" : "held")}, {(sourceStays ? "the old file still open" : "the old file closed")}";
                    string path = DocxFormatEditTest.WritePackage("undo-save-as-v1.docx", "", Paragraphs(3000));
                    string copy = Path.Combine(Path.GetDirectoryName(path)!, "undo-save-as-copy-v1.docx");
                    File.Delete(copy);
                    string journals = Fresh("undo-save-as-journals"), index = Fresh("undo-save-as-index");
                    var policy = new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, IndexesOnDemand = big, CacheDirectory = index };
                    byte[] original = BodyOf(path);
                    DocxEditHistory? history;
                    using (DocxWindowedDocument first = Opened(path, policy, journals, null))
                    {
                        first.ApplyParagraphEdit(100, new DocxParagraphReplaceRange(0, 1500, 0, [""]));
                        first.SaveEdits();
                        history = first.TakeEditHistory();
                    }
                    byte[] saved = BodyOf(path);
                    DocxWindowedDocument source = Opened(path, policy, journals, history);
                    source.ApplyParagraphEdit(5, new DocxParagraphReplaceText(0, 9, "typed"));
                    source.ApplyParagraphEdit(20, new DocxParagraphInsertNote(4));
                    source.ApplyParagraphEdit(30, new DocxParagraphReplaceText(0, 9, "undone"));
                    source.Undo();
                    source.SaveEditsAsCopy(copy);
                    byte[] copied = BodyOf(copy);
                    DocxEditHistory? copyHistory = source.CopyEditHistory(copy);
                    TestReport.Check(copyHistory is not null, $"Save As ({name}): the new file gets a history");
                    if (copyHistory is null) { source.Dispose(); continue; }
                    TestReport.Check(source.HasEdits && source.CanUndo && source.CanRedo, $"Save As ({name}): the old file keeps its edits and its history");
                    if (!sourceStays) source.Dispose();
                    using (DocxWindowedDocument target = Opened(copy, policy, journals, copyHistory))
                    {
                        TestReport.Check(!target.HasEdits && target.CanUndo && target.CanRedo, $"Save As ({name}): the new file has nothing unsaved, undo and redo");
                        if (target.CanRedo) target.Redo();
                        TestReport.Check(target.ParagraphText(30).StartsWith("undone", StringComparison.Ordinal), $"Save As ({name}): the step undone before it is made again");
                        int steps = 0;
                        while (target.CanUndo) { target.Undo(); steps++; }
                        TestReport.Check(steps == 4 && target.HasEdits, $"Save As ({name}): every step is undone, back past the save before ({steps})");
                        target.SaveEdits();
                        target.TakeEditHistory()?.Dispose();
                    }
                    TestReport.Check(BodyOf(copy).AsSpan().SequenceEqual(original), $"Save As ({name}): all undone and saved, the first document.xml byte for byte");
                    if (sourceStays)
                    {
                        source.Undo();
                        source.Redo();
                        source.SaveEdits();
                        TestReport.Check(BodyOf(path).AsSpan().SequenceEqual(copied), $"Save As ({name}): the old file saves the same text after an undo and a redo of its own");
                        source.TakeEditHistory()?.Dispose();
                        source.Dispose();
                    }
                    else TestReport.Check(BodyOf(path).AsSpan().SequenceEqual(saved), $"Save As ({name}): the old file is as it was");
                    TestReport.Check(HistoryFiles(journals) == 0, $"Save As ({name}): no history file is left");
                }
            RunSaveAsOfChangedFile();
        }
        finally { DocxCarriedHistory.HeldInMemoryBytes = memoryBefore; }
    }

    private static DocxWindowedDocument Opened(string path, WordIndexPolicy policy, string journals, DocxEditHistory? history)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        if (history is not null) document.AdoptEditHistory(history);
        document.ScanAhead(int.MaxValue);
        document.AttachJournal(journals);
        return document;
    }

    /// <summary>A big document's file is changed by another program after its copy is written: the text a step took out was in it. The copy has no undo, and that is no error.</summary>
    private static void RunSaveAsOfChangedFile()
    {
        string path = DocxFormatEditTest.WritePackage("undo-save-as-changed-v1.docx", "", Paragraphs(3000)), copy = Path.Combine(Path.GetDirectoryName(path)!, "undo-save-as-changed-copy-v1.docx");
        File.Delete(copy);
        string journals = Fresh("undo-save-as-changed-journals");
        using DocxWindowedDocument source = Opened(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true, CacheDirectory = Fresh("undo-save-as-changed-index") }, journals, null);
        source.ApplyParagraphEdit(100, new DocxParagraphReplaceRange(0, 1500, 0, [""]));
        source.SaveEditsAsCopy(copy);
        File.SetLastWriteTimeUtc(path, File.GetLastWriteTimeUtc(path).AddHours(1));
        string found;
        try { using DocxEditHistory? history = source.CopyEditHistory(copy); found = history is null ? "none" : "a history"; }
        catch (Exception exception) { found = exception.GetType().Name; }
        TestReport.Check(found == "none" && HistoryFiles(journals) == 0, $"Save As, the big file changed right after: the new file has no undo, no error ({found})");
    }

    private static int HistoryFiles(string journals) => Directory.Exists(journals) ? Directory.GetFiles(journals, "*.undo-*").Length : 0;
}
