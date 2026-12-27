using System.Diagnostics;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Paragraph editing of a big document (sidecar mode: the body read from the file, never held): random typing, Enter,
/// Backspace joins, undo and redo against a plain model (a list of paragraph texts), then save and reopen - the text and
/// the block count as the model's. A file whose body is over the 8 MB in-memory limit, opened as the app opens it.
/// Run: FastDocView.Tests --sidecar-edits [paragraphs] [edits] [seed].
/// </summary>
public static class DocxSidecarEditTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run(int paragraphs, int edits, int seed)
    {
        TestReport.Step($"Docx sidecar paragraph edits: {paragraphs} paragraphs, {edits} random edits, save, reopen");
        string folder = Path.Combine(TestReport.OutputDirectory, "sidecar-edits");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, $"big-{paragraphs}-v1.docx");
        File.Delete(path);
        var model = new List<string>();
        Write(path, paragraphs, model);
        var policy = new WordIndexPolicy { CacheDirectory = Path.Combine(folder, "cache") };
        string migrationPath = Path.Combine(folder, $"big-{paragraphs}-migration-v1.docx");
        File.Copy(path, migrationPath, overwrite: true);
        RunMigration(migrationPath, policy, Path.Combine(folder, "migration-journals"), model);
        string journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var random = new Random(seed);
        var watch = Stopwatch.StartNew();
        var history = new List<List<string>>();
        var redo = new List<List<string>>();
        int rescansBefore = DocxWindowedDocument.WholeRescansForTest;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            long bodyBytes = document.CurrentIndex.DocumentEntry.UncompressedSize;
            Console.WriteLine($"   body {bodyBytes / 1024 / 1024.0:F1} MB, {document.BlockCount} blocks, open {watch.Elapsed.TotalMilliseconds:F0} ms, edits paragraphs: {document.EditsParagraphs}");
            TestReport.Check(bodyBytes > 8 * 1024 * 1024 && !document.HasLiveBodyForTest && document.EditsParagraphs,
                             "a body over 8 MB opens in sidecar mode and takes paragraph edits");
            int Block(int paragraph) => paragraph;      // one paragraph per block; after them an empty paragraph and the body end
            // run edits first (held as block overlays until the first paragraph edit takes them into the edited body), one
            // block edited twice
            List<string> beforeRuns = [.. model];
            int twice = random.Next(model.Count);
            foreach (int p in new[] { twice, random.Next(model.Count), twice, random.Next(model.Count) })
            {
                document.ApplyEdit(Block(p), new DocxRunInsertText(0, 0, "run"));
                model[p] = "run" + model[p];
            }
            TestReport.Check(!document.HasLiveBodyForTest, "run edits of a big document stay block overlays");
            // the first paragraph edit takes the overlays over as one undo step a block, in block order: the model's history
            // gets the same steps (each undoes one block's overlays), then the edit's own
            List<int> overlaid = Enumerable.Range(0, model.Count).Where(q => model[q] != beforeRuns[q]).ToList();
            for (int i = 0; i < overlaid.Count; i++)
            {
                List<string> state = [.. model];
                foreach (int q in overlaid.Skip(i)) state[q] = beforeRuns[q];
                history.Add(state);
            }
            int firstTyped = random.Next(model.Count);
            history.Add([.. model]);
            document.ApplyParagraphEdit(Block(firstTyped), new DocxParagraphReplaceText(0, 0, "typed"));
            model[firstTyped] = "typed" + model[firstTyped];
            TestReport.Check(document.HasLiveBodyForTest, "the first paragraph edit takes the overlays into the edited body");
            int problems = 0;
            var counts = new Dictionary<string, int>();
            for (int edit = 0; edit < edits; edit++)
            {
                int p = random.Next(model.Count);
                string kind;
                int roll = random.Next(10);
                if (roll < 4)
                {
                    int at = random.Next(model[p].Length + 1);
                    history.Add([.. model]); redo.Clear();
                    document.ApplyParagraphEdit(Block(p), new DocxParagraphReplaceText(at, 0, "typed"));
                    model[p] = model[p].Insert(at, "typed");
                    kind = "type";
                }
                else if (roll < 6)
                {
                    int at = random.Next(1, Math.Max(2, model[p].Length));
                    history.Add([.. model]); redo.Clear();
                    document.ApplyParagraphEdit(Block(p), new DocxParagraphSplit(0, at));
                    string text = model[p];
                    model[p] = text.Substring(0, Math.Min(at, text.Length));
                    model.Insert(p + 1, text.Substring(Math.Min(at, text.Length)));
                    kind = "Enter";
                }
                else if (roll < 8 && p + 1 < model.Count)
                {
                    history.Add([.. model]); redo.Clear();
                    document.ApplyParagraphEdit(Block(p), new DocxParagraphJoinNext());
                    model[p] += model[p + 1];
                    model.RemoveAt(p + 1);
                    kind = "join";
                }
                else if (roll == 8 && history.Count > 0)
                {
                    document.Undo();
                    redo.Add(model);
                    model = history[^1];
                    history.RemoveAt(history.Count - 1);
                    kind = "undo";
                }
                else if (redo.Count > 0)
                {
                    document.Redo();
                    history.Add(model);
                    model = redo[^1];
                    redo.RemoveAt(redo.Count - 1);
                    kind = "redo";
                }
                else continue;
                counts[kind] = counts.GetValueOrDefault(kind) + 1;
                // the block count and a few paragraphs around the edit, every time; every paragraph now and then
                bool all = edit % 50 == 49;
                if (document.BlockCount != model.Count + 2) { if (problems++ < 3) Console.WriteLine($"   edit {edit} ({kind}): {document.BlockCount} blocks, model {model.Count + 2}"); continue; }
                IEnumerable<int> check = all ? Enumerable.Range(0, model.Count) : Enumerable.Range(Math.Max(0, p - 2), Math.Min(model.Count, p + 3) - Math.Max(0, p - 2));
                foreach (int q in check)
                    if (document.ParagraphText(q) != model[q]) { if (problems++ < 3) Console.WriteLine($"   edit {edit} ({kind}): paragraph {q} is '{document.ParagraphText(q)}', model '{model[q]}'"); break; }
            }
            int rescans = DocxWindowedDocument.WholeRescansForTest - rescansBefore;
            Console.WriteLine($"   {string.Join(", ", counts.OrderBy(c => c.Key).Select(c => $"{c.Key} {c.Value}"))} in {watch.Elapsed.TotalSeconds:F1} s; whole rescans {rescans}");
            TestReport.Check(problems == 0, $"after every edit: the block count and the paragraphs around it as the model's ({problems} differ)");
            TestReport.Check(rescans == 0, $"no edit, undo or redo scanned the whole body ({rescans})");
            CheckRangeEdits(document, model);
            {
                // the render read path: a window of 40 blocks drawn, its outside-change checks counted and timed
                long checks = DocxCheckedView.ChecksForTest, ticks = DocxCheckedView.CheckTicksForTest;
                var render = Stopwatch.StartNew();
                document.RenderBlocks(model.Count / 2, 40);
                render.Stop();
                long n = DocxCheckedView.ChecksForTest - checks;
                double ms = (DocxCheckedView.CheckTicksForTest - ticks) * 1000.0 / Stopwatch.Frequency;
                Console.WriteLine($"   outside-change checks drawing 40 blocks: {n} checks, {ms:F2} ms of {render.Elapsed.TotalMilliseconds:F1} ms");
                TestReport.Check(n <= 2, $"drawing a window of blocks checks the file at most twice ({n})");
            }
            Console.WriteLine($"   outside-change checks of the view: {DocxCheckedView.ChecksForTest}, {DocxCheckedView.CheckTicksForTest * 1e6 / Stopwatch.Frequency / Math.Max(1, DocxCheckedView.ChecksForTest):F1} us each, {DocxCheckedView.CheckTicksForTest * 1000.0 / Stopwatch.Frequency:F1} ms in all");
            CheckChangedOutside(document, path, folder, model);
        }
        // closed unsaved: the journal replays the edits through the tree on the next open
        watch.Restart();
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            int rescansBeforeReplay = DocxWindowedDocument.WholeRescansForTest;
            DocxEditJournalState state = recovered.AttachJournal(journals);
            Console.WriteLine($"   reopen + journal replay {watch.Elapsed.TotalMilliseconds:F0} ms ({DocxWindowedDocument.WholeRescansForTest - rescansBeforeReplay} whole rescans)");
            int differ = recovered.BlockCount == model.Count + 2 ? Enumerable.Range(0, model.Count).Count(q => recovered.ParagraphText(q) != model[q]) : -1;
            int replayRescans = DocxWindowedDocument.WholeRescansForTest - rescansBeforeReplay;
            TestReport.Check(replayRescans == 0, $"the replay scanned the whole body {replayRescans} times (0)");
            TestReport.Check(state == DocxEditJournalState.Recoverable && differ == 0,
                             $"the journal replays the unsaved edits: {recovered.BlockCount} blocks (model {model.Count + 2}), {differ} paragraphs differ");
            watch.Restart();
            recovered.SaveEdits();
            Console.WriteLine($"   save {watch.Elapsed.TotalMilliseconds:F0} ms");
        }
        watch.Restart();
        using (DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy))
        {
            reopened.ScanAhead(int.MaxValue);
            Console.WriteLine($"   reopen {watch.Elapsed.TotalMilliseconds:F0} ms, {reopened.BlockCount} blocks");
            int differ = Enumerable.Range(0, model.Count).Count(q => reopened.ParagraphText(q) != model[q]);
            TestReport.Check(reopened.BlockCount == model.Count + 2 && differ == 0,
                             $"saved and reopened: {reopened.BlockCount} blocks (model {model.Count + 2}), {differ} paragraphs differ");
        }
    }

    /// <summary>
    /// The file changed outside while a big document is edited (its write time moved): every edit, read of the file's text
    /// and save over it or copy of it is refused with the typed ChangedOutside reason; the edits' text can still be saved to
    /// a new file. With the write time back, editing goes on.
    /// </summary>
    private static void CheckChangedOutside(DocxWindowedDocument document, string path, string folder, List<string> model)
    {
        DateTime written = File.GetLastWriteTimeUtc(path);
        File.SetLastWriteTimeUtc(path, written.AddHours(1));
        try
        {
            bool Refused2(Action action)
            {
                try { action(); return false; }
                catch (DocxEditRefusedException) { return true; }
            }
            bool Refused(Action action)
            {
                try { action(); return false; }
                catch (DocxEditRefusedException refused) { return refused.Reason == DocxEditRefusal.ChangedOutside && refused.KeptAt == document.EditJournalPath; }
            }
            int unedited = Enumerable.Range(0, model.Count).First(q => model[q].StartsWith("Line ", StringComparison.Ordinal));
            TestReport.Check(Refused(() => document.ApplyParagraphEdit(unedited, new DocxParagraphReplaceText(0, 0, "x"))), "changed outside: a paragraph edit is refused (ChangedOutside)");
            TestReport.Check(Refused(() => document.Undo()), "changed outside: undo is refused (ChangedOutside)");
            bool readRefused;
            try { document.RenderBlocks(unedited, 1); readRefused = false; }
            catch (DocxEditRefusedException refused) { readRefused = refused.Reason == DocxEditRefusal.ChangedOutside; }
            catch (WordDocumentSourceChangedException) { readRefused = true; }
            TestReport.Check(readRefused, "changed outside: drawing a block of the file's text is refused (typed)");
            string copy = Path.Combine(folder, "changed-outside-copy.docx");
            File.Delete(copy);
            TestReport.Check(Refused(() => document.SaveEditsAsCopy(copy)) && !File.Exists(copy), "changed outside: a copy of the whole document is refused (ChangedOutside)");
            TestReport.Check(Refused(() => document.SaveEdits()), "changed outside: saving over the file is refused (ChangedOutside)");
            string rescue = Path.Combine(folder, "changed-outside-edited-text.docx");
            File.Delete(rescue);
            document.SaveEditedTextAsCopy(rescue);
            string rescued;
            using (var zip = System.IO.Compression.ZipFile.OpenRead(rescue))
            using (var reader = new StreamReader(zip.GetEntry("word/document.xml")!.Open()))
                rescued = reader.ReadToEnd();
            TestReport.Check(rescued.Contains("typed", StringComparison.Ordinal) && !rescued.Contains(model[unedited], StringComparison.Ordinal),
                             "changed outside: the edits' text is saved to a new file (and none of the file's own text)");
            List<string> edited = model.FindAll(text => text.Contains("typed", StringComparison.Ordinal));
            int missing = edited.Count(text => !rescued.Contains(text, StringComparison.Ordinal));
            TestReport.Check(edited.Count > 0 && missing == 0, $"changed outside: each paragraph typed in is in it whole ({edited.Count}, {missing} not)");
            TestReport.Check(document.EditJournalPath is { } journal && File.Exists(journal), "changed outside: the edit journal is named and kept");
            TestReport.Check(Refused2(() => document.SaveEditedTextAsCopy(path)), "the edited text is never saved over the document itself");
        }
        finally { File.SetLastWriteTimeUtc(path, written); }
        TestReport.Check(document.ParagraphText(0) == model[0], "the file as it was again: its text is read again");
    }

    /// <summary>
    /// Run edits (one block twice) taken into the edited body by the first paragraph edit: a migration failing halfway leaves
    /// the overlays as they were, with no edited body; the next one takes them over (one undo step a block). Undo past the
    /// migration, close unsaved, reopen: the journal replays the same history (its OverlaysTaken record), so undo goes on
    /// back to the file's text, with no whole-body scan.
    /// </summary>
    private static void RunMigration(string path, WordIndexPolicy policy, string journals, List<string> original)
    {
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        int a = 5, b = 9, enter = 20;
        string textA = "ba" + original[a], textB = "c" + original[b];
        int rescansBefore = DocxWindowedDocument.WholeRescansForTest;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyEdit(a, new DocxRunInsertText(0, 0, "a"));
            document.ApplyEdit(a, new DocxRunInsertText(0, 0, "b"));
            document.ApplyEdit(b, new DocxRunInsertText(0, 0, "c"));
            DocxWindowedDocument.FailOverlayMigrationAtForTest = 1;
            bool failed = false, recordsBefore = document.HasBlockRecordsForTest;
            DocxWindowedDocument.MigrationViewDisposedForTest = false;
            try { document.ApplyParagraphEdit(enter, new DocxParagraphSplit(0, 4)); }
            catch (IOException) { failed = true; }
            finally { DocxWindowedDocument.FailOverlayMigrationAtForTest = -1; }
            TestReport.Check(failed && document.HasBlockRecordsForTest == recordsBefore && !document.HoldsDocumentHeadForTest && DocxWindowedDocument.MigrationViewDisposedForTest,
                             "the failed migration puts the index's records back, closes its view and drops the held start tags");
            TestReport.Check(failed && !document.HasLiveBodyForTest && document.ParagraphText(a) == textA && document.ParagraphText(b) == textB
                             && document.BlockCount == original.Count + 2,
                             "a migration failing halfway leaves the overlays as they were, and no edited body");
            // its journal record failing to write: taken back the same way (a big document's changes journaled all or nothing, as a small one's)
            long journalBefore = new FileInfo(document.EditJournalPath!).Length;
            DocxEditJournal.FailWriteAfterBytesForTest = 0;
            failed = false;
            try { document.ApplyParagraphEdit(enter, new DocxParagraphSplit(0, 4)); }
            catch (IOException) { failed = true; }
            finally { DocxEditJournal.FailWriteAfterBytesForTest = -1; }
            TestReport.Check(failed && !document.HasLiveBodyForTest && document.ParagraphText(a) == textA && document.ParagraphText(b) == textB
                             && document.BlockCount == original.Count + 2 && new FileInfo(document.EditJournalPath!).Length == journalBefore,
                             "a migration whose journal record fails to write is taken back; the journal as before");
            document.ApplyParagraphEdit(enter, new DocxParagraphSplit(0, 4));
            TestReport.Check(document.HasLiveBodyForTest && document.BlockCount == original.Count + 3 && document.ParagraphText(a) == textA,
                             "the next paragraph edit takes the overlays over");
            document.Undo();     // the Enter
            document.Undo();     // block b's overlays
            TestReport.Check(document.ParagraphText(b) == original[b] && document.ParagraphText(a) == textA && document.BlockCount == original.Count + 2,
                             "undo goes back past the migration one block at a time");
            document.Redo();     // block b's overlays again
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            DocxEditJournalState state = recovered.AttachJournal(journals);
            TestReport.Check(state == DocxEditJournalState.Recoverable && recovered.ParagraphText(a) == textA && recovered.ParagraphText(b) == textB
                             && recovered.BlockCount == original.Count + 2, "the journal replays the overlays, their migration and the undos");
            recovered.Undo();
            bool bBack = recovered.ParagraphText(b) == original[b] && recovered.ParagraphText(a) == textA;
            recovered.Undo();
            TestReport.Check(bBack && recovered.ParagraphText(a) == original[a] && !recovered.CanUndo,
                             "after the replay, undo takes the migrated steps back as the session would, to the file's text");
            recovered.Redo();
            TestReport.Check(recovered.ParagraphText(a) == textA, "and redo brings them back");
        }
        int rescans = DocxWindowedDocument.WholeRescansForTest - rescansBefore;
        TestReport.Check(rescans == 0, $"the migration, its undo and the replay scanned the whole body {rescans} times (0)");
    }

    /// <summary>
    /// Range edits of a big document: a >128 KB Hebrew line pasted into a paragraph, then bold over three paragraphs (the new
    /// blocks written into buffers a chunk at a time, a 2-byte character at a buffer's end), each undone; a range edit whose
    /// index update fails (the file changed outside, say) and one whose new blocks are not where the index found them are
    /// taken back - the body, the history and the index as before, with no whole-body scan.
    /// </summary>
    private static void CheckRangeEdits(DocxWindowedDocument document, List<string> model)
    {
        int p = model.Count / 3;
        var line = new System.Text.StringBuilder();
        while (line.Length < 80000) line.Append("שלום עולם ");
        string hebrew = line.ToString();
        int rescans = DocxWindowedDocument.WholeRescansForTest;
        var watch = Stopwatch.StartNew();
        document.ApplyParagraphEdit(p, new DocxParagraphReplaceRange(0, p, 0, [hebrew]));
        double pasted = watch.Elapsed.TotalMilliseconds;
        TestReport.Check(document.ParagraphText(p) == hebrew + model[p] && document.BlockCount == model.Count + 2,
                         $"a {System.Text.Encoding.UTF8.GetByteCount(hebrew) / 1024} KB Hebrew line pasted into a paragraph ({pasted:F0} ms)");
        watch.Restart();
        document.ApplyParagraphEdit(p, new DocxParagraphFormatRange(0, p + 2, model[p + 2].Length, new DocxRunFormat(Bold: true)));
        double bolded = watch.Elapsed.TotalMilliseconds;
        TestReport.Check(document.ParagraphText(p) == hebrew + model[p] && document.ParagraphText(p + 2) == model[p + 2] && document.BlockXml(p).Contains("<w:b/>", StringComparison.Ordinal),
                         $"bold over it and the next two paragraphs ({bolded:F0} ms)");
        document.Undo();
        document.Undo();
        TestReport.Check(document.ParagraphText(p) == model[p] && !document.BlockXml(p).Contains("<w:b/>", StringComparison.Ordinal), "both undone");
        bool canRedoBefore = document.CanRedo;
        string xmlBefore = document.BlockXml(p);
        DocxWindowedDocument.FailNextRunIndexUpdateForTest = true;
        bool refused = false;
        try { document.ApplyParagraphEdit(p, new DocxParagraphFormatRange(0, p + 2, model[p + 2].Length, new DocxRunFormat(Italic: true))); }
        catch (DocxEditRefusedException) { refused = true; }
        finally { DocxWindowedDocument.FailNextRunIndexUpdateForTest = false; }
        TestReport.Check(refused && document.BlockXml(p) == xmlBefore && document.BlockCount == model.Count + 2 && document.CanRedo == canRedoBefore && document.LiveTreeMatchesIndex(out _),
                         "a range edit whose index update fails is taken back: body, history and index as before");
        DocxWindowedDocument.MismatchNextRunBlocksForTest = true;
        refused = false;
        try { document.ApplyParagraphEdit(p, new DocxParagraphFormatRange(0, p + 2, model[p + 2].Length, new DocxRunFormat(Italic: true))); }
        catch (DocxEditRefusedException e) { refused = e.Reason == DocxEditRefusal.Inconsistent; }      // ours, not the place's
        finally { DocxWindowedDocument.MismatchNextRunBlocksForTest = false; }
        TestReport.Check(refused && document.BlockXml(p) == xmlBefore && document.CanRedo == canRedoBefore && document.LiveTreeMatchesIndex(out _),
                         "a range edit whose blocks are not where the index found them is taken back (not offered as a redo; the redo before it kept)");
        TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, $"no whole-body scan in these range edits ({DocxWindowedDocument.WholeRescansForTest - rescans})");
        // the take-back undo itself refused (as when the file changed outside): the body, the redo stack and the index come back all the same
        DocxWindowedDocument.MismatchNextRunBlocksForTest = true;
        DocxWindowedDocument.FailNextMismatchUndoForTest = true;
        DocxEditRefusal? reason = null;
        try { document.ApplyParagraphEdit(p, new DocxParagraphFormatRange(0, p + 2, model[p + 2].Length, new DocxRunFormat(Italic: true))); }
        catch (DocxEditRefusedException e) { reason = e.Reason; }
        finally { DocxWindowedDocument.MismatchNextRunBlocksForTest = false; DocxWindowedDocument.FailNextMismatchUndoForTest = false; }
        TestReport.Check(reason == DocxEditRefusal.ChangedOutside && document.BlockXml(p) == xmlBefore && document.CanRedo == canRedoBefore && document.LiveTreeMatchesIndex(out _),
                         $"a mismatched range edit whose take-back undo fails is still taken back, the redo stack kept, refused cleanly ({reason})");
        // the local index update failing after it changed the block records the index shares: the body is taken back and the
        // index built again from it (the old one no longer describes it)
        document.ApplyParagraphEdit(p, new DocxParagraphFormatRange(0, p + 2, model[p + 2].Length, new DocxRunFormat(Underline: true)));   // a local update: the index's records shared from here on
        string xmlMid = document.BlockXml(p);
        int rebuilt = DocxWindowedDocument.IndexRebuiltAfterFailureForTest;
        DocxWindowedDocument.FailAfterIndexSpliceForTest = true;
        refused = false;
        try { document.ApplyParagraphEdit(p, new DocxParagraphFormatRange(0, p + 2, model[p + 2].Length, new DocxRunFormat(Italic: true))); }
        catch (DocxEditRefusedException) { refused = true; }
        finally { DocxWindowedDocument.FailAfterIndexSpliceForTest = false; }
        TestReport.Check(refused && DocxWindowedDocument.IndexRebuiltAfterFailureForTest == rebuilt + 1 && document.BlockXml(p) == xmlMid
                         && document.BlockCount == model.Count + 2 && document.LiveTreeMatchesIndex(out _),
                         $"an index update failing after the shared records changed: the change taken back, the index built again ({DocxWindowedDocument.IndexRebuiltAfterFailureForTest - rebuilt} rebuilds)");
        document.Undo();
        TestReport.Check(document.BlockXml(p) == xmlBefore && document.LiveTreeMatchesIndex(out _), "the edit before it still undoes");
    }

    private static void Write(string path, int paragraphs, List<string> model)
    {
        using var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create);
        void Entry(string name, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        using (var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open(), new System.Text.UTF8Encoding(false)))
        {
            writer.Write($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>");
            for (int i = 0; i < paragraphs; i++)
            {
                string text = $"Line {i} of a long document, with plain words to fill it out to a full line of text in the body.";
                model.Add(text);
                writer.Write($"<w:p><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>");
            }
            writer.Write("<w:p/><w:sectPr/></w:body></w:document>");
        }
    }
}
