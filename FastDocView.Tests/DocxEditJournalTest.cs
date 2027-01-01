using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Step 3 of editing (docs/EDITING-PLAN.md): the edit journal. Edits made and not saved come back after the
/// document is closed without saving (a crash); a torn last record is cut off; a save resets the journal; edits
/// of another version of the file are not replayed until the user discards them. Works on a copy of a Word-saved
/// .docx; prints no document text.
/// </summary>
public static class DocxEditJournalTest
{
    private const string Inserted = "FDV-JOURNAL-v1 ";

    /// <summary>Edits made while other threads force the journal to the disk: none is lost, the journal replays them all, and closing waits for a flush.</summary>
    private static void RunFlushBesideEditsChecks(string source, string folder, WordIndexPolicy policy)
    {
        string path = Path.Combine(folder, "journal-flush-beside-edits.docx"), journals = Path.Combine(folder, "journals-flush-beside-edits");
        File.Copy(source, path, overwrite: true);
        const int Edits = 300;
        int block, flushes = 0;
        string after;
        Task flushing;
        using (DocxWindowedDocument document = Open(path, policy))
        {
            document.AttachJournal(journals);
            block = FirstEditableParagraph(document);
            bool stops = false;
            flushing = Task.Run(() => { while (!Volatile.Read(ref stops)) { document.FlushJournalToDisk(); Interlocked.Increment(ref flushes); } });
            for (int i = 0; i < Edits; i++) document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(i, 0, "z"));
            SpinWait.SpinUntil(() => Volatile.Read(ref flushes) > 0 || flushing.IsCompleted, 30_000);
            after = document.BlockXml(block);
            Volatile.Write(ref stops, true);
        }
        bool failed = false;
        // one begun just before the close may come after it: it says so (FlushToDisk) and the host takes it as a closed document
        try { flushing.Wait(); } catch (AggregateException error) { failed = error.InnerExceptions.Any(one => one is not ObjectDisposedException); }
        TestReport.Check(!failed && flushes > 0, "the journal is flushed beside edits, and up to the close, without an error but that it is closed");
        using (DocxWindowedDocument document = Open(path, policy))
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.BlockXml(block) == after,
                             "every edit made beside the flushes is replayed");
    }

    /// <summary>A disk flush held open: edits go on, and a close, a save or a discard waits for it and loses nothing; what counts as flushed; two at once; a failed one.</summary>
    private static void RunHeldFlushChecks(string source, string folder, WordIndexPolicy policy)
    {
        string path = Path.Combine(folder, "journal-held-flush.docx"), journals = Path.Combine(folder, "journals-held-flush");
        File.Copy(source, path, overwrite: true);
        string journalPath = DocxEditJournal.PathFor(journals, path);
        int block = 0, typed = 0;
        string text = "";
        void Type(DocxWindowedDocument document)
        {
            document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "q" + typed++));
            text = document.BlockXml(block);
        }
        // the flush under way when this returns, until the event is set
        static (Task Flush, ManualResetEventSlim Go) Hold(DocxWindowedDocument document)
        {
            var entered = new ManualResetEventSlim();
            var go = new ManualResetEventSlim();
            document.JournalForTest!.BeforeDiskFlushForTest = () => { entered.Set(); go.Wait(); };
            Task flush = Task.Run(document.FlushJournalToDisk);
            if (!entered.Wait(30_000)) throw new TimeoutException("The flush did not begin.");
            document.JournalForTest!.BeforeDiskFlushForTest = null;
            return (flush, go);
        }
        // the action waits for the held flush, then both end without an error
        static bool WaitsAndEnds((Task Flush, ManualResetEventSlim Go) held, Action action)
        {
            Task acting = Task.Run(action);
            bool waited = !acting.Wait(300) && !held.Flush.IsCompleted;
            held.Go.Set();
            return Task.WaitAll([acting, held.Flush], 30_000) && waited;
        }

        // edits, undo and reads during a flush; only what was written before it counts as flushed
        DocxWindowedDocument open = Open(path, policy);
        open.AttachJournal(journals);
        block = FirstEditableParagraph(open);
        Type(open);
        DocxEditJournal journal = open.JournalForTest!;
        TestReport.Check(journal.HasRecordsToFlush, "an edit is to be flushed");
        var held = Hold(open);
        Task editing = Task.Run(() => { Type(open); open.Undo(); open.Redo(); Type(open); });
        TestReport.Check(editing.Wait(10_000) && !held.Flush.IsCompleted, "edits, undo, redo and reads do not wait for a flush under way");
        held.Go.Set();
        held.Flush.Wait();
        TestReport.Check(journal.HasRecordsToFlush, "records appended during a flush still are to be flushed");
        int asked = 0;
        journal.BeforeDiskFlushForTest = () => asked++;
        open.FlushJournalToDisk();
        TestReport.Check(asked == 1 && !journal.HasRecordsToFlush, "the next flush takes them");
        open.FlushJournalToDisk();
        TestReport.Check(asked == 1, "nothing written since: the disk is not asked again");

        // two at once: the second waits, and asks the disk only for what the first did not take
        Type(open);
        held = Hold(open);
        journal.BeforeDiskFlushForTest = () => asked++;
        Task second = Task.Run(open.FlushJournalToDisk);
        bool secondWaited = !second.Wait(300);
        held.Go.Set();
        Task.WaitAll(held.Flush, second);
        TestReport.Check(secondWaited && asked == 1 && !journal.HasRecordsToFlush, "a second flush waits for the first, which took its records");
        Type(open);
        held = Hold(open);
        journal.BeforeDiskFlushForTest = () => asked++;
        Type(open);
        second = Task.Run(open.FlushJournalToDisk);
        held.Go.Set();
        Task.WaitAll(held.Flush, second);
        TestReport.Check(asked == 2 && !journal.HasRecordsToFlush, "a second flush takes the records written after the first began");

        // a flush the disk refuses: told, nothing counted as flushed, the edits go on, the next one tries again; also with a second one waiting
        Type(open);
        journal.BeforeDiskFlushForTest = () => throw new IOException("Test: the disk is full.");
        bool told = false;
        try { open.FlushJournalToDisk(); } catch (IOException) { told = true; }
        TestReport.Check(told && journal.HasRecordsToFlush, "a failed flush is told, and its records are still to be flushed");
        int failures = 0;
        Task[] both = [.. Enumerable.Range(0, 2).Select(_ => Task.Run(() => { try { open.FlushJournalToDisk(); } catch (IOException) { Interlocked.Increment(ref failures); } }))];
        Task.WaitAll(both);
        TestReport.Check(failures == 2, "two failing flushes are both told");
        journal.BeforeDiskFlushForTest = null;
        Type(open);
        open.FlushJournalToDisk();
        TestReport.Check(!journal.HasRecordsToFlush, "the next flush after a failed one succeeds");

        // a failed append cut back (truncated) during a flush: the file is whole, and the cut is still to be flushed
        Type(open);
        held = Hold(open);
        bool refused = false;
        DocxEditJournal.FailWriteAfterBytesForTest = 10;
        try { open.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "lost")); } catch (IOException) { refused = true; }
        finally { DocxEditJournal.FailWriteAfterBytesForTest = -1; }
        held.Go.Set();
        held.Flush.Wait();
        TestReport.Check(refused && journal.HasRecordsToFlush && open.BlockXml(block) == text, "an append that failed during a flush is cut back, and the cut is to be flushed");
        Type(open);

        // close during a flush, then opened again at once
        held = Hold(open);
        TestReport.Check(WaitsAndEnds(held, open.Dispose), "a close waits for the flush under way");
        TestReport.Check(IsWholeJournal(journalPath, out int records) && records > 0, $"the journal's records are whole and in order ({records})");
        open = Open(path, policy);
        TestReport.Check(open.AttachJournal(journals) == DocxEditJournalState.Recoverable && open.BlockXml(block) == text, "opened again: every edit is replayed");
        TestReport.Check(open.JournalForTest!.HasRecordsToFlush, "the records found on open are to be flushed (the last session may not have)");
        bool closedTold = false;
        journal = open.JournalForTest!;
        Type(open);
        open.Dispose();
        try { journal.FlushToDisk(); } catch (ObjectDisposedException) { closedTold = true; }
        TestReport.Check(closedTold, "a flush that comes after the close is told so, not reported done");

        // discard during a flush: the file is deleted after it, the next edits get a new one
        open = Open(path, policy);
        open.AttachJournal(journals);
        held = Hold(open);
        TestReport.Check(WaitsAndEnds(held, () => open.DiscardJournal()) && !File.Exists(journalPath), "a discard waits for the flush under way, then deletes the journal");
        open.FlushJournalToDisk();
        open.Dispose();

        // save during a flush: the file has the edits, the journal is gone
        open = Open(path, policy);
        open.AttachJournal(journals);
        Type(open);
        held = Hold(open);
        DocxWindowedDocument saving = open;
        TestReport.Check(WaitsAndEnds(held, () => saving.SaveEdits()) && !File.Exists(journalPath), "a save waits for the flush under way, then clears the journal");
        open.Dispose();
        using (DocxWindowedDocument saved = Open(path, policy))
            TestReport.Check(saved.AttachJournal(journals) == DocxEditJournalState.Empty && saved.BlockXml(block) == text, "the saved file holds every edit, nothing to recover");

        // the original's copy after a flush, with an edit made during the flush: kept, and it does not claim that edit flushed
        open = Open(path, policy);
        open.AttachJournal(journals);
        Type(open);
        held = Hold(open);
        Type(open);
        held.Go.Set();
        held.Flush.Wait();
        TestReport.Check(File.Exists(journalPath) && !DocxEditJournal.FindOriginals(journalPath).Any(), "the journal is on the disk before the original is copied");
        open.KeepOriginal();
        TestReport.Check(DocxEditJournal.FindOriginals(journalPath).Count == 1 && open.JournalForTest!.HasRecordsToFlush, "the original is kept; the edit made during the flush waits for the next one");
        open.Dispose();
    }

    /// <summary>Reads the journal's bytes as the format has them: header, then each record's length, its number in order, the header's salt and its CRC, to the last byte.</summary>
    private static bool IsWholeJournal(string journalPath, out int records)
    {
        records = 0;
        byte[] bytes = File.ReadAllBytes(journalPath);
        uint salt = BitConverter.ToUInt32(bytes, 10);
        int at = 34 + BitConverter.ToInt32(bytes, 30) + 4;      // magic 8, version 2, salt 4, length 8, ticks 8, path length 4, path, CRC 4
        while (at < bytes.Length)
        {
            if (at + 12 > bytes.Length) return false;
            int length = BitConverter.ToInt32(bytes, at);
            if (length < 0 || at + 16 + length > bytes.Length || BitConverter.ToUInt32(bytes, at + 4) != records || BitConverter.ToUInt32(bytes, at + 8) != salt) return false;
            DocxPackageCrc32 crc = DocxPackageCrc32.Start();
            crc.Append(bytes, at + 4, 8 + length);
            if (BitConverter.ToUInt32(bytes, at + 12 + length) != crc.Value) return false;
            at += 16 + length;
            records++;
        }
        return at == bytes.Length;
    }

    /// <summary>
    /// A replay whose tree-bounds check fails throws (never a journal quietly cut); a record that really does not apply ends
    /// the replay and is counted (ReplayRecordsNotAppliedForTest).
    /// </summary>
    private static void RunReplayFailureChecks(string source, string folder, WordIndexPolicy policy)
    {
        string path = Path.Combine(folder, "journal-replay-failure-v1.docx");
        string journals = Path.Combine(folder, "journals-replay-failure");
        File.Copy(source, path, overwrite: true);
        using (DocxWindowedDocument document = Open(path, policy))
        {
            document.AttachJournal(journals);
            int paragraph = FirstEditableParagraph(document);
            document.ApplyParagraphEdit(paragraph, new DocxParagraphReplaceText(0, 0, "a"));
            document.ApplyParagraphEdit(paragraph, new DocxParagraphReplaceText(1, 0, "b"));
            document.FlushJournalToDisk();
        }
        string journalPath = DocxEditJournal.PathFor(journals, path);
        long journalLength = new FileInfo(journalPath).Length;
        bool thrown = false;
        using (DocxWindowedDocument document = Open(path, policy))
        {
            document.FailNextReplayTreeBoundsForTest = true;
            try { document.AttachJournal(journals); }
            catch (DocxTreeBoundsException) { thrown = true; }
            finally { document.FailNextReplayTreeBoundsForTest = false; }
        }
        TestReport.Check(thrown && new FileInfo(journalPath).Length == journalLength,
                         "a replay whose tree-bounds check fails throws, and the journal is not cut");
        Interlocked.Exchange(ref DocxWindowedDocument.ReplayRecordsNotAppliedForTest, 0);
        using (DocxWindowedDocument document = Open(path, policy))
        {
            document.FailNextReplayRecordForTest = true;
            try { document.AttachJournal(journals); }
            finally { document.FailNextReplayRecordForTest = false; }
        }
        int stopped = Interlocked.Exchange(ref DocxWindowedDocument.ReplayRecordsNotAppliedForTest, 0);
        TestReport.Check(stopped == 1, $"a record that does not apply ends the replay and is counted ({stopped})");
    }

    /// <summary>The program ended after it made an edit and before the host had its answer: opened again up to the place the host was told, the edit is not there, and made again it is there once.</summary>
    private static void RunAnsweredToChecks(string source, string folder, WordIndexPolicy policy)
    {
        string path = Path.Combine(folder, "answered.docx"), journals = Path.Combine(folder, "journals-answered");
        File.Copy(source, path);
        int block, count;
        string was, answered, place;
        string TextNow(DocxWindowedDocument document) => string.Join("|", Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
        // each: an edit of which no answer came; the first ones on a document with nothing unsaved
        (string Name, Action<DocxWindowedDocument, int> Edit)[] edits =
        [
            ("a letter", (document, at) => document.ApplyParagraphEdit(at, new DocxParagraphReplaceText(1, 0, "Q", true))),
            ("a letter over two", (document, at) => document.ApplyParagraphEdit(at, new DocxParagraphReplaceText(0, 2, "Q"))),
            ("a join", (document, at) => document.ApplyParagraphEdit(at, new DocxParagraphJoinNext())),
            ("a format", (document, at) => document.ApplyParagraphEdit(at, new DocxParagraphFormatRange(0, at, 2, new DocxRunFormat(Bold: true)))),
            ("an undo", (document, _) => document.Undo()),
        ];
        foreach (bool isUnsaved in new[] { false, true }) foreach ((string name, Action<DocxWindowedDocument, int> edit) in edits)
        {
            if (!isUnsaved && name == "an undo") continue;
            string what = $"{name}, {(isUnsaved ? "edits before it" : "nothing unsaved before it")}";
            using (DocxWindowedDocument document = Open(path, policy))
            {
                document.AttachJournal(journals);
                block = FirstEditableParagraph(document);
                if (isUnsaved)
                {
                    document.ApplyParagraphEdit(block, new DocxParagraphSplit(0, 0));
                    document.ApplyParagraphEdit(block + 1, new DocxParagraphReplaceText(0, 0, "alfa beta"));
                    document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "one"));
                }
                (answered, place, count) = (TextNow(document), document.JournalPlace, document.BlockCount);
                TestReport.Check(place == "" == !isUnsaved, $"{what}: the journal's place ({place})");
                edit(document, block);
                was = TextNow(document);
                TestReport.Check(document.JournalPlace != place && was != answered, $"{what}: made, and the place moved on");
            }
            using (DocxWindowedDocument document = Open(path, policy))
            {
                document.AttachJournal(journals, place);
                TestReport.Check(document.JournalPlace == place && TextNow(document) == answered && document.BlockCount == count, $"{what}: opened again as it was when the host was last answered");
                edit(document, block);
                TestReport.Check(TextNow(document) == was, $"{what}: made again, it is there once");
            }
            using (DocxWindowedDocument document = Open(path, policy))
            {
                document.AttachJournal(journals, "00000000-1");
                TestReport.Check(TextNow(document) == was, $"{what}: a place of another journal drops nothing");
                document.DiscardJournal();
            }
        }
    }

    public static void Run()
    {
        TestReport.Step("Docx edit journal: recover unsaved edits, cut a torn tail, reset on save, changed-outside guard");
        string root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
        string source = Path.Combine(root, "test-data", "word-fields", "fields-v1.docx");
        if (!File.Exists(source)) { TestReport.Check(false, "fields-v1.docx present"); return; }
        string folder = Path.Combine(root, "TestOutput", "journal");
        string journals = Path.Combine(folder, "journals");
        if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "journal-v1.docx");
        File.Copy(source, path);
        string journalPath = DocxEditJournal.PathFor(journals, path);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };

        int block;
        string afterEdits;
        RunReplayFailureChecks(source, folder, policy);
        RunFlushBesideEditsChecks(source, folder, policy);
        RunHeldFlushChecks(source, folder, policy);
        RunAnsweredToChecks(source, folder, policy);

        using (DocxWindowedDocument document = Open(path, policy))
        {
            block = FirstEditableParagraph(document);
            TestReport.Check(block >= 0, "an editable paragraph found");
            if (block < 0) return;
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Empty, "no journal at first");
            TestReport.Check(!File.Exists(journalPath), "no journal file before the first edit");
            document.ApplyEdit(block, new DocxRunInsertText(0, 0, Inserted));
            document.ApplyEdit(block, new DocxRunDeleteText(0, 0, 4));
            document.Undo();                                                   // back to "inserted"
            document.ApplyEdit(block, new DocxRunInsertText(0, Inserted.Length, "x"));
            document.Undo();
            document.Redo();
            afterEdits = document.RunTexts(block)[0];
            document.FlushJournalToDisk();
            TestReport.Check(File.Exists(journalPath), "journal file written");
        }                                                                      // closed without saving: a crash, as far as the file knows

        using (DocxWindowedDocument document = Open(path, policy))
        {
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable, "journal found: recoverable");
            TestReport.Check(document.RunTexts(block)[0] == afterEdits, "edits, undos and redos replayed to the same text");
            TestReport.Check(document.EditsParagraphs ? document.EditedBlocks.Count == 0 : document.EditedBlocks.SequenceEqual([block]),
                             "the edited block is reported (a small document: none, it is drawn again whole)");
            TestReport.Check(document.Undo() == block && document.Redo() == block, "undo history survives the recovery");
            using DocxWindowedDocument second = Open(path, policy);
            bool refused = false;
            try { second.AttachJournal(journals); } catch (InvalidOperationException) { refused = true; }
            TestReport.Check(refused, "a second open copy cannot attach the same journal");
        }

        // A torn last record (power cut mid-write): the good records come back, the tail is cut off.
        long goodLength = new FileInfo(journalPath).Length;
        using (var file = new FileStream(journalPath, FileMode.Append)) file.Write([0x20, 0, 0, 0, 7, 7], 0, 6);
        using (DocxWindowedDocument document = Open(path, policy))
        {
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.RunTexts(block)[0] == afterEdits,
                             "torn tail ignored, good records replayed");
            TestReport.Check(new FileInfo(journalPath).Length == goodLength, "torn tail cut off");
        }

        // Save: the file holds the edits, the journal starts over.
        using (DocxWindowedDocument document = Open(path, policy))
        {
            document.AttachJournal(journals);
            document.SaveEdits();
        }
        TestReport.Check(!File.Exists(journalPath), "no journal after a save");
        using (DocxWindowedDocument document = Open(path, policy))
        {
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Empty && document.RunTexts(block)[0] == afterEdits,
                             "reopened saved file: edits in the file, nothing to recover");

            // Unsaved edits, then the file changes outside (another program saved it).
            document.ApplyEdit(block, new DocxRunInsertText(0, 0, "y"));
        }
        File.SetLastWriteTimeUtc(path, File.GetLastWriteTimeUtc(path).AddMinutes(1));
        using (DocxWindowedDocument document = Open(path, policy))
        {
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.ChangedOutside, "file changed outside: not replayed");
            TestReport.Check(document.RunTexts(block)[0] == afterEdits && !document.HasEdits, "the file's own text shown");
            bool refused = false;
            try { document.ApplyEdit(block, new DocxRunInsertText(0, 0, "z")); } catch (DocxEditRefusedException) { refused = true; }
            TestReport.Check(refused, "editing waits for the user's choice");
            document.DiscardJournal();
            document.ApplyEdit(block, new DocxRunInsertText(0, 0, "z"));
            TestReport.Check(document.RunTexts(block)[0] == "z" + afterEdits, "after discard, editing goes on");
            document.Undo();
        }
        OtherVersionsJournal(source, folder);
        CloseOtherEditingCopies(path, folder, journals, block);
        RescueFromKeptOriginal(source, folder, policy, "small");
        RescueFromKeptOriginal(source, folder, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(folder, "rescue-index") }, "big");
        TextOnlyCopy(folder, journals);
        NeverStartedCopyInGoneFolder(folder);
        SelectionText(folder);
        BigDocumentRefusal(path, folder, journals, block);
        TestReport.Check(DocxEditJournal.PathFor(journals, path) != DocxEditJournal.PathFor(journals, path + "x")
                         && DocxEditJournal.PathFor(journals, path) == DocxEditJournal.PathFor(journals, path.ToUpperInvariant()),
                         "one journal per document path (case-insensitive)");
    }

    /// <summary>
    /// A journal of another format version for this document: put beside, told, never replayed, however its records are laid out; taken up again by its
    /// version while the document is the same; one kept a version; gone with a discard. One that is only a header goes.
    /// </summary>
    internal static void OtherVersionsJournal(string source, string folder)
    {
        int written = OtherVersionsJournal(source, folder, 1);
        for (int version = 2; version < written; version++) OtherVersionsJournal(source, folder, version);      // up to the one before
    }

    private static int OtherVersionsJournal(string source, string folder, int version)
    {
        string path = Path.Combine(folder, $"other-version-{version}.docx"), journals = Path.Combine(folder, $"other-version-{version}-journals");
        File.Copy(source, path, true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        string text;
        int block = 0;
        using (DocxWindowedDocument document = Open(path, policy))
        {
            document.AttachJournal(journals);
            while (true)
                try { text = document.RunTexts(block)[0]; document.ApplyEdit(block, new DocxRunInsertText(0, 0, "old")); break; }
                catch (Exception e) when (e is DocxEditRefusedException or ArgumentOutOfRangeException && block < 50) { block++; }
        }
        string journalPath = DocxEditJournal.PathFor(journals, path);
        byte[] bytes = File.ReadAllBytes(journalPath);
        byte[] originalBytes = (byte[])bytes.Clone();
        int written = BitConverter.ToUInt16(bytes, 8);
        TestReport.Check(written > 5 && written > version, $"a journal is written with a format version after {version}, and after 5");
        // the same journal as that version wrote it: the header's version, its CRC made again
        BitConverter.GetBytes((ushort)version).CopyTo(bytes, 8);
        int headerEnd = 34 + BitConverter.ToInt32(bytes, 30);
        DocxPackageCrc32 crc = DocxPackageCrc32.Start();
        crc.Append(bytes, 0, headerEnd);
        BitConverter.GetBytes(crc.Value).CopyTo(bytes, headerEnd);
        File.WriteAllBytes(journalPath, bytes);
        DateTime made = File.GetLastWriteTimeUtc(path);
        string originalPath = DocxEditJournal.OriginalPathFor(journalPath, made.Ticks), keptPath = journalPath.Replace(".journal", $"-v{version}.journal");
        File.Copy(path, originalPath);
        TestReport.Check(!DocxWindowedDocument.RescueEdits(journals, path, _ => { }, policy) && File.Exists(journalPath), "nothing is rescued from it");
        // the file changed since too, its original kept: the edits are not made again on that either
        File.SetLastWriteTimeUtc(path, made.AddMinutes(1));
        bool rescued = false;
        var indexed = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(folder, "other-version-index") };
        TestReport.Check(!DocxWindowedDocument.RescueEdits(journals, path, _ => rescued = true, indexed) && !rescued && File.Exists(journalPath), "nor from the kept original");
        TestReport.Check(!Directory.Exists(indexed.CacheDirectory) || Directory.GetFiles(indexed.CacheDirectory).Length == 0, "which is not read for that: no index of it is left");
        File.SetLastWriteTimeUtc(path, made);
        string[] Beside() => Directory.GetFiles(journals, "*-v*").OrderBy(file => file, StringComparer.Ordinal).ToArray();
        string Told() => string.Join(", ", Beside().Select(Path.GetFileName));
        void Type(string typed)
        {
            using DocxWindowedDocument document = Open(path, policy);
            document.AttachJournal(journals);
            document.ApplyEdit(block, new DocxRunInsertText(0, 0, typed));
        }
        // an original with the same time is there already (the program ended between the two moves)
        File.Copy(path, DocxEditJournal.OriginalPathFor(keptPath, made.Ticks));
        using (DocxWindowedDocument document = Open(path, policy))
        {
            string state;
            int held = 3;      // a virus scanner has the files for a moment
            DocxEditJournal.BeforeKeepForTest = () => { if (held-- > 0) throw new IOException("Test: held.", unchecked((int)0x80070020)); };
            try { state = document.AttachJournal(journals).ToString(); }
            catch (IOException exception) { state = exception.GetType().Name; }
            finally { DocxEditJournal.BeforeKeepForTest = null; }
            TestReport.Check(state == "OtherVersionKept" && document.RunTexts(block)[0] == text && !document.HasEdits, $"a version {version} journal: told as edits that cannot be made again, not replayed ({state})");
            if (state != "OtherVersionKept") return written;
        }
        TestReport.Check(Beside().Length == 2 && File.ReadAllBytes(keptPath).SequenceEqual(bytes), "it is kept beside, byte for byte, with its original: " + Told());
        Type("new");
        // that version ran again over a changed document and ended: its journal takes the place of the one no longer of this document
        File.SetLastWriteTimeUtc(path, made.AddMinutes(1));
        byte[] later = (byte[])bytes.Clone();
        BitConverter.GetBytes(File.GetLastWriteTimeUtc(path).Ticks).CopyTo(later, StampAt(bytes, made.Ticks));
        crc = DocxPackageCrc32.Start();
        crc.Append(later, 0, headerEnd);
        BitConverter.GetBytes(crc.Value).CopyTo(later, headerEnd);
        File.WriteAllBytes(journalPath, later);
        using (DocxWindowedDocument document = Open(path, policy)) document.AttachJournal(journals);
        TestReport.Check(Beside().Length == 1 && File.ReadAllBytes(Beside()[0]).SequenceEqual(later), "the next one of that version replaces one whose document changed: " + Told());
        // the version that wrote it runs again: here, this one, its number in the name and the header; another version's journal lies in its place
        File.SetLastWriteTimeUtc(path, made);
        string own = journalPath.Replace(".journal", $"-v{written}.journal");
        File.WriteAllBytes(own, originalBytes);
        File.WriteAllBytes(journalPath, bytes);
        using (DocxWindowedDocument document = Open(path, policy))
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.RunTexts(block)[0] == "old" + text && document.KeptOtherVersionsEdits,
                             "the version that wrote it takes it up again, the other's kept and told");
        File.Move(journalPath, own);
        File.SetLastWriteTimeUtc(path, made.AddMinutes(1));
        using (DocxWindowedDocument document = Open(path, policy))
        {
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Empty && !document.HasEdits, "but only for the document it was made on");
            int there = Beside().Length;
            document.DiscardJournal();
            TestReport.Check(there > 0 && Beside().Length == there, "a discard leaves the other versions' where they are: " + Told());
            document.DiscardJournal(withOtherVersions: true);
        }
        TestReport.Check(Beside().Length == 0, "the document deleted: they go too: " + Told());
        File.SetLastWriteTimeUtc(path, made);
        // records framed otherwise than this version's
        File.WriteAllBytes(journalPath, [.. bytes.Take(headerEnd + 4), 1, 2, 3]);
        using (DocxWindowedDocument document = Open(path, policy))
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.OtherVersionKept && File.Exists(keptPath), "another version's records laid out otherwise are told too");
        Array.Resize(ref bytes, headerEnd + 4);
        File.WriteAllBytes(journalPath, bytes);
        using (DocxWindowedDocument document = Open(path, policy))
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Empty && !File.Exists(journalPath), $"a version {version} journal without edits is nothing to tell");
        return written;
    }

    /// <summary>The journal as another version of the application wrote it: the header's version, its CRC made again.</summary>
    internal static void MakeOfVersion(string journalPath, ushort version)
    {
        byte[] bytes = File.ReadAllBytes(journalPath);
        BitConverter.GetBytes(version).CopyTo(bytes, 8);
        int headerEnd = 34 + BitConverter.ToInt32(bytes, 30);
        DocxPackageCrc32 crc = DocxPackageCrc32.Start();
        crc.Append(bytes, 0, headerEnd);
        BitConverter.GetBytes(crc.Value).CopyTo(bytes, headerEnd);
        File.WriteAllBytes(journalPath, bytes);
    }

    /// <summary>Where the header has the document's last-write time.</summary>
    private static int StampAt(byte[] journal, long ticks) => journal.AsSpan().IndexOf(BitConverter.GetBytes(ticks));

    /// <summary>
    /// Unsaved edits, then (after a crash) the file changed outside: the edited version comes back from the original kept
    /// beside the journal, as a file of its own; a save or a discard deletes that original.
    /// </summary>
    private static void RescueFromKeptOriginal(string source, string folder, WordIndexPolicy policy, string kind)
    {
        string path = Path.Combine(folder, $"rescue-{kind}-v1.docx"), copy = Path.Combine(folder, $"rescue-{kind}-copy.docx");
        string journals = Path.Combine(folder, "journals-rescue-" + kind);
        string journalPath = DocxEditJournal.PathFor(journals, path);
        int Kept() => Directory.Exists(journals) ? Directory.GetFiles(journals, "*.original.docx*").Length : 0;
        bool Rescue(Action<DocxWindowedDocument> write) => DocxWindowedDocument.RescueEdits(journals, path, write, policy);
        File.Copy(source, path);
        int block;
        string edited;
        using (DocxWindowedDocument document = Open(path, policy))
        {
            block = FirstEditableParagraph(document);
            document.AttachJournal(journals);
            document.KeepOriginal();
            TestReport.Check(Kept() == 0, $"{kind}: no original kept before the first edit");
            document.ApplyEdit(block, new DocxRunInsertText(0, 0, Inserted));
            document.KeepOriginal();
            document.KeepOriginal();
            TestReport.Check(Kept() == 1, $"{kind}: the original kept once there is an unsaved edit");
            document.DiscardJournal();
            TestReport.Check(Kept() == 0, $"{kind}: a discard deletes the original");
        }
        using (DocxWindowedDocument document = Open(path, policy))
        {
            // a partial copy a crash left is deleted with the originals
            document.AttachJournal(journals);
            document.ApplyEdit(block, new DocxRunInsertText(0, 0, Inserted));
            document.KeepOriginal();
            string partial = Directory.GetFiles(journals, "*.original.docx")[0] + ".part";
            File.WriteAllBytes(partial, [1, 2, 3]);
            document.DiscardJournal();
            TestReport.Check(!File.Exists(partial) && Kept() == 0, $"{kind}: a discard deletes a partial copy a crash left");
        }
        using (DocxWindowedDocument document = Open(path, policy))
        {
            document.AttachJournal(journals);
            document.ApplyEdit(block, new DocxRunInsertText(0, 0, Inserted));
            document.KeepOriginal();
            using (new FileStream(Directory.GetFiles(journals, "*.original.docx")[0], FileMode.Open, FileAccess.Read, FileShare.Read))
                document.SaveEdits();
            // Windows does not delete a file held so (it is left for the next delete); Linux does, held or not
            bool isLeft = OperatingSystem.IsWindows();
            TestReport.Check(Kept() == (isLeft ? 1 : 0) && !File.Exists(journalPath),
                $"{kind}: a save succeeds while another program holds the original ({(isLeft ? "left there" : "deleted all the same: not Windows, so the case itself is not checked here")})");
        }
        using (DocxWindowedDocument document = Open(path, policy))
        {
            document.AttachJournal(journals);
            document.ApplyEdit(block, new DocxRunInsertText(0, 0, "r"));
            document.KeepOriginal();
            TestReport.Check(Kept() == 1, $"{kind}: the original left from before the save is gone, the new one kept");
            edited = document.RunTexts(block)[0];
        }                                                                      // a crash
        TestReport.Check(!Rescue(_ => throw new InvalidOperationException("Not to be called.")) && Kept() == 1, $"{kind}: file unchanged: nothing to rescue, all kept");
        File.Copy(source, path, overwrite: true);                              // another program saved another version
        File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddMinutes(1));
        byte[] outside = File.ReadAllBytes(path);
        bool failed = false;
        try { Rescue(_ => throw new IOException("Test: the copy cannot be written.")); } catch (IOException) { failed = true; }
        TestReport.Check(failed && Kept() == 1 && File.Exists(journalPath), $"{kind}: a copy that cannot be written loses nothing");
        TestReport.Check(Rescue(document => document.SaveEditsAsCopy(copy)), $"{kind}: the edits are rescued at the next try");
        using (DocxWindowedDocument saved = Open(copy, policy))
            TestReport.Check(saved.RunTexts(block)[0] == edited, $"{kind}: the copy holds the edited version");
        TestReport.Check(File.ReadAllBytes(path).SequenceEqual(outside), $"{kind}: the changed file is untouched");
        TestReport.Check(Kept() == 0 && !File.Exists(journalPath), $"{kind}: the journal and the original are gone");
        using (DocxWindowedDocument document = Open(path, policy))
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Empty, $"{kind}: the changed file is edited with nothing to recover");
    }

    /// <summary>
    /// A new editing copy takes the file over: an abandoned editing copy (journal attached, unsaved edit) is closed and
    /// its journal survives for the new copy to replay; read-only copies of the file (other views) stay open.
    /// </summary>
    private static void CloseOtherEditingCopies(string path, string folder, string journals, int block)
    {
        using var documents = new WordWindowedDocumentSet(Path.Combine(folder, "cache"));
        string abandoned = documents.Open(path, WordIndexMode.InMemory);
        string readOnly = documents.Open(path, WordIndexMode.InMemory);
        string fresh = documents.Open(path, WordIndexMode.InMemory);
        string expected = documents.Use(abandoned, document =>
        {
            var docx = (DocxWindowedDocument)document;
            docx.ScanAhead(int.MaxValue);
            docx.AttachJournal(journals);
            docx.ApplyEdit(block, new DocxRunInsertText(0, 0, "w"));
            return docx.RunTexts(block)[0];
        });
        TestReport.Check(documents.CloseOtherEditingCopiesOf(fresh) == 1, "one other copy closed: the editing one");
        TestReport.Check(documents.Use(readOnly, document => document.BlockCount) > 0, "the read-only copy stays open");
        TestReport.Check(documents.Use(fresh, document => document.BlockCount) > 0, "the calling copy stays open");
        bool gone = false;
        try { documents.Use(abandoned, document => 0); } catch (WordDocumentClosedException) { gone = true; }
        TestReport.Check(gone, "the abandoned editing copy is closed");
        documents.Use(fresh, document =>
        {
            var docx = (DocxWindowedDocument)document;
            docx.ScanAhead(int.MaxValue);
            TestReport.Check(docx.AttachJournal(journals) == DocxEditJournalState.Recoverable && docx.RunTexts(block)[0] == expected,
                             "its unsaved edit comes back in the new copy from the journal");
            TestReport.Check(docx.AttachJournal(journals) == DocxEditJournalState.Empty && docx.RunTexts(block)[0] == expected && docx.HasEdits,
                             "start again on a copy already editing: nothing replayed, the edits held stay");
            SaveAsCopy(docx, path, folder, block, expected);
            docx.Undo();
            docx.DiscardJournal();
            return 0;
        });
        TestReport.Check(documents.CloseOtherEditingCopiesOf(readOnly) == 1 && documents.Count == 1,
                         "from a read-only copy: the other editing copy closes, the caller stays");
    }

    /// <summary>The rescue copy: the held version to a new file, the original untouched, also after the file changed outside.</summary>
    private static void SaveAsCopy(DocxWindowedDocument docx, string path, string folder, int block, string expected)
    {
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        byte[] original = File.ReadAllBytes(path);
        string copy = Path.Combine(folder, "copy-unchanged.docx");
        TestReport.Check(!docx.SaveEditsAsCopy(copy) && File.Exists(copy) && File.ReadAllBytes(path).SequenceEqual(original),
                         "copy written with formatting; the original untouched");
        using (DocxWindowedDocument saved = Open(copy, policy))
            TestReport.Check(saved.RunTexts(block)[0] == expected, "the copy holds the edited text");
        bool refusedOverExisting = false;
        try { docx.SaveEditsAsCopy(copy); } catch (IOException) { refusedOverExisting = true; }
        TestReport.Check(refusedOverExisting, "an existing file is never written over");
        TestReport.Check(Directory.GetFiles(folder, "~fdv*.tmp").Length == 0, "no temp file left after the refused move");

        File.SetLastWriteTimeUtc(path, File.GetLastWriteTimeUtc(path).AddMinutes(1));      // changed outside (same parts)
        string changedCopy = Path.Combine(folder, "copy-changed.docx");
        TestReport.Check(!docx.SaveEditsAsCopy(changedCopy) && docx.HasEdits, "file changed outside: the copy still made, the edits still held");
        using (DocxWindowedDocument saved = Open(changedCopy, policy))
            TestReport.Check(saved.RunTexts(block)[0] == expected, "that copy holds the edited text");
    }

    private const string WordMain = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>
    /// The text-only rescue copy, taken for real: an edited small document whose file then changed outside so a
    /// relationship its body uses is gone (no overwrite possible). Checks what the plain copy keeps.
    /// </summary>
    private static void TextOnlyCopy(string folder, string journals)
    {
        string path = Path.Combine(folder, "rescue.docx");
        string body =
            "<w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"720\"/></w:tabs></w:pPr>"
            + "<w:r><w:t>A&amp;B&lt;C</w:t><w:tab/><w:t>D</w:t><w:br/><w:t>E</w:t></w:r></w:p>"
            + "<w:p><w:pPr><w:pPrChange w:id=\"1\" w:author=\"a\"><w:pPr><w:bidi w:val=\"0\"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>F</w:t><w:br w:type=\"page\"/><w:t>G</w:t></w:r></w:p>"
            + "<w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"w14\"><w:t>H</w:t></mc:Choice><mc:Fallback><w:t>H</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>"
            + "<w:p><w:pPr><w:bidi w:val=\"0\"/></w:pPr><w:hyperlink r:id=\"rId9\"><w:r><w:t>I</w:t></w:r></w:hyperlink></w:p>"
            + "<w:p><w:pPr><w:sectPr><w:bidi w:val=\"0\"/></w:sectPr></w:pPr><w:r><w:t xml:space=\"preserve\">J\tK\nL</w:t></w:r></w:p>"
            + "<w:sectPr/>";
        WritePackage(path, body, withHyperlink: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using (DocxWindowedDocument document = Open(path, policy))
        {
            document.AttachJournal(journals);
            document.ApplyEdit(0, new DocxRunInsertText(0, 0, "x"));
            WritePackage(path, body, withHyperlink: false, rightToLeftDefault: false);   // changed outside: rId9 gone, default now left-to-right
            File.SetLastWriteTimeUtc(path, File.GetLastWriteTimeUtc(path).AddMinutes(1));
            string copy = Path.Combine(folder, "rescue (my version).docx");
            TestReport.Check(document.SaveEditsAsCopy(copy) && document.HasEdits, "changed + reference gone: a text-only copy, edits still held");
            byte[] copied;
            using (var zip = new System.IO.Compression.ZipArchive(File.OpenRead(copy), System.IO.Compression.ZipArchiveMode.Read))
            using (Stream part = zip.GetEntry("word/document.xml")!.Open())
            using (var buffer = new MemoryStream()) { part.CopyTo(buffer); copied = buffer.ToArray(); }
            List<DocxPlainTextPackage.Paragraph> paragraphs = DocxPlainTextPackage.Paragraphs(copied);
            string[] texts = paragraphs.Select(p => p.Text).ToArray();
            TestReport.Check(texts.Length == 5, "one paragraph each");
            if (texts.Length == 5)
            {
                TestReport.Check(texts[0] == "xA&B<C\tD\nE", "edit, & and <, tab and line break kept; tab stops not turned into tabs");
                TestReport.Check(texts[1] == "F" + DocxPlainTextPackage.PageBreak + "G", "a page break stays a page break");
                TestReport.Check(texts[2] == "H", "AlternateContent text once");
                TestReport.Check(texts[3] == "I", "hyperlink text kept");
                TestReport.Check(texts[4] == "J K L", "a raw tab / newline inside w:t is white space, as in Word");
                TestReport.Check(paragraphs[1].RightToLeft == true, "tracked old paragraph properties (w:pPrChange) do not count");
                TestReport.Check(paragraphs[0].RightToLeft == true && paragraphs[4].RightToLeft == true && paragraphs[3].RightToLeft == false,
                                 "right-to-left from the defaults when editing began (not the changed file's); an explicit left-to-right kept; a section's bidi ignored");
            }
            using (DocxWindowedDocument opened = Open(copy, policy))
                TestReport.Check(opened.BlockCount == 5, "the text-only copy opens");
            File.Delete(path);                                            // deleted outside
            string goneCopy = Path.Combine(folder, "rescue (my version 2).docx");
            bool textOnly = false;
            try { textOnly = document.SaveEditsAsCopy(goneCopy); } catch (Exception exception) { Console.WriteLine("    " + exception.GetType().Name + ": " + exception.Message); }
            byte[] goneBody;
            if (File.Exists(goneCopy))
            {
                using var zip = new System.IO.Compression.ZipArchive(File.OpenRead(goneCopy), System.IO.Compression.ZipArchiveMode.Read);
                using Stream part = zip.GetEntry("word/document.xml")!.Open();
                using var buffer = new MemoryStream();
                part.CopyTo(buffer);
                goneBody = buffer.ToArray();
            }
            else goneBody = [];
            List<DocxPlainTextPackage.Paragraph> goneParagraphs = goneBody.Length > 0 ? DocxPlainTextPackage.Paragraphs(goneBody) : [];
            TestReport.Check(textOnly && goneParagraphs.Count == 5 && goneParagraphs[0].Text == "xA&B<C\tD\nE" && goneParagraphs[0].RightToLeft == true,
                             "file deleted outside: the text-only copy still written beside it, direction from when editing began");
            document.Undo();
            document.DiscardJournal();
        }
        TestReport.Check(Directory.GetFiles(folder, "~fdv*.tmp").Length == 0, "no temp files left");
    }

    /// <summary>
    /// A copy edited without ever attaching a journal, whose whole folder is then deleted: the rescue copy is written in
    /// the folder made again, right-to-left from the styles read at the first edit. And text-box paragraphs in document order.
    /// </summary>
    private static void NeverStartedCopyInGoneFolder(string folder)
    {
        string gone = Path.Combine(folder, "gone-folder");
        Directory.CreateDirectory(gone);
        string path = Path.Combine(gone, "notebook.docx");
        WritePackage(path, "<w:p><w:r><w:t>M</w:t></w:r></w:p><w:sectPr/>", withHyperlink: false);
        using (DocxWindowedDocument document = Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ApplyEdit(0, new DocxRunInsertText(0, 0, "y"));
            Directory.Delete(gone, recursive: true);
            string copy = Path.Combine(gone, "notebook (my version).docx");
            bool textOnly = false;
            try { textOnly = document.SaveEditsAsCopy(copy); } catch (Exception exception) { Console.WriteLine("    " + exception.GetType().Name + ": " + exception.Message); }
            List<DocxPlainTextPackage.Paragraph> paragraphs = [];
            if (File.Exists(copy))
            {
                using var zip = new System.IO.Compression.ZipArchive(File.OpenRead(copy), System.IO.Compression.ZipArchiveMode.Read);
                using Stream part = zip.GetEntry("word/document.xml")!.Open();
                using var buffer = new MemoryStream();
                part.CopyTo(buffer);
                paragraphs = DocxPlainTextPackage.Paragraphs(buffer.ToArray());
            }
            TestReport.Check(textOnly && paragraphs.Count == 1 && paragraphs[0].Text == "yM",
                             "folder deleted outside: made again, the rescue copy written there");
            TestReport.Check(paragraphs.Count == 1 && paragraphs[0].RightToLeft == true, "never-started copy: direction from the styles read at the first edit");
        }
        string unedited = Path.Combine(folder, "unedited.docx");
        WritePackage(unedited, "<w:p><w:r><w:t>M</w:t></w:r></w:p><w:sectPr/>", withHyperlink: false);
        using (DocxWindowedDocument document = Open(unedited, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            File.Delete(unedited);
            string? reason = null;
            try { document.SaveEditsAsCopy(Path.Combine(folder, "unedited (my version).docx")); } catch (DocxEditRefusedException exception) { reason = exception.Message; }
            TestReport.Check(reason is not null && reason.StartsWith("No edits are held"), "small document, no edits, file deleted: refused as nothing to save");
        }
        byte[] withTextBox = System.Text.Encoding.UTF8.GetBytes(
            $"<w:document xmlns:w=\"{WordMain}\"><w:body><w:p><w:r><w:t>host</w:t></w:r><w:r><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></w:r><w:r><w:t>tail</w:t></w:r></w:p>"
            + "<w:p><w:r><w:t>next</w:t></w:r></w:p></w:body></w:document>");
        string[] order = DocxPlainTextPackage.Paragraphs(withTextBox).Select(p => p.Text).ToArray();
        TestReport.Check(order.SequenceEqual(["hosttail", "box", "next"]), "a text box's paragraphs come right after their host paragraph");
    }

    /// <summary>A selection's plain text (copy / cut): edit offsets, held edits, paragraphs joined by '\n', a table's text whole.</summary>
    private static void SelectionText(string folder)
    {
        string path = Path.Combine(folder, "selection.docx");
        WritePackage(path, "<w:p><w:r><w:t>abc</w:t></w:r></w:p><w:p><w:r><w:t>de</w:t></w:r><w:r><w:t>f</w:t></w:r></w:p>"
                           + "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>T</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>U</w:t></w:r><w:r><mc:AlternateContent><mc:Choice Requires=\"w14\"><w:drawing><w:txbxContent><w:p><w:r><w:t>TB</w:t></w:r></w:p></w:txbxContent></w:drawing></mc:Choice>"
                           + "<mc:Fallback><w:pict><w:txbxContent><w:p><w:r><w:t>TB</w:t></w:r></w:p></w:txbxContent></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p></w:tc></w:tr></w:tbl>"
                           + "<w:p><w:r><w:t>ghi</w:t></w:r></w:p>"
                           + "<w:p><w:r><w:t>ab</w:t></w:r><w:hyperlink r:id=\"rId1\"><w:r><w:t>LINK</w:t></w:r></w:hyperlink><w:r><w:t>cd</w:t></w:r></w:p>"
                           + "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r>"
                           + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>"
                           + "<w:p/><w:bookmarkStart w:id=\"0\" w:name=\"mark\"/><w:proofErr w:type=\"spellStart\"/>"
                           + "<w:p><w:r><w:t>host</w:t></w:r><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>BOX</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:p>"
                           + "<w:p><w:r><w:t>ab</w:t></w:r><w:hyperlink r:id=\"rId1\"><w:r><w:t>END</w:t></w:r></w:hyperlink></w:p>"
                           + "<w:bookmarkEnd w:id=\"0\"/><w:sectPr/>", withHyperlink: false);
        const string Whole = "xabc\ndef\nT\nU\nTB\nghi\nabLINKcd\n7\n\nhost\nBOX\nabEND";
        foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
        {
            string name = mode == WordIndexMode.InMemory ? "small" : "sidecar";
            using DocxWindowedDocument document = Open(path, new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "cache") });
            document.ApplyEdit(0, new DocxRunInsertText(0, 0, "x"));
            int lastBlock = document.BlockCount - 1;
            TestReport.Check(document.SelectionText(0, 0, lastBlock, int.MaxValue) == Whole,
                             $"{name}: select-all is exactly the text - held edit, table cells one per line, hyperlink and text-box text, a text box in a table cell once (mc:Fallback skipped), a field paragraph's result, no line for body-level bookmarks / proofing marks, no trailing line end");
            TestReport.Check(document.SelectionText(0, 0, 999, 0) == Whole && document.SelectionText(-5, 0, lastBlock, int.MaxValue) == Whole
                             && document.SelectionText(lastBlock + 3, 0, lastBlock + 9, 0) == "", $"{name}: out-of-range blocks clamped; an empty range gives nothing");
            TestReport.Check(document.SelectionText(0, 2, 3, 2) == "bc\ndef\nT\nU\nTB\ngh", $"{name}: a range: start and end offsets applied");
            TestReport.Check(document.SelectionText(1, 1, 1, 3) == "ef", $"{name}: inside one paragraph, across runs");
            TestReport.Check(document.SelectionText(4, 2, 4, 3) == "L" && document.SelectionText(4, 0, 4, 2) == "ab" && document.SelectionText(3, 1, 4, 2) == "hi\nab",
                             $"{name}: a hyperlink's text counts as the paragraph's own");
            TestReport.Check(document.SelectionText(3, 0, 6, 0) == "ghi\nabLINKcd\n7", $"{name}: a range ending in an empty paragraph");
            int hostBlock = -1, endLinkBlock = -1;
            for (int b = 6; b <= lastBlock; b++)
            {
                string one = document.SelectionText(b, 0, b, int.MaxValue);
                if (one.StartsWith("host")) hostBlock = b;
                if (one == "abEND") endLinkBlock = b;
            }
            TestReport.Check(hostBlock > 0 && document.SelectionText(hostBlock, 0, hostBlock, 4) == "host\nBOX" && document.SelectionText(hostBlock, 0, hostBlock, 2) == "ho",
                             $"{name}: a text box's paragraph after its host's text when its anchor is in the range");
            TestReport.Check(endLinkBlock > 0 && document.SelectionText(endLinkBlock, 0, endLinkBlock, 5) == "abEND" && document.SelectionText(endLinkBlock, 0, endLinkBlock, 2) == "ab" && document.SelectionText(endLinkBlock, 0, endLinkBlock, 1) == "a" && document.SelectionText(endLinkBlock, 2, endLinkBlock, 2) == "",
                             $"{name}: a hyperlink at a paragraph's end: the range's characters alone");
        }
    }

    /// <summary>A big (sidecar) document reads its unedited text from the file: no copy once the file changed.</summary>
    private static void BigDocumentRefusal(string path, string folder, string journals, int block)
    {
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(folder, "cache") };
        using DocxWindowedDocument document = Open(path, policy);
        document.AttachJournal(journals);
        document.ApplyEdit(block, new DocxRunInsertText(0, 0, "q"));
        File.SetLastWriteTimeUtc(path, File.GetLastWriteTimeUtc(path).AddMinutes(1));
        string? reason = null;
        try { document.SaveEditsAsCopy(Path.Combine(folder, "big-copy.docx")); } catch (DocxEditRefusedException exception) { reason = exception.Message; }
        TestReport.Check(reason is not null && reason.Contains("big") && !File.Exists(Path.Combine(folder, "big-copy.docx")),
                         "big document changed outside: copy refused, nothing written");
        document.DiscardJournal();
    }

    private static void WritePackage(string path, string body, bool withHyperlink, bool rightToLeftDefault = true)
    {
        if (File.Exists(path)) File.Delete(path);
        using var zip = new System.IO.Compression.ZipArchive(File.Create(path), System.IO.Compression.ZipArchiveMode.Create);
        void Part(string name, string xml)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + xml);
        }
        Part("[Content_Types].xml",
             "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
             + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
             + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
             + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
             + "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>"
             + "</Types>");
        Part("_rels/.rels",
             "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
             + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>"
             + "</Relationships>");
        Part("word/_rels/document.xml.rels",
             "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
             + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
             + (withHyperlink ? "<Relationship Id=\"rId9\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.org/\" TargetMode=\"External\"/>" : "")
             + "</Relationships>");
        Part("word/styles.xml",
             $"<w:styles xmlns:w=\"{WordMain}\"><w:docDefaults><w:pPrDefault><w:pPr><w:bidi w:val=\"{(rightToLeftDefault ? 1 : 0)}\"/></w:pPr></w:pPrDefault></w:docDefaults>"
             + "<w:style w:type=\"paragraph\" w:styleId=\"Ltr\"><w:name w:val=\"Ltr\"/><w:pPr><w:bidi w:val=\"0\"/></w:pPr></w:style>"
             + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style></w:styles>");
        Part("word/document.xml",
             $"<w:document xmlns:w=\"{WordMain}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
             + " xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\""
             + " mc:Ignorable=\"w14\"><w:body>" + body + "</w:body></w:document>");
    }

    /// <summary>
    /// Each file step of keeping the original held up (a slow disk, a virus scanner), and meanwhile whatever else the document can be asked for: it is
    /// answered at once, and what is kept in the end is the original of the edits that are still unsaved, or nothing.
    /// </summary>
    public static void RunKeepOriginal()
    {
        TestReport.Step("Keeping an edited file's original while the disk waits");
        string source = DocxFormatEditTest.WritePackage("keep-original-v1.docx", "", string.Concat(Enumerable.Range(0, 300).Select(i => $"<w:p><w:r><w:t>paragraph {i} of the text</w:t></w:r></w:p>")));
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save", "keep-original");
        if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        Directory.CreateDirectory(folder);
        foreach (bool big in new[] { false, true })
            KeptWhileTheDiskWaits(source, folder, new WordIndexPolicy { ForcedMode = big ? WordIndexMode.Sidecar : WordIndexMode.InMemory, CacheDirectory = Path.Combine(folder, "index") }, big ? "big" : "small");
        KeptTooLate(source, folder);
        KeptAgainAfterAnUndo(source, folder);
        KeptWhileSetAside(source, folder);
        StoppedWhenNotWanted(source, folder);
        KeptOnceTheFileIsBack(source, folder);
    }

    /// <summary>The document set aside by a save when its original is to be kept: no error, nothing deleted; kept by the next call.</summary>
    private static void KeptWhileSetAside(string source, string folder)
    {
        string path = Path.Combine(folder, "keep-aside.docx"), journals = Path.Combine(folder, "journals-keep-aside");
        File.Copy(source, path, overwrite: true);
        using (DocxWindowedDocument document = Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(FirstEditableParagraph(document), new DocxParagraphReplaceText(0, 0, "x"));
            string older = DocxEditJournal.OriginalPathFor(DocxEditJournal.PathFor(journals, path), 1);
            File.WriteAllText(older, "an older original");
            string made = DocxSetAside.TempPathFor(path);        // the new version, until it moves in
            document.BeforeOriginalStepForTest = step => { if (step == "look" && File.Exists(path)) { File.WriteAllText(made, "new"); File.Move(path, DocxSetAside.OriginalPathFor(path)); } };
            string error = "";
            try { document.KeepOriginal(); }
            catch (IOException exception) { error = exception.GetType().Name; }
            document.BeforeOriginalStepForTest = null;
            TestReport.Check(error.Length == 0 && Directory.GetFiles(journals, "*.original.docx*").SequenceEqual([older]), "the document set aside: the call neither fails nor deletes " + error);
            DocxSetAside.PutBack(path);
            foreach (string left in DocxSetAside.FilesOf(path)) File.Delete(left);
            document.KeepOriginal();
            string[] kept = Directory.GetFiles(journals, "*.original.docx*");
            TestReport.Check(kept.Length == 1 && kept[0] != older && File.ReadAllBytes(kept[0]).AsSpan().SequenceEqual(File.ReadAllBytes(path)), "put back: the next call keeps it");
        }
        Directory.Delete(journals, recursive: true);
        File.Delete(path);
    }

    /// <summary>The edits taken back while the original is copied, so it is dropped; new ones, whose call finds that one still ending: kept after all.</summary>
    private static void KeptAgainAfterAnUndo(string source, string folder)
    {
        string path = Path.Combine(folder, "keep-again.docx"), journals = Path.Combine(folder, "journals-keep-again");
        File.Copy(source, path, overwrite: true);
        using (DocxWindowedDocument document = Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.AttachJournal(journals);
            int block = FirstEditableParagraph(document), ends = 0;
            void Type() => document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "x"));
            Type();
            document.BeforeOriginalStepForTest = step =>
            {
                if (step == "look" && ends == 0) document.Undo();
                if (step != "end" || ends++ > 0) return;
                Type();
                Task.Run(() => { document.KeepOriginal(); }).Wait();
            };
            document.KeepOriginal();
            string[] kept = Directory.GetFiles(journals, "*.original.docx*");
            TestReport.Check(ends == 2 && kept.Length == 1 && File.ReadAllBytes(kept[0]).AsSpan().SequenceEqual(File.ReadAllBytes(path)),
                $"edits made while a dropped original's copy ends have theirs kept ({ends} copies, {kept.Length} kept)");
        }
        Directory.Delete(journals, recursive: true);
        File.Delete(path);
    }

    /// <summary>Every edit undone while a long file is copied: the copy stops at the next megabyte, and a delete can have the file for itself.</summary>
    private static void StoppedWhenNotWanted(string source, string folder)
    {
        string path = Path.Combine(folder, "keep-stopped.docx"), journals = Path.Combine(folder, "journals-keep-stopped");
        File.Copy(source, path, overwrite: true);
        var picture = new byte[5 << 20];
        new Random(1).NextBytes(picture);
        using (ZipArchive package = ZipFile.Open(path, ZipArchiveMode.Update))
        using (Stream part = package.CreateEntry("word/media/long.bin", CompressionLevel.NoCompression).Open()) part.Write(picture, 0, picture.Length);
        foreach (bool isUndone in new[] { false, true })
        {
            DocxWindowedDocument document = Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(FirstEditableParagraph(document), new DocxParagraphReplaceText(0, 0, "x"));
            int pieces = 0;
            bool isFree = false;
            document.BeforeOriginalStepForTest = step =>
            {
                if (step == "piece" && ++pieces == 1 && isUndone) document.Undo();
                // the disk has not got the copy yet
                if (step == "read") isFree = IsFree(path);
            };
            document.KeepOriginal();
            int kept = Directory.GetFiles(journals, "*.original.docx*").Length;
            TestReport.Check(isFree && (isUndone ? pieces == 1 && kept == 0 : pieces == 6 && kept == 1),
                $"a 5 MB original{(isUndone ? ", every edit undone after the first piece" : "")}: {pieces} pieces copied, {kept} kept, the file free after them ({isFree})");
            document.DiscardJournal();
            document.Dispose();
        }
        Directory.Delete(journals, recursive: true);
        File.Delete(path);

        static bool IsFree(string file)
        {
            try { using (new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.None)) return true; }
            catch (IOException) { return false; }
        }
    }

    /// <summary>
    /// The file away (another program saving it; its folder gone): no error, nothing kept; the next call, with the file back, keeps it, and so does the
    /// same call when the file comes back while it looks again (nothing more is typed, so no next call comes).
    /// </summary>
    private static void KeptOnceTheFileIsBack(string source, string folder)
    {
        string inner = Path.Combine(folder, "keep-away"), path = Path.Combine(inner, "keep-away.docx"), journals = Path.Combine(folder, "journals-keep-away");
        Directory.CreateDirectory(inner);
        File.Copy(source, path, overwrite: true);
        using (DocxWindowedDocument document = Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(FirstEditableParagraph(document), new DocxParagraphReplaceText(0, 0, "x"));
            int Kept() => Directory.GetFiles(journals, "*.original.docx*").Length;
            string Error()
            {
                try { document.KeepOriginal(); return ""; }
                catch (Exception exception) { return exception.GetType().Name; }
            }
            int looks = 0;
            document.BeforeOriginalStepForTest = step => { if (step == "away") looks++; };
            File.Move(path, path + ".away");
            string error = Error();
            int first = looks, before = Kept();
            Directory.Move(inner, inner + "-gone");
            string withoutFolder = Error();
            Directory.Move(inner + "-gone", inner);
            TestReport.Check(error.Length == 0 && withoutFolder.Length == 0 && before == 0 && Kept() == 0, $"a file away is no error ({error}), nor with its folder ({withoutFolder}); nothing is kept");
            TestReport.Check(first == 10 && looks == 10, $"one that stays away is waited for once, not at every flush ({first} looks, then {looks - first})");
            File.Move(path + ".away", path);
            document.KeepOriginal();
            TestReport.Check(Kept() == 1, $"back before a later call: kept ({Kept()})");

            document.DiscardJournal();
            document.ApplyParagraphEdit(FirstEditableParagraph(document), new DocxParagraphReplaceText(0, 0, "x"));
            looks = 0;
            document.BeforeOriginalStepForTest = step => { if (step == "away" && ++looks == 2) File.Move(path + ".away", path); };
            File.Move(path, path + ".away");
            document.KeepOriginal();
            TestReport.Check(looks == 2 && Kept() == 1, $"away again and back while the same call looks: kept, with nothing more typed ({looks} looks, {Kept()} kept)");
        }
        Directory.Delete(journals, recursive: true);
        Directory.Delete(inner, recursive: true);
    }

    /// <summary>A call for a closed copy that comes only after another copy of the file saved it and was edited again: the newer original stays.</summary>
    private static void KeptTooLate(string source, string folder)
    {
        string path = Path.Combine(folder, "keep-late.docx"), journals = Path.Combine(folder, "journals-keep-late");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        File.Copy(source, path, overwrite: true);
        void Type(DocxWindowedDocument into) => into.ApplyParagraphEdit(FirstEditableParagraph(into), new DocxParagraphReplaceText(0, 0, "x"));
        DocxWindowedDocument closed = Open(path, policy);
        closed.AttachJournal(journals);
        Type(closed);
        closed.Dispose();
        using (DocxWindowedDocument saving = Open(path, policy))
        {
            saving.AttachJournal(journals);
            saving.SaveEdits();
        }
        using (DocxWindowedDocument next = Open(path, policy))
        {
            next.AttachJournal(journals);
            Type(next);
            next.KeepOriginal();
            string[] kept = Directory.GetFiles(journals, "*.original.docx*");
            closed.KeepOriginal();
            TestReport.Check(kept.Length == 1 && Directory.GetFiles(journals, "*.original.docx*").SequenceEqual(kept) && File.ReadAllBytes(kept[0]).AsSpan().SequenceEqual(File.ReadAllBytes(path)),
                $"an original asked for too late leaves the newer one ({kept.Length} before, {Directory.GetFiles(journals, "*.original.docx*").Length} after)");
        }
        Directory.Delete(journals, recursive: true);
        File.Delete(path);
    }

    private static void KeptWhileTheDiskWaits(string source, string folder, WordIndexPolicy policy, string kind)
    {
        string path = Path.Combine(folder, $"keep-waits-{kind}.docx"), journals = Path.Combine(folder, "journals-keep-waits-" + kind);
        string[] Files() => Directory.Exists(journals) ? Directory.GetFiles(journals, "*.original.docx*") : [];
        foreach (string step in new[] { "look", "copy", "read", "move", "moved" })
            foreach (string meanwhile in new[] { "edit", "save", "save by set-aside", "discard", "discard, edit, keep", "undo", "close", "close, open, keep", "close, open, save", "second keep", "undo, edit, keep", "changed outside" })
            {
                string what = $"{kind}: {meanwhile} while keeping the original waits at \"{step}\"";
                File.Copy(source, path, overwrite: true);
                byte[] original = File.ReadAllBytes(path);
                DocxWindowedDocument document = Open(path, policy);
                DocxWindowedDocument? reopened = null;
                Task? later = null;
                try
                {
                    int block = FirstEditableParagraph(document);
                    document.AttachJournal(journals);
                    void Type(DocxWindowedDocument into) => into.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "x"));
                    Type(document);
                    using var entered = new ManualResetEventSlim();
                    using var go = new ManualResetEventSlim();
                    document.BeforeOriginalStepForTest = at => { if (at == step && !entered.IsSet) { entered.Set(); go.Wait(); } };
                    Task keeping = Task.Run(() => { document.KeepOriginal(); });
                    if (!entered.Wait(30_000)) throw new TimeoutException($"{what}: the step did not come.");
                    int expected = 1;
                    string edited = "";
                    Task acting = Task.Run(() =>
                    {
                        switch (meanwhile)
                        {
                            case "edit": Type(document); edited = document.BlockXml(block); break;
                            case "save": document.SaveEdits(); expected = 0; break;
                            case "save by set-aside":        // a volume without File.Replace: the document renamed, and deleted, while the copy holds it open
                                DocxPackageSave.ReplaceForTest = (_, _, _) => throw new IOException("Test: this volume has no replace.", unchecked((int)0x80070032));
                                try { document.SaveEdits(); }
                                finally { DocxPackageSave.ReplaceForTest = null; }
                                expected = 0;
                                break;
                            case "discard": document.DiscardJournal(); expected = 0; break;
                            case "discard, edit, keep":
                                document.DiscardJournal();
                                Type(document);
                                later = Task.Run(() => { document.KeepOriginal(); });
                                break;
                            case "undo": document.Undo(); expected = 0; break;
                            case "close": edited = document.BlockXml(block); document.Dispose(); break;
                            case "close, open, keep":
                                document.Dispose();
                                reopened = Open(path, policy);
                                if (reopened.AttachJournal(journals) != DocxEditJournalState.Recoverable) throw new InvalidOperationException($"{what}: the edits were not recovered.");
                                later = Task.Run(() => { reopened.KeepOriginal(); });
                                break;
                            case "close, open, save":
                                document.Dispose();
                                reopened = Open(path, policy);
                                reopened.AttachJournal(journals);
                                reopened.SaveEdits();
                                expected = 0;
                                break;
                            case "second keep": edited = document.BlockXml(block); document.KeepOriginal(); break;      // the copy under way is enough: answered at once
                            case "undo, edit, keep": document.Undo(); Type(document); edited = document.BlockXml(block); document.KeepOriginal(); break;
                            case "changed outside":
                                File.SetLastWriteTimeUtc(path, File.GetLastWriteTimeUtc(path).AddMinutes(1));
                                expected = step is "move" or "moved" ? 1 : 0;      // the copy was whole and checked before
                                break;
                        }
                    });
                    bool answered = acting.Wait(10_000) && !keeping.IsCompleted;
                    go.Set();
                    bool ended = Task.WaitAll(new[] { acting, keeping, later ?? Task.CompletedTask }, 30_000);
                    string[] files = Files();
                    bool isIt = files.All(file => !file.EndsWith(".part") && File.ReadAllBytes(file).AsSpan().SequenceEqual(original));
                    TestReport.Check(answered && ended && files.Length == expected && isIt,
                        $"{what}: answered at once ({answered}), {expected} kept ({string.Join(", ", files.Select(Path.GetFileName))}{(isIt ? "" : ", not the file as it was")})");
                    if (edited.Length > 0) Rescued(what);

                    // what is kept brings the edits back after a crash and a change from outside
                    void Rescued(string of)
                    {
                        string copy = path + ".rescued.docx";
                        document.Dispose();
                        File.SetLastWriteTimeUtc(path, File.GetLastWriteTimeUtc(path).AddMinutes(1));
                        bool made = DocxWindowedDocument.RescueEdits(journals, path, rescued => rescued.SaveEditsAsCopy(copy), policy);
                        using DocxWindowedDocument read = Open(copy, policy);
                        TestReport.Check(made && read.BlockXml(block) == edited, $"{of}: the edits are rescued with it");
                    }
                }
                finally
                {
                    document.Dispose();
                    reopened?.Dispose();
                    if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
                    File.Delete(path);
                    File.Delete(path + ".rescued.docx");
                }
            }
    }

    private static DocxWindowedDocument Open(string path, WordIndexPolicy policy)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static int FirstEditableParagraph(DocxWindowedDocument document)
    {
        for (int block = 0; block < document.BlockCount; block++)
        {
            try
            {
                IReadOnlyList<string> runs = document.RunTexts(block);
                if (runs.Count > 0 && runs[0].Length > 4 && runs[0].IndexOf('\n') < 0 && runs[0].IndexOf('\t') < 0) return block;
            }
            catch (DocxEditRefusedException) { }
        }
        return -1;
    }
}
