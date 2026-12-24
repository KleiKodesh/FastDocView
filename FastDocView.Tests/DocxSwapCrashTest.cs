using System.Diagnostics;
using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A save's swap cut short or failing: a real process that kills itself between the two moves of a volume without File.Replace
/// (forced here) or after the swap, and every failure ReplaceFileW's page lists. The original must come back under its name with the
/// journal's edits, whatever other documents of the folder are saved in between; and must not come back once a document stood there again.
/// </summary>
public static class DocxSwapCrashTest
{
    private const string Word = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("Docx save: the program ends inside the swap, or the swap fails halfway");
        string folder = Path.Combine(TestReport.OutputDirectory, "swap-crash"), journals = Path.Combine(folder, "journals");
        if (Directory.Exists(folder)) Directory.Delete(folder, true);
        Directory.CreateDirectory(folder);
        string At(string name)
        {
            string made = Path.Combine(folder, name + ".docx");
            WritePackage(made);
            File.SetLastWriteTimeUtc(made, DateTime.UtcNow.AddDays(-2));       // as most documents: older than the temp files' hour
            return made;
        }
        string path = At("document"), other = At("other");
        byte[] original = File.ReadAllBytes(path);
        string[] Beside() => Directory.GetFiles(folder).Where(file => !file.EndsWith(".docx", StringComparison.Ordinal)).ToArray();
        string Told() => string.Join(", ", Beside().Select(Path.GetFileName));
        try
        {
            // a save that is not cut short leaves nothing, also under the longest names there are (235 letters; 115 Hebrew ones are 230 bytes)
            foreach (string saved in new[] { other, At(new string('n', 235)), At(new string('\u05d0', 115)) })
                foreach (bool byMoves in new[] { true, false })
                {
                    DocxPackageSave.ReplaceForTest = byMoves ? NoReplace : null;
                    string failure = "";
                    try { Edit(saved, null, byMoves ? "saved " : "twice "); }
                    catch (IOException exception) { failure = exception.Message; }
                    TestReport.Check(FirstText(saved) == (byMoves ? "saved first" : "twice saved first") && Beside().Length == 0,
                                     $"saved, nothing left beside (by moves: {byMoves}, a name of {Path.GetFileName(saved).Length} letters): {Told()} {failure}");
                }

            // ReplaceFileW failing in each way its page lists; then also with the new file kept from moving in (a folder stands under the name)
            foreach (string way in new[] { "1176", "1176 original gone", "1177" })
                foreach (bool blocked in new[] { false, true })
                {
                    string document = At("way-" + way.Replace(' ', '-') + (blocked ? "-blocked" : ""));
                    DocxPackageSave.ReplaceForTest = (made, replaced, name) => FailAs(way, made, replaced, name);
                    DocxPackageSave.SwapStepForTest = at => { if (blocked && at == "aside") Directory.CreateDirectory(document); };
                    bool saved = true;
                    try { Edit(document, null, "kept "); }
                    catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { saved = false; }
                    DocxPackageSave.SwapStepForTest = null;
                    DocxPackageSave.ReplaceForTest = NoReplace;
                    if (Directory.Exists(document)) Directory.Delete(document);
                    string text;
                    try { text = FirstText(document); }
                    catch (FileNotFoundException) { text = "(no document)"; }
                    bool newOnly = !blocked || way == "1176 original gone";
                    TestReport.Check(saved == !blocked && text == (newOnly ? "kept first" : "first"), $"error {way}{(blocked ? ", nothing can move in" : "")}: saved {saved}, opened after it: {text}");
                    if (!blocked) TestReport.Check(Beside().Length == 0, "and nothing is left beside: " + Told());
                    foreach (string left in Beside()) File.Delete(left);
                }

            // the user deletes the document while its new version is written: the save fails, the document stays deleted
            string deleted = At("deleted-meanwhile");
            DocxPackageSave.ReplaceForTest = (made, replaced, name) => { File.Delete(replaced); File.Replace(made, replaced, name); };
            bool told = false;
            try { Edit(deleted, null, "late "); }
            catch (IOException) { told = true; }
            DocxPackageSave.ReplaceForTest = NoReplace;
            TestReport.Check(told && !DocxSetAside.PutBack(deleted) && !File.Exists(deleted) && Beside().Length == 0, "deleted during the save: told, not brought back, nothing beside: " + Told());

            // the document opened by someone else between the moves: put back there, so this save fails whole and the next one works
            bool failed = false;
            DocxPackageSave.SwapStepForTest = at => { if (at == "aside") DocxSetAside.PutBack(other); };
            using (DocxWindowedDocument document = Open(other))
            {
                document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "met "));
                try { document.SaveEdits(); }
                catch (IOException) { failed = true; }
                DocxPackageSave.SwapStepForTest = null;
                TestReport.Check(failed && FirstText(other) == "twice saved first" && Beside().Length == 0, "put back while a save is between its moves: the save fails, the original stands, nothing beside: " + Told());
                if (failed) document.SaveEdits();
            }
            TestReport.Check(FirstText(other) == "met twice saved first", "and the next try saves");

            // the replaced original cannot be deleted (a folder in its place; a file held by a virus scanner): the document is saved all the same
            foreach (bool held in new[] { false, true })
            {
                string? stuck = null;
                FileStream? holder = null;
                DocxPackageSave.SwapStepForTest = at =>
                {
                    if (at != "in" || Beside().FirstOrDefault() is not { } aside) return;
                    stuck = aside;
                    if (held) { holder = new FileStream(aside, FileMode.Open, FileAccess.Read, FileShare.Read); return; }
                    File.Delete(aside);
                    Directory.CreateDirectory(Path.Combine(aside, "x"));
                };
                bool saved = true;
                try { Edit(other, null, "stuck "); }
                catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { saved = false; }
                DocxPackageSave.SwapStepForTest = null;
                holder?.Dispose();
                TestReport.Check(stuck is not null && saved, $"the replaced original cannot be deleted (held: {held}): saved all the same");
                if (!held && stuck is not null) Directory.Delete(stuck, true);
                TestReport.Check(FirstText(other).StartsWith("stuck ", StringComparison.Ordinal) && Beside().Length == 0, "and nothing is beside after the next opening: " + Told());
            }

            // between the moves: no file under the document's name
            Kill(path, journals, "aside");
            string[] left2 = Beside();
            TestReport.Check(!File.Exists(path) && left2.Length == 2, "ended between the moves: no document, the original and the new file beside: " + Told());
            foreach (string file in left2) File.SetLastWriteTimeUtc(file, File.GetLastWriteTimeUtc(file).AddHours(file.EndsWith(".tmp", StringComparison.Ordinal) ? -2 : 0));
            Edit(other, null, "again ");
            TestReport.Check(left2.All(File.Exists), "another document saved two hours later: both are still there");
            TestReport.Check(!DocxSetAside.PutBack(Path.Combine(folder, "document.docx.more.docx")) && !DocxSetAside.PutBack(other), "nothing put back for a document that is there, or that none was set aside for");
            string opened = "";
            try { opened = FirstText(path); }
            catch (FileNotFoundException) { }
            TestReport.Check(opened == "first" && File.ReadAllBytes(path).SequenceEqual(original), "then this one opened: the original is back, byte for byte");
            if (opened.Length == 0) return;
            using (DocxWindowedDocument document = Open(path))
            {
                TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.ParagraphText(0) == "edited first", "its edits come back from the journal");
                document.SaveEdits();
            }
            TestReport.Check(FirstText(path) == "edited first" && Beside().Length == 0, "and are saved, the old temp file gone: " + Told());

            // the kept original and what the save left, as the application opens: rescue first, then the journal
            foreach (string step in new[] { "before", "aside", "in", "in-replace" })
            {
                string document = At("rescue-" + step), copy = Path.Combine(folder, "rescue-copy.docx");
                Kill(document, journals, step);
                int originals = DocxEditJournal.FindOriginals(DocxEditJournal.PathFor(journals, document)).Count;
                bool rescued = DocxWindowedDocument.RescueEdits(journals, document, made => made.SaveEditsAsCopy(copy));
                bool swapped = step.StartsWith("in", StringComparison.Ordinal);
                using (DocxWindowedDocument opened2 = Open(document))
                {
                    DocxEditJournalState state = opened2.AttachJournal(journals);
                    TestReport.Check(originals == 1 && opened2.ParagraphText(0) == "edited first" && rescued == swapped && state == (swapped ? DocxEditJournalState.Empty : DocxEditJournalState.Recoverable),
                                     $"ended at \"{step}\": the edit is there (rescued {rescued}, journal {state}, {originals} original kept)");
                    if (!swapped) opened2.DiscardJournal();
                }
                // after the swap the journal is still the old file's: a copy nobody needed, equal to what was saved, never a loss
                TestReport.Check(File.Exists(copy) == swapped && (!swapped || FirstText(copy) == "edited first"), swapped ? "a copy of its own, equal to the saved one" : "no copy of its own is made");
                TestReport.Check(DocxEditJournal.FindOriginals(DocxEditJournal.PathFor(journals, document)).Count == 0, "the kept original goes with the journal");
                File.Delete(copy);
                foreach (string file in Beside()) File.Delete(file);
            }

            // after them: the new file is there, the original still beside; another program saves the document, then the user deletes it
            foreach (string step in new[] { "in", "in-replace" })
            {
                string document = At("deleted-" + step);
                byte[] before = File.ReadAllBytes(document);
                Kill(document, journals, step);
                TestReport.Check(File.Exists(document) && Beside().Length == 1, $"ended after the swap ({step}): the document, the original beside: " + Told());
                File.SetLastWriteTimeUtc(document, DateTime.UtcNow.AddMinutes(1));
                TestReport.Check(FirstText(document) == "edited first", "the new document opens");
                File.Delete(document);
                bool isGone = false;
                try { Open(document).Dispose(); }
                catch (FileNotFoundException) { isGone = true; }
                TestReport.Check(isGone, "deleted by the user after it: it does not come back");
                TestReport.Check(DocxSetAside.FilesOf(document) is [{ } kept] && Path.GetFileName(kept).StartsWith("deleted-", StringComparison.Ordinal) && File.ReadAllBytes(kept).SequenceEqual(before),
                                 "the original is kept under a name that tells it: " + Told());
                foreach (string file in DocxSetAside.FilesOf(document)) File.Delete(file);
            }
            AfterFinishedSaves(folder, journals, At, Beside);
            SecondName(folder, journals, At, Beside);
            NotOursToReplace(At, Beside);
            Moved(folder, journals, At, Beside);
            DocxEditJournalTest.OtherVersionsJournal(At("versions"), folder);      // the application updated after a crash: the old version's edits are not lost
        }
        finally { DocxPackageSave.ReplaceForTest = null; DocxPackageSave.SwapStepForTest = null; DocxSetAside.BeforeDeleteForTest = null; }
    }

    /// <summary>Saves that finished, the original still beside; the user deletes or renames the document before anything opened it: it stays gone.</summary>
    private static void AfterFinishedSaves(string folder, string journals, Func<string, string> at, Func<string[]> beside)
    {
        string Told() => string.Join(", ", beside().Select(Path.GetFileName));
        string held = at("held-then-deleted");
        DocxSetAside.BeforeDeleteForTest = () => throw Error(32);
        Edit(held, null, "saved ");
        TestReport.Check(beside().Length == 1, "a replaced original held by another program stays beside: " + Told());
        DocxSetAside.BeforeDeleteForTest = null;
        File.Delete(held);
        TestReport.Check(!Comes(held), "the document deleted then: it does not come back in its older version");
        TestReport.Check(beside().Length == 0, "nor is a copy of it kept: it was replaced by a good save: " + Told());
        foreach (string file in beside()) File.Delete(file);

        foreach (string step in new[] { "in", "in-replace" })
            foreach (bool renamed in new[] { false, true })
            {
                string document = at("gone-" + step + renamed), elsewhere = Path.Combine(folder, "renamed.docx");
                byte[] before = File.ReadAllBytes(document);
                Kill(document, journals, step);
                if (renamed) File.Move(document, elsewhere); else File.Delete(document);
                TestReport.Check(!DocxSetAside.IsThereOrComesBack(document) && !Comes(document), $"ended after the swap ({step}), then {(renamed ? "renamed" : "deleted")} before any opening: it does not come back");
                TestReport.Check(DocxSetAside.KeptOf(document) is { } kept && beside().Length == 1 && File.ReadAllBytes(kept).SequenceEqual(before), "its older version is kept under another name: " + Told());
                foreach (string file in beside()) File.Delete(file);
                File.Delete(elsewhere);
                File.Delete(document);
            }

        // between the moves, and a cleaning program took the new version meanwhile: the disk no longer tells, nothing is lost
        string swept = at("swept");
        byte[] first = File.ReadAllBytes(swept);
        Kill(swept, journals, "aside");
        TestReport.Check(DocxSetAside.IsThereOrComesBack(swept), "ended between the moves: missing only until its next opening");
        foreach (string file in beside().Where(file => file.EndsWith(".tmp", StringComparison.Ordinal))) File.Delete(file);
        TestReport.Check(!Comes(swept) && DocxSetAside.KeptOf(swept) is { } rest && File.ReadAllBytes(rest).SequenceEqual(first), "its new version swept by another program: the original is kept: " + Told());
        foreach (string file in beside()) File.Delete(file);
    }

    /// <summary>The first name for the original is taken by a held file: the save goes on with the second; both taken: an error that is tried again.</summary>
    private static void SecondName(string folder, string journals, Func<string, string> at, Func<string[]> beside)
    {
        string document = at("second"), aside = DocxSetAside.OriginalPathFor(document);
        foreach (bool byMoves in new[] { true, false })
        {
            DocxPackageSave.ReplaceForTest = byMoves ? NoReplace : null;
            Directory.CreateDirectory(Path.Combine(aside, "x"));        // as a held file: neither deleted, renamed nor replaced
            string failure = "";
            try { Edit(document, null, "saved "); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { failure = exception.Message; }
            TestReport.Check(failure.Length == 0 && FirstText(document).StartsWith("saved ", StringComparison.Ordinal) && beside().Length == 0, $"the last original still held (by moves: {byMoves}): the next save works {failure}");
            Kill(document, Path.Combine(journals, "second-" + byMoves), "aside");
            bool isMissing = !File.Exists(document);
            TestReport.Check(isMissing && Comes(document) && FirstText(document).StartsWith("saved ", StringComparison.Ordinal), "and one cut short between the moves comes back from the second name");
            foreach (string file in beside()) File.Delete(file);
            string second = aside.Replace(".fdvold", ".2.fdvold");
            Directory.CreateDirectory(Path.Combine(second, "x"));
            int error = 0;
            string text = FirstText(document);
            try { Edit(document, null, "never "); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { error = exception.HResult & 0xFFFF; }
            TestReport.Check(error == 32 && FirstText(document) == text && beside().Length == 0, $"both held: told as in use, to be tried again (error {error})");
            Directory.Delete(aside, true);
            Directory.Delete(second, true);
        }
        DocxPackageSave.ReplaceForTest = NoReplace;

        // what this system says of a real held file (Windows; on Linux an open file can be replaced)
        string from = Path.Combine(folder, "from.bin"), to = Path.Combine(folder, "to.bin"), backup = Path.Combine(folder, "backup.bin");
        foreach (string file in new[] { from, to, backup }) File.WriteAllText(file, file);
        string said = "it replaced it";
        using (new FileStream(backup, FileMode.Open, FileAccess.Read, FileShare.Read))
            try { File.Replace(from, to, backup); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { said = $"{exception.GetType().Name}, error {exception.HResult & 0xFFFF}"; }
        TestReport.Check(true, $"File.Replace onto a held backup name: {said}; the document is {(File.Exists(to) ? "there" : "gone")}");
        foreach (string file in new[] { from, to, backup }) File.Delete(file);
        if (OperatingSystem.IsWindows())
        {
            DocxSetAside.BeforeDeleteForTest = () => throw Error(32);
            Edit(document, null, "a ");
            DocxSetAside.BeforeDeleteForTest = null;
            bool isSaved = true;
            using (new FileStream(aside, FileMode.Open, FileAccess.Read, FileShare.Read))
                try { Edit(document, null, "b "); }
                catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { isSaved = false; }
            TestReport.Check(isSaved && FirstText(document).StartsWith("b a ", StringComparison.Ordinal) && beside().Length == 0, "a file really held under the first name: saved");
        }
    }

    /// <summary>A read-only document, and one another program saved between our last look and the swap.</summary>
    private static void NotOursToReplace(Func<string, string> at, Func<string[]> beside)
    {
        string locked = at("read-only");
        byte[] before = File.ReadAllBytes(locked);
        File.SetAttributes(locked, FileAttributes.ReadOnly);
        bool isRefused = false;
        try { Edit(locked, null, "never "); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { isRefused = true; }
        TestReport.Check(isRefused && File.ReadAllBytes(locked).SequenceEqual(before) && beside().Length == 0, "a read-only document is refused by moves too, nothing moved");
        File.SetAttributes(locked, FileAttributes.Normal);

        foreach (bool byMoves in new[] { true, false })
        {
            string document = at("others-" + byMoves);
            byte[] others = [.. File.ReadAllBytes(document), 0];
            DocxPackageSave.ReplaceForTest = (made, replaced, name) =>
            {
                File.WriteAllBytes(replaced, others);
                if (byMoves) throw Error(50);
                File.Replace(made, replaced, name);
            };
            Edit(document, null, "ours ");
            DocxPackageSave.ReplaceForTest = NoReplace;
            TestReport.Check(FirstText(document) == "ours first" && beside() is [{ } kept] && DocxSetAside.IsKept(kept) && File.ReadAllBytes(kept).SequenceEqual(others),
                             $"another program saved just before the swap (by moves: {byMoves}): its version is kept beside: " + string.Join(", ", beside().Select(Path.GetFileName)));
            foreach (string file in beside()) File.Delete(file);
        }
    }

    /// <summary>The documents moved to another folder: the files beside those that moved or are missing go along, as a whole.</summary>
    private static void Moved(string folder, string journals, Func<string, string> at, Func<string[]> beside)
    {
        string missing = at("move-missing"), stays = at("move-stays"), target = folder + "-moved";
        if (Directory.Exists(target)) Directory.Delete(target, true);
        Kill(missing, journals, "aside");
        Kill(stays, journals, "in");
        string[] ofStaying = DocxSetAside.FilesOf(stays);
        Directory.CreateDirectory(target);
        List<string> left = DocxSetAside.MoveAll(folder, target);
        string there = Path.Combine(target, "move-missing.docx");
        TestReport.Check(left.Count == 0 && Comes(there) && FirstText(there) == "first", "moved without its document, which a save cut short took away: it comes back in the new folder");
        TestReport.Check(ofStaying.Length == 1 && ofStaying.All(File.Exists), "beside a document that stayed, its files stay");
        Directory.Delete(target, true);
        foreach (string file in beside()) File.Delete(file);
    }

    private static bool Comes(string path)
    {
        try { Open(path).Dispose(); return true; }
        catch (FileNotFoundException) { return false; }
    }

    private static void NoReplace(string made, string replaced, string? name) => throw Error(50);

    private static IOException Error(int number) => new($"Test: error {number}.", unchecked((int)0x80070000 | number));

    /// <summary>As ReplaceFileW's page says it leaves the files; "original gone": what 1176 means when no name was given for the original.</summary>
    private static void FailAs(string way, string made, string replaced, string? name)
    {
        if (way == "1176 original gone" || way == "1176" && name is null) File.Delete(replaced);
        else if (way == "1177") File.Move(replaced, name ?? replaced + ".somewhere");
        throw Error(int.Parse(way.Split(' ')[0]));
    }

    /// <summary>Edits and saves <paramref name="path"/>, ending the process at <paramref name="step"/> of the swap ("-replace": by File.Replace itself).</summary>
    public static void RunChild(string path, string journals, string step)
    {
        if (!step.EndsWith("-replace", StringComparison.Ordinal)) DocxPackageSave.ReplaceForTest = NoReplace;
        if (step == "before") DocxPackageSave.ReplaceForTest = (_, _, _) => { Process.GetCurrentProcess().Kill(); Thread.Sleep(Timeout.Infinite); };
        step = step.Split('-')[0];
        DocxPackageSave.SwapStepForTest = at => { if (at != step) return; Process.GetCurrentProcess().Kill(); Thread.Sleep(Timeout.Infinite); };
        Edit(path, journals, "edited ");
    }

    private static void Kill(string path, string journals, string step)
    {
        string self = Environment.ProcessPath!;
        var start = new ProcessStartInfo(self) { UseShellExecute = false };
        if (Path.GetFileNameWithoutExtension(self).Equals("dotnet", StringComparison.OrdinalIgnoreCase)) start.ArgumentList.Add(typeof(DocxSwapCrashTest).Assembly.Location);
        foreach (string argument in new[] { "--swap-crash-child", path, journals, step }) start.ArgumentList.Add(argument);
        using Process child = Process.Start(start)!;
        child.WaitForExit();
    }

    private static void Edit(string path, string? journals, string typed)
    {
        using DocxWindowedDocument document = Open(path);
        if (journals is not null) document.AttachJournal(journals);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, typed));
        if (journals is not null) document.KeepOriginal();
        document.SaveEdits();
    }

    private static string FirstText(string path)
    {
        using DocxWindowedDocument document = Open(path);
        return document.ParagraphText(0);
    }

    private static DocxWindowedDocument Open(string path)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static void WritePackage(string path)
    {
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string name, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/document.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {Word}><w:body><w:p><w:r><w:t>first</w:t></w:r></w:p><w:p><w:r><w:t>second</w:t></w:r></w:p></w:body></w:document>");
    }
}
