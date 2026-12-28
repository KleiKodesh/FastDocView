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
        string[] Beside() => Directory.GetFiles(folder).Where(file => (!file.EndsWith(".docx", StringComparison.Ordinal) || DocxSetAside.IsKept(file)) && !file.EndsWith(".fdvlock", StringComparison.Ordinal)).ToArray();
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

            // somebody puts a file under the name between the moves: this save fails whole, told as in use, and the next one works
            int failed = 0;
            DocxPackageSave.SwapStepForTest = at => { if (at == "aside") File.Move(DocxSetAside.OriginalPathFor(other), other); };
            using (DocxWindowedDocument document = Open(other))
            {
                document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "met "));
                try { document.SaveEdits(); }
                catch (IOException exception) { failed = exception.HResult & 0xFFFF; }
                DocxPackageSave.SwapStepForTest = null;
                TestReport.Check(failed == 32 && FirstText(other) == "twice saved first" && Beside().Length == 0, $"put back while a save is between its moves: to be tried again (error {failed}), the original stands, nothing beside: " + Told());
                if (failed != 0) document.SaveEdits();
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
            string madeLeft = left2.Single(file => file.EndsWith(".tmp", StringComparison.Ordinal));
            DateTime madeAt = File.GetLastWriteTimeUtc(madeLeft);
            File.SetLastWriteTimeUtc(madeLeft, madeAt.AddHours(-2));
            Edit(other, null, "again ");
            TestReport.Check(left2.All(File.Exists), "another document saved two hours later: both are still there");
            File.SetLastWriteTimeUtc(madeLeft, madeAt);      // its own time again: by it the journal knows its new version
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
            StaleNewVersions(folder, journals, At, Beside);
            NewVersionNotMadeAgain(folder, journals, At, Beside);
            AmongPrograms(journals, At, Beside);
            Gates(At, Beside);
            DocxEditJournalTest.OtherVersionsJournal(At("versions"), folder);      // the application updated after a crash: the old version's edits are not lost
        }
        finally { DocxPackageSave.ReplaceForTest = null; DocxPackageSave.SwapStepForTest = null; DocxSetAside.BeforeDeleteForTest = null; DocxSetAside.BeforeMoveForTest = null; }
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
                TestReport.Check(DocxSetAside.KeptFilesOf(document) is [{ } kept] && beside().Length == 1 && File.ReadAllBytes(kept).SequenceEqual(before), "its older version is kept under another name: " + Told());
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
        TestReport.Check(!Comes(swept) && DocxSetAside.KeptFilesOf(swept) is [{ } rest] && File.ReadAllBytes(rest).SequenceEqual(first), "its new version swept by another program: the original is kept: " + Told());
        foreach (string file in beside()) File.Delete(file);
    }

    /// <summary>The first name for the original is taken by a held file: the save goes on with the next; all taken: an error that is tried again.</summary>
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
            string last = aside.Replace(".fdvold", ".3.fdvold");
            Directory.CreateDirectory(Path.Combine(last, "x"));
            int error = 0;
            string text = FirstText(document);
            try { Edit(document, null, "never "); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { error = exception.HResult & 0xFFFF; }
            TestReport.Check(error == 32 && FirstText(document) == text && beside().Length == 0, $"the last name held: told as in use, to be tried again (error {error})");
            Directory.Delete(aside, true);
            Directory.Delete(last, true);
        }
        DocxPackageSave.ReplaceForTest = NoReplace;

        // the one held was restored from a backup since and is the later written: the original of the save cut short is the higher name's
        string chosen = at("restored"), heldAside = DocxSetAside.OriginalPathFor(chosen), realAside = heldAside.Replace(".fdvold", ".2.fdvold");
        File.WriteAllText(heldAside, "an original of long ago");
        File.Move(chosen, realAside);
        File.WriteAllText(DocxSetAside.TempPathFor(chosen), "the new version");
        TestReport.Check(DocxSetAside.PutBack(chosen) && FirstText(chosen) == "first", "of two originals the one of the last save is put back, whatever their times");
        foreach (string file in beside()) File.Delete(file);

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

        // put back in the old folder between the look and the move
        string back = at("move-back");
        Kill(back, Path.Combine(journals, "move-back"), "aside");
        Directory.CreateDirectory(target);
        DocxSetAside.BeforeMoveForTest = _ => DocxSetAside.PutBack(back);
        left = DocxSetAside.MoveAll(folder, target);
        DocxSetAside.BeforeMoveForTest = null;
        TestReport.Check(left.Count == 0 && File.Exists(back) && DocxSetAside.FilesOf(back).Length == 1 && Directory.GetFiles(target).Length == 0,
                         $"put back before its files moved: they stay with it ({left.Count} could not be moved)");
        Directory.Delete(target, true);
        foreach (string file in beside()) File.Delete(file);
    }

    /// <summary>New versions of saves that ended badly before the last one; and one another program is writing.</summary>
    private static void StaleNewVersions(string folder, string journals, Func<string, string> at, Func<string[]> beside)
    {
        string document = at("stale");
        Kill(document, Path.Combine(journals, "stale-1"), "before");
        Kill(document, Path.Combine(journals, "stale-2"), "in");
        File.Delete(document);
        TestReport.Check(!Comes(document), "a save broken off while writing, then one broken off after the swap, then deleted: it does not come back");
        foreach (string file in beside()) File.Delete(file);

        string busy = at("written-elsewhere"), theirs = DocxSetAside.TempPathFor(busy);
        using (var writer = new FileStream(theirs, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))      // as DocxPackageSave.Save opens it
        {
            writer.WriteByte(1);
            writer.Flush();
            Edit(busy, null, "ours ");
            TestReport.Check(FirstText(busy) == "ours first" && File.Exists(theirs), "a new version another program is writing is not swept");
        }
        Edit(busy, null, "more ");
        TestReport.Check(!File.Exists(theirs) && beside().Length == 0, "once nobody holds it, it is");

        // the disk goes away between the moves and comes back: the document that holds the edits saves them, with no opening between
        string network = at("network");
        using (DocxWindowedDocument open = Open(network))
        {
            open.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "held "));
            DocxPackageSave.SwapStepForTest = step => { if (step == "aside") throw Error(59); };
            string told = "";
            try { open.SaveEdits(); }
            catch (IOException) { told = "failed"; }
            DocxPackageSave.SwapStepForTest = null;
            bool isMissing = !File.Exists(network);
            try { open.SaveEdits(); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { told += ", again: " + exception.GetType().Name; }
            TestReport.Check(isMissing && told == "failed" && Comes(network) && FirstText(network) == "held first" && beside().Length == 0, "a save after one that lost its disk halfway: saved, nothing beside (" + told + ")");
        }
        foreach (string file in beside()) File.Delete(file);

        // ReplaceFileW does not work here, and the user deletes the document at that moment
        string gone = at("gone-at-once");
        DocxPackageSave.ReplaceForTest = (_, replaced, _) => { File.Delete(replaced); throw Error(50); };
        string saved = "";
        try { Edit(gone, null, "late "); }
        catch (IOException exception) { saved = exception.GetType().Name; }
        TestReport.Check(saved == "FileNotFoundException" && !Comes(gone) && beside().Length == 0, "deleted as the swap was refused: it does not come back (" + saved + ")");
        foreach (string file in beside()) File.Delete(file);

        string held = at("held-1175");
        DocxPackageSave.ReplaceForTest = (_, _, _) => throw Error(1175);
        int error = 0;
        try { Edit(held, null, "never "); }
        catch (IOException exception) { error = exception.HResult & 0xFFFF; }
        DocxPackageSave.ReplaceForTest = NoReplace;
        TestReport.Check(error == 32 && FirstText(held) == "first" && beside().Length == 0, $"error 1175, the document could not be taken away: to be tried again (error {error})");
    }

    /// <summary>The original put back, its edits not made again: the whole new version is a document of its own beside it, whatever saves come after.</summary>
    private static void NewVersionNotMadeAgain(string folder, string journals, Func<string, string> at, Func<string[]> beside)
    {
        foreach (string way in new[] { "fits", "of another version", "lost in a power cut" })
        {
            string document = at("due-" + way.Replace(' ', '-')), own = Path.Combine(journals, "due"), journal = DocxEditJournal.PathFor(own, document);
            Kill(document, own, "aside");
            if (way == "of another version") DocxEditJournalTest.MakeOfVersion(journal, 1);
            else if (way != "fits") File.Delete(journal);
            using (DocxWindowedDocument open = Open(document))
            {
                DocxEditJournalState state = open.AttachJournal(own);
                TestReport.Check((state == DocxEditJournalState.Recoverable) == (way == "fits"), $"a save cut short, its journal {way}: {state}");
                open.DiscardJournal();
            }
            Edit(document, null, "later ");
            string[] kept = DocxSetAside.KeptFilesOf(document);
            string text = "";
            try { if (kept.Length == 1) text = FirstText(kept[0]); }
            catch (Exception exception) { text = exception.GetType().Name; }
            TestReport.Check(way == "fits" ? kept.Length == 0 : text == "edited first" && Path.GetExtension(kept[0]) == ".docx",
                             $"its new version {(way == "fits" ? "is not needed" : "is kept as a document")}: {string.Join(", ", kept.Select(Path.GetFileName))} {text}");
            foreach (string file in beside()) File.Delete(file);
        }

        // the journal's last record cut off by a power cut: what came after it cannot be told, so the new version is no less needed
        string torn = at("due-torn"), itsJournals = Path.Combine(journals, "due");
        Kill(torn, itsJournals, "aside");
        using (FileStream tail = File.Open(DocxEditJournal.PathFor(itsJournals, torn), FileMode.Append)) tail.Write([1, 2, 3, 4, 5], 0, 5);
        using (DocxWindowedDocument open = Open(torn))
        {
            DocxEditJournalState state = open.AttachJournal(itsJournals);
            TestReport.Check(state == DocxEditJournalState.Recoverable && open.ParagraphText(0) == "edited first" && KeptText(torn) == "edited first", "a journal cut short: its edits made again, the new version kept all the same: " + KeptText(torn));
            open.DiscardJournal();
        }
        foreach (string file in beside()) File.Delete(file);

        // two programs have the document open: the save of one is cut short, the other saves its own edits
        string shared = at("due-of-another-program");
        using (DocxWindowedDocument open = Open(shared))
        {
            open.AttachJournal(Path.Combine(journals, "other-program"));
            open.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "mine "));
            Kill(shared, itsJournals, "aside");
            open.SaveEdits();
        }
        TestReport.Check(FirstText(shared) == "mine first" && KeptText(shared) == "edited first", "another program's new version is kept, not taken for this one's: " + KeptText(shared));
        foreach (string file in beside()) File.Delete(file);

        // the disk refuses the journal, again and again: the saves go on
        string refused = at("journal-refused");
        using (DocxWindowedDocument open = Open(refused))
        {
            open.AttachJournal(itsJournals);
            open.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "held "));
            open.JournalForTest!.BeforeDiskFlushForTest = Refuse;
            bool told = false;
            try { open.FlushJournalToDisk(); }
            catch (IOException) { told = true; }
            open.SaveEdits();
            TestReport.Check(told && FirstText(refused) == "held first" && beside().Length == 0, "a journal the disk refuses: saved all the same, nothing left beside");
        }
        Edit(refused, itsJournals, "again ", isRefused: true);
        TestReport.Check(FirstText(refused) == "again held first" && beside().Length == 0, "and the next save too");
        Kill(refused, itsJournals, "aside-refused");
        using (DocxWindowedDocument open = Open(refused))
        {
            open.AttachJournal(itsJournals);
            TestReport.Check(KeptText(refused) == "edited again held first", "one of them cut short: its new version is kept, also with the edits in the journal: " + KeptText(refused));
            open.DiscardJournal();
        }
        foreach (string file in beside()) File.Delete(file);

        // the disk comes back: the journal is opened again and goes on with the records it has
        string back = at("journal-back");
        using (DocxWindowedDocument open = Open(back))
        {
            open.AttachJournal(itsJournals);
            open.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "one "));
            open.JournalForTest!.BeforeDiskFlushForTest = Refuse;
            foreach (int _ in new[] { 1, 2 })
                try { open.FlushJournalToDisk(); }
                catch (IOException) { }
            open.JournalForTest!.BeforeDiskFlushForTest = null;
            open.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "two "));
            open.FlushJournalToDisk();
        }
        using (DocxWindowedDocument open = Open(back))
        {
            DocxEditJournalState state = open.AttachJournal(itsJournals);
            TestReport.Check(state == DocxEditJournalState.Recoverable && open.ParagraphText(0) == "two one first", $"the disk is back: the journal goes on, both edits come back ({state}, {open.ParagraphText(0)})");
            open.DiscardJournal();
        }

        // the disk comes back without the records: no edit goes in that the journal would not have, until a save
        string without = at("journal-without");
        using (DocxWindowedDocument open = Open(without))
        {
            open.AttachJournal(itsJournals);
            open.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "one "));
            DocxEditJournal journal = open.JournalForTest!;
            journal.BeforeOpenAgainForTest = () => { using FileStream cut = File.Open(journal.JournalPath, FileMode.Open); cut.SetLength(cut.Length - 3); };
            journal.BeforeDiskFlushForTest = Refuse;
            try { open.FlushJournalToDisk(); }
            catch (IOException) { }
            journal.BeforeDiskFlushForTest = null;
            bool isEditRefused = false;
            try { open.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "two ")); }
            catch (IOException) { isEditRefused = true; }
            journal.BeforeOpenAgainForTest = null;
            open.SaveEdits();
            TestReport.Check(isEditRefused && FirstText(without) == "one first" && beside().Length == 0, "the disk is back without the last record: the next edit is refused, the save has all that is held");
        }

        // the same with nothing unsaved (undone since): the journal begins anew, the next edit and the redo go in and come back
        string anew = at("journal-anew");
        using (DocxWindowedDocument open = Open(anew))
        {
            open.AttachJournal(itsJournals);
            open.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "one "));
            open.Undo();
            DocxEditJournal journal = open.JournalForTest!;
            journal.BeforeOpenAgainForTest = () => { using FileStream cut = File.Open(journal.JournalPath, FileMode.Open); cut.SetLength(cut.Length - 3); };
            journal.BeforeDiskFlushForTest = Refuse;
            try { open.FlushJournalToDisk(); }
            catch (IOException) { }
            journal.BeforeDiskFlushForTest = null;
            open.Redo();      // (the journal opens its file again here, and finds it cut)
            journal.BeforeOpenAgainForTest = null;
            open.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "two "));
            open.FlushJournalToDisk();
        }
        using (DocxWindowedDocument open = Open(anew))
        {
            open.AttachJournal(itsJournals);
            TestReport.Check(open.ParagraphText(0) == "two one first", "a journal lost with nothing unsaved begins anew: " + open.ParagraphText(0));
            open.DiscardJournal();
        }

        // a save cut short, its document still open, and the next save fails too: the first one's new version is there until one stands
        string twice = at("cut-short-twice");
        using (DocxWindowedDocument open = Open(twice))
        {
            open.AttachJournal(itsJournals);
            open.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "held "));
            DocxPackageSave.ReplaceForTest = (_, replaced, name) => { File.Move(replaced, name); throw Error(1177); };
            DocxPackageSave.SwapStepForTest = step => { if (step == "aside") throw Error(64); };
            try { open.SaveEdits(); }
            catch (IOException) { }
            DocxPackageSave.ReplaceForTest = (_, _, _) => throw Error(1175);
            DocxPackageSave.SwapStepForTest = null;
            int refusedAs = 0;
            try { open.SaveEdits(); }
            catch (IOException exception) { refusedAs = exception.HResult & 0xFFFF; }
            int left = beside().Length;
            DocxPackageSave.ReplaceForTest = NoReplace;
            open.SaveEdits();
            TestReport.Check(refusedAs == 32 && left == 1 && FirstText(twice) == "held first" && beside().Length == 0, $"the new version of a save cut short stays until the next one stands (error {refusedAs}, {left} beside, then {beside().Length})");
        }

        // a copy closed for another one: only when what it holds is somewhere else
        string taken = at("taken-over");
        using (var documents = new WordWindowedDocumentSet(Path.Combine(folder, "indexes")))
        {
            string first = documents.Open(taken), second = documents.Open(taken);
            documents.Use(first, document =>
            {
                var docx = (DocxWindowedDocument)document;
                docx.ScanAhead(int.MaxValue);
                docx.AttachJournal(itsJournals);
                docx.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "only here "));
                return 0;
            });
            bool isTold = false;
            try { documents.CloseOtherEditingCopiesOf(second, _ => throw new IOException("nowhere to keep it")); }
            catch (IOException) { isTold = true; }
            TestReport.Check(isTold && documents.Use(first, document => ((DocxWindowedDocument)document).ParagraphText(0)) == "only here first", "a copy whose edits could not be kept is not closed for another one");
            TestReport.Check(documents.CloseOtherEditingCopiesOf(second, copy => copy.SaveEditsAsCopy(DocxSetAside.NewKeptPathFor(taken))) == 1 && KeptText(taken) == "only here first", "kept beside the document first, it is, and the host is told by the kept versions: " + KeptText(taken));
            documents.Use(second, document => { var docx = (DocxWindowedDocument)document; docx.AttachJournal(itsJournals); docx.DiscardJournal(); return 0; });
        }
        foreach (string file in beside()) File.Delete(file);
        string bare = DocxSetAside.NewKeptPathFor(taken, isTextOnly: true);
        File.Copy(taken, bare);
        TestReport.Check(DocxSetAside.KeptFilesOf(taken).SequenceEqual([bare]) && Path.GetFileName(bare).StartsWith("taken-over (text only) (kept "), "a kept version of the text alone says so in its name: " + Path.GetFileName(bare));
        File.Delete(bare);

        // the share goes away in the middle of ReplaceFileW, the original already under its other name, and comes back later: nobody deleted anything
        string dropped = at("share-dropped"), away = Path.Combine(folder, "away");
        Directory.CreateDirectory(away);
        DocxPackageSave.ReplaceForTest = (made, replaced, name) =>
        {
            File.Move(replaced, name);
            foreach (string file in new[] { made, name }) File.Move(file, Path.Combine(away, Path.GetFileName(file)));
            throw Error(64);
        };
        string dropError = "";
        try { Edit(dropped, itsJournals, "edited "); }
        catch (IOException exception) { dropError = exception.GetType().Name + " " + (exception.HResult & 0xFFFF); }
        DocxPackageSave.ReplaceForTest = NoReplace;
        foreach (string file in Directory.GetFiles(away)) File.Move(file, Path.Combine(folder, Path.GetFileName(file)));
        Directory.Delete(away);
        TestReport.Check(dropError == "IOException 64" && Comes(dropped) && FirstText(dropped) == "first" && beside().Length == 1, $"a share gone in the middle is no deletion: the original comes back, the new version is there ({dropError}, {beside().Length} beside)");
        using (DocxWindowedDocument open = Open(dropped))
        {
            open.AttachJournal(itsJournals);
            TestReport.Check(open.ParagraphText(0) == "edited first" && beside().Length == 0, "and its edits are made again, the new version not needed then");
            open.DiscardJournal();
        }

        // several at once, each under a name of its own
        string two = at("two-kept");
        for (int i = 0; i < 3; i++)
        {
            File.WriteAllText(DocxSetAside.OriginalPathFor(two), "version " + i);
            DocxSetAside.PutBack(two);
        }
        string[] all = DocxSetAside.KeptFilesOf(two);
        TestReport.Check(all.Select(File.ReadAllText).SequenceEqual(["version 2", "version 1", "version 0"]) && all.All(file => file.EndsWith(".docx", StringComparison.Ordinal)), "three kept in one second: all there, newest first");
        foreach (string file in beside()) File.Delete(file);
    }

    /// <summary>Another program opens the document while a save swaps it: it waits, neither puts anything back nor keeps the original.</summary>
    private static void AmongPrograms(string journals, Func<string, string> at, Func<string[]> beside)
    {
        foreach (string during in new[] { "aside", "in" })
        {
            string document = at("opened-" + during), ready = document + ".ready";
            Process? other = null;
            DocxPackageSave.SwapStepForTest = step =>
            {
                if (step != during) return;
                other = Child(document, journals, "open");
                for (int i = 0; i < 600 && !File.Exists(ready); i++) Thread.Sleep(50);
                Thread.Sleep(700);
            };
            string failure = "";
            try { Edit(document, null, "ours "); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { failure = exception.Message; }
            DocxPackageSave.SwapStepForTest = null;
            other!.WaitForExit();
            int code = other.ExitCode;
            other.Dispose();
            File.Delete(ready);
            TestReport.Check(failure.Length == 0 && code == 0 && FirstText(document) == "ours first" && beside().Length == 0,
                             $"opened by another program while a save has the original \"{during}\": saved, read there after it, nothing kept ({failure}, exit {code}): " + string.Join(", ", beside().Select(Path.GetFileName)));
            foreach (string file in beside()) File.Delete(file);
        }
    }

    /// <summary>One document's gate holds up no other's; a save that finds its document missing takes nothing of what lies beside.</summary>
    private static void Gates(Func<string, string> at, Func<string[]> beside)
    {
        string one = at("gate-one"), two = at("gate-two");
        bool others = false, same = true;
        DocxSetAside.InPlace(one, () =>
        {
            Task<bool> other = Task.Run(() => DocxSetAside.InPlace(two, () => true)), mine = Task.Run(() => DocxSetAside.InPlace(one, () => true));
            others = other.Wait(10000);
            same = mine.Wait(300);
            return true;
        });
        TestReport.Check(others && !same, "a document's gate holds up only that document");

        string missing = at("swap-while-missing"), aside = DocxSetAside.OriginalPathFor(missing), made = DocxSetAside.TempPathFor(missing);
        File.Move(missing, aside);
        File.WriteAllText(made, "new");
        int error = 0;
        bool isBegun = false;
        try { DocxSetAside.Swap(made, missing, (0, 0), () => { }, NoReplace, null, null, ref isBegun); }
        catch (IOException exception) { error = exception.HResult & 0xFFFF; }
        TestReport.Check(error == 32 && !isBegun && File.Exists(aside) && File.Exists(made) && beside().Length == 2, $"a swap whose document is missing touches nothing beside it (error {error})");
        foreach (string file in beside()) File.Delete(file);
    }

    private static string KeptText(string path) => string.Join(", ", DocxSetAside.KeptFilesOf(path).Select(FirstText));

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

    /// <summary>Edits and saves <paramref name="path"/>, ending the process at <paramref name="step"/> of the swap ("-replace": by File.Replace itself; "-refused": the disk refuses the journal).</summary>
    public static void RunChild(string path, string journals, string step)
    {
        if (step == "open")
        {
            File.WriteAllText(path + ".ready", "");
            Environment.Exit(FirstText(path) == "ours first" ? 0 : 2);
        }
        if (!step.EndsWith("-replace", StringComparison.Ordinal)) DocxPackageSave.ReplaceForTest = NoReplace;
        if (step == "before") DocxPackageSave.ReplaceForTest = (_, _, _) => { Process.GetCurrentProcess().Kill(); Thread.Sleep(Timeout.Infinite); };
        bool isRefused = step.EndsWith("-refused", StringComparison.Ordinal);
        step = step.Split('-')[0];
        DocxPackageSave.SwapStepForTest = at => { if (at != step) return; Process.GetCurrentProcess().Kill(); Thread.Sleep(Timeout.Infinite); };
        Edit(path, journals, "edited ", isRefused);
    }

    private static void Kill(string path, string journals, string step)
    {
        using Process child = Child(path, journals, step);
        child.WaitForExit();
    }

    private static Process Child(string path, string journals, string step)
    {
        string self = Environment.ProcessPath!;
        var start = new ProcessStartInfo(self) { UseShellExecute = false };
        if (Path.GetFileNameWithoutExtension(self).Equals("dotnet", StringComparison.OrdinalIgnoreCase)) start.ArgumentList.Add(typeof(DocxSwapCrashTest).Assembly.Location);
        foreach (string argument in new[] { "--swap-crash-child", path, journals, step }) start.ArgumentList.Add(argument);
        return Process.Start(start)!;
    }

    /// <summary>This program run once more with these arguments; its exit code (not 0: killed).</summary>
    internal static int RunSelf(params string[] arguments)
    {
        string self = Environment.ProcessPath!;
        var start = new ProcessStartInfo(self) { UseShellExecute = false };
        if (Path.GetFileNameWithoutExtension(self).Equals("dotnet", StringComparison.OrdinalIgnoreCase)) start.ArgumentList.Add(typeof(DocxSwapCrashTest).Assembly.Location);
        foreach (string argument in arguments) start.ArgumentList.Add(argument);
        using Process child = Process.Start(start)!;
        child.WaitForExit();
        return child.ExitCode;
    }

    private static void Refuse() => throw new IOException("Test: the disk refuses.");

    private static void Edit(string path, string? journals, string typed, bool isRefused = false)
    {
        using DocxWindowedDocument document = Open(path);
        if (journals is not null) document.AttachJournal(journals);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, typed));
        if (journals is not null) document.KeepOriginal();
        if (isRefused) document.JournalForTest!.BeforeDiskFlushForTest = Refuse;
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
