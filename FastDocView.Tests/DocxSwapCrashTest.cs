using System.Diagnostics;
using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The program ending inside a save's swap on a volume without File.Replace (FAT, exFAT, some network drives; forced here): a real
/// process that kills itself between the two moves, or after them. The original must come back under its name with the journal's edits,
/// whatever other documents of the folder are saved in between.
/// </summary>
public static class DocxSwapCrashTest
{
    private const string Word = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("Docx save without File.Replace: the program ends inside the swap");
        string folder = Path.Combine(TestReport.OutputDirectory, "swap-crash"), journals = Path.Combine(folder, "journals");
        if (Directory.Exists(folder)) Directory.Delete(folder, true);
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "document.docx"), other = Path.Combine(folder, "other.docx");
        string longName = Path.Combine(folder, new string('n', 235) + ".docx");
        foreach (string made in new[] { path, other, longName })
        {
            WritePackage(made);
            File.SetLastWriteTimeUtc(made, DateTime.UtcNow.AddDays(-2));       // as most documents: older than the temp files' hour
        }
        byte[] original = File.ReadAllBytes(path);
        string[] Beside() => Directory.GetFiles(folder).Select(file => Path.GetFileName(file)).Where(name => !name.EndsWith(".docx", StringComparison.Ordinal)).ToArray();
        DocxPackageSave.FailReplaceForTest = true;
        try
        {
            // a save that is not cut short leaves nothing, also under a name near the longest there is
            foreach (string saved in new[] { other, longName })
            {
                Edit(saved, null, "saved ");
                TestReport.Check(FirstText(saved) == "saved first" && Beside().Length == 0, $"saved by moves, nothing left beside ({Path.GetFileName(saved).Length} letters): " + string.Join(", ", Beside()));
            }

            // the document opened by someone else between the moves: put back there, so this save fails whole and the next one works
            bool failed = false;
            DocxPackageSave.SwapStepForTest = at => { if (at == "aside") DocxPackageSave.PutBackSetAside(other); };
            using (DocxWindowedDocument document = Open(other))
            {
                document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "met "));
                try { document.SaveEdits(); }
                catch (IOException) { failed = true; }
                DocxPackageSave.SwapStepForTest = null;
                TestReport.Check(failed && FirstText(other) == "saved first" && Beside().Length == 0, "put back while a save is between its moves: the save fails, the original stands, nothing beside: " + string.Join(", ", Beside()));
                if (failed) document.SaveEdits();
            }
            TestReport.Check(FirstText(other) == "met saved first", "and the next try saves");

            // a document whose name begins with this one's does not get its original
            string longer = path + ".more.docx";
            File.WriteAllBytes(longer + ".1-2" + DocxPackageSave.SetAsideExtension, original);
            TestReport.Check(!DocxPackageSave.PutBackSetAside(Path.Combine(folder, "missing.docx")) && !DocxPackageSave.PutBackSetAside(path), "nothing put back for a document that is there, or that none was set aside for");
            File.Move(path, path + ".kept");
            TestReport.Check(!DocxPackageSave.PutBackSetAside(path) && DocxPackageSave.PutBackSetAside(longer), "a longer name's original is not taken for this one's");
            File.Move(path + ".kept", path);
            File.Delete(longer);

            // between the moves: no file under the document's name
            Kill(path, journals, "aside");
            TestReport.Check(!File.Exists(path) && Beside().Length == 2, "ended between the moves: no document, the original and the new file beside: " + string.Join(", ", Beside()));
            Edit(other, null, "again ");
            bool isBack = true;
            try { using DocxWindowedDocument opened = Open(path); }
            catch (FileNotFoundException) { isBack = false; }
            TestReport.Check(isBack && File.ReadAllBytes(path).SequenceEqual(original), "another document saved, then this one opened: the original is back, byte for byte");
            if (!isBack) return;
            using (DocxWindowedDocument document = Open(path))
            {
                TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.ParagraphText(0) == "edited first", "its edits come back from the journal");
                document.SaveEdits();
            }
            TestReport.Check(FirstText(path) == "edited first" && !Beside().Any(name => name.EndsWith(DocxPackageSave.SetAsideExtension, StringComparison.Ordinal)), "and are saved");

            // after them: the new file is there, the original still beside
            Kill(path, journals, "in");
            int asideCount = Beside().Count(name => name.EndsWith(DocxPackageSave.SetAsideExtension, StringComparison.Ordinal));
            TestReport.Check(asideCount == 1, "ended after the moves: the original still beside");
            TestReport.Check(FirstText(path) == "edited edited first" && !Beside().Any(name => name.EndsWith(DocxPackageSave.SetAsideExtension, StringComparison.Ordinal)), "the new document opens, and the replaced original goes");
            Edit(path, null, "more ");
            TestReport.Check(FirstText(path) == "more edited edited first", "and it is saved again");

            // one set aside for another file than the one there may be the only copy: kept
            string foreign = path + ".1-2" + DocxPackageSave.SetAsideExtension;
            File.WriteAllBytes(foreign, original);
            Edit(path, null, "x");
            TestReport.Check(File.Exists(foreign), "an original set aside for another file is never deleted");
        }
        finally { DocxPackageSave.FailReplaceForTest = false; DocxPackageSave.SwapStepForTest = null; }
    }

    /// <summary>Edits and saves <paramref name="path"/>, ending the process at <paramref name="step"/> of the swap.</summary>
    public static void RunChild(string path, string journals, string step)
    {
        DocxPackageSave.FailReplaceForTest = true;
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
