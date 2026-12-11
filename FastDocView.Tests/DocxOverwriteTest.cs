using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using FastDocView;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// "Keep my version" over a file another program saved meanwhile (docs/EDITING-PLAN.md step 6): the plain save is
/// refused (<see cref="WordDocumentSourceChangedException"/>); the overwrite goes through when what the body refers to
/// is still defined (a program rewrote the styles part, as Word does on every save) and is refused
/// (<see cref="DocxOverwriteRefusedException"/>) when a style the body uses is gone. <see cref="RunWithWord"/> is the
/// same with real Word saving the file in between (GitHub Actions docx-package-save.yml, --word-conflict).
/// </summary>
internal static class DocxOverwriteTest
{
    private const string MarkerMine = "FDV-MINE-v1";

    public static void Run()
    {
        TestReport.Step("Docx overwrite: keep this version over a file changed outside, refused when its references are gone");
        string? source = Source();
        if (source is null) { TestReport.Check(false, "fields-v1.docx present"); return; }
        string folder = Folder();

        string kept = Edited(source, folder, "overwrite-kept-v1.docx", out DocxWindowedDocument document);
        using (document)
        {
            RewriteStyles(kept, styles => styles.Replace("</w:styles>", "<!-- rewritten by another program --></w:styles>"));
            TestReport.Check(Throws<WordDocumentSourceChangedException>(() => document.SaveEdits()), "a plain save over a changed file is refused");
            document.SaveEdits(overwriteChangedFile: true);
        }
        TestReport.Check(TextOf(kept).Contains(MarkerMine), "the overwrite keeps this version when the styles part was only rewritten");

        string styled = Path.Combine(Path.GetDirectoryName(Path.GetDirectoryName(source))!, "word-script", "body-script-v1.docx");
        if (!File.Exists(styled)) { TestReport.Check(false, "body-script-v1.docx present"); return; }
        string refused = Edited(styled, folder, "overwrite-refused-v1.docx", out document);
        using (document)
        {
            string? used = UsedStyle(refused);
            TestReport.Check(used is not null, "the document uses a style");
            if (used is null) return;
            RewriteStyles(refused, styles => styles.Replace($"w:styleId=\"{used}\"", "w:styleId=\"FdvGone\""));
            TestReport.Check(Throws<DocxOverwriteRefusedException>(() => document.SaveEdits(overwriteChangedFile: true)),
                             "the overwrite is refused when a style the body uses is gone");
            TestReport.Check(document.HasEdits, "a refused overwrite keeps the edits");
        }
    }

    /// <summary>
    /// --word-conflict &lt;folder&gt;: edits a copy, writes "ready", waits for "word-saved" (Word changed and saved the
    /// file), then saves: the plain save must be refused and the overwrite go through. The workflow checks the result in Word.
    /// </summary>
    public static void RunWithWord(string folder)
    {
        TestReport.Step("Docx overwrite with real Word: Word saves the file while this copy holds an edit");
        string? source = Source();
        if (source is null) { TestReport.Check(false, "fields-v1.docx present"); return; }
        Directory.CreateDirectory(folder);
        string ready = Path.Combine(folder, "ready"), saved = Path.Combine(folder, "word-saved");
        File.Delete(ready);
        File.Delete(saved);
        string path = Edited(source, folder, "word-conflict-v1.docx", out DocxWindowedDocument document);
        using (document)
        {
            File.WriteAllText(ready, path);
            DateTime until = DateTime.UtcNow.AddMinutes(15);
            while (!File.Exists(saved) && DateTime.UtcNow < until) Thread.Sleep(500);
            TestReport.Check(File.Exists(saved), "Word saved the file");
            TestReport.Check(Throws<WordDocumentSourceChangedException>(() => document.SaveEdits()), "a plain save over Word's save is refused");
            try
            {
                document.SaveEdits(overwriteChangedFile: true);
                TestReport.Check(true, "keep this version over Word's save");
            }
            catch (DocxOverwriteRefusedException exception) { TestReport.Check(false, "keep this version over Word's save: " + exception.Message); }
        }
        TestReport.Check(TextOf(path).Contains(MarkerMine), "the file holds this version's edit");
    }

    private static string? Source()
    {
        string root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
        string source = Path.Combine(root, "test-data", "word-fields", "fields-v1.docx");
        return File.Exists(source) ? source : null;
    }

    private static string Folder()
    {
        string root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
        string folder = Path.Combine(root, "TestOutput", "package-save");
        Directory.CreateDirectory(folder);
        return folder;
    }

    /// <summary>A copy of <paramref name="source"/> opened for editing, its first long paragraph starting with the marker.</summary>
    private static string Edited(string source, string folder, string name, out DocxWindowedDocument document)
    {
        string path = Path.Combine(folder, name);
        File.Copy(source, path, overwrite: true);
        string journals = Path.Combine(folder, Path.GetFileNameWithoutExtension(name) + "-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        document.AttachJournal(journals);
        for (int block = 0; block < document.BlockCount; block++)
        {
            try
            {
                if (document.ParagraphText(block).Length < 5) continue;
                document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, MarkerMine));
                return path;
            }
            catch (DocxEditRefusedException) { }        // a paragraph not edited here (a field, a list label): the next
        }
        throw new InvalidOperationException("No editable paragraph in " + name);
    }

    /// <summary>Another program saves the package with its styles part changed (a later write time too).</summary>
    private static void RewriteStyles(string path, Func<string, string> change)
    {
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            ZipArchiveEntry entry = zip.GetEntry("word/styles.xml")!;
            string styles;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8)) styles = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("word/styles.xml").Open(), new UTF8Encoding(false));
            writer.Write(change(styles));
        }
        File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddSeconds(5));
    }

    private static string? UsedStyle(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry("word/document.xml")!.Open(), Encoding.UTF8);
        Match match = Regex.Match(reader.ReadToEnd(), @"<w:pStyle\b[^>]*?\bw:val=""([^""]+)""");
        return match.Success ? match.Groups[1].Value : null;
    }

    private static string TextOf(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry("word/document.xml")!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    private static bool Throws<T>(Action action) where T : Exception
    {
        try { action(); return false; }
        catch (T) { return true; }
    }
}
