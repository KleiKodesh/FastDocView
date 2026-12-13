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
            Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
            Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            var body = new System.Text.StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>");
            for (int i = 0; i < paragraphs; i++)
                body.Append("<w:p><w:r><w:t xml:space=\"preserve\">Paragraph ").Append(i).Append(" with some ordinary text to type in and edit.</w:t></w:r></w:p>");
            body.Append("<w:sectPr/></w:body></w:document>");
            Entry("word/document.xml", body.ToString());
        }
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        var results = new List<(string, double)>();
        double Time(string what, Action action)
        {
            var watch = Stopwatch.StartNew();
            action();
            double ms = watch.Elapsed.TotalMilliseconds;
            results.Add((what, ms));
            Console.WriteLine($"   {what,-40} {ms,10:F2}");
            return ms;
        }
        string journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            Time("open + full scan", () => document.ScanAhead(int.MaxValue));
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
            double undo = Time("undo typing", () => document.Undo());
            double redo = Time("redo typing", () => document.Redo());
            Time("Enter (split), middle", () => document.ApplyParagraphEdit(n / 2, new DocxParagraphSplit(0, 3)));
            Time("Backspace join, middle", () => document.ApplyParagraphEdit(n / 2, new DocxParagraphJoinNext()));
            Time("undo join", () => document.Undo());
            string[] pasted = Enumerable.Range(0, 10000).Select(i => "pasted line " + i + " of about a hundred bytes of ordinary text for the stress run here").ToArray();
            Time("paste 10k lines (~1 MB), middle", () => document.ApplyParagraphEdit(n / 2, new DocxParagraphReplaceRange(0, n / 2, 0, pasted)));
            Time("undo paste", () => document.Undo());
            Time("select-all bold", () => document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, document.BlockCount - 2, 1, new DocxRunFormat(Bold: true))));
            Time("undo bold", () => document.Undo());
            int last = document.BlockCount - 2;
            Time("select-all delete", () => document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, last, document.ParagraphText(last).Length, [""])));
            Time("undo select-all delete", () => document.Undo());
            for (int i = 0; i < 1000; i++) document.ApplyParagraphEdit(3, new DocxParagraphReplaceText(0, 0, "k", ContinuesUndoStep: true));
            long journal = Directory.GetFiles(journals, "*", SearchOption.AllDirectories).Sum(f => new FileInfo(f).Length);
            results.Add(("journal KB after ~1100 typing edits", journal / 1024.0));
            Time("save", () => document.SaveEdits());
            foreach ((string what, double value) in results) Console.WriteLine($"   {what,-40} {value,10:F2}");
            TestReport.Check(undo < Math.Max(5, typing * 10) && redo < Math.Max(5, typing * 10),
                             $"undo / redo of typing local (undo {undo:F1} ms, redo {redo:F1} ms, typing {typing:F2} ms)");
        }
        CheckShiftedUndoRedo(path, policy);
    }

    /// <summary>After typing, undo and redo (the index shifted, not scanned) every block reads as a fresh scan of the saved file finds it.</summary>
    private static void CheckShiftedUndoRedo(string path, WordIndexPolicy policy)
    {
        string[] xml;
        int[] lengths;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            for (int i = 0; i < 5; i++) document.ApplyParagraphEdit(7, new DocxParagraphReplaceText(i, 0, "typed", ContinuesUndoStep: i > 0));
            document.ApplyParagraphEdit(3, new DocxParagraphReplaceText(0, 4, ""));
            document.Undo();
            document.Undo();
            document.Redo();
            int count = document.BlockCount;
            xml = Enumerable.Range(0, count).Select(document.BlockXml).ToArray();
            lengths = Enumerable.Range(0, count).Select(document.EstimatedTextLength).ToArray();
            document.SaveEdits();
        }
        using DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy);
        reopened.ScanAhead(int.MaxValue);
        int blocks = reopened.BlockCount;
        TestReport.Check(blocks == xml.Length && Enumerable.Range(0, blocks).All(b => reopened.BlockXml(b) == xml[b])
                         && Enumerable.Range(0, blocks).Select(reopened.EstimatedTextLength).SequenceEqual(lengths),
                         "undo / redo of typing: every block and text length as a fresh scan finds them");
    }
}
