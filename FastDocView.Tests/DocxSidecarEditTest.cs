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
            // run edits first (held as block overlays until the first paragraph edit takes them into the edited body)
            for (int k = 0; k < 3; k++)
            {
                int p = random.Next(model.Count);
                document.ApplyEdit(Block(p), new DocxRunInsertText(0, 0, "run"));
                model[p] = "run" + model[p];
            }
            TestReport.Check(!document.HasLiveBodyForTest, "run edits of a big document stay block overlays");
            history.Clear();      // the overlays become one undo step a block when taken over: not undone here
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
            Console.WriteLine($"   {string.Join(", ", counts.OrderBy(c => c.Key).Select(c => $"{c.Key} {c.Value}"))} in {watch.Elapsed.TotalSeconds:F1} s; whole rescans {DocxWindowedDocument.WholeRescansForTest - rescansBefore}");
            TestReport.Check(problems == 0, $"after every edit: the block count and the paragraphs around it as the model's ({problems} differ)");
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
