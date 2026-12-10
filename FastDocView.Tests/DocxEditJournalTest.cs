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
        TestReport.Check(DocxEditJournal.PathFor(journals, path) != DocxEditJournal.PathFor(journals, path + "x")
                         && DocxEditJournal.PathFor(journals, path) == DocxEditJournal.PathFor(journals, path.ToUpperInvariant()),
                         "one journal per document path (case-insensitive)");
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
