using System.IO.Compression;
using System.Text;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Step 2 of editing (docs/EDITING-PLAN.md): run edits on one paragraph's XML (<see cref="DocxRunEditor"/>) and
/// the document's edit session (apply, render, undo / redo, save, reopen). The unit part works on hand-written
/// paragraphs; the end-to-end part on a copy of a Word-saved .docx, writing TestOutput/package-save/edit-v1.docx
/// for the Word / LibreOffice workflow (its text must hold <see cref="Marker"/>).
/// </summary>
public static class DocxRunEditTest
{
    public const string Marker = "FDV-EDIT-CHECK-v1";
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("Docx run edits: splice one paragraph's XML; edit session, undo / redo, save, reopen");
        RunUnitChecks();
        RunDocumentChecks();
    }

    private static void RunUnitChecks()
    {
        string paragraph = $"<w:p {W}><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Hello</w:t><w:tab/><w:t xml:space=\"preserve\"> world</w:t></w:r><w:r><w:t>A&amp;B</w:t></w:r></w:p>";
        IReadOnlyList<string> texts = DocxRunEditor.RunTexts(paragraph);
        TestReport.Check(texts.Count == 2 && texts[0] == "Hello\t world" && texts[1] == "A&B", "run texts: w:t, tab as \\t, entities decoded");

        string inserted = DocxRunEditor.Apply(paragraph, new DocxRunInsertText(0, 5, ", dear"));
        TestReport.Check(DocxRunEditor.RunTexts(inserted)[0] == "Hello, dear\t world", "insert inside a w:t");
        TestReport.Check(inserted.StartsWith($"<w:p {W}><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:rPr><w:b/></w:rPr>", StringComparison.Ordinal)
                         && inserted.EndsWith("<w:r><w:t>A&amp;B</w:t></w:r></w:p>", StringComparison.Ordinal), "untouched markup byte for byte");

        string escaped = DocxRunEditor.Apply(paragraph, new DocxRunInsertText(1, 1, "<&>"));
        TestReport.Check(DocxRunEditor.RunTexts(escaped)[1] == "A<&>&B" && escaped.Contains("A&lt;&amp;&gt;&amp;B"), "insert escapes markup characters");

        string spaced = DocxRunEditor.Apply(paragraph, new DocxRunInsertText(1, 3, " "));
        TestReport.Check(spaced.Contains("<w:t xml:space=\"preserve\">A&amp;B </w:t>"), "trailing space gets xml:space=preserve");

        string withTab = DocxRunEditor.Apply(paragraph, new DocxRunInsertText(0, 2, "x\ty\nz"));
        TestReport.Check(DocxRunEditor.RunTexts(withTab)[0] == "Hex\ty\nzllo\t world", "insert with a tab and a break");

        string deleted = DocxRunEditor.Apply(paragraph, new DocxRunDeleteText(0, 3, 4));
        TestReport.Check(DocxRunEditor.RunTexts(deleted)[0] == "Helworld", "delete across w:t, tab and w:t");
        string emptied = DocxRunEditor.Apply(paragraph, new DocxRunDeleteText(1, 0, 3));
        TestReport.Check(DocxRunEditor.RunTexts(emptied)[1] == "" && !emptied.Contains("A&amp;B"), "delete all of a run's text");

        string split = DocxRunEditor.Apply(paragraph, new DocxRunSplit(0, 2));
        IReadOnlyList<string> splitTexts = DocxRunEditor.RunTexts(split);
        TestReport.Check(splitTexts.Count == 3 && splitTexts[0] == "He" && splitTexts[1] == "llo\t world"
                         && CountOf(split, "<w:rPr><w:b/></w:rPr>") == 2, "split keeps both halves' properties");

        string italic = DocxRunEditor.Apply(paragraph, new DocxRunSetProperties(1, "<w:i/>"));
        TestReport.Check(italic.Contains("<w:r><w:rPr><w:i/></w:rPr><w:t>A&amp;B</w:t></w:r>"), "set properties on a run without any");
        string plain = DocxRunEditor.Apply(paragraph, new DocxRunSetProperties(0, null));
        TestReport.Check(!plain.Contains("<w:b/>") && DocxRunEditor.RunTexts(plain)[0] == "Hello\t world", "remove properties");

        string withPicture = $"<w:p {W}><w:r><w:t>ab</w:t><w:drawing><wp:docPr id=\"7\"/></w:drawing><w:t>cd</w:t></w:r></w:p>";
        string splitPicture = DocxRunEditor.Apply(withPicture, new DocxRunSplit(0, 2));
        TestReport.Check(CountOf(splitPicture, "<w:drawing>") == 1 && DocxRunEditor.RunTexts(splitPicture) is [ "ab", "cd" ], "split gives a picture to one side only");
        TestReport.Check(DocxRunEditor.RunTexts(DocxRunEditor.Apply(paragraph, new DocxRunInsertText(1, 0, "x\r\ny\rz")))[1] == "x\ny\nzA&B", "CR and CRLF become breaks");
        TestReport.Check(Throws<ArgumentException>(() => DocxRunEditor.Apply(paragraph, new DocxRunInsertText(1, 0, "\u0001")))
                         && Throws<ArgumentException>(() => DocxRunEditor.Apply(paragraph, new DocxRunInsertText(1, 0, "\uD800"))), "characters XML forbids refused");
        TestReport.Check(DocxRunEditor.RunTexts(DocxRunEditor.Apply(paragraph, new DocxRunInsertText(1, 0, "\U0001F600")))[1] == "\U0001F600A&B", "surrogate pair accepted");

        string emptyRun = $"<w:p {W}><w:r/></w:p>";
        TestReport.Check(DocxRunEditor.RunTexts(DocxRunEditor.Apply(emptyRun, new DocxRunInsertText(0, 0, "new")))[0] == "new", "insert into an empty <w:r/>");

        string field = $"<w:p {W}><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r></w:p>";
        TestReport.Check(Throws<DocxEditRefusedException>(() => DocxRunEditor.Apply(field, new DocxRunInsertText(0, 0, "x"))), "field runs refused");
        TestReport.Check(Throws<DocxEditRefusedException>(() => DocxRunEditor.Apply($"<w:tbl {W}/>", new DocxRunInsertText(0, 0, "x"))), "non-paragraph refused");
        TestReport.Check(Throws<ArgumentOutOfRangeException>(() => DocxRunEditor.Apply(paragraph, new DocxRunDeleteText(1, 2, 5))), "range past the run's end refused");
    }

    private static void RunDocumentChecks()
    {
        string root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));
        string source = Path.Combine(root, "test-data", "word-fields", "fields-v1.docx");
        if (!File.Exists(source)) { TestReport.Check(false, "fields-v1.docx present"); return; }
        string folder = Path.Combine(root, "TestOutput", "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "edit-v1.docx");
        File.Copy(source, path, overwrite: true);

        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        int block;
        string originalRunText;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            block = FirstEditableParagraph(document);
            TestReport.Check(block >= 0, "an editable paragraph found");
            if (block < 0) return;
            originalRunText = document.RunTexts(block)[0];
            string before = document.RenderBlocks(block, 1)[0].Html;

            document.ApplyEdit(block, new DocxRunInsertText(0, 0, Marker + " "));
            TestReport.Check(document.RunTexts(block)[0] == Marker + " " + originalRunText, "edit applied to the block");
            TestReport.Check(document.RenderBlocks(block, 1)[0].Html.Contains(Marker), "edited block renders the new text");
            TestReport.Check(document.CanUndo && document.HasEdits, "undo available");

            TestReport.Check(document.Undo() == block && document.RenderBlocks(block, 1)[0].Html == before && !document.HasEdits, "undo restores the block exactly");
            TestReport.Check(document.Redo() == block && document.RunTexts(block)[0].StartsWith(Marker, StringComparison.Ordinal), "redo makes the edit again");

            document.ApplyEdit(block, new DocxRunDeleteText(0, Marker.Length, 1));
            document.Undo();
            TestReport.Check(document.RunTexts(block)[0] == Marker + " " + originalRunText, "undo of a second edit returns to the first");

            TestReport.Timed("save edits", () => document.SaveEdits());
            TestReport.Check(!document.HasEdits, "edits cleared after save");
            TestReport.Check(Throws<InvalidOperationException>(() => document.ApplyEdit(block, new DocxRunInsertText(0, 0, "x"))), "a saved-over document refuses more edits");
        }

        using (DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy))
        {
            reopened.ScanAhead(int.MaxValue);
            TestReport.Check(reopened.RunTexts(block)[0] == Marker + " " + originalRunText, "reopened file holds the edit");
            TestReport.Check(reopened.RenderBlocks(block, 1)[0].Html.Contains(Marker), "reopened file renders the edit");
        }

        // Only the edited paragraph differs in document.xml.
        using ZipArchive original = ZipFile.OpenRead(source);
        using ZipArchive edited = ZipFile.OpenRead(path);
        string originalXml = ReadText(original.GetEntry("word/document.xml")!);
        string editedXml = ReadText(edited.GetEntry("word/document.xml")!);
        int firstDifference = 0;
        while (firstDifference < originalXml.Length && originalXml[firstDifference] == editedXml[firstDifference]) firstDifference++;
        int lastSame = 0;
        while (lastSame < originalXml.Length && originalXml[originalXml.Length - 1 - lastSame] == editedXml[editedXml.Length - 1 - lastSame]) lastSame++;
        TestReport.Check(editedXml.Length - originalXml.Length == Marker.Length + 1 && editedXml.Length - lastSame - firstDifference == Marker.Length + 1,
                         "document.xml differs only by the inserted text");
        TestReport.Check(edited.Entries.Count == original.Entries.Count, "same parts after the edit save");
    }

    private static int FirstEditableParagraph(DocxWindowedDocument document)
    {
        for (int block = 0; block < document.BlockCount; block++)
        {
            try
            {
                IReadOnlyList<string> runs = document.RunTexts(block);
                if (runs.Count > 0 && runs[0].Length > 0 && runs[0].IndexOf('\n') < 0 && runs[0].IndexOf('\t') < 0) return block;
            }
            catch (DocxEditRefusedException) { }
        }
        return -1;
    }

    private static string ReadText(ZipArchiveEntry entry)
    {
        using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    private static int CountOf(string text, string part)
    {
        int count = 0;
        for (int i = text.IndexOf(part, StringComparison.Ordinal); i >= 0; i = text.IndexOf(part, i + part.Length, StringComparison.Ordinal)) count++;
        return count;
    }

    private static bool Throws<T>(Action action) where T : Exception
    {
        try { action(); return false; }
        catch (T) { return true; }
    }
}
