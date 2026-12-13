using System.IO.Compression;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Footnotes in an edited document (the notebook's Ctrl+Alt+F): insert, edit the note's text, delete the reference (the
/// note goes with it), numbers counted again from the index after each (no scan of the body), undo / redo, a deletion over
/// a reference, the journal replay, and the save: a real footnotes.xml (made with its relationship and content type when
/// the document had none), reopened with the same notes.
/// </summary>
public static class DocxNoteEditTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("Docx footnote editing: insert, text, delete, numbering, undo, journal, save to footnotes.xml");
        string folder = Path.Combine(TestReport.OutputDirectory, "note-edit");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "note-edit-v1.docx");
        string journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        var body = new System.Text.StringBuilder();
        for (int i = 0; i < 40; i++) body.Append($"<w:p><w:r><w:t xml:space=\"preserve\">line {i} of the notebook</w:t></w:r></w:p>");
        WritePackage(path, body.ToString());
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        string Numbers(DocxWindowedDocument document) => string.Join(",", document.CurrentIndex.NoteReferences.Select(r => $"{r.BlockIndex}:{r.Number}"));

        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(20, new DocxParagraphInsertNote(4));
            document.ApplyParagraphEdit(30, new DocxParagraphInsertNote(0));
            TestReport.Check(Numbers(document) == "20:1,30:2" && document.ParagraphText(20) == "line 20 of the notebook", "two notes: numbered 1, 2; the text unchanged (the mark has no length)");
            document.ApplyParagraphEdit(5, new DocxParagraphInsertNote(document.ParagraphText(5).Length));
            TestReport.Check(Numbers(document) == "5:1,20:2,30:3", "a note before them: the later ones numbered again");
            string html = document.RenderBlocks(20, 1)[0].Html;
            TestReport.Check(html.Contains("note-reference") && html.Contains("data-note-number=\"2\""), "the reference is drawn with its new number");
            document.ApplyParagraphEdit(20, new DocxParagraphSetNoteText(0, ["first line of the note", "second"]));
            TestReport.Check(document.NoteText(20, 0).SequenceEqual(["first line of the note", "second"]), "the note's text edited (two paragraphs)");
            IReadOnlyList<WordDocumentNoteHtml> notes = document.RenderBlocks(20, 1)[0].Notes;
            TestReport.Check(notes.Count == 1 && notes[0].Html.Contains("first line of the note") && notes[0].Number == 2, "the note is drawn from the held edit");
            document.Undo();
            TestReport.Check(document.NoteText(20, 0).SequenceEqual([""]), "undo takes the note's text back");
            document.Redo();
            int version = document.NoteVersion;
            document.ApplyParagraphEdit(5, new DocxParagraphDeleteNote(0));
            TestReport.Check(Numbers(document) == "20:1,30:2" && document.NoteVersion > version, "deleting the reference: the note goes, the others numbered again");
            document.Undo();
            TestReport.Check(Numbers(document) == "5:1,20:2,30:3", "undo brings the reference back");
            document.Redo();
            // a selection typed over that holds a reference deletes it
            document.ApplyParagraphEdit(30, new DocxParagraphReplaceText(0, 4, "LINE"));
            TestReport.Check(Numbers(document) == "20:1,30:2", "a reference on the edge of a deletion stays");
            document.ApplyParagraphEdit(30, new DocxParagraphInsertNote(2));
            document.ApplyParagraphEdit(30, new DocxParagraphReplaceText(1, 3, ""));
            TestReport.Check(Numbers(document) == "20:1,30:2" && document.ParagraphText(30) == "L 30 of the notebook", "a deletion over a reference deletes it");
            // the index after local updates equals a fresh scan of the body
            string local = Numbers(document);
            TestReport.Check(local == string.Join(",", FreshNumbers(document)), "the numbers counted locally equal a fresh scan's");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && Numbers(document) == "20:1,30:2"
                             && document.NoteText(20, 0).SequenceEqual(["first line of the note", "second"]), "the journal replays the note edits");
            document.SaveEdits();
        }
        using (ZipArchive zip = ZipFile.OpenRead(path))
        {
            XDocument footnotes = XDocument.Load(zip.GetEntry("word/footnotes.xml")!.Open());
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            List<XElement> real = footnotes.Root!.Elements(w + "footnote").Where(n => n.Attribute(w + "type") is null).ToList();
            string types = new StreamReader(zip.GetEntry("[Content_Types].xml")!.Open()).ReadToEnd();
            string relationships = new StreamReader(zip.GetEntry("word/_rels/document.xml.rels")!.Open()).ReadToEnd();
            TestReport.Check(real.Count == 2 && footnotes.Root.Elements(w + "footnote").Count() == 4 && types.Contains("footnotes+xml") && relationships.Contains("/footnotes\""),
                             "saved: footnotes.xml with the 2 notes left + 2 separators, its content type and relationship");
        }
        DocxEditHistory? history;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(Numbers(document) == "20:1,30:2" && document.NoteText(20, 0).SequenceEqual(["first line of the note", "second"])
                             && document.RenderBlocks(20, 1)[0].Notes[0].Html.Contains("second"), "reopened: the notes read from the saved part");
            document.ApplyParagraphEdit(20, new DocxParagraphDeleteNote(0));
            document.ApplyParagraphEdit(30, new DocxParagraphSetNoteText(0, ["kept"]));
            var find = new DocxFindOptions("of the");
            document.ApplyParagraphEdit(30, new DocxParagraphReplaceMatches(30, find, "OF THE"));
            TestReport.Check(Numbers(document) == "30:1", "find / replace never deletes a note (its match spans no mark here; the reference stays)");
            document.Undo();
            document.SaveEdits();
            history = document.TakeEditHistory();
        }
        using (ZipArchive zip = ZipFile.OpenRead(path))
        {
            XDocument footnotes = XDocument.Load(zip.GetEntry("word/footnotes.xml")!.Open());
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            List<XElement> real = footnotes.Root!.Elements(w + "footnote").Where(n => n.Attribute(w + "type") is null).ToList();
            TestReport.Check(real.Count == 1 && real[0].Value.Contains("kept"), "saved again into the existing part: the deleted note dropped, the edited one replaced");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AdoptEditHistory(history!);
            document.Undo();        // the note's text, across the save
            document.Undo();        // the deleted reference, across the save
            TestReport.Check(Numbers(document) == "20:1,30:2" && document.NoteText(30, 0)[0] != "kept"
                             && document.NoteText(20, 0).SequenceEqual(["first line of the note", "second"]), "undo across the save: the deleted note and the old text come back");
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(Numbers(document) == "20:1,30:2" && document.NoteText(20, 0)[0] == "first line of the note" && document.NoteText(30, 0)[0] != "kept",
                             "saved after the undo: both notes in the part, the old text back");
        }
    }

    /// <summary>The note numbers of a fresh index of the document's current body (reference check for the local updates).</summary>
    private static IEnumerable<string> FreshNumbers(DocxWindowedDocument document)
    {
        var body = new System.Text.StringBuilder();
        for (int block = 0; block < document.BlockCount; block++) body.Append(document.BlockXml(block));
        string path = Path.Combine(TestReport.OutputDirectory, "note-edit", "fresh-v1.docx");
        string xml = body.ToString().Replace(" " + W, "");
        WritePackage(path, xml.Replace("<w:sectPr/>", ""));
        using DocxWindowedDocument fresh = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        fresh.ScanAhead(int.MaxValue);
        return fresh.CurrentIndex.NoteReferences.Select(r => $"{r.BlockIndex}:{r.Number}");
    }

    private static void WritePackage(string path, string body)
    {
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>");
        Entry("word/document.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
    }
}
