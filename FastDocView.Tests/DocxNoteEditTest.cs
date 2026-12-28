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
    internal const string Separators = "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>";
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    /// <summary>
    /// Text typed at a paragraph's start before a note's reference mark (an Enter just before the mark moved it there) is
    /// ordinary text in its own run before the mark, as in Word: never typed into the mark's run (its reference style).
    /// </summary>
    private static void RunTypingBeforeReferenceCheck()
    {
        string paragraph = $"<w:p {W}><w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/><w:b/><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"2\"/></w:r></w:p>";
        string typed = DocxParagraphEditor.ReplaceText(paragraph, 0, 0, "abc");
        int text = typed.IndexOf("abc", StringComparison.Ordinal), reference = typed.IndexOf("footnoteReference", StringComparison.Ordinal);
        string textRun = text < 0 ? "" : typed.Substring(typed.LastIndexOf("<w:r>", text, StringComparison.Ordinal), text - typed.LastIndexOf("<w:r>", text, StringComparison.Ordinal));
        TestReport.Check(text >= 0 && reference > text && !textRun.Contains("rStyle") && !textRun.Contains("vertAlign") && textRun.Contains("<w:b/>")
            && string.Concat(DocxRunEditor.RunTexts(typed)) == "abc",
            "typing before a reference mark at a paragraph's start: its own run before the mark, without the reference style");
        string after = DocxParagraphEditor.ReplaceText(typed, 3, 0, "d");
        TestReport.Check(string.Concat(DocxRunEditor.RunTexts(after)) == "abcd" && after.IndexOf("abcd", StringComparison.Ordinal) >= 0,
            "typing on after it joins that run");
        // a place past the text (the page and the file disagree): refused with the typed code the page recovers by
        string? code = null;
        try { DocxParagraphEditor.ReplaceText(after, 5, 0, "x"); }
        catch (DocxPlaceOutsideParagraphException exception) { code = exception.Message; }
        TestReport.Check(code is not null && code.StartsWith(DocxPlaceOutsideParagraphException.Marker + ":", StringComparison.Ordinal),
            "a place past the paragraph's text: DocxPlaceOutsideParagraphException with its code first");
    }

    /// <summary>
    /// Typing, Enter and pasting behind a note's mark (<see cref="DocxParagraphEdit.NoteMarksBefore"/>): the mark, or the first of two, stays before the place, as the character
    /// it is in LibreOffice (ndtxt.cxx SwTextNode::InsertText); in a cell too, and in the journal.
    /// </summary>
    private static void RunBehindMarkCheck()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "note-edit"), journals = Path.Combine(folder, "behind-mark-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        const string normal = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>", text = "<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>one two</w:t></w:r></w:p>";
        string path = DocxFormatEditTest.WritePackage("behind-mark-v1.docx", normal, string.Concat(Enumerable.Repeat(text, 5)) + "<w:tbl><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc>" + text.Replace("one two", "one</w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r><w:r><w:t xml:space=\"preserve\"> two") + "</w:tc></w:tr></w:tbl>" + text);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            for (int block = 0; block < 4; block++) document.ApplyParagraphEdit(block, new DocxParagraphInsertNote(3, WordDocumentNoteKind.Footnote));
            document.ApplyParagraphEdit(1, new DocxParagraphInsertNote(3, WordDocumentNoteKind.Footnote));
            document.SaveEdits();
        }
        string Order(string xml) => System.Text.RegularExpressions.Regex.Replace(System.Text.RegularExpressions.Regex.Replace(xml, "<w:footnoteReference[^>]*>", "#"), "</w:p>|<[^>]*>", tag => tag.Value == "</w:p>" ? "/" : "");
        string[] made;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(3, 0, "X") { NoteMarksBefore = 1 });
            document.ApplyParagraphEdit(4, new DocxParagraphReplaceText(3, 0, "X") { NoteMarksBefore = 1 });
            document.ApplyParagraphEdit(3, new DocxParagraphEnter(3, new DocxRunFormat(Bold: true)) { NoteMarksBefore = 1 });
            document.ApplyParagraphEdit(2, new DocxParagraphReplaceRange(3, 2, 3, ["X", "Y"]) { NoteMarksBefore = 1 });
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(3, 0, "X") { NoteMarksBefore = 1 });
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(3, 0, "X") { NoteMarksBefore = 1 });
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(4, 0, "Z", ContinuesUndoStep: true));
            made = Enumerable.Range(0, document.BlockCount).Select(document.BlockXml).ToArray();
            string[] order = made.Select(Order).Where(line => line.Length > 0).ToArray();      // (the last block is the section)
            TestReport.Check(order.SequenceEqual(["one#XZ two/", "one#X# two/", "one#X/", "Y two/", "one#/", " two/", "oneX two/", "one#X two/", "one two/"]),
                "text, Enter and a paste behind a note's mark go behind it: " + string.Join(" ", order));
            string run = made[0].Substring(made[0].LastIndexOf("<w:r>", made[0].IndexOf("XZ", StringComparison.Ordinal), StringComparison.Ordinal));
            TestReport.Check(!run.Contains("FootnoteReference") && !run.Contains("superscript") && !made.Any(xml => xml.Contains("fdvPlace") || xml.Contains("\uE001")), "the text is not the mark's: " + run);
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            recovered.AttachJournal(journals);
            TestReport.Check(Enumerable.Range(0, recovered.BlockCount).Select(recovered.BlockXml).SequenceEqual(made), "the journal makes the same edits behind the marks");
            recovered.DiscardJournal();
        }
    }

    /// <summary>
    /// A note edited in place (<see cref="DocxParagraphEditNote"/>): typing, Enter and a format keep the rest's formatting, the mark
    /// stays first and is never typed into, each edit is one undo step, and the journal replays to the same note.
    /// </summary>
    private static void RunEditInPlace()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "note-edit");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "note-in-place-v1.docx"), journals = Path.Combine(folder, "journals-in-place");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        WritePackage(path, "<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        static DocxNoteStep Replace(int from, int offset, int to, int endOffset, params string[] lines) => new(from, new DocxParagraphReplaceRange(offset, to, endOffset, lines));
        string html;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(1, new DocxParagraphInsertNote(3));
            string Texts() => string.Join("|", document.NoteForEditing(1, 0).Paragraphs);
            TestReport.Check(Texts() == " ", "a new note's text: the space after its mark");
            document.ApplyParagraphEdit(1, new DocxParagraphEditNote(0, [Replace(0, 1, 0, 1, "alpha beta")]));
            document.ApplyParagraphEdit(1, new DocxParagraphEditNote(0, [new DocxNoteStep(0, new DocxParagraphFormatRange(7, 0, 11, new DocxRunFormat(Bold: true)))]));
            TestReport.Check(Texts() == " alpha beta" && System.Text.RegularExpressions.Regex.IsMatch(document.NoteForEditing(1, 0).Html, "bold[^<]*>beta"), "a word of the note made bold");
            document.ApplyParagraphEdit(1, new DocxParagraphEditNote(0, [Replace(0, 3, 0, 4, "LL")]));
            TestReport.Check(Texts() == " aLLpha beta".Replace("aLLpha", "alLLha") && System.Text.RegularExpressions.Regex.IsMatch(document.NoteForEditing(1, 0).Html, "bold[^<]*>beta"), "typing elsewhere keeps the bold");
            document.ApplyParagraphEdit(1, new DocxParagraphEditNote(0, [Replace(0, 0, 0, 0, "X", "Y")]));
            html = document.NoteForEditing(1, 0).Html;
            int mark = html.IndexOf("note-mark", StringComparison.Ordinal), x = html.IndexOf(">X", StringComparison.Ordinal);
            TestReport.Check(Texts() == "X|Y alLLha beta" && mark >= 0 && mark < x && html.IndexOf("note-mark", mark + 1, StringComparison.Ordinal) < 0,
                "typing and Enter at the note's start: after the mark, which stays in the first paragraph: " + html);
            document.Undo();
            TestReport.Check(Texts() == " alLLha beta", "one undo step");
            document.Redo();
            document.ApplyParagraphEdit(1, new DocxParagraphEditNote(0, [new DocxNoteStep(1, new DocxParagraphSetFormat(1, new DocxParagraphFormat { Alignment = "center" }))]));
            TestReport.Check(document.NoteParagraphLooks(1, 0, 1).Alignment == "center" && document.NoteParagraphLooks(1, 0, 0).Alignment != "center", "a note paragraph centred");
            // a button that takes away what is there, pressed twice; the note is as it was
            void Press() => document.ApplyParagraphEdit(1, new DocxParagraphEditNote(0, [new DocxNoteStep(1, new DocxParagraphSetFormat(1, new DocxParagraphFormat { SpaceBefore = 240, Toggle = "spaceBefore" }))]));
            Press();
            int added = document.NoteParagraphLooks(1, 0, 1).SpaceBefore;
            Press();
            TestReport.Check((added, document.NoteParagraphLooks(1, 0, 1).SpaceBefore) == (240, 0), $"space added to a note's paragraph, and taken away: {added}");
            void Line(int first) => document.ApplyParagraphEdit(1, new DocxParagraphEditNote(0, [new DocxNoteStep(first, new DocxParagraphSetFormat(1, new DocxParagraphFormat { Borders = "bottom+", Toggle = "borders" }))]));
            string Lines() => string.Join(",", document.NoteParagraphLooks(1, 0, 0).Borders) + ";" + string.Join(",", document.NoteParagraphLooks(1, 0, 1).Borders);
            Line(1); string lines = Lines(); Line(0); lines += " " + Lines(); Line(1); Line(0); lines += " " + Lines(); Line(0); lines += " " + Lines();
            TestReport.Check(lines == ";bottom bottom;bottom bottom;bottom ;", $"a border pressed over a note's paragraphs: taken away when both have it: {lines}");
            // typed text with its format, one step (Bold pressed at the caret)
            document.ApplyParagraphEdit(1, new DocxParagraphEditNote(0, [Replace(0, 1, 0, 1, "Z"), new DocxNoteStep(0, new DocxParagraphFormatRange(1, 0, 2, new DocxRunFormat(Italic: true)))]));
            html = document.NoteForEditing(1, 0).Html;
            TestReport.Check(Texts() == "XZ|Y alLLha beta" && html.Contains("italic"), "typed text with a format");
            document.ApplyParagraphEdit(1, new DocxParagraphEditNote(0, [Replace(0, 0, 1, 13, "")]));
            TestReport.Check(Texts() == "" && document.NoteForEditing(1, 0).Html.Contains("note-mark"), "everything deleted: the mark stays");
            document.Undo();
            html = document.NoteForEditing(1, 0).Html;
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.NoteForEditing(1, 0).Html == html, "the journal replays the note's edits");
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.NoteForEditing(1, 0).Html == html, "saved and reopened: the same note");
        }
    }

    /// <summary>A footnote and an endnote of one id, each first in its paragraph: an edit meant for the one is not made in the other.</summary>
    private static void RunOtherKindCheck()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "note-edit");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "note-kinds-v1.docx");
        WritePackage(path, "<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphInsertNote(3));
        document.ApplyParagraphEdit(1, new DocxParagraphInsertNote(3, WordDocumentNoteKind.Endnote));
        int[] ids = document.CurrentIndex.NoteReferences.Select(note => note.NoteId).ToArray();
        var footnote = (WordDocumentNoteKind.Footnote, ids[0]);
        bool Refused(int block, DocxParagraphEdit edit)
        {
            try { document.ApplyParagraphEdit(block, edit); return false; }
            catch (DocxEditRefusedException) { return true; }
        }
        DocxParagraphEdit[] edits = [new DocxParagraphSetNoteText(0, ["typed"], footnote), new DocxParagraphEditNote(0, [new DocxNoteStep(0, new DocxParagraphReplaceRange(0, 0, 0, ["typed "]))], footnote)];
        TestReport.Check(ids.Length == 2 && ids[0] == ids[1] && edits.All(edit => Refused(1, edit)) && edits.All(edit => !Refused(0, edit)),
                         $"a footnote's edit is refused at an endnote of the same id (ids {string.Join(", ", ids)}), and made in the footnote");
    }

    public static void Run()
    {
        TestReport.Step("Docx footnote editing: insert, text, delete, numbering, undo, journal, save to footnotes.xml");
        RunTypingBeforeReferenceCheck();
        RunBehindMarkCheck();
        RunEndnotes();
        RunEditInPlace();
        RunOtherKindCheck();
        DocxNoteFieldsTest.Run();
        RunNotebook(WordIndexMode.Sidecar);
        RunNotebook(WordIndexMode.InMemory);
        foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
            foreach (WordDocumentNoteKind kind in new[] { WordDocumentNoteKind.Footnote, WordDocumentNoteKind.Endnote })
                RunUndoAcrossSaveThenCrash(mode, kind);
        foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
            RunUndoAcrossSaveThenCrash(mode, WordDocumentNoteKind.Footnote, inTable: true);
        RunReplayAfterSave(WordIndexMode.Sidecar);
        RunReplayAfterSave(WordIndexMode.InMemory);
        foreach (WordIndexMode mode in new[] { WordIndexMode.Sidecar, WordIndexMode.InMemory })
        {
            RunReplayPastSave(mode, "redone past the save", document =>
            {
                document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "x"));
                foreach ((int block, WordDocumentNoteKind kind) in new[] { (2, WordDocumentNoteKind.Footnote), (5, WordDocumentNoteKind.Endnote) })
                {
                    document.ApplyParagraphEdit(block, new DocxParagraphInsertNote(3, kind));
                    document.ApplyParagraphEdit(block, new DocxParagraphSetNoteText(0, [$"note of {block}"]));
                }
                for (int i = 0; i < 4; i++) document.Undo();
            }, document => { for (int i = 0; i < 4; i++) document.Redo(); }, "|2: note of 2|5: note of 5|8: new Footnote|9: new Endnote|10: the copied one|11: the copied one");
            // one step takes out notes of both kinds and the two references to one note; their text is over a record's part, so it goes in several
            string Long(int block) => $"note of {block} " + new string('n', 300);
            int partBytes = DocxWindowedDocument.JournalPartBytes;
            DocxWindowedDocument.JournalPartBytes = 256;
            try
            {
                int journal = RunReplayPastSave(mode, "brought back together, over a part's length", document =>
                {
                    foreach ((int block, WordDocumentNoteKind kind) in new[] { (2, WordDocumentNoteKind.Footnote), (3, WordDocumentNoteKind.Endnote), (5, WordDocumentNoteKind.Endnote) })
                    {
                        document.ApplyParagraphEdit(block, new DocxParagraphInsertNote(3, kind));
                        document.ApplyParagraphEdit(block, new DocxParagraphSetNoteText(0, [Long(block)]));
                    }
                    document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(0, 11, DocxParagraphReplaceRange.DocumentEdge, [""]));
                    // the lines the new notes go in stay the same places
                    document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(0, 1, 0, ["", "", "", "", "", "", "", "", "", "", ""]));
                }, document => { document.Undo(); document.Undo(); }, $"|2: {Long(2)}|3: {Long(3)}|5: {Long(5)}|8: new Footnote|9: new Endnote|10: the copied one|11: the copied one");
                TestReport.Check(journal == 1, $"a note two references name is in the journal once ({mode}): {journal}");
            }
            finally { DocxWindowedDocument.JournalPartBytes = partBytes; }
        }
        RunMarks();
    }

    /// <summary>
    /// Notes deleted before a save and brought back after it, then a crash: the replay has the file alone, without those notes. It
    /// gives every note the id and the text it had.
    /// </summary>
    private static void RunReplayAfterSave(WordIndexMode mode)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "note-edit"), path = Path.Combine(folder, $"note-replay-{mode}-v1.docx"), journals = Path.Combine(folder, "replay-journals");
        Directory.CreateDirectory(folder);
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        WritePackage(path, string.Concat(Enumerable.Range(0, 12).Select(i => $"<w:p><w:r><w:t xml:space=\"preserve\">line {i}</w:t></w:r></w:p>")));
        var policy = new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "index") };
        DocxEditHistory? history;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            foreach (int block in new[] { 2, 5 })
            {
                document.ApplyParagraphEdit(block, new DocxParagraphInsertNote(3));
                document.ApplyParagraphEdit(block, new DocxParagraphSetNoteText(0, [$"note of {block}"]));
            }
            document.ApplyParagraphEdit(2, new DocxParagraphDeleteNote(0));
            document.ApplyParagraphEdit(5, new DocxParagraphDeleteNote(0));
            document.SaveEdits();
            history = document.TakeEditHistory();
        }
        string State(DocxWindowedDocument document) => string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml))
            + string.Concat(document.CurrentIndex.NoteReferences.Select(note => $"|{note.BlockIndex}: {string.Join("/", document.NoteText(note.BlockIndex, 0))}"));
        string left;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AdoptEditHistory(history!);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(8, new DocxParagraphInsertNote(3));
            document.Undo();
            document.Undo();        // the second deletion, made before the save
            document.ApplyParagraphEdit(9, new DocxParagraphInsertNote(3));
            document.ApplyParagraphEdit(9, new DocxParagraphSetNoteText(0, ["note of 9"]));
            left = State(document);
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable, $"a journal over notes from before the save ({mode})");
            string replayed;
            try { replayed = State(document); }
            catch (Exception exception) { replayed = exception.Message; }
            TestReport.Check(left.Contains("|5: note of 5|9: note of 9") && replayed == left, $"replayed: each note's id and text as they were ({mode}): {left.Substring(left.IndexOf('|'))} / {(replayed.Contains('|') ? replayed.Substring(replayed.IndexOf('|')) : replayed)}{(replayed.Split('|')[0] == left.Split('|')[0] ? "" : " (other ids)")}");
            document.DiscardJournal();
        }
    }

    /// <summary>
    /// What <paramref name="before"/> did is saved, <paramref name="past"/> undoes or redoes it on the next copy, a new footnote and endnote follow, and the
    /// program ends: the replay gives every note its id and text. Lines 10 and 11 refer to one note (a reference copied). Returns how often its text is in the journal.
    /// </summary>
    private static int RunReplayPastSave(WordIndexMode mode, string what, Action<DocxWindowedDocument> before, Action<DocxWindowedDocument> past, string expected)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "note-edit"), path = Path.Combine(folder, $"note-replay-past-{mode}-v1.docx"), journals = Path.Combine(folder, "replay-past-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        WritePackage(path, string.Concat(Enumerable.Range(0, 12).Select(i => $"<w:p><w:r><w:t xml:space=\"preserve\">line {i}</w:t></w:r>{(i >= 10 ? "<w:r><w:footnoteReference w:id=\"1\"/></w:r>" : "")}</w:p>")),
                     "<w:footnote w:id=\"1\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> the copied one</w:t></w:r></w:p></w:footnote>");
        var policy = new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "index") };
        DocxWindowedDocument Opened()
        {
            DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
            document.ScanAhead(int.MaxValue);
            return document;
        }
        string State(DocxWindowedDocument document) => string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml))
            + string.Concat(document.CurrentIndex.NoteReferences.OrderBy(note => note.BlockIndex).Select(note => $"|{note.BlockIndex}: {string.Join("/", document.NoteText(note.BlockIndex, 0))}"));
        DocxEditHistory? history;
        using (DocxWindowedDocument document = Opened())
        {
            before(document);
            document.SaveEdits();
            history = document.TakeEditHistory();
        }
        string left;
        using (DocxWindowedDocument document = Opened())
        {
            document.AdoptEditHistory(history!);
            document.AttachJournal(journals);
            past(document);
            foreach ((int block, WordDocumentNoteKind kind) in new[] { (8, WordDocumentNoteKind.Footnote), (9, WordDocumentNoteKind.Endnote) })
            {
                document.ApplyParagraphEdit(block, new DocxParagraphInsertNote(3, kind));
                document.ApplyParagraphEdit(block, new DocxParagraphSetNoteText(0, ["new " + kind]));
            }
            left = State(document);
            document.FlushJournalToDisk();
        }
        int copies = Directory.GetFiles(journals, "*", SearchOption.AllDirectories).Sum(file => System.Text.Encoding.UTF8.GetString(File.ReadAllBytes(file)).Split(new[] { "the copied one" }, StringSplitOptions.None).Length - 1);
        using (DocxWindowedDocument document = Opened())
        {
            bool isRecoverable = document.AttachJournal(journals) == DocxEditJournalState.Recoverable;
            string replayed;
            try { replayed = State(document); }
            catch (Exception exception) { replayed = exception.Message; }
            static string Notes(string state) => state.Substring(Math.Max(0, state.IndexOf('|')));
            TestReport.Check(isRecoverable && Notes(left) == expected && replayed == left, $"notes {what}, replayed ({mode}): {Notes(left)} / {(replayed == left ? "the same" : Notes(replayed))}");
            document.DiscardJournal();
        }
        return copies;
    }

    /// <summary>
    /// Paragraphs with notes deleted, saved (the save drops the notes from their part), the deletion undone, then the program ends before the
    /// next save: the journal brings back the references and the notes' text, one undo step for the one step undone, and the next save
    /// writes the notes again. LibreOffice puts a deleted footnote in the undo step's own history (sw/source/core/undo/undobj.cxx
    /// SwUndoSaveContent::DelContentIndex, AddTextAttr).
    /// </summary>
    private static void RunUndoAcrossSaveThenCrash(WordIndexMode mode, WordDocumentNoteKind kind, bool inTable = false)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "note-edit"), what = $" ({mode}, {kind}{(inTable ? ", in a table" : "")})";
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, $"note-crash-{mode}-{kind}{(inTable ? "-table" : "")}-v1.docx".ToLowerInvariant()), journals = Path.Combine(folder, "journals-crash");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        var body = new System.Text.StringBuilder();
        static string Reference(int id) => $"<w:r><w:footnoteReference w:id=\"{id}\"/></w:r>";
        static string Cell(string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr><w:p>{content}</w:p></w:tc>";
        static string Paragraph(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";
        for (int i = 0; i < 40; i++)
        {
            if (inTable && i == 20)
                body.Append($"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr>{Cell("<w:r><w:t>one</w:t></w:r>" + Reference(3))}{Cell(Reference(4))}</w:tr></w:tbl>");
            body.Append($"<w:p><w:r><w:t xml:space=\"preserve\">line {i} of the notebook</w:t></w:r>{(inTable && i == 10 ? Reference(2) : "")}</w:p>");
        }
        WritePackage(path, body.ToString(), !inTable ? null : string.Concat(new[] { (2, 10), (3, 20), (4, 21) }.Select(n =>
            $"<w:footnote w:id=\"{n.Item1}\">{Paragraph($"note of line {n.Item2}")}{Paragraph("second")}</w:footnote>")));
        var policy = new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "index") };
        DocxWindowedDocument Opened()
        {
            DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
            document.ScanAhead(int.MaxValue);
            return document;
        }
        static string Notes(DocxWindowedDocument document) => string.Join(" ", document.CurrentIndex.NoteReferences
            .GroupBy(r => r.BlockIndex).SelectMany(block => block.Select((r, i) => $"{r.BlockIndex}:{r.Number}:{string.Join("/", document.NoteText(r.BlockIndex, i))}")));
        if (!inTable)
        using (DocxWindowedDocument document = Opened())
        {
            document.AttachJournal(journals);
            foreach (int block in new[] { 10, 20, 21 })
            {
                document.ApplyParagraphEdit(block, new DocxParagraphInsertNote(4, kind));
                document.ApplyParagraphEdit(block, new DocxParagraphSetNoteText(0, [$"note of line {block}", "second"]));
            }
            document.SaveEdits();
        }
        DocxEditHistory history;
        string before;
        using (DocxWindowedDocument document = Opened())
        {
            before = Notes(document);
            TestReport.Check(before == $"10:1:note of line 10/second 20:2:note of line 20/second {(inTable ? 20 : 21)}:3:note of line 21/second", "three notes in the file" + what + ": " + before);
            document.AttachJournal(journals);
            if (inTable) document.ApplyParagraphEdit(20, new DocxTableEdit(0, 0, DocxTableCommand.DeleteTable));      // the table, two notes in it
            else document.ApplyParagraphEdit(19, new DocxParagraphReplaceRange(0, 22, 0, [""]));      // the lines 19 to 21, two notes with them
            TestReport.Check(Notes(document) == "10:1:note of line 10/second", "two lines with their notes deleted" + what + ": " + Notes(document));
            document.SaveEdits();
            history = document.TakeEditHistory()!;
        }
        using (DocxWindowedDocument document = Opened())
        {
            document.AdoptEditHistory(history);      // as the application: right after the save
            document.AttachJournal(journals);
            document.Undo();
            TestReport.Check(Notes(document) == before, "undone past the save: the notes are back" + what + ": " + Notes(document));
        }       // ended here, nothing saved: the journal stays
        using (DocxWindowedDocument document = Opened())
        {
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.CurrentIndex.NoteReferences.Length == 3, "the journal brings back the references" + what);
            string recovered;
            try { recovered = Notes(document); }
            catch (Exception exception) { recovered = exception.GetType().Name + ": " + exception.Message; }
            TestReport.Check(recovered == before, "the journal brings back the notes' text" + what + ": " + recovered);
            document.Undo();
            TestReport.Check(!document.CanUndo && document.CurrentIndex.NoteReferences.Length == 1, "the step undone before the end is one step after it" + what);
            document.Redo();
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = Opened())
        {
            string saved;
            try { saved = Notes(document); }
            catch (Exception exception) { saved = exception.GetType().Name + ": " + exception.Message; }
            TestReport.Check(saved == before, "saved after it: the notes are in the file" + what + ": " + saved);
        }
    }

    /// <summary>Notes made, changed and deleted, saved, and undone past the save: a body over the file (a big document) and one held.</summary>
    private static void RunNotebook(WordIndexMode mode)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "note-edit");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "note-edit-v1.docx");
        string journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        var body = new System.Text.StringBuilder();
        for (int i = 0; i < 40; i++) body.Append($"<w:p><w:r><w:t xml:space=\"preserve\">line {i} of the notebook</w:t></w:r></w:p>");
        WritePackage(path, body.ToString());
        var policy = new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "index") };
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
            document.ApplyParagraphEdit(20, new DocxParagraphReplaceText(0, 0, "x"));
            document.Undo();
            document.Redo();
            document.Undo();
            TestReport.Check(document.NoteVersion == version && Numbers(document) == "5:1,20:2,30:3", "typing in a paragraph with a note, undone and made again: the note list is the same, not told as new");
            document.ApplyParagraphEdit(20, new DocxParagraphSplit(0, 2));
            TestReport.Check(document.NoteVersion != version && Numbers(document) == "5:1,21:2,31:3", "Enter before a note: its block moved, the list told as new");
            document.Undo();
            TestReport.Check(Numbers(document) == "5:1,20:2,30:3", "the Enter undone: the notes back in their blocks");
            version = document.NoteVersion;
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
            XElement settings = XDocument.Load(zip.GetEntry("word/settings.xml")!.Open()).Root!;
            TestReport.Check(string.Join(",", settings.Elements().Select(e => e.Name.LocalName)) == "defaultTabStop,footnotePr,compat"
                             && string.Join(",", settings.Element(w + "footnotePr")!.Elements(w + "footnote").Select(e => (string?)e.Attribute(w + "id"))) == "0,1",
                             "settings.xml: w:footnotePr listing the separators 0 and 1, before w:compat (as LibreOffice writes it)");
        }
        // each saved state kept for the Word check (docx-package-save.yml): new notes, then one deleted and one edited, then undone
        File.Copy(path, Path.Combine(folder, "note-new-v1.docx"), true);
        DocxEditHistory? history;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(Numbers(document) == "20:1,30:2" && document.NoteText(20, 0).SequenceEqual(["first line of the note", "second"])
                             && document.RenderBlocks(20, 1)[0].Notes[0].Html.Contains("second"), "reopened: the notes read from the saved part");
            document.ApplyParagraphEdit(20, new DocxParagraphDeleteNote(0));
            document.ApplyParagraphEdit(30, new DocxParagraphSetNoteText(0, ["kept"]));
            document.ApplyParagraphEdit(30, new DocxParagraphReplaceFound(30, new DocxParagraphSearch("of the"), "OF THE"));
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
        File.Copy(path, Path.Combine(folder, "note-deleted-edited-v1.docx"), true);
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
        File.Copy(path, Path.Combine(folder, "note-undone-v1.docx"), true);
    }

    private static void RunMarks()
    {

        // A custom mark (w:customMarkFollows, §17.11.13): the mark is the run's text; deleting the whole mark deletes the reference.
        string custom = $"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows=\"1\" w:id=\"5\"/><w:t>*</w:t></w:r><w:r><w:t>cd</w:t></w:r></w:p>";
        string deleted = DocxParagraphEditor.ReplaceTextDeletingNotes(custom, 1, 3, "");
        TestReport.Check(!deleted.Contains("footnoteReference") && DocxParagraphEditor.Text(deleted) == "ad", "a deletion over a custom mark deletes its reference with the mark");
        string edge = DocxParagraphEditor.ReplaceTextDeletingNotes(custom, 0, 2, "");
        TestReport.Check(edge.Contains("footnoteReference") && DocxParagraphEditor.Text(edge) == "*cd", "a deletion beside a custom mark keeps it");
        string across = string.Concat(DocxParagraphEditor.ReplaceRange([custom, $"<w:p {W}><w:r><w:t>ef</w:t></w:r></w:p>"], 2, 1, [""]));
        TestReport.Check(!across.Contains("footnoteReference") && DocxParagraphEditor.Text(across) == "abf", "a deletion across paragraphs over a custom mark deletes it");

        // Find never runs across a numbered mark (Word: the mark is a character); one ending at it matches.
        string marked = $"<w:p {W}><w:r><w:t>abc</w:t></w:r><w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"2\"/></w:r><w:r><w:t>def</w:t></w:r></w:p>";
        int[] places = DocxParagraphFind.MarkPlaces(marked);
        TestReport.Check(places.SequenceEqual([3, 3]) && new DocxParagraphSearch("cd").SpansIn(marked).Count == 0
                         && new DocxParagraphSearch("bc").SpansIn(marked).Count == 1,
                         "find / replace never match across a note mark; a match ending at it does");

        // A custom mark ("xy", w:customMarkFollows) is one character to find, as in Word: a match taking part of it is passed
        // over, one taking all of it is a match (its replace deletes the note with the mark).
        string customTwo = $"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows=\"1\" w:id=\"5\"/><w:t>xy</w:t></w:r><w:r><w:t>cd</w:t></w:r></w:p>";
        int[] customPlaces = DocxParagraphFind.MarkPlaces(customTwo);
        int Found(string query) => new DocxParagraphSearch(query).SpansIn(customTwo).Count;
        TestReport.Check(customPlaces.SequenceEqual([2, 4]) && Found("bx") == 0 && Found("x") == 0 && Found("yc") == 0
                         && Found("xy") == 1 && Found("bxyc") == 1 && Found("ab") == 1,
                         "find never takes part of a custom mark; the whole mark (alone or with text) is a match");

        // w:customMarkFollows read only as that attribute switched on: not a longer name ending in it, not off
        string longer = $"<w:p {W}><w:r><w:footnoteReference w:xcustomMarkFollows=\"1\" w:id=\"5\"/><w:t>*</w:t></w:r></w:p>";
        string off = $"<w:p {W}><w:r><w:footnoteReference w:customMarkFollows=\"0\" w:id=\"5\"/><w:t>*</w:t></w:r></w:p>";
        string onTrue = $"<w:p {W}><w:r><w:footnoteReference w:id=\"5\" w:customMarkFollows='true'/><w:t>*</w:t></w:r></w:p>";
        TestReport.Check(DocxParagraphFind.MarkPlaces(longer).Length == 0 && DocxParagraphFind.MarkPlaces(off).Length == 0
                         && DocxParagraphFind.MarkPlaces(onTrue).SequenceEqual([0, 1]),
                         "customMarkFollows: only the attribute itself, switched on");

        // one ST_OnOff rule (DocxOnOff, as LibreOffice's GetBooleanValue): "True" / "On" on, "0" off
        string Custom(string value) => $"<w:p {W}><w:r><w:footnoteReference w:customMarkFollows=\"{value}\" w:id=\"5\"/><w:t>*</w:t></w:r></w:p>";
        TestReport.Check(DocxParagraphFind.MarkPlaces(Custom("True")).SequenceEqual([0, 1]) && DocxParagraphFind.MarkPlaces(Custom("On")).SequenceEqual([0, 1])
                         && DocxParagraphFind.MarkPlaces(Custom("0")).Length == 0 && DocxParagraphFind.MarkPlaces(Custom("false")).Length == 0
                         && FastDocView.Docx.DocxOnOff.IsOn("True") && !FastDocView.Docx.DocxOnOff.IsOn("TRUE") && !FastDocView.Docx.DocxOnOff.IsOn(null),
                         "customMarkFollows: True / On on, 0 / false off (one rule, DocxOnOff)");

        string spaced = $"<w:p {W}><w:r><w:t xml:space=\"preserve\">ab </w:t></w:r><w:r><w:footnoteReference w:customMarkFollows=\"1\" w:id=\"5\"/><w:t>xy</w:t></w:r><w:r><w:t xml:space=\"preserve\"> cd</w:t></w:r></w:p>";
        int[] spacedPlaces = DocxParagraphFind.MarkPlaces(spaced);
        int Whole(string query) => new DocxPlainFind(query, matchCase: false, wholeWord: true).StartsIn("ab xy cd".AsSpan(), spacedPlaces, 0, int.MaxValue)?.Count ?? 0;
        TestReport.Check(Whole("xy") == 1 && Whole("x") == 0 && Whole("ab") == 1, "whole word: a custom mark that is a word is found whole, never in part");

        // the renderer's custom-mark span counts the run as the editor does (a tab too, text before the reference)
        var wordNs = System.Xml.Linq.XNamespace.Get("http://schemas.openxmlformats.org/wordprocessingml/2006/main");
        var run = System.Xml.Linq.XElement.Parse($"<w:r {W}><w:t>q</w:t><w:footnoteReference w:customMarkFollows=\"1\" w:id=\"5\"/><w:t>x</w:t><w:tab/><w:t>y</w:t></w:r>");
        (int before, int length) = FastDocView.DocxHtml.DocxBlockHtmlRenderer.CustomMarkSpan(run, run.Element(wordNs + "footnoteReference")!);
        TestReport.Check(before == 1 && length == 4, $"the renderer's custom-mark span is the run's text as the editor counts it (before {before}, length {length})");

        // Replace over a whole custom mark takes its reference (as typing over it), never leaves an empty mark
        string markParagraph = $"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows=\"1\" w:id=\"5\"/><w:t>cd</w:t></w:r><w:r><w:t>ef</w:t></w:r></w:p>";
        static (string Xml, int Replaced) Replace(string xml, string query, string with)
        {
            int[] found = new DocxParagraphSearch(query).SpansIn(xml).SelectMany(span => new[] { span.Start, span.Length }).ToArray();
            return (DocxParagraphSearch.ReplacePlaces(xml, found, with), found.Length / 2);
        }
        (string replacedXml, int replacedCount) = Replace(markParagraph, "cd", "x");
        TestReport.Check(replacedCount == 1 && DocxParagraphEditor.Text(replacedXml) == "abxef" && !replacedXml.Contains("footnoteReference", StringComparison.Ordinal)
                         && !System.Text.RegularExpressions.Regex.IsMatch(replacedXml, @"<w:r>(<w:rPr>.*?</w:rPr>)?</w:r>|<w:r/>"),
                         "Replace over a whole custom mark: the text replaced, the note's reference and its emptied run gone: " + replacedXml);
        // a run emptied with its properties (a styled mark) goes too; an empty run that was there before is kept only when no reference went
        string styled = $"<w:p {W}><w:r><w:t>ab</w:t></w:r><w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/></w:rPr><w:footnoteReference w:customMarkFollows=\"1\" w:id=\"5\"/><w:t>cd</w:t></w:r></w:p>";
        string styledOut = Replace(styled, "cd", "").Xml;
        TestReport.Check(DocxParagraphEditor.Text(styledOut) == "ab" && System.Text.RegularExpressions.Regex.Matches(styledOut, "<w:r>").Count == 1, "an emptied styled mark run goes: " + styledOut);
        TestReport.Check(Replace(markParagraph, "c", "x").Replaced == 0, "Replace never takes part of a custom mark");

        // Replace over a whole custom mark, then save: the note's body goes from footnotes.xml (no orphan); undo brings it back
        string markDoc = Path.Combine(TestReport.OutputDirectory, "note-edit", "custom-mark-replace-v1.docx");
        string markJournals = Path.Combine(TestReport.OutputDirectory, "note-edit", "custom-mark-journals");
        if (Directory.Exists(markJournals)) Directory.Delete(markJournals, true);
        WritePackage(markDoc, "<w:p><w:r><w:t>ab</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows=\"1\" w:id=\"1\"/><w:t>cd</w:t></w:r><w:r><w:t>ef</w:t></w:r></w:p>",
                     Separators + "<w:footnote w:id=\"1\"><w:p><w:r><w:t>the note</w:t></w:r></w:p></w:footnote>");
        int NotesIn(string file)
        {
            using ZipArchive zip = ZipFile.OpenRead(file);
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            return XDocument.Load(zip.GetEntry("word/footnotes.xml")!.Open()).Root!.Elements(w + "footnote").Count(n => n.Attribute(w + "type") is null);
        }
        using (DocxWindowedDocument markedDoc = DocxWindowedDocument.Open(markDoc, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            markedDoc.ScanAhead(int.MaxValue);
            markedDoc.AttachJournal(markJournals);
            int versionBefore = markedDoc.NoteVersion;
            markedDoc.ApplyParagraphEdit(0, new DocxParagraphReplaceFound(0, new DocxParagraphSearch("cd"), "x"));
            TestReport.Check(markedDoc.ParagraphText(0) == "abxef" && markedDoc.CurrentIndex.NoteReferences.Count() == 0, "Replace over a whole custom mark: the reference gone from the index");
            TestReport.Check(markedDoc.NoteVersion != versionBefore, $"Replace over a whole custom mark: the note version counts up (the page lists the notes again): {versionBefore} -> {markedDoc.NoteVersion}");
            markedDoc.SaveEdits();
        }
        TestReport.Check(NotesIn(markDoc) == 0, "saved after Replace over a whole custom mark: its note's body is gone from footnotes.xml (no orphan)");
        File.Copy(markDoc, Path.Combine(TestReport.OutputDirectory, "note-edit", "note-custom-mark-replaced-v1.docx"), true);
        // the same Replace undone, then saved: the mark and its note back (the note stays held until the save)
        WritePackage(markDoc, "<w:p><w:r><w:t>ab</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows=\"1\" w:id=\"1\"/><w:t>cd</w:t></w:r><w:r><w:t>ef</w:t></w:r></w:p>",
                     Separators + "<w:footnote w:id=\"1\"><w:p><w:r><w:t>the note</w:t></w:r></w:p></w:footnote>");
        if (Directory.Exists(markJournals)) Directory.Delete(markJournals, true);
        using (DocxWindowedDocument undone = DocxWindowedDocument.Open(markDoc, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            undone.ScanAhead(int.MaxValue);
            undone.AttachJournal(markJournals);
            undone.ApplyParagraphEdit(0, new DocxParagraphReplaceFound(0, new DocxParagraphSearch("cd"), "x"));
            undone.Undo();
            TestReport.Check(undone.ParagraphText(0) == "abcdef" && undone.CurrentIndex.NoteReferences.Count() == 1, "Replace over a whole custom mark undone: the reference back");
            undone.SaveEdits();
        }
        TestReport.Check(NotesIn(markDoc) == 1, "saved after the undo: the note's body still in footnotes.xml");

        // the whole render path: the drawn mark carries its length
        string rendered = Path.Combine(TestReport.OutputDirectory, "note-edit", "custom-mark-render.docx");
        Directory.CreateDirectory(Path.GetDirectoryName(rendered)!);
        WritePackage(rendered, "<w:p><w:r><w:t>ab</w:t></w:r><w:r><w:footnoteReference w:customMarkFollows=\"1\" w:id=\"1\"/><w:t>cd</w:t></w:r><w:r><w:t>ef</w:t></w:r></w:p>");
        using (IWordWindowedDocument drawn = WordWindowedDocumentOpener.Open(rendered, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            string html = drawn.RenderBlocks(0, drawn.BlockCount).First().Html;
            TestReport.Check(html.Contains("data-note-mark-length=\"2\"", StringComparison.Ordinal), "the drawn custom mark carries its length: " + html);
        }
    }

    /// <summary>
    /// Endnotes (Word's Ctrl+Alt+D) and the "Footnote and Endnote" dialog: insert, text, delete, undo / redo, journal, a new
    /// endnotes.xml with its relationship, content type and settings list; the sections' w:footnotePr / w:endnotePr set
    /// (Hebrew numbering drawn as Word's hebrew1 / hebrew2), mirrored into settings.xml, read back after a reopen.
    /// </summary>
    public static void RunEndnotes()
    {
        TestReport.Step("Docx endnote editing and note properties (Footnote and Endnote dialog)");
        string folder = Path.Combine(TestReport.OutputDirectory, "note-edit");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "endnote-edit-v1.docx");
        string journals = Path.Combine(folder, "endnote-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        var body = new System.Text.StringBuilder();
        for (int i = 0; i < 40; i++) body.Append($"<w:p><w:r><w:t xml:space=\"preserve\">line {i} of the notebook</w:t></w:r></w:p>");
        WritePackage(path, body.ToString());
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        string Labels(DocxWindowedDocument document) => string.Join(",", Enumerable.Range(0, document.BlockCount)
            .SelectMany(b => document.RenderBlocks(b, 1)[0].Notes.Select(n => $"{b}:{(n.Kind == WordDocumentNoteKind.Footnote ? "f" : "e")}{n.Label}")));
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            DocxEditOutcome first = document.ApplyParagraphEdit(10, new DocxParagraphInsertNote(4, WordDocumentNoteKind.Endnote));
            document.ApplyParagraphEdit(5, new DocxParagraphInsertNote(0));
            document.ApplyParagraphEdit(20, new DocxParagraphInsertNote(0, WordDocumentNoteKind.Endnote));
            TestReport.Check(first.NoteOrdinal == 0 && Labels(document) == "5:f1,10:ei,20:eii", "endnotes numbered on their own, lower roman by default: " + Labels(document));
            string html = document.RenderBlocks(10, 1)[0].Html;
            TestReport.Check(html.Contains("data-note-kind=\"endnote\"") && html.Contains(">i</sup>"), "the endnote reference is drawn with its label");
            document.ApplyParagraphEdit(20, new DocxParagraphSetNoteText(0, ["the endnote's text"]));
            TestReport.Check(document.NoteText(20, 0).SequenceEqual(["the endnote's text"]), "the endnote's text edited");
            document.ApplyParagraphEdit(10, new DocxParagraphDeleteNote(0));
            TestReport.Check(Labels(document) == "5:f1,20:ei", "deleting the endnote's reference: the next one numbered again");
            document.Undo();
            TestReport.Check(Labels(document) == "5:f1,10:ei,20:eii", "undo brings the endnote back");
            document.Redo();
            document.Undo();

            // the dialog: footnotes in hebrew1, endnotes decimal from 5 at the section's end
            TestReport.Check(document.NoteProperties(WordDocumentNoteKind.Footnote) == new DocxNoteProperties("pageBottom", "decimal", 1, WordDocumentNoteRestart.Continuous)
                             && document.NoteProperties(WordDocumentNoteKind.Endnote) == new DocxNoteProperties("docEnd", "lowerRoman", 1, WordDocumentNoteRestart.Continuous),
                             "the dialog's values before: Word's defaults");
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            document.ApplyParagraphEdit(0, new DocxSetNoteProperties(WordDocumentNoteKind.Footnote, "pageBottom", "hebrew1", 1, WordDocumentNoteRestart.Continuous));
            document.ApplyParagraphEdit(0, new DocxSetNoteProperties(WordDocumentNoteKind.Endnote, "sectEnd", "decimal", 5, WordDocumentNoteRestart.Continuous));
            TestReport.Check(Labels(document) == "5:fא,10:e5,20:e6", "footnotes in Hebrew letters, endnotes from 5: " + Labels(document));
            TestReport.Check(document.RenderBlocks(5, 1)[0].Html.Contains(">א</sup>"), "the footnote reference is drawn in Hebrew");
            TestReport.Check(document.NoteProperties(WordDocumentNoteKind.Endnote) == new DocxNoteProperties("sectEnd", "decimal", 5, WordDocumentNoteRestart.Continuous),
                             "the dialog reads back what it set");
            string sectPr = document.BlockXml(document.BlockCount - 1);
            TestReport.Check(System.Text.RegularExpressions.Regex.IsMatch(sectPr, "<w:sectPr[^>]*><w:footnotePr><w:numFmt w:val=\"hebrew1\"/></w:footnotePr><w:endnotePr><w:pos w:val=\"sectEnd\"/><w:numFmt w:val=\"decimal\"/><w:numStart w:val=\"5\"/></w:endnotePr></w:sectPr>"),
                             "w:sectPr: w:footnotePr before w:endnotePr, pos / numFmt / numStart as LibreOffice writes them: " + sectPr);
            document.ApplyParagraphEdit(0, new DocxSetNoteProperties(WordDocumentNoteKind.Footnote, "pageBottom", "hebrew2", 1, WordDocumentNoteRestart.Continuous));
            TestReport.Check(Labels(document) == "5:fא,10:e5,20:e6" && document.NoteVersion > 0, "hebrew2: א for 1");
            document.Undo();
            TestReport.Check(document.NoteProperties(WordDocumentNoteKind.Footnote).Format == "hebrew1", "undo takes the properties back");
            TestReport.Check(Labels(document) == string.Join(",", FreshLabels(document)), "the labels after the local updates equal a fresh scan's");
            TestReport.Check(document.LiveIndexMatchesFreshScan(out string problem), "the index after the dialog equals a fresh scan: " + problem);
            TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, $"the dialog's edits, their undo and redo: no whole rescan ({DocxWindowedDocument.WholeRescansForTest - rescans})");
            bool refused = false;
            try { document.ApplyParagraphEdit(0, new DocxSetNoteProperties(WordDocumentNoteKind.Endnote, "pageBottom", "decimal", 1, WordDocumentNoteRestart.Continuous)); }
            catch (DocxEditRefusedException) { refused = true; }
            TestReport.Check(refused, "an endnote at the page's bottom is refused (ST_EdnPos has no pageBottom)");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && Labels(document) == "5:fא,10:e5,20:e6"
                             && document.NoteText(20, 0).SequenceEqual(["the endnote's text"]), "the journal replays endnotes and the note properties: " + Labels(document));
            document.SaveEdits();
        }
        using (ZipArchive zip = ZipFile.OpenRead(path))
        {
            XDocument endnotes = XDocument.Load(zip.GetEntry("word/endnotes.xml")!.Open());
            List<XElement> real = endnotes.Root!.Elements(w + "endnote").Where(n => n.Attribute(w + "type") is null).ToList();
            string types = new StreamReader(zip.GetEntry("[Content_Types].xml")!.Open()).ReadToEnd();
            string relationships = new StreamReader(zip.GetEntry("word/_rels/document.xml.rels")!.Open()).ReadToEnd();
            TestReport.Check(real.Count == 2 && endnotes.Root.Elements(w + "endnote").Count() == 4 && real[1].Value.Contains("the endnote's text")
                             && types.Contains("endnotes+xml") && relationships.Contains("/endnotes\"") && zip.GetEntry("word/footnotes.xml") is not null,
                             "saved: endnotes.xml with 2 notes + 2 separators, its content type and relationship");
            XElement settings = XDocument.Load(zip.GetEntry("word/settings.xml")!.Open()).Root!;
            string order = string.Join(",", settings.Elements().Select(e => e.Name.LocalName));
            XElement footnotePr = settings.Element(w + "footnotePr")!, endnotePr = settings.Element(w + "endnotePr")!;
            TestReport.Check(order == "defaultTabStop,footnotePr,endnotePr,compat"
                             && string.Join(",", footnotePr.Elements().Select(e => e.Name.LocalName + "=" + ((string?)e.Attribute(w + "val") ?? (string?)e.Attribute(w + "id")))) == "numFmt=hebrew1,footnote=0,footnote=1"
                             && string.Join(",", endnotePr.Elements().Select(e => e.Name.LocalName + "=" + ((string?)e.Attribute(w + "val") ?? (string?)e.Attribute(w + "id")))) == "pos=sectEnd,numFmt=decimal,numStart=5,endnote=0,endnote=1",
                             "settings.xml: footnotePr then endnotePr, the properties mirrored before the separators list: " + settings);
        }
        File.Copy(path, Path.Combine(folder, "note-endnotes-hebrew-v1.docx"), true);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(Labels(document) == "5:fא,10:e5,20:e6" && document.NoteText(20, 0)[0] == "the endnote's text", "reopened: labels and notes from the saved parts");
        }

        // two sections (a paragraph's w:sectPr with its own page size, then the body's): the dialog sets both, locally
        string twoSections = Path.Combine(folder, "two-sections-v1.docx");
        var two = new System.Text.StringBuilder();
        for (int i = 0; i < 30; i++)
            two.Append(i == 14 ? $"<w:p><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val=\"upperRoman\"/></w:footnotePr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:pPr><w:r><w:t>end of one</w:t></w:r><w:r><w:footnoteReference w:id=\"2\"/></w:r></w:p>"
                               : $"<w:p><w:r><w:t xml:space=\"preserve\">line {i}</w:t></w:r></w:p>");
        WritePackage(twoSections, two.ToString(), null, "<w:pgSz w:w=\"11906\" w:h=\"16838\"/>");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(twoSections, policy))
        {
            document.ScanAhead(int.MaxValue);
            int before = DocxWindowedDocument.WholeRescansForTest;
            document.ApplyParagraphEdit(0, new DocxSetNoteProperties(WordDocumentNoteKind.Footnote, "pageBottom", "hebrew1", 1, WordDocumentNoteRestart.Continuous));
            string first = document.BlockXml(14), last = document.BlockXml(document.BlockCount - 1);
            TestReport.Check(first.Contains("<w:footnotePr><w:numFmt w:val=\"hebrew1\"/></w:footnotePr><w:pgSz") && last.Contains("<w:sectPr><w:footnotePr><w:numFmt w:val=\"hebrew1\"/></w:footnotePr><w:pgSz")
                             && Labels(document) == "14:fא" && DocxWindowedDocument.WholeRescansForTest == before && document.LiveIndexMatchesFreshScan(out string twoProblem),
                             $"two sections: both w:sectPr set (the old upperRoman replaced in order), drawn in Hebrew, no whole rescan: {Labels(document)} {first}");
        }

        // the note settings undone and redone: the list of the notes has other labels, so the host is told each time (a note in the block that ends the section, and none there)
        foreach (int lastNote in new[] { 29, 20 })
        {
            string settings = Path.Combine(folder, $"note-settings-undo-{lastNote}-v1.docx");
            var three = new System.Text.StringBuilder();
            for (int i = 0; i < 30; i++)
                three.Append($"<w:p><w:r><w:t xml:space=\"preserve\">line {i}</w:t></w:r>{(i == 3 || i == 9 || i == lastNote ? $"<w:r><w:footnoteReference w:id=\"{(i == 3 ? 2 : i == 9 ? 3 : 4)}\"/></w:r>" : "")}</w:p>");
            WritePackage(settings, three.ToString());
            using DocxWindowedDocument document = DocxWindowedDocument.Open(settings, policy);
            document.ScanAhead(int.MaxValue);
            void Told(string what, Action step, string labels)
            {
                int version = document.NoteVersion;
                step();
                TestReport.Check(document.NoteVersion != version && Labels(document) == labels && Labels(document) == string.Join(",", FreshLabels(document)),
                                 $"{what}, a note in block {lastNote}: the note list is told as new ({version} -> {document.NoteVersion}), {Labels(document)}");
            }
            string arabic = $"3:f1,9:f2,{lastNote}:f3", roman = $"3:fI,9:fII,{lastNote}:fIII";
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 0, "x"));
            int typed = document.NoteVersion;
            document.ApplyParagraphEdit(3, new DocxParagraphReplaceText(0, 0, "x"));
            TestReport.Check(document.NoteVersion == typed, "typing beside a note tells nothing");
            Told("the note settings", () => document.ApplyParagraphEdit(0, new DocxSetNoteProperties(WordDocumentNoteKind.Footnote, "pageBottom", "upperRoman", 1, WordDocumentNoteRestart.Continuous)), roman);
            Told("their undo", () => document.Undo(), arabic);
            Told("their redo", () => document.Redo(), roman);
        }

        // Hebrew note numbers as Word's list formats: hebrew1 gematria (15 = טו), hebrew2 letters
        string many = Path.Combine(folder, "hebrew-numbers-v1.docx");
        var refs = new System.Text.StringBuilder();
        for (int i = 0; i < 16; i++) refs.Append($"<w:p><w:r><w:t>n</w:t></w:r><w:r><w:footnoteReference w:id=\"{i + 2}\"/></w:r></w:p>");
        WritePackage(many, refs.ToString(), null, "<w:footnotePr><w:numFmt w:val=\"hebrew1\"/></w:footnotePr>");
        using (IWordWindowedDocument drawn = WordWindowedDocumentOpener.Open(many, policy))
        {
            string fifteenth = drawn.RenderBlocks(14, 1).First().Html, sixteenth = drawn.RenderBlocks(15, 1).First().Html;
            TestReport.Check(fifteenth.Contains(">טו</sup>") && sixteenth.Contains(">טז</sup>"), "hebrew1 note numbers: 15 = טו, 16 = טז: " + fifteenth);
        }
        WritePackage(many, refs.ToString(), null, "<w:footnotePr><w:numFmt w:val=\"hebrew2\"/></w:footnotePr>");
        using (IWordWindowedDocument drawn = WordWindowedDocumentOpener.Open(many, policy))
        {
            string second = drawn.RenderBlocks(1, 1).First().Html;
            TestReport.Check(second.Contains(">ב</sup>"), "hebrew2 note numbers: 2 = ב: " + second);
        }
        TestReport.Check(FastDocView.DocxHtml.DocxNumberingDefinitions.FormatNumber(1, "chicago") == "*" && FastDocView.DocxHtml.DocxNumberingDefinitions.FormatNumber(4, "chicago") == "§"
                         && FastDocView.DocxHtml.DocxNumberingDefinitions.FormatNumber(6, "chicago") == "††", "chicago note symbols: *, †, ‡, §, then doubled (LibreOffice SYMBOL_CHICAGO)");
    }

    /// <summary>The note labels of a fresh index of the document's current body.</summary>
    private static IEnumerable<string> FreshLabels(DocxWindowedDocument document)
    {
        var body = new System.Text.StringBuilder();
        for (int block = 0; block < document.BlockCount; block++) body.Append(document.BlockXml(block));
        string path = Path.Combine(TestReport.OutputDirectory, "note-edit", "fresh-labels-v1.docx");
        string xml = body.ToString().Replace(" " + W, "");
        WritePackage(path, xml, sectPr: null, bodySectPr: false);
        using DocxWindowedDocument fresh = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        fresh.ScanAhead(int.MaxValue);
        // the notes themselves are not in this copy: only their references' labels count
        for (int block = 0; block < fresh.BlockCount; block++)
            foreach (System.Text.RegularExpressions.Match match in System.Text.RegularExpressions.Regex.Matches(fresh.RenderBlocks(block, 1)[0].Html, "data-note-kind=\"(\\w)\\w*\"[^>]*>([^<]*)</sup>"))
                yield return $"{block}:{match.Groups[1].Value}{match.Groups[2].Value}";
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

    internal static void WritePackage(string path, string body, string? footnotes = null, string? sectPr = null, bool bodySectPr = true)
    {
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/settings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml\"/>" + (footnotes is null ? "" : "<Override PartName=\"/word/footnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/>") + "</Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings\" Target=\"settings.xml\"/>" + (footnotes is null ? "" : "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes\" Target=\"footnotes.xml\"/>") + "</Relationships>");
        Entry("word/settings.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:settings {W}><w:defaultTabStop w:val=\"720\"/><w:compat/></w:settings>");
        Entry("word/document.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>{body}{(bodySectPr ? $"<w:sectPr>{sectPr}</w:sectPr>" : "")}</w:body></w:document>");
        if (footnotes is not null) Entry("word/footnotes.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:footnotes {W}>{footnotes}</w:footnotes>");
    }
}
