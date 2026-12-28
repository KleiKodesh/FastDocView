using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Edits of a body paragraph that holds a field (NOTES.md "Fields in an edited paragraph"): one that is one character is typed beside, split beside, deleted, formatted and copied
/// whole; one that is a range is typed in; in a cell too. LibreOffice's rules, by the class that edits a note's fields (<see cref="DocxNoteFields"/>, <see cref="DocxNoteFieldsTest"/>).
/// </summary>
internal static class DocxFieldTypingTest
{
    private const char Object = DocxNoteFields.FieldCharacter;
    private static readonly string Folder = Path.Combine(TestReport.OutputDirectory, "field-typing");
    private static int _files;

    private static string T(string text, string look = "") => $"<w:r>{look}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";
    private static string Char(string type, string attributes = "") => $"<w:r><w:fldChar w:fldCharType=\"{type}\"{attributes}/></w:r>";
    private static string Field(string code, string content, string attributes = "") => Char("begin", attributes) + $"<w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r>" + Char("separate") + content + Char("end");
    private static string Simple(string code, string content) => $"<w:fldSimple w:instr=\" {code} \">{content}</w:fldSimple>";
    private static string P(string content) => $"<w:p>{content}</w:p>";
    private static string Cell(string content) => "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" + content + "</w:tc></w:tr></w:tbl>";

    public static void Run()
    {
        TestReport.Step("Docx edits of body paragraphs that hold fields: typing, Enter, delete, format, copy, find, undo, the journal");
        Directory.CreateDirectory(Folder);
        RunRows();
        RunEveryEdit();
        RunRefused();
        RunPairs();
        RunDrawn();
        RunAsNotes();
        RunFind();
        RunReplaceEach();
        RunCost();
    }

    private sealed record Made(string Texts, string Xml);

    /// <summary>The blocks' texts and the saved file's body after the edits, checked on the way: undo and redo, the journal, the file opened again.</summary>
    private static Made Edited(string what, string body, params (int Block, DocxParagraphEdit Edit)[] edits)
    {
        string path = Path.Combine(Folder, $"field-typing-{++_files}-{new string([.. what.Select(c => char.IsLetterOrDigit(c) ? c : '-')])}.docx"), journals = Path.Combine(Folder, $"journals-{_files}");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        if (edits.Any(edit => edit.Edit is DocxParagraphSetStyle or DocxParagraphCreateStyle)) path = DocxFormatEditTest.WritePackage(Path.GetFileName(path), "", body);      // with a styles part
        else DocxNoteEditTest.WritePackage(path, body);
        File.Copy(path, Path.Combine(Folder, "before-" + Path.GetFileName(path)), overwrite: true);      // what Word makes of it unedited (docx-package-save.yml)
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        static string TextsOf(DocxWindowedDocument document) => string.Join("|", Enumerable.Range(0, document.BlockCount - 1).Select(document.ParagraphText));
        static string HtmlOf(DocxWindowedDocument document) => string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html));
        string texts, html;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            (string firstTexts, string firstHtml) = (TextsOf(document), HtmlOf(document));
            foreach ((int block, DocxParagraphEdit edit) in edits) document.ApplyParagraphEdit(block, edit);
            (texts, html) = (TextsOf(document), HtmlOf(document));
            while (document.CanUndo) document.Undo();
            bool isBack = TextsOf(document) == firstTexts && HtmlOf(document) == firstHtml;
            while (document.CanRedo) document.Redo();
            TestReport.Check(isBack && TextsOf(document) == texts && HtmlOf(document) == html, $"{what}: undone and made again");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && HtmlOf(document) == html, $"{what}: the journal makes the same");
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(HtmlOf(document) == html && TextsOf(document) == texts, $"{what}: saved and opened again");
        }
        return new Made(texts, BodyOf(path));
    }

    private static string BodyOf(string path)
    {
        using ZipArchive zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry("word/document.xml")!.Open());
        return reader.ReadToEnd();
    }

    private static void Check(bool isRight, string what, Made made) => TestReport.Check(isRight && !made.Xml.Contains("fdv"), $"{what}: \"{made.Texts}\"" + (isRight ? "" : $": {made.Xml}"));

    private static DocxParagraphEdit Type(int offset, string text, int length = 0) => new DocxParagraphReplaceText(offset, length, text);
    private static DocxParagraphEdit Range(int offset, int endBlock, int endOffset, params string[] lines) => new DocxParagraphReplaceRange(offset, endBlock, endOffset, lines);

    private static void RunRows()
    {
        const string bold = "<w:rPr><w:b/><w:bCs/></w:rPr>";
        string picture = "<w:r><w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:10pt;height:10pt\"/></w:pict></w:r>";
        foreach ((string name, string field) in new[]
                 {
                     ("SEQ", Field("SEQ Figure \\* ARABIC", T("7"))), ("a simple SEQ", Simple("SEQ Figure", T("7"))), ("IF", Field("IF 1 = 1 a b", T("a"))), ("a locked PAGE", Field("PAGE", T("7"), " w:fldLock=\"1\"")),
                     ("a dirty REF", Field("REF Mark", T("7"), " w:dirty=\"1\"")), ("a field in a field's code", Field($"IF 1 = </w:instrText></w:r>{Field("PAGE", T("1"))}<w:r><w:instrText xml:space=\"preserve\"> a b", T("a"))),
                     ("a field in a field's result", Field("REF Mark", T("x") + Field("PAGE", T("1")))), ("a picture in the result", Field("INCLUDEPICTURE \"a.png\"", picture)),
                 })
        {
            string body = P(T("ab") + field + T("cd")) + P(T("next"));
            Made beside = Edited($"{name}, typed beside", body, (0, Type(2, "X")), (0, Type(4, "Y")));
            Check(beside.Texts == $"abX{Object}Ycd|next" && beside.Xml.Contains(field), $"{name}: typed on both sides, the field as it was", beside);
            Made split = Edited($"{name}, Enter beside", body, (0, Range(2, 0, 2, "", "")), (1, Range(1, 1, 1, "", "")));
            Check(split.Texts == $"ab|{Object}|cd|next" && split.Xml.Contains(field), $"{name}: Enter before and after it", split);
            // Enter as the page sends it: a run and an offset in it (DocxParagraphSplit)
            foreach ((int offset, string texts) in new[] { (1, $"a|b{Object}cd|next"), (2, $"ab|{Object}cd|next"), (3, $"ab{Object}|cd|next"), (4, $"ab{Object}c|d|next") })
            {
                (int run, int within) = DocxParagraphEditor.RunAt(P(T("ab") + field + T("cd")), offset);
                Made halves = Edited($"{name}, a split at {offset}", body, (0, new DocxParagraphSplit(run, within)));
                Check(halves.Texts == texts && halves.Xml.Contains(field), $"{name}: split at {offset}", halves);
            }
            Made gone = Edited($"{name}, Backspace", body, (0, Type(2, "", 1)));
            Check(gone.Texts == "abcd|next" && !gone.Xml.Contains("fld"), $"{name}: one key takes it", gone);
            Made over = Edited($"{name}, typed over", body, (0, Range(1, 1, 2, "Z")));
            Check(over.Texts == "aZxt" && !over.Xml.Contains("fld"), $"{name}: typed over a selection with it, on into the next paragraph", over);
            Made look = Edited($"{name}, bold", body, (0, new DocxParagraphFormatRange(2, 0, 3, new DocxRunFormat(Bold: true))));
            string made = look.Xml.Substring(look.Xml.IndexOf("ab<", StringComparison.Ordinal));
            made = made.Substring(0, made.IndexOf("cd<", StringComparison.Ordinal));
            Check(made.Split("<w:r>").Length - made.Split(bold).Length is 1 or 2 && look.Xml.Contains(T("cd")) && look.Texts == $"ab{Object}cd|next", $"{name}: bold on all its runs, on nothing beside", look);
        }
        string caption = Field("SEQ Figure", T("7"));
        Made cell = Edited("in a cell", Cell(P(T("ab") + caption) + P(T("cd"))) + P(""), (0, Type(3, "X")), (0, Type(5, "Y", 1)), (0, Type(2, "", 1)));
        Check(cell.Texts == "abX\rYd|" && !cell.Xml.Contains("fld"), "a cell: typed after it, in the paragraph after, and the field deleted", cell);
        Made range = Edited("a range", P(T("ab") + Field("ADDIN Cited", T("cdef")) + T("gh")) + P(""), (0, Type(4, "X")), (0, Type(7, "Y")), (0, Type(2, "Z")));
        Check(range.Texts == "abZcdXefYgh|" && range.Xml.Contains(Char("separate") + T("cdXef") + Char("end")), "a field that is text: typed in it, and at its edges beside it", range);
        string cited = Field("ADDIN Cited", T("cdef"));
        foreach ((string key, int offset, bool isBackward) in new[] { ("Backspace right after", 6, true), ("Delete right before", 2, false) })
        {
            Made unmarked = Edited($"{key} a range", P(T("ab") + cited + T("gh")) + Cell(P(T("x")) + P(T("ab") + cited)) + P(""), (0, new DocxParagraphRemoveField(offset, isBackward)), (1, new DocxParagraphRemoveField(offset + 2, isBackward)));
            Check(unmarked.Texts == "abcdefgh|x\rabcdef|" && !unmarked.Xml.Contains("fld") && unmarked.Xml.Contains(T("cdef")), $"{key} a field that is text: the field goes, its text stays; in a cell too", unmarked);
            Made inner = Edited($"{key} one in another", P(T("ab") + Field("ADDIN Outer", cited)) + P(""), (0, new DocxParagraphRemoveField(offset, isBackward)));
            Check(inner.Xml.Contains(P(T("ab") + cited)), $"{key} two that end together: the outer one goes", inner);
            string link = P(T("ab") + Field("HYPERLINK \"http://a.example/\"", T("cdef")));
            TestReport.Check(DocxNoteFields.WithoutFieldBeside(link, offset, isBackward) == link, $"{key} a link: it stays (LibreOffice has a look there, no field mark)");
        }
        Made splitLink = Edited("a link", P(T("ab") + Field("HYPERLINK \"http://a.example/\"", T("cdef")) + T("gh")) + P(""), (0, Range(4, 0, 4, "", "")));
        Check(splitLink.Texts == "ab" + "cd|efgh|" && splitLink.Xml.Split("HYPERLINK").Length == 3, "Enter in a link made of w:fldChar: a link in both paragraphs", splitLink);
        Made entry = Edited("a contents entry", P("<w:hyperlink w:anchor=\"Mark\">" + T("Title") + "<w:r><w:tab/></w:r>" + Field("PAGEREF Mark \\h", T("7")) + "</w:hyperlink>") + P(""), (0, Type(5, "X")));
        Check(entry.Texts == $"TitleX\t{Object}|" && entry.Xml.Contains(Field("PAGEREF Mark \\h", T("7"))), "a link holding a page number: typed in its text", entry);
        foreach (string revision in new[] { "ins", "del" })
        {
            // a deletion as Word writes it: w:delText and w:delInstrText (Word calls a file with w:t in w:del corrupted)
            string content = revision == "ins" ? caption : caption.Replace("w:instrText", "w:delInstrText").Replace("w:t>", "w:delText>").Replace("<w:t ", "<w:delText ");
            string tracked = $"<w:{revision} w:id=\"9\" w:author=\"a\">{content}</w:{revision}>";
            Made made = Edited($"w:{revision}", P(T("ab") + tracked + T("cd")) + P(""), (0, Type(2, "X")));
            Check(made.Texts == "abXcd|" && made.Xml.Contains(tracked), $"a field in w:{revision} stays as it is, its text not counted, as any there", made);
        }
        Made noted = Edited("a note's mark beside", P(T("ab") + caption + T("cd")) + P(""), (0, new DocxParagraphInsertNote(3, WordDocumentNoteKind.Footnote)));
        Check(noted.Xml.IndexOf("footnoteReference", StringComparison.Ordinal) > noted.Xml.LastIndexOf("\"end\"", StringComparison.Ordinal) && noted.Xml.Contains(caption), "a note put in after it", noted);
        string mark = "<w:r><w:footnoteReference w:id=\"1\"/></w:r>";
        foreach ((string way, DocxParagraphEdit edit, string made) in new (string, DocxParagraphEdit, string)[]
        {
            ("typed", new DocxParagraphReplaceText(3, 0, "X") { NoteMarksBefore = 1 }, mark + T("X")), ("Enter", Range(3, 0, 3, "", "") with { NoteMarksBefore = 1 }, mark + "</w:p>"),
            ("a line pasted", Range(3, 0, 3, "X") with { NoteMarksBefore = 1 }, mark + T("X")),
        })
        {
            string marked = DocxParagraphEditor.Text(P(T("ab") + caption + mark + T("cd")));
            List<string> after = edit is DocxParagraphReplaceText ? DocxPlaceMarks.BehindNoteMarks(P(T("ab") + caption + mark + T("cd")), 3, 1, xml => [DocxParagraphEditor.ReplaceText(xml, 4, 0, "X")])!
                : DocxParagraphEditor.ReplaceRange([P(T("ab") + caption + mark + T("cd"))], 3, 3, ((DocxParagraphReplaceRange)edit).Lines, noteMarksBefore: 1);
            string whole = string.Concat(after).Replace(" xml:space=\"preserve\"", "");
            TestReport.Check(marked == $"ab{Object}cd" && whole.Contains(made.Replace(" xml:space=\"preserve\"", "")) && whole.Contains(caption.Replace(" xml:space=\"preserve\"", "")), $"{way} behind a note's mark that stands after a field: {whole}");
        }
        string between = P(T("one")) + P(T("x") + caption + T("y")) + P(cited) + P(T("two"));
        Made taken = Edited("a deletion over paragraphs with fields", between + P(""), (0, Range(1, 3, 1, "")));
        Check(taken.Texts == "owo|" && !taken.Xml.Contains("fld"), "a deletion over paragraphs between that hold fields takes them", taken);
        TestReport.Check(DocxWordAt.Of(P(T("ab") + caption + T("cdef gh")), 5) == (3, 7) && DocxWordAt.Of(P(T("ab") + caption + T("cd")), 2) == (2, 2), "a format at the caret: the word beside the field, not over it");
        Made kept = Edited("a bookmark's end in it", P("<w:bookmarkStart w:id=\"4\" w:name=\"Half\"/>" + T("ab") + Field("SEQ Figure", T("7") + "<w:bookmarkEnd w:id=\"4\"/>") + T("cd")) + P(""), (0, Type(2, "", 1)));
        Check(kept.Texts == "abcd|" && kept.Xml.Contains("<w:bookmarkEnd w:id=\"4\"/>") && !kept.Xml.Contains("fld"), "a field deleted leaves the end of a bookmark begun before it", kept);
    }

    /// <summary>
    /// A character of two units: every edit with a place inside one is refused and leaves nothing behind (LibreOffice's commands never make such a place: node.cxx SwContentNode::GoNext, GoPrevious),
    /// whole ones are taken whole; and the document tells how long the letter beside a caret is.
    /// </summary>
    private static void RunPairs()
    {
        const string Pair = "\U0001F600";
        string path = Path.Combine(Folder, "field-typing-pairs.docx");
        string rows = Cell(P(T("a" + Pair)) + P(T(Pair + "b"))).Replace("</w:tr>", "</w:tr><w:tr><w:tc>" + P(T(Pair + "z")) + "</w:tc></w:tr>");
        string link = $"<w:hyperlink w:anchor=\"x\">{T("l" + Pair + "k")}</w:hyperlink>";
        DocxNoteEditTest.WritePackage(path, P(T("ab" + Pair + "cd")) + P(T("ab") + T(Pair, "<w:rPr><w:b/></w:rPr>") + T("cd")) + rows + P(link + T("e")) + P(T("\tab" + Pair + "&amp;")) + P(""));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string Whole() => string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
        string before = Whole();
        void Refused(string what, int block, DocxParagraphEdit edit)
        {
            string? said = null;
            try { document.ApplyParagraphEdit(block, edit); }
            catch (DocxPlaceOutsideParagraphException exception) { said = $"{exception.Block}"; }
            TestReport.Check(said == $"{block}" && Whole() == before && !document.CanUndo, $"{what}: a place inside a character of two units is refused, told with its block, nothing changed ({said ?? "made"})");
        }
        // block, the place inside its pair, the pair's row or link or not
        foreach ((int block, int inside) in new[] { (0, 3), (1, 3), (2, 2), (2, 5), (2, 9), (3, 2), (4, 4) })
        {
            string at = $"block {block} place {inside}";
            Refused($"{at}, the first half deleted", block, new DocxParagraphReplaceText(inside - 1, 1, ""));
            Refused($"{at}, the second half deleted", block, new DocxParagraphReplaceText(inside, 1, ""));
            Refused($"{at}, typed", block, new DocxParagraphReplaceText(inside, 0, "x"));
            Refused($"{at}, typed over a half", block, new DocxParagraphReplaceText(inside, 1, "x"));
            Refused($"{at}, a range from it", block, new DocxParagraphReplaceRange(inside, block, inside + 1, [""]));
            Refused($"{at}, a range to it", block, new DocxParagraphReplaceRange(inside - 1, block, inside, ["x"]));
            Refused($"{at}, Enter", block, new DocxParagraphReplaceRange(inside, block, inside, ["", ""]));
            Refused($"{at}, bold", block, new DocxParagraphFormatRange(inside, block, inside + 1, new DocxRunFormat(Bold: true)));
        }
        Refused("a range over two paragraphs", 0, new DocxParagraphReplaceRange(3, 1, 1, [""]));
        Refused("a split", 0, new DocxParagraphSplit(0, 3));

        void Same(string want, string read, string what) => TestReport.Check(read == want, $"{what} (read {read}, want {want})");
        int Length(int block, int offset, bool backward)
        {
            try { return document.CharacterLengthBeside(block, offset, backward); }
            catch (DocxPlaceOutsideParagraphException exception) { return exception.Block == block ? -1 : -2; }
        }
        Same("1 2 2 1 -1 -1 -1 -1", string.Join(" ", Length(0, 2, true), Length(0, 4, true), Length(0, 2, false), Length(0, 4, false), Length(0, 3, true), Length(0, 3, false), Length(0, 0, true), Length(0, 6, false)),
            "the letter beside a caret: one unit, two, none at the paragraph's edges or inside one");
        Same("2 2 2 2", string.Join(" ", Length(1, 4, true), Length(1, 2, false), Length(3, 3, true), Length(4, 5, true)), "the same in a run of its own, a link, and beside a tab and an escaped character");
        // the cell's text: a, the pair, a paragraph's end, the pair, b, the cell's end; the next row: the pair, z
        Same("2 1 1 2 1 0 0 2 1 -1", string.Join(" ", Length(2, 3, true), Length(2, 3, false), Length(2, 4, true), Length(2, 4, false), Length(2, 6, false), Length(2, 7, false), Length(2, 8, true), Length(2, 8, false), Length(2, 10, false), Length(2, 11, false)),
            "the same in a table: its paragraphs' end is a letter, a cell's edge none");
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(2, 2, ""));
        document.ApplyParagraphEdit(2, new DocxParagraphReplaceText(8, 2, ""));
        TestReport.Check(document.ParagraphText(0) == "abcd" && document.ParagraphText(2) == $"a{Pair}\r{Pair}b\az", "the whole character goes, in a paragraph and in a cell");
        document.Undo();
        document.Undo();
        TestReport.Check(Whole() == before, "and comes back");
    }

    private static void RunRefused()
    {
        string over = P(T("ab") + Char("begin") + "<w:r><w:instrText> TOC </w:instrText></w:r>" + Char("separate") + T("cd")) + P(T("ef")) + P(T("gh") + Char("end") + T("ij")) + P("");
        string path = Path.Combine(Folder, "field-typing-over.docx");
        DocxNoteEditTest.WritePackage(path, over + P(T("ab") + Field("ADDIN x", T("cdef"))) + P(""));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        DocxEditRefusal? Refusal(int block, DocxParagraphEdit edit)
        {
            try { document.ApplyParagraphEdit(block, edit); return null; }
            catch (DocxEditRefusedException exception) { return exception.Reason; }
        }
        TestReport.Check(Refusal(0, Type(0, "X")) == DocxEditRefusal.Field && Refusal(2, Type(0, "X")) == DocxEditRefusal.Field && Refusal(0, Range(1, 1, 1, "")) == DocxEditRefusal.Field && !document.CanUndo,
            "a paragraph with one end of a field over several is refused, as before");
        TestReport.Check(Refusal(1, Type(1, "X")) is null && document.ParagraphText(1) == "eXf", "the paragraph between its ends is edited");
        TestReport.Check(Refusal(4, Range(4, 4, 4, "", "")) == DocxEditRefusal.Field && document.ParagraphText(4) == "abcdef", "Enter in a field that is text, not a link: refused, nothing changed");
    }

    /// <summary>The edits the page sends, each beside a field, before it and after it, as KitveiHakodesh's FastDocViewOpenDocuments.ApplyEditActionCore makes them (typing, Enter, a deletion and a character format: <see cref="RunRows"/>).</summary>
    private static void RunEveryEdit()
    {
        string field = Field("SEQ Figure", T("7"));
        string body = P(T("ab") + field + T("cd")) + P(field + T("next")) + P("");
        string cells = "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr>"
            + string.Concat(new[] { T("ab") + field, field + T("cd") }.Select(content => "<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>" + P(content) + "</w:tc>")) + "</w:tr></w:tbl>" + P("");
        DocxPastedParagraph Pasted(string text) => new([new DocxPastedRun(text, new DocxRunFormat(Italic: true))], null, null, null, 0);
        foreach (int at in new[] { 2, 3 })
        {
            (string before, string after) = at == 2 ? ("ab", $"{Object}cd") : ($"ab{Object}", "cd");
            Row($"a pasted word at {at}", $"{before}X{after}|{Object}next", new DocxParagraphReplaceRangeFormatted(at, 0, at, [Pasted("X")]));
            Row($"two pasted paragraphs at {at}", $"{before}X|Y{after}|{Object}next", new DocxParagraphReplaceRangeFormatted(at, 0, at, [Pasted("X"), Pasted("Y")]));
            Row($"two pasted lines at {at}", $"{before}X|Y{after}|{Object}next", Range(at, 0, at, "X", "Y"));
            Row($"a line break at {at}", $"{before}\n{after}|{Object}next", Type(at, "\n"));
            foreach (WordDocumentNoteKind kind in new[] { WordDocumentNoteKind.Footnote, WordDocumentNoteKind.Endnote })
                Row($"a {kind} at {at}", $"ab{Object}cd|{Object}next", new DocxParagraphInsertNote(at, kind), "noteReference ");
            Row($"a table at {at}", null, new DocxInsertTable(at, 1, 2), "<w:tbl>");
        }
        Row("joined with a paragraph that begins with one", $"ab{Object}cd{Object}next", new DocxParagraphJoinNext());
        Row("a style", $"ab{Object}cd|{Object}next", new DocxParagraphSetStyle(1, "heading 1", null, 2, 1), "<w:pStyle ");
        Row("a style made of its look", $"ab{Object}cd|{Object}next", new DocxParagraphCreateStyle(0, "Mine", 2, 3), "<w:pStyle ");
        Row("centred", $"ab{Object}cd|{Object}next", new DocxParagraphSetFormat(1, new DocxParagraphFormat { Alignment = "center" }, 2, 1), "<w:jc ");
        Row("sorted (the shown number counts: 7next before ab7cd)", $"{Object}next|ab{Object}cd", new DocxParagraphSort(1));
        Row("a replace beside it", $"ab{Object}X|{Object}next", new DocxParagraphReplacePlain(0, 1, 5, new DocxPlainFind("cd", false, false), new DocxReplaceText("X", false, false)));
        Row("replaces beside both", $"aX{Object}cd|{Object}Yext", new DocxParagraphReplaceEach(1, [new DocxTextChange(0, 1, 0, 2, "X"), new DocxTextChange(1, 1, 1, 2, "Y")]));
        foreach (DocxTableCommand command in new[] { DocxTableCommand.InsertRowsBelow, DocxTableCommand.InsertColumnsAfter, DocxTableCommand.MergeCells })
            Row($"{command} in cells", null, new DocxTableEdit(2, 6, command), null, cells);
        Row("a cell split", null, new DocxSplitCell(2, 2, 1, 2), null, cells);

        void Row(string what, string? texts, DocxParagraphEdit edit, string? holds = null, string? of = null)
        {
            try
            {
                Made made = Edited("every edit, " + what, of ?? body, (0, edit));
                Check((texts is null || made.Texts == texts + "|") && made.Xml.Split(field).Length == 3 && (holds is null || made.Xml.Contains(holds)), $"every edit, {what}: both fields as they were", made);
            }
            catch (DocxEditRefusedException exception) { TestReport.Check(false, $"every edit, {what}: refused: {exception.Message}"); }
        }
    }

    /// <summary>The text the page counts in a block's drawing is the edits' text.</summary>
    private static void RunDrawn()
    {
        string[] codes = ["PAGE", "NUMPAGES", "SECTION", "REF Mark", "NOTEREF Mark", "PAGEREF Mark", "STYLEREF Normal", "DATE", "TIME", "SEQ x", "SEQ x \\h", "IF 1 = 1 a b", "AUTHOR", "INFO Title", "MERGEFIELD x", "QUOTE x", "ADDIN x", "FORMTEXT", "XE x",
            "DOCPROPERTY Title", "= 1 + 1", "SYMBOL 65", "MACROBUTTON x y", "HYPERLINK \"http://a.example/\""];
        var different = new List<string>();
        string path = Path.Combine(Folder, "field-typing-drawn.docx");
        IEnumerable<string> Paragraphs(string code) => new[] { Field(code, T("77")), Simple(code.Replace("\"", "&quot;"), T("77")), "<w:hyperlink w:anchor=\"Mark\">" + T("l") + Field(code, T("77")) + "</w:hyperlink>" }.Select(field => P(T("aa") + field + T("bb")));
        List<string> blocks = [.. codes.SelectMany(Paragraphs), .. codes.SelectMany(code => Paragraphs(code).Select(Cell))];
        DocxNoteEditTest.WritePackage(path, string.Concat(blocks) + P(""));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        foreach (WordDocumentBlockHtml block in document.RenderBlocks(0, blocks.Count))
        {
            string drawn = DocxNoteFieldsTest.DrawnText(block.Html), text = document.ParagraphText(block.BlockIndex);
            if (drawn != text) different.Add($"{blocks[block.BlockIndex]}: {text} drawn {drawn}: {block.Html}");
        }
        TestReport.Check(different.Count == 0, $"{blocks.Count} blocks with a field: the drawing's text is the edits' text" + (different.Count == 0 ? "" : $", {different.Count} not: " + string.Join("\n", different.Take(6))));
    }

    /// <summary>Every edit of one paragraph gives what the same edit gives in a note (whose random checks are <see cref="DocxNoteFieldsTest"/>'s), but for a field made to run over two paragraphs.</summary>
    private static void RunAsNotes()
    {
        var different = new List<string>();
        int edits = 0, refused = 0;
        for (int seed = 0; seed < 1500; seed++)
        {
            var random = new Random(seed);
            string Content(int depth) => string.Concat(Enumerable.Range(0, random.Next(1, 5)).Select(_ => random.Next(depth > 2 ? 4 : 8) switch
            {
                0 or 1 => T(((char)('a' + random.Next(26))).ToString()), 2 => Field("PAGE", T("7")), 3 => Simple("SEQ x", T("7")), 4 => Field("ADDIN x", Content(depth + 1)),
                5 => Field("HYPERLINK \"http://a.example/\"", Content(depth + 1)), 6 => Char("begin") + "<w:r><w:instrText> XE x </w:instrText></w:r>" + Char("end"), _ => "<w:hyperlink w:anchor=\"Mark\">" + Content(depth + 1) + "</w:hyperlink>",
            }));
            string paragraph = P(Content(0)), second = P(Content(0));
            int length = DocxParagraphEditor.Text(paragraph).Length;
            int from = random.Next(length + 1), to = random.Next(DocxParagraphEditor.Text(second).Length + 1);
            foreach (string[] lines in new[] { new[] { "" }, ["X"], ["", ""], ["X", "Y"] })
                foreach (string[] held in new[] { new[] { paragraph }, [paragraph, second] })
                {
                    int end = held.Length == 1 ? random.Next(from, length + 1) : to;
                    List<string> made;
                    try { made = DocxParagraphEditor.ReplaceRange(held, from, end, lines); }
                    catch (DocxEditRefusedException) { refused++; continue; }
                    edits++;
                    if (!made.SequenceEqual(DocxNoteFields.WithRange(held, from, end, lines))) different.Add($"{seed} {from}-{end} [{string.Join("|", lines)}] {string.Concat(held)}: {string.Concat(made)}");
                }
        }
        TestReport.Check(different.Count == 0 && edits > 5000, $"{edits} edits as in a note ({refused} refused)" + (different.Count == 0 ? "" : $", {different.Count} not: " + string.Join("\n", different.OrderBy(one => one.Length).Take(4))));
    }

    private static void RunFind()
    {
        string path = Path.Combine(Folder, "field-typing-find.docx");
        DocxNoteEditTest.WritePackage(path, P(T("one ") + Field("SEQ Figure", T("one")) + T(" one")) + P(T("a") + Simple("SEQ Figure", T("7")) + T("b")) + Cell(P(T("one") + Field("PAGE", T("7")))) + P(""));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        DocxFindTexts read = document.FindTexts(0, 3);
        TestReport.Check(read.Texts[0] == $"one {Object} one" && read.Texts[1] == $"a{Object}b", "find reads a field as one character");
        int Found(string query) => new DocxPlainFind(query, matchCase: true, wholeWord: false).StartsIn(read.Texts[1].AsSpan(), read.Marks[1], 0, int.MaxValue)?.Count ?? 0;
        TestReport.Check(Found("a") == 1 && Found("b") == 1 && Found($"a{Object}b") == 0 && Found($"{Object}") == 0, "no match takes it");
        string xml = document.BlockXml(0);
        string replaced = DocxParagraphSearch.ReplacePlaces(xml, [0, 3, 6, 3], "two");
        TestReport.Check(replaced.Contains(Field("SEQ Figure", T("one"))) && DocxParagraphEditor.Text(replaced) == $"two {Object} two", "a replace beside it, its own text left");
        TestReport.Check(document.SelectionText(0, 0, 0, 9) == "one 1 one" && document.SelectionHtml(0, 0, 0, 9).Contains("one 1 one") && document.SelectionText(1, 0, 1, 3) == "a2b" && document.SelectionText(2, 0, 2, 4) == "one7" && document.SelectionText(2, 1, 2, 4) == "ne7", $"copied: the text it shows: \"{document.SelectionText(0, 0, 0, 9)}\"");
    }

    /// <summary>A letter and an Enter in a paragraph with 100 fields beside one with as many plain runs (the times are told; only an absurd one fails here).</summary>
    /// <summary>Many places of one paragraph replaced at once: a range whose text goes whole stays, empty, one a change runs past goes, and the text stands where the first character replaced was.</summary>
    private static void RunReplaceEach()
    {
        string Cited(string text) => Field("ADDIN Zotero", text.Length == 0 ? "" : T(text));
        string line = P(T("ab") + Cited("cd") + T("ef") + Cited("gh") + T("ij"));
        string Made(params (int, int, string)[] changes) => DocxParagraphEditor.ReplaceEach(line, changes);
        TestReport.Check(Made((0, 1, "x"), (3, 4, "y"), (4, 5, "z"), (9, 10, "w")) == P(T("xb") + Cited("cy") + T("zf") + Cited("gh") + T("iw")), "places in and beside ranges: " + Made((0, 1, "x"), (3, 4, "y"), (4, 5, "z"), (9, 10, "w")));
        TestReport.Check(Made((2, 4, ""), (5, 9, "")) is var emptied && emptied.Contains("ADDIN") && emptied.IndexOf("ADDIN", StringComparison.Ordinal) == emptied.LastIndexOf("ADDIN", StringComparison.Ordinal) && DocxParagraphEditor.Text(emptied) == "abej",
                         "one emptied stays, one run past goes: " + emptied);
        TestReport.Check(Made((5, 8, "n")) == P(T("ab") + Cited("cd") + T("en") + Cited("") + T("ij")), "from before a range to its end: the text where the first character was: " + Made((5, 8, "n")));

        string path = Path.Combine(Folder, "field-typing-refused.docx");
        DocxNoteEditTest.WritePackage(path, string.Concat(Enumerable.Range(0, 4).Select(i => P(T("one ")))) + line.Replace("ab", "one") + Cell(P(T("ab"))) + P(""));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        int block = -2;
        try { document.ApplyParagraphEdit(0, new DocxParagraphReplaceEach(4, [new(0, 0, 0, 1, "a\nb"), new(4, 3, 4, 4, "a\nb")])); }
        catch (DocxEditRefusedException exception) { block = exception.Block; }
        TestReport.Check(block == 4 && !document.CanUndo, $"a Replace All with a line break refused for one place in a range tells the block ({block})");
        // a Backspace asks for the field first (the service), then takes a letter: with no field beside, the asking is no edit
        TestReport.Check(!document.ApplyParagraphEdit(4, new DocxParagraphRemoveField(4, true)).Changed && !document.CanUndo && !document.HasEdits && document.ApplyParagraphEdit(4, new DocxParagraphRemoveField(5, true)).Changed, "no field beside the place: no edit, no undo step");
        document.Undo();
        TestReport.Check(!document.ApplyParagraphEdit(5, new DocxParagraphRemoveField(1, true)).Changed && !document.CanUndo, "in a cell too");
    }

    private static void RunCost()
    {
        string plain = P(string.Concat(Enumerable.Range(0, 500).Select(_ => T("word ")))), fields = P(string.Concat(Enumerable.Range(0, 100).Select(_ => T("word ") + Field("SEQ Figure", T("7")))));
        double Time(string paragraph, params string[] lines)
        {
            DocxParagraphEditor.ReplaceRange([paragraph], 3, 3, lines);
            var watch = System.Diagnostics.Stopwatch.StartNew();
            for (int i = 0; i < 20; i++) DocxParagraphEditor.ReplaceRange([paragraph], 3, 3, lines);
            return watch.Elapsed.TotalMilliseconds / 20;
        }
        double letter = Time(fields, "x"), enter = Time(fields, "", ""), draw = 0;
        var drawing = System.Diagnostics.Stopwatch.StartNew();
        for (int i = 0; i < 20; i++) DocxNoteFields.ForDrawing(fields, false);
        draw = drawing.Elapsed.TotalMilliseconds / 20;
        TestReport.Check(letter < 100 && enter < 100, $"100 fields: a letter {letter:0.00} ms, Enter {enter:0.00} ms, marked for drawing {draw:0.00} ms; 500 plain runs: {Time(plain, "x"):0.00}, {Time(plain, "", ""):0.00} ms");

        // one go over the paragraph however many fields it has: ten times the fields, ten times the time (the square of it would be a hundred)
        foreach (string code in new[] { "ADDIN Zotero", "HYPERLINK \"http://a.b\"", "SEQ Figure" })
        {
            (double Letter, double Draw, double Each) Of(int count)
            {
                string paragraph = P(string.Concat(Enumerable.Range(0, count).Select(_ => T("word ") + Field(code, T("7")))));
                int length = DocxParagraphEditor.Text(paragraph).Length;
                (int, int, string)[] each = [.. Enumerable.Range(0, count).Select(i => (i * 6, i * 6 + 4, "text"))];
                double Best(Action work)
                {
                    double best = double.MaxValue;
                    for (int i = 0; i < 4; i++)
                    {
                        var watch = System.Diagnostics.Stopwatch.StartNew();
                        work();
                        best = Math.Min(best, watch.Elapsed.TotalMilliseconds);
                    }
                    return best;
                }
                return (Best(() => DocxParagraphEditor.ReplaceRange([paragraph], length, length, ["x"])), Best(() => DocxNoteFields.ForDrawing(paragraph, false)), Best(() => DocxParagraphEditor.ReplaceEach(paragraph, each)));
            }
            Of(40);
            var (few, many) = (Of(100), Of(1000));
            TestReport.Check(many.Letter < 40 * few.Letter + 5 && many.Draw < 40 * few.Draw + 5 && many.Each < 40 * few.Each + 5,
                $"{code}: 100 and 1,000 fields: a letter {few.Letter:0.00}, {many.Letter:0.00} ms; read {few.Draw:0.00}, {many.Draw:0.00} ms; Replace All {few.Each:0.00}, {many.Each:0.00} ms");
        }
    }
}
