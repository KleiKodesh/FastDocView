using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A note that holds fields, edited as the page edits it (<see cref="DocxParagraphEditNote"/> on the texts of <see cref="DocxWindowedDocument.NoteForEditing"/>):
/// the field and its code are in the saved file byte for byte, what is typed at its edges is where LibreOffice puts it (NOTES.md "Fields in an edited note"),
/// each edit is one undo step, and the journal makes the same note again.
/// </summary>
public static class DocxNoteFieldsTest
{
    private const char Object = DocxNoteFields.FieldCharacter;
    private static readonly string Folder = Path.Combine(TestReport.OutputDirectory, "note-edit");
    private static int _files;

    private static string Run(string text, string look = "") => $"<w:r>{look}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";
    private static string Begin(string code, string attributes = "") =>
        $"<w:r><w:fldChar w:fldCharType=\"begin\"{attributes}/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
    private const string End = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
    private static string Field(string code, string result, string attributes = "") => Begin(code, attributes) + Run(result) + End;
    private static string Paragraph(string content) => $"<w:p>{content}</w:p>";
    private static DocxNoteStep Replace(int from, int offset, int to, int endOffset, params string[] lines) => new(from, new DocxParagraphReplaceRange(offset, to, endOffset, lines));

    /// <summary>The note's texts and its XML in the saved file after <paramref name="steps"/> (one edit each), checked on the way: undo, redo, the journal, the file opened again.</summary>
    private static (string Texts, string Xml, string Html) Edited(string what, string note, params DocxNoteStep[] steps) => EditedAs($"note-fields-{++_files}.docx", what, note, steps);
    internal static (string Texts, string Xml, string Html) EditedAs(string file, string what, string note, params DocxNoteStep[] steps)
    {
        string path = Path.Combine(Folder, file), journals = Path.Combine(Folder, "journals-" + Path.GetFileNameWithoutExtension(file));
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        const string reference = "<w:p><w:r><w:t>one</w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>";
        DocxNoteEditTest.WritePackage(path, "<w:p><w:bookmarkStart w:id=\"5\" w:name=\"Mark\"/><w:r><w:t>zero</w:t></w:r><w:bookmarkEnd w:id=\"5\"/></w:p>" + reference, DocxNoteEditTest.Separators + $"<w:footnote w:id=\"1\">{note}</w:footnote>");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        static string TextsOf(DocxWindowedDocument document) => string.Join("|", document.NoteForEditing(1, 0).Paragraphs.Select(text => text ?? "(not edited)"));
        string texts, html;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            string first = TextsOf(document);
            foreach (DocxNoteStep step in steps) document.ApplyParagraphEdit(1, new DocxParagraphEditNote(0, [step]));
            (texts, html) = (TextsOf(document), document.NoteForEditing(1, 0).Html);
            foreach (DocxNoteStep _ in steps) document.Undo();
            bool isBack = TextsOf(document) == first;
            foreach (DocxNoteStep _ in steps) document.Redo();
            TestReport.Check(isBack && TextsOf(document) == texts && document.NoteForEditing(1, 0).Html == html, $"{what}: undone and made again");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.NoteForEditing(1, 0).Html == html, $"{what}: the journal makes the same note");
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.NoteForEditing(1, 0).Html == html && TextsOf(document) == texts, $"{what}: saved and opened again");
        }
        using ZipArchive zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry("word/footnotes.xml")!.Open());
        string xml = reader.ReadToEnd().Replace(" />", "/>");      // (the part is written with a space there)
        TestReport.Check(!xml.Contains("fdvField"), $"{what}: no mark of the editor in the file");
        return (texts, xml.Substring(xml.IndexOf("w:id=\"1\"", StringComparison.Ordinal)), html);
    }

    private static void Check(bool isTrue, string what, (string Texts, string Xml, string Html) made) => TestReport.Check(isTrue, isTrue ? what : $"{what}: \"{made.Texts}\" {made.Xml}");
    private static int Count(string text, string part) => (text.Length - text.Replace(part, "").Length) / part.Length;

    public static void Run()
    {
        TestReport.Step("Fields in an edited note: kept byte for byte, their edges, deletions, a field over several paragraphs");
        Directory.CreateDirectory(Folder);
        // one character of the text: typed beside, never inside
        foreach ((string code, string attributes) in new[] { ("PAGE", ""), ("REF Mark \\h", ""), ("NOTEREF Mark", ""), ("PAGE", " w:fldLock=\"1\""), ("QUOTE \"x\"", " w:dirty=\"1\"") })
        {
            string field = Field(code, "7", attributes), note = Paragraph(Run("aa ") + field + Run(" bb"));
            string named = code + attributes;
            var before = Edited($"{named}, typed before", note, Replace(0, 3, 0, 3, "X"));
            Check(before.Texts == $"aa X{Object} bb" && before.Xml.Contains(field) && before.Xml.IndexOf('X') < before.Xml.IndexOf("begin", StringComparison.Ordinal), $"{named}: typed right before it", before);
            var after = Edited($"{named}, typed after", note, Replace(0, 4, 0, 4, "X"));
            Check(after.Texts == $"aa {Object}X bb" && after.Xml.Contains(field) && after.Xml.IndexOf('X') > after.Xml.LastIndexOf("\"end\"", StringComparison.Ordinal), $"{named}: typed right after it", after);
            Check(Count(after.Html, "field-object") == 1, $"{named}: drawn in an element of its own", after);
            var deleted = Edited($"{named}, deleted across", note, Replace(0, 1, 0, 6, ""));
            Check(deleted.Texts == "ab" && !deleted.Xml.Contains("fldChar") && !deleted.Xml.Contains("instrText"), $"{named}: a deletion over it takes it whole", deleted);
            var split = Edited($"{named}, Enter before", note, Replace(0, 3, 0, 3, "", ""));
            Check(split.Texts == $"aa |{Object} bb" && split.Xml.Contains(field), $"{named}: Enter right before it", split);
        }
        // a range of text: typed in; at its edges beside it, as at a link's
        foreach ((string code, string attributes) in new[] { ("HYPERLINK \"http://a.example/\"", ""), ("ADDIN Cited 1", ""), ("ADDIN Cited 1", " w:fldLock=\"1\"") })
        {
            string open = Begin(code, attributes), field = open + Run("cdef") + End, note = Paragraph(Run("aa ") + field + Run(" bb"));
            string named = code + attributes;
            var before = Edited($"{named}, typed before", note, Replace(0, 3, 0, 3, "X"));
            Check(before.Texts == "aa Xcdef bb" && before.Xml.Contains(field), $"{named}: typed right before it", before);
            var after = Edited($"{named}, typed after", note, Replace(0, 7, 0, 7, "X"));
            Check(after.Texts == "aa cdefX bb" && after.Xml.Contains(field), $"{named}: typed right after it", after);
            var inside = Edited($"{named}, typed inside", note, Replace(0, 5, 0, 5, "X"));
            Check(inside.Texts == "aa cdXef bb" && inside.Xml.Contains(open + Run("cdXef") + End), $"{named}: typed in its text", inside);
            var part = Edited($"{named}, deleted in part", note, Replace(0, 1, 0, 5, ""));
            Check(part.Texts == "aef bb" && part.Xml.Contains(open + Run("ef") + End), $"{named}: a deletion of part of its text leaves it", part);
            var whole = Edited($"{named}, deleted", note, Replace(0, 1, 0, 9, ""));
            Check(whole.Texts == "ab" && !whole.Xml.Contains("fldChar"), $"{named}: a deletion over it takes it whole", whole);
            var bold = Edited($"{named}, made bold", note, new DocxNoteStep(0, new DocxParagraphFormatRange(0, 0, 10, new DocxRunFormat(Bold: true))));
            Check(bold.Texts == "aa cdef bb" && Count(bold.Xml, "<w:b/>") == Count(bold.Xml, "<w:r>") && bold.Xml.Contains(code.Replace("\"", "&quot;")) | bold.Xml.Contains(code), $"{named}: a format goes on all of its runs", bold);
        }
        RunOverParagraphs();
        RunSimple();
        RunHidden();
        RunNotEdited();
        RunAsBefore();
    }

    /// <summary>Enter in the text of a field LibreOffice knows only as a field mark: one field over two paragraphs; an end alone is never deleted.</summary>
    private static void RunOverParagraphs()
    {
        string open = Begin("ADDIN Cited 1"), note = Paragraph(Run("aa ") + open + Run("cdef") + End + Run(" bb"));
        DocxNoteStep enter = Replace(0, 5, 0, 5, "", "");
        var split = EditedAs("note-field-split.docx", "Enter in a field", note, enter);
        Check(split.Texts == "aa cd|ef bb" && split.Xml.Contains(open + Run("cd") + "</w:p>") && split.Xml.Contains(Run("ef") + End) && Count(split.Xml, "\"begin\"") == 1 && Count(split.Xml, "\"end\"") == 1,
            "Enter in a field's text: it begins in one paragraph and ends in the next", split);
        var typed = Edited("typed in both", note, enter, Replace(0, 4, 0, 4, "X"), Replace(1, 1, 1, 1, "Y"), Replace(1, 3, 1, 3, "Z"));
        Check(typed.Texts == "aa cXd|eYfZ bb" && typed.Xml.Contains(open + Run("cXd") + "</w:p>") && Count(typed.Xml, End) == 1, "typed in both paragraphs of the field", typed);
        var joined = Edited("joined again", note, enter, Replace(0, 5, 1, 0, ""));
        Check(joined.Texts == "aa cdef bb" && joined.Xml.Contains(open + Run("cd") + Run("ef") + End), "the two joined again: one field in one paragraph", joined);
        var three = Edited("a third paragraph", note, enter, Replace(1, 1, 1, 1, "", ""));
        Check(three.Texts == "aa cd|e|f bb" && three.Xml.Contains(Run("f") + End) && Count(three.Xml, "\"end\"") == 1, "Enter in its second paragraph too", three);
        var end = Edited("over its end", note, enter, Replace(1, 1, 1, 4, ""));
        Check(end.Texts == "aa cd|eb" && end.Xml.Contains(End) && Count(end.Xml, "\"begin\"") == 1, "a deletion over its end alone leaves the end", end);
        var begin = Edited("over its beginning", note, enter, Replace(0, 1, 0, 4, ""));
        Check(begin.Texts == "ad|ef bb" && begin.Xml.Contains(open) && Count(begin.Xml, "\"end\"") == 1, "a deletion over its beginning alone leaves it", begin);
        var both = Edited("over both", note, enter, Replace(0, 1, 1, 4, "X"));
        Check(both.Texts == "aXb" && !both.Xml.Contains("fldChar") && !both.Xml.Contains("instrText"), "a deletion over both ends takes the field", both);
        var middle = Edited("inside, over the paragraph's end", note, enter, Replace(0, 4, 1, 1, ""));
        Check(middle.Texts == "aa cf bb" && middle.Xml.Contains(open + Run("c") + Run("f") + End), "a deletion inside it joins its paragraphs", middle);
        var bold = Edited("bold over both", note, enter, new DocxNoteStep(0, new DocxParagraphFormatRange(0, 1, 5, new DocxRunFormat(Bold: true))));
        Check(bold.Texts == split.Texts && Count(bold.Xml, "<w:b/>") == Count(bold.Xml, "<w:r>"), "a format over both paragraphs goes on the field's ends too", bold);
        // a link is a link in each paragraph (LibreOffice: ndtxt.cxx CutImpl copies the attribute)
        string link = Begin("HYPERLINK \"http://a.example/\"");
        var links = Edited("Enter in a link", Paragraph(Run("aa ") + link + Run("cdef") + End), enter);
        Check(links.Texts == "aa cd|ef" && links.Xml.Contains(link + Run("cd") + End) && links.Xml.Contains(link + Run("ef") + End), "Enter in a link: a link in each paragraph", links);
        // the field's ends share a run with its text
        var shared = Edited("one run", Paragraph("<w:r><w:t>a</w:t><w:fldChar w:fldCharType=\"begin\"/><w:instrText>ADDIN x</w:instrText><w:fldChar w:fldCharType=\"separate\"/><w:t>bcd</w:t><w:fldChar w:fldCharType=\"end\"/><w:t>e</w:t></w:r>"), Replace(0, 2, 0, 2, "", ""), Replace(1, 1, 1, 1, "X"));
        Check(shared.Texts == "ab|cXde" && Count(shared.Xml, "\"begin\"") == 1 && Count(shared.Xml, "\"end\"") == 1 && Count(shared.Xml, "ADDIN x") == 1, "a field written in one run", shared);
    }

    private static void RunSimple()
    {
        string field = "<w:fldSimple w:instr=\" PAGE \">" + Run("3") + "</w:fldSimple>";
        var page = Edited("a simple PAGE", Paragraph(Run("aa ") + field), Replace(0, 4, 0, 4, "X"));
        Check(page.Texts == $"aa {Object}X" && page.Xml.Contains(field), "a simple field: typed right after it", page);
        const string open = "<w:fldSimple w:instr=\" ADDIN Cited &quot;1&quot; \" w:fldLock=\"1\">";
        string note = Paragraph(Run("aa ") + open + Run("cdef") + "</w:fldSimple>" + Run(" bb"));
        var inside = Edited("a simple field, typed inside", note, Replace(0, 5, 0, 5, "X"));
        Check(inside.Texts == "aa cdXef bb" && inside.Xml.Contains(open + Run("cdXef") + "</w:fldSimple>"), "a simple field: typed in its text", inside);
        // w:fldSimple is in one paragraph: a field over two is made of w:fldChar
        var split = EditedAs("note-field-simple-split.docx", "Enter in a simple field", note, Replace(0, 5, 0, 5, "", ""));
        Check(split.Texts == "aa cd|ef bb" && !split.Xml.Contains("fldSimple") && split.Xml.Contains("w:fldLock=\"1\"") && Count(split.Xml, "\"begin\"") == 1 && Count(split.Xml, "\"end\"") == 1
            && (split.Xml.Contains("> ADDIN Cited \"1\" </w:instrText>") || split.Xml.Contains("> ADDIN Cited &quot;1&quot; </w:instrText>")), "Enter in a simple field", split);
    }

    private static void RunHidden()
    {
        const string entry = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> XE \"word\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        string note = Paragraph(Run("aa") + entry + Run("bb"));
        var typed = Edited("an index entry, typed beside", note, Replace(0, 2, 0, 2, "X"), Replace(0, 0, 0, 1, ""));
        Check(typed.Texts == "aXbb" && typed.Xml.Contains(entry), "a field that shows nothing has no length and stays", typed);
        var deleted = Edited("an index entry, deleted across", note, Replace(0, 1, 0, 3, ""));
        Check(deleted.Texts == "ab" && !deleted.Xml.Contains("instrText"), "a deletion over it takes it", deleted);
    }

    /// <summary>A field over several paragraphs that is one character in LibreOffice: the paragraphs its ends are in are not edited, and nothing is lost.</summary>
    private static void RunNotEdited()
    {
        string note = Paragraph(Run("aa ") + Begin("IF 1 = 1") + Run("cd")) + Paragraph(Run("ef") + End + Run(" bb")) + Paragraph(Run("gg"));
        var made = Edited("an IF over two paragraphs", note, Replace(2, 1, 2, 1, "X"));
        Check(made.Texts == "(not edited)|(not edited)|gXg" && made.Xml.Contains(Run("ef") + End), "only the other paragraphs are edited", made);
        string? refusal = null;
        try { Edited("typed in it", note, Replace(1, 1, 1, 1, "X")); } catch (DocxEditRefusedException exception) { refusal = exception.Message; }
        TestReport.Check(refusal is not null, "typed where such a field ends: refused");
    }

    /// <summary>What was edited before fields were (plain text, w:hyperlink, a simple HYPERLINK field; a paragraph with w:fldChar was refused) is written as before: every place, against the paragraph's own editors.</summary>
    private static void RunAsBefore()
    {
        const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        string element = "<w:hyperlink w:anchor=\"Mark\">" + Run("cd", "<w:rPr><w:rStyle w:val=\"Hyperlink\"/></w:rPr>") + Run("ef") + "</w:hyperlink>";
        string simple = "<w:fldSimple w:instr=\" HYPERLINK &quot;http://a.example/&quot; \">" + Run("cdef") + "</w:fldSimple>";
        var different = new List<string>();
        int edits = 0;
        foreach ((string name, string content) in new[] { ("plain", Run("ab") + Run("cd", "<w:rPr><w:b/></w:rPr>")), ("w:hyperlink", Run("ab") + element + Run("gh")), ("a link alone", element),
                     ("a simple HYPERLINK field", Run("ab") + simple + Run("gh")), ("a simple HYPERLINK field alone", simple), ("two links", simple + element) })
        {
            string paragraph = $"<w:p {W}>{content}</w:p>";
            int length = DocxParagraphEditor.Text(paragraph).Length;
            for (int from = 0; from <= length; from++)
                for (int to = from; to <= length; to++)
                {
                    foreach (string[] lines in new[] { new[] { "" }, ["X"], ["", ""], ["X", "Y"], ["X", "", "Z"] })
                    {
                        edits++;
                        if (!Written(() => DocxNoteEditor.ReplaceRange([paragraph], from, to, lines)).SequenceEqual(Written(() => DocxNoteFields.WithRange([paragraph], from, to, lines))))
                            different.Add($"{name} {from}-{to} [{string.Join("|", lines)}]");
                    }
                    if (from == to) continue;
                    edits++;
                    var fields = new DocxNoteFields();
                    if (!Written(() => [DocxParagraphFormatter.FormatRange(paragraph, from, to, new DocxRunFormat(Bold: true))])
                            .SequenceEqual(Written(() => fields.Restored([fields.Formatted(fields.Without(paragraph), from, to, new DocxRunFormat(Bold: true), out _)]))))
                        different.Add($"{name} {from}-{to} bold");
                }
        }
        TestReport.Check(different.Count == 0, $"{edits} edits of paragraphs edited before: the same XML as before" + (different.Count == 0 ? "" : $", {different.Count} not: {string.Join("; ", different.Take(30))}"));

        static IReadOnlyList<string> Written(Func<IReadOnlyList<string>> edit)
        {
            try { return edit(); } catch (DocxEditRefusedException exception) { return ["refused: " + exception.Message]; }
        }
    }
}
