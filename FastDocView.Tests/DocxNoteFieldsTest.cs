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
    private const string MarkBold = "<w:pPr><w:rPr><w:b/><w:bCs/></w:rPr></w:pPr>";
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
        TestReport.Check(!xml.Contains("fdvField=") && !xml.Contains("fdvKept"), $"{what}: no mark of the editor in the file");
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
            Check(bold.Texts == "aa cdef bb" && Count(bold.Xml, "<w:b/>") == Count(bold.Xml, "<w:r>") + 1 && bold.Xml.Contains(MarkBold) && bold.Xml.Contains(code.Replace("\"", "&quot;")) | bold.Xml.Contains(code), $"{named}: a format goes on all of its runs, and on the paragraph's mark: it is all of its text", bold);
        }
        RunOverParagraphs();
        RunSimple();
        RunHidden();
        RunNotEdited();
        RunNested();
        RunEmptied();
        RunStaysEmpty();
        RunMarksInNested();
        RunFormatOfNothing();
        RunDrawn();
        RunRandom();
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
        Check(typed.Texts == "aa cXd|eYfZ bb" && typed.Xml.Contains(open + Run("cXd") + "</w:p>") && Count(typed.Xml, End) == 1
            && PairedText(typed.Xml) == "-:aa Z bb ADDIN:cXdeYf", $"typed in both paragraphs of the field, and right after it: {PairedText(typed.Xml)}", typed);
        // at its two ends the text is outside it, as at a field in one paragraph
        void Outside(string named, string paired, params DocxNoteStep[] steps)
        {
            var made = Edited(named, note, [enter, .. steps]);
            Check(PairedText(made.Xml) == paired, $"{named}: outside the field: {PairedText(made.Xml)}", made);
        }
        Outside("typed on after its end", "-:aa ZW bb ADDIN:cdef", Replace(1, 2, 1, 2, "Z"), Replace(1, 3, 1, 3, "W"));
        Outside("typed before its beginning", "-:aa Z bb ADDIN:cdef", Replace(0, 3, 0, 3, "Z"));
        Outside("Enter after its end", "-:aa Q bb ADDIN:cdef", Replace(1, 2, 1, 2, "", ""), Replace(2, 0, 2, 0, "Q"));
        Outside("Enter before its beginning", "-:aa Q bb ADDIN:cdef", Replace(0, 3, 0, 3, "", ""), Replace(0, 3, 0, 3, "Q"));
        Outside("lines pasted after its end", "-:aa XYZ bb ADDIN:cdef", Replace(1, 2, 1, 2, "X", "Y", "Z"));
        Outside("typed over what follows it", "-:aa Zb ADDIN:cdef", Replace(1, 2, 1, 4, "Z"));
        string first = Paragraph(open + Run("cdef", "<w:rPr><w:b/><w:rStyle w:val=\"Hyperlink\"/></w:rPr>") + End);
        var alone = Edited("a field alone over two paragraphs", first, Replace(0, 2, 0, 2, "", ""), Replace(0, 0, 0, 0, "X"), Replace(1, 2, 1, 2, "Y"), Replace(0, 0, 0, 0, "", ""));
        Check(alone.Texts == "|Xcd|efY" && PairedText(alone.Xml) == "-:XY ADDIN:cdef" && Count(alone.Xml, "<w:rStyle ") == 2 && !alone.Xml.Contains("fdv"), $"typed before and after a field alone over two paragraphs: {PairedText(alone.Xml)}", alone);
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
        Check(bold.Texts == split.Texts && Count(bold.Xml, "<w:b/>") == Count(bold.Xml, "<w:r>") + 1 && Count(bold.Xml, MarkBold) == 1, "a format over both paragraphs goes on the field's ends too, and on the first one's mark", bold);
        // the ends of what is selected in several paragraphs, as in the body: one only come to is left, on to the note's end the last mark is in it
        var come = Edited("bold up to the second", note, enter, new DocxNoteStep(0, new DocxParagraphFormatRange(0, 1, 0, new DocxRunFormat(Bold: true))));
        Check(Count(come.Xml, MarkBold) == 1 && come.Xml.Contains(Run("ef")), "a format up to the second paragraph's start leaves its text", come);
        var toEnd = Edited("bold to the note's end", note, enter, new DocxNoteStep(0, new DocxParagraphFormatRange(0, 1, 5, new DocxRunFormat(Bold: true), ToDocumentEnd: true)));
        Check(Count(toEnd.Xml, MarkBold) == 2, "a format on to the note's end takes both marks", toEnd);
        // a size step starts from the paragraph style's size on the field's own runs too: one size in all of them
        var grown = Edited("a field grown", note, new DocxNoteStep(0, new DocxParagraphFormatRange(0, 0, 10, new DocxRunFormat { GrowSteps = 1 })));
        Check(System.Text.RegularExpressions.Regex.Matches(grown.Xml, "<w:sz w:val=\"(\\d+)\"").Select(size => size.Groups[1].Value).Distinct().Count() == 1 && Count(grown.Xml, "<w:sz ") == Count(grown.Xml, "<w:r>"), "a size step on a field's runs", grown);
        // a link is a link in each paragraph (LibreOffice: ndtxt.cxx CutImpl copies the attribute)
        string link = Begin("HYPERLINK \"http://a.example/\"");
        var links = Edited("Enter in a link", Paragraph(Run("aa ") + link + Run("cdef") + End), enter);
        Check(links.Texts == "aa cd|ef" && links.Xml.Contains(link + Run("cd") + End) && links.Xml.Contains(link + Run("ef") + End), "Enter in a link: a link in each paragraph", links);
        // the field's ends share a run with its text
        var shared = Edited("one run", Paragraph("<w:r><w:t>a</w:t><w:fldChar w:fldCharType=\"begin\"/><w:instrText>ADDIN x</w:instrText><w:fldChar w:fldCharType=\"separate\"/><w:t>bcd</w:t><w:fldChar w:fldCharType=\"end\"/><w:t>e</w:t></w:r>"), Replace(0, 2, 0, 2, "", ""), Replace(1, 1, 1, 1, "X"));
        Check(shared.Texts == "ab|cXde" && Count(shared.Xml, "\"begin\"") == 1 && Count(shared.Xml, "\"end\"") == 1 && Count(shared.Xml, "ADDIN x") == 1, "a field written in one run", shared);
    }

    /// <summary>Each character of the XML with the codes' first words of the fields it is the text of, a field's end paired as Word pairs it: with the last field begun. A pair left over: "!".</summary>
    private static List<(char Character, string Fields)> Paired(string xml)
    {
        var made = new List<(char, string)>();
        var open = new List<string>();
        bool isInCode = false;
        string Name() => string.Join(">", open);
        foreach (System.Text.RegularExpressions.Match part in System.Text.RegularExpressions.Regex.Matches(xml,
                     "<w:fldChar [^>]*fldCharType=\"(?<type>\\w+)\"|<w:instrText[^>]*>(?<code>[^<]*)<|<w:fldSimple [^>]*instr=\" *(?<simple>\\w+)|(?<shut></w:fldSimple>)|<w:t(?: [^>]*)?>(?<text>[^<]*)<"))
        {
            if (part.Groups["type"].Value == "begin") { open.Add(""); isInCode = true; }
            else if (part.Groups["type"].Value == "separate") isInCode = false;
            else if (part.Groups["type"].Value == "end" || part.Groups["shut"].Success)
            {
                isInCode = false;
                if (open.Count == 0) { made.Add(('!', "an end alone")); continue; }
                open.RemoveAt(open.Count - 1);
            }
            else if (part.Groups["code"].Success && open.Count > 0) open[^1] = (open[^1] + part.Groups["code"].Value.Trim()).Split(' ')[0];
            else if (part.Groups["simple"].Success) open.Add(part.Groups["simple"].Value);
            else if (part.Groups["text"].Success && !isInCode) foreach (char one in part.Groups["text"].Value) made.Add((one, Name()));
        }
        if (open.Count > 0) made.Add(('!', "a begin alone: " + Name()));
        return made;
    }
    private static string PairedText(string xml) => string.Join(" ", Paired(xml).GroupBy(one => one.Fields).Select(group => $"{(group.Key.Length == 0 ? "-" : group.Key)}:{string.Concat(group.Select(one => one.Character))}"));

    private static string SimpleField(string code, string content) => $"<w:fldSimple w:instr=\" {code} \">{content}</w:fldSimple>";
    private const string Address = "HYPERLINK \"http://a.example/\"", AddressInAttribute = "HYPERLINK &quot;http://a.example/&quot;";

    /// <summary>Enter, a paste of lines and the two joined again in a field within a link: the link is one field over the paragraphs then, so each end is its own field's.</summary>
    private static void RunNested()
    {
        int number = 0;
        string Complex(string code, string content) => Begin(code) + content + End;
        foreach ((string named, string outer, string inner, string content) in new[]
                 {
                     ("ADDIN in a link", "HYPERLINK", "ADDIN", Complex(Address, Complex("ADDIN Cited 1", Run("cdef")) + Run("gh"))),
                     ("FORMTEXT in a link", "HYPERLINK", "FORMTEXT", Complex(Address, Complex("FORMTEXT", Run("cdef")) + Run("gh"))),
                     ("a simple ADDIN in a link", "HYPERLINK", "ADDIN", Complex(Address, SimpleField("ADDIN Cited", Run("cdef")) + Run("gh"))),
                     ("ADDIN in a simple link", "HYPERLINK", "ADDIN", SimpleField(AddressInAttribute, Complex("ADDIN Cited 1", Run("cdef")) + Run("gh"))),
                     ("a simple ADDIN in a simple link", "HYPERLINK", "ADDIN", SimpleField(AddressInAttribute, SimpleField("ADDIN Cited", Run("cdef")) + Run("gh"))),
                     ("ADDIN in ADDIN", "QUOTE", "ADDIN", Complex("QUOTE x", Complex("ADDIN Cited 1", Run("cdef")) + Run("gh"))),
                 })
        {
            string note = Paragraph(Run("a") + content + Run("b")), both = $"{outer}>{inner}";
            DocxNoteStep enter = Replace(0, 3, 0, 3, "", "");
            var split = EditedAs($"note-field-nested-{++number}.docx", $"{named}, Enter", note, enter);
            Check(split.Texts == "acd|efghb" && PairedText(split.Xml) == $"-:ab {both}:cdef {outer}:gh", $"{named}: Enter in it, each end with its own begin: {PairedText(split.Xml)}", split);
            var pasted = Edited($"{named}, lines pasted", note, Replace(0, 3, 0, 3, "X", "Y", "Z"));
            Check(pasted.Texts == "acdX|Y|Zefghb" && PairedText(pasted.Xml) == $"-:ab {both}:cdXYZef {outer}:gh", $"{named}: lines pasted in it: {PairedText(pasted.Xml)}", pasted);
            var joined = Edited($"{named}, joined", note, enter, Replace(0, 3, 1, 0, ""));
            Check(joined.Texts == "acdefghb" && PairedText(joined.Xml) == $"-:ab {both}:cdef {outer}:gh", $"{named}: joined again: {PairedText(joined.Xml)}", joined);
            var beside = Edited($"{named}, Enter after it", note, Replace(0, 5, 0, 5, "", ""));
            var after = Edited($"{named}, typed after it", note, enter, Replace(1, 4, 1, 4, "Q"));
            Check(after.Texts == "acd|efghQb" && PairedText(after.Xml) == $"-:aQb {both}:cdef {outer}:gh", $"{named}: typed right after both: {PairedText(after.Xml)}", after);
            var between = Edited($"{named}, typed between", note, enter, Replace(1, 2, 1, 2, "Q"));
            Check(between.Texts == "acd|efQghb" && PairedText(between.Xml) == $"-:ab {both}:cdef {outer}:Qgh", $"{named}: typed after the inner field, in the outer: {PairedText(between.Xml)}", between);
            Check(beside.Texts == "acdef|ghb" && PairedText(beside.Xml) == $"-:ab {both}:cdef {outer}:gh", $"{named}: Enter beside the inner field: {PairedText(beside.Xml)}", beside);
        }
    }

    /// <summary>A field whose text is all deleted goes; what else is in it stays, and so do the marks of a deleted field.</summary>
    private static void RunEmptied()
    {
        const string entry = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> XE \"word\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        const string tracked = "<w:del w:id=\"9\" w:author=\"a\"><w:r><w:delText>old</w:delText></w:r></w:del>";
        foreach ((string named, string held) in new[] { ("an index entry", entry), ("a tracked deletion", tracked) })
            foreach ((string kind, string open, string shut) in new[] { ("ADDIN", Begin("ADDIN Cited 1"), End), ("a simple ADDIN", "<w:fldSimple w:instr=\" ADDIN Cited \">", "</w:fldSimple>"), ("a link", Begin(Address), End) })
            {
                var made = Edited($"{kind} with {named}, emptied", Paragraph(Run("a") + open + Run("c") + held + shut + Run("bbb")), Replace(0, 1, 0, 2, ""), Replace(0, 1, 0, 1, "X"));
                bool isLink = kind == "a link";
                Check(made.Texts == "aXbbb" && made.Xml.Contains(held) && !made.Xml.Contains("HYPERLINK") && made.Xml.Contains("ADDIN") != isLink, $"{kind} with {named}: emptied, {(isLink ? "it goes" : "it stays")}, and the next key is where it was typed", made);
            }
        string Marked(string content) => "<w:bookmarkStart w:id=\"7\" w:name=\"Inside\"/>" + content;
        foreach ((string named, string field) in new[]
                 {
                     ("PAGE", Begin("PAGE") + Marked(Run("7")) + End), ("a simple PAGE", SimpleField("PAGE", Marked(Run("7")))), ("ADDIN", Begin("ADDIN x") + Marked(Run("7")) + End),
                     ("an index entry", entry.Replace("<w:r><w:instrText", Marked("<w:r><w:instrText"))),
                 })
        {
            var made = Edited($"{named} holding a bookmark's start, deleted", Paragraph(Run("aa") + field + Run("bb") + "<w:bookmarkEnd w:id=\"7\"/>"), Replace(0, 1, 0, named == "an index entry" ? 3 : 4, ""));
            Check(made.Texts == "ab" && !made.Xml.Contains("instr") && Count(made.Xml, "w:name=\"Inside\"") == 1 && Count(made.Xml, "<w:bookmarkEnd ") == 1, $"{named} holding a bookmark's start: deleted, the bookmark stays whole", made);
            var kept = Edited($"{named} holding a bookmark's start, typed beside", Paragraph(Run("aa") + field + Run("bb") + "<w:bookmarkEnd w:id=\"7\"/>"), Replace(0, 1, 0, 1, "X"));
            Check(kept.Xml.Contains(field), $"{named} holding a bookmark's start: typed beside, as it was", kept);
            string holding = field.Replace("<w:t xml:space=\"preserve\">7</w:t></w:r>", "<w:t xml:space=\"preserve\">7</w:t></w:r><w:bookmarkEnd w:id=\"7\"/>");
            if (named is not ("PAGE" or "a simple PAGE")) continue;
            var gone = Edited($"{named} holding a whole bookmark, deleted", Paragraph(Run("aa") + holding + Run("bb") + "<w:bookmarkStart w:id=\"8\" w:name=\"Other\"/><w:bookmarkEnd w:id=\"8\"/>"), Replace(0, 1, 0, 4, ""));
            Check(gone.Texts == "ab" && !gone.Xml.Contains("Inside") && !gone.Xml.Contains("w:id=\"7\"") && gone.Xml.Contains("Other"), $"{named} holding a whole bookmark: deleted, the bookmark goes with it", gone);
        }
    }

    /// <summary>A field that is the text in it (ADDIN, FORMTEXT) stays, empty, when its text is deleted, and goes with a deletion past both its ends; a link goes with its text.</summary>
    private static void RunStaysEmpty()
    {
        foreach ((string named, string open, string shut) in new[]
                 {
                     ("ADDIN", Begin("ADDIN Cited 1"), End), ("FORMTEXT", Begin("FORMTEXT"), End), ("a simple ADDIN", "<w:fldSimple w:instr=\" ADDIN Cited \">", "</w:fldSimple>"),
                 })
        {
            string note = Paragraph(Run("aa") + open + Run("cd") + shut + Run("bb")), two = Paragraph(Run("aa") + Begin("ADDIN x") + Run("cd")) + Paragraph(Run("ef") + End + Run("bb"));
            foreach ((string how, int from, int to, string left) in new[] { ("its text", 2, 4, "aabb"), ("its text and what is before it", 1, 4, "abb"), ("its text and what follows", 2, 5, "aab") })
            {
                var made = Edited($"{named}, {how} deleted", note, Replace(0, from, 0, to, ""));
                Check(made.Texts == left && made.Xml.Contains(open + shut), $"{named}: {how} deleted, it stays, empty", made);
            }
            var typed = Edited($"{named} emptied by two keys, then typed on after it", note, Replace(0, 3, 0, 4, ""), Replace(0, 2, 0, 3, ""), Replace(0, 3, 0, 3, "X"), Replace(0, 1, 0, 2, ""));
            Check(typed.Texts == "abXb" && typed.Xml.Contains(open + shut), $"{named}: emptied key by key, the places after it hold, and Backspace beside it takes a letter", typed);
            var gone = Edited($"{named}, a deletion past both ends", note, Replace(0, 1, 0, 5, ""));
            Check(gone.Texts == "ab" && !gone.Xml.Contains("instr"), $"{named}: a deletion past both ends takes it", gone);
            var after = Edited($"{named} emptied, then a deletion past it", note, Replace(0, 2, 0, 4, ""), Replace(0, 1, 0, 3, ""));
            Check(after.Texts == "ab" && !after.Xml.Contains("instr"), $"{named}: empty, a deletion past it takes it", after);
            var over = Edited($"{named}, typed over what is before it and its text", note, Replace(0, 1, 0, 4, "X"));
            Check(over.Texts == "aXbb" && over.Xml.Contains(open + shut), $"{named}: typed over from before it, it stays, empty", over);
            if (named != "ADDIN") continue;
            var joined = Edited("ADDIN over two paragraphs, its text deleted", two, Replace(0, 2, 1, 2, ""));
            Check(joined.Texts == "aabb" && Count(joined.Xml, "\"begin\"") == 1 && Count(joined.Xml, "\"end\"") == 1, "a field over two paragraphs: its text deleted, it stays, empty", joined);
            var both = Edited("ADDIN over two paragraphs, deleted past both ends", two, Replace(0, 1, 1, 3, ""));
            Check(both.Texts == "ab" && !both.Xml.Contains("fldChar"), "a field over two paragraphs: a deletion past both ends takes it", both);
        }
        var link = Edited("a link's text deleted", Paragraph(Run("aa") + Begin(Address) + Run("cd") + End + Run("bb")), Replace(0, 2, 0, 4, ""));
        Check(link.Texts == "aabb" && !link.Xml.Contains("instr"), "a link goes with its text", link);
    }

    /// <summary>A bookmark's one end in the begin or end part of a field that is itself in a field of one character: no mark of the editor's stays, and the bookmark is never left with one end.</summary>
    private static void RunMarksInNested()
    {
        const string start = "<w:bookmarkStart w:id=\"7\" w:name=\"Inside\"/>", end = "<w:bookmarkEnd w:id=\"7\"/>";
        string inBegin = Begin("ADDIN x").Replace("<w:r><w:instrText", start + "<w:r><w:instrText") + Run("cd") + End, inEnd = Begin("ADDIN x") + Run("cd") + start + End;
        foreach ((string named, string inner) in new[] { ("in its begin part", inBegin), ("before its end", inEnd), ("in an index entry", Begin("XE y").Replace("<w:r><w:instrText", start + "<w:r><w:instrText") + End + Run("cd")) })
            foreach ((string kind, string outer) in new[]
                     {
                         ("a simple link to update", $"<w:fldSimple w:instr=\" {AddressInAttribute} \" w:dirty=\"1\">{inner}</w:fldSimple>"),
                         ("a link to update", Begin(Address, " w:dirty=\"1\"") + inner + End), ("REF", Begin("REF Mark") + inner + End), ("a link", Begin(Address) + inner + End),
                     })
            {
                string note = Paragraph(Run("aa") + outer + Run("bb") + end);
                var typed = Edited($"{kind} around a bookmark's start {named}, typed beside", note, Replace(0, 1, 0, 1, "X"));
                Check(typed.Xml.Contains(outer), $"{kind} around a bookmark's start {named}: typed beside, as it was", typed);
                var bold = Edited($"{kind} around a bookmark's start {named}, bold beside", note, new DocxNoteStep(0, new DocxParagraphFormatRange(0, 0, 1, new DocxRunFormat(Bold: true))));
                Check(bold.Xml.Contains(outer), $"{kind} around a bookmark's start {named}: a format beside, as it was", bold);
                var gone = Edited($"{kind} around a bookmark's start {named}, deleted", note, Replace(0, 1, 0, typed.Texts.Length - 2, ""));
                Check(gone.Texts == "ab" && !gone.Xml.Contains("instr") && Count(gone.Xml, start) == 1 && Count(gone.Xml, end) == 1, $"{kind} around a bookmark's start {named}: deleted, the bookmark stays whole", gone);
            }
    }

    /// <summary>A format the text has already changes nothing: no undo step, and a run that holds two parts of a field stays one.</summary>
    private static void RunFormatOfNothing()
    {
        const string look = "<w:rPr><w:b/><w:bCs/></w:rPr>";
        string shared = $"<w:r>{look}<w:t>a</w:t><w:fldChar w:fldCharType=\"begin\"/><w:instrText>ADDIN x</w:instrText><w:fldChar w:fldCharType=\"separate\"/><w:t>bcd</w:t><w:fldChar w:fldCharType=\"end\"/><w:t>e</w:t></w:r>";
        string page = $"<w:r>{look}<w:t>f</w:t><w:fldChar w:fldCharType=\"begin\"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType=\"separate\"/><w:t>7</w:t><w:fldChar w:fldCharType=\"end\"/><w:t>g</w:t></w:r>";
        string plain = page.Replace(look, "");
        var bold = new DocxRunFormat(Bold: true);
        foreach ((string named, string note, DocxNoteStep step) in new[]
                 {
                     ("bold on bold text around a field", $"<w:p>{MarkBold}{shared}</w:p>", new DocxNoteStep(0, new DocxParagraphFormatRange(0, 0, 5, bold))),
                     ("bold on two bold paragraphs", $"<w:p>{MarkBold}{shared}</w:p><w:p>{MarkBold}{page}</w:p>", new DocxNoteStep(0, new DocxParagraphFormatRange(0, 1, 3, bold))),
                 })
        {
            string path = Path.Combine(Folder, "note-field-same.docx");
            DocxNoteEditTest.WritePackage(path, "<w:p><w:r><w:t>one</w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>", DocxNoteEditTest.Separators + $"<w:footnote w:id=\"1\">{note}</w:footnote>");
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(int.MaxValue);
            bool isChanged = document.ApplyParagraphEdit(0, new DocxParagraphEditNote(0, [step])).Changed;
            TestReport.Check(!isChanged && !document.CanUndo, $"{named}: no edit, no undo step");
        }
        // the second paragraph, only come to, keeps its one run
        var come = Edited("bold up to a paragraph of one run", Paragraph(Run("aa")) + Paragraph(plain), new DocxNoteStep(0, new DocxParagraphFormatRange(0, 1, 0, bold)));
        Check(come.Xml.Contains(plain), "a format up to a paragraph's start leaves its one run around a field", come);
    }

    /// <summary>The text the page counts in the drawing is the edits' text, whatever the field; a bookmark of the document with the editor's own name stops nothing.</summary>
    private static void RunDrawn()
    {
        var different = new List<string>();
        string[] codes = ["PAGE", "NUMPAGES", "SECTION", "SECTIONPAGES", "REF Mark", "NOTEREF Mark", "STYLEREF Normal", "DATE", "TIME", "SEQ x", "IF 1 = 1 a b", "AUTHOR", "TITLE", "FILENAME", "FILESIZE", "INFO Title", "MERGESEQ", "MERGEFIELD x", "SKIPIF 1 = 2",
            "ADDRESSBLOCK", "USERADDRESS", "ADVANCE \\u 2", "QUOTE x", "ADDIN x", "FORMTEXT", "DOCPROPERTY Title", "= 1 + 1", "SYMBOL 65", "MACROBUTTON x y", Address];
        foreach (string code in codes)
        {
            var made = Edited($"{code}, drawn", Paragraph("<w:bookmarkStart w:id=\"7\" w:name=\"fdvFieldStart0\"/>" + Run("aa") + Field(code, "77") + Run("bb") + "<w:bookmarkEnd w:id=\"7\"/>"), Replace(0, 0, 0, 0, "X"));
            string drawn = DrawnText(made.Html);
            if (drawn != made.Texts || !made.Html.Contains("fdvFieldStart0")) different.Add($"{code}: {made.Texts} drawn {drawn}: {made.Html}");
        }
        TestReport.Check(different.Count == 0, $"{codes.Length} fields: the drawing's text is the edits' text" + (different.Count == 0 ? "" : ", not: " + string.Join("; ", different)));
    }

    /// <summary>As the page reads a note's drawing (app notebookDomText.ts domText): a field-object is one character, another field's drawing none.</summary>
    internal static string DrawnText(string html)
    {
        var text = new System.Text.StringBuilder();
        int locked = 0;
        foreach (System.Text.RegularExpressions.Match part in System.Text.RegularExpressions.Regex.Matches(html, "<(?<shut>/)?(?<name>[a-z][\\w-]*)(?<rest>[^>]*)>|(?<text>[^<]+)"))
        {
            if (part.Groups["text"].Success) { if (locked == 0) text.Append(System.Net.WebUtility.HtmlDecode(part.Value)); continue; }
            if (part.Groups["name"].Value is "br" or "img" or "wbr" or "hr" or "input" || part.Value.EndsWith("/>", StringComparison.Ordinal)) continue;
            if (part.Groups["shut"].Success) { if (locked > 0) locked--; continue; }
            string rest = part.Groups["rest"].Value;
            bool isObject = rest.Contains("class=\"field-object\"");
            if (locked == 0 && isObject) text.Append(Object);
            if (locked > 0 || isObject || rest.Contains("data-field") || rest.Contains("class=\"field-") || rest.Contains("note-number") || rest.Contains("backlink")) locked++;
        }
        return text.ToString().Trim('\n');
    }

    /// <summary>
    /// Random edits of random notes: the texts are those the edit makes of the texts before it, no field is left half, and each letter is the text of the
    /// fields it was the text of before (an end paired with the last field begun, as Word does).
    /// </summary>
    private static void RunRandom()
    {
        const int Notes = 6000, Steps = 6;
        var wrong = new List<string>();
        int edits = 0, refused = 0, put = 0;
        for (int seed = 0; seed < Notes; seed++)
        {
            var random = new Random(seed);
            char next = '\u4E00';      // each letter once in the note
            string Letters() { string made = ""; for (int i = random.Next(1, 4); i > 0; i--) made += next++; return Run(made); }
            // a bookmark's start in the field's code: its end is at the note's end
            int marks = 0;
            string Halved(string begin) => random.Next(2) == 0 ? begin : begin.Replace("<w:r><w:instrText", $"<w:bookmarkStart w:id=\"{100 + marks}\" w:name=\"Half{marks++}\"/><w:r><w:instrText");
            string Content(int depth)
            {
                string made = "";
                for (int i = random.Next(1, 4); i > 0; i--)
                    made += random.Next(depth > 2 ? 6 : 14) switch
                    {
                        0 or 1 => Letters(),
                        2 => random.Next(2) == 0 ? Field("PAGE", "7") : SimpleField("PAGE", Run("7")),
                        3 => "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> XE x </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>",
                        4 => "<w:del w:id=\"9\" w:author=\"a\"><w:r><w:delText>old</w:delText></w:r></w:del>",
                        5 => Halved(Begin("XE x")) + End,
                        11 => Begin(Address) + Content(depth + 1) + End,
                        6 => SimpleField(AddressInAttribute, Content(depth + 1)),
                        7 => Halved(Begin("ADDIN x")) + Content(depth + 1) + End,
                        8 => SimpleField("ADDIN x", Content(depth + 1)),
                        9 => Begin("FORMTEXT") + Content(depth + 1) + End,
                        12 => SimpleField(AddressInAttribute, Content(depth + 1)).Replace("<w:fldSimple w:instr=\" HYPERLINK", "<w:fldSimple w:dirty=\"1\" w:instr=\" HYPERLINK"),
                        13 => Begin("REF Mark") + Content(depth + 1) + End,
                        _ => "<w:hyperlink w:anchor=\"Mark\">" + Content(depth + 1) + "</w:hyperlink>",
                    };
                return made;
            }
            List<string> paragraphs = [Paragraph(Content(0)), Paragraph(Content(0))];
            string Note() => "<w:footnote xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:id=\"1\">" + string.Concat(paragraphs) + "</w:footnote>";
            Dictionary<char, string> fieldsOf = [];
            foreach ((char one, string fields) in Paired(Note())) fieldsOf[one] = fields;
            string history = "";
            for (int step = 0; step < Steps; step++)
            {
                string?[] texts = DocxNoteEditor.ParagraphTexts(Note());
                int first = random.Next(paragraphs.Count), last = random.Next(3) == 0 ? random.Next(first, paragraphs.Count) : first;
                if (texts.Skip(first).Take(last - first + 1).Any(text => text is null)) { refused++; continue; }
                int from = random.Next(texts[first]!.Length + 1), to = first == last ? random.Next(3) == 0 ? from : random.Next(from, texts[last]!.Length + 1) : random.Next(texts[last]!.Length + 1);
                string[] lines = random.Next(5) switch { 0 => ["", ""], 1 => ["X"], 2 => ["X", "Y", "Z"], _ => [""] };
                string expected = string.Join("|", texts.Take(first).Append(texts[first]![..from] + string.Join("|", lines) + texts[last]![to..]).Concat(texts.Skip(last + 1)).Select(text => text ?? "?"));
                history += $" {first}:{from}-{last}:{to}[{string.Join("|", lines)}]";
                string before = Note();
                // text put in between two letters is in no field that only one of them is in (at the note's start and end: in none)
                char? previous = from > 0 ? texts[first]![from - 1] : null, following = from < texts[first]!.Length ? texts[first]![from] : null;
                bool isPut = first == last && from == to && (previous >= '\u4E00' || (previous is null && first == 0)) && (following >= '\u4E00' || (following is null && first == paragraphs.Count - 1))
                    && previous != Object && following != Object;
                IReadOnlyList<string> made;
                try { made = DocxNoteFields.WithRange(paragraphs.GetRange(first, last - first + 1), from, to, lines); }
                catch (DocxEditRefusedException) { refused++; continue; }
                catch (Exception exception) { wrong.Add($"seed {seed}{history}: {exception.GetType().Name} {exception.Message}: {before}"); break; }
                paragraphs = [.. paragraphs.Take(first), .. made, .. paragraphs.Skip(last + 1)];
                edits++;
                if (Note().Contains("fdv")) { wrong.Add($"seed {seed}{history}: a mark of the editor's left: {before} -> {Note()}"); break; }
                string now = string.Join("|", DocxNoteEditor.ParagraphTexts(Note()).Select(text => text ?? "?"));
                List<(char Character, string Fields)> paired = Paired(Note());
                if (isPut && !paired.Any(one => one.Character == '!'))
                {
                    int start = previous is { } character ? paired.FindIndex(one => one.Character == character) + 1 : 0, stop = following is { } letter ? paired.FindIndex(one => one.Character == letter) : paired.Count;
                    string[] left = previous is null ? [] : fieldsOf[previous.Value].Split('>'), right = following is null ? [] : fieldsOf[following.Value].Split('>');
                    int common = left.Zip(right).TakeWhile(two => two.First == two.Second).Count();
                    string inBoth = string.Join(">", left.Take(common));
                    if (paired.Skip(start).Take(stop - start).Any(one => one.Fields.Length > 0 && one.Fields != inBoth && !inBoth.StartsWith(one.Fields + ">", StringComparison.Ordinal)))
                    {
                        wrong.Add($"seed {seed}{history}: put inside a field it is beside, {PairedText(Note())}: {before} -> {Note()}");
                        break;
                    }
                    put++;
                }
                if (now == expected && !paired.Any(one => one.Character == '!' || (one.Character >= '\u4E00' && fieldsOf[one.Character] != one.Fields))) continue;
                wrong.Add($"seed {seed}{history}: \"{now}\" expected \"{expected}\", {PairedText(Note())}: {before} -> {Note()}");
                break;
            }
        }
        TestReport.Check(wrong.Count == 0, $"{edits} random edits of {Notes} notes with fields ({refused} refused, {put} of text between two letters): the texts and the fields as they should be" + (wrong.Count == 0 ? "" : $", {wrong.Count} not: " + string.Join("\n", wrong.OrderBy(one => one.Length).Take(8))));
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
                            .SequenceEqual(Written(() => fields.Restored([fields.Formatted(fields.Without(paragraph), from, to, new DocxParagraphFormatter.RunLooks(new DocxRunFormat(Bold: true)), out _)]))))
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
