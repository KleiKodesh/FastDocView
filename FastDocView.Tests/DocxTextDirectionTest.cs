using System.IO.Compression;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The directions of the runs an edit makes (<see cref="DocxTextDirection"/>): LibreOffice's cut of the paragraph's whole text (writerwordglue.cxx GetPseudoCharRuns), however the text came
/// there: by key, by word, at once, between two words, by a delete, a join, a paste, a replace. R: a run with w:rtl, L: one without.
/// </summary>
public static class DocxTextDirectionTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string Hebrew = "<w:rPr><w:b/><w:rtl/><w:lang w:bidi=\"he-IL\"/></w:rPr>", Latin = "<w:rPr><w:b/><w:lang w:bidi=\"he-IL\"/></w:rPr>";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };

    public static void Run()
    {
        TestReport.Step("Docx: the direction of the runs an edit makes");
        string folder = Path.Combine(TestReport.OutputDirectory, "text-direction");
        Directory.CreateDirectory(folder);
        Texts(folder);
        Edits(folder);
        InNote(folder);
        Beside(folder);
        Random(folder);
        AsIcu();
        LongParagraph(folder);
        Drawn();
    }

    /// <summary>The runs, neighbours of one direction as one: what Word draws.</summary>
    private static string Directions(string xml) => Regex.Replace(Runs(xml), @"(?<=(^|\|)([RL]):[^|]*)\|\2:", "");
    private static string Runs(string xml) => string.Join("|", Regex.Matches(xml, "<w:r>.*?</w:r>").Cast<Match>()
        .Select(run => (run.Value.Contains("<w:rtl/>") ? "R:" : "L:") + Regex.Replace(Regex.Replace(run.Value, "<w:tab/>", "\t"), "<[^>]*>", "")).Where(run => run.Length > 2));
    private static string Run(string text) => text.Length == 0 ? "" : $"<w:r>{(text[0] == 'R' ? Hebrew : Latin)}<w:t xml:space=\"preserve\">{text.Substring(2)}</w:t></w:r>";
    private static string P(bool isRightToLeft, params string[] runs) => $"<w:p>{(isRightToLeft ? "<w:pPr><w:bidi/></w:pPr>" : "")}{string.Concat(runs.Select(Run))}</w:p>";
    private static void Is(string made, string expected, string what) => TestReport.Check(made == expected, what + (made == expected ? "" : $": {made}, not {expected}"));

    private static DocxWindowedDocument Open(string folder, string body, string name = "direction.docx")
    {
        string path = Path.Combine(folder, name);
        File.Delete(path);
        using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            void Entry(string entry, string text)
            {
                using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
                writer.Write(text);
            }
            const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", Package = "http://schemas.openxmlformats.org/package/2006";
            const string Word = "application/vnd.openxmlformats-officedocument.wordprocessingml";
            Entry("[Content_Types].xml", $"<Types xmlns=\"{Package}/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + $"<Override PartName=\"/word/document.xml\" ContentType=\"{Word}.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"{Word}.styles+xml\"/></Types>");
            Entry("_rels/.rels", $"<Relationships xmlns=\"{Package}/relationships\"><Relationship Id=\"rId1\" Type=\"{Office}/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry("word/_rels/document.xml.rels", $"<Relationships xmlns=\"{Package}/relationships\"><Relationship Id=\"rId1\" Type=\"{Office}/styles\" Target=\"styles.xml\"/></Relationships>");
            Entry("word/styles.xml", $"<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
                + "<w:style w:type=\"paragraph\" w:styleId=\"Rtl\"><w:name w:val=\"Rtl\"/><w:pPr><w:bidi/></w:pPr></w:style></w:styles>");
            Entry("word/document.xml", $"<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
        }
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    /// <summary>
    /// Files for real Word (scripts/word-text-direction-check.ps1): the cases of word-mixed-direction-probe.ps1, each as the runs Word draws right ("whole") and as this editor makes and
    /// saves the same text, typed letter by letter, pasted, and put in by Replace All in place of a word of the paragraph's direction. Word must draw the four alike.
    /// </summary>
    private static void Drawn()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "text-direction", "drawn");
        if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        Directory.CreateDirectory(folder);
        (string Name, bool IsRightToLeft, string Replaced, string[] Runs)[] cases =
        [
            ("latin-in-hebrew", true, "abc def", ["R:גופן ", "L:abc def"]),
            ("three-words", true, "abc def ghi", ["R:גופן ", "L:abc def ghi", "R: שלום"]),
            ("digits-after", true, "part 12", ["R:גופן ", "L:part 12"]),
            ("stop-between", true, "abc, def", ["R:גופן ", "L:abc, def"]),
            ("hebrew-in-latin", false, "שלום לכל", ["L:one ", "R:שלום לכל", "L: two"]),
            ("digits-in-hebrew", true, "12", ["R:של ", "L:12", "R: ועוד"]),
            ("digits-in-hebrew-two", true, "12-34, 5%", ["R:של ", "L:12-34", "R:, ", "L:5%", "R: ועוד"]),
            ("number-after-hebrew-in-latin", false, "של 12", ["L:one ", "R:של 12", "L: two"]),
            ("space-before-hebrew", true, "abc def", ["L:abc def", "R: ועוד"]),
            ("stop-before-hebrew", true, "abc def", ["L:abc def", "R:. ועוד"]),
            ("space-at-the-end", true, "abc def", ["R:גופן ", "L:abc def", "R:. "]),
            ("digit-before-latin", true, "3D", ["R:סרט ", "L:3D", "R: ועוד"]),
            ("digit-before-latin-letters", true, "2nd", ["R:סרט ", "L:2nd", "R: ועוד"]),
            ("brackets-in-hebrew", true, "abc (def)", ["R:של ", "L:abc (def)", "R: ועוד"]),
            ("brackets-in-latin", false, "של (לכל)", ["L:one ", "R:של (לכל)", "L: two"]),
            ("accent", true, "cafe\u0301", ["L:cafe\u0301", "R: של"]),
        ];
        foreach ((string name, bool isRightToLeft, string replaced, string[] runs) in cases)
        {
            string text = string.Concat(runs.Select(run => run.Substring(2))), word = isRightToLeft ? "בבב" : "zzz", own = isRightToLeft ? "R:" : "L:";
            void Made(string how, string before, Action<DocxWindowedDocument> edit)
            {
                using DocxWindowedDocument document = Open(folder, before, "source.docx");
                edit(document);
                Is(Directions(document.BlockXmlForTest(0)), string.Join("|", runs), $"{name} {how}");
                if (how != "whole") document.SaveEdits();
                File.Copy(Path.Combine(folder, "source.docx"), Path.Combine(folder, $"{name}-{how}.docx"));;
            }
            Made("whole", P(isRightToLeft, runs), _ => { });
            Made("typed", P(isRightToLeft), document => { for (int i = 0; i < text.Length; i++) document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(i, 0, text.Substring(i, 1))); });
            Made("pasted", P(isRightToLeft), document => document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, 0, 0, [text])));
            Made("replaced", P(isRightToLeft, own + text.Replace(replaced, word)), document => document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 0, int.MaxValue, new DocxPlainFind(word, false, false), word.Length, replaced)));
        }
        File.Delete(Path.Combine(folder, "source.docx"));
    }

    private static string TextOf(string xml) => DocxParagraphEditor.Text(xml);

    /// <summary>Each text typed at once, a word at a time and key by key after what stands there, in a paragraph of each direction: the same runs.</summary>
    private static void Texts(string folder)
    {
        void Typed(bool isRightToLeft, string before, string text, string expected, string after = "")
        {
            foreach ((string how, string[] parts) in new[] { ("at once", new[] { text }), ("by word", Regex.Matches(text, @"\S*\s?").Cast<Match>().Select(word => word.Value).Where(word => word.Length > 0).ToArray()),
                                                             ("by key", text.EnumerateRunes().Select(key => key.ToString()).ToArray()) })
            {
                using DocxWindowedDocument document = Open(folder, P(isRightToLeft, before, after));
                int at = before.Length == 0 ? 0 : before.Length - 2;
                foreach (string part in parts) { document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(at, 0, part)); at += part.Length; }
                Is(after.Length == 0 ? Runs(document.BlockXmlForTest(0)) : Directions(document.BlockXmlForTest(0)), expected, $"\"{text}\" typed {how} after \"{before}\", {(isRightToLeft ? "right to left" : "left to right")}");
            }
        }
        Typed(true, "R:גופן ", "abc def", "R:גופן |L:abc def");
        Typed(true, "R:גופן ", "abc def ", "R:גופן |L:abc def|R: ");
        Typed(true, "R:גופן ", "abc def ועוד", "R:גופן |L:abc def|R: ועוד");
        Typed(true, "R:גופן ", "abc, def (ghi) 12.5% ", "R:גופן |L:abc, def (ghi) 12.5%|R: ");
        Typed(true, "R:גופן ", "abc. ועוד", "R:גופן |L:abc|R:. ועוד");
        Typed(true, "R:של ", "12 ועוד", "R:של |L:12|R: ועוד");
        Typed(true, "R:סרט ", "3D ועוד", "R:סרט |L:3D|R: ועוד");
        Typed(true, "R:סרט ", "2nd ועוד", "R:סרט |L:2nd|R: ועוד");
        Typed(true, "R:של ", "12-34, 5% ועוד", "R:של |L:12-34|R:, |L:5%|R: ועוד");
        Typed(true, "R:של ", "abc (def) ועוד", "R:של |L:abc (def)|R: ועוד");
        Typed(true, "R:של ", "(לכל) abc", "R:של (לכל) |L:abc");
        Typed(false, "L:one ", "של (לכל) two", "L:one |R:של (לכל)|L: two");
        Typed(false, "L:one ", "[של two] (לכל)", "L:one [|R:של|L: two] (|R:לכל|L:)");
        Typed(true, "", "cafe\u0301 של", "L:cafe\u0301|R: של");
        Typed(false, "", "one שָׁ two", "L:one |R:שָׁ|L: two");
        Typed(true, "R:שלום", " a ב c", "R:שלום |L:a|R: ב |L:c");
        Typed(true, "R:שלום ", "abc def ", "R:שלום |L:abc def|R: לכל", "R:לכל");
        Typed(true, "R:שלום ", "two words 12, ", "R:שלום |L:two words 12|R:, לכל", "R:לכל");
        Typed(false, "L:one ", "שלום לכל two", "L:one |R:שלום לכל|L: two");
        Typed(false, "L:one ", "שלום, ", "L:one |R:שלום|L:, two", "L:two");
        Typed(false, "L:one ", "12 ", "L:one 12 two", "L:two");
        Typed(false, "", "של 12 two", "R:של 12|L: two");
        Typed(true, "R:של ", "\U0001F600 a\U0001D400b", "R:של \U0001F600 |L:a\U0001D400b");
        Typed(false, "", "שָׁלוֹם, one", "R:שָׁלוֹם|L:, one");
        Typed(true, "", "one, שלום", "L:one|R:, שלום");
    }

    /// <summary>What brings two texts together, or parts them.</summary>
    private static void Edits(string folder)
    {
        void After(string what, string body, string expected, params (int Block, DocxParagraphEdit Edit)[] edits)
        {
            using DocxWindowedDocument document = Open(folder, body);
            foreach ((int block, DocxParagraphEdit edit) in edits) document.ApplyParagraphEdit(block, edit);
            Is(string.Join("/", Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest).Where(xml => xml.Contains("<w:t")).Select(Runs)), expected, what);
        }
        After("the Hebrew between two Latin words deleted", P(true, "L:abc", "R: ועוד", "L:def"), "L:abc def", (0, new DocxParagraphReplaceText(4, 4, "")));
        After("the Latin between two Hebrew words deleted", P(false, "R:שלום", "L: one", "R:לכל"), "R:שלום לכל", (0, new DocxParagraphReplaceText(5, 3, "")));
        After("a letter put between a space and a stop", P(true, "L:abc", "R: . ועוד"), "L:abc d|R:. ועוד", (0, new DocxParagraphReplaceText(4, 0, "d")));
        After("a Hebrew letter in a Latin word", P(true, "L:abc def"), "L:ab|R:ג|L:c def", (0, new DocxParagraphReplaceText(2, 0, "ג")));
        After("a Hebrew letter at a Latin space", P(true, "L:abc def"), "L:abc|R: ג|L:def", (0, new DocxParagraphReplaceText(4, 0, "ג")));
        After("a word typed over", P(true, "L:abc", "R: של ", "L:def"), "L:abc and def", (0, new DocxParagraphReplaceText(4, 2, "and")));
        After("two paragraphs joined", P(true, "L:abc", "R: ") + P(true, "L:def"), "L:abc def", (0, new DocxParagraphJoinNext()));
        After("two paragraphs joined by a delete over their ends", P(true, "L:abc", "R: של") + P(true, "R:של", "L:def"), "L:abc |L:def", (0, new DocxParagraphReplaceRange(4, 1, 2, [""])));
        After("Enter in a Latin line", P(true, "L:abc. def"), "L:abc|R:. /L:def", (0, new DocxParagraphReplaceRange(5, 0, 5, ["", ""])));
        After("lines pasted", P(true, "R:שלום ", "R:לכל"), "R:שלום |L:one two|R:. /L:three four/R:חמש, |L:six|R:!/L:end|R: לכל", (0, new DocxParagraphReplaceRange(5, 0, 5, ["one two. ", "three four", "חמש, six!", "end "])));
        After("lines pasted in a Latin run of a right-to-left paragraph", P(true, "L:abc"), "L:abcx/L:one|R:. /L:ab/R:של, /L:y", (0, new DocxParagraphReplaceRange(3, 0, 3, ["x", "one. ", "ab", "של, ", "y"])));
        After("lines pasted in a run of the paragraph's direction", P(true, "R:של"), "R:שלא/R:ב. /L:one|R: /R:ג, /R:ד", (0, new DocxParagraphReplaceRange(2, 0, 2, ["א", "ב. ", "one ", "ג, ", "ד"])));
        string cell = P(true, "L:abc", "R: של ", "L:def"), table = $"<w:tbl><w:tr><w:tc>{cell}</w:tc><w:tc>{P(true, "L:x", "R: ב ", "L:y")}</w:tc></w:tr></w:tbl><w:p/>";
        After("in a cell", table, "L:abc and def|L:x|R: ב |L:y", (0, new DocxParagraphReplaceText(4, 2, "and")));
        After("over two cells", table, "L:abc z|L:y", (0, new DocxParagraphReplaceText(4, 11, "z")));
        After("the bracket that closes turns the one that opens, far before it", P(false, "R:של (לכל", "L: two"), "R:של|L: (|R:לכל|L: two)", (0, new DocxParagraphReplaceText(11, 0, ")")));
        After("a letter in brackets turns both", P(false, "R:של (12)", "L: two"), "R:של|L: (|R:12|L:d) two", (0, new DocxParagraphReplaceText(6, 0, "d")));
        After("a table put in a paragraph", P(true, "L:abc. def"), "L:abc|R:. //L:def", (0, new DocxInsertTable(5, 1, 1)));
        After("a formatted paste whose style turns the paragraph", P(false, "L:x"), "L:xabc|R:./L:y", (0, new DocxParagraphReplaceRangeFormatted(1, 0, 1, [new DocxPastedParagraph([new DocxPastedRun("abc.", null)], "Rtl"), new DocxPastedParagraph([new DocxPastedRun("y", null)], null)])));
        After("a replace over runs", P(true, "L:abc", "R: ש ", "L:def"), "L:abx def", (0, new DocxParagraphReplaceEach(0, [new(0, 2, 0, 5, "x")])));
        After("digits a file has in a Hebrew run stay there", P(true, "R:של 12 ועוד"), "R:שלא 12 ועוד", (0, new DocxParagraphReplaceText(2, 0, "א")));
        // replaced: one, each, all (by the bytes and by the runs)
        string found = P(true, "L:abc", "R: של ", "L:def");
        After("a replace", found, "L:abc and def", (0, new DocxParagraphReplaceEach(0, [new(0, 4, 0, 6, "and")])));
        string many = string.Concat(Enumerable.Repeat(found, 3));
        After("Replace All", many, "L:abc and def/L:abc and def/L:abc and def", (0, new DocxParagraphReplacePlain(0, 2, int.MaxValue, new DocxPlainFind("של", false, false), 2, "and")));
        After("Replace All, nothing in its place", many, "L:abc  def/L:abc  def/L:abc  def", (0, new DocxParagraphReplacePlain(0, 2, int.MaxValue, new DocxPlainFind("של", false, false), 2, "")));
        After("Replace All, Latin to Hebrew", string.Concat(Enumerable.Repeat(P(true, "R:של ", "L:abc", "R: של"), 3)), "R:של ועוד של/R:של ועוד של/R:של ועוד של",
            (0, new DocxParagraphReplacePlain(0, 2, int.MaxValue, new DocxPlainFind("abc", false, false), 3, "ועוד")));
        After("a replace with a line end", P(true, "L:abc", "R: של ", "L:def"), "L:abc. x/L:y def", (0, new DocxParagraphReplaceEach(0, [new(0, 3, 0, 6, ". x\ny")])));
        // the direction of the paragraph's style
        string styled = $"<w:p><w:pPr><w:pStyle w:val=\"Rtl\"/></w:pPr>{Run("L:abc")}</w:p>";
        After("right to left by its style", styled, "L:abc|R:.", (0, new DocxParagraphReplaceText(3, 0, ".")));
        After("its own direction over its style's", styled.Replace("</w:pPr>", "<w:bidi w:val=\"0\"/></w:pPr>"), "L:abc.", (0, new DocxParagraphReplaceText(3, 0, ".")));
        // a file that has them cut already: what is typed beside it mends that space, the others stay as they are
        string cut = P(true, "R:גופן ", "L:abc", "R: ", "L:def", "R: ", "L:ghi");
        After("typed at the end of cut words", cut, "R:גופן |L:abc|R: |L:def|R: |L:ghi jkl", (0, new DocxParagraphReplaceText(16, 0, " jkl")));
        After("typed in a cut word", cut, "R:גופן |L:abc|R: |L:dxef|R: |L:ghi", (0, new DocxParagraphReplaceText(10, 0, "x")));
        After("a letter typed at a cut space", cut, "R:גופן |L:abc xdef|R: |L:ghi", (0, new DocxParagraphReplaceText(9, 0, "x")));
    }

    /// <summary>In a note: the same, by its own edits.</summary>
    private static void InNote(string folder)
    {
        using DocxWindowedDocument document = Open(folder, P(true, "R:שלום"));
        document.ApplyParagraphEdit(0, new DocxParagraphInsertNote(4));
        void Type(int at, int end, string text) => document.ApplyParagraphEdit(0, new DocxParagraphEditNote(0, [new DocxNoteStep(0, new DocxParagraphReplaceRange(at, 0, end, [text]))]));
        string typed = "";
        foreach (string word in new[] { "שלום ", "לכל ", "abc" }) { Type(1 + typed.Length, 1 + typed.Length, word); typed += word; }
        string path = Path.Combine(folder, "direction-note.docx");
        File.Delete(path);
        document.SaveEditsAsCopy(path);
        using ZipArchive saved = ZipFile.OpenRead(path);
        using var reader = new StreamReader(saved.GetEntry("word/footnotes.xml")!.Open());
        string note = reader.ReadToEnd();
        TestReport.Check(Directions(note).EndsWith("L: |R:שלום לכל|L: abc", StringComparison.Ordinal), "typed in a note (left to right), a word at a time: " + Directions(note));
    }

    /// <summary>What stands beside the runs: it stays where it is, and what is not known is left.</summary>
    private static void Beside(string folder)
    {
        string Typed(string xml, string text, bool atEnd = true)
        {
            using DocxWindowedDocument document = Open(folder, xml);
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(TextOf(document.BlockXmlForTest(0)).Length, 0, text));
            return document.BlockXmlForTest(0);
        }
        // a picture, a note's mark or a symbol after the text of the run before: the new text does not go over it
        foreach (string item in new[] { "<w:drawing/>", "<w:footnoteReference w:id=\"2\"/>", "<w:sym w:font=\"Symbol\" w:char=\"F0A7\"/>" })
        {
            string made = Typed($"<w:p><w:pPr><w:bidi/></w:pPr><w:r>{Latin}<w:t>abc</w:t>{item}</w:r>{Run("R: ")}</w:p>", "def");
            int at = made.IndexOf(item, StringComparison.Ordinal);
            TestReport.Check(at > made.IndexOf("abc", StringComparison.Ordinal) && at < made.IndexOf("def", StringComparison.Ordinal), $"typed after {item}: it stays before the text: {made}");
            Is(Directions(made), "L:abc def", $"and the space beside {item} goes with the letters");
        }
        string styled = Typed($"<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>abc</w:t></w:r>{Run("R: ")}</w:p>", "def");
        Is(Runs(styled), "L:abc|L: def", "beside a run of another look: a run of its own look");
        string tracked = Typed($"<w:p><w:pPr><w:bidi/></w:pPr>{Run("L:abc")}<w:del w:id=\"1\"><w:r>{Hebrew}<w:delText>שלום</w:delText></w:r></w:del>{Run("R: ")}</w:p>", "def");
        TestReport.Check(tracked.Contains("<w:delText>שלום</w:delText></w:r></w:del>" + Run("R: ")), "a space beside a tracked deletion stays as it is: " + tracked);
        string link = Typed($"<w:p><w:pPr><w:bidi/></w:pPr><w:hyperlink w:anchor=\"a\">{Run("L:abc")}</w:hyperlink>{Run("R: ")}</w:p>", "def");
        TestReport.Check(link.Contains($"{Run("L:abc")}</w:hyperlink>") && Directions(link) == "L:abc def", "text after a link stays out of it: " + link);
        string inserted = Typed($"<w:p><w:pPr><w:bidi/></w:pPr>{Run("L:abc")}<w:ins w:id=\"1\">{Run("R:שלום")}</w:ins>{Run("R: ")}</w:p>", "def");
        TestReport.Check(inserted.Contains("</w:ins>" + Run("R: ")), "a space after a tracked insertion goes by its letters: " + inserted);
        string insertedLatin = Typed($"<w:p><w:pPr><w:bidi/></w:pPr>{Run("R:של")}<w:ins w:id=\"1\">{Run("L:xy")}</w:ins>{Run("R: ")}</w:p>", "def");
        TestReport.Check(insertedLatin.Contains("</w:ins>" + Run("L: def")), "and by Latin ones: " + insertedLatin);
        // written by Word: Hebrew in runs without w:rtl, a link with a page number; an edit beside it changes nothing of it
        const string Plain = "<w:t xml:space=\"preserve\">", Page = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> PAGEREF place </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        string whole = $"<w:hyperlink w:anchor=\"place\"><w:r>{Plain}כותרת </w:t></w:r>{Page}</w:hyperlink>", flagged = $"<w:hyperlink w:anchor=\"place\">{Run("R:כותרת ")}{Page}</w:hyperlink>";
        foreach (string held in new[] { whole, flagged })
            foreach (string properties in new[] { "", "<w:pPr><w:bidi/></w:pPr>" })
                foreach (string rest in new[] { $"<w:r>{Plain} אחרי הקישור</w:t></w:r>", $"<w:r>{Plain} after it</w:t></w:r>", Run("R: אחרי") })
                    foreach (string text in new[] { "", "ב", "b", " ", "(" })
                    {
                        using DocxWindowedDocument document = Open(folder, $"<w:p>{properties}{held}{rest}</w:p>");
                        int length = TextOf(document.BlockXmlForTest(0)).Length, from = length - TextOf($"<w:p>{rest}</w:p>").Length;
                        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(from, length - from, text));
                        string made = document.BlockXmlForTest(0);
                        if (!made.Contains(held.Replace("</w:hyperlink>", ""))) TestReport.Check(false, $"\"{text}\" in place of what follows a link (it may join the link's text): what the link holds stays: {made}");
                    }
        string unflagged = $"<w:p><w:r>{Plain}שלום, לכל </w:t></w:r></w:p>";
        Is(Runs(Typed(unflagged, " ")), "L:שלום, לכל  ", "a space typed in a Hebrew run without w:rtl");
        Is(Runs(Typed(unflagged, "ב")), "L:שלום, לכל |R:ב", "a letter typed there has its own; what Word wrote stays");
        string look = Typed(P(true, "R:שלום"), "x");
        TestReport.Check(Regex.IsMatch(look, $"<w:r>{Regex.Escape(Latin)}<w:t[^>]*>x</w:t></w:r>") && look.Contains(Hebrew), "the rest of the look stays, in its order: " + look);
        Is(Runs(Typed(P(true, "L:abc") .Replace("</w:p>", "<w:r><w:tab/></w:r></w:p>"), "ש")), "L:abc|L:\t|R:ש", "a tab stays in its run");
    }

    /// <summary>Random typing, deletes, joins and splits: the runs at the end are those of each paragraph's whole text cut once.</summary>
    private static void Random(string folder)
    {
        const string Letters = "abcאבג   .,12%()[]-$ب\u0301\u05B8";
        var random = new Random(51984210);
        string? wrong = null;
        for (int round = 0; round < 60 && wrong is null; round++)
        {
            bool isRightToLeft = round % 2 == 0;
            using DocxWindowedDocument document = Open(folder, P(isRightToLeft, isRightToLeft ? "R:אב" : "L:ab") + P(isRightToLeft, isRightToLeft ? "R:גד" : "L:cd"));
            for (int edit = 0; edit < 40 && wrong is null; edit++)
            {
                int paragraphs = Enumerable.Range(0, document.BlockCount)
                    .Count(at => document.BlockXmlForTest(at).StartsWith("<w:p>", StringComparison.Ordinal)), block = random.Next(paragraphs);
                int length = TextOf(document.BlockXmlForTest(block)).Length, from = random.Next(length + 1), count = random.Next(3) == 0 ? random.Next(Math.Min(4, length - from + 1)) : 0;
                string text = string.Concat(Enumerable.Range(0, random.Next(5)).Select(_ => Letters[random.Next(Letters.Length)]));
                DocxParagraphEdit made = random.Next(8) switch
                {
                    0 when block < paragraphs - 1 => new DocxParagraphJoinNext(),
                    1 => new DocxParagraphReplaceRange(from, block, from + count, [text, "ab ג"]),
                    2 when count > 0 => new DocxParagraphReplaceEach(block, [new(block, from, block, from + count, text)]),
                    _ => new DocxParagraphReplaceText(from, count, text),
                };
                document.ApplyParagraphEdit(block, made);
                for (int at = 0; at < document.BlockCount && wrong is null; at++)
                {
                    string xml = document.BlockXmlForTest(at);
                    if (!xml.StartsWith("<w:p>", StringComparison.Ordinal) || TextOf(xml) is not { Length: > 0 } whole) continue;
                    string cut = DocxTextDirection.Settled(P(isRightToLeft, "L:" + whole), [], [], isRightToLeft);
                    if (Directions(xml) != Directions(cut)) wrong = $"round {round}, edit {edit} {made}: {Directions(xml)}, the whole {Directions(cut)}";
                }
            }
        }
        TestReport.Check(wrong is null, "random edits: the runs are those of the whole text " + wrong);
    }

    /// <summary>What ICU 74's ubidi_setPara gives (scripts/make-unicode-bidi.py has the library): the text, the direction of the paragraph, each unit's level.</summary>
    private static readonly (string Text, bool IsRightToLeft, string Levels)[] IcuCases =
    [
        ("של abc (def) ועוד", false, "11000000000001111"),
        ("של abc (def) ועוד", true, "11122222222211111"),
        ("one של (לכל) two", false, "0000111111110000"),
        ("one של (לכל) two", true, "2221111111111222"),
        ("סרט 3D ועוד", false, "11112001111"),
        ("סרט 3D ועוד", true, "11112211111"),
        ("סרט 2nd ועוד", false, "111120001111"),
        ("סרט 2nd ועוד", true, "111122211111"),
        ("cafe\u0301 של", false, "00000011"),
        ("cafe\u0301 של", true, "22222111"),
        ("של 12-34, 5% ועוד", false, "11122222112211111"),
        ("של 12-34, 5% ועוד", true, "11122222112211111"),
        ("one של 12 two", false, "0000111220000"),
        ("one של 12 two", true, "2221111221222"),
        ("של 1,234.5 ועוד", false, "111222222211111"),
        ("של 1,234.5 ועוד", true, "111222222211111"),
        ("$12 של", false, "000011"),
        ("$12 של", true, "222111"),
        ("של $12", false, "111222"),
        ("של $12", true, "111222"),
        ("a [ב (c) ד] e", false, "0001000001000"),
        ("a [ב (c) ד] e", true, "2111112111112"),
        ("ב [a (ג) d] ה", false, "1000001000001"),
        ("ב [a (ג) d] ה", true, "1112111112111"),
        ("(ב a) c", false, "0100000"),
        ("(ב a) c", true, "1112112"),
        ("א(b", false, "100"),
        ("א(b", true, "112"),
        ("\u0628 12, 3", false, "1122112"),
        ("\u0628 12, 3", true, "1122112"),
        ("\u0628 1\u0662 a", false, "112200"),
        ("\u0628 1\u0662 a", true, "112212"),
        ("one, שלום.  ", false, "000001111000"),
        ("one, שלום.  ", true, "222111111111"),
        ("א\tb\nc ד ", false, "10000010"),
        ("א\tb\nc ד ", true, "11212111"),
        ("ש\u05B8 a", false, "1100"),
        ("ש\u05B8 a", true, "1112"),
        ("a\u2067ב 1\u2069c", false, "0011200"),
        ("a\u2067ב 1\u2069c", true, "2233422"),
        ("א \U0001F600 b", false, "100000"),
        ("א \U0001F600 b", true, "111112"),
        ("a\u200Fb. ג", false, "010001"),
        ("a\u200Fb. ג", true, "212111"),
        ("ב <a> ג", false, "1000001"),
        ("ב <a> ג", true, "1112111"),
        ("a-1 ב-1", false, "0000112"),
        ("a-1 ב-1", true, "2221112"),
        ("ב +1 a", false, "111200"),
        ("א \u2329b\u3009 ג", false, "1000001"),
        ("א \u2329b\u3009 ג", true, "1112111"),
        ("ב +1 a", true, "111212"),
    ];

    /// <summary>The levels are ICU's: the cases above, and random texts where the system has ICU (its own library, only here).</summary>
    private static void AsIcu()
    {
        static string LevelsOf(string text, bool isRightToLeft) => string.Concat(Html.UnicodeBidi.Levels(text.AsSpan(), isRightToLeft).Select(level => IcuBidi.Digit(level)));
        string? wrong = null;
        foreach ((string text, bool isRightToLeft, string levels) in IcuCases) if (LevelsOf(text, isRightToLeft) is var ours && ours != levels) wrong ??= $"{Named(text)} {isRightToLeft}: {ours}, not {levels}";
        TestReport.Check(wrong is null, $"{IcuCases.Length} texts have ICU's levels {wrong}");
        if (IcuBidi.Find() is not { } icu) { Console.WriteLine("   (no ICU on this system: the random texts are not compared with it)"); return; }
        var random = new Random(20261226);
        string[] alphabets = ["abאב 1.", "aאب1٢.,%+- ()\u0301\u05B8", "aא1 ([{)]}<>\u3008\u3009"      /* (ICU pairs U+3008 twice when U+232A follows too) */, "aאب1 (\u202A\u202B\u202C\u202D\u202E\u2066\u2067\u2068\u2069)\u0301\t\n", "aא1\u00AD\u200B\u200E\u200F\u061C \t\n$.\u0301"];
        int compared = 0;
        for (int i = 0; i < 200_000 && wrong is null; i++, compared++)
        {
            string letters = alphabets[i % alphabets.Length], text = string.Concat(Enumerable.Range(0, 1 + random.Next(i % 50 == 0 ? 80 : 14)).Select(_ => random.Next(30) == 0 ? "\U0001E900" : random.Next(30) == 0 ? "\U0001F600" : letters[random.Next(letters.Length)].ToString()));
            bool isRightToLeft = random.Next(2) == 0;
            if (LevelsOf(text, isRightToLeft) is var ours && icu.Levels(text, isRightToLeft) is var theirs && Seen(text, ours) != Seen(text, theirs)
                // (explicit marks round no letters of one of the two directions: ICU does not run the rules)
                && (!text.Any(c => Html.UnicodeBidi.IsExplicit(Html.UnicodeBidi.ClassOf(c))) || text.Contains('a') && text.Contains('א'))) wrong = $"{Named(text)} {isRightToLeft}: {ours}, ICU {theirs}";
        }
        TestReport.Check(wrong is null, $"{compared} random texts have ICU's levels {wrong}");
    }
    /// <summary>
    /// The levels but those of characters that are not seen and decide nothing (UAX #9 X9 takes them out: ICU gives them the level before or after); with explicit marks, or without a right-to-left letter,
    /// the direction alone (ICU writes level 0 for a text all of one direction, whatever its embeddings and digits). Without an accent on a bracket: N0 gives it the bracket's direction, ICU in some texts another.
    /// </summary>
    private static string Seen(string text, string levels)
    {
        bool isParityOnly = text.Any(c => Html.UnicodeBidi.IsExplicit(Html.UnicodeBidi.ClassOf(c))) || !Enumerable.Range(0, text.Length).Any(i => Html.UnicodeBidi.ClassAt(text.AsSpan(), i) is Html.UnicodeBidiClass.R or Html.UnicodeBidiClass.AL);
        bool IsOnBracket(int at)
        {
            if (Html.UnicodeBidi.ClassAt(text.AsSpan(), at) != Html.UnicodeBidiClass.NSM) return false;
            while (at > 0 && Html.UnicodeBidi.ClassAt(text.AsSpan(), at) is Html.UnicodeBidiClass.NSM or Html.UnicodeBidiClass.BN) at--;
            return Html.UnicodeBidi.IsBracket(text[at]);
        }
        return string.Concat(levels.Where((_, i) => !IsOnBracket(i) && !Html.UnicodeBidi.IsTakenOut(Html.UnicodeBidi.ClassAt(text.AsSpan(), i))).Select(level => isParityOnly ? (char)('0' + ((level <= '9' ? level : level - 'A' + 10) & 1)) : level));
    }
    private static string Named(string text) => string.Concat(text.Select(c => c is > ' ' and < (char)127 ? c.ToString() : $"<{(int)c:X4}>"));

    /// <summary>The work of a paragraph's edit is its length: many places in one long paragraph are one pass (the time against four times fewer).</summary>
    private static void LongParagraph(string folder)
    {
        double Time(int matches)
        {
            double best = double.MaxValue;
            for (int i = 0; i < 3; i++)
            {
                using DocxWindowedDocument document = Open(folder, P(true, "R:" + string.Concat(Enumerable.Repeat("של ועוד ", matches))));
                var watch = System.Diagnostics.Stopwatch.StartNew();
                document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 0, int.MaxValue, new DocxPlainFind("של", false, false), 2, "abc"));
                best = Math.Min(best, watch.Elapsed.TotalMilliseconds);
            }
            return best;
        }
        double few = Time(1000), many = Time(4000);
        TestReport.Check(many < Math.Max(40, few * 9), $"Hebrew to Latin in one paragraph: 1000 places {few:F0} ms, 4000 {many:F0} ms");
    }
}
