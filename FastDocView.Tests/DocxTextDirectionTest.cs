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
    }

    /// <summary>The runs, neighbours of one direction as one: what Word draws.</summary>
    private static string Directions(string xml) => Regex.Replace(Runs(xml), @"(?<=(^|\|)([RL]):[^|]*)\|\2:", "");
    private static string Runs(string xml) => string.Join("|", Regex.Matches(xml, "<w:r>.*?</w:r>").Cast<Match>()
        .Select(run => (run.Value.Contains("<w:rtl/>") ? "R:" : "L:") + Regex.Replace(Regex.Replace(run.Value, "<w:tab/>", "\t"), "<[^>]*>", "")).Where(run => run.Length > 2));
    private static string Run(string text) => text.Length == 0 ? "" : $"<w:r>{(text[0] == 'R' ? Hebrew : Latin)}<w:t xml:space=\"preserve\">{text.Substring(2)}</w:t></w:r>";
    private static string P(bool isRightToLeft, params string[] runs) => $"<w:p>{(isRightToLeft ? "<w:pPr><w:bidi/></w:pPr>" : "")}{string.Concat(runs.Select(Run))}</w:p>";
    private static void Is(string made, string expected, string what) => TestReport.Check(made == expected, what + (made == expected ? "" : $": {made}, not {expected}"));

    private static DocxWindowedDocument Open(string folder, string body)
    {
        string path = Path.Combine(folder, "direction.docx");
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

    private static string TextOf(string xml) => DocxParagraphEditor.Text(xml);

    /// <summary>Each text typed at once, a word at a time and key by key after what stands there, in a paragraph of each direction: the same runs.</summary>
    private static void Texts(string folder)
    {
        void Typed(bool isRightToLeft, string before, string text, string expected, string after = "")
        {
            foreach ((string how, string[] parts) in new[] { ("at once", new[] { text }), ("by word", Regex.Matches(text, @"\S*\s?").Cast<Match>().Select(word => word.Value).Where(word => word.Length > 0).ToArray()),
                                                             ("by key", text.Select(key => key.ToString()).ToArray()) })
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
        Typed(true, "R:של ", "12 ועוד", "R:של 12 ועוד");        // (LibreOffice: the digits left to right, EDIT-FIDELITY.md)
        Typed(true, "R:שלום", " a ב c", "R:שלום |L:a|R: ב |L:c");
        Typed(true, "R:שלום ", "abc def ", "R:שלום |L:abc def|R: לכל", "R:לכל");
        Typed(true, "R:שלום ", "two words 12, ", "R:שלום |L:two words 12|R:, לכל", "R:לכל");
        Typed(false, "L:one ", "שלום לכל two", "L:one |R:שלום לכל|L: two");
        Typed(false, "L:one ", "שלום, ", "L:one |R:שלום|L:, two", "L:two");
        Typed(false, "L:one ", "12 ", "L:one 12 two", "L:two");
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
        string look = Typed(P(true, "R:שלום"), "x");
        TestReport.Check(Regex.IsMatch(look, $"<w:r>{Regex.Escape(Latin)}<w:t[^>]*>x</w:t></w:r>") && look.Contains(Hebrew), "the rest of the look stays, in its order: " + look);
        Is(Runs(Typed(P(true, "L:abc") .Replace("</w:p>", "<w:r><w:tab/></w:r></w:p>"), "ש")), "L:abc|L:\t|R:ש", "a tab stays in its run");
    }

    /// <summary>Random typing, deletes, joins and splits: the runs at the end are those of each paragraph's whole text cut once.</summary>
    private static void Random(string folder)
    {
        const string Letters = "abcאבג   .,12%";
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
                    string cut = DocxTextDirection.Settled(P(isRightToLeft, "L:" + whole), [(0, whole.Length)], isRightToLeft);
                    if (Directions(xml) != Directions(cut)) wrong = $"round {round}, edit {edit} {made}: {Directions(xml)}, the whole {Directions(cut)}";
                }
            }
        }
        TestReport.Check(wrong is null, "random edits: the runs are those of the whole text " + wrong);
    }
}
