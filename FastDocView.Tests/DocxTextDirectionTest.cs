using System.IO.Compression;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The directions of the runs an edit makes (<see cref="DocxTextDirection"/>): what real Word saved for the same (<see cref="WordCases"/>), and that what stood in the file stays as it was.
/// R: a run with w:rtl, L: one without.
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
        AsWord(folder);
        Typed(folder);
        TypedOn(folder);
        Behind(folder);
        Placed(folder);
        InNote(folder);
        Beside(folder);
        Random(folder);
        ByStyle(folder);
        Lines();
        LongParagraph(folder);
    }

    /// <summary>The runs, neighbours of one direction as one: what Word draws.</summary>
    private static string Directions(string xml) => Regex.Replace(Runs(xml), @"(?<=(^|\|)([RL]):[^|]*)\|\2:", "");
    private static string Runs(string xml) => string.Join("|", Regex.Matches(xml, "<w:r>.*?</w:r>").Cast<Match>()
        .Select(run => (run.Value.Contains("<w:rtl/>") ? "R:" : "L:") + Regex.Replace(Regex.Replace(run.Value, "<w:tab/>", "\t"), "<[^>]*>", "")).Where(run => run.Length > 2));
    private static string Run(string text) => text.Length == 0 ? "" : $"<w:r>{(text[0] == 'R' ? Hebrew : Latin)}<w:t xml:space=\"preserve\">{text.Substring(2)}</w:t></w:r>";
    private static string P(bool isRightToLeft, params string[] runs) => $"<w:p>{(isRightToLeft ? "<w:pPr><w:bidi/></w:pPr>" : "")}{string.Concat(runs.Select(Run))}</w:p>";
    private static void Is(string made, string expected, string what) => TestReport.Check(made == expected, what + (made == expected ? "" : $": {made}, not {expected}"));

    private static DocxWindowedDocument Open(string folder, string body, string name = "direction.docx", string ofStyles = "")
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
                + $"<w:style w:type=\"paragraph\" w:styleId=\"Rtl\"><w:name w:val=\"Rtl\"/><w:pPr><w:bidi/></w:pPr></w:style>{ofStyles}</w:styles>");
            Entry("word/document.xml", $"<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
        }
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static string TextOf(string xml) => DocxParagraphEditor.Text(xml);

    /// <summary>
    /// What Word saved (word-digits-in-hebrew-probe.ps1, runs 51999930365, 52001404819, 52001718219, 52002323433): a file's runs (none: an empty paragraph), the place, what is done there first and to
    /// how much, the text and how it is put in, the runs then (neighbours of one direction as one, ¶ between paragraphs). Keys: a letter at a time.
    /// </summary>
    private static readonly (string Name, bool IsRightToLeft, string Runs, int At, string First, string Count, string Text, string How, string Expected)[] WordCases =
    [
        ("number", true, "", 0, "", "0", "של 12 ועוד", "keys", "R:של 12 ועוד"),
        ("number", true, "", 0, "", "0", "של 12 ועוד", "pasted", "R:של 12 ועוד"),
        ("digit-before-latin", true, "", 0, "", "0", "סרט 3D ועוד", "keys", "R:סרט 3|L:D |R:ועוד"),
        ("digit-before-latin", true, "", 0, "", "0", "סרט 3D ועוד", "pasted", "R:סרט 3|L:D|R: ועוד"),
        ("numbers-and-stops", true, "", 0, "", "0", "עמ' 5, 7-9 (ועוד 12)", "keys", "R:עמ' 5, 7-9 (ועוד 12)"),
        ("numbers-and-stops", true, "", 0, "", "0", "עמ' 5, 7-9 (ועוד 12)", "pasted", "R:עמ' 5, 7-9 (ועוד 12)"),
        ("in-latin", false, "", 0, "", "0", "one של 12 two", "keys", "L:one |R:של 12 |L:two"),
        ("in-latin", false, "", 0, "", "0", "one של 12 two", "pasted", "L:one |R:של 12|L: two"),
        ("latin-words", true, "", 0, "", "0", "גופן abc def ועוד", "keys", "R:גופן |L:abc def |R:ועוד"),
        ("latin-words", true, "", 0, "", "0", "גופן abc def ועוד", "pasted", "R:גופן |L:abc def|R: ועוד"),
        ("digits-after-latin", true, "", 0, "", "0", "גופן part 12 ועוד", "keys", "R:גופן |L:part 12 |R:ועוד"),
        ("digits-after-latin", true, "", 0, "", "0", "גופן part 12 ועוד", "pasted", "R:גופן |L:part 12|R: ועוד"),
        ("letter-digit", true, "", 0, "", "0", "גופן A4 ועוד", "keys", "R:גופן |L:A4 |R:ועוד"),
        ("letter-digit", true, "", 0, "", "0", "גופן A4 ועוד", "pasted", "R:גופן |L:A4|R: ועוד"),
        ("digit-dash-letter", true, "", 0, "", "0", "גופן 3-D ועוד", "keys", "R:גופן 3-|L:D |R:ועוד"),
        ("digit-dash-letter", true, "", 0, "", "0", "גופן 3-D ועוד", "pasted", "R:גופן 3-|L:D|R: ועוד"),
        ("brackets-after-latin", true, "", 0, "", "0", "של abc (def) ועוד", "keys", "R:של |L:abc (def) |R:ועוד"),
        ("brackets-after-latin", true, "", 0, "", "0", "של abc (def) ועוד", "pasted", "R:של |L:abc (def)|R: ועוד"),
        ("latin-in-brackets", true, "", 0, "", "0", "של (abc) ועוד", "keys", "R:של (|L:abc) |R:ועוד"),
        ("latin-in-brackets", true, "", 0, "", "0", "של (abc) ועוד", "pasted", "R:של (|L:abc|R:) ועוד"),
        ("stops-after-latin", true, "", 0, "", "0", "של abc, def. ועוד", "keys", "R:של |L:abc, def. |R:ועוד"),
        ("stops-after-latin", true, "", 0, "", "0", "של abc, def. ועוד", "pasted", "R:של |L:abc, def|R:. ועוד"),
        ("accent", true, "", 0, "", "0", "cafe\u0301 של", "keys", "L:cafe\u0301 |R:של"),
        ("accent", true, "", 0, "", "0", "cafe\u0301 של", "pasted", "L:cafe\u0301|R: של"),
        ("hebrew-in-brackets-in-latin", false, "", 0, "", "0", "one של (לכל) two", "keys", "L:one |R:של (לכל) |L:two"),
        ("hebrew-in-brackets-in-latin", false, "", 0, "", "0", "one של (לכל) two", "pasted", "L:one |R:של (לכל)|L: two"),
        ("hebrew-words-in-latin", false, "", 0, "", "0", "one לכל שלום two", "keys", "L:one |R:לכל שלום |L:two"),
        ("hebrew-words-in-latin", false, "", 0, "", "0", "one לכל שלום two", "pasted", "L:one |R:לכל שלום|L: two"),
        ("numbers-both-sides-in-latin", false, "", 0, "", "0", "one 12 של 34 two", "keys", "L:one 12 |R:של 34 |L:two"),
        ("numbers-both-sides-in-latin", false, "", 0, "", "0", "one 12 של 34 two", "pasted", "L:one 12 |R:של 34|L: two"),
        ("into-digit-in-number", true, "R:של 12 ועוד", 4, "", "0", "9", "keys", "R:של 192 ועוד"),
        ("into-digit-after-number", true, "R:של 12 ועוד", 5, "", "0", "3", "keys", "R:של 123 ועוד"),
        ("into-digit-at-the-end", true, "R:של 12", 5, "", "0", "3", "keys", "R:של 123"),
        ("into-latin-after-digit", true, "R:של 3 ועוד", 4, "", "0", "D", "keys", "R:של 3|L:D|R: ועוד"),
        ("into-latin-after-latin", true, "R:של abc", 6, "", "0", " def", "keys", "R:של abc |L:def"),
        ("into-latin-in-latin", true, "R:של abc ועוד", 4, "", "0", "x", "keys", "R:של a|L:x|R:bc ועוד"),
        ("into-unflagged-in-word", true, "L:שלום ועוד", 2, "", "0", "א", "keys", "L:של|R:א|L:ום ועוד"),
        ("into-unflagged-after", true, "L:שלום ועוד", 9, "", "0", " עוד", "keys", "L:שלום ועוד |R:עוד"),
        ("into-digits-after-unflagged-in-latin", false, "L:של", 2, "", "0", "12", "keys", "L:של12"),
        ("start-number-latin", true, "", 0, "", "0", "12 abc", "keys", "R:12 |L:abc"),
        ("start-number-latin", true, "", 0, "", "0", "12 abc", "pasted", "R:12 |L:abc"),
        ("start-brackets", true, "", 0, "", "0", "(abc) של", "keys", "R:(|L:abc) |R:של"),
        ("start-brackets", true, "", 0, "", "0", "(abc) של", "pasted", "R:(|L:abc|R:) של"),
        ("start-number-hebrew", true, "", 0, "", "0", "12 של", "keys", "R:12 של"),
        ("start-number-hebrew", true, "", 0, "", "0", "12 של", "pasted", "R:12 של"),
        ("start-number-latin-ltr", false, "", 0, "", "0", "12 abc", "keys", "L:12 abc"),
        ("start-number-latin-ltr", false, "", 0, "", "0", "12 abc", "pasted", "L:12 abc"),
        ("start-brackets-ltr", false, "", 0, "", "0", "(abc) של", "keys", "L:(abc) |R:של"),
        ("start-brackets-ltr", false, "", 0, "", "0", "(abc) של", "pasted", "L:(abc) |R:של"),
        ("start-number-hebrew-ltr", false, "", 0, "", "0", "12 של", "keys", "L:12 |R:של"),
        ("start-number-hebrew-ltr", false, "", 0, "", "0", "12 של", "pasted", "L:12 |R:של"),
        ("start-digits-alone", true, "", 0, "", "0", "12, 34", "keys", "R:12, 34"),
        ("start-digits-alone", true, "", 0, "", "0", "12, 34", "pasted", "R:12, 34"),
        ("start-pair-of-both", true, "", 0, "", "0", "abc (def של) ועוד", "keys", "L:abc (def |R:של) ועוד"),
        ("start-pair-of-both", true, "", 0, "", "0", "abc (def של) ועוד", "pasted", "L:abc|R: (|L:def|R: של) ועוד"),
        ("start-pair-of-both-ltr", false, "", 0, "", "0", "של (לכל abc) two", "keys", "R:של (לכל |L:abc) two"),
        ("start-pair-of-both-ltr", false, "", 0, "", "0", "של (לכל abc) two", "pasted", "R:של|L: (|R:לכל|L: abc) two"),
        ("start-percent-ltr", false, "", 0, "", "0", "one של 5% two", "keys", "L:one |R:של 5% |L:two"),
        ("start-percent-ltr", false, "", 0, "", "0", "one של 5% two", "pasted", "L:one |R:של 5%|L: two"),
        ("start-range-ltr", false, "", 0, "", "0", "one של 12-34, 5 two", "keys", "L:one |R:של 12-34, 5 |L:two"),
        ("start-range-ltr", false, "", 0, "", "0", "one של 12-34, 5 two", "pasted", "L:one |R:של 12-34, 5|L: two"),
        ("edit-edge-digit", true, "R:של |L:abc|R: ועוד", 6, "", "0", "5", "keys", "R:של |L:abc5|R: ועוד"),
        ("edit-edge-digit", true, "R:של |L:abc|R: ועוד", 6, "", "0", "5", "pasted", "R:של |L:abc5|R: ועוד"),
        ("edit-edge-stop", true, "R:של |L:abc|R: ועוד", 6, "", "0", ",", "keys", "R:של |L:abc,|R: ועוד"),
        ("edit-edge-stop", true, "R:של |L:abc|R: ועוד", 6, "", "0", ",", "pasted", "R:של |L:abc|R:, ועוד"),
        ("edit-edge-digit-before-latin", true, "R:של |L:abc|R: ועוד", 3, "", "0", "5", "keys", "R:של 5|L:abc|R: ועוד"),
        ("edit-edge-digit-before-latin", true, "R:של |L:abc|R: ועוד", 3, "", "0", "5", "pasted", "R:של 5|L:abc|R: ועוד"),
        ("edit-edge-bracket-before-latin", true, "R:של |L:abc|R: ועוד", 3, "", "0", "(", "keys", "R:של (|L:abc|R: ועוד"),
        ("edit-edge-bracket-before-latin", true, "R:של |L:abc|R: ועוד", 3, "", "0", "(", "pasted", "R:של (|L:abc|R: ועוד"),
        ("edit-edge-words", true, "R:של |L:abc|R: ועוד", 6, "", "0", " def, ", "keys", "R:של |L:abc def, |R: ועוד"),
        ("edit-edge-words", true, "R:של |L:abc|R: ועוד", 6, "", "0", " def, ", "pasted", "R:של |L:abc def|R:,  ועוד"),
        ("edit-first-digit", true, "L:abc|R: של", 0, "", "0", "5", "keys", "L:5abc|R: של"),
        ("edit-first-digit", true, "L:abc|R: של", 0, "", "0", "5", "pasted", "L:5abc|R: של"),
        ("edit-first-space", false, "R:של|L: abc", 0, "", "0", " ", "keys", "R: של|L: abc"),
        ("edit-first-space", false, "R:של|L: abc", 0, "", "0", " ", "pasted", "L: |R:של|L: abc"),
        ("edit-deleted-digit", true, "R:של |L:abc|R: ועוד", 3, "delete", "3", "5", "keys", "R:של 5 ועוד"),
        ("edit-deleted-digit", true, "R:של |L:abc|R: ועוד", 3, "delete", "3", "5", "pasted", "R:של 5 ועוד"),
        ("edit-deleted-space", true, "R:של |L:abc|R: ועוד", 3, "delete", "3", " ", "keys", "R:של   ועוד"),
        ("edit-deleted-space", true, "R:של |L:abc|R: ועוד", 3, "delete", "3", " ", "pasted", "R:של   ועוד"),
        ("edit-deleted-hebrew", true, "R:של |L:abc|R: ועוד", 3, "delete", "3", "ב", "keys", "R:של ב ועוד"),
        ("edit-deleted-hebrew", true, "R:של |L:abc|R: ועוד", 3, "delete", "3", "ב", "pasted", "R:של ב ועוד"),
        ("edit-deleted-first-digit", true, "L:abc|R: של", 0, "delete", "3", "5", "keys", "R:5 של"),
        ("edit-deleted-first-digit", true, "L:abc|R: של", 0, "delete", "3", "5", "pasted", "R:5 של"),
        ("edit-deleted-all-digit", true, "L:abc", 0, "delete", "3", "5", "keys", "R:5"),
        ("edit-deleted-all-digit", true, "L:abc", 0, "delete", "3", "5", "pasted", "R:5"),
        ("edit-over-digit", true, "R:של |L:abc|R: ועוד", 3, "select", "3", "5", "keys", "R:של |L:5|R: ועוד"),
        ("edit-over-digit", true, "R:של |L:abc|R: ועוד", 3, "select", "3", "5", "pasted", "R:של |L:5|R: ועוד"),
        ("edit-over-stop", true, "R:של |L:abc|R: ועוד", 3, "select", "3", "(", "keys", "R:של |L:(|R: ועוד"),
        ("edit-over-stop", true, "R:של |L:abc|R: ועוד", 3, "select", "3", "(", "pasted", "R:של ( ועוד"),
        ("edit-over-hebrew", true, "R:של |L:abc|R: ועוד", 3, "select", "3", "בב 5", "keys", "R:של בב 5 ועוד"),
        ("edit-over-hebrew", true, "R:של |L:abc|R: ועוד", 3, "select", "3", "בב 5", "pasted", "R:של בב 5 ועוד"),
        ("edit-over-both", true, "R:של |L:abc|R: ועוד", 2, "select", "3", "5", "keys", "R:של|L:5c|R: ועוד"),
        ("edit-over-both", true, "R:של |L:abc|R: ועוד", 2, "select", "3", "5", "pasted", "R:של5|L:c|R: ועוד"),
        ("edit-enter-digit", true, "R:של |L:abc|R: ועוד", 5, "enter", "0", "5", "keys", "R:של |L:ab¶L:5c|R: ועוד"),
        ("edit-enter-digit", true, "R:של |L:abc|R: ועוד", 5, "enter", "0", "5", "pasted", "R:של |L:ab¶L:5c|R: ועוד"),
        ("edit-enter-edge-digit", true, "R:של |L:abc|R: ועוד", 6, "enter", "0", "5", "keys", "R:של |L:abc¶R:5 ועוד"),
        ("edit-enter-edge-digit", true, "R:של |L:abc|R: ועוד", 6, "enter", "0", "5", "pasted", "R:של |L:abc¶R:5 ועוד"),
        ("edit-enter-end-digit", true, "R:של |L:abc", 6, "enter", "0", "5", "keys", "R:של |L:abc¶R:5"),
        ("edit-enter-end-digit", true, "R:של |L:abc", 6, "enter", "0", "5", "pasted", "R:של |L:abc¶R:5"),
        ("edit-enter-end-space-hebrew", true, "R:של |L:abc", 6, "enter", "0", " ב", "keys", "R:של |L:abc¶R: ב"),
        ("edit-enter-end-space-hebrew", true, "R:של |L:abc", 6, "enter", "0", " ב", "pasted", "R:של |L:abc¶R: ב"),
        ("edit-replace-all-latin", true, "L:abc|R: ש |L:def", 0, "replace", "c ש", "x", "replaced", "L:abx|R: |L:def"),
        ("edit-replace-all-digit", true, "R:של |L:abc|R: ועוד", 0, "replace", "abc", "5", "replaced", "R:של |L:5|R: ועוד"),
        ("edit-replace-all-words", true, "R:של בב ועוד", 0, "replace", "בב", "abc, def.", "replaced", "R:של |L:abc, def|R:. ועוד"),
        ("edit-replace-all-number", true, "R:של 125 ועוד", 0, "replace", "2", "9", "replaced", "R:של 195 ועוד"),
    ];

    /// <summary>Where ours differs from Word's, with ours: EDIT-FIDELITY.md says why.</summary>
    private static readonly Dictionary<string, string> Named = new()
    {
        // a paragraph's first run keeps its look when its text goes (as at a caret after a deletion anywhere: LibreOffice)
        ["edit-deleted-first-digit-keys"] = "L:5|R: של",
        ["edit-deleted-first-digit-pasted"] = "L:5|R: של",
        // a space before a Hebrew letter after Hebrew in runs without w:rtl: Word was asked by keys only, where it stays; put in whole not measured, by the rule it is the paragraph's
        ["into-unflagged-after-keys"] = "L:שלום ועוד|R: עוד",
        // typed over a selection: into the run it begins in
        ["edit-over-both-keys"] = "R:של5|L:c|R: ועוד",
    };

    private static void AsWord(string folder)
    {
        string drawn = Path.Combine(folder, "drawn");      // for scripts/word-text-direction-check.ps1: ours, and the runs Word saved
        if (Directory.Exists(drawn)) Directory.Delete(drawn, recursive: true);
        Directory.CreateDirectory(drawn);
        var whole = WordCases.Where(word => word.How == "pasted").ToDictionary(word => word.Name, word => word.Expected);
        foreach ((string name, bool isRightToLeft, string runs, int at, string first, string count, string text, string how, string measured) in WordCases)
        {
            // typed: as the same text put in whole (Word's own keys, Selection.TypeText, leave each sign in the run at the caret)
            string expected = how == "keys" ? whole.GetValueOrDefault(name, measured) : measured;
            string source = P(isRightToLeft, runs.Split('|', StringSplitOptions.RemoveEmptyEntries)), file = $"{name}-{how}";
            using DocxWindowedDocument document = Open(folder, source);
            int block = 0, place = at;
            if (first == "replace") document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 0, int.MaxValue, new DocxPlainFind(count, false, false), new DocxReplaceText(text, false, false)));
            else
            {
                int length = int.Parse(count);
                if (first == "delete") { document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(at, length, "")); length = 0; }
                if (first == "enter") { document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(at, 0, at, ["", ""])); (block, place) = (1, 0); }
                foreach (string part in how == "keys" ? text.Select(key => key.ToString()).ToArray() : [text])
                {
                    document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(place, length, part));
                    (place, length) = (place + part.Length, 0);
                }
            }
            string made = string.Join("¶", Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest).Where(xml => xml.StartsWith("<w:p>", StringComparison.Ordinal)).Select(Directions));
            Is(made, Named.GetValueOrDefault(file, expected), $"{file}: \"{text}\" {first} at {at} of \"{runs}\", as Word");
            if (runs.Length > 0 || Named.ContainsKey(file)) continue;
            document.SaveEdits();
            File.Copy(Path.Combine(folder, "direction.docx"), Path.Combine(drawn, $"{file}-ours.docx"));
            using (Open(folder, P(isRightToLeft, expected.Split('|')))) { }
            File.Copy(Path.Combine(folder, "direction.docx"), Path.Combine(drawn, $"{file}-word.docx"));
        }
    }

    /// <summary>Text of one direction typed at once or key by key: the same runs. A number that stands in a run goes on in it, wherever it is typed in.</summary>
    private static void Typed(string folder)
    {
        void Is(bool isRightToLeft, string runs, int at, string text, string expected)
        {
            foreach (bool byKey in new[] { false, true })
            {
                using DocxWindowedDocument document = Open(folder, P(isRightToLeft, runs.Split('|', StringSplitOptions.RemoveEmptyEntries)));
                int place = at;
                foreach (string part in byKey ? text.EnumerateRunes().Select(key => key.ToString()).ToArray() : [text])
                {
                    document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(place, 0, part));
                    place += part.Length;
                }
                DocxTextDirectionTest.Is(Directions(document.BlockXmlForTest(0)), expected, $"\"{text}\" typed {(byKey ? "by key" : "at once")} at {at} of \"{runs}\"");
            }
        }
        Is(true, "R:גופן ", 5, "abc def ", "R:גופן |L:abc def ");
        Is(true, "R:גופן |L:abc ", 9, "def", "R:גופן |L:abc def");
        Is(true, "R:של ", 3, "abc, def (ghi) 12.5% ", "R:של |L:abc, def (ghi) 12.5% ");
        // where something stands behind the caret nothing waits: its user may stop there
        Is(true, "R:של לכל", 3, "word ", "R:של |L:word|R: לכל");
        Is(true, "R:של לכל", 3, "two words, ", "R:של |L:two words|R:, לכל");
        Is(true, "R:של לכל", 3, "part 12 ", "R:של |L:part 12|R: לכל");
        Is(true, "R:של לכל", 3, "part 12% (a) ", "R:של |L:part 12% (a)|R: לכל");
        Is(false, "L:one two", 4, "של ", "L:one |R:של|L: two");
        Is(false, "L:one two", 4, "פרק 12 ", "L:one |R:פרק 12|L: two");
        Is(false, "L:one two", 4, "(של) ", "L:one (|R:של|L:) two");
        Is(true, "R:של .", 3, "word ", "R:של |L:word|R: .");
        Is(true, "", 0, "cafe\u0301 ", "L:cafe\u0301 ");
        Is(false, "L:one ", 4, "שָׁלוֹם ", "L:one |R:שָׁלוֹם ");
        Is(true, "R:של ", 3, "\U0001F600 a\U0001D400b", "R:של \U0001F600 |L:a\U0001D400b");
        Is(true, "R:של |L:abc|R: ועוד", 6, "ב", "R:של |L:abc|R:ב ועוד");
        // a stop between the two directions, in a left-to-right paragraph
        Is(false, "", 0, "one של. two", "L:one |R:של|L:. two");
        Is(false, "", 0, "one של, לכל: two", "L:one |R:של, לכל|L:: two");
        // a digit goes with the letter before it, in a number too; right before one of the other direction Word cuts the number (ask-number-before-number)
        Is(true, "R:של 12 ועוד", 3, "pq 5", "R:של |L:pq 5|R:12 ועוד");
        // a number is in one run
        Is(true, "R:של 12", 5, "3", "R:של 123");
        Is(true, "R:של 12 ועוד", 4, "9", "R:של 192 ועוד");
        Is(true, "R:19", 2, "48", "R:1948");
        Is(true, "R:של 12/3", 7, "/20", "R:של 12/3/20");
        Is(true, "R:של 12 ועוד", 5, "%", "R:של 12% ועוד");
        Is(true, "R:של 12 ועוד", 5, ".5", "R:של 12.5 ועוד");
        Is(true, "R:של 12 ועוד", 3, "9", "R:של 912 ועוד");
        Is(true, "R:של |L:12|R: ועוד", 4, "9", "R:של |L:192|R: ועוד");       // LibreOffice's file
        Is(true, "R:של |L:12|R: ועוד", 5, ",5", "R:של |L:12,5|R: ועוד");
        Is(true, "R:של abc 12", 9, "3", "R:של abc 123");
        // a bracket that closes nothing does not keep the next one from its own
        Is(true, "R:של [|L:abc", 7, "]", "R:של [|L:abc|R:]");
        Is(true, "R:של [|L:abc", 7, ")]", "R:של [|L:abc|R:)]");
    }

    /// <summary>What is no letter turns only while it is typed on: not once another edit, an undo or a caret elsewhere came between, nor what stood in the file. The turn is of the letter's own undo step, and its journal record's.</summary>
    private static void TypedOn(string folder)
    {
        static void Keys(DocxWindowedDocument document, int at, string text, int block = 0)
        {
            foreach (char key in text) document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(at++, 0, key.ToString()));
        }
        void Is(DocxWindowedDocument document, string expected, string what) => DocxTextDirectionTest.Is(Directions(document.BlockXmlForTest(0)), expected, what);
        string source = P(true, "R:של ");
        using (DocxWindowedDocument document = Open(folder, source))
        {
            Keys(document, 3, "abc. ");
            Is(document, "R:של |L:abc. ", "a stop and a space typed after Latin wait there");
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(8, 0, "ו"));
            Is(document, "R:של |L:abc|R:. ו", "and go over with the Hebrew letter after them");
            document.Undo();
            Is(document, "R:של |L:abc. ", "one undo takes the letter and their turn");
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(8, 0, "ו"));
            Is(document, "R:של |L:abc. |R:ו", "typed after an undo: they stay");
        }
        using (DocxWindowedDocument document = Open(folder, source))
        {
            Keys(document, 3, "abc. x");
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(8, 1, ""));
            Keys(document, 8, "ועוד");
            Is(document, "R:של |L:abc|R:. ועוד", "a Backspace between is typing too");
        }
        using (DocxWindowedDocument document = Open(folder, source))
        {
            Keys(document, 3, "abc. ");
            Keys(document, 0, "ו");
            Keys(document, 9, "ו");
            Is(document, "R:ושל |L:abc. |R:ו", "typed elsewhere between: they stay");
        }
        // before text that stands there: each key as if all had been typed at once, run by run, and one undo for each
        foreach ((bool isRight, string runs, int at, string text) in new[] { (true, "R:של לכל", 3, "two words, 12 of (them) "), (false, "L:one two", 4, "של לכל, 12 (ועוד) "), (true, "R:של |L:ab|R: לכל", 5, " cd e ") })
        {
            string body = P(isRight, runs.Split('|'));
            using DocxWindowedDocument document = Open(folder, body, "direction-keys.docx");
            var stood = new List<string>();
            for (int i = 0; i < text.Length; i++)
            {
                stood.Add(document.BlockXmlForTest(0));
                Keys(document, at + i, text.Substring(i, 1));
                using DocxWindowedDocument once = Open(folder, body, "direction-once.docx");
                once.ApplyParagraphEdit(0, new DocxParagraphReplaceText(at, 0, text.Substring(0, i + 1)));
                string byKey = document.BlockXmlForTest(0), whole = once.BlockXmlForTest(0);
                if (byKey != whole) TestReport.Check(false, $"\"{text.Substring(0, i + 1)}\" key by key: {Runs(byKey)}, at once {Runs(whole)}");
            }
            for (int i = text.Length; --i >= 0;)
            {
                document.Undo();
                if (document.BlockXmlForTest(0) != stood[i]) TestReport.Check(false, $"undone to \"{text.Substring(0, i)}\": {Runs(document.BlockXmlForTest(0))}, was {Runs(stood[i])}");
            }
            TestReport.Check(true, $"\"{text}\" in \"{runs}\": after each key as typed at once, and undone key by key");
        }
        using (DocxWindowedDocument document = Open(folder, P(true, "R:של לכל")))
        {
            Keys(document, 3, "word x");
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(8, 1, ""));
            Is(document, "R:של |L:word|R: לכל", "a letter taken back with Backspace: the space before it goes over again");
        }
        using (DocxWindowedDocument document = Open(folder, P(true, "R:של ", "L:abc", "R: ועוד")))
        {
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(3, 3, ","));
            Keys(document, 4, "5");
            Is(document, "R:של ,5 ועוד", "a stop typed over a selection goes with the paragraph, a digit typed on with it (EDIT-FIDELITY.md)");
        }
        using (DocxWindowedDocument document = Open(folder, P(true, "R:של ועוד@לכל").Replace("@", "</w:t><w:br/><w:t>")))
        {
            Keys(document, 7, " word ");
            Is(document, "R:של ועוד |L:word |R:לכל", "at the end of a line in a paragraph it waits, as at the paragraph's");
        }
        using (DocxWindowedDocument document = Open(folder, $"<w:tbl><w:tr><w:tc>{P(true, "R:של לכל")}</w:tc></w:tr></w:tbl><w:p/>"))
        {
            Keys(document, 3, "word ");
            Is(document, "R:של |L:word|R: לכל", "a space after Latin before Hebrew, in a cell");
        }
        using (DocxWindowedDocument document = Open(folder, P(true, "R:של (", "L:abc")))
        {
            Keys(document, 7, ") ");
            Is(document, "R:של (|L:abc|R:) ", "a bracket that closes one of the file goes to that one's run");
        }
        using (DocxWindowedDocument document = Open(folder, P(true, "R:של ", "L:abc (def")))
        {
            Keys(document, 11, ") ועוד");
            Is(document, "R:של |L:abc (def)|R: ועוד", "the same after a Latin one");
        }
        using (DocxWindowedDocument document = Open(folder, P(true, "R:של (א) [", "L:abc (d) e")))
        {
            Keys(document, 17, "]) ו");
            Is(document, "R:של (א) [|L:abc (d) e|R:]) ו", "past pairs that are closed; one that closes nothing is a stop");
        }
        // the notebook saves by itself while its user types, and goes on in the copy opened on the saved file: its body in memory, and too big for that
        foreach (bool isBig in new[] { false, true })
            foreach ((string first, string then, string expected) in new[] { ("abc. ", "ועוד", "R:של |L:abc|R:. ועוד"), ("abc (def", ") ועוד", "R:של |L:abc (def)|R: ועוד") })
            {
                var policy = new WordIndexPolicy { ForcedMode = isBig ? WordIndexMode.Sidecar : WordIndexMode.InMemory };
                string file = Path.Combine(folder, "direction.docx"), held = Path.Combine(folder, "direction-saved");
                if (Directory.Exists(held)) Directory.Delete(held, recursive: true);
                using (Open(folder, source)) { }
                DocxEditHistory? history;
                using (DocxWindowedDocument document = DocxWindowedDocument.Open(file, policy))
                {
                    document.ScanAhead(int.MaxValue);
                    document.AttachJournal(held);
                    Keys(document, 3, first);
                    document.SaveEdits();
                    history = document.TakeEditHistory();
                }
                using DocxWindowedDocument saved = DocxWindowedDocument.Open(file, policy);
                saved.AdoptEditHistory(history!);
                saved.ScanAhead(int.MaxValue);
                saved.AttachJournal(held);
                Keys(saved, 3 + first.Length, then);
                Is(saved, expected, $"typed on across a save ({(isBig ? "a big document" : "a small one")})");
        }
        using (DocxWindowedDocument document = Open(folder, P(true, "R:של ", "L:abc. ")))
        {
            Keys(document, 8, "ו");
            Is(document, "R:של |L:abc. |R:ו", "what the file has stays");
        }
        using (DocxWindowedDocument document = Open(folder, P(false, "L:one ")))
        {
            Keys(document, 4, "של. two");
            Is(document, "L:one |R:של|L:. two", "a stop before Latin in a left-to-right paragraph goes with the paragraph");
        }
        string cell = $"<w:tbl><w:tr><w:tc>{source}</w:tc><w:tc>{P(true, "R:ב")}</w:tc></w:tr></w:tbl><w:p/>";
        using (DocxWindowedDocument document = Open(folder, cell))
        {
            Keys(document, 3, "(abc) ועוד");
            Is(document, "R:של (|L:abc|R:) ועודב", "typed in a cell");
        }
        // the journal's replay turns the same, as the count is in the record
        string path = Path.Combine(folder, "direction.docx"), journals = Path.Combine(folder, "direction-journal");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        string made;
        using (Open(folder, source)) { }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            Keys(document, 3, "(abc) ועוד abc, ");
            document.Undo();
            Keys(document, 18, " ועוד");
            made = document.BlockXmlForTest(0);
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(document.BlockXmlForTest(0) == made && Directions(made).StartsWith("R:של (|L:abc|R:) ועוד |L:abc", StringComparison.Ordinal), $"the journal's replay: {Directions(document.BlockXmlForTest(0))}, was {Directions(made)}");
        }
    }

    /// <summary>
    /// A space that waits at the paragraph's end is decided by whatever comes to stand behind it, not by a typed letter alone: a paste, a note's mark, the next paragraph joined, a line's end deleted, in the
    /// body and in a cell; one undo takes it back, and the journal's replay does the same.
    /// </summary>
    private static void Behind(string folder)
    {
        const int At = 7;      // של abc|
        string line = P(true, "R:של ", "L:@").Replace("<w:r>" + Latin + "<w:t xml:space=\"preserve\">@</w:t></w:r>", ""), picture = "<w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"/></w:drawing></w:r>";
        string Cell(string paragraphs) => $"<w:tbl><w:tr><w:tc>{paragraphs}</w:tc></w:tr></w:tbl><w:p/>";
        var pasted = new DocxPastedParagraph([new DocxPastedRun("ועוד", new DocxRunFormat { Bold = true })]);
        const string Decided = "R:של |L:abc|R: ", Waits = "R:של |L:abc ";
        foreach ((string what, string body, DocxParagraphEdit edit, string expected) in new (string, string, DocxParagraphEdit, string)[]
        {
            ("a line pasted", line, new DocxParagraphReplaceRange(At, 0, At, ["ועוד"]), Decided + "ועוד"),
            ("a Latin one", line, new DocxParagraphReplaceRange(At, 0, At, ["def"]), Waits + "def"),
            ("two lines", line, new DocxParagraphReplaceRange(At, 0, At, ["ועוד", "abc"]), Decided + "ועוד"),
            ("a paste with its look", line, new DocxParagraphReplaceRangeFormatted(At, 0, At, [pasted]), Decided + "ועוד"),
            ("an Enter: nothing behind it", line, new DocxParagraphReplaceRange(At, 0, At, ["", ""]), Waits),
            ("a note's mark", line, new DocxParagraphInsertNote(At), Decided),
            ("the next paragraph joined", line + P(true, "R:ועוד"), new DocxParagraphJoinNext(), Decided + "ועוד"),
            ("the same as a range", line + P(true, "R:ועוד"), new DocxParagraphReplaceRange(At, 1, 0, [""]), Decided + "ועוד"),
            ("an empty one joined", line + "<w:p/>", new DocxParagraphJoinNext(), Waits),
            ("a line's end deleted", P(true, "R:של @ועוד").Replace("@", "</w:t><w:br/><w:t>"), new DocxParagraphReplaceText(At, 1, ""), Decided + "ועוד"),
            ("a line pasted in a cell", Cell(line), new DocxParagraphReplaceRange(At, 0, At, ["ועוד"]), Decided + "ועוד"),
            ("a paragraph joined in a cell", Cell(line + P(true, "R:ועוד")), new DocxParagraphReplaceRange(At, 0, At + 1, [""]), Decided + "ועוד"),
            ("bold there", line, new DocxParagraphFormatRange(At, 0, At, new DocxRunFormat { Bold = true }), Waits),
            ("a picture that stands there, a key", line.Replace("</w:p>", picture + "</w:p>"), new DocxParagraphReplaceText(At, 0, "") , Decided),
        })
        {
            string path = Path.Combine(folder, "direction.docx"), journals = Path.Combine(folder, "direction-behind"), made;
            if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
            using (Open(folder, body)) { }
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
            {
                document.ScanAhead(int.MaxValue);
                document.AttachJournal(journals);
                for (int i = 0; i < 4; i++) document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(3 + i, 0, "abc ".Substring(i, 1)) { PlacesBefore = what.StartsWith("a picture") ? 0 : null });
                string before = document.BlockXmlForTest(0);
                bool changed = document.ApplyParagraphEdit(0, edit).Changed;
                made = document.BlockXmlForTest(0);
                string first = Regex.Match(made, "<w:p>.*?</w:p>").Value;
                Is(Directions(first), expected, "a space typed after Latin, then " + what);
                if (changed && made != before)
                {
                    document.Undo();
                    TestReport.Check(document.BlockXmlForTest(0) == before, what + ": one undo");
                    document.Redo();
                }
            }
            using DocxWindowedDocument replayed = DocxWindowedDocument.Open(path, InMemory);
            replayed.ScanAhead(int.MaxValue);
            replayed.AttachJournal(journals);
            TestReport.Check(replayed.BlockXmlForTest(0) == made, what + ": the journal's replay");
        }
    }

    /// <summary>However text comes there, in a cell and with the direction of the paragraph's style; what stood there stays.</summary>
    private static void Placed(string folder)
    {
        void After(string what, string body, string expected, DocxParagraphEdit edit)
        {
            using DocxWindowedDocument document = Open(folder, body);
            document.ApplyParagraphEdit(0, edit);
            string made = string.Join("/", Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest).Where(xml => xml.Contains("<w:p>")).Select(Directions));
            Is(made, expected, what);
        }
        After("lines pasted", P(true, "R:שלום ", "R:לכל"), "R:שלום |L:one two|R:. /L:three four/R:חמש, |L:six|R:!/L:end|R: לכל", new DocxParagraphReplaceRange(5, 0, 5, ["one two. ", "three four", "חמש, six!", "end "]));
        // (Word: scripts/word-format-marks-probe.ps1)
        After("a space at the end, a Hebrew line joined, left to right", P(false, "L:abc ") + P(false, "R:ועוד"), "L:abc |R:ועוד", new DocxParagraphJoinNext());
        After("a space at the end, a Hebrew line joined, right to left", P(true, "L:abc", "R: ") + P(true, "R:ועוד"), "L:abc|R: ועוד", new DocxParagraphJoinNext());
        After("lines pasted in a Latin run of a right-to-left paragraph", P(true, "L:abc"), "L:abcx/L:one|R:. /L:ab/R:של, /L:y", new DocxParagraphReplaceRange(3, 0, 3, ["x", "one. ", "ab", "של, ", "y"]));
        After("lines pasted before a number, the last ending in one", P(true, "R:12"), "R:ש|/L:pq 5|R:12".Replace("|/", "/"), new DocxParagraphReplaceRange(0, 0, 0, ["ש", "pq 5"]));
        After("lines pasted in a run of the paragraph's direction", P(true, "R:של"), "R:שלא/R:ב. /L:one|R: /R:ג, /R:ד", new DocxParagraphReplaceRange(2, 0, 2, ["א", "ב. ", "one ", "ג, ", "ד"]));
        string cell = P(true, "R:של 12 ועוד"), table = $"<w:tbl><w:tr><w:tc>{cell}</w:tc><w:tc>{P(true, "L:x", "R: ב ", "L:y")}</w:tc></w:tr></w:tbl><w:p/>";
        After("in a number in a cell", table, "R:של 192 ועוד|L:x|R: ב |L:y", new DocxParagraphReplaceText(4, 0, "9"));
        After("Latin in a cell", table, "R:של 12|L:D|R: ועוד|L:x|R: ב |L:y", new DocxParagraphReplaceText(5, 0, "D"));
        After("over two cells", table, "R:ש|L:z|R: |L:y", new DocxParagraphReplaceText(1, 13, "z"));
        After("lines pasted in a cell", table, "R:של 12|L:one|R:. |L:two|R: ועוד|L:x|R: ב |L:y", new DocxParagraphReplaceRange(5, 0, 5, ["one. ", "two"]));
        After("replaced in a cell", table, "R:של 19 ועוד|L:x|R: ב |L:y", new DocxParagraphReplacePlain(0, 1, int.MaxValue, new DocxPlainFind("2", false, false), new DocxReplaceText("9", false, false)));
        After("replaced by Latin in a cell", table, "R:של |L:abc|R: ועוד|L:x|R: ב |L:y", new DocxParagraphReplacePlain(0, 1, int.MaxValue, new DocxPlainFind("12", false, false), new DocxReplaceText("abc", false, false)));
        After("a formatted paste whose style turns the paragraph", P(false, "L:x"), "L:xabc|R:./L:y",
            new DocxParagraphReplaceRangeFormatted(1, 0, 1, [new DocxPastedParagraph([new DocxPastedRun("abc.", null)], "Rtl"), new DocxPastedParagraph([new DocxPastedRun("y", null)], null)]));
        string many = string.Concat(Enumerable.Repeat(P(true, "R:של ", "L:abc", "R: של"), 3));
        After("Replace All, Latin to Hebrew", many, "R:של ועוד של/R:של ועוד של/R:של ועוד של", new DocxParagraphReplacePlain(0, 2, int.MaxValue, new DocxPlainFind("abc", false, false), new DocxReplaceText("ועוד", false, false)));
        After("Replace All, Hebrew to Latin", many, "L:xy|R: |L:abc|R: |L:xy/L:xy|R: |L:abc|R: |L:xy/L:xy|R: |L:abc|R: |L:xy", new DocxParagraphReplacePlain(0, 2, int.MaxValue, new DocxPlainFind("של", false, false), new DocxReplaceText("xy", false, false)));
        // an expression's new text is another at each match, and so are its runs
        DocxParagraphEdit Expression(string find, string with, bool preservesCase = false, int last = 2) =>
            new DocxParagraphReplacePlain(0, last, int.MaxValue, new DocxExpressionFind(find, !preservesCase, false), new DocxReplaceText(with, true, preservesCase));
        After("an expression's group beside Hebrew", many, "R:של |L:c|R: של/R:של |L:c|R: של/R:של |L:c|R: של", Expression("ab(c)", "$1"));
        After("Latin and Hebrew groups changed over", P(true, "R:של ", "L:abc", "R: של") + P(true, "R:לכל ", "L:de", "R: עוד"), "L:abc|R: של של/L:de|R: לכל עוד", Expression("([א-ת]+) ([a-z]+)", "$2 $1", last: 1));
        After("an expression, Hebrew to Latin with the match in it", many, "L:x|R:של |L:abc|R: |L:x|R:של/L:x|R:של |L:abc|R: |L:x|R:של/L:x|R:של |L:abc|R: |L:x|R:של", Expression("של", "x$&"));
        After("the case kept, Latin", P(true, "R:של ", "L:Abc", "R: ועוד ", "L:ABC"), "R:של |L:Xy|R: ועוד |L:XY", Expression("abc", "xy", preservesCase: true, last: 0));
        After("the case kept, to Hebrew", P(true, "R:של ", "L:Abc", "R: ועוד"), "R:של לכל ועוד", Expression("abc", "לכל", preservesCase: true, last: 0));
        After("an expression in a cell", table, "R:של |L:n12|R: ועוד|L:x|R: ב |L:y", Expression("(\\d+)", "n$1", last: 1));
        After("matches of nothing", P(true, "R:אב"), "L:x|R:א|L:x|R:ב|L:x", Expression("(?=[א-ת]|$)", "x", last: 0));
        After("a replace with a line end", P(true, "L:abc", "R: של ", "L:def"), "L:abc. x/L:y|R: |L:def", new DocxParagraphReplaceEach(0, [new(0, 3, 0, 6, ". x\ny")]));
        string styled = $"<w:p><w:pPr><w:pStyle w:val=\"Rtl\"/></w:pPr></w:p>";
        After("right to left by its style", styled, "R:12", new DocxParagraphReplaceText(0, 0, "12"));
        After("its own direction over its style's", styled.Replace("</w:pPr>", "<w:bidi w:val=\"0\"/></w:pPr>"), "L:12", new DocxParagraphReplaceText(0, 0, "12"));
        // files saved with their words cut: nothing of them is touched
        string cut = P(true, "R:גופן ", "L:abc", "R: ", "L:def");
        After("typed at the end of cut words", cut, "R:גופן |L:abc|R: |L:def jkl", new DocxParagraphReplaceText(12, 0, " jkl"));
        After("a Latin letter typed at a cut space", cut, "R:גופן |L:abc|R: |L:xdef", new DocxParagraphReplaceText(9, 0, "x"));
        After("a word deleted", cut, "R:גופן  |L:def", new DocxParagraphReplaceText(5, 3, ""));
    }

    /// <summary>In a note: the same, by its own edits.</summary>
    private static void InNote(string folder)
    {
        using DocxWindowedDocument document = Open(folder, P(true, "R:שלום"));
        document.ApplyParagraphEdit(0, new DocxParagraphInsertNote(4));
        void Type(int at, int end, string text) => document.ApplyParagraphEdit(0, new DocxParagraphEditNote(0, [new DocxNoteStep(0, new DocxParagraphReplaceRange(at, 0, end, [text]))]));
        string typed = "";
        foreach (string word in new[] { "שלום ", "לכל ", "abc" }) { Type(1 + typed.Length, 1 + typed.Length, word); typed += word; }
        void Step(int paragraph, DocxParagraphEdit edit) => document.ApplyParagraphEdit(0, new DocxParagraphEditNote(0, [new DocxNoteStep(paragraph, edit)]));
        int length = 1 + typed.Length;
        foreach (string word in new[] { " ", "של", " " }) { Type(length, length, word); length += word.Length; }
        Step(0, new DocxParagraphReplaceRange(length, 0, length, ["def", "של "]));
        Step(1, new DocxInsertField(3, "PAGE", "1"));
        string path = Path.Combine(folder, "direction-note.docx");
        File.Delete(path);
        document.SaveEditsAsCopy(path);
        using ZipArchive saved = ZipFile.OpenRead(path);
        using var reader = new StreamReader(saved.GetEntry("word/footnotes.xml")!.Open());
        string note = reader.ReadToEnd();
        TestReport.Check(Directions(note).Contains("L: |R:שלום לכל|L: abc |R:של|L: def", StringComparison.Ordinal), "typed in a note (left to right), a word at a time, then two lines pasted: " + Directions(note));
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
        // a picture, a note's mark, a symbol, another look, a tracked change or a link before a space: Latin typed after the space is a run behind it, and nothing else in the paragraph changes
        const string Symbol = "<w:sym w:font=\"Symbol\" w:char=\"F0A7\"/>";
        foreach (string held in new[] { $"<w:r>{Latin}<w:t>abc</w:t><w:drawing/></w:r>", $"<w:r>{Latin}<w:t>abc</w:t><w:footnoteReference w:id=\"2\"/></w:r>", $"<w:r>{Latin}<w:t>abc</w:t>{Symbol}</w:r>",
                "<w:r><w:rPr><w:i/></w:rPr><w:t>abc</w:t></w:r>", $"{Run("L:abc")}<w:del w:id=\"1\"><w:r>{Hebrew}<w:delText>שלום</w:delText></w:r></w:del>", $"<w:hyperlink w:anchor=\"a\">{Run("L:abc")}</w:hyperlink>",
                $"{Run("L:abc")}<w:ins w:id=\"1\">{Run("R:שלום")}</w:ins>", $"{Run("R:של")}<w:ins w:id=\"1\">{Run("L:xy")}</w:ins>" })
        {
            string source = $"<w:p><w:pPr><w:bidi/></w:pPr>{held}{Run("R: ")}</w:p>";
            Is(Regex.Replace(Typed(source, "def"), " xml:space=\"preserve\"", ""), Regex.Replace(source.Replace("</w:p>", Run("L:def") + "</w:p>"), " xml:space=\"preserve\"", ""), "Latin typed after " + held);
        }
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
        // LibreOffice's own file: digits after Hebrew in a left-to-right run stay in it, and so does what is put into the number
        foreach ((int at, int count, string text, string expected) in new[]
            { (4, 0, "5", "R:של |L:152|R: ועוד"), (3, 0, "5", "R:של 5|L:12|R: ועוד"), (5, 0, "5", "R:של |L:125|R: ועוד"), (5, 0, ",5", "R:של |L:12,5|R: ועוד"), (3, 1, "", "R:של |L:2|R: ועוד"),
              (1, 0, "ב", "R:שבל |L:12|R: ועוד"), (6, 0, "ב", "R:של |L:12|R: בועוד"), (3, 2, "7", "R:של |L:7|R: ועוד") })
        {
            using DocxWindowedDocument document = Open(folder, P(true, "R:של ", "L:12", "R: ועוד"));
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(at, count, text));
            Is(Directions(document.BlockXmlForTest(0)), expected, $"\"{text}\" in place of {count} at {at} beside a number LibreOffice wrote");
        }
        string unflagged = $"<w:p><w:r>{Plain}שלום, לכל </w:t></w:r></w:p>";
        Is(Runs(Typed(unflagged, " ")), "L:שלום, לכל  ", "a space typed in a Hebrew run without w:rtl");
        Is(Runs(Typed(unflagged, "ב")), "L:שלום, לכל |R:ב", "a letter typed there has its own; what Word wrote stays");
        string look = Typed(P(true, "R:שלום"), "x");
        TestReport.Check(Regex.IsMatch(look, $"<w:r>{Regex.Escape(Latin)}<w:t[^>]*>x</w:t></w:r>") && look.Contains(Hebrew), "the rest of the look stays, in its order: " + look);
        Is(Runs(Typed(P(true, "L:abc") .Replace("</w:p>", "<w:r><w:tab/></w:r></w:p>"), "ש")), "L:abc|L:\t|R:ש", "a tab stays in its run");
    }

    /// <summary>A pasted line cut by its paragraph's shape is what the paragraph read into its runs gives.</summary>
    /// <summary>Runs right-to-left by a style alone, as Word 16 writes them (ask-paragraph-style-*, ask-style-*): the paragraph's style counts, Latin gets w:rtl w:val="0" there; a character style's does not.</summary>
    private static void ByStyle(string folder)
    {
        const string Rtl = "<w:rPr><w:rtl/></w:rPr>", Off = "<w:rPr><w:rtl w:val=\"0\"/></w:rPr>";
        string styles = $"<w:style w:type=\"paragraph\" w:styleId=\"P\"><w:name w:val=\"P\"/>{Rtl}</w:style><w:style w:type=\"character\" w:styleId=\"S\"><w:name w:val=\"S\"/>{Rtl}</w:style>"
            + $"<w:style w:type=\"character\" w:styleId=\"O\"><w:name w:val=\"O\"/>{Off}</w:style><w:style w:type=\"table\" w:styleId=\"T\"><w:name w:val=\"T\"/>{Rtl}</w:style>"
            + $"<w:style w:type=\"table\" w:styleId=\"F\"><w:name w:val=\"F\"/><w:tblStylePr w:type=\"firstRow\">{Rtl}</w:tblStylePr></w:style>";
        static string Line(string style, string look) => $"<w:p><w:pPr>{style}<w:bidi/></w:pPr><w:r>{look}<w:t>שלום ועוד</w:t></w:r></w:p>";
        static string Saved(string xml) => string.Join("|", Regex.Matches(xml, "<w:r>(.*?)</w:r>").Cast<Match>().Select(run => (run.Value.Contains("w:val=\"0\"") ? "0:" : run.Value.Contains("<w:rtl/>") ? "R:" : "-:") + Regex.Replace(run.Value, "<[^>]*>", "")));
        foreach ((string style, string look, string text, string expected) in new[]
        {
            ("<w:pStyle w:val=\"P\"/>", "", "abc ", "-:שלום |0:abc|-: ועוד"),
            ("<w:pStyle w:val=\"P\"/>", "", "של ", "-:שלום של ועוד"),
            ("<w:pStyle w:val=\"P\"/>", Off, "של ", "0:שלום |-:של |0:ועוד"),
            ("<w:pStyle w:val=\"P\"/>", "<w:rPr><w:rStyle w:val=\"O\"/></w:rPr>", "abc ", "-:שלום |0:abc|-: ועוד"),
            ("<w:pStyle w:val=\"P\"/>", "<w:rPr><w:rStyle w:val=\"O\"/></w:rPr>", "של ", "-:שלום של ועוד"),
            ("", "<w:rPr><w:rStyle w:val=\"S\"/></w:rPr>", "abc ", "-:שלום abc ועוד"),
            ("", "<w:rPr><w:rStyle w:val=\"S\"/></w:rPr>", "של ", "-:שלום |R:של |-:ועוד"),
        })
            foreach (bool isReplaced in new[] { false, true })
            {
                using DocxWindowedDocument document = Open(folder, Line(style, look), ofStyles: styles);
                document.ApplyParagraphEdit(0, isReplaced ? new DocxParagraphReplaceEach(0, [new(0, 5, 0, 5, text)]) : new DocxParagraphReplaceText(5, 0, text));
                // (the space after Latin waits there while it is typed)
                Is(Saved(document.BlockXmlForTest(0)), expected, $"\"{text}\" {(isReplaced ? "put in whole" : "typed")} into {(look.Length == 0 ? "a run of a right-to-left paragraph style" : look)}");
            }
        // in a cell the table's style counts, for the cells its part is for; Word: ask-table-style-*, ask-first-row-style-*
        static string Row(params string[] runs) => $"<w:tr><w:tc><w:p><w:pPr><w:bidi/></w:pPr>{string.Concat(runs)}</w:p></w:tc></w:tr>";
        foreach ((string style, int row, string text, string expected) in new[]
        {
            ("T", 0, "abc ", "-:שלום |0:abc|-: ועוד"), ("T", 1, "abc ", "-:שלום |0:abc|-: ועוד"), ("T", 1, "של ", "-:שלום של ועוד"), ("T", 1, "של abc\nxy ", "-:שלום של |0:abc|0:xy|-: ועוד"),
            ("F", 0, "abc ", "-:שלום |0:abc|-: ועוד"), ("F", 1, "abc ", "-:שלום abc ועוד"), ("F", 1, "של ", "-:שלום |R:של |-:ועוד"),
        })
            foreach (bool isReplaced in new[] { false, true })
            {
                string filled = Row("<w:r><w:t>שלום ועוד</w:t></w:r>"), empty = Row();
                using DocxWindowedDocument document = Open(folder, $"<w:tbl><w:tblPr><w:tblStyle w:val=\"{style}\"/><w:tblLook w:firstRow=\"1\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid>{(row == 0 ? filled + empty : empty + filled)}</w:tbl><w:p/>", ofStyles: styles);
                int at = row + 5;
                string[] lines = text.Split('\n');
                document.ApplyParagraphEdit(0, isReplaced ? new DocxParagraphReplaceEach(0, [new(0, at, 0, at, text)]) : lines.Length > 1 ? new DocxParagraphReplaceRange(at, 0, at, lines) : new DocxParagraphReplaceText(at, 0, text));
                Is(Saved(document.BlockXmlForTest(0)), expected, $"\"{text.Replace("\n", "¶")}\" {(isReplaced ? "put in whole" : "typed")} in row {row} of a table of style {style}");
            }
    }

    private static void Lines()
    {
        const string Letters = "abcאבג   .,12%()[]-&<\t";
        var random = new Random(52002323);
        int cut = 0, left = 0;
        string? wrong = null;
        foreach (var direction in new DocxParagraphDirection[] { new(true, false), new(false, false), new(true, true), new(false, true) })
        {
            bool isRightToLeft = direction.IsRightToLeft;
            var cutter = new DocxDirectionCutter(_ => direction);
            for (int i = 0; i < 2000 && wrong is null; i++)
            {
                string line = string.Concat(Enumerable.Range(0, random.Next(1, 14)).Select(_ => Letters[random.Next(Letters.Length)]));
                string paragraph = DocxParagraphEditor.ReplaceEach(P(isRightToLeft, [random.Next(2) == 0 ? "L:q" : "R:ש", .. random.Next(9) == 0 ? new[] { "R:" } : []]), [(0, 1, line)]);
                string whole = DocxTextDirection.Directed(paragraph, [(0, line.Length)], direction, isWhole: true);
                if (cutter.CutLine(paragraph, line) is not { } made) { left++; continue; }
                if (made != paragraph) cut++;
                if (made != whole) wrong = $"\"{line}\": {made}, not {whole}";
            }
        }
        const string Box = "<w:p><w:r><w:pict><v:textbox><w:txbxContent><w:p><w:r><w:t>q</w:t></w:r></w:p></w:txbxContent></v:textbox></w:pict><w:t>one של</w:t></w:r></w:p>";
        TestReport.Check(new DocxDirectionCutter(_ => default).CutLine(Box, "one של") is null, "a line in a run that holds a text box is left to the full editor");
        TestReport.Check(wrong is null && cut > 1000 && left < 4000, $"pasted lines cut by their shape: {cut} cut, {left} left (a tab) {wrong}");
    }

    /// <summary>Random typing, deletes and pastes: each letter that stood there keeps its direction, and each new one stands in a run of its own.</summary>
    private static void Random(string folder)
    {
        const string Letters = "abcאבג   .,12%()[]-";
        var random = new Random(51984210);
        string? wrong = null;
        static string Sides(string xml) => string.Concat(Regex.Matches(xml, "<w:r>.*?</w:r>").Cast<Match>().Select(run => new string(run.Value.Contains("<w:rtl/>") ? 'R' : 'L', TextOf($"<w:p>{run.Value}</w:p>").Length)));
        for (int round = 0; round < 60 && wrong is null; round++)
        {
            bool isRightToLeft = round % 2 == 0;
            using DocxWindowedDocument document = Open(folder, P(isRightToLeft, isRightToLeft ? "R:אב" : "L:ab"));
            (int From, int To) on = (-1, -1);      // typed on: what is no letter there may turn
            for (int edit = 0; edit < 40 && wrong is null; edit++)
            {
                string before = document.BlockXmlForTest(0), was = Sides(before), old = TextOf(before);
                int from = random.Next(old.Length + 1), count = random.Next(3) == 0 ? random.Next(Math.Min(4, old.Length - from + 1)) : 0;
                string text = string.Concat(Enumerable.Range(0, random.Next(6)).Select(_ => Letters[random.Next(Letters.Length)]));
                bool isReplaced = random.Next(3) == 0 && count > 0, goesOn = !isReplaced && from + count == on.To && from >= on.From && (count == 0 || text.Length == 0);
                document.ApplyParagraphEdit(0, isReplaced ? new DocxParagraphReplaceEach(0, [new(0, from, 0, from + count, text)]) : new DocxParagraphReplaceText(from, count, text));
                int typedFrom = goesOn ? on.From : from;
                on = isReplaced ? (-1, -1) : (typedFrom, from + text.Length);
                string made = document.BlockXmlForTest(0), now = Sides(made), whole = TextOf(made);
                string kept = now.Remove(from, text.Length);
                kept = string.Concat(kept.Select((side, i) => i >= typedFrom && i < from && !char.IsLetterOrDigit(old[i]) ? was[i] : side));
                bool areOwn = Enumerable.Range(from, text.Length).All(at => whole[at] is < 'א' or > 'ת' ? !char.IsLetter(whole[at]) || now[at] == 'L' : now[at] == 'R');
                if (whole != old.Remove(from, count).Insert(from, text) || kept != was.Remove(from, count) || !areOwn) wrong = $"round {round}, \"{text}\" at {from} of {Runs(before)}, {count}: {Runs(made)}";
            }
        }
        TestReport.Check(wrong is null, "random edits: what stood there before the caret was placed stays, new letters are in runs of their own direction " + wrong);
    }

    /// <summary>Replace All over 50,000 paragraphs of Hebrew with a Latin word in each, timed: plain text and expressions, the replaced text of either direction (--replace-direction-time).</summary>
    public static void RunReplaceTimes()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "text-direction");
        Directory.CreateDirectory(folder);
        DocxWindowedDocument.VerifiesTreeBoundsForTest = false;      // as in the app
        using DocxWindowedDocument document = Open(folder, string.Concat(Enumerable.Repeat(P(true, "R:של אמר לכל ועוד של הדף הזה ", "L:abc", "R: ועוד לכל מה שיש כאן בשורה הזאת, של אחד"), 50000)), "replace-times.docx");
        DocxTextFind Plain(string text) => new DocxPlainFind(text, true, false);
        DocxTextFind Expression(string text) => new DocxExpressionFind(text, true, false);
        static DocxReplaceText To(string text, bool isExpression = false, bool preservesCase = false) => new(text, isExpression, preservesCase);
        (string Name, DocxTextFind Find, DocxReplaceText With, List<double> Times)[] ways =
        [
            ("plain, Hebrew to Hebrew", Plain("אמר"), To("כתב"), []), ("plain, Hebrew to Latin", Plain("אמר"), To("xyz"), []), ("plain, Latin to Hebrew", Plain("abc"), To("כתב"), []),
            ("expression, Hebrew to Hebrew", Expression("אמ(ר)"), To("כת$1", true), []), ("expression, Hebrew to Latin", Expression("א[מנ]ר"), To("xyz", true), []),
            ("expression, Latin and the match", Expression("א[מנ]ר"), To("x$&", true), []), ("plain, Latin to Hebrew, the case kept", Plain("abc"), To("כתב", false, true), []),
        ];
        for (int round = 0; round < 11; round++)
            foreach (var way in ways)
            {
                var watch = System.Diagnostics.Stopwatch.StartNew();
                document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, way.Find, way.With));
                way.Times.Add(watch.Elapsed.TotalMilliseconds);
                if (round == 10 && Environment.GetEnvironmentVariable("KH_EDIT_TIMINGS") == "1") Console.WriteLine($"      {way.Name}: {document.LastEditStages}");
                document.Undo();
            }
        foreach (var way in ways) Console.WriteLine($"   {way.Name}: {way.Times.Skip(2).OrderBy(ms => ms).ElementAt(4):0} ms");
    }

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
                document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 0, int.MaxValue, new DocxPlainFind("של", false, false), new DocxReplaceText("abc", false, false)));
                best = Math.Min(best, watch.Elapsed.TotalMilliseconds);
            }
            return best;
        }
        // the paragraph's bytes: many runs, and many signs with no letter near them, are one pass each
        static double Bytes(string runs, string find, string with)
        {
            byte[] xml = System.Text.Encoding.UTF8.GetBytes($"<w:p>{runs}</w:p>");
            string text = TextOf($"<w:p>{runs}</w:p>");
            var changes = new List<DocxTextChange>();
            for (int at = -1; (at = text.IndexOf(find, at + 1, StringComparison.Ordinal)) >= 0;) changes.Add(new(0, at, 0, at + find.Length, with));
            double best = double.MaxValue;
            for (int i = 0; i < 3; i++)
            {
                var made = new DocxByteWriter();
                var watch = System.Diagnostics.Stopwatch.StartNew();
                if (!DocxParagraphText.TryReplaceEach(xml, changes.ToArray(), new DocxDirectionCutter(_ => default), made, out _)) return double.NaN;
                best = Math.Min(best, watch.Elapsed.TotalMilliseconds);
            }
            return best;
        }
        static void Grows(string what, int[] sizes, Func<int, double> time)
        {
            double[] times = [.. sizes.Select(time)];
            TestReport.Check(times[^1] < Math.Max(40, times[^2] * 9), $"{what}: {string.Join(", ", sizes.Select((size, i) => $"{size} {times[i]:F1} ms"))}");
        }
        foreach (string tag in new[] { "<w:r>", "<w:r w:rsidR=\"00A10B2C\">" })
            Grows($"a word in each run {tag} to Hebrew", [2000, 8000, 32000], count => Bytes(string.Concat(Enumerable.Repeat($"{tag}<w:t>one two</w:t></w:r>", count)), "two", "אב"));
        foreach ((string find, string with) in new[] { (" ", "."), (".", " "), (" ", "א") })
            Grows($"\"{find}\" to \"{with}\" in a row of them", [1000, 5000, 20000, 80000], count => Bytes($"<w:r><w:t xml:space=\"preserve\">{new string(find[0], count)}</w:t></w:r>", find, with));
        Grows("a letter in brackets that stand in each other", [5000, 20000, 80000], count =>
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            string text = new string('(', count / 2) + "a" + new string(')', count / 2);
            bool[]? sides = DocxTextDirection.SidesOfLine(text, true, true);
            return sides is null || sides[count / 2] || !sides[0] ? double.NaN : watch.Elapsed.TotalMilliseconds;
        });
        double few = Time(1000), many = Time(4000);
        TestReport.Check(many < Math.Max(40, few * 9), $"Hebrew to Latin in one paragraph: 1000 places {few:F0} ms, 4000 {many:F0} ms");
    }
}
