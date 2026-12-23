using System.IO.Compression;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// What the edits of the body do to Word's comments (w:commentRangeStart / End, the w:commentReference run) and what a save leaves in
/// comments.xml. The same document and the same edits as scripts/word-comments-probe.ps1 makes in real Word, printed in the same short
/// form, so the two lists are read side by side.
/// </summary>
public static class DocxCommentMarksTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    private static string Run(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
    private static string Start(int id) => $"<w:commentRangeStart w:id=\"{id}\"/>";
    private static string End(int id) => $"<w:commentRangeEnd w:id=\"{id}\"/><w:r><w:rPr><w:rStyle w:val=\"CommentReference\"/></w:rPr><w:commentReference w:id=\"{id}\"/></w:r>";
    private static string Line(string content) => $"<w:p>{content}</w:p>";

    private static readonly string Body =
        Line(Run("alpha ") + Start(0) + Start(1) + Start(2) + Run("bravo") + End(0) + End(1) + End(2) + Run(" charlie delta"))
        + Line(Start(3) + Run("echo") + End(3) + Run(" foxtrot golf"))
        + Line(Run("hotel india ") + Start(4) + Run("juliet") + End(4))
        + Line(Run("kilo ") + Start(5) + Run("lima"))
        + Line(Run("mike") + End(5) + Run(" november"))
        + Line(Start(6) + Run("oscar") + End(6))
        + Line(Run("papa ") + Start(7) + Start(8) + Run("quebec") + End(7) + End(8))
        + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid>"
        + $"<w:tr><w:tc><w:tcPr/>{Line(Start(9) + Run("sierra") + End(9))}</w:tc><w:tc><w:tcPr/>{Line(Run("tango"))}</w:tc></w:tr>"
        + $"<w:tr><w:tc><w:tcPr/>{Line(Run("uniform"))}</w:tc><w:tc><w:tcPr/>{Line(Run("victor"))}</w:tc></w:tr></w:tbl>"
        + Line(Run("romeo"));

    private static DocxParagraphReplaceRange Replace(int offset, int endBlock, int endOffset, params string[] lines) => new(offset, endBlock, endOffset, lines);

    /// <summary>Each edit: its name in the Word probe, the block it is made on and the edits in turn.</summary>
    private static readonly (string Name, int Block, DocxParagraphEdit[] Edits)[] Cases =
    [
        ("type at the start of bravo", 0, [new DocxParagraphReplaceText(6, 0, "X")]),
        ("type at the end of bravo", 0, [new DocxParagraphReplaceText(11, 0, "X")]),
        ("type at the paragraph start echo", 1, [new DocxParagraphReplaceText(0, 0, "X")]),
        ("type at the paragraph end juliet", 2, [new DocxParagraphReplaceText(18, 0, "X")]),
        ("delete bravo", 0, [new DocxParagraphReplaceText(6, 5, "")]),
        ("Shift+Right bravo and a space", 0, [new DocxParagraphReplaceText(6, 6, "")]),
        ("five Delete keys at bravo", 0, Enumerable.Repeat<DocxParagraphEdit>(new DocxParagraphReplaceText(6, 1, ""), 5).ToArray()),
        ("five Backspace keys after bravo", 0, Enumerable.Range(0, 5).Select(i => (DocxParagraphEdit)new DocxParagraphReplaceText(10 - i, 1, "")).ToArray()),
        ("type over bravo", 0, [new DocxParagraphReplaceText(6, 5, "X")]),
        ("delete alpha to bra", 0, [new DocxParagraphReplaceText(0, 9, "")]),
        ("delete vo to char", 0, [new DocxParagraphReplaceText(9, 7, "")]),
        ("delete alpha to charlie", 0, [new DocxParagraphReplaceText(0, 19, "")]),
        ("type over alpha to charlie", 0, [new DocxParagraphReplaceText(0, 19, "X")]),
        ("delete the text of oscar", 5, [new DocxParagraphReplaceText(0, 5, "")]),
        ("delete the text of oscar, then type", 5, [new DocxParagraphReplaceText(0, 5, ""), new DocxParagraphReplaceText(0, 0, "X")]),
        ("delete the line of oscar", 5, [Replace(0, 6, 0, "")]),
        ("Enter at the start of bravo", 0, [Replace(6, 0, 6, "", "")]),
        ("Enter in bravo", 0, [Replace(9, 0, 9, "", "")]),
        ("Enter at the end of bravo", 0, [Replace(11, 0, 11, "", "")]),
        ("Enter at the end of juliet", 2, [Replace(18, 2, 18, "", "X")]),
        ("Enter at the start of echo", 1, [Replace(0, 1, 0, "", "")]),
        ("paste three lines at the end of juliet", 2, [Replace(18, 2, 18, "one", "two", "three")]),
        ("join lima and mike", 3, [Replace(9, 4, 0, "")]),
        ("delete the line of kilo", 3, [Replace(0, 4, 0, "")]),
        ("delete the line of mike", 4, [Replace(0, 5, 0, "")]),
        ("delete golf to nov", 1, [Replace(13, 4, 8, "")]),
        ("delete quebec", 6, [new DocxParagraphReplaceText(5, 6, "")]),
        ("replace all bravo", 0, [new DocxParagraphReplaceEach(0, [new DocxTextChange(0, 6, 0, 11, "X")])]),
        ("replace all bravo with nothing", 0, [new DocxParagraphReplaceEach(0, [new DocxTextChange(0, 6, 0, 11, "")])]),
        ("bold the first line", 0, [new DocxParagraphFormatRange(0, 0, 25, new DocxRunFormat(Bold: true))]),
        ("clear the formatting of line one", 0, [new DocxParagraphFormatRange(0, 0, 25, new DocxRunFormat(Clear: true))]),
        ("delete the text of a cell", 7, [new DocxParagraphReplaceText(0, 6, "")]),
        ("delete a cell's row", 7, [new DocxTableEdit(0, 0, DocxTableCommand.DeleteRows)]),
        ("delete a column", 7, [new DocxTableEdit(0, 0, DocxTableCommand.DeleteColumns)]),
        ("delete the table", 7, [new DocxTableEdit(0, 0, DocxTableCommand.DeleteTable)]),
        ("select all, delete", 0, [Replace(0, 8, 5, "")]),
    ];

    /// <summary>
    /// Where text and Enter go at a comment's edges: the changed lines as Word left them in the probe (run 51419015314), R a reference run.
    /// Where several comments end together Word types after the first reference; ours, as LibreOffice's caret, goes after the last.
    /// </summary>
    private static readonly (string Name, string[] Lines)[] Expected =
    [
        ("type at the start of bravo", ["<alpha X>[S0][S1][S2]<bravo>[E0]R0[E1]R1[E2]R2< charlie delta>"]),
        ("type at the end of bravo", ["<alpha >[S0][S1][S2]<bravo>[E0]R0[E1]R1[E2]R2<X>< charlie delta>"]),
        ("type at the paragraph start echo", ["<X>[S3]<echo>[E3]R3< foxtrot golf>"]),
        ("type at the paragraph end juliet", ["<hotel india >[S4]<juliet>[E4]R4<X>"]),
        ("type over bravo", ["<alpha X>[S0][S1][S2][E0]R0[E1]R1[E2]R2< charlie delta>"]),
        ("delete the text of oscar, then type", ["<X>[S6][E6]R6"]),
        ("Enter at the start of bravo", ["<alpha >", "[S0][S1][S2]<bravo>[E0]R0[E1]R1[E2]R2< charlie delta>"]),
        ("Enter in bravo", ["<alpha >[S0][S1][S2]<bra>", "<vo>[E0]R0[E1]R1[E2]R2< charlie delta>"]),
        ("Enter at the end of bravo", ["<alpha >[S0][S1][S2]<bravo>[E0]R0[E1]R1[E2]R2", "< charlie delta>"]),
        ("Enter at the end of juliet", ["<hotel india >[S4]<juliet>[E4]R4", "<X>"]),
        ("Enter at the start of echo", ["", "[S3]<echo>[E3]R3< foxtrot golf>"]),
        ("paste three lines at the end of juliet", ["<hotel india >[S4]<juliet>[E4]R4<one>", "<two>", "<three>"]),
    ];

    /// <summary>The runs without a look of the paragraph's text as &lt;text&gt; (empty ones left out), a run with properties as {properties}text.</summary>
    private static string Compact(string line)
    {
        line = Regex.Replace(line, @"<w:r><w:rPr><w:rStyle w:val=""CommentReference""/></w:rPr>\{REF(\d+)\}</w:r>", "R$1");
        line = Regex.Replace(line, "</?w:p>|<w:r></w:r>|<w:r/>", "");
        return Regex.Replace(line, "<w:r>(.*?)</w:r>", "<$1>");
    }

    public static void Run()
    {
        TestReport.Step("Docx edits at the edges of commented text: typing, Enter, paste, undo");
        string folder = Path.Combine(TestReport.OutputDirectory, "comments");
        Directory.CreateDirectory(folder);
        string made = Path.Combine(folder, "comment-edges-v1.docx");
        WritePackage(made, Body);
        string[] before = Short(Part(made, "word/document.xml")!);
        foreach ((string name, string[] lines) in Expected)
        {
            (string _, int block, DocxParagraphEdit[] edits) = Cases.First(one => one.Name == name);
            string path = Path.Combine(folder, "edge.docx");
            int number = Array.FindIndex(Expected, one => one.Name == name) + 1;
            File.Copy(made, path, true);
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
            {
                document.ScanAhead(int.MaxValue);
                foreach (DocxParagraphEdit edit in edits) document.ApplyParagraphEdit(block, edit);
                document.SaveEdits();
                File.Copy(path, Path.Combine(folder, $"edge-{number:00}.docx"), true);      // for real Word: word-comments-probe.ps1 -Part answers
                string[] after = Short(Part(path, "word/document.xml")!);
                string[] changed = after.Skip(block).Take(after.Length - before.Length + 1).Select(Compact).ToArray();
                TestReport.Check(changed.SequenceEqual(lines), $"{name}: {string.Join(" / ", changed)}" + (changed.SequenceEqual(lines) ? "" : $" (expected {string.Join(" / ", lines)})"));
            }
            foreach (bool redone in new[] { false, true })
            {
                File.Copy(made, path, true);
                using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                document.ScanAhead(int.MaxValue);
                foreach (DocxParagraphEdit edit in edits) document.ApplyParagraphEdit(block, edit);
                foreach (DocxParagraphEdit _ in edits) document.Undo();
                if (redone) foreach (DocxParagraphEdit _ in edits) document.Redo();
                document.SaveEdits();
                string[] expected = redone ? Short(Part(Path.Combine(folder, $"edge-{number:00}.docx"), "word/document.xml")!) : before;
                TestReport.Check(Short(Part(path, "word/document.xml")!).SequenceEqual(expected), $"{name}: {(redone ? "undone and redone, the edited body" : "undone, the body as it was")}");
            }
            // the same with a save after each step: the history goes on in the copy opened on the saved file, as the host does it
            File.Copy(made, path, true);
            DocxEditHistory? history = null;
            foreach (string step in new[] { "edited", "undone", "redone" })
            {
                using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                document.ScanAhead(int.MaxValue);
                if (history is not null) document.AdoptEditHistory(history);
                bool done = true;
                if (step == "edited") foreach (DocxParagraphEdit edit in edits) document.ApplyParagraphEdit(block, edit);
                else foreach (DocxParagraphEdit _ in edits) done &= (step == "undone" ? document.Undo() : document.Redo()) is not null;
                document.SaveEdits();
                history = document.TakeEditHistory();
                string[] expected = step == "undone" ? before : Short(Part(Path.Combine(folder, $"edge-{number:00}.docx"), "word/document.xml")!);
                TestReport.Check(done && history is not null && Short(Part(path, "word/document.xml")!).SequenceEqual(expected), $"{name}: {step} and saved, undo going on over the save");
            }
            history?.Dispose();
        }
        Same(Shown(DocxParagraphEditor.ReplaceText(P(Start(1) + Bold("one") + End(1) + Run(" two")), 0, 3, "X")).Replace("{b}", ""), "<X>[S1]<>[E1]R1< two>", "typed over a bold commented word at the paragraph's start: before the marks (its look: not checked here)");
        // The emptied run between the marks: deleting leaves an emptied run in its place (DocxRunEditor), with a comment or without, as the next line
        // shows. Untidy only: Word leaves none, and the same otherwise - the text before the marks, the comment there on no text (run 51419015314, "type over bravo").
        Same(Shown(DocxParagraphEditor.ReplaceText(P(Run("a ") + Bold("one") + Run(" two")), 2, 3, "X")).Replace("{b}", "").Replace("<a ><X>", "<a X>"), "<a X><>< two>", "typed over a bold word without a comment: the emptied run stays too");
        Same(Shown(DocxParagraphEditor.ReplaceText(P(Run("one ") + Start(1) + Bold("two") + End(1)), 7, 0, "X")), "<one >[S1]<{b}two>[E1]R1<{b}X>", "typed after a bold commented word: bold");
        Same(Shown(DocxParagraphEditor.ReplaceText(P(Run("one") + Reference(1)), 3, 0, "X")), "<one>R1<X>", "a comment without a range: typed after it");
        Same(Shown(DocxParagraphEditor.ReplaceText(P(Reference(1) + Run("one")), 0, 0, "X")), "<X>R1<one>", "the same at the paragraph's start: before it");
        string typed = P(Start(1) + Run("one") + End(1));
        foreach (string letter in new[] { "a", "b", "c" }) typed = DocxParagraphEditor.ReplaceText(typed, DocxParagraphEditor.Text(typed).Length, 0, letter);
        Same(Shown(typed), "[S1]<one>[E1]R1<abc>", "letter after letter: one run");
        Same(Shown(DocxParagraphEditor.ReplaceText(P(Start(1) + Run("one") + End(1) + "<w:bookmarkStart w:id=\"7\" w:name=\"b\"/>" + Run(" two")), 3, 0, "X")), "[S1]<one>[E1]R1<X><w:bookmarkStart w:id=\"7\" w:name=\"b\"/>< two>", "a bookmark after the comment: right after the comment");
        RunRandom(made, folder);
    }

    /// <summary>
    /// Random edits, undos and redos, then a save: the text is the one the edits count, and no mark names a comment that comments.xml has not (Word calls such
    /// a file corrupted: probe run 51419015314), each comment's marks being there once, start, end, reference in this order.
    /// </summary>
    private static void RunRandom(string made, string folder)
    {
        int edits = 0, refused = 0, wrongText = 0, badFiles = 0;
        string? first = null;
        for (int seed = 0; seed < 150; seed++)
        {
            var random = new Random(seed);
            string path = Path.Combine(folder, "random.docx");
            File.Copy(made, path, true);
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
            {
                document.ScanAhead(int.MaxValue);
                for (int step = 0; step < 40; step++)
                {
                    int choice = random.Next(12);
                    if (choice == 0) { document.Undo(); continue; }
                    if (choice == 1) { document.Redo(); continue; }
                    int block = random.Next(document.BlockCount);
                    if (document.BlockXml(block).StartsWith("<w:sectPr", StringComparison.Ordinal)) continue;
                    int last = choice < 5 ? Math.Min(document.BlockCount - 1, block + random.Next(3)) : block;
                    try
                    {
                        string firstText = document.ParagraphText(block), lastText = last == block ? firstText : document.ParagraphText(last);
                        int from = random.Next(firstText.Length + 1);
                        int to = last > block ? random.Next(lastText.Length + 1) : random.Next(3) == 0 ? from : random.Next(from, firstText.Length + 1);
                        string typed = random.Next(3) == 0 ? "" : "X";
                        DocxParagraphEdit edit = choice switch
                        {
                            2 or 3 or 4 => Replace(from, last, to, typed),
                            5 or 6 => Replace(from, last, to, typed, "Y"),
                            7 => Replace(from, last, to, "one", "two", "three"),
                            8 when to > from => new DocxParagraphReplaceEach(0, [new DocxTextChange(0, from, 0, to, typed)]),
                            9 when document.BlockXml(block).StartsWith("<w:tbl", StringComparison.Ordinal) => new DocxTableEdit(from, from, random.Next(2) == 0 ? DocxTableCommand.DeleteRows : DocxTableCommand.DeleteColumns),
                            _ => new DocxParagraphReplaceText(from, to - from, typed),
                        };
                        document.ApplyParagraphEdit(block, edit);
                        edits++;
                        if (edit is DocxParagraphReplaceText or DocxParagraphReplaceEach && document.ParagraphText(block) != firstText.Remove(from, to - from).Insert(from, typed))
                        {
                            wrongText++;
                            first ??= $"seed {seed}, step {step}: {edit}: '{document.ParagraphText(block)}' from '{firstText}'";
                        }
                    }
                    catch (DocxEditRefusedException) { refused++; }
                }
                document.SaveEdits();
            }
            if (MarksOutOfOrder(path) is { } what) { badFiles++; first ??= $"seed {seed}: {what}"; }
        }
        TestReport.Check(edits > 3000 && wrongText == 0 && badFiles == 0, $"150 documents after {edits} random edits ({refused} refused), undos and redos: {wrongText} with other text, {badFiles} with marks out of place{(first is null ? "" : $"; first: {first}")}");
    }

    /// <summary>What is wrong with the saved file's comment marks; null: nothing.</summary>
    private static string? MarksOutOfOrder(string path)
    {
        string body = Part(path, "word/document.xml")!;
        HashSet<int> known = [.. Ids(Part(path, "word/comments.xml")!, "comment")];
        foreach (var marks in Regex.Matches(body, @"<w:(commentRangeStart|commentRangeEnd|commentReference) [^>]*?w:id=""(-?\d+)""")
                     .GroupBy(match => int.Parse(match.Groups[2].Value), match => match.Groups[1].Value))
        {
            if (!known.Contains(marks.Key)) return $"comment {marks.Key} is not in comments.xml";
            string order = string.Join(" ", marks.Select(mark => mark["comment".Length..]));
            if (order != "RangeStart RangeEnd Reference") return $"comment {marks.Key}: {order}";
        }
        return null;
    }

    private static string P(string content) => $"<w:p {W}>{content}</w:p>";
    private static string Bold(string text) => $"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
    private static string Reference(int id) => End(id).Substring(End(id).IndexOf("<w:r>", StringComparison.Ordinal));
    private static void Same(string actual, string expected, string what) => TestReport.Check(actual == expected, $"{what}: {actual}" + (actual == expected ? "" : $" (expected {expected})"));

    private static string Shown(string paragraph) =>
        Compact(Short("<w:body>" + paragraph.Replace(" " + W, "").Replace("<w:rPr><w:b/></w:rPr>", "{b}") + "<w:sectPr")[0]);

    /// <summary>Every edit made on the document (a Word-saved one when <paramref name="source"/> is given), printed as the probe prints Word's.</summary>
    public static void Show(string? source)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "comments");
        Directory.CreateDirectory(folder);
        string made = Path.Combine(folder, "comment-marks-v1.docx");
        if (source is null) WritePackage(made, Body); else File.Copy(source, made, true);
        string[] before = Short(Part(made, "word/document.xml")!);
        for (int i = 0; i < Cases.Length; i++)
        {
            (string name, int block, DocxParagraphEdit[] edits) = Cases[i];
            string path = Path.Combine(folder, $"edit-{i + 1:00}.docx");
            File.Copy(made, path, true);
            Console.WriteLine($"===== EDIT {i + 1} {name}");
            try
            {
                using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                document.ScanAhead(int.MaxValue);
                foreach (DocxParagraphEdit edit in edits) document.ApplyParagraphEdit(block, edit);
                document.SaveEdits();
            }
            catch (Exception exception) { Console.WriteLine($"   FAILED: {exception.GetType().Name}: {exception.Message}"); continue; }
            string body = Part(path, "word/document.xml")!;
            foreach (string line in Short(body).Where(line => !before.Contains(line))) Console.WriteLine(line);
            var named = Ids(body, "commentReference");
            Console.WriteLine($"   comments.xml: {string.Join(",", Ids(Part(path, "word/comments.xml")!, "comment"))}; named in the body: {string.Join(",", named)}"
                + $"; starts {string.Join(",", Ids(body, "commentRangeStart"))}; ends {string.Join(",", Ids(body, "commentRangeEnd"))}");
        }
    }

    private static int[] Ids(string xml, string element) =>
        Regex.Matches(xml, $@"<w:{element} [^>]*?w:id=""(-?\d+)""").Select(match => int.Parse(match.Groups[1].Value)).ToArray();

    private static string? Part(string path, string name)
    {
        using ZipArchive zip = ZipFile.OpenRead(path);
        if (zip.GetEntry(name) is not { } entry) return null;
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    /// <summary>The body's lines in the probe's short form (Short-Body there).</summary>
    private static string[] Short(string xml)
    {
        string body = Regex.Match(xml, "(?s)<w:body>(.*)<w:sectPr").Groups[1].Value;
        body = Regex.Replace(body, @" (w:rsid\w*|w14:paraId|w14:textId|xml:space)=""[^""]*""", "");
        body = Regex.Replace(body, "(?s)<w:tblPr>.*?</w:tblPr>|<w:tblPr/>|<w:tblGrid>.*?</w:tblGrid>|<w:tcPr>.*?</w:tcPr>|<w:tcPr/>", "");
        body = Regex.Replace(body, @"<w:commentRangeStart w:id=""(-?\d+)""/>", "[S$1]");
        body = Regex.Replace(body, @"<w:commentRangeEnd w:id=""(-?\d+)""/>", "[E$1]");
        body = Regex.Replace(body, @"<w:commentReference w:id=""(-?\d+)""/>", "{REF$1}");
        return Regex.Replace(body, "</?w:t>", "").Replace("</w:p>", "</w:p>\n").Split('\n');
    }

    private static void WritePackage(string path, string body)
    {
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + text);
        }
        const string types = "application/vnd.openxmlformats-officedocument.wordprocessingml.", relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        Entry("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + $"<Override PartName=\"/word/document.xml\" ContentType=\"{types}document.main+xml\"/><Override PartName=\"/word/comments.xml\" ContentType=\"{types}comments+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"{types}styles+xml\"/></Types>");
        Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}comments\" Target=\"comments.xml\"/><Relationship Id=\"rId2\" Type=\"{relations}styles\" Target=\"styles.xml\"/></Relationships>");
        Entry("word/styles.xml", $"<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"character\" w:styleId=\"CommentReference\"><w:name w:val=\"annotation reference\"/><w:rPr><w:sz w:val=\"16\"/><w:szCs w:val=\"16\"/></w:rPr></w:style></w:styles>");
        Entry("word/comments.xml", $"<w:comments {W}>" + string.Concat(Enumerable.Range(0, 10).Select(id =>
            $"<w:comment w:id=\"{id}\" w:author=\"Dana Writer\" w:date=\"2026-12-23T20:00:00Z\" w:initials=\"DW\">{Line("<w:r><w:annotationRef/></w:r>" + Run("remark " + id))}</w:comment>")) + "</w:comments>");
        Entry("word/document.xml", $"<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
    }
}
