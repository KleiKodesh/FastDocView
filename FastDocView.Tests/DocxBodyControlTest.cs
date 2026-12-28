using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Editing inside a content control round blocks of the body, and over its two ends: the cases asked of Word (scripts/word-body-control-probe.ps1, 2026-12-28), each undone and done again; random edits, the
/// index kept beside a fresh scan after each, the file whole; what an edit costs in a long control and in a long document. <c>|</c> parts blocks, <c>[ ]</c> is a control, <c>{ }</c> one in a paragraph's text.
/// </summary>
internal static class DocxBodyControlTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    internal const string Open = "<w:sdt><w:sdtPr><w:id w:val=\"77\"/></w:sdtPr><w:sdtContent>", Close = "</w:sdtContent></w:sdt>";

    public static void Run()
    {
        string folder = Directory.CreateTempSubdirectory("fdv-body-control").FullName;
        try
        {
            AsWord(folder);
            WholeDocument(folder);
            RandomEdits(folder);
            Costs(folder);
        }
        finally { Directory.Delete(folder, recursive: true); }
    }

    internal static string P(string text) => text.Length == 0 ? "<w:p/>" : $"<w:p><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

    /// <summary>The body a text says: <c>ab|[one|two]|cd</c>; <c>#x</c> a table with one cell.</summary>
    internal static string Body(string said)
    {
        var body = new StringBuilder();
        foreach (string part in Regex.Split(said, @"([\[\]|])"))
            switch (part)
            {
                case "[": body.Append(Open); break;
                case "]": body.Append(Close); break;
                case "|": break;
                case "": break;
                case "-": body.Append(P("")); break;
                case ['#', ..]: body.Append($"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{P(part.Substring(1))}</w:tc></w:tr></w:tbl>"); break;
                default: body.Append(P(part)); break;
            }
        return body.ToString();
    }

    internal static string Write(string folder, string body)
    {
        string path = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".docx");
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Add(string name, string xml) { using var writer = new StreamWriter(zip.CreateEntry(name).Open()); writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + xml); }
        Add("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
        Add("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Add("word/document.xml", $"<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
        return path;
    }

    /// <summary>The blocks as <see cref="Body"/> says them, and whether they are one whole body.</summary>
    internal static string Said(DocxWindowedDocument document)
    {
        var xml = new StringBuilder();
        for (int block = 0; block < document.BlockCount; block++) xml.Append(document.BlockXml(block));
        System.Xml.Linq.XElement body = System.Xml.Linq.XElement.Parse($"<b {W}>{xml}</b>");
        return string.Join("|", body.Elements().Where(one => one.Name.LocalName != "sectPr").Select(Of));

        static string Of(System.Xml.Linq.XElement one) => one.Name.LocalName switch
        {
            "sdt" => "[" + string.Join("|", one.Elements().Single(part => part.Name.LocalName == "sdtContent").Elements().Select(Of)) + "]",
            "tbl" => "#" + string.Join("/", one.Descendants().Where(p => p.Name.LocalName == "p").Select(Text)),
            "p" => Text(one) is { Length: > 0 } text ? text : "-",
            string name => "<" + name + ">",
        };
        static string Text(System.Xml.Linq.XElement one) => string.Concat(one.Elements().Select(part => part.Name.LocalName switch
        {
            "sdt" => "{" + Text(part.Elements().Single(inner => inner.Name.LocalName == "sdtContent")) + "}",
            "t" => part.Value, "pPr" or "rPr" => "", _ => Text(part),
        }));
    }

    private static void AsWord(string folder)
    {
        TestReport.Step("a content control round paragraphs of the body: as Word");
        const string Three = "ab|[one|two|three]|cd", Alone = "ab|[one]|cd", Nested = "ab|[one|[two]|three]|cd", Beside = "ab|[one]|[two]|cd", Tables = "ab|[#cell|mid|#cell]|cd";
        // (blocks of Three: ab 0, start 1, one 2, two 3, three 4, end 5, cd 6)
        (string Name, string Body, int Block, DocxParagraphEdit Edit, string Made)[] cases =
        [
            ("typed at the first's start", Three, 2, new DocxParagraphReplaceText(0, 0, "X"), "ab|[Xone|two|three]|cd"),
            ("typed at the last's end", Three, 4, new DocxParagraphReplaceText(5, 0, "X"), "ab|[one|two|threeX]|cd"),
            ("Enter in the middle one", Three, 3, new DocxParagraphReplaceRange(1, 3, 1, ["", ""]), "ab|[one|t|wo|three]|cd"),
            ("Enter at the first's start", Three, 2, new DocxParagraphReplaceRange(0, 2, 0, ["", ""]), "ab|[-|one|two|three]|cd"),
            ("Enter at the last's end", Three, 4, new DocxParagraphReplaceRange(5, 4, 5, ["", ""]), "ab|[one|two|three|-]|cd"),
            ("Backspace at the middle one's start", Three, 2, new DocxParagraphJoinNext(), "ab|[onetwo|three]|cd"),
            ("Backspace at the first's start, Delete before it", Three, 0, new DocxParagraphJoinNext(), Three),
            ("Delete at the last's end, Backspace behind it", Three, 4, new DocxParagraphJoinNext(), Three),
            ("Delete before one of one paragraph", Alone, 0, new DocxParagraphJoinNext(), "ab{one}|cd"),
            ("Backspace behind one of one paragraph", Alone, 2, new DocxParagraphJoinNext(), "ab|{one}cd"),
            ("Backspace between two controls", Beside, 2, new DocxParagraphJoinNext(), Beside),
            ("an empty one, Delete before it", "ab|[-]|cd", 0, new DocxParagraphJoinNext(), "ab{}|cd"),
            ("one in another, both of one paragraph", "ab|[[one]]|cd", 0, new DocxParagraphJoinNext(), "ab{{one}}|cd"),
            ("deleted inside, over two", Three, 2, Deleted(1, 3, 1), "ab|[owo|three]|cd"),
            ("typed over inside, over two", Three, 2, Over(1, 3, 1), "ab|[oXwo|three]|cd"),
            ("deleted from before into the first", Three, 0, Deleted(1, 2, 1), "a|[ne|two|three]|cd"),
            ("typed over from before into the first", Three, 0, Over(1, 2, 1), "aX|[ne|two|three]|cd"),                         // Word: X a paragraph of its own
            ("deleted from before into the last", Three, 0, Deleted(1, 4, 1), "a|[hree]|cd"),                                    // Word: that control in the paragraph's text
            ("deleted from the last to behind", Three, 4, Deleted(1, 6, 1), "ab|[one|two|t]|d"),
            ("typed over from the last to behind", Three, 4, Over(1, 6, 1), "ab|[one|two|tX]|d"),
            ("deleted from the first to behind", Three, 2, Deleted(1, 6, 1), "ab|[o]|d"),                                        // Word: in the text
            ("deleted from before to behind", Three, 0, Deleted(1, 6, 1), "ad"),
            ("typed over from before to behind", Three, 0, Over(1, 6, 1), "aXd"),
            ("all its text deleted", Three, 2, Deleted(0, 4, 5), "ab|[-]|cd"),
            ("all its text typed over", Three, 2, Over(0, 4, 5), "ab|[X]|cd"),
            ("one in another: from before into the first", Nested, 0, Deleted(1, 2, 1), "a|[ne|[two]|three]|cd"),
            ("one in another: from before into the inner one", Nested, 0, Deleted(1, 4, 1), "a|[[wo]|three]|cd"),
            ("one in another: from the inner one to behind both", Nested, 4, Deleted(1, 8, 1), "ab|[one|[t]]|d"),
            ("one in another: over the inner one", Nested, 2, Deleted(1, 6, 1), "ab|[ohree]|cd"),
            ("over both ends between two controls", Beside, 2, Deleted(1, 5, 1), "ab|[o]|[wo]|cd"),                                // Word: each in the text of a paragraph
            ("tables at its ends: from before into the middle", Tables, 0, Deleted(1, 3, 1), "a|[id|#cell]|cd"),
            ("tables at its ends: from the middle to behind", Tables, 3, Deleted(1, 6, 1), "ab|[#cell|m]|d"),
            ("tables at its ends: from a cell to behind", Tables, 4, Deleted(1, 6, 1), "ab|[#cell|mid|#c]|d"),
            ("tables at its ends: from before into a cell", Tables, 0, Deleted(1, 2, 1), "a|[#ell|mid|#cell]|cd"),
            ("bold from before into the middle one", Three, 0, new DocxParagraphFormatRange(1, 3, 1, new DocxRunFormat { Bold = true }), Three),
        ];
        foreach ((string name, string body, int block, DocxParagraphEdit edit, string made) in cases)
        {
            using var document = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(Write(folder, Body(body)));
            string? wrong = Said(document) == body ? null : $"read as {Said(document)}";
            try
            {
                if (wrong is null)
                {
                    DocxEditOutcome outcome = document.ApplyParagraphEdit(block, edit);
                    if (Said(document) != made) wrong = $"made {Said(document)}";
                    else if (outcome.Changed == (made == body && edit is DocxParagraphJoinNext)) wrong = $"changed: {outcome.Changed}";
                    else if (!document.LiveIndexMatchesFreshScan(out string problem)) wrong = problem;
                    else if (outcome.Changed)
                    {
                        document.Undo();
                        if (Said(document) != body || !document.LiveIndexMatchesFreshScan(out problem)) wrong = $"undone {Said(document)}";
                        document.Redo();
                        if (wrong is null && (Said(document) != made || !document.LiveIndexMatchesFreshScan(out problem))) wrong = $"done again {Said(document)}";
                    }
                }
            }
            catch (Exception exception) { wrong = exception.GetType().Name + " " + exception.Message; }
            TestReport.Check(wrong is null, $"{name}: {body} to {made} {wrong}");
        }
    }

    private static DocxParagraphReplaceRange Deleted(int offset, int endBlock, int endOffset) => new(offset, endBlock, endOffset, [""]);
    private static DocxParagraphReplaceRange Over(int offset, int endBlock, int endOffset) => new(offset, endBlock, endOffset, ["X"]);

    /// <summary>All of a document selected takes the controls it begins and ends in too.</summary>
    private static void WholeDocument(string folder)
    {
        const int Edge = DocxParagraphReplaceRange.DocumentEdge;
        foreach ((string body, int first, int last) in new[] { ("[one|two]|cd", 1, 4), ("ab|[one|two]", 0, 3), ("[one]", 1, 1), ("[[one]|two]", 2, 4) })
        {
            using var document = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(Write(folder, Body(body)));
            document.ApplyParagraphEdit(first, new DocxParagraphReplaceRange(Edge, last, Edge, ["X"]));
            string made = Said(document);
            document.Undo();
            TestReport.Check(made == "X" && Said(document) == body, $"all of {body} typed over: {made}, undone {Said(document)}");
        }
    }

    private static bool IsParagraph(DocxWindowedDocument document, int block) => document.BlockXml(block).TrimStart().StartsWith("<w:p", StringComparison.Ordinal);
    private static bool IsTable(DocxWindowedDocument document, int block) => document.BlockXml(block).TrimStart().StartsWith("<w:tbl", StringComparison.Ordinal);

    private static void RandomEdits(string folder)
    {
        for (int seed = 1; seed <= 40; seed++)
        {
            var random = new Random(seed);
            string body = Random(random, 0);
            using var document = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(Write(folder, Body("a|" + body + "|z")));
            var states = new List<string> { Said(document) };
            string? wrong = null;
            int made = 0, refused = 0;
            for (int step = 0; step < 60 && wrong is null; step++)
            {
                List<int> places = Enumerable.Range(0, document.BlockCount).Where(block => IsParagraph(document, block) || IsTable(document, block)).ToList();
                int from = random.Next(places.Count), to = Math.Min(places.Count - 1, from + random.Next(5)), block = places[from], end = places[to];
                int Length(int of) => IsTable(document, of) ? 4 : DocxParagraphEditor.Text(document.BlockXml(of)).Length;
                int offset = random.Next(Length(block) + 1), endOffset = random.Next(Length(end) + 1);
                if (end == block && endOffset < offset) (offset, endOffset) = (endOffset, offset);
                DocxParagraphEdit edit = random.Next(6) switch
                {
                    0 => new DocxParagraphJoinNext(),
                    1 => new DocxParagraphReplaceRange(offset, block, offset, ["", ""]),
                    2 => new DocxParagraphReplaceRange(offset, end, endOffset, ["new", "lines", "in"]),
                    3 => new DocxParagraphFormatRange(offset, end, endOffset, new DocxRunFormat { Italic = true }),
                    _ => new DocxParagraphReplaceRange(offset, end, endOffset, [random.Next(2) == 0 ? "" : "typed"]),
                };
                string before = states[^1];
                try
                {
                    bool changed = document.ApplyParagraphEdit(block, edit).Changed;
                    string now = Said(document);
                    if (changed) { made++; states.Add(now); }
                    else if (now != before) wrong = $"step {step}: not told as changed";
                }
                catch (Exception exception) when (exception is DocxEditRefusedException or DocxPlaceOutsideParagraphException)
                {
                    refused++;
                    if (Said(document) != before) wrong = $"step {step}: refused, and changed";
                }
                catch (Exception exception) { wrong = $"step {step}, {edit} at {block} of {before}: {exception.GetType().Name} {exception.Message}"; }
                if (wrong is null && made > 0 && !document.LiveIndexMatchesFreshScan(out string problem)) wrong = $"step {step}, {edit} at {block} of {before}: {problem}";
                if (wrong is null && Regex.IsMatch(states[^1], @"\[\]")) wrong = $"step {step}, {edit} at {block} of {before}: a control without a paragraph, {states[^1]}";
            }
            for (int step = states.Count - 2; step >= 0 && wrong is null; step--)
            {
                document.Undo();
                if (Said(document) != states[step] || !document.LiveIndexMatchesFreshScan(out _)) wrong = $"undone to {step}: {Said(document)}, not {states[step]}";
            }
            for (int step = 1; step < states.Count && wrong is null; step++)
            {
                document.Redo();
                if (Said(document) != states[step]) wrong = $"done again to {step}: {Said(document)}, not {states[step]}";
            }
            TestReport.Check(wrong is null && made > 15, $"random edits, seed {seed}: {made} made, {refused} refused {wrong}");
        }
    }

    private static string Random(Random random, int depth) => string.Join("|", Enumerable.Range(0, random.Next(1, 5)).Select(i => random.Next(6) switch
    {
        0 or 1 when depth < 3 => "[" + Random(random, depth + 1) + "]",
        2 => "#cell",
        3 => "-",
        _ => "text" + i,
    }));

    private static void Costs(string folder)
    {
    }
}
