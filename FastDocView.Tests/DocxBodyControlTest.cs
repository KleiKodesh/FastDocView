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
            FormattedFromEnds();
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

    /// <summary>A format over a range that begins and ends at what draws nothing, as all of a document's does: the paragraphs in it, once, undone in one step.</summary>
    private static void FormattedFromEnds()
    {
        int n = 0;
        const string Mark = "<w:bookmarkStart w:id=\"9\" w:name=\"m\"/>", MarkEnd = "<w:bookmarkEnd w:id=\"9\"/>";
        foreach (string body in new[] { Body("[one|two]"), Body("[one|two]|cd"), Body("ab|[one|two]"), Body("[[one]|two]"), Mark + Body("one|two") + MarkEnd })
        {
            using var document = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(DocxFormatEditTest.WritePackage($"body-control-ends-{n++}.docx", "<w:style w:type=\"paragraph\" w:styleId=\"Given\"><w:name w:val=\"Given\"/></w:style>", body + "<w:sectPr/>"));
            int last = document.BlockCount - 1;
            while (document.BlockXml(last).Contains("<w:sectPr")) last--;
            string All() => string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
            string before = All();
            int paragraphs = Regex.Matches(before, "<w:p[ >]").Count;
            foreach ((DocxParagraphEdit edit, string made) in new (DocxParagraphEdit, string)[]
                     {
                         (new DocxParagraphFormatRange(0, last, 0, new DocxRunFormat(Bold: true), ToDocumentEnd: true), "<w:r><w:rPr><w:b/>"),
                         (new DocxParagraphSetFormat(last, new DocxParagraphFormat { Alignment = "center" }), "<w:jc "),
                         (new DocxParagraphSetStyle(last, "Given"), "<w:pStyle "),
                         (new DocxParagraphCreateStyle(last, "Mine", 0, 0), "<w:pStyle "),
                     })
            {
                document.ApplyParagraphEdit(0, edit);
                string after = All();
                document.Undo();
                TestReport.Check(Regex.Matches(after, made).Count == paragraphs && All() == before, $"{edit.GetType().Name} over all of {before}: {after}");
            }
        }
    }

    private static bool IsParagraph(DocxWindowedDocument document, int block) => document.BlockXml(block).TrimStart().StartsWith("<w:p", StringComparison.Ordinal);
    private static bool IsTable(DocxWindowedDocument document, int block) => document.BlockXml(block).TrimStart().StartsWith("<w:tbl", StringComparison.Ordinal);

    private static void RandomEdits(string folder)
    {
        (string, string)[] replacements = [(@"\n", " "), (@"t\n", @"t\n\n"), (@"(\w)\n(\w)", "$2-$1"), ("e", "E"), (@"\n\n", @"\n"), (@".*\n", "")];
        for (int seed = 1; seed <= 40; seed++)
        {
            var random = new Random(seed);
            string body = Random(random, 0);
            // (in every fourth document some controls keep their text from edits)
            string xml = Body("a|" + body + "|z"), file = Write(folder, seed % 4 != 0 ? xml : Regex.Replace(xml, "<w:id w:val=\"77\"/>", id => id.Value + (random.Next(2) == 0 ? "<w:lock w:val=\"contentLocked\"/>" : ""))), journals = file + ".journal";
            var document = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(file);
            using var closing = document;
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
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
                (string find, string with) = replacements[random.Next(replacements.Length)];
                DocxParagraphEdit edit = random.Next(8) switch
                {
                    0 => new DocxParagraphJoinNext(),
                    1 => new DocxParagraphReplaceRange(offset, block, offset, ["", ""]),
                    2 => new DocxParagraphReplaceRange(offset, end, endOffset, ["new", "lines", "in"]),
                    3 => new DocxParagraphFormatRange(offset, end, endOffset, new DocxRunFormat { Italic = true }),
                    4 or 5 => new DocxParagraphReplacePlain(0, end, int.MaxValue, new DocxExpressionFind(find, true, false), new DocxReplaceText(with, true, false)),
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
            document.Dispose();
            if (wrong is null)
            {
                using var replayed = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(file);
                replayed.ScanAhead(int.MaxValue);
                replayed.AttachJournal(journals);
                if (Said(replayed) != states[^1]) wrong = $"replayed: {Said(replayed)}, not {states[^1]}";
            }
            TestReport.Check(wrong is null && made > (seed % 4 == 0 ? 5 : 15), $"random edits, seed {seed}: {made} made, {refused} refused {wrong}");
        }
    }

    private static string Random(Random random, int depth) => string.Join("|", Enumerable.Range(0, random.Next(1, 5)).Select(i => random.Next(6) switch
    {
        0 or 1 when depth < 3 => "[" + Random(random, depth + 1) + "]",
        2 => "#cell",
        3 => "-",
        _ => "text" + i,
    }));

    /// <summary>What an edit reads and scans, counted: the same in a control of 100 paragraphs and of 5,000, and with 1,000 and 50,000 paragraphs round it.</summary>
    private static void Costs(string folder)
    {
        bool verified = DocxWindowedDocument.VerifiesTreeBoundsForTest;
        DocxWindowedDocument.VerifiesTreeBoundsForTest = false;
        try
        {
            var made = new Dictionary<string, List<(string Where, long Jump, long Read, long Scanned, int Rescans)>>();
            foreach ((int inside, int round) in new[] { (100, 1000), (5000, 1000), (100, 50_000), (5000, 50_000) })
            {
                static string Paragraphs(int count) => string.Concat(Enumerable.Range(0, count).Select(i => P($"paragraph {i % 1000:000} with some ordinary text to fill the line")));
                using DocxWindowedDocument document = DocxWindowedDocument.Open(Write(folder, Paragraphs(round / 2) + Open + Paragraphs(inside) + Close + Paragraphs(round / 2)), new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(folder, "index") });
                document.ScanAhead(int.MaxValue);
                int start = round / 2, end = start + inside + 1, middle = start + inside / 2;
                document.ApplyParagraphEdit(start - 20, new DocxParagraphReplaceText(0, 0, "x"));      // (the first edit of a file makes its records)
                var replaced = new DocxExpressionFind(@"line\np", true, false);
                foreach ((string name, int block, DocxParagraphEdit edit) in new (string, int, DocxParagraphEdit)[]
                {
                    ("a letter", middle, new DocxParagraphReplaceText(3, 0, "x")),
                    ("Enter", middle, new DocxParagraphReplaceRange(3, middle, 3, ["", ""])),
                    ("Backspace at a paragraph's start", middle, new DocxParagraphJoinNext()),
                    ("Enter at the control's last end", end - 1, new DocxParagraphReplaceRange(int.MaxValue, end - 1, int.MaxValue, ["", ""])),
                    ("typed over its start", start - 1, new DocxParagraphReplaceRange(3, start + 2, 3, ["x"])),
                    ("typed over its end", end - 2, new DocxParagraphReplaceRange(3, end + 1, 3, ["x"])),
                    ("replaced over its start", start - 1, new DocxParagraphReplacePlain(0, start + 1, int.MaxValue, replaced, new DocxReplaceText("X\np", false, false))),
                })
                {
                    DocxParagraphEdit fits = edit is DocxParagraphReplaceRange { Offset: int.MaxValue } atEnd ? atEnd with { Offset = TextLength(document, block), EndOffset = TextLength(document, block) } : edit;
                    long jump = 0, worst = 0, scanned = 0;
                    int rescans = 0;
                    // (made, and taken back; the first time, a jump there, fills the windows of the body that are read: 64 KB each)
                    for (int time = 0; time < 3; time++)
                    {
                        long read = DocxCompactBlockTable.ReadBytesForTest, blocks = DocxWindowedDocument.BlocksScannedForTest;
                        int whole = DocxWindowedDocument.WholeRescansForTest;
                        if (!document.ApplyParagraphEdit(block, fits).Changed) throw new InvalidOperationException($"{name}: nothing changed");
                        document.Undo();
                        read = DocxCompactBlockTable.ReadBytesForTest - read;
                        if (time == 0) jump = read; else worst = Math.Max(worst, read);
                        (scanned, rescans) = (Math.Max(scanned, DocxWindowedDocument.BlocksScannedForTest - blocks), rescans + DocxWindowedDocument.WholeRescansForTest - whole);
                    }
                    if (!made.TryGetValue(name, out var of)) made[name] = of = [];
                    of.Add(($"{inside:N0} of {round + inside:N0}", jump, worst, scanned, rescans));
                }
            }
            foreach ((string name, var costs) in made)
                TestReport.Check(costs.All(cost => cost.Rescans == 0 && cost.Read <= 1 << 17 && cost.Jump <= 1 << 18) && costs.Select(cost => cost.Scanned).Distinct().Count() == 1,
                                 $"{name}, and its undo: {string.Join("; ", costs.Select(cost => $"{cost.Where} reads {cost.Read:N0} bytes ({cost.Jump:N0} after a jump there), scans {cost.Scanned} blocks{(cost.Rescans > 0 ? $", {cost.Rescans} WHOLE scans" : "")}"))}");
        }
        finally { DocxWindowedDocument.VerifiesTreeBoundsForTest = verified; }
        static int TextLength(DocxWindowedDocument document, int block) => document.FindTexts(block, 1).Texts[0]?.Length ?? 0;
    }
}
