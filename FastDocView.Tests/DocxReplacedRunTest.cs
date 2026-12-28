using System.IO.Compression;
using System.Text;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The index after a Replace All that puts paragraphs in or takes some out (<see cref="DocxReplacedRun"/>), after its undo and its redo, against a fresh scan of the body: random documents with
/// numbered lists, notes, headings, bookmarks, fields within a paragraph and over several, counted fields (SEQ), sections, tables and saved page breaks, long enough for many span anchors.
/// </summary>
internal static class DocxReplacedRunTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run(int documents = 24, int seed = 1)
    {
        Console.WriteLine("Replace All that joins and splits paragraphs: the index against a fresh scan");
        bool verified = DocxWindowedDocument.VerifiesTreeBoundsForTest;
        DocxWindowedDocument.VerifiesTreeBoundsForTest = true;
        string folder = Path.Combine(TestReport.OutputDirectory, "replaced-run");
        Directory.CreateDirectory(folder);
        try
        {
            RunSections(folder);
            RunPictureAtEnd(folder);
            RunRandom(folder, documents, seed);
            RunWork(folder);
            RunManyWithTextBehind(folder);
            RunLengthsAskedAfterEdits(folder);
        }
        finally { DocxWindowedDocument.VerifiesTreeBoundsForTest = verified; }
    }

    /// <summary>
    /// Section breaks in the range: the step says they stay as they are (<see cref="DocxLiveBody.Splice"/>, KeepsSections; checked where it is used). Undone and redone, after a save and after a journal's replay too,
    /// the index is a fresh scan's and the page that of the saved copy opened anew. A match over a section's end is left, bookmarks or a content control beside the break or not.
    /// </summary>
    private static void RunSections(string folder)
    {
        const string Control = "<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>", Bookmark = "<w:bookmarkStart w:id=\"1\" w:name=\"m\"/>";
        static string Break(int width) => $"<w:pPr><w:sectPr><w:pgSz w:w=\"{width}\" w:h=\"12000\"/></w:sectPr></w:pPr>";
        static string Paragraph(string text, int width = 0) => $"<w:p>{(width > 0 ? Break(width) : "")}<w:r><w:t>{text}</w:t></w:r></w:p>";
        foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
        {
            foreach ((string body, string left) in new[] { ($"{Control}<w:p>{Break(8000)}</w:p>{Bookmark}<w:p/>", "a content control before it, a bookmark after"), ($"<w:p/><w:p>{Break(8000)}</w:p>{Bookmark}<w:p/>", "a bookmark after it"), ($"<w:p/><w:p>{Break(8000)}</w:p><w:p/>", "") })
            {
                string path = Path.Combine(folder, "section-left.docx");
                Package(path, body, 0);
                using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "cache") });
                document.ScanAhead(int.MaxValue);
                string before = Text(document);
                DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(@"\s*\n", true, false), new DocxReplaceText(@"\n", true, false)));
                TestReport.Check(outcome.Replaced == 0 && outcome.LeftOutMatches == 1 && Text(document) == before, $"{mode}, a match over a section's end, {left}: left ({outcome.Replaced} replaced, {outcome.LeftOutMatches} left)");
            }
            foreach (bool saves in new[] { true, false })
            {
                string path = Path.Combine(folder, $"sections-{mode}-{saves}.docx"), journals = Path.Combine(folder, $"sections-journals-{mode}-{saves}");
                if (Directory.Exists(journals)) Directory.Delete(journals, true);
                Package(path, string.Concat(Enumerable.Range(0, 2000).Select(i => i % 7 == 3 ? "<w:p/>" : Paragraph($"text {i}", i % 400 == 399 ? 8000 + i : 0))), 0);
                var policy = new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "cache") };
                DocxWindowedDocument document = Opened(null);
                DocxWindowedDocument Opened(DocxEditHistory? history)
                {
                    DocxWindowedDocument opened = DocxWindowedDocument.Open(path, policy);
                    if (history is not null) opened.AdoptEditHistory(history);
                    opened.ScanAhead(int.MaxValue);
                    opened.AttachJournal(journals);
                    return opened;
                }
                string before = Text(document), wrong = "";
                int replaced = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(@"(\w)\n+(\w)", true, false), new DocxReplaceText(@"$1 $2", true, false))).Replaced;
                string made = Text(document);
                Look("replaced");
                DocxEditHistory? taken = null;
                if (saves) { document.SaveEdits(); taken = document.TakeEditHistory(); } else document.FlushJournalToDisk();
                document.Dispose();
                document = Opened(taken);
                document.Undo();
                if (Text(document) != before) wrong += " undone: other text;";
                Look("undone");
                document.Redo();
                if (Text(document) != made) wrong += " redone: other text;";
                Look("redone");
                document.Dispose();
                TestReport.Check(wrong.Length == 0 && replaced > 500, $"{mode}, sections in the range of a Replace All ({replaced}), undone and redone after {(saves ? "a save" : "its journal's replay")}{wrong}");

                void Look(string what)
                {
                    if (!document.LiveIndexMatchesFreshScan(out string problem)) wrong += $" {what}: {problem};";
                    string copy = Path.Combine(folder, "sections-copy.docx");
                    File.Delete(copy);
                    document.SaveEditsAsCopy(copy);
                    if (!File.Exists(copy)) File.Copy(path, copy);
                    using DocxWindowedDocument anew = DocxWindowedDocument.Open(copy, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                    anew.ScanAhead(int.MaxValue);
                    if (!Page(document).SequenceEqual(Page(anew))) wrong += $" {what}: another page than the saved copy's;";
                }
                static string[] Page(DocxWindowedDocument of) => [.. of.RenderBlocks(0, of.BlockCount).Select(block => block.Html), .. of.SectionLayoutsForTest().Select(section => section.ToString()!)];
            }
        }
    }

    /// <summary>New text at the end of a paragraph that ends with a picture goes behind it (a picture is a character, DocxParagraphEditor.RunAtEnd), whether the paragraph's end stays, goes, or the journal makes the change again.</summary>
    private static void RunPictureAtEnd(string folder)
    {
        foreach ((string source, string with) in new[] { (@"\n+", @"x\n"), (@"\n", "x"), (@"a\n", @"b\n") })
        {
            string path = Path.Combine(folder, "picture.docx"), journals = Path.Combine(folder, "picture-journals");
            if (Directory.Exists(journals)) Directory.Delete(journals, true);
            Package(path, "<w:p><w:r><w:t>a</w:t></w:r><w:r><w:pict/></w:r></w:p><w:p><w:r><w:t>c</w:t></w:r></w:p>", 0);
            var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
            string made, again;
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
            {
                document.ScanAhead(int.MaxValue);
                document.AttachJournal(journals);
                document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(source, true, false), new DocxReplaceText(with, true, false)));
                made = document.BlockXml(0);
                document.FlushJournalToDisk();
            }
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
            {
                document.ScanAhead(int.MaxValue);
                document.AttachJournal(journals);
                again = document.BlockXml(0);
            }
            int picture = made.IndexOf("<w:pict", StringComparison.Ordinal);
            bool isBehind = source.StartsWith("a", StringComparison.Ordinal) || made.IndexOf('x', picture + 8) > 0 && made.IndexOf(">a<", StringComparison.Ordinal) >= 0;
            TestReport.Check(made == again && picture > 0 && isBehind, $"a picture at the paragraph's end, /{source}/ to '{with}': {made}{(made == again ? "" : $", made again from the journal: {again}")}");
        }
    }

    private static readonly (string Source, string With)[] Replaces =
    [
        (@"\n+", @"x\n"), (@"\n+", @"\n"), (@"\n\n", @"\n"), (@"(.)\n(.)", @"$1x\n$2"), (@"\n(?=7)", " "), (@"3\n", @"3\n\n"), (@"^\n", ""), (@"9\n\n+", "9"), (@"word\n+", @"word\n"), (@"\n", @"\n"),
        (@"5(?=\n)", @"5\nnew"), (@"\n+(\w)", @"\n$1$1"), (@"[ \n]+8", @"\n8"),
    ];

    private static void RunRandom(string folder, int documents, int seed)
    {
        int steps = 0, failures = 0, followed = DocxWindowedDocument.RunsByGroupsForTest, scans = DocxWindowedDocument.WholeRescansForTest;
        for (int n = seed; n < seed + documents && failures < 5; n++)
        {
            var random = new Random(n);
            string path = Path.Combine(folder, $"random-{n}.docx");
            Write(path, random, random.Next(3) == 0 ? 200 : 3000, plainFields: n % 3 != 0);
            var policy = new WordIndexPolicy { ForcedMode = n % 2 == 0 ? WordIndexMode.Sidecar : WordIndexMode.InMemory, CacheDirectory = Path.Combine(folder, "cache") };
            string journals = Path.Combine(folder, $"journals-{n}");
            if (Directory.Exists(journals)) Directory.Delete(journals, true);
            DocxWindowedDocument document = Opened(null, out _);
            DocxWindowedDocument Opened(DocxEditHistory? history, out DocxEditJournalState state)
            {
                DocxWindowedDocument opened = DocxWindowedDocument.Open(path, policy);
                if (history is not null) opened.AdoptEditHistory(history);
                opened.ScanAhead(int.MaxValue);
                state = opened.AttachJournal(journals);
                return opened;
            }
            var said = new StringBuilder($"document {n}:");
            bool isWhole = true, isSaved = false, isRead = false;      // (read: nothing changed since it was opened, so the index is the file's)
            // all since it was opened first can be taken back; there was a save
            string start = Text(document);
            for (int step = 0; step < 14 && failures < 5; step++)
            {
                // some are looked at only after the next: what one leaves to be read later is still to read then
                bool looks = random.Next(4) > 0, isReadNow = false;
                switch (random.Next(9))
                {
                    case 0 or 1 or 2 when document.CanUndo:
                        said.Append(" undo");
                        document.Undo();
                        break;
                    case 3 or 4 when document.CanRedo:
                        said.Append(" redo");
                        document.Redo();
                        break;
                    // the save the app makes: the steps go on over it
                    case 5 when n % 4 == 0 && (document.CanUndo || document.CanRedo):
                    {
                        said.Append(" save");
                        string now = Text(document);
                        document.SaveEdits();
                        DocxEditHistory? history = document.TakeEditHistory();
                        document.Dispose();
                        document = Opened(history, out _);
                        isSaved = isReadNow = true;
                        if (Text(document) != now) { failures++; TestReport.Check(false, $"{said}: other text after the save"); }
                        break;
                    }
                    // the program ended: its journal replayed
                    case 6 when n % 4 == 1 && (document.CanUndo || document.CanRedo):
                    {
                        said.Append(" replay");
                        string now = Text(document);
                        document.FlushJournalToDisk();
                        document.Dispose();
                        document = Opened(null, out DocxEditJournalState state);
                        isWhole &= !isSaved;
                        if (Text(document) != now) { failures++; TestReport.Check(false, $"{said}: other text after the replay ({state}): {OtherBlock(now, Text(document))}"); }
                        break;
                    }
                    default:
                        (string source, string with) = Replaces[random.Next(Replaces.Length)];
                        int first = random.Next(3) == 0 ? random.Next(document.BlockCount) : 0;
                        said.Append($" /{source}/{with}/ from {first}");
                        if (document.ApplyParagraphEdit(first, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(source, true, false), new DocxReplaceText(with, true, false))).Replaced == 0) continue;
                        break;
                }
                steps++;
                isRead = isReadNow;
                if (looks && !isRead && !document.LiveIndexMatchesFreshScan(out string problem)) { failures++; TestReport.Check(false, $"{said}: {problem}"); break; }
            }
            while (document.CanUndo) { document.Undo(); isRead = false; }
            if (isWhole && Text(document) != start || !isRead && !document.LiveIndexMatchesFreshScan(out _)) { failures++; TestReport.Check(false, $"{said}: all taken back, not as it was"); }
            document.Dispose();
        }
        TestReport.Check(failures == 0, $"{documents} random documents, {steps} steps: the index as a fresh scan's; {DocxWindowedDocument.RunsByGroupsForTest - followed} followed it by the blocks changed, "
                                        + $"{DocxWindowedDocument.WholeRescansForTest - scans} by a scan of the body");
    }

    private static string OtherBlock(string one, string other)
    {
        string[] a = one.Split('|'), b = other.Split('|');
        int at = Enumerable.Range(0, Math.Min(a.Length, b.Length)).FirstOrDefault(i => a[i] != b[i]);
        return $"{a.Length} and {b.Length} blocks, block {at}: {a[at]} and {b[at]}";
    }

    private static string Text(DocxWindowedDocument document) => string.Join("|", Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));

    /// <summary>The same 20 changes in 1,000 and in 50,000 paragraphs: the bytes scanned for the index and the pieces of its records do not follow the document's size.</summary>
    private static void RunWork(string folder)
    {
        var seen = new List<string>();
        foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
        {
            var work = new List<(int Changes, long Bytes, int Pieces, int Scans)>();
            foreach (int paragraphs in new[] { 1000, 50_000 })
            {
                string path = Path.Combine(folder, $"work-{paragraphs}.docx");
                var body = new StringBuilder();
                for (int i = 0; i < paragraphs; i++)
                    body.Append(i % 50 == 25 && i < 1000 ? "<w:p/>" : $"<w:p><w:r><w:t>{(i % 50 == 24 && i < 1000 ? "before" : $"text {i}")}</w:t></w:r></w:p>");
                Package(path, body.ToString(), 0);
                using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "cache") });
                document.ScanAhead(int.MaxValue);
                DocxWindowedDocument.VerifiesTreeBoundsForTest = false;      // (it reads what it checks)
                int scans = DocxWindowedDocument.WholeRescansForTest;
                long bytes = DocxCompactBlockTable.FedBytesForTest;
                int replaced = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(@"before\n+", true, false), new DocxReplaceText(@"after\n", true, false))).Replaced;
                document.Undo();
                document.Redo();
                work.Add((replaced, DocxCompactBlockTable.FedBytesForTest - bytes, document.CurrentIndex.Records!.PieceCount, DocxWindowedDocument.WholeRescansForTest - scans));
                DocxWindowedDocument.VerifiesTreeBoundsForTest = true;
                TestReport.Check(document.LiveIndexMatchesFreshScan(out string problem), $"{mode}, {paragraphs} paragraphs: replaced, undone, redone {problem}");
            }
            // (the bytes: the spans the changes stand in, a quarter of a megabyte each)
            TestReport.Check(work.All(w => w.Changes == 20 && w.Scans == 0) && work[0].Pieces == work[1].Pieces && work[1].Bytes <= work[0].Bytes + DocxRandomAccessIndex.AnchorSpanBytes,
                             $"{mode}, 20 changes that take a paragraph out, undone and redone, in 1,000 and 50,000 paragraphs: {string.Join(" and ", work)} (changes, bytes scanned, pieces of the records, scans of the body)");
        }
    }

    /// <summary>
    /// New text behind what stands last in a paragraph (a bookmark's end, a picture, a note's mark), in far more paragraphs than the groups a change follows one by one: each is still one paragraph with
    /// other text, so the index follows it and the body is not scanned (it was, in a book with 300 such bookmarks: undo 265 ms, not 67).
    /// </summary>
    private static void RunManyWithTextBehind(string folder)
    {
        const int Paragraphs = 600;
        foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
        {
            string path = Path.Combine(folder, "behind.docx");
            Package(path, string.Concat(Enumerable.Range(1, Paragraphs).Select(i => (i % 3) switch
            {
                0 => $"<w:p><w:bookmarkStart w:id=\"{i}\" w:name=\"m{i}\"/><w:r><w:t>text</w:t></w:r><w:bookmarkEnd w:id=\"{i}\"/></w:p><w:p/>",
                1 => "<w:p><w:r><w:t>text</w:t></w:r><w:r><w:pict/></w:r></w:p><w:p/>",
                _ => $"<w:p><w:r><w:t>text</w:t></w:r><w:r><w:footnoteReference w:id=\"{i / 3 + 1}\"/></w:r></w:p><w:p/><w:p/>",
            })) + "<w:p><w:r><w:t>end</w:t></w:r></w:p>", Paragraphs / 3);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "cache") });
            document.ScanAhead(int.MaxValue);
            string before = Text(document), wrong = "";
            int scans = DocxWindowedDocument.WholeRescansForTest;
            int replaced = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(@"\n+", true, false), new DocxReplaceText(@"x\n", true, false))).Replaced;
            string made = Text(document);
            Look("replaced", made != before && document.BlockCount == Paragraphs + 2);      // (the last paragraph and the section's end)
            document.Undo();
            Look("undone", Text(document) == before);
            document.Redo();
            Look("redone", Text(document) == made);
            scans = DocxWindowedDocument.WholeRescansForTest - scans;
            TestReport.Check(replaced == Paragraphs && scans == 0 && wrong.Length == 0, $"{mode}, new text behind a bookmark's end, a picture or a note's mark in {replaced} paragraphs, undone and redone: {scans} scans of the body{wrong}");

            void Look(string what, bool isRight)
            {
                if (!isRight) wrong += $" {what}: another text;";
                if (!document.LiveIndexMatchesFreshScan(out string problem)) wrong += $" {what}: {problem};";
            }
        }
    }

    /// <summary>
    /// The host asks for all blocks' text lengths after every edit (its scroll bar): the file's own lengths are not read for them, however the edits shifted the blocks, and each 64 blocks'
    /// share stays near what they hold, and all together it is the document's text.
    /// </summary>
    private static void RunLengthsAskedAfterEdits(string folder)
    {
        foreach (int paragraphs in new[] { 1000, 20000 })
        {
            string path = Path.Combine(folder, $"lengths-{paragraphs}.docx");
            var random = new Random(paragraphs);
            Package(path, string.Concat(Enumerable.Range(0, paragraphs).Select(i => i % 5 == 4 ? "<w:p/>" : $"<w:p><w:r><w:t>{new string('a', random.Next(1, 200))}</w:t></w:r></w:p>")), 0);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(folder, "cache") });
            document.ScanAhead(int.MaxValue);
            string wrong = "";
            long read = 0;
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(0, 1, 0, ["x", "y"]));
            Look("a paragraph more");
            document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(@"\n+", true, false), new DocxReplaceText(@"x\n", true, false)));
            Look("replaced");
            document.Undo();
            Look("undone");
            document.Redo();
            Look("redone");
            TestReport.Check(read == 0 && wrong.Length == 0, $"{paragraphs} paragraphs, all text lengths asked after four edits: {read} groups of lengths read from the file{wrong}");

            void Look(string what)
            {
                long before = Docx.DocxRecordPrefix.OverSpans.GroupReadsForTest;
                int[] told = document.EstimatedTextLengths();
                read += Docx.DocxRecordPrefix.OverSpans.GroupReadsForTest - before;
                // (64 blocks here have about 5,100 characters)
                int[] exact = Enumerable.Range(0, document.BlockCount).Select(block => TextOf(document.BlockXml(block))).ToArray();
                for (int first = 0; first < told.Length; first += 64)
                    if (Math.Abs(told.Skip(first).Take(64).Sum(one => (long)one) - exact.Skip(first).Take(64).Sum(one => (long)one)) is var off and > 1500)
                    { wrong += $" {what}: the 64 blocks from {first} off by {off};"; break; }
                long all = told.Sum(one => (long)one), are = exact.Sum(one => (long)one);
                if (Math.Abs(all - are) > told.Length + 2 * 64 * 202) wrong += $" {what}: {all} characters in all, there are {are};";
            }
        }
        static int TextOf(string xml) => System.Text.RegularExpressions.Regex.Replace(xml, "<[^>]*>", "").Length;
    }

    private static void Write(string path, Random random, int paragraphs, bool plainFields)
    {
        var body = new StringBuilder();
        int notes = 0, ids = 0;
        bool isFieldOpen = false;
        for (int i = 0; i < paragraphs; i++)
        {
            int kind = random.Next(60);
            string properties = random.Next(8) switch
            {
                0 => "<w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>",
                1 or 2 => $"<w:pPr><w:numPr><w:ilvl w:val=\"{random.Next(2)}\"/><w:numId w:val=\"{1 + random.Next(2)}\"/></w:numPr></w:pPr>",
                3 => "<w:pPr><w:pStyle w:val=\"Numbered\"/></w:pPr>",
                _ => "",
            };
            // (a long one: more bytes in a span, so more spans)
            string text = $"<w:r><w:rPr><w:rStyle w:val=\"{new string('S', random.Next(30) == 0 ? 9000 : 60)}\"/></w:rPr><w:t xml:space=\"preserve\">{(random.Next(4) == 0 ? "a &amp; word" : $"\u05D0\u05D1 {random.Next(100)}")}</w:t></w:r>";
            string Field(string code) => $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
            if (random.Next(4) == 0) { body.Append($"<w:p>{properties}</w:p>"); continue; }
            switch (kind)
            {
                case 0: body.Append($"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p>{properties}{text}</w:p><w:p/></w:tc></w:tr></w:tbl>"); break;
                case 1: body.Append($"<w:p>{properties}{text}<w:r><w:footnoteReference w:id=\"{++notes}\"/></w:r></w:p>"); break;
                case 2: body.Append($"<w:p>{properties}<w:bookmarkStart w:id=\"{++ids}\" w:name=\"m{ids}\"/>{text}<w:bookmarkEnd w:id=\"{ids}\"/></w:p>"); break;
                case 3: body.Append($"<w:p>{properties}{text}{Field("SEQ Figure")}</w:p>"); break;
                case 4: body.Append($"<w:p>{properties}{Field("PAGE")}{text}</w:p>"); break;
                case 5: body.Append($"<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"{8000 + i}\" w:h=\"12000\"/></w:sectPr></w:pPr>{text}</w:p>"); break;
                case 6: body.Append($"<w:p>{properties}<w:r><w:lastRenderedPageBreak/></w:r>{text}</w:p>"); break;
                case 7 when !plainFields && !isFieldOpen && i < paragraphs - 10:
                    body.Append($"<w:p>{text}<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r></w:p>");
                    isFieldOpen = true;
                    break;
                case 8 or 9 or 10 or 11 when isFieldOpen:
                    body.Append($"<w:p>{text}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
                    isFieldOpen = false;
                    break;
                // texts that are not the paragraph's own
                case 12: body.Append($"<w:p>{properties}<w:ins w:id=\"{++ids}\" w:author=\"x\">{text}</w:ins>{(random.Next(2) == 0 ? text : "")}</w:p>"); break;
                case 13: body.Append($"<w:p>{properties}{text}<w:r><w:pict><w:txbxContent><w:p>{text}</w:p></w:txbxContent></w:pict></w:r></w:p>"); break;
                case 14: body.Append($"<w:p>{properties}<w:hyperlink w:anchor=\"m1\">{text}</w:hyperlink></w:p>"); break;
                default: body.Append($"<w:p>{properties}{text}</w:p>"); break;
            }
        }
        if (isFieldOpen) body.Append("<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
        Package(path, body.ToString(), notes);
    }

    private static void Package(string path, string body, int notes)
    {
        File.Delete(path);
        using ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Entry(string name, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name, CompressionLevel.Fastest).Open(), new UTF8Encoding(false));
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + text);
        }
        const string Type = "application/vnd.openxmlformats-officedocument.wordprocessingml.", Relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        string[] parts = ["styles", "numbering", "footnotes"];
        Entry("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
            + $"<Override PartName=\"/word/document.xml\" ContentType=\"{Type}document.main+xml\"/>{string.Concat(parts.Select(part => $"<Override PartName=\"/word/{part}.xml\" ContentType=\"{Type}{part}+xml\"/>"))}</Types>");
        Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"r1\" Type=\"{Relation}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + string.Concat(parts.Select((part, i) => $"<Relationship Id=\"r{i + 1}\" Type=\"{Relation}{part}\" Target=\"{part}.xml\"/>")) + "</Relationships>");
        Entry("word/styles.xml", $"<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Numbered\"><w:name w:val=\"Numbered\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style></w:styles>");
        string Level(int level) => $"<w:lvl w:ilvl=\"{level}\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"{(level == 0 ? "%1." : "%1.%2")}\"/></w:lvl>";
        Entry("word/numbering.xml", $"<w:numbering {W}>{string.Concat(Enumerable.Range(0, 2).Select(list => $"<w:abstractNum w:abstractNumId=\"{list}\">{Level(0)}{Level(1)}</w:abstractNum>"))}"
            + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"1\"/></w:num></w:numbering>");
        Entry("word/footnotes.xml", $"<w:footnotes {W}>{string.Concat(Enumerable.Range(1, notes).Select(note => $"<w:footnote w:id=\"{note}\"><w:p><w:r><w:t>note {note}</w:t></w:r></w:p></w:footnote>"))}</w:footnotes>");
        Entry("word/document.xml", $"<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w=\"12000\" w:h=\"15000\"/></w:sectPr></w:body></w:document>");
    }
}
