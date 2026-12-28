using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The notebook's find by an expression, and what a match becomes ($1, \u, preserve case): VS Code's results (its own code was run for them:
/// textModelSearch.ts, replacePattern.ts, search.ts), but for the words, the soft hyphens and the empty paragraphs, which are LibreOffice's; and
/// Replace All in one step makes the bytes the same changes make when listed first, its undo and the journal's replay too.
/// </summary>
internal static class DocxExpressionFindTest
{
    private static string Found(string source, string text, bool matchCase = true, bool wholeWord = false, int[]? marks = null, int from = 0, int to = int.MaxValue, bool seesLines = false)
    {
        DocxBlockMatches found = new DocxExpressionFind(source, matchCase, wholeWord).Matches(text.AsSpan(), marks, from, to, seesLines, null);
        return string.Join(" ", Enumerable.Range(0, found.Count).Select(i => $"{found.Starts![i]},{found.Lengths![i]}"));
    }

    private static string Replaced(DocxTextFind find, DocxReplaceText with, string text)
    {
        DocxBlockMatches found = find.Matches(text.AsSpan(), null, 0, int.MaxValue, false, with);
        for (int i = found.Count - 1; i >= 0; i--)
            text = text.Substring(0, found.Starts![i]) + (found.Texts?[i] ?? with.Fixed) + text.Substring(found.Starts[i] + (found.Lengths?[i] ?? find.Length));
        return text;
    }

    public static void Run()
    {
        TestReport.Step("Docx find / replace by an expression");
        foreach ((string source, string with, string text, string expected) in new[]
        {
            (@"(\w+) (\w+)", "$2 $1", "one two", "two one"), ("(a)(b)", "$12", "ab", "a2"), ("(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)", "$10", "abcdefghij", "j"), ("a", "[$1]", "xa", "x[$1]"),
            ("a", "[$&]", "a", "[a]"), ("a", "[$0]", "a", "[a]"), ("a", "$$1", "a", "$1"), ("(?<n>a)", "$<n>", "a", "$<n>"), ("(a)|(b)", "[$1$2]", "ab", "[a][b]"),
            (@"(\w+)", @"\u\L$1", "ABC", "Abc"), (@"(\w+)", @"\u\u$1", "abc", "ABc"), (@"(\w+)", @"\U$1\E-$1", "ab", @"AB\E-ab"), (@"(\w+) (\w+)", @"\U$1 $2", "ab cd", "AB cd"),
            ("(.+)", @"\U$1", "stra\u00DFe", "STRASSE"), ("a", @"x\ty", "a", "x\ty"), ("a", @"\\n", "a", @"\n"), ("x*", "-", "axb", "-a--b-"), ("(?<=a)a", "b", "aaa", "abb"),
        })
        {
            string made = Replaced(new DocxExpressionFind(source, true, false), new DocxReplaceText(with, true, false), text);
            TestReport.Check(made == expected, $"/{source}/ -> {with} on '{text}': '{made}'");
        }
        foreach ((string query, string with, string text, string expected) in new[]
        {
            ("word", "other", "word Word WORD wORD", "other Other OTHER other"), ("foo-bar", "new-thing", "Foo-Bar FOO-BAR Foo-bar", "New-Thing NEW-THING New-thing"),
            ("foo-bar", "newthing", "Foo-Bar", "Newthing"), ("\u05D0\u05D1", "abc", "\u05D0\u05D1", "ABC"), ("12", "abc", "12", "ABC"),
        })
        {
            var kept = new DocxReplaceText(with, false, true);
            string plain = Replaced(new DocxPlainFind(query, false, false), kept, text), expression = Replaced(new DocxExpressionFind(query, false, false), new DocxReplaceText(with, true, true), text);
            TestReport.Check(plain == expected && expression == expected, $"'{query}' -> '{with}', its case kept: '{plain}', by an expression '{expression}'");
        }

        // the words: a Hebrew abbreviation is one (LibreOffice's), its quote ASCII's or gershayim
        TestReport.Check(Found(@"\b\u05E2\b", "\u05E2\"\u05D0 \u05E2 \u05E2\u05F4\u05D0") == "4,1", "a letter of an abbreviation is no word");
        TestReport.Check(Found(@"\b\w+\b", "\u05E9\u05B7\u05C1\u05D1\u05EA ab") == "0,5 6,2", "a vowel point belongs to its word");
        TestReport.Check(Found(@"\w+", "k\u0903 \u200Ca\u200D \u0488 \u2160") == "0,2 3,3 7,1 9,1" && Found(@"\W+", "k\u0903 \u200Ca\u200D \u0488 \u2160\u200B") == "2,1 6,1 8,1 10,1", "spacing and enclosing marks, the joiners and letter numbers are of a word");
        TestReport.Check(Found(@"\u05E8'\b", "\u05E8' x") == "0,2" && Found(@"\b\u05E8\b", "\u05E8' x") == "", "a geresh ends its word");
        // the lines, an empty paragraph, a soft hyphen, a note's mark, a part of a paragraph
        TestReport.Check(Found("^", "a\nb") == "0,0 2,0" && Found("$", "a\u0007b") == "1,0 3,0" && Found(@"\s+", "a \n b") == "1,1 3,1", "line by line");
        TestReport.Check(Found("x*", "") == "" && Found("^$", "") == "0,0" && Found("^", "") == "0,0" && Found("$", "") == "0,0" && Found("^$", "a\u0007\u0007b") == "2,0" && Found("x*", "\u0007") == "", "an empty paragraph: by ^, $ and ^$ only");
        TestReport.Check(Found("ab", "a\u00ADb ab") == "0,3 4,2" && Found("b", "a\u00ADb") == "2,1" && Found(@"a\xADb", "a\u00ADb ab") == "0,3" && Found(@"a\u{0AD}b", "a\u00ADb ab") == "0,3" && Found(@"a\u{000ad}b", "a\u00ADb ab") == "0,3" && Found(@"\bab\b", "a\u00ADb") == "0,3", "a soft hyphen is passed over unless asked for");
        DocxBlockMatches soft = new DocxPlainFind("ab", true, true).Matches("ab xab a\u00ADb".AsSpan(), null, 0, int.MaxValue, false, null);
        TestReport.Check(soft.Starts!.SequenceEqual([0, 7]) && soft.Lengths!.SequenceEqual([2, 3]) && new DocxPlainFind("\u00AD", true, false).Matches("a\u00ADb".AsSpan(), null, 0, int.MaxValue, false, null).Starts!.SequenceEqual([1]), "by a plain text too");
        TestReport.Check(Found("ab", "abab", marks: [1, 1]) == "2,2" && Found("a.*b", "ab ab", marks: [2, 2]) == "0,5" && Found("a.b", "ab", marks: [1, 1]) == "0,2", "a note's mark is a character: a match runs over it");
        TestReport.Check(Found(".", "ab", marks: [1, 1]) == "0,1 1,1" && Found("x*", "ab", marks: [1, 1]) == "0,0 1,0 2,0" && Found("^a", "a", marks: [0, 0]) == "" && Found("a*", "ab", marks: [1, 2]) == "0,1 1,0 2,0", "the mark alone is no match; a custom mark is text");
        TestReport.Check(Found("ab", "a\u00ADb", marks: [3, 3]) == "0,3" && Found("a.b", "a\u00ADb", marks: [1, 1]) == "0,3", "a mark and a soft hyphen in one text");
        TestReport.Check(Found("^b", "ab", from: 1) == "1,1" && Found("^b", "ab", from: 1, seesLines: true) == "" && Found("a$", "ab", to: 1) == "0,1" && Found("a$", "ab", to: 1, seesLines: true) == "", "a part of a line, alone or in its line");
        TestReport.Check(Found("ab", "ab abc", wholeWord: true) == "0,2" && Found("K", "k\u212A", matchCase: false) == "0,1 1,1", "whole words; the case aside");
        RunWholeWordChecks();
        RunCaseFile("find-cases.txt", 1400, 10);
        RunCaseFile("find-property-cases.txt", 850, -1);

        RunJoinedChecks();

        static DocxEditRefusal? Refusal(Action work) { try { work(); return null; } catch (DocxEditRefusedException refused) { return refused.Reason; } }
        TestReport.Check(new[] { @"\p{L}", @"(a\n)+", @"a[^b]*\n", "(a*)*", "\u03C3" }.All(source => Refusal(() => new DocxExpressionFind(source, source != "\u03C3", false)) == DocxEditRefusal.FindNotRead), "what is left to the page is told");

        string folder = Path.Combine(TestReport.OutputDirectory, "replace-expression");
        Directory.CreateDirectory(folder);
        RunLandmarkCheck();
        RunStopCheck(Path.Combine(folder, "stopped.docx"), Refusal);
        RunEndlessCheck(Path.Combine(folder, "endless.docx"), Path.Combine(folder, "endless-journals"), Refusal);
        RunLeftBehindCheck(Path.Combine(folder, "left-behind.docx"));
        RunNoteChecks(Path.Combine(folder, "notes.docx"), Path.Combine(folder, "notes-journals"));
        RunFieldChecks(Path.Combine(folder, "fields.docx"), Path.Combine(folder, "fields-journals"), Refusal);
        RunCorpusChecks(folder);
        RunJoinedDocumentChecks(folder);
        RunLineEndChecks(folder);
    }

    /// <summary>--replace-line-ends: Replace All over paragraphs' ends on small documents only (seconds); a part of <see cref="Run"/>.</summary>
    public static void RunLineEndChecks(string? folder = null)
    {
        folder ??= Path.Combine(TestReport.OutputDirectory, "replace-line-ends");
        Directory.CreateDirectory(folder);
        RunSectionBreakChecks(folder);
        RunParagraphEndChecks(folder);
        RunOverEndsChecks(folder);
        RunAsLibreOfficeChecks(folder);
        RunInsideBlockChecks(folder);
        RunJoinedPartChecks(folder);
        RunSearchedOnceCheck(folder);
    }

    /// <summary>
    /// A find and a Replace All, also after one was taken back, read the body's bytes and ask the index about no block: an answer from it has all parts of the body scanned first whose list items an edit
    /// changed. (The body's section, its last block, was asked about each time: a book's second Replace All took up to a third longer than the first.)
    /// </summary>
    private static void RunAskedOfIndexCheck()
    {
        string body = string.Concat(Enumerable.Range(0, 3000).Select(i => $"<w:p><w:r><w:t>words of paragraph {i}</w:t></w:r></w:p><w:p/>{(i % 500 == 7 ? "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>words</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" : "")}"))
            + "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:sectPrChange w:id=\"1\" w:author=\"A\"><w:sectPr/></w:sectPrChange></w:sectPr>";
        string path = DocxFormatEditTest.WritePackage("asked-of-index.docx", "", body);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "asked-of-index") });
        document.ScanAhead(int.MaxValue);
        var asked = new List<int>();
        foreach (var (find, with) in new[] { (@"\n+", @"x\n"), (@"\n+", @"x\n"), ("words", "letters"), ("words", "letters") })
        {
            int before = DocxWindowedDocument.AskedOfIndexForTest;
            document.FindPlain(new DocxExpressionFind(find, true, false), 0, 0, document.BlockCount - 1, int.MaxValue, int.MaxValue, int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(find, true, false), new DocxReplaceText(with, true, false)));
            asked.Add(DocxWindowedDocument.AskedOfIndexForTest - before);
            document.Undo();
        }
        TestReport.Check(asked.Max() == 0, $"Find and Replace All, the second time after an undo: the index is asked about no block (blocks asked about, each time: {string.Join(", ", asked)}, of {document.BlockCount})");
    }

    /// <summary>
    /// Groups of paragraphs made ahead, several in a task: how many tasks that takes, that one that is refused is told as itself and the document stays as it was, and that the run's memory is given back:
    /// after five Replace All and undo no more is held than after two.
    /// </summary>
    private static void RunMadeTogetherChecks()
    {
        static string P(int i) => $"<w:p><w:r><w:t>words of paragraph {i} {new string((char)('a' + i % 20), 200)}</w:t></w:r></w:p>";
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "made-together") };
        DocxParagraphReplacePlain All(DocxWindowedDocument document) =>
            new(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(@"(\S)\n(w)", true, false), new DocxReplaceText(@"$1 more\nnew $2", true, false));

        string path = DocxFormatEditTest.WritePackage("made-together.docx", "", string.Concat(Enumerable.Range(0, 20_000).Select(i => P(i) + (i % 2 == 1 ? "<w:p/>" : ""))));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            var held = new List<long>();
            int tasks = DocxWindowedDocument.MakingTasksForTest, replaced = 0;
            for (int round = 0; round < 5; round++)
            {
                replaced = document.ApplyParagraphEdit(0, All(document)).Replaced;
                if (round == 0) tasks = DocxWindowedDocument.MakingTasksForTest - tasks;
                document.Undo();
                held.Add(GC.GetTotalMemory(forceFullCollection: true) >> 10);
            }
            TestReport.Check(replaced == 10_000 && tasks is > 0 and < 1000, $"{replaced} groups of paragraphs made in {tasks} tasks");
            // (a run's new paragraphs are 5,400 KB. The second holds one more than the first: the redo step its change cleared, kept till the next one, DocxLiveBody._clearedRedo)
            TestReport.Check(held.Skip(2).Max() < held[1] + 4096, $"memory held after each Replace All and its undo, KB: {string.Join(", ", held)}");
        }

        path = DocxFormatEditTest.WritePackage("made-together-refused.docx", "", string.Concat(Enumerable.Range(0, 400).Select(i => P(i) + (i % 2 == 1 ? "<w:p/>" : ""))));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            string before = string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml)), told = "nothing refused";
            // two of them end in an error: the first is told, as itself
            DocxWindowedDocument.MakingForTest = block => { if (block is 450 or 453) throw new DocxEditRefusedException("not this one", block: block); };
            try { document.ApplyParagraphEdit(0, All(document)); }
            catch (DocxEditRefusedException exception) { told = $"{exception.Block}: {exception.Message}"; }
            finally { DocxWindowedDocument.MakingForTest = null; }
            TestReport.Check(told.StartsWith("450:") && string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml)) == before, $"one group of many refused: {told}");
        }
    }

    /// <summary>
    /// Matches from each paragraph into the next, in batches of ten: the next batch is made again only up to where the matches are the same as from its own start. The matches and the bytes are those of
    /// one batch over all. In between, paragraphs of one letter, where the matches from the two starts differ for a while.
    /// </summary>
    private static void RunSearchedOnceCheck(string folder)
    {
        RunAskedOfIndexCheck();
        RunMadeTogetherChecks();
        string path = Path.Combine(folder, "searched-once.docx");
        DocxFindReplaceTest.WritePackage(path, string.Concat(Enumerable.Range(0, 400).Select(i => $"<w:p><w:r><w:t>{(i % 10 is 9 or 0 or 1 && i % 40 > 20 ? "a" : $"text {i}")}</w:t></w:r></w:p>")));
        foreach ((string source, string with, bool keepsCase, int most) in new[]
        {
            (@"(.)\n(.)", @"$1x\n$2", false, 100), (@"\n\w", "-", false, 100), (@"(?<=\n)(.)", "$1$1", false, 0), (@"(\w)\n(\w)", @"\u$1\n\U$2", false, 100), (@"\d\nT", @"ab\ncd", true, 100), (@"T 1\d*9\nTEXT", "abc", true, 20),
            // empty matches, beside others and alone; a look behind over the end
            (@"\n?", "-", false, 400), (@"(?=\n)", "$0x", false, 400), (@"\n|(?<=\n)", @"y\n", false, 400), (@"(?<=a\n)a*\n?", @"$0b", false, 400),
        })
        {
            (string Text, int Replaced, int Again) Made(int? size)
            {
                DocxWindowedDocument.SearchPieceBlocksForTest = size;
                try
                {
                    using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                    document.ScanAhead(int.MaxValue);
                    int before = DocxWindowedDocument.MadeAgainForTest;
                    int replaced = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(source, !keepsCase, false), new DocxReplaceText(with, true, keepsCase))).Replaced;
                    return (string.Join("|", Enumerable.Range(0, document.BlockCount).Select(document.BlockXml)), replaced, DocxWindowedDocument.MadeAgainForTest - before);
                }
                finally { DocxWindowedDocument.SearchPieceBlocksForTest = null; }
            }
            var once = Made(null);
            foreach (int size in new[] { 1, 3, 10 })
            {
                var parted = Made(size);
                TestReport.Check(once.Replaced > 0 && once.Text == parted.Text && once.Replaced == parted.Replaced && (size < 10 || parted.Again <= most), $"/{source}/ to '{with}' in batches of {size}: {parted.Replaced} replaced ({once.Replaced} in one), {(once.Text == parted.Text ? "the same bytes" : "OTHER BYTES")}, {parted.Again} of 400 paragraphs made again");
            }
        }
    }

    /// <summary>
    /// --replace-expression-time &lt;a big .docx&gt; &lt;expression&gt; &lt;new text&gt; ...: the first find of all, and Replace All (taken back each time), in ms, six times each on the open document.
    /// For a comparison on one machine; the numbers that count are GitHub's.
    /// </summary>
    public static void RunTimes(string path, string[] cases)
    {
        DocxWindowedDocument.VerifiesTreeBoundsForTest = false;      // as in the app: the checks read every block again
        // as a book just opened: opened again for each round
        bool isFresh = Environment.GetEnvironmentVariable("KH_REPLACE_FRESH") == "1";
        // what each command allocates, what is held after it, and how often the whole body was scanned for the index (its times are then not the commands' own)
        bool tellsMemory = Environment.GetEnvironmentVariable("KH_REPLACE_MEMORY") == "1";
        DocxWindowedDocument document = Open();
        DocxWindowedDocument Open()
        {
            DocxWindowedDocument opened = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "replace-each-time") });
            opened.ScanAhead(int.MaxValue);
            return opened;
        }
        for (int i = 0; i + 1 < cases.Length; i += 2)
        {
            var find = new DocxExpressionFind(cases[i], true, false);
            var times = new List<string>();
            int found = 0, replaced = 0;
            for (int round = 0; round < (tellsMemory ? 10 : 6); round++)
            {
                if (isFresh) { document.Dispose(); document = Open(); }
                long allocated = 0, held = 0;
                int scans = 0;
                TimeSpan paused = default;
                Tell("-");
                var watch = System.Diagnostics.Stopwatch.StartNew();
                found = document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue).Places.Length / 2;
                double finding = watch.Elapsed.TotalMilliseconds;
                watch.Restart();
                replaced = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, find, new DocxReplaceText(cases[i + 1], true, false))).Replaced;
                double replacing = watch.Elapsed.TotalMilliseconds;
                if (Environment.GetEnvironmentVariable("KH_EDIT_TIMINGS") == "1") Console.WriteLine($"      {document.LastEditStages}");
                Tell("find and Replace All");
                watch.Restart();
                document.Undo();
                double undoing = watch.Elapsed.TotalMilliseconds;
                Tell("undo");
                watch.Restart();
                document.Redo();
                times.Add($"{finding:0}/{replacing:0}/{undoing:0}/{watch.Elapsed.TotalMilliseconds:0}");
                Tell("redo");
                document.Undo();

                void Tell(string? what)
                {
                    if (!tellsMemory) return;
                    long made = GC.GetTotalAllocatedBytes(true) - allocated;
                    double pauses = (GC.GetTotalPauseDuration() - paused).TotalMilliseconds;
                    long now = GC.GetTotalMemory(true);
                    if (what is not null) Console.WriteLine($"      {what}: {made / 1048576.0:0.0} MB allocated, {pauses:0} ms of pauses, {(now - held) / 1048576.0:+0.0;-0.0} MB held (now {now / 1048576.0:0.0}), {DocxWindowedDocument.WholeRescansForTest - scans} scans of the body");
                    (allocated, held, scans, paused) = (GC.GetTotalAllocatedBytes(true), now, DocxWindowedDocument.WholeRescansForTest, GC.GetTotalPauseDuration());
                }
            }
            Console.WriteLine($"   /{cases[i]}/ -> {cases[i + 1]}: {found} found, {replaced} replaced; find/Replace All/undo/redo ms: {string.Join(" ", times)}");
        }
        document.Dispose();
    }

    /// <summary>
    /// --typing-time &lt;a big .docx&gt;: letters typed one at a time and an Enter after each 50, in the middle of the book, as opened and again after a Replace All over the whole of it:
    /// ms a key (median, 99 of 100, longest) and the collector's pauses. For a comparison on one machine; the numbers that count are GitHub's.
    /// </summary>
    public static void RunTypingTimes(string path)
    {
        DocxWindowedDocument.VerifiesTreeBoundsForTest = false;
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "replace-each-time") });
        document.ScanAhead(int.MaxValue);
        Type("warming up", 2000);
        Type("the book as opened", 10000);
        document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind("\\n+", true, false), new DocxReplaceText("א\\n", true, false)));
        Type("after a Replace All", 10000);

        void Type(string what, int keys)
        {
            int block = document.BlockCount / 2, offset = 0;
            List<double> letters = [], enters = [];
            GC.Collect();
            int[] collected = [GC.CollectionCount(0), GC.CollectionCount(1), GC.CollectionCount(2)];
            TimeSpan paused = GC.GetTotalPauseDuration();
            for (int key = 1; key <= keys; key++)
            {
                bool isEnter = key % 50 == 0;
                long start = System.Diagnostics.Stopwatch.GetTimestamp();
                document.ApplyParagraphEdit(block, isEnter ? new DocxParagraphReplaceRange(offset, block, offset, ["", ""]) : new DocxParagraphReplaceText(offset, 0, "ש"));
                (isEnter ? enters : letters).Add(System.Diagnostics.Stopwatch.GetElapsedTime(start).TotalMilliseconds);
                (block, offset) = isEnter ? (block + 1, 0) : (block, offset + 1);
            }
            TimeSpan pauses = GC.GetTotalPauseDuration() - paused;
            Console.WriteLine($"   {what}: a letter {Of(letters)}, an Enter {Of(enters)} ms; pauses {pauses.TotalMilliseconds:0.0} ms, collections {GC.CollectionCount(0) - collected[0]}/{GC.CollectionCount(1) - collected[1]}/{GC.CollectionCount(2) - collected[2]}");
            static string Of(List<double> times) { times.Sort(); return $"{times[times.Count / 2]:0.000} / {times[times.Count * 99 / 100]:0.000} / {times[^1]:0.0}"; }
        }
    }

    /// <summary>Where places are in the whole text, its blocks joined with line ends, once the changes are made in it: one character after the other, nothing known of blocks.</summary>
    /// <remarks>A content control beside a paragraph's end that goes becomes one in the paragraph's text, and has no place in the text then: nor has what was in it, and what came into it.</remarks>
    private static int[] KeptAsText(DocxFindBlock[] blocks, DocxTextChange[] changes, int[] places)
    {
        bool IsJoined(int block) => blocks[block].Edges.HasFlag(DocxFindEdges.Marks) && changes.Any(change => change.Block < change.EndBlock && change.Text.IndexOf('\n') < 0 && (change.Block == block || change.EndBlock == block));
        bool[] isInText = Enumerable.Range(0, blocks.Length).Select(IsJoined).ToArray();
        // by characters: which of the old ones are gone, or in such a control, and what stands before each now
        var starts = new int[blocks.Length + 1];
        for (int i = 0; i < blocks.Length; i++) starts[i + 1] = starts[i] + (blocks[i].Text?.Length ?? 0) + 1;
        var hidden = new bool[starts[blocks.Length] + 1];
        for (int i = 0; i < blocks.Length; i++) if (isInText[i]) for (int at = starts[i]; at < starts[i + 1] - 1; at++) hidden[at] = true;
        int Shown(int from, int to) => Enumerable.Range(from, to - from).Count(at => !hidden[at]);
        return Enumerable.Range(0, places.Length / 2).Select(i =>
        {
            int place = starts[places[2 * i]] + places[2 * i + 1], moved = 0, passed = 0;
            foreach (DocxTextChange change in changes)
            {
                int start = starts[change.Block] + change.Offset, end = starts[change.EndBlock] + change.EndOffset;
                if (start > place || (start == place && end > start)) break;
                // the text of a match that begins in the control and not with all of it is in it
                bool isAllOfIt = change.EndBlock > change.Block && change.Offset == 0, isIn = isInText[change.Block] && !isAllOfIt && (change.EndBlock == change.Block || hidden[start]);
                moved += Shown(passed, start) + (isIn ? 0 : change.Text.Length);
                passed = end;
                if (place < end) return moved;
            }
            return moved + Shown(passed, place);
        }).ToArray();
    }

    /// <summary>
    /// Whose properties the paragraphs have after a Replace All over their ends, each with an indent of its own: a new end and what follows it as real Word answered (word-replace-paragraph-ends-probe.ps1,
    /// 2026-12-27; Word finds the document's last mark too, which is no line end here). Where paragraphs become one, LibreOffice's join (sw_JoinText): the first one's; Word's answer is beside it.
    /// </summary>
    private static void RunParagraphEndChecks(string folder)
    {
        string path = Path.Combine(folder, "paragraph-ends.docx");
        string[] texts = ["one", "two", "", "four", "", "", "seven", "eight", "nine"];
        const string Same = "{10}one|{20}two|{30}|{40}four|{50}|{60}|{70}seven|{80}eight|{90}nine";
        DocxFindReplaceTest.WritePackage(path, string.Concat(texts.Select((text, i) => $"<w:p><w:pPr><w:ind w:left=\"{200 * (i + 1)}\"/></w:pPr>{(text.Length > 0 ? $"<w:r><w:t>{text}</w:t></w:r>" : "")}</w:p>")));
        foreach ((string source, string with, string expected, string? inWord) in new[]
        {
            (@"\n", @"\n", Same, null), (@"\n", @"x\n", "{10}onex|{20}twox|{30}x|{40}fourx|{50}x|{60}x|{70}sevenx|{80}eightx|{90}nine", null),
            (@"\n", @"\nx", "{10}one|{20}xtwo|{30}x|{40}xfour|{50}x|{60}x|{70}xseven|{80}xeight|{90}xnine", null),
            (@"\n\n", @"\n", "{10}one|{20}two|{40}four|{60}|{70}seven|{80}eight|{90}nine", null), (@"\n{2,}", @"\n", "{10}one|{20}two|{40}four|{70}seven|{80}eight|{90}nine", null),
            (@"\n\n", @"\n\n", "{10}one|{20}two|{20}|{40}four|{40}|{60}|{70}seven|{80}eight|{90}nine", null), (@"e\n", @"e\n", Same, null),
            (@"e\n", @"\n", "{10}on|{20}two|{30}|{40}four|{50}|{60}|{70}seven|{80}eight|{90}nine", null), (@"two\n", @"\n", "{10}one|{20}|{30}|{40}four|{50}|{60}|{70}seven|{80}eight|{90}nine", null),
            (@"two\n", "", "{10}one|{20}|{40}four|{50}|{60}|{70}seven|{80}eight|{90}nine", "{30}"), (@"\nfour", @"\nfour", Same, null),
            (@"o\n", @"o\n\n", "{10}one|{20}two|{20}|{30}|{40}four|{50}|{60}|{70}seven|{80}eight|{90}nine", null),
            (@"o\n", "o", "{10}one|{20}two|{40}four|{50}|{60}|{70}seven|{80}eight|{90}nine", "{30}two"), (@"\n", " ", "{10}one two  four   seven eight nine", "{90}"),
            (@"\nfour", "", "{10}one|{20}two|{30}|{50}|{60}|{70}seven|{80}eight|{90}nine", "{40}"),
        })
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(int.MaxValue);
            string[] xml = Enumerable.Range(0, document.BlockCount).Select(document.BlockXml).ToArray();
            document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(source, true, false), new DocxReplaceText(with, true, false)));
            string now = string.Join("|", document.FindTexts(0, 99).Texts.Take(document.BlockCount).Select((text, i) => (text, xml: document.BlockXml(i))).Where(block => block.xml.StartsWith("<w:p", StringComparison.Ordinal))
                .Select(block => $"{{{int.Parse(System.Text.RegularExpressions.Regex.Match(block.xml, "w:left=\"(\\d+)\"").Groups[1].Value) / 20}}}{block.text}"));
            bool isUntouched = expected != Same || source.StartsWith(@"\n", StringComparison.Ordinal) && source.Length > 2 || Enumerable.Range(0, document.BlockCount).All(i => document.BlockXml(i) == xml[i]);
            TestReport.Check(now == expected && isUntouched, $"/{source}/ to '{with}': {now}{(now == expected ? "" : $", not {expected}")}{(isUntouched ? "" : ", not the same bytes")}{(inWord is null ? "" : $" (in Word {inWord})")}");
        }
    }

    /// <summary>
    /// Paragraphs joined by a Replace All: white space the new text puts at a text's end is kept in the file (xml:space, ECMA-376 Part 1 17.3.3.31), once; and the document is the same whatever the size
    /// of the batches, of which many wait while the paragraphs before them are made.
    /// </summary>
    private static void RunJoinedPartChecks(string folder)
    {
        string path = Path.Combine(folder, "joined-parts.docx");
        string[] heads = ["", "<w:pPr/>", "<w:pPr><w:jc w:val=\"center\"/></w:pPr>", "<w:pPr><w:rPr><w:b/></w:rPr></w:pPr>"];
        string[] runs = ["<w:r><w:t>one</w:t></w:r>", "<w:r><w:t xml:space=\"preserve\"> two </w:t></w:r>", "", "<w:r><w:rPr><w:i/></w:rPr><w:t>a &amp; b</w:t></w:r><w:r><w:t>c</w:t></w:r>", "<w:r><w:t>\u05d0\u05d1</w:t></w:r>"];
        const int Count = 230;
        string Body(int i) => $"<w:p>{heads[i % heads.Length]}{runs[i % runs.Length]}{(i % 23 == 22 ? "<w:r><w:t>stop</w:t></w:r>" : "")}</w:p>";
        DocxFindReplaceTest.WritePackage(path, string.Concat(Enumerable.Range(0, Count).Select(Body)));
        foreach ((string source, string with) in new[] { (@"\n", " abc "), (@"(?<!stop)\n", " "), (@"\n+", "\\n "), (@"(.)\n(.)", "$1$2") })
        {
            string? first = null;
            bool isSame = true, isKept = true;
            foreach (int? size in new int?[] { null, 1, 2, 7 })
            {
                DocxWindowedDocument.SearchPieceBlocksForTest = size;
                try
                {
                    using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                    document.ScanAhead(int.MaxValue);
                    string All() => string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
                    string before = All();
                    document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(source, true, false), new DocxReplaceText(with, true, false)));
                    string made = All();
                    isSame &= made != before && made == (first ??= made);
                    foreach (System.Text.RegularExpressions.Match text in System.Text.RegularExpressions.Regex.Matches(made, "<w:t([^>]*)>([^<]*)</w:t>"))
                    {
                        int spaces = System.Text.RegularExpressions.Regex.Matches(text.Groups[1].Value, "xml:space").Count;
                        isKept &= spaces <= 1 && (spaces == 1 || text.Groups[2].Value.Trim() == text.Groups[2].Value);
                    }
                    document.Undo();
                    isSame &= All() == before;
                }
                finally { DocxWindowedDocument.SearchPieceBlocksForTest = null; }
            }
            TestReport.Check(isSame, $"/{source}/ to '{with}': one document whatever the batches' size, and undone as before");
            TestReport.Check(isKept, $"/{source}/ to '{with}': white space at a text's end is kept in the file");
        }
        // a text put in at a paragraph's end leaves the paragraph's own last letter in its run, by a Replace All and by its journal, in one pass and block by block
        const string Own = "\u05d2 \u05d3";
        DocxFindReplaceTest.WritePackage(path, string.Concat(Enumerable.Repeat($"<w:p><w:r><w:t xml:space=\"preserve\">{Own}</w:t></w:r></w:p>", 4)));
        int usual = DocxWindowedDocument.ManyChanges;
        foreach (string with in new[] { "x", "\u05d4", " ", "1" })
        {
            var made = new List<string>();
            foreach (int many in new[] { 0, 1, int.MaxValue })
            {
                using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                document.ScanAhead(int.MaxValue);
                try
                {
                    if (many > 0) DocxWindowedDocument.ManyChanges = many;
                    document.ApplyParagraphEdit(0, many == 0 ? new DocxParagraphReplacePlain(0, 3, int.MaxValue, new DocxExpressionFind(@"\n", true, false), new DocxReplaceText(with + "\\n", true, false))
                                                             : new DocxParagraphReplaceEach(3, [.. Enumerable.Range(0, 3).Select(i => new DocxTextChange(i, Own.Length, i + 1, 0, with + "\n"))]));
                }
                finally { DocxWindowedDocument.ManyChanges = usual; }
                made.Add(string.Concat(Enumerable.Range(0, 4).Select(document.BlockXml)));
            }
            TestReport.Check(made.Distinct().Count() == 1 && System.Text.RegularExpressions.Regex.Matches(made[0], ">" + Own).Count == 4, $"'{with}' put in at a paragraph's end: its own letters stay in their run, however it is made");
        }
    }

    /// <summary>
    /// A Replace All over the ends of paragraphs inside one block, a table's cells or a content control: what lies between two paragraphs stays where it was in the text (LibreOffice: ndtxt.cxx
    /// SwTextNode::JoinNext, its bookmarks are places in it), the break of a section stays, a field goes with its text, and the block is read once, however many matches it has.
    /// </summary>
    private static void RunInsideBlockChecks(string folder)
    {
        string path = Path.Combine(folder, "inside-block.docx");
        static string Paragraph(string text, string before = "", string after = "", string properties = "") => $"<w:p>{properties}{before}{(text.Length > 0 ? $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>" : "")}{after}</w:p>";
        static string Control(string content) => $"<w:sdt><w:sdtPr><w:id w:val=\"7\"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>";
        static string Cell(string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc>";
        static string Table(string rows) => $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>{rows}</w:tbl>";
        const string Start = "<w:bookmarkStart w:id=\"1\" w:name=\"m\"/>", End = "<w:bookmarkEnd w:id=\"1\"/>", Section = "<w:pPr><w:sectPr><w:pgSz w:w=\"8000\" w:h=\"12000\"/></w:sectPr></w:pPr>";
        const string Field = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        (string Text, string Xml, DocxEditOutcome Outcome, long Read) Made(string body, string source, string with)
        {
            DocxFindReplaceTest.WritePackage(path, Paragraph("start") + body + Paragraph("end"));
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(int.MaxValue);
            string before = document.BlockXml(1);
            var find = new DocxExpressionFind(source, true, false);
            document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue);
            long read = DocxTableText.CharactersReadForTest;
            DocxEditOutcome outcome = document.ApplyParagraphEdit(1, new DocxParagraphReplacePlain(0, 1, int.MaxValue, find, new DocxReplaceText(with, true, false)));
            read = DocxTableText.CharactersReadForTest - read;
            (string text, string xml) = (document.FindTexts(1, 1).Texts[0] ?? "", document.BlockXml(1));
            if (xml != before) document.Undo();
            TestReport.Check(document.BlockXml(1) == before, $"/{source}/ to '{with}' inside a block, undone: as before");
            return (text.Replace('\r', '/').Replace('\x07', '#'), xml, outcome, read);
        }
        foreach (bool isTable in new[] { false, true })
        {
            string Block(string paragraphs) => isTable ? Table($"<w:tr>{Cell(paragraphs)}</w:tr>") : Control(paragraphs);
            string where = isTable ? "a cell" : "a content control";
            var marks = Made(Block(Paragraph("ab") + Start + Paragraph("cd", after: End) + Paragraph("ef")), @"\n", " ");
            string order = string.Concat(System.Text.RegularExpressions.Regex.Matches(marks.Xml, "bookmarkStart|bookmarkEnd|(?<=<w:t[^>]*>)[^<]+").Cast<System.Text.RegularExpressions.Match>().Select(match => match.Value));
            TestReport.Check(marks.Text.TrimEnd('#') == "ab cd ef" && order == "ab bookmarkStartcdbookmarkEnd ef", $"paragraphs of {where} joined, a bookmark between them: {marks.Text}, {order}");
            var kept = Made(Block(Paragraph("ab") + Start + Paragraph("cd", after: End) + Paragraph("ef")), "b\\n", "x\\n");
            TestReport.Check(kept.Text.TrimEnd('#') == "ax/cd/ef" && kept.Xml.IndexOf(Start, StringComparison.Ordinal) < kept.Xml.IndexOf("cd", StringComparison.Ordinal), $"a new end put in {where}, a bookmark after it: {kept.Text}");
            var field = Made(Block(Paragraph("ab") + Paragraph("", after: Field) + Paragraph("ef")), @"(.*)\n", "");
            TestReport.Check(field.Text.TrimEnd('#') == "ef" && field.Outcome.Replaced == 2, $"a paragraph of {where} that is a field alone, matched whole: {field.Text}, {field.Outcome.Replaced} replaced");
        }
        var section = Made(Control(Paragraph("ab") + Paragraph("cd", properties: Section) + Paragraph("ef")), @"\n", " ");
        TestReport.Check(section.Text == "ab cd/ef" && section.Outcome is { Replaced: 1, LeftOutMatches: 1 } && section.Xml.Contains("sectPr"), $"a section that ends in a content control: {section.Text}, {section.Outcome.Replaced} replaced, {section.Outcome.LeftOutMatches} left out");
        // a paragraph without text that holds a mark: the end of the match before comes in at its start, the next one begins at its end
        var mark = Made(Table($"<w:tr>{Cell(Paragraph("") + Control(Paragraph("", after: "<w:r><w:commentReference w:id=\"4\"/></w:r>") + "<w:sdt/>" + Paragraph("cd")))}</w:tr>"), @"\n", @"y\nz");
        TestReport.Check(mark.Text == "y/zy/zcd" && mark.Outcome.Replaced == 2 && mark.Xml.Contains("commentReference"), $"new text at both ends of a paragraph that is a mark alone: {mark.Text}, {mark.Outcome.Replaced} replaced; {mark.Xml}");
        // over the end of the paragraph that ends one, from a control on: left as anywhere else
        DocxFindReplaceTest.WritePackage(path, Control(Paragraph("ab")) + Paragraph("", properties: Section) + Paragraph("ef"));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            string All() => string.Join("|", Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
            string before = All();
            DocxEditOutcome beside = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(@"\n\n", true, false), new DocxReplaceText(@"\n", true, false)));
            TestReport.Check(All() == before && beside is { Replaced: 0, LeftOutMatches: 1 }, $"a match from a control's end over a section's: {beside.Replaced} replaced, {beside.LeftOutMatches} left out, {(All() == before ? "as before" : All())}");
        }
        var cells = Made(Table($"<w:tr>{Cell(Paragraph("a") + Paragraph("b"))}{Cell(Paragraph("c") + Paragraph("d"))}</w:tr>"), @"b\nc\n", "X");
        TestReport.Check(cells.Text.TrimEnd('#') == "a/b#c/d" && cells.Outcome is { Replaced: 0, LeftOutMatches: 0 }, $"from one cell to the next no match goes: {cells.Text}");
        foreach (bool isTable in new[] { false, true })
        {
            string Sized(int count) => isTable ? Table(string.Concat(Enumerable.Range(0, count).Select(i => $"<w:tr>{Cell(Paragraph("ab") + Paragraph("cd"))}</w:tr>"))) : Control(string.Concat(Enumerable.Range(0, count).Select(i => Paragraph("abcd"))));
            var small = Made(Sized(100), @"\n", " ");
            var large = Made(Sized(400), @"\n", " ");
            TestReport.Check(small.Outcome.Replaced > 90 && large.Outcome.Replaced > 390 && large.Read <= 4.2 * small.Read,
                             $"{(isTable ? "a table" : "a content control")} of 100 and of 400 {(isTable ? "rows" : "paragraphs")}: {small.Outcome.Replaced} and {large.Outcome.Replaced} replaced, {small.Read:N0} and {large.Read:N0} characters read");
        }
        // in the body: a field that is all of its paragraph, matched with the paragraph's end
        DocxFindReplaceTest.WritePackage(path, Paragraph("ab") + Paragraph("", after: Field) + Paragraph("ef"));
        using DocxWindowedDocument body = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        body.ScanAhead(int.MaxValue);
        int replaced = body.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 2, int.MaxValue, new DocxExpressionFind(@"(.*)\n", true, false), new DocxReplaceText("", true, false))).Replaced;
        TestReport.Check(replaced == 2 && body.FindTexts(0, 1).Texts[0] == "ef", $"a paragraph that is a field alone, matched whole: {replaced} replaced, {body.FindTexts(0, 1).Texts[0]}");
    }

    /// <summary>
    /// Whose properties and whose look paragraphs joined have, beside what LibreOffice 24.2 made of the same (python3 with its API, 2026-12-28; the functions: <c>ReplaceInParagraphs</c>). Each paragraph
    /// has an indent and a size of its own: {n} the n-th one's properties, [text n] text in the n-th one's size.
    /// </summary>
    private static void RunAsLibreOfficeChecks(string folder)
    {
        string path = Path.Combine(folder, "as-libreoffice.docx");
        const string Picture = "<w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"9525\" cy=\"9525\"/><wp:docPr id=\"1\" name=\"p\"/></wp:inline></w:drawing>";
        static string Size(int i) => $"<w:rPr><w:sz w:val=\"{20 + 2 * i}\"/></w:rPr>";
        // (* in a text: a picture in the line)
        string Body(string[] texts) => string.Concat(texts.Select((text, i) => $"<w:p><w:pPr><w:ind w:left=\"{i + 1}\"/>{Size(i + 1)}</w:pPr>"
            + string.Concat(System.Text.RegularExpressions.Regex.Split(text, @"(\*)").Where(part => part.Length > 0).Select(part => $"<w:r>{Size(i + 1)}{(part == "*" ? Picture : $"<w:t>{part}</w:t>")}</w:r>")) + "</w:p>"));
        string Made(string[] texts, Action<DocxWindowedDocument> edit)
        {
            DocxFindReplaceTest.WritePackage(path, Body(texts));
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(int.MaxValue);
            edit(document);
            return string.Join("|", Enumerable.Range(0, document.BlockCount).Select(document.BlockXml).Where(xml => xml.StartsWith("<w:p", StringComparison.Ordinal)).Select(xml =>
            {
                string shown = "{" + System.Text.RegularExpressions.Regex.Match(xml, "w:left=\"(\\d+)\"").Groups[1].Value + "}", size = "";
                foreach (System.Text.RegularExpressions.Match run in System.Text.RegularExpressions.Regex.Matches(xml, "<w:r>(?:<w:rPr><w:sz w:val=\"(\\d+)\"/></w:rPr>)?(.*?)</w:r>"))
                {
                    string text = System.Text.RegularExpressions.Regex.Replace(run.Groups[2].Value.Replace(Picture, "*"), "<[^>]*>", "");
                    if (text.Length == 0) continue;
                    string own = run.Groups[1].Success ? ((int.Parse(run.Groups[1].Value) - 20) / 2).ToString() : "none";
                    shown = own == size ? shown.Substring(0, shown.Length - 2 - size.Length) + text + " " + own + "]" : shown + "[" + text + " " + own + "]";
                    size = own;
                }
                return shown;
            }));
        }
        var wrong = new List<string>();
        int count = 0;
        // Replace All of every paragraph's end
        foreach ((string texts, string with, string expected) in new[]
        {
            ("a,b", "", "{1}[a 1][b 2]"), ("a,b", "X", "{1}[aX 1][b 2]"), ("a,,b", "", "{1}[a 1][b 3]"), ("a,,b", "X", "{1}[aXX 1][b 3]"), ("a,,,b", "X", "{1}[aXXX 1][b 4]"),
            (",b", "", "{2}[b 2]"), (",b", "X", "{2}[X 1][b 2]"), (",,b", "", "{3}[b 3]"), (",,b", "X", "{1}[XX 1][b 3]"), (",,,b,c", "", "{4}[b 4][c 5]"), (",,,b,c", "X", "{1}[XXX 1][bX 4][c 5]"),
            ("a,", "", "{1}[a 1]"), ("a,", "X", "{1}[aX 1]"), ("a,,", "X", "{1}[aXX 1]"), (",,", "", "{1}"), (",,", "X", "{1}[XX 1]"),
            ("a*,b", "X", "{1}[a*X 1][b 2]"), ("*,b", "X", "{1}[*X 1][b 2]"), ("a,*,b", "X", "{1}[aX 1][*X 2][b 3]"), ("a,b*,,*", "X", "{1}[aX 1][b*XX 2][* 4]"),
        })
        {
            count++;
            string made = Made(texts.Split(','), document => document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxExpressionFind(@"\n", true, false), new DocxReplaceText(with, true, false))));
            if (made != expected) wrong.Add($"'{texts}' to '{with}': {made}, not {expected}");
        }
        // one match over two paragraphs, or three: from the first one's start or later, to the last one's start, inside it, or its end
        foreach (string[] texts in new[] { new[] { "one", "two" }, new[] { "one", "mid", "two" } })
            foreach (int from in new[] { 0, 1, 3 })
                foreach (int to in new[] { 0, 1, 3 })
                    foreach (string with in new[] { "", "X" })
                    {
                        count++;
                        int owner = from == 0 && to < 3 ? texts.Length : 1;
                        string made = Made(texts, document => document.ApplyParagraphEdit(0, new DocxParagraphReplaceEach(texts.Length - 1, [new DocxTextChange(0, from, texts.Length - 1, to, with)])));
                        string plain = System.Text.RegularExpressions.Regex.Replace(made, @"\[(\w*) \d\]", "$1"), expected = $"{{{owner}}}{"one".Substring(0, from)}{with}{"two".Substring(to)}";
                        if (plain != expected) wrong.Add($"{string.Join("|", texts)} from {from} to {to} made '{with}': {made}, not {expected}");
                    }
        TestReport.Check(wrong.Count == 0, $"joined paragraphs have the properties and looks LibreOffice gives them: {count} cases{(wrong.Count > 0 ? "; " + string.Join("; ", wrong) : "")}");
    }

    /// <summary>
    /// What stands at or over a paragraph's end when it is replaced: the documents, and the answers beside ours, are real Word's (word-replace-over-ends-probe.ps1, 2026-12-27; its bodies, and -ControlsOnly).
    /// Written short: a paragraph {its indent, or its mark's change}, [a control], bookmarks &lt;name name&gt;, comments (c c), i/d a tracked insertion or deletion, F a field's part, N a note.
    /// No answer beside ours: the same, but that Word gives a joined paragraph the last one's properties, and that its ^p finds the document's last end too.
    /// </summary>
    private static void RunOverEndsChecks(string folder)
    {
        string path = Path.Combine(folder, "over-ends.docx");
        static string R(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
        static string P(string content, string properties = "") => $"<w:p>{(properties.Length > 0 ? $"<w:pPr>{properties}</w:pPr>" : "")}{content}</w:p>";
        static string Indent(int left) => $"<w:ind w:left=\"{left}\"/>";
        static string Control(string content, int id = 77, string more = "") => $"<w:sdt><w:sdtPr><w:id w:val=\"{id}\"/>{more}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>";
        static string Cell(string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc>";
        static string Table(params string[] cells) => $"<w:tbl><w:tblPr/><w:tblGrid>{string.Concat(cells.Select(_ => "<w:gridCol w:w=\"4000\"/>"))}</w:tblGrid><w:tr>{string.Concat(cells.Select(Cell))}</w:tr></w:tbl>";
        const string By = "w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"", Start = "<w:bookmarkStart w:id=\"9\" w:name=\"m\"/>", End = "<w:bookmarkEnd w:id=\"9\"/>", Note = "<w:r><w:footnoteReference w:id=\"1\"/></w:r>",
            CommentStart = "<w:commentRangeStart w:id=\"0\"/>", CommentEnd = "<w:commentRangeEnd w:id=\"0\"/>", Comment = "<w:r><w:commentReference w:id=\"0\"/></w:r>",
            Line = "<w:r><w:br/></w:r>", Page = "<w:r><w:br w:type=\"page\"/></w:r>", Column = "<w:r><w:br w:clear=\"all\" w:type='column' /></w:r>",
            Field = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> QUOTE \"a\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", FieldEnd = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        string Marked(string kind) => $"<w:rPr><w:{kind} w:id=\"51\" {By}/></w:rPr>";
        string one = P(R("one"), Indent(200)), two = P(R("two"), Indent(400)), three = P(R("three")), four = P(R("four"), Indent(800));
        var cases = new List<(string Name, string Body, string Source, string With, string Expected, string Counts, string? InWord)>
        {
            ("nothing", one + two + three, @"one\ntwo", "X", "{200}X|three", "1/1/0", "{400}X|three"),
            ("nothing", one + two + three, @"\n", " ", "{200}one two three", "2/2/0", null),
            // Word keeps the last one's in all twelve (probe -PropertiesOnly, 2026-12-28); LibreOffice, and ours: RunAsLibreOfficeChecks
            ("whose properties", one + two + three, @"one\n", "", "{400}two|three", "1/1/0", null),
            ("whose properties", one + two + three, @"one\n", "X", "{400}Xtwo|three", "1/1/0", null),
            ("whose properties", one + two + three, @"one\nt", "", "{400}wo|three", "1/1/0", null),
            ("whose properties", one + two + three, @"one\nt", "X", "{400}Xwo|three", "1/1/0", null),
            ("whose properties", one + two + three, @"one\ntwo", "", "{200}|three", "1/1/0", "{400}|three"),
            ("whose properties", one + two + three, @"ne\n", "", "{200}otwo|three", "1/1/0", "{400}otwo|three"),
            ("whose properties", one + two + three, @"ne\n", "X", "{200}oXtwo|three", "1/1/0", "{400}oXtwo|three"),
            ("whose properties", one + two + three, @"ne\nt", "", "{200}owo|three", "1/1/0", "{400}owo|three"),
            ("whose properties", one + two + three, @"ne\nt", "X", "{200}oXwo|three", "1/1/0", "{400}oXwo|three"),
            ("whose properties", one + two + three, @"ne\ntwo", "", "{200}o|three", "1/1/0", "{400}o|three"),
            ("whose properties", one + two + three, @"ne\ntwo", "X", "{200}oX|three", "1/1/0", "{400}oX|three"),
            ("a note at the first one's end", P(R("one") + Note) + two + three, @"one\ntwo", "X", "oneN|{400}two|three", "0/0/0", null),
            ("a note at the first one's end", P(R("one") + Note) + two + three, @"\n", " ", "oneN two three", "2/2/0", null),
            ("a note at the second one's start", one + P(Note + R("two")) + three, @"one\ntwo", "X", "{200}one|Ntwo|three", "0/0/0", null),
            ("a note at the second one's start", one + P(Note + R("two")) + three, @"\n", " ", "{200}one Ntwo three", "2/2/0", null),
            ("a bookmark over both", P(Start + R("one")) + P(R("two") + End) + three, @"one\ntwo", "X", "<X>|three", "1/1/0", "X|three"),
            ("a bookmark over both", P(Start + R("one")) + P(R("two") + End) + three, @"\n", " ", "<one two> three", "2/2/0", null),
            ("a bookmark from inside to inside", P(R("o") + Start + R("ne")) + P(R("t") + End + R("wo")) + three, @"one\ntwo", "X", "X<>|three", "1/1/0", "X|three"),
            ("a bookmark from inside to inside", P(R("o") + Start + R("ne")) + P(R("t") + End + R("wo")) + three, @"\n", " ", "o<ne t>wo three", "2/2/0", null),
            ("a bookmark at the first one's end", P(R("one") + Start + End) + two + three, @"one\ntwo", "X", "X<>|three", "1/1/0", "X|three"),
            ("a bookmark at the first one's end", P(R("one") + Start + End) + two + three, @"\n", " ", "one<> two three", "2/2/0", null),
            ("a bookmark's end between the paragraphs", P(Start + R("one"), Indent(200)) + End + two + three, @"one\ntwo", "X", "{200}<X>|three", "1/1/0", "X|three"),
            ("a bookmark's end between the paragraphs", P(Start + R("one"), Indent(200)) + End + two + three, @"\n", " ", "{200}<one >two three", "2/2/0", null),
            ("a comment over both", P(CommentStart + R("one")) + P(R("two") + CommentEnd + Comment) + three, @"one\ntwo", "X", "(cXc)C|three", "1/1/0", "X(cc)C|three"),
            ("a comment over both", P(CommentStart + R("one")) + P(R("two") + CommentEnd + Comment) + three, @"\n", " ", "(cone twoc)C three", "2/2/0", null),
            ("a comment's end between the paragraphs", P(CommentStart + R("one")) + CommentEnd + P(Comment + R("two")) + three, @"one\ntwo", "X", "(cXc)C|three", "1/1/0", "as it was"),
            ("a comment's end between the paragraphs", P(CommentStart + R("one")) + CommentEnd + P(Comment + R("two")) + three, @"\n", " ", "(cone c)Ctwo three", "2/2/0", null),
            ("a field over both", P(Field + R("one")) + P(R("two") + FieldEnd) + three, @"one\ntwo", "X", "FFone|twoF|three", "0/0/0", "FFXF|three"),
            ("a field over both", P(Field + R("one")) + P(R("two") + FieldEnd) + three, @"\n", " ", "FFone|twoF|three", "0/0/0", "FFone twoF three "),
            ("a link at the first one's end", P(R("o") + "<w:hyperlink w:anchor=\"n\">" + R("ne") + "</w:hyperlink>") + two + three, @"one\ntwo", "X", "X|three", "1/1/0", "as it was"),
            ("a link at the first one's end", P(R("o") + "<w:hyperlink w:anchor=\"n\">" + R("ne") + "</w:hyperlink>") + two + three, @"\n", " ", "o_ne_ two three", "2/2/0", null),
            ("a link at the second one's start", one + P("<w:hyperlink w:anchor=\"n\">" + R("tw") + "</w:hyperlink>" + R("o")) + three, @"one\ntwo", "X", "{200}X|three", "1/1/0", "as it was"),
            ("a link at the second one's start", one + P("<w:hyperlink w:anchor=\"n\">" + R("tw") + "</w:hyperlink>" + R("o")) + three, @"\n", " ", "{200}one _tw_o three", "2/2/0", null),
            ("the first mark inserted", P(R("one"), Marked("ins")) + two + three, @"one\ntwo", "X", "X|three", "1/1/0", null),
            ("the first mark inserted", P(R("one"), Marked("ins")) + two + three, @"\n", " ", "one two three", "2/2/0", null),
            ("the second mark inserted", one + P(R("two"), Marked("ins")) + three, @"one\ntwo", "X", "{200}{i}X|three", "1/1/0", null),
            ("the second mark inserted", one + P(R("two"), Marked("ins")) + three, @"\n", " ", "{200}one two three", "2/2/0", null),
            ("the first mark deleted", P(R("one"), Marked("del")) + two + three, @"one\ntwo", "X", "X|three", "1/1/0", null),
            ("the first mark deleted", P(R("one"), Marked("del")) + two + three, @"\n", " ", "one two three", "2/2/0", null),
            ("the second mark deleted", one + P(R("two"), Marked("del")) + three, @"one\ntwo", "X", "{200}{d}X|three", "1/1/0", null),
            ("the second mark deleted", one + P(R("two"), Marked("del")) + three, @"\n", " ", "{200}one two three", "2/2/0", null),
            ("the first one's end inserted", P(R("o") + $"<w:ins w:id=\"52\" {By}>{R("ne")}</w:ins>") + two + three, @"one\ntwo", "X", "oi(ne)|{400}two|three", "0/0/0", "X|three"),
            ("the first one's end inserted", P(R("o") + $"<w:ins w:id=\"52\" {By}>{R("ne")}</w:ins>") + two + three, @"\n", " ", "oi(ne) two three", "2/2/0", null),
            ("the second one's start deleted", one + P($"<w:del w:id=\"53\" {By}><w:r><w:delText>gone</w:delText></w:r></w:del>" + R("two")) + three, @"one\ntwo", "X", "{200}Xd(gone)|three", "1/1/0", "as it was"),
            ("the second one's start deleted", one + P($"<w:del w:id=\"53\" {By}><w:r><w:delText>gone</w:delText></w:r></w:del>" + R("two")) + three, @"\n", " ", "{200}one d(gone)two three", "2/2/0", null),
            ("properties changed, the first", P(R("one"), Indent(200) + $"<w:pPrChange w:id=\"54\" {By}><w:pPr/></w:pPrChange>") + two + three, @"one\ntwo", "X", "{200}{was}X|three", "1/1/0", "{400}X|three"),
            ("properties changed, the first", P(R("one"), Indent(200) + $"<w:pPrChange w:id=\"54\" {By}><w:pPr/></w:pPrChange>") + two + three, @"\n", " ", "{200}{was}one two three", "2/2/0", "one two three "),
            ("properties changed, the second", one + P(R("two"), Indent(400) + $"<w:pPrChange w:id=\"54\" {By}><w:pPr/></w:pPrChange>") + three, @"one\ntwo", "X", "{200}X|three", "1/1/0", "{400}{was}X|three"),
            ("properties changed, the second", one + P(R("two"), Indent(400) + $"<w:pPrChange w:id=\"54\" {By}><w:pPr/></w:pPrChange>") + three, @"\n", " ", "{200}one two three", "2/2/0", null),
            ("list numbers, the first", P(R("one"), "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>") + two + three, @"one\ntwo", "X", "{list}X|three", "1/1/0", "X|three"),
            ("list numbers, the first", P(R("one"), "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>") + two + three, @"\n", " ", "{list}one two three", "2/2/0", "one two three "),
            ("list numbers, the second", one + P(R("two"), "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>") + three, @"one\ntwo", "X", "{200}X|three", "1/1/0", "{list}X|three"),
            ("list numbers, the second", one + P(R("two"), "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>") + three, @"\n", " ", "{200}one two three", "2/2/0", null),
            ("a control round the first", Control(one) + two + three, @"one\ntwo", "X", "{200}X|three", "1/1/0", "as it was"),
            ("a control round the first", Control(one) + two + three, @"\n", " ", "{200}[one] two three", "2/2/0", null),
            ("a control round the second", one + Control(two) + three, @"one\ntwo", "X", "{200}X|three", "1/1/0", "as it was"),
            ("a control round the second", one + Control(two) + three, @"\n", " ", "{200}one [two] three", "2/2/0", null),
            ("a control round both", Control(one + two) + three, @"one\ntwo", "X", "[{200}X]|three", "1/1/0", null),
            ("a control round both", Control(one + two) + three, @"\n", " ", "{200}[one two] three", "2/2/0", null),
            ("a control in the text at the first one's end", P(R("o") + Control(R("ne"))) + two + three, @"one\ntwo", "X", "o[ne]|{400}two|three", "0/0/0", null),
            ("a control in the text at the first one's end", P(R("o") + Control(R("ne"))) + two + three, @"\n", " ", "o[ne] two three", "2/2/0", null),
            ("nothing in the first but a bookmark", P(Start + End) + two + three, @"one\ntwo", "X", "<>|{400}two|three", "0/0/0", null),
            ("nothing in the first but a bookmark", P(Start + End) + two + three, @"\n", " ", "{400}<> two three", "2/2/0", null),
            ("nothing in the second but a bookmark", one + P(Start + End) + three, @"one\ntwo", "X", "{200}one|<>|three", "0/0/0", null),
            ("nothing in the second but a bookmark", one + P(Start + End) + three, @"\n", " ", "{200}one <> three", "2/2/0", null),
            ("two in a control, joined before", one + Control(two + three) + four, @"e\n", "X", "{200}one|[{400}two|three]|{800}four", "2/0/2", "{400}onX|[{400}two|three]|{800}four"),
            ("two in a control, joined after", one + Control(two + four) + three, @"r\n", "X", "{200}one|[{400}two|{800}four]|three", "1/0/1", "as it was"),
            ("two in a control, all joined", one + Control(two + three) + four, @"\n", " ", "{200}one [two three] four", "3/3/0", "{400}one                  |[{400}two|three]|{800}four"),
            ("two in a control, joined inside", one + Control(two + four) + three, @"o\n", "X", "{200}one|[{400}twXfour]|three", "1/1/0", "one|[{800}twXfour]|three"),
            ("a control of its own beside another", one + Control(two) + Control(four, 79) + three, @"o\n", "X", "{200}one|{400}[twX][four]|three", "1/1/0", "as it was"),
            ("a control of its own beside another", one + Control(two) + Control(four, 79) + three, @"\n", " ", "{200}one [two] [four] three", "3/3/0", null),
            ("a control in a control", one + Control(Control(two, 79) + four) + three, @"e\n", "X", "{200}one|[[{400}two]|{800}four]|three", "1/0/1", "{400}onX|[[{400}two]|{800}four]|three"),
            ("a control in a control", one + Control(Control(two, 79) + four) + three, @"\n", " ", "{200}one [[two] four] three", "3/3/0", null),
            ("a control in a control, both ends", one + Control(Control(two, 79)) + three, @"\n", " ", "{200}one [[two]] three", "2/2/0", null),
            ("a locked control among others", one + two + Control(three + four, 78, "<w:lock w:val=\"sdtContentLocked\"/>") + P(R("five")) + P(R("six")), @"\n", " ", "{200}one two|[three|{800}four]|five six", "5/2/3", null),
            ("a locked control among others", one + two + Control(three + four, 78, "<w:lock w:val=\"sdtContentLocked\"/>") + P(R("five")) + P(R("six")), @"e\n|o\nt|r\nf|e\ns", "X", "{200}onXtwo|[three|{800}four]|fivXsix", "5/2/3", null),
            ("a locked control", one + Control(two, 78, "<w:lock w:val=\"sdtContentLocked\"/>") + three, @"\n", " ", "{200}one [two] three", "2/2/0", null),
            ("a control with a table at its start", one + Control(Table(P(R("in")), P(R("x"))) + two) + three, @"\n", " ", "{200}one|[#in#x|{400}two]|three", "1/0/1", "one|[#in#x|two]| three"),
            ("a control in a cell", Table(one + Control(two) + three, P(R("x"))) + four, @"\n", " ", "#{200}one [two] three#x|{800}four", "2/2/0", "#one [two] three#x|{800}four "),
            ("a control in a cell, in the middle", Table(one + Control(two + four) + three, P(R("x"))) + four, @"e\n", "X", "#{200}one|[{400}two|{800}four]|three#x|{800}four", "1/0/1", "#{400}onX|[{400}two|{800}four]|three#x|{800}four"),
            ("an empty control", one + Control(P("")) + three, @"\n", " ", "{200}one [] three", "2/2/0", null),
            ("an empty control", one + Control(P("")) + three, @"\n+", " ", "{200}one three", "1/1/0", null),
            ("an empty control", one + Control(P("")) + three, @"\n{2}", "", "{200}onethree", "1/1/0", null),
            // (a control need have neither properties nor content: ECMA-376 CT_SdtBlock)
            ("a control without properties", one + "<w:sdt><w:sdtContent>" + two + three + "</w:sdtContent></w:sdt>" + four, @"e\n", "X", "{200}one|[{400}two|three]|{800}four", "2/0/2", null),
            ("a control without properties", one + "<w:sdt><w:sdtContent>" + two + three + "</w:sdtContent></w:sdt>" + four, @"\n", " ", "{200}one [two three] four", "3/3/0", null),
            ("a control without properties in a cell", Table(one + "<w:sdt><w:sdtContent>" + two + four + "</w:sdtContent></w:sdt>" + three, P(R("x"))) + four, @"e\n", "X", "#{200}one|[{400}two|{800}four]|three#x|{800}four", "1/0/1", null),
            ("a control with nothing in it, in another", one + Control("<w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>" + two) + three + four, @"\n", " ", "{200}one|[[]|{400}two]|three four", "3/1/2", null),
            ("a control with nothing in it, in another", one + Control(two + "<w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>") + three + four, @"o\nt|e\nf", "X", "{200}one|[{400}two|[]]|threXour", "2/1/1", null),
            ("a control with nothing in it, between two", Control(one + "<w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>" + two) + three + four, @"\n", " ", "[{200}one []two]|three four", "3/2/1", null),
            ("a new end before a control", one + Control(two) + three, @"e\n", @"e\nx\n", "{200}one|{200}x|[{400}two]|three", "1/1/0", null),
            ("a new end before a control", one + Control(two) + three, @"one\n", "", "{400}[two]|three", "1/1/0", null),
            ("a new end before a control", one + Control(two) + three, @"\n", @"\n", "{200}one|[{400}two]|three", "2/2/0", null),
            ("a control matched whole", one + Control(two + four) + three, @"one\ntwo\nfour\nthree", "X", "{200}X", "1/1/0", null),
            ("a control matched whole", one + Control(two + four) + three, @"two\nfour", "X", "{200}one|[{400}X]|three", "1/1/0", null),
            ("a control matched whole", one + Control(two + four) + three, @"two\nfour\n", "", "{200}one|three", "1/1/0", null),
            ("a table after", one + two + Table(P(R("in")) + P(R("b")), P(R("x"))) + three, @"\n", " ", "{200}one two#in b#x|three", "2/2/0", null),
            ("a table after", one + two + Table(P(R("in")) + P(R("b")), P(R("x"))) + three, @"o\n", "X", "{200}one|{400}two#in|b#x|three", "0/0/0", null),
            // not asked of Word
            ("a text put in at the end, an insertion before it", P(R("o") + $"<w:ins w:id=\"52\" {By}>{R("ne")}</w:ins>") + two + three, "$", "x", "oi(ne)x|{400}twox|threex", "3/3/0", null),
            ("a text put in at the end, an insertion before it", P(R("o") + $"<w:ins w:id=\"52\" {By}>{R("ne")}</w:ins>") + two + three, @"\n", @"x\n", "oi(ne)x|{400}twox|three", "2/2/0", null),
            ("a text put in at the end, an insertion before it", P(R("o") + $"<w:ins w:id=\"52\" {By}>{R("ne")}</w:ins>") + two + three, @"\n", @"x\nyy\nz", "oi(ne)x|yy|{400}ztwox|{400}yy|zthree", "2/2/0", null),
            ("a text put in at the end, a control before it", P(R("a") + Control(R("b"))) + two, @"a\n|\n", "x", "x[b]two", "1/1/0", null),
            ("a text put in at an inserted end", P(R("o") + $"<w:ins w:id=\"52\" {By}>{R("ne")}</w:ins>", Marked("ins")) + two, "$", @"x\ny", "oi(ne)x|{i}y|{400}twox|{400}y", "2/2/0", null),
            ("a line end put in over a control's end", Control(one + P("")) + P(R(" ")) + two, @"\s*\n", @"x\n", "{200}[onex]|{400}two", "1/1/0", null),
            ("a line end put in over a control's end, blank paragraphs behind it", Control(two) + P("") + P("") + three, @"\n", @"x\ny", "[{400}twox]|yx|yx|ythree", "3/3/0", null),
            ("a line end put in in a control and at its end", Control(P(R("a c"))) + two, @"\s|\n", @"x\n", "[ax|cx]|{400}two", "2/2/0", null),
            ("a line end put in in a control and over its end", Control(P(R("a c"))) + two, @" |\nt", @"x\ny", "[ax|ycx]|{400}ywo", "2/2/0", null),
            ("a line end put in in a control and over its end", Control(one + two) + three, @"\nt|o\nt", @"x\ny", "[{200}onex|{400}ywx]|yhree", "2/2/0", null),
            ("a line break in a control replaced by a paragraph's end, its end joined", Control(P("<w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r>") + P("")) + P(R(" ")) + two, @"\s*\n", @"x\n", "[ax|b|]| |{400}two", "2/1/1", null),
            ("a bookmark's end behind a section's", P(Start + R("one"), Indent(200) + "<w:sectPr/>") + End + two + three, @"\n", " ", "{200}<one>|{400}two three", "2/1/1", null),
            ("a blank paragraph before a table", one + P("") + Table(P(R("in")), P(R("x"))) + three, @"\n", " ", "{200}one #in#x|three", "1/1/0", "one #{400}two#x|three "),
            ("a blank paragraph before a table", one + P("") + Table(P(R("in")), P(R("x"))) + three, @"\n+", " ", "{200}one #in#x|three", "1/1/0", null),
            ("a blank paragraph before a table", one + P("") + Table(P(R("in")), P(R("x"))) + three, @"\n{2}", " ", "{200}one|#in#x|three", "0/0/0", null),
            // a match that takes a page or column break is none (Word: its ^p -> _ then ^l -> _ where both are asked)
            ("breaks in the text", P(R("one") + Line + R("two") + Page + R("three") + Column + R("four")) + P(R("five")), @"\n", "_", "one_two(page)three(column)four_five", "2/2/0", "one/two(page)three(column)four_five"),
            ("breaks in the text", P(R("one") + Line + R("two") + Page + R("three") + Column + R("four")) + P(R("five")), @"(\w)\n(\w)", "$2$1", "ontewo(page)three(column)foufrive", "2/2/0", null),
            ("a page break at the start", P(Page + R("one")) + P(R("two")), @"\n", "_", "(page)one_two", "1/1/0", null),
            ("a page break at the end", P(R("one") + Page) + P(R("two")), @"\n", "_", "one(page)_two", "1/1/0", null),
            ("a page break at the end", P(R("one") + Page) + P(R("two")), @"\n\n", "_", "one(page)|two", "0/0/0", null),
            ("a page break at the end", P(R("one") + Page) + P(R("two")), @"\s+t", "_", "one(page)|two", "0/0/0", null),
            ("a page break alone", P(R("one")) + P(Page) + P(R("two")), @"\n", "_", "one_(page)_two", "2/2/0", "one_(page)_two"),
            ("a page break beside a line break", P(R("one") + Line + Page + Line + R("two")), @"\n", "_", "one_(page)_two", "2/2/0", null),
            ("a page break beside a line break", P(R("one") + Line + Page + Line + R("two")), @"\n+", "_", "one/(page)/two", "0/0/0", null),
            ("a column break after a note, in a link", P(R("one") + Note + "<w:hyperlink w:anchor=\"q\">" + Column + R("two") + "</w:hyperlink>") + P(R("three")), @"\n", "_", "oneN_(column)two__three", "1/1/0", null),
            ("breaks in a cell", Table(P(R("a") + Page + R("b") + Line + R("c") + Column) + P(R("d")), P(R("e"))) + P(""), @"\n", "_", "#a(page)b_c(column)_d#e|", "2/2/0", null),
            ("breaks in a control", Control(P(R("a") + Page + R("b") + Line + R("c")) + P(Column + R("d"))) + P(R("e")), @"\n", "_", "[a(page)b_c_(column)d]_e", "3/3/0", null),
        };
        foreach ((string name, string body, string source, string with, string expected, string counts, string? inWord) in cases)
        {
            DocxFindReplaceTest.WritePackage(path, body);
            foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
            {
                using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "over-ends-index") });
                document.ScanAhead(int.MaxValue);
                string All() => string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
                string before = All();
                var find = new DocxExpressionFind(source, true, false);
                int found = document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue).Places.Length / 2;
                DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, find, new DocxReplaceText(with, true, false)));
                string after = All(), now = Brief(after), got = $"{found}/{outcome.Replaced}/{outcome.LeftOutMatches}";
                bool isIndexed = document.LiveIndexMatchesFreshScan(out string problem);
                if (after != before) document.Undo();
                bool isUndone = All() == before;
                if (after != before) document.Redo();
                TestReport.Check(now == expected && got == counts && isIndexed && isUndone && All() == after,
                    $"{name}, /{source}/ to '{with}': {now} {got}{(now == expected && got == counts ? "" : $", not {expected} {counts}")}{(isIndexed ? "" : $", index: {problem}")}{(isUndone ? "" : ", undone otherwise")}{(inWord is null ? "" : $" (in Word {inWord})")}");
            }
        }

        // plain texts beside page breaks; one with a line end in it comes from the page as an expression (vsCodeFind.ts)
        DocxFindReplaceTest.WritePackage(path, P(R("ab") + Page + R("ab") + Line + R("ab") + Page + R("a")));
        foreach ((string query, string with, string expected, int replaced, bool isNoneLeft) in new[] { ("b\na", "-", "ab(page)a-b(page)a", 1, false), ("a", "long", "longb(page)longb/longb(page)long", 4, true), ("b", "ab", "aab(page)aab/aab(page)a", 3, false) })
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(int.MaxValue);
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 0, int.MaxValue, query.IndexOf('\n') < 0 ? new DocxPlainFind(query, true, false) : new DocxExpressionFind(query, true, false), new DocxReplaceText(with, false, false)));
            string now = Brief(document.BlockXml(0));
            TestReport.Check(now == expected && outcome.Replaced == replaced && outcome.HasNoMatchLeft == isNoneLeft, $"page breaks, the plain text '{query.Replace("\n", "\\n")}' to '{with.Replace("\n", "\\n")}': {now}, {outcome.Replaced} replaced, none left: {outcome.HasNoMatchLeft}");
        }

        static string Brief(string xml)
        {
            var brief = new System.Text.StringBuilder();
            foreach (System.Xml.Linq.XElement block in System.Xml.Linq.XElement.Parse($"<b xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{xml}</b>").Elements()) Add(block);
            return brief.ToString();
            void Add(System.Xml.Linq.XElement element)
            {
                string? Value(string name) => element.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName == name)?.Value;
                void All() { foreach (System.Xml.Linq.XElement child in element.Elements()) Add(child); }
                switch (element.Name.LocalName)
                {
                    case "p": if (brief.Length > 0 && brief[brief.Length - 1] is not ('[' or '#')) brief.Append('|'); All(); break;
                    case "ind": brief.Append('{').Append(Value("left")).Append('}'); break;
                    case "numPr": brief.Append("{list}"); break;
                    case "pPrChange": brief.Append("{was}"); break;
                    case "ins" or "del":
                        string kind = element.Name.LocalName.Substring(0, 1);
                        if (element.HasElements) { brief.Append(kind).Append('('); All(); brief.Append(')'); } else brief.Append('{').Append(kind).Append('}');
                        break;
                    case "t" or "delText": brief.Append(element.Value); break;
                    case "br": brief.Append(Value("type") is { } type && type != "textWrapping" ? $"({type})" : "/"); break;
                    case "bookmarkStart": brief.Append('<'); break;
                    case "bookmarkEnd": brief.Append('>'); break;
                    case "commentRangeStart": brief.Append("(c"); break;
                    case "commentRangeEnd": brief.Append("c)"); break;
                    case "commentReference": brief.Append('C'); break;
                    case "footnoteReference": brief.Append('N'); break;
                    case "fldChar": brief.Append('F'); break;
                    case "hyperlink": brief.Append('_'); All(); brief.Append('_'); break;
                    case "sdt": if (element.Parent!.Name.LocalName is "b" or "sdtContent" or "tc" && brief.Length > 0 && brief[brief.Length - 1] is not ('[' or '#')) brief.Append('|'); brief.Append('['); All(); brief.Append(']'); break;
                    case "tc": brief.Append('#'); All(); break;
                    case "instrText" or "sectPr" or "sdtPr" or "tcPr" or "tblPr" or "tblGrid": break;
                    default: All(); break;
                }
            }
        }
    }

    /// <summary>
    /// A Replace All over section breaks, as real Word answered (2026-12-27, Find.Execute of ^p, ^p^p, ^13, two^p over a next page break in a text's paragraph and alone in its own; widths 400 and 612):
    /// the break always stays. One difference: Word puts the new text before the last paragraph's own mark too, which is no line end here (as in VS Code).
    /// </summary>
    private static void RunSectionBreakChecks(string folder)
    {
        const string Break = "<w:sectPr><w:pgSz w:w=\"8000\" w:h=\"12000\"/></w:sectPr>";
        string path = Path.Combine(folder, "section-break.docx"), journals = Path.Combine(folder, "section-break-journals");
        foreach ((bool isAlone, string source, string with, string expected, int replaced, int left) in new[]
        {
            // "§": the paragraph ends the first section
            (false, @"\n", " ", "one two§| three four five", 4, 1), (false, @"\n\n", @"\n", "one|two§||three|four|five", 0, 1), (false, @"two\n", "X", "one|two§||three|four|five", 0, 1),
            (true, @"\n", " ", "one two §|three four five", 4, 1), (true, @"\n\n", @"\n", "one|two|§|three|four|five", 0, 1), (true, @"two\n", "X", "one|X§|three|four|five", 1, 0),
            // not asked of Word: several paragraphs of the new text, the break at the last one's end
            (true, @"two\n", @"X\nY", "one|X|Y§|three|four|five", 1, 0),
        })
        {
            string Paragraph(string text, bool ends) => $"<w:p>{(ends ? $"<w:pPr>{Break}</w:pPr>" : "")}{(text.Length > 0 ? $"<w:r><w:t>{text}</w:t></w:r>" : "")}</w:p>";
            DocxFindReplaceTest.WritePackage(path, Paragraph("one", false) + Paragraph("two", !isAlone) + Paragraph("", isAlone) + Paragraph("three", false) + Paragraph("four", false) + Paragraph("five", false));
            foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
            {
                if (Directory.Exists(journals)) Directory.Delete(journals, true);
                var policy = new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(folder, "section-break-index") };
                static string Texts(DocxWindowedDocument of) => string.Join("|", of.FindTexts(0, 99).Texts.Select((text, i) => text + (of.BlockXml(i).Contains("<w:pgSz w:w=\"8000\"") ? "§" : ""))).TrimEnd('|');
                string before, now, undone, problem;
                DocxEditOutcome outcome;
                int found;
                bool isIndexRight, isPlaceKept;
                using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
                {
                    document.ScanAhead(int.MaxValue);
                    document.AttachJournal(journals);
                    var find = new DocxExpressionFind(source, true, false);
                    before = Texts(document);
                    found = document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, 100, int.MaxValue).Places.Length / 2;
                    outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, find, new DocxReplaceText(with, true, false)) { Keep = [5, 2] });
                    now = Texts(document);
                    isPlaceKept = document.FindTexts(outcome.Kept![0], 1).Texts[0]!.Substring(outcome.Kept[1]) == "ve";
                    isIndexRight = document.LiveIndexMatchesFreshScan(out problem);
                    if (now != before) { document.Undo(); undone = Texts(document); document.Redo(); } else undone = before;
                    isIndexRight &= document.LiveIndexMatchesFreshScan(out string after);
                    problem += after;
                }
                string replayed;
                using (DocxWindowedDocument again = DocxWindowedDocument.Open(path, policy)) { again.ScanAhead(int.MaxValue); again.AttachJournal(journals); replayed = Texts(again); }
                TestReport.Check(now == expected && outcome.Replaced == replaced && outcome.LeftOutMatches == left && found == replaced + left && undone == before && replayed == now && isIndexRight && isPlaceKept,
                    $"a section break {(isAlone ? "in its own paragraph" : "after a text")}, /{source}/ to '{with}', {mode}: {now} ({found} found, {outcome.Replaced} replaced, {outcome.LeftOutMatches} left), undone {undone == before}, replayed {replayed == now}{(isIndexRight ? "" : $", index: {problem}")}");
            }
        }
    }

    /// <summary>What a test document's checks are drawn by: its own name (FNV-1a), so that a document more or less moves no other one's.</summary>
    private static int DrawOf(string folder, string file)
    {
        uint draw = 2166136261;
        foreach (char c in file.Substring(folder.Length).Replace('\\', '/')) draw = (draw ^ c) * 16777619;
        return (int)(draw & int.MaxValue);
    }

    /// <summary>
    /// Find and Replace All of expressions with a line end over whole documents, the test data's, in batches of a few blocks and of the usual size: the places of the texts joined at once,
    /// step by step too; the bytes, the undo and the journal's replay of the same changes given one by one. The file held whole or read, edited before or not, a part of it or all.
    /// </summary>
    private static void RunJoinedDocumentChecks(string folder)
    {
        string data = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data");
        if (!Directory.Exists(data)) { Console.WriteLine("   Expressions with a line end: no test-data folder, not compared"); return; }
        string copy = Path.Combine(folder, "joined-corpus.docx"), journals = Path.Combine(folder, "joined-journals");
        (string Source, string With)[] kinds = [(@"\n+", @"\n"), (@"(\w)\n(\w)", "$2-$1"), (@"\s*\n", ""), (@"e|\n", "[$&]"), (@"(?<=\n)(.)", "<$1>"), (@"\.\n(?=[A-Z])", ". "), (@"$\n^\W*", "|"), (@"(\w+)\n+(\w+)\n", @"$1\n$2\n\n"),
            (@"\n", " "), (@"\n", "x"), (@"\n", @"x\n"), (@".?\n.?", "y"), (@"(.?)\n(.?)", @"$1\u05d0\n$2"), (@"(.*)\n", "$1!\\n")];
        int files = 0, matches = 0, crossing = 0, different = 0, refused = 0, kept = 0, oneByOne = 0;
        string first = "";
        void Differs(string what) { if (different++ == 0) first = what; }
        try
        {
            foreach (string file in Directory.EnumerateFiles(data, "*.docx", SearchOption.AllDirectories).OrderBy(name => name, StringComparer.Ordinal))
            {
                if (new FileInfo(file).Length > 300_000) continue;
                int draw = DrawOf(data, file);
                var random = new Random(draw);
                (string source, string withText) = kinds[draw % kinds.Length];
                var find = new DocxExpressionFind(source, true, false);
                var with = new DocxReplaceText(withText, true, false);
                var policy = new WordIndexPolicy { ForcedMode = draw % 3 == 0 ? WordIndexMode.Sidecar : WordIndexMode.InMemory };
                bool isEditedBefore = draw % 2 == 0;
                DocxWindowedDocument Opened(bool withJournal)
                {
                    DocxFindReplaceTest.CopyWithOwnTime(file, copy);
                    if (Directory.Exists(journals)) Directory.Delete(journals, true);
                    DocxWindowedDocument opened = DocxWindowedDocument.Open(copy, policy);
                    opened.ScanAhead(int.MaxValue);
                    if (withJournal) opened.AttachJournal(journals);
                    if (isEditedBefore) try { opened.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, 0, 0, ["typed", "", "", "and split"])); } catch (DocxEditRefusedException) { }
                    return opened;
                }
                // (nor which of two runs of one look, side by side, holds a letter)
                // (nor white space between tags)
                static string WithoutSpace(string xml)
                {
                    xml = System.Text.RegularExpressions.Regex.Replace(xml, @"(?<=>)\s+(?=[<|])(?!</w:t>)", "").Replace("<w:pPr></w:pPr>", "");
                    xml = System.Text.RegularExpressions.Regex.Replace(xml, " xml:space=\"preserve\"|<w:(bookmark|proofErr)[^>]*>|<w:r( [^>]*)?>(<w:rPr>((?!</w:rPr>).)*</w:rPr>)?</w:r>|(?<=<w:r) [^>]*(?=>)", "").Replace("</w:t><w:t>", "");
                    for (string was = ""; was != xml;) xml = System.Text.RegularExpressions.Regex.Replace(was = xml, "(<w:r>((?:<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?)(?:(?!</w:r>).)*)</w:r><w:r>\\2(?!<w:rPr>)", "$1").Replace("</w:t><w:t>", "");
                    return xml;
                }
                static string WithoutDirectionOfBlanks(string xml) => System.Text.RegularExpressions.Regex.Replace(xml, "(<w:r(?: [^>]*)?><w:rPr>(?:(?!</w:rPr>).)*?)<w:rtl(?: [^>]*)?/>((?:(?!</w:rPr>).)*</w:rPr>(?:<w:t(?: [^>]*)?>\\s*</w:t>)+</w:r>)", "$1$2",
                    System.Text.RegularExpressions.RegexOptions.Singleline).Replace("<w:rPr></w:rPr>", "");
                static string Blocks(DocxWindowedDocument of) => string.Join("|", Enumerable.Range(0, of.BlockCount).Select(of.BlockXml));
                DocxWindowedDocument.SearchPieceBlocksForTest = draw % 4 == 3 ? null : 1 + draw % 5;
                try
                {
                    string expected, before;
                    DocxEditRefusal? reason = null;
                    DocxTextChange[] changes, asFound;
                    DocxExpressionFind.JoinedRange range;
                    DocxFindBlock[] blocks;
                    int[] keep;
                    int[]? keptByEach = null;
                    using (DocxWindowedDocument listed = Opened(false))
                    {
                        if (listed.BlockCount is < 3 or > 3000) continue;
                        DocxFindTexts texts = listed.FindTexts(0, int.MaxValue);
                        blocks = texts.Texts.Select((text, i) => new DocxFindBlock(text, texts.Marks[i], texts.Edges[i])).ToArray();
                        int start = random.Next(3) == 0 ? random.Next(blocks.Length) : 0, end = random.Next(3) == 0 ? random.Next(start, blocks.Length) : blocks.Length - 1;
                        range = new(start, start == 0 ? 0 : random.Next(1 + (blocks[start].Text?.Length ?? 0)), end + 1, random.Next(2) == 0 ? int.MaxValue : random.Next(1 + (blocks[end].Text?.Length ?? 0)));
                        if (start == end && range.EndOffset < range.Offset) range = range with { EndOffset = int.MaxValue };
                        List<DocxJoinedMatch> all = find.MatchesIn(i => blocks[i], range, range.Block, range.End, null, false, with, int.MaxValue, default, out _);
                        asFound = all.Select(match => new DocxTextChange(match.Block, match.Offset, match.EndBlock, match.EndOffset, match.Text ?? with.Fixed!)).ToArray();
                        changes = asFound.Select(change => DocxWindowedDocument.WithoutSameEnd(change, blocks[change.EndBlock])).ToArray();
                        var stepped = new List<DocxTextChange>();
                        (int block, int offset, bool isGoingOn) = (range.Block, range.Offset, false);
                        listed.IsWaitedFor = draw % 3 == 0 ? () => random.Next(2) == 0 : null;
                        while (block >= 0)
                        {
                            DocxPlainMatches step = listed.FindPlain(find, block, offset, range.End - 1, range.EndOffset, int.MaxValue, 0, with, start: new(range.Block, range.Offset, isGoingOn));
                            for (int i = 0; i < step.Places.Length; i += 2) stepped.Add(new(step.Places[i], step.Places[i + 1], step.Ends![i], step.Ends[i + 1], step.Texts?[i / 2] ?? with.Fixed!));
                            // as the page goes on: a step that got no further is asked again
                            if (step.NextOffset >= 0) (offset, isGoingOn) = (step.NextOffset, true);
                            else if (step.NextBlock != block) (offset, isGoingOn) = (0, false);
                            block = step.NextBlock;
                        }
                        if (!stepped.SequenceEqual(asFound)) Differs($"{Path.GetFileName(file)}: /{source}/ {range} found otherwise in steps: {string.Join(" ", stepped.Except(asFound).Take(2))} for {string.Join(" ", asFound.Except(stepped).Take(2))} ({stepped.Count}, {changes.Length})");
                        files++;
                        if (changes.Length == 0) continue;
                        before = Blocks(listed);
                        keep = Enumerable.Range(0, 5).SelectMany(_ => { int at = random.Next(blocks.Length); return new[] { at, random.Next(1 + (blocks[at].Text?.Length ?? 0)) }; }).ToArray();
                        try { keptByEach = listed.ApplyParagraphEdit(changes[0].Block, new DocxParagraphReplaceEach(changes[^1].EndBlock, changes) { Keep = keep }).Kept; } catch (DocxEditRefusedException exception) { reason = exception.Reason; refused++; }
                        expected = Blocks(listed);
                        // the same changes made as edits of their own, in order as LibreOffice makes them (it decides whose properties stay): the same paragraphs (blanks in either direction: theirs is known only once all are made, and none turns what an earlier one wrote; not formulas, which have no length: the text is before or after one)
                        // (nor where a content control becomes one in the text: its text is gone for the changes before it)
                        bool joinsControl = changes.Any(change => change.EndBlock > change.Block && Enumerable.Range(change.Block, change.EndBlock - change.Block + 1).Any(block => blocks[block].Edges.HasFlag(DocxFindEdges.Marks)));
                        if (reason is null && expected != before && !joinsControl && changes.Length is > 1 and < 80 && !expected.Contains("oMath", StringComparison.Ordinal))
                        {
                            listed.Undo();
                            int[] ends = [.. changes.SelectMany(change => new[] { change.Block, change.Offset, change.EndBlock, change.EndOffset })];
                            foreach (DocxTextChange change in changes)
                            {
                                var now = new DocxTextChange(ends[0], ends[1], ends[2], ends[3], change.Text);
                                ends = listed.ApplyParagraphEdit(now.Block, new DocxParagraphReplaceEach(now.EndBlock, [now]) { Keep = ends[4..] }).Kept!;
                            }
                            // (new text with a line end: made alone it leaves an empty paragraph, whose look is the mark's as after an Enter; LibreOffice's look is in RunLookChecks)
                            string Compared(string xml) => WithoutSpace(changes.Any(change => change.Text.IndexOf('\n') >= 0) ? System.Text.RegularExpressions.Regex.Replace(xml, "<w:rPr>((?!</w:rPr>).)*</w:rPr>|<w:rPr/>", "", System.Text.RegularExpressions.RegexOptions.Singleline).Replace("<w:pPr></w:pPr>", "") : xml);
                            oneByOne++;
                            string own = Blocks(listed);
                            bool isDirected = own.Contains("<w:rtl", StringComparison.Ordinal) || expected.Contains("<w:rtl", StringComparison.Ordinal);
                            if (Compared(isDirected ? WithoutDirectionOfBlanks(own) : own) != Compared(isDirected ? WithoutDirectionOfBlanks(expected) : expected)) Differs($"{Path.GetFileName(file)}: /{source}/ {withText} {range}: otherwise as edits of their own");
                        }
                    }
                    matches += changes.Length;
                    crossing += changes.Count(change => change.EndBlock > change.Block);
                    string found = "";
                    DocxWindowedDocument.ParagraphsOfOneThreadForTest = draw % 2 == 0 ? 3 : null;
                    using (DocxWindowedDocument document = Opened(true))
                    {
                        DocxEditRefusal? was = null;
                        try
                        {
                            DocxEditOutcome outcome = document.ApplyParagraphEdit(range.Block, new DocxParagraphReplacePlain(range.Offset, range.End - 1, range.EndOffset, find, with) { Keep = keep });
                            if (!outcome.Kept!.SequenceEqual(keptByEach ?? [])) found += $" places kept {string.Join(" ", outcome.Kept!)}, by the changes given {string.Join(" ", keptByEach ?? [])}";
                            if (outcome.LeftOutMatches == 0 && KeptAsText(blocks, changes, keep) is { } places)
                            {
                                kept += keep.Length / 2;
                                string?[] now = document.FindTexts(0, int.MaxValue).Texts;
                                int[] told = Enumerable.Range(0, keep.Length / 2).Select(i => now.Take(outcome.Kept![2 * i]).Sum(text => (text?.Length ?? 0) + 1) + outcome.Kept[2 * i + 1]).ToArray();
                                if (!told.SequenceEqual(places) || Enumerable.Range(0, told.Length).Any(i => outcome.Kept![2 * i + 1] > (now[outcome.Kept[2 * i]]?.Length ?? 0))) found += $" places kept {string.Join(" ", outcome.Kept!)} for {string.Join(" ", keep)}: {string.Join(" ", told)} in the text, not {string.Join(" ", places)}";
                            }
                            if (outcome.Replaced + outcome.LeftOutMatches != changes.Length) found = $"{outcome.Replaced} for {changes.Length}";
                        }
                        catch (DocxEditRefusedException exception) { was = exception.Reason; }
                        if (was != reason) found += $" refused {was} for {reason}";
                        if (Blocks(document) != expected) found += " other bytes";
                        if (!document.LiveIndexMatchesFreshScan(out string problem)) found += $" index: {problem}";
                        if (was is null && expected != before) { document.Undo(); if (Blocks(document) != before) found += " undone otherwise"; document.Redo(); if (Blocks(document) != expected) found += " made again otherwise"; }
                    }
                    using (DocxWindowedDocument replayed = DocxWindowedDocument.Open(copy, policy))
                    {
                        replayed.ScanAhead(int.MaxValue);
                        if (replayed.AttachJournal(journals) == DocxEditJournalState.Recoverable && Blocks(replayed) != expected) found += " replayed otherwise";
                    }
                    if (found.Length > 0) Differs($"{Path.GetFileName(file)}: /{source}/ {range}:{found}");
                }
                catch (Exception e) when (e is InvalidDataException or NotSupportedException or EndOfStreamException or System.Xml.XmlException) { }
            }
        }
        finally { DocxWindowedDocument.SearchPieceBlocksForTest = DocxWindowedDocument.ParagraphsOfOneThreadForTest = null; }
        TestReport.Check(files > 500 && matches > 5000 && crossing > 1000 && oneByOne > 200 && different == 0, $"expressions with a line end over documents: {files} documents, {matches} matches, {crossing} over a paragraph's end, {refused} refused alike, {kept} places kept, {oneByOne} made one change after the other too, {different} different {first}");
    }

    /// <summary>
    /// The whole word rule (LibreOffice's IsDelimiter, a point with its letter), plain and expression, over the random texts of whole-words.txt; the page's
    /// own find runs over the same file (vsCodeFindWords.test.ts). Its places were made by a third reading of the rule, Python's unicodedata.
    /// </summary>
    private static void RunWholeWordChecks([System.Runtime.CompilerServices.CallerFilePath] string source = "")
    {
        static string Places(DocxTextFind find, string text, int[]? marks = null) => string.Join(" ", find.Matches(text.AsSpan(), marks, 0, int.MaxValue, false, null).Starts ?? []);
        static string Read(string text) => System.Text.RegularExpressions.Regex.Replace(text, @"\\u([0-9A-F]{4})", match => ((char)Convert.ToInt32(match.Groups[1].Value, 16)).ToString());
        int rows = 0;
        var wrong = new List<string>();
        foreach (string row in File.ReadAllLines(Path.Combine(Path.GetDirectoryName(source)!, "whole-words.txt")))
        {
            string[] parts = row.Split('\t');
            string query = Read(parts[0]), text = Read(parts[1]);
            string plain = Places(new DocxPlainFind(query, true, true), text), expression = Places(new DocxExpressionFind(query, true, true), text);
            rows++;
            if (plain != parts[2] || expression != parts[2]) wrong.Add($"{row} | plain {plain} | expression {expression}");
        }
        TestReport.Check(rows > 1000 && wrong.Count == 0, $"whole words: {rows} random texts, {wrong.Count} otherwise: {string.Join("; ", wrong.Take(3))}");
        foreach (DocxTextFind find in new DocxTextFind[] { new DocxPlainFind("one", true, true), new DocxExpressionFind("on.", true, true) })
            TestReport.Check(Places(find, "one two", [3, 3]) == "0" && Places(find, "two one", [4, 4]) == "4" && Places(find, "onetwo", [3, 3]) == "0" && Places(find, "twoone", [3, 3]) == "3" && Places(find, "onetwo") == "",
                "a whole word beside a note, before it and after it");
        TestReport.Check(Found("one$", "one", marks: [3, 3]) == "" && Found("one.$", "one", marks: [3, 3]) == "0,3", "$ comes after a note that ends the paragraph, as in LibreOffice");
    }

    private static string Told(IEnumerable<DocxJoinedMatch> found, DocxReplaceText with) =>
        string.Join(" ", found.Select(match => $"{match.Block}:{match.Offset}-{match.EndBlock}:{match.EndOffset}={(match.Text ?? with.Fixed)!.Replace("\n", "\\n").Replace("\u2028", "\\l").Replace(' ', '_')}"));

    /// <summary>
    /// Expressions with a line end in them. find-joined-cases.txt: what the page's engine finds over the paragraphs joined, this one too. And random ones, searched a few paragraphs at a time
    /// with the margins a match can see (<see cref="DocxScriptExpression.LineReach"/>), against all of the text at once: long runs of empty and blank paragraphs, ends inside and beside them,
    /// tables, blocks without a text, line breaks inside a paragraph, a part of the document.
    /// </summary>
    private static void RunJoinedChecks([System.Runtime.CompilerServices.CallerFilePath] string source = "")
    {
        static string Read(string text) => System.Text.Json.JsonSerializer.Deserialize<string>(text)!;
        static DocxFindBlock BlockOf(System.Text.Json.JsonElement block)
        {
            if (block.ValueKind == System.Text.Json.JsonValueKind.Object) return new(block.GetProperty("text").GetString(), block.TryGetProperty("marks", out System.Text.Json.JsonElement marks) ? [.. marks.EnumerateArray().Select(mark => mark.GetInt32())] : null, (DocxFindEdges)block.GetProperty("edges").GetInt32());
            string? text = block.GetString();
            return new(text, null, text is null ? DocxFindEdges.None : text.IndexOfAny(['\r', '\x07']) >= 0 ? DocxFindEdges.Marks : DocxFindEdges.Paragraph);
        }
        int rows = 0, left = 0;
        var wrong = new List<string>();
        var with = new DocxReplaceText("[$&|$1]", true, false);
        List<DocxJoinedMatch> All(DocxExpressionFind find, DocxFindBlock[] blocks, DocxExpressionFind.JoinedRange range) =>
            find.MatchesIn(i => blocks[i], range, range.Block, range.End, null, false, with, int.MaxValue, default, out _);
        foreach (string row in File.ReadAllLines(Path.Combine(Path.GetDirectoryName(source)!, "find-joined-cases.txt")))
        {
            if (row.StartsWith("#", StringComparison.Ordinal)) continue;
            string[] fields = row.Split('\t');
            DocxFindBlock[] blocks = System.Text.Json.JsonSerializer.Deserialize<System.Text.Json.JsonElement[]>(fields[2])!.Select(BlockOf).ToArray();
            rows++;
            DocxExpressionFind find;
            try { find = new DocxExpressionFind(Read(fields[0]), !fields[1].Contains('i'), fields[1].Contains('w')); }
            catch (DocxEditRefusedException) { left++; continue; }
            string got = Told(All(find, blocks, new(0, 0, blocks.Length, int.MaxValue)), with);
            if (got != fields[3]) wrong.Add($"{row} | {got}");
        }
        TestReport.Check(rows > 3000 && left < rows / 2 && wrong.Count == 0, $"over joined paragraphs, the page's engine and this one: {rows} cases, {left} left to the page, {wrong.Count} otherwise: {string.Join("; ", wrong.Take(4))}");

        var random = new Random(20261227);
        string[] items = [@"\n", @"\n", @"\n+", @"\n*", @"\s*", @"\s+", @"\W+", @"\n{2}", @"\s{1,3}", @"[\n ]+", @"[^\w]*", "a", "b", ".", ".*", @"\w+", "^", "$", @"\b", "[^a]", "(a)?", "(b|\\n)", "-", @"(?<=\n)", @"(?<=\n\s*)", @"(?<!a\n)", @"(?=\n+a)", @"(?!\s*b)", @"(?:a|\s+)", @"[^\S]", " "];
        string Text() => random.Next(10) switch
        {
            < 4 => "", 4 => new string(' ', random.Next(1, 3)), 5 => "-", 6 => "a\nb", _ => string.Concat(Enumerable.Range(0, 1 + random.Next(4)).Select(_ => "aab -"[random.Next(5)])),
        };
        int made = 0, crossing = 0, matches = 0, longRuns = 0, longest = 0;
        string first = "";
        while (made < 6000)
        {
            string expression = string.Concat(Enumerable.Range(0, 1 + random.Next(4)).Select(_ => items[random.Next(items.Length)]));
            DocxExpressionFind find;
            try { find = new DocxExpressionFind(expression, true, random.Next(6) == 0); } catch (DocxEditRefusedException) { continue; }
            if (find.Reach is null) continue;
            made++;
            var list = new List<DocxFindBlock>();
            while (list.Count < 12)
            {
                if (random.Next(10) == 0)
                {
                    // a block without a text, a table, a bookmark's end alone, content controls: of paragraphs, and with a table at either end
                    string[] cells = ["a\u0007b", "\u0007", "a\r\u0007b", "\r\r\u0007\r"], paragraphs = ["a", "", "a\rb", "\r", "\r\r"];
                    list.Add(random.Next(6) switch
                    {
                        0 => new(null, null, DocxFindEdges.None), 1 => new(cells[random.Next(4)], null, DocxFindEdges.Marks), 2 or 3 => new(null, null, DocxFindEdges.Markup),
                        4 => new(paragraphs[random.Next(5)], null, DocxFindEdges.Marks | DocxFindEdges.Paragraph),
                        _ => new(cells[random.Next(4)], null, DocxFindEdges.Marks | (random.Next(2) == 0 ? DocxFindEdges.Start : DocxFindEdges.End)),
                    });
                    continue;
                }
                bool isRun = random.Next(8) == 0;
                string run = random.Next(3) == 0 ? " " : "", text = Text();
                // a line break of the text that is a page's or a column's
                int[]? marks = !isRun && text == "a\nb" && random.Next(2) == 0 ? [1, DocxParagraphFind.BreakMark] : null;
                for (int i = isRun ? random.Next(2, 60) : 1; i > 0; i--) list.Add(new(isRun ? run : text, marks, DocxFindEdges.Paragraph));
                if (isRun) longRuns++;
            }
            DocxFindBlock[] blocks = [.. list];
            int start = random.Next(4) == 0 ? random.Next(3) : 0, end = random.Next(4) == 0 ? blocks.Length - random.Next(3) : blocks.Length;
            var range = new DocxExpressionFind.JoinedRange(start, start == 0 ? 0 : random.Next(Math.Max(1, blocks[start].Text?.Length ?? 0)), end, end == blocks.Length ? int.MaxValue : random.Next(3));
            string expected = Told(All(find, blocks, range), with);
            var stepped = new List<DocxJoinedMatch>();
            (int, int)? from = null;
            for (int at = start; at < end;)
            {
                int size = Math.Min(end - at, 1 + random.Next(4)), low = at, high = at;
                stepped.AddRange(find.MatchesIn(i => { low = Math.Min(low, i); high = Math.Max(high, i); return blocks[i]; }, range, at, at + size, from, from is not null, with, int.MaxValue, default, out (int Block, int Offset)? ended));
                from = ended?.Block >= at + size ? ended : null;
                longest = Math.Max(longest, high - low);
                at += size;
            }
            string got = Told(stepped, with);
            matches += stepped.Count;
            crossing += stepped.Count(match => match.EndBlock > match.Block);
            if (got != expected && first.Length == 0) first = $"/{expression}/ on {string.Join("|", blocks.Select(block => block.Text?.Replace("\n", "\\n") ?? "null"))} {range}: {got} for {expected}";
        }
        TestReport.Check(first.Length == 0 && crossing > 5000 && longRuns > 1000, $"a few paragraphs at a time as all at once: {made} expressions, {matches} matches, {crossing} over a paragraph's end, {longRuns} long runs, {first}");
    }

    /// <summary>The cases of find-cases.txt: what the page's engine finds and makes, this one too; what is the page's is refused here, before any text is read.</summary>
    private static void RunCaseFile(string name, int least, int leastRefused, [System.Runtime.CompilerServices.CallerFilePath] string source = "")
    {
        static string Unquoted(string text) => System.Text.RegularExpressions.Regex.Replace(text.Substring(1, text.Length - 2), @"\\(u([0-9a-f]{4})|.)", m => m.Groups[2].Success ? ((char)Convert.ToInt32(m.Groups[2].Value, 16)).ToString()
            : m.Groups[1].Value switch { "n" => "\n", "r" => "\r", "t" => "\t", "b" => "\b", "f" => "\f", string c => c });
        static string Quoted(string text)
        {
            var made = new System.Text.StringBuilder("\"");
            foreach (char c in text)
                made.Append(c switch { '"' => "\\\"", '\\' => @"\\", '\n' => @"\n", '\r' => @"\r", '\t' => @"\t", '\b' => @"\b", '\f' => @"\f", < ' ' or > '~' => "\\u" + ((int)c).ToString("x4"), _ => c.ToString() });
            return made.Append('"').ToString();
        }
        int rows = 0, refused = 0;
        var wrong = new List<string>();
        Dictionary<string, int[]> properties = [], caseAside = [];      // the page sends them with the expression
        foreach (string row in File.ReadAllLines(Path.Combine(Path.GetDirectoryName(source)!, name)))
        {
            if (row.StartsWith("#", StringComparison.Ordinal)) continue;
            string[] fields = row.Split('\t');
            if (fields[0] == "set")
            {
                (fields[2] == "i" ? caseAside : properties)[fields[1]] = fields[3].Split(',').Select(int.Parse).ToArray();
                continue;
            }
            string query = Unquoted(fields[1]), flags = fields[2], text = Unquoted(fields[4]);
            bool isExpression = flags.Contains('r'), matchCase = !flags.Contains('i'), wholeWord = flags.Contains('w');
            rows++;
            DocxTextFind find;
            try { find = isExpression ? new DocxExpressionFind(query, matchCase, wholeWord, matchCase ? properties : caseAside) : new DocxPlainFind(query, matchCase, wholeWord); }
            catch (DocxEditRefusedException exception) when (exception.Reason == DocxEditRefusal.FindNotRead)
            {
                refused++;
                if (fields[0] != "page") wrong.Add($"refused: {row}");
                continue;
            }
            var with = new DocxReplaceText(Unquoted(fields[3]), isExpression, flags.Contains('p'));
            int[]? marks = fields[5] == "-" ? null : fields[5].Split(',').Select(int.Parse).ToArray();
            DocxBlockMatches found = find.Matches(text.AsSpan(), marks, 0, int.MaxValue, false, with);
            string got = found.Count == 0 ? "-" : string.Join(" ", Enumerable.Range(0, found.Count).Select(i => $"{found.Starts![i]}+{found.Lengths?[i] ?? find.Length}={Quoted(found.Texts?[i] ?? with.Fixed!)}"));
            if (fields[0] == "page" || got != fields[6]) wrong.Add($"{row} | {got}");
        }
        TestReport.Check(rows > least && refused > leastRefused && wrong.Count == 0, $"the page's engine and this one, {name}: {rows} cases, {refused} left to the page, {wrong.Count} otherwise: {string.Join("; ", wrong.Take(5))}");
    }

    /// <summary>
    /// A match over a note's mark: replaced, the note goes with it (LibreOffice ndtxt.cxx SwTextNode::ReplaceText deletes the mark's attribute), and one undo
    /// brings mark, number and note back whole; a note at the match's edge stays.
    /// </summary>
    private static void RunNoteChecks(string path, string journals)
    {
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        static string R(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
        static string Note(int id) => $"<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"{id}\"/></w:r>";
        static string Body(int id, string text) => $"<w:footnote w:id=\"{id}\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>{text}</w:t></w:r></w:p></w:footnote>";
        DocxNoteEditTest.WritePackage(path, $"<w:p>{R("one two")}{Note(2)}{R(" three")}</w:p><w:p>{R("one")}{Note(3)}</w:p>", Body(2, "first") + Body(3, "second"));
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        static string State(DocxWindowedDocument document) => string.Join("|", document.FindTexts(0, 10).Texts) + " " + string.Join(",", document.CurrentIndex.NoteReferences.Select(note => $"{note.BlockIndex}:{note.Number}"))
            + " " + string.Join("|", document.CurrentIndex.NoteReferences.Select(note => string.Concat(document.NoteForEditing(note.BlockIndex, 0).Paragraphs)));
        const string Before = "one two three|one| 0:1,1:2 first|second", After = "X|X| 1:1 second";
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            string[] blocks = [document.BlockXml(0), document.BlockXml(1)];
            TestReport.Check(State(document) == Before, $"two notes: {State(document)}");
            var find = new DocxExpressionFind("one.*[a-z]", true, false);
            int[] places = document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, 10, int.MaxValue).Places;
            TestReport.Check(places.SequenceEqual([0, 0]), "a match over a note's mark is found");
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 1, int.MaxValue, new DocxExpressionFind("one.*", true, false), new DocxReplaceText("X", true, false)));
            TestReport.Check(outcome.Replaced == 2 && State(document) == After, $"replaced, the note inside goes, the one at the edge stays: {State(document)}");
            document.Undo();
            TestReport.Check(State(document) == Before && document.BlockXml(0) == blocks[0] && document.BlockXml(1) == blocks[1], $"one undo brings the note back whole: {State(document)}");
            document.Redo();
            TestReport.Check(State(document) == After, "redo");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && State(document) == After, $"the journal replays it: {State(document)}");
        }
    }

    /// <summary>
    /// A field that is one character of the text is one no letter matches (LibreOffice findtxt.cxx lcl_CleanStr), alone, beside a note's mark and a soft hyphen, and in
    /// a cell: a match runs over it and its replace takes it, one undo brings it back whole, and the journal replays it. The text of a field over a range and of a link is searched as any text.
    /// </summary>
    private static void RunFieldChecks(string path, string journals, Func<Action, DocxEditRefusal?> refusal)
    {
        static string R(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
        static string Char(string kind) => $"<w:r><w:fldChar w:fldCharType=\"{kind}\"/></w:r>";
        static string Field(string code, string shown) => $"{Char("begin")}<w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r>{Char("separate")}{R(shown)}{Char("end")}";
        const string Note = "<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"2\"/></w:r>";
        string number = Field("SEQ Figure", "7"), cell = $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p>{R("a")}{number}{R("b")}</w:p></w:tc></w:tr></w:tbl>";
        string link = $"<w:p>{R("one ")}{Field("HYPERLINK \"http://a.b\"", "two three")}{R(" four")}</w:p>";
        const char Object = DocxNoteFields.FieldCharacter;
        foreach ((string name, string body, string source, string by, string before, string after) in new[]
                 {
                     ("alone, .*", $"<w:p>{R("a")}{number}{R("b")}</w:p>", ".*", "X", $"a{Object}b", "X"),
                     ("alone, across it", $"<w:p>{R("a")}{number}{R("b")}</w:p>", "ab", "X", $"a{Object}b", $"a{Object}b"),
                     ("alone, all but x", $"<w:p>{R("xa")}{number}{R("bx")}</w:p>", "[^x]+", "<$&>", $"xa{Object}bx", "x&lt;ab&gt;x"),
                     ("beside a note", $"<w:p>{R("a")}{Note}{number}{R("b c")}</w:p>", "a..b", "X", $"a{Object}b c", "X c"),
                     ("beside a note it leaves", $"<w:p>{R("a")}{number}{Note}{R("b c")}</w:p>", "a.", "X", $"a{Object}b c", "Xb c"),
                     ("beside a soft hyphen", $"<w:p>{R("a\u00AD")}{number}{R("b c")}</w:p>", "a(.)b", "[$1]", $"a\u00AD{Object}b c", "[] c"),
                     ("in a cell", cell, ".+", "X", $"a{Object}b", "X"),
                     ("in a cell, before it", cell, "a", "X", $"a{Object}b", $"X{Object}b"),
                     ("inside a link", link, "wo", "X", "one two three four", "one tX three four"),
                     ("all of a link", link, "two three", "X", "one two three four", "one X four"),
                 })
        {
            DocxNoteEditTest.WritePackage(path, body + "<w:p/>", "<w:footnote w:id=\"2\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>note</w:t></w:r></w:p></w:footnote>");
            if (Directory.Exists(journals)) Directory.Delete(journals, true);
            var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
            string expected = after.Replace("&lt;", "<").Replace("&gt;", ">"), made;
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
            {
                document.ScanAhead(int.MaxValue);
                document.AttachJournal(journals);
                string xml = document.BlockXml(0);
                string? Text() => document.FindTexts(0, 1).Texts[0]?.TrimEnd('\a');
                var find = new DocxExpressionFind(source, true, false);
                bool isRead = Text() == before;
                DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, find, new DocxReplaceText(by, true, false)));
                bool isLeft = document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, 1, int.MaxValue).Places.Length > 0;
                made = document.BlockXml(0);
                TestReport.Check(isRead && Text() == expected && (outcome.Replaced > 0) == (before != expected) && !(outcome.HasNoMatchLeft && isLeft), $"{name}: '{Text()}', {outcome.Replaced} replaced, no match left {outcome.HasNoMatchLeft}");
                if (!outcome.Changed) continue;
                document.Undo();
                bool isBack = document.BlockXml(0) == xml;
                document.Redo();
                TestReport.Check(isBack && document.BlockXml(0) == made, $"{name}: undo and redo");
            }
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
            {
                document.ScanAhead(int.MaxValue);
                TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.BlockXml(0) == made, $"{name}: the journal replays it");
            }
        }
        // a match over the end of a link: the text goes in at its start, what is left of the link stays one
        DocxNoteEditTest.WritePackage(path, link + "<w:p/>", "<w:footnote w:id=\"2\"><w:p><w:r><w:footnoteRef/></w:r></w:p></w:footnote>");
        foreach ((string source, string expected) in new[] { ("one two", "X three four"), ("three four", "one two X"), ("one.*four", "X") })
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
            {
                document.ScanAhead(int.MaxValue);
                string xml = document.BlockXml(0);
                DocxEditRefusal? refused = refusal(() => document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 1, int.MaxValue, new DocxExpressionFind(source, true, false), new DocxReplaceText("X", true, false))));
                string? text = document.FindTexts(0, 1).Texts[0];
                if (refused is null) document.Undo();
                TestReport.Check(refused is null && text == expected && document.BlockXml(0) == xml, $"/{source}/ over a link's end: '{text}' {refused}");
            }
    }

    /// <summary>
    /// The look for what every match holds first (<see cref="DocxScriptExpression.Landmark"/>) changes no match: random expressions over random texts, against .NET's engine alone.
    /// </summary>
    private static void RunLandmarkCheck()
    {
        var random = new Random(20261226);
        string[] items = ["a", "b", "c", "\u05E9", "[ab]", "[\u05D1\u05E4]", @"\w", @"\W", @"\s", ".", "[^a]", "[\u05D0-\u05EA]", "-", @"\b", @"\B", "^", "$", "k"];
        const string Letters = "aabbc\u05E9\u05D1\u05EA -kK\u05B8x";
        string Item(int depth) => random.Next(12) is var kind && (kind < 8 || depth == 0) ? items[random.Next(items.Length)]
            : kind switch { 8 => $"({Some(depth - 1)})", 9 => $"(?:{Some(depth - 1)})", 10 => new[] { "(?=", "(?!", "(?<=", "(?<!" }[random.Next(4)] + Some(depth - 1) + ")", _ => @"\1" };
        string Row(int depth) => string.Concat(Enumerable.Range(0, 1 + random.Next(5)).Select(_ => Item(depth) + (random.Next(3) == 0 ? new[] { "*", "+", "?", "*?", "{2}" }[random.Next(5)] : "")));
        string Some(int depth) => random.Next(5) == 0 ? $"{Row(depth)}|{Row(depth)}" : Row(depth);
        int looked = 0, matches = 0;
        string wrong = "";
        for (int made = 0; made < 8000;)
        {
            string source = Some(2);
            string? expression;
            DocxScriptExpression.Landmark? landmark;
            DocxExpressionFind find;
            try { find = new DocxExpressionFind(source, true, false); expression = DocxScriptExpression.Translate(source, false, true, out landmark); }
            catch (Exception exception) when (exception is DocxEditRefusedException or NotSupportedException) { continue; }
            made++;
            if (landmark is null) continue;
            looked++;
            var alone = new System.Text.RegularExpressions.Regex(expression, System.Text.RegularExpressions.RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
            for (int i = 0; i < 6; i++)
            {
                string text = string.Concat(Enumerable.Range(0, 1 + random.Next(i == 5 ? 80 : 14)).Select(_ => random.Next(25) == 0 ? "\U0001F600" : Letters[random.Next(Letters.Length)].ToString()));
                try
                {
                    // a match with a landmark is never empty: one after the other, up to one at the end
                    string expected = string.Join(" ", alone.Matches(text).Select(match => $"{match.Index},{match.Length}"));
                    DocxBlockMatches found = find.Matches(text.AsSpan(), null, 0, int.MaxValue, false, null);
                    string got = string.Join(" ", Enumerable.Range(0, found.Count).Select(k => $"{found.Starts![k]},{found.Lengths![k]}"));
                    matches += found.Count;
                    if (got != expected && wrong.Length < 600) wrong += $"/{source}/ on '{text}': {got} for {expected}; ";
                }
                catch (Exception exception) when (exception is System.Text.RegularExpressions.RegexMatchTimeoutException or DocxEditRefusedException) { }
            }
        }
        TestReport.Check(looked > 1000 && matches > 1500 && wrong.Length == 0, $"what a match holds looked for first: {looked} expressions, {matches} matches, {wrong}");
        DocxScriptExpression.Landmark? Of(string source) { DocxScriptExpression.Translate(source, false, false, out DocxScriptExpression.Landmark? landmark); return landmark; }
        TestReport.Check(Of("[a-z]*word") is not null && Of("([a-z]*)(wo)rd") is not null && Of("word[a-z]*") is null && Of(@"\w+") is null && Of("a?b?") is null && Of("a|[a-z]*b") is null && Of("[a-z]*(?:wo|rd)") is null && Of("[a-z]*(?=word)") is null, "a landmark is only what every match holds, behind something else");
    }

    /// <summary>A Replace All asked to stop, before it begins and while it searches: refused as stopped, nothing changed, no step, and the document is edited on.</summary>
    private static void RunStopCheck(string path, Func<Action, DocxEditRefusal?> refusal)
    {
        // each paragraph takes a while, none too long for one match: the whole would be over a minute
        DocxFindReplaceTest.WritePackage(path, string.Concat(Enumerable.Range(0, 4000).Select(_ => $"<w:p><w:r><w:t>ab {new string('a', 18)}!</w:t></w:r></w:p>")));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        var slow = new DocxExpressionFind(@"(a+)+\d\1|ab", true, false);
        foreach (int after in new[] { 0, 300 })
        {
            using var stop = new System.Threading.CancellationTokenSource();
            if (after == 0) stop.Cancel(); else stop.CancelAfter(after);
            var watch = System.Diagnostics.Stopwatch.StartNew();
            DocxEditRefusal? reason = refusal(() => document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, slow, new DocxReplaceText("X", false, false)) { Stop = stop.Token }));
            TestReport.Check(reason == DocxEditRefusal.Stopped && watch.ElapsedMilliseconds < after + 5000 && document.Undo() is null && document.FindTexts(0, 1).Texts[0]!.StartsWith("ab", StringComparison.Ordinal), $"a Replace All stopped after {after} ms: {reason} in {watch.ElapsedMilliseconds} ms, nothing changed");
        }
        // a find step of it ends inside its batch, and the steps together find all of the first blocks once
        var found = new List<int>();
        int steps = 0;
        for (int next = 0; next is >= 0 and < 100; steps++)
        {
            DocxPlainMatches step = document.FindPlain(slow, next, 0, 99, int.MaxValue, int.MaxValue, 50);
            for (int i = 0; i < step.Places.Length; i += 2) found.Add(step.Places[i]);
            next = step.NextBlock;
        }
        TestReport.Check(found.SequenceEqual(Enumerable.Range(0, 100)), $"a slow expression in {steps} steps: {found.Count} blocks, each once");
        TestReport.Check(document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 9, int.MaxValue, new DocxExpressionFind("ab", true, false), new DocxReplaceText("X", false, false))).Replaced == 10, "the document is edited on after a stop");
    }

    /// <summary>
    /// An expression with no end: stopped at once inside its one match, in a Replace All with nothing changed, journaled or to undo, in a find with the matches up to it;
    /// a find step gives way to another request there; and one that is slow but ends is found and replaced, however long a match takes.
    /// </summary>
    private static void RunEndlessCheck(string path, string journals, Func<Action, DocxEditRefusal?> refusal)
    {
        DocxFindReplaceTest.WritePackage(path, string.Concat(new[] { "aab", new string('a', 60) + "!", "aab" }.Select(text => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")));
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        document.AttachJournal(journals);
        // a reference keeps .NET from cutting the search short, and a digit (any of many) is no landmark
        var find = new DocxExpressionFind(@"(a+)+\d\1", true, false);
        var watch = System.Diagnostics.Stopwatch.StartNew();
        foreach (int after in new[] { 0, 500, 3000 })      // before it begins, in the first look, and in one of the longer ones
        {
            using var stop = new System.Threading.CancellationTokenSource();
            if (after == 0) stop.Cancel(); else stop.CancelAfter(after);
            watch.Restart();
            DocxEditRefusal? replaced = refusal(() => document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 2, int.MaxValue, find, new DocxReplaceText("X", true, false)) { Stop = stop.Token }));
            TestReport.Check(replaced == DocxEditRefusal.Stopped && watch.ElapsedMilliseconds < after + 1000, $"an endless Replace All stopped after {after} ms: {replaced} in {watch.ElapsedMilliseconds} ms");
        }
        var either = new DocxExpressionFind(@"(a+)+\d\1|aab", true, false);
        foreach (bool isWaited in new[] { false, true })
        {
            document.IsWaitedFor = () => isWaited;
            watch.Restart();
            DocxPlainMatches step = document.FindPlain(either, 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, 50);
            while (step.NextBlock == 0 && watch.ElapsedMilliseconds < 1000) step = document.FindPlain(either, 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, 50);
            TestReport.Check(step.Places.SequenceEqual([0, 0]) && step.NextBlock == 1 && watch.ElapsedMilliseconds < 1000,
                $"an endless find's step ends{(isWaited ? " for another request" : "")}: {step.Places.Length / 2} match, on from block {step.NextBlock}, in {watch.ElapsedMilliseconds} ms");
            DocxPlainMatches again = document.FindPlain(either, 1, 0, int.MaxValue, int.MaxValue, int.MaxValue, 50);
            TestReport.Check(again.Places.Length == 0 && again.NextBlock == 1, "no further than its first block: asked for again from there");
            document.IsWaitedFor = null;
        }
        watch.Restart();
        DocxPlainMatches first = document.FindPlain(either, 0, 0, int.MaxValue, int.MaxValue, 1, 50);
        TestReport.Check(first.Places.SequenceEqual([0, 0]) && first.NextBlock == 1 && watch.ElapsedMilliseconds < 1000, $"as many as asked for stand before an endless match: it is not waited for ({watch.ElapsedMilliseconds} ms)");
        document.IsWaitedFor = () => true;
        var quick = new List<int>();
        watch.Restart();
        for (int next = 0; next >= 0 && watch.ElapsedMilliseconds < 10_000;)
        {
            DocxPlainMatches step = document.FindPlain(new DocxExpressionFind("a+b", true, false), next, 0, int.MaxValue, int.MaxValue, int.MaxValue, 50);
            quick.AddRange(step.Places);
            next = step.NextBlock;
        }
        TestReport.Check(quick.SequenceEqual([0, 0, 2, 0]), $"a quick expression finds all, step by step, though another request always waits: {string.Join(" ", quick)}");
        document.IsWaitedFor = null;
        TestReport.Check(document.FindTexts(0, 3).Texts[0] == "aab" && document.Undo() is null, "nothing was changed by it");
        TestReport.Check(document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 2, int.MaxValue, new DocxExpressionFind("a+b", true, false), new DocxReplaceText("X", true, false))).Replaced == 2, "the document is edited on after it");
        RunSlowCheck(path);
        RunFailureCheck(path);
        RunManySlowCheck(path);
    }

    /// <summary>
    /// More paragraphs without an end than processors, a find and a Replace All at them: the pool's threads stay free for all else, and the document closed, or changed by
    /// another program, is not held by the search that goes on.
    /// </summary>
    private static void RunManySlowCheck(string path)
    {
        int count = 4 * Environment.ProcessorCount;
        DocxFindReplaceTest.WritePackage(path, string.Concat(Enumerable.Range(0, count).Select(_ => $"<w:p><w:r><w:t>{new string('a', 60)}!</w:t></w:r></w:p>")));
        var find = new DocxExpressionFind(@"(a+)+\d\1", true, false);
        long longest = 0, steps = 0;
        void PoolAnswers(System.Diagnostics.Stopwatch until, int milliseconds)
        {
            while (until.ElapsedMilliseconds < milliseconds)
            {
                var asked = System.Diagnostics.Stopwatch.StartNew();
                System.Threading.Tasks.Task.Run(() => { }).Wait();
                longest = Math.Max(longest, asked.ElapsedMilliseconds);
                System.Threading.Thread.Sleep(5);
            }
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache") }))
        {
            document.ScanAhead(int.MaxValue);
            var watch = System.Diagnostics.Stopwatch.StartNew();
            var finding = new System.Threading.Thread(() => { for (; watch.ElapsedMilliseconds < 3000; steps++) document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, 100, 50); });
            finding.Start();
            PoolAnswers(watch, 3000);
            finding.Join();
            TestReport.Check(longest < 300 && steps > 10, $"{count} paragraphs without an end searched at once: other work of the pool waits {longest} ms at most, {steps} steps");
            using (var stop = new System.Threading.CancellationTokenSource(1500))
            {
                longest = 0;
                DocxEditRefusal? refused = null;
                var replacing = new System.Threading.Thread(() =>
                {
                    try { document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, count - 1, int.MaxValue, find, new DocxReplaceText("x", false, false)) { Stop = stop.Token }); }
                    catch (DocxEditRefusedException exception) { refused = exception.Reason; }
                });
                watch.Restart();
                replacing.Start();
                PoolAnswers(watch, 1400);
                replacing.Join();
                TestReport.Check(longest < 300 && refused == DocxEditRefusal.Stopped && watch.ElapsedMilliseconds < 2500, $"a Replace All at them, stopped after 1500 ms: {refused} after {watch.ElapsedMilliseconds} ms, other work of the pool waits {longest} ms at most");
            }
            document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, 100, 50);
            TestReport.Check(document.HeldFindsForTest == 1, "a search goes on after its step");
            File.SetLastWriteTimeUtc(path, new DateTime(2020, 1, 1));
            string changed = "not seen";
            try { document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, 100, 50); } catch (WordDocumentSourceChangedException) { changed = "seen"; }
            TestReport.Check(changed == "seen", $"the file changed by another program while a search goes on: {changed} at the next step");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, 100, 50);
            int held = document.HeldFindsForTest;
            document.Dispose();
            TestReport.Check(held == 1 && document.HeldFindsForTest == 0, "the document closed: its search is stopped with it");
        }
    }

    /// <summary>
    /// A Replace All that fails (a new text no document can hold) while another thread is at a match without an end: it fails at once, nothing changed. And a stop at a slow
    /// place after a longer one is seen at that place's own look, not at the longest look there was; no search left behind is told as an error nobody saw.
    /// </summary>
    private static void RunFailureCheck(string path)
    {
        int unseen = 0;
        EventHandler<System.Threading.Tasks.UnobservedTaskExceptionEventArgs> count = (_, told) => { System.Threading.Interlocked.Increment(ref unseen); told.SetObserved(); };
        System.Threading.Tasks.TaskScheduler.UnobservedTaskException += count;
        DocxFindReplaceTest.WritePackage(path, string.Concat(Enumerable.Range(0, 4000).Select(i => $"<w:p><w:r><w:t>{(i == 0 ? "aab & c" : i == 2500 ? new string('a', 60) + "!" : "line")}</w:t></w:r></w:p>".Replace("& ", "&amp; "))));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            var watch = System.Diagnostics.Stopwatch.StartNew();
            string failed = "";
            try { document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 3999, int.MaxValue, new DocxExpressionFind(@"(a+)+\d\1|aab", true, false), new DocxReplaceText("\u0001", false, false))); }
            catch (Exception exception) { failed = exception.GetType().Name; }
            TestReport.Check(failed.Length > 0 && watch.ElapsedMilliseconds < 1500 && document.FindTexts(0, 1).Texts[0] == "aab & c" && document.Undo() is null, $"a Replace All that fails beside an endless match: {failed} in {watch.ElapsedMilliseconds} ms, nothing changed");
        }
        System.Threading.Thread.Sleep(2500);      // the look of the thread left behind ends
        GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
        System.Threading.Tasks.TaskScheduler.UnobservedTaskException -= count;
        TestReport.Check(unseen == 0, $"{unseen} errors of searches left behind told as seen by nobody");
    }

    /// <summary>
    /// Find steps that end while their threads are inside long paragraphs, over and over, and complete searches between them: what is left behind touches nothing of a
    /// later search's (the characters are read into arrays of a pool, which one of them grows; given back twice, two searches read into the same one).
    /// </summary>
    private static void RunLeftBehindCheck(string path)
    {
        string[] texts = Enumerable.Range(0, 240).Select(i => $"ab{i} " + string.Concat(Enumerable.Range(0, 900 + 40 * (i % 50)).Select(k => $"w{(i * 31 + k) % 997} ")) + $"cd{i}").ToArray();
        DocxFindReplaceTest.WritePackage(path, string.Concat(texts.Select(text => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string expected = string.Join(" ", texts.SelectMany((text, block) => new[] { $"{block}:0", $"{block}:{text.LastIndexOf('c')}" }));
        int left = 0, wrong = 0, rounds = 0;
        string first = "";
        for (var watch = System.Diagnostics.Stopwatch.StartNew(); watch.ElapsedMilliseconds < 6000; rounds++)
        {
            // its matches are many and slow: the step ends at its 50 ms, with the threads inside paragraphs; the next find of the same finder stops them
            if (document.FindPlain(new DocxExpressionFind(@"(\w+ )+\1x|w(?=.*q)", true, false), 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, 50).NextBlock >= 0) left++;
            for (int again = 0; again < 3; again++)
            {
                var found = new List<string>();
                for (int next = 0; next >= 0;)
                {
                    DocxPlainMatches step = document.FindPlain(new DocxExpressionFind(@"ab\d+|cd\d+", true, false), next, 0, int.MaxValue, int.MaxValue, int.MaxValue, 50);
                    for (int i = 0; i < step.Places.Length; i += 2) found.Add($"{step.Places[i]}:{step.Places[i + 1]}");
                    next = step.NextBlock;
                }
                string got = string.Join(" ", found);
                if (got != expected && wrong++ == 0) first = $"{found.Count} for {2 * texts.Length}";
            }
        }
        TestReport.Check(left > rounds / 2 && wrong == 0, $"searches beside threads left behind: {rounds} rounds, {left} steps ended early, {wrong} searches wrong {first}");
    }

    /// <summary>A match that takes longer than the first look, in a text without and with a replacement made from it: the same result as if it had been quick.</summary>
    private static void RunSlowCheck(string path)
    {
        // each letter more doubles the time: as many as take over the first look (2 s) here
        int letters = 18;
        var watch = System.Diagnostics.Stopwatch.StartNew();
        for (; ; letters++)
        {
            watch.Restart();
            new System.Text.RegularExpressions.Regex(@"(a+)+\d\1").IsMatch(new string('a', letters) + "!");
            if (watch.ElapsedMilliseconds > 2500) break;
        }
        long once = watch.ElapsedMilliseconds;
        DocxFindReplaceTest.WritePackage(path, string.Concat(new[] { "xab", $"ab {new string('a', letters)}!ab", "ab" }.Select(text => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        var find = new DocxExpressionFind(@"(a+)+\d\1|(a)b", true, false);
        watch.Restart();
        DocxPlainMatches found = document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue);
        long finding = watch.ElapsedMilliseconds;
        TestReport.Check(found.Places.SequenceEqual([0, 1, 1, 0, 1, letters + 4, 2, 0]) && found.NextBlock == -1, $"a slow match ends like any other: {found.Places.Length / 2} matches in {finding} ms (tried once {once} ms)");
        RunHeldCheck(document, letters, finding);
        watch.Restart();
        DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 2, int.MaxValue, find, new DocxReplaceText("[$2]", true, false)));
        string?[] texts = document.FindTexts(0, 3).Texts;
        TestReport.Check(outcome.Replaced == 4 && texts.SequenceEqual(["x[a]", $"[a] {new string('a', letters)}![a]", "[a]"]), $"and is replaced, in {watch.ElapsedMilliseconds} ms");
    }

    /// <summary>
    /// Two finders at a slow match, step after step in turn, while another request always waits: both get to their ends, in about the time one takes, each step short.
    /// A search that goes on between its steps is not taken up for another text or another thing asked.
    /// </summary>
    private static void RunHeldCheck(DocxWindowedDocument document, int letters, long finding)
    {
        DocxExpressionFind Find(string more) => new(@"(a+)+\d\1|(a)b" + more, true, false);
        var watch = System.Diagnostics.Stopwatch.StartNew();
        document.IsWaitedFor = () => true;
        string[] finders = ["one", "two"];
        var next = new int[2];
        List<int>[] places = [[], []];
        long longest = 0;
        for (int turn = 0; next.Max() >= 0 && watch.ElapsedMilliseconds < 20 * finding; turn++)
        {
            int i = turn % 2;
            if (next[i] < 0) continue;
            long began = watch.ElapsedMilliseconds;
            DocxPlainMatches step = document.FindPlain(Find(i == 0 ? "" : "|q"), next[i], 0, int.MaxValue, int.MaxValue, 100 - places[i].Count, 50, null, false, finders[i]);
            longest = Math.Max(longest, watch.ElapsedMilliseconds - began);
            places[i].AddRange(step.Places);
            next[i] = step.NextBlock;
        }
        int[] expected = [0, 1, 1, 0, 1, letters + 4, 2, 0];
        TestReport.Check(next.Max() < 0 && places.All(expected.SequenceEqual) && longest < 1000, $"two finds in turn at a slow match, always asked to give way: both end in {watch.ElapsedMilliseconds} ms (one alone {finding}), the longest step {longest} ms");

        // the same with a line end in it, over the paragraphs joined
        var joined = new DocxExpressionFind(@"(a+)+\d\1|(b)\n", true, false);
        document.IsWaitedFor = null;
        watch.Restart();
        DocxPlainMatches whole = document.FindPlain(joined, 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue);
        long alone = watch.ElapsedMilliseconds;
        document.IsWaitedFor = () => true;
        var stepped = new List<int>();
        (int block, int offset, bool isGoingOn, longest) = (0, 0, false, 0);
        for (watch.Restart(); block >= 0 && watch.ElapsedMilliseconds < 20 * alone;)
        {
            long began = watch.ElapsedMilliseconds;
            DocxPlainMatches step = document.FindPlain(joined, block, offset, int.MaxValue, int.MaxValue, int.MaxValue, 50, start: new(0, 0, isGoingOn));
            longest = Math.Max(longest, watch.ElapsedMilliseconds - began);
            stepped.AddRange(step.Places);
            if (step.NextOffset >= 0) (offset, isGoingOn) = (step.NextOffset, true);
            else if (step.NextBlock != block) (offset, isGoingOn) = (0, false);
            block = step.NextBlock;
        }
        TestReport.Check(block < 0 && whole.Places.SequenceEqual([0, 2, 1, letters + 5]) && stepped.SequenceEqual(whole.Places) && longest < 1000, $"a slow match with a line end, always asked to give way: ends in {watch.ElapsedMilliseconds} ms (alone {alone}), the longest step {longest} ms, {stepped.Count / 2} matches");

        // the text changed while the search went on: what is found is the new text's
        DocxPlainMatches held = document.FindPlain(Find(""), 0, 0, int.MaxValue, int.MaxValue, 100, 50);
        for (watch.Restart(); held.NextBlock == 0 && watch.ElapsedMilliseconds < 1000;) held = document.FindPlain(Find(""), 0, 0, int.MaxValue, int.MaxValue, 100, 50);
        document.ApplyParagraphEdit(1, new DocxParagraphReplacePlain(0, 1, int.MaxValue, new DocxPlainFind("a", true, false), new DocxReplaceText("b", false, false)));
        DocxPlainMatches after = document.FindPlain(Find(""), 1, 0, int.MaxValue, int.MaxValue, 100, 50);
        document.Undo();
        DocxPlainMatches other = document.FindPlain(new DocxPlainFind("ab", true, false), 1, 0, int.MaxValue, int.MaxValue, 100, int.MaxValue);
        document.IsWaitedFor = null;
        TestReport.Check(held.NextBlock == 1 && after.Places.SequenceEqual([2, 0]) && other.Places.Take(4).SequenceEqual([1, 0, 1, letters + 4]), "a search that went on is not taken up for a changed text, nor for something else");
    }

    private static void RunCorpusChecks(string folder)
    {
        string data = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data");
        if (!Directory.Exists(data)) { Console.WriteLine("   Expressions: no test-data folder, not compared"); return; }
        string copy = Path.Combine(folder, "corpus.docx"), journals = Path.Combine(folder, "journals");
        (string Source, string With, bool IsExpression, bool PreservesCase)[] kinds =
            [(@"(\w)(\w+)", @"\U$1-$2", true, false), (@"\b[a-z\u05D0-\u05EA]", "<$&>", true, false), (@"\s+|\d", "_", true, false), ("^|$", "|", true, false), ("e", "xyz", false, true), (@"(\w+) (\w+)", "$2 $1", true, false)];
        int files = 0, matches = 0, different = 0, refused = 0;
        string firstDifference = "";
        static string[] Blocks(DocxWindowedDocument of) => Enumerable.Range(0, of.BlockCount).Select(of.BlockXml).ToArray();
        foreach (string file in Directory.EnumerateFiles(data, "*.docx", SearchOption.AllDirectories).OrderBy(name => name, StringComparer.Ordinal).ToList())
        {
            if (new FileInfo(file).Length > 300_000) continue;
            (string source, string withText, bool isExpression, bool preservesCase) = kinds[files % kinds.Length];
            DocxTextFind find = isExpression ? new DocxExpressionFind(source, true, false) : new DocxPlainFind(source, false, false);
            var with = new DocxReplaceText(withText, isExpression, preservesCase);
            var policy = new WordIndexPolicy { ForcedMode = files % 2 == 0 ? WordIndexMode.Sidecar : WordIndexMode.InMemory };
            bool isListedDone = false;
            try
            {
                DocxFindReplaceTest.CopyWithOwnTime(file, copy);
                if (Directory.Exists(journals)) Directory.Delete(journals, true);
                string expected;
                string[] before;
                DocxTextChange[] changes;
                using (DocxWindowedDocument listed = DocxWindowedDocument.Open(copy, policy))
                {
                    listed.ScanAhead(int.MaxValue);
                    if (listed.BlockCount is < 3 or > 3000) continue;
                    DocxFindTexts texts = listed.FindTexts(0, int.MaxValue);
                    changes = texts.Texts.SelectMany((text, block) =>
                    {
                        if (text is null) return [];
                        DocxBlockMatches found = find.Matches(text.AsSpan(), texts.Marks[block], 0, int.MaxValue, false, with);
                        return Enumerable.Range(0, found.Count).Select(i => new DocxTextChange(block, found.Starts![i], block, found.Starts[i] + (found.Lengths?[i] ?? find.Length), found.Texts?[i] ?? with.Fixed!));
                    }).ToArray();
                    if (changes.Length == 0) continue;
                    var stepped = new List<string>();
                    for (int from = 0; from >= 0;)
                    {
                        DocxPlainMatches step = listed.FindPlain(find, from, 0, int.MaxValue, int.MaxValue, 3, 0, with);
                        for (int i = 0; i < step.Places.Length / 2; i++) stepped.Add($"{step.Places[2 * i]}:{step.Places[2 * i + 1]}+{step.Lengths?[i] ?? find.Length}={step.Texts?[i] ?? with.Fixed}");
                        from = step.NextBlock;
                    }
                    List<string> all = changes.Select(change => $"{change.Block}:{change.Offset}+{change.EndOffset - change.Offset}={change.Text}").ToList();
                    if (!stepped.SequenceEqual(all) && different++ == 0) firstDifference = $"{Path.GetFileName(file)}: /{source}/ found otherwise in steps, {stepped.Count} for {all.Count}: only in steps {string.Join(" ", stepped.Except(all).Take(4))}, missing {string.Join(" ", all.Except(stepped).Take(4))}";
                    before = Blocks(listed);
                    listed.ApplyParagraphEdit(changes[0].Block, new DocxParagraphReplaceEach(changes[changes.Length - 1].EndBlock, changes));
                    expected = string.Join("|", Blocks(listed));
                    isListedDone = true;
                }
                using (DocxWindowedDocument document = DocxWindowedDocument.Open(copy, policy))
                {
                    document.ScanAhead(int.MaxValue);
                    document.AttachJournal(journals);
                    DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, find, with));
                    bool isSame = outcome.Replaced + outcome.LeftOutMatches == changes.Length && string.Join("|", Blocks(document)) == expected;
                    if (outcome.HasNoMatchLeft) isSame &= document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, 1, int.MaxValue).Places.Length == 0;
                    if (outcome.Changed) { document.Undo(); isSame &= Blocks(document).SequenceEqual(before); document.Redo(); isSame &= string.Join("|", Blocks(document)) == expected; }
                    if (!isSame && different++ == 0) firstDifference = $"{Path.GetFileName(file)}: /{source}/ replaced otherwise ({outcome.Replaced} for {changes.Length})";
                }
                using (DocxWindowedDocument replayed = DocxWindowedDocument.Open(copy, policy))
                {
                    replayed.ScanAhead(int.MaxValue);
                    if (replayed.AttachJournal(journals) == DocxEditJournalState.Recoverable && string.Join("|", Blocks(replayed)) != expected && different++ == 0) firstDifference = $"{Path.GetFileName(file)}: the journal replays otherwise";
                }
                matches += changes.Length;
            }
            catch (Exception e) when (e is DocxEditRefusedException or InvalidDataException or NotSupportedException or System.Xml.XmlException) { if (isListedDone && refused++ == 0) firstDifference += $" {Path.GetFileName(file)}: {e.Message}"; }
            finally { files++; }
        }
        TestReport.Check(different == 0 && refused == 0 && matches > 0, $"Replace All by an expression in one step as by its listed changes: {files} files, {matches} matches, {different} different, {refused} refused in one step only. {firstDifference}");
    }
}
