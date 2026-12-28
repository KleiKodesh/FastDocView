using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Find / replace in an edited document (the notebook's find widget): the in-document search's matching with real edit places,
/// find steps over paragraphs only; Replace one and Replace All as one undo step each; a line end refused; the journal replays a
/// Replace All without its query; the saved file holds it. The older find options (match case, whole word, regex): only their journal replay.
/// </summary>
public static class DocxFindReplaceTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("Docx find / replace: matching, find steps, Replace one / All, undo, journal, save");
        RunSearchChecks();
        RunDocumentChecks();
        RunReplaceEachChecks();
        RunContentControlChecks();
        RunReplaceEachInParagraphChecks();
        RunManyChangesChecks();
        RunTextReaderChecks();
        RunBlockSpansChecks();
        RunTextsOnlyIndexChecks();
        RunReplaceOverListsChecks();
        RunLineBreakInTextChecks();
        RunPlainFindChecks();
        DocxExpressionFindTest.Run();
        RunReplaceInBytesChecks();
        RunReadAheadChecks();
        RunStepEndChecks();
    }

    /// <summary>
    /// The body inflated ahead of a Replace All (DocxInflatedView) is the body: every span between checkpoints resumed on its own, at every
    /// bit a checkpoint can stand at in its byte, for deflate data of every kind of block; a step back and a read after its end too.
    /// </summary>
    private static void RunReadAheadChecks()
    {
        string path = Path.Combine(TestReport.OutputDirectory, "read-ahead.zip");
        var random = new Random(20261222);
        var leftovers = new HashSet<int>();
        bool isSame = true, isBackSame = true, isAfterSame = true;
        foreach (System.IO.Compression.CompressionLevel level in new[] { System.IO.Compression.CompressionLevel.Optimal, System.IO.Compression.CompressionLevel.Fastest, System.IO.Compression.CompressionLevel.NoCompression })
        {
            // text of a few words, with stretches of noise (stored blocks) and of one byte (long matches)
            var bytes = new byte[6_000_000];
            for (int at = 0; at < bytes.Length;)
            {
                int length = Math.Min(bytes.Length - at, random.Next(1, 60_000)), kind = random.Next(8);
                if (kind == 0) { var noise = new byte[length]; random.NextBytes(noise); noise.CopyTo(bytes, at); }
                else for (int k = 0; k < length; k++) bytes[at + k] = kind == 1 ? (byte)'x' : (byte)("<w:r><w:t>"[(k + kind) % 10] + (random.Next(5) == 0 ? random.Next(9) : 0));
                at += length;
            }
            File.Delete(path);
            using (var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create))
            using (Stream entry = zip.CreateEntry("body", level).Open()) entry.Write(bytes, 0, bytes.Length);
            using var package = new WordDocumentFileStream(path);
            SeekableDeflate.ZipEntryLocation location = SeekableDeflate.ZipEntryLocator.Locate(package, "body")!;
            if (!location.IsDeflate) continue;
            List<SeekableDeflate.DeflateCheckpoint> checkpoints = DocxEntryInflation.Run(package, location, (_, _) => { }, 40_000, default);
            foreach (SeekableDeflate.DeflateCheckpoint checkpoint in checkpoints) leftovers.Add(checkpoint.LeftoverBitCount);
            using var view = (DocxInflatedView)DocxEntryInflation.OpenView(package, location, checkpoints);
            var buffer = new byte[200_000];
            bool Reads(int from, int to)
            {
                view.Position = from;
                for (int at = from; at < to;)
                {
                    int read = view.Read(buffer, 0, Math.Min(to - at, random.Next(1, buffer.Length)));
                    if (read <= 0 || !buffer.AsSpan(0, read).SequenceEqual(bytes.AsSpan(at, read))) return false;
                    at += read;
                }
                return true;
            }
            view.BeginReadAhead();
            isSame &= Reads(0, bytes.Length);
            view.EndReadAhead();
            view.BeginReadAhead();
            isBackSame &= Reads(3_000_000, 4_000_000) && Reads(1_000_000, 1_500_000) && Reads(4_500_000, 5_000_000);
            view.EndReadAhead();
            isAfterSame &= Reads(2_000_000, 2_300_000);
        }
        TestReport.Check(isSame, "the body inflated ahead is the body, byte for byte");
        TestReport.Check(isBackSame, "a jump on and a step back while inflating ahead read the same bytes");
        TestReport.Check(isAfterSame, "a read after the read ahead ended is the same bytes");
        TestReport.Check(leftovers.Count == 8, $"checkpoints at every bit of a byte were resumed ({string.Join(",", leftovers.OrderBy(count => count))})");
        File.Delete(path);
    }

    /// <summary>A find's step ends after the batch under way when another request waits for the document, and goes on from there with nothing lost.</summary>
    private static void RunStepEndChecks()
    {
        string path = Path.Combine(TestReport.OutputDirectory, "find-step-end.docx");
        WritePackage(path, string.Concat(Enumerable.Range(0, 5000).Select(i => $"<w:p><w:r><w:t>word {i}</w:t></w:r></w:p>")));
        using var document = (DocxWindowedDocument)WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache") });
        document.ScanAhead(int.MaxValue);
        var find = new DocxPlainFind("word", true, false);
        int[] whole = document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue).Places;
        document.IsWaitedFor = () => true;
        var places = new List<int>();
        int steps = 0;
        for (int from = 0; from >= 0; steps++)
        {
            DocxPlainMatches found = document.FindPlain(find, from, 0, int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue);
            places.AddRange(found.Places);
            from = found.NextBlock;
        }
        TestReport.Check(whole.Length == 10_000 && steps > 1 && places.SequenceEqual(whole), $"a find that gives way after each batch finds the same places ({steps} steps)");
    }

    private static int _copies;

    /// <summary>The next document put in a copy's place, with a time of its own: an index is known by its file's length and time, and two test documents may share both.</summary>
    internal static void CopyWithOwnTime(string file, string copy)
    {
        File.Copy(file, copy, true);
        File.SetLastWriteTimeUtc(copy, new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(++_copies));
    }

    /// <summary>
    /// A Replace All brings the index along without reading the body: after it, its undo and redo, with small edits before and between,
    /// the index is the one a fresh scan makes. Over the test data's documents, held whole and read from the file.
    /// </summary>
    private static void RunTextsOnlyIndexChecks()
    {
        string data = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data");
        if (!Directory.Exists(data)) { Console.WriteLine("   Replace All's index: no test-data folder, not compared"); return; }
        string folder = Path.Combine(TestReport.OutputDirectory, "replace-each");
        Directory.CreateDirectory(folder);
        string copy = Path.Combine(folder, "replace-each-corpus.docx");
        int files = 0, replaced = 0, refused = 0, scans = 0, different = 0;
        string firstDifference = "";
        foreach (string file in Directory.EnumerateFiles(data, "*.docx", SearchOption.AllDirectories).OrderBy(name => name, StringComparer.Ordinal))
        {
            if (new FileInfo(file).Length > 300_000) continue;
            WordIndexMode mode = files % 3 == 0 ? WordIndexMode.Sidecar : WordIndexMode.InMemory;
            try
            {
                CopyWithOwnTime(file, copy);
                using DocxWindowedDocument document = DocxWindowedDocument.Open(copy, new WordIndexPolicy { ForcedMode = mode });
                document.ScanAhead(int.MaxValue);
                if (document.BlockCount is < 3 or > 3000) continue;
                files++;
                var random = new Random(files);
                bool held = false;
                void Compare(string step)
                {
                    if (!held || document.LiveIndexMatchesFreshScan(out string problem)) return;
                    if (different++ == 0) firstDifference = $"{Path.GetFileName(file)} ({mode}), {step}: {problem}";
                }
                void ReplaceAll(string with)
                {
                    string?[] texts = document.FindTexts(0, int.MaxValue).Texts;
                    var letters = texts.Where(text => text is { Length: > 0 }).SelectMany(text => text!.Where(char.IsLetter)).Distinct().ToArray();
                    if (letters.Length == 0) return;
                    char letter = letters[random.Next(letters.Length)];
                    var changes = new List<DocxTextChange>();
                    for (int block = 0; block < texts.Length; block++)
                        for (int at = 0; texts[block] is { } text && at + 2 <= text.Length; at++)
                            // two characters: often a match over two runs
                            if (text[at] == letter && text[at + 1] is not ('\n' or '\r' or '\x07' or '\uFFFC') && !char.IsSurrogate(text[at + 1])) { changes.Add(new(block, at, block, at + 2, with)); at++; }
                    if (changes.Count == 0) return;
                    int scansBefore = DocxWindowedDocument.WholeRescansForTest;
                    try { document.ApplyParagraphEdit(changes[0].Block, new DocxParagraphReplaceEach(changes[^1].EndBlock, changes.ToArray())); }
                    catch (DocxEditRefusedException) { refused++; return; }
                    held = true;
                    replaced++;
                    if (DocxWindowedDocument.WholeRescansForTest > scansBefore) scans++;
                    Compare($"Replace All '{letter}?' by '{with}'");
                }
                void SmallEdit()
                {
                    string?[] texts = document.FindTexts(0, int.MaxValue).Texts;
                    int block = random.Next(texts.Length);
                    if (texts[block] is not { Length: > 1 } text || text.Contains('\x07')) return;
                    try { document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(0, block, 0, random.Next(2) == 0 ? ["typed"] : ["typed", "and split"])); held = true; }
                    catch (DocxEditRefusedException) { return; }
                    Compare("a small edit");
                }
                if (files % 2 == 0) SmallEdit();
                ReplaceAll("REPLACED");
                SmallEdit();
                ReplaceAll("");
                ReplaceAll("x &amp; y");
                for (int undo = 0; undo < 5 && document.Undo() is not null; undo++) Compare($"undo {undo + 1}");
                for (int redo = 0; redo < 5 && document.Redo() is not null; redo++) Compare($"redo {redo + 1}");
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or EndOfStreamException || e is IOException) { }
        }
        TestReport.Check(files > 0 && replaced > 0 && different == 0,
            $"Replace All's index is a fresh scan's: {files} documents, {replaced} replaces ({refused} refused), {scans} by a whole scan, {different} different {firstDifference}");
    }

    /// <summary>
    /// Changes at known places made in one pass over the range, on several cores, and block by block (<see cref="DocxWindowedDocument.ManyChanges"/>): the same bytes, answer
    /// and refusal. Random ones over the test data's documents: inside a paragraph, across some, splitting one, in tables; held whole and read from the file, edited before too.
    /// </summary>
    private static void RunManyChangesChecks()
    {
        string data = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data");
        if (!Directory.Exists(data)) { Console.WriteLine("   Many changes: no test-data folder, not compared"); return; }
        string folder = Path.Combine(TestReport.OutputDirectory, "replace-each");
        Directory.CreateDirectory(folder);
        string copy = Path.Combine(folder, "replace-many-corpus.docx");
        int files = 0, made = 0, crossing = 0, refused = 0, different = 0, usual = DocxWindowedDocument.ManyChanges;
        string firstDifference = "";
        foreach (string file in Directory.EnumerateFiles(data, "*.docx", SearchOption.AllDirectories).OrderBy(name => name, StringComparer.Ordinal))
        {
            if (new FileInfo(file).Length > 300_000) continue;
            var random = new Random(files);
            var policy = new WordIndexPolicy { ForcedMode = files % 3 == 0 ? WordIndexMode.Sidecar : WordIndexMode.InMemory };
            DocxTextChange[]? changes = null;
            bool isEditedBefore = files % 2 == 0, takesCrossing = files % 5 < 2;
            string? Made(int manyFrom)
            {
                CopyWithOwnTime(file, copy);
                using DocxWindowedDocument document = DocxWindowedDocument.Open(copy, policy);
                document.ScanAhead(int.MaxValue);
                if (document.BlockCount is < 3 or > 3000) return null;
                if (isEditedBefore) try { document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, 0, 0, ["typed", "and split"])); } catch (DocxEditRefusedException) { }
                if (changes is null)
                {
                    DocxFindTexts texts = document.FindTexts(0, int.MaxValue);
                    var list = new List<DocxTextChange>();
                    for (int block = 0, from = 0; block < texts.Texts.Length; block++, from = 0)
                    {
                        if (texts.Texts[block] is not { } text) continue;
                        while (from < text.Length && random.Next(4) > 0)
                        {
                            int start = random.Next(from, text.Length), end = Math.Min(text.Length, start + random.Next(4));
                            if (text.AsSpan(start, end - start).IndexOfAny('\r', '\x07', '\uFFFC') >= 0 || (start < text.Length && char.IsLowSurrogate(text[start])) || (end < text.Length && char.IsLowSurrogate(text[end]))) break;
                            string with = new[] { "", "x", "long & <new> text", "\u05D0" }[random.Next(4)];
                            if (takesCrossing && random.Next(6) == 0) with += "\nnext";
                            if (takesCrossing && random.Next(6) == 0 && block + 1 < texts.Texts.Length && texts.Texts[block + 1] is { } next)
                            {
                                list.Add(new(block, start, block + 1, from = Math.Min(next.Length, random.Next(3)), with));
                                crossing++;
                                block++;
                                text = next;
                                continue;
                            }
                            list.Add(new(block, start, block, end, with));
                            from = end + 1;
                        }
                    }
                    if (list.Count == 0) return null;
                    changes = list.ToArray();
                }
                DocxWindowedDocument.ManyChanges = manyFrom;
                string answer;
                try
                {
                    DocxEditOutcome outcome = document.ApplyParagraphEdit(random.Next(2) == 0 ? changes[0].Block : 0, new DocxParagraphReplaceEach(changes[^1].EndBlock, changes));
                    answer = $"{outcome.Changed} {outcome.Replaced} {outcome.LeftOutMatches} {(document.LiveIndexMatchesFreshScan(out string problem) ? "" : problem)}";
                }
                catch (Exception e) when (e is DocxEditRefusedException or DocxPlaceOutsideParagraphException) { answer = $"{e.GetType().Name} {(e as DocxEditRefusedException)?.Reason} {(e as DocxEditRefusedException)?.Block} {e.Message}"; }
                finally { DocxWindowedDocument.ManyChanges = usual; }
                return answer + "|" + string.Join("|", Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
            }
            try
            {
                if (Made(int.MaxValue) is not { } one || Made(0) is not { } all) continue;
                files++;
                made += changes!.Length;
                if (one.StartsWith("Docx", StringComparison.Ordinal)) refused++;
                if (one != all && different++ == 0) firstDifference = $"{Path.GetFileName(file)}: {one.Substring(0, Math.Min(200, one.Length))} // {all.Substring(0, Math.Min(200, all.Length))}";
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or EndOfStreamException or IOException or System.Xml.XmlException) { }
        }
        TestReport.Check(files > 100 && refused < files / 2 && crossing > 100 && different == 0, $"many changes in one pass as block by block: {files} documents, {made} changes, {crossing} over a paragraph's end, {refused} refused alike, {different} different {firstDifference}");
    }

    /// <summary>
    /// --replace-each-time &lt;a big .docx&gt; &lt;text&gt;: the edit "replaceEach" for every match of the text, in ms: block by block, in one pass, and Replace All's own, eight times each, the middle ones
    /// on a fresh copy held open. For a comparison on one machine; the numbers that count are GitHub's.
    /// </summary>
    public static void RunReplaceEachTime(string path, string query)
    {
        var find = new DocxPlainFind(query, true, false);
        int usual = DocxWindowedDocument.ManyChanges;
        DocxWindowedDocument.VerifiesTreeBoundsForTest = false;      // as in the app: the checks read every block again
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "replace-each-time") });
        document.ScanAhead(int.MaxValue);
        int[] places = document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, int.MaxValue, int.MaxValue).Places;
        DocxTextChange[] changes = Enumerable.Range(0, places.Length / 2).Select(i => new DocxTextChange(places[2 * i], places[2 * i + 1], places[2 * i], places[2 * i + 1] + query.Length, "xyz")).ToArray();
        Console.WriteLine($"   {document.BlockCount} blocks, {changes.Length} matches in {changes.Select(change => change.Block).Distinct().Count()}");
        var each = new DocxParagraphReplaceEach(changes[^1].EndBlock, changes);
        var ways = new (string Name, List<double> Times, Func<double> Run)[]
        {
            ("block by block", [], () => Took(each, changes[0].Block, int.MaxValue)), ("one pass", [], () => Took(each, changes[0].Block, usual)),
            ("Replace All", [], () => Took(new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, find, new DocxReplaceText("xyz", false, false)), 0, usual)),
        };
        for (int round = 0; round < 8; round++) foreach (var way in ways) way.Times.Add(way.Run());
        foreach (var way in ways) Console.WriteLine($"   {way.Name}: {string.Join(" ", way.Times.Select(ms => ms.ToString("0")))}; the middle of the last six {way.Times.Skip(2).OrderBy(ms => ms).Skip(2).Take(2).Average():0} ms");

        double Took(DocxParagraphEdit edit, int block, int many)
        {
            DocxWindowedDocument.ManyChanges = many;
            var watch = System.Diagnostics.Stopwatch.StartNew();
            document.ApplyParagraphEdit(block, edit);
            double ms = watch.Elapsed.TotalMilliseconds;
            DocxWindowedDocument.ManyChanges = usual;
            if (Environment.GetEnvironmentVariable("KH_EDIT_TIMINGS") == "1") Console.WriteLine($"      {document.LastEditStages}");
            document.Undo();
            return ms;
        }
    }

    /// <summary>Changes made in a paragraph's bytes are, byte for byte, what the full editor makes of the same changes, in every paragraph of the test data.</summary>
    private static void RunReplaceInBytesChecks()
    {
        string data = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data");
        if (!Directory.Exists(data)) { Console.WriteLine("   Replace in the bytes: no test-data folder, not compared"); return; }
        int compared = 0, left = 0, different = 0, cut = 0;
        string firstDifference = "";
        var random = new Random(7);
        string[] put = ["", "x", "\u05D0\u05D1", "x \u05D0. ", "12", "(ab", " ", "a & <b>", "\u00A0z", "two words ", "a\tb", "\U0001F600"];
        int byWords = 0;
        (DocxTextFind, DocxReplaceText)[] searches =
        [
            (new DocxExpressionFind("([a-z]+)", true, false), new DocxReplaceText("\u05D0$1", true, false)), (new DocxExpressionFind("([\u05D0-\u05EA])([\u05D0-\u05EA])", true, false), new DocxReplaceText("$2x$1", true, false)),
            (new DocxExpressionFind("[ .]+", true, false), new DocxReplaceText(" ($&) ", true, false)), (new DocxExpressionFind("\\w(?=\\w)", true, false), new DocxReplaceText("\u05D1", true, false)),
            (new DocxExpressionFind("[ab]", false, false), new DocxReplaceText("\u05D0q", true, true)), (new DocxPlainFind("a", false, false), new DocxReplaceText("xy \u05D0", false, true)),
        ];
        var made = new DocxByteWriter();
        foreach (string file in Directory.EnumerateFiles(data, "*.docx", SearchOption.AllDirectories))
        {
            string xml;
            try
            {
                using var zip = System.IO.Compression.ZipFile.OpenRead(file);
                if (zip.GetEntry("word/document.xml") is not { } entry || entry.Length > 2_000_000) continue;
                using var text = new StreamReader(entry.Open());
                xml = text.ReadToEnd();
            }
            catch (Exception e) when (e is InvalidDataException or IOException or NotSupportedException) { continue; }
            if (xml.Contains("<!DOCTYPE")) continue;
            foreach (System.Text.RegularExpressions.Match match in System.Text.RegularExpressions.Regex.Matches(xml, @"<w:p(?: [^<>]*)?(?:/>|>(?:(?!<w:p[ >/]).)*?</w:p>)", System.Text.RegularExpressions.RegexOptions.Singleline))
            {
                if (!DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(match.Value), out string? whole, out _) || whole is not { Length: > 0 }) continue;
                if (Changes(whole) is { Length: > 0 } changes) Compare(match.Value, changes, Path.GetFileName(file));
                if (Found(whole) is { Length: > 0 } found) Compare(match.Value, found, Path.GetFileName(file));
            }
        }
        TestReport.Check(compared > 1000 && cut > 500 && different == 0, $"changes in the bytes are the full editor's: {compared} paragraphs, {cut} with runs cut by direction, {left} left to the full editor, {different} different {firstDifference}");
        // a run inside the run (a text box's), a look that was (w:rPrChange): neither is the run the text stands in
        const string Box = "<w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>q</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>";
        const string Was = "<w:rPrChange w:id=\"1\" w:author=\"a\"><w:rPr><w:rtl/></w:rPr></w:rPrChange>";
        foreach ((string xml, DocxTextChange change) in new[]
        {
            ($"<w:p><w:r>{Box}<w:t>one two</w:t></w:r></w:p>", new DocxTextChange(0, 4, 0, 7, "\u05D0\u05D1")),
            ($"<w:p><w:r><w:rPr><w:b/>{Was}</w:rPr><w:t>\u05D0\U0001F600</w:t></w:r></w:p>", new DocxTextChange(0, 0, 0, 1, "\u05D0\u05B7")),
        }) Compare(xml, [change], "a made paragraph");
        (compared, left, cut) = (0, 0, 0);
        string Pick(params string[] of) => of[random.Next(of.Length)];
        for (int i = 0; i < 80000; i++)
        {
            string Text() => string.Concat(Enumerable.Range(0, random.Next(1, 9)).Select(_ => Pick("a", "b", "\u05D0", "\u05D1", " ", ".", "(", ")", "1", "\U0001F600")));
            string Look() => Pick("", "", "<w:rPr/>", "<w:rPr><w:rtl/></w:rPr>", "<w:rPr><w:b/><w:rtl w:val=\"1\"/><w:lang w:bidi=\"he-IL\"/></w:rPr>", "<w:rPr><w:rtl w:val=\"0\"/></w:rPr>", "<w:rPr><w:rtl></w:rtl></w:rPr>", "<w:rPr><w:rtl/><w:rtl w:val=\"0\"/></w:rPr>", "<w:rPr><w:rtl w:val=\"0\"/><!-- --><w:rtl/></w:rPr>",
                $"<w:rPr><w:b/>{Was}</w:rPr>", $"<w:rPr><w:rtl/>{Was}</w:rPr>", "<w:rPr><w:rtl/><w:rPrChange w:id=\"2\" w:author=\"a\"><w:rPr/></w:rPrChange></w:rPr>", "<w:rPr><!-- <w:rtl/> --><w:b/></w:rPr>");
            string Run() => $"<w:r{Pick("", "", " w:rsidR=\"00A1\"")}>{Look()}{Pick("", "", "", Box, "<w:tab/>", "<w:t></w:t>", "<w:commentReference w:id=\"3\"/>")}<w:t{Pick("", " xml:space=\"preserve\"")}>{Text()}</w:t>{Pick("", "", "", Box, "<w:br/>", $"<w:t>{Text()}</w:t>")}</w:r>";
            string xml = "<w:p>" + Pick("", "<w:pPr><w:rPr><w:rtl/></w:rPr></w:pPr>") + string.Concat(Enumerable.Range(0, random.Next(1, 5)).Select(_ => random.Next(12) switch
            {
                0 => $"<w:ins w:id=\"4\" w:author=\"a\">{Run()}</w:ins>",
                1 => "<w:del w:id=\"5\" w:author=\"a\"><w:r><w:rPr><w:rtl/></w:rPr><w:delText>x</w:delText></w:r></w:del>",
                2 => $"<w:hyperlink w:anchor=\"b\">{Run()}{Run()}</w:hyperlink>",
                3 => "<w:commentRangeStart w:id=\"3\"/>",
                4 when random.Next(8) == 0 => "<w:r><w:t><![CDATA[a<w:r>]]></w:t></w:r>",
                _ => Run(),
            })) + "</w:p>";
            if (random.Next(10) == 0) xml = xml.Replace("<w:", "<x:").Replace("</w:", "</x:").Replace(" w:", " x:");
            string whole;
            try { whole = DocxParagraphEditor.Text(xml); }
            catch (DocxEditRefusedException) { continue; }
            if (whole.Length > 0 && Changes(whole, least: 1) is { Length: > 0 } changes) Compare(xml, changes, "a random paragraph");
            if (whole.Length > 0 && Found(whole) is { Length: > 0 } found) Compare(xml, found, "a random paragraph");
        }
        TestReport.Check(compared > 8000 && cut > 2000 && byWords > 10000 && different == 0, $"and of made ones with text boxes, former looks, deletions, comments, CDATA and another prefix: {compared} paragraphs ({byWords} matches of expressions and of a kept case), {cut} cut, {left} left, {different} different {firstDifference}");

        // an expression's matches, or those of a text whose case is kept: the new text is another at each
        DocxTextChange[] Found(string whole)
        {
            (DocxTextFind find, DocxReplaceText with) = searches[random.Next(searches.Length)];
            DocxBlockMatches matches = find.Matches(whole.AsSpan(), null, 0, int.MaxValue, false, with);
            byWords += matches.Count;
            return [.. Enumerable.Range(0, matches.Count).Select(i => new DocxTextChange(0, matches.Starts![i], 0, matches.Starts[i] + (matches.Lengths?[i] ?? find.Length), matches.Texts?[i] ?? with.Fixed!))];
        }

        DocxTextChange[] Changes(string whole, int least = 0)
        {
            var changes = new List<DocxTextChange>();
            for (int at = random.Next(4); at < whole.Length && changes.Count < 4 - 2 * least; at += random.Next(1, 12))
            {
                int to = Math.Min(whole.Length, at + random.Next(least, 4 - least));
                changes.Add(new(0, at, 0, to, put[random.Next(least, put.Length)]));
                at = to;
            }
            return [.. changes];
        }

        void Compare(string xml, DocxTextChange[] changes, string from)
        {
            byte[] bytes = System.Text.Encoding.UTF8.GetBytes(xml);
            var direction = new DocxParagraphDirection(random.Next(2) == 0, random.Next(4) == 0);
            if (!DocxParagraphText.TryReplaceEach(bytes, changes, new DocxDirectionCutter(_ => direction), made, out int textDelta)) { left++; return; }
            string expected;
            (int, int, string)[] places = [.. changes.Select(c => (c.Offset, c.EndOffset, c.Text))];
            try { expected = DocxTextDirection.Replaced(DocxParagraphEditor.ReplaceEach(xml, places), xml, places, _ => direction); }
            catch (Exception e) when (e is DocxEditRefusedException or DocxPlaceOutsideParagraphException) { expected = "refused: " + e.Message; }
            compared++;
            string found = System.Text.Encoding.UTF8.GetString(made.Written().ToArray());
            static int TextBytes(string of) => System.Text.RegularExpressions.Regex.Matches(of, "<w:t(?: [^>]*)?>([^<]*)</w:t>").Cast<System.Text.RegularExpressions.Match>().Sum(text => System.Text.Encoding.UTF8.GetByteCount(text.Groups[1].Value));
            bool isCut = !DocxTextOnlyChanges.OnlyTextsDiffer(bytes, made.Written(), out int delta);
            if (isCut) { cut++; delta = TextBytes(found) - TextBytes(xml); }
            bool isDeltaRight = delta == textDelta;
            if (found == expected && isDeltaRight) return;
            if (different++ == 0) firstDifference = $"{from}: '{found}' for '{expected}' ({textDelta}, {delta})";
        }
    }

    /// <summary>The blocks a find takes from the raw bytes are the index's, before an edit and after it, whatever is in the body.</summary>
    private static void RunBlockSpansChecks()
    {
        string data = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data");
        if (!Directory.Exists(data)) { Console.WriteLine("   the find's blocks: no test-data folder, not compared"); return; }
        static string Texts(DocxWindowedDocument document, int step, bool fromIndex)
        {
            var all = new System.Text.StringBuilder();
            for (int from = 0; ;)
            {
                DocxFindTexts found = document.FindTexts(from, step, null, fromIndex);
                for (int i = 0; i < found.Texts.Length; i++) all.Append(found.Texts[i] ?? "-").Append('|').Append(found.Marks[i] is { } marks ? string.Join(",", marks) : "-").Append('\n');
                if (found.ReachedEnd) return all.ToString();
                from = found.NextBlock;
            }
        }
        // tags that do not match (no program opens such a file): the raw bytes pair them by name, the index by depth, so they cut the blocks elsewhere; whatever the batch, the index's is told
        const string Unlike = "<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:pPr></w:pw:r><w:t>two</w:t></w:r></w:p><w:p><w:pPr></w:pPr><w:r><w:t>three</w:t></w:r></w:p><w:p><w:pPr></w:pPr></w:p>";
        TestReport.Check(DocxBlockSpans.Find(System.Text.Encoding.UTF8.GetBytes(Unlike), 0, 3, 5, out _) is null, "blocks the index counts otherwise are left to it");
        using (DocxWindowedDocument broken = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("unlike-tags.docx", "", Unlike), new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            broken.ScanAhead(int.MaxValue);
            string?[] ofIndex = broken.FindTexts(0, int.MaxValue, null, fromIndex: true).Texts;
            for (int size = 1; size <= 6; size++)
            {
                DocxWindowedDocument.SearchPieceBlocksForTest = size;
                try { TestReport.Check(broken.FindTexts(0, int.MaxValue).Texts.SequenceEqual(ofIndex), $"tags that do not match, read {size} blocks at a time: {string.Join("|", broken.FindTexts(0, int.MaxValue).Texts)}, the index has {string.Join("|", ofIndex)}"); }
                finally { DocxWindowedDocument.SearchPieceBlocksForTest = null; }
            }
        }
        TestReport.Check(DocxBlockSpans.Find("<w:p><w:pPr/></w:p ><w:p></w:p><w:p></w:p>"u8, 0, 2, 3, out _) is null, "an end tag with a space in it is left to the index");
        TestReport.Check(DocxBlockSpans.Find("<w:p><w:pPr></w:pPr></w:p><w:p/><w:p></w:p>"u8, 0, 2, 3, out _) is [(0, 0, 26), (1, 26, 6)], "paragraph properties do not end a paragraph");
        TestReport.Check(DocxBlockSpans.Find("<w:p/><w:sectPr><w:pgSz/><w:sectPrChange><w:sectPr/></w:sectPrChange></w:sectPr>"u8, 4, 2, 2, out WordDocumentBlockKind[] ends) is [(4, 0, 6), (5, 6, 74)] && ends[1] == WordDocumentBlockKind.Other,
            "the body's section, its last block, is told by the bytes");
        int files = 0, edited = 0, different = 0;
        string first = "";
        foreach (string file in Directory.EnumerateFiles(data, "*.docx", SearchOption.AllDirectories))
        {
            if (new FileInfo(file).Length > 2_000_000) continue;
            try
            {
                using DocxWindowedDocument document = DocxWindowedDocument.Open(file, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                document.ScanAhead(int.MaxValue);
                string expected = Texts(document, 1000, fromIndex: true);
                bool same = Texts(document, 1000, fromIndex: false) == expected && Texts(document, 7, fromIndex: false) == expected;
                files++;
                try
                {
                    document.ApplyParagraphEdit(0, new DocxParagraphSplit(0, 0));
                    edited++;
                    same &= Texts(document, 1000, fromIndex: false) == Texts(document, 1000, fromIndex: true);
                }
                catch (Exception e) when (e is DocxEditRefusedException or NotSupportedException) { }
                if (!same && different++ == 0) first = Path.GetFileName(file);
            }
            catch (Exception e) when (e is InvalidDataException or IOException or NotSupportedException or System.Xml.XmlException) { }
        }
        TestReport.Check(files > 0 && different == 0, $"the find's blocks are the index's: {files} files ({edited} after an edit too), {different} different {first}");
    }

    /// <summary>Where the new text goes among runs, note marks and breaks; many matches in one long paragraph; characters of two units.</summary>
    private static void RunReplaceEachInParagraphChecks()
    {
        static string R(string text, string properties = "") => $"<w:r>{properties}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";
        const string Bold = "<w:rPr><w:b/></w:rPr>", Mark = "<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"2\"/></w:r>";
        static string P(string content) => $"<w:p>{content}</w:p>";
        void Same(string xml, (int, int, string)[] changes, string expected, string what)
        {
            string made = DocxParagraphEditor.ReplaceEach(xml, changes);
            TestReport.Check(made == expected, $"{what}{(made == expected ? "" : $": {made}")}");
        }
        Same(P(R("word") + Mark + R(", next")), [(4, 5, ";")], P(R("word") + Mark + R("; next")), "the text after a note mark stays after it");
        Same(P(R("word") + Mark + R(", next")), [(0, 4, "term")], P(R("term") + Mark + R(", next")), "the text before a note mark stays before it");
        Same(P(R("foo ") + R("bar", Bold)), [(4, 7, "baz")], P(R("foo ") + R("baz", Bold)), "a match from a run's start takes that run's formatting");
        Same(P(R("foo ") + R("bar", Bold)), [(2, 6, "X")], P(R("foX") + R("r", Bold)), "a match over two runs takes the first one's");
        Same(P(R("ab") + R("cd", Bold)), [(0, 1, "1"), (1, 3, "2"), (3, 4, "3")], P(R("12") + R("3", Bold)), "changes one after another");
        Same(P("<w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r>"), [(0, 3, "a\nb!")], P("<w:r><w:t>a</w:t><w:br/><w:t>b!</w:t></w:r>"), "a line break put back as one");
        Same(P(R("ab")), [(0, 0, "-"), (1, 1, "-"), (2, 2, "-")], P(R("-a-b-")), "empty places");
        bool refused = false;
        try { DocxParagraphEditor.ReplaceEach(P(R("a\U0001F600b")), [(2, 3, "x")]); } catch (DocxPlaceOutsideParagraphException) { refused = true; }
        TestReport.Check(refused, "half a character of two units is refused");
        string longParagraph = P(R(string.Concat(Enumerable.Repeat("ab ", 20000))));
        var watch = System.Diagnostics.Stopwatch.StartNew();
        string many = DocxParagraphEditor.ReplaceEach(longParagraph, Enumerable.Range(0, 20000).Select(i => (3 * i, 3 * i + 2, "xyz")).ToArray());
        TestReport.Check(many == P(R(string.Concat(Enumerable.Repeat("xyz ", 20000)))) && watch.ElapsedMilliseconds < 1000, $"20,000 matches in one paragraph: {watch.ElapsedMilliseconds} ms");

        string folder = Path.Combine(TestReport.OutputDirectory, "replace-each");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "replace-each-table.docx");
        WritePackage(path, P(R("before")) + $"<w:tbl><w:tr><w:tc>{P(R("one a"))}</w:tc><w:tc>{P(R("one"))}</w:tc></w:tr></w:tbl>" + P(R("one, two")));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            static string Texts(DocxWindowedDocument of) => string.Join("|", of.FindTexts(0, 1000).Texts.Where(text => text is not null)).Replace('\x07', '#').Replace('\r', '/').Replace('\n', '~');
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceEach(1, [new(1, 0, 1, 3, "1")]));
            TestReport.Check(Texts(document) == "before|1 a#one|one, two", $"a replace that starts in a table: {Texts(document)}");
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceEach(2, [new(1, 4, 1, 7, "x\ny"), new(2, 0, 2, 3, "1\u20282\n3"), new(2, 3, 2, 5, "\n")]));
            TestReport.Check(Texts(document) == "before|1 a#x/y|1~2|3|two", $"line ends and breaks put in, cells too: {Texts(document)}");
            int block = -1;
            try { document.ApplyParagraphEdit(1, new DocxParagraphReplaceEach(1, [new(1, 90, 1, 95, "x")])); } catch (DocxPlaceOutsideParagraphException exception) { block = exception.Block; }
            TestReport.Check(block == 1, $"a place past a table's text names the table ({block})");
            TestReport.Check(document.FindTexts(0, 1000, "TWO").Texts.Count(text => text is not null) == 1, "only the blocks holding the text are handed over");
            document.SaveEdits();
        }
        using (DocxWindowedDocument saved = DocxWindowedDocument.Open(path))
        {
            saved.ScanAhead(int.MaxValue);
            string text = string.Join("|", saved.FindTexts(0, 1000).Texts.Where(t => t is not null)).Replace('\x07', '#').Replace('\r', '/').Replace('\n', '~');
            TestReport.Check(text == "before|1 a#x/y|1~2|3|two", $"saved and read again: {text}");
        }

        // far apart: what lies between is taken over, not copied; undo and redo give the same bytes
        string far = Path.Combine(folder, "replace-each-far.docx");
        WritePackage(far, P(R("one first")) + string.Concat(Enumerable.Range(0, 20000).Select(i => P(R($"paragraph {i} of ordinary text between the two matches")))) + P(R("one last")));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(far, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            string before = string.Join("|", document.FindTexts(0, 30000).Texts);
            int last = document.BlockCount - 1;
            while (document.FindTexts(last, 1).Texts[0] is null) last--;
            string middle = document.ParagraphText(10000);
            GC.Collect();
            long held = GC.GetTotalMemory(true);
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceEach(last, [new(0, 0, 0, 3, "1"), new(last, 0, last, 3, "1")]));
            long kept = GC.GetTotalMemory(true) - held;
            TestReport.Check(document.ParagraphText(0) == "1 first" && document.ParagraphText(last) == "1 last" && document.ParagraphText(10000) == middle, "two matches at the document's ends");
            TestReport.Check(kept < 1_500_000, $"what lies between them is not copied: {kept / 1024} KB kept");
            TestReport.Check(document.LiveTreeMatchesIndex(out string tree) && document.LiveIndexMatchesFreshScan(out tree), $"the index follows {tree}");
            document.Undo();
            TestReport.Check(before == string.Join("|", document.FindTexts(0, 30000).Texts), "undone");
            document.Redo();
            TestReport.Check(document.ParagraphText(last) == "1 last", "redone");
        }
    }

    /// <summary>The find's own reader of a paragraph's bytes gives the editor's text, in every .docx of the test data.</summary>
    private static void RunTextReaderChecks()
    {
        string data = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data");
        if (!Directory.Exists(data)) { Console.WriteLine("   the text reader: no test-data folder, not compared"); return; }
        int files = 0, read = 0, breaks = 0, left = 0, different = 0, besideLinks = 0, lost = 0;
        string firstDifference = "", firstLost = "";
        foreach (string file in Directory.EnumerateFiles(data, "*.docx", SearchOption.AllDirectories))
        {
            byte[] bytes;
            try
            {
                using var zip = System.IO.Compression.ZipFile.OpenRead(file);
                if (zip.GetEntry("word/document.xml") is not { } entry || entry.Length > 5_000_000) continue;
                using Stream stream = entry.Open();
                using var memory = new MemoryStream();
                stream.CopyTo(memory);
                bytes = memory.ToArray();
            }
            catch (Exception e) when (e is InvalidDataException or IOException or NotSupportedException) { continue; }
            files++;
            string xml = System.Text.Encoding.UTF8.GetString(bytes);
            if (xml.Contains("<!DOCTYPE")) continue;      // entities of its own: refused by both
            foreach (System.Text.RegularExpressions.Match match in System.Text.RegularExpressions.Regex.Matches(xml, @"<w:p(?: [^<>]*)?(?:/>|>(?:(?!<w:p[ >/]).)*?</w:p>)", System.Text.RegularExpressions.RegexOptions.Singleline))
            {
                if (match.Value.Contains("hyperlink", StringComparison.Ordinal) && DocxLinkEditTest.TextBesideLinks(match.Value) is { } beside)
                {
                    besideLinks++;
                    if (!DocxLinkEditTest.HoldsAll(match.Value, beside) && lost++ == 0) firstLost = $"{Path.GetFileName(file)}: {match.Value.Substring(0, Math.Min(400, match.Value.Length))}";
                }
                if (!DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(match.Value), out string? text, out int[]? marks)) { left++; continue; }
                string? expected;
                int[] places = [];
                try { expected = DocxParagraphEditor.Text(match.Value); places = DocxParagraphFind.MarkPlaces(match.Value); } catch (DocxEditRefusedException) { expected = null; }
                read++;
                breaks += places.Length / 2;
                if (text is not null && !places.SequenceEqual(marks ?? [])) text = $"marks {string.Join(",", marks ?? [])} for {string.Join(",", places)}: {text}";
                if (text == expected) continue;
                if (different++ == 0) firstDifference = $"{Path.GetFileName(file)}: '{text}' for '{expected}' in {match.Value.Substring(0, Math.Min(400, match.Value.Length))}";
            }
        }
        TestReport.Check(besideLinks > 0 && lost == 0, $"text beside links is found as before links' text was counted: {besideLinks} paragraphs, {lost} lost {firstLost}");
        TestReport.Check(read > 0 && breaks > 0 && different == 0, $"the find's reader gives the editor's text and the page and column breaks: {files} files, {read} paragraphs, {breaks} breaks, {left} left to the editor's, {different} different {firstDifference}");
    }

    /// <summary>The page's find: texts in steps, tables too; changes inside, across and splitting paragraphs as one undo step, replayed by the journal.</summary>
    private static void RunReplaceEachChecks()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "replace-each");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "replace-each-v1.docx");
        string journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        static string P(string text) => $"<w:p><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";
        WritePackage(path, P("one two one") + P("three") + P("four one") + $"<w:tbl><w:tr><w:tc>{P("one a")}{P("b one")}</w:tc><w:tc>{P("one")}</w:tc></w:tr></w:tbl>" + P("last one"));
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        static string Texts(DocxWindowedDocument document) => string.Join("|", document.FindTexts(0, 1000).Texts.Where(text => text is not null)).Replace('\r', '/').Replace('\x07', '#');
        const string Before = "one two one|three|four one|one a/b one#one|last one";
        const string After = "1 two X|Yree|four 1|1 a/b 1#1|last |1";
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(Texts(document) == Before, $"the texts, a table's cells too: {Texts(document)}");
            DocxFindTexts step = document.FindTexts(1, 2);
            TestReport.Check(step.Texts.SequenceEqual(["three", "four one"]) && step.NextBlock == 3 && !step.ReachedEnd, "a bounded step");
            DocxTextChange[] changes =
            [
                new(0, 0, 0, 3, "1"), new(0, 8, 1, 2, "X\nY"), new(2, 5, 2, 8, "1"),
                new(3, 0, 3, 3, "1"), new(3, 8, 3, 11, "1"), new(3, 12, 3, 15, "1"), new(4, 5, 4, 8, "\n1"),
            ];
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplaceEach(4, changes));
            TestReport.Check(outcome.Changed && outcome.Replaced == 7 && Texts(document) == After, $"changes inside, across and splitting paragraphs: {Texts(document)}");
            document.Undo();
            TestReport.Check(Texts(document) == Before, "one undo takes all back");
            document.Redo();
            TestReport.Check(Texts(document) == After, "redo");
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceEach(2, [new(1, 4, 2, 0, "-")]));
            TestReport.Check(Texts(document).StartsWith("1 two X|Yree-four 1|1 a/", StringComparison.Ordinal), $"a line end replaced joins the paragraphs: {Texts(document)}");
            bool refused = false;
            try { document.ApplyParagraphEdit(1, new DocxParagraphReplaceEach(2, [new(1, 4, 2, 1, "-")])); } catch (DocxEditRefusedException) { refused = true; }
            TestReport.Check(refused, "a match from the text into a table is refused, nothing changed");
            refused = false;
            try { document.ApplyParagraphEdit(0, new DocxParagraphReplaceEach(0, [new(0, 2, 0, 4, "a"), new(0, 3, 0, 5, "b")])); } catch (ArgumentException) { refused = true; }
            TestReport.Check(refused, "overlapping changes are refused");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && Texts(document).StartsWith("1 two X|Yree-four 1|1 a/b 1#1|last |1", StringComparison.Ordinal), $"the journal replays the replaces: {Texts(document)}");
        }
    }

    /// <summary>
    /// Block-level content controls: found and replaced as a table's cells are, nested ones and tables in them too; the text of a locked one,
    /// of one bound to data, of a prompt and of a list is found, left as it is and counted - one in a table's cell too.
    /// </summary>
    private static void RunContentControlChecks()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "replace-controls");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "controls.docx"), journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        static string P(string text) => $"<w:p><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";
        static string Control(string properties, string content) => $"<w:sdt><w:sdtPr>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>";
        static string Table(string content) => $"<w:tbl><w:tr><w:tc>{content}</w:tc></w:tr></w:tbl>";
        const string Locked = "<w:lock w:val=\"contentLocked\"/>";
        WritePackage(path, P("ab") + Control("<w:lock w:val=\"sdtLocked\"/>", P("ab one") + P("two") + Table(P("ab")) + Control("", P("x ab"))) + Control(Locked, P("ab ab") + Control("", P("ab")))
            + Control("<w:dataBinding w:xpath=\"/a\" w:storeItemID=\"{0}\"/>", P("ab")) + Control("<w:showingPlcHdr/>", P("ab")) + Control("<w:dropDownList><w:listItem w:value=\"ab\"/></w:dropDownList>", P("ab"))
            + Table(P("ab") + Control(Locked, P("ab"))) + P("last ab"));
        static string Texts(DocxWindowedDocument document) => string.Join("|", document.FindTexts(0, 1000).Texts.Select(text => text ?? "-")).Replace('\r', '/').Replace('\x07', '#');
        const string Before = "ab|-|ab one|two|ab|-|x ab|-|-|-|ab ab|-|ab|-|-|-|ab|-|-|ab|-|-|ab|-|ab/ab|last ab|-", After = "Q|-|Q one|two|Q|-|x Q|-|-|-|ab ab|-|ab|-|-|-|ab|-|-|ab|-|-|ab|-|Q/ab|last Q|-";
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(Texts(document) == Before, $"a content control's text is searched: {Texts(document)}");
            foreach (DocxTextFind find in new DocxTextFind[] { new DocxPlainFind("ab", true, false), new DocxExpressionFind("a(b)", true, false) })
            {
                TestReport.Check(document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, 100, int.MaxValue).Places.Length == 2 * 13, "every one is found, locked or not");
                DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, find, new DocxReplaceText("Q", false, false)));
                TestReport.Check(Texts(document) == After && outcome is { Replaced: 6, LeftOutMatches: 7, HasNoMatchLeft: false }, $"replaced but in the locked ones: {Texts(document)}, {outcome.Replaced} replaced, {outcome.LeftOutMatches} left out");
                document.Undo();
                TestReport.Check(Texts(document) == Before, "one undo takes all back");
            }
            DocxEditOutcome none = document.ApplyParagraphEdit(10, new DocxParagraphReplaceEach(10, [new(10, 0, 10, 2, "Q")]));
            TestReport.Check(!none.Changed && none is { Replaced: 0, LeftOutMatches: 1 }, "one in a locked control: nothing is changed, no undo step");
            document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, new DocxPlainFind("ab", true, false), new DocxReplaceText("Q", false, false)));
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && Texts(document) == After, $"the journal replays it: {Texts(document)}");
        }
    }

    /// <summary>A query language for the checks: words parted by spaces, standing together in order = one match, else each word on its own.</summary>
    private sealed class TestWords(params string[] words) : IWordSearchSpanQuery
    {
        public int CountMatches(string paragraph) => MatchSpans(paragraph).Count > 0 ? 1 : 0;
        public IReadOnlyList<WordSearchSpan> MatchSpans(string paragraph)
        {
            if (!words.All(word => paragraph.Split(' ').Contains(word))) return [];
            var found = new List<WordSearchSpan>();
            for (int at = 0; at < paragraph.Length;)
            {
                string together = string.Join(" ", words);
                if (string.CompareOrdinal(paragraph, at, together, 0, together.Length) == 0) { found.Add(new(at, together.Length)); at += together.Length; continue; }
                int end = paragraph.IndexOf(' ', at) is var space && space < 0 ? paragraph.Length : space;
                if (words.Contains(paragraph.Substring(at, end - at))) found.Add(new(at, end - at, IsReplaceable: false));
                at = end + 1;
            }
            return found;
        }
    }

    private static void RunSearchChecks()
    {
        static string Spans(string query, string text, IWordSearchSpanQuery? language = null)
            => string.Join(" ", new DocxParagraphSearch(query, language).SpansInText(text).Select(s => $"{s.Start},{s.Length}{(s.IsReplaceable ? "" : "-")}"));
        static void Same(string got, string want, string what) => TestReport.Check(got == want, $"{what}: {got}");
        Same(Spans("cat", "Cat concat CAT"), "0,3 7,3 11,3", "a word is a substring, letter case folded");
        Same(Spans("a.c", "abc a.c"), "4,3", "signs are text");
        Same(Spans("aa", "aaaa a"), "0,2 2,2", "matches never overlap");
        Same(Spans("ספר", "סֵפֶר הסֵּפֶרֹ"), "0,5 7,7", "niqqud ignored, and part of the match it stands in (its last letter's too)");
        Same(Spans("סֵפֶר", "ספר"), "0,3", "niqqud typed in the query is ignored");
        Same(Spans("בית־ספר", "בית ספר בית־ספר"), "0,7 8,7", "a maqaf is a space");
        Same(Spans("רש\"י", "רש״י רש”י"), "0,4 5,4", "quote glyphs folded");
        Same(Spans("ab", "a\nb ab"), "4,2", "never across a line break");
        Same(Spans(" ", "a b"), "", "an empty query finds nothing");
        Same(Spans("a b", "a\tb"), "0,3", "a tab is a space");
        var words = new TestWords("אב", "גד");
        Same(Spans("אב גד", "אָב־גָּד הו אב", words), "0,8 12,2-", "a language's places map back over marks and maqaf; a word apart is found, not replaceable");
        Same(Spans("הארץ", "הארץ׃ הארץ׀"), "0,4 6,4", "a sof pasuq or paseq after the match is not part of it");
        Same(Spans("אב גד", "אב<גד> אב&גד", words), "0,5 7,5", "angle brackets and & are text for the language, offsets kept");
        Same(Spans("אב גד", "הו\nאב גד", words), "3,5", "a language reads each line of the paragraph on its own");

        string p = $"<w:p {W}><w:r><w:t>one </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>two one</w:t></w:r></w:p>";
        string all = DocxParagraphSearch.ReplacePlaces(p, [0, 3, 8, 3], "$1");
        TestReport.Check(DocxParagraphEditor.Text(all) == "$1 two $1" && all.Contains("<w:b/>"), "replace in one paragraph, across runs, the replacement literal");
        bool refused = false;
        try { DocxParagraphSearch.ReplacePlaces(p, [0, 3], "a\nb"); } catch (DocxEditRefusedException) { refused = true; }
        TestReport.Check(refused, "a replacement with a line end is refused");
    }

    private static void RunDocumentChecks()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "find-replace");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "find-replace-v1.docx");
        string journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        var body = new System.Text.StringBuilder();
        for (int i = 0; i < 300; i++)
            body.Append(i == 150 ? "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>apple in a table</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
                                 : $"<w:p><w:r><w:t xml:space=\"preserve\">line {i} apple pie, apple</w:t></w:r></w:p>");
        WritePackage(path, body.ToString());
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        var find = new DocxParagraphSearch("apple");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            DocxFoundPlaces[] places = document.FindPlacesInParagraphs([7, 150, 9999], find);
            TestReport.Check(places[0].Text == "line 7 apple pie, apple" && places[0].Spans.SequenceEqual([new(7, 5), new(18, 5)]) && places[1].Spans.Count == 0 && places[2].Spans.Count == 0,
                             "the places in shown paragraphs, with their text; none in a table or past the end");
            DocxFindStep first = document.FindInParagraphs(0, 100, find);
            TestReport.Check(first.HitBlocks.Length == 100 && first.HitCounts.All(c => c == 2) && first.NextBlock == 100 && !first.ReachedEnd, "a find step: 100 blocks, 2 matches each");
            DocxFindStep rest = document.FindInParagraphs(100, 10000, find);
            TestReport.Check(rest.ReachedEnd && rest.NextBlock == -1 && !rest.HitBlocks.Contains(150) && rest.HitBlocks.Length == 199, "to the end; the table is not searched");
            DocxEditOutcome one = document.ApplyParagraphEdit(7, new DocxParagraphReplaceFound(7, find, "pear", Occurrence: 1));
            TestReport.Check(one.Replaced == 1 && document.ParagraphText(7) == "line 7 apple pie, pear", "Replace one: the second match only");
            int count = document.BlockCount;
            DocxEditOutcome all = document.ApplyParagraphEdit(0, new DocxParagraphReplaceFound(count - 2, find, "pear"));
            TestReport.Check(all.Replaced == 597 && document.ParagraphText(299) == "line 299 pear pie, pear" && document.BlockCount == count, "Replace All: every match, no block added");
            DocxEditOutcome apart = document.ApplyParagraphEdit(3, new DocxParagraphReplaceFound(3, new DocxParagraphSearch("pie, line", new TestWords("pie,", "line")), "x"));
            TestReport.Check(!apart.Changed && apart.Replaced == 0 && document.ParagraphText(3) == "line 3 pear pie, pear", "words apart are not replaced: no change, no undo step");
            document.Undo();
            TestReport.Check(document.ParagraphText(299) == "line 299 apple pie, apple" && document.ParagraphText(7) == "line 7 apple pie, pear", "one undo takes all of Replace All back");
            document.Redo();
            TestReport.Check(document.FindInParagraphs(0, 10000, find).HitBlocks.Length == 0, "redo: nothing left to find");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.ParagraphText(42) == "line 42 pear pie, pear",
                             "the journal replays Replace All");
            TestReport.Check(document.ParagraphText(7) == "line 7 pear pie, pear", "and Replace one");
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.ParagraphText(42) == "line 42 pear pie, pear" && document.FindInParagraphs(0, 10000, find).HitBlocks.Length == 0 && document.BlockXml(150).Contains("apple in a table"),
                             "saved: the file holds the replacements (the table's text untouched)");
        }
    }

    /// <summary>
    /// A replace over a line end can take an item into the list of the one before it. The second list restarts the same definition, so
    /// both items are "1." when scanned alone: the numbers after them must still be a fresh scan's, and after undo and redo too.
    /// </summary>
    private static void RunReplaceOverListsChecks()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "replace-each");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "replace-each-lists.docx");
        string numbering = $"<w:numbering {W}><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum>"
            + "<w:num w:numId=\"5\"><w:abstractNumId w:val=\"0\"/></w:num>"
            + "<w:num w:numId=\"6\"><w:abstractNumId w:val=\"0\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"1\"/></w:lvlOverride></w:num></w:numbering>";
        static string Item(int list, string text) => $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{list}\"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        string plain = $"<w:p><w:r><w:t>{new string('z', 1000)}</w:t></w:r></w:p>";
        string body = plain + string.Concat(Enumerable.Repeat(Item(5, "item"), 5)) + Item(5, "foo") + Item(6, "bar") + string.Concat(Enumerable.Repeat(plain, 900)) + Item(6, "later");
        foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar })
        {
            WritePackage(path, body, numbering);
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = mode });
            document.ScanAhead(int.MaxValue);
            string problem = "";
            document.ApplyParagraphEdit(6, new DocxParagraphReplaceEach(7, [new(6, 0, 7, 3, "x\ny")]));
            bool isSame = document.LiveIndexMatchesFreshScan(out problem);
            if (isSame) { document.Undo(); isSame = document.LiveIndexMatchesFreshScan(out problem); }
            if (isSame) { document.Redo(); isSame = document.LiveIndexMatchesFreshScan(out problem); }
            TestReport.Check(isSame, $"a replace that moves an item to another list ({mode}): the later numbers are a fresh scan's {problem}");
        }
    }

    /// <summary>
    /// The search made where the text is finds what a search over the texts handed over does, in whatever steps it goes; and Replace All in
    /// one step gives the bytes the same changes give when they are listed first, its undo and the journal's replay too.
    /// </summary>
    private static void RunPlainFindChecks()
    {
        static int[] Starts(string text, string query, bool matchCase, bool wholeWord) => new DocxPlainFind(query, matchCase, wholeWord).StartsIn(text.AsSpan(), null, 0, int.MaxValue)?.ToArray() ?? [];
        TestReport.Check(Starts("Kk\u212Aks", "k", false, false).SequenceEqual([0, 1, 2, 3]) && Starts("sS\u017F", "S", false, false).Length == 3 && Starts("Kk", "k", true, false).SequenceEqual([1]), "the letter case aside as a JavaScript expression reads it");
        TestReport.Check(Starts("aaaa", "aa", true, false).SequenceEqual([0, 2]) && Starts("ab cab ab", "ab", true, true).SequenceEqual([0, 7]) && Starts("ab\u0007ab", "ab", true, true).Length == 2, "none overlapping; whole words, a cell's end parts them");
        TestReport.Check(!DocxPlainFind.Reads("\u00E9", false) && DocxPlainFind.Reads("\u00E9", true) && !DocxPlainFind.Reads("\U0001F600", true) && !DocxPlainFind.Reads("a\nb", true) && DocxPlainFind.Reads("\u05D0 b", false), "what is left to the page");

        Directory.CreateDirectory(Path.Combine(TestReport.OutputDirectory, "replace-each"));
        string tableFirst = Path.Combine(TestReport.OutputDirectory, "replace-each", "replace-plain-table.docx");
        static string P(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";
        WritePackage(tableFirst, P("none") + $"<w:tbl><w:tr><w:tc>{P("ab ab")}</w:tc></w:tr></w:tbl>" + P("x ab"));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(tableFirst, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            DocxEditOutcome plainOutcome = document.ApplyParagraphEdit(1, new DocxParagraphReplacePlain(0, 2, int.MaxValue, new DocxPlainFind("ab", true, false), new DocxReplaceText("X", false, false)));
            int replaced = plainOutcome.Replaced;
            TestReport.Check(replaced == 3 && document.FindTexts(1, 1).Texts[0] == "X X", $"the first match in a table's cell ({replaced} replaced)");
            TestReport.Check(plainOutcome.ChangedBlocks is [1, 2], $"the blocks changed in place, joined: [{string.Join(",", plainOutcome.ChangedBlocks ?? [])}]");
        }
        string spread = Path.Combine(TestReport.OutputDirectory, "replace-each", "replace-plain-spread.docx");
        WritePackage(spread, string.Concat(Enumerable.Range(0, 2000).Select(i => P(i % 100 == 7 ? $"line {i} ab" : $"line {i}"))));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(spread, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 1999, int.MaxValue, new DocxPlainFind("ab", true, false), new DocxReplaceText("X", false, false)));
            int[] expected = Enumerable.Range(0, 20).SelectMany(k => new[] { 100 * k + 7, 100 * k + 7 }).ToArray();
            TestReport.Check(outcome.Replaced == 20 && outcome.ChangedBlocks is { } blocks && blocks.SequenceEqual(expected),
                             $"Replace All over spread matches: only the 20 changed blocks listed ({outcome.ChangedBlocks?.Length ?? -1} numbers)");
            document.Undo(out DocxUndoneChange? undoneChange); int[]? undone = undoneChange?.Blocks[0].ChangedBlocks;
            TestReport.Check(undone is not null && undone.SequenceEqual(expected), $"its undo lists the same 20 blocks ({undone?.Length ?? -1} numbers)");
            document.Redo(out DocxUndoneChange? redoneChange); int[]? redone = redoneChange?.Blocks[0].ChangedBlocks;
            TestReport.Check(redone is not null && redone.SequenceEqual(expected), $"its redo lists the same 20 blocks ({redone?.Length ?? -1} numbers)");
            DocxEditOutcome split = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 1999, int.MaxValue, new DocxPlainFind("X", true, false), new DocxReplaceText("a\nb", false, false)));
            TestReport.Check(split.Changed && split.ChangedBlocks is null, "a replace that adds paragraphs lists no blocks (the whole range is laid out)");
            document.Undo(out DocxUndoneChange? splitUndoneChange); int[]? splitUndone = splitUndoneChange?.Blocks[0].ChangedBlocks;
            TestReport.Check(splitUndone is null, "the undo of a replace that added paragraphs lists no blocks");
            int[] spreadOut = Enumerable.Range(0, DocxEditOutcome.MaxChangedBlockRanges + 1).Select(k => 2 * k).ToArray();
            static int[]? RangesOf(int[] blocks)
            {
                var ranges = new DocxWindowedDocument.ChangedBlockRanges(null);
                foreach (int block in blocks) ranges.Add(block, []);
                return ranges.Found();
            }
            TestReport.Check(RangesOf(spreadOut) is null, "more changed ranges than the bound: none listed");
            TestReport.Check(RangesOf([1, 2, 3, 7]) is [1, 3, 7, 7], "changed blocks joined into ranges");
            TestReport.Check(RangesOf([5, 2]) is null, "changed blocks out of order: none listed");
        }

        // whether a match is left in the range is told with the edit: one the new text makes counts, also one across its edge
        string left = Path.Combine(TestReport.OutputDirectory, "replace-each", "replace-plain-left.docx");
        WritePackage(left, P("x ab y") + P("aabb") + P("none"));
        foreach (string by in new[] { "X", "cd", "-ab-" })
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(left, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
            {
                document.ScanAhead(int.MaxValue);
                var find = new DocxPlainFind("ab", true, false);
                DocxEditOutcome one = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, find, new DocxReplaceText(by, false, false)));
                TestReport.Check(one.HasNoMatchLeft == (by != "-ab-"), $"replaced by '{by}': {(one.HasNoMatchLeft ? "no match left" : "a match may be left")}");
                DocxEditOutcome joined = document.ApplyParagraphEdit(1, new DocxParagraphReplacePlain(0, 1, int.MaxValue, find, new DocxReplaceText("", false, false)));
                TestReport.Check(!joined.HasNoMatchLeft && document.FindTexts(1, 1).Texts[0] == "ab", "a match made of what stood on both sides of the old one is told");
            }

        // the same for the blocks not read as plain paragraphs: one with a footnote's mark, a match over several runs, a table
        string leftOver = Path.Combine(TestReport.OutputDirectory, "replace-each", "replace-plain-left-others.docx");
        const string NoteMark = "<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"2\"/></w:r>";
        foreach ((string name, string body) in new[]
                 {
                     ("a footnote's mark", $"<w:p><w:r><w:t>x ab y</w:t></w:r>{NoteMark}<w:r><w:t> z</w:t></w:r></w:p>"),
                     ("a match over runs", "<w:p><w:r><w:t>x a</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>b y</w:t></w:r></w:p>"),
                     ("a table", "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>" + P("x ab y") + "</w:tc></w:tr></w:tbl>" + P("none")),
                     ("a content control", "<w:sdt><w:sdtPr/><w:sdtContent>" + P("x ab y") + "</w:sdtContent></w:sdt>" + P("none")),
                 })
        {
            WritePackage(leftOver, body);
            foreach (string by in new[] { "X", "-ab-" })
                using (DocxWindowedDocument document = DocxWindowedDocument.Open(leftOver, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
                {
                    document.ScanAhead(int.MaxValue);
                    var find = new DocxPlainFind("ab", true, false);
                    DocxEditOutcome one = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, document.BlockCount - 1, int.MaxValue, find, new DocxReplaceText(by, false, false)));
                    bool isLeft = document.FindPlain(find, 0, 0, int.MaxValue, int.MaxValue, 1, int.MaxValue).Places.Length > 0;
                    TestReport.Check(one.Replaced == 1 && one.HasNoMatchLeft == (by == "X") && isLeft != one.HasNoMatchLeft, $"{name}, replaced by '{by}': {(one.HasNoMatchLeft ? "no match left" : "a match may be left")}");
                }
        }

        // a table with a locked control in it: what was left out is told, and is a match left
        WritePackage(leftOver, "<w:tbl><w:tr><w:tc>" + P("ab") + "<w:sdt><w:sdtPr><w:lock w:val=\"contentLocked\"/></w:sdtPr><w:sdtContent>" + P("ab ab") + "</w:sdtContent></w:sdt></w:tc></w:tr></w:tbl>" + P("none"));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(leftOver, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            DocxEditOutcome each = document.ApplyParagraphEdit(0, new DocxParagraphReplaceEach(0, [new(0, 0, 0, 2, "Q"), new(0, 3, 0, 5, "Q"), new(0, 6, 0, 8, "Q")]));
            TestReport.Check(each is { Replaced: 1, LeftOutMatches: 2 } && document.FindTexts(0, 1).Texts[0]!.StartsWith("Q\rab ab", StringComparison.Ordinal), $"a locked control in one table: {document.FindTexts(0, 1).Texts[0]}, {each.Replaced} replaced, {each.LeftOutMatches} left out");
        }

        // headings renamed: not a texts-only step (the outline changes), the block count kept - its undo and redo still list the blocks
        string headings = Path.Combine(TestReport.OutputDirectory, "replace-each", "replace-plain-headings.docx");
        WritePackage(headings, string.Concat(Enumerable.Range(0, 300).Select(i => i % 50 == 3
            ? $"<w:p><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:r><w:t>part {i} ab</w:t></w:r></w:p>" : P($"line {i}"))));
        string headingJournals = Path.Combine(TestReport.OutputDirectory, "replace-each", "headings-journals");
        if (Directory.Exists(headingJournals)) Directory.Delete(headingJournals, true);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(headings, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(headingJournals);
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, 299, int.MaxValue, new DocxPlainFind("ab", true, false), new DocxReplaceText("X", false, false)));
            int[] expected = Enumerable.Range(0, 6).SelectMany(k => new[] { 50 * k + 3, 50 * k + 3 }).ToArray();
            TestReport.Check(outcome.ChangedBlocks is { } blocks && blocks.SequenceEqual(expected), $"Replace All over headings lists the 6 blocks ({outcome.ChangedBlocks?.Length ?? -1} numbers)");
            document.Undo(out DocxUndoneChange? undoneChange); int[]? undone = undoneChange?.Blocks[0].ChangedBlocks;
            TestReport.Check(undone is not null && undone.SequenceEqual(expected), $"its undo lists the same 6 blocks ({undone?.Length ?? -1} numbers)");
            TestReport.Check(document.FindTexts(3, 3).Texts[0] == "part 3 ab" && document.FindTexts(253, 253).Texts[0] == "part 253 ab" && document.FindTexts(4, 4).Texts[0] == "line 4",
                             "the undo put the headings' texts back; a block not matched is as it was");
            document.Redo(out DocxUndoneChange? redoneChange); int[]? redone = redoneChange?.Blocks[0].ChangedBlocks;
            TestReport.Check(redone is not null && redone.SequenceEqual(expected), $"its redo lists the same 6 blocks ({redone?.Length ?? -1} numbers)");
            TestReport.Check(document.FindTexts(3, 3).Texts[0] == "part 3 X" && document.FindTexts(253, 253).Texts[0] == "part 253 X" && document.FindTexts(4, 4).Texts[0] == "line 4",
                             "the redo put the replacement back; a block not matched is as it was");
        }
        // reopened: the journal replays the Replace All as an edit (ReplaceEachLocked again), so its undo tells the blocks too;
        // null would be allowed (the page then lays out the whole range), a wrong list never
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(headings, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory }))
        {
            document.ScanAhead(int.MaxValue);
            int[] expected = Enumerable.Range(0, 6).SelectMany(k => new[] { 50 * k + 3, 50 * k + 3 }).ToArray();
            TestReport.Check(document.AttachJournal(headingJournals) == DocxEditJournalState.Recoverable && document.FindTexts(3, 3).Texts[0] == "part 3 X", "the journal replays the Replace All over headings");
            document.Undo(out DocxUndoneChange? undoneChange); int[]? undone = undoneChange?.Blocks[0].ChangedBlocks;
            TestReport.Check(document.FindTexts(3, 3).Texts[0] == "part 3 ab" && document.FindTexts(153, 153).Texts[0] == "part 153 ab" && document.FindTexts(4, 4).Texts[0] == "line 4" && (undone is null || undone.SequenceEqual(expected)),
                             $"the undo after the replay takes it back and tells {(undone is null ? "no blocks (the whole range)" : $"the same {undone.Length / 2} blocks")}");
        }

        string data = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data");
        if (!Directory.Exists(data)) { Console.WriteLine("   Plain find: no test-data folder, not compared"); return; }
        string folder = Path.Combine(TestReport.OutputDirectory, "replace-each");
        Directory.CreateDirectory(folder);
        string copy = Path.Combine(folder, "replace-plain-corpus.docx"), journals = Path.Combine(folder, "plain-journals");
        int files = 0, matches = 0, different = 0, refused = 0, toldNoneLeft = 0;
        string firstDifference = "";
        foreach (string file in Directory.EnumerateFiles(data, "*.docx", SearchOption.AllDirectories).OrderBy(name => name, StringComparer.Ordinal).ToList())
        {
            if (new FileInfo(file).Length > 300_000) continue;
            bool isListedDone = false;
            var policy = new WordIndexPolicy { ForcedMode = files % 3 == 0 ? WordIndexMode.Sidecar : WordIndexMode.InMemory };
            try
            {
                CopyWithOwnTime(file, copy);
                if (Directory.Exists(journals)) Directory.Delete(journals, true);
                string expected, query;
                string[] before;
                int[] places;
                static string[] Blocks(DocxWindowedDocument of) => Enumerable.Range(0, of.BlockCount).Select(of.BlockXml).ToArray();
                using (DocxWindowedDocument listed = DocxWindowedDocument.Open(copy, policy))
                {
                    listed.ScanAhead(int.MaxValue);
                    if (listed.BlockCount is < 3 or > 3000) continue;
                    DocxFindTexts texts = listed.FindTexts(0, int.MaxValue);
                    if (texts.Texts.FirstOrDefault(text => text is { Length: > 4 } && DocxPlainFind.Reads(text.Substring(1, 2), false)) is not { } sample) continue;
                    query = sample.Substring(1, 2);
                    var find = new DocxPlainFind(query, files % 2 == 0, files % 4 == 1);
                    places = texts.Texts.SelectMany((text, block) => (text is null ? null : find.StartsIn(text.AsSpan(), texts.Marks[block], 0, int.MaxValue))?.SelectMany(start => new[] { block, start }) ?? []).ToArray();
                    if (places.Length == 0) continue;
                    var stepped = new List<int>();
                    for (int from = 0; from >= 0;)
                    {
                        DocxPlainMatches step = listed.FindPlain(find, from, 0, int.MaxValue, int.MaxValue, 3, 0);
                        stepped.AddRange(step.Places);
                        from = step.NextBlock;
                    }
                    if (!stepped.SequenceEqual(places) && different++ == 0) firstDifference = $"{Path.GetFileName(file)}: found {stepped.Count / 2} for {places.Length / 2}";
                    before = Blocks(listed);
                    listed.ApplyParagraphEdit(places[0], new DocxParagraphReplaceEach(places[places.Length - 2], Enumerable.Range(0, places.Length / 2)
                        .Select(i => new DocxTextChange(places[2 * i], places[2 * i + 1], places[2 * i], places[2 * i + 1] + query.Length, "xyz")).ToArray()));
                    expected = string.Join("|", Blocks(listed));
                    isListedDone = true;
                }
                using (DocxWindowedDocument plain = DocxWindowedDocument.Open(copy, policy))
                {
                    plain.ScanAhead(int.MaxValue);
                    plain.AttachJournal(journals);
                    // the range from the document's start: the blocks before the first match are no part of the edit
                    DocxEditOutcome outcome = plain.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(0, plain.BlockCount - 1, int.MaxValue, new DocxPlainFind(query, files % 2 == 0, files % 4 == 1), new DocxReplaceText("xyz", false, false)));
                    bool isSame = outcome.Replaced + outcome.LeftOutMatches == places.Length / 2 && string.Join("|", Blocks(plain)) == expected;
                    if (outcome.HasNoMatchLeft)
                    {
                        toldNoneLeft++;
                        isSame &= plain.FindPlain(new DocxPlainFind(query, files % 2 == 0, files % 4 == 1), 0, 0, int.MaxValue, int.MaxValue, 1, int.MaxValue).Places.Length == 0;
                    }
                    if (outcome.Changed) { plain.Undo(); isSame &= Blocks(plain).SequenceEqual(before); plain.Redo(); isSame &= string.Join("|", Blocks(plain)) == expected; }
                    if (!isSame && different++ == 0) firstDifference = $"{Path.GetFileName(file)}: '{query}' replaced otherwise ({outcome.Replaced})";
                }
                using (DocxWindowedDocument replayed = DocxWindowedDocument.Open(copy, policy))
                {
                    replayed.ScanAhead(int.MaxValue);
                    if (replayed.AttachJournal(journals) == DocxEditJournalState.Recoverable && string.Join("|", Blocks(replayed)) != expected && different++ == 0) firstDifference = $"{Path.GetFileName(file)}: the journal replays otherwise";
                }
                files++;
                matches += places.Length / 2;
            }
            catch (Exception e) when (e is DocxEditRefusedException or InvalidDataException or NotSupportedException or System.Xml.XmlException) { if (isListedDone && refused++ == 0) firstDifference += $" {Path.GetFileName(file)}: {e.Message}"; }
        }
        TestReport.Check(toldNoneLeft > files / 2, $"no match left: told for {toldNoneLeft} of {files} documents, none of them had one");
        TestReport.Check(files > 100 && different == 0 && refused == 0, $"found and replaced in one step as when listed first: {files} documents, {matches} matches, {refused} refused only in one step, {different} different {firstDifference}");
    }

    /// <summary>A U+2028 in the replace text is a line break in every paragraph, whichever way it is edited.</summary>
    private static void RunLineBreakInTextChecks()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "replace-each");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "replace-each-breaks.docx");
        WritePackage(path, string.Concat(Enumerable.Repeat("<w:p><w:r><w:t>abc</w:t></w:r></w:p>", 5)));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceEach(4, Enumerable.Range(0, 5).Select(i => new DocxTextChange(i, 1, i, 2, "1\u20282")).ToArray()));
        string[] blocks = Enumerable.Range(0, 5).Select(document.BlockXml).ToArray();
        TestReport.Check(blocks.All(xml => xml.Contains("<w:br/>") && !xml.Contains('\u2028')), $"a line break put in five paragraphs is a w:br in each: {blocks.FirstOrDefault(xml => !xml.Contains("<w:br/>"))}");
    }

    internal static void WritePackage(string path, string body, string? numbering = null)
    {
        File.Delete(path);
        using System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create);
        void Entry(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/document.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
        if (numbering is null) return;
        Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/></Relationships>");
        Entry("word/numbering.xml", numbering);
    }
}
