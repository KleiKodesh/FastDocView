using System.Diagnostics;
using System.Text.RegularExpressions;

namespace FastDocView.Tests;

/// <summary>
/// The .doc data of the paged view (docs/paged-view/PAGINATION-CONTRACT.md): each section's page layout (paper height,
/// columns, break type, header / footer distances, page number restart, title page, direction) from the Sepx, kept in the
/// index; the pagination attributes of paragraphs and rows; page / column break markers.
/// </summary>
public static class DocBinaryPagedViewDataTest
{
    private static string RepositoryRoot => Path.GetDirectoryName(TestReport.OutputDirectory)!;

    /// <param name="scanFolder">A folder of .doc files to dump the paged-view data of (finding fixtures); null: the checks only.</param>
    public static void Run(string? scanFolder = null)
    {
        TestReport.Step(".doc paged-view data");
        if (scanFolder is not null) Scan(scanFolder);
        Sections();
        SettledSections();
        Attributes();
        Breaks();
        PagePlacedShapes();
        VerticalAlignment();
        PageBorders();
        FootnoteSeparator();
        CachedIndexRoundTrip();
        Sample();
    }

    // while the index is scanned on demand, a block below SettledBlockCount has the section the finished index gives it
    private static void SettledSections()
    {
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "samples", "dor-hamelaktim-shabbat.doc"));
        if (!File.Exists(path)) { TestReport.Check(false, "samples/dor-hamelaktim-shabbat.doc present"); return; }
        string cache = Path.Combine(TestReport.OutputDirectory, "index-settled-sections");
        if (Directory.Exists(cache)) Directory.Delete(cache, true);
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = cache, IndexesOnDemand = true });
        var sectioned = (FastDocView.DocBinary.DocBinaryWindowedDocument)document;
        static WordDocumentSection At(IReadOnlyList<WordDocumentSection> sections, int block) => sections.Last(section => section.FirstBlockIndex <= block);
        var seen = new List<(int Block, WordDocumentSection Section)>();
        int steps = 0;
        while (!document.IsIndexComplete)
        {
            document.ScanAhead(700);
            // as the paged view asks: how far first, the sections after it
            int settled = sectioned.SettledBlockCount;
            IReadOnlyList<WordDocumentSection> sections = sectioned.Sections;
            for (int block = Math.Max(0, settled - 700); block < settled; block += 50) seen.Add((block, At(sections, block)));
            if (settled > 0) seen.Add((settled - 1, At(sections, settled - 1)));
            steps++;
        }
        IReadOnlyList<WordDocumentSection> final = sectioned.Sections;
        int different = seen.Count(one => !one.Section.Equals(At(final, one.Block)));
        TestReport.Check(steps > 20 && different == 0, $"blocks below the settled count have their final section while the index grows ({steps} steps, {seen.Count} blocks, {different} different)");
        TestReport.Check(sectioned.SettledBlockCount == document.KnownBlockCount, "every block is settled once the index is complete");
    }

    // sprmSVjc per section (test-data/paged-sides/vertical-alignment-v2.doc, LibreOffice's save of the .docx: center, bottom,
    // top), also from the saved index (format 16)
    private static void VerticalAlignment()
    {
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-sides", "vertical-alignment-v2.doc"));
        if (!File.Exists(path)) { TestReport.Check(false, "test-data/paged-sides/vertical-alignment-v2.doc present"); return; }
        var sidecar = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-valign-doc"), ForcedMode = WordIndexMode.Sidecar };
        try { Directory.Delete(sidecar.CacheDirectory!, true); } catch (DirectoryNotFoundException) { }
        for (int pass = 0; pass < 2; pass++)
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, sidecar);
            while (!document.IsIndexComplete) document.ScanAhead(1000);
            string got = string.Join(" ", document.Sections.Select(section => section.VerticalAlignment));
            TestReport.Check(got == "Center Bottom Top", $".doc ({(pass == 0 ? "first open" : "reopen from the saved index")}): sprmSVjc per section (got [{got}])");
        }
    }

    // sprmSBrc* / sprmSPgbProp per section (test-data/paged-borders/page-borders-v1.doc, Word's own save of the .docx): the same
    // borders as the .docx, also from the saved index (format 17)
    private static void PageBorders()
    {
        string path = Fixture(Path.Combine("paged-borders", "page-borders-v1.doc"));
        if (!File.Exists(path)) { TestReport.Check(false, "test-data/paged-borders/page-borders-v1.doc present"); return; }
        var sidecar = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-borders-doc"), ForcedMode = WordIndexMode.Sidecar };
        try { Directory.Delete(sidecar.CacheDirectory!, true); } catch (DirectoryNotFoundException) { }
        for (int pass = 0; pass < 2; pass++)
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, sidecar);
            while (!document.IsIndexComplete) document.ScanAhead(1000);
            string Describe(WordDocumentPageBorders b) => $"{(b.IsFromPageEdge ? "page" : "text")} {b.Top.Style}/{b.Top.WidthEighths}/{b.Top.Color}/{b.Top.SpacePoints} {b.Right.Style} {b.Display}";
            string got = string.Join(" | ", document.Sections.Select(section => Describe(section.PageBorders)));
            TestReport.Check(got == "page single/12/FF0000/24 single AllPages | text double/24/0000FF/4 double AllPages",
                $".doc ({(pass == 0 ? "first open" : "reopen from the saved index")}): sprmSBrc* / sprmSPgbProp per section (got [{got}])");
        }
    }

    // header story 0, the footnote separator: Word's PDF of hon-yosef.doc starts the notes 28.25 pt below its paragraph's top -
    // a 13 pt Calibri line at 1.15 (line-height 1.404) and 10 pt after, the story's own formatting
    private static void FootnoteSeparator()
    {
        string path = Fixture(Path.Combine("paged-real", "hon-yosef.doc"));
        if (!File.Exists(path)) { TestReport.Check(false, "test-data/paged-real/hon-yosef.doc present"); return; }
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        string? html = (document as IWordDocumentWithNoteSeparator)?.RenderFootnoteSeparator();
        TestReport.Check(html is not null && html.Contains("margin-bottom:10pt;") && html.Contains("line-height:1.4038;") && html.Contains("font-size:13pt;"),
            $".doc: the footnote separator story (header story 0) with its own paragraph formatting (got {html})");
        string plain = Fixture(Path.Combine("paged-sides", "plain-margins-v1.doc"));
        using IWordWindowedDocument none = WordWindowedDocumentOpener.Open(plain, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        TestReport.Check((none as IWordDocumentWithNoteSeparator)?.RenderFootnoteSeparator() is null, ".doc without a separator story of its own: none (the default height)");
    }

    // The cover page of test-data/paged-real/hon-yosef.doc: two shapes placed from the page edge (FSPA bx 1 / by 1) that the
    // text runs through (wr 3; LibreOffice ww8graf.cxx:2421-2436, 2733-2738) carry their page position for the paged view
    private static void PagePlacedShapes()
    {
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-real", "hon-yosef.doc"));
        if (!File.Exists(path)) { TestReport.Check(false, "test-data/paged-real/hon-yosef.doc present"); return; }
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        string html = document.RenderBlocks(0, 1)[0].Html;
        TestReport.Check(html.Contains("--page-left:172.65;--page-left-origin:page;--page-top:16.85;--page-top-origin:page;")
                         && html.Contains("--page-left:16.65;--page-left-origin:page;--page-top:16.85;--page-top-origin:page;"),
            ".doc: shapes placed from the page edge that the text runs through carry their page position (xaLeft / yaTop of the FSPA)");
    }

    private static string Fixture(string relativePath) => Path.Combine(RepositoryRoot, "test-data", relativePath);

    private static IWordWindowedDocument Open(string path, WordIndexPolicy? policy = null)
    {
        IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy ?? new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        while (!document.IsIndexComplete) document.ScanAhead(100_000);
        return document;
    }

    private static List<string> BlockHtml(IWordWindowedDocument document)
        => document.RenderBlocks(0, document.BlockCount).Select(block => block.Html).ToList();

    private static int Count(IEnumerable<string> html, string text) => html.Sum(block => Regex.Matches(block, Regex.Escape(text)).Count);

    /// <summary>Section layouts of real files (test-data), checked against their Sepx as dumped by <see cref="Scan"/>.</summary>
    private static void Sections()
    {
        void Check(string relativePath, Func<IReadOnlyList<WordDocumentSection>, bool> expectation, string what)
        {
            string path = Fixture(relativePath);
            if (!File.Exists(path)) { TestReport.Check(false, $"{relativePath} not found"); return; }
            using IWordWindowedDocument document = Open(path);
            TestReport.Check(expectation(document.Sections), $"{relativePath}: {what} - {string.Join(" | ", document.Sections.Take(4).Select(Describe))}{(document.Sections.Count > 4 ? $" ... ({document.Sections.Count})" : "")}");
        }
        Check("apache-poi/Bug53453Section.doc", s => s.Count == 2 && s[0] is { FirstBlockIndex: 0, Start: WordDocumentSectionStart.NextPage, ColumnCount: 1, PageWidthTwips: 11906, PageHeightTwips: 16838 }
                                                     && s[1] is { FirstBlockIndex: 2, Start: WordDocumentSectionStart.Continuous, ColumnCount: 3, ColumnSpacingTwips: 708, HeaderDistanceTwips: 708, FooterDistanceTwips: 708 },
              "a continuous section with 3 columns (sprmSCcolumns 2, sprmSDxaColumns 708) after a one-column one; A4 (sprmSYaPage)");
        Check("libreoffice/sw/qa/extras/ww8export/data/n652364.doc", s => s.Count == 2 && s[0] is { ColumnCount: 2, HasColumnSeparator: false }
                                                     && s[1] is { FirstBlockIndex: 3, Start: WordDocumentSectionStart.NextColumn, ColumnCount: 2, ColumnSpacingTwips: 720, HasColumnSeparator: true },
              "sprmSBkc 1 (new column), sprmSLBetween (a line between the columns)");
        Check("libreoffice/sw/qa/extras/ww8export/data/tdf99120.doc", s => s.Count == 2 && s[1] is { FirstBlockIndex: 2, Start: WordDocumentSectionStart.OddPage },
              "sprmSBkc 4 (odd page)");
        Check("apache-poi/53379.doc", s => s.Count == 8 && s[0] is { PageWidthTwips: 12240, PageHeightTwips: 15840, PageNumberStart: 1, HeaderDistanceTwips: 544, FooterDistanceTwips: 533 }
                                          && s[1] is { FirstBlockIndex: 177, PageWidthTwips: 15840, PageHeightTwips: 12240, TextWidthTwips: 13320, PageNumberStart: -1 },
              "a landscape section stores its turned paper size; sprmSFPgnRestart + sprmSPgnStart97 1 on the first; header / footer distances");
        Check("libreoffice/sw/qa/extras/ww8export/data/tdf119232_startEvenPage.doc", s => s.Count == 1 && s[0] is { Start: WordDocumentSectionStart.NextPage, PageNumberStart: 2 },
              "a first section starting on an even page without a restart numbers from 2 (LibreOffice ww8par6.cxx:1127-1133); its start is a new page");
        Check("apache-poi/DiffFirstPageHeadFoot.doc", s => s.Count == 1 && s[0] is { HasTitlePage: true, HeaderDistanceTwips: 708, IsRightToLeft: false, PageNumberStart: -1 },
              "sprmSFTitlePage; no page number restart: -1");
        Check("apache-tika/testDocumentLink.doc", s => s.Count == 1 && s[0].IsRightToLeft, "sprmSFBiDi: a right-to-left section");
        Check("libreoffice/sw/qa/core/data/ww8/pass/forcepoint-layout-1.doc", s => s.Count > 100 && s.All(section => section.ColumnCount >= 1 && section.PageWidthTwips > 0 && section.PageHeightTwips > 0)
                                                     && s.Skip(1).All(section => section.Start != WordDocumentSectionStart.Continuous || section.FirstBlockIndex > 0),
              "many sections: every one starting a page stays in the list");
    }

    /// <summary>
    /// The STSH base chain: a synthetic style sheet (Normal; "Keep" based on it with sprmPFKeepFollow 1 and sprmPFWidowControl 0;
    /// "Child" based on "Keep" with sprmPFKeep 1) resolves "Child" to all three; a direct sprm then turns one off.
    /// </summary>
    private static void StyleChain()
    {
        static byte[] Std(int builtInId, int baseIndex, string name, byte[] paragraphSprms, int istd)
        {
            var std = new List<byte>();
            std.AddRange(BitConverter.GetBytes((ushort)builtInId));
            std.AddRange(BitConverter.GetBytes((ushort)(1 | (baseIndex << 4))));    // stk 1 = paragraph style, istdBase
            std.AddRange(BitConverter.GetBytes((ushort)2));                         // cupx: paragraph + character UPX
            std.AddRange(new byte[4]);                                              // the rest of a 10-byte StdfBase
            std.AddRange(BitConverter.GetBytes((ushort)name.Length));
            std.AddRange(System.Text.Encoding.Unicode.GetBytes(name));
            std.AddRange(new byte[2]);
            if (std.Count % 2 != 0) std.Add(0);
            var papx = new List<byte>(BitConverter.GetBytes((ushort)istd));
            papx.AddRange(paragraphSprms);
            std.AddRange(BitConverter.GetBytes((ushort)papx.Count));
            std.AddRange(papx);
            if (std.Count % 2 != 0) std.Add(0);
            std.AddRange(BitConverter.GetBytes((ushort)0));                         // an empty character UPX
            var record = new List<byte>(BitConverter.GetBytes((ushort)std.Count));
            record.AddRange(std);
            return record.ToArray();
        }
        var stsh = new List<byte>();
        stsh.AddRange(BitConverter.GetBytes((ushort)4));                            // cbStshi
        stsh.AddRange(BitConverter.GetBytes((ushort)3));                            // cstd
        stsh.AddRange(BitConverter.GetBytes((ushort)10));                           // cbSTDBaseInFile
        stsh.AddRange(Std(0, 0xFFF, "Normal", [], 0));
        stsh.AddRange(Std(0xFFE, 0, "Keep", [0x06, 0x24, 0x01, 0x31, 0x24, 0x00], 1));
        stsh.AddRange(Std(0xFFE, 1, "Child", [0x05, 0x24, 0x01], 2));
        var styles = new DocBinary.DocBinaryStyleSheet(new MemoryStream(stsh.ToArray()), (0, (uint)stsh.Count));
        var child = styles.ResolveParagraphPagination(2);
        var direct = DocBinary.DocBinaryParagraphPaginationSprms.Apply(child, [0x06, 0x24, 0x00], 0, 3);
        TestReport.Check(styles.ResolveParagraphPagination(0) == DocBinary.DocBinaryParagraphPaginationSprms.Default
                         && DocBinary.DocBinaryParagraphPaginationSprms.Attributes(child) == "data-keep-next data-keep-lines data-widow-control=\"0\""
                         && DocBinary.DocBinaryParagraphPaginationSprms.Attributes(direct) == "data-keep-lines data-widow-control=\"0\"",
                         $"STSH chain: Normal {styles.ResolveParagraphPagination(0)}, Child (based on Keep) {child}, a direct sprmPFKeepFollow 0 then {direct}");
    }

    /// <summary>Pagination attributes: paragraph keep / widow / page break before (style chain applied), rows' cant-split / header row.</summary>
    private static void Attributes()
    {
        StyleChain();
        void Check(string relativePath, Func<List<string>, bool> expectation, string what)
        {
            string path = Fixture(relativePath);
            if (!File.Exists(path)) { TestReport.Check(false, $"{relativePath} not found"); return; }
            using IWordWindowedDocument document = Open(path);
            List<string> html = BlockHtml(document);
            TestReport.Check(expectation(html), $"{relativePath}: {what}");
        }
        Check("apache-poi/Bug45877.doc", html => Count(html, "data-keep-next") == 3 && Count(html, "data-page-break-before") == 4,
              "sprmPFKeepFollow on 3 paragraphs, sprmPFPageBreakBefore on 4");
        Check("libreoffice/sw/qa/core/data/ww8/pass/tdf57532-1.doc", html => html.Count == 21 && html.All(block => block.Contains("data-widow-control=\"0\"")),
              "sprmPFWidowControl 0: every paragraph (on by default, LibreOffice ww8par2.cxx:3760-3764)");
        Check("apache-poi/53446.doc", html => Count(html, "data-keep-lines") == 51 && Count(html, "data-keep-next") == 61 && Count(html, "data-keep-next data-keep-lines>") >= 18
                                              && html.Where(block => block.StartsWith("<table", StringComparison.Ordinal)).All(row => !Regex.IsMatch(row, "<(p|h[1-6])[^>]*data-keep")),
              "sprmPFKeep / sprmPFKeepFollow (on its headings), none on paragraphs inside table rows");
        Check("libreoffice/sw/qa/core/layout/data/tdf122894-4.doc", html => html.Sum(one => Regex.Matches(one, "<tr[^>]* data-cant-split").Count) == 5,
              "sprmTFCantSplit: data-cant-split on 5 rows' <tr>");
        Check("apache-poi/59322.doc", html => Count(html, "<tr data-header-row") == 1, "sprmTTableHeader: data-header-row on the <tr>");
        Check("apache-poi/Bug53453Section.doc", html => !html.Any(block => block.Contains("data-keep") || block.Contains("data-widow") || block.Contains("data-page-break")),
              "a document without them: no pagination attribute");
    }

    /// <summary>0x0C page breaks (not section marks) and 0x0E column breaks as markers; none in table rows.</summary>
    private static void Breaks()
    {
        string path = Fixture("libreoffice/sw/qa/extras/ww8export/data/tdf99120.doc");
        if (File.Exists(path))
        {
            using IWordWindowedDocument document = Open(path);
            List<string> html = BlockHtml(document);
            int[] marked = html.Select((block, i) => (block, i)).Where(b => b.block.Contains("<span class=\"page-break\"></span>")).Select(b => b.i).ToArray();
            // a page break is a character of its paragraph (block index format 18): the paragraph after it is no block of its own
            TestReport.Check(marked.SequenceEqual([1, 3]) && html[1].Contains("<span class=\"page-break\"></span>Page 2</p>", StringComparison.Ordinal),
                             $"tdf99120.doc: page breaks (0x0C) at the start of the paragraphs they open (blocks 1 and 3), the section mark ending block 2 none: [{string.Join(",", marked)}]");
        }
        else TestReport.Check(false, "tdf99120.doc not found");

        path = Fixture("libreoffice/sw/qa/core/data/ww8/pass/forcepoint-layout-1.doc");
        if (File.Exists(path))
        {
            using IWordWindowedDocument document = Open(path);
            List<string> html = BlockHtml(document);
            int columnBreaks = Count(html, "<span class=\"column-break\"></span>");
            bool noneInRows = html.Where(block => block.StartsWith("<table", StringComparison.Ordinal)).All(row => !row.Contains("-break\"></span>"));
            TestReport.Check(columnBreaks > 0 && noneInRows, $"forcepoint-layout-1.doc: {columnBreaks} column breaks (0x0E) marked, none inside table rows");
        }
        else TestReport.Check(false, "forcepoint-layout-1.doc not found");
    }

    /// <summary>The sections a cold index pass reads equal the ones a reopen loads from the sidecar (index format 15).</summary>
    private static void CachedIndexRoundTrip()
    {
        foreach (string relativePath in new[] { "apache-poi/53379.doc", "libreoffice/sw/qa/core/data/ww8/pass/forcepoint-layout-1.doc", "libreoffice/sw/qa/extras/ww8export/data/n652364.doc" })
        {
            string path = Fixture(relativePath);
            if (!File.Exists(path)) { TestReport.Check(false, $"{relativePath} not found"); continue; }
            string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-paged-doc");
            if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
            var policy = new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.Sidecar };
            List<WordDocumentSection> cold, cached;
            bool wasCached;
            using (IWordWindowedDocument document = Open(path, policy)) cold = document.Sections.ToList();
            using (IWordWindowedDocument document = Open(path, policy))
            {
                cached = document.Sections.ToList();
                wasCached = document is DocBinary.DocBinaryWindowedDocument { Decision.HasCachedIndex: true };
            }
            TestReport.Check(wasCached && cold.Count > 0 && cold.SequenceEqual(cached), $"{relativePath}: {cold.Count} section(s) cold = from the sidecar (cache used: {wasCached})");
        }
    }

    private static readonly Regex AttributePattern = new("data-keep-next|data-keep-lines|data-widow-control=\"0\"|data-page-break-before|data-cant-split|data-header-row|class=\"page-break\"|class=\"column-break\"", RegexOptions.Compiled);

    /// <summary>Every .doc under a folder: its sections that differ from a plain page, and how often each attribute / marker appears.</summary>
    private static void Scan(string folder)
    {
        foreach (string path in Directory.EnumerateFiles(folder, "*.doc", SearchOption.AllDirectories).OrderBy(p => p, StringComparer.Ordinal))
        {
            try
            {
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                while (!document.IsIndexComplete) document.ScanAhead(100_000);
                var counts = new SortedDictionary<string, int>(StringComparer.Ordinal);
                for (int first = 0; first < document.BlockCount && first < 5000; first += 200)
                    foreach (WordDocumentBlockHtml block in document.RenderBlocks(first, 200))
                        foreach (Match match in AttributePattern.Matches(block.Html))
                            counts[match.Value] = counts.TryGetValue(match.Value, out int n) ? n + 1 : 1;
                string sections = string.Join(" | ", document.Sections.Select(Describe));
                Console.WriteLine($"SCAN {Path.GetRelativePath(folder, path)} blocks={document.BlockCount} sections={document.Sections.Count} [{sections}] {string.Join(" ", counts.Select(c => c.Key + "=" + c.Value))}");
            }
            catch (Exception exception) { Console.WriteLine($"SCAN {Path.GetRelativePath(folder, path)} ERROR {exception.GetType().Name}: {exception.Message}"); }
        }
    }

    private static string Describe(WordDocumentSection s)
        => $"b{s.FirstBlockIndex} {s.PageWidthTwips}x{s.PageHeightTwips} w{s.TextWidthTwips} {s.Start} col{s.ColumnCount}/{s.ColumnSpacingTwips}{(s.HasColumnSeparator ? "|" : "")}"
           + $" hf{s.HeaderDistanceTwips}/{s.FooterDistanceTwips}{(s.HasTitlePage ? " title" : "")}{(s.IsRightToLeft ? " rtl" : "")}{(s.PageNumberStart >= 0 ? " pg" + s.PageNumberStart : "")}";

    /// <summary>samples/*.doc: section count and the cold index time (a fresh cache folder, the whole index built), 3 runs.</summary>
    private static void Sample()
    {
        foreach (string path in Directory.Exists(Path.Combine(RepositoryRoot, "samples")) ? Directory.GetFiles(Path.Combine(RepositoryRoot, "samples"), "*.doc") : [])
        {
            var times = new List<double>();
            int sectionCount = 0, blockCount = 0;
            for (int run = 0; run < 3; run++)
            {
                string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-paged-doc-sample");
                if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
                var watch = Stopwatch.StartNew();
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = cache });
                while (!document.IsIndexComplete) document.ScanAhead(100_000);
                sectionCount = document.Sections.Count;
                blockCount = document.BlockCount;
                times.Add(watch.Elapsed.TotalMilliseconds);
            }
            TestReport.Check(sectionCount > 0, $"{Path.GetFileName(path)}: {blockCount} blocks, {sectionCount} section(s), cold index {string.Join(" / ", times.Select(t => t.ToString("0")))} ms");
        }
    }
}
