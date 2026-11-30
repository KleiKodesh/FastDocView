using System.Diagnostics;
using System.Text.RegularExpressions;
using FastDocView.DocBinary;

namespace FastDocView.Tests;

/// <summary>
/// .doc headers and footers for the paged view (docs/paged-view/PAGINATION-CONTRACT.md §4): each section's story ids from
/// Plcfhdd (first / even / default, inherited from the previous section when empty), the page number format (sprmSNfcPgn),
/// Dop fFacingPages, and each story rendered on its own (page fields as placeholders). Real files from test-data.
/// </summary>
public static class DocBinaryHeadersFootersTest
{
    private static string RepositoryRoot => Path.GetDirectoryName(TestReport.OutputDirectory)!;
    private static string Fixture(string relativePath) => Path.Combine(RepositoryRoot, "test-data", relativePath);
    private static readonly Regex Tags = new("<[^>]+>", RegexOptions.Compiled);

    /// <param name="scanFolder">A folder of .doc files to dump the header data of (finding fixtures); null: the checks only.</param>
    public static void Run(string? scanFolder = null)
    {
        TestReport.Step(".doc headers / footers");
        if (scanFolder is not null) { Scan(scanFolder); return; }
        Checks();
        CachedIndexRoundTrip();
        Sample();
    }

    private static DocBinaryWindowedDocument Open(string path, WordIndexPolicy? policy = null)
    {
        IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy ?? new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        while (!document.IsIndexComplete) document.ScanAhead(100_000);
        return (DocBinaryWindowedDocument)document;
    }

    /// <summary>A story's visible text: tags dropped, entities decoded, a placeholder as "#".</summary>
    private static string Text(DocBinaryWindowedDocument document, int id)
        => document.RenderHeaderFooter(id) is { } html ? System.Net.WebUtility.HtmlDecode(Tags.Replace(html.Html.Replace("</p>", "\n"), "")).Trim() : "";

    private static string Describe(DocBinaryWindowedDocument document)
        => string.Join(" | ", document.Sections.Select(s =>
            $"b{s.FirstBlockIndex}{(s.HasTitlePage ? " title" : "")} H{s.Headers.HeaderDefault}/F{s.Headers.HeaderFirst}/E{s.Headers.HeaderEven}"
            + $" f{s.Headers.FooterDefault}/F{s.Headers.FooterFirst}/E{s.Headers.FooterEven}{(s.PageNumberFormat is { } format ? " pg:" + format : "")}"))
           + (document.HasEvenAndOddHeaders ? " facing" : "");

    private static void Check(string relativePath, Func<DocBinaryWindowedDocument, bool> expectation, string what)
    {
        string path = Fixture(relativePath);
        if (!File.Exists(path)) { TestReport.Check(false, $"{relativePath} not found"); return; }
        using DocBinaryWindowedDocument document = Open(path);
        string texts = string.Join(" ; ", document.Sections.SelectMany(s => new[] { s.Headers.HeaderDefault, s.Headers.HeaderFirst, s.Headers.HeaderEven, s.Headers.FooterDefault, s.Headers.FooterFirst, s.Headers.FooterEven })
                                                           .Where(id => id > 0).Distinct().Select(id => $"{id}=\"{Text(document, id).Replace("\n", "/")}\""));
        TestReport.Check(expectation(document), $"{relativePath}: {what} - {Describe(document)} [{texts}]");
    }

    private static WordDocumentHeaderFooterSet Set(int headerDefault, int headerFirst, int headerEven, int footerDefault, int footerFirst, int footerEven)
        => new(headerDefault, headerFirst, headerEven, footerDefault, footerFirst, footerEven);

    private const string PagePlaceholder = "<span class=\"field-page-placeholder\" title=\"PAGE\" data-field=\"PAGE\">#</span>";
    private const string NumberOfPagesPlaceholder = "<span class=\"field-page-placeholder\" title=\"NUMPAGES\" data-field=\"NUMPAGES\">#</span>";

    private static void Checks()
    {
        // Fixtures found with --headers-doc test-data; the expected texts are the stories' own (each says what it is) or the
        // ones the producing test names (LibreOffice sw/qa; Apache POI TestHeaderStories - that one from memory).
        Check("apache-poi/DiffFirstPageHeadFoot.doc", d => d.Sections.Count == 1 && d.Sections[0] is { HasTitlePage: true } s && s.Headers == Set(2, 5, 0, 4, 6, 0)
                  && Text(d, 5) == "I am the header on the first page, and I\u2019m nice and simple" && Text(d, 6) == "The footer of the first page"
                  && Text(d, 2) == "First header column!\tMid header Right header!" && Text(d, 4) == "Footer Left\tFooter Middle Footer Right" && !d.HasEvenAndOddHeaders,
              "a title page's own first header / footer (stories 4 / 5 of the section), odd = default; no fFacingPages: no even ones");
        Check("libreoffice/sw/qa/core/header_footer/data/first-header-footer.doc", d => d.HasEvenAndOddHeaders && d.Sections.Count == 2
                  && d.Sections[0].Headers == Set(2, 5, 1, 4, 6, 3) && d.Sections[1].Headers == Set(8, 11, 7, 10, 12, 9)
                  && Text(d, 1) == "Even page header" && Text(d, 2) == "Odd page header" && Text(d, 3) == "Even page footer" && Text(d, 4) == "Odd page footer"
                  && Text(d, 5) == "First page header" && Text(d, 6) == "First page footer" && Text(d, 7) == "Even page header 2" && Text(d, 12) == "First page footer 2",
              "fFacingPages: six stories per section in Plcfhdd order even header, odd header, even footer, odd footer, first header, first footer ([MS-DOC] 2.3.3)");
        Check("apache-tika/testWORD_2006ml.doc", d => d.HasEvenAndOddHeaders && d.Sections.Count == 3 && d.Sections.All(s => s.Headers == Set(2, 5, 1, 4, 6, 3))
                  && Text(d, 1) == "Even page header" && Text(d, 5) == "First page header",
              "sections 2 and 3 with empty stories use section 1's (linked to previous, resolved at index time)");
        Check("libreoffice/sw/qa/core/data/ww8/pass/forcepoint50-rows-1.doc", d => d.Sections.Count == 3 && d.Sections[0].Headers == Set(2, 5, 1, 4, 6, 3)
                  && d.Sections[1].Headers == Set(8, 5, 7, 10, 6, 9) && d.Sections[2].Headers == Set(14, 5, 13, 10, 6, 9),
              "each story inherits on its own: the first header / footer from section 1, the footers of section 3 from section 2");
        Check("libreoffice/sw/qa/extras/ww8export/data/fdo56513.doc", d => d.Sections.Count == 2 && !d.Sections[0].HasTitlePage && d.Sections[1].HasTitlePage
                  && d.Sections[0].Headers == Set(2, 5, 0, 4, 6, 0) && d.Sections[1].Headers == Set(8, 5, 0, 10, 6, 0)
                  && Text(d, 5) == "This is the first page header of the second section" && Text(d, 8) == "This is the non-first-page header of the second section",
              "a first-page header stored with section 1 (no title page there: not shown) is inherited by section 2's title page (LibreOffice ww8par.cxx:2508-2511)");
        Check("libreoffice/sw/qa/extras/ww8export/data/fdo77844.doc", d => d.Sections.Count == 3 && d.Sections[0] is { HasTitlePage: false, Headers.HeaderFirst: 5, Headers.HeaderDefault: 0 }
                  && d.Sections[1] is { HasTitlePage: true, Headers.HeaderFirst: 11, Headers.HeaderDefault: 8 } && d.Sections[2] is { HasTitlePage: false, Headers.HeaderFirst: 11 }
                  && Text(d, 5) == "This is a first page header which should be hidden",
              "an empty story in the first section is none (H0); a first header without a title page is kept (the paginator does not use it)");
        Check("apache-poi/PageSpecificHeadFoot.doc", d => d.HasEvenAndOddHeaders && d.Sections[0].Headers == Set(2, 0, 1, 4, 0, 3)
                  && Text(d, 1).StartsWith("[This is an Even Page, with a Header]", StringComparison.Ordinal) && Text(d, 2).Contains("[ODD Page Header text]")
                  && d.RenderHeaderFooter(1)!.Html.StartsWith("<table class=\"table-row\"", StringComparison.Ordinal) && d.RenderHeaderFooter(3)!.Html.Contains(PagePlaceholder),
              "even and odd headers drawn as tables (the body's row renderer), PAGE in a footer cell a placeholder");
        Check("apache-poi/Bug44431.doc", d => d.Sections[0].Headers == Set(0, 0, 0, 4, 0, 0)
                  && Regex.IsMatch(d.RenderHeaderFooter(4)!.Html, "^<p [^>]*>Page " + Regex.Escape(PagePlaceholder) + " of " + Regex.Escape(NumberOfPagesPlaceholder) + "</p>$"),
              "PAGE and NUMPAGES in the footer are page placeholders the paged view fills");
        Check("apache-poi/header_image.doc", d => d.RenderHeaderFooter(2)!.Html.Contains("<img class=\"word-picture\"") && d.RenderHeaderFooter(4)!.Html.Contains("<img class=\"word-picture\"")
                  && Text(d, 4).StartsWith("\u041C\u0410\u0417\u0410\u0419 #", StringComparison.Ordinal),
              "inline pictures in the header and the footer (the Data stream, as in the body)");
        Check("apache-poi/test-fields.doc", d => d.RenderHeaderFooter(2)!.Html.Contains("class=\"word-shape\"") && Text(d, 2).Contains("Textbox in header with field:")
                  && d.RenderHeaderFooter(2)!.Html.Contains("data-field=\"PAGE\""),
              "a header text box (PlcSpaHdr anchored in the header story, the header text-box story) drawn with its PAGE placeholder");
        Check("apache-poi/parentinvguid.doc", d => d.Sections.Count == 3 && d.Sections[0].PageNumberFormat is null && d.Sections[1].PageNumberFormat == "lowerRoman"
                  && d.Sections[2].PageNumberFormat is null && d.Sections.All(s => s.Headers.HeaderFirst == 5),
              "sprmSNfcPgn 2: lower roman page numbers in section 2; decimal (null) elsewhere");
        Check("apache-poi/Word6_sections2.doc", d => d.FileInformationBlock.IsWord6 && d.Sections[0].Headers == Set(2, 5, 1, 4, 6, 3) && Text(d, 4) == @"g:\1998\publicat\sips\sip10sco.doc",
              "Word 6/95: only the stories a section's sprmSGprfIhdt names are stored, after the Dop grpfIhdt separators (LibreOffice WW8PLCF_HdFt)");
        Check("apache-poi/word2.doc", d => d.FileInformationBlock.IsWord2 && d.Sections[0].Headers == Set(1, 0, 0, 2, 0, 0) && Text(d, 1).Contains("PARTICIPANTS LIST")
                  && Text(d, 2).StartsWith("03/10/2003", StringComparison.Ordinal),
              "Word 2: sprm 128 (grpfIhdt) names the odd header and footer, no separator stories");
        Check("apache-poi/DiffFirstPageHeadFoot.doc", d => d.RenderHeaderFooter(0) is null && d.RenderHeaderFooter(-1) is null && d.RenderHeaderFooter(99_999) is null
                  && ReferenceEquals(d.RenderHeaderFooter(2), d.RenderHeaderFooter(2)),
              "an unknown id renders null; a story rendered again comes from the cache");

        // sprmSNfcPgn is an MSONFC ([MS-DOC] 2.6.4, [MS-OSHARED] 2.2.1.3): the ST_NumberFormat names Word saves; decimal and the
        // non-counting formats (bullet, none) are null
        (int nfc, string? name)[] formats = [(0, null), (1, "upperRoman"), (2, "lowerRoman"), (3, "upperLetter"), (4, "lowerLetter"), (45, "hebrew1"), (47, "hebrew2"), (23, null), (255, null)];
        TestReport.Check(formats.All(f => DocBinarySectionTable.PageNumberFormatName(f.nfc) == f.name),
                         "sprmSNfcPgn names: " + string.Join(", ", formats.Select(f => $"{f.nfc}={DocBinarySectionTable.PageNumberFormatName(f.nfc) ?? "null"}")));
    }

    /// <summary>The sections (story ids, page number formats) a cold index pass reads equal the ones a reopen loads from the sidecar (index format 15).</summary>
    private static void CachedIndexRoundTrip()
    {
        foreach (string relativePath in new[] { "apache-poi/DiffFirstPageHeadFoot.doc", "libreoffice/sw/qa/core/header_footer/data/first-header-footer.doc",
                                                "libreoffice/sw/qa/core/data/ww8/pass/forcepoint50-rows-1.doc", "apache-poi/parentinvguid.doc" })
        {
            string path = Fixture(relativePath);
            if (!File.Exists(path)) { TestReport.Check(false, $"{relativePath} not found"); continue; }
            string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-headers-doc");
            if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
            var policy = new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.Sidecar };
            List<WordDocumentSection> cold, cached;
            List<string?> coldHtml, cachedHtml;
            bool wasCached;
            using (DocBinaryWindowedDocument document = Open(path, policy))
            {
                cold = document.Sections.ToList();
                coldHtml = Enumerable.Range(1, 40).Select(id => document.RenderHeaderFooter(id)?.Html).ToList();
            }
            using (DocBinaryWindowedDocument document = Open(path, policy))
            {
                cached = document.Sections.ToList();
                cachedHtml = Enumerable.Range(1, 40).Select(id => document.RenderHeaderFooter(id)?.Html).ToList();
                wasCached = document.Decision.HasCachedIndex;
            }
            // a TIME / DATE field shows the clock: minutes masked
            static IEnumerable<string?> WithoutClock(List<string?> html) => html.Select(h => h is null ? null : Regex.Replace(h, @"\d{1,2}:\d{2}", "h:mm"));
            TestReport.Check(wasCached && cold.Count > 0 && cold.SequenceEqual(cached) && WithoutClock(coldHtml).SequenceEqual(WithoutClock(cachedHtml)) && cold.Any(s => !s.Headers.IsEmpty),
                             $"{relativePath}: {cold.Count} section(s) with their header ids and page number formats, and the stories' HTML, cold = from the sidecar (cache used: {wasCached})");
        }
    }

    /// <summary>samples/*.doc: the header ids, the cold index time (3 runs, a fresh cache each), every story rendered and timed.</summary>
    private static void Sample()
    {
        foreach (string path in Directory.Exists(Path.Combine(RepositoryRoot, "samples")) ? Directory.GetFiles(Path.Combine(RepositoryRoot, "samples"), "*.doc") : [])
        {
            var times = new List<double>();
            string describe = "";
            double renderMs = 0;
            int stories = 0;
            for (int run = 0; run < 3; run++)
            {
                string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-headers-doc-sample");
                if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
                var watch = Stopwatch.StartNew();
                using var document = (DocBinaryWindowedDocument)WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = cache });
                while (!document.IsIndexComplete) document.ScanAhead(100_000);
                _ = document.Sections;
                times.Add(watch.Elapsed.TotalMilliseconds);
                if (run > 0) continue;
                int[] ids = document.Sections.SelectMany(s => new[] { s.Headers.HeaderDefault, s.Headers.HeaderFirst, s.Headers.HeaderEven, s.Headers.FooterDefault, s.Headers.FooterFirst, s.Headers.FooterEven })
                                    .Where(id => id > 0).Distinct().ToArray();
                stories = ids.Length;
                watch.Restart();
                foreach (int id in ids) document.RenderHeaderFooter(id);
                renderMs = watch.Elapsed.TotalMilliseconds;
                describe = $"{document.Sections.Count} section(s), {ids.Length} distinct stories, first sections: {string.Join(" | ", document.Sections.Take(3).Select(s => $"H{s.Headers.HeaderDefault}/F{s.Headers.HeaderFirst}/E{s.Headers.HeaderEven} f{s.Headers.FooterDefault}/F{s.Headers.FooterFirst}/E{s.Headers.FooterEven}"))}";
            }
            TestReport.Check(times.Count == 3, $"{Path.GetFileName(path)}: {describe}; cold index {string.Join(" / ", times.Select(t => t.ToString("0")))} ms; {stories} stories rendered in {renderMs:0.0} ms");
        }
    }

    /// <summary>Every .doc under a folder with a header / footer: its sections' ids and each story's text (a file: every story's HTML).</summary>
    private static void Scan(string folder)
    {
        if (File.Exists(folder))
        {
            // one file: its sections and every story's HTML
            using DocBinaryWindowedDocument document = Open(folder);
            Console.WriteLine($"HDR {Describe(document)}");
            int last = document.Sections.Max(s => Math.Max(Math.Max(s.Headers.HeaderDefault, s.Headers.HeaderFirst), Math.Max(Math.Max(s.Headers.HeaderEven, s.Headers.FooterDefault), Math.Max(s.Headers.FooterFirst, s.Headers.FooterEven))));
            for (int id = 1; id <= last; id++) Console.WriteLine($"  [{id}] {document.RenderHeaderFooter(id)?.Html}");
            return;
        }
        foreach (string path in Directory.EnumerateFiles(folder, "*.doc", SearchOption.AllDirectories).OrderBy(p => p, StringComparer.Ordinal))
        {
            try
            {
                using DocBinaryWindowedDocument document = Open(path);
                if (document.Sections.All(s => s.Headers.IsEmpty && s.PageNumberFormat is null) && !document.HasEvenAndOddHeaders) continue;
                var ids = document.Sections.SelectMany(s => new[] { s.Headers.HeaderDefault, s.Headers.HeaderFirst, s.Headers.HeaderEven, s.Headers.FooterDefault, s.Headers.FooterFirst, s.Headers.FooterEven })
                                  .Where(id => id > 0).Distinct().OrderBy(id => id);
                string texts = string.Join(" ; ", ids.Select(id => { string t = Text(document, id).Replace("\n", "/"); return $"{id}=\"{(t.Length > 60 ? t.Substring(0, 60) + "…" : t)}\""; }));
                Console.WriteLine($"HDR {Path.GetRelativePath(folder, path)} {Describe(document)} [{texts}]");
            }
            catch (Exception exception) { Console.WriteLine($"HDR {Path.GetRelativePath(folder, path)} ERROR {exception.GetType().Name}: {exception.Message}"); }
        }
    }
}
