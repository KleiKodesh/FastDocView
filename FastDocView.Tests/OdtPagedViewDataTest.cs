using System.IO.Compression;
using System.Text;

namespace FastDocView.Tests;

/// <summary>
/// The paged view's library data for .odt / .fodt (docs/paged-view/PAGINATION-CONTRACT.md): sections with their page layout
/// (master pages: size, landscape, header / footer distances, page columns, direction, page number restart; text:section
/// columns as continuous sections), the saved page starts (text:soft-page-break between blocks, inside a paragraph, inside a
/// table, numbered with the hard page starts) and the pagination attributes through the style cascade. Every fixture is read
/// in memory, built into a sidecar index and reopened from it: all three must agree. Fixtures v1.
/// </summary>
public static class OdtPagedViewDataTest
{
    private const string Namespaces =
        "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
        "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" " +
        "xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" " +
        "xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\" office:version=\"1.3\"";

    private const string NamedStyles =
        "<office:styles>"
        + "<style:default-style style:family=\"paragraph\"><style:paragraph-properties fo:widows=\"2\" fo:orphans=\"2\"/></style:default-style>"
        + "<style:style style:name=\"Keep\" style:family=\"paragraph\"><style:paragraph-properties fo:keep-with-next=\"always\"/></style:style>"
        + "<style:style style:name=\"BreakParent\" style:family=\"paragraph\"><style:paragraph-properties fo:break-before=\"page\"/></style:style>"
        + "</office:styles>";

    /// <summary>Page layouts (automatic styles of styles.xml, or of a .fodt) and the master pages.</summary>
    private const string PageLayouts =
        "<style:page-layout style:name=\"pm1\"><style:page-layout-properties fo:page-width=\"21cm\" fo:page-height=\"29.7cm\" style:print-orientation=\"portrait\""
        + " fo:margin-top=\"2cm\" fo:margin-bottom=\"2cm\" fo:margin-left=\"2cm\" fo:margin-right=\"2cm\"/>"
        + "<style:header-style><style:header-footer-properties fo:min-height=\"1cm\" fo:margin-bottom=\"0.5cm\"/></style:header-style>"
        + "<style:footer-style><style:header-footer-properties fo:min-height=\"0.5cm\" fo:margin-top=\"0.2cm\"/></style:footer-style></style:page-layout>"
        + "<style:page-layout style:name=\"pm2\"><style:page-layout-properties fo:page-width=\"11in\" fo:page-height=\"8.5in\" style:print-orientation=\"landscape\""
        + " fo:margin=\"1in\" style:writing-mode=\"rl-tb\"><style:columns fo:column-count=\"2\">"
        + "<style:column-sep style:style=\"solid\" style:width=\"0.002cm\"/>"
        + "<style:column style:rel-width=\"1\" fo:start-indent=\"0in\" fo:end-indent=\"0.25in\"/><style:column style:rel-width=\"1\" fo:start-indent=\"0.25in\" fo:end-indent=\"0in\"/>"
        + "</style:columns></style:page-layout-properties></style:page-layout>";

    private const string MasterPages =
        "<office:master-styles>"
        + "<style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\"><style:header><text:p>head</text:p></style:header>"
        + "<style:header-first><text:p>first head</text:p></style:header-first><style:footer><text:p>foot</text:p></style:footer></style:master-page>"
        + "<style:master-page style:name=\"Landscape\" style:page-layout-name=\"pm2\"/>"
        + "</office:master-styles>";

    private const string ContentStyles =
        "<style:style style:name=\"Plain\" style:family=\"paragraph\"/>"
        + "<style:style style:name=\"KeepChild\" style:family=\"paragraph\" style:parent-style-name=\"Keep\"/>"
        + "<style:style style:name=\"Lines\" style:family=\"paragraph\"><style:paragraph-properties fo:keep-together=\"always\"/></style:style>"
        + "<style:style style:name=\"Widow0\" style:family=\"paragraph\"><style:paragraph-properties fo:widows=\"0\" fo:orphans=\"0\"/></style:style>"
        + "<style:style style:name=\"Widow1\" style:family=\"paragraph\"><style:paragraph-properties fo:widows=\"0\"/></style:style>"
        + "<style:style style:name=\"Break\" style:family=\"paragraph\"><style:paragraph-properties fo:break-before=\"page\"/></style:style>"
        + "<style:style style:name=\"Col\" style:family=\"paragraph\"><style:paragraph-properties fo:break-before=\"column\"/></style:style>"
        + "<style:style style:name=\"After\" style:family=\"paragraph\"><style:paragraph-properties fo:break-after=\"page\"/></style:style>"
        + "<style:style style:name=\"AfterCol\" style:family=\"paragraph\"><style:paragraph-properties fo:break-after=\"column\"/></style:style>"
        + "<style:style style:name=\"ChildAfter\" style:family=\"paragraph\" style:parent-style-name=\"BreakParent\"><style:paragraph-properties fo:break-after=\"page\"/></style:style>"
        + "<style:style style:name=\"Master\" style:family=\"paragraph\" style:master-page-name=\"Landscape\"><style:paragraph-properties style:page-number=\"5\" fo:break-before=\"page\"/></style:style>"
        + "<style:style style:name=\"T1\" style:family=\"table\"><style:table-properties style:width=\"10cm\" fo:keep-with-next=\"always\" style:may-break-between-rows=\"false\"/></style:style>"
        + "<style:style style:name=\"R1\" style:family=\"table-row\"><style:table-row-properties fo:keep-together=\"always\"/></style:style>"
        + "<style:style style:name=\"Sect1\" style:family=\"section\"><style:section-properties fo:margin-left=\"1cm\" text:dont-balance-text-columns=\"true\">"
        + "<style:columns fo:column-count=\"3\" fo:column-gap=\"0.25in\"/></style:section-properties></style:style>"
        + "<style:style style:name=\"SectLtr\" style:family=\"section\"><style:section-properties style:writing-mode=\"lr-tb\"/></style:style>";

    private const string Body =
        "<office:body><office:text>"
        + "<text:p text:style-name=\"Plain\">first</text:p>"                                         // 0
        + "<text:p text:style-name=\"KeepChild\">keep with next, from the parent</text:p>"           // 1
        + "<text:p text:style-name=\"Lines\">keep lines</text:p>"                                   // 2
        + "<text:p text:style-name=\"Widow0\">widow control off</text:p>"                           // 3
        + "<text:p text:style-name=\"Widow1\">only widows 0</text:p>"                               // 4
        + "<text:soft-page-break/>"
        + "<text:p>after a soft page break</text:p>"                                                // 5: saved page 1
        + "<text:p text:style-name=\"Break\">page break before</text:p>"                            // 6: hard page 2
        + "<text:p>inside a soft <text:soft-page-break/>page break</text:p>"                        // 7: saved page 3, not at the start
        + "<text:p text:style-name=\"Col\">column break before</text:p>"                            // 8
        + "<text:p text:style-name=\"After\">page break after</text:p>"                             // 9
        + "<text:p>after the break after</text:p>"                                                  // 10: hard page 4
        + "<text:p text:style-name=\"AfterCol\">column break after</text:p>"                        // 11
        + "<text:p text:style-name=\"ChildAfter\">the parent's break before replaced by a break after</text:p>"   // 12
        + "<text:section text:style-name=\"Sect1\" text:name=\"S1\">"
        + "<text:p>in three columns</text:p>"                                                       // 13: hard page 5, continuous section
        + "<table:table table:name=\"Table1\" table:style-name=\"T1\"><table:table-column/>"
        + "<table:table-header-rows><table:table-row><table:table-cell><text:p>head</text:p></table:table-cell></table:table-row></table:table-header-rows>"
        + "<table:table-row table:style-name=\"R1\"><table:table-cell><text:p>row 1</text:p></table:table-cell></table:table-row>"
        + "<text:soft-page-break/>"
        + "<table:table-row table:style-name=\"R1\"><table:table-cell><text:p>row 2</text:p></table:table-cell></table:table-row>"
        + "</table:table>"                                                                          // 14: saved page 6 inside
        + "</text:section>"
        + "<text:p>after the section</text:p>"                                                      // 15: the page's layout again
        + "<text:soft-page-break/>"
        + "<text:p text:style-name=\"Master\">landscape, page number 5</text:p>"                    // 16: hard + saved page 7
        + "<text:p>still landscape</text:p>"                                                        // 17
        + "<text:section text:style-name=\"SectLtr\" text:name=\"S2\"><text:p>left to right section</text:p></text:section>"   // 18
        + "<text:p>back to right to left</text:p>"                                                  // 19
        + "<text:section text:name=\"S3\"><text:p>a section without a style</text:p></text:section>"   // 20: no change
        + "</office:text></office:body>";

    public static void Run()
    {
        TestReport.Step("Paged view data: .odt / .fodt sections, saved page starts, pagination attributes");
        string flat = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + $"<office:document {Namespaces} office:mimetype=\"application/vnd.oasis.opendocument.text\">"
            + NamedStyles + "<office:automatic-styles>" + ContentStyles + PageLayouts + "</office:automatic-styles>" + MasterPages + Body + "</office:document>";
        string flatPath = Path.Combine(TestReport.OutputDirectory, "paged-view-odt-v1.fodt");
        File.WriteAllText(flatPath, flat, new UTF8Encoding(false));
        Check(".fodt", flatPath);

        string packagePath = Path.Combine(TestReport.OutputDirectory, "paged-view-odt-v1.odt");
        WritePackage(packagePath, NamedStyles + "<office:automatic-styles>" + PageLayouts + "</office:automatic-styles>" + MasterPages,
                     "<office:automatic-styles>" + ContentStyles + "</office:automatic-styles>" + Body);
        Check(".odt", packagePath);

        // no style sets fo:widows / fo:orphans: Writer's pool default is 0 (sw init.cxx:368-369) - widow control off
        string bare = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + $"<office:document {Namespaces} office:mimetype=\"application/vnd.oasis.opendocument.text\"><office:body><office:text><text:p>a</text:p></office:text></office:body></office:document>";
        string barePath = Path.Combine(TestReport.OutputDirectory, "paged-view-odt-bare-v1.fodt");
        File.WriteAllText(barePath, bare, new UTF8Encoding(false));
        (IReadOnlyList<WordDocumentSection> bareSections, _, string[] bareHtml) = Read(barePath, Policy(null));
        TestReport.Check(bareHtml[0].Contains("data-widow-control=\"0\""), $".fodt without fo:widows / fo:orphans anywhere: widow control off: {bareHtml[0]}");
        TestReport.Check(bareSections.Count == 1 && bareSections[0] == WordDocumentPageSetup.DefaultSections[0] with { Start = WordDocumentSectionStart.NextPage },
                         $".fodt without a page layout: Letter, 1 in margins, one column: {Describe(bareSections)}");
        PageBorders();
        SectionEdges();
    }

    // where a text:section opens or closes after a table or a paragraph (test-data/paged-tables/make-section-edge-fixtures.py, soffice 24.2's pages in
    // libreoffice-pages.txt): the same from the saved index
    private static void SectionEdges()
    {
        string path = Path.GetFullPath(Path.Combine(TestReport.OutputDirectory, "..", "test-data", "paged-tables", "section-edge-keep-v1.fodt"));
        if (!File.Exists(path)) { TestReport.Check(false, "test-data/paged-tables/section-edge-keep-v1.fodt present"); return; }
        var sidecar = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-section-edges"), ForcedMode = WordIndexMode.Sidecar };
        try { Directory.Delete(sidecar.CacheDirectory!, true); } catch (DirectoryNotFoundException) { }
        foreach (string mode in new[] { "in memory", "cold sidecar", "cached sidecar" })
        {
            string[] html = Read(path, mode == "in memory" ? new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory } : sidecar, 2000).html;
            // K: keeps with the next (its own attribute), E: a section's edge follows
            string got = string.Join(" ", "ABDEGHIJMNOQF".Select(name =>
            {
                string block = html.First(one => one.Contains($">{name} row 1<"));
                string tag = block.Substring(0, block.IndexOf('>'));
                return $"{name}{(tag.Contains("data-keep-next") ? "K" : "")}{(tag.Contains("data-section-end") ? "E" : "")}";
            }));
            TestReport.Check(got == "AK BE DKE EK G HE IE J ME NK O QK FE", $"section edges after tables and paragraphs, {mode}: {got}");
        }
    }

    // fo:border* / fo:padding* / style:border-line-width (test-data/paged-borders/page-borders-v1.odt, LibreOffice's save of the
    // .docx): a border from the page edge at fo:margin, the text inside the line and the padding - the .docx.s
    // text margins (1.25 in left, 1 in top) - also from the saved index (format 30)
    private static void PageBorders()
    {
        string path = Path.GetFullPath(Path.Combine(TestReport.OutputDirectory, "..", "test-data", "paged-borders", "page-borders-v1.odt"));
        if (!File.Exists(path)) { TestReport.Check(false, "test-data/paged-borders/page-borders-v1.odt present"); return; }
        var sidecar = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-borders-odt"), ForcedMode = WordIndexMode.Sidecar };
        try { Directory.Delete(sidecar.CacheDirectory!, true); } catch (DirectoryNotFoundException) { }
        for (int pass = 0; pass < 2; pass++)
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, sidecar);
            while (!document.IsIndexComplete) document.ScanAhead(1000);
            string Describe(WordDocumentSection s) => $"{(s.PageBorders.IsFromPageEdge ? "page" : "text")} {s.PageBorders.Top.Style}/{s.PageBorders.Top.WidthEighths}/{s.PageBorders.Top.Color}/{s.PageBorders.Top.SpacePoints}"
                                                      + $" {s.PageBorders.Right.Style}/{s.PageBorders.Right.SpacePoints} left {s.ColumnLeftTwips} top {s.TopMarginTwips}";
            string got = string.Join(" | ", document.Sections.Select(Describe));
            TestReport.Check(got == "page single/12/FF0000/24 single/24 left 1800 top 1440 | page double/24/0000FF/59 double/77 left 1800 top 1440",
                $".odt ({(pass == 0 ? "first open" : "reopen from the saved index")}): fo:border / fo:padding per page layout (got [{got}])");
        }
    }

    private static void Check(string what, string path)
    {
        (IReadOnlyList<WordDocumentSection> sections, IReadOnlyList<WordDocumentPageAnchor> anchors, string[] html) = Read(path, Policy(null));
        string cacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-paged-odt");
        if (Directory.Exists(cacheDirectory)) Directory.Delete(cacheDirectory, recursive: true);
        var cold = Read(path, Policy(WordIndexMode.Sidecar));                     // builds and saves the sidecar
        var cached = Read(path, Policy(WordIndexMode.Sidecar));                   // reopens from it
        TestReport.Check(File.Exists(Policy(WordIndexMode.Sidecar).IndexPathFor(path)), $"{what}: the sidecar index was saved");
        foreach ((string mode, var other) in new[] { ("cold sidecar", cold), ("cached sidecar", cached) })
            TestReport.Check(sections.SequenceEqual(other.sections) && anchors.SequenceEqual(other.anchors) && html.SequenceEqual(other.html),
                             $"{what}: the {mode} index gives the same sections, page anchors and HTML as the in-memory one");

        // page layouts: 21 cm = 11906, 29.7 cm = 16838, 2 cm = 1134, 1 cm = 567, 0.5 cm = 283; the header / footer frames' heights
        // (fo:min-height, the spacing included) are added to the page margins: body top 1134 + 567, bottom 1134 + 283
        var portrait = new WordDocumentSection(0, 11906 - 2 * 1134, 1134, 1134 + 567, 1134 + 283, 11906, 16838, 1, -1, false, WordDocumentSectionStart.NextPage,
                                               false, HasTitlePage: true, IsColumnBalanceOff: false, HeaderDistanceTwips: 1134, FooterDistanceTwips: 1134,
                                               // stories 1 header, 2 header-first, 3 footer (OdtHeadersFootersTest checks them)
                                               Headers: new WordDocumentHeaderFooterSet(1, 2, 1, 3, 3, 3));
        // the text:section: 3 columns 0.25 in apart, not balanced, 1 cm left indent
        var threeColumns = portrait with { FirstBlockIndex = 13, TextWidthTwips = portrait.TextWidthTwips - 567, ColumnLeftTwips = 1134 + 567, ColumnCount = 3,
                                           ColumnSpacingTwips = 360, IsColumnBalanceOff = true, Start = WordDocumentSectionStart.Continuous };
        // landscape: 11 x 8.5 in as written, 1 in margins, 2 columns 0.25 + 0.25 in apart (style:column indents) with a line, right to left
        var landscape = new WordDocumentSection(16, 15840 - 2880, 1440, 1440, 1440, 15840, 12240, 2, 720, true, WordDocumentSectionStart.NextPage,
                                                true, false, IsColumnBalanceOff: true, PageNumberStart: 5, AreColumnsOfPage: true);
        WordDocumentSection[] expected =
        [
            portrait,
            threeColumns,
            portrait with { FirstBlockIndex = 15, Start = WordDocumentSectionStart.Continuous },
            landscape,
            landscape with { FirstBlockIndex = 18, IsRightToLeft = false, Start = WordDocumentSectionStart.Continuous, PageNumberStart = -1 },
            landscape with { FirstBlockIndex = 19, Start = WordDocumentSectionStart.Continuous, PageNumberStart = -1 },
        ];
        bool areSectionsExpected = sections.SequenceEqual(expected);
        TestReport.Check(areSectionsExpected, areSectionsExpected ? $"{what}: sections (portrait with header / footer and a first-page header, a 3-column text:section, the page's layout again, landscape 2 right-to-left columns with page number 5, a left-to-right text:section, right to left again)"
                                                                  : $"{what}: sections\n      got      {Describe(sections)}\n      expected {Describe(expected)}");

        WordDocumentPageAnchor[] expectedAnchors = [new(5, true, 1), new(7, false, 3), new(14, false, 6), new(16, true, 7)];
        TestReport.Check(anchors.SequenceEqual(expectedAnchors),
                         $"{what}: saved page starts between blocks, in a paragraph, in a table; numbered with the hard page starts: {string.Join(" ", anchors)}");

        void Has(int block, string text, string description) => TestReport.Check(html[block].Contains(text), $"{what}: block {block} {description}: {html[block]}");
        void HasNot(int block, string text, string description) => TestReport.Check(!html[block].Contains(text), $"{what}: block {block} {description}: {html[block]}");
        HasNot(0, "data-", "has no pagination attribute");
        Has(1, "data-keep-next", "keeps with the next (fo:keep-with-next from the parent style)");
        Has(2, "data-keep-lines", "keeps its lines (fo:keep-together)");
        Has(3, "data-widow-control=\"0\"", "has widow control off (fo:widows and fo:orphans 0)");
        HasNot(4, "data-widow-control", "keeps widow control (only fo:widows 0, the default style's orphans 2)");
        Has(6, "data-page-break-before", "breaks the page before (fo:break-before page)");
        HasNot(6, "class=\"page-break\"", "draws no page-break span as well (one break)");
        HasNot(7, "soft-page-break", "shows no saved page break");
        TestReport.Check(html[8].StartsWith("<span class=\"column-break\"></span><p", StringComparison.Ordinal), $"{what}: block 8 starts with a column break: {html[8]}");
        TestReport.Check(html[9].EndsWith("</p><span class=\"page-break\"></span>", StringComparison.Ordinal), $"{what}: block 9 ends with a page break (fo:break-after): {html[9]}");
        TestReport.Check(html[11].EndsWith("</p><span class=\"column-break\"></span>", StringComparison.Ordinal), $"{what}: block 11 ends with a column break: {html[11]}");
        HasNot(12, "data-page-break-before", "lost its parent's break before (one break item: the break after replaced it)");
        TestReport.Check(html[12].EndsWith("<span class=\"page-break\"></span>", StringComparison.Ordinal), $"{what}: block 12 ends with a page break: {html[12]}");
        Has(14, "data-keep-next", "(a table) keeps with the next");
        Has(14, "data-keep-lines", "(a table: may-break-between-rows false) is kept whole");
        Has(14, "<tr data-header-row>", "repeats its table:table-header-rows row");
        TestReport.Check(html[14].Split(new[] { "<tr data-cant-split>" }, StringSplitOptions.None).Length == 3, $"{what}: block 14's two body rows may not split: {html[14]}");
        HasNot(16, "data-page-break-before", "starts its master page's section: no break attribute as well");
    }

    private static (IReadOnlyList<WordDocumentSection> sections, IReadOnlyList<WordDocumentPageAnchor> anchors, string[] html) Read(string path, WordIndexPolicy policy, int count = 100)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
        string[] html = document.RenderBlocks(0, count).Select(block => block.Html).ToArray();
        while (!document.IsIndexComplete) document.ScanAhead(100_000);
        IReadOnlyList<WordDocumentPageAnchor> anchors = document is IWordDocumentWithPageAnchors withAnchors ? withAnchors.PageAnchors.ToArray() : [];
        return (document.Sections.ToArray(), anchors, html);
    }

    private static WordIndexPolicy Policy(WordIndexMode? mode)
        => new() { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-paged-odt"), ForcedMode = mode };

    private static string Describe(IEnumerable<WordDocumentSection> sections)
        => string.Join("\n               ", sections.Select(section => section.ToString()));

    /// <summary>A zipped .odt from styles.xml / content.xml bodies (mimetype stored first, as ODF requires).</summary>
    private static void WritePackage(string path, string styles, string content)
    {
        if (File.Exists(path)) File.Delete(path);
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Add(string entry, string text, CompressionLevel level = CompressionLevel.Optimal)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry, level).Open(), new UTF8Encoding(false));
            writer.Write(text);
        }
        Add("mimetype", "application/vnd.oasis.opendocument.text", CompressionLevel.NoCompression);
        Add("META-INF/manifest.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\" manifest:version=\"1.3\">"
            + "<manifest:file-entry manifest:full-path=\"/\" manifest:media-type=\"application/vnd.oasis.opendocument.text\"/>"
            + "<manifest:file-entry manifest:full-path=\"content.xml\" manifest:media-type=\"text/xml\"/><manifest:file-entry manifest:full-path=\"styles.xml\" manifest:media-type=\"text/xml\"/></manifest:manifest>");
        Add("styles.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-styles {Namespaces}>{styles}</office:document-styles>");
        Add("content.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-content {Namespaces}>{content}</office:document-content>");
    }
}
