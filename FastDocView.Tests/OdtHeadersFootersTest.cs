using System.IO.Compression;
using System.Text;
using FastDocView.Odt;

namespace FastDocView.Tests;

/// <summary>
/// Headers, footers and page fields of .odt / .fodt for the paged view (docs/paged-view/PAGINATION-CONTRACT.md §4-§5): the
/// master pages' style:header / -left / -first and style:footer / -left / -first (loext:header-first too) as story ids per
/// section, LibreOffice's rules for which apply (an empty header is off, a -left / -first one needs its header before it, one with
/// style:display="false" is shared), the page layout's style:num-format as the section's page number format, the stories
/// rendered through the styles.xml styles, and text:page-number / text:page-count / references by page as placeholders in the
/// body and in the stories. Each fixture is opened in memory, from a stream, on demand, as a cold sidecar and from the cached
/// sidecar: all must agree. Fixtures v1.
/// </summary>
public static class OdtHeadersFootersTest
{
    private const string Namespaces =
        "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
        "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" " +
        "xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" " +
        "xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\" office:version=\"1.3\"";

    private const string NamedStyles =
        "<office:styles>"
        + "<style:style style:name=\"Header\" style:family=\"paragraph\"><style:text-properties fo:font-weight=\"bold\"/></style:style>"
        + "<style:style style:name=\"Footer\" style:family=\"paragraph\"><style:text-properties fo:font-style=\"italic\"/></style:style>"
        + "</office:styles>";

    /// <summary>styles.xml's automatic styles: the page layouts and the header paragraph style LibreOffice names "MP1".</summary>
    private const string StylesAutomatic =
        "<style:style style:name=\"MP1\" style:family=\"paragraph\" style:parent-style-name=\"Header\"><style:paragraph-properties fo:text-align=\"center\"/></style:style>"
        + "<style:page-layout style:name=\"pm1\"><style:page-layout-properties fo:page-width=\"8.5in\" fo:page-height=\"11in\" fo:margin=\"1in\" style:num-format=\"i\"/>"
        + "<style:header-style><style:header-footer-properties fo:min-height=\"0.5in\"/></style:header-style>"
        + "<style:footer-style><style:header-footer-properties fo:min-height=\"0.25in\"/></style:footer-style></style:page-layout>"
        + "<style:page-layout style:name=\"pm2\"><style:page-layout-properties fo:page-width=\"8.5in\" fo:page-height=\"11in\" fo:margin=\"1in\" style:num-format=\"A\" style:num-letter-sync=\"true\"/>"
        + "<style:header-style><style:header-footer-properties fo:min-height=\"0.5in\"/></style:header-style></style:page-layout>"
        + "<style:page-layout style:name=\"pm3\"><style:page-layout-properties fo:page-width=\"8.5in\" fo:page-height=\"11in\" fo:margin=\"1in\"/></style:page-layout>";

    // story ids in document order: Standard 1-5, Second 6-8, Third 9-10
    private const string MasterPages =
        "<office:master-styles>"
        + "<style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\">"
        + "<style:header><text:p text:style-name=\"MP1\">Odd head <text:page-number text:select-page=\"current\">1</text:page-number></text:p></style:header>"   // 1
        + "<style:header-left><text:p>Even head</text:p></style:header-left>"                                                                                // 2
        + "<style:header-first><text:p>First head</text:p></style:header-first>"                                                                             // 3
        + "<style:footer><text:p text:style-name=\"Footer\">Page <text:page-number style:num-format=\"i\">iv</text:page-number> of <text:page-count>9</text:page-count></text:p></style:footer>"   // 4
        + "<style:footer-left style:display=\"false\"><text:p>hidden even foot</text:p></style:footer-left>"                                                // 5: shared
        + "</style:master-page>"
        + "<style:master-page style:name=\"Second\" style:page-layout-name=\"pm2\">"
        + "<style:header><text:p>Second head</text:p><table:table table:name=\"HeadTable\"><table:table-column/><table:table-row><table:table-cell><text:p>cell</text:p></table:table-cell></table:table-row></table:table></style:header>"   // 6
        + "<loext:header-first><text:p>Second first</text:p></loext:header-first>"                                                                           // 7
        + "<style:footer-first><text:p>no footer before it</text:p></style:footer-first>"                                                                   // 8: ignored
        + "</style:master-page>"
        + "<style:master-page style:name=\"Third\" style:page-layout-name=\"pm3\">"
        + "<style:header/>"                                                                                                                                  // 9: empty, off
        + "<style:header-left><text:p>left of an empty header</text:p></style:header-left>"                                                                 // 10: ignored
        + "</style:master-page>"
        + "</office:master-styles>";

    private const string ContentAutomatic =
        "<style:style style:name=\"P2\" style:family=\"paragraph\" style:master-page-name=\"Second\"/>"
        + "<style:style style:name=\"P3\" style:family=\"paragraph\" style:master-page-name=\"Third\"/>"
        + "<style:style style:name=\"Sect1\" style:family=\"section\"><style:section-properties><style:columns fo:column-count=\"2\" fo:column-gap=\"0.25in\"/></style:section-properties></style:style>";

    private const string Body =
        "<office:body><office:text>"
        + "<text:p>Start page <text:page-number text:select-page=\"current\">1</text:page-number> of <text:page-count style:num-format=\"I\">III</text:page-count></text:p>"   // 0
        + "<text:p><text:bookmark text:name=\"Mark\"/>see page <text:bookmark-ref text:reference-format=\"page\" text:ref-name=\"Mark\">2</text:bookmark-ref>"
        + " and <text:reference-ref text:reference-format=\"as-page-style\" text:ref-name=\"Mark\">ii</text:reference-ref>,"
        + " text <text:bookmark-ref text:reference-format=\"text\" text:ref-name=\"Mark\">x</text:bookmark-ref></text:p>"                                      // 1
        + "<text:p text:style-name=\"P2\">next <text:page-number text:select-page=\"next\">3</text:page-number> adjusted <text:page-number text:page-adjust=\"2\">4</text:page-number>"
        + " empty <text:page-number></text:page-number></text:p>"                                                                                             // 2: Second
        + "<text:p text:style-name=\"P3\">third master</text:p>"                                                                                             // 3: Third
        + "<text:section text:style-name=\"Sect1\" text:name=\"S1\"><text:p>in two columns</text:p></text:section>"                                         // 4: continuous
        + "<text:p>Figure <text:sequence text:ref-name=\"refFigure0\" text:name=\"Figure\" text:formula=\"ooow:Figure+1\" style:num-format=\"1\">1</text:sequence></text:p>"   // 5
        + "<text:p>on page <text:sequence-ref text:reference-format=\"page\" text:ref-name=\"refFigure0\">7</text:sequence-ref></text:p>"                    // 6
        + "</office:text></office:body>";

    public static void Run()
    {
        TestReport.Step("Headers / footers and page fields: .odt / .fodt master page stories, page number formats, placeholders");
        string flat = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + $"<office:document {Namespaces} office:mimetype=\"application/vnd.oasis.opendocument.text\">"
            + NamedStyles + "<office:automatic-styles>" + StylesAutomatic + ContentAutomatic + "</office:automatic-styles>" + MasterPages + Body + "</office:document>";
        string flatPath = Path.Combine(TestReport.OutputDirectory, "headers-footers-odt-v1.fodt");
        File.WriteAllText(flatPath, flat, new UTF8Encoding(false));
        Check(".fodt", flatPath, isFlat: true);

        string packagePath = Path.Combine(TestReport.OutputDirectory, "headers-footers-odt-v1.odt");
        WritePackage(packagePath, NamedStyles + "<office:automatic-styles>" + StylesAutomatic + "</office:automatic-styles>" + MasterPages,
                     "<office:automatic-styles>" + ContentAutomatic + "</office:automatic-styles>" + Body);
        Check(".odt", packagePath, isFlat: false);

        // no master pages at all: no stories, no even pages, nothing to render
        string barePath = Path.Combine(TestReport.OutputDirectory, "headers-footers-odt-bare-v1.fodt");
        File.WriteAllText(barePath, "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + $"<office:document {Namespaces} office:mimetype=\"application/vnd.oasis.opendocument.text\"><office:body><office:text><text:p>a</text:p></office:text></office:body></office:document>",
            new UTF8Encoding(false));
        using (IWordWindowedDocument bare = WordWindowedDocumentOpener.Open(barePath, Policy(null, onDemand: false)))
        {
            var stories = (IWordDocumentWithHeadersFooters)bare;
            TestReport.Check(bare.Sections.All(section => section.Headers.IsEmpty && section.PageNumberFormat is null) && !stories.HasEvenAndOddHeaders
                             && stories.RenderHeaderFooter(1) is null, ".fodt without master pages: no stories, decimal page numbers, no even-page headers");
        }
    }

    /// <summary>
    /// Every .odt / .fodt / .ott of a list file (one path per line) or folder: opened, its sections' stories rendered, the first
    /// window rendered. A file that cannot be opened must fail with a clear error (InvalidData, NotSupported, IO - the corpus
    /// audit's); any other exception is a crash. Below-normal priority, one file at a time.
    /// </summary>
    public static void RunCorpus(string listOrFolder)
    {
        try { System.Diagnostics.Process.GetCurrentProcess().PriorityClass = System.Diagnostics.ProcessPriorityClass.BelowNormal; } catch { }
        string[] extensions = [".odt", ".fodt", ".ott"];
        string[] paths = (Directory.Exists(listOrFolder) ? Directory.EnumerateFiles(listOrFolder, "*", SearchOption.AllDirectories) : File.ReadAllLines(listOrFolder))
            .Where(path => extensions.Contains(Path.GetExtension(path).ToLowerInvariant())).OrderBy(path => path, StringComparer.Ordinal).ToArray();
        TestReport.Step($"Headers / footers over {paths.Length:N0} OpenDocument files from {listOrFolder}");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-headers-odt") };
        int opened = 0, clearErrors = 0, withStories = 0, stories = 0, withEven = 0, placeholders = 0;
        var crashes = new List<string>();
        var examples = new List<string>();                 // a few stories with a page placeholder, to read
        var watch = System.Diagnostics.Stopwatch.StartNew();
        foreach (string path in paths)
        {
            try
            {
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
                while (!document.IsIndexComplete) document.ScanAhead(100_000);
                var headers = (IWordDocumentWithHeadersFooters)document;
                int[] ids = document.Sections.SelectMany(section => new[] { section.Headers.HeaderDefault, section.Headers.HeaderFirst, section.Headers.HeaderEven,
                                                                          section.Headers.FooterDefault, section.Headers.FooterFirst, section.Headers.FooterEven })
                                             .Where(id => id > 0).Distinct().ToArray();
                foreach (int id in ids)
                {
                    string html = headers.RenderHeaderFooter(id)?.Html ?? throw new InvalidOperationException($"story {id} of a section renders as null");
                    int found = html.Split(new[] { "field-page-placeholder" }, StringSplitOptions.None).Length - 1;
                    placeholders += found;
                    if (found > 0 && examples.Count < 3) examples.Add($"{Path.GetFileName(path)} story {id}: {(html.Length > 400 ? html.Substring(0, 400) + "..." : html)}");
                }
                foreach (WordDocumentBlockHtml block in document.RenderBlocks(0, 40))
                    placeholders += block.Html.Split(new[] { "field-page-placeholder" }, StringSplitOptions.None).Length - 1;
                opened++;
                if (ids.Length > 0) withStories++;
                stories += ids.Length;
                if (headers.HasEvenAndOddHeaders) withEven++;
            }
            catch (Exception exception) when (exception is NotSupportedException or InvalidDataException or IOException)   // the corpus audit's clear failures
            {
                clearErrors++;
            }
            catch (Exception exception)
            {
                crashes.Add($"{path}: {exception.GetType().Name}: {exception.Message}");
            }
        }
        Console.WriteLine($"   {opened:N0} opened, {clearErrors:N0} clear errors; {withStories:N0} with header / footer stories ({stories:N0} stories), {withEven:N0} with even-page ones, "
                          + $"{placeholders:N0} page placeholders in the stories and first windows; {watch.Elapsed.TotalSeconds:0.0} s");
        foreach (string example in examples) Console.WriteLine("      e.g. " + example);
        foreach (string crash in crashes.Take(20)) Console.WriteLine("      " + crash);
        TestReport.Check(crashes.Count == 0, $"OpenDocument corpus: no crash rendering sections' stories ({crashes.Count} crashes)");
    }

    /// <summary>What a document gives the paged view: sections, the even-page switch, every story's HTML (ids 0-11) and the body's HTML.</summary>
    private sealed record Observation(WordDocumentSection[] Sections, bool HasEvenAndOddHeaders, string?[] Stories, string[] Body)
    {
        public bool SameAs(Observation other)
            => Sections.SequenceEqual(other.Sections) && HasEvenAndOddHeaders == other.HasEvenAndOddHeaders && Stories.SequenceEqual(other.Stories) && Body.SequenceEqual(other.Body);
    }

    private static void Check(string what, string path, bool isFlat)
    {
        string cacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-headers-odt");
        if (Directory.Exists(cacheDirectory)) Directory.Delete(cacheDirectory, recursive: true);
        Observation inMemory = Observe(path, Policy(null, onDemand: false));
        Observation onDemand = Observe(path, Policy(WordIndexMode.Sidecar, onDemand: true));
        if (Directory.Exists(cacheDirectory)) Directory.Delete(cacheDirectory, recursive: true);
        Observation cold = Observe(path, Policy(WordIndexMode.Sidecar, onDemand: false));          // builds and saves the sidecar
        TestReport.Check(File.Exists(Policy(WordIndexMode.Sidecar, onDemand: false).IndexPathFor(path)), $"{what}: the sidecar index was saved");
        Observation cached = Observe(path, Policy(WordIndexMode.Sidecar, onDemand: false));        // reopens from it (index format 29)
        byte[] bytes = File.ReadAllBytes(path);
        Observation fromStream;
        using (OdtWindowedDocument streamed = OdtWindowedDocument.OpenFromStream(new MemoryStream(bytes), path, isFlat,
                   new WordIndexDecision(path, WordIndexMode.InMemory, false, bytes.Length, 0, "test"), null, 0, 0))
            fromStream = Observe(streamed);                                                         // a stream the open disposes: stories read at open
        foreach ((string mode, Observation other) in new[] { ("on-demand", onDemand), ("cold sidecar", cold), ("cached sidecar", cached), ("stream", fromStream) })
            TestReport.Check(inMemory.SameAs(other), $"{what}: the {mode} open gives the same sections, stories and HTML as the in-memory one");

        // sections: Standard (pm1, lower roman), Second (pm2, A with letter sync: upperLetter), Third (no header: off; decimal),
        // the two-column text:section continuing Third's stories, Third's layout again after it
        var standard = new WordDocumentHeaderFooterSet(1, 3, 2, 4, 4, 4);       // footer-left display="false": shared
        var second = new WordDocumentHeaderFooterSet(6, 7, 6, 0, 0, 0);         // footer-first without a footer: ignored
        WordDocumentSection[] sections = inMemory.Sections;
        bool areExpected = sections.Length == 5
            && sections[0] is { FirstBlockIndex: 0, PageNumberFormat: "lowerRoman", HasTitlePage: true, HeaderDistanceTwips: 1440, FooterDistanceTwips: 1440 } && sections[0].Headers == standard
            && sections[0].TopMarginTwips == 1440 + 720 && sections[0].BottomMarginTwips == 1440 + 360
            && sections[1] is { FirstBlockIndex: 2, PageNumberFormat: "upperLetter", HasTitlePage: true, HeaderDistanceTwips: 1440, FooterDistanceTwips: -1 } && sections[1].Headers == second
            && sections[2] is { FirstBlockIndex: 3, PageNumberFormat: null, HasTitlePage: false, HeaderDistanceTwips: -1, TopMarginTwips: 1440 } && sections[2].Headers.IsEmpty
            && sections[3] is { FirstBlockIndex: 4, ColumnCount: 2, Start: WordDocumentSectionStart.Continuous } && sections[3].Headers.IsEmpty
            && sections[4] is { FirstBlockIndex: 5, ColumnCount: 1, Start: WordDocumentSectionStart.Continuous } && sections[4].Headers.IsEmpty;
        TestReport.Check(areExpected, $"{what}: sections carry their master page's stories and page number format:\n      {string.Join("\n      ", sections.Select(s => s.ToString()))}");
        TestReport.Check(inMemory.HasEvenAndOddHeaders, $"{what}: a master page with a style:header-left: even and odd headers");

        string?[] stories = inMemory.Stories;
        void Story(int id, string text, string description) => TestReport.Check(stories[id]?.Contains(text) == true, $"{what}: story {id} {description}: {stories[id]}");
        Story(1, "Odd head", "is the header");
        Story(1, "text-align:center", "is centred by styles.xml's automatic style MP1");
        Story(1, "font-weight:bold", "is bold through MP1's parent, the named style Header");
        Story(1, "<span class=\"field-page-placeholder\" title=\"PAGE\" data-field=\"PAGE\">1</span>", "holds a PAGE placeholder with the saved number");
        Story(2, "Even head", "is the even-page header");
        Story(3, "First head", "is the first-page header (style:header-first)");
        Story(4, "data-field=\"PAGE\" data-format=\"roman\">iv</span>", "holds a PAGE placeholder in its own lower-roman format");
        Story(4, "<span class=\"field-page-placeholder\" title=\"NUMPAGES\" data-field=\"NUMPAGES\">9</span>", "holds a NUMPAGES placeholder");
        Story(4, "font-style:italic", "takes the named style Footer");
        Story(6, "<table", "renders its table");
        Story(6, "cell", "renders the table's text");
        Story(7, "Second first", "is the first-page header (loext:header-first)");
        TestReport.Check(stories[0] is null && stories[11] is null, $"{what}: ids 0 and 11 are no story");
        TestReport.Check(!stories.Any(story => story?.Contains("soft-page-break") == true), $"{what}: no story draws anything of the body");

        string[] body = inMemory.Body;
        void Block(int block, string text, bool has, string description)
            => TestReport.Check(body[block].Contains(text) == has, $"{what}: block {block} {description}: {body[block]}");
        Block(0, "<span class=\"field-page-placeholder\" title=\"PAGE\" data-field=\"PAGE\">1</span>", true, "holds a PAGE placeholder (text:select-page current)");
        Block(0, "<span class=\"field-page-placeholder\" title=\"NUMPAGES\" data-field=\"NUMPAGES\" data-format=\"ROMAN\">III</span>", true, "holds a NUMPAGES placeholder in upper roman");
        Block(1, "<span class=\"field-page-placeholder\" title=\"PAGEREF\" data-field=\"PAGEREF\" data-bookmark=\"Mark\" data-format=\"Arabic\">2</span>", true, "holds a PAGEREF placeholder (reference-format page: Arabic)");
        Block(1, "<span class=\"field-page-placeholder\" title=\"PAGEREF\" data-field=\"PAGEREF\" data-bookmark=\"Mark\">ii</span>", true, "holds a PAGEREF placeholder in the page's format (as-page-style)");
        Block(1, "href=\"#", true, "links its references to the bookmark");
        Block(2, "field-page-placeholder", true, "holds a placeholder for the plain page number");
        Block(2, "next 3 adjusted 4", true, "keeps the saved text of a next-page number and of an adjusted one");
        Block(2, "data-field=\"PAGE\">#</span>", true, "shows # for a page number saved without text");
        Block(6, "<span class=\"field-page-placeholder\" title=\"PAGEREF\" data-field=\"PAGEREF\" data-block=\"5\" data-format=\"Arabic\">7</span>", true,
              "holds a PAGEREF placeholder naming the caption's block (a sequence reference by page)");
        int placeholders = body[2].Split(new[] { "field-page-placeholder" }, StringSplitOptions.None).Length - 1;
        TestReport.Check(placeholders == 1, $"{what}: block 2 has one placeholder (the next-page and adjusted numbers have none): {body[2]}");

        // search sees what the flow view shows: the saved text of the page fields
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, Policy(null, onDemand: false));
        WordDocumentSearchBatch hits = document.Search("III", new WordDocumentSearchOptions(), 0, 100);
        TestReport.Check(hits.HitBlocks.Contains(0), $"{what}: search finds a page field's saved text (III in block 0)");
    }

    private static Observation Observe(string path, WordIndexPolicy policy)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, policy);
        return Observe(document);
    }

    private static Observation Observe(IWordWindowedDocument document)
    {
        string[] body = document.RenderBlocks(0, 100).Select(block => block.Html).ToArray();
        while (!document.IsIndexComplete) document.ScanAhead(100_000);
        var stories = (IWordDocumentWithHeadersFooters)document;
        string?[] html = Enumerable.Range(0, 12).Select(id => stories.RenderHeaderFooter(id)?.Html).ToArray();
        TestReport.Check(Enumerable.Range(1, 10).All(id => stories.RenderHeaderFooter(id)?.Html == html[id]), "a story rendered twice (the cache) is the same");
        return new Observation(document.Sections.ToArray(), stories.HasEvenAndOddHeaders, html, body);
    }

    private static WordIndexPolicy Policy(WordIndexMode? mode, bool onDemand)
        => new() { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-headers-odt"), ForcedMode = mode, IndexesOnDemand = onDemand };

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
