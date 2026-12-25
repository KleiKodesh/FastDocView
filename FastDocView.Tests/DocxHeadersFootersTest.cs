using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// .docx headers and footers for the paged view (docs/paged-view/PAGINATION-CONTRACT.md §4-§5): w:headerReference /
/// w:footerReference per section with linked-to-previous resolved ([MS-OI29500] 2.1.294-2.1.299), w:titlePg, settings.xml
/// w:evenAndOddHeaders, w:pgNumType w:fmt, stories rendered on their own (page fields as placeholders, a picture through the
/// header part's own relationships), and the same sections from an in-memory open, a cold sidecar open and the reopened sidecar.
/// With real .docx files: their header ids, the first header's size and render time.
/// </summary>
public static class DocxHeadersFootersTest
{
    private const string FixtureVersion = "v1";
    private const string WordNamespaces = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" "
        + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        + "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" "
        + "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        + "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"";
    private const string RelationshipPrefix = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private static readonly Regex PictureId = new("data-word-picture=\"([^\"]+)\"", RegexOptions.Compiled);

    // a 1 x 1 PNG
    private static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    public static void Run(IEnumerable<string> realPaths)
    {
        TestReport.Step("Headers and footers (.docx): story ids per section, linked to previous, page fields, pictures");
        OneSection();
        LinkedSections();
        TextThroughObjects();
        KeptThroughEdits();
        FollowAStyle();
        FollowTheirSection();
        foreach (string path in realPaths.Where(path => File.Exists(path) && path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))) RealDocument(path);
    }

    private static string P(string text, string paragraphProperties = "")
        => "<w:p>" + (paragraphProperties.Length > 0 ? "<w:pPr>" + paragraphProperties + "</w:pPr>" : "")
         + (text.Length > 0 ? "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>" : "") + "</w:p>";

    private const string PageSetup = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";

    private static string Reference(string kind, string type, string id) => $"<w:{kind}Reference w:type=\"{type}\" r:id=\"{id}\"/>";

    private static string Story(string kind, string content) => $"<?xml version=\"1.0\"?><w:{(kind == "header" ? "hdr" : "ftr")} {WordNamespaces}>{content}</w:{(kind == "header" ? "hdr" : "ftr")}>";

    private const string InlinePicture =
        "<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"254000\" cy=\"254000\"/><wp:docPr id=\"1\" name=\"Logo\"/>"
        + "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"0\" name=\"logo.png\"/><pic:cNvPicPr/></pic:nvPicPr>"
        + "<pic:blipFill><a:blip r:embed=\"rIdLogo\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"254000\" cy=\"254000\"/></a:xfrm>"
        + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";

    private const string HeaderLinkAndTextBox =
        "<w:p><w:hyperlink r:id=\"rIdLink\"><w:r><w:t>site</w:t></w:r></w:hyperlink><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"position:absolute;width:100pt;height:30pt\">"
        + "<v:textbox><w:txbxContent><w:p><w:r><w:t>Boxed header text</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>";

    private const string PageFields =
        "<w:p><w:r><w:t xml:space=\"preserve\">Page </w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r>"
        + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t xml:space=\"preserve\"> of </w:t></w:r>"
        + "<w:fldSimple w:instr=\" NUMPAGES \\* roman \"><w:r><w:t>9</w:t></w:r></w:fldSimple>"
        + "<w:r><w:t xml:space=\"preserve\"> section </w:t></w:r><w:fldSimple w:instr=\" SECTIONPAGES \"><w:r><w:t>3</w:t></w:r></w:fldSimple></w:p>";

    /// <summary>
    /// Objects a header's text runs through (a page background set "behind text", a centred watermark): their place on the page,
    /// negative offsets kept, for the paged view to draw them there instead of in the header's flow (issue KleiKodeshProject#428).
    /// </summary>
    private static void TextThroughObjects()
    {
        string Anchor(string horizontal, string vertical, string isBehind) => InlinePicture
            .Replace("<wp:inline ", $"<wp:anchor behindDoc=\"{isBehind}\" ").Replace("</wp:inline>", "</wp:anchor>")
            .Replace("<wp:extent", $"<wp:positionH {horizontal}</wp:positionH><wp:positionV {vertical}</wp:positionV><wp:extent")
            .Replace("<wp:docPr", "<wp:wrapNone/><wp:docPr");
        const string Watermark = "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"position:absolute;margin-left:0;margin-top:0;width:100pt;height:30pt;z-index:-251657216;"
            + "mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin\">"
            + "<v:textbox><w:txbxContent><w:p><w:r><w:t>Draft</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>";
        string content = "<w:p>" + Anchor("relativeFrom=\"margin\"><wp:posOffset>-804333</wp:posOffset>", "relativeFrom=\"margin\"><wp:posOffset>-1054735</wp:posOffset>", "1") + "</w:p>"
            + "<w:p>" + Anchor("relativeFrom=\"page\"><wp:align>center</wp:align>", "relativeFrom=\"paragraph\"><wp:posOffset>-127000</wp:posOffset>", "0") + "</w:p>"
            + "<w:p>" + Watermark + "</w:p>";
        string path = WritePackage("text-through", P("body text") + "<w:sectPr>" + Reference("header", "default", "rIdH1") + PageSetup + "</w:sectPr>",
            [("rIdH1", "word/header1.xml", Story("header", content), [("rIdLogo", "image", "media/logo.png")])], settings: "");
        OpenAllWays("text-through", path, document =>
        {
            string html = ((IWordDocumentWithHeadersFooters)document).RenderHeaderFooter(1)!.Html;
            TestReport.Check(html.Contains("--text-through:behind;--story-left:margin -63.333;--story-top:margin -83.05;"), "docx header picture behind the text: its place from the margins, negative offsets kept");
            TestReport.Check(html.Contains("--text-through:front;--story-left:page center;--story-top:paragraph -10;"), "docx header picture in front: centred on the page, offset from its paragraph");
            TestReport.Check(html.Contains("--text-through:behind;--story-left:margin center;--story-top:margin center;"), "docx header VML watermark: behind the text, centred in the margins");
        });
    }

    /// <summary>One section: default / first / even headers, a default footer with page fields, w:titlePg, even-and-odd headers, a roman page number format.</summary>
    private static void OneSection()
    {
        var stories = new List<(string id, string part, string xml, (string id, string type, string target)[] relationships)>
        {
            ("rIdH1", "word/header1.xml", Story("header", P("Default header") + "<w:p>" + InlinePicture + "</w:p>" + HeaderLinkAndTextBox),
                [("rIdLogo", "image", "media/logo.png"), ("rIdLink", "hyperlink", "https://example.org/")]),
            ("rIdH2", "word/header2.xml", Story("header", P("First page header", "<w:jc w:val=\"center\"/>")), []),
            ("rIdH3", "word/header3.xml", Story("header", "<w:tbl><w:tr><w:tc>" + P("Even header cell") + "</w:tc></w:tr></w:tbl>" + P("")), []),
            ("rIdF1", "word/footer1.xml", Story("footer", PageFields), []),
        };
        string body = P("body text")
            + "<w:sectPr>" + Reference("header", "default", "rIdH1") + Reference("header", "first", "rIdH2") + Reference("header", "even", "rIdH3")
            + Reference("footer", "default", "rIdF1") + "<w:footerReference r:id=\"rIdF1\"/>" + PageSetup + "<w:pgNumType w:fmt=\"lowerRoman\" w:start=\"1\"/><w:titlePg/></w:sectPr>";
        string path = WritePackage("one-section", body, stories, settings: "<w:evenAndOddHeaders/>");
        OpenAllWays("one-section", path, document =>
        {
            var headers = (IWordDocumentWithHeadersFooters)document;
            WordDocumentSection section = document.Sections[0];
            TestReport.Check(document.Sections.Count == 1 && section.Headers == new WordDocumentHeaderFooterSet(1, 2, 3, 4, 0, 0),
                             $"docx stories numbered by first reference: header default / first / even, footer default; a reference without w:type is ignored ({section.Headers})");
            TestReport.Check(section.HasTitlePage && section.PageNumberFormat == "lowerRoman" && section.PageNumberStart == 1,
                             $"docx w:titlePg, w:pgNumType w:fmt lowerRoman start 1 ({section.HasTitlePage}, {section.PageNumberFormat}, {section.PageNumberStart})");
            TestReport.Check(headers.HasEvenAndOddHeaders, "docx settings.xml w:evenAndOddHeaders → HasEvenAndOddHeaders");

            var watch = Stopwatch.StartNew();
            WordDocumentHeaderFooterHtml? header = headers.RenderHeaderFooter(1);
            double firstMs = watch.Elapsed.TotalMilliseconds;
            TestReport.Check(header is { Id: 1 } && header.Html.Contains("Default header") && !header.Html.Contains("body text"),
                             $"docx header 1 rendered from its own part, not the body ({firstMs:0.0} ms, {header?.Html.Length ?? 0} chars)");
            Match picture = PictureId.Match(header?.Html ?? "");
            WordDocumentPicture? read = picture.Success ? document.ReadPicture(System.Net.WebUtility.HtmlDecode(picture.Groups[1].Value)) : null;
            TestReport.Check(read is { ContentType: "image/png" } && read.Bytes.SequenceEqual(Png),
                             $"docx a picture in a header resolves through word/_rels/header1.xml.rels and reads back ({(picture.Success ? picture.Groups[1].Value : "no picture id")})");
            TestReport.Check(header is not null && header.Html.Contains("href=\"https://example.org/\"") && header.Html.Contains("Boxed header text"),
                             "docx a header's hyperlink resolves through its own relationships; a text box in a header renders like the body's");
            TestReport.Check(headers.RenderHeaderFooter(2) is { } first && first.Html.Contains("First page header") && first.Html.Contains("text-align"),
                             "docx first-page header: its paragraph formatting rendered");
            TestReport.Check(headers.RenderHeaderFooter(3) is { } even && even.Html.Contains("<table") && even.Html.Contains("Even header cell"),
                             "docx even header: a table rendered as in the body");
            string footer = headers.RenderHeaderFooter(4)?.Html ?? "";
            TestReport.Check(footer.Contains("data-field=\"PAGE\"") && footer.Contains("data-field=\"NUMPAGES\"") && footer.Contains("data-field=\"SECTIONPAGES\"")
                             && footer.Contains("data-format=\"roman\"") && !footer.Contains(">7<") && !footer.Contains(">9<"),
                             $"docx footer PAGE / NUMPAGES \\* roman / SECTIONPAGES → field-page-placeholder spans with data-field and data-format, saved results dropped ({footer})");
            watch.Restart();
            WordDocumentHeaderFooterHtml? again = headers.RenderHeaderFooter(1);
            TestReport.Check(again?.Html == header?.Html, $"docx a rendered story is cached ({watch.Elapsed.TotalMilliseconds:0.00} ms the second time)");
            TestReport.Check(headers.RenderHeaderFooter(0) is null && headers.RenderHeaderFooter(5) is null && headers.RenderHeaderFooter(-1) is null,
                             "docx an unknown story id renders nothing");
        });
    }

    /// <summary>
    /// Linked to previous: section 2 overrides only the default footer and inherits the rest (the first-page header too, without
    /// its own w:titlePg); section 3 leaves everything out and keeps section 2's stories (a continuous section stays apart); section 4's default header names no part
    /// (a blank header that breaks the link); a decimal format is null.
    /// </summary>
    private static void LinkedSections()
    {
        var stories = new List<(string id, string part, string xml, (string id, string type, string target)[] relationships)>
        {
            ("rIdH1", "word/header1.xml", Story("header", P("Header one")), []),
            ("rIdHF", "word/header2.xml", Story("header", P("Title header")), []),
            ("rIdF1", "word/footer1.xml", Story("footer", P("Footer one")), []),
            ("rIdF2", "word/footer2.xml", Story("footer", P("Footer two")), []),
            ("rIdF1b", "word/footer1.xml", "", []),     // a second id for the same part: one story
        };
        string body =
            P("section 1", "<w:sectPr>" + Reference("header", "default", "rIdH1") + Reference("header", "first", "rIdHF") + Reference("footer", "default", "rIdF1")
                           + PageSetup + "<w:titlePg/></w:sectPr>")
          + P("section 2", "<w:sectPr><w:type w:val=\"continuous\"/>" + Reference("footer", "default", "rIdF2") + PageSetup + "<w:pgNumType w:fmt=\"decimal\"/></w:sectPr>")
          + P("section 3", "<w:sectPr><w:type w:val=\"continuous\"/>" + PageSetup + "</w:sectPr>")
          + P("section 4", "<w:sectPr><w:type w:val=\"continuous\"/>" + Reference("header", "default", "rIdMissing") + Reference("footer", "even", "rIdF1b") + PageSetup + "</w:sectPr>")
          + P("section 5")
          + "<w:sectPr><w:type w:val=\"continuous\"/>" + PageSetup + "</w:sectPr>";
        string path = WritePackage("linked", body, stories, settings: null);
        OpenAllWays("linked", path, document =>
        {
            IReadOnlyList<WordDocumentSection> sections = document.Sections;
            string described = string.Join(" | ", sections.Select(section => $"{section.FirstBlockIndex}: {section.Headers}"));
            // all five stay apart: a continuous section never merges (WordDocumentSection.FromSectionEnds, the footnote page-break rule)
            TestReport.Check(sections.Count == 5, $"docx continuous sections stay apart (5 of 5: {described})");
            if (sections.Count != 5) return;
            TestReport.Check(sections[0].Headers == new WordDocumentHeaderFooterSet(1, 2, 0, 3, 0, 0),
                             $"docx first section: the types it leaves out are none ({sections[0].Headers})");
            TestReport.Check(sections[1].FirstBlockIndex == 1 && sections[1].Headers == new WordDocumentHeaderFooterSet(1, 2, 0, 4, 0, 0) && sections[1].PageNumberFormat is null
                             && !sections[1].HasTitlePage,
                             $"docx section 2 overrides only the footer: the header and the first-page header link to section 1 ([MS-OI29500] 2.1.298 b, 2.1.299 b); w:fmt decimal = null ({sections[1].Headers})");
            TestReport.Check(sections[2].Headers == sections[1].Headers && sections[2].HasSameLayout(sections[1]),
                             $"docx section 3 leaves everything out: the same stories and layout as section 2 ({sections[2].Headers})");
            TestReport.Check(sections[3].FirstBlockIndex == 3 && sections[3].Headers == new WordDocumentHeaderFooterSet(0, 2, 0, 4, 0, 3) && sections[4].Headers == sections[3].Headers,
                             $"docx a reference naming no part is a blank story that breaks the link; a second r:id for a part already seen is the same story ({sections[3].Headers})");
            var headers = (IWordDocumentWithHeadersFooters)document;
            TestReport.Check(!headers.HasEvenAndOddHeaders, "docx without w:evenAndOddHeaders: HasEvenAndOddHeaders false");
            TestReport.Check(headers.RenderHeaderFooter(4)?.Html.Contains("Footer two") == true && headers.RenderHeaderFooter(3)?.Html.Contains("Footer one") == true,
                             "docx footers of linked sections render their own parts");
        });
    }

    /// <summary>The same sections and stories from an in-memory open, a cold sidecar open (index on demand) and the reopened sidecar.</summary>
    private static void OpenAllWays(string name, string path, Action<IWordWindowedDocument> inspect)
    {
        string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-headers-docx-" + name);
        if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
        var results = new List<(WordDocumentSection[] sections, string[] stories)>();
        foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar, WordIndexMode.Sidecar })
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = cache, ForcedMode = mode });
            while (!document.IsIndexComplete) document.ScanAhead(1);
            if (results.Count == 0) inspect(document);
            var headers = (IWordDocumentWithHeadersFooters)document;
            var stories = new List<string>();
            for (int id = 1; headers.RenderHeaderFooter(id) is { } story; id++) stories.Add(story.Html);
            results.Add((document.Sections.ToArray(), stories.ToArray()));
        }
        TestReport.Check(results.All(result => result.sections.SequenceEqual(results[0].sections) && result.stories.SequenceEqual(results[0].stories)),
                         $"docx {name}: in-memory, cold sidecar and reopened sidecar give the same sections and stories ({results[0].stories.Length} stories)");
    }

    private static void RealDocument(string path)
    {
        string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-headers-docx-real");
        if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.Sidecar });
        while (!document.IsIndexComplete) document.ScanAhead(1_000_000);
        IReadOnlyList<WordDocumentSection> sections = document.Sections;
        var headers = (IWordDocumentWithHeadersFooters)document;
        var ids = sections.SelectMany(section => new[] { section.Headers.HeaderDefault, section.Headers.HeaderFirst, section.Headers.HeaderEven,
                                                         section.Headers.FooterDefault, section.Headers.FooterFirst, section.Headers.FooterEven }).Where(id => id > 0).Distinct().OrderBy(id => id).ToArray();
        Console.WriteLine($"   {Path.GetFileName(path)}: {sections.Count} section(s), even-and-odd {headers.HasEvenAndOddHeaders}, {ids.Length} story id(s) ({(ids.Length > 0 ? ids[0] + ".." + ids[ids.Length - 1] : "none")}); "
                          + $"first section {sections[0].Headers}, page number format {sections[0].PageNumberFormat ?? "decimal"}");
        if (ids.Length == 0) return;
        var watch = Stopwatch.StartNew();
        WordDocumentHeaderFooterHtml? first = headers.RenderHeaderFooter(ids[0]);
        double ms = watch.Elapsed.TotalMilliseconds;
        Console.WriteLine($"   {Path.GetFileName(path)}: story {ids[0]} rendered: {first?.Html.Length ?? 0} chars in {ms:0.0} ms");
        TestReport.Check(first is not null && ids.All(id => headers.RenderHeaderFooter(id) is not null), $"{Path.GetFileName(path)}: every referenced story renders");
    }

    /// <summary>
    /// A key in the body leaves the notes, headers and footers drawn as they are, but for one whose field reads the body. Drawn as a fresh open of the
    /// saved file draws them, after every edit.
    /// </summary>
    private static void KeptThroughEdits()
    {
        const string reference = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> REF mark </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        static string Note(int id, string content) => $"<w:footnote w:id=\"{id}\"><w:p>{content}</w:p></w:footnote>";
        static string Refers(string text, int id) => $"<w:p><w:r><w:t>{text}</w:t></w:r><w:r><w:footnoteReference w:id=\"{id}\"/></w:r></w:p>";
        string body = "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"mark\"/><w:r><w:t>marked</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>" + P("plain") + Refers("one", 2) + Refers("two", 3)
                      + $"<w:sectPr>{Reference("header", "default", "rIdH")}{Reference("footer", "default", "rIdF")}{PageSetup}</w:sectPr>";
        string path = WritePackage("kept", body,
        [
            ("rIdH", "word/header1.xml", Story("header", P("own text")), []),
            ("rIdF", "word/footer1.xml", Story("footer", $"<w:p>{reference}</w:p>"), []),
            ("rIdN", "word/footnotes.xml", $"<?xml version=\"1.0\"?><w:footnotes {WordNamespaces}>{Note(2, "<w:r><w:t>own note</w:t></w:r>")}{Note(3, reference)}</w:footnotes>", []),
        ], null);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string first = Stories(document);
        TestReport.Check(first.Contains("own text") && first.Contains("own note") && Regex.Matches(first, "marked").Count == 2, "two stories and two notes, a REF to the body in one of each");
        void After(string what, Action edit, int drawn, Func<string, bool> holds) => DrawnAfter(document, what, edit, drawn, holds);
        After("a key in a plain paragraph", () => document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "x")), 2, now => now == first);
        After("a key in the text a REF shows", () => document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(3, 0, "X")), 2, now => Regex.Matches(now, "marXked").Count == 2);
        After("a paragraph with a note deleted: the next note's number", () => document.SpliceBlocksForTest(2, 2, ""), 2, now => now.Contains("marXked"));
        // the footer, the next note (its number), and the note back in the text: the save above took it out of its part and holds its XML now (DocxLiveBody.Keep)
        After("its undo", () => document.Undo(), 3, now => Regex.Matches(now, "own note").Count == 1);
    }

    /// <summary>Headers / footers 1 and 2 and every note, as drawn.</summary>
    private static string Stories(DocxWindowedDocument document) => string.Join(" | ", Enumerable.Range(1, 2).Select(id => document.RenderHeaderFooter(id)?.Html))
        + " | " + string.Join(" | ", document.RenderBlocks(0, document.BlockCount).SelectMany(block => block.Notes).Select(note => note.Label + note.Html));

    /// <summary>After <paramref name="edit"/>: <paramref name="drawn"/> stories are drawn again, all as a fresh open of the saved file draws them, and the note list draws the notes as the text does.</summary>
    private static void DrawnAfter(DocxWindowedDocument document, string what, Action edit, int drawn, Func<string, bool> holds)
    {
        edit();
        int before = document.StoriesDrawnForTest;
        string now = Stories(document);
        int again = document.StoriesDrawnForTest - before;
        string saved = Path.Combine(TestReport.OutputDirectory, "headers-docx-kept-saved.docx");
        File.Delete(saved);
        document.SaveEditsAsCopy(saved);
        using DocxWindowedDocument fresh = DocxWindowedDocument.Open(saved, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        fresh.ScanAhead(int.MaxValue);
        TestReport.Check(again == drawn && now == Stories(fresh) && holds(now), $"{what}: {again} notes, headers and footers drawn again ({drawn} expected), as a fresh open draws them");
        string listed = string.Join(" | ", document.RenderNotes(0, 100).Select(note => note.Label + note.Html));
        TestReport.Check(now.EndsWith(" | " + listed, StringComparison.Ordinal) && document.StoriesDrawnForTest - before == drawn, $"{what}: the note list has the notes as the text has them, none drawn again");
    }

    /// <summary>A header and a note in a style: the style updated from a paragraph of the body changes them, and so do its undo and redo.</summary>
    private static void FollowAStyle()
    {
        const string heading = "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:rPr><w:b/></w:rPr></w:style>";
        const string styled = "<w:pStyle w:val=\"Heading1\"/>";
        string body = P("plain") + $"<w:p><w:pPr>{styled}</w:pPr><w:r><w:rPr><w:color w:val=\"C00000\"/></w:rPr><w:t>coloured</w:t></w:r></w:p>"
                      + $"<w:p><w:r><w:t>one</w:t></w:r><w:r><w:footnoteReference w:id=\"2\"/></w:r></w:p><w:sectPr>{Reference("header", "default", "rIdH")}{PageSetup}</w:sectPr>";
        string path = WritePackage("follow-style", body,
        [
            ("rIdH", "word/header1.xml", Story("header", P("head", styled)), []),
            ("rIdN", "word/footnotes.xml", $"<?xml version=\"1.0\"?><w:footnotes {WordNamespaces}><w:footnote w:id=\"2\">{P("note", styled)}</w:footnote></w:footnotes>", []),
        ], null, heading);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string first = Stories(document);
        static int Coloured(string stories) => Regex.Matches(stories, "c00000", RegexOptions.IgnoreCase).Count;
        TestReport.Check(first.Contains("head") && first.Contains("note") && Coloured(first) == 0, "a header and a note in the style, not coloured yet");
        DrawnAfter(document, "their style updated from a paragraph of the body", () => document.ApplyParagraphEdit(1, new DocxParagraphUpdateStyle(1, "heading 1", 0, 8)), 2, now => Coloured(now) == 2);
        DrawnAfter(document, "its undo", () => document.Undo(), 2, now => now == first);
        DrawnAfter(document, "its redo", () => document.Redo(), 2, now => Coloured(now) == 2);
    }

    /// <summary>
    /// Two sections of different widths with one header, and a note in each: a picture nearer the narrow column's right edge is nearer the wide one's left. The
    /// break between them deleted, undone and made again: the header and the first section's note are drawn in the column they are in now.
    /// </summary>
    private static void FollowTheirSection()
    {
        // 150 points from the column's start, 20 wide: past the middle of 234 points, before that of 468
        string picture = InlinePicture.Replace("<wp:inline ", "<wp:anchor behindDoc=\"0\" ").Replace("</wp:inline>", "</wp:anchor>")
            .Replace("<wp:extent", "<wp:positionH relativeFrom=\"column\"><wp:posOffset>1905000</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent")
            .Replace("<wp:docPr", "<wp:wrapSquare wrapText=\"bothSides\"/><wp:docPr");
        string narrow = PageSetup.Replace("w:w=\"12240\"", "w:w=\"7560\""), header = Reference("header", "default", "rIdH");
        static string Refers(string text, int id) => $"<w:p><w:r><w:t>{text}</w:t></w:r><w:r><w:footnoteReference w:id=\"{id}\"/></w:r></w:p>";
        string Note(int id) => $"<w:footnote w:id=\"{id}\"><w:p>{picture}<w:r><w:t>note {id}</w:t></w:r></w:p></w:footnote>";
        string path = WritePackage("follow-section", Refers("one", 2) + P("", $"<w:sectPr>{header}{narrow}</w:sectPr>") + Refers("two", 3) + $"<w:sectPr>{header}{PageSetup}</w:sectPr>",
        [
            ("rIdH", "word/header1.xml", Story("header", $"<w:p>{picture}<w:r><w:t>head</w:t></w:r></w:p>"), [("rIdLogo", "image", "media/logo.png")]),
            ("rIdN", "word/footnotes.xml", $"<?xml version=\"1.0\"?><w:footnotes {WordNamespaces}>{Note(2)}{Note(3)}</w:footnotes>", [("rIdLogo", "image", "media/logo.png")]),
        ], null);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string first = Stories(document);
        static int OnTheRight(string stories) => Regex.Matches(stories, "float:right").Count;
        TestReport.Check(document.Sections.Count == 2 && OnTheRight(first) == 2, $"the header's and the first note's picture on the narrow column's right, the second note's not ({OnTheRight(first)})");
        DrawnAfter(document, "the section break deleted", () => document.SpliceBlocksForTest(1, 1, ""), 2, now => document.Sections.Count == 1 && OnTheRight(now) == 0);
        DrawnAfter(document, "its undo", () => document.Undo(), 2, now => document.Sections.Count == 2 && now == first);
        DrawnAfter(document, "its redo", () => document.Redo(), 2, now => document.Sections.Count == 1 && OnTheRight(now) == 0);
    }

    internal static string WritePackage(string name, string body, List<(string id, string part, string xml, (string id, string type, string target)[] relationships)> stories, string? settings, string styles = "")
    {
        string path = Path.Combine(TestReport.OutputDirectory, $"headers-docx-{FixtureVersion}-{name}.docx");
        if (File.Exists(path)) File.Delete(path);
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Add(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new UTF8Encoding(false));
            writer.Write(text);
        }
        string Relationships(IEnumerable<(string id, string type, string target)> relationships)
            => "<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
             + string.Concat(relationships.Select(r => $"<Relationship Id=\"{r.id}\" Type=\"{RelationshipPrefix}{r.type}\" Target=\"{r.target}\"{(r.type == "hyperlink" ? " TargetMode=\"External\"" : "")}/>"))
             + "</Relationships>";
        Add("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
            + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + "<Default Extension=\"png\" ContentType=\"image/png\"/>"
            + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
        Add("_rels/.rels", Relationships([("rId1", "officeDocument", "word/document.xml")]));
        var documentRelationships = new List<(string, string, string)> { ("rIdS", "styles", "styles.xml") };
        if (settings is not null) documentRelationships.Add(("rIdT", "settings", "settings.xml"));
        foreach (var story in stories) documentRelationships.Add((story.id, story.part.Contains("header") ? "header" : story.part.Contains("footnotes") ? "footnotes" : "footer", story.part.Substring("word/".Length)));
        Add("word/_rels/document.xml.rels", Relationships(documentRelationships));
        Add("word/styles.xml", $"<?xml version=\"1.0\"?><w:styles {WordNamespaces}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>{styles}</w:styles>");
        if (settings is not null) Add("word/settings.xml", $"<?xml version=\"1.0\"?><w:settings {WordNamespaces}>{settings}</w:settings>");
        foreach (var story in stories)
        {
            if (story.xml.Length == 0) continue;
            Add(story.part, story.xml);
            if (story.relationships.Length > 0) Add("word/_rels/" + story.part.Substring("word/".Length) + ".rels", Relationships(story.relationships));
        }
        if (stories.Any(story => story.relationships.Any(r => r.type == "image")))
            using (Stream png = zip.CreateEntry("word/media/logo.png").Open()) png.Write(Png, 0, Png.Length);
        Add("word/document.xml", $"<?xml version=\"1.0\"?><w:document {WordNamespaces}><w:body>{body}</w:body></w:document>");
        return path;
    }
}
