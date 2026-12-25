using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Tests;

/// <summary>
/// The .docx data the paged view needs (docs/paged-view/PAGINATION-CONTRACT.md): every section's page layout from w:sectPr
/// (paper size, header / footer distance, columns, break type, direction, title page, page number start, column balance),
/// the saved page breaks (w:lastRenderedPageBreak, IWordDocumentWithPageAnchors), the pagination attributes on paragraphs
/// and rows (direct and through styles), the column-break marker, and the same sections and anchors from a cold open, an
/// in-memory open and a reopened sidecar index. With the real sample: section / anchor counts and the cold index time.
/// </summary>
public static class DocxPagedViewDataTest
{
    private const string FixtureVersion = "v1";
    private const string WordNamespaces = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\"";

    public static void Run(IEnumerable<string> realPaths)
    {
        TestReport.Step("Paged view data (.docx): sections, saved page breaks, pagination attributes");
        Sections();
        CompatibilitySections();
        PageAnchors();
        Attributes();
        AfterEnter();
        CellKeeps();
        TableKeepDataTest.Run();
        UnknownStyleFormat();
        MirrorMargins();
        ParagraphSpacing();
        MarkLineAfterPageBreak();
        VerticalAlignment();
        PagePlacedShapes();
        PageBorders();
        foreach (string path in realPaths.Where(path => File.Exists(path) && path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))) RealDocument(path);
    }

    // w:pgBorders per section (test-data/paged-borders/page-borders-v1.docx; the .rtf is Word's own save of it: \pgbrdr*,
    // \pgbrdropt), also from the saved index (.docx format 31, RTF format 33)
    private static void PageBorders()
    {
        foreach ((string extension, string setting) in new[] { (".docx", "w:pgBorders"), (".rtf", "\\pgbrdr* / \\pgbrdropt") })
        {
            string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-borders", "page-borders-v1" + extension));
            if (!File.Exists(path)) { TestReport.Check(false, $"test-data/paged-borders/page-borders-v1{extension} present"); continue; }
            var sidecar = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-borders" + extension.TrimStart('.')), ForcedMode = WordIndexMode.Sidecar };
            try { Directory.Delete(sidecar.CacheDirectory!, true); } catch (DirectoryNotFoundException) { }
            for (int pass = 0; pass < 2; pass++)
            {
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, sidecar);
                while (!document.IsIndexComplete) document.ScanAhead(1000);
                string Describe(WordDocumentPageBorders b) => $"{(b.IsFromPageEdge ? "page" : "text")} {b.Top.Style}/{b.Top.WidthEighths}/{b.Top.Color}/{b.Top.SpacePoints} {b.Right.Style}";
                string got = string.Join(" | ", document.Sections.Select(section => Describe(section.PageBorders)));
                TestReport.Check(got == "page single/12/FF0000/24 single | text double/24/0000FF/4 double",
                    $"{extension} ({(pass == 0 ? "first open" : "reopen from the saved index")}): {setting} per section (got [{got}])");
            }
        }
    }

    // wp:anchor wrapNone placed by posOffset from the page edge (test-data/paged-real/hon-yosef-libreoffice.docx's cover:
    // 151130 / 5519420 EMU across, 213995 EMU down) carries its page position for the paged view
    private static void PagePlacedShapes()
    {
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-real", "hon-yosef-libreoffice.docx"));
        if (!File.Exists(path)) { TestReport.Check(false, "test-data/paged-real/hon-yosef-libreoffice.docx present"); return; }
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        string html = document.RenderBlocks(0, 1)[0].Html;
        TestReport.Check(html.Contains("--page-left:11.9;--page-left-origin:page;--page-top:16.85;--page-top-origin:page;")
                         && html.Contains("--page-left:434.6;--page-left-origin:page;--page-top:16.85;--page-top-origin:page;"),
            ".docx: wrapNone anchors placed from the page edge carry their page position (wp:positionH / positionV posOffset)");
    }

    // w:vAlign per section (test-data/paged-sides/vertical-alignment-v2.docx: center, bottom, top), also from the saved index
    private static void VerticalAlignment()
    {
        // the .rtf is Word's own save of the .docx (\vertalc / \vertal)
        foreach ((string extension, string setting) in new[] { (".docx", "w:vAlign"), (".rtf", "\\vertalc / \\vertal") })
        {
            string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-sides", "vertical-alignment-v2" + extension));
            if (!File.Exists(path)) { TestReport.Check(false, $"test-data/paged-sides/vertical-alignment-v2{extension} present"); continue; }
            var sidecar = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-valign" + extension.TrimStart('.')), ForcedMode = WordIndexMode.Sidecar };
            try { Directory.Delete(sidecar.CacheDirectory!, true); } catch (DirectoryNotFoundException) { }
            for (int pass = 0; pass < 2; pass++)
            {
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, sidecar);
                while (!document.IsIndexComplete) document.ScanAhead(1000);
                string got = string.Join(" ", document.Sections.Select(section => section.VerticalAlignment));
                TestReport.Check(got == "Center Bottom Top", $"{extension} ({(pass == 0 ? "first open" : "reopen from the saved index")}): {setting} per section (got [{got}])");
            }
        }
    }

    // test-data/paged-spacing (word-pdf.yml paragraphInfo: 20 pt apart without w:doNotUseHTMLParagraphAutoSpacing, 30 pt with it;
    // the .doc / .rtf are Word's own saves): the larger of the spacings, or their sum - also from the saved RTF index (format 34)
    private static void ParagraphSpacing()
    {
        // the .odt are LibreOffice's saves (settings.xml AddParaTableSpacing false / true)
        foreach (string extension in new[] { ".docx", ".doc", ".rtf", ".odt" })
            foreach ((string name, bool larger) in new[] { ("paragraph-spacing-v1", true), ("paragraph-spacing-html-off-v1", false) })
            {
                string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-spacing", name + extension));
                if (!File.Exists(path)) { TestReport.Check(false, $"test-data/paged-spacing/{name}{extension} present"); continue; }
                var sidecar = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-spacing-" + extension.TrimStart('.')), ForcedMode = WordIndexMode.Sidecar };
                for (int pass = 0; pass < 2; pass++)
                {
                    using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, sidecar);
                    while (!document.IsIndexComplete) document.ScanAhead(1000);
                    bool got = (document as IWordDocumentWithParagraphSpacing)?.UsesLargerParagraphSpacing ?? false;
                    TestReport.Check(got == larger, $"{name}{extension} ({(pass == 0 ? "first open" : "reopen")}): paragraphs {(larger ? "the larger" : "the sum")} of their spacings apart (got {(got ? "larger" : "sum")})");
                }
            }
    }

    // the line of the mark after a page break (IWordDocumentWithCompatibilityMode.HasMarkLineAfterPageBreak), from the file and, for .rtf, from the saved index;
    // the .word.* files are Word's own saves, the .patched.* ones those with bytes changed by make-table-keep-fixtures.py
    // (test-data/paged-tables, Word's pages in word-pages.txt)
    private static void MarkLineAfterPageBreak()
    {
        foreach ((string name, bool expected) in new[] { ("break-mark-v2.docx", false), ("break-mark-split-v2.docx", true), ("break-runs-mode-12-split-v1.docx", true),
                                                         ("break-runs-mode-14-split-v1.docx", true), ("break-runs-mode-11-split-v1.docx", true), ("break-runs-no-mode-split-v1.docx", true),
                                                         ("break-runs-mode-14-split-off-v1.docx", false), ("break-runs-split-v1.docx", true), ("break-runs-no-mode-v1.docx", false), ("break-mark-v2.word.doc", true),
                                                         ("break-mark-v2.word.rtf", true), ("break-mark-no-split-v2.patched.rtf", false), ("break-mark-v2.word.odt", false) })
        {
            string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-tables", name));
            if (!File.Exists(path)) { TestReport.Check(false, $"test-data/paged-tables/{name} present"); continue; }
            var sidecar = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-mark-line"), ForcedMode = WordIndexMode.Sidecar };
            for (int pass = 0; pass < 2; pass++)
            {
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, sidecar);
                while (!document.IsIndexComplete) document.ScanAhead(1000);
                bool got = ((IWordDocumentWithCompatibilityMode)document).HasMarkLineAfterPageBreak;
                TestReport.Check(got == expected, $"{name} ({(pass == 0 ? "first open" : "reopen")}): the mark after a page break has {(expected ? "a" : "no")} line (got {got})");
            }
        }
    }

    // settings.xml w:mirrorMargins: even pages swap the left and right margins (test-data/paged-sides/mirror-margins-v1.docx,
    // LibreOffice's PDF: text at 72 pt on pages 1 and 3, 180 pt on page 2)
    private static void MirrorMargins()
    {
        // the .doc / .rtf / .odt copies are LibreOffice's saves of the .docx (Dop fMirrorMargins, \margmirror, style:page-usage)
        foreach ((string extension, string setting) in new[] { (".docx", "settings w:mirrorMargins"), (".doc", "Dop fMirrorMargins"), (".rtf", "\\margmirror"),
                                                              (".odt", "style:page-usage mirrored") })
        {
            string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-sides", "mirror-margins-v1" + extension));
            if (!File.Exists(path)) { TestReport.Check(false, $"test-data/paged-sides/mirror-margins-v1{extension} present"); continue; }
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            while (!document.IsIndexComplete) document.ScanAhead(1000);
            TestReport.Check((document as IWordDocumentWithPageSides)?.HasMirrorMargins == true, $"{extension}: {setting} read (even pages swap the left and right margins)");
        }
        // RTF and ODT keep it in their index: the reopen from the saved index reads it back (RTF format 31, ODT 31)
        foreach (string extension in new[] { ".rtf", ".odt" })
        {
            string kept = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-sides", "mirror-margins-v1" + extension));
            var sidecar = new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-mirror-" + extension.TrimStart('.')), ForcedMode = WordIndexMode.Sidecar };
            try { Directory.Delete(sidecar.CacheDirectory!, true); } catch (DirectoryNotFoundException) { }
            for (int pass = 0; pass < 2 && File.Exists(kept); pass++)
            {
                using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(kept, sidecar);
                while (!document.IsIndexComplete) document.ScanAhead(1000);
                TestReport.Check((document as IWordDocumentWithPageSides)?.HasMirrorMargins == true, $"{extension} ({(pass == 0 ? "first open" : "reopen from the saved index")}): mirrored margins kept");
            }
        }
        // documents without the setting: off
        foreach (string name in new[] { Path.Combine("paged-breaks", "blank-header-v1.docx"), Path.Combine("paged-sides", "plain-margins-v1.doc"), Path.Combine("paged-sides", "plain-margins-v1.rtf"),
                                        Path.Combine("paged-borders", "page-borders-v1.odt") })
        {
            string plain = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", name));
            if (!File.Exists(plain)) { TestReport.Check(false, $"test-data/{name} present"); continue; }
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(plain, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            TestReport.Check((document as IWordDocumentWithPageSides)?.HasMirrorMargins == false, $"{Path.GetExtension(name)} without the setting: margins not mirrored");
        }
    }

    private static string P(string text, string paragraphProperties = "", string runContent = "")
        => "<w:p>" + (paragraphProperties.Length > 0 ? "<w:pPr>" + paragraphProperties + "</w:pPr>" : "")
         + "<w:r>" + runContent + (text.Length > 0 ? "<w:t xml:space=\"preserve\">" + text + "</w:t>" : "") + "</w:r></w:p>";

    private const string Portrait = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>";
    private const string Landscape = "<w:pgSz w:w=\"15840\" w:h=\"12240\" w:orient=\"landscape\"/>";
    private const string Margins = "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"700\" w:gutter=\"0\"/>";

    private static void Sections()
    {
        string body =
            P("a", "<w:sectPr>" + Portrait + Margins + "<w:pgNumType w:start=\"5\"/><w:titlePg/></w:sectPr>")
          + P("b", "<w:sectPr><w:type w:val=\"continuous\"/>" + Portrait + Margins + "<w:cols w:num=\"2\" w:space=\"360\" w:sep=\"1\"/></w:sectPr>")
          + P("c", "<w:sectPr><w:type w:val=\"evenPage\"/>" + Landscape + Margins + "<w:bidi/></w:sectPr>")
          + P("d", "<w:sectPr><w:type w:val=\"continuous\"/>" + Portrait + Margins + "</w:sectPr>")
          + P("e", "<w:sectPr><w:type w:val=\"oddPage\"/>" + Portrait + Margins
                   + "<w:cols w:equalWidth=\"0\" w:space=\"720\"><w:col w:w=\"3000\" w:space=\"500\"/><w:col w:w=\"4000\"/></w:cols></w:sectPr>")
          + P("f")
          + "<w:sectPr><w:type w:val=\"nextColumn\"/>" + Portrait + Margins + "<w:cols w:num=\"2\" w:space=\"720\"/></w:sectPr>";
        (IReadOnlyList<WordDocumentSection> sections, _) = OpenAllWays("sections", body);
        TestReport.Check(sections.Count == 6, $"docx sections: 6 w:sectPr, none merged ({sections.Count}: {Describe(sections)})");
        if (sections.Count != 6) return;
        WordDocumentSection first = sections[0], columns = sections[1], landscape = sections[2], back = sections[3], unequal = sections[4], last = sections[5];
        TestReport.Check(first.FirstBlockIndex == 0 && first.PageWidthTwips == 12240 && first.PageHeightTwips == 15840 && first.HeaderDistanceTwips == 720
                         && first.FooterDistanceTwips == 700 && first.HasTitlePage && first.PageNumberStart == 5 && first.ColumnCount == 1 && !first.IsRightToLeft,
                         $"docx section 1: Letter, header 720 / footer 700, w:titlePg, w:pgNumType start 5 ({first})");
        TestReport.Check(columns.FirstBlockIndex == 1 && columns.Start == WordDocumentSectionStart.Continuous && columns.ColumnCount == 2 && columns.ColumnSpacingTwips == 360
                         && columns.HasColumnSeparator && columns.IsColumnBalanceOff && !columns.HasTitlePage && columns.PageNumberStart == -1,
                         $"docx section 2: continuous, 2 columns 360 apart with a separator, not balanced: the next section starts a page (PropertyMap.cxx:1936-1938) ({columns})");
        TestReport.Check(landscape.FirstBlockIndex == 2 && landscape.Start == WordDocumentSectionStart.EvenPage && landscape.PageWidthTwips == 15840 && landscape.PageHeightTwips == 12240
                         && landscape.IsRightToLeft && landscape.ColumnCount == 1 && landscape.TextWidthTwips == 15840 - 2880,
                         $"docx section 3: even page, landscape as stored (15840 x 12240), w:bidi ({landscape})");
        TestReport.Check(back.FirstBlockIndex == 3 && back.Start == WordDocumentSectionStart.NextPage && back.PageWidthTwips == 12240,
                         $"docx section 4: continuous after a landscape section turns to next page (LibreOffice PropertyMap.cxx:1679-1696) ({back.Start})");
        TestReport.Check(unequal.FirstBlockIndex == 4 && unequal.Start == WordDocumentSectionStart.OddPage && unequal.ColumnCount == 2 && unequal.ColumnSpacingTwips == 500 && !unequal.HasColumnSeparator && !unequal.IsColumnBalanceOff,
                         $"docx section 5: odd page, unequal columns: one per w:col, their spacing ({unequal})");
        TestReport.Check(last.FirstBlockIndex == 5 && last.Start == WordDocumentSectionStart.NextColumn && last.ColumnCount == 2 && last.IsColumnBalanceOff,
                         $"docx last section (body w:sectPr): next column after a 2-column section, columns not balanced at the end (PropertyMap.cxx:903) ({last})");
    }

    /// <summary>settings.xml: w:noColumnBalance turns balancing off everywhere; compatibility mode 15 makes nextColumn a new page.</summary>
    private static void CompatibilitySections()
    {
        const string settings = "<w:compat><w:noColumnBalance/><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat>";
        string body =
            P("a", "<w:sectPr>" + Portrait + Margins + "<w:cols w:num=\"2\"/></w:sectPr>")
          + P("b", "<w:sectPr><w:type w:val=\"nextColumn\"/>" + Portrait + Margins + "<w:cols w:num=\"2\"/></w:sectPr>")
          + P("c")
          + "<w:sectPr>" + Portrait + Margins + "</w:sectPr>";
        (IReadOnlyList<WordDocumentSection> sections, _) = OpenAllWays("compat", body, settings: settings);
        TestReport.Check(sections.Count == 3 && sections[0].IsColumnBalanceOff && sections[0].ColumnSpacingTwips == -1 && sections[1].Start == WordDocumentSectionStart.NextPage
                         && sections[1].IsColumnBalanceOff && !sections[2].IsColumnBalanceOff && sections[2].ColumnCount == 1,
                         $"docx w:noColumnBalance on every columned section; nextColumn in compatibility mode 15 = next page ({Describe(sections)})");
    }

    private static void PageAnchors()
    {
        const string saved = "<w:lastRenderedPageBreak/>";
        string textBox = "<w:p><w:r><w:t>box</w:t></w:r><w:r><w:pict><v:shape style=\"width:100pt;height:50pt\"><v:textbox><w:txbxContent>"
                       + P("in box", runContent: saved) + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>";
        string body =
            P("first page")
          + P("starts page 2", runContent: saved)
          + "<w:p><w:r><w:t>abc</w:t>" + saved + "<w:t>def</w:t></w:r></w:p>"
          + "<w:tbl><w:tr><w:tc>" + P("t1") + "</w:tc></w:tr><w:tr><w:tc>" + P("t2", runContent: saved) + "</w:tc></w:tr></w:tbl>"
          + "<w:tbl><w:tr><w:tc><w:p><w:pPr><w:jc w:val=\"left\"/></w:pPr><w:r>" + saved + "<w:t>u1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
          + textBox
          + "<w:sdt><w:sdtContent>" + P("in a content control", runContent: saved) + "</w:sdtContent></w:sdt>";
        (_, IReadOnlyList<WordDocumentPageAnchor> anchors) = OpenAllWays("anchors", body, inspect: document =>
        {
            IReadOnlyList<WordDocumentBlockHtml> blocks = document.RenderBlocks(0, document.BlockCount);
            TestReport.Check(blocks.All(block => !block.Html.Contains("lastRendered") && !block.Html.Contains("page-break")),
                             "docx saved page breaks draw nothing in the HTML");
        });
        WordDocumentPageAnchor[] expected = [new(1, true, 1), new(2, false, 2), new(3, false, 3), new(4, true, 4), new(6, true, 5)];
        TestReport.Check(anchors.SequenceEqual(expected),
                         $"docx w:lastRenderedPageBreak anchors: at a block start, mid-paragraph, in a table after its text, at a table's start, in a content control; not in a text box ({string.Join(" ", anchors)})");
    }

    private static void Attributes()
    {
        const string styles =
            "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:keepNext/><w:keepLines/><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>"
          + "<w:style w:type=\"paragraph\" w:styleId=\"Chapter\"><w:name w:val=\"Chapter\"/><w:basedOn w:val=\"Heading1\"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style>"
          + "<w:style w:type=\"paragraph\" w:styleId=\"Guarded\"><w:name w:val=\"Guarded\"/><w:pPr><w:widowControl/></w:pPr></w:style>"
          + "<w:style w:type=\"table\" w:styleId=\"HeaderTable\"><w:name w:val=\"HeaderTable\"/><w:tblStylePr w:type=\"firstRow\"><w:trPr><w:tblHeader/></w:trPr></w:tblStylePr></w:style>";
        const string documentDefaults = "<w:docDefaults><w:pPrDefault><w:pPr><w:widowControl w:val=\"0\"/></w:pPr></w:pPrDefault></w:docDefaults>";
        string Row(string text, string trPr = "") => "<w:tr>" + (trPr.Length > 0 ? "<w:trPr>" + trPr + "</w:trPr>" : "") + "<w:tc>" + P(text) + "</w:tc></w:tr>";
        string body =
            P("plain")                                                                                         // 0: docDefaults widow control off
          + P("heading", "<w:pStyle w:val=\"Heading1\"/>")                                                     // 1: style keepNext + keepLines
          + P("chapter", "<w:pStyle w:val=\"Chapter\"/><w:keepNext w:val=\"0\"/>")                              // 2: inherited keepLines, pageBreakBefore; direct keepNext off
          + P("guarded", "<w:pStyle w:val=\"Guarded\"/>")                                                      // 3: widow control back on
          + P("direct", "<w:keepNext/><w:pageBreakBefore/><w:widowControl/>")                                  // 4: direct formatting
          + "<w:tbl><w:tblPr><w:tblStyle w:val=\"HeaderTable\"/><w:tblLook w:firstRow=\"1\"/></w:tblPr>"        // 5: table style first row repeats
          + Row("r1") + Row("r2", "<w:cantSplit/>") + "</w:tbl>"
          + "<w:tbl>" + Row("h1", "<w:tblHeader/>") + Row("h2", "<w:tblHeader/><w:cantSplit w:val=\"0\"/>")     // 6: leading header rows only
          + Row("body") + Row("late", "<w:tblHeader/>") + "</w:tbl>"
          + "<w:p><w:pPr><w:widowControl/></w:pPr><w:r><w:t>left</w:t><w:br w:type=\"column\"/><w:t>right</w:t><w:br w:type=\"page\"/><w:t>next</w:t><w:br/></w:r></w:p>";   // 7
        List<string> html = Render("attributes", body, styles, documentDefaults);
        string OpenTag(int block) => html.Count > block ? html[block].Substring(0, Math.Max(0, html[block].IndexOf('>'))) : "";
        string[] rows(int block) => html.Count > block ? html[block].Split(["<tr"], StringSplitOptions.None).Skip(1).Select(row => row.Substring(0, row.IndexOf('>'))).ToArray() : [];
        TestReport.Check(OpenTag(0).Contains("data-widow-control=\"0\"") && !OpenTag(0).Contains("data-keep"), $"docx docDefaults w:widowControl 0 → data-widow-control=\"0\" ({OpenTag(0)})");
        TestReport.Check(OpenTag(1).Contains("data-keep-next") && OpenTag(1).Contains("data-keep-lines") && !OpenTag(1).Contains("data-page-break-before"),
                         $"docx Heading style w:keepNext / w:keepLines → data-keep-next data-keep-lines ({OpenTag(1)})");
        TestReport.Check(!OpenTag(2).Contains("data-keep-next") && OpenTag(2).Contains("data-keep-lines") && OpenTag(2).Contains("data-page-break-before"),
                         $"docx basedOn chain: inherited keepLines, own pageBreakBefore, direct keepNext=0 wins ({OpenTag(2)})");
        TestReport.Check(!OpenTag(3).Contains("data-widow-control"), $"docx a style turning widow control back on: no attribute ({OpenTag(3)})");
        TestReport.Check(OpenTag(4).Contains("data-keep-next") && OpenTag(4).Contains("data-page-break-before") && !OpenTag(4).Contains("data-widow-control") && !OpenTag(4).Contains("data-keep-lines"),
                         $"docx direct w:keepNext / w:pageBreakBefore / w:widowControl ({OpenTag(4)})");
        // what an Enter's second half has otherwise (DocxParagraphEditor.Split): what the paragraph says itself stays with the first half, what its style says does not
        TestReport.Check(OpenTag(4).Contains("data-enter-pagination=\"\"") && OpenTag(2).Contains("data-enter-pagination=\"keep-next keep-lines page-break-before\"")
                         && !OpenTag(1).Contains("data-enter-") && !OpenTag(0).Contains("data-enter-"), $"docx data-enter-pagination only where a paragraph says it itself ({OpenTag(2)} {OpenTag(4)})");
        string[] styled = rows(5), headed = rows(6);
        TestReport.Check(styled.Length == 2 && styled[0].Contains("data-header-row") && !styled[1].Contains("data-header-row") && styled[1].Contains("data-cant-split") && !styled[0].Contains("data-cant-split"),
                         $"docx table style first-row w:tblHeader (first-row look) → data-header-row; w:cantSplit → data-cant-split ({string.Join(" | ", styled)})");
        TestReport.Check(headed.Length == 4 && headed[0].Contains("data-header-row") && headed[1].Contains("data-header-row") && !headed[1].Contains("data-cant-split")
                         && !headed[2].Contains("data-header-row") && !headed[3].Contains("data-header-row"),
                         $"docx w:tblHeader: only the leading rows repeat (LibreOffice DomainMapperTableManager.cxx:234-262) ({string.Join(" | ", headed)})");
        string breaks = html.Count > 7 ? html[7] : "";
        TestReport.Check(breaks.Contains("left<span class=\"column-break\" data-break-waits></span>right") && breaks.Contains("<span class=\"page-break\" data-break-waits></span>next") && breaks.Contains("next<br>"),
                         $"docx w:br column → span.column-break, page → span.page-break, plain → <br> ({breaks})");
        TestReport.Check(Html.WordDocumentHtmlStylesheet.Build(new Html.WordRunFormatting(), false).Contains(".column-break { display: block; }"),
                         "flow view stylesheet: .column-break ends the line and draws nothing");
    }

    // What an Enter's second half has otherwise, and that it is so: the halves drawn by the file after the Enter
    private static void AfterEnter()
    {
        const string styles =
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
          + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:next w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>"
          + "<w:style w:type=\"paragraph\" w:styleId=\"Close\"><w:name w:val=\"Close\"/><w:pPr><w:spacing w:before=\"200\" w:after=\"160\"/><w:contextualSpacing/></w:pPr></w:style>";
        List<string> html = Render("after-enter",
            P("plain") + P("heading", "<w:pStyle w:val=\"Heading1\"/>") + P("first", "<w:pStyle w:val=\"Close\"/>") + P("second", "<w:pStyle w:val=\"Close\"/>")
          + P("boxed", "<w:pBdr><w:top w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/></w:pBdr>") + P("auto", "<w:spacing w:beforeAutospacing=\"1\"/>"), styles, "");
        string OpenTag(int block) => html.Count > block ? html[block].Substring(0, Math.Max(0, html[block].IndexOf('>'))) : "";
        TestReport.Check(!OpenTag(0).Contains("data-enter-") && OpenTag(1).Contains("data-enter-read=\"end\"") && OpenTag(4).Contains("data-enter-read=\"always\"") && OpenTag(5).Contains("data-enter-read=\"always\""),
                         $"docx data-enter-read: a style with a next one at its end, a box and automatic spacing always ({OpenTag(1)} {OpenTag(4)} {OpenTag(5)})");
        // the second of two is drawn as the first says its second half would be
        TestReport.Check(OpenTag(2).Contains("data-enter-space=\"-8pt\"") && OpenTag(3).Contains("margin-top:-8pt") && !OpenTag(3).Contains("data-enter-"),
                         $"docx data-enter-space: contextual spacing between the halves ({OpenTag(2)} {OpenTag(3)})");
    }

    // keep-with-next of a table cell's paragraph (what a row, and the whole table, keeps by: pagedFlow.ts keepsWithNext) from every
    // place Word takes it (word-pdf.yml paragraphInfo of test-data/paged-tables/table-keep-sources-v2.docx, unknown-style-keep-v1.docx)
    private static void CellKeeps()
    {
        const string styles =
            "<w:style w:type=\"paragraph\" w:styleId=\"Kept\"><w:name w:val=\"Kept\"/><w:pPr><w:keepNext/></w:pPr></w:style>"
          + "<w:style w:type=\"paragraph\" w:styleId=\"BasedOnKept\"><w:name w:val=\"BasedOnKept\"/><w:basedOn w:val=\"Kept\"/></w:style>"
          + "<w:style w:type=\"paragraph\" w:styleId=\"NotKept\"><w:name w:val=\"NotKept\"/><w:basedOn w:val=\"Kept\"/><w:pPr><w:keepNext w:val=\"0\"/></w:pPr></w:style>"
          + "<w:style w:type=\"character\" w:styleId=\"Letters\"><w:name w:val=\"Letters\"/></w:style>"
          + "<w:style w:type=\"table\" w:styleId=\"KeepTable\"><w:name w:val=\"KeepTable\"/><w:pPr><w:keepNext/></w:pPr></w:style>"
          + "<w:style w:type=\"table\" w:styleId=\"BasedOnKeepTable\"><w:name w:val=\"BasedOnKeepTable\"/><w:basedOn w:val=\"KeepTable\"/></w:style>"
          + "<w:style w:type=\"table\" w:styleId=\"KeepFirstRow\"><w:name w:val=\"KeepFirstRow\"/><w:tblStylePr w:type=\"firstRow\"><w:pPr><w:keepNext/></w:pPr></w:tblStylePr></w:style>";
        const string keptDefault = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:pPr><w:keepNext/></w:pPr></w:style>";
        string Row(string pPr) => "<w:tr><w:tc>" + P("cell", pPr) + "</w:tc></w:tr>";
        string Table(string rows, string style = "") => "<w:tbl><w:tblPr>" + (style.Length > 0 ? "<w:tblStyle w:val=\"" + style + "\"/>" : "")
                                                      + "<w:tblLook w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"0\" w:lastColumn=\"0\" w:noHBand=\"1\" w:noVBand=\"1\"/></w:tblPr>" + rows + "</w:tbl>";
        string Style(string id) => "<w:pStyle w:val=\"" + id + "\"/>";
        // the rows' keeps, a K or - per row
        string Keeps(string html) => string.Concat(Regex.Matches(html, "<p[ >][^>]*>").Cast<Match>().Select(tag => tag.Value.Contains("data-keep-next") ? "K" : "-"));
        void Check(string name, string documentStyles, params (string what, string table, string expected)[] cases)
        {
            List<string> html = Render(name, string.Concat(cases.Select(one => one.table + P("between"))), documentStyles, "");
            for (int i = 0; i < cases.Length; i++)
            {
                string got = html.Count > 2 * i ? Keeps(html[2 * i]) : "no block";
                TestReport.Check(got == cases[i].expected, $"docx cell keepNext: {cases[i].what} → {cases[i].expected} (got {got})");
            }
        }
        Check("cell-keeps", styles,
            ("set on the paragraph", Table(Row("<w:keepNext/>")), "K"),
            ("w:val 0 on the paragraph", Table(Row("<w:keepNext w:val=\"0\"/>")), "-"),
            ("from the paragraph style", Table(Row(Style("Kept"))), "K"),
            ("from the style its style is based on", Table(Row(Style("BasedOnKept"))), "K"),
            ("off in the style, on in its base", Table(Row(Style("NotKept"))), "-"),
            ("from the table style", Table(Row("") + Row(""), "KeepTable"), "KK"),
            ("from the style the table style is based on", Table(Row(""), "BasedOnKeepTable"), "K"),
            ("from the table style's firstRow part, that row only", Table(Row("") + Row(""), "KeepFirstRow"), "K-"),
            ("off in the paragraph style, on in the table style", Table(Row(Style("NotKept")), "KeepTable"), "-"),
            ("off on the paragraph, on in the firstRow part", Table(Row("<w:keepNext w:val=\"0\"/>"), "KeepFirstRow"), "-"),
            ("a style that does not exist, the default style without it", Table(Row(Style("Missing"))), "-"),
            ("a style that does not exist, on in the table style", Table(Row(Style("Missing")), "KeepTable"), "K"));
        Check("cell-keeps-default", styles + keptDefault,
            ("no style, the default style keeps", Table(Row("")), "K"),
            ("a style that does not exist, the default style keeps", Table(Row(Style("Missing"))), "K"),
            ("a character style's id, the default style keeps", Table(Row(Style("Letters"))), "K"),
            ("a style that turns it off, the default style keeps", Table(Row(Style("NotKept"))), "-"));
    }

    // the same paragraph style for formatting: a w:pStyle naming no paragraph style gives the default one's font, size, spacing, line
    // height, indents and alignment, in a cell too (Word: word-pdf.yml paragraphInfo, run 50972111652: Courier New 14, 6 / 12 pt,
    // 1.5 lines, 36 / 18 pt, right for every line but the style not based on Normal)
    private static void UnknownStyleFormat()
    {
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-tables", "unknown-style-format-v1.docx"));
        if (!File.Exists(path)) { TestReport.Check(false, "test-data/paged-tables/unknown-style-format-v1.docx present"); return; }
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-paged-docx"), ForcedMode = WordIndexMode.InMemory });
        string html = string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html));
        // a paragraph's own look: its tag's style and its first run's
        string Look(string text)
        {
            Match match = Regex.Match(html, "<p([^>]*)>((?:(?!</p>).)*)" + Regex.Escape(text) + "<");
            return match.Success ? match.Groups[1].Value + "|" + match.Groups[2].Value : "not found";
        }
        foreach (string place in new[] { "text ", "cell " })
        {
            string byDefault = Look(place + "no style");
            TestReport.Check(byDefault.Contains("text-indent") && byDefault.Contains("Courier New"), $"docx {place}without w:pStyle: the default style's look ({byDefault})");
            foreach (string named in new[] { "unknown style", "character style id", "table style id" })
                TestReport.Check(Look(place + named) == byDefault, $"docx {place}{named}: as without w:pStyle ({Look(place + named)})");
            TestReport.Check(Look(place + "style not based on Normal") != byDefault, $"docx {place}style not based on Normal: its own look");
        }
    }

    private static void RealDocument(string path)
    {
        string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-paged-docx-real");
        var timings = new List<double>();
        IReadOnlyList<WordDocumentSection> sections = [];
        IReadOnlyList<WordDocumentPageAnchor> anchors = [];
        for (int run = 0; run < 3; run++)
        {
            if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
            var watch = Stopwatch.StartNew();
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.Sidecar });
            while (!document.IsIndexComplete) document.ScanAhead(1_000_000);
            timings.Add(watch.Elapsed.TotalMilliseconds);
            sections = document.Sections;
            anchors = ((IWordDocumentWithPageAnchors)document).PageAnchors;
        }
        IReadOnlyList<WordDocumentSection> reopenedSections;
        IReadOnlyList<WordDocumentPageAnchor> reopenedAnchors;
        using (IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.Sidecar }))
        {
            reopenedSections = document.Sections;
            reopenedAnchors = ((IWordDocumentWithPageAnchors)document).PageAnchors;
        }
        Console.WriteLine($"   {Path.GetFileName(path)}: {sections.Count} section(s), {anchors.Count} saved page break(s), {anchors.Count(anchor => anchor.IsAtBlockStart)} at a block start; "
                          + $"cold open + whole index: {string.Join(" / ", timings.Select(ms => ms.ToString("0")))} ms");
        TestReport.Check(sections.Count > 0 && sections.SequenceEqual(reopenedSections) && anchors.SequenceEqual(reopenedAnchors)
                         && anchors.Select((anchor, i) => anchor.PageIndex == i + 1).All(ok => ok)
                         && anchors.Zip(anchors.Skip(1), (a, b) => a.BlockIndex <= b.BlockIndex).All(ok => ok),
                         $"{Path.GetFileName(path)}: the reopened sidecar gives the same sections and anchors (block order, page numbers 1..n)");
    }

    private static string Describe(IReadOnlyList<WordDocumentSection> sections)
        => string.Join(" ", sections.Select(s => $"{s.FirstBlockIndex}:{s.Start}/{s.PageWidthTwips}x{s.PageHeightTwips}/cols {s.ColumnCount}{(s.IsColumnBalanceOff ? " unbalanced" : "")}"));

    private static string WritePackage(string name, string body, string styles = "", string documentDefaults = "", string? settings = null)
    {
        string path = Path.Combine(TestReport.OutputDirectory, $"paged-docx-{FixtureVersion}-{name}.docx");
        if (File.Exists(path)) File.Delete(path);
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        void Add(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new UTF8Encoding(false));
            writer.Write(text);
        }
        Add("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
            + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>");
        Add("_rels/.rels", "<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Add("word/_rels/document.xml.rels", "<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + "<Relationship Id=\"rIdS\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
            + (settings is null ? "" : "<Relationship Id=\"rIdT\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings\" Target=\"settings.xml\"/>")
            + "</Relationships>");
        Add("word/styles.xml", $"<?xml version=\"1.0\"?><w:styles {WordNamespaces}>{documentDefaults}<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>{styles}</w:styles>");
        if (settings is not null) Add("word/settings.xml", $"<?xml version=\"1.0\"?><w:settings {WordNamespaces}>{settings}</w:settings>");
        Add("word/document.xml", $"<?xml version=\"1.0\"?><w:document {WordNamespaces}><w:body>{body}</w:body></w:document>");
        return path;
    }

    private static List<string> Render(string name, string body, string styles, string documentDefaults)
    {
        string path = WritePackage(name, body, styles, documentDefaults);
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache-paged-docx"), ForcedMode = WordIndexMode.InMemory });
        return document.RenderBlocks(0, document.BlockCount).Select(block => block.Html).ToList();
    }

    /// <summary>
    /// Sections and anchors three ways - an in-memory open, a cold sidecar open whose index builds on demand, the sidecar
    /// reopened - which must agree; the first is returned.
    /// </summary>
    private static (IReadOnlyList<WordDocumentSection>, IReadOnlyList<WordDocumentPageAnchor>) OpenAllWays(string name, string body, string? settings = null,
                                                                                                          Action<IWordWindowedDocument>? inspect = null)
    {
        string path = WritePackage(name, body, settings: settings);
        string cache = Path.Combine(TestReport.OutputDirectory, "index-cache-paged-docx-" + name);
        if (Directory.Exists(cache)) Directory.Delete(cache, recursive: true);
        var results = new List<(IReadOnlyList<WordDocumentSection> sections, IReadOnlyList<WordDocumentPageAnchor> anchors)>();
        foreach (WordIndexMode mode in new[] { WordIndexMode.InMemory, WordIndexMode.Sidecar, WordIndexMode.Sidecar })
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = cache, ForcedMode = mode });
            while (!document.IsIndexComplete) document.ScanAhead(1);
            if (results.Count == 0) inspect?.Invoke(document);
            results.Add((document.Sections.ToArray(), ((IWordDocumentWithPageAnchors)document).PageAnchors.ToArray()));
        }
        TestReport.Check(results.All(result => result.sections.SequenceEqual(results[0].sections) && result.anchors.SequenceEqual(results[0].anchors)),
                         $"docx {name}: in-memory, cold sidecar and reopened sidecar give the same sections and anchors");
        return results[0];
    }
}
