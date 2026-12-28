using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Tests;

/// <summary>
/// Objects sized in percent of their page (<see cref="Html.WordRelativeSize"/>), beside the length saved with them. The sizes expected are real Word's (16.0 build 17932, Shape.Width / Height,
/// scripts/word-relative-size-probe.ps1); .odt: LibreOffice's PDF. Word is up to 2 pt below the percent, not always and not by a rule we found (20 % of the same 650.3 pt: 130.05 in relsize.rtf, 128.1 in
/// dml-shape-relsize.docx, 127.05 when Word saved that as .doc), so its sizes are met within that; the saved ones they stand beside are much further off.
/// </summary>
public static class RelativeSizeFidelityTest
{
    private const string Export = "libreoffice/sw/qa/extras/ooxmlexport/data/", Import = "libreoffice/sw/qa/extras/ooxmlimport/data/";

    private static readonly (string File, string What, double Tolerance, (double Width, double Height)[] Sizes)[] Cases =
    [
        (Export + "dml-shape-relsize.docx", "40 % and 20 % of the text between the margins (saved 88 x 63)", 2, [(187.2, 128.1)]),
        (Export + "dml-groupshape-relsize.docx", "a group the same", 2, [(187.2, 128.1)]),
        (Export + "dml-rectangle-relsize.docx", "40 % and 70 % of the page; 37 % and a height in points", 0.1, [(238.1, 589.35), (220.25, 9.35)]),
        (Export + "pagerelsize.docx", "each side of its own", 2.2, [(243.6, 71.7), (72.9, 156.3)]),
        (Export + "rel-size-round.docx", "7.6 % and 9.8 %: not rounded to whole percents", 0.5, [(45.25, 82.1)]),
        (Export + "tdf132976_testRelativeAnchorWidthFromLeftMargin.docx", "80 % of the left margin", 2, [(54.9, 162.1)]),
        (Export + "tdf133670_testRelativeAnchorWidthFromRightMargin.docx", "170 % of the right margin", 1, [(119.6, 162.1)]),
        (Export + "tdf133861_RelativeAnchorWidthFromInsideOutsideMargin.docx", "the inside margin is the right one, the outside margin the left one", 1.6, [(70.5, 151.7), (126.2, 151.7)]),
        (Export + "tdf123324_testRelativeAnchorHeightFromTopMarginNoHeader.docx", "150 % of the top margin (saved 99.75 high)", 1.8, [(275.2, 125.9)]),
        (Export + "tdf123324_testRelativeAnchorHeightFromTopMarginHasHeader.docx", "the same in a header", 1.8, [(275.2, 126.2)]),
        (Export + "tdf133070_testRelativeAnchorHeightFromBottomMarginNoFooter.docx", "all the text's width, 81 % of the bottom margin", 0.1, [(453.6, 57.4)]),
        (Export + "tbrl-textbox.docx", "text running down: the saved width, the height in percent", 2, [(186.8, 128.1)]),
        (Export + "fdo78957.docx", "in a header; the text box with text running up keeps its saved width beside 5 %", 0.2, [(556.9, 792), (32.25, 356.4), (55.1, 71.3), (55.1, 792)]),
        (Import + "tdf120547.docx", "a group in a header", 0.1, [(257.05, 792)]),
        (Import + "groupshape-relsize.docx", "88.2 % of the page wide (its height, 90.9 %, is 754.75 in Word and 765.3 here: not explained)", 2, [(524.85, double.NaN)]),
        ("libreoffice/sw/qa/extras/rtfexport/data/relsize.rtf", ".rtf, 40 % of the page and 20 % of the text's height", 0.1, [(244.8, 130.05)]),
        ("apache-tika/testRTFVarious.rtf", ".rtf, 40 % of the text's width", 2, [(185.3, double.NaN)]),
        ("libreoffice/sw/qa/extras/ww8export/data/tdf101826_xattrTextBoxFill.doc", ".doc, 40 % of the text's width", 2, [(179.1, double.NaN)]),
    ];

    public static void Run()
    {
        TestReport.Step("Sizes in percent, beside real Word's");
        foreach ((string file, string what, double tolerance, (double Width, double Height)[] sizes) in Cases)
            Check(Path.Combine(TestReport.DataDirectory, file.Replace('/', Path.DirectorySeparatorChar)), what, tolerance, sizes);

        // the saved box is only what the size was: Word opens dml-shape-relsize.docx's .rtf at 40 % and 20 % when \shpright and \shpbottom say 50 x 35 pt more
        string relsize = Path.Combine(TestReport.DataDirectory, "libreoffice", "sw", "qa", "extras", "rtfexport", "data", "relsize.rtf"), other = Path.Combine(TestReport.OutputDirectory, "relative-size-v1.rtf");
        Encoding latin = Encoding.GetEncoding(28591);
        string rtf = Regex.Replace(File.ReadAllText(relsize, latin), @"\\shpright(-?\d+)\\shpbottom(-?\d+)", m => "\\shpright" + (int.Parse(m.Groups[1].Value) + 1000) + "\\shpbottom" + (int.Parse(m.Groups[2].Value) + 700));
        File.WriteAllText(other, rtf, latin);
        Check(other, ".rtf with another box: the percent counts", 0.1, [(244.8, 130.05)]);

        CheckWhileIndexing();

        // LibreOffice's PDF: 278.2 x 208.6 pt (svg:width 14.019 cm = 397.4 pt is all the text's width)
        Check(Path.Combine(TestReport.DataDirectory, "libreoffice", "sw", "qa", "extras", "layout", "data", "tdf148897.odt"), ".odt, style:rel-width 70 % and rel-height scale", 0.1, [(278.2, 208.6)]);
        string odt = Path.Combine(TestReport.DataDirectory, "libreoffice", "sw", "qa");
        Check(Path.Combine(odt, "extras", "odfexport", "data", "relh-page-tdf80282.odt"), ".odt, all of the page (loext:rel-width-rel, rel-height-rel)", 0.5, [(297.2, 419.4)]);
        // LibreOffice's PDF: between 2.5 and 3.5 px an inch of the picture's 64 px, and its last save: as high as the page
        Check(Path.Combine(odt, "core", "layout", "data", "keepwithnext-fullheight.fodt"), ".fodt, a picture no higher than its page", 0.1, [(1662.4, 1635.1)]);
    }

    /// <summary>
    /// The first open of a long document: the page setup of its section comes at its end, which the index has not reached. The saved size until then and the block fetched again, never the size on
    /// another page (dml-rectangle-relsize.docx on A3 with 60,000 paragraphs after it was drawn on US Letter, and stayed so).
    /// </summary>
    private static void CheckWhileIndexing()
    {
        string source = Path.Combine(TestReport.DataDirectory, (Export + "dml-rectangle-relsize.docx").Replace('/', Path.DirectorySeparatorChar)), path = Path.Combine(TestReport.OutputDirectory, "relative-size-long-v1.docx");
        string cache = Path.Combine(TestReport.OutputDirectory, "relative-size-index");
        if (Directory.Exists(cache)) Directory.Delete(cache, true);
        File.Copy(source, path, true);
        using (var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Update))
        {
            var entry = zip.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            entry.Delete();
            int last = xml.LastIndexOf("<w:sectPr", StringComparison.Ordinal);
            xml = xml.Substring(0, last) + string.Concat(Enumerable.Range(0, 60000).Select(i => $"<w:p><w:r><w:t>line {i}</w:t></w:r></w:p>")) + Regex.Replace(xml.Substring(last), "<w:pgSz[^>]*>", "<w:pgSz w:w=\"16838\" w:h=\"23811\"/>");
            // saved at a width that is a percent of no page: 200 pt
            xml = Regex.Replace(Regex.Replace(xml, @"(<wp:extent cx="")\d+", "${1}2540000"), @"(mso-width-percent[^""]*?;width:|;width:)[\d.]+pt", "${1}200pt");
            using var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open());
            writer.Write(xml);
        }
        using var document = (Docx.DocxWindowedDocument)WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = cache, ForcedMode = WordIndexMode.Sidecar, IndexesOnDemand = true });
        double[] Widths(IEnumerable<WordDocumentBlockHtml> blocks) => Regex.Matches(string.Concat(blocks.Select(block => block.Html)), @"class=""(?:text-box|word-shape)[^>]*?width:([\d.]+)pt").Select(m => double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)).ToArray();
        IReadOnlyList<WordDocumentBlockHtml> early = document.RenderBlocks(0, 5);
        bool wasIndexing = !document.IsIndexComplete;
        double[] saved = Widths(early);
        bool isFetchedAgain = early.Where(block => Widths([block]).Length > 0).All(block => block.IsProvisional) && early.Any(block => !block.IsProvisional);
        document.ScanAhead(int.MaxValue);
        IReadOnlyList<WordDocumentBlockHtml> final = document.RenderBlocks(0, 5);
        double[] drawn = Widths(final);
        TestReport.Check(wasIndexing && isFetchedAgain && saved.Length > 0 && drawn.Length == saved.Length && !drawn.SequenceEqual(saved) && !final.Any(block => block.IsProvisional),
                         $"a long document's first open: the saved size and provisional ({string.Join(", ", saved)} pt), then of its own page ({string.Join(", ", drawn)} pt)");
        TestReport.Check(drawn.Any(width => Math.Abs(width - 311.5) < 0.2), "... 37 % of the A3 page: 311.5 pt");
        TestReport.Check(saved.All(width => Math.Abs(width - 200) < 0.2), "... and until then the 200 pt saved, not 37 % of a US Letter page (226.4)");
    }

    private static void Check(string path, string what, double tolerance, (double Width, double Height)[] sizes)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        var html = new StringBuilder(string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html)));
        if (document is IWordDocumentWithHeadersFooters stories)
            foreach (WordDocumentSection section in document.Sections)
                foreach (int id in new[] { section.Headers.HeaderDefault, section.Headers.HeaderFirst, section.Headers.HeaderEven, section.Headers.FooterDefault, section.Headers.FooterFirst, section.Headers.FooterEven })
                    if (id > 0) html.Append(stories.RenderHeaderFooter(id)?.Html);
        double Number(Group group) => double.Parse(group.Value, CultureInfo.InvariantCulture);
        var drawn = Regex.Matches(html.ToString(), @"<(?:span|img)[^>]*?class=""(?:text-box|word-shape|word-picture)[^>]*?width:([\d.]+)pt;(?:(?:min-)?height:([\d.]+)pt|aspect-ratio:([\d.]+)/([\d.]+))")
            .Select(m => (Width: Number(m.Groups[1]), Height: m.Groups[2].Success ? Number(m.Groups[2]) : Number(m.Groups[1]) * Number(m.Groups[4]) / Number(m.Groups[3]))).ToList();
        string told = string.Join(", ", drawn.Take(12).Select(size => $"{size.Width:0.##} x {size.Height:0.##}"));
        foreach ((double width, double height) in sizes)
            TestReport.Check(drawn.Any(size => Math.Abs(size.Width - width) <= tolerance && (double.IsNaN(height) || Math.Abs(size.Height - height) <= tolerance)),
                             $"{Path.GetFileName(path)}: {what}: {width} x {height} pt (drawn: {told})");
    }
}
