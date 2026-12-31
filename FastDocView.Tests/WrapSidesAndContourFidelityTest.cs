using System.Text;

namespace FastDocView.Tests;

/// <summary>
/// Two-sided and contour wrap in every format (WordPictureHtml.AppendPlacement, WordPictureContour): text on both sides of an
/// object floats it flush to its side (never text above and below), a one-sided wrap floats it opposite its text, a tight /
/// through wrap becomes shape-outside:polygon from the wrap polygon or, without one, the shape's outline. A hand-written .rtf
/// (synthetic) and the LibreOffice test files picture-wrap-polygon.docx / .rtf and tdf128501.doc (a tight / through wrap).
/// </summary>
public static class WrapSidesAndContourFidelityTest
{
    private static string Shape(string words, string properties, string text = "")
        => @"{\shp{\*\shpinst" + words + properties + (text.Length > 0 ? @"{\shptxt \pard\plain " + text + "}" : "") + @"}{\shprslt {\pard RESULTCOPY\par}}}";

    private static string Property(string name, string value) => @"{\sp{\sn " + name + @"}{\sv " + value + "}}";

    private static readonly string[] RtfBody =
    [
        // 0 centred, text on both sides: floats left, no centred block
        @"\pard " + Shape(@"\shpleft0\shptop0\shpright1440\shpbottom1440\shpwr2\shpwrk0", Property("shapeType", "1") + Property("posh", "2")) + @"both\par",
        // 1 placed right, text on both sides: floats right
        @"\pard " + Shape(@"\shpleft0\shptop0\shpright1440\shpbottom1440\shpwr2\shpwrk0", Property("shapeType", "1") + Property("posh", "3")) + @"right\par",
        // 2 text only on the left: floats right
        @"\pard " + Shape(@"\shpleft0\shptop0\shpright1440\shpbottom1440\shpwr2\shpwrk1", Property("shapeType", "1")) + @"leftonly\par",
        // 3 tight with a wrap polygon (a triangle, apex top-left): shape-outside from it
        @"\pard " + Shape(@"\shpleft0\shptop0\shpright1440\shpbottom1440\shpwr4\shpwrk0", Property("shapeType", "1") + Property("pWrapPolygonVertices", "8;3;(0,0);(21600,21600);(0,21600)")) + @"tight\par",
        // 4 tight without a polygon, an ellipse: its outline
        @"\pard " + Shape(@"\shpleft0\shptop0\shpright1440\shpbottom1440\shpwr4\shpwrk0", Property("shapeType", "3")) + @"ellipse\par",
        // 5 through with a wrap polygon: Word's through is tight plus holes - a contour too
        @"\pard " + Shape(@"\shpleft0\shptop0\shpright1440\shpbottom1440\shpwr5\shpwrk0", Property("shapeType", "1") + Property("pWrapPolygonVertices", "8;3;(0,0);(21600,21600);(0,21600)")) + @"through\par",
        // 6 placed by offset alone, centre right of the column's (default 12240 - 2 x 1800 = 8640 twips): floats right
        @"\pard " + Shape(@"\shpleft6000\shptop0\shpright7440\shpbottom1440\shpwr2\shpwrk0", Property("shapeType", "1")) + @"nearright\par",
        // 7 placed by offset alone near the left: floats left
        @"\pard " + Shape(@"\shpleft500\shptop0\shpright1940\shpbottom1440\shpwr2\shpwrk0", Property("shapeType", "1")) + @"nearleft\par",
        // 8 centred on the page from its edge (\shpbxpage, left margin 1800): 5400 - 1800 + 720 = 4320 = the column centre - the tie, left
        @"\pard " + Shape(@"\shpbxpage\shpleft5400\shptop0\shpright6840\shpbottom1440\shpwr2\shpwrk0", Property("shapeType", "1")) + @"pageleft\par",
        // 9 from the page edge, right of centre (7000 - 1800 + 720 > 4320): right
        @"\pard " + Shape(@"\shpbxpage\shpleft7000\shptop0\shpright8440\shpbottom1440\shpwr2\shpwrk0", Property("shapeType", "1")) + @"pageright\par",
        // 10 as 6, but the offset is from the anchor character (posrelh 3 behind \shpbxignore, as Word writes it): unknown in the column - its own side, left
        @"\pard " + Shape(@"\shpleft6000\shptop0\shpright7440\shpbottom1440\shpbxignore\shpwr2\shpwrk0", Property("shapeType", "1") + Property("posrelh", "3")) + @"character\par",
        // 11 posrelh 3 without \shpbxignore: Word goes by the words, none = the margin (asked: scripts/make-object-cases.py rtf-character-*): right, as 6
        @"\pard " + Shape(@"\shpleft6000\shptop0\shpright7440\shpbottom1440\shpwr2\shpwrk0", Property("shapeType", "1") + Property("posrelh", "3")) + @"margin\par",
    ];

    /// <summary>
    /// A page-relative object at 5600 twips with margins 1800 and a 2000-twip gutter: with the gutter on the left the column
    /// starts at 3800 (offset 5600 - 3800 + 720 = 2520, left of the 6640-wide column's centre 3320: left); a right-to-left
    /// gutter (\rtlgutter) leaves the column at 1800 (4520 &gt; 3320: right); a gutter at the top (\gutterprl) neither moves
    /// the column nor narrows it (4520 &gt; 4320: right).
    /// </summary>
    private static string GutterDocument(string gutterWords)
        => @"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\paperw12240\margl1800\margr1800\gutter2000\sectd" + gutterWords + @"\pard "
           + Shape(@"\shpbxpage\shpleft5600\shptop0\shpright7040\shpbottom1440\shpwr2\shpwrk0", Property("shapeType", "1")) + @"gutter\par}";

    public static void Run()
    {
        TestReport.Step("Two-sided and contour wrap: .rtf (synthetic + LibreOffice), .docx, .doc");
        string rtf = Path.Combine(TestReport.OutputDirectory, "fidelity-v4-rtf-wrap-sides-contour.rtf");
        string document = @"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}" + string.Join("", RtfBody) + "}";
        if (!File.Exists(rtf) || File.ReadAllText(rtf) != document) File.WriteAllText(rtf, document, new UTF8Encoding(false));
        List<string> html = Render(rtf);
        TestReport.Check(html.Count >= 10, $"rtf: one block per paragraph ({html.Count})");
        if (html.Count >= 10)
        {
            TestReport.Check(html[0].Contains("float:left;") && !html[0].Contains("display:block;margin"), "rtf centred both sides: floats flush left (" + html[0] + ")");
            TestReport.Check(html[1].Contains("float:right;"), "rtf right both sides: floats right (" + html[1] + ")");
            TestReport.Check(html[2].Contains("float:right;"), "rtf \\shpwrk1 (text on the left): floats right (" + html[2] + ")");
            // text on the right of a left float: the polygon runs from the left edge along the triangle's right side x = y
            TestReport.Check(html[3].Contains("shape-outside:polygon(0% 0%,0% 0%,1.389% 1.389%,") && html[3].Contains("100% 100%,0% 100%) border-box;"),
                             "rtf \\shpwr4 + pWrapPolygonVertices: shape-outside from the polygon (" + html[3] + ")");
            TestReport.Check(html[5].Contains("shape-outside:polygon(0% 0%,0% 0%,1.389% 1.389%,"), "rtf \\shpwr5 (through): a contour like tight (" + html[5] + ")");
            TestReport.Check(html[6].Contains("float:right;"), "rtf offset alone, centre right of the column's: floats right (" + html[6] + ")");
            TestReport.Check(html[8].Contains("float:left;"), "rtf page-relative offset centred on the page: the tie, floats left (" + html[8] + ")");
            TestReport.Check(html[9].Contains("float:right;"), "rtf page-relative offset right of the column centre: floats right (" + html[9] + ")");
            TestReport.Check(html[7].Contains("float:left;"), "rtf offset alone near the left: floats left (" + html[7] + ")");
            TestReport.Check(html[4].Contains("shape-outside:polygon(") && html[4].Contains(",100% 50%,"), "rtf \\shpwr4 ellipse, no polygon: its outline (widest at mid-height) (" + html[4] + ")");
        }
        TestReport.Check(html.Count >= 11 && html[10].Contains("float:left;"), "rtf posrelh 3 (from the character): not taken as a column offset (" + (html.Count >= 11 ? html[10] : "") + ")");
        TestReport.Check(html.Count >= 12 && html[11].Contains("float:right;"), "rtf posrelh 3 without \\shpbxignore: from the margin, as Word (" + (html.Count >= 12 ? html[11] : "") + ")");
        // the contour is in percentages of the float's box, so it follows the float when max-width shrinks it; the gap stays in pt
        TestReport.Check(html.Count >= 4 && !html[3].Contains("pt 0pt,") && html[3].Contains("% 0%,"), "contour polygon in percentages of the box (" + (html.Count >= 4 ? html[3] : "") + ")");
        foreach ((string words, string expected, string name) in new[] { ("", "float:left;", "left gutter"), (@"\rtlgutter", "float:right;", "\\rtlgutter"), (@"\gutterprl", "float:right;", "\\gutterprl") })
        {
            string gutterFile = Path.Combine(TestReport.OutputDirectory, "fidelity-v1-rtf-gutter-" + (words.Length == 0 ? "left" : words.TrimStart('\\')) + ".rtf");
            string gutterDocument = GutterDocument(words);
            if (!File.Exists(gutterFile) || File.ReadAllText(gutterFile) != gutterDocument) File.WriteAllText(gutterFile, gutterDocument, new UTF8Encoding(false));
            List<string> gutterHtml = Render(gutterFile);
            TestReport.Check(gutterHtml.Count > 0 && gutterHtml[0].Contains(expected), $"rtf {name}: the column start and width follow the gutter's place ({expected}; got {(gutterHtml.Count > 0 ? gutterHtml[0] : "")})");
        }
        TestReport.Check(WordDocumentPageSetup.GutterPlacement(2000, false, false) == (2000, 2000) && WordDocumentPageSetup.GutterPlacement(2000, true, false) == (2000, 0)
                         && WordDocumentPageSetup.GutterPlacement(2000, true, true) == (0, 0), "gutter placement: left, right-to-left, at the top");
        string folder = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "libreoffice", "sw", "qa", "extras");
        foreach (string file in new[] { Path.Combine(folder, "ooxmlexport", "data", "picture-wrap-polygon.docx"), Path.Combine(folder, "rtfexport", "data", "picture-wrap-polygon.rtf") })
        {
            if (!File.Exists(file)) { TestReport.Check(false, $"{Path.GetFileName(file)} present"); continue; }
            TestReport.Check(Render(file).Exists(b => b.Contains("shape-outside:polygon(", StringComparison.Ordinal)), $"{Path.GetFileName(file)}: its wrap polygon as shape-outside");
        }
        // .doc: FSPA wr 4 / 5 along pWrapPolygonVertices or the outline (LibreOffice's tdf128501.doc has one)
        string doc = Path.Combine(folder, "ww8export", "data", "tdf128501.doc");
        TestReport.Check(File.Exists(doc) && Render(doc).Exists(b => b.Contains("shape-outside:polygon(", StringComparison.Ordinal)), "tdf128501.doc: a tight / through wrap drawn as shape-outside");
    }

    private static List<string> Render(string path)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        var blocks = new List<string>();
        for (int first = 0; first < document.BlockCount; first += 100)
            foreach (WordDocumentBlockHtml block in document.RenderBlocks(first, 100)) blocks.Add(block.Html);
        return blocks;
    }
}
