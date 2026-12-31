using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Tests;

/// <summary>
/// The place and layer an .rtf and an .odt tell of an object the text runs through (--text-through, --story-left, --story-top, --page-left, --page-top): the same names the .docx and
/// .doc readers give. The .rtf rows are what real Word answered (scripts/make-object-cases.py rtf_cases, scripts/word-object-places-probe.ps1); the .odt names are LibreOffice's
/// (xmloff txtprhdl.cxx pXML_HoriRel_Enum, pXML_VertRel_Enum, XMLOpaquePropHdl_Impl).
/// </summary>
public static class ObjectPlacesTest
{
    public static void Run()
    {
        TestReport.Step("Placement: objects the text runs through, .rtf and .odt");
        const string Column = "--story-left:column 30;--story-top:paragraph 20;", Page = "--story-left:page 30;--story-top:page 20;", Margin = "--story-left:margin 30;--story-top:margin 20;";
        (string Name, string Words, string Properties, string Expected)[] rtf =
        [
            ("words, page", @"\shpbxpage\shpbypage", "", "front;" + Page),
            ("words, margin", @"\shpbxmargin\shpbymargin", "", "front;" + Margin),
            ("nothing told", "", "", "front;" + Margin),
            ("words ignored, no property", @"\shpbxpage\shpbxignore\shpbypage\shpbyignore", "", "front;" + Column),
            ("words ignored, margins", @"\shpbxcolumn\shpbxignore\shpbypara\shpbyignore", "posrelh 0 posrelv 0", "front;" + Margin),
            ("words ignored, page", @"\shpbxcolumn\shpbxignore\shpbypara\shpbyignore", "posrelh 1 posrelv 1", "front;" + Page),
            ("words not ignored win", @"\shpbxcolumn\shpbypara", "posrelh 1 posrelv 1", "front;" + Column),
            ("words ignored, column", @"\shpbxpage\shpbxignore\shpbypage\shpbyignore", "posrelh 2 posrelv 2", "front;" + Column),
            ("centred, margins", @"\shpbxcolumn\shpbxignore\shpbypara\shpbyignore", "posrelh 0 posrelv 0 posh 2 posv 2", "front;--story-left:margin center;--story-top:margin center;"),
            ("centred, words", @"\shpbxmargin\shpbymargin", "posh 2 posv 2", "front;--story-left:margin center;--story-top:margin center;"),
            ("across ignored alone", @"\shpbxpage\shpbypage\shpbxignore", "", "front;--story-left:column 30;--story-top:page 20;"),
            ("down ignored alone", @"\shpbxpage\shpbypage\shpbyignore", "", "front;--story-left:page 30;--story-top:paragraph 20;"),
            ("below by the word: Word leaves it in front", @"\shpbxpage\shpbypage\shpfblwtxt1", "", "front;" + Page),
            ("below by the property", @"\shpbxpage\shpbypage\shpfblwtxt0", "fBehindDocument 1", "behind;" + Page),
            ("the property against the word", @"\shpbxpage\shpbypage\shpfblwtxt1", "fBehindDocument 0", "front;" + Page),
            ("not laid out in its cell", @"\shpbxcolumn\shpbypara", "fLayoutInCell 0", "front;" + Column),
        ];
        foreach (var (name, words, properties, expected) in rtf)
        {
            string told = Regex.Replace("shapeType 1 fillColor 255 " + properties, @"(\w+) (\d+)", @"{\sp{\sn $1}{\sv $2}}");
            string document = @"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\paperw8000\paperh8000\margl1000\margt1000 before\par {\shp{\*\shpinst\shpleft600\shptop400\shpright2200\shpbottom1600" + words + @"\shpwr3" + told + @"}}anchor\par}";
            Check(".rtf " + name, "rtf", document, "--text-through:" + expected.Replace(";--story-left", ";--kept-on-page:1;" + (properties.Contains("fLayoutInCell 0") ? "--in-cell:page;" : "") + "--story-left"), words.Length == 0 || expected.Contains("page 30;--story-top:page") || expected.Contains("margin 30") ? "--page-left:30;" : null);
        }
        (string Name, string Style, string Expected, string? OnPage, string Settings, bool IsKept)[] odt =
        [
            ("from the paragraph", "style:run-through=\"foreground\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\"", "front;" + Column, null, "", true),
            ("behind, from the page", "style:run-through=\"background\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"page\" style:vertical-pos=\"from-top\" style:vertical-rel=\"page\"", "behind;" + Page, "--page-left:30;--page-left-origin:page;--page-top:20;--page-top-origin:page;", "", true),
            ("from the page's text", "style:horizontal-pos=\"from-left\" style:horizontal-rel=\"page-content\" style:vertical-pos=\"from-top\" style:vertical-rel=\"page-content\"", "front;" + Margin, "--page-left:30;--page-left-origin:margin;", "", true),
            ("centred on the page", "style:horizontal-pos=\"center\" style:horizontal-rel=\"page\" style:vertical-pos=\"middle\" style:vertical-rel=\"page\"", "front;--story-left:page center;--story-top:page center;", null, "", true),
            ("the margins' areas", "style:horizontal-pos=\"right\" style:horizontal-rel=\"page-end-margin\" style:vertical-pos=\"bottom\" style:vertical-rel=\"page-content-bottom\"", "front;--story-left:rightMargin right;--story-top:bottomMargin bottom;", null, "", true),
            ("setting: may stand off the page", "style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\"", "front;" + Column, null, "DoNotCaptureDrawObjsOnPage true ConsiderTextWrapOnObjPos false", false),
            ("setting: kept on the page", "style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\"", "front;" + Column, null, "DoNotCaptureDrawObjsOnPage false ConsiderTextWrapOnObjPos false", true),
            ("setting not given", "style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\"", "front;" + Column, null, "ConsiderTextWrapOnObjPos false", true),
            ("settings older than StarOffice 8", "style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\"", "front;" + Column, null, "AddParaTableSpacing true", false),
            ("follows the text's flow", "style:flow-with-text=\"true\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\"", "front;" + Column, null, "DoNotCaptureDrawObjsOnPage true ConsiderTextWrapOnObjPos false", true),
        ];
        foreach (var (name, style, expected, onPage, settings, isKept) in odt)
            Check(".odt " + name, "fodt", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" "
                + "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" "
                + "xmlns:config=\"urn:oasis:names:tc:opendocument:xmlns:config:1.0\" office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.text\">" + Settings(settings) + "<office:automatic-styles><style:style style:name=\"G\" style:family=\"graphic\"><style:graphic-properties style:wrap=\"run-through\" " + style
                + "/></style:style></office:automatic-styles><office:body><office:text><text:p>before</text:p><text:p><draw:frame draw:style-name=\"G\" text:anchor-type=\"char\" svg:x=\"30pt\" svg:y=\"20pt\" svg:width=\"80pt\" svg:height=\"60pt\">"
                + "<draw:text-box><text:p>b</text:p></draw:text-box></draw:frame>anchor</text:p></office:text></office:body></office:document>", "--text-through:" + expected.Replace(";--story-left", (isKept ? ";--kept-on-page:1" : "") + (style.Contains("flow-with-text") ? "" : ";--in-cell:paragraph") + ";--story-left"), onPage);
    }

    /// <summary>office:settings with these items (a name, then its value); none: no settings.</summary>
    private static string Settings(string items) => items.Length == 0 ? "" : "<office:settings><config:config-item-set config:name=\"ooo:configuration-settings\">"
        + Regex.Replace(items, @"(\w+) (true|false) ?", "<config:config-item config:name=\"$1\" config:type=\"boolean\">$2</config:config-item>") + "</config:config-item-set></office:settings>";

    private static void Check(string name, string extension, string document, string expected, string? onPage)
    {
        string path = Path.Combine(TestReport.OutputDirectory, "object-places." + extension);
        File.WriteAllText(path, document, new UTF8Encoding(false));
        using IWordWindowedDocument opened = WordWindowedDocumentOpener.Open(path, new WordIndexPolicy { CacheDirectory = Path.Combine(TestReport.OutputDirectory, "index-cache") });
        string html = string.Concat(opened.RenderBlocks(0, opened.BlockCount).Select(block => block.Html));
        string told = Regex.Match(html, "--text-through:[^\"]*").Value;
        TestReport.Check(html.Contains(expected) && (onPage is null ? !html.Contains("--page-left:") : html.Contains(onPage)), $"{name}: {expected}{onPage} (told {told}{Regex.Match(html, "--page-left:[^\"]*?--page-top-origin:[a-z]+;")})");
    }
}
