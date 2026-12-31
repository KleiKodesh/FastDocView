using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A paragraph style that raises or lowers its text (superscript, subscript, w:position): the paragraph's element keeps its real size and
/// line, the runs and the list number are raised. On the element the line-height 0 of a raised run left the lines no height, and they were
/// all drawn at one place. Files: test-data/raised-styles (make-raised-styles.py; .doc and .odt saved by LibreOffice 24.2).
/// </summary>
public static class RaisedStylesTest
{
    private const string Super = "<span style=\"vertical-align:super;font-size:smaller;line-height:0;\">", Sub = "<span style=\"vertical-align:sub;font-size:smaller;line-height:0;\">";

    public static void Run()
    {
        TestReport.Step("Paragraph styles that raise or lower their text");
        string folder = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "raised-styles"));
        // (LibreOffice's import makes a raised w:position of a style an automatic superscript, DomainMapper.cxx LN_EG_RPrBase_position, and saves that)
        foreach ((string file, string raised, string lowered) in new[] { ("raised-styles-v2.docx", "<span style=\"vertical-align:6pt;\">", "<span style=\"vertical-align:-3pt;\">"),
                                                                         ("raised-styles-v2.doc", Super, "<span style=\"vertical-align:-3pt;\">"), ("raised-styles-v2.odt", Super, Sub) })
        {
            using var set = new WordWindowedDocumentSet(Path.Combine(TestReport.OutputDirectory, "index-cache-raised-styles"));
            string id = set.Open(Path.Combine(folder, file), WordIndexMode.InMemory, null, default);
            string[] html = set.Use(id, document => { document.ScanAhead(int.MaxValue); return document.RenderBlocks(0, 16).Select(block => DocxFidelityTest.AsShown(block.Html)).ToArray(); });
            void Is(int block, string content, string what) => TestReport.Check(Regex.Replace(html[block], "^<p [^>]*>|</p>$|(word\\d+ ?)+", "") == content, $"{file}: {what}: {html[block]}");
            string[] tags = html.Select(block => Regex.Match(block, "^<p [^>]*>").Value).ToArray();
            TestReport.Check(tags.All(tag => tag.Contains("font-size:12pt;") && !tag.Contains("vertical-align") && !tag.Contains("line-height:0")), $"{file}: every paragraph has its size and its line");
            Is(0, "Ordinary ", "an ordinary paragraph has no span");
            Is(1, $"{Super}Super </span>", "superscript by the style");
            Is(2, $"{Sub}Sub </span>", "subscript by the style");
            Is(3, $"{raised}Raised </span>", "raised by the style");
            Is(4, $"{lowered}Lowered </span>", "lowered by the style");
            // LibreOffice builds the number's font from the paragraph's (txtfld.cxx SwTextFormatter::NewNumberPortion)
            Is(5, "<span class=\"list-marker\" style=\"vertical-align:super;font-size:smaller;line-height:0;min-width:18pt;\"><span style=\"padding-inline-end:0.25em\">1.</span></span>" + $"{Super}Number </span>", "the list number is raised too");
            Is(6, "", "an empty paragraph");
            Is(7, $"Off here{Super} Again </span>", "a run that is not raised in a raised style");
            Is(8, $"Direct {Super}up </span>", "a raised run in an ordinary paragraph");
            // a line of raised runs alone is as high as the paragraph's own, whatever stands in another face or size beside it or on the mark
            Is(9, $"<span style=\"font-family:'Liberation Sans';\">Face </span>{Super}</span>", "a run of another face");
            TestReport.Check(html[10].Contains($"{Super}Mark word0"), $"{file}: a mark of another size: {html[10]}");
            Is(11, "<span class=\"list-marker\" style=\"min-width:18pt;\"><span style=\"padding-inline-end:0.25em\">1.</span></span>" + $"{Super}Level </span>", "a level that sets its number on the baseline");
            TestReport.Check(tags[12].Contains("line-height:12pt") && tags[13].Contains("line-height:12pt") && new[] { html[12], html[13] }.All(block => Regex.IsMatch(block, "<span style=\"[^\"]*line-height:0;")),
                             $"{file}: exact lines stay as high as they are: {html[12]}");
            // (.docx: the runs of the ruby themselves, base and guide; the others hold the ruby in the raised run)
            TestReport.Check(file.EndsWith(".docx") ? html[14].Contains($"<ruby>{Super}base</span><rt style=\"font-size:6pt;\">{Super}gd</span></rt></ruby>") : Regex.Matches(html[14], "vertical-align").Count == 2, $"{file}: a ruby is raised once: {html[14]}");
            TestReport.Check(html[15].Contains(Super + "<span class=\"field-page-placeholder\""), $"{file}: a page number is raised: {html[15]}");
        }

        // a raised text's own size, which "smaller" hides, is told where it is not the paragraph's, for the app's page (it draws the raise taken away at the key)
        const string up = "<w:vertAlign w:val=\"superscript\"/>", big = "<w:sz w:val=\"41\"/>";
        List<string> sizes = DocxFidelityTest.RenderAll("raised-own-size", $"<w:p><w:r><w:t>a</w:t></w:r><w:r><w:rPr>{big}{up}</w:rPr><w:t>b</w:t></w:r><w:r><w:rPr>{up}</w:rPr><w:t>c</w:t></w:r><w:r><w:rPr>{big}</w:rPr><w:t>d</w:t></w:r></w:p>");
        TestReport.Check(sizes[0].Contains(Super.Replace("\">", "\" data-own-size=\"20.5\">") + "b</span>" + Super + "c</span>") && Regex.Matches(sizes[0], "data-own-size").Count == 1,
                         "a raised run of another size than its paragraph's tells it, no other run does: " + sizes[0]);

        // what a run is without its direct formatting is told where that is not its paragraph's look, for "clear formatting" drawn at the key: a character style, and Latin sizes beside Hebrew ones
        const string noted = "<w:style w:type=\"character\" w:styleId=\"Noted\"><w:name w:val=\"Noted\"/><w:rPr><w:color w:val=\"1F4E79\"/></w:rPr></w:style><w:style w:type=\"character\" w:styleId=\"Lined\"><w:name w:val=\"Lined\"/><w:rPr><w:u w:val=\"single\"/></w:rPr></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Two\"><w:name w:val=\"Two\"/><w:rPr><w:sz w:val=\"22\"/><w:szCs w:val=\"32\"/></w:rPr></w:style>";
        const string blue = "color:light-dark(#1F4E79,#9ec3f6);";
        string Run(string properties, string text) => $"<w:r><w:rPr>{properties}</w:rPr><w:t>{text}</w:t></w:r>";
        List<string> cleared = DocxFidelityTest.RenderAll("cleared-look", $"<w:p>{Run("", "a")}{Run("<w:b/>", "b")}{Run("<w:rStyle w:val=\"Noted\"/>", "c")}{Run("<w:rStyle w:val=\"Noted\"/><w:b/>", "d")}{Run("<w:rStyle w:val=\"Lined\"/><w:b/>", "e")}</w:p>"
            + $"<w:p><w:pPr><w:pStyle w:val=\"Two\"/><w:bidi/></w:pPr>{Run("<w:rtl/>", "א")}{Run("<w:b/>", "f")}</w:p>", noted, isAsShown: false);
        TestReport.Check(cleared[0].Contains($"a<span style=\"font-weight:bold;\">b</span><span style=\"{blue}\" data-cleared=\"\">c</span><span style=\"font-weight:bold;{blue}\" data-cleared=\"{blue}\">d</span><span style=\"font-weight:bold;\" data-cleared=\"text-decoration:underline;\">"),
                         "a run with a character style tells the look it has without its own formatting, no other run does: " + cleared[0]);
        TestReport.Check(cleared[1].Contains(" data-cleared=\"font-size:16pt;\">") && cleared[1].Contains("font-size:16pt;\">א</span>") && cleared[1].Contains("font-weight:bold;\" data-cleared=\"none\">f</span>"), "a paragraph whose Hebrew is of another size tells it once, a Latin run of it that it has the paragraph's: " + cleared[1]);

        // text:span in text:span: raised once, and what is set back stands on the baseline
        string nested = Path.Combine(TestReport.OutputDirectory, "raised-styles-spans-v1.fodt");
        File.WriteAllText(nested, """
            <?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"><office:styles><style:style style:name="Up" style:family="paragraph"><style:text-properties fo:font-size="12pt" style:text-position="super 58%"/></style:style><style:style style:name="Bold" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="Line" style:family="text"><style:text-properties style:text-underline-style="solid"/></style:style><style:style style:name="Off" style:family="text"><style:text-properties style:text-position="0% 100%"/></style:style></office:styles><office:body><office:text><text:p text:style-name="Up"><text:span text:style-name="Line">u</text:span>a<text:span><text:span>b</text:span></text:span><text:span text:style-name="Bold">c<text:span text:style-name="Off">d</text:span></text:span></text:p></office:text></office:body></office:document>
            """.Trim());
        using (var set = new WordWindowedDocumentSet(Path.Combine(TestReport.OutputDirectory, "index-cache-raised-styles")))
        {
            string html = set.Use(set.Open(nested, WordIndexMode.InMemory, null, default), document => { document.ScanAhead(int.MaxValue); return document.RenderBlocks(0, 1)[0].Html; });
            TestReport.Check(html.EndsWith($"{Super.Replace("\"vertical", "\"text-decoration:underline;vertical")}u</span>{Super}a</span>{Super}b</span><span style=\"font-weight:bold;\">{Super}c</span>d</span></p>"), "text:span in text:span, a line under raised text with it: " + html);
        }

        string copy = Path.Combine(TestReport.OutputDirectory, "raised-styles-typing-v1.docx");
        File.Copy(Path.Combine(folder, "raised-styles-v2.docx"), copy, overwrite: true);
        using DocxWindowedDocument typed = DocxWindowedDocument.Open(copy, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        typed.ScanAhead(int.MaxValue);
        string before = typed.BlockXml(1);
        typed.ApplyParagraphEdit(1, new DocxParagraphReplaceText(5, 0, "X"));
        TestReport.Check(typed.BlockXml(1) == before.Replace(">Super ", ">SuperX "), "a letter typed in a raised style writes no property: " + typed.BlockXml(1));
        TestReport.Check(DocxFidelityTest.AsShown(typed.RenderBlocks(1, 1)[0].Html).Contains(Super + "SuperX "), "and is drawn raised");
    }
}
