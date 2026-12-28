using System.IO.Compression;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Framed paragraphs (w:framePr, no drop cap; <see cref="Html.WordParagraphFrame"/>) in a header: which paragraphs stand in one box and how the box is placed. That they then stand
/// where Word prints them is checked in the browser (paged-view/playwright/framesCheck.mjs).
/// </summary>
public static class ParagraphFramesTest
{
    private const string Around = "w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"margin\" w:y=\"1\"";

    private static string Framed(string text, string attributes, string properties = "") => $"<w:p><w:pPr><w:framePr {attributes}/>{properties}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";

    private const string Text = "<w:p><w:r><w:t>text</w:t></w:r></w:p>";

    public static void Run()
    {
        TestReport.Step("Framed paragraphs in headers and footers");
        // what each box holds, and what its style says
        (string What, string Story, string[] Boxes, string[] Style, string[] Not)[] cases =
        [
            ("around at the left: beside the text", Framed("a", Around) + Text, ["a"], ["float:left;margin:0pt 0pt", "width:max-content", "max-width:451.3pt!important"], ["--text-through"]),
            ("at the right", Framed("a", Around + " w:xAlign=\"right\"") + Text, ["a"], ["float:right"], ["--text-through"]),
            ("centred: takes no room", Framed("a", Around + " w:xAlign=\"center\"") + Text, ["a"], ["-100% 0 0;left:50%;translate:-50%"], ["--story-top"]),
            ("a given place goes before an alignment", Framed("a", Around + " w:xAlign=\"right\" w:x=\"3000\"") + Text, ["a"], ["-100% 0 0;left:150pt;"], ["float:right"]),
            ("left of the column", Framed("a", Around + " w:x=\"-300\"") + Text, ["a"], ["float:left;margin:0pt 0pt 0pt -15pt"], []),
            ("three with the same frame are one, as wide as the column", Framed("a", Around) + Framed("b", Around) + Framed("c", Around) + Text, ["abc"], ["width:451.3pt"], ["max-content"]),
            ("two frames", Framed("a", Around) + Framed("b", Around + " w:xAlign=\"right\"") + Text, ["a", "b"], ["float:left"], []),
            ("not beside", Framed("a", Around.Replace("around", "notBeside")) + Text, ["a"], ["display:block"], ["float", "--text-through"]),
            ("the last one keeps its place", Text + Framed("a", Around + " w:xAlign=\"right\""), ["a"], ["float:right"], ["display:block;margin:0pt"]),
            ("wrap none", Framed("a", Around.Replace("around", "none")) + Text, ["a"], ["float:left;position:relative;margin:0pt -100% 0 0;"], []),
            ("from the page", Framed("a", "w:vAnchor=\"page\" w:hAnchor=\"page\" w:x=\"400\" w:y=\"600\"") + Text, ["a"], ["--text-through:front", "--story-left:page 20;", "--story-top:page 30;"], ["float"]),
            ("from the top margin, wherever the body begins", Framed("a", "w:hAnchor=\"margin\" w:y=\"600\"") + Text, ["a"], ["--story-top:page 80;"], ["float"]),
            ("at the page's right: beside the text", Framed("a", "w:vAnchor=\"page\" w:hAnchor=\"page\" w:xAlign=\"right\" w:y=\"600\"") + Text, ["a"], ["--story-left:rightMargin 0;"], []),
            ("inside, without text: its side is the page's", Framed("a", Around + " w:xAlign=\"inside\"") + "<w:p/>", ["a"], ["--story-left:margin inside"], ["float"]),
            ("inside, beside text", Framed("a", Around + " w:xAlign=\"inside\"") + Text, ["a"], ["float:left"], ["--story-left"]),
            ("a size", Framed("a", Around + " w:w=\"3000\" w:h=\"900\" w:hRule=\"exact\"") + Text, ["a"], ["width:150pt;height:45pt;overflow-y:clip"], []),
            ("a least height", Framed("a", Around + " w:w=\"3000\" w:h=\"900\"") + Text, ["a"], ["width:150pt;min-height:45pt"], ["overflow-y"]),
            ("lower: the lines above it keep their width", Framed("a", Around.Replace("w:y=\"1\"", "w:y=\"600\"")) + Text, ["a"], ["float:left;margin:30pt ", "shape-outside:inset(30pt 0 0)"], []),
            ("lines at its sides hang out", Framed("a", Around, "<w:pBdr><w:left w:val=\"single\" w:sz=\"8\" w:space=\"4\"/><w:right w:val=\"single\" w:sz=\"8\" w:space=\"4\"/></w:pBdr>") + Text, ["a"], ["float:left;margin:0pt 6.5pt", "margin:0 -5pt 0 -5pt"], []),
            ("its text runs down", Framed("a", Around + " w:h=\"900\" w:hRule=\"exact\"", "<w:textDirection w:val=\"tbRl\"/>") + Text, ["a"], ["width:100%;height:100%;writing-mode:vertical-rl"], []),
            ("its text runs up, no height said", Framed("a", Around, "<w:textDirection w:val=\"btLr\"/>") + Text, ["a"], ["height:max-content;min-height:inherit;writing-mode:sideways-lr"], []),
            ("in a content control", $"<w:sdt><w:sdtContent>{Framed("a", Around)}</w:sdtContent></w:sdt>{Text}", ["a"], ["float:left"], []),
            ("from its style", "<w:p><w:pPr><w:pStyle w:val=\"Framed\"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>" + Text, ["a"], ["float:right"], []),
            ("its own place over its style's", "<w:p><w:pPr><w:pStyle w:val=\"Framed\"/><w:framePr w:x=\"3000\"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>" + Text, ["a"], ["left:150pt;"], ["float:right"]),
            ("the first with a deleted mark", Framed("a", Around, "<w:rPr><w:del w:id=\"1\" w:author=\"a\"/></w:rPr>") + Framed("b", Around) + Text, ["ab"], ["float:left"], []),
            ("inline: an ordinary paragraph", Framed("a", "w:vAnchor=\"margin\" w:yAlign=\"inline\"") + Text, [], [], []),
            ("in a table: an ordinary paragraph", $"<w:tbl><w:tr><w:tc>{Framed("a", Around)}</w:tc></w:tr></w:tbl>" + Text, [], [], []),
            ("a text direction without a frame", "<w:p><w:pPr><w:textDirection w:val=\"tbRl\"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>" + Text, [], [], []),
            ("a drop cap", Framed("a", "w:dropCap=\"drop\" w:lines=\"2\"") + Text, [], [], []),
        ];
        foreach ((string what, string story, string[] boxes, string[] style, string[] not) in cases) Check(what, 15, story, boxes, style, not);

        // before mode 15 the text keeps its whole width
        foreach (int mode in (int[])[0, 12, 14])
        {
            Check("around at the left", mode, Framed("a", Around) + Text, ["a"], ["float:left;position:relative;margin:0pt -100% 0 0;"], ["--text-through"]);
            Check("at the right", mode, Framed("a", Around + " w:xAlign=\"right\"") + Text, ["a"], ["-100% 0 0;left:100%;translate:-100%"], ["float:right"]);
            Check("not beside", mode, Framed("a", Around.Replace("around", "notBeside")) + Text, ["a"], ["-100% 0 0;"], ["display:block;margin:0pt"]);
            Check("no origin and no place: in the text", mode, Framed("a", "w:wrap=\"around\" w:hAnchor=\"margin\"") + Text, ["a"], ["-100% 0 0;"], ["--story-top"]);
            Check("no origin, a place: from the margin", mode, Framed("a", "w:wrap=\"around\" w:hAnchor=\"margin\" w:y=\"600\"") + Text, ["a"], ["--story-top:page 80;"], []);
        }
        Body();
    }

    /// <summary>In the body every framed paragraph stays a block of its own, in the text, with the frame's width and side.</summary>
    private static void Body()
    {
        static string Framed2(string attributes, string properties = "") => Framed("a", attributes, properties);
        (string What, string Body, string[] First, string[] Not)[] cases =
        [
            ("no width: as wide as its text", Framed2(Around), ["width:fit-content;margin-left:0pt;margin-right:auto;"], []),
            ("at the right", Framed2(Around + " w:xAlign=\"right\" w:w=\"3000\""), ["width:150pt;margin-left:auto;margin-right:0pt;"], []),
            ("centred", Framed2(Around + " w:xAlign=\"center\""), ["margin-left:auto;margin-right:auto;"], []),
            ("a distance", Framed2(Around + " w:x=\"2000\" w:w=\"3000\""), ["margin-left:calc(0pt + max(0px,min(100pt,100% - 150pt)))"], []),
            ("from the page: less the margin", Framed2("w:hAnchor=\"page\" w:vAnchor=\"page\" w:x=\"2440\" w:y=\"3000\" w:w=\"3000\""), ["min(50pt,100% - 150pt)"], ["--story"]),
            ("left of the column: its edge", Framed2(Around + " w:x=\"-300\""), ["margin-left:0pt;"], []),
            ("indents inside it", Framed2(Around + " w:w=\"3000\"", "<w:ind w:left=\"400\" w:right=\"200\"/>"), ["width:120pt;margin-left:20pt;"], ["margin-inline"]),
            ("a height: at least that", Framed2(Around + " w:w=\"3000\" w:h=\"900\" w:hRule=\"exact\""), ["min-height:45pt"], ["overflow"]),
            ("two in one frame without a width: as wide as the column", Framed2(Around + " w:xAlign=\"right\"") + Framed2(Around + " w:xAlign=\"right\""), [], ["width:", "margin-left"]),
            ("two in one frame with a width", Framed2(Around + " w:xAlign=\"right\" w:w=\"3000\"") + Framed2(Around + " w:xAlign=\"right\" w:w=\"3000\""), ["width:150pt;margin-left:auto;"], []),
            ("inline: an ordinary paragraph", Framed2("w:vAnchor=\"margin\" w:yAlign=\"inline\" w:w=\"3000\""), [], ["width:"]),
            ("in a table: an ordinary paragraph", $"<w:tbl><w:tr><w:tc>{Framed2(Around + " w:w=\"3000\"")}</w:tc></w:tr></w:tbl>", [], ["fit-content", "width:150pt"]),
        ];
        foreach ((string what, string body, string[] first, string[] not) in cases)
        {
            string html = Render(Text, 15, body + Text);
            string style = Regex.Match(html, "<p[^>]*style=\"([^\"]*)\"").Groups[1].Value;
            TestReport.Check(first.All(style.Contains) && !not.Any(style.Contains) && !html.Contains("text-box") && (first.Length == 0 || html.Contains("data-enter-read=\"always\"")), $"body, {what}: {style}");
        }
    }

    private static void Check(string what, int mode, string story, string[] boxes, string[] style, string[] not)
    {
        string html = Render(story, mode);
        MatchCollection found = Regex.Matches(html, "<span class=\"text-box\" style=\"([^\"]*\"><span style=\"[^\"]*)\">(.*?</p>)</span></span>", RegexOptions.Singleline);
        string first = found.Count > 0 ? found[0].Groups[1].Value : "";
        TestReport.Check(found.Select(box => Plain(box.Groups[2].Value)).SequenceEqual(boxes) && style.All(first.Contains) && !not.Any(first.Contains)
                         && Regex.Matches(html, "<span").Count == Regex.Matches(html, "</span>").Count && Plain(html).Replace("text", "") == string.Concat(boxes.Length > 0 ? boxes : ["a"]),
                         $"mode {mode}, {what}: {string.Join(" | ", found.Select(box => Plain(box.Groups[2].Value)))} {first}");
    }

    private static string Plain(string html) => Regex.Replace(html, "<[^>]*>", "");

    private static string Render(string story, int mode, string? body = null)
    {
        const string names = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        const string relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", package = "http://schemas.openxmlformats.org/package/2006";
        const string word = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        string path = Path.Combine(TestReport.OutputDirectory, "paragraph-frames.docx");
        using (var file = new ZipArchive(File.Create(path), ZipArchiveMode.Create))
        {
            void Part(string name, string xml) { using var writer = new StreamWriter(file.CreateEntry(name).Open()); writer.Write(xml); }
            Part("[Content_Types].xml", $"<Types xmlns=\"{package}/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + $"<Override PartName=\"/word/document.xml\" ContentType=\"{word}document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"{word}styles+xml\"/><Override PartName=\"/word/header1.xml\" ContentType=\"{word}header+xml\"/><Override PartName=\"/word/settings.xml\" ContentType=\"{word}settings+xml\"/></Types>");
            Part("_rels/.rels", $"<Relationships xmlns=\"{package}/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Part("word/_rels/document.xml.rels", $"<Relationships xmlns=\"{package}/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}/styles\" Target=\"styles.xml\"/><Relationship Id=\"rId2\" Type=\"{relations}/header\" Target=\"header1.xml\"/><Relationship Id=\"rId3\" Type=\"{relations}/settings\" Target=\"settings.xml\"/></Relationships>");
            Part("word/settings.xml", $"<w:settings {names}>" + (mode == 0 ? "" : $"<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{mode}\"/></w:compat>") + "</w:settings>");
            Part("word/styles.xml", $"<w:styles {names}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Framed\"><w:name w:val=\"Framed\"/><w:pPr><w:framePr {Around} w:xAlign=\"right\"/></w:pPr></w:style></w:styles>");
            Part("word/header1.xml", $"<w:hdr {names}>{story}</w:hdr>");
            Part("word/document.xml", $"<w:document {names}><w:body>{body ?? "<w:p/>"}<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId2\"/><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1000\" w:right=\"1440\" w:bottom=\"1000\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        }
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        if (body is not null) return string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html));
        return document.RenderHeaderFooter(document.Sections[0].Headers.HeaderDefault)?.Html ?? "";
    }
}
