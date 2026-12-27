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
            ("around at the left: beside the text", Framed("a", Around) + Text, ["a"], ["float:left", "width:max-content", "max-width:451.3pt!important"], ["--text-through"]),
            ("at the right", Framed("a", Around + " w:xAlign=\"right\"") + Text, ["a"], ["float:right"], ["--text-through"]),
            ("centred: out of the flow", Framed("a", Around + " w:xAlign=\"center\"") + Text, ["a"], ["--text-through:front", "--story-left:margin center"], ["float", "--story-top"]),
            ("a given place goes before an alignment", Framed("a", Around + " w:xAlign=\"right\" w:x=\"3000\"") + Text, ["a"], ["--story-left:margin 150;"], ["float"]),
            ("three with the same frame are one, as wide as the column", Framed("a", Around) + Framed("b", Around) + Framed("c", Around) + Text, ["abc"], ["width:451.3pt"], ["max-content"]),
            ("two frames", Framed("a", Around) + Framed("b", Around + " w:xAlign=\"right\"") + Text, ["a", "b"], ["float:left"], []),
            ("not beside", Framed("a", Around.Replace("around", "notBeside")) + Text, ["a"], ["display:block"], ["float", "--text-through"]),
            ("nothing after it", Text + Framed("a", Around + " w:xAlign=\"center\""), ["a"], ["display:block"], ["float", "--text-through"]),
            ("wrap none", Framed("a", Around.Replace("around", "none")) + Text, ["a"], ["--text-through:front"], ["float"]),
            ("from the page", Framed("a", "w:vAnchor=\"page\" w:hAnchor=\"page\" w:x=\"400\" w:y=\"600\"") + Text, ["a"], ["--story-left:page 20;", "--story-top:page 30;"], ["float"]),
            ("from the top margin, wherever the body begins", Framed("a", "w:hAnchor=\"margin\" w:y=\"600\"") + Text, ["a"], ["--story-top:page 80;"], ["float"]),
            ("at the page's right: beside the text", Framed("a", "w:vAnchor=\"page\" w:hAnchor=\"page\" w:xAlign=\"right\" w:y=\"600\"") + Text, ["a"], ["--story-left:rightMargin 0;"], []),
            ("a size", Framed("a", Around + " w:w=\"3000\" w:h=\"900\" w:hRule=\"exact\"") + Text, ["a"], ["width:150pt;height:45pt;overflow:hidden"], []),
            ("a least height", Framed("a", Around + " w:w=\"3000\" w:h=\"900\"") + Text, ["a"], ["width:150pt;min-height:45pt"], ["overflow:hidden"]),
            ("lower: the lines above it keep their width", Framed("a", Around.Replace("w:y=\"1\"", "w:y=\"600\"")) + Text, ["a"], ["margin-top:30pt", "shape-outside:inset(30pt 0 0)"], []),
            ("in a content control", $"<w:sdt><w:sdtContent>{Framed("a", Around)}</w:sdtContent></w:sdt>{Text}", ["a"], ["float:left"], []),
            ("from its style", "<w:p><w:pPr><w:pStyle w:val=\"Framed\"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>" + Text, ["a"], ["float:right"], []),
            ("its own place over its style's", "<w:p><w:pPr><w:pStyle w:val=\"Framed\"/><w:framePr w:x=\"3000\"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>" + Text, ["a"], ["--story-left:margin 150;"], ["float"]),
            ("the first with a deleted mark", Framed("a", Around, "<w:rPr><w:del w:id=\"1\" w:author=\"a\"/></w:rPr>") + Framed("b", Around) + Text, ["ab"], ["float:left"], []),
            ("inline: an ordinary paragraph", Framed("a", "w:vAnchor=\"margin\" w:yAlign=\"inline\"") + Text, [], [], []),
            ("in a table: an ordinary paragraph", $"<w:tbl><w:tr><w:tc>{Framed("a", Around)}</w:tc></w:tr></w:tbl>" + Text, [], [], []),
            ("a drop cap", Framed("a", "w:dropCap=\"drop\" w:lines=\"2\"") + Text, [], [], []),
        ];
        foreach ((string what, string story, string[] boxes, string[] style, string[] not) in cases)
        {
            string html = Render(story);
            MatchCollection found = Regex.Matches(html, "<span class=\"text-box\" style=\"([^\"]*)\">(.*?</p>)</span>(?=<|$)", RegexOptions.Singleline);
            string first = found.Count > 0 ? found[0].Groups[1].Value : "";
            TestReport.Check(found.Select(box => Plain(box.Groups[2].Value)).SequenceEqual(boxes) && style.All(first.Contains) && !not.Any(first.Contains)
                             && Regex.Matches(html, "<span").Count == Regex.Matches(html, "</span>").Count && Plain(html).Replace("text", "") == string.Concat(boxes.Length > 0 ? boxes : ["a"]),
                             $"{what}: {string.Join(" | ", found.Select(box => Plain(box.Groups[2].Value)))} {first}");
        }
    }

    private static string Plain(string html) => Regex.Replace(html, "<[^>]*>", "");

    private static string Render(string story)
    {
        const string names = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        const string relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", package = "http://schemas.openxmlformats.org/package/2006";
        const string word = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        string path = Path.Combine(TestReport.OutputDirectory, "paragraph-frames.docx");
        using (var file = new ZipArchive(File.Create(path), ZipArchiveMode.Create))
        {
            void Part(string name, string xml) { using var writer = new StreamWriter(file.CreateEntry(name).Open()); writer.Write(xml); }
            Part("[Content_Types].xml", $"<Types xmlns=\"{package}/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + $"<Override PartName=\"/word/document.xml\" ContentType=\"{word}document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"{word}styles+xml\"/><Override PartName=\"/word/header1.xml\" ContentType=\"{word}header+xml\"/></Types>");
            Part("_rels/.rels", $"<Relationships xmlns=\"{package}/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Part("word/_rels/document.xml.rels", $"<Relationships xmlns=\"{package}/relationships\"><Relationship Id=\"rId1\" Type=\"{relations}/styles\" Target=\"styles.xml\"/><Relationship Id=\"rId2\" Type=\"{relations}/header\" Target=\"header1.xml\"/></Relationships>");
            Part("word/styles.xml", $"<w:styles {names}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Framed\"><w:name w:val=\"Framed\"/><w:pPr><w:framePr {Around} w:xAlign=\"right\"/></w:pPr></w:style></w:styles>");
            Part("word/header1.xml", $"<w:hdr {names}>{story}</w:hdr>");
            Part("word/document.xml", $"<w:document {names}><w:body><w:p/><w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId2\"/><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1000\" w:right=\"1440\" w:bottom=\"1000\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        }
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        return document.RenderHeaderFooter(document.Sections[0].Headers.HeaderDefault)?.Html ?? "";
    }
}
