using System.Text;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>Where new text at a paragraph's end lands, by what stands last in the paragraph.</summary>
internal static class DocxParagraphEndTest
{
    private const string R = "<w:r><w:t>Z</w:t></w:r>";
    private const string Inline = "<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"9525\" cy=\"9525\"/><wp:docPr id=\"1\" name=\"p\"/><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"/></a:graphic></wp:inline>";
    private const string Anchor = "<wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"column\"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx=\"9525\" cy=\"9525\"/><wp:wrapNone/><wp:docPr id=\"1\" name=\"p\"/><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"/></a:graphic></wp:anchor>";
    private static string Alternate(string choice) => $"<mc:AlternateContent><mc:Choice Requires=\"wps\"><w:drawing>{choice}</w:drawing></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent>";
    private static string Run(string content) => $"<w:r>{content}</w:r>";

    internal static readonly (string Name, string Xml)[] Lasts =
    [
        ("run", R), ("hyperlink", $"<w:hyperlink w:anchor=\"q\">{R}</w:hyperlink>"), ("smartTag", $"<w:smartTag w:uri=\"u\" w:element=\"e\">{R}</w:smartTag>"),
        ("customXml", $"<w:customXml w:uri=\"u\" w:element=\"e\">{R}</w:customXml>"), ("sdt", $"<w:sdt><w:sdtPr/><w:sdtContent>{R}</w:sdtContent></w:sdt>"),
        ("dir", $"<w:dir w:val=\"rtl\">{R}</w:dir>"), ("bdo", $"<w:bdo w:val=\"rtl\">{R}</w:bdo>"), ("fldSimple", $"<w:fldSimple w:instr=\" TITLE \">{R}</w:fldSimple>"),
        ("field", Run("<w:fldChar w:fldCharType=\"begin\"/>") + Run("<w:instrText> TITLE </w:instrText>") + Run("<w:fldChar w:fldCharType=\"separate\"/>") + R + Run("<w:fldChar w:fldCharType=\"end\"/>")),
        ("ins", $"<w:ins w:id=\"1\" w:author=\"a\">{R}</w:ins>"), ("del", "<w:del w:id=\"1\" w:author=\"a\"><w:r><w:delText>Z</w:delText></w:r></w:del>"),
        ("moveTo", $"<w:moveTo w:id=\"1\" w:author=\"a\">{R}</w:moveTo>"),
        ("oMath", "<m:oMath><m:r><m:t>Z</m:t></m:r></m:oMath>"), ("oMathPara", "<m:oMathPara><m:oMath><m:r><m:t>Z</m:t></m:r></m:oMath></m:oMathPara>"),
        ("ruby", Run("<w:ruby><w:rubyPr/><w:rt><w:r><w:t>r</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>Z</w:t></w:r></w:rubyBase></w:ruby>")),
        ("subDoc", "<w:subDoc r:id=\"rId99\"/>"),
        ("inline", Run($"<w:drawing>{Inline}</w:drawing>")), ("anchor", Run($"<w:drawing>{Anchor}</w:drawing>")), ("alt inline", Run(Alternate(Inline))), ("alt anchor", Run(Alternate(Anchor))),
        ("pict", Run("<w:pict/>")), ("object", Run("<w:object/>")), ("smartTag with inline", $"<w:smartTag w:uri=\"u\" w:element=\"e\">{Run($"<w:drawing>{Inline}</w:drawing>")}</w:smartTag>"),
        ("sym", Run("<w:sym w:font=\"Symbol\" w:char=\"F061\"/>")), ("ptab", Run("<w:ptab w:relativeTo=\"margin\" w:alignment=\"left\" w:leader=\"none\"/>")), ("noBreakHyphen", Run("<w:noBreakHyphen/>")), ("softHyphen", Run("<w:softHyphen/>")),
        ("pgNum", Run("<w:pgNum/>")), ("annotationRef", Run("<w:annotationRef/>")), ("commentReference", Run("<w:commentReference w:id=\"1\"/>")), ("footnoteReference", Run("<w:footnoteReference w:id=\"2\"/>")),
        ("inline, a run without letters behind it", Run($"<w:drawing>{Inline}</w:drawing>") + Run("<w:t></w:t>")), ("inline, an empty text behind it", Run($"<w:drawing>{Inline}</w:drawing>") + Run("<w:t/>")),
        ("tab", Run("<w:tab/>")), ("br", Run("<w:br/>")), ("page br", Run("<w:br w:type=\"page\"/>")), ("cr", Run("<w:cr/>")), ("bookmarkEnd", "<w:bookmarkStart w:id=\"3\" w:name=\"m\"/><w:bookmarkEnd w:id=\"3\"/>"),
    ];

    /// <summary>
    /// Behind whatever stands last, as Word has it (scripts/word-paragraph-end-probe.ps1, 2026-12-28: 25 of these kinds, typed and by Replace All, all behind); with letters, a tab or a break last it goes on in that run.
    /// </summary>
    public static void Run()
    {
        foreach ((string name, string xml) in Lasts)
        {
            string path = DocxFormatEditTest.WritePackage("paragraph-end.docx", "", $"<w:p><w:r><w:t>ab</w:t></w:r>{xml}</w:p><w:p><w:r><w:t>next</w:t></w:r></w:p>");
            foreach (string with in new[] { "X", "X\\n", "\\nX\\n" })
            {
                using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                document.ScanAhead(int.MaxValue);
                string before = document.BlockXml(0);
                document.ApplyParagraphEdit(0, new DocxParagraphReplacePlain(document.FindTexts(0, 1).Texts[0]!.Length, 1, int.MaxValue, new DocxExpressionFind("\\n", true, false), new DocxReplaceText(with, true, false)));
                int blocks = document.KnownBlockCount;
                string now = string.Concat(Enumerable.Range(0, blocks).Select(document.BlockXml));
                // (what stood last: its own content, for one that new text goes on in)
                string last = name == "run" ? "Z" : name is "tab" or "br" or "page br" or "cr" ? xml.Substring("<w:r>".Length, xml.Length - "<w:r></w:r>".Length) : xml;
                int at = now.IndexOf(last, StringComparison.Ordinal), put = now.LastIndexOf('X');
                TestReport.Check(at > now.IndexOf("ab", StringComparison.Ordinal) && put >= at + last.Length && put < now.IndexOf("next", StringComparison.Ordinal), $"{name} last, the end replaced by {with}: {now}");
                document.Undo();
                TestReport.Check(document.BlockXml(0) == before, $"{name} last, the end replaced by {with}, undone");
            }
        }
    }
}
