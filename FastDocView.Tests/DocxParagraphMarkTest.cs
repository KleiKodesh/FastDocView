using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>Paragraph marks and properties at a format, Enter, a join and typing in an empty line, as real Word leaves them (docs/EDIT-FIDELITY.md; WordEditFidelity compares with Word itself).</summary>
public static class DocxParagraphMarkTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string Bold = "<w:rPr><w:b/><w:bCs/></w:rPr>", Red = "<w:rPr><w:color w:val=\"FF0000\"/></w:rPr>";
    private static string R(string text, string look = "") => $"<w:r>{look}<w:t>{text}</w:t></w:r>";
    private static string P(string content, string properties = "") => $"<w:p {W}>{(properties.Length == 0 ? "" : $"<w:pPr>{properties}</w:pPr>")}{content}</w:p>";

    public static void Run()
    {
        TestReport.Step("Docx paragraph marks and properties: format, Enter, joins, typing in an empty line");
        static void Is(string made, string expected, string what) => TestReport.Check(made == expected, what + (made == expected ? "" : $": {made}"));
        var bold = new DocxRunFormat(Bold: true);
        Is(DocxParagraphFormatter.FormatRange(P(R("ab")), 0, int.MaxValue, bold), P(R("ab", Bold), Bold), "a range past the paragraph formats its mark");
        Is(DocxParagraphFormatter.FormatRange(P(R("ab")), 2, int.MaxValue, bold), P(R("ab"), Bold), "a range from the paragraph's end on formats the mark alone");
        Is(DocxParagraphFormatter.FormatRange(P(R("ab")), 0, 2, bold), P(R("ab", Bold)), "a range to the text's end leaves the mark");
        Is(DocxParagraphFormatter.FormatRange($"<w:p {W}/>", 0, int.MaxValue, bold), P("", Bold), "an empty paragraph's mark");
        Is(DocxParagraphFormatter.FormatRange(P("<w:r></w:r>"), 0, int.MaxValue, bold), P($"<w:r>{Bold}</w:r>", Bold), "an empty line's empty run too");
        const string Section = "<w:sectPr/>", Change = "<w:rPrChange w:id=\"2\"><w:rPr/></w:rPrChange>", Inserted = "<w:ins w:id=\"1\"/>";
        Is(DocxParagraphFormatter.FormatRange(P("", "<w:jc w:val=\"center\"/>" + Section), 0, int.MaxValue, bold), P("", "<w:jc w:val=\"center\"/>" + Bold + Section), "the mark's look goes before the section");
        Is(DocxParagraphFormatter.FormatRange(P("", $"<w:rPr>{Inserted}<w:i/>{Change}</w:rPr>"), 0, int.MaxValue, bold), P("", $"<w:rPr>{Inserted}<w:b/><w:bCs/><w:i/>{Change}</w:rPr>"), "a mark's revisions stay around its look");

        Is(DocxParagraphEditor.ReplaceText(P("", Red), 0, 0, "x"), P(R("x", Red), Red), "text typed in an empty paragraph has its mark's look");
        List<string> Enter(string xml, int at) => DocxParagraphEditor.ReplaceRange([xml], at, at, ["", ""]);
        List<string> split = Enter(P(R("ab", Red) + R("cd"), Bold), 2);
        Is(split[0], P(R("ab", Red), Red), "Enter: the new mark has the look of the place");
        Is(split[1], P(R("cd"), Bold), "Enter: the paragraph's own mark goes on with what follows");
        split = Enter(P(R("ab"), $"<w:rPr>{Inserted}<w:b/><w:bCs/></w:rPr>"), 2);
        Is(split[0], P(R("ab")), "Enter: a mark's revision is not copied to the new one");
        Is(split[1], P($"<w:r>{Bold}</w:r>", $"<w:rPr>{Inserted}<w:b/><w:bCs/></w:rPr>"), "Enter at the end: the empty line has its mark's look");

        string centered = P(R("one"), "<w:jc w:val=\"center\"/>"), indented = P(R("two"), "<w:ind w:left=\"720\"/>");
        Is(DocxParagraphEditor.Join(centered, indented), P(R("one") + R("two"), "<w:jc w:val=\"center\"/>"), "a join keeps the first paragraph's properties");
        Is(DocxParagraphEditor.Join(P("", "<w:jc w:val=\"center\"/>"), indented), indented, "an empty first paragraph leaves them to the second");
        Is(DocxParagraphEditor.Join(P("<w:r></w:r>"), P(R("two"))), P("<w:r></w:r>" + R("two")), "an empty run is no content");
        TestReport.Check(DocxParagraphEditor.Join(P("<w:hyperlink w:anchor=\"a\">" + R("link") + "</w:hyperlink>", "<w:jc w:val=\"center\"/>"), indented).Contains("<w:jc "), "a paragraph of a link alone is not an empty one");
        string over = DocxParagraphEditor.ReplaceRange([centered, indented], 0, 1, ["X"])[0];
        TestReport.Check(over.Contains("<w:ind ") && !over.Contains("<w:jc ") && DocxParagraphEditor.Text(over) == "Xwo", "a range from the first paragraph's start leaves the last one's properties: " + over);
        over = DocxParagraphEditor.ReplaceRange([centered, indented], 1, 1, ["X"])[0];
        TestReport.Check(over.Contains("<w:jc ") && !over.Contains("<w:ind ") && DocxParagraphEditor.Text(over) == "oXwo", "one from inside it keeps the first one's: " + over);

        RunDocumentChecks();
    }

    private static void RunDocumentChecks()
    {
        string styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"H\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"T\"><w:name w:val=\"Own title\"/><w:basedOn w:val=\"H\"/><w:next w:val=\"H\"/></w:style>";
        string path = DocxFormatEditTest.WritePackage("paragraph-marks-v1.docx", styles,
            $"<w:p><w:pPr><w:pStyle w:val=\"H\"/><w:bidi/><w:spacing w:before=\"600\"/></w:pPr>{R("title", Red)}</w:p><w:p><w:pPr><w:pStyle w:val=\"T\"/></w:pPr>{R("own")}</w:p><w:p>{R("last")}</w:p>");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string original = string.Concat(Enumerable.Range(0, 3).Select(document.BlockXml));
        void Enter(int block, int at) => document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(at, block, at, ["", ""]));
        Enter(0, 5);
        TestReport.Check(document.BlockXml(1) == "<w:p><w:pPr><w:bidi/></w:pPr><w:r></w:r></w:p>", "Enter at a heading's end: the style's next one, its writing direction alone kept: " + document.BlockXml(1));
        Enter(2, 3);
        TestReport.Check(document.BlockXml(3).Contains("<w:pStyle w:val=\"H\"/>"), "a next style that is not the default one");
        Enter(0, 2);
        TestReport.Check(document.BlockXml(1).Contains("<w:pStyle w:val=\"H\"/>") && document.BlockXml(1).Contains("w:before"), "Enter inside a heading: both halves headings");
        while (document.CanUndo) document.Undo();
        document.ApplyParagraphEdit(2, new DocxParagraphFormatRange(0, 2, 4, new DocxRunFormat(Bold: true)));
        TestReport.Check(document.BlockXml(2) == $"<w:p><w:pPr>{Bold}</w:pPr>{R("last", Bold)}</w:p>", "a format over all of one paragraph's text formats its mark: " + document.BlockXml(2));
        document.Undo();
        document.ApplyParagraphEdit(1, new DocxParagraphFormatRange(0, 2, 4, new DocxRunFormat(Bold: true)));
        TestReport.Check(document.BlockXml(1).Contains("<w:pPr><w:pStyle w:val=\"T\"/>" + Bold) && document.BlockXml(2) == $"<w:p>{R("last", Bold)}</w:p>", "over several paragraphs: every mark but the last one's");
        document.Undo();
        TestReport.Check(string.Concat(Enumerable.Range(0, 3).Select(document.BlockXml)) == original, "undone to the same bytes");
    }
}
