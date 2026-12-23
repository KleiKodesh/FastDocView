using System.Xml.Linq;
using FastDocView.Docx;
using FastDocView.DocxHtml;

namespace FastDocView.Tests;

/// <summary>Word's built-in styles put into a document the first time an edit uses them (DocxWindowedDocument.BuiltInStyles.cs).</summary>
internal static class DocxBuiltInStylesTest
{
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };
    private const string Normal = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"a\"><w:name w:val=\"Normal\"/></w:style>";
    private const string Body = "<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>";

    public static void Run()
    {
        XNamespace w = DocxStyleCascade.W;
        string[] unknown = DocxBuiltInStyles.All.SelectMany(style => new[] { "basedOn", "link", "next" }.Select(name => (string?)style.Element(w + name)?.Attribute(w + "val")))
            .Where(id => id is not null && DocxBuiltInStyles.WithId(id) is null).Distinct().ToArray()!;
        TestReport.Check(unknown.Length == 0, $"built-in styles: each one another names is there too (missing: {string.Join(", ", unknown)})");

        string path = DocxFormatEditTest.WritePackage("built-in-styles-v1.docx", Normal, Body);
        foreach (XElement definition in DocxBuiltInStyles.All.Where(style => DocxBuiltInStyles.TypeOf(style) == "paragraph" && style.Attribute(w + "default") is null))
        {
            string name = DocxBuiltInStyles.NameOf(definition), id = (string)definition.Attribute(w + "styleId")!;
            using DocxWindowedDocument document = Open(path);
            document.ApplyParagraphEdit(0, new DocxParagraphSetStyle(0, name));
            XElement? made = document.StyleDefinitionForTest(id) is { } xml ? XElement.Parse(xml) : null;
            string? basedOn = (string?)made?.Element(w + "basedOn")?.Attribute(w + "val"), link = (string?)made?.Element(w + "link")?.Attribute(w + "val");
            bool isRight = document.BlockXml(0).Contains($"<w:pStyle w:val=\"{id}\"/>") && basedOn == ((string?)definition.Element(w + "basedOn")?.Attribute(w + "val") is { } on ? on == "Normal" ? "a" : on : null)
                && (link is null || document.StyleDefinitionForTest(link)?.Contains($"<w:link w:val=\"{id}\"") == true);
            document.Undo();
            bool isGone = document.StyleDefinitionForTest(id) is null && (link is null || document.StyleDefinitionForTest(link) is null) && !document.CanUndo;
            document.Redo();
            if (!isRight || !isGone || document.StyleDefinitionForTest(id) is null) TestReport.Check(false, $"{name}: made as Word's on the document's own Normal ({isRight}), gone with one undo ({isGone}), back with redo");
        }
        TestReport.Check(true, "every built-in paragraph style is made with its first use, on its undo step");

        // a style of the document's own is used as it is, whatever its id; an id another style has is not taken
        path = DocxFormatEditTest.WritePackage("built-in-styles-held-v1.docx", Normal + "<w:style w:type=\"paragraph\" w:styleId=\"a5\"><w:name w:val=\"List Paragraph\"/><w:basedOn w:val=\"a\"/></w:style>"
            + "<w:style w:type=\"character\" w:customStyle=\"1\" w:styleId=\"FootnoteText\"><w:name w:val=\"mine\"/></w:style>", Body);
        using (DocxWindowedDocument document = Open(path))
        {
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(1, new DocxParagraphFormat { List = "number:decimal:%1." }));
            TestReport.Check(document.BlockXml(0).Contains("<w:pStyle w:val=\"a5\"/>") && document.BlockXml(1).Contains("<w:pStyle w:val=\"a5\"/>") && document.StyleDefinitionForTest("ListParagraph") is null,
                             "a new list's items have the document's own List Paragraph");
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { List = "none" }));
            TestReport.Check(!document.BlockXml(0).Contains("pStyle") && document.BlockXml(1).Contains("a5"), "List Paragraph goes with the list");
            document.ApplyParagraphEdit(0, new DocxParagraphInsertNote(3, WordDocumentNoteKind.Footnote));
            TestReport.Check(document.StyleDefinitionForTest("FootnoteTextn2")?.Contains("footnote text") == true && document.StyleDefinitionForTest("FootnoteText")!.Contains("mine")
                             && document.BlockXml(0).Contains("<w:rStyle w:val=\"FootnoteReference\"/>"), "a note's styles are made beside a style that has the id");
        }

        path = DocxFormatEditTest.WritePackage("built-in-styles-list-v1.docx", Normal + "<w:style w:type=\"paragraph\" w:styleId=\"q\"><w:name w:val=\"mine\"/></w:style>", "<w:p><w:pPr><w:pStyle w:val=\"q\"/></w:pPr><w:r><w:t>one</w:t></w:r></w:p>" + Body);
        using (DocxWindowedDocument document = Open(path))
        {
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { List = "number:decimal:%1." }));
            TestReport.Check(document.BlockXml(0).Contains("<w:pStyle w:val=\"q\"/>") && document.StyleDefinitionForTest("ListParagraph") is null, "a list item of another style keeps it, no List Paragraph is made");
            document.ApplyParagraphEdit(1, new DocxParagraphSetFormat(1, new DocxParagraphFormat { List = "number:decimal:%1." }));
            TestReport.Check(document.BlockXml(1).Contains("<w:pStyle w:val=\"ListParagraph\"/>"), "a plain paragraph made a list item has List Paragraph");
            bool refused = false;
            try { document.ApplyParagraphEdit(0, new DocxParagraphSetStyle(0, "no such style")); } catch (DocxEditRefusedException) { refused = true; }
            TestReport.Check(refused, "a name that is not Word's is refused without a definition");
            document.SaveEdits();
        }
        string saved = DocxFormatEditTest.StylesXml(path);
        TestReport.Check(saved.Contains("w:styleId=\"ListParagraph\"") && saved.Contains("w:styleId=\"q\""), "the save writes the style that was made");
    }

    private static DocxWindowedDocument Open(string path)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        return document;
    }
}
