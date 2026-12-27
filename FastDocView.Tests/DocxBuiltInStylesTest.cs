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

        RunWithoutTheme();
        CompareWithWord("minimal");
        CompareWithWord("notebook");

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

        // a missing built-in style brought to the selection's look: made and changed on one undo step
        path = DocxFormatEditTest.WritePackage("built-in-styles-update-v1.docx", Normal, "<w:p><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t>one</w:t></w:r></w:p>" + Body);
        using (DocxWindowedDocument document = Open(path))
        {
            IReadOnlyList<DocxQuickStyle> missing = document.MissingBuiltInStyles(["heading 2", "Title", "Normal", "Quote"]);
            TestReport.Check(missing.Select(style => style.Name).SequenceEqual(["heading 2", "Title", "Quote"]) && missing[0].SizeHalfPoints == 26 && missing[1].SizeHalfPoints == 56 && missing[2].Italic && !document.CanUndo,
                             "the built-in styles the document has not are told in their look, none is added");
            document.ApplyParagraphEdit(0, new DocxParagraphUpdateStyle(0, "heading 2", 0, 3));
            string? updated = document.StyleDefinitionForTest("Heading2"), half = document.StyleDefinitionForTest("Heading2Char");
            document.Undo();
            bool isGone = document.StyleDefinitionForTest("Heading2") is null && document.StyleDefinitionForTest("Heading2Char") is null && !document.CanUndo;
            document.Redo();
            TestReport.Check(updated?.Contains("<w:u w:val=\"single\"") == true && half?.Contains("<w:u w:val=\"single\"") == true && isGone && document.StyleDefinitionForTest("Heading2") == updated,
                             "a missing built-in style is made in the selection's look, both its halves, on one undo step");
        }

        // "List Bullet" and "List Number 2" number their paragraphs by a list of their own, in numbering.xml
        path = DocxFormatEditTest.WritePackage("built-in-styles-numbered-v1.docx", Normal, Body);
        using (DocxWindowedDocument document = Open(path))
        {
            document.ApplyParagraphEdit(0, new DocxParagraphSetStyle(0, "List Bullet"));
            document.ApplyParagraphEdit(1, new DocxParagraphSetStyle(1, "List Number 2"));
            document.SaveEdits();
        }
        using (System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.OpenRead(path))
        using (var reader = new StreamReader(zip.GetEntry("word/numbering.xml")!.Open()))
        {
            XElement numbering = XElement.Parse(reader.ReadToEnd()), styles = XElement.Parse(DocxFormatEditTest.StylesXml(path));
            foreach ((string id, string text) in new[] { ("ListBullet", "\uF0B7"), ("ListNumber2", "%1.") })
            {
                string? numId = (string?)styles.Elements(w + "style").First(style => (string?)style.Attribute(w + "styleId") == id).Element(w + "pPr")?.Element(w + "numPr")?.Element(w + "numId")?.Attribute(w + "val");
                string? abstractId = (string?)numbering.Elements(w + "num").FirstOrDefault(num => (string?)num.Attribute(w + "numId") == numId)?.Element(w + "abstractNumId")?.Attribute(w + "val");
                XElement? level = numbering.Elements(w + "abstractNum").FirstOrDefault(list => (string?)list.Attribute(w + "abstractNumId") == abstractId)?.Element(w + "lvl");
                TestReport.Check((string?)level?.Element(w + "pStyle")?.Attribute(w + "val") == id && (string?)level?.Element(w + "lvlText")?.Attribute(w + "val") == text, $"{id} has its list, saved with it");
            }
        }
        using (DocxWindowedDocument document = Open(path))
            {
            // the list's indents, as LibreOffice reads them too (StyleSheetTable.cxx ApplyStyleSheetsImpl, ApplyNumberingStyleNameToParaStyles)
            string Shown(int block) => document.RenderBlocks(block, 1)[0].Html;
            DocxParagraphLooks bullet = document.ParagraphLooks(0), number = document.ParagraphLooks(1);
            TestReport.Check(bullet is { ListKind: "bullet" } && number is { ListKind: "number" } && Shown(0).Contains("margin-inline-start:18pt;text-indent:-18pt") && Shown(1).Contains("margin-inline-start:36pt;text-indent:-18pt"), $"the saved list styles show their lists ({Shown(0)} {Shown(1)})");
        }
    }

    /// <summary>A theme font in a file without a theme: a plain serif, as LibreOffice (DocxStyleCascade.ThemelessFont), not the font around it.</summary>
    private static void RunWithoutTheme()
    {
        string path = DocxFormatEditTest.WritePackage("theme-font-without-theme.docx", "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/></w:rPr></w:rPrDefault></w:docDefaults>" + Normal,
            "<w:p><w:r><w:rPr><w:rFonts w:asciiTheme=\"majorHAnsi\" w:hAnsiTheme=\"majorHAnsi\"/></w:rPr><w:t>themed</w:t></w:r></w:p><w:p><w:r><w:t>plain</w:t></w:r></w:p>");
        using DocxWindowedDocument document = Open(path);
        string themed = document.RenderBlocks(0, 1)[0].Html, plain = document.RenderBlocks(1, 1)[0].Html;
        TestReport.Check(themed.Contains("Times New Roman") && !plain.Contains("Times New Roman"), "a theme font without a theme: a serif: " + themed);
    }

    /// <summary>Each style put on text, in a document of the defaults Word had it in: as Word wrote it (test-data/word-styles, every style used once).</summary>
    private static void CompareWithWord(string set)
    {
        XNamespace w = DocxStyleCascade.W;
        XElement word = XDocument.Load(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "word-styles", set + "-all.xml")).Root!;
        XElement defaults = word.Element(w + "docDefaults")!;
        string path = DocxFormatEditTest.WritePackage($"built-in-styles-{set}-v1.docx", DocxStyleCascade.TextOf(defaults) + Normal.Replace("\"a\"", "\"Normal\""), Body);
        int compared = 0;
        foreach (XElement expected in word.Elements(w + "style").Where(style => (string?)style.Attribute(w + "type") == "paragraph" && style.Attribute(w + "default") is null))
        {
            using DocxWindowedDocument document = Open(path);
            document.ApplyParagraphEdit(0, new DocxParagraphSetStyle(0, DocxBuiltInStyles.NameOf(expected)));
            foreach (string? id in new[] { (string?)expected.Attribute(w + "styleId"), (string?)expected.Element(w + "link")?.Attribute(w + "val") })
            {
                if (id is null) continue;
                XElement wanted = new(word.Elements(w + "style").First(style => (string?)style.Attribute(w + "styleId") == id));
                XElement made = XElement.Parse(document.StyleDefinitionForTest(id) ?? "<none/>");
                foreach (XElement style in new[] { wanted, made })
                {
                    // Word's document had "Article / Section" on its headings, and every list there is; Letter's tab stops are English Word's
                    style.Descendants(w + "numPr").Where(list => list.Element(w + "numId") is not null).Remove();
                    if (id is "Header" or "Footer") style.Descendants(w + "tabs").Remove();
                    style.Elements(w + "pPr").Where(properties => !properties.HasElements).Remove();
                    style.Attributes().Where(attribute => attribute.IsNamespaceDeclaration).Remove();
                }
                compared++;
                if (!XNode.DeepEquals(Ordered(wanted), Ordered(made))) TestReport.Check(false, $"{set}: {id} as Word writes it\n      Word: {wanted.ToString(SaveOptions.DisableFormatting)}\n      ours: {made.ToString(SaveOptions.DisableFormatting)}");
            }
        }
        TestReport.Check(compared > 100, $"{set}: {compared} built-in styles compared with Word's own file");
    }

    private static XElement Ordered(XElement element) => new(element.Name, element.Attributes().OrderBy(attribute => attribute.Name.ToString(), StringComparer.Ordinal), element.Elements().Select(Ordered));

    private static DocxWindowedDocument Open(string path)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        return document;
    }
}
