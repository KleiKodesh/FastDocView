using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// The Paragraph dialog's Line and Page Breaks tab, "Don't add space between paragraphs of the same style" and the outline level. Each
/// paragraph's text names what it has at the end, for real Word to be asked (scripts/word-breaks-check.ps1).
/// </summary>
internal static class DocxParagraphBreaksTest
{
    private static string[] Names => DocxParagraphFormat.SwitchNames;

    private static string Style(string id, string pPr, string type = "paragraph", string name = "") => $"<w:style w:type=\"{type}\" w:customStyle=\"1\" w:styleId=\"{id}\"><w:name w:val=\"{(name.Length > 0 ? name : id)}\"/>{(type == "paragraph" ? "<w:basedOn w:val=\"Normal\"/>" : "")}<w:pPr>{pPr}</w:pPr>{(id == "TK" ? "<w:tblStylePr w:type=\"firstCol\"><w:pPr><w:keepLines/></w:pPr></w:tblStylePr>" : "")}</w:style>";
    private const string Defaults = "<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"24\"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:suppressAutoHyphens/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>";
    private static string P(string style, string own, string text) => $"<w:p><w:pPr>{(style.Length > 0 ? $"<w:pStyle w:val=\"{style}\"/>" : "")}{own}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";

    public static void Run()
    {
        TestReport.Step("Docx paragraph formatting: line and page breaks, space between paragraphs of one style, outline level");
        string all = string.Join(",", Names.Select(name => name + "+")), none = string.Join(",", Names.Select(name => name + "-"));
        var both = new DocxParagraphFormat { Switches = all, OutlineLevel = 2 };
        TestReport.Check(DocxParagraphFormat.Decode(both.Encode()) == both, "the journal's encoding round-trips");
        TestReport.Check(DocxParagraphFormat.Decode("jc=center;") is { Switches: null, OutlineLevel: null }, "an older record has none");
        foreach (var wrong in new DocxParagraphFormat[] { new() { Switches = "keepNext" }, new() { Switches = "bold+" }, new() { Switches = "keepNext+,keepNext-" }, new() { Switches = "" }, new() { OutlineLevel = 10 }, new() { OutlineLevel = -1 } })
            TestReport.Check(Refuses(wrong), $"refused: [{wrong.Switches}] {wrong.OutlineLevel}");

        string styles = Defaults + Style("K", "<w:keepNext/><w:pageBreakBefore/><w:widowControl w:val=\"0\"/><w:contextualSpacing/><w:outlineLvl w:val=\"3\"/>")
            + Style("Heading2", "<w:keepNext/><w:outlineLvl w:val=\"1\"/>", name: "heading 2").Replace(" w:customStyle=\"1\"", "") + Style("TK", "<w:keepNext/>", "table");
        // style, own properties, the edit, what is written, what the paragraph has then
        (string Style, string Own, string Switches, int? Outline, string Written, string Has, int Level)[] cases =
        [
            ("", "", all, null, "<w:keepNext/><w:keepLines/><w:pageBreakBefore/><w:suppressLineNumbers/><w:contextualSpacing/>", string.Join(" ", Names), 9),
            ("", "", none, null, "<w:widowControl w:val=\"0\"/><w:suppressAutoHyphens w:val=\"0\"/>", "", 9),
            ("", "<w:keepNext/><w:jc w:val=\"center\"/>", "keepLines+", null, "<w:keepNext/><w:keepLines/><w:jc w:val=\"center\"/>", "keepNext keepLines widowControl suppressAutoHyphens", 9),
            ("", "<w:keepNext w:val=\"1\"/><w:pageBreakBefore/>", "keepNext-,pageBreakBefore-", null, "", "widowControl suppressAutoHyphens", 9),
            ("K", "", "keepNext-,widowControl+", null, "<w:keepNext w:val=\"0\"/><w:widowControl/>", "pageBreakBefore widowControl suppressAutoHyphens contextualSpacing", 3),
            ("K", "<w:keepNext w:val=\"0\"/><w:widowControl/>", "keepNext+,widowControl-", null, "", "keepNext pageBreakBefore suppressAutoHyphens contextualSpacing", 3),
            ("K", "", "contextualSpacing-", 9, "<w:contextualSpacing w:val=\"0\"/><w:outlineLvl w:val=\"9\"/>", "keepNext pageBreakBefore suppressAutoHyphens", 9),
            ("K", "<w:outlineLvl w:val=\"0\"/>", "keepLines-", 3, "", "keepNext pageBreakBefore suppressAutoHyphens contextualSpacing", 3),
            ("", "", "keepLines-", 0, "<w:outlineLvl w:val=\"0\"/>", "widowControl suppressAutoHyphens", 0),
            // a heading keeps its style's level
            ("Heading2", "", "keepNext-", 5, "<w:keepNext w:val=\"0\"/>", "widowControl suppressAutoHyphens", 1),
        ];
        string Text(string has, int level) => $"has [{has}] level {level}";
        const string Table = "<w:tbl><w:tblPr><w:tblStyle w:val=\"TK\"/><w:tblW w:w=\"8000\" w:type=\"dxa\"/><w:tblLook w:val=\"0680\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr>";
        string Cell(string paragraph) => $"<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{paragraph}</w:tc>";
        string body = string.Concat(cases.Select(c => P(c.Style, c.Own, Text(c.Has, c.Level)))) + Table
            + Cell(P("", "", Text("keepNext widowControl suppressAutoHyphens", 9))) + Cell(P("", "", Text("keepNext keepLines widowControl suppressAutoHyphens", 9))) + "</w:tr></w:tbl><w:p/>";
        string path = DocxFormatEditTest.WritePackage("breaks-v1.docx", styles, body);
        using (DocxWindowedDocument document = Open(path))
        {
            string[] before = Enumerable.Range(0, cases.Length + 1).Select(document.BlockXml).ToArray();
            for (int i = 0; i < cases.Length; i++)
            {
                document.ApplyParagraphEdit(i, new DocxParagraphSetFormat(i, new DocxParagraphFormat { Switches = cases[i].Switches, OutlineLevel = cases[i].Outline }));
                string written = Regex.Match(document.BlockXml(i), "<w:pPr>(.*?)</w:pPr>").Groups[1].Value;
                written = Regex.Replace(written, "<w:pStyle [^>]*>", "");
                DocxParagraphLooks looks = document.ParagraphLooks(i);
                string has = string.Join(" ", looks.Switches);
                TestReport.Check(written == cases[i].Written && has == cases[i].Has && looks.OutlineLevel == cases[i].Level, $"case {i}: {written}; has {has}, level {looks.OutlineLevel}");
            }
            int table = cases.Length;
            string Looks(int offset) => string.Join(" ", document.ParagraphLooks(table, offset).Switches);
            int second = document.ParagraphText(table).LastIndexOf("has", StringComparison.Ordinal);
            TestReport.Check(Looks(0) == "keepNext keepLines widowControl suppressAutoHyphens" && Looks(second) == "keepNext widowControl suppressAutoHyphens", $"a cell shows its table style's: {Looks(0)}; {Looks(second)}");
            document.ApplyParagraphEdit(table, new DocxParagraphSetFormat(table, new DocxParagraphFormat { Switches = "keepLines-" }, 0, 0));
            document.ApplyParagraphEdit(table, new DocxParagraphSetFormat(table, new DocxParagraphFormat { Switches = "keepLines+" }, second, second));
            TestReport.Check(Looks(0) == "keepNext widowControl suppressAutoHyphens" && Looks(second) == "keepNext keepLines widowControl suppressAutoHyphens", $"set in cells: {document.BlockXml(table)}");
            string[] after = Enumerable.Range(0, cases.Length + 1).Select(document.BlockXml).ToArray();
            while (document.CanUndo) document.Undo();
            TestReport.Check(before.SequenceEqual(Enumerable.Range(0, cases.Length + 1).Select(document.BlockXml)), "undone: the bytes as they were");
            while (document.CanRedo) document.Redo();
            TestReport.Check(after.SequenceEqual(Enumerable.Range(0, cases.Length + 1).Select(document.BlockXml)), "redone");
            string html = document.RenderBlocks(0, 1)[0].Html;
            TestReport.Check(html.Contains("data-keep-next") && html.Contains("data-keep-lines"), "drawn for the Pages view: " + html);
            TestReport.Check(document.RenderBlocks(1, 1)[0].Html.Contains("data-widow-control=\"0\""), "widow control off drawn");
            TestReport.Check(document.RenderBlocks(8, 1)[0].Html.Contains("<h1"), "outline level 1 is a heading: " + document.RenderBlocks(8, 1)[0].Html);
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = Open(path))
            TestReport.Check(cases.Select((c, i) => string.Join(" ", document.ParagraphLooks(i).Switches) == c.Has && document.ParagraphLooks(i).OutlineLevel == c.Level).All(same => same), "saved and read back");
        RunSameStyleSpace();
    }

    /// <summary>
    /// Pairs of one style, 20 pt after each: Word has no object-model property for a paragraph's contextual spacing, so the script measures where it puts
    /// the second of a pair: 20 pt further down for a "wide" pair than for a "narrow" one.
    /// </summary>
    private static void RunSameStyleSpace()
    {
        string styles = Defaults + Style("A", "<w:spacing w:after=\"400\"/>") + Style("C", "<w:spacing w:after=\"400\"/><w:contextualSpacing/>");
        (string Style, string? Switches, string Gap)[] pairs = [("A", null, "wide"), ("A", "contextualSpacing+", "narrow"), ("C", null, "narrow"), ("C", "contextualSpacing-", "wide")];
        string path = DocxFormatEditTest.WritePackage("breaks-spacing-v1.docx", styles, string.Concat(pairs.Select(pair => P(pair.Style, "", $"gap {pair.Gap} below") + P(pair.Style, "", "second") + P("", "", "between"))));
        using DocxWindowedDocument document = Open(path);
        for (int i = 0; i < pairs.Length; i++)
            if (pairs[i].Switches is { } switches) document.ApplyParagraphEdit(3 * i, new DocxParagraphSetFormat(3 * i + 1, new DocxParagraphFormat { Switches = switches }));
        string Second(int pair) => document.RenderBlocks(3 * pair + 1, 1)[0].Html;
        for (int i = 0; i < pairs.Length; i++) TestReport.Check(Second(i).Contains("margin-top:-20pt") == (pairs[i].Gap == "narrow"), $"pair {i} drawn {pairs[i].Gap}: {Second(i)}");
        document.SaveEdits();
    }

    private static bool Refuses(DocxParagraphFormat format) { try { format.Validate(); return false; } catch (ArgumentException) { return true; } }

    private static DocxWindowedDocument Open(string path)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        return document;
    }
}
