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
        RunTabsAndBorders();
        RunKeptBorderAttributes();
    }

    /// <summary>What a change of a side's line does not name stays: an art line, w:shadow, w:frame, a theme colour while the colour is the same.</summary>
    private static void RunKeptBorderAttributes()
    {
        const string Top = "<w:top w:val=\"apples\" w:sz=\"10\" w:space=\"5\" w:color=\"auto\" w:shadow=\"1\"/>";
        const string Bottom = "<w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"4472C4\" w:themeColor=\"accent1\" w:themeTint=\"99\" w:frame=\"1\"/>";
        (string Style, string Own, string Borders, string Written)[] cases =
        [
            ("", Top + Bottom, "top+:::9:", Top.Replace("\"5\"", "\"9\"") + Bottom),
            ("", Top + Bottom, "bottom+:double:12:1:4472c4", Top + Bottom.Replace("single", "double").Replace("\"8\"", "\"12\"")),
            ("", Top + Bottom, "bottom+:single:8:1:FF0000", Top + "<w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"FF0000\" w:frame=\"1\"/>"),
            ("", Bottom.Replace("w:bottom", "w:end"), "right+:::2:", Bottom.Replace("w:bottom", "w:right").Replace("w:space=\"1\"", "w:space=\"2\"")),
            ("A", "", "bottom+:::3:", Bottom.Replace("w:space=\"1\"", "w:space=\"3\"")),
            ("A", Bottom.Replace("w:space=\"1\"", "w:space=\"3\""), "bottom+:::1:", ""),
            ("", Top, "top+", "<w:top w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"auto\"/>"),
            ("", "", "top+:::6:", "<w:top w:val=\"single\" w:sz=\"4\" w:space=\"6\" w:color=\"auto\"/>"),
        ];
        string path = DocxFormatEditTest.WritePackage("breaks-borders-kept-v1.docx", Defaults + Style("A", $"<w:pBdr>{Bottom}</w:pBdr>"),
            string.Concat(cases.Select(c => P(c.Style, c.Own.Length == 0 ? "" : $"<w:pBdr>{c.Own}</w:pBdr>", "lines"))) + "<w:p/>");
        using DocxWindowedDocument document = Open(path);
        for (int i = 0; i < cases.Length; i++)
        {
            var format = new DocxParagraphFormat { Borders = cases[i].Borders };
            format.Validate();
            document.ApplyParagraphEdit(i, new DocxParagraphSetFormat(i, format));
            string written = Regex.Match(document.BlockXml(i), "<w:pBdr>(.*?)</w:pBdr>").Groups[1].Value;
            TestReport.Check(written == cases[i].Written, $"[{cases[i].Borders}] keeps the rest of the line: {written}");
        }
        document.SaveEdits();
    }

    /// <summary>Tab stops and border lines: each paragraph's text names what it has at the end (scripts/word-breaks-check.ps1 asks Word).</summary>
    private static void RunTabsAndBorders()
    {
        TestReport.Step("Docx paragraph formatting: tab stops and border lines");
        var both = new DocxParagraphFormat { Tabs = "-300:left:none,1440:decimal:dot", Borders = "top+:double:12:4:FF0000,left-" };
        both.Validate();
        TestReport.Check(DocxParagraphFormat.Decode(both.Encode()) == both, "the journal's encoding round-trips");
        foreach (var wrong in new DocxParagraphFormat[] { new() { Tabs = "720" }, new() { Tabs = "720:clear:none" }, new() { Tabs = "31681:left:none" }, new() { Tabs = "720:left:none,720:right:none" }, new() { Tabs = "720:left:x\"" },
            new() { Tabs = string.Join(",", Enumerable.Range(1, 65).Select(i => $"{i * 100}:left:none")) }, new() { Borders = "top+:custom:4:1:auto" }, new() { Borders = "top+:single:97:1:auto" }, new() { Borders = "top+:single:4:32:auto" }, new() { Borders = "top+:single:4:1:red" }, new() { Borders = "bar+" } })
            TestReport.Check(Refuses(wrong), $"refused: [{wrong.Tabs}] [{wrong.Borders}]");
        const string Line = "<w:{0} w:val=\"{1}\" w:sz=\"{2}\" w:space=\"{3}\" w:color=\"{4}\"/>";
        string Side(string name, string val = "single", int size = 4, int space = 1, string color = "auto") => string.Format(System.Globalization.CultureInfo.InvariantCulture, Line, name, val, size, space, color);
        string styles = Defaults + Style("T", "<w:tabs><w:tab w:val=\"left\" w:pos=\"720\"/><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"5000\"/></w:tabs>")
            + Style("T2", "<w:tabs><w:tab w:val=\"clear\" w:pos=\"720\"/><w:tab w:val=\"center\" w:pos=\"2000\"/></w:tabs>").Replace("w:basedOn w:val=\"Normal\"", "w:basedOn w:val=\"T\"")
            + Style("B", $"<w:pBdr>{Side("top")}{Side("bottom", "double", 6)}</w:pBdr>")
            + Style("TK", $"<w:pBdr>{Side("bottom")}</w:pBdr><w:tabs><w:tab w:val=\"left\" w:pos=\"900\"/></w:tabs>", "table");
        // style, own properties, tabs, borders, what is written, what the paragraph has then
        (string Style, string Own, string? Tabs, string? Borders, string Written, string Has)[] cases =
        [
            ("", "", "1440:left:none,2880:center:dot,4320:right:hyphen,5760:decimal:underscore,6480:bar:none", null,
                "<w:tabs><w:tab w:val=\"left\" w:pos=\"1440\"/><w:tab w:val=\"center\" w:leader=\"dot\" w:pos=\"2880\"/><w:tab w:val=\"right\" w:leader=\"hyphen\" w:pos=\"4320\"/><w:tab w:val=\"decimal\" w:leader=\"underscore\" w:pos=\"5760\"/><w:tab w:val=\"bar\" w:pos=\"6480\"/></w:tabs>",
                "1440:left:none 2880:center:dot 4320:right:hyphen 5760:decimal:underscore 6480:bar:none"),
            ("", "<w:tabs><w:tab w:val=\"left\" w:pos=\"300\"/></w:tabs>", "", null, "", ""),
            ("T", "", "720:left:none,5000:right:dot", null, "", "720:left:none 5000:right:dot"),
            ("T", "", "5000:right:none,6000:left:none", null, "<w:tabs><w:tab w:val=\"clear\" w:pos=\"720\"/><w:tab w:val=\"right\" w:pos=\"5000\"/><w:tab w:val=\"left\" w:pos=\"6000\"/></w:tabs>", "5000:right:none 6000:left:none"),
            ("T2", "", "720:left:none", null, "<w:tabs><w:tab w:val=\"left\" w:pos=\"720\"/><w:tab w:val=\"clear\" w:pos=\"2000\"/><w:tab w:val=\"clear\" w:pos=\"5000\"/></w:tabs>", "720:left:none"),
            ("", "", null, "top+:double:6:1:FF0000,bottom+:dotted:12:4:auto,left+", $"<w:pBdr>{Side("top", "double", 6, 1, "FF0000")}{Side("left")}{Side("bottom", "dotted", 12, 4)}</w:pBdr>",
                "top:double:6:1:FF0000 bottom:dotted:12:4:auto left:single:4:1:auto"),
            ("B", "", null, "none", $"<w:pBdr>{Side("top", "none", 0, 0)}{Side("bottom", "none", 0, 0)}</w:pBdr>", ""),
            ("B", $"<w:pBdr>{Side("top", "none", 0, 0)}</w:pBdr>", null, "top+", "", "top:single:4:1:auto bottom:double:6:1:auto"),
            ("B", "", null, "bottom-,right+:single:8:4:0000FF", $"<w:pBdr>{Side("bottom", "none", 0, 0)}{Side("right", "single", 8, 4, "0000FF")}</w:pBdr>", "top:single:4:1:auto right:single:8:4:0000FF"),
        ];
        const string Table = "<w:tbl><w:tblPr><w:tblStyle w:val=\"TK\"/><w:tblW w:w=\"8000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"8000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"8000\" w:type=\"dxa\"/></w:tcPr>";
        string body = string.Concat(cases.Select(c => P(c.Style, c.Own, $"lines [{c.Has}]") + P("", "", "between"))) + Table + P("", "", "lines [1800:left:none]") + "</w:tc></w:tr></w:tbl><w:p/>";
        string path = DocxFormatEditTest.WritePackage("breaks-tabs-v1.docx", styles, body);
        string Has(DocxWindowedDocument document, int block) => string.Join(" ", document.ParagraphLooks(block).TabStops.Concat(document.ParagraphLooks(block).BorderLines));
        int table = 2 * cases.Length;
        using (DocxWindowedDocument document = Open(path))
        {
            string[] before = Enumerable.Range(0, table + 1).Select(document.BlockXml).ToArray();
            for (int i = 0; i < cases.Length; i++)
            {
                document.ApplyParagraphEdit(2 * i, new DocxParagraphSetFormat(2 * i, new DocxParagraphFormat { Tabs = cases[i].Tabs, Borders = cases[i].Borders }));
                string written = Regex.Replace(Regex.Match(document.BlockXml(2 * i), "<w:pPr>(.*?)</w:pPr>").Groups[1].Value, "<w:pStyle [^>]*>", "");
                TestReport.Check(written == cases[i].Written && Has(document, 2 * i) == cases[i].Has, $"case {i}: {written}; has {Has(document, 2 * i)}");
            }
            TestReport.Check(Has(document, table) == "900:left:none bottom:single:4:1:auto", "a cell shows its table style's: " + Has(document, table));
            document.ApplyParagraphEdit(table, new DocxParagraphSetFormat(table, new DocxParagraphFormat { Tabs = "1800:left:none", Borders = "bottom-" }));
            TestReport.Check(Has(document, table) == "1800:left:none" && document.BlockXml(table).Contains("<w:tab w:val=\"clear\" w:pos=\"900\"/>"), "set in a cell: " + document.BlockXml(table));
            TestReport.Check(document.ParagraphLooks(0).DefaultTabStop == 720, "the default tab distance");
            while (document.CanUndo) document.Undo();
            TestReport.Check(before.SequenceEqual(Enumerable.Range(0, table + 1).Select(document.BlockXml)), "undone: the bytes as they were");
            while (document.CanRedo) document.Redo();
            TestReport.Check(document.RenderBlocks(10, 1)[0].Html.Contains("border-top:0.75pt double"), "drawn: " + document.RenderBlocks(10, 1)[0].Html);
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = Open(path))
            TestReport.Check(cases.Select((c, i) => Has(document, 2 * i) == c.Has).All(same => same), "saved and read back");
    }

    /// <summary>
    /// Pairs of one style, 20 pt after each: Word has no object-model property for a paragraph's contextual spacing, so the script measures where it puts
    /// the second of a pair: 20 pt further down for a "wide" pair than for a "narrow" one.
    /// </summary>
    private static void RunSameStyleSpace()
    {
        string styles = Defaults + Style("A", "<w:spacing w:after=\"400\"/>") + Style("C", "<w:spacing w:after=\"400\"/><w:contextualSpacing/>");
        (string Style, string? Switches, string Gap)[] pairs = [("A", null, "wide"), ("A", "contextualSpacing+", "narrow"), ("C", null, "narrow"), ("C", "contextualSpacing-", "wide")];
        string path = DocxFormatEditTest.WritePackage("breaks-spacing-v1.docx", styles, string.Concat(pairs.Select(pair => P(pair.Style, "", $"gap {pair.Gap} below") + P(pair.Style, "", "second") + P("", "", "between")))
            + string.Concat(new[] { "first", "second" }.Select(which => P("A", "", $"gap {which} alone below") + P("A", "", "second") + P("", "", "between"))));
        using DocxWindowedDocument document = Open(path);
        for (int i = 0; i < pairs.Length; i++)
            if (pairs[i].Switches is { } switches) document.ApplyParagraphEdit(3 * i, new DocxParagraphSetFormat(3 * i + 1, new DocxParagraphFormat { Switches = switches }));
        string Second(int pair) => document.RenderBlocks(3 * pair + 1, 1)[0].Html;
        for (int i = 0; i < pairs.Length; i++) TestReport.Check(Second(i).Contains("margin-top:-20pt") == (pairs[i].Gap == "narrow"), $"pair {i} drawn {pairs[i].Gap}: {Second(i)}");
        // on one paragraph of a pair: what Word does with it is measured, not known before
        for (int alone = 0; alone < 2; alone++)
            document.ApplyParagraphEdit(3 * pairs.Length + 3 * alone + alone, new DocxParagraphSetFormat(3 * pairs.Length + 3 * alone + alone, new DocxParagraphFormat { Switches = "contextualSpacing+" }));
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
