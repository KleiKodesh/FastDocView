using FastDocView.Docx;
using FastDocView.DocxHtml;

namespace FastDocView.Tests;

/// <summary>
/// Home > Paragraph (<see cref="DocxParagraphSetFormat"/>, <see cref="DocxParagraphSort"/>): w:jc, w:bidi, w:ind, w:spacing, w:shd,
/// w:pBdr and lists (w:numPr + numbering.xml) in CT_PPrBase order, one undo step, journal replay, save + reopen, the look read back.
/// </summary>
public static class DocxParagraphFormatEditTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("Docx paragraph formatting: alignment, direction, indents, spacing, shading, borders, lists, sort");
        RunXmlChecks();
        RunCharacterUnitIndentChecks();
        RunIndentStepChecks();
        RunToggleChecks();
        RunDocumentChecks();
    }

    private static void RunXmlChecks()
    {
        var context = new TestContext();
        string p = $"<w:p {W}><w:pPr><w:pStyle w:val=\"x\"/><w:jc w:val=\"center\"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>";
        string all = DocxParagraphPropertyXml.Apply(p, new DocxParagraphFormat
        {
            Alignment = "both", RightToLeft = true, IndentStart = 720, FirstLine = -360, SpaceBefore = 240, SpaceAfter = 0, Line = 360, LineRule = "auto",
            Shading = "ffff00", Borders = "bottom+,top+", List = "bullet:•",
        }, context);
        TestReport.Check(all.Contains("<w:pPr><w:pStyle w:val=\"x\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"7\"/></w:numPr><w:pBdr><w:top ")
                         && all.Contains("</w:pBdr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFF00\"/><w:bidi/><w:spacing w:before=\"240\" w:after=\"0\" w:line=\"360\" w:lineRule=\"auto\"/>")
                         && all.Contains("<w:jc w:val=\"both\"/><w:rPr><w:b/></w:rPr></w:pPr>") && all.Contains("<w:bottom "), "every property in CT_PPrBase order: " + all);
        TestReport.Check(all.Contains("<w:ind w:left=\"720\"/>"), "a list put on where its level's number stands: the level's place, written so the text finds its own again");
        string removed = DocxParagraphPropertyXml.Apply(all, new DocxParagraphFormat { Alignment = "", Shading = "", Borders = "none", List = "none", RightToLeft = false }, context);
        TestReport.Check(removed == $"<w:p {W}><w:pPr><w:pStyle w:val=\"x\"/><w:spacing w:before=\"240\" w:after=\"0\" w:line=\"360\" w:lineRule=\"auto\"/><w:ind w:left=\"360\"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>",
                         "each removed again: " + removed);
        string bare = $"<w:p {W}><w:r><w:t>a</w:t></w:r></w:p>";
        string indented = DocxParagraphPropertyXml.Apply(bare, new DocxParagraphFormat { IndentSteps = 1 }, context);
        TestReport.Check(indented.Contains("<w:pPr><w:ind w:left=\"720\"/></w:pPr>"), "Increase Indent: the next 720-twip stop");
        indented = DocxParagraphPropertyXml.Apply(DocxParagraphPropertyXml.Apply(indented, new DocxParagraphFormat { IndentSteps = 1 }, context), new DocxParagraphFormat { IndentSteps = -1 }, context);
        TestReport.Check(indented.Contains("<w:ind w:left=\"720\"/>"), "Increase then Decrease: back one stop");
        string odd = DocxParagraphPropertyXml.Apply($"<w:p {W}><w:pPr><w:ind w:start=\"1000\" w:firstLine=\"100\"/></w:pPr></w:p>", new DocxParagraphFormat { IndentSteps = -1 }, context);
        TestReport.Check(odd.Contains("<w:ind w:firstLine=\"100\" w:left=\"720\"/>"), "Decrease from 1000: the stop below (720), w:start written as w:left: " + odd);
        string listed = $"<w:p {W}><w:pPr><w:numPr><w:ilvl w:val=\"1\"/><w:numId w:val=\"3\"/></w:numPr></w:pPr></w:p>";
        TestReport.Check(DocxParagraphPropertyXml.Apply(listed, new DocxParagraphFormat { IndentSteps = 1 }, context).Contains("<w:ilvl w:val=\"2\"/><w:numId w:val=\"3\"/>"),
                         "Increase Indent on a list item: one level down");
        TestReport.Check(DocxParagraphPropertyXml.Apply($"<w:p {W}/>", new DocxParagraphFormat { Alignment = "center" }, context) == $"<w:p {W}><w:pPr><w:jc w:val=\"center\"/></w:pPr></w:p>",
                         "a self-closed paragraph gets its pPr");
        string late = $"<w:p {W}><w:bookmarkStart w:id=\"1\" w:name=\"b\"/><w:pPr><w:jc w:val=\"left\"/></w:pPr></w:p>";
        TestReport.Check(DocxParagraphPropertyXml.Head(late) is null, "a w:pPr after another child: no head memo (the whole paragraph formatted, one pPr kept)");
        var format = new DocxParagraphFormat { Alignment = "right", Line = 276, LineRule = "auto", List = "number:hebrew1:%1.", Borders = "left+,between-" };
        TestReport.Check(DocxParagraphFormat.Decode(format.Encode()) == format, "the journal's encoding round-trips");
        TestReport.Check(DocxParagraphLists.Levels("number:hebrew2:%1.")[0] == ("hebrew2", "%1.") && DocxParagraphLists.Levels("multilevel:decimal")[2] == ("decimal", "%1.%2.%3."),
                         "the libraries' levels");
        bool refused = false;
        try { new DocxParagraphFormat { Alignment = "middle" }.Validate(); } catch (ArgumentException) { refused = true; }
        TestReport.Check(refused, "an alignment ST_Jc lacks is refused");
    }

    private sealed class TestContext : IDocxParagraphFormatContext
    {
        private static readonly System.Xml.Linq.XElement Level = System.Xml.Linq.XElement.Parse($"<w:ind {W} w:left=\"720\" w:hanging=\"360\"/>");
        public bool IsRightToLeft(string? styleId) => false;
        public IReadOnlyList<System.Xml.Linq.XElement> StyleIndents(string? styleId) => [];
        public IReadOnlyList<System.Xml.Linq.XElement> IndentsElsewhere => [];
        public int IndentsUnderStyleList(string? styleId) => 0;
        public System.Xml.Linq.XElement? LevelIndent(string? styleId, int numId, int level) => numId > 0 ? Level : null;
        public int CharacterUnit(string? styleId) => 240;
        public (bool IsList, int NumId, int Level) ListOf(string? styleId, int numId, int level) => numId > 0 ? (true, numId, Math.Max(0, level)) : (false, 0, 0);
        public int ListNumId => 7;
        public string? StyleWithList(string? styleId, bool isListed) => styleId;
        public int IndentMove(DocxParagraphIndents first, int steps) => DocxParagraphIndents.Step(first.Position, steps > 0, 720, []);
    }

    /// <summary>
    /// Indents set over w:ind's character units (leftChars, firstLineChars...), the paragraph's own and inherited (a style's, a table
    /// style's, w:pPrDefault's): the units go or are turned off, as they win over the twips in Word. Each paragraph's text names the
    /// indents wanted, which real Word must give (scripts/word-indent-check.ps1 on the three files). Every edit is made as the page
    /// sends it, with its places in the paragraph.
    /// </summary>
    private static void RunCharacterUnitIndentChecks()
    {
        DocxParagraphFormat Start(int value) => new() { IndentStart = value };
        DocxParagraphFormat End(int value) => new() { IndentEnd = value };
        DocxParagraphFormat First(int value) => new() { FirstLine = value };
        DocxParagraphFormat Steps(int value) => new() { IndentSteps = value };
        var numbered = new DocxParagraphFormat { List = "number:decimal:%1." };
        // style (rtl: a right-to-left paragraph), own w:ind, the edit, the w:ind written, then left / right / first line wanted in twips
        DocxParagraphFormat all = new() { IndentStart = 2000, IndentEnd = 1000, FirstLine = 300 };
        CheckIndents("indent-chars-v1.docx", "", null,
        [
            ("", "leftChars=300 left=720", Start(2000), "left=2000", 2000, 0, 0), ("", "startChars=300 start=720", Start(2000), "left=2000", 2000, 0, 0),
            ("rtl", "leftChars=300 left=720", Start(2000), "left=2000", 2000, 0, 0), ("rtl", "endChars=300 end=720", End(2000), "right=2000", 0, 2000, 0),
            ("", "rightChars=300 right=720", End(2000), "right=2000", 0, 2000, 0), ("", "firstLineChars=200 firstLine=480", First(600), "firstLine=600", 0, 0, 600),
            ("", "firstLineChars=200 firstLine=480", First(0), "firstLine=0", 0, 0, 0), ("", "left=480 hangingChars=200 hanging=480", First(-600), "left=480 hanging=600", 480, 0, -600),
            ("", "left=480 hangingChars=200 hanging=480", Start(2000), "left=2000 hanging=480", 2000, 0, -480), ("", "hangingChars=200", Start(2000), "left=2000 hanging=480", 2000, 0, -480),
            ("", "hangingChars=200", First(300), "left=480 firstLine=300", 480, 0, 300),
            ("", "leftChars=300 left=1200 hangingChars=200 hanging=480", First(600), "left=1200 firstLine=600", 1200, 0, 600),
            ("", "leftChars=300 left=720", First(-600), "left=720 hanging=600", 720, 0, -600), ("", "leftChars=300 left=720", First(600), "leftChars=300 left=720 firstLine=600", 720, 0, 600),
            ("", "leftChars=300 left=720 firstLineChars=200 firstLine=480", Start(2000), "left=2000 firstLineChars=200 firstLine=480", 2000, 0, 480),
            ("", "leftChars=300 left=720 rightChars=300 right=720", Start(2000), "left=2000 rightChars=300 right=720", 2000, 720, 0),
            ("SL", "", Start(2000), "left=2000 leftChars=0", 2000, 0, 0), ("SL", "leftChars=0 left=100", Start(2000), "leftChars=0 left=2000", 2000, 0, 0), ("SR", "", End(2000), "right=2000 rightChars=0", 0, 2000, 0),
            ("SL", "", First(-600), "left=720 leftChars=0 hanging=600", 720, 0, -600), ("SF", "", First(600), "firstLine=600 firstLineChars=0", 0, 0, 600), ("SF", "", First(-600), "hanging=600 hangingChars=0", 0, 0, -600),
            ("SH", "", First(600), "firstLine=600 firstLineChars=0", 480, 0, 600), ("SH", "", Start(2000), "left=2000 hanging=480 hangingChars=0", 2000, 0, -480),
            ("", "leftChars=300 left=720", Steps(1), "left=1440", 1440, 0, 0), ("", "leftChars=300 left=720", Steps(-1), "left=0", 0, 0, 0), ("SL", "", Steps(1), "left=1440 leftChars=0", 1440, 0, 0),
            ("SL", "", Steps(-1), "left=0 leftChars=0", 0, 0, 0), ("SP", "", Steps(-1), "left=0", 0, 0, 0), ("", "", Steps(-1), "", 0, 0, 0),
            ("", "leftChars=300", Steps(1), "left=1440", 1440, 0, 0), ("", "left=1000", Steps(1), "left=1440", 1440, 0, 0), ("", "left=1000", Steps(-1), "left=720", 720, 0, 0),
            ("", "left=1000 hanging=400", Steps(1), "left=1120 hanging=400", 1120, 0, -400), ("", "left=1000 hanging=400", Steps(-1), "left=400 hanging=400", 400, 0, -400),
            ("", "left=480 hangingChars=200 hanging=480", Steps(1), "left=1200 hanging=480", 1200, 0, -480), ("rtl", "left=1000", Steps(1), "left=1440", 1440, 0, 0), ("", "left=-300", Steps(1), "left=720", 720, 0, 0),
            // a list put on: the number where the text began
            ("", "leftChars=300 left=720 firstLineChars=200 firstLine=480", numbered, "left=1560", 1560, 0, -360), ("SL", "", numbered, "left=1080 leftChars=0", 1080, 0, -360), ("SF", "", numbered, "left=840 hangingChars=0", 840, 0, -360),
            ("", "leftChars=300 left=720", numbered, "left=1080", 1080, 0, -360), ("", "left=1000 firstLine=400", numbered, "left=1760", 1760, 0, -360), ("", "left=1000 hanging=400", numbered, "left=960", 960, 0, -360),
            ("", "left=360", numbered, "left=720", 720, 0, -360), ("", "", numbered, "", 720, 0, -360), ("", "left=480 hangingChars=200 hanging=480", numbered, "", 720, 0, -360), ("SM", "", numbered, "left=1560", 1560, 720, -360),
            ("SL", "leftChars=0 left=100", numbered, "left=460 leftChars=0", 460, 0, -360), ("SL", "leftChars=0 left=0", numbered, "leftChars=0 hanging=360", 720, 0, -360), ("SP", "left=0", numbered, "hanging=360", 720, 0, -360),
            // units over another layer's twips: those twips count no more
            ("SM", "hangingChars=200", Start(2000), "left=2000 hanging=480", 2000, 720, -480), ("SM", "leftChars=500", First(-600), "left=1200 hanging=600", 1200, 720, -600),
            ("SM", "hangingChars=200", First(600), "left=480 firstLine=600", 480, 720, 600), ("SM", "leftChars=500 hangingChars=200", Start(2000), "left=2000 hanging=480", 2000, 720, -480),
            // text of another size: the start indent counts in the default style's, the first line in the paragraph's
            ("S16", "hangingChars=200", Start(2000), "left=2000 hanging=640", 2000, 0, -640), ("S16", "leftChars=300", First(-600), "left=720 hanging=600", 720, 0, -600),
            // the dialog's three in one edit
            ("", "leftChars=300 left=720 rightChars=300 right=720 hangingChars=200 hanging=480", all, "left=2000 right=1000 firstLine=300", 2000, 1000, 300),
            ("SL", "", all, "left=2000 leftChars=0 right=1000 firstLine=300", 2000, 1000, 300),
        ]);
        CheckIndents("indent-chars-default-v1.docx", "leftChars=300 left=720", null,
        [
            ("", "", Start(2000), "left=2000 leftChars=0", 2000, 0, 0), ("", "leftChars=0 left=100", Start(2000), "left=2000 leftChars=0", 2000, 0, 0), ("SM", "", Start(2000), "left=2000 leftChars=0", 2000, 720, 480),
            ("", "leftChars=0 left=100", First(-600), "left=100 leftChars=0 hanging=600", 100, 0, -600), ("", "", Steps(1), "left=1440 leftChars=0", 1440, 0, 0), ("", "", numbered, "left=1080 leftChars=0", 1080, 0, -360),
        ]);
        foreach (string style in new[] { "TL", "TR" })
            CheckIndents($"indent-chars-table-{style}-v1.docx", "", style,
            [
                ("", "", Start(2000), "left=2000 leftChars=0", 2000, 0, 0), ("", "leftChars=0 left=100", Start(2000), "left=2000 leftChars=0", 2000, 0, 0), ("", "leftChars=0 left=100", Steps(1), "left=720 leftChars=0", 720, 0, 0),
                ("", "", First(-600), "left=720 leftChars=0 hanging=600", 720, 0, -600), ("", "", Steps(1), "left=1440 leftChars=0", 1440, 0, 0), ("SM", "", Start(2000), "left=2000 leftChars=0", 2000, 720, 480),
            ]);

        RunTablePartChecks();
        // a list level's own units: turned off under a direct indent, kept when the list is put on
        System.Xml.Linq.XElement Element(string attributes) => System.Xml.Linq.XElement.Parse(Ind(attributes).Replace("<w:ind", $"<w:ind {W}"));
        System.Xml.Linq.XElement level = Element("leftChars=300 left=1080 hanging=360"), ofStyle = Element("leftChars=200 left=480 firstLineChars=200");
        string Text(Dictionary<string, string?> changes) => string.Join(" ", changes.Where(c => c.Value is not null).Select(c => $"{c.Key}={c.Value}"));
        string direct = Text(DocxParagraphIndents.Of(null, "w:", [level], 240, 240).Changes(2000, null, null)), put = Text(DocxParagraphIndents.Of(null, "w:", [ofStyle], 240, 240).ListOnChanges(level));
        TestReport.Check(direct == "left=2000 leftChars=0", "over a list level in character units: " + direct);
        TestReport.Check(put == "left=1320 leftChars=0 hangingChars=0", "a list in character units put on: its number where the text began: " + put);
    }

    /// <summary>
    /// Table style parts by row (style TB: the first row indents in character units, the last in twips): an edit works from the indent the
    /// cell shows, a part of another row, a nested table or the table around does not count. The files have no w:cnfStyle: Word needs
    /// the one we write (scripts/word-indent-check.ps1 opens them), also on rows an edit brings to the first place.
    /// </summary>
    private static void RunTablePartChecks()
    {
        string Part(string type, string ind) => $"<w:tblStylePr w:type=\"{type}\"><w:pPr>{Ind(ind)}</w:pPr></w:tblStylePr>";
        string TableStyle(string id, string parts) => $"<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"{id}\"><w:name w:val=\"{id}\"/>{parts}</w:style>";
        string styles = "<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + TableStyle("TB", Part("firstRow", "leftChars=300 left=720") + Part("lastRow", "left=1500")) + TableStyle("TC", Part("firstCol", "leftChars=300 left=720")) + TableStyle("TH", Part("band1Horz", "leftChars=300 left=720"));
        string P(string ind, int left, int first = 0) => $"<w:p><w:pPr>{Ind(ind)}</w:pPr><w:r><w:t>left {left} right 0 first {first}</w:t></w:r></w:p>";
        string Cell(string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc>";
        string Table(string? style, string look, params string[] rows) => $"<w:tbl><w:tblPr>{(style is null ? "" : $"<w:tblStyle w:val=\"{style}\"/>")}<w:tblW w:w=\"8000\" w:type=\"dxa\"/><w:tblLook w:val=\"{look}\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid>{string.Concat(rows.Select(row => $"<w:tr>{row}</w:tr>"))}</w:tbl>";
        string Merged(string merge, string content) => Cell(content).Replace("</w:tcPr>", merge + "</w:tcPr>");
        const string FirstRow = "<w:trPr><w:cnfStyle w:val=\"100000000000\"/></w:trPr>";
        const string Rows = "0660", Column = "0680";      // first and last row; first column; no bands
        string body = Table("TB", Rows, Cell(P("", 1440)) + Cell(Table(null, "0600", Cell(P("", 720))) + P("", 1320, -600)), Cell(P("", 720)) + Cell(P("", 0, -600)), Cell(P("", 2160)) + Cell(P("", 1500))) + "<w:p/>"
            + Table("TB", Rows, Cell(P("leftChars=0 left=100", 100)), Cell(P("", 1500))) + "<w:p/>"
            + Table("TB", Rows, Cell(P("", 720)), Cell(P("leftChars=0 left=200", 200)), Cell(P("", 1500))) + "<w:p/>"
            + Table("TC", Column, Cell(P("", 1440)) + Cell(P("", 720))) + "<w:p/>"
            + Table("TB", Rows, Cell(P("", 1440)), Cell(P("", 1500))) + "<w:p/>"
            // cells without w:tcPr (CT_Tc: it may be left out)
            + Table("TC", Column, $"<w:tc>{P("", 1440)}</w:tc><w:tc>{P("", 0)}</w:tc>") + "<w:p/>"
            + Table("TB", Rows, Merged("<w:vMerge w:val=\"restart\"/>", P("", 1440)) + Cell(P("", 0)), Merged("<w:vMerge/>", "<w:p/>") + Cell(P("", 0)), Cell(P("", 1500)) + Cell(P("", 1500))) + "<w:p/>"
            // the first row and bands asked for, a style with no part for the first row: Word names the row first all the same
            + Table("TH", "0420", Cell(P("", 1000)), Cell("<w:p/>")).Replace("<w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr><w:p><w:pPr>", $"<w:tr>{FirstRow}<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr><w:p><w:pPr>") + "<w:p/>";
        string path = DocxFormatEditTest.WritePackage("indent-chars-rows-v1.docx", styles, body);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string[] Tables() => Enumerable.Range(0, 8).Select(table => document.BlockXml(2 * table)).ToArray();
        string[] before = Tables();
        void Edit(int block, string text, int occurrence, DocxParagraphFormat format)
        {
            int at = -1;
            for (int i = 0; i <= occurrence; i++) at = document.ParagraphText(block).IndexOf(text, at + 1, StringComparison.Ordinal);
            document.ApplyParagraphEdit(block, new DocxParagraphSetFormat(block, format, at, at));
        }
        string Indents(int block) => string.Join(" ; ", System.Text.RegularExpressions.Regex.Matches(document.BlockXml(block), "<w:pPr>(.*?)</w:pPr>").Cast<System.Text.RegularExpressions.Match>()
            .Select(m => System.Text.RegularExpressions.Regex.Replace(m.Groups[1].Value, "<w:ind |/>|w:|\"", "")));
        var more = new DocxParagraphFormat { IndentSteps = 1 };
        var hang = new DocxParagraphFormat { FirstLine = -600 };
        Edit(0, "left 1440", 0, more); Edit(0, "left 720", 0, more); Edit(0, "left 1320", 0, new DocxParagraphFormat { IndentStart = 1320, FirstLine = -600 });
        Edit(0, "left 720", 1, more); Edit(0, "left 0", 0, hang); Edit(0, "left 2160", 0, more);
        string got = Indents(0);
        TestReport.Check(got == "left=1440 leftChars=0 ; left=720 ; left=1320 leftChars=0 hanging=600 ; left=720 leftChars=0 ; hanging=600 ; left=2160 leftChars=0 ; ", "a table style's parts by row: each cell from the indent it shows: " + got);
        static int Marks(string xml) => System.Text.RegularExpressions.Regex.Matches(xml, "cnfStyle").Count;
        TestReport.Check(Marks(document.BlockXml(0)) == 1 && document.BlockXml(0).Contains("<w:tr><w:trPr><w:cnfStyle w:val=\"100000000000\"/></w:trPr>"), "the first row names its part for Word, the others and the nested table do not");

        document.ApplyParagraphEdit(2, new DocxTableEdit(0, 0, DocxTableCommand.InsertRowsAbove));
        document.ApplyParagraphEdit(2, new DocxParagraphReplaceText(0, 0, "left 100 right 0 first 0"));
        TestReport.Check(document.BlockXml(2).Contains("<w:tr><w:trPr><w:cnfStyle w:val=\"100000000000\"/></w:trPr>"), "a row put above the first names the part: " + document.BlockXml(2));
        // a row that carried the first row's mark and is one no more: the mark goes with the part (file indent-chars-rows-v1.docx: Word opens it)
        document.ApplyParagraphEdit(8, new DocxParagraphSetFormat(8, more, 0, 0));
        string first = document.BlockXml(8);
        document.ApplyParagraphEdit(8, new DocxTableEdit(0, 0, DocxTableCommand.InsertRowsAbove));
        document.ApplyParagraphEdit(8, new DocxParagraphReplaceText(0, 0, "left 1440 right 0 first 0"));
        TestReport.Check(Marks(first) == 1 && Marks(document.BlockXml(8)) == 1 && document.BlockXml(8).IndexOf("cnfStyle", StringComparison.Ordinal) < document.BlockXml(8).IndexOf("</w:tr>", StringComparison.Ordinal),
                         "the first row's mark goes to the row put above it: " + document.BlockXml(8));
        document.ApplyParagraphEdit(8, new DocxParagraphSetFormat(8, new DocxParagraphFormat { Alignment = "center" }));
        TestReport.Check(Marks(document.BlockXml(8)) == 1, "an alignment writes no marks");
        document.ApplyParagraphEdit(4, new DocxTableEdit(0, 0, DocxTableCommand.DeleteRows));
        TestReport.Check(Indents(4) == "leftChars=0 left=200 ; " && document.BlockXml(4).Contains("<w:tr><w:trPr><w:cnfStyle w:val=\"100000000000\"/></w:trPr>"), "the row that comes to the first place too: " + document.BlockXml(4));
        Edit(6, "left 1440", 0, more); Edit(6, "left 720", 0, more);
        got = Indents(6);
        TestReport.Check(got == "left=1440 leftChars=0 ; left=720 leftChars=0" && Marks(document.BlockXml(6)) == 1 && document.BlockXml(6).Contains("<w:tcPr><w:cnfStyle w:val=\"001000000000\"/><w:tcW"), "a first column's part is named on its cell: " + document.BlockXml(6));

        Edit(10, "left 1440", 0, more);
        TestReport.Check(document.BlockXml(10).Contains("<w:tc><w:tcPr><w:cnfStyle w:val=\"001000000000\"/></w:tcPr><w:p><w:pPr><w:ind w:left=\"1440\" w:leftChars=\"0\"/>"), "a cell without w:tcPr takes one before its paragraph: " + document.BlockXml(10));
        Edit(12, "left 1440", 0, more);
        string merged = document.BlockXml(12);
        document.ApplyParagraphEdit(12, new DocxTableEdit(0, 0, DocxTableCommand.InsertRowsAbove));
        string under = document.BlockXml(12);
        document.ApplyParagraphEdit(12, new DocxTableEdit(0, 0, DocxTableCommand.DeleteRows));
        TestReport.Check(Marks(merged) == 1 && Marks(under) == 1 && under.IndexOf("cnfStyle", StringComparison.Ordinal) < under.IndexOf("</w:tr>", StringComparison.Ordinal)
                         && under.Contains("<w:vMerge w:val=\"restart\"/>") && document.BlockXml(12) == merged, "a row put above merged rows and deleted again: the mark goes with the first row: " + under);
        document.ApplyParagraphEdit(12, new DocxTableEdit(0, 0, DocxTableCommand.InsertRowsAbove));
        document.ApplyParagraphEdit(12, new DocxParagraphReplaceText(0, 0, "left 1440 right 0 first 0"));
        Edit(14, "left 1000", 0, new DocxParagraphFormat { IndentStart = 1000 });
        TestReport.Check(document.BlockXml(14).Contains(FirstRow) && Marks(document.BlockXml(14)) == 1 && Indents(14) == "left=1000 leftChars=0", "Word's own first row mark stays on a row the page counts as a band: " + document.BlockXml(14));
        string[] after = Tables();
        while (document.CanUndo) document.Undo();
        TestReport.Check(before.SequenceEqual(Tables()), "undone: the tables' bytes as they were");
        while (document.CanRedo) document.Redo();
        TestReport.Check(after.SequenceEqual(Tables()), "redone");
        document.SaveEdits();

        // the page draws each cell by the same parts (DocxBlockHtmlRenderer): twelve parts, each with an indent of its own, over tables of all looks
        string[] types = DocxTableConditionOrder.Layers.Select(layer => layer.type).ToArray();
        string parts = string.Concat(types.Select((type, i) => Part(type, $"left={100 * (i + 1)}")));
        string looks = string.Concat(new[] { "0000", "0020", "0060", "00A0", "01E0", "04A0", "0200", "0600", "07E0" }.Select(look => Table("TA", look, Enumerable.Range(0, 4).Select(_ => string.Concat(Enumerable.Repeat(Cell(P("", 0)), 4))).ToArray())
            .Replace("<w:tr>", "<w:tr><w:trPr><w:gridBefore w:val=\"1\"/></w:trPr>") + "<w:p/>"));
        string all = DocxFormatEditTest.WritePackage("indent-chars-parts-v1.docx", "<w:docDefaults/>" + TableStyle("TA", parts), looks);
        using DocxWindowedDocument drawn = DocxWindowedDocument.Open(all, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        drawn.ScanAhead(int.MaxValue);
        var cascade = new DocxStyleCascade(System.Xml.Linq.XDocument.Parse($"<w:styles {W}>{TableStyle("TA", parts)}</w:styles>"));
        for (int block = 0; block < 18; block += 2)
        {
            DocxTableText text = DocxTableText.Read(drawn.BlockXml(block));
            var conditions = new DocxTableCellConditions(text, text.Root, cascade);
            string wanted = string.Join(" ", text.Paragraphs.Select(paragraph => conditions.Of(paragraph.Cell)).Select(of => 5 * (1 + Array.FindLastIndex(DocxTableConditionOrder.Layers, layer => (of & layer.condition) != 0))));
            string html = drawn.RenderBlocks(block, 1)[0].Html;
            string page = string.Join(" ", html.Split(["<td"], StringSplitOptions.None).Where(cell => cell.Contains("left 0")).Select(cell => System.Text.RegularExpressions.Regex.Match(cell, "margin-inline-start:([0-9.]+)pt").Groups[1].Value is { Length: > 0 } left ? left : "0"));
            TestReport.Check(page == wanted, $"the parts an edit counts are those the page draws, table {block / 2}: {page} (edit: {wanted})");
        }
    }

    private static string Ind(string attributes) => attributes.Length == 0 ? "" : "<w:ind " + string.Join(" ", attributes.Split(' ').Select(a => "w:" + a.Replace("=", "=\"") + "\"")) + "/>";

    /// <summary>One package: each case's paragraph alone (an empty one after it, or a table's cell around it), edited, looked at, undone, redone and saved.</summary>
    private static void CheckIndents(string file, string ofDocument, string? tableStyle, (string Style, string Held, DocxParagraphFormat Edit, string Written, int Left, int Right, int First)[] cases)
    {
        string styles = "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/></w:rPr></w:rPrDefault>"
            + (ofDocument.Length > 0 ? $"<w:pPrDefault><w:pPr>{Ind(ofDocument)}</w:pPr></w:pPrDefault>" : "") + "</w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + string.Concat(new[] { ("SL", "leftChars=300 left=720"), ("SR", "rightChars=300 right=720"), ("SF", "firstLineChars=200 firstLine=480"), ("SH", "left=480 hangingChars=200 hanging=480"), ("SP", "left=720"), ("SM", "left=720 right=720 firstLine=480"), ("S16", "") }.Select(style =>
                $"<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"{style.Item1}\"><w:name w:val=\"{style.Item1}\"/><w:basedOn w:val=\"Normal\"/><w:pPr>{Ind(style.Item2)}</w:pPr>{(style.Item1 == "S16" ? "<w:rPr><w:sz w:val=\"32\"/><w:szCs w:val=\"32\"/></w:rPr>" : "")}</w:style>"))
            + $"<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"TL\"><w:name w:val=\"TL\"/><w:pPr>{Ind("leftChars=300 left=720")}</w:pPr></w:style>"
            + $"<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"TR\"><w:name w:val=\"TR\"/><w:tblStylePr w:type=\"firstRow\"><w:pPr>{Ind("leftChars=300 left=720")}</w:pPr></w:tblStylePr></w:style>";
        // w:cnfStyle as Word writes it: without it a w:leftChars="0" does not turn the units of the style's first row off in Word
        string Around(string paragraph) => tableStyle is null ? paragraph + "<w:p/>"
            : $"<w:tbl><w:tblPr><w:tblStyle w:val=\"{tableStyle}\"/><w:tblW w:w=\"9000\" w:type=\"dxa\"/><w:tblLook w:val=\"0020\" w:firstRow=\"1\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"9000\"/></w:tblGrid><w:tr><w:trPr><w:cnfStyle w:val=\"100000000000\"/></w:trPr><w:tc><w:tcPr><w:tcW w:w=\"9000\" w:type=\"dxa\"/></w:tcPr>{paragraph}</w:tc></w:tr></w:tbl><w:p/>";
        string body = string.Concat(cases.Select((c, i) => Around($"<w:p><w:pPr>{(c.Style is "" or "rtl" ? "" : $"<w:pStyle w:val=\"{c.Style}\"/>")}{(c.Style == "rtl" ? "<w:bidi/>" : "")}{Ind(c.Held)}</w:pPr><w:r><w:t>case {i} left {c.Left} right {c.Right} first {c.First}</w:t></w:r></w:p>")));
        string path = DocxFormatEditTest.WritePackage(file, styles, body);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string[] before = Enumerable.Range(0, cases.Length).Select(i => document.BlockXml(2 * i)).ToArray();
        for (int i = 0; i < cases.Length; i++)
        {
            (string style, string held, DocxParagraphFormat edit, string written, int left, int right, int first) = cases[i];
            document.ApplyParagraphEdit(2 * i, new DocxParagraphSetFormat(2 * i, edit, 0, $"case {i} left {left} right {right} first {first}".Length));
            string made = System.Text.RegularExpressions.Regex.Match(document.BlockXml(2 * i), "<w:ind[^>]*/>").Value;
            string Sorted(string attributes) => string.Join(" ", attributes.Split([' '], StringSplitOptions.RemoveEmptyEntries).OrderBy(a => a, StringComparer.Ordinal));
            string got = System.Text.RegularExpressions.Regex.Replace(made, "<w:ind |/>|w:|\"", "");
            DocxParagraphLooks looks = document.ParagraphLooks(2 * i);
            TestReport.Check(Sorted(got) == Sorted(written), $"{file} [{style}] {held} + {edit.Encode()} -> {got} (wanted {written})");
            if (edit.List is null) TestReport.Check((looks.IndentStart, looks.IndentEnd, looks.FirstLine) == (left, right, first), $"the page's indents: {looks.IndentStart} {looks.IndentEnd} {looks.FirstLine}");
        }
        string[] after = Enumerable.Range(0, cases.Length).Select(i => document.BlockXml(2 * i)).ToArray();
        while (document.CanUndo) document.Undo();
        TestReport.Check(Enumerable.Range(0, cases.Length).All(i => document.BlockXml(2 * i) == before[i]), "undone: every paragraph's bytes as they were");
        while (document.CanRedo) document.Redo();
        TestReport.Check(Enumerable.Range(0, cases.Length).All(i => document.BlockXml(2 * i) == after[i]), "redone");
        document.SaveEdits();
    }

    /// <summary>
    /// Increase / Decrease Indent beside other paragraphs and over several (the numbers are Word's, scripts/word-indent-probe.ps1 -Part more),
    /// and a list put on and taken off again.
    /// </summary>
    private static void RunIndentStepChecks()
    {
        static string P(string ind) => $"<w:p><w:pPr>{Ind(ind)}</w:pPr><w:r><w:t>text</w:t></w:r></w:p>";
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        int files = 0;
        DocxWindowedDocument Open(string body)
        {
            DocxWindowedDocument document = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage($"indent-steps-{files++}-v1.docx", "", body), policy);
            document.ScanAhead(int.MaxValue);
            return document;
        }
        foreach ((string[] held, int first, int last, int steps, int[] wanted) in new (string[], int, int, int, int[])[]
        {
            (["left=0", "left=1000"], 0, 1, 1, [720, 1720]), (["left=1000", "left=0"], 0, 1, 1, [1440, 440]), (["left=1000", "left=1100"], 0, 1, 1, [1100, 1200]), (["left=720", "left=1440", "left=2000"], 0, 2, 1, [1440, 2160, 2720]),
            (["left=1100", "left=1000", "left=1000"], 1, 2, 1, [1100, 1100, 1100]), (["left=1000", "left=1000", "left=1100"], 0, 1, 1, [1440, 1440, 1100]), (["left=1000 hanging=400", "left=300"], 0, 1, 1, [1120, 420]),
            (["left=0", "left=1000"], 0, 1, -1, [0, 1000]), (["left=1000", "left=0"], 0, 1, -1, [720, 0]), (["left=720", "left=1440", "left=2000"], 0, 2, -1, [0, 720, 1280]),
            (["left=900", "left=1000", "left=1000"], 1, 2, -1, [900, 900, 900]), (["left=1000 hanging=400", "left=300"], 0, 1, -1, [700, 0]),
            (["left=1200 firstLine=100", "left=1000"], 1, 1, 1, [1200, 1200]),
        })
        {
            using DocxWindowedDocument document = Open(string.Concat(held.Select(P)));
            document.ApplyParagraphEdit(first, new DocxParagraphSetFormat(last, new DocxParagraphFormat { IndentSteps = steps }, 0, 4));
            int[] got = Enumerable.Range(0, held.Length).Select(i => document.ParagraphLooks(i).IndentStart).ToArray();
            TestReport.Check(got.SequenceEqual(wanted), $"{string.Join(" ; ", held)}: {steps} on {first}-{last} -> {string.Join(" ", got)} (Word: {string.Join(" ", wanted)})");
        }
        string Cell(params string[] held) => "<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" + string.Concat(held.Select(P)) + "</w:tc>";
        using (DocxWindowedDocument document = Open("<w:tbl><w:tblPr><w:tblW w:w=\"8000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr>" + Cell("left=500") + Cell("left=600", "left=0") + "</w:tr></w:tbl><w:p/>"))
        {
            // the text: "text", "text", "text", one mark after each but the last
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { IndentSteps = 1 }, 10, 10));
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { IndentSteps = 1 }, 0, 0));
            string got = string.Join(" ", new[] { 0, 5, 10 }.Select(offset => document.ParagraphLooks(0, offset).IndentStart));
            TestReport.Check(got == "720 600 600", "in a cell the paragraph beside counts, the next cell's does not: " + got + " (Word: 600 for the second of a cell)");
        }
        // a list on and off again over a style with an indent of its own, or where the number lands on the level's own place (Word gives the same places)
        string named = string.Concat(new[] { ("LP", "left=720"), ("SL", "leftChars=300 left=720"), ("SF", "left=720 firstLine=480"), ("S3", "left=360") }.Select(style =>
            $"<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"{style.Item1}\"><w:name w:val=\"{style.Item1}\"/><w:pPr>{Ind(style.Item2)}</w:pPr></w:style>"));
        foreach ((string style, string held, string on, string off) in new[]
        {
            ("", "left=360", "left=720", "left=360"), ("", "", "", ""), ("", "left=0", "", ""), ("LP", "left=0", "hanging=360", "left=0"), ("LP", "left=360", "left=720", "left=360"), ("LP", "", "left=1080", "left=720"), ("SL", "leftChars=0 left=0", "leftChars=0 hanging=360", "leftChars=0 left=0"),
            ("SL", "leftChars=0 left=360", "leftChars=0 left=720", "leftChars=0 left=360"), ("SF", "left=0 firstLine=0", "hanging=360", "firstLine=0 left=0"), ("SF", "left=360 firstLine=0", "left=720", "left=360 firstLine=0"), ("S3", "", "", ""),
        })
        {
            string file = DocxFormatEditTest.WritePackage($"indent-steps-{files++}-v1.docx", named, $"<w:p><w:pPr>{(style.Length == 0 ? "" : $"<w:pStyle w:val=\"{style}\"/>")}{Ind(held)}</w:pPr><w:r><w:t>text</w:t></w:r></w:p><w:p/>");
            using DocxWindowedDocument document = DocxWindowedDocument.Open(file, policy);
            document.ScanAhead(int.MaxValue);
            string Held() => string.Join(" ", System.Text.RegularExpressions.Regex.Replace(System.Text.RegularExpressions.Regex.Match(document.BlockXml(0), "<w:ind[^>]*/>").Value, "<w:ind |/>|w:|\"", "").Split([' '], StringSplitOptions.RemoveEmptyEntries).OrderBy(a => a, StringComparer.Ordinal));
            string Sorted(string attributes) => string.Join(" ", attributes.Split([' '], StringSplitOptions.RemoveEmptyEntries).OrderBy(a => a, StringComparer.Ordinal));
            var steps = new List<string> { document.BlockXml(0) };
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { List = "number:decimal:%1." }));
            string gotOn = Held();
            steps.Add(document.BlockXml(0));
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { List = "none" }));
            TestReport.Check(gotOn == Sorted(on) && Held() == Sorted(off), $"[{style}] {held}: a list on: {gotOn}, off again: {Held()} (wanted {on}, {off})");
            steps.Add(document.BlockXml(0));
            document.Undo();
            bool undone = document.BlockXml(0) == steps[1];
            document.Undo();
            undone &= document.BlockXml(0) == steps[0] && !document.CanUndo;
            document.Redo(); document.Redo();
            TestReport.Check(undone && document.BlockXml(0) == steps[2], "taking the list off undone, then putting it on, then both redone: each step's bytes");
        }
        foreach ((string held, string wanted) in new[] { ("left=1000", "left=1000"), ("left=1000 firstLine=400", "left=1400"), ("left=1000 hanging=400", "left=600"), ("left=1000 right=500", "left=1000 right=500") })
        {
            using DocxWindowedDocument document = Open(P(held) + "<w:p/>");
            foreach (string list in new[] { "bullet:\u2022", "number:decimal:%1.", "none" }) document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { List = list }, 0, 4));
            string got = System.Text.RegularExpressions.Regex.Match(document.BlockXml(0), "<w:pPr>.*?</w:pPr>").Value;
            TestReport.Check(got == System.Text.RegularExpressions.Regex.Match(P(wanted), "<w:pPr>.*?</w:pPr>").Value, $"{held}: bullets, numbers, then no list: the text back where it began: {got}");
        }
    }

    /// <summary>A button's press decided in the edit: LibreOffice's SelectionHasBullet / SelectionHasNumber for lists, the first paragraph for the rest; replayed from the journal the same.</summary>
    private static void RunToggleChecks()
    {
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        // o: bullet, n: number, p: plain, each with text; O, N, P: the same, empty
        foreach ((string range, string toggle, bool isOff) in new[]
        {
            ("p", "bullet", false), ("o", "bullet", true), ("n", "bullet", false), ("o", "number", false), ("n", "number", true), ("n", "list", true), ("o", "list", true), ("p", "list", false),
            ("oo", "bullet", true), ("op", "bullet", false), ("po", "bullet", false), ("oPo", "bullet", true), ("Po", "bullet", true), ("oP", "bullet", true), ("Pp", "bullet", false), ("O", "bullet", true),
            ("OP", "bullet", true), ("on", "bullet", false), ("on", "list", true), ("onp", "list", false), ("P", "number", false),
        })
        {
            string path = DocxFormatEditTest.WritePackage($"toggle-{string.Concat(range.Select(c => (int)c))}-{toggle}-v1.docx", "",
                string.Concat(range.Select(c => char.IsUpper(c) ? "<w:p/>" : "<w:p><w:r><w:t>text</w:t></w:r></w:p>")) + "<w:p><w:r><w:t>after</w:t></w:r></w:p>");
            string journals = path + "-journals";
            if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
            string list = toggle == "number" ? "continue:number:decimal:%1." : "bullet:\u2022", got, before;
            int last = range.Length - 1;
            string Kinds(DocxWindowedDocument held) => string.Concat(range.Select((_, i) => held.ParagraphLooks(i).ListKind switch { "bullet" => 'o', "number" => 'n', _ => 'p' }));
            using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
            {
                document.ScanAhead(int.MaxValue);
                document.AttachJournal(journals);
                for (int i = 0; i <= last; i++)
                    if (char.ToLowerInvariant(range[i]) is ('o' or 'n') and var kind) document.ApplyParagraphEdit(i, new DocxParagraphSetFormat(i, new DocxParagraphFormat { List = kind == 'o' ? "bullet:\u2022" : "number:decimal:%1." }));
                before = Kinds(document);
                document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(last, new DocxParagraphFormat { List = list, Toggle = toggle }));
                got = Kinds(document);
                document.FlushJournalToDisk();
                document.Undo();
                bool isBack = Kinds(document) == before;
                document.Redo();
                TestReport.Check(isBack && Kinds(document) == got, $"{range}: {toggle} pressed, undone and redone");
                document.FlushJournalToDisk();
            }
            string wanted = new(isOff ? 'p' : toggle == "number" ? 'n' : 'o', range.Length);
            using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy);
            recovered.ScanAhead(int.MaxValue);
            recovered.AttachJournal(journals);
            TestReport.Check(got == wanted && Kinds(recovered) == got, $"{range}: {toggle} pressed: {got} (wanted {wanted}), from the journal {Kinds(recovered)}");
        }

        string body = "<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>";
        using DocxWindowedDocument pressed = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("toggle-looks-v1.docx", "", body), policy);
        pressed.ScanAhead(int.MaxValue);
        void Press(int first, int end, DocxParagraphFormat format) => pressed.ApplyParagraphEdit(first, new DocxParagraphSetFormat(end, format));
        string Look(int block) => pressed.ParagraphLooks(block) is var look ? $"{string.Join(",", look.Borders)} {look.SpaceBefore} {look.SpaceAfter} {look.Alignment}" : "";
        void Is(string wanted, string what) => TestReport.Check($"{Look(0)}; {Look(1)}" == wanted, $"{what}: {Look(0)}; {Look(1)} (wanted {wanted})");
        var bottom = new DocxParagraphFormat { Borders = "bottom+", Toggle = "borders" };
        var outside = new DocxParagraphFormat { Borders = "top+,bottom+,left+,right+", Toggle = "borders" };
        Press(1, 1, bottom); Is(" 0 0 left; bottom 0 0 left", "a border on");
        Press(0, 1, bottom); Is("bottom 0 0 left; bottom 0 0 left", "the first paragraph has none: on both");
        Press(1, 1, bottom); Press(0, 1, bottom); Is("bottom 0 0 left; bottom 0 0 left", "the last paragraph has none: on both, as in Word");
        Press(0, 1, outside); Is("top,bottom,left,right 0 0 left; top,bottom,left,right 0 0 left", "a side missing: the outside border on");
        Press(0, 1, outside); Is(" 0 0 left;  0 0 left", "every side there: all off");
        var before240 = new DocxParagraphFormat { SpaceBefore = 240, Toggle = "spaceBefore" };
        var after240 = new DocxParagraphFormat { SpaceAfter = 240, Toggle = "spaceAfter" };
        Press(0, 0, before240); Press(0, 1, after240); Is(" 240 240 left;  0 240 left", "space added");
        Press(0, 1, before240); Press(1, 1, after240); Is(" 0 240 left;  0 0 left", "space taken away by the first paragraph's");
        Press(0, 1, new DocxParagraphFormat { Alignment = "visualLeft" }); Is(" 0 240 right;  0 0 right", "Align Left from a right-to-left paragraph");
        Press(1, 1, new DocxParagraphFormat { Alignment = "visualLeft" }); Is(" 0 240 right;  0 0 left", "Align Left in a left-to-right paragraph");

        // a level that counts with nothing (SwNumFormat: neither IsItemize nor IsEnumeration), and a heading of a numbered style taken out of its list (w:numId 0)
        string numbered = "<w:abstractNum w:abstractNumId=\"1\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"none\"/><w:lvlText w:val=\"\"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId=\"2\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum>"
                        + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"1\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"2\"/></w:num>";
        string heading = "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:pPr><w:numPr><w:numId w:val=\"2\"/></w:numPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>";
        string Listed(string properties) => $"<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>text</w:t></w:r></w:p>";
        foreach ((string properties, string toggle, bool isOff, string what) in new[]
        {
            ("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", "bullet", false, "a level without a number"), ("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", "number", false, "a level without a number"),
            ("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", "list", true, "a level without a number"),
            ("<w:pStyle w:val=\"Heading1\"/>", "number", true, "a numbered heading"), ("<w:pStyle w:val=\"Heading1\"/><w:numPr><w:numId w:val=\"0\"/></w:numPr>", "number", false, "a heading out of its style's list"),
        })
        {
            using DocxWindowedDocument kinds = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("toggle-kinds-v1.docx", heading, Listed(properties) + "<w:p/>", numbered), policy);
            kinds.ScanAhead(int.MaxValue);
            kinds.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { List = toggle == "bullet" ? "bullet:\u2022" : "number:decimal:%1.", Toggle = toggle }));
            string? kind = kinds.ParagraphLooks(0).ListKind;
            TestReport.Check(kind == (isOff ? null : toggle), $"{what}: {toggle} pressed: {kind ?? "no list"}");
        }

        // in a table: by the cell paragraph the range begins in
        string cell(string text, string properties) => $"<w:tc><w:p>{properties}<w:r><w:t>{text}</w:t></w:r></w:p></w:tc>";
        using DocxWindowedDocument cells = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("toggle-table-v1.docx", "",
            $"<w:tbl><w:tr>{cell("one", "")}{cell("two", "<w:pPr><w:spacing w:before=\"240\"/></w:pPr>")}</w:tr></w:tbl><w:p/>"), policy);
        cells.ScanAhead(int.MaxValue);
        string Spaces() => $"{cells.ParagraphLooks(0, 1).SpaceBefore} {cells.ParagraphLooks(0, 5).SpaceBefore}";
        cells.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, before240, 5, 5));
        TestReport.Check(Spaces() == "0 0", $"a cell's space pressed in it: taken away: {Spaces()}");
        cells.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, before240, 1, 1));
        TestReport.Check(Spaces() == "240 0", $"the cell before: added, the other stays: {Spaces()}");
        string Lines() => $"{string.Join(",", cells.ParagraphLooks(0, 1).Borders)};{string.Join(",", cells.ParagraphLooks(0, 5).Borders)};{string.Join(",", cells.ParagraphLooks(1).Borders)}";
        void Border(int lastBlock, int from, int to, string wanted, string what)
        {
            cells.ApplyParagraphEdit(0, new DocxParagraphSetFormat(lastBlock, bottom, from, to));
            TestReport.Check(Lines() == wanted, $"a border in a table, {what}: {Lines()} (wanted {wanted})");
        }
        Border(0, 1, 1, "bottom;;", "one cell: on");
        Border(0, 1, 5, "bottom;bottom;", "two cells, the second has none: on both");
        Border(1, 1, 0, "bottom;bottom;bottom", "the table and the paragraph after it, which has none: on all");
        Border(1, 5, 0, "bottom;;", "from the second cell on, all have it: off, the first cell keeps its own");
        // every paragraph of the range is looked at, in cells and content controls too (LibreOffice ednumber.cxx SwEditShell::SelectionHasBullet)
        string item(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";
        using DocxWindowedDocument mixed = DocxWindowedDocument.Open(DocxFormatEditTest.WritePackage("toggle-list-places-v1.docx", "",
            $"<w:tbl><w:tr>{cell("one", "")}{cell("two", "")}</w:tr></w:tbl><w:sdt><w:sdtContent>{item("three")}{item("four")}</w:sdtContent></w:sdt>{item("five")}"), policy);
        mixed.ScanAhead(int.MaxValue);
        string Items() => string.Join(" ", Enumerable.Range(0, 3).Select(i => System.Text.RegularExpressions.Regex.Matches(mixed.BlockXml(i), "<w:numId w:val=\"[1-9]").Count));
        void Bullets(int first, int lastBlock, int from, int to, string wanted, string what)
        {
            mixed.ApplyParagraphEdit(first, new DocxParagraphSetFormat(lastBlock, new DocxParagraphFormat { List = "bullet:\u2022", Toggle = "bullet" }, from, to));
            TestReport.Check(Items() == wanted, $"bullets, {what}: items in the table, the control, the paragraph: {Items()} (wanted {wanted})");
        }
        Bullets(0, 0, 1, 1, "1 0 0", "one cell: on");
        Bullets(0, 0, 1, 5, "2 0 0", "two cells, the second is none: on both");
        Bullets(0, 0, 1, 5, "0 0 0", "two cells, both are: off");
        Bullets(1, 1, 0, 0, "0 1 0", "a control's first paragraph: on");
        Bullets(1, 2, 0, 0, "0 2 1", "the control and the paragraph after it, not all are: on all");
        Bullets(0, 2, 0, 0, "2 2 1", "the table's are none: on all");
        Bullets(0, 2, 0, 0, "0 0 0", "all are: off");
        foreach (DocxParagraphFormat wrong in new[] { new DocxParagraphFormat { Toggle = "bullet" }, new DocxParagraphFormat { List = "none", Toggle = "list" }, new DocxParagraphFormat { Borders = "top+", Toggle = "other" } })
        {
            bool isRefused = false;
            try { Press(0, 0, wrong); } catch (ArgumentException) { isRefused = true; }
            TestReport.Check(isRefused, $"refused: {wrong.Encode()}");
        }
    }

    private static bool IsParagraph(DocxWindowedDocument document, int block) =>
        System.Text.RegularExpressions.Regex.IsMatch(document.BlockXml(block).TrimStart(), "^<w:p[ >/]");

    /// <summary>What Word 16.0.20625 was measured doing (NOTES "Home > Paragraph"): lists joined to the one above, level places, physical border sides.</summary>
    private static void RunWordRuleChecks()
    {
        string body = string.Concat(new[] { "one", "two", "plain", "three", "four", "five" }.Select(text => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"));
        string path = DocxFormatEditTest.WritePackage("paragraph-word-rules-v1.docx", "", body);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            void List(int block, string list) => document.ApplyParagraphEdit(block, new DocxParagraphSetFormat(block, new DocxParagraphFormat { List = list }));
            List(0, "number:lowerLetter:%1)");
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            void List(int block, string list) => document.ApplyParagraphEdit(block, new DocxParagraphSetFormat(block, new DocxParagraphFormat { List = list }));
            string Html(int block) => document.RenderBlocks(block, 1)[0].Html;
            List(1, "continue:number:hebrew1:%1.");
            TestReport.Check(document.ParagraphLooks(1) is { ListFormat: "lowerLetter" } && Html(1).Contains("b)"), "the Numbering button under a list of the file joins it, whatever its format: " + Html(1));
            List(3, "continue:number:decimal:%1.");
            TestReport.Check(document.ParagraphLooks(3) is { ListFormat: "decimal", StyleId: "ListParagraph", IndentStart: 720 } && Html(3).Contains("1."), "after a plain paragraph it starts a new list: " + Html(3));
            List(4, "number:decimal:%1.");
            TestReport.Check(Html(4).Contains("2."), "a library pick joins a list of its own format above: " + Html(4));
            List(5, "number:hebrew1:%1.");
            TestReport.Check(document.ParagraphLooks(5) is { ListFormat: "hebrew1" } && Html(5).Contains("א"), "a library pick of another format starts its own list: " + Html(5));
            foreach (bool rtl in new[] { false, true })
            {
                document.ApplyParagraphEdit(2, new DocxParagraphSetFormat(2, new DocxParagraphFormat { RightToLeft = rtl, Borders = "left+" }));
                TestReport.Check(Html(2).Contains("border-left:") && !Html(2).Contains("border-right:") && !Html(2).Contains("border-inline") && document.ParagraphLooks(2).Borders.SequenceEqual(["left"]),
                                 $"w:left is the left side, right-to-left {rtl}: " + Html(2));
            }
        }
        string Level(string spec, int level)
        {
            System.Xml.Linq.XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            System.Xml.Linq.XElement lvl = DocxParagraphLists.Definition(spec, 1, 1).AbstractNum.Elements(w + "lvl").ElementAt(level);
            System.Xml.Linq.XElement ind = lvl.Descendants(w + "ind").Single();
            return $"{lvl.Element(w + "numFmt")!.Attribute(w + "val")!.Value} {lvl.Element(w + "lvlText")!.Attribute(w + "val")!.Value} {lvl.Element(w + "lvlJc")!.Attribute(w + "val")!.Value} {ind.Attribute(w + "left")!.Value}/{ind.Attribute(w + "hanging")!.Value}";
        }
        foreach ((string spec, int level, string expected) in new[]
        {
            ("number:decimal:%1.", 0, "decimal %1. left 720/360"), ("number:decimal:%1.", 2, "lowerRoman %3. right 2160/180"), ("number:hebrew1:%1.", 0, "hebrew1 %1. center 720/360"),
            ("multilevel:decimal", 2, "decimal %1.%2.%3. left 1224/504"), ("multilevel:outline", 3, "decimal (%4) left 1440/360"), ("multilevel:hebrew", 1, "decimal %1.%2. center 720/360"),
        })
            TestReport.Check(Level(spec, level) == expected, $"{spec} level {level}: {Level(spec, level)} (Word: {expected})");
    }

    /// <summary>A list marker typed as text becomes a list in one edit, one undo step back to the typed text; journal, save and reopen keep it.</summary>
    private static void RunTypedMarkerChecks()
    {
        string body = string.Concat(new[] { "1. one", "3) three", "\u05D1. bet", "* star", "" }.Select(text => $"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>"));
        string path = DocxFormatEditTest.WritePackage("paragraph-typed-marker-v1.docx", "", body);
        string journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            string Html(int block) => document.RenderBlocks(block, 1)[0].Html;
            void Mark(int block, string list, int typed) => document.ApplyParagraphEdit(block, new DocxParagraphSetFormat(block, new DocxParagraphFormat { List = list, DeleteTextStart = typed }));
            string before = document.BlockXml(0);
            Mark(0, "new:number:decimal:%1.", 3);
            TestReport.Check(document.ParagraphText(0) == "one" && document.ParagraphLooks(0) is { ListKind: "number", ListFormat: "decimal", ListText: "%1." } && document.BlockXml(0).Contains("<w:b/>"),
                             "\"1. \" typed becomes a numbered item, its text formatting kept: " + document.BlockXml(0));
            document.Undo();
            TestReport.Check(document.BlockXml(0) == before && !document.CanUndo, "one undo gives the typed text back byte for byte");
            document.Redo();
            Mark(1, "new=3:number:decimal:%1)", 3);
            TestReport.Check(Html(1).Contains("3)") && document.ParagraphText(1) == "three", "\"3) \" counts from 3 under another list: " + Html(1));
            Mark(2, "new=2:number:hebrew1:%1.", 3);
            TestReport.Check(Html(2).Contains("\u05D1.") && document.ParagraphText(2) == "bet", "a typed bet counts from bet: " + Html(2));
            Mark(3, "bullet:\u2022", 2);
            TestReport.Check(document.ParagraphLooks(3).ListKind == "bullet" && document.ParagraphText(3) == "star", "\"* \" becomes a bullet: " + Html(3));
            bool refused = false;
            try { Mark(4, "new:number:lowerRoman:%1)", 3); } catch (Exception exception) when (exception is ArgumentException or DocxPlaceOutsideParagraphException) { refused = true; }
            TestReport.Check(refused && document.ParagraphLooks(4).ListKind is null, "a marker longer than the paragraph's text is refused, nothing changed");
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && recovered.ParagraphText(0) == "one" && recovered.RenderBlocks(1, 1)[0].Html.Contains("3)"), "the typed markers replay from the journal");
            recovered.SaveEdits();
        }
        using (DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy))
        {
            reopened.ScanAhead(int.MaxValue);
            using (System.IO.Compression.ZipArchive package = System.IO.Compression.ZipFile.OpenRead(path))
            using (var numbering = new StreamReader(package.GetEntry("word/numbering.xml")!.Open()))
                TestReport.Check(!numbering.ReadToEnd().Contains("w:val=\"%1)\"/><w:lvlJc w:val=\"right\""), "the refused marker's list was not made");
            TestReport.Check(reopened.ParagraphText(2) == "bet" && reopened.RenderBlocks(1, 1)[0].Html.Contains("3)") && reopened.RenderBlocks(2, 1)[0].Html.Contains("\u05D1."), "saved and reopened: the lists and their starts stay");
        }
    }

    /// <summary>Tab / Shift+Tab over a selection: the range's list items alone move a level, one edit and one undo step, the labels after it right.</summary>
    private static void RunListLevelRangeChecks()
    {
        string body = string.Concat(new[] { "a", "b", "c", "plain", "d", "e" }.Select(text => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"))
            + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>f</w:t></w:r></w:p>";
        string path = DocxFormatEditTest.WritePackage("paragraph-list-levels-v1.docx", "", body);
        string journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        string Labels(DocxWindowedDocument document) => string.Join(" ", new[] { 0, 1, 2, 4, 5, 7 }.Select(block =>
            System.Text.RegularExpressions.Regex.Match(document.RenderBlocks(block, 1)[0].Html, "class=\"list-marker[^>]*>(?:<[^>]*>)*([^<]*)").Groups[1].Value.Trim()));
        DocxEditOutcome Levels(DocxWindowedDocument document, int first, int last, int steps)
            => document.ApplyParagraphEdit(first, new DocxParagraphSetFormat(last, new DocxParagraphFormat { IndentSteps = steps, ListItemsOnly = true }));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            void List(int first, int last) => document.ApplyParagraphEdit(first, new DocxParagraphSetFormat(last, new DocxParagraphFormat { List = "number:decimal:%1." }));
            List(0, 2);
            document.ApplyParagraphEdit(4, new DocxParagraphSetFormat(5, new DocxParagraphFormat { List = "continue:number:decimal:%1." }));
            document.ApplyParagraphEdit(7, new DocxParagraphSetFormat(7, new DocxParagraphFormat { List = "number:decimal:%1." }));
            string before = Labels(document), plain = document.BlockXml(3), table = document.BlockXml(6);
            DocxEditOutcome down = Levels(document, 1, 7, 1);
            string after = Labels(document);
            TestReport.Check(down is { Changed: true, HasListItem: true } && after.StartsWith("1. a. b. ", StringComparison.Ordinal)
                             && new[] { 1, 2, 4, 5, 7 }.All(block => document.ParagraphLooks(block).ListLevel == 1) && document.ParagraphLooks(0).ListLevel == 0,
                             $"every list item of the range a level down, the labels right: {before} -> {after}");
            TestReport.Check(document.BlockXml(3) == plain && document.BlockXml(6) == table, "the plain paragraph and the table between stay as they were");
            document.Undo();
            TestReport.Check(Labels(document) == before && document.ParagraphLooks(7).ListLevel == 0, "one undo takes all of it back: " + Labels(document));
            document.Redo();
            TestReport.Check(Labels(document) == after, "redo");
            Levels(document, 0, 1, -1);
            TestReport.Check(document.ParagraphLooks(0).ListLevel == 0 && document.ParagraphLooks(1).ListLevel == 0 && Labels(document).StartsWith("1. 2. a. ", StringComparison.Ordinal), "the first level is the last up, the others still move: " + Labels(document));
            DocxEditOutcome stuck = Levels(document, 0, 1, -1), none = Levels(document, 3, 3, 1);
            TestReport.Check(stuck is { Changed: false, HasListItem: true } && none is { Changed: false, HasListItem: false } && document.BlockXml(3) == plain, "items at the first level: nothing changed, told as list items; a plain paragraph: told as none");
            Levels(document, 2, 2, 9);
            TestReport.Check(document.ParagraphLooks(2).ListLevel == 8 && Levels(document, 2, 2, 1) is { Changed: false, HasListItem: true }, "the ninth level is the last down");
            document.Undo();
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && recovered.ParagraphLooks(7).ListLevel == 1 && recovered.ParagraphLooks(1).ListLevel == 0
                             && recovered.ParagraphLooks(3) is { ListKind: null, IndentStart: 0 }, "the levels replay from the journal, the plain paragraph not indented: " + Labels(recovered));
        }
    }

    /// <summary>Enter on an empty list item that ends a section (the page's "list none" edit): the item leaves the list, its w:sectPr stays in it byte for byte.</summary>
    private static void RunSectionBreakItemChecks()
    {
        const string Section = "<w:sectPr><w:type w:val=\"nextPage\"/><w:pgSz w:w=\"8000\" w:h=\"9000\"/></w:sectPr>";
        string path = DocxFormatEditTest.WritePackage("paragraph-section-item-v1.docx", "", $"<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:pPr>{Section}</w:pPr></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>");
        string journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        bool OnlyIn1(DocxWindowedDocument document) => Enumerable.Range(0, 3).All(block => document.BlockXml(block).Split([Section], StringSplitOptions.None).Length == (block == 1 ? 2 : 1));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            int blocks = document.BlockCount;
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(1, new DocxParagraphFormat { List = "number:decimal:%1." }));
            string item = document.BlockXml(1), html = document.RenderBlocks(1, 1)[0].Html;
            TestReport.Check(document.ParagraphLooks(1).ListKind == "number" && OnlyIn1(document) && html.Contains("section-break"), "an empty item ending a section: " + html);
            document.ApplyParagraphEdit(1, new DocxParagraphSetFormat(1, new DocxParagraphFormat { List = "none" }));
            TestReport.Check(document.ParagraphLooks(1).ListKind is null && OnlyIn1(document) && document.BlockCount == blocks, "the item leaves the list, its section break stays: " + document.BlockXml(1));
            document.Undo();
            TestReport.Check(document.BlockXml(1) == item && OnlyIn1(document), "undo: the item and its break as they were");
            document.Redo();
            TestReport.Check(document.ParagraphLooks(1).ListKind is null && OnlyIn1(document), "redo");
            document.SaveEdits();
        }
        using (DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy))
        {
            reopened.ScanAhead(int.MaxValue);
            TestReport.Check(reopened.ParagraphLooks(1).ListKind is null && reopened.ParagraphLooks(0).ListKind == "number" && OnlyIn1(reopened) && reopened.ParagraphText(2) == "two", "saved and reopened: one section break, in the same paragraph");
        }
    }

    /// <summary>
    /// An item that changes its level gives up its own w:ind for the new level's (Word: left=2000 at level 1 is 2160 at level 2), and a list
    /// taken off after level changes still finds a text that began at the margin.
    /// </summary>
    private static void RunLevelIndentChecks()
    {
        string styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + string.Concat(new[] { ("SP", "left=720"), ("SL", "leftChars=300 left=720"), ("SF", "firstLineChars=200 firstLine=480") }.Select(style =>
                $"<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"{style.Item1}\"><w:name w:val=\"{style.Item1}\"/><w:basedOn w:val=\"Normal\"/><w:pPr>{Ind(style.Item2)}</w:pPr></w:style>"));
        // style, own w:ind, the list, level steps; the w:ind after the list, after the steps (left and first line shown), after the list is off
        (string Style, string Held, string List, int[] Steps, string On, string Moved, int Left, int First, string Off)[] cases =
        [
            ("", "left=360", "number:decimal:%1.", [1], "left=720", "", 1440, -360, ""),
            ("", "left=2000 right=300", "number:decimal:%1.", [1, 1], "left=2360 right=300", "right=300", 2160, -180, "right=300"),
            ("", "left=2000", "number:decimal:%1.", [1, -1], "left=2360", "", 720, -360, ""),
            ("", "left=2000", "number:decimal:%1.", [-1], "left=2360", "left=2360", 2360, -360, "left=2000"),
            ("SP", "left=0", "number:decimal:%1.", [1, 1], "hanging=360", "hanging=180", 2160, -180, "left=0"),
            ("SP", "left=0", "multilevel:decimal", [1], "hanging=360", "hanging=432", 792, -432, "left=0"),
            ("SP", "left=0", "multilevel:decimal", [1, 1, 1, -1], "hanging=360", "hanging=504", 1224, -504, "left=0"),
            ("SL", "leftChars=0 left=100", "number:decimal:%1.", [1], "left=460 leftChars=0", "leftChars=0", 1440, -360, "leftChars=0"),
            ("SF", "", "number:decimal:%1.", [1], "left=840 hangingChars=0", "hangingChars=0", 1440, -360, "hangingChars=0"),
        ];
        // (text between them: over an empty paragraph a new list goes on with the one above, LibreOffice docnum.cxx SwDoc::SearchNumRule)
        string path = DocxFormatEditTest.WritePackage("paragraph-level-indents-v1.docx", styles, string.Concat(cases.Select((c, i) =>
            $"<w:p><w:pPr>{(c.Style.Length > 0 ? $"<w:pStyle w:val=\"{c.Style}\"/>" : "")}{Ind(c.Held)}</w:pPr><w:r><w:t>left {c.Left} right {(c.Held.Contains("right") ? 300 : 0)} first {c.First}</w:t></w:r></w:p><w:p><w:r><w:t>text</w:t></w:r></w:p>")));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string Held(int block) => string.Join(" ", System.Text.RegularExpressions.Regex.Replace(System.Text.RegularExpressions.Regex.Match(document.BlockXml(block), "<w:ind[^>]*/>").Value, "<w:ind |/>|w:|\"", "")
            .Split([' '], StringSplitOptions.RemoveEmptyEntries).OrderBy(a => a, StringComparer.Ordinal));
        string Sorted(string attributes) => string.Join(" ", attributes.Split([' '], StringSplitOptions.RemoveEmptyEntries).OrderBy(a => a, StringComparer.Ordinal));
        void Set(int block, DocxParagraphFormat format) => document.ApplyParagraphEdit(block, new DocxParagraphSetFormat(block, format));
        for (int i = 0; i < cases.Length; i++)
        {
            var c = cases[i];
            Set(2 * i, new DocxParagraphFormat { List = c.List });
            string on = Held(2 * i);
            foreach (int step in c.Steps) Set(2 * i, new DocxParagraphFormat { IndentSteps = step });
            string moved = Held(2 * i);
            Set(2 * i, new DocxParagraphFormat { List = "none" });
            string off = Held(2 * i);
            document.Undo();
            TestReport.Check(on == Sorted(c.On) && moved == Sorted(c.Moved) && off == Sorted(c.Off) && Held(2 * i) == moved,
                             $"[{c.Style}] {c.Held} + {c.List}: {on}; levels {string.Join(",", c.Steps)}: {moved}; off: {off} (wanted {c.On}; {c.Moved}; {c.Off})");
        }
        document.SaveEdits();       // the items as moved: scripts/word-indent-check.ps1 asks Word for the places in their texts
    }

    /// <summary>Levels with indents of their own in character units, and a level change undone and redone byte for byte.</summary>
    private static void RunLevelUnitChecks()
    {
        string levels = string.Concat(new[] { "leftChars=300 left=960 hanging=360", "leftChars=500 left=1360 hanging=360", "left=2160 hanging=180" }.Select((ind, level) =>
            $"<w:lvl w:ilvl=\"{level}\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%{level + 1}.\"/><w:lvlJc w:val=\"left\"/><w:pPr>{Ind(ind)}</w:pPr></w:lvl>"));
        // style, own w:ind, level, steps; the w:ind written and the place shown
        (string Style, string Held, int Level, int Steps, string Moved, int Left, int First)[] cases =
        [
            ("Normal", "leftChars=0 left=2000", 0, 1, "", 1360, -360), ("Normal", "leftChars=0 left=2000", 1, 1, "", 2160, -180), ("Normal", "left=2000", 2, -1, "", 1360, -360),
            ("SL", "leftChars=0 left=2000", 0, 1, "", 1360, -360), ("SL", "leftChars=0 left=2000", 1, 1, "leftChars=0", 2160, -180), ("Normal", "", 0, 1, "", 1360, -360),
        ];
        string path = DocxFormatEditTest.WritePackage("paragraph-level-units-v1.docx",
            "<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"20\"/><w:szCs w:val=\"20\"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + $"<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"SL\"><w:name w:val=\"SL\"/><w:basedOn w:val=\"Normal\"/><w:pPr>{Ind("leftChars=300 left=600")}</w:pPr></w:style>",
            string.Concat(cases.Select(c => $"<w:p><w:pPr><w:pStyle w:val=\"{c.Style}\"/><w:numPr><w:ilvl w:val=\"{c.Level}\"/><w:numId w:val=\"1\"/></w:numPr>{Ind(c.Held)}</w:pPr><w:r><w:t>left {c.Left} right 0 first {c.First}</w:t></w:r></w:p><w:p/>")),
            $"<w:abstractNum w:abstractNumId=\"0\"><w:multiLevelType w:val=\"multilevel\"/>{levels}</w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string[] Items() => Enumerable.Range(0, cases.Length).Select(i => document.BlockXml(2 * i)).ToArray();
        string[] before = Items();
        for (int i = 0; i < cases.Length; i++)
        {
            var c = cases[i];
            document.ApplyParagraphEdit(2 * i, new DocxParagraphSetFormat(2 * i, new DocxParagraphFormat { IndentSteps = c.Steps }));
            string made = System.Text.RegularExpressions.Regex.Replace(System.Text.RegularExpressions.Regex.Match(document.BlockXml(2 * i), "<w:ind[^>]*/>").Value, "<w:ind |/>|w:|\"", "");
            TestReport.Check(made == c.Moved && document.ParagraphLooks(2 * i).ListLevel == c.Level + c.Steps, $"[{c.Style}] {c.Held} at level {c.Level} {c.Steps:+0;-0}: {made} (wanted {c.Moved})");
        }
        string[] after = Items();
        while (document.CanUndo) document.Undo();
        TestReport.Check(before.SequenceEqual(Items()), "level changes undone: each item's own w:ind is back, byte for byte");
        while (document.CanRedo) document.Redo();
        TestReport.Check(after.SequenceEqual(Items()), "and redone");
        document.SaveEdits();       // scripts/word-indent-check.ps1
    }

    private static void RunDocumentChecks()
    {
        RunLevelIndentChecks();
        RunLevelUnitChecks();
        RunWordRuleChecks();
        RunTypedMarkerChecks();
        RunListLevelRangeChecks();
        RunSectionBreakItemChecks();
        string body = string.Join("\n  ", new[] { "pear", "apple", "", "fig" }.Select(text => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"));
        string path = DocxFormatEditTest.WritePackage("paragraph-format-v2.docx", "", body);
        string journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            int last = document.BlockCount - 1;
            while (!IsParagraph(document, last)) last--;
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(last, new DocxParagraphFormat { Alignment = "center", RightToLeft = true }));
            TestReport.Check(Enumerable.Range(0, last + 1).All(b => document.BlockXml(b).Contains("<w:bidi/><w:jc w:val=\"center\"/>")), "select-all center + RTL on every paragraph");
            TestReport.Check(document.ParagraphLooks(1) is { Alignment: "center", RightToLeft: true }, "the look read back");
            document.Undo();
            TestReport.Check(!document.BlockXml(1).Contains("jc") && !document.CanUndo, "one undo step");
            document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(1, new DocxParagraphFormat { List = "number:hebrew1:%1." }));
            TestReport.Check(document.ParagraphLooks(1) is { ListKind: "number", ListFormat: "hebrew1" } && document.RenderBlocks(1, 1)[0].Html.Contains("ב"),
                             "a Hebrew numbered list: the second item labelled bet: " + document.RenderBlocks(1, 1)[0].Html);
            document.ApplyParagraphEdit(2, new DocxParagraphSetFormat(2, new DocxParagraphFormat { List = "number:hebrew1:%1." }));
            TestReport.Check(document.RenderBlocks(2, 1)[0].Html.Contains("ג"), "numbering the paragraph below continues the list (gimel)");
            document.ApplyParagraphEdit(0, new DocxParagraphSort(last));
            TestReport.Check(document.ParagraphText(0) == "" && document.ParagraphText(1) == "apple" && document.ParagraphText(last) == "pear", "sort: empty first, then a-z");
            document.ApplyParagraphEdit(3, new DocxParagraphSetFormat(3, new DocxParagraphFormat { Shading = "D9D9D9", Borders = "bottom+", SpaceAfter = 240, IndentEnd = 360, FirstLine = 360 }));
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable, "the paragraph edits' journal is found");
            TestReport.Check(recovered.ParagraphText(3) == "pear" && recovered.ParagraphLooks(3) is { Shading: "D9D9D9", SpaceAfter: 240, IndentEnd: 360, FirstLine: 360 } looks
                             && looks.Borders.SequenceEqual(["bottom"]), "list, sort, shading, border, spacing, indent replay from the journal");
            recovered.SaveEdits();
        }
        using (DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy))
        {
            reopened.ScanAhead(int.MaxValue);
            int listed = Enumerable.Range(0, reopened.BlockCount).Count(b => IsParagraph(reopened, b) && reopened.ParagraphLooks(b).ListKind == "number");
            TestReport.Check(listed == 3 && reopened.ParagraphLooks(3).Shading == "D9D9D9", $"the saved file holds the lists (numbering.xml made) and the shading ({listed} list items)");
        }
    }
}
