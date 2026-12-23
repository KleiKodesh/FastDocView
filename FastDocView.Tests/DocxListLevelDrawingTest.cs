using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;
using FastDocView.DocxHtml;

namespace FastDocView.Tests;

/// <summary>
/// What a style chain that names a list draws, and a table style's bands: as measured in Word (scripts/word-indent-probe.ps1 -Part order and
/// bands, runs 51203541392 and 51271481294). Each paragraph's text names its indents, for real Word to be asked again (word-indent-check.ps1).
/// </summary>
internal static class DocxListLevelDrawingTest
{
    private static string Ind(string attributes) => attributes.Length == 0 ? "" : "<w:ind " + string.Join(" ", attributes.Split(' ').Select(a => "w:" + a.Replace("=", "=\"") + "\"")) + "/>";
    private static string Num(string num) => num.Length == 0 ? "" : $"<w:numPr><w:numId w:val=\"{num}\"/></w:numPr>";
    private const string Defaults = "<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>";

    public static void Run()
    {
        TestReport.Step("Docx: a list named by a style among its style chain, bands of a table style");
        RunStyleLists();
        RunNormalUnderBullets();
        RunBands();
    }

    private static DocxWindowedDocument Open(string path)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static string Level(int id, int left, int hanging) => $"<w:abstractNum w:abstractNumId=\"{id}\"><w:multiLevelType w:val=\"singleLevel\"/><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"{left}\" w:hanging=\"{hanging}\"/></w:pPr></w:lvl></w:abstractNum>";
    private static readonly string Numbering = Level(1, 720, 360) + Level(3, 1000, 500) + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"1\"/></w:num><w:num w:numId=\"3\"><w:abstractNumId w:val=\"3\"/></w:num>";

    private static string Style(string id, string basedOn, string num, string ind) => $"<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"{id}\"><w:name w:val=\"{id}\"/><w:basedOn w:val=\"{basedOn}\"/><w:pPr>{Num(num)}{Ind(ind)}</w:pPr></w:style>";

    private static void RunStyleLists()
    {
        // style, based on, its list, its indents; what a paragraph of it shows (start, end, first line), and in a table whose style indents
        (string Id, string BasedOn, string Num, string Ind, (int, int, int) Shows, (int, int, int) InTable)[] styles =
        [
            ("S3", "Normal", "", "left=3000 right=300 firstLine=600", (3000, 300, 600), (3000, 300, 600)),
            ("L3", "S3", "1", "", (720, 300, -360), (720, 300, -360)), ("L3I", "S3", "1", "left=2500", (2500, 300, -360), (2500, 300, -360)),
            ("L3F", "S3", "1", "firstLine=100", (720, 300, 100), (720, 300, 100)), ("LN", "Normal", "1", "", (720, 0, -360), (720, 300, -360)),
            ("D", "LN", "", "left=2500", (2500, 0, -360), (2500, 300, -360)), ("D3", "L3", "", "", (720, 300, -360), (720, 300, -360)),
            ("D3I", "L3", "", "left=2500", (2500, 300, -360), (2500, 300, -360)), ("LI", "Normal", "1", "left=2500", (2500, 0, -360), (2500, 300, -360)),
            ("L2", "LI", "3", "", (1000, 0, -500), (1000, 300, -500)), ("L0", "L3", "0", "", (0, 300, 0), (0, 300, 0)),
        ];
        const string Table = "<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"T3\"><w:name w:val=\"T3\"/><w:pPr><w:ind w:left=\"3000\" w:right=\"300\" w:firstLine=\"600\"/></w:pPr></w:style>";
        string sheet = Defaults + string.Concat(styles.Select(s => Style(s.Id, s.BasedOn, s.Num, s.Ind))) + Table;
        string P(string style, string num, (int Left, int Right, int First) shows) => $"<w:p><w:pPr><w:pStyle w:val=\"{style}\"/>{Num(num)}</w:pPr><w:r><w:t>{style} left {shows.Left} right {shows.Right} first {shows.First}</w:t></w:r></w:p>";
        string InTable(string paragraph) => $"<w:tbl><w:tblPr><w:tblStyle w:val=\"T3\"/><w:tblW w:w=\"9000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"9000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"9000\" w:type=\"dxa\"/></w:tcPr>{paragraph}</w:tc></w:tr></w:tbl>";
        string body = string.Concat(styles.Select(s => P(s.Id, "", s.Shows) + P(s.Id, "3", (1000, s.Shows.Item2, -500)) + InTable(P(s.Id, "", s.InTable)) + "<w:p/>"));
        using DocxWindowedDocument document = Open(DocxFormatEditTest.WritePackage("list-level-styles-v1.docx", sheet, body, Numbering));
        for (int i = 0; i < styles.Length; i++)
        {
            string Looks(int block) { DocxParagraphLooks looks = document.ParagraphLooks(block); return $"{looks.IndentStart}/{looks.IndentEnd}/{looks.FirstLine}"; }
            string Wanted((int, int, int) shows) => $"{shows.Item1}/{shows.Item2}/{shows.Item3}";
            string got = $"{Looks(4 * i)} {Looks(4 * i + 1)} {Looks(4 * i + 2)}", wanted = $"{Wanted(styles[i].Shows)} 1000/{styles[i].Shows.Item2}/-500 {Wanted(styles[i].InTable)}";
            TestReport.Check(got == wanted, $"style {styles[i].Id}: alone, with a list of its own, in a table: {got} (Word: {wanted})");
            // the page: the start indent and the first line (or the hanging number) from the same formatting
            string html = document.RenderBlocks(4 * i, 1)[0].Html;
            string start = Regex.Match(html, "margin-inline-start:([0-9.]+)pt").Groups[1].Value;
            TestReport.Check((start.Length == 0 ? 0 : double.Parse(start, System.Globalization.CultureInfo.InvariantCulture)) * 20 == styles[i].Shows.Item1, $"style {styles[i].Id} drawn: start {start} pt");
        }
        // an edit works from the same places: Increase on what L0 shows goes to the first stop
        document.ApplyParagraphEdit(4 * 10, new DocxParagraphSetFormat(4 * 10, new DocxParagraphFormat { IndentSteps = 1 }));
        TestReport.Check(document.ParagraphLooks(4 * 10).IndentStart == 500, "Increase Indent over a style that takes the list away: from 0, to the number of the item below (1000 less its hanging 500): " + document.BlockXml(4 * 10));
    }

    /// <summary>Normal with a first line, and Word's List Bullet style over it: the bullet hangs.</summary>
    private static void RunNormalUnderBullets()
    {
        string normal = Defaults.Replace("<w:name w:val=\"Normal\"/>", "<w:name w:val=\"Normal\"/><w:pPr><w:ind w:left=\"567\" w:firstLine=\"284\"/></w:pPr>");
        string sheet = normal + "<w:style w:type=\"paragraph\" w:styleId=\"ListBullet\"><w:name w:val=\"List Bullet\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style>";
        string body = "<w:p><w:pPr><w:pStyle w:val=\"ListBullet\"/></w:pPr><w:r><w:t>left 720 right 0 first -360</w:t></w:r></w:p><w:p><w:r><w:t>left 567 right 0 first 284</w:t></w:r></w:p>";
        using DocxWindowedDocument document = Open(DocxFormatEditTest.WritePackage("list-level-normal-v1.docx", sheet, body, Numbering));
        DocxParagraphLooks item = document.ParagraphLooks(0), plain = document.ParagraphLooks(1);
        TestReport.Check((item.IndentStart, item.FirstLine, plain.IndentStart, plain.FirstLine) == (720, -360, 567, 284), $"List Bullet over an indented Normal: {item.IndentStart}/{item.FirstLine}, Normal {plain.IndentStart}/{plain.FirstLine}");
    }

    private static void RunBands()
    {
        const string Row = "<w:tblStyleRowBandSize w:val=\"{0}\"/>", Column = "<w:tblStyleColBandSize w:val=\"{0}\"/>";
        string Both(int size) => string.Format(Row, size) + string.Format(Column, size);
        // where the sizes stand: the style, the one it is based on, "Normal Table", the table itself; then band1Horz (720) by row, band1Vert (500) by column
        (string Name, string Own, string Base, string Normal, string Table, string Rows, string Columns)[] cases =
        [
            ("no size", "", "", "", "", "0 0 0", "0 0 0"), ("rows alone", string.Format(Row, 1), "", "", "", "720 0 720", "0 0 0"), ("columns alone", string.Format(Column, 1), "", "", "", "0 0 0", "500 0 500"),
            ("both", Both(1), "", "", "", "720 0 720", "500 0 500"), ("in the base style", "", Both(1), "", "", "720 0 720", "500 0 500"), ("in Normal Table", "", "", Both(1), "", "0 0 0", "0 0 0"),
            ("0 over the base's 1", Both(0), Both(1), "", "", "0 0 0", "0 0 0"), ("two", Both(2), "", "", "", "720 720 0", "500 500 0"), ("on the table", "", "", "", Both(1), "720 0 720", "500 0 500"),
        ];
        int number = 0;
        foreach (var c in cases)
        {
            string Properties(string sizes) => sizes.Length == 0 ? "" : $"<w:tblPr>{sizes}</w:tblPr>";
            string sheet = Defaults + $"<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/>{Properties(c.Normal)}</w:style>"
                + $"<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"TX\"><w:name w:val=\"TX\"/><w:basedOn w:val=\"TableNormal\"/>{Properties(c.Base)}</w:style>"
                + $"<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"TS\"><w:name w:val=\"TS\"/><w:basedOn w:val=\"TX\"/>{Properties(c.Own)}<w:tblStylePr w:type=\"band1Horz\"><w:pPr><w:ind w:left=\"720\"/></w:pPr></w:tblStylePr><w:tblStylePr w:type=\"band1Vert\"><w:pPr><w:ind w:left=\"500\"/></w:pPr></w:tblStylePr></w:style>";
            string[] rows = c.Rows.Split(' '), columns = c.Columns.Split(' ');
            string Cell(string left) => $"<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>left {left} right 0 first 0</w:t></w:r></w:p></w:tc>";
            string Table(string look, Func<int, int, string> left) => $"<w:tbl><w:tblPr><w:tblStyle w:val=\"TS\"/>{c.Table}<w:tblW w:w=\"9000\" w:type=\"dxa\"/><w:tblLook w:val=\"{look}\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>"
                + string.Concat(Enumerable.Range(0, 3).Select(row => "<w:tr>" + string.Concat(Enumerable.Range(0, 3).Select(column => Cell(left(row, column)))) + "</w:tr>")) + "</w:tbl><w:p/>";
            using DocxWindowedDocument document = Open(DocxFormatEditTest.WritePackage($"list-level-bands-{number++}-v1.docx", sheet, Table("0400", (row, _) => rows[row]) + Table("0200", (_, column) => columns[column])));
            string Drawn(int block) => string.Join(" ", document.RenderBlocks(block, 1)[0].Html.Split(["<td"], StringSplitOptions.None).Skip(1)
                .Select(cell => Regex.Match(cell, "margin-inline-start:([0-9.]+)pt").Groups[1].Value is { Length: > 0 } left ? double.Parse(left, System.Globalization.CultureInfo.InvariantCulture) * 20 : 0));
            string byRow = string.Join(" ", rows.Select(left => $"{left} {left} {left}")), byColumn = string.Join(" ", Enumerable.Repeat(c.Columns, 3));
            TestReport.Check(Drawn(0) == byRow && Drawn(2) == byColumn, $"bands, {c.Name}: rows {Drawn(0)}; columns {Drawn(2)}");
        }
    }
}
