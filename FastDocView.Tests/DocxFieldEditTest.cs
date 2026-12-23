using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Putting fields and captions in (<see cref="DocxInsertField"/>, <see cref="DocxInsertCaption"/>): the XML, the number where they stand, one undo
/// step, the index as a fresh scan gives it, journal replay, save + reopen.
/// </summary>
public static class DocxFieldEditTest
{
    private const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"H1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };

    public static void Run()
    {
        TestReport.Step("Docx fields: a counter put in, captions, undo, journal, save");
        RunCounters();
        RunPlaces();
        RunCaptions();
        RunCaptionsOfTables();
    }

    private static string P(string text, string properties = "") => $"<w:p>{(properties.Length > 0 ? $"<w:pPr>{properties}</w:pPr>" : "")}<w:r><w:t>{text}</w:t></w:r></w:p>";
    private static string Cell(string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"4680\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc>";
    private static string Table(params string[] cells) => $"<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4680\"/></w:tblGrid>{string.Concat(cells.Select(cell => $"<w:tr>{Cell(cell)}</w:tr>"))}</w:tbl>";
    private static string Body(DocxWindowedDocument document) => string.Join("\n", Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
    private static string Shown(DocxWindowedDocument document, int block) =>
        System.Net.WebUtility.HtmlDecode(Regex.Replace(document.RenderBlocks(block, 1)[0].Html, "<[^>]*>", ""));

    /// <summary>The text as shown, a field's code counting none.</summary>
    private static string Text(DocxWindowedDocument document, int block) => document.ParagraphText(block, keepsCodes: true);

    private static void CheckIndex(DocxWindowedDocument document, string what)
    {
        bool scan = document.LiveIndexMatchesFreshScan(out string problem);
        bool tree = document.LiveTreeMatchesIndex(out string treeProblem);
        TestReport.Check(scan && tree, $"{what}: the index is what a fresh scan gives. {problem}{treeProblem}");
    }

    private static bool IsRefused(Action edit)
    {
        try { edit(); return false; }
        catch (DocxEditRefusedException) { return true; }
    }

    /// <summary>The document edited by <paramref name="edits"/>: every edit undone and made again byte for byte, replayed from its journal, saved and opened.</summary>
    private static void With(string name, string body, Action<DocxWindowedDocument> edits)
    {
        string path = DocxFormatEditTest.WritePackage($"field-edit-{name}.docx", Styles, body), journals = path + "-journals", expected;
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            string original = Body(document);
            edits(document);
            expected = Body(document);
            CheckIndex(document, name);
            int steps = 0;
            while (document.CanUndo) { document.Undo(); steps++; }
            TestReport.Check(Body(document) == original, $"{name}: {steps} undone, the body as it was");
            CheckIndex(document, name + " undone");
            while (document.CanRedo) document.Redo();
            TestReport.Check(Body(document) == expected, $"{name}: made again");
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, InMemory))
        {
            recovered.ScanAhead(int.MaxValue);
            TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && Body(recovered) == expected, $"{name}: replayed from the journal");
            recovered.SaveEdits();
        }
        using DocxWindowedDocument saved = DocxWindowedDocument.Open(path, InMemory);
        saved.ScanAhead(int.MaxValue);
        TestReport.Check(Body(saved) == expected, $"{name}: saved and opened");
    }

    private static void RunCounters() => With("counters", P("Head", "<w:pStyle w:val=\"H1\"/>") + P("one two", "<w:jc w:val=\"center\"/>") + "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r></w:p><w:p/>" + P("end"), document =>
    {
        DocxEditOutcome first = document.ApplyParagraphEdit(1, new DocxInsertField(4, "SEQ Letter"));
        TestReport.Check(Text(document, 1) == "one 1two" && first is { CaretBlock: 1, CaretOffset: 5 }, "in the middle of a run: " + Text(document, 1) + " caret " + first.CaretOffset);
        document.ApplyParagraphEdit(2, new DocxInsertField(4, @"SEQ Letter \* hebrew1"));
        TestReport.Check(Text(document, 2) == "boldב" && Regex.Matches(document.BlockXml(2), "<w:b/>").Count == 6, "the next one, in the look of the text before it: " + document.BlockXml(2));
        document.ApplyParagraphEdit(3, new DocxInsertField(0, @"SEQ Letter \r 7"));
        document.ApplyParagraphEdit(4, new DocxInsertField(3, @"SEQ Letter \c"));
        TestReport.Check(Text(document, 3) == "7" && Text(document, 4) == "end7", "set to 7 in an empty paragraph, repeated in the next: " + Text(document, 3) + ", " + Text(document, 4));
        document.ApplyParagraphEdit(1, new DocxInsertField(0, "SEQ Letter"));
        TestReport.Check(Text(document, 1) == "1one 1two" && Shown(document, 1) == "1one 2two" && Shown(document, 2) == "boldג", "one put in before them: those after it count on when drawn: " + Shown(document, 1) + ", " + Shown(document, 2));
        document.ApplyParagraphEdit(0, new DocxInsertField(1, "SEQ Letter", EndBlock: 1, EndOffset: 1));
        TestReport.Check(Text(document, 0) == "H1one 1two" && document.BlockCount == 4, "in place of a selection over two paragraphs: " + Text(document, 0));
        document.Undo();
        TestReport.Check(Text(document, 0) == "Head" && Text(document, 1) == "1one 1two", "one undo brings the selection back");
        TestReport.Check(IsRefused(() => document.ApplyParagraphEdit(1, new DocxInsertField(0, "SEQ\tA", EndBlock: 1, EndOffset: 2))) && Text(document, 1) == "1one 1two", "a code with a tab is refused, the selection stays");
    });

    private static void RunPlaces()
    {
        string field = DocxFieldWriter.Complex("w:", "SEQ A", "12");
        With("places", $"<w:p><w:r><w:t>a</w:t></w:r>{field}<w:r><w:t>b</w:t></w:r></w:p><w:p>{field}</w:p>", document =>
        {
            TestReport.Check(IsRefused(() => document.ApplyParagraphEdit(0, new DocxInsertField(2, "SEQ B"))), "not inside a field's result");
            document.ApplyParagraphEdit(0, new DocxInsertField(3, "SEQ B"));
            document.ApplyParagraphEdit(0, new DocxInsertField(1, "SEQ C"));
            document.ApplyParagraphEdit(1, new DocxInsertField(0, "SEQ D"));
            document.ApplyParagraphEdit(1, new DocxInsertField(3, "SEQ E"));
            string[] Codes(int block) => Regex.Matches(document.BlockXml(block), "begin|SEQ .|end\"").Select(match => match.Value.TrimEnd('"')).ToArray();
            TestReport.Check(string.Join(" ", Codes(0)) == "begin SEQ C end begin SEQ A end begin SEQ B end", "at a field's edges: beside it: " + string.Join(" ", Codes(0)));
            TestReport.Check(string.Join(" ", Codes(1)) == "begin SEQ D end begin SEQ A end begin SEQ E end", "at the edges of a paragraph that is all a field: " + string.Join(" ", Codes(1)));
        });
    }

    private static void RunCaptions() => With("captions", P("one") + P("two", "<w:bidi/>") + P("three", "<w:sectPr><w:pgSz w:w=\"9000\" w:h=\"9000\"/></w:sectPr>") + P("four") + P("five"), document =>
    {
        DocxEditOutcome below = document.ApplyParagraphEdit(0, new DocxInsertCaption(1, Above: false, "Figure", "a title"));
        TestReport.Check(below is { CaretBlock: 0, CaretOffset: 1 } && Text(document, 0) == "one" && Text(document, 1) == "Figure 1: a title", "below a paragraph: " + Text(document, 1));
        TestReport.Check(document.BlockXml(1).StartsWith("<w:p><w:pPr><w:pStyle w:val=\"Caption\"/></w:pPr><w:r><w:t xml:space=\"preserve\">Figure </w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> SEQ Figure \\* ARABIC </w:instrText></w:r>", StringComparison.Ordinal), "as Word writes it: " + document.BlockXml(1));
        TestReport.Check(document.RenderBlocks(1, 1)[0].Html.Contains("italic"), "drawn in the style it brought");
        DocxEditOutcome above = document.ApplyParagraphEdit(0, new DocxInsertCaption(0, Above: true, "Figure"));
        TestReport.Check(above is { CaretBlock: 1, CaretOffset: 0 } && Text(document, 0) == "Figure 1" && Shown(document, 2) == "Figure 2: a title", "above one, before the other: no separator without a title, the other counts on: " + Text(document, 0) + " / " + Shown(document, 2));
        document.ApplyParagraphEdit(3, new DocxInsertCaption(0, Above: false, "איור", "כותרת", "hebrew1", " - "));
        TestReport.Check(Text(document, 4) == "איור א - כותרת" && document.BlockXml(4).Contains("<w:pStyle w:val=\"Caption\"/><w:bidi/></w:pPr>") && Regex.Matches(document.BlockXml(4), "<w:rtl/>").Count == 7, "Hebrew, right-to-left: " + document.BlockXml(4));
        document.ApplyParagraphEdit(5, new DocxInsertCaption(0, Above: false, "Figure", "x", NumberFirst: true, NumberSeparator: ". "));
        TestReport.Check(Text(document, 6) == "3. Figure: x" && document.BlockXml(6).Contains("<w:sectPr>") && !document.BlockXml(5).Contains("sectPr"), "the number first; below a section's last paragraph the caption ends the section: " + Text(document, 6));
        document.ApplyParagraphEdit(7, new DocxInsertCaption(0, Above: false, "", "only a title"));
        TestReport.Check(Text(document, 8) == "only a title" && !document.BlockXml(8).Contains("fldChar"), "no label: the title alone");
        document.ApplyParagraphEdit(9, new DocxInsertCaption(0, Above: false, "my label"));
        TestReport.Check(Text(document, 10) == "my label 1" && document.BlockXml(10).Contains("> SEQ my_label \\* ARABIC <"), "a label with a space, its counter named as Word names it: " + document.BlockXml(10));
        foreach (DocxInsertCaption bad in new DocxInsertCaption[] { new(0, true, " "), new(0, true, "a\"b"), new(0, true, ""), new(0, true, "A", "x\ny"), new(0, true, "A", NumberFormat: "nothing") })
            TestReport.Check(IsRefused(() => document.ApplyParagraphEdit(0, bad)), $"refused: label \"{bad.Label}\", format {bad.NumberFormat}");
    });

    private static void RunCaptionsOfTables() => With("table-captions", P("before") + Table(P("a") + P("b"), Table(P("in")) + P("c") + P("d")) + P("after"), document =>
    {
        DocxEditOutcome above = document.ApplyParagraphEdit(1, new DocxInsertCaption(0, Above: true, "Table", "t"));
        TestReport.Check(above is { CaretBlock: 2, CaretOffset: 0 } && Text(document, 1) == "Table 1: t" && document.BlockXml(1).Contains("<w:keepNext/>"), "above a table: kept with it: " + document.BlockXml(1));
        document.ApplyParagraphEdit(2, new DocxInsertCaption(0, Above: false, "Table", "u"));
        string table = document.BlockXml(2);
        TestReport.Check(Text(document, 3) == "Table 2: u" && Regex.Matches(table, "keepNext").Count == 1 && Regex.IsMatch(table, "<w:keepNext/></w:pPr><w:r><w:t>d<"), "below it: only the last cell's last paragraph is kept with the next: " + table);
        int inner = Text(document, 2).IndexOf("in", StringComparison.Ordinal);
        DocxEditOutcome nested = document.ApplyParagraphEdit(2, new DocxInsertCaption(inner, Above: true, "Table"));
        string text = Text(document, 2);
        TestReport.Check(text.Contains("Table 2") && text.Substring(nested.CaretOffset, 2) == "in" && Shown(document, 3) == "Table 3: u", "a table in a cell: its own caption, in the cell, the later one counts on: " + text.Replace('\r', '/').Replace('\x07', '|'));
        CheckIndex(document, "caption in a cell");
        document.ApplyParagraphEdit(2, new DocxInsertCaption(0, Above: false, "Figure", OfParagraph: true));
        TestReport.Check(Text(document, 2).StartsWith("a\rFigure 1\rb", StringComparison.Ordinal), "of a paragraph in a cell: " + Text(document, 2).Replace('\r', '/').Replace('\x07', '|'));
        document.ApplyParagraphEdit(2, new DocxInsertField(1, "SEQ Letter"));
        TestReport.Check(Text(document, 2).StartsWith("a1\rFigure 1\rb", StringComparison.Ordinal), "a counter in a cell");
    });
}
