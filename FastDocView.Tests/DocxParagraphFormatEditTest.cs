using FastDocView.Docx;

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
        TestReport.Check(!all.Contains("w:left") && !all.Contains("hanging"), "a list item keeps its list's indent (direct indent dropped)");
        string removed = DocxParagraphPropertyXml.Apply(all, new DocxParagraphFormat { Alignment = "", Shading = "", Borders = "none", List = "none", RightToLeft = false }, context);
        TestReport.Check(removed == $"<w:p {W}><w:pPr><w:pStyle w:val=\"x\"/><w:spacing w:before=\"240\" w:after=\"0\" w:line=\"360\" w:lineRule=\"auto\"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>",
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
        public (int IndentStart, bool RightToLeft) StyleLook(string? styleId) => (0, false);
        public (bool IsList, int NumId, int Level) ListOf(string? styleId, int numId, int level) => numId > 0 ? (true, numId, Math.Max(0, level)) : (false, 0, 0);
        public int ListNumId => 7;
    }

    private static bool IsParagraph(DocxWindowedDocument document, int block) =>
        System.Text.RegularExpressions.Regex.IsMatch(document.BlockXml(block).TrimStart(), "^<w:p[ >/]");

    private static void RunDocumentChecks()
    {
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
