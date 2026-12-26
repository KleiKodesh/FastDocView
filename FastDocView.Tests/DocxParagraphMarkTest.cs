using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>Paragraph marks and properties at a format, Enter, a join and typing in an empty line: what a command does as in LibreOffice, what is written as Word writes it (NOTES.md "Editing: paragraph marks and properties"; WordEditFidelity compares with Word itself).</summary>
public static class DocxParagraphMarkTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string Bold = "<w:rPr><w:b/><w:bCs/></w:rPr>", Red = "<w:rPr><w:color w:val=\"FF0000\"/></w:rPr>";
    private static string R(string text, string look = "") => $"<w:r>{look}<w:t>{text}</w:t></w:r>";
    private static string P(string content, string properties = "") => $"<w:p {W}>{(properties.Length == 0 ? "" : $"<w:pPr>{properties}</w:pPr>")}{content}</w:p>";

    public static void Run()
    {
        TestReport.Step("Docx paragraph marks and properties: format, Enter, joins, typing in an empty line");
        var bold = new DocxRunFormat(Bold: true);
        Is(DocxParagraphFormatter.FormatRange(P(R("ab")), 0, int.MaxValue, bold), P(R("ab", Bold), Bold), "a range past the paragraph formats its mark");
        Is(DocxParagraphFormatter.FormatRange(P(R("ab")), 2, int.MaxValue, bold), P(R("ab"), Bold), "a range from the paragraph's end on formats the mark alone");
        Is(DocxParagraphFormatter.FormatRange(P(R("ab")), 0, 2, bold), P(R("ab", Bold)), "a range to the text's end leaves the mark");
        string entry = $"<w:hyperlink w:anchor=\"a\">{R("cd")}<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>PAGEREF a</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{R("7")}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:hyperlink>";
        string coded = P(R("ab") + entry + R("efgh"), "<w:bidi/>");
        Is(DocxParagraphFormatter.FormatRange(coded, DocxParagraphEditor.Text(coded).Length - 2, int.MaxValue, bold), P(R("ab") + entry + R("ef") + R("gh", Bold), "<w:bidi/>" + Bold), "from inside a word after a link with a page number: that word's end and the mark, nothing before");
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
        split = Enter(P(R("ab", Red)), 2);
        Is(split[0] + split[1], P(R("ab", Red), Red) + P($"<w:r>{Red}</w:r>"), "Enter after coloured text whose paragraph's mark is plain: the text's look goes on (LibreOffice)");
        List<string> Pasted(params string[] lines) => DocxParagraphEditor.ReplaceRange([P(R("ab", Red))], 2, 2, lines);
        Is(string.Concat(Pasted("1", "2", "3", "4")), P(R("ab1", Red), Red) + P(R("2", Red), Red) + P(R("3", Red), Red) + P(R("4", Red)), "lines pasted there all have its look, the last one's mark is the paragraph's own");
        Is(string.Concat(Pasted("1", "2", "")), P(R("ab1", Red), Red) + P(R("2", Red), Red) + P($"<w:r>{Red}</w:r>"), "an empty last line has it too");
        Is(string.Concat(Pasted("1", "", "3")), P(R("ab1", Red), Red) + P($"<w:r>{Red}</w:r>", Red) + P(R("3", Red)), "an empty line between them has the text's");

        const string NoteMark = "<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"2\"/></w:r>";
        Is(DocxParagraphFormatter.FormatRange(P(NoteMark), 0, int.MaxValue, new DocxRunFormat(Clear: true)), P(NoteMark), "a note's mark alone in its line keeps its look");
        string link = "<w:hyperlink w:anchor=\"a\">" + R("link") + "</w:hyperlink>", added = $"<w:ins w:id=\"1\">{R("added")}</w:ins>", held = $"<w:sdt><w:sdtContent>{R("held")}</w:sdtContent></w:sdt>";
        foreach ((string content, bool taken, string what) in new[]
                 {
                     (R("ab"), true, "text alone"), (R("a") + link + R("b"), false, "a link's first letters"), (R("ab") + "<w:bookmarkEnd w:id=\"1\"/>", true, "a marker after the text"),
                     (R("ab") + link, false, "a link after the text"), (link + R("ab"), false, "a link before the text"), (R("ab") + added, false, "a tracked insertion after the text"),
                     (R("ab") + held, false, "a content control after the text"), (R("ab") + NoteMark, false, "a note's mark after the text"),
                 })
            TestReport.Check(DocxParagraphMark.IsTakenBy(P(content), 0, 2, bold) == taken, $"the mark is {(taken ? "" : "not ")}taken by a range over {what}");
        // a link's text is the paragraph's: all of it is all, wherever the link stands
        foreach (string content in new[] { R("a") + link + R("b"), R("ab") + link, link + R("ab"), link })
            TestReport.Check(DocxParagraphMark.IsTakenBy(P(content), 0, DocxParagraphEditor.Text(P(content)).Length, bold) && !DocxParagraphMark.IsTakenBy(P(content), 1, DocxParagraphEditor.Text(P(content)).Length, bold),
                             "all of a text with a link takes the mark: " + content);
        string cell = $"<w:tbl {W}><w:tr><w:tc>{P(R("ab"))}</w:tc><w:tc>{P(R("cd") + link)}</w:tc></w:tr></w:tbl>";
        int Taken(DocxRunFormat format, int from, int to) { int marks = 0; DocxTableEditor.EditParagraphs(DocxTableText.Read(cell, keepsCodes: true), from, to, (xml, start, end, _) => { if (end == int.MaxValue || DocxParagraphMark.IsTakenBy(xml, start, end, format)) marks++; return xml; }); return marks; }
        TestReport.Check(Taken(bold, 0, 2) == 1 && Taken(new DocxRunFormat { GrowSteps = 1 }, 0, 2) == 0 && Taken(bold, 3, 5) == 0 && Taken(bold, 0, 5) == 1 && Taken(bold, 3, DocxTableText.Read(cell).Text.Length) == 1 && Taken(bold, 0, DocxTableText.Read(cell).Text.Length) == 2, "a cell's mark: all its text alone, not Grow Font, not up to a link; whole cells");

        const string Changed = "<w:pPrChange w:id=\"3\"><w:pPr/></w:pPrChange>";
        split = Enter(P(R("ab"), "<w:jc w:val=\"center\"/>" + Changed), 1);
        Is(split[0] + split[1], P(R("a"), "<w:jc w:val=\"center\"/>") + P(R("b"), "<w:jc w:val=\"center\"/>"), "Enter ends the tracked change of the properties, in both halves");
        split = Enter(P(R("ab"), Changed), 1);
        Is(split[0] + split[1], P(R("a")) + P(R("b")), "the same when it was all there was");
        split = Enter(P(R("ab"), "<w:keepNext/><w:keepLines w:val=\"0\"/><w:pageBreakBefore/><w:jc w:val=\"center\"/>"), 1);
        Is(split[0] + split[1], P(R("a"), "<w:keepNext/><w:keepLines w:val=\"0\"/><w:pageBreakBefore/><w:jc w:val=\"center\"/>") + P(R("b"), "<w:jc w:val=\"center\"/>"), "Enter: the page break, keep with next and keep lines stay with the first half");
        split = Enter(P(R("ab"), "<w:pageBreakBefore/>"), 0);
        Is(split[0] + split[1], P("<w:r></w:r>", "<w:pageBreakBefore/>") + P(R("ab")), "Enter at the start: the break stays before the new line");
        split = DocxParagraphEditor.ReplaceRange([P(R("ab"), "<w:pageBreakBefore/>")], 1, 1, ["x", "y", "z"]);
        TestReport.Check(split.Count == 3 && split[0].Contains("pageBreakBefore") && !split[1].Contains("pageBreakBefore") && !split[2].Contains("pageBreakBefore"), "lines pasted: one page break, before the first");

        string centered = P(R("one"), "<w:jc w:val=\"center\"/>"), indented = P(R("two"), "<w:ind w:left=\"720\"/>");
        Is(DocxParagraphEditor.Join(centered, indented), P(R("one") + R("two"), "<w:jc w:val=\"center\"/>"), "a join keeps the first paragraph's properties");
        Is(DocxParagraphEditor.Join(P("", "<w:jc w:val=\"center\"/>"), indented), indented, "an empty first paragraph leaves them to the second");
        Is(DocxParagraphEditor.Join(P("", "<w:jc w:val=\"center\"/>"), P("", "<w:ind w:left=\"720\"/>")), P("", "<w:jc w:val=\"center\"/>"), "two empty ones: the first one's");
        Is(DocxParagraphEditor.Join(P("", "<w:pageBreakBefore/><w:jc w:val=\"center\"/>"), indented), P(R("two"), "<w:pageBreakBefore/><w:ind w:left=\"720\"/>"), "the empty first one's page break stays");
        Is(DocxParagraphEditor.Join(P(""), P(R("two"), "<w:pageBreakBefore/><w:ind w:left=\"720\"/>")), indented, "the second one's goes");
        Is(DocxParagraphEditor.Join(P("<w:r></w:r>"), P(R("two"))), P("<w:r></w:r>" + R("two")), "an empty run is no content");
        TestReport.Check(DocxParagraphEditor.Join(P("<w:hyperlink w:anchor=\"a\">" + R("link") + "</w:hyperlink>", "<w:jc w:val=\"center\"/>"), indented).Contains("<w:jc "), "a paragraph of a link alone is not an empty one");
        string over = DocxParagraphEditor.ReplaceRange([centered, indented], 0, 1, ["X"])[0];
        TestReport.Check(over.Contains("<w:ind ") && !over.Contains("<w:jc ") && DocxParagraphEditor.Text(over) == "Xwo", "a range from the first paragraph's start leaves the last one's properties: " + over);
        over = DocxParagraphEditor.ReplaceRange([centered, indented], 0, 3, ["X"])[0];
        TestReport.Check(over.Contains("<w:jc ") && !over.Contains("<w:ind ") && DocxParagraphEditor.Text(over) == "X", "one over both whole: the first one's: " + over);
        over = DocxParagraphEditor.ReplaceRange([centered, indented], 1, 1, ["X"])[0];
        TestReport.Check(over.Contains("<w:jc ") && !over.Contains("<w:ind ") && DocxParagraphEditor.Text(over) == "oXwo", "one from inside it keeps the first one's: " + over);

        RunDocumentChecks();
        RunCellsAndSizesChecks();
        RunStyleChecks();
        RunSelectionEndChecks();
    }

    private static void RunDocumentChecks()
    {
        string styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"H\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"T\"><w:name w:val=\"Own title\"/><w:basedOn w:val=\"H\"/><w:next w:val=\"H\"/></w:style>";
        string path = DocxFormatEditTest.WritePackage("paragraph-marks-v1.docx", styles,
            $"<w:p><w:pPr><w:pStyle w:val=\"H\"/><w:keepNext/><w:pageBreakBefore/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:bidi/><w:spacing w:before=\"600\"/><w:outlineLvl w:val=\"0\"/></w:pPr>{R("title", Red)}</w:p><w:p><w:pPr><w:pStyle w:val=\"T\"/></w:pPr>{R("own")}</w:p><w:p>{R("last")}</w:p>");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string original = string.Concat(Enumerable.Range(0, 3).Select(document.BlockXml));
        void Enter(int block, int at) => document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(at, block, at, ["", ""]));
        const string Next = "<w:p><w:pPr><w:bidi/><w:spacing w:before=\"600\"/><w:outlineLvl w:val=\"0\"/></w:pPr><w:r>" + Red + "</w:r></w:p>";
        Enter(0, 5);
        TestReport.Check(document.BlockXml(1) == Next, "Enter at a heading's end: the style's next one, the direct properties and the look kept, but the page break, keep with next and an outline paragraph's list: " + document.BlockXml(1));
        document.Undo();
        (int run, int within) = DocxParagraphEditor.RunAt(document.BlockXml(0), 5);
        document.ApplyParagraphEdit(0, new DocxParagraphSplit(run, within));
        TestReport.Check(document.BlockXml(1) == Next, "the page's Enter, a split, does the same: " + document.BlockXml(1));
        document.Undo();
        string Typed(int block, int at, DocxParagraphEdit edit, string look, int into, string text)
        {
            string before = document.BlockXml(block);
            document.ApplyParagraphEdit(block, edit);
            if (text.Length > 0) document.ApplyParagraphEdit(into, new DocxParagraphReplaceText(at, 0, text));
            string made = string.Concat(Enumerable.Range(block, document.BlockCount - block).Select(document.BlockXml).Where(xml => xml.StartsWith("<w:p", StringComparison.Ordinal)));
            while (document.CanUndo) document.Undo();
            TestReport.Check(document.BlockXml(block) == before, look + ": undone");
            return made;
        }
        var chosen = new DocxRunFormat(Bold: true);
        string entered = Typed(2, 0, new DocxParagraphEnter(4, chosen), "a look chosen before Enter at the end", 3, "x");
        TestReport.Check(entered == $"<w:p><w:pPr>{Bold}</w:pPr>{R("last")}</w:p><w:p><w:pPr>{Bold}</w:pPr>{R("x", Bold)}</w:p>", "a look chosen before Enter at a paragraph's end: both marks and what is typed next: " + entered);
        entered = Typed(2, 0, new DocxParagraphEnter(2, chosen), "a look chosen before Enter inside", 3, "x");
        TestReport.Check(entered == $"<w:p><w:pPr>{Bold}</w:pPr>{R("la")}</w:p><w:p>{R("xst")}</w:p>", "inside one: the new mark alone: " + entered);
        entered = Typed(2, 0, new DocxParagraphReplaceText(4, 0, "x", Format: chosen), "a look chosen before a letter at the end", 2, "");
        TestReport.Check(entered.StartsWith($"<w:p><w:pPr>{Bold}</w:pPr>{R("last")}{R("x", Bold)}</w:p>", StringComparison.Ordinal), "typed with a look chosen at the end: the mark has it too: " + entered);
        entered = Typed(2, 0, new DocxParagraphReplaceText(2, 0, "x", Format: chosen), "a look chosen before a letter inside", 2, "");
        TestReport.Check(!entered.Contains("<w:pPr>"), "typed inside: the mark is left: " + entered);
        document.ApplyParagraphEdit(0, new DocxParagraphSplit(run, within));
        Enter(2, 3);
        TestReport.Check(document.BlockXml(3).Contains("<w:pStyle w:val=\"H\"/>"), "a next style that is not the default one");
        Enter(0, 2);
        TestReport.Check(document.BlockXml(1).Contains("<w:pStyle w:val=\"H\"/>") && document.BlockXml(1).Contains("w:before"), "Enter inside a heading: both halves headings");
        while (document.CanUndo) document.Undo();
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, 5, ""));
        Enter(0, 0);
        TestReport.Check(document.BlockXml(0).Contains("<w:pStyle w:val=\"H\"/>") && !document.BlockXml(1).Contains("pStyle"), "Enter in an empty heading: the next style too: " + document.BlockXml(1));
        while (document.CanUndo) document.Undo();
        RunPastedLinesChecks(styles);
        document.ApplyParagraphEdit(2, new DocxParagraphFormatRange(0, 2, 4, new DocxRunFormat(Bold: true)));
        TestReport.Check(document.BlockXml(2) == $"<w:p><w:pPr>{Bold}</w:pPr>{R("last", Bold)}</w:p>", "a format over all of one paragraph's text formats its mark: " + document.BlockXml(2));
        document.Undo();
        document.ApplyParagraphEdit(1, new DocxParagraphFormatRange(0, 2, 4, new DocxRunFormat(Bold: true)));
        TestReport.Check(document.BlockXml(1).Contains("<w:pPr><w:pStyle w:val=\"T\"/>" + Bold) && document.BlockXml(2) == $"<w:p>{R("last", Bold)}</w:p>", "over several paragraphs to the last text's end (a drag): the last mark left: " + document.BlockXml(2));
        document.Undo();
        document.ApplyParagraphEdit(1, new DocxParagraphFormatRange(0, 2, 4, new DocxRunFormat(Bold: true), ToDocumentEnd: true));
        TestReport.Check(document.BlockXml(1).Contains("<w:pPr><w:pStyle w:val=\"T\"/>" + Bold) && document.BlockXml(2) == $"<w:p><w:pPr>{Bold}</w:pPr>{R("last", Bold)}</w:p>", "on to the document's end (select all): every mark");
        document.Undo();
        document.ApplyParagraphEdit(2, new DocxParagraphFormatRange(2, 2, 4, new DocxRunFormat(Bold: true), ToDocumentEnd: true));
        TestReport.Check(document.BlockXml(2) == $"<w:p><w:pPr>{Bold}</w:pPr>{R("la")}{R("st", Bold)}</w:p>", "from inside the last paragraph on to the document's end: its mark: " + document.BlockXml(2));
        document.Undo();
        document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 1, 3, new DocxRunFormat(Bold: true)));
        TestReport.Check(document.BlockXml(0).Contains(Bold + "</w:pPr>") && !document.BlockXml(1).Contains(Bold + "</w:pPr>"), "to another paragraph's end: every mark but the last one's");
        document.Undo();
        TestReport.Check(string.Concat(Enumerable.Range(0, 3).Select(document.BlockXml)) == original, "undone to the same bytes");
    }

    /// <summary>A style over direct formatting, as LibreOffice puts it (<see cref="DocxStylePut"/>).</summary>
    private static void RunStyleChecks()
    {
        const string Styled = "<w:pStyle w:val=\"H\"/>", List = "<w:numPr><w:ilvl w:val=\"1\"/><w:numId w:val=\"1\"/></w:numPr>", NoList = "<w:numPr><w:numId w:val=\"0\"/></w:numPr>";
        string Put(string paragraph, bool hasList = false) => new DocxStylePut("H", hasList, "N").Apply(paragraph);
        void Is(string made, string expected, string what) => TestReport.Check(made == expected, "a style: " + what + (made == expected ? "" : $": {made}"));
        Is(Put(P(R("ab"), "<w:pStyle w:val=\"X\"/><w:keepNext/><w:pageBreakBefore/>" + List + "<w:bidi/><w:jc w:val=\"center\"/><w:outlineLvl w:val=\"2\"/><w:sectPr/>")), P(R("ab"), Styled + "<w:pageBreakBefore/>" + List + "<w:bidi/><w:sectPr/>"),
           "the direct paragraph properties go; the page break, the list, the writing direction and the section stay");
        Is(Put(P(R("ab"), "<w:pageBreakBefore w:val=\"0\"/>" + NoList)), P(R("ab"), Styled), "a break and a list written as none go");
        Is(Put(P(R("ab"), List), hasList: true), P(R("ab"), Styled), "one with a list of its own takes the place of the paragraph's");
        Is(Put(P(R("ab"), Styled + List + "<w:jc w:val=\"center\"/>"), hasList: true), P(R("ab"), Styled + List), "the same style again leaves it");
        Is(new DocxStylePut(null, true, "N").Apply(P(R("ab"), List)), P(R("ab"), List), "the default style again too, not named by the paragraph");
        Is(Put(P(R("abc", Bold) + R("def"))), P(R("abc", Bold) + R("def"), Styled), "bold on a part stays");
        Is(Put(P(R("abcdefgh", Bold) + R("i"))), P(R("abcdefgh", Bold) + R("i"), Styled), "on all but one letter too");
        Is(Put(P(R("abc", Bold) + R("def", Bold), Bold)), P(R("abc") + R("def"), Styled), "on all of the text it goes, the mark's too");
        Is(Put(P(R("ab"), Red)), P(R("ab"), Styled), "the mark's look goes whatever the text has");
        Is(Put(P(R("abc", "<w:rPr><w:b/><w:i/></w:rPr>") + R("def", "<w:rPr><w:i/></w:rPr>"))), P(R("abc", "<w:rPr><w:b/><w:i/></w:rPr>") + R("def", "<w:rPr><w:i/></w:rPr>"), Styled), "two looks that share a property stay as they are");
        Is(Put(P(R("abc", "<w:rPr><w:i/><w:b/></w:rPr>") + R("def", "<w:rPr><w:b/><w:i/></w:rPr>"))), P(R("abc") + R("def"), Styled), "one look written in two orders is one");
        Is(Put(P(R("abcd", "<w:rPr><w:rStyle w:val=\"C\"/><w:b/></w:rPr>") + R("ef", "<w:rPr><w:b/></w:rPr>"))), P(R("abcd", "<w:rPr><w:rStyle w:val=\"C\"/></w:rPr>") + R("ef"), Styled), "a character style stays, the look on it goes");
        Is(Put(P(R("abcd", "<w:rPr><w:b/><w:highlight w:val=\"yellow\"/><w:rtl/><w:lang w:val=\"en-US\"/></w:rPr>"))), P(R("abcd", "<w:rPr><w:rtl/></w:rPr>"), Styled), "highlight and language go, the run's direction stays");
        Is(Put(P(R("ab", Bold) + "<w:r><w:rPr><w:rStyle w:val=\"FootnoteReference\"/></w:rPr><w:footnoteReference w:id=\"2\"/></w:r>")).Contains("<w:b/>") ? "kept" : "gone", "kept", "a note's mark that is not bold is a part too");
        const string Raised = "<w:r><w:rPr>{0}<w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"2\"/></w:r>";
        Is(Put(P(R("ab", Bold) + string.Format(Raised, "<w:b/><w:bCs/>"))), P(R("ab") + string.Format(Raised, ""), Styled), "a note's mark stays raised, and is no other look for that");
        Is(Put(P(R("ab") + $"<w:ins w:id=\"1\">{R("cdef", Bold)}</w:ins>")), P(R("ab") + $"<w:ins w:id=\"1\">{R("cdef", Bold)}</w:ins>", Styled), "tracked insertions are its text too");
        Is(Put(P($"<w:r>{Bold}</w:r>", "<w:rPr><w:ins w:id=\"1\"/><w:b/></w:rPr>")), P("<w:r></w:r>", Styled + "<w:rPr><w:ins w:id=\"1\"/></w:rPr>"), "an empty line's look goes, that its mark is inserted stays");
        Is(new DocxStylePut("H", false, "N") is var put ? put.Apply(P(R("abcd", Bold))) + put.Apply(P(R("x", Bold) + R("long plain"))) + put.Apply(P(R("efgh", Bold))) : "", P(R("abcd"), Styled) + P(R("x", Bold) + R("long plain"), Styled) + P(R("efgh"), Styled), "each paragraph by itself");
    }

    /// <summary>An edit of whole paragraphs takes the one its range only comes to the start of too (LibreOffice: docfmt.cxx SwDoc::SetTextFormatColl); a format of text leaves it.</summary>
    private static void RunSelectionEndChecks()
    {
        const string Center = "<w:jc w:val=\"center\"/>";
        string cell(string xml) => $"<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{xml}</w:tc>";
        string body = P(R("one", Bold), Center) + P(R("two", Bold), Center) + P("", Center)
            + $"<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr>{cell(P(R("aa"), Center) + P(R("bb"), Center))}{cell(P(R("cc"), Center))}</w:tr></w:tbl>" + P("", Center);
        string path = DocxFormatEditTest.WritePackage("selection-end-v1.docx", "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"H\"><w:name w:val=\"heading 1\"/></w:style>", body);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path);
        document.ScanAhead(int.MaxValue);
        void Leaves(string what, int block, DocxParagraphEdit edit, params int[] left)
        {
            string[] before = Enumerable.Range(0, document.BlockCount).Select(document.BlockXml).ToArray();
            document.ApplyParagraphEdit(block, edit);
            int[] same = Enumerable.Range(0, 5).Where(i => document.BlockXml(i) == before[i]).ToArray();
            TestReport.Check(same.SequenceEqual(left), $"{what}: blocks {string.Join(", ", same)} left as they were");
            document.Undo();
        }
        var right = new DocxParagraphFormat { Alignment = "right" };
        Leaves("a style to the next paragraph's start", 0, new DocxParagraphSetStyle(1, "heading 1", null, 0, 0), 2, 3, 4);
        Leaves("a style to the next one's first letter", 0, new DocxParagraphSetStyle(1, "heading 1", null, 0, 1), 2, 3, 4);
        Leaves("a style at a caret", 1, new DocxParagraphSetStyle(1, "heading 1", null, 0, 0), 0, 2, 3, 4);
        Leaves("an alignment to an empty paragraph", 1, new DocxParagraphSetFormat(2, right, 0, 0), 0, 3, 4);
        Leaves("an alignment to the document's end", 0, new DocxParagraphSetFormat(4, right));
        Leaves("an alignment to a table's start", 0, new DocxParagraphSetFormat(3, right, 0, 0), 4);
        Leaves("clearing to the next one's start", 0, new DocxParagraphFormatRange(0, 1, 0, new DocxRunFormat(Clear: true), ResetParagraphs: true), 1, 2, 3, 4);
        Leaves("a style made to the next one's start", 0, new DocxParagraphCreateStyle(1, "Made", 0, 0), 2, 3, 4);
        document.ApplyParagraphEdit(3, new DocxParagraphSetFormat(3, right, 0, 3));
        string xml = document.BlockXml(3);
        TestReport.Check(Regex.Matches(xml, "\"right\"").Count == 2 && xml.LastIndexOf("\"right\"", StringComparison.Ordinal) < xml.IndexOf("bb", StringComparison.Ordinal), "in a cell the next paragraph, only come to, is taken too: " + xml);
        document.Undo();
        document.ApplyParagraphEdit(3, new DocxParagraphSetFormat(3, new DocxParagraphFormat { IndentStart = 700 }, 0, 3));
        xml = document.BlockXml(3);
        TestReport.Check(Regex.Matches(xml, "<w:ind ").Count == 2 && xml.LastIndexOf("<w:ind ", StringComparison.Ordinal) < xml.IndexOf("bb", StringComparison.Ordinal), "an indent the same: " + xml);
        document.Undo();
        RunEmptyCellAndNewStyleChecks();
        RunPlainTextChecks();
    }

    private static void Is(string made, string expected, string what) => TestReport.Check(made == expected, what + (made == expected ? "" : $": {made}"));

    /// <summary>Letters of the other direction than the run they are typed in (`type-hebrew`, back and forth): a run of their own.</summary>
    private static void RunDirectionChecks()
    {
        const string Hebrew = "<w:rPr><w:b/><w:rtl/><w:lang w:bidi=\"he-IL\"/></w:rPr>", Latin = "<w:rPr><w:b/><w:lang w:bidi=\"he-IL\"/></w:rPr>";
        string Runs(string xml) => string.Join("|", Regex.Matches(xml, "<w:r>.*?</w:r>").Cast<Match>().Select(run => (run.Value.Contains("<w:rtl/>") ? "R:" : "L:") + Regex.Replace(run.Value, "<[^>]*>", "")).Where(run => run.Length > 2));
        void Typed(string look, string text, int at, string put, string expected) =>
            Is(Runs(DocxParagraphEditor.ReplaceText($"<w:p><w:r>{look}<w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>", at, 0, put)), expected, $"\"{put}\" typed in \"{text}\"");
        Typed(Hebrew, "שלום לכל", 5, "Word ", "R:שלום |L:Word|R: לכל");
        Typed(Hebrew, "שלום לכל", 5, "רב ", "R:שלום רב לכל");
        Typed(Hebrew, "שלום לכל", 5, "two words 12, ", "R:שלום |L:two words 12|R:, לכל");
        Typed(Hebrew, "שלום", 4, "a ב c", "R:שלום|L:a|R: ב |L:c");
        Typed(Latin, "one two", 4, "שָׁלוֹם ", "L:one |R:שָׁלוֹם|L: two");
        Typed(Latin, "one two", 4, "12 ", "L:one 12 two");
        Typed("", "one two", 7, "שלום", "L:one two|R:שלום");
        string one = DocxParagraphEditor.ReplaceText($"<w:p><w:r>{Hebrew}<w:t>שלום</w:t></w:r></w:p>", 2, 0, "x");
        TestReport.Check(one.Contains($"<w:r>{Latin}<w:t>x</w:t></w:r>") && Regex.Matches(one, Regex.Escape(Hebrew)).Count == 2, "the rest of the look stays, in its order: " + one);
        one = DocxParagraphEditor.ReplaceText(one, 3, 0, "yz");
        Is(Runs(one), "R:של|L:xyz|R:ום", "typed on");
        // the runs do not depend on how the keys were sent: a word at a time (the page's typing) as all at once (GetPseudoCharRuns cuts the whole text)
        void Sent(string look, string text, string expected, params string[] words)
        {
            string xml = $"<w:p><w:r>{look}<w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";
            foreach (string word in words) xml = DocxParagraphEditor.ReplaceText(xml, DocxParagraphEditor.Text(xml).Length, 0, word);
            Is(Runs(xml), expected, $"\"{string.Join("|", words)}\" typed after \"{text}\"");
        }
        Sent(Hebrew, "גופן ", "R:גופן |L:abc def", "abc ", "def");
        Sent(Hebrew, "גופן ", "R:גופן |L:abc def, ghi 12|R: ", "abc ", "def, ", "ghi ", "12 ");
        Sent(Hebrew, "גופן ", "R:גופן |L:abc|R: ועוד |L:def", "abc ", "ועוד ", "def");
        Sent(Hebrew, "גופן ", "R:גופן |L:abc|R: , ", "abc ", ", ");
        Sent(Latin, "one ", "L:one |R:שלום לכל|L: two", "שלום ", "לכל ", "two");
        string styled = DocxParagraphEditor.ReplaceText($"<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>abc</w:t></w:r><w:r>{Hebrew}<w:t xml:space=\"preserve\"> </w:t></w:r></w:p>", 4, 0, "def");
        Is(Runs(styled), "L:abc|L: def", "beside a run of another look, the space goes with the letters in a run of its own look");
        List<string> lines = DocxParagraphEditor.ReplaceRange([$"<w:p><w:r>{Hebrew}<w:t>שלום</w:t></w:r></w:p>"], 4, 4, ["", "אחד", "two", "שלוש", "four"]);
        Is(string.Join("/", lines.Select(Runs)), "R:שלום/R:אחד/L:two/R:שלוש/L:four", "pasted lines, each by its letters");
    }

    /// <summary>Plain text whose mark has a look of its own: what goes on after it is plain (`paste-bold-mark-end`); all of a look typed over keeps it (`note-type-over-look`).</summary>
    private static void RunPlainTextChecks()
    {
        const string Bold = "<w:rPr><w:b/></w:rPr>";
        List<string> made = DocxParagraphEditor.ReplaceRange([$"<w:p><w:pPr>{Bold}</w:pPr><w:r><w:t>plain</w:t></w:r></w:p>"], 5, 5, ["one", "two", "three"]);
        TestReport.Check(made.Count == 3 && made.All(xml => !Regex.Replace(xml, "<w:pPr>.*?</w:pPr>", "").Contains("<w:b/>")), "lines put after plain text are plain, whatever the mark's look: " + string.Join(" ", made));
        made = DocxParagraphEditor.ReplaceRange([$"<w:p><w:pPr>{Bold}</w:pPr></w:p>"], 0, 0, ["", "two"]);
        TestReport.Check(made.Count == 2 && Regex.Replace(made[1], "<w:pPr>.*?</w:pPr>", "").Contains("<w:b/>"), "an empty paragraph's are its mark's: " + string.Join(" ", made));
        string typed = DocxParagraphEditor.ReplaceRange([$"<w:p><w:r><w:t xml:space=\"preserve\">a </w:t></w:r><w:r>{Bold}<w:t>heavy</w:t></w:r><w:r><w:t xml:space=\"preserve\"> b</w:t></w:r></w:p>"], 2, 7, ["word"])[0];
        RunDirectionChecks();
        TestReport.Check(Regex.IsMatch(typed, "<w:b/></w:rPr><w:t[^>]*>word</w:t>") && Regex.Matches(typed, "<w:r>").Count == 3, "typed over all of a look: the look stays: " + typed);
    }

    private static void RunEmptyCellAndNewStyleChecks()
    {
        const string Center = "<w:jc w:val=\"center\"/>";
        string cell(string xml) => $"<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{xml}</w:tc>";
        string table(string cells) => $"<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr>{cells}</w:tr></w:tbl>";
        string path = DocxFormatEditTest.WritePackage("selection-end-cells-v1.docx", "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>",
            table(cell(P(R("aa"))) + cell(P("", Center))) + P("") + P(R("strong", Bold), Center) + table(cell(P("") + P(R("strong", Bold), Center)) + cell(P(R("cc")))) + P(R("last")));
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path);
        document.ScanAhead(int.MaxValue);
        string EmptyCell() => document.BlockXml(0).Substring(document.BlockXml(0).LastIndexOf("<w:tc>", StringComparison.Ordinal));
        string before = EmptyCell();
        document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 0, 3, new DocxRunFormat(Clear: true), ResetParagraphs: true));
        TestReport.Check(EmptyCell() == before, "clearing a cell's line to the start of an empty cell leaves that one: " + EmptyCell());
        document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 0, 3, new DocxRunFormat(Bold: true)));
        TestReport.Check(EmptyCell() == before && document.BlockXml(0).Contains("<w:b/>"), "bold the same: " + EmptyCell());
        document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 0, int.MaxValue, new DocxRunFormat(Bold: true)));
        TestReport.Check(EmptyCell() != before, "to the table's end it is taken");
        string Made(int block, DocxParagraphEdit edit, string name)
        {
            document.ApplyParagraphEdit(block, edit);
            Match id = Regex.Match(document.BlockXml(block), "<w:pStyle w:val=\"([^\"]+)\"");
            return id.Success ? document.StyleDefinitionForTest(id.Groups[1].Value) ?? "" : "no style " + name;
        }
        string body = Made(1, new DocxParagraphCreateStyle(2, "Of a line", 0, 0), "Of a line");
        TestReport.Check(body.Contains("Of a line") && !body.Contains("<w:b ") && !body.Contains("w:jc"), "a style made from an empty line has nothing of the next one: " + body);
        string inCell = Made(3, new DocxParagraphCreateStyle(3, "Of a cell", 0, 1), "Of a cell");
        TestReport.Check(inCell.Contains("Of a cell") && !inCell.Contains("<w:b ") && !inCell.Contains("w:jc"), "in a cell too: " + inCell);
        document.Undo();
        document.ApplyParagraphEdit(1, new DocxParagraphUpdateStyle(1, "Of a line", 0, 0));
        string updated = Made(3, new DocxParagraphUpdateStyle(3, "Of a line", 0, 1), "Of a line");
        TestReport.Check(updated.Contains("Of a line") && !updated.Contains("<w:b ") && !updated.Contains("w:jc"), "and a style updated there: " + updated);
    }

    /// <summary>
    /// Plain lines pasted: each goes in with its text and a split after it (LibreOffice, parasc.cxx SwASCIIParser::ReadChars), so where nothing follows the
    /// place every line has the next style of the one before it.
    /// </summary>
    private static void RunPastedLinesChecks(string styles)
    {
        styles += "<w:style w:type=\"paragraph\" w:styleId=\"Q\"><w:name w:val=\"Question\"/><w:next w:val=\"A\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"A\"><w:name w:val=\"Answer\"/><w:next w:val=\"Q\"/></w:style>";
        string Styled(string id, string text) => $"<w:p><w:pPr><w:pStyle w:val=\"{id}\"/><w:jc w:val=\"center\"/></w:pPr>{R(text)}</w:p>";
        string path = DocxFormatEditTest.WritePackage("pasted-next-styles-v1.docx", styles, Styled("T", "own") + Styled("Q", "ask") + Styled("T", "")
            + $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>{Styled("T", "cell")}</w:tc></w:tr></w:tbl><w:p>{R("last")}</w:p>");
        string journals = Path.Combine(TestReport.OutputDirectory, "package-save", "pasted-next-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        string left;
        static string StylesOf(string xml) => string.Join(" ", Regex.Matches(xml, "<w:p>.*?</w:p>").Select(p => Regex.Match(p.Value, "<w:pStyle w:val=\"([^\"]+)\"") is { Success: true } id ? id.Groups[1].Value : "-"));
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            string All() => string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
            void Pasted(string what, int block, int at, string[] lines, string expected, int endBlock = -1, int endAt = -1)
            {
                string before = All();
                document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(at, endBlock < 0 ? block : endBlock, endAt < 0 ? at : endAt, lines));
                string xml = string.Concat(Enumerable.Range(block, block == 3 ? 1 : lines.Length).Select(document.BlockXml)), made = StylesOf(xml);
                bool isCentered = Regex.Matches(xml, "<w:jc ").Count == lines.Length;
                document.Undo();
                TestReport.Check(made == expected && isCentered && All() == before, $"{what}: {made}");
            }
            Pasted("lines pasted at a title's end: each the next style of the one before", 0, 3, ["one", "two", "three", "four"], "T H - -");
            Pasted("an empty line first and last", 0, 3, ["", "two", ""], "T H -");
            Pasted("inside it: all titles", 0, 2, ["one", "two", "three"], "T T T");
            Pasted("at its start", 0, 0, ["one", "two", "three"], "T T T");
            Pasted("in an empty one", 2, 0, ["one", "two"], "T H");
            Pasted("two styles that name each other", 1, 3, ["1", "2", "3", "4", "5"], "Q A Q A Q");
            Pasted("lines written otherwise too (a tab, a space at the edge)", 1, 3, ["1", "\t2", " 3", "4", "5 "], "Q A Q A Q");
            Pasted("over the rest of a title", 0, 1, ["one", "two"], "T H", 0, 3);
            Pasted("over all from inside one to another's end", 0, 1, ["one", "two"], "T H", 1, 3);
            Pasted("in a cell", 3, 4, ["one", "two", "three"], "T H -");
            string[] many = [.. Enumerable.Range(0, 20_000).Select(i => "line " + i)];
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(3, 1, 3, many));
            TestReport.Check(StylesOf(document.BlockXml(1) + document.BlockXml(2) + document.BlockXml(20_000)) == "Q A A" && document.ParagraphText(20_000) == "line 19999", $"20,000 lines, their styles in turn: {document.LastEditStages}");
            document.Undo();
            // at the start of a long paragraph the rest stays the same for every line: looked up once, not once a line
            document.ApplyParagraphEdit(4, new DocxParagraphReplaceText(0, 0, new string('x', 100_000)));
            DocxParagraphEditor.RestCharactersLookedUpForTest = 0;
            document.ApplyParagraphEdit(4, new DocxParagraphReplaceRange(0, 4, 0, many[..2_000]));
            long lookedUp = DocxParagraphEditor.RestCharactersLookedUpForTest;
            TestReport.Check(lookedUp is > 100_000 and < 110_000 && document.ParagraphText(5) == "line 1" && document.ParagraphText(2_003).StartsWith("line 1999xxx", StringComparison.Ordinal), $"2,000 lines before 100,000 characters: {lookedUp} of them looked up");
            document.Undo();
            document.Undo();
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(3, 0, 3, ["one", "two", "three"]));
            left = All();
            document.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy);
        recovered.ScanAhead(int.MaxValue);
        TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && string.Concat(Enumerable.Range(0, recovered.BlockCount).Select(recovered.BlockXml)) == left, "the pasted lines replayed from the journal: the same bytes");
        recovered.DiscardJournal();
    }

    /// <summary>Two paragraphs in a cell, and Grow Font from the size each run shows, one size for every script (NOTES.md); a heading's Enter replayed from the journal.</summary>
    private static void RunCellsAndSizesChecks()
    {
        static string Style(string type, string id, string look, string more = "") => $"<w:style w:type=\"{type}\"{more} w:styleId=\"{id}\"><w:name w:val=\"{(id == "H" ? "heading 1" : id)}\"/>{(id == "H" ? "<w:next w:val=\"Normal\"/>" : "")}<w:rPr>{look}</w:rPr></w:style>";
        static string Size(int latin, int complex) => $"<w:sz w:val=\"{latin}\"/><w:szCs w:val=\"{complex}\"/>";
        string styles = Style("paragraph", "Normal", "", " w:default=\"1\"") + Style("paragraph", "H", Size(32, 36)) + Style("character", "C", "<w:sz w:val=\"48\"/>") + Style("table", "T", Size(28, 28));
        static string Table(string style, string cells) => $"<w:tbl><w:tblPr>{style}</w:tblPr><w:tr>{cells}</w:tr></w:tbl>";
        string path = DocxFormatEditTest.WritePackage("paragraph-marks-cells-v1.docx", styles,
            $"<w:p><w:pPr><w:pStyle w:val=\"H\"/></w:pPr>{R("title")}{R("own", "<w:rPr><w:szCs w:val=\"40\"/></w:rPr>")}{R("char", "<w:rPr><w:rStyle w:val=\"C\"/></w:rPr>")}</w:p>"
            + Table("", $"<w:tc><w:p>{R("ab")}</w:p><w:p>{R("cd")}</w:p></w:tc><w:tc><w:p>{R("ef")}</w:p></w:tc>") + Table("<w:tblStyle w:val=\"T\"/>", $"<w:tc><w:p>{R("ab")}</w:p></w:tc>") + $"<w:p>{R("last")}</w:p>");
        string journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        string split;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            string After(int block, int offset, int endBlock, int endOffset, DocxRunFormat format, int read, bool toEnd = false)
            {
                document.ApplyParagraphEdit(block, new DocxParagraphFormatRange(offset, endBlock, endOffset, format, ToDocumentEnd: toEnd));
                string xml = document.BlockXml(read);
                document.Undo();
                return xml;
            }
            var bold = new DocxRunFormat(Bold: true);
            var grow = new DocxRunFormat { GrowSteps = 1 };
            string marked = $"<w:p><w:pPr>{Bold}</w:pPr>";
            string made = After(1, 0, 1, 5, bold, 1);
            TestReport.Check(made.Contains($"{marked}{R("ab", Bold)}</w:p><w:p>{R("cd", Bold)}</w:p>"), "two paragraphs of a cell: the first one's mark, not the last one's: " + made);
            made = After(1, 3, 1, 5, bold, 1);
            TestReport.Check(made.Contains($"<w:p>{R("ab")}</w:p>{marked}{R("cd", Bold)}</w:p>"), "the second alone: its mark: " + made);
            made = After(0, 0, 0, 12, grow, 0);
            TestReport.Check(made.Contains(R("title", $"<w:rPr>{Size(36, 36)}</w:rPr>")) && made.Contains(R("own", $"<w:rPr>{Size(36, 36)}</w:rPr>")) && made.Contains($"<w:rStyle w:val=\"C\"/>{Size(52, 52)}"),
                             "Grow Font: each size from what the paragraph's and the character's style give: " + made);
            string Grown(string content) => DocxParagraphFormatter.FormatRange(P(content), 0, int.MaxValue, grow);
            const string Two = "<w:rPr><w:sz w:val=\"20\"/><w:szCs w:val=\"30\"/></w:rPr>";
            TestReport.Check(Grown(R("אב", Two)).Contains(Size(34, 34)) && Grown(R("ab", Two)).Contains(Size(24, 24)) && Grown(R("אב") + R("12", Two)).Contains(Size(34, 34)) && Grown(R("12", Two.Replace("</w:rPr>", "<w:rtl/></w:rPr>"))).Contains(Size(34, 34)),
                             "Hebrew grows from the size it shows, w:szCs, digits after it too");
            string Digits(string flag) => Grown(R("12", Two.Replace("</w:rPr>", $"<w:{flag}/></w:rPr>")));
            TestReport.Check(new[] { "rtl w:val=\"1\"", "cs w:val=\"true\"", "rtl w:val=\"on\"" }.All(flag => Digits(flag).Contains(Size(34, 34))) && new[] { "rtl w:val=\"0\"", "cs w:val=\"false\"" }.All(flag => Digits(flag).Contains(Size(24, 24))),
                             "digits alone: w:rtl and w:cs as they are written, on or off: " + Digits("rtl w:val=\"1\"") + Digits("rtl w:val=\"0\""));
            TestReport.Check(new[] { "rtl x:other=\"1\" w:val=\"0\"", "rtl w:val=\"0\" x:other=\"1\"", "cs  x:val=\"1\"  w:val = 'off'", "rPrChange w:id=\"1\" w:author=\"a\"><w:rPr><w:rtl/></w:rPr></w:rPrChange><w:lang" }.All(flag => Digits(flag).Contains(Size(24, 24)))
                             && Digits("rtl x:other=\"0\"").Contains(Size(34, 34)), "with another attribute beside the value too; what a run was before a tracked change does not count: " + Digits("rtl x:other=\"1\" w:val=\"0\""));
            DocxParagraphShapeMemo memo = DocxParagraphShapeMemo.Formatting(grow);
            foreach (string content in new[] { R("ab", Two), R("אב", Two), R("12", Two), R("אב", Two) + R("12", Two) + R("ab", Two), R("גד", Two), R("cd", Two) })
                TestReport.Check(memo.Apply(P(content)).xml == Grown(content), "a size step on paragraphs of one shape, by their script: " + content);
            made = After(1, 0, 2, 2, grow, 1) + After(1, 0, 2, 2, grow, 2);
            TestReport.Check(made.Contains(R("ab", $"<w:rPr>{Size(24, 24)}</w:rPr>")) && made.Contains(R("ab", $"<w:rPr>{Size(32, 32)}</w:rPr>")), "in a table: from its style's size, 10 pt where nothing gives one: " + made);
            (int run, int within) = DocxParagraphEditor.RunAt(document.BlockXml(0), 12);
            document.ApplyParagraphEdit(0, new DocxParagraphSplit(run, within));
            document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 4, 4, grow, ToDocumentEnd: true));
            string cell = document.BlockXml(2);
            document.ApplyParagraphEdit(2, new DocxParagraphEnter(2, bold));
            TestReport.Check(Regex.Matches(document.BlockXml(2), "<w:p[ >]").Count == Regex.Matches(cell, "<w:p[ >]").Count + 1, "Enter with a look chosen, in a cell: " + document.BlockXml(2));
            split = string.Concat(Enumerable.Range(0, 5).Select(document.BlockXml));
            TestReport.Check(document.BlockXml(0).Contains("<w:pStyle w:val=\"H\"/>") && !document.BlockXml(1).Contains("pStyle"), "Enter at the heading's end: " + document.BlockXml(1));
            document.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy);
        recovered.ScanAhead(int.MaxValue);
        TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && string.Concat(Enumerable.Range(0, 5).Select(recovered.BlockXml)) == split, "the heading's split and a format to the document's end replay from the journal to the same bytes");
    }
}
