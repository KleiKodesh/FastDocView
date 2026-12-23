using System.Text.RegularExpressions;
using FastDocView.Docx;
using FastDocView.DocxHtml;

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
        Is(split[0] + split[1], P(R("ab", Red), Red) + P("<w:r></w:r>"), "Enter after coloured text whose paragraph's mark is plain: the next line is plain");
        List<string> Pasted(params string[] lines) => DocxParagraphEditor.ReplaceRange([P(R("ab", Red))], 2, 2, lines);
        Is(string.Concat(Pasted("1", "2", "3", "4")), P(R("ab1", Red), Red) + P(R("2", Red), Red) + P(R("3", Red), Red) + P(R("4", Red)), "lines pasted there all have its look, the last one's mark is the paragraph's own");
        Is(string.Concat(Pasted("1", "2", "")), P(R("ab1", Red), Red) + P(R("2", Red), Red) + P("<w:r></w:r>"), "an empty last line has its mark's look");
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
        int Taken(DocxRunFormat format, int from, int to) { int marks = 0; DocxTableEditor.EditParagraphs(cell, from, to, (xml, start, end, _) => { if (end == int.MaxValue || DocxParagraphMark.IsTakenBy(xml, start, end, format)) marks++; return xml; }); return marks; }
        TestReport.Check(Taken(bold, 0, 2) == 1 && Taken(new DocxRunFormat { GrowSteps = 1 }, 0, 2) == 0 && Taken(bold, 3, 5) == 0 && Taken(bold, 0, 5) == 1 && Taken(bold, 3, DocxTableText.Read(cell).Text.Length) == 1 && Taken(bold, 0, DocxTableText.Read(cell).Text.Length) == 2, "a cell's mark: all its text alone, not Grow Font, not up to a link; whole cells");

        const string Changed = "<w:pPrChange w:id=\"3\"><w:pPr/></w:pPrChange>";
        split = Enter(P(R("ab"), "<w:jc w:val=\"center\"/>" + Changed), 1);
        Is(split[0] + split[1], P(R("a"), "<w:jc w:val=\"center\"/>") + P(R("b"), "<w:jc w:val=\"center\"/>"), "Enter ends the tracked change of the properties, in both halves");
        split = Enter(P(R("ab"), Changed), 1);
        Is(split[0] + split[1], P(R("a")) + P(R("b")), "the same when it was all there was");
        Is(DocxParagraphStyles.AsNewWithStyle(P("<w:r></w:r>", $"<w:jc w:val=\"center\"/><w:rPr>{Inserted}<w:b/>{Change}</w:rPr>"), "N"), P("<w:r></w:r>", $"<w:pStyle w:val=\"N\"/><w:rPr>{Inserted}</w:rPr>"), "a next style's line keeps that its mark is inserted, not its look");

        string centered = P(R("one"), "<w:jc w:val=\"center\"/>"), indented = P(R("two"), "<w:ind w:left=\"720\"/>");
        Is(DocxParagraphEditor.Join(centered, indented), P(R("one") + R("two"), "<w:jc w:val=\"center\"/>"), "a join keeps the first paragraph's properties");
        Is(DocxParagraphEditor.Join(P("", "<w:jc w:val=\"center\"/>"), indented), indented, "an empty first paragraph leaves them to the second");
        Is(DocxParagraphEditor.Join(P("<w:r></w:r>"), P(R("two"))), P("<w:r></w:r>" + R("two")), "an empty run is no content");
        TestReport.Check(DocxParagraphEditor.Join(P("<w:hyperlink w:anchor=\"a\">" + R("link") + "</w:hyperlink>", "<w:jc w:val=\"center\"/>"), indented).Contains("<w:jc "), "a paragraph of a link alone is not an empty one");
        string over = DocxParagraphEditor.ReplaceRange([centered, indented], 0, 1, ["X"])[0];
        TestReport.Check(over.Contains("<w:ind ") && !over.Contains("<w:jc ") && DocxParagraphEditor.Text(over) == "Xwo", "a range from the first paragraph's start leaves the last one's properties: " + over);
        over = DocxParagraphEditor.ReplaceRange([centered, indented], 1, 1, ["X"])[0];
        TestReport.Check(over.Contains("<w:jc ") && !over.Contains("<w:ind ") && DocxParagraphEditor.Text(over) == "oXwo", "one from inside it keeps the first one's: " + over);

        RunRevisionChecks();
        RunProtectionChecks();
        RunDocumentChecks();
        RunCellsAndSizesChecks();
        RunStyleChecks();
        RunSelectionEndChecks();
    }

    /// <summary>Another author's tracked changes of paragraph marks at a join and in new rows and columns.</summary>
    private static void RunRevisionChecks()
    {
        static void Is(string made, string expected, string what) => TestReport.Check(made == expected, what + (made == expected ? "" : $": {made}"));
        static string Mark(string name, int id, string author) => $"<w:{name} w:id=\"{id}\" w:author=\"{author}\" w:date=\"2026-01-02T03:04:00Z\"/>";
        string inserted = Mark("ins", 1, "Reviewer A"), deleted = Mark("del", 2, "Reviewer B"), moved = Mark("moveTo", 3, "Reviewer B");
        string Of(string text, string revisions, string look = "") => P(R(text), revisions.Length + look.Length == 0 ? "" : $"<w:rPr>{revisions}{look}</w:rPr>");
        const string Italic = "<w:i/>";
        foreach ((string first, string last, string what) in new[]
                 {
                     ("", inserted, "a plain mark goes, an inserted one stays"), ("", deleted, "a plain mark goes, a deleted one stays"), (inserted, "", "an inserted mark goes, a plain one stays"),
                     (deleted, "", "a deleted mark goes, a plain one stays"), (inserted, deleted, "an inserted mark goes, another author's deleted one stays"), (deleted, moved, "a deleted mark goes, a moved one stays"),
                 })
        {
            Is(DocxParagraphEditor.Join(Of("ab", first), Of("cd", last)), P(R("ab") + R("cd"), last.Length == 0 ? "" : $"<w:rPr>{last}</w:rPr>"), "join: " + what);
            Is(DocxParagraphEditor.Join(Of("ab", first, Italic), Of("cd", last)), P(R("ab") + R("cd"), $"<w:rPr>{last}{Italic}</w:rPr>"), "join with a look: " + what);
            string over = DocxParagraphEditor.ReplaceRange([Of("ab", first), Of("xy", deleted), Of("cd", last)], 1, 1, ["-"])[0];
            Is(string.Concat(Regex.Matches(over, "<w:(ins|del|moveTo) [^>]*>").Select(match => match.Value)), last, "typed over three paragraphs: " + what);
        }
        Is(DocxParagraphEditor.Join(P(R("ab"), "<w:jc w:val=\"center\"/>"), Of("cd", inserted)), P(R("ab") + R("cd"), $"<w:jc w:val=\"center\"/><w:rPr>{inserted}</w:rPr>"), "join: the first one's properties, the last one's inserted mark");

        string[] holders = [inserted, deleted.Replace("del", "ins"), moved];
        foreach (string revisions in holders)
        {
            string table = $"<w:tbl {W}><w:tblGrid><w:gridCol w:w=\"900\"/></w:tblGrid><w:tr><w:tc>{P(R("ab"), $"<w:rPr>{revisions}{Italic}</w:rPr>")}</w:tc></w:tr></w:tbl>";
            string empty = DocxTableEditor.EmptyParagraphLike(P(R("ab"), $"<w:jc w:val=\"center\"/><w:rPr>{revisions}{Italic}</w:rPr>"));
            TestReport.Check(!empty.Contains("w:author") && empty.Contains("<w:jc ") && empty.Contains(Italic), "a new cell's paragraph has the neighbour's look, not its author's change: " + empty);
            DocxTableText held = DocxTableText.Read(table);
            string more = DocxTableEditor.InsertRowBelow(held, held.Paragraphs[0].Cell.Row.Table, 0).Xml;
            TestReport.Check(Regex.Matches(more, "w:author").Count == 1, "a new row claims no other author's change");
        }
    }

    /// <summary>settings.xml's w:trackRevisions and w:documentProtection, as an editor is told them.</summary>
    private static void RunProtectionChecks()
    {
        static string Locked(string edit, string enforced = " w:enforcement=\"1\"") => $"<w:documentProtection w:edit=\"{edit}\"{enforced}/>";
        foreach ((string settings, bool tracks, DocxEditProtection allowed) in new[]
                 {
                     ("", false, DocxEditProtection.None), ("<w:trackRevisions/>", true, DocxEditProtection.None), ("<w:trackRevisions w:val=\"0\"/>", false, DocxEditProtection.None),
                     ("<w:trackRevisions/>" + Locked("trackedChanges"), true, DocxEditProtection.TrackedChangesOnly), (Locked("trackedChanges"), false, DocxEditProtection.TrackedChangesOnly),
                     (Locked("trackedChanges", ""), false, DocxEditProtection.None), (Locked("readOnly", " w:enforcement=\"0\""), false, DocxEditProtection.None),
                     (Locked("readOnly"), false, DocxEditProtection.ReadOnly), (Locked("comments"), false, DocxEditProtection.CommentsOnly), (Locked("forms"), false, DocxEditProtection.FormsOnly), (Locked("none"), false, DocxEditProtection.None),
                 })
        {
            var read = new DocxCompatibilitySettings(System.Xml.Linq.XDocument.Parse($"<w:settings {W}>{settings}</w:settings>"));
            TestReport.Check(read.IsTrackingChanges == tracks && read.EditProtection == allowed, $"tracking {tracks}, protection {allowed}: \"{settings}\"");
        }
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
        document.Undo();
        (int run, int within) = DocxParagraphEditor.RunAt(document.BlockXml(0), 5);
        document.ApplyParagraphEdit(0, new DocxParagraphSplit(run, within));
        TestReport.Check(document.BlockXml(1) == "<w:p><w:pPr><w:bidi/></w:pPr><w:r></w:r></w:p>", "the page's Enter, a split, does the same: " + document.BlockXml(1));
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

    /// <summary>A style over direct formatting, as Word leaves it (docs/EDIT-FIDELITY.md, "Paragraph styles").</summary>
    private static void RunStyleChecks()
    {
        string? Gives(string? style, string name) => style == "H" ? name == "sz" ? "val=32" : "0" : name == "sz" ? "val=22" : name is "b" or "bCs" ? "0" : null;
        string Put(string first, params string[] others) { var put = new DocxStylePut("H", Gives); return string.Concat(new[] { first }.Concat(others).Select(put.Apply)); }
        void Is(string made, string expected, string what) => TestReport.Check(made == expected, "a style: " + what + (made == expected ? "" : $": {made}"));
        const string Styled = "<w:pStyle w:val=\"H\"/>", Blue = "<w:rPr><w:color w:val=\"0000FF\"/></w:rPr>";
        Is(Put(P(R("ab"), "<w:pStyle w:val=\"X\"/><w:keepNext/><w:numPr><w:numId w:val=\"1\"/></w:numPr><w:bidi/><w:jc w:val=\"center\"/><w:sectPr/>")), P(R("ab"), Styled + "<w:bidi/><w:sectPr/>"), "the direct paragraph properties go, the writing direction and the section stay");
        Is(Put(P(R("abc", Bold) + R("def"))), P(R("abc", Bold) + R("def"), Styled), "bold on less than half of the paragraph with its mark stays");
        Is(Put(P(R("abc", Bold) + R("de"))), P(R("abc") + R("de"), Styled), "on half of it goes");
        Is(Put(P(R("abcd", Red) + R("efgh", Blue) + R("i"))), P(R("abcd") + R("efgh", Blue) + R("i"), Styled), "of two colours as long the first goes");
        Is(Put(P(R("abc", Red) + R("efg", Blue) + R("ijkl"))), P(R("abc", Red) + R("efg", Blue) + R("ijkl"), Styled), "neither, when more has none");
        Is(Put(P(R("abcd", Bold)), P(R("x", Bold) + R("long plain"), Bold)), P(R("abcd"), Styled) + P(R("x") + R("long plain"), Styled), "the first paragraph decides for all, their marks too");
        Is(Put(P(R("long plain")), P(R("abcd", Bold))), P(R("long plain"), Styled) + P(R("abcd", Bold), Styled), "a plain first one leaves the others' looks");
        Is(Put(P(R("abcd", "<w:rPr><w:rStyle w:val=\"C\"/><w:b/></w:rPr>"))), P(R("abcd", "<w:rPr><w:rStyle w:val=\"C\"/><w:b/></w:rPr>"), Styled), "text with a character style keeps its look");
        Is(Put(P(R("abcd", "<w:rPr><w:b/><w:highlight w:val=\"yellow\"/><w:rtl/></w:rPr>"))), P(R("abcd", "<w:rPr><w:highlight w:val=\"yellow\"/><w:rtl/></w:rPr>"), Styled), "highlight and direction stay");
        Is(Put(P(R("ab", "<w:rPr><w:sz w:val=\"32\"/></w:rPr>") + R("long plain"))), P(R("ab") + R("long plain"), Styled), "what the style gives itself goes");
        Is(Put(P(R("abcd", "<w:rPr><w:rFonts w:ascii=\"A\" w:cs=\"B\"/></w:rPr>") + R("abc", "<w:rPr><w:rFonts w:ascii=\"C\" w:cs=\"B\"/></w:rPr>"))), P(R("abcd") + R("abc", "<w:rPr><w:rFonts w:ascii=\"C\"/></w:rPr>"), Styled), "each face of a font on its own");
        Is(Put(P(R("ab") + $"<w:ins w:id=\"1\">{R("cdef", Bold)}</w:ins>")), P(R("ab") + $"<w:ins w:id=\"1\">{R("cdef")}</w:ins>", Styled), "tracked insertions counted and cleaned");
        Is(new DocxStylePut("N", (style, name) => name is "b" or "bCs" && style == "HB" ? "1" : "0").Apply(P(R("ab") + R("cd", Bold), "<w:pStyle w:val=\"HB\"/>")), P(R("ab") + R("cd"), "<w:pStyle w:val=\"N\"/>"), "bold said again in a bold style goes with it");
        const string NotBold = "<w:rPr><w:b w:val=\"0\"/></w:rPr>";
        Is(new DocxStylePut("H", Gives, name => name == "b").Apply(P(R("ab", NotBold))), P(R("ab", NotBold), Styled), "a bold turned off stays where the document's defaults are bold");
        Is(Put(P(R("ab", NotBold))), P(R("ab"), Styled), "and goes where they are not");
    }

    /// <summary>An edit of whole paragraphs leaves the one its range only comes to the start of (a browser's triple click), and takes an empty last one when told the end is the document's.</summary>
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
        Leaves("a style to the next paragraph's start", 0, new DocxParagraphSetStyle(1, "heading 1", null, 0, 0), 1, 2, 3, 4);
        Leaves("a style to the next one's first letter", 0, new DocxParagraphSetStyle(1, "heading 1", null, 0, 1), 2, 3, 4);
        Leaves("a style at a caret", 1, new DocxParagraphSetStyle(1, "heading 1", null, 0, 0), 0, 2, 3, 4);
        Leaves("an alignment to an empty paragraph", 1, new DocxParagraphSetFormat(2, right, 0, 0), 0, 2, 3, 4);
        Leaves("an alignment to the document's end", 0, new DocxParagraphSetFormat(4, right));
        Leaves("an alignment to a table's start", 0, new DocxParagraphSetFormat(3, right, 0, 0), 3, 4);
        Leaves("clearing to the next one's start", 0, new DocxParagraphFormatRange(0, 1, 0, new DocxRunFormat(Clear: true), ResetParagraphs: true), 1, 2, 3, 4);
        Leaves("a style made to the next one's start", 0, new DocxParagraphCreateStyle(1, "Made", 0, 0), 1, 2, 3, 4);
        document.ApplyParagraphEdit(3, new DocxParagraphSetFormat(3, right, 0, 3));
        string xml = document.BlockXml(3);
        TestReport.Check(Regex.Matches(xml, "\"right\"").Count == 1 && xml.IndexOf("\"right\"", StringComparison.Ordinal) < xml.IndexOf("aa", StringComparison.Ordinal), "in a cell the next paragraph, only come to, is left");
        document.Undo();
        document.ApplyParagraphEdit(3, new DocxParagraphSetFormat(3, new DocxParagraphFormat { IndentStart = 700 }, 0, 3));
        xml = document.BlockXml(3);
        TestReport.Check(Regex.Matches(xml, "<w:ind ").Count == 1 && xml.IndexOf("<w:ind ", StringComparison.Ordinal) < xml.IndexOf("aa", StringComparison.Ordinal), "an indent the same: " + xml);
        document.Undo();
        RunEmptyCellAndNewStyleChecks();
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

    /// <summary>Two paragraphs in a cell, and Word's Grow Font from the size each run shows (docs/EDIT-FIDELITY.md); a heading's Enter replayed from the journal.</summary>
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
            TestReport.Check(made.Contains(R("title", $"<w:rPr>{Size(36, 40)}</w:rPr>")) && made.Contains(R("own", $"<w:rPr>{Size(36, 44)}</w:rPr>")) && made.Contains($"<w:rStyle w:val=\"C\"/>{Size(52, 40)}"),
                             "Grow Font: each size from what the paragraph's and the character's style give: " + made);
            made = After(1, 0, 2, 2, grow, 1) + After(1, 0, 2, 2, grow, 2);
            TestReport.Check(made.Contains(R("ab", $"<w:rPr>{Size(22, 22)}</w:rPr>")) && made.Contains(R("ab", $"<w:rPr>{Size(32, 32)}</w:rPr>")), "in a table: from its style's size, 10 pt where nothing gives one: " + made);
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
