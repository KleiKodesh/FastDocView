using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Text inside links (w:hyperlink, HYPERLINK fields complex and simple) is formatted, typed in, split and deleted as the text it is, the
/// link staying one link and its address and code untouched (NOTES.md "Text inside links": LibreOffice's rules).
/// </summary>
internal static class DocxLinkEditTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private static readonly XNamespace Ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };
    private const string LinkLook = "<w:rPr><w:rStyle w:val=\"Hyperlink\"/></w:rPr>";
    private const string LinkStyle = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
        + "<w:style w:type=\"character\" w:styleId=\"Hyperlink\"><w:name w:val=\"Hyperlink\"/><w:rPr><w:color w:val=\"0563C1\"/><w:u w:val=\"single\"/></w:rPr></w:style>";

    private static string T(string text, string look = "") => $"<w:r>{look}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";
    private static string Link(string content) => $"<w:hyperlink w:anchor=\"place\" w:history=\"1\">{content}</w:hyperlink>";
    private static string Simple(string content) => $"<w:fldSimple w:instr=\" HYPERLINK \\l &quot;place&quot; \">{content}</w:fldSimple>";
    private static string Char(string type) => $"<w:r><w:fldChar w:fldCharType=\"{type}\"/></w:r>";
    private static string Code(string code) => $"<w:r><w:instrText xml:space=\"preserve\">{code}</w:instrText></w:r>";
    private static string P(string content) => $"<w:p {W}>{content}</w:p>";
    private static int Count(string text, string part) => (text.Length - text.Replace(part, "").Length) / part.Length;

    /// <summary>The paragraph's runs' texts, those inside a link in brackets (one pair a link), those with w:b starred.</summary>
    private static string Shown(string xml)
    {
        XElement paragraph = XElement.Parse(xml);
        string Of(XElement parent) => string.Concat(parent.Elements().Select(e =>
            e.Name == Ns + "r" ? RunShown(e) : e.Name == Ns + "hyperlink" || e.Name == Ns + "fldSimple" ? $"[{Of(e)}]" : ""));
        static string RunShown(XElement run)
        {
            string text = string.Concat(run.Elements(Ns + "t").Select(t => t.Value));
            string styled = run.Element(Ns + "rPr")?.Element(Ns + "rStyle") is null ? text : text.Length == 0 ? "_" : text + "_";
            return run.Element(Ns + "rPr")?.Element(Ns + "b") is null ? styled : $"*{styled}*";
        }
        return Of(paragraph);
    }

    private static void Same(string actual, string expected, string what) => TestReport.Check(actual == expected, $"{what}: {actual}" + (actual == expected ? "" : $" (expected {expected})"));

    public static void Run()
    {
        TestReport.Step("Docx edits of text inside links: formats, typing, Enter, find, undo, the journal");
        RunFormats();
        RunTyping();
        RunSplitsAndJoins();
        RunReadsAndFind();
        RunEditsAfterNested();
        RunOtherNestedRuns();
        RunDocument();
        RunDocumentEdges();
    }

    /// <summary>Select all and Delete where the first and last paragraphs are contents links alone; a delete checked before a cut edits nothing.</summary>
    private static void RunDocumentEdges()
    {
        string Entry(string title) => "<w:p>" + Link(T(title) + Char("begin") + Code(" PAGEREF x \\h ") + Char("separate") + T("7") + Char("end")) + "</w:p>";
        string Cell(string content) => "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" + content + "</w:tc></w:tr></w:tbl>";
        const int edge = DocxParagraphReplaceRange.DocumentEdge;
        void On(string path, Action<DocxWindowedDocument> check)
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            document.ScanAhead(int.MaxValue);
            check(document);
        }
        string Write(string name, string body) => DocxFormatEditTest.WritePackage(name, LinkStyle, body);
        string entries = Write("links-edges-v1.docx", Entry("One") + "<w:p>" + T("middle") + "</w:p>" + Entry("Two"));
        string journals = Path.Combine(TestReport.OutputDirectory, "package-save", "edges-journals");
        string[] left = [];
        On(Write("links-edges-saved-v1.docx", Entry("One") + "<w:p>" + T("middle") + "</w:p>" + Entry("Two")), document =>
        {
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "x"));
            document.CheckDelete(0, 0, 2, 0);
            bool held = document.HoldsCheckedDeleteForTest;
            document.SaveEdits();
            TestReport.Check(held && !document.HoldsCheckedDeleteForTest, "a save lets go of what a check made");
        });
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        On(entries, document =>
        {
            document.AttachJournal(journals);
            string[] All() => Enumerable.Range(0, document.BlockCount).Select(document.BlockXml).ToArray();
            string[] original = All();
            document.CheckDelete(0, edge, 2, edge);
            TestReport.Check(All().SequenceEqual(original) && !document.CanUndo, "a delete that is only checked edits nothing and makes no undo step");
            // the check makes what the delete puts in the range's place (a stage of the edit's time): the delete after it does not make it again
            bool Cut(int start, int end)
            {
                document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(start, 2, end, [""]));
                return document.LastEditStages.Contains("range=");
            }
            bool made = Cut(edge, edge);
            string[] cut = All();
            document.Undo();
            TestReport.Check(!made && cut.Length == original.Length - 2 && All().SequenceEqual(original), "a cut's delete takes what its check made");
            made = Cut(edge, edge);
            TestReport.Check(made && All().SequenceEqual(cut), "once: the same delete later is made anew, to the same bytes");
            document.Undo();
            document.CheckDelete(0, 0, 2, 0);
            made = Cut(0, edge);
            string[] other = All();
            document.Undo();
            TestReport.Check(made && Cut(0, edge) && All().SequenceEqual(other), "another range than the checked one is made anew");
            document.Undo();
            document.CheckDelete(0, 0, 2, 0);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "x"));
            made = Cut(0, 0);
            document.Undo();
            document.Undo();
            TestReport.Check(made && All().SequenceEqual(original), "and so is one after another edit");
            // what a check made is let go of by whatever comes next (it may hold a whole table)
            bool Held(Action then) { document.CheckDelete(0, 0, 2, 0); bool held = document.HoldsCheckedDeleteForTest; then(); return !held || document.HoldsCheckedDeleteForTest; }
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "x"));
            bool undone = Held(() => document.Undo()), redone = Held(() => document.Redo()), run = Held(() => document.ApplyEdit(1, new DocxRunInsertText(0, 0, "y")));
            document.Undo();
            document.Undo();
            TestReport.Check(!undone && !redone && !run && All().SequenceEqual(original), $"an undo, a redo and a run's edit let go of what a check made ({undone}, {redone}, {run})");
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(0, 2, 0, [""]));
            TestReport.Check(Count(document.BlockXml(0), "<w:hyperlink ") == 1, "deleted from before a link to before another: the first goes, the other stays");
            document.Undo();
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(edge, 2, edge, [""]));
            TestReport.Check(document.BlockCount == original.Length - 2 && !document.BlockXml(0).Contains("hyperlink") && !document.BlockXml(0).Contains("fldChar"), "select all and Delete: the contents links at the document's edges go: " + document.BlockXml(0));
            document.Undo();
            TestReport.Check(All().SequenceEqual(original), "one undo brings them back");
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(edge, 1, 3, ["new"]));
            TestReport.Check(document.ParagraphText(0) == "newdle" && !document.BlockXml(0).Contains("hyperlink") && document.BlockXml(1) == original[2], "Ctrl+Shift+Home and typing: the link at the start goes, the one after the selection stays");
            left = All();
            document.FlushJournalToDisk();
        });
        On(entries, document =>
        {
            document.AttachJournal(journals);
            TestReport.Check(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml).SequenceEqual(left), "after a crash the journal makes the same document");
            document.DiscardJournal();
        });
        On(Write("links-edges-alone-v1.docx", Entry("One")), document =>
        {
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(edge, 0, edge, ["x"]));
            TestReport.Check(document.ParagraphText(0) == "x" && !document.BlockXml(0).Contains("hyperlink"), "typed over a document that is one contents link");
        });
        On(Write("links-edges-table-v1.docx", Cell(Entry("One") + "<w:p>" + T("in") + "</w:p>")), document =>
        {
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(edge, 0, edge, [""]));
            TestReport.Check(!document.BlockXml(0).Contains("hyperlink") && document.BlockXml(0).Contains("<w:tc>"), "a document that is one table: its cell emptied, the link at its start too");
        });
        // typed over a document of one formatted paragraph: the look of the first character, as the same text typed over a selection in it (Word)
        string Run(string look, string text) => $"<w:r><w:rPr>{look}</w:rPr><w:t>{text}</w:t></w:r>";
        foreach (string looks in new[] { Run("<w:b/><w:color w:val=\"C00000\"/>", "one"), Run("<w:b/>", "one") + Run("<w:i/>", "two"), T("plain") + Run("<w:b/>", "two") })
            On(Write("links-edges-looks-v1.docx", "<w:p><w:pPr><w:jc w:val=\"center\"/><w:rPr><w:u w:val=\"single\"/></w:rPr></w:pPr>" + looks + "</w:p>"), document =>
            {
                document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(0, document.ParagraphText(0).Length, "x"));
                string selected = document.BlockXml(0);
                document.Undo();
                document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(edge, 0, edge, ["x"]));
                TestReport.Check(document.BlockXml(0) == selected && selected.Contains(looks.Substring(0, looks.IndexOf("<w:t", StringComparison.Ordinal))), "typed over select all of one formatted paragraph: " + document.BlockXml(0) + " / " + selected);
            });
        // one paragraph between holds half a field: refused by the edit, and told by the check before it
        On(Write("links-edges-refused-v1.docx", "<w:p>" + T("one") + "</w:p><w:p>" + T("a") + Char("begin") + Code(" PAGE ") + Char("separate") + T("7") + "</w:p><w:p>" + T("two") + "</w:p><w:p>" + Char("end") + T("three") + "</w:p>"), document =>
            TestReport.Check(Refused(() => document.CheckDelete(0, 1, 2, 2)) && Refused(() => document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(1, 2, 2, [""]))), "a delete the edit refuses is refused by the check"));
    }

    /// <summary>The look of paragraphs with a field: its runs are formatted with it, in a link too; one that holds an end of a field is refused.</summary>
    private static void RunFormatsBesideCodes()
    {
        var bold = new DocxRunFormat(Bold: true);
        const char number = DocxNoteFields.FieldCharacter;
        string page = P(T("a") + "<w:fldSimple w:instr=\" PAGE \">" + T("7") + "</w:fldSimple>" + T("z"));
        TestReport.Check(DocxParagraphEditor.Text(page) == $"a{number}z" && DocxParagraphFormatter.NestedRunCount(page, 0, 3) == 0, "another simple field is one character of the paragraph");
        string pageRef = P("<w:fldSimple w:instr=\" PAGEREF x \\* HYPERLINKED \">" + T("7") + "</w:fldSimple>" + T("z"));
        TestReport.Check(DocxParagraphEditor.Text(pageRef) == $"{number}z", "the word elsewhere in a field's code makes no link");

        // a table of contents' entry
        string entry = P(Link(T("Title") + "<w:r><w:tab/></w:r>" + Char("begin") + Code(" PAGEREF x \\h ") + Char("separate") + T("7") + Char("end")));
        string formatted = DocxParagraphFormatter.FormatRange(entry, 0, int.MaxValue, bold);
        TestReport.Check(DocxParagraphEditor.Text(entry) == $"Title\t{number}" && Count(formatted, "<w:b/>") == 8 && Count(formatted, "<w:hyperlink") == 1 && DocxParagraphFormatter.NestedRunCount(entry, 0, int.MaxValue) == 0,
                         "a field inside a link: all their runs get the format, and the mark: " + formatted);
        string half = P(T("a") + Char("begin") + Code(" PAGE ") + Char("separate") + T("7"));
        TestReport.Check(Refused(() => DocxParagraphEditor.ReplaceText(half, 0, 0, "x")) && Count(DocxParagraphFormatter.FormatRange(half, 0, int.MaxValue, bold), "<w:b/>") == 6, "typing beside one end of a field is refused, a format is not");
    }

    /// <summary>A contents entry: a link holding text and a page number is edited as any link's text, the number one character of it.</summary>
    private static void RunFieldInLink()
    {
        const char number = DocxNoteFields.FieldCharacter;
        string field = Char("begin") + Code(" PAGEREF x \\h ") + Char("separate") + T("7") + Char("end");
        string line = P(T("see ") + Link(T("Title ") + field) + T(" now"));
        TestReport.Check(DocxParagraphEditor.Text(line) == $"see Title {number} now" && DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(line), out string? read, out _) == (read is not null) && (read is null || read == $"see Title {number} now"), "its text, the number one character");
        Same(DocxParagraphEditor.ReplaceText(line, 6, 0, "x"), P(T("see ") + Link(T("Tixtle ") + field) + T(" now")), "typed in its title");
        Same(DocxParagraphEditor.ReplaceText(line, 11, 0, "x"), P(T("see ") + Link(T("Title ") + field) + "<w:r><w:t>x</w:t></w:r>" + T(" now")), "typed after its number: outside the link");
        Same(DocxParagraphEditor.ReplaceText(line, 10, 1, ""), P(T("see ") + Link(T("Title ")) + T(" now")), "the number deleted alone");
        TestReport.Check(DocxParagraphEditor.ReplaceTextDeletingNotes(line, 3, 9, "") is var gone && !gone.Contains("hyperlink") && !gone.Contains("PAGEREF") && DocxParagraphEditor.Text(gone) == "seenow", "a deletion over all of it takes the link: " + gone);
        TestReport.Check(DocxParagraphSearch.ReplacePlaces(line, [4, 5], "Name") is var found && new DocxParagraphSearch("Title").SpansIn(line).Count == 1 && found.Contains(field) && DocxParagraphEditor.Text(found) == $"see Name {number} now", "its title is found and replaced: " + found);
        foreach ((int from, int to, string taken) in new[] { (4, 11, "Title 7"), (10, 11, "7"), (11, 15, " now"), (0, 4, "see "), (0, 15, "see Title 7 now") })
        {
            var html = new DocxClipboardHtml(_ => 0, (_, _, _) => default, _ => false);
            html.AddParagraph(line, from, to);
            string htmlText = System.Text.RegularExpressions.Regex.Replace(html.ToString(), "<[^>]*>", "").Replace("&nbsp;", " ").Replace("&#160;", " ").Replace('\u00a0', ' ');
            TestReport.Check(DocxParagraphFormatter.RangeText(line, from, to) == taken && htmlText == taken, $"a copy of {from}..{to} takes '{DocxParagraphFormatter.RangeText(line, from, to)}', as HTML '{htmlText}'");
        }
    }

    private static void RunFormats()
    {
        var bold = new DocxRunFormat(Bold: true);
        string link = P(T("see ") + Link(T("the ", LinkLook) + T("place", LinkLook)) + T(" now"));      // "see the place now"
        Same(DocxParagraphEditor.Text(link), "see the place now", "a link's text is the paragraph's");
        Same(Shown(DocxParagraphFormatter.FormatRange(link, 6, 10, bold)), "see [th_*e _**pl_*ace_] now", "bold over part of a link: split runs, one link, its character style kept");
        Same(Shown(DocxParagraphFormatter.FormatRange(link, 2, 6, bold)), "se*e *[*th_*e _place_] now", "a selection that ends inside a link");
        Same(Shown(DocxParagraphFormatter.FormatRange(link, 11, 15, bold)), "see [the _pla_*ce_*]* n*ow", "a selection that starts inside a link");
        string whole = DocxParagraphFormatter.FormatRange(link, 0, int.MaxValue, bold);
        Same(Shown(whole), "*see *[*the _**place_*]* now*", "a whole paragraph");
        TestReport.Check(whole.Contains("<w:hyperlink w:anchor=\"place\" w:history=\"1\">") && Count(whole, "<w:hyperlink") == 1, "the link's own tag is untouched");
        TestReport.Check(DocxParagraphFormatter.NestedRunCount(link, 0, 17) == 0, "the runs of a link are the paragraph's");
        TestReport.Check(DocxParagraphFormatter.NestedRunCount(P(T("a") + "<w:ins w:id=\"1\" w:author=\"x\">" + T("b") + "</w:ins>" + T("c")), 0, 2) == 1, "a tracked insertion's is not the paragraph's");
        RunFormatOverNested();

        string direct = P(Link(T("site", "<w:rPr><w:rStyle w:val=\"Hyperlink\"/><w:b/><w:color w:val=\"FF0000\"/><w:lang w:val=\"en-US\"/></w:rPr>")));
        TestReport.Check(DocxParagraphFormatter.FormatRange(direct, 0, 4, new DocxRunFormat { Clear = true }) == P(Link(T("site", "<w:rPr><w:rStyle w:val=\"Hyperlink\"/><w:lang w:val=\"en-US\"/></w:rPr>"))),
                         "clear formatting keeps the link and its character style");

        string right = P(Link(T("קישור אחד", "<w:rPr><w:rStyle w:val=\"Hyperlink\"/><w:rtl/></w:rPr>")));
        string made = DocxParagraphFormatter.FormatRange(right, 0, 5, new DocxRunFormat(Bold: true, Italic: true, FontSizeHalfPoints: 30));
        TestReport.Check(made.Contains("<w:rPr><w:rStyle w:val=\"Hyperlink\"/><w:b/><w:bCs/><w:i/><w:iCs/><w:sz w:val=\"30\"/><w:szCs w:val=\"30\"/><w:rtl/></w:rPr><w:t xml:space=\"preserve\">קישור</w:t>")
                         && Count(made, "<w:hyperlink") == 1, "right-to-left link text: the complex-script pairs too, in schema order");

        string complex = P(T("a") + Char("begin") + Code(" HYPERLINK \\l \"place\" ") + Char("separate") + T("link", LinkLook) + Char("end") + T("z"));
        string part = DocxParagraphFormatter.FormatRange(complex, 2, 4, bold);
        TestReport.Check(Shown(part) == "al_*in_*k_z" && Count(part, "HYPERLINK \\l \"place\"") == 1 && Count(part, "<w:fldChar") == 3, "part of a complex HYPERLINK field's result, its code untouched: " + Shown(part));
        string simple = P(T("a") + Simple(T("link", LinkLook)) + T("z"));
        Same(Shown(DocxParagraphFormatter.FormatRange(simple, 2, 4, bold)), "a[l_*in_*k_]z", "part of a simple HYPERLINK field's result");
        TestReport.Check(DocxParagraphFormatter.FormatRange(simple, 2, 4, bold).Contains("<w:fldSimple w:instr=\" HYPERLINK \\l &quot;place&quot; \">"), "its code is untouched");
        RunFormatsBesideCodes();

        string cased = DocxParagraphFormatter.FormatRange(link, 0, int.MaxValue, new DocxRunFormat { ChangeCase = "upper" });
        Same(Shown(cased), "SEE [THE _PLACE_] NOW", "a change of case goes through a link");
        string nested = P(Link(T("a") + Link(T("b")) + T("c")));
        Same(Shown(DocxParagraphFormatter.FormatRange(nested, 1, 3, bold)), "[a[*b*]*c*]", "a link in a link");
    }

    private static bool Refused(Action action)
    {
        try { action(); return false; }
        catch (DocxEditRefusedException) { return true; }
    }

    private static void RunTyping()
    {
        string link = P(T("ab") + Link(T("LINK", "<w:rPr><w:rStyle w:val=\"Hyperlink\"/><w:b/></w:rPr>")) + T("cd"));      // ab LINK cd
        string Typed(int offset, int length, string text) => Shown(DocxParagraphEditor.ReplaceTextDeletingNotes(link, offset, length, text));
        Same(Typed(4, 0, "x"), "ab[*LIxNK_*]cd", "typed between two characters of a link: in it");
        Same(Typed(2, 0, "x"), "abx[*LINK_*]cd", "typed before a link's first character: outside");
        Same(Typed(6, 0, "x"), "ab[*LINK_*]*x*cd", "typed after a link's last character: outside, the look without the link's character style");
        string first = P(Link(T("LINK", LinkLook)));
        Same(Shown(DocxParagraphEditor.ReplaceText(first, 0, 0, "x")), "x[LINK_]", "typed at a paragraph's start before a link");
        string twice = DocxParagraphEditor.ReplaceText(DocxParagraphEditor.ReplaceText(first, 4, 0, "x"), 5, 0, "y");
        Same(Shown(twice), "[LINK_]xy", "typing on after a link: one run");

        Same(Typed(3, 2, ""), "ab[*LK_*]cd", "deleted inside a link");
        Same(Typed(2, 4, ""), "abcd", "a link whose text is all deleted goes");
        Same(Typed(0, 4, ""), "[*NK_*]cd", "deleted over a link's start");
        Same(Typed(1, 6, ""), "ad", "deleted over a whole link and beyond");
        Same(Typed(2, 4, "new"), "ab[*new_*]cd", "typed over a link's whole text: still the link");
        Same(Typed(1, 5, "new"), "a[*new_*]cd", "typed over a selection that ends with the link");
        Same(Typed(4, 3, "new"), "ab[*LInew_*]d", "typed over a selection that starts inside the link");
        Same(Typed(2, 2, "new"), "abnew[*NK_*]cd", "typed over a link's first characters: before it");
        Same(Typed(1, 6, "new"), "anewd", "typed over a selection a link lies inside: the link goes");

        // LibreOffice: the insertion after a deletion lengthens every link that ends there, one that ended before the selection too
        Same(Typed(6, 1, ","), "ab[*LINK,_*]d", "typed over the character right after a link: the link goes on over it");
        Same(string.Join("|", DocxParagraphEditor.ReplaceRange([link], 6, 7, [","]).Select(Shown)), "ab[*LINK,_*]d", "the same as a range");
        Same(string.Join("|", DocxParagraphEditor.ReplaceRange([link, P(T("next"))], 6, 1, [","]).Select(Shown)), "ab[*LINK,_*]ext", "and into the next paragraph");
        Same(Shown(DocxParagraphEditor.ReplaceEach(link, [(6, 7, ",")])), "ab[*LINK_*],d", "find and replace writes over the character found, outside (ndtxt.cxx ReplaceText)");

        string only = P(Link(T("LINK", "<w:rPr><w:rStyle w:val=\"Hyperlink\"/><w:b/></w:rPr>") + "<w:bookmarkStart w:id=\"1\" w:name=\"m\"/><w:bookmarkEnd w:id=\"1\"/>"));
        string emptied = DocxParagraphEditor.ReplaceText(only, 0, 4, "");
        TestReport.Check(emptied == P("<w:r><w:rPr><w:b/></w:rPr></w:r><w:bookmarkStart w:id=\"1\" w:name=\"m\"/><w:bookmarkEnd w:id=\"1\"/>"), "a paragraph of a link alone emptied: its marks and one run's look stay: " + emptied);
        string pictured = P(Link(T("LINK") + "<w:r><w:drawing/></w:r>") + T("z"));
        TestReport.Check(DocxParagraphEditor.ReplaceText(pictured, 0, 4, "").Contains("<w:hyperlink"), "a link that still holds a picture stays");
        Same(Shown(DocxParagraphEditor.ReplaceText(P(T("a") + Simple(T("link")) + T("z")), 1, 4, "")), "az", "an emptied simple HYPERLINK field goes");
        TestReport.Check(DocxParagraphEditor.ReplaceText(P(T("abc") + "<w:fldSimple w:instr=\" PAGE \"/>"), 0, 3, "").Contains("PAGE"), "another field is never taken for an emptied link");

        string noted = DocxNoteEditor.InsertReference(link, 6, WordDocumentNoteKind.Footnote, 5), before = DocxNoteEditor.InsertReference(first, 0, WordDocumentNoteKind.Footnote, 5), inside = DocxNoteEditor.InsertReference(link, 4, WordDocumentNoteKind.Footnote, 5);
        TestReport.Check(noted.Contains("</w:hyperlink><w:r><w:rPr><w:vertAlign") && before.IndexOf("footnoteReference", StringComparison.Ordinal) < before.IndexOf("<w:hyperlink", StringComparison.Ordinal)
                         && inside.IndexOf("footnoteReference", StringComparison.Ordinal) < inside.IndexOf("</w:hyperlink>", StringComparison.Ordinal), "a note's mark at a link's edge goes beside it, between its characters inside");
        string styled = P(Link(T("LINK", "<w:rPr><w:rStyle w:val=\"Hyperlink\"/></w:rPr>")) + T("z"));
        System.Xml.Linq.XElement Look(string style) => System.Xml.Linq.XElement.Parse("<w:rPr xmlns:w=\"" + DocxNoteEditor.WordNamespace + "\"><w:u w:val=\"single\"/></w:rPr>");
        bool HasLook(int offset) => DocxNoteEditor.InsertReference(styled, offset, WordDocumentNoteKind.Footnote, 5, "FootnoteReference", Look).Contains("<w:u ");
        TestReport.Check(!HasLook(0) && HasLook(2) && HasLook(4), "a note's mark before a link has none of the link's look; in it and after it, it has (Word, run 51739203831)");
    }

    private static void RunSplitsAndJoins()
    {
        string link = P(T("ab") + Link("<w:bookmarkStart w:id=\"1\" w:name=\"m\"/>" + T("LINK", LinkLook) + "<w:bookmarkEnd w:id=\"1\"/>") + T("cd"));
        string[] At(string xml, int offset) => [.. DocxParagraphEditor.ReplaceRange([xml], offset, offset, ["", ""])];
        string[] halves = At(link, 4);
        Same(string.Join("|", halves.Select(Shown)), "ab[LI_]|[NK_]cd", "Enter inside a link: both halves are the link");
        TestReport.Check(halves.All(half => half.Contains("<w:hyperlink w:anchor=\"place\" w:history=\"1\">")) && Count(string.Concat(halves), "bookmarkStart") == 1 && Count(string.Concat(halves), "bookmarkEnd") == 1, "each with its address; the marks once");
        Same(string.Join("|", At(link, 2).Select(Shown)), "ab|[LINK_]cd", "Enter before a link");
        Same(string.Join("|", At(link, 6).Select(Shown)), "ab[LINK_]|cd", "Enter after a link");
        string only = P(Link(T("LINK", LinkLook)));
        Same(string.Join("|", At(only, 4).Select(Shown)), "[LINK_]|", "Enter at the end of a paragraph that ends in a link: the new one starts plain");
        Same(string.Join("|", At(only, 0).Select(Shown)), "|[LINK_]", "Enter at the start of one that starts with a link");
        Same(Shown(DocxParagraphEditor.Join(halves[0], halves[1])), "ab[LI_][NK_]cd", "joined again: the text is whole");
        string nested = P(Link(T("a") + Link(T("bc")) + T("d")));
        Same(string.Join("|", At(nested, 2).Select(Shown)), "[a[b]]|[[c]d]", "a link in a link split in both");
        string emptyRun = DocxParagraphEditor.ReplaceText(P(Link(T("LI") + T("NK", "<w:rPr><w:rStyle w:val=\"Hyperlink\"/><w:b/></w:rPr>"))), 2, 2, "");      // [LI][bold, empty]
        string[] afterIt = At(emptyRun, 2);
        Same(string.Join("|", afterIt.Select(Shown)), "[LI]|**", "Enter at the end of a link whose last run was emptied: no link without text in the new paragraph");
        TestReport.Check(!afterIt[1].Contains("hyperlink", StringComparison.Ordinal), "nor an invisible one");
        const string PageBreak = "<w:lastRenderedPageBreak/>";      // where Word last broke the page: no content
        string broken = P(T("x") + Link($"<w:r>{PageBreak}<w:t>abc</w:t></w:r>"));
        Same(DocxParagraphEditor.ReplaceText(broken, 1, 3, ""), P(T("x")), "a link's text deleted, Word's page break mark left: the link goes");
        Same(DocxParagraphEditor.ReplaceText(P(Link($"<w:r>{PageBreak}<w:t>abc</w:t></w:r>")), 0, 3, ""), P("<w:r></w:r>"), "alone in its paragraph: one empty run stays, without the mark");
        string emptyStart = DocxParagraphEditor.ReplaceText(P(T("a") + Link(T("LI", "<w:rPr><w:b/></w:rPr>") + T("NK"))), 1, 2, "");
        TestReport.Check(!At(emptyStart, 1)[0].Contains("hyperlink", StringComparison.Ordinal), "Enter before a link whose first run was emptied: none left behind");
        Same(string.Join("|", DocxParagraphEditor.ReplaceRange([link, P(T("next"))], 4, 2, [""]).Select(Shown)), "ab[LI_]xt", "deleted from inside a link into the next paragraph");
        Same(string.Join("|", DocxParagraphEditor.ReplaceRange([link, P(T("next"))], 4, 2, ["Z"]).Select(Shown)), "ab[LIZ_]xt", "typed over that selection: the link goes on");
        Same(string.Join("|", DocxParagraphEditor.ReplaceRange([link], 4, 4, ["one", "two", "three"]).Select(Shown)), "ab[LIone_]|two|three[NK_]cd", "lines pasted inside a link: the first goes on in it, the later ones start their paragraphs before it");
    }

    private static void RunReadsAndFind()
    {
        string link = P(T("ab") + Link(T("LI", LinkLook) + "<w:proofErr w:type=\"spellStart\"/>" + T("N&amp;K", LinkLook)) + T("cd")).Replace($"<w:p {W}>", "<w:p>");
        TestReport.Check(DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(link), out string? fast, out _) && fast == "abLIN&Kcd" && fast == DocxParagraphEditor.Text(link), "the find's reader gives the same text: " + fast);
        string nested = P(Link(T("a") + Link("<w:r/>" + T("b")) + "<w:hyperlink/>" + T("c") + "<w:ins w:id=\"1\">" + T("no") + "</w:ins>") + "<w:smartTag>" + T("no") + "</w:smartTag>" + T("d")).Replace($"<w:p {W}>", "<w:p>");
        TestReport.Check(DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(nested), out string? deep, out _) && deep == "abcd" && deep == DocxParagraphEditor.Text(nested), "and of a link in a link: " + deep);
        TestReport.Check(!DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(P(Simple(T("a")))), out _, out _), "a simple HYPERLINK field is left to the full reader");
        foreach (string code in new[] { " PAGE ", "PAGEREF x \\* HYPERLINKED", "" })
            TestReport.Check(DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(P(T("a") + $"<w:fldSimple w:instr=\"{code}\">" + T("7") + "</w:fldSimple>" + T("z"))), out _, out _) == false && DocxParagraphEditor.Text(P(T("a") + $"<w:fldSimple w:instr=\"{code}\">" + T("7") + "</w:fldSimple>" + T("z"))) == (code.Length == 0 ? "az" : $"a{DocxNoteFields.FieldCharacter}z"), $"another simple field is one character (without a code, nothing), by the full reader: '{code}'");
        foreach (string code in new[] { "hyperlink x", " \t Hyperlink &quot;x&quot;" })
            TestReport.Check(!DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(P($"<w:fldSimple w:dirty=\"1\" w:instr = '{code}'>" + T("a") + "</w:fldSimple>")), out _, out _), $"a link's code however written: '{code}'");
        string coded = P(Link(Char("begin") + Code("PAGE") + Char("end")) + T("a"));
        TestReport.Check(!DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(coded), out _, out _) && DocxParagraphEditor.Text(coded) == $"{DocxNoteFields.FieldCharacter}a", "a link holding a field's code alone: one character");
        RunBesideCodedLinks();
        RunFieldInLink();

        TestReport.Check(DocxParagraphFormatter.RangeText(link, 1, 5) == "bLIN" && DocxParagraphFormatter.RangeText(link, 0, 2) == "ab", "copy takes the characters of the range alone");
        Same(Shown(DocxParagraphEditor.ReplaceEach(link.Replace("<w:p>", $"<w:p {W}>"), [(1, 3, "x"), (4, 5, ""), (7, 9, "z")])), "ax[I_&K_]z", "find and replace: each new text on the side of its first character");
        Same(Shown(DocxParagraphEditor.ReplaceEach(P(T("ab") + Link(T("LINK")) + T("cd")), [(2, 2, "1"), (6, 6, "2"), (7, 8, "3")])), "ab1[LINK]2c3", "places at a link's edges: beside it");
        Same(Shown(DocxParagraphEditor.ReplaceEach(P(T("ab") + Link(T("LINK")) + T("cd")), [(2, 6, "")])), "abcd", "a link replaced with nothing goes");
    }

    /// <summary>
    /// The paragraph's text before the text of links was counted (14eca8bc): its direct runs', one by one. Null: a paragraph whose text
    /// was not known then (a field's code or a tracked deletion in one of them).
    /// </summary>
    internal static List<string>? TextBesideLinks(string xml)
    {
        try
        {
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
            if (tags[0].Kind == DocxEditXmlTagKind.Empty) return [];
            return [.. DocxEditXmlTags.ChildrenOf(tags, 0).Where(child => tags[child].LocalName == "r" && tags[child].Prefix == tags[0].Prefix)
                .Select(child => DocxRunEditor.RunText(xml.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start)))];
        }
        catch (DocxEditRefusedException) { return null; }
    }

    /// <summary>The paragraph's text now holds all of <paramref name="pieces"/> in their order.</summary>
    internal static bool HoldsAll(string xml, List<string> pieces)
    {
        string text;
        try { text = DocxParagraphEditor.Text(xml); } catch (DocxEditRefusedException) { return false; }
        int at = 0;
        foreach (string piece in pieces)
        {
            int found = text.IndexOf(piece, at, StringComparison.Ordinal);
            if (found < 0) return false;
            at = found + piece.Length;
        }
        return true;
    }

    /// <summary>Beside a link left whole, one that holds a tracked deletion: each paragraph's text is what is beside it, and the edits there leave it or take it with a deletion over it.</summary>
    private static void RunBesideCodedLinks()
    {
        string field = "<w:r><w:delText>gone</w:delText></w:r>";
        (string Content, string Found)[] cases =
        [
            (T("see ") + Link(T("Title ") + field) + T(" now"), "see  now"),
            (Link(T("Title") + field) + T(" after"), " after"),
            (T("before ") + Link(T("Title") + field), "before "),
            (T("a ") + Simple(T("Title") + field) + T(" z"), "a  z"),
            (T("a ") + Link(T("one") + Link(field) + T("two")) + T(" z"), "a onetwo z"),      // was "a  z": the outer link holds no code itself
            (T("a ") + Link(T("one") + Link(T("in")) + field) + T(" z"), "a  z"),
            (T("a ") + Link("<w:r><w:delText>x</w:delText></w:r>") + T("z"), "a z"),
            (T("a ") + Link(field) + Link(T("LINK")) + T(" z"), "a LINK z"),      // was "a  z"
        ];
        foreach ((string content, string expected) in cases)
        {
            string xml = P(content).Replace($"<w:p {W}>", "<w:p>");
            bool isRead = DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(xml), out string? fast, out _);
            string text = DocxParagraphEditor.Text(xml);
            TestReport.Check(text == expected && HoldsAll(xml, TextBesideLinks(xml)!) && (!isRead || fast == expected) && (isRead || content.Contains("delText") || content.Contains("fldSimple") || Count(content, "<w:hyperlink") > 1),
                             $"beside a link holding a tracked deletion the text is found: '{text}'{(isRead ? "" : " (the full reader)")}");
        }

        string coded = Link(T("Title ") + field), line = P(T("see ") + coded + T(" now"));
        Same(DocxParagraphEditor.ReplaceText(line, 6, 0, "x"), P(T("see ") + coded + T(" nxow")), "typed after it");
        TestReport.Check(DocxParagraphEditor.ReplaceText(line, 1, 2, "o").Contains(coded, StringComparison.Ordinal), "typed over text before it: the link is as it was");
        Same(DocxParagraphEditor.ReplaceTextDeletingNotes(line, 3, 2, ""), P(T("see") + T("now")), "a deletion that runs over it takes it");
        Same(DocxParagraphEditor.ReplaceTextDeletingNotes(line, 2, 2, ""), P(T("se") + coded + T(" now")), "one that ends at it does not");
        Same(DocxParagraphEditor.ReplaceTextDeletingNotes(line, 4, 1, ""), P(T("see ") + coded + T("now")), "one that starts at it does not");
        Same(DocxParagraphEditor.ReplaceRange([line], 3, 5, [""])[0], P(T("see") + T("now")), "the same as a range");
        TestReport.Check(DocxParagraphSearch.ReplacePlaces(line, [0, 8], "x") is var found && found.Contains(coded) && DocxParagraphEditor.Text(found) == "x", "a find's match over it: its text is not the match's, it stays");
        string plain = P(T("one two")), lastLine = P(T("three ") + coded + T(" four"));
        TestReport.Check(DocxParagraphEditor.ReplaceRange([plain, line, plain], 3, 3, [""])[0] is var over && !over.Contains("hyperlink") && !over.Contains("delText") && DocxParagraphEditor.Text(over) == "one two", "over paragraphs: the one between goes with its link: " + over);
        TestReport.Check(!DocxParagraphEditor.ReplaceRange([plain, line, P(coded), plain], 3, 3, ["", "x"]).Any(one => one.Contains("delText")), "and typed over");
        TestReport.Check(DocxParagraphEditor.ReplaceRange([line, plain], 3, 3, [""])[0] is var fromLine && !fromLine.Contains("delText") && DocxParagraphEditor.Text(fromLine) == "see two", "a link after the range's start in its first paragraph goes");
        TestReport.Check(DocxParagraphEditor.ReplaceRange([plain, lastLine], 3, 7, [""])[0] is var toLine && !toLine.Contains("delText") && DocxParagraphEditor.Text(toLine) == "onefour", "and one before its end in the last");
        TestReport.Check(DocxParagraphEditor.ReplaceRange([line, lastLine], 4, 6, [""])[0] is var edges && Count(edges, "<w:delText") == 2, "those at the range's ends stay");
        string half = Link(Char("begin") + Code(" PAGE ") + T("x"));
        bool isRefused = false;
        try { DocxParagraphEditor.ReplaceRange([plain, P(half + T("a")), plain], 3, 3, [""]); } catch (DocxEditRefusedException refused) { isRefused = refused.Reason == DocxEditRefusal.Field; }
        TestReport.Check(isRefused, "a link that holds one end of a field is not deleted: refused");
        string Control(string text) => $"<w:sdt><w:sdtContent>{T(text)}</w:sdtContent></w:sdt>";
        string three = P(T("see ") + Control("A") + Control("B") + Control("C") + T(" now"));
        (string Line, int From, int To, int? Before, int? EndBefore, string Taken)[] copies =
        [
            (line, 4, 8, 0, 0, "Title  now"), (line, 4, 8, 1, 0, " now"), (line, 0, 4, 0, 0, "see "), (line, 0, 4, 0, 1, "see Title "), (line, 4, 4, 0, 1, "Title "),
            (line, 4, 8, 1, null, " now"), (line, 0, 4, 0, null, "see "),
            (three, 4, 4, 1, 2, "B"), (three, 4, 4, 0, 2, "AB"), (three, 0, 4, null, 2, "see AB"), (three, 4, 8, 2, null, "C now"), (three, 4, 8, null, null, "ABC now"),
        ];
        foreach ((string copied, int from, int to, int? startsPast, int? endsPast, string taken) in copies)
        {
            string text = DocxParagraphFormatter.RangeText(copied, from, to, startsPast, endsPast);
            var html = new DocxClipboardHtml(_ => 0, (_, _, _) => default, _ => false);
            html.AddParagraph(copied, from, to, startsPast, endsPast);
            string htmlText = System.Text.RegularExpressions.Regex.Replace(html.ToString(), "<[^>]*>", "").Replace("&nbsp;", " ").Replace("&#160;", " ");
            TestReport.Check(text == taken && htmlText.Replace('\u00a0', ' ') == taken, $"a copy of {from}..{to} on its sides of the link takes '{text}', as HTML '{htmlText}'");
        }
        TestReport.Check(DocxParagraphFormatter.RangeText(P(T("see ") + coded), 0, 4) == "see Title " && DocxParagraphFormatter.RangeText(P(T("see ") + coded), 0, 4, 0, 0) == "see ", "at the paragraph's end: taken unless told that the selection ends before it");
        TestReport.Check(DocxParagraphEditor.ReplaceText(line, 0, 8, "").Contains(coded, StringComparison.Ordinal), "all the text beside it deleted: the link stays");
        string[] halves = [.. DocxParagraphEditor.ReplaceRange([line], 6, 6, ["", ""])];
        TestReport.Check(halves[0] == P(T("see ") + coded + T(" n")) && halves[1] == P(T("ow")), "Enter after it");

        string path = DocxFormatEditTest.WritePackage("links-coded.docx", LinkStyle, "<w:p>" + T("see one ") + coded + T(" now one") + "</w:p><w:p>" + T("End") + "</w:p>");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        TestReport.Check(Found(document) == "see one  now one", "the document's find");
        DocxEditOutcome replaced = document.ApplyParagraphEdit(0, new DocxParagraphReplaceFound(1, new DocxParagraphSearch("one"), "two"));
        TestReport.Check(replaced.Replaced == 2 && document.ParagraphText(0) == "see two  now two" && document.BlockXml(0).Contains(coded, StringComparison.Ordinal), "Replace All beside it, the link byte for byte");
        document.Undo();
        TestReport.Check(document.ParagraphText(0) == "see one  now one", "undone");
        TestReport.Check(document.SelectionText(0, 8, 0, 12) == "Title  now" && document.SelectionText(0, 8, 0, 12, placesBefore: 1) == " now" && document.SelectionText(0, 8, 0, 8, endPlacesBefore: 1) == "Title "
                         && document.SelectionText(0, 8, 1, 3, placesBefore: 1) == " now one\nEnd" && document.SelectionHtml(0, 8, 0, 8) == "" && document.SelectionHtml(0, 8, 0, 8, endPlacesBefore: 1).Contains("Title"), "a selection's text and HTML on its sides of the link");
        string before = document.BlockXml(0);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(4, 8, ""));
        TestReport.Check(document.ParagraphText(0) == "see  one" && !document.BlockXml(0).Contains("delText"), "a deletion over it in the document");
        document.Undo();
        TestReport.Check(document.BlockXml(0) == before, "undone: the link back byte for byte");

        static string Cell(string content) => "<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr><w:p>" + content + "</w:p></w:tc>";
        string table = $"<w:tbl {W}><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr>" + Cell(T("one ") + coded) + Cell(T("two")) + "</w:tr></w:tbl>";
        TestReport.Check(DocxTableText.Read(table).Text == "one \atwo", "a table with such a link in a cell is read");
        path = DocxFormatEditTest.WritePackage("links-coded-table.docx", LinkStyle, table.Replace(" " + W, "") + "<w:p>" + T("End") + "</w:p>");
        using DocxWindowedDocument tabled = DocxWindowedDocument.Open(path, InMemory);
        tabled.ScanAhead(int.MaxValue);
        TestReport.Check(Found(tabled) == "one \atwo", "found in");
        tabled.ApplyParagraphEdit(0, new DocxParagraphReplaceText(3, 0, "x"));
        tabled.ApplyParagraphEdit(0, new DocxParagraphReplaceText(9, 0, "y"));
        TestReport.Check(Found(tabled) == "onex \atwoy" && tabled.BlockXml(0).Contains(coded, StringComparison.Ordinal), "and typed in, beside the link and in the other cell: " + Found(tabled));

        static string? Found(DocxWindowedDocument document) => document.FindTexts(0, 10).Texts[0];
    }

    /// <summary>Runs of a tracked insertion and of a content control, no links, are still not the paragraph's text; a copy takes them.</summary>
    private static void RunOtherNestedRuns()
    {
        string inserted = "<w:ins w:id=\"1\" w:author=\"x\" w:date=\"2026-01-01T00:00:00Z\">" + T("IN") + "</w:ins>", control = "<w:sdt><w:sdtPr/><w:sdtContent>" + T("SD") + "</w:sdtContent></w:sdt>";
        string path = DocxFormatEditTest.WritePackage("links-other-nested.docx", LinkStyle, "<w:p>" + T("ab") + inserted + T("cd") + "</w:p><w:p>" + T("ab") + control + T("cd") + "</w:p><w:p>" + T("ab") + control + "</w:p>");
        foreach ((int block, string nested, string text) in new[] { (0, inserted, "IN"), (1, control, "SD") })
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            document.ScanAhead(int.MaxValue);
            string name = text == "IN" ? "a tracked insertion" : "a content control";
            TestReport.Check(document.SelectionText(block, 0, block, int.MaxValue) == $"ab{text}cd" && document.SelectionText(block, 0, block, 2) == "ab"
                             && document.SelectionText(block, 2, block, 3) == text + "c" && document.SelectionText(block, 3, block, 4) == "d", $"{name}: a copy takes its text at its place");
            TestReport.Check(document.ParagraphText(block) == "abcd" && document.FindTexts(block, 1).Texts[0] == "abcd", $"{name}: not text of the paragraph");
            DocxEditOutcome formatted = document.ApplyParagraphEdit(block, new DocxParagraphFormatRange(0, block, 4, new DocxRunFormat(Bold: true)));
            TestReport.Check(formatted is { Changed: true, UnformattedRuns: 0 } && Count(document.BlockXml(block), "<w:r><w:rPr><w:b/><w:bCs/></w:rPr>") == 3, $"{name}: formatted with the text around it");
            document.Undo();
            document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(3, 0, "x"));
            document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(1, 0, "y"));
            TestReport.Check(document.ParagraphText(block) == "aybcxd" && document.BlockXml(block).Contains(nested, StringComparison.Ordinal), $"{name}: typing beside it leaves it");
        }
        using DocxWindowedDocument last = DocxWindowedDocument.Open(path, InMemory);
        last.ScanAhead(int.MaxValue);
        TestReport.Check(last.SelectionText(2, 0, 2, 1) == "a" && last.SelectionText(2, 0, 2, 2) == "abSD", "one at a paragraph's end: taken with the end only");
    }

    /// <summary>A format over what has no length in the text: in LibreOffice all of it is characters of the text (DocumentContentOperationsManager.cxx lcl_InsAttr).</summary>
    private static void RunFormatOverNested()
    {
        var bold = new DocxRunFormat(Bold: true);
        const string Look = "<w:rPr><w:b/><w:bCs/></w:rPr>";
        string inserted = "<w:ins w:id=\"1\" w:author=\"x\">" + T("IN") + "</w:ins>", deleted = "<w:del w:id=\"2\" w:author=\"x\"><w:r><w:delText>OUT</w:delText></w:r></w:del>";
        string text = P(T("ab") + inserted + deleted + T("cd"));
        string Over(string xml, int from, int to, DocxRunFormat format, out int left, int? places = null, int? endPlaces = null) =>
            DocxParagraphFormatter.FormatRange(xml, from, to, new DocxParagraphFormatter.RunLooks(format), out left, places, endPlaces);
        TestReport.Check(Count(Over(text, 1, 3, bold, out int left), Look) == 4 && left == 0, "bold over a tracked insertion and a deletion: their runs too");
        TestReport.Check(!Over(text, 0, 2, bold, out left).Contains("<w:ins w:id=\"1\" w:author=\"x\"><w:r><w:rPr>") && left == 1, "a range that ends beside it, the side not told: left, and told");
        TestReport.Check(Count(Over(text, 0, 2, bold, out left, 0, int.MaxValue), Look) == 3 && left == 0, "a range told to end past it takes it");
        TestReport.Check(Count(Over(text, 2, 4, bold, out left, 1, 2), Look) == 2 && left == 0, "a range told to start past the insertion: the deletion behind it goes with it");
        TestReport.Check(Count(Over(text, 2, 2, bold, out left, 0, int.MaxValue), Look) == 2, "a range over it alone");
        TestReport.Check(Over(text, 2, 2, bold, out left) == text, "a caret beside it formats nothing");
        string upper = Over(P(T("one ") + "<w:ins w:id=\"1\" w:author=\"x\">" + T("two ") + "</w:ins>" + T("three")), 0, int.MaxValue, new DocxRunFormat { ChangeCase = "title" }, out _);
        TestReport.Check(upper.Contains(">One <") && upper.Contains(">Two <") && upper.Contains(">Three<"), "a change of case over it: " + upper);

        string control = P(T("ab") + "<w:sdt><w:sdtPr><w:id w:val=\"5\"/><w:text/></w:sdtPr><w:sdtContent>" + T("SD") + "</w:sdtContent></w:sdt>" + T("cd"));
        TestReport.Check(Over(control, 0, int.MaxValue, bold, out _).Contains("<w:sdtPr>" + Look + "<w:id w:val=\"5\"/>"), "a content control's own look with its text's, as Word writes it");

        string Mark(string look) => "<w:r>" + look + "<w:footnoteReference w:id=\"2\"/></w:r>";
        const string Raised = "<w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr>", Styled = "<w:rPr><w:rStyle w:val=\"FootnoteReference\"/></w:rPr>";
        TestReport.Check(Over(P(T("a") + Mark(Raised) + T("b")), 0, 2, bold, out _).Contains("<w:rPr><w:b/><w:bCs/><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference"), "bold over a note's mark");
        TestReport.Check(Over(P(T("a") + Mark(Styled)), 0, int.MaxValue, bold, out _).Contains("<w:rPr><w:rStyle w:val=\"FootnoteReference\"/><w:b/><w:bCs/></w:rPr><w:footnoteReference"), "a mark at the end of a paragraph the range goes on past");
        TestReport.Check(!Over(P(T("a") + Mark(Styled)), 0, 1, bold, out left).Contains("FootnoteReference\"/><w:b/>") && left == 0, "one the range may end before: left");
        foreach (DocxRunFormat lowering in new[] { new DocxRunFormat(Clear: true), new DocxRunFormat { VertAlign = "baseline" } })
            foreach (string look in new[] { Raised, Styled })
                TestReport.Check(Over(P(T("a") + Mark(look) + T("b")), 0, int.MaxValue, lowering, out _).Contains(Mark(look)), "a note's number stays raised (txtftn.cxx SwFootnoteSave)");
        // at a caret: the word it is inside, or its link
        string Word(string xml, int at) { (int from, int to) = DocxWordAt.Of(xml, at); return from == to ? "" : DocxParagraphEditor.Text(xml).Substring(from, to - from); }
        string sentence = P(T("see don't stop 3.14 a_b, שו\"ת רש\"י end. "));
        foreach ((int at, string word) in new[] { (1, "see"), (0, ""), (3, ""), (4, ""), (7, "don't"), (8, "don't"), (16, "3.14"), (17, "3.14"), (22, "a_b"), (23, ""), (27, "שו\"ת"), (28, "שו\"ת"), (32, "רש\"י"), (37, "end"), (38, "") })
            Same(Word(sentence, at), word, $"the word at {at}");
        Same(Word(P(T("see ") + Link(T("the place")) + T(" now")), 4), "the place", "a caret at a link's start: the link");
        Same(Word(P(T("ab") + Mark(Styled) + T("cd")), 1), "ab", "a note's mark ends a word");
        Same(Word(P(T("ab") + Mark(Styled) + T("cd")), 2), "", "a caret at a note's mark is in no word");
        string own = P("<w:r><w:footnoteRef/></w:r>" + T(" note"));
        TestReport.Check(Over(own, 0, int.MaxValue, bold, out _).Contains("<w:r><w:footnoteRef/></w:r>"), "the number in the note itself is not its text");
    }

    /// <summary>Edits after, at and over a tracked insertion or a content control: what each leaves of the text (brackets: in it).</summary>
    private static void RunEditsAfterNested()
    {
        string inserted = "<w:ins w:id=\"1\" w:author=\"x\" w:date=\"2026-01-01T00:00:00Z\">" + T("IN") + "</w:ins>", control = "<w:sdt><w:sdtPr><w:id w:val=\"5\"/></w:sdtPr><w:sdtContent>" + T("IN") + "</w:sdtContent></w:sdt>";
        string deleted = "<w:del w:id=\"1\" w:author=\"x\" w:date=\"2026-01-01T00:00:00Z\"><w:r><w:delText>IN</w:delText></w:r></w:del>";
        foreach (string nested in new[] { inserted, control, deleted })
        {
            string path = DocxFormatEditTest.WritePackage("edits-after-nested.docx", LinkStyle, "<w:p>" + T("ab") + nested + T("cdef") + "</w:p><w:p>" + T("next") + "</w:p>");
            string After(params DocxParagraphEdit[] edits)
            {
                using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
                document.ScanAhead(int.MaxValue);
                foreach (DocxParagraphEdit edit in edits)
                    try { document.ApplyParagraphEdit(0, edit); } catch (DocxEditRefusedException refused) { return "refused: " + refused.Message; }
                string Read(int block)
                {
                    string xml = document.BlockXml(block).Replace("<w:ins ", "[<w:ins ").Replace("</w:ins>", "</w:ins>]").Replace("<w:sdt>", "[<w:sdt>").Replace("</w:sdt>", "</w:sdt>]").Replace("<w:del ", "[<w:del ").Replace("</w:del>", "</w:del>]");
                    return System.Text.RegularExpressions.Regex.Replace(System.Text.RegularExpressions.Regex.Replace(xml, "<w:b/>", "*"), "<[^>]*>", "");
                }
                return string.Join("/", Enumerable.Range(0, document.BlockCount).Select(Read)).TrimEnd('/');      // the section's last
            }
            string name = nested == inserted ? "insertion" : nested == control ? "control" : "deletion";
            (string what, string wanted, DocxParagraphEdit[] edits)[] cases =
            [
                ("typed after it", "ab[IN]cXdef/next", [new DocxParagraphReplaceText(3, 0, "X")]),
                ("deleted after it", "ab[IN]cf/next", [new DocxParagraphReplaceText(3, 2, "")]),
                ("replaced after it", "ab[IN]cXYf/next", [new DocxParagraphReplaceRange(3, 0, 5, ["XY"])]),
                ("Enter after it", "ab[IN]c/def/next", [new DocxParagraphReplaceRange(3, 0, 3, ["", ""])]),
                ("bold after it", "ab[IN]c*def/next", [new DocxParagraphFormatRange(3, 0, 6, new DocxRunFormat(Bold: true))]),
                ("pasted lines after it", "ab[IN]c1/2def/next", [new DocxParagraphReplaceRange(3, 0, 3, ["1", "2"])]),
                ("typed at it", "abX[IN]cdef/next", [new DocxParagraphReplaceText(2, 0, "X")]),
                ("Enter at it", "ab[IN]/cdef/next", [new DocxParagraphReplaceRange(2, 0, 2, ["", ""])]),
                ("deleted over it", "a[IN]def/next", [new DocxParagraphReplaceText(1, 2, "")]),
                ("replaced over it to the next paragraph", "aZ[IN]xt", [new DocxParagraphReplaceRange(1, 1, 2, ["Z"])]),
                ("joined with the next", "ab[IN]cdefnext", [new DocxParagraphJoinNext()]),
                ("typed twice after it", "ab[IN]cXYdef/next", [new DocxParagraphReplaceText(3, 0, "X"), new DocxParagraphReplaceText(4, 0, "Y", ContinuesUndoStep: true)]),
            ];
            foreach ((string what, string wanted, DocxParagraphEdit[] edits) in cases)
            {
                // a content control all in the range goes with it (LibreOffice: ndtxt.cxx EraseText, an attribute that ends before the range's end); a tracked change stays
                string expected = nested == control && what is ("deleted over it" or "replaced over it to the next paragraph") ? wanted.Replace("[IN]", "") : wanted;
                string made = After(edits);
                TestReport.Check(made == expected, $"{name}, {what}: {made}");
            }
        }
    }

    /// <summary>A document: one undo step, the journal, a table's cell, a select-all, saved and read back, for real Word in docx-package-save.yml.</summary>
    private static void RunDocument()
    {
        string body = "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"place\"/>" + T("Target") + "<w:bookmarkEnd w:id=\"0\"/></w:p>"
            + "<w:p>" + T("See ") + Link(T("the first link", LinkLook)) + T(" here.") + "</w:p>"
            + "<w:p>" + T("See ") + Char("begin") + Code(" HYPERLINK \\l \"place\" ") + Char("separate") + T("the second link", LinkLook) + Char("end") + T(" here.") + "</w:p>"
            + "<w:p>" + T("See ") + Simple(T("the third link", LinkLook)) + T(" here.") + "</w:p>"
            + "<w:p>" + T("Type ") + Link(T("in this link", LinkLook)) + T(" too.") + "</w:p>"
            + "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr><w:p>" + Link(T("cell link", LinkLook)) + "</w:p></w:tc></w:tr></w:tbl>"
            + "<w:p>" + T("End") + "</w:p>";
        string path = DocxFormatEditTest.WritePackage("links-source-v1.docx", LinkStyle, body);
        string journals = Path.Combine(TestReport.OutputDirectory, "package-save", "links-journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        var bold = new DocxRunFormat(Bold: true);
        string[] formatted;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            string[] All() => Enumerable.Range(0, 7).Select(document.BlockXml).ToArray();
            string[] original = All();
            DocxEditOutcome all = document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 6, 3, new DocxRunFormat(Italic: true)));
            TestReport.Check(all is { Changed: true, UnformattedRuns: 0, SkippedTables: 0 } && Enumerable.Range(0, 7).All(b => Count(System.Text.RegularExpressions.Regex.Replace(document.BlockXml(b), "<w:pPr>.*?</w:pPr>", ""), "<w:i/>") == Count(original[b], "<w:r>")), "select all over links of every kind: nothing left unformatted");
            document.Undo();
            TestReport.Check(All().SequenceEqual(original) && !document.CanUndo, "one undo takes it back");

            foreach (int block in new[] { 1, 2, 3 }) document.ApplyParagraphEdit(block, new DocxParagraphFormatRange(8, block, 14, bold));      // "first ", "second", "third "
            document.ApplyParagraphEdit(4, new DocxParagraphReplaceText(7, 0, "side"));
            document.ApplyParagraphEdit(4, new DocxParagraphReplaceText(21, 0, " and after", ContinuesUndoStep: true));
            document.ApplyParagraphEdit(5, new DocxParagraphFormatRange(0, 5, 4, bold));
            document.ApplyParagraphEdit(4, new DocxParagraphSplit(1, 6));      // after "inside"
            TestReport.Check(document.ParagraphText(4) == "Type inside" && document.ParagraphText(5) == " this link and after too.", $"typed in and after a link, then split: {document.ParagraphText(4)}|{document.ParagraphText(5)}");
            formatted = Enumerable.Range(0, 8).Select(document.BlockXml).ToArray();
            document.FlushJournalToDisk();
        }
        string saved = Path.Combine(Path.GetDirectoryName(path)!, "links-v1.docx");
        File.Delete(saved);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(Enumerable.Range(0, 8).Select(document.BlockXml).SequenceEqual(formatted), "after a crash the journal makes the same document");
            document.SaveEditsAsCopy(saved);
            document.DiscardJournal();
        }
        using DocxWindowedDocument reopened = DocxWindowedDocument.Open(saved, InMemory);
        reopened.ScanAhead(int.MaxValue);
        TestReport.Check(Enumerable.Range(0, 8).Select(reopened.BlockXml).SequenceEqual(formatted), "saved and opened again: the same");
        string first = reopened.RenderBlocks(1, 1)[0].Html;
        TestReport.Check(Count(first, "href=\"#") >= 1 && first.Contains("bold"), "the drawn link has its bold part: " + first);
    }
}
