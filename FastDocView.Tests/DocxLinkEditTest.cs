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
        RunDocument();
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
        TestReport.Check(DocxParagraphFormatter.NestedRunCount(link, 0, 17) == 0, "no run of a link is counted as left unformatted");
        TestReport.Check(DocxParagraphFormatter.NestedRunCount(P(T("a") + "<w:ins w:id=\"1\" w:author=\"x\">" + T("b") + "</w:ins>" + T("c")), 0, 2) == 1, "a tracked insertion's still is");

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
        string page = P(T("a") + "<w:fldSimple w:instr=\" PAGE \">" + T("7") + "</w:fldSimple>" + T("z"));
        TestReport.Check(DocxParagraphEditor.Text(page) == "az" && DocxParagraphFormatter.NestedRunCount(page, 0, 2) == 1, "another simple field's result is not text of the paragraph");
        string pageRef = P("<w:fldSimple w:instr=\" PAGEREF x \\* HYPERLINKED \">" + T("7") + "</w:fldSimple>" + T("z"));
        TestReport.Check(DocxParagraphEditor.Text(pageRef) == "z", "the word elsewhere in a field's code makes no link");

        // a table of contents' entry: a link holding a field
        string entry = P(Link(T("Title") + "<w:r><w:tab/></w:r>" + Char("begin") + Code(" PAGEREF x \\h ") + Char("separate") + T("7") + Char("end")));
        string entryBold = DocxParagraphFormatter.FormatRange(entry, 0, int.MaxValue, bold);
        TestReport.Check(DocxParagraphEditor.Text(entry, keepsCodes: true) == "Title\t7" && Count(entryBold, "<w:b/>") == 7 && Count(entryBold, " PAGEREF x \\h ") == 1, "a field inside a link: every run formatted, the code kept");
        TestReport.Check(Refused(() => DocxParagraphEditor.ReplaceText(entry, 0, 0, "x")), "typing in a paragraph with a field's code is refused as it is outside a link");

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
        Same(string.Join("|", DocxParagraphEditor.ReplaceRange([link, P(T("next"))], 4, 2, [""]).Select(Shown)), "ab[LI_]xt", "deleted from inside a link into the next paragraph");
        Same(string.Join("|", DocxParagraphEditor.ReplaceRange([link, P(T("next"))], 4, 2, ["Z"]).Select(Shown)), "ab[LIZ_]xt", "typed over that selection: the link goes on");
        Same(string.Join("|", DocxParagraphEditor.ReplaceRange([link], 4, 4, ["one", "two", "three"]).Select(Shown)), "ab[LIone_]|two|three[NK_]cd", "lines pasted inside a link: the first goes on in it, the later ones start their paragraphs before it");
    }

    private static void RunReadsAndFind()
    {
        string link = P(T("ab") + Link(T("LI", LinkLook) + "<w:proofErr w:type=\"spellStart\"/>" + T("N&amp;K", LinkLook)) + T("cd")).Replace($"<w:p {W}>", "<w:p>");
        TestReport.Check(DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(link), out string? fast) && fast == "abLIN&Kcd" && fast == DocxParagraphEditor.Text(link), "the find's reader gives the same text: " + fast);
        string nested = P(Link(T("a") + Link("<w:r/>" + T("b")) + "<w:hyperlink/>" + T("c") + "<w:ins w:id=\"1\">" + T("no") + "</w:ins>") + "<w:smartTag>" + T("no") + "</w:smartTag>" + T("d")).Replace($"<w:p {W}>", "<w:p>");
        TestReport.Check(DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(nested), out string? deep) && deep == "abcd" && deep == DocxParagraphEditor.Text(nested), "and of a link in a link: " + deep);
        TestReport.Check(!DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(P(Simple(T("a")))), out _), "a simple field is left to the full reader");
        string coded = P(Link(Char("begin") + Code("PAGE") + Char("end")) + T("a"));
        TestReport.Check(DocxParagraphText.TryRead(System.Text.Encoding.UTF8.GetBytes(coded), out string? none) && none is null, "a field's code in a link: not read, as outside one");

        TestReport.Check(DocxParagraphFormatter.RangeText(link, 1, 5) == "bLIN" && DocxParagraphFormatter.RangeText(link, 0, 2) == "ab", "copy takes the characters of the range alone");
        Same(Shown(DocxParagraphEditor.ReplaceEach(link.Replace("<w:p>", $"<w:p {W}>"), [(1, 3, "x"), (4, 5, ""), (7, 9, "z")])), "ax[I_&K_]z", "find and replace: each new text on the side of its first character");
        Same(Shown(DocxParagraphEditor.ReplaceEach(P(T("ab") + Link(T("LINK")) + T("cd")), [(2, 2, "1"), (6, 6, "2"), (7, 8, "3")])), "ab1[LINK]2c3", "places at a link's edges: beside it");
        Same(Shown(DocxParagraphEditor.ReplaceEach(P(T("ab") + Link(T("LINK")) + T("cd")), [(2, 6, "")])), "abcd", "a link replaced with nothing goes");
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
            TestReport.Check(all is { Changed: true, UnformattedRuns: 0, SkippedTables: 0 } && Enumerable.Range(0, 7).All(b => Count(document.BlockXml(b), "<w:i/>") == Count(original[b], "<w:r>")), "select all over links of every kind: nothing left unformatted");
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
