using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Edits beside a link that holds a field's code, or beside a simple field, at a place told with its side (<see cref="DocxNestedPlace"/>): NOTES.md "Text inside links".
/// </summary>
internal static class DocxNestedPlaceTest
{
    private static readonly XNamespace Ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };
    private const string LinkStyle = "<w:style w:type=\"character\" w:styleId=\"Hyperlink\"><w:name w:val=\"Hyperlink\"/><w:rPr><w:color w:val=\"0563C1\"/></w:rPr></w:style>";
    private const string Styled = "<w:rPr><w:rStyle w:val=\"Hyperlink\"/></w:rPr>", Bold = "<w:rPr><w:b/></w:rPr>";

    private static string T(string text, string look = "") => $"<w:r>{look}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";
    private static string Char(string type) => $"<w:r><w:fldChar w:fldCharType=\"{type}\"/></w:r>";
    private static string Ref(string text) => Char("begin") + "<w:r><w:instrText> PAGEREF x </w:instrText></w:r>" + Char("separate") + T(text) + Char("end");
    private static string Held(string text, string number = "7") => $"<w:hyperlink w:anchor=\"x\">{T(text, Styled)}{Ref(number)}</w:hyperlink>";
    private static string Page(string number) => $"<w:fldSimple w:instr=\" PAGE \">{T(number)}</w:fldSimple>";
    private static string Link(string text) => $"<w:hyperlink w:anchor=\"y\">{T(text, Styled)}</w:hyperlink>";
    private static string P(string content) => $"<w:p xmlns:w=\"{Ns}\">{content}</w:p>";
    private static int At(int offset, int nestedBefore) => DocxNestedPlace.Of(offset, nestedBefore);

    /// <summary>The element, the prefix declared where the document's root does it.</summary>
    private static XElement Read(string xml) => XElement.Parse(xml.Contains("xmlns:w=") ? xml : xml.Insert(xml.IndexOfAny([' ', '>', '/']), $" xmlns:w=\"{Ns}\""));

    /// <summary>The texts, those in a link or a simple field in brackets, a styled one with _, a bold one with *, a note's reference as ^.</summary>
    private static string Shown(string xml)
    {
        static string Of(XElement parent) => string.Concat(parent.Elements().Select(e => e.Name == Ns + "r" ? RunShown(e) : e.Name == Ns + "hyperlink" || e.Name == Ns + "fldSimple" ? $"[{Of(e)}]" : ""));
        static string RunShown(XElement run)
        {
            if (run.Element(Ns + "footnoteReference") is not null) return "^";
            string text = string.Concat(run.Elements(Ns + "t").Select(t => t.Value));
            if (text.Length == 0) return "";
            return text + (run.Element(Ns + "rPr")?.Element(Ns + "rStyle") is null ? "" : "_") + (run.Element(Ns + "rPr")?.Element(Ns + "b") is null ? "" : "*");
        }
        return Of(Read(xml));
    }

    private static void Same(string actual, string expected, string what) => TestReport.Check(actual == expected, $"{what}: {actual}" + (actual == expected ? "" : $" (expected {expected})"));
    private static string Edited(string paragraph, int from, int to, params string[] lines)
    {
        List<string> made = DocxParagraphEditor.ReplaceRange([paragraph], from, to, lines);
        TestReport.Check(!made.Any(one => one.Contains("fdvPlace") || one.Contains('\uE001')), "nothing of the editor's is left in it");
        return string.Join(" | ", made.Select(Shown));
    }

    public static void Run()
    {
        TestReport.Step("Docx edits beside a link that holds a field, on either side");
        RunPlaces();
        RunSides();
        RunRanges();
        RunEverySide();
        RunLinkEdges();
        RunRandomRanges();
        RunTableEnd();
        RunLinkRuns();
        RunDocument();
    }

    private static void RunPlaces()
    {
        bool all = true;
        foreach (int offset in new[] { 0, 1, 63, 64, 12345, DocxNestedPlace.MaxOffset })
            foreach (int before in new[] { 0, 1, 62, 63, 900 })
            {
                int place = At(offset, before);
                all &= DocxNestedPlace.IsSided(place) && place != DocxParagraphReplaceRange.DocumentEdge && DocxNestedPlace.OffsetOf(place) == offset && DocxNestedPlace.NestedBefore(place) == Math.Min(before, DocxNestedPlace.PastAll);
            }
        TestReport.Check(all && !DocxNestedPlace.IsSided(0) && !DocxNestedPlace.IsSided(DocxParagraphReplaceRange.DocumentEdge), "a place's number holds its offset and side");
    }

    private static void RunSides()
    {
        string between = P(T("ab") + Held("Title ") + T("cd"));
        Same(Edited(between, At(2, 0), At(2, 0), "X"), "abX[Title _7]cd", "typed before the link");
        Same(Edited(between, At(2, 1), At(2, 1), "X"), "ab[Title _7]Xcd", "typed after it");
        Same(Edited(between, 2, 2, "X"), "abX[Title _7]cd", "a place without a side: before it");
        Same(Edited(between, At(2, 0), At(2, 0), "", ""), "ab | [Title _7]cd", "Enter before it");
        Same(Edited(between, At(2, 1), At(2, 1), "", ""), "ab[Title _7] | cd", "Enter after it");
        Same(Edited(between, At(2, 1), At(2, 1), "X", "Y", "Z"), "ab[Title _7]X | Y | Zcd", "lines pasted after it");
        Same(Edited(between, At(2, 0), At(2, 0), "X", "Y"), "abX | Y[Title _7]cd", "and before it");
        string alone = P(Held("Title "));
        Same(Edited(alone, At(0, 0), At(0, 0), "X"), "X[Title _7]", "alone, typed before: outside it, without its style");
        Same(Edited(alone, At(0, 1), At(0, 1), "X"), "[Title _7]X", "alone, typed after");
        Same(Edited(alone, At(0, 0), At(0, 0), "", ""), " | [Title _7]", "alone, Enter before");
        Same(Edited(alone, At(0, 1), At(0, 1), "", ""), "[Title _7] | ", "alone, Enter after");
        string two = P(T("ab") + Held("One", "1") + Held("Two", "2") + T("cd"));
        foreach ((int before, string shown) in new[] { (0, "abX[One_1][Two_2]cd"), (1, "ab[One_1]X[Two_2]cd"), (2, "ab[One_1][Two_2]Xcd"), (9, "ab[One_1][Two_2]Xcd") })
            Same(Edited(two, At(2, before), At(2, before), "X"), shown, $"two side by side, after {before}");
        string page = P(T("p. ", Bold) + Page("3") + T(" of"));
        Same(Edited(page, At(3, 0), At(3, 0), "X"), "p. X*[3] of", "a simple PAGE, typed before: the look of the text before");
        Same(Edited(page, At(3, 1), At(3, 1), "X"), "p. *[3]X of", "a simple PAGE, typed after");
        string beside = P(Link("in") + Held("Title "));
        Same(Edited(beside, At(2, 0), At(2, 0), "X"), "[in_]X[Title _7]", "between a link and it");
        Same(Edited(beside, At(2, 1), At(2, 1), "X"), "[in_][Title _7]X", "after both");
        Same(Edited(P(Held("Title ") + Link("in")), At(0, 1), At(0, 1), "X"), "[Title _7]X[in_]", "between it and a link");
        Same(Edited(between, At(1, 3), At(1, 3), "X"), "aXb[Title _7]cd", "a side told where nothing stands: the offset");
        string entry = "<w:fldSimple w:instr=\" XE word \"/>", gone = "<w:hyperlink w:anchor=\"x\"><w:del w:id=\"1\" w:author=\"a\"><w:r><w:delText>old</w:delText></w:r></w:del>" + Char("begin") + "<w:r><w:instrText> XE x </w:instrText></w:r>" + Char("end") + "</w:hyperlink>";
        Same(Edited(P(T("ab") + entry + gone + Held("One", "1") + Held("Two", "2")), At(2, 1), At(2, 1), "X").Replace("[]", ""), "ab[One_1]X[Two_2]", "what shows nothing is not counted");
        Same(Edited(P(T("ab") + "<w:fldSimple w:instr=\" PAGE \"/>" + T("cd")), At(2, 1), At(2, 1), "X"), "ab[]Xcd", "after a page number without a saved result (drawn all the same)");
        // typing goes on at the place after the character typed before
        Same(Shown(DocxParagraphEditor.ReplaceTextDeletingNotes(DocxParagraphEditor.ReplaceTextDeletingNotes(between, At(2, 1), 0, "X"), 3, 0, "Y")), "ab[Title _7]XYcd", "typing goes on after it");
        Same(Shown(DocxParagraphEditor.ReplaceTextDeletingNotes(DocxParagraphEditor.ReplaceTextDeletingNotes(between, At(2, 0), 0, "X"), At(3, 0), 0, "Y")), "abXY[Title _7]cd", "and before it");
        Same(Shown(DocxNoteEditor.InsertReference(between, At(2, 1), WordDocumentNoteKind.Footnote, 2)), "ab[Title _7]^cd", "a note after it");
        Same(Shown(DocxNoteEditor.InsertReference(between, At(2, 0), WordDocumentNoteKind.Footnote, 2)), "ab^[Title _7]cd", "a note before it");
    }

    private static void RunRanges()
    {
        string between = P(T("ab") + Held("Title ") + T("cd"));
        Same(Edited(between, At(2, 0), At(2, 1), ""), "abcd", "the link selected and deleted");
        Same(Edited(between, At(2, 0), At(2, 1), "X"), "abXcd", "typed over");
        Same(Edited(between, At(1, 0), At(2, 0), ""), "a[Title _7]cd", "deleted up to it");
        Same(Edited(between, At(1, 0), At(2, 1), ""), "acd", "and through it");
        Same(Edited(between, At(2, 1), At(3, 0), ""), "ab[Title _7]d", "deleted from after it");
        Same(Edited(between, At(2, 0), At(3, 0), "X"), "abXd", "and from before it");
        Same(Edited(between, 1, 3, ""), "ad", "across it, as before");
        Same(Edited(between, 0, At(2, 0), "x", "y", "z"), "x | y | z[Title _7]cd", "lines typed over the text before it, the start without a side");
        Same(Edited(P(T("a") + Page("3") + T("b") + "<w:fldSimple w:instr=\" PAGE \"/>" + T("c")), 0, 3, ""), "", "simple fields inside a range go with it");
        string two = P(Held("One", "1") + Held("Two", "2"));
        Same(Edited(two, At(0, 1), At(0, 2), ""), "[One_1]", "the second of two");
        Same(Edited(two, At(0, 0), At(0, 1), ""), "[Two_2]", "the first of two");
        Same(Edited(two, At(0, 0), At(0, 2), "x"), "x", "both, typed over");
        List<string> Over(int from, int to, params string[] lines) => DocxParagraphEditor.ReplaceRange([between, P(T("mid")), between], from, to, lines);
        Same(string.Join(" | ", Over(At(2, 1), At(2, 0), "").Select(Shown)), "ab[Title _7][Title _7]cd", "over paragraphs, from after one to before the other: both stay");
        Same(string.Join(" | ", Over(At(2, 0), At(2, 1), "").Select(Shown)), "abcd", "from before one to after the other: both go");
        Same(string.Join(" | ", Over(At(2, 0), At(2, 1), "X", "Y").Select(Shown)), "abX | Ycd", "and lines pasted there");
        Same(string.Join(" | ", Over(At(2, 1), 0, "").Select(Shown)), "ab[Title _7]ab[Title _7]cd", "one end with a side");
    }

    /// <summary>Every pair of places in paragraphs with one or two such links, against the text with each link one letter of its own.</summary>
    private static void RunEverySide()
    {
        var wrong = new List<string>();
        int edits = 0;
        foreach (string shape in new[] { "abLcd", "L", "abL", "Lcd", "LM", "abLMcd", "aLbMc", "aPb", "PL", "LaM" })
        {
            string xml = P(string.Concat(shape.Select(one => one switch { 'L' => Held("L", "") , 'M' => Held("M", ""), 'P' => Page("P"), _ => T(one.ToString()) })));
            int Place(int index)      // of the letters → the offset and how many links at it are before
            {
                int offset = shape.Take(index).Count(char.IsLower), before = shape.Take(index).Reverse().TakeWhile(char.IsUpper).Count();
                return At(offset, before);
            }
            for (int from = 0; from <= shape.Length; from++)
                for (int to = from; to <= shape.Length; to++)
                    foreach (string[] lines in new[] { new[] { "" }, ["x"], ["", ""], ["x", "y", "z"] })
                    {
                        if (from == to && lines is [""]) continue;
                        edits++;
                        string expected = shape[..from] + string.Join("|", lines) + shape[to..], made;
                        try
                        {
                            made = string.Join("|", DocxParagraphEditor.ReplaceRange([xml], Place(from), Place(to), lines).Select(one =>
                                string.Concat(XElement.Parse(one).Descendants(Ns + "t").Select(t => t.Value))));
                        }
                        catch (Exception exception) { made = exception.GetType().Name + " " + exception.Message; }
                        if (made != expected) wrong.Add($"{shape} {from}-{to} [{string.Join("|", lines)}]: {made} expected {expected}");
                    }
        }
        TestReport.Check(wrong.Count == 0, $"{edits} edits from every side to every side" + (wrong.Count == 0 ? "" : $", {wrong.Count} wrong: " + string.Join("; ", wrong.Take(12))));
    }

    /// <summary>A simple field at the edge of a link whose text counts: the place past it is the link's edge, so outside.</summary>
    private static void RunLinkEdges()
    {
        string LinkOf(string content) => $"<w:hyperlink w:anchor=\"y\">{content}</w:hyperlink>";
        string last = P(T("a") + LinkOf(T("b", Styled) + Page("P")) + T("c")), alone = P(LinkOf(Page("P"))), first = P(LinkOf(Page("P") + T("b", Styled)));
        Same(Edited(last, At(2, 1), At(2, 1), "x"), "a[b_[P]]xc", "after a field that ends a link: outside it");
        Same(Edited(last, At(2, 0), At(2, 0), "x"), "a[b_x_[P]]c".Replace("b_x_", "bx_"), "between the link's text and the field: in it");
        Same(Edited(last, At(2, 1), At(2, 1), "", ""), "a[b_[P]] | c", "Enter after it");
        Same(Edited(alone, At(0, 0), At(0, 0), "x"), "x[[P]]", "a field alone in a link, before");
        Same(Edited(alone, At(0, 1), At(0, 1), "x"), "[[P]]x", "and after");
        Same(Edited(first, At(0, 0), At(0, 0), "x"), "x[[P]b_]", "before a field that starts a link");
        Same(Edited(first, At(0, 1), At(0, 1), "x"), "[[P]xb_]", "between it and the link's text");
        Same(Edited(P(LinkOf(Page("P") + Page("Q"))), At(0, 1), At(0, 1), "x"), "[[P]x[Q]]", "between two of them");
        Same(Edited(P(LinkOf(Page("P") + "<w:r/>") + T("c")), At(0, 1), At(0, 1), "x"), "[[P]]xc", "an empty run after it in the link");
        Same(Edited(P(Link("a") + LinkOf(Page("P") + T("b", Styled))), At(1, 0), At(1, 0), "x"), "[a_]x[[P]b_]", "between two links");
    }

    /// <summary>Ranges over one to four paragraphs, from any side to any side, against the text with each link or field one letter of its own.</summary>
    private static void RunRandomRanges()
    {
        const int Edits = 60_000;
        var random = new Random(20261223);
        var wrong = new List<string>();
        int failures = 0;
        for (int edit = 0; edit < Edits; edit++)
        {
            string[] shapes = Enumerable.Range(0, random.Next(1, 5)).Select(_ => new string(Enumerable.Range(0, random.Next(0, 6)).Select(_ => "abcdLLMPP"[random.Next(9)]).ToArray())).ToArray();
            string[] paragraphs = shapes.Select(shape => P(string.Concat(shape.Select(one => one switch { 'L' or 'M' => Held(one.ToString(), ""), 'P' => Page("P"), _ => T(one.ToString()) })))).ToArray();
            int from = random.Next(0, shapes[0].Length + 1), to = random.Next(shapes.Length == 1 ? from : 0, shapes[^1].Length + 1);
            string[] lines = Enumerable.Range(0, random.Next(1, 4)).Select(_ => new[] { "", "x", "yz" }[random.Next(3)]).ToArray();
            if (shapes.Length == 1 && from == to && lines is [""]) continue;
            int Place(string shape, int index) => At(shape.Take(index).Count(char.IsLower), shape.Take(index).Reverse().TakeWhile(char.IsUpper).Count());
            string expected = shapes[0][..from] + string.Join("|", lines) + shapes[^1][to..], made;
            try
            {
                List<string> after = DocxParagraphEditor.ReplaceRange(paragraphs, Place(shapes[0], from), Place(shapes[^1], to), lines);
                made = string.Join("|", after.Select(one => string.Concat(Read(one).Descendants(Ns + "t").Select(t => t.Value))));
                if (after.Any(one => one.Contains("fdvPlace") || one.Contains('\uE001'))) made += " (a mark left)";
            }
            catch (Exception exception) { made = exception.GetType().Name + " " + exception.Message; }
            if (made != expected && ++failures <= 12) wrong.Add($"[{string.Join(", ", shapes)}] {from} to {to} [{string.Join("|", lines)}]: {made} expected {expected}");
        }
        TestReport.Check(failures == 0, $"{Edits} random ranges from any side to any side" + (failures == 0 ? "" : $", {failures} wrong: " + string.Join("; ", wrong)));
    }

    /// <summary>A range from the text before a table to its last cell's end, a link standing there: the table goes when the link does.</summary>
    private static void RunTableEnd()
    {
        string cell = "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr><w:p>" + T("in") + Held("Title ") + "</w:p></w:tc></w:tr></w:tbl>";
        string path = DocxFormatEditTest.WritePackage("link-table-end-source-v1.docx", LinkStyle, "<w:p>" + T("ab") + "</w:p>" + cell + "<w:p>" + T("end") + "</w:p>");
        foreach ((int end, bool goes, string what) in new[] { (At(2, 1), true, "past the link"), (At(2, DocxNestedPlace.PastAll), true, "past all"), (2, true, "without a side"), (At(2, 0), false, "before the link") })
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceRange(1, 1, end, [""]));
            string all = string.Concat(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml));
            TestReport.Check(all.Contains("<w:tbl>") != goes && all.Contains("PAGEREF") != goes, $"a range to a table's end {what}: the table {(goes ? "goes" : "and the link stay")}");
        }
    }

    /// <summary>A link is an &lt;a&gt; for each of its runs, those after the first marked: also a HYPERLINK field's, and a run split at a justified paragraph's last manual break.</summary>
    private static void RunLinkRuns()
    {
        string field = "<w:fldSimple w:instr=\" HYPERLINK \\l x \">" + T("one ") + T("two") + "</w:fldSimple>";
        string broken = "<w:pPr><w:jc w:val=\"both\"/></w:pPr><w:hyperlink w:anchor=\"x\"><w:r><w:t>one</w:t><w:br/><w:t>two</w:t></w:r></w:hyperlink>";
        string path = DocxFormatEditTest.WritePackage("link-runs-source-v1.docx", LinkStyle, "<w:p>" + T("ab") + field + field + "</w:p><w:p>" + broken + Link("other") + "</w:p>");
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        static string Links(string html) => string.Concat(Regex.Matches(html, "<a [^>]*>").Cast<Match>().Select(a => a.Value.Contains("data-link-goes-on") ? "+" : "a"));
        foreach ((int block, string expected, string what) in new[] { (0, "a+a+", "two HYPERLINK fields of two runs each"), (1, "a+a", "a link over a justified paragraph's last manual break, and another") })
        {
            string html = document.RenderBlocks(block, 1)[0].Html;
            Same(Links(html), expected, what + " " + html);
        }
    }

    private static void RunDocument()
    {
        string cell = "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>"
            + "<w:p>" + T("in") + "</w:p><w:p>" + Held("Title ") + "</w:p></w:tc></w:tr></w:tbl>";
        string path = DocxFormatEditTest.WritePackage("link-places-source-v1.docx", LinkStyle, "<w:p>" + T("ab") + Held("Title ") + T("cd") + "</w:p>" + cell + "<w:p>" + Held("Title ") + "</w:p><w:p>" + T("end") + "</w:p>");
        string journals = Path.Combine(TestReport.OutputDirectory, "package-save", "link-places-journals"), saved = Path.Combine(Path.GetDirectoryName(path)!, "link-places-v1.docx");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        string[] left;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            string[] All() => Enumerable.Range(0, document.BlockCount).Select(document.BlockXml).ToArray();
            string[] original = All();
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(At(2, 1), 0, "X"));
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(3, 0, "Y", ContinuesUndoStep: true));
            Same(Shown(document.BlockXml(0)), "ab[Title _7]XYcd", "typed after it in a document");
            string drawn = document.RenderBlocks(0, 1)[0].Html;
            TestReport.Check(Regex.Matches(drawn, "<a ").Count > 1 && Regex.Matches(drawn, "<a [^>]*data-link-goes-on").Count == Regex.Matches(drawn, "<a ").Count - 1, "its link is drawn as an <a> for each run, those after the first told as the same link: " + drawn);
            document.Undo();
            TestReport.Check(All().SequenceEqual(original) && !document.CanUndo, "the typing is one undo step");
            document.Redo();
            document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(At(2, 0), 0, "B", Format: new DocxRunFormat(Bold: true)));
            Same(Shown(document.BlockXml(0)), "abB*[Title _7]XYcd", "typed bold before it");
            int cellPlace = DocxNestedPlace.OffsetOf(document.ParagraphText(1).Length);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(At(cellPlace, 1), 0, "after"));
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(At(cellPlace, 0), 0, "before "));
            TestReport.Check(string.Concat(Read(document.BlockXml(1)).Descendants(Ns + "p").Last().Descendants(Ns + "t").Select(t => t.Value)) == "before Title 7after", "typed on both sides in a table's cell: " + document.BlockXml(1));
            DocxEditOutcome table = document.ApplyParagraphEdit(2, new DocxInsertTable(At(0, 1), 1, 1));
            TestReport.Check(document.BlockXml(2).Contains("PAGEREF") && document.BlockXml(3).Contains("<w:tbl>") && table.CaretBlock == 3 && !document.BlockXml(4).Contains("PAGEREF"), "a table put in after it");
            document.ApplyParagraphEdit(5, new DocxParagraphReplaceText(3, 0, "!"));
            left = All();
            document.FlushJournalToDisk();
        }
        File.Delete(saved);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(Enumerable.Range(0, document.BlockCount).Select(document.BlockXml).SequenceEqual(left), "after a crash the journal makes the same document");
            document.SaveEditsAsCopy(saved);
            document.DiscardJournal();
        }
        using DocxWindowedDocument reopened = DocxWindowedDocument.Open(saved, InMemory);
        reopened.ScanAhead(int.MaxValue);
        TestReport.Check(Enumerable.Range(0, reopened.BlockCount).Select(reopened.BlockXml).SequenceEqual(left), "saved and opened again: the same");
    }
}
