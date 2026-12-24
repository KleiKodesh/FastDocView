using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Formatting edits (docs/EDITING-PLAN.md, step 7): run formatting over a range (<see cref="DocxParagraphFormatRange"/>) and
/// paragraph styles (<see cref="DocxParagraphSetStyle"/>) on the XML and in a small document's live body: split runs, Word's
/// rPr order, one undo step, journal replay, save, undo across the save, the drawing showing it.
/// </summary>
public static class DocxFormatEditTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run()
    {
        TestReport.Step("Docx formatting edits: bold / italic / underline / color / highlight / size over a range, paragraph styles");
        RunUnitChecks();
        RunDocumentChecks(WordIndexMode.Sidecar);
        RunDocumentChecks(WordIndexMode.InMemory);
        RunAddedStyleCheck();
        RunLocalizedStyleIdsCheck();
        RunPastedShapesCheck();
        RunPastedStylesCheck();
        RunCreateStyleCheck();
        RunChangeStyleCheck(WordIndexMode.Sidecar);
        RunChangeStyleCheck(WordIndexMode.InMemory);
        RunStylesPartCheck();
        RunUndoAndScopeChecks();
        RunFieldFormatChecks();
        RunTablesAndMissingStylesPartCheck();
        RunClearFormattingChecks();
        RunShapeTextMatcherCheck();
        RunFontGroupChecks();
        RunQuickStylesCheck();
        RunFromStylesCheck();
    }

    /// <summary>Home > Font's strike, sub / superscript, underline styles, font name, grow / shrink and change case.</summary>
    private static void RunFontGroupChecks()
    {
        string p = $"<w:p {W}><w:r><w:rPr><w:dstrike/><w:sz w:val=\"24\"/></w:rPr><w:t>the cat. a dog</w:t></w:r></w:p>";
        string strike = DocxParagraphFormatter.FormatRange(p, 0, 3, new DocxRunFormat { Strike = true });
        TestReport.Check(strike.Contains("<w:rPr><w:strike/><w:sz w:val=\"24\"/></w:rPr><w:t>the</w:t>"), "strikethrough set in rPr order, double strike dropped");
        string sup = DocxParagraphFormatter.FormatRange(p, 0, 3, new DocxRunFormat { VertAlign = "superscript" });
        TestReport.Check(sup.Contains("<w:vertAlign w:val=\"superscript\"/></w:rPr><w:t>the</w:t>"), "superscript written");
        TestReport.Check(!DocxParagraphFormatter.FormatRange(sup, 0, 3, new DocxRunFormat { VertAlign = "baseline" }).Contains("vertAlign"), "baseline removes the vertical alignment");
        TestReport.Check(DocxParagraphFormatter.FormatRange(p, 0, 3, new DocxRunFormat { UnderlineStyle = "double" }).Contains("<w:u w:val=\"double\"/>"), "an underline style is written");
        string font = DocxParagraphFormatter.FormatRange(p, 0, 3, new DocxRunFormat { FontName = "David & Co" });
        TestReport.Check(font.Contains("<w:rPr><w:rFonts w:ascii=\"David &amp; Co\" w:hAnsi=\"David &amp; Co\" w:eastAsia=\"David &amp; Co\" w:cs=\"David &amp; Co\"/><w:dstrike/>"), "the font name set on all four faces, first in rPr");
        string grown = DocxParagraphFormatter.FormatRange(p, 0, 3, new DocxRunFormat { GrowSteps = 1 });
        TestReport.Check(grown.Contains("<w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/></w:rPr><w:t>the</w:t>"), "grow font: 12 pt to 14 pt");
        string hebrew = $"<w:p {W}><w:r><w:rPr><w:szCs w:val=\"32\"/><w:rtl/></w:rPr><w:t>\u05e9\u05dc\u05d5\u05dd</w:t></w:r></w:p>";
        TestReport.Check(DocxParagraphFormatter.FormatRange(hebrew, 0, 4, new DocxRunFormat { GrowSteps = 1, GrowBaseHalfPoints = 22 }).Contains("<w:sz w:val=\"36\"/><w:szCs w:val=\"36\"/>"),
                         "grow font on a right-to-left run reads w:szCs: 16 pt to 18 pt");
        string both = $"<w:p {W}><w:r><w:rPr><w:sz w:val=\"20\"/><w:szCs w:val=\"32\"/></w:rPr><w:t>ab</w:t></w:r></w:p>";
        TestReport.Check(DocxParagraphFormatter.FormatRange(both, 0, 2, new DocxRunFormat { GrowSteps = -1 }).Contains("<w:sz w:val=\"18\"/><w:szCs w:val=\"28\"/>"),
                         "shrink font moves w:sz and w:szCs each from its own size");
        TestReport.Check(DocxRunFormat.GrowHalfPoints(22, -1) == 20 && DocxRunFormat.GrowHalfPoints(144, 1) == 160 && DocxRunFormat.GrowHalfPoints(16, -1) == 14
                         && DocxRunFormat.GrowHalfPoints(25, 1) == 28 && DocxRunFormat.GrowHalfPoints(2, -1) == 2, "Word's grow / shrink steps");
        string plain = $"<w:p {W}><w:r><w:t>the cat. a dog</w:t></w:r></w:p>";
        TestReport.Check(DocxParagraphFormatter.FormatRange(plain, 4, 14, new DocxRunFormat(Bold: true) { ChangeCase = "upper" }).Contains("<w:t xml:space=\"preserve\">the </w:t></w:r><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>CAT. A DOG</w:t>")
                         || DocxParagraphFormatter.FormatRange(plain, 4, 14, new DocxRunFormat(Bold: true) { ChangeCase = "upper" }).Contains(">CAT. A DOG</w:t>"), "change case changes only the range's text");
        TestReport.Check(DocxCaseChange.Apply("the CAT. a dog", 0, 14, "sentence") == "The cat. A dog" && DocxCaseChange.Apply("the CAT. a dog", 0, 14, "title") == "The Cat. A Dog"
                         && DocxCaseChange.Apply("aB", 0, 2, "toggle") == "Ab" && DocxCaseChange.Apply("\u05e9a", 0, 2, "upper") == "\u05e9A", "sentence / title / toggle case, Hebrew kept");
        string path = WritePackage("font-group-v1.docx", "", "<w:p><w:r><w:t>one two</w:t></w:r></w:p><w:p><w:r><w:t>three</w:t></w:r></w:p><w:p><w:r><w:t>four</w:t></w:r></w:p>");
        string journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        int last;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            last = document.BlockCount - 1;
            while (!document.BlockXml(last).Contains("four")) last--;
            int middle = Enumerable.Range(1, last - 1).First(b => document.BlockXml(b).Contains("three"));
            document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, last, 4, new DocxRunFormat { ChangeCase = "upper", Strike = true }));
            TestReport.Check(document.ParagraphText(0) == "ONE TWO" && document.ParagraphText(middle) == "THREE" && document.BlockXml(middle).Contains("<w:strike/>"),
                             "select-all upper case + strike through the middle paragraph");
            document.Undo();
            TestReport.Check(document.ParagraphText(middle) == "three" && !document.BlockXml(middle).Contains("strike") && !document.CanUndo, "one undo step takes the case change back");
            document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 0, 3, new DocxRunFormat { GrowSteps = -1, GrowBaseHalfPoints = 24, UnderlineStyle = "wave", FontName = "Arial", VertAlign = "subscript", ChangeCase = "title" }));
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable, "the font group's journal is found");
            string xml = recovered.BlockXml(0);
            TestReport.Check(recovered.ParagraphText(0) == "One two" && xml.Contains("<w:sz w:val=\"22\"/>") && xml.Contains("\"wave\"") && xml.Contains("\"subscript\"")
                             && xml.Contains("w:cs=\"Arial\""), "the new kinds replay from the journal: " + xml);
        }
    }

    /// <summary>
    /// What an edit takes from the styles when it is made: a size that grows from the character, paragraph or table style's (LibreOffice
    /// txtattr.cxx ExecCharAttrArgs), a toggle from how the first text is now (ExecCharAttr), after an undo too; the journal's replay gives the same.
    /// </summary>
    private static void RunFromStylesCheck()
    {
        const string Styles = "<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"22\"/><w:szCs w:val=\"24\"/></w:rPr></w:rPrDefault></w:docDefaults>"
            + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"N\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Big\"><w:name w:val=\"Big\"/><w:rPr><w:b/><w:bCs/><w:sz w:val=\"40\"/><w:szCs w:val=\"52\"/></w:rPr></w:style>"
            + "<w:style w:type=\"character\" w:styleId=\"Small\"><w:name w:val=\"Small\"/><w:rPr><w:sz w:val=\"16\"/><w:szCs w:val=\"16\"/></w:rPr></w:style>"
            + "<w:style w:type=\"table\" w:styleId=\"T\"><w:name w:val=\"T\"/><w:rPr><w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/></w:rPr>"
            + "<w:tblStylePr w:type=\"firstRow\"><w:rPr><w:b/><w:sz w:val=\"36\"/><w:szCs w:val=\"36\"/></w:rPr></w:tblStylePr></w:style>";
        const string Row = "<w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr>";
        const string Body = "<w:p/><w:p><w:pPr><w:pStyle w:val=\"Big\"/></w:pPr><w:r><w:t>one </w:t></w:r><w:r><w:rPr><w:rStyle w:val=\"Small\"/></w:rPr><w:t>two</w:t></w:r><w:r><w:rPr><w:sz w:val=\"20\"/></w:rPr><w:t> three</w:t></w:r></w:p>"
            + "<w:p><w:r><w:t>plain</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val=\"Big\"/></w:pPr><w:r><w:t>same shape</w:t></w:r></w:p>"
            + "<w:tbl><w:tblPr><w:tblStyle w:val=\"T\"/><w:tblLook w:val=\"0020\" w:firstRow=\"1\"/></w:tblPr>" + Row + Row + "</w:tbl><w:p><w:r><w:t>last</w:t></w:r></w:p>";
        static string Sizes(string xml) => string.Join(" ", System.Text.RegularExpressions.Regex.Matches(xml, "<w:sz w:val=\"(\\d+)\"/><w:szCs w:val=\"(\\d+)\"/>").Cast<System.Text.RegularExpressions.Match>().Select(m => m.Groups[1].Value + "/" + m.Groups[2].Value));
        string path = WritePackage("format-from-styles-v1.docx", Styles, Body), journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        string[] made;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            void Edit(int block, int from, int endBlock, int to, DocxRunFormat format) => document.ApplyParagraphEdit(block, new DocxParagraphFormatRange(from, endBlock, to, format));
            Edit(0, 0, 5, 4, new DocxRunFormat { GrowSteps = 1 });
            TestReport.Check(Sizes(document.BlockXml(1)) == "44/56 18/18 22/56", "each run grows from its own size, its character style's or its paragraph style's: " + Sizes(document.BlockXml(1)));
            TestReport.Check(Sizes(document.BlockXml(2)) == "24/28" && Sizes(document.BlockXml(3)) == "44/56", "whole paragraphs in the range from their own styles: " + Sizes(document.BlockXml(2)) + ", " + Sizes(document.BlockXml(3)));
            TestReport.Check(Sizes(document.BlockXml(4)) == "40/40 32/32", "a table's rows from the table style, the first from its first-row part: " + Sizes(document.BlockXml(4)));
            document.Undo();
            Edit(1, 0, 1, 3, new DocxRunFormat(Clear: true));
            Edit(1, 0, 1, 3, new DocxRunFormat { GrowSteps = -1 });
            TestReport.Check(Sizes(document.BlockXml(1)).StartsWith("36/48"), "cleared, then shrunk: from the style's size: " + document.BlockXml(1));
            document.Undo(); document.Undo();

            bool Bold(int block) => document.BlockXml(block).Contains("<w:b/>");
            var toggle = new DocxRunFormat { Toggle = "bold" };
            Edit(2, 0, 2, 5, toggle);
            TestReport.Check(Bold(2), "bold turned on");
            document.Undo();
            Edit(2, 0, 2, 5, toggle);
            TestReport.Check(Bold(2), "bold, undo, bold: on");
            Edit(2, 0, 2, 5, toggle);
            TestReport.Check(document.BlockXml(2).Contains("<w:b w:val=\"0\"/>"), "and again: off");
            Edit(0, 0, 2, 5, toggle);
            TestReport.Check(document.BlockXml(1).Contains("<w:b w:val=\"0\"/>") && !Bold(2), "by the first text's style, past an empty paragraph: off everywhere");
            Edit(4, 0, 4, 4, toggle);
            TestReport.Check(document.BlockXml(4).Contains("<w:b w:val=\"0\"/>"), "bold by the table style's first row: off");
            foreach ((string name, string on) in new[] { ("italic", "<w:i/>"), ("underline", "<w:u w:val=\"single\"/>"), ("strike", "<w:strike/>"), ("superscript", "\"superscript\""), ("subscript", "\"subscript\"") })
            {
                Edit(5, 0, 5, 4, new DocxRunFormat { Toggle = name });
                bool isOn = document.BlockXml(5).Contains(on);
                Edit(5, 0, 5, 4, new DocxRunFormat { Toggle = name });
                TestReport.Check(isOn && !document.BlockXml(5).Contains(on), name + " on, then off");
            }
            Edit(5, 0, 5, 4, new DocxRunFormat { Toggle = "subscript" });
            document.ApplyParagraphEdit(2, new DocxParagraphInsertNote(5));
            foreach (string text in new[] { "note", "" })
                document.ApplyParagraphEdit(2, new DocxParagraphEditNote(0, [text.Length > 0 ? new DocxNoteStep(0, new DocxParagraphReplaceRange(1, 0, 1, [text]))
                    : new DocxNoteStep(0, new DocxParagraphFormatRange(1, 0, 5, new DocxRunFormat { Toggle = "italic" }))]));
            TestReport.Check(document.NoteForEditing(2, 0).Html.Contains("italic"), "a note's text turned italic");
            TestReport.Check(DocxFormatRefused(() => Edit(2, 0, 2, 5, new DocxRunFormat { Toggle = "blink" })), "another toggle is refused");
            made = Enumerable.Range(0, document.BlockCount).Select(document.BlockXml).Append(document.NoteForEditing(2, 0).Html).ToArray();
            document.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy);
        recovered.ScanAhead(int.MaxValue);
        TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable
                         && Enumerable.Range(0, recovered.BlockCount).Select(recovered.BlockXml).Append(recovered.NoteForEditing(2, 0).Html).SequenceEqual(made), "the journal's replay gives the same document");
    }

    private static bool DocxFormatRefused(Action edit)
    {
        try { edit(); return false; }
        catch (ArgumentException) { return true; }
    }

    /// <summary>The shape memo's hand matcher of text elements finds exactly the regex's matches (random markup, fixed seed).</summary>
    private static void RunShapeTextMatcherCheck()
    {
        string[] pieces = ["<", ">", "/", "</", "t", "w:", "w:t", "<w:t>", "</w:t>", "<t>", "</t>", "<w:t xml:space=\"preserve\">", "<w:t/>",
                           "<w:tab/>", "<a.b-c:t>", "</a.b-c:t>", "<_x:t >", "</_x:t>", "<\u05d0:t>", "</\u05d0:t>", "<x\u05d0:t>", "</x\u05d0:t>",
                           " ", "\t", "\u00a0", "text", "\u05e9\u05dc\u05d5\u05dd", ":", "<t:t>", "</t:t>", "<w:tt>", "1", "<1:t>", "</1:t>", "\ud800"];
        var random = new Random(20261214);
        int cases = 0, wrong = 0;
        string? first = null;
        for (int i = 0; i < 40000; i++)
        {
            var builder = new System.Text.StringBuilder();
            for (int n = random.Next(1, 14); n > 0; n--) builder.Append(pieces[random.Next(pieces.Length)]);
            string xml = builder.ToString();
            var expected = new List<(int, int)>();
            for (var match = DocxParagraphShapeMemo.TextElement.Match(xml); match.Success; match = match.NextMatch())
                expected.Add((match.Groups[2].Index, match.Groups[2].Length));
            var found = new List<(int, int)>();
            for (int from = 0; DocxParagraphShapeMemo.NextTextContent(xml, from, out int start, out int length, out int end); from = end)
                found.Add((start, length));
            cases++;
            if (!expected.SequenceEqual(found)) { wrong++; first ??= xml; }
        }
        TestReport.Check(wrong == 0, $"the shape memo's text-element matcher finds the regex's matches ({cases} random cases, {wrong} differ{(first is null ? "" : ", first: " + first)})");
    }

    /// <summary>Word's Clear character formatting (Ctrl+Space), typing after it at a caret, and Clear All Formatting (the eraser).</summary>
    private static void RunClearFormattingChecks()
    {
        string run = $"<w:p {W}><w:r><w:rPr><w:rStyle w:val=\"Strong\"/><w:rFonts w:ascii=\"Arial\"/><w:b/><w:i/><w:color w:val=\"FF0000\"/><w:sz w:val=\"30\"/>"
                     + "<w:highlight w:val=\"green\"/><w:u w:val=\"single\"/><w:rtl/><w:lang w:bidi=\"he-IL\"/></w:rPr><w:t>heading text</w:t></w:r></w:p>";
        string cleared = DocxParagraphFormatter.FormatRange(run, 0, 7, new DocxRunFormat(Clear: true));
        TestReport.Check(cleared.Contains("<w:rPr><w:rStyle w:val=\"Strong\"/><w:rtl/><w:lang w:bidi=\"he-IL\"/></w:rPr><w:t>heading</w:t>")
                         && cleared.Contains("<w:highlight w:val=\"green\"/>"),
                         "clear character formatting removes direct run properties in the range, keeps the character style, direction and language");
        string plain = $"<w:p {W}><w:r><w:rPr><w:b/></w:rPr><w:t>ab</w:t></w:r></w:p>";
        TestReport.Check(!DocxParagraphFormatter.FormatRange(plain, 0, 2, new DocxRunFormat(Clear: true)).Contains("rPr"), "a run left with no properties loses its rPr");
        string paragraph = $"<w:p {W}><w:pPr><w:pStyle w:val=\"Heading1\"/><w:numPr><w:numId w:val=\"1\"/></w:numPr><w:spacing w:after=\"0\"/><w:jc w:val=\"center\"/><w:bidi/>"
                           + "<w:rPr><w:b/><w:rtl/></w:rPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>";
        TestReport.Check(DocxParagraphFormatter.ResetParagraph(paragraph).Contains("<w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr><w:bidi/><w:rPr><w:rtl/></w:rPr></w:pPr>"),
                         "clear all formatting: Normal style, direct paragraph formatting gone, list / direction / the mark's direction kept");

        string path = WritePackage("format-clear-v1.docx", "",
            "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:rPr><w:i/><w:highlight w:val=\"green\"/></w:rPr><w:t>one</w:t></w:r></w:p>"
            + "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>two</w:t></w:r></w:p>");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(3, 0, "!", ClearFormat: true));
        TestReport.Check(document.ParagraphText(0) == "one!" && document.BlockXml(0).Contains("<w:r><w:t>!</w:t></w:r>"), "text typed after clearing at a caret has no direct formatting");
        document.Undo();
        TestReport.Check(document.ParagraphText(0) == "one", "the typed plain text is one undo step");
        document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(1, 1, 2, new DocxRunFormat(Clear: true), ResetParagraphs: true));
        TestReport.Check(!document.BlockXml(0).Contains("jc") && document.BlockXml(0).Contains("<w:t>o</w:t>") && !document.BlockXml(1).Contains("<w:b/><w:t>tw")
                         && document.BlockXml(1).Contains("<w:t>o</w:t>"), "clear all formatting over two paragraphs: run range cleared, both paragraphs reset");
        document.Undo();
        TestReport.Check(document.BlockXml(0).Contains("jc") && document.BlockXml(1).Contains("<w:b/>") && !document.CanUndo, "clear all formatting is one undo step");
    }

    /// <summary>A Hebrew Word's styles: built-in names, other ids ("1" for heading 1, "a" for Normal). Found by name, no definition added.</summary>
    private static void RunLocalizedStyleIdsCheck()
    {
        string path = WritePackage("format-localized-v1.docx",
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"a\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"a\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>",
            "<w:p><w:r><w:t>one</w:t></w:r></w:p>");
        string stylesBefore = StylesXml(path);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxParagraphSetStyle(0, "Heading 1", "<w:style xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/></w:style>"));
            TestReport.Check(document.BlockXml(0).Contains("<w:pStyle w:val=\"1\"/>") && document.Headings.Any(h => h.BlockIndex == 0 && h.Level == 1),
                             "a localized heading is found by its name and its own id written");
            document.SaveEdits();
        }
        TestReport.Check(StylesXml(path) == stylesBefore, "no definition is added when a style has the name");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxParagraphSetStyle(0, "Normal"));
            TestReport.Check(!document.BlockXml(0).Contains("pStyle"), "Normal (the default style, id \"a\") removes w:pStyle");
        }
    }

    /// <summary>A rich paste brings styles: added when missing, one title into an empty paragraph too; the copy carries them by class and rule.</summary>
    private static void RunPastedStylesCheck()
    {
        const string Mine = "<w:style xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:type=\"paragraph\" w:styleId=\"PastedX\"><w:name w:val=\"Mine\"/><w:basedOn w:val=\"a\"/><w:rPr><w:b/><w:color w:val=\"C00000\"/><w:sz w:val=\"40\"/></w:rPr></w:style>";
        string path = WritePackage("format-pasted-styles-v1.docx",
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"a\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"a3\"><w:name w:val=\"Title\"/><w:basedOn w:val=\"a\"/></w:style>",
            "<w:p/><w:p><w:r><w:t>tail</w:t></w:r></w:p>");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceRangeFormatted(0, 0, 0, [new DocxPastedParagraph([new DocxPastedRun("name")], "Title")]));
        TestReport.Check(document.BlockXml(0).Contains("<w:pStyle w:val=\"a3\"/>"), "one title pasted into an empty paragraph is a title");
        document.ApplyParagraphEdit(1, new DocxParagraphReplaceRangeFormatted(0, 1, 0,
            [new DocxPastedParagraph([new DocxPastedRun("one")], "Mine", Mine), new DocxPastedParagraph([new DocxPastedRun("two")], "Mine", Mine), new DocxPastedParagraph([new DocxPastedRun("three ")], "Mine", Mine)]));
        TestReport.Check(document.BlockXml(1).Contains("\"PastedX\"") && document.BlockXml(2).Contains("\"PastedX\"") && !document.BlockXml(3).Contains("pStyle"),
                         "a pasted style the document lacks is added once; text joined to the destination's keeps the destination's style");
        string html = document.SelectionHtml(0, 0, 3, 3);
        TestReport.Check(html.Contains("class=\"MsoTitle\"") && html.Split("data-word-style=").Length == 2 && html.Split("class=\"fdv-style-1\"").Length == 3
                         && html.Contains("mso-style-name:&quot;Mine&quot;") && html.Contains("font-size:20pt") && html.Contains("color:#C00000"),
                         "the copy names its styles: Title by Word's class, another by its rule on its first paragraph");
        document.SaveEdits();
        TestReport.Check(StylesXml(path).Contains("w:styleId=\"PastedX\""), "the pasted style is saved");
    }

    /// <summary>A rich paste formatted once per shape writes byte for byte what formatting each paragraph on its own does.</summary>
    private static void RunPastedShapesCheck()
    {
        const string Mine = "<w:style xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:type=\"paragraph\" w:styleId=\"PastedX\"><w:name w:val=\"Mine\"/></w:style>";
        string[] texts = ["word", " lead", "trail ", " both ", " ", "  ", "   ", "", "a", "x & y < z", "\"q\" 'r'", "tab\tin", "line\nin", "\U0001F600", "a\U0001F600b", "\u00A0nb\u00A0", "\u05D0\u05B8\u05D1", "two  in"];
        DocxRunFormat?[] formats = [null, new DocxRunFormat(Bold: true), new DocxRunFormat(Clear: true), new DocxRunFormat(Italic: true, Color: "C00000", Clear: true),
                                    new DocxRunFormat { FontName = "David" }, new DocxRunFormat { ChangeCase = "upper" }];
        string?[] styles = [null, null, "Normal", "Title", "Mine"];
        string[] targets =
        [
            "<w:p/>",
            "<w:p><w:r><w:t>tail text</w:t></w:r></w:p>",
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:rPr><w:b/><w:sz w:val=\"40\"/></w:rPr><w:t xml:space=\"preserve\">bold tail </w:t></w:r></w:p>",
        ];
        var random = new Random(7);
        int different = 0, compared = 0;
        for (int round = 0; round < 60; round++)
        {
            string target = targets[round % targets.Length];
            DocxPastedParagraph[] pasted = Enumerable.Range(0, 40).Select(_ => new DocxPastedParagraph(
                Enumerable.Range(0, random.Next(0, 5)).Select(_ => new DocxPastedRun(texts[random.Next(texts.Length)], formats[random.Next(formats.Length)])).ToArray(),
                styles[random.Next(styles.Length)], Mine, random.Next(4) switch { 0 => "bullet", 1 => "number", _ => null }, random.Next(3))).ToArray();
            List<string> Pasted(bool alone)
            {
                string path = WritePackage($"format-pasted-shapes-{(alone ? "alone" : "shapes")}-v1.docx",
                    "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"a\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"a3\"><w:name w:val=\"Title\"/></w:style>", target);
                DocxWindowedDocument.FormatsPastedParagraphsAloneForTest = alone;
                try
                {
                    using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
                    document.ScanAhead(int.MaxValue);
                    document.ApplyParagraphEdit(0, new DocxParagraphReplaceRangeFormatted(0, 0, 0, pasted.ToArray()));
                    return Enumerable.Range(0, 40).Select(document.BlockXml).ToList();
                }
                finally { DocxWindowedDocument.FormatsPastedParagraphsAloneForTest = false; }
            }
            List<string> alone = Pasted(true), shaped = Pasted(false);
            for (int i = 0; i < alone.Count; i++, compared++)
                if (alone[i] != shaped[i] && different++ == 0) Console.WriteLine($"   paragraph {i}: alone {alone[i]}\n   by shape {shaped[i]}");
        }
        TestReport.Check(different == 0 && compared == 2400, $"a rich paste by shape is byte for byte the paste formatted paragraph by paragraph ({compared} compared, {different} differ)");
    }

    /// <summary>A style made from text: its look, put on the range, the direct formatting it gives taken off; names refused; saved, replayed, undone.</summary>
    private static void RunCreateStyleCheck()
    {
        const string Look = "<w:rPr><w:b/><w:color w:val=\"C00000\"/><w:sz w:val=\"40\"/><w:rtl/></w:rPr>";
        string path = WritePackage("format-create-style-v1.docx",
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"a\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"a3\"><w:name w:val=\"Title\"/><w:basedOn w:val=\"a\"/></w:style>"
            + "<w:style w:type=\"character\" w:styleId=\"c\"><w:name w:val=\"Strong\"/></w:style>",
            $"<w:p><w:pPr><w:pStyle w:val=\"a3\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:spacing w:before=\"240\"/><w:ind w:left=\"300\"/><w:jc w:val=\"center\"/></w:pPr><w:r>{Look}<w:t>one</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>two</w:t></w:r></w:p>"
            + $"<w:p><w:r>{Look}<w:t>next</w:t></w:r></w:p>"
            + $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"100\"/></w:tblGrid><w:tr><w:tc><w:p><w:r>{Look}<w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>tail</w:t></w:r></w:p>");
        string journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        static bool Refused(DocxWindowedDocument document, string name)
        {
            try { document.ApplyParagraphEdit(0, new DocxParagraphCreateStyle(0, name, 0, 0)); return false; }
            catch (DocxEditRefusedException exception) { return exception.Reason == DocxEditRefusal.StyleName; }
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(Refused(document, "title") && Refused(document, "strong") && Refused(document, "Normal") && Refused(document, "") && Refused(document, "a,b") && !document.CanUndo,
                             "a taken or bad style name is refused");
            document.ApplyParagraphEdit(0, new DocxParagraphCreateStyle(2, "My & style", 1, 4, StyleId: "UserStyle1"));
            string first = document.BlockXml(0), next = document.BlockXml(1), cell = document.BlockXml(2);
            TestReport.Check(first.Contains("\"UserStyle1\"") && first.Contains("numPr") && first.Contains("w:ind ") && first.Contains("<w:i/>") && first.Contains("<w:rtl/>")
                             && !first.Contains("w:spacing ") && !first.Contains("w:jc ") && !first.Contains("<w:b/>") && !first.Contains("C00000"),
                             "the paragraph has the new style in place of the formatting it gives; its list and its indent stay");
            TestReport.Check(next.Contains("\"UserStyle1\"") && !next.Contains("w:sz ") && cell.Contains("\"UserStyle1\"") && !cell.Contains("w:sz ") && cell.Contains("<w:b/>"),
                             "the range's other paragraphs too; a cell keeps its direct bold");
            DocxQuickStyle made = document.QuickStyles().Single(style => style.Name == "My & style");
            TestReport.Check(made.Bold && made.SizeHalfPoints == 40 && made.Color == "C00000", "the gallery has the new style in its look");
            TestReport.Check(Refused(document, "my & STYLE"), "its name is taken from now on");
            document.FlushJournalToDisk();
        }
        const string Properties = "<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>";
        static bool Any(string id) => true;
        string mark = DocxStyleFromText.Definition(Properties, 0, true, "n", "U", null, Any, new DocxRunFormat(Italic: true));
        TestReport.Check(mark.Contains("<w:b/>") && mark.Contains("<w:i/>"), "an empty paragraph: its mark's look with the caret's pending format");
        string styled = $"<w:p><w:r><w:rPr><w:rStyle w:val=\"c\"/><w:color w:val=\"C00000\"/><w:highlight w:val=\"yellow\"/></w:rPr><w:t>x</w:t></w:r></w:p>";
        string made2 = DocxStyleFromText.Definition(styled, 0, true, "n", "U", null, Any);
        TestReport.Check(made2.Contains("C00000") && !made2.Contains("highlight") && DocxStyleFromText.WithoutWhatTheStyleGives(styled, made2, false) == styled,
                         "highlight stays on the text; a run under a character style keeps its own formatting");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(WritePackage("format-create-style-again-v1.docx", "", "<w:p/><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>"), policy))
        {
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxParagraphCreateStyle(1, "Again", 0, 3));
            TestReport.Check(document.QuickStyles().Single(style => style.Name == "Again").Bold, "the look is the first text's, past an empty paragraph");
            document.Undo();
            TestReport.Check(document.QuickStyles().All(style => style.Name != "Again"), "undone, the style is gone");
            document.Redo();
            TestReport.Check(document.QuickStyles().Any(style => style.Name == "Again") && Refused(document, "Again"), "redone, it is back");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(document.BlockXml(0).Contains("\"UserStyle1\"") && document.QuickStyles().Any(style => style.Name == "My & style"), "the edit journal makes the style again");
            document.Undo();
            TestReport.Check(document.BlockXml(0).Contains("\"a3\"") && document.BlockXml(1).Contains("C00000"), "one undo step takes the style off and brings the formatting back");
            document.Redo();
            document.SaveEdits();
            string styles = StylesXml(path);
            TestReport.Check(styles.Contains("w:styleId=\"UserStyle1\"") && styles.Contains("<w:basedOn w:val=\"a3\"") && styles.Contains("w:customStyle=\"1\"") && !styles.Contains("numPr"),
                             "the new style is saved, based on the paragraph's own style");
        }
    }

    /// <summary>A style updated to match the selection, renamed, deleted: the look, one undo step each, the journal, the saved styles part, undo past the save.</summary>
    private static void RunChangeStyleCheck(WordIndexMode mode)
    {
        const string Mine = "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"m\"><w:name w:val=\"Mine\"/><w:basedOn w:val=\"a\"/><w:qFormat/><w:pPr><w:keepNext/><w:ind w:left=\"200\"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>";
        string path = WritePackage("format-change-style-v1.docx",
            "<!-- <w:style> --><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"a\"><w:name w:val=\"Normal\"/></w:style>" + Mine
            + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"k\"><w:name w:val=\"Child\"/><w:basedOn w:val=\"m\"/><w:next w:val=\"m\"/><w:qFormat/></w:style>",
            "<w:p><w:pPr><w:pStyle w:val=\"m\"/></w:pPr><w:r><w:t>one</w:t></w:r></w:p>"
            + "<w:p><w:pPr><w:pStyle w:val=\"m\"/><w:ind w:right=\"300\"/><w:jc w:val=\"center\"/></w:pPr><w:r><w:rPr><w:color w:val=\"C00000\"/></w:rPr><w:t>two</w:t></w:r></w:p>"
            + "<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>plain</w:t></w:r></w:p>"
            + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"100\"/></w:tblGrid><w:tr><w:tc><w:p><w:pPr><w:pStyle w:val=\"m\"/></w:pPr><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>tail</w:t></w:r></w:p>");
        string journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        var policy = new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "package-save", "format-index") };
        static DocxQuickStyle? Named(DocxWindowedDocument document, string name) => document.QuickStyles().SingleOrDefault(style => style.Name == name);
        DocxEditHistory? history;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(1, new DocxParagraphUpdateStyle(1, "Mine", 0, 3));
            DocxParagraphLooks far = document.ParagraphLooks(0);
            TestReport.Check(Named(document, "Mine") is { Bold: true, Color: "C00000", IsCustom: true } && far.Alignment == "center" && far.IndentStart == 200 && far.IndentEnd == 300,
                             "the style has the paragraph's look over its own; another paragraph of it follows");
            TestReport.Check(!document.BlockXml(1).Contains("w:jc") && !document.BlockXml(1).Contains("C00000"), "what the style gives is taken off the paragraph");
            document.Undo();
            TestReport.Check(Named(document, "Mine") is { Color: null } && document.ParagraphLooks(0).Alignment != "center" && document.BlockXml(1).Contains("C00000"), "one undo: the style and the paragraph as before");
            document.Redo();
            document.ApplyParagraphEdit(2, new DocxParagraphUpdateStyle(2, "Mine", 0, 5));
            TestReport.Check(Named(document, "Mine") is { Bold: false, Italic: true, Color: null } && document.BlockXml(2).Contains("\"m\"") && document.ParagraphLooks(0).IndentStart == 0,
                             "updated from a paragraph of another style: that one's look alone");
            document.Undo();
            document.ApplyParagraphEdit(0, new DocxRenameStyle("m", "Yours & mine"));
            TestReport.Check(Named(document, "Mine") is null && Named(document, "Yours & mine")?.Id == "m" && document.ParagraphLooks(0).StyleId == "m", "renamed, its id kept");
            bool refused = false;
            try { document.ApplyParagraphEdit(0, new DocxRenameStyle("a", "Other")); } catch (DocxEditRefusedException) { refused = true; }
            TestReport.Check(refused, "one of Word's own styles is not renamed");
            document.ApplyParagraphEdit(0, new DocxDeleteStyle("m"));
            TestReport.Check(Named(document, "Yours & mine") is null && !document.BlockXml(0).Contains("pStyle") && !document.BlockXml(3).Contains("pStyle"), "deleted: its paragraphs, a cell's too, have no style");
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(Named(document, "Yours & mine") is null && Named(document, "Child") is not null, "the journal replays the changes");
            document.SaveEdits();
            history = document.TakeEditHistory();
            string styles = StylesXml(path);
            TestReport.Check(!styles.Contains("w:styleId=\"m\"") && styles.Contains("<!-- <w:style> -->") && styles.Contains("w:styleId=\"k\"") && !styles.Contains("w:val=\"m\""),
                             "saved: the style is gone from the part, the one based on it is based on Normal");
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AdoptEditHistory(history!);
            document.AttachJournal(journals);
            document.Undo();
            TestReport.Check(Named(document, "Yours & mine")?.Id == "m" && document.BlockXml(0).Contains("\"m\""), "undone past the save: the style and its paragraphs are back");
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(Named(document, "Yours & mine") is { Color: "C00000" } && document.BlockXml(3).Contains("\"m\""), "the journal replays that undo, its styles too");
            document.SaveEdits();
            TestReport.Check(StylesXml(path).Contains("w:styleId=\"m\""), "saved, the part has the style again");
        }
    }

    /// <summary>The styles part: a self-closed root, UTF-16 kept; a file changed outside refused by the save's own check.</summary>
    private static void RunStylesPartCheck()
    {
        var style = System.Xml.Linq.XElement.Parse("<w:style xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:type=\"paragraph\" w:styleId=\"X\"><w:name w:val=\"x\"/></w:style>");
        byte[] selfClosed = new System.Text.UTF8Encoding(false).GetBytes($"<?xml version=\"1.0\"?><w:styles {W} w:x=\"a/>b\"/>");
        string opened = new StreamReader(DocxWindowedDocument.WithStyles(selfClosed, [style])!).ReadToEnd();
        TestReport.Check(System.Xml.Linq.XDocument.Parse(opened).Root!.Elements().Count() == 1 && opened.Contains("w:x=\"a/>b\">"), "a self-closed styles root is opened for the added style");
        var utf16 = new System.Text.UnicodeEncoding(false, true);
        byte[] wide = [.. utf16.GetPreamble(), .. utf16.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-16\"?><w:styles {W}></w:styles>")];
        MemoryStream written = DocxWindowedDocument.WithStyles(wide, [style])!;
        byte[] bytes = written.ToArray();
        TestReport.Check(bytes[0] == 0xFF && bytes[1] == 0xFE && utf16.GetString(bytes, 2, bytes.Length - 2).Contains("w:styleId=\"X\"</w:styles>".Replace("</w:styles>", "")),
                         "a UTF-16 styles part stays UTF-16 with its mark");
        TestReport.Check(DocxWindowedDocument.WithStyles(new System.Text.UTF8Encoding(false).GetBytes(opened), [style]) is null, "a style already there is not added again");

        string path = WritePackage("format-changed-outside-v1.docx", "", "<w:p><w:r><w:t>one</w:t></w:r></w:p>");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphSetStyle(0, "x", style.ToString()));
        File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddMinutes(1));
        bool refused = false;
        try { document.SaveEdits(); }
        catch (WordDocumentSourceChangedException) { refused = true; }
        TestReport.Check(refused, "a file changed outside: the save's own refusal comes before the styles part is read");
    }

    private static void RunUndoAndScopeChecks()
    {
        TestReport.Check(Throws<ArgumentException>(() => new DocxRunFormat(Color: "FFFFFF\n").Validate()), "a color with a trailing newline is refused");
        string pair = $"<w:p {W}><w:r><w:t>a\U0001F600b</w:t></w:r></w:p>";
        TestReport.Check(Throws<ArgumentOutOfRangeException>(() => DocxParagraphFormatter.FormatRange(pair, 2, 4, new DocxRunFormat(Bold: true)))
                         && DocxRunEditor.RunTexts(DocxParagraphFormatter.FormatRange(pair, 1, 3, new DocxRunFormat(Bold: true)))[1] == "\U0001F600",
                         "a range end inside a surrogate pair is refused; around it the pair stays whole");

        string path = WritePackage("format-undo-v1.docx", "",
            "<w:p><w:r><w:t>plain text</w:t></w:r></w:p>"
            + "<w:p><w:hyperlink w:anchor=\"x\"><w:r><w:t>link</w:t></w:r></w:hyperlink><w:r><w:t> after</w:t></w:r></w:p>"
            + "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t>x</w:t></w:r></w:p>");
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 0, 5, new DocxRunFormat(Bold: true)));
        DocxEditOutcome again = document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 0, 5, new DocxRunFormat(Bold: true)));
        TestReport.Check(!again.Changed, "a format the text already has changes nothing");
        document.ApplyParagraphEdit(0, new DocxParagraphReplaceText(10, 0, "!", ContinuesUndoStep: true));
        document.Undo();
        TestReport.Check(document.ParagraphText(0) == "plain text" && document.BlockXml(0).Contains("<w:b/>"), "typing never joins the format's undo step");
        document.Undo();
        TestReport.Check(!document.BlockXml(0).Contains("<w:b/>") && !document.CanUndo, "the no-op made no undo step: one undo took the bold back, nothing left");
        DocxEditOutcome link = document.ApplyParagraphEdit(1, new DocxParagraphFormatRange(0, 1, 6, new DocxRunFormat(Italic: true)));
        TestReport.Check(link.Changed && link.UnformattedRuns == 1, "runs inside a link are reported as left unformatted");
        DocxEditOutcome afterLink = document.ApplyParagraphEdit(1, new DocxParagraphFormatRange(2, 1, 6, new DocxRunFormat(Underline: true)));
        TestReport.Check(afterLink.Changed && afterLink.UnformattedRuns == 0, "a link outside the range is not reported");
        TestReport.Check(document.ApplyParagraphEdit(2, new DocxParagraphFormatRange(0, 2, 1, new DocxRunFormat(Bold: true))).Changed && Count(document.BlockXml(2), "<w:b/>") == 4
                         && document.BlockXml(2).Contains("<w:instrText>PAGE</w:instrText>"), "a field in the range gets the format, its code kept");
        TestReport.Check(RefusedFor(() => document.ApplyParagraphEdit(2, new DocxParagraphReplaceText(0, 0, "y")), DocxEditRefusal.Field)
                         && RefusedFor(() => document.ParagraphText(2), DocxEditRefusal.Field) && document.ParagraphText(2, keepsCodes: true) == "x",
                         "typing in a paragraph holding a field is still refused with the reason Field");
    }

    private static int Count(string text, string part) => (text.Length - text.Replace(part, "").Length) / part.Length;

    /// <summary>Formats over fields and tracked deletions: whole, partly, over several paragraphs, a change of case, undone, saved.</summary>
    private static void RunFieldFormatChecks()
    {
        const string Begin = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>", Separate = "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", End = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        string Code(string code) => $"<w:r><w:instrText xml:space=\"preserve\">{code}</w:instrText></w:r>";
        string Text(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
        var bold = new DocxRunFormat(Bold: true);
        string field = $"<w:p {W}>{Text("see ")}{Begin}{Code(" ref abc ")}{Separate}{Text("cd")}{End}{Text(" end")}</w:p>";      // "see cd end"
        string before = DocxParagraphFormatter.FormatRange(field, 0, 4, bold), result = DocxParagraphFormatter.FormatRange(field, 4, 6, bold),
            after = DocxParagraphFormatter.FormatRange(field, 6, 10, bold), part = DocxParagraphFormatter.FormatRange(field, 5, 6, bold);
        TestReport.Check(Count(before, "<w:b/>") == 1 && before.Contains(Begin), "text before a field alone: the field is untouched");
        TestReport.Check(Count(result, "<w:b/>") == 5 && result.Contains(Text("see ")) && result.Contains(Text(" end")), "a field's whole result: its code gets the format too");
        TestReport.Check(Count(after, "<w:b/>") == 1 && after.Contains(Text("cd")) && after.Contains(Begin) && after.Contains(End) && after.Contains(Code(" ref abc ")), "text after a field: its code and result are untouched");
        TestReport.Check(DocxParagraphEditor.Text(part, keepsCodes: true) == "see cd end" && part.Contains(Code(" ref abc ")) && part.Contains(Begin), "part of a result: split there, the code is untouched");
        string cased = DocxParagraphFormatter.FormatRange(field, 0, int.MaxValue, new DocxRunFormat { ChangeCase = "upper" });
        TestReport.Check(DocxParagraphEditor.Text(cased, keepsCodes: true) == "SEE CD END" && cased.Contains("> ref abc <"), "a change of case leaves the field's code");
        string deleted = $"<w:p {W}>{Text("a")}<w:r><w:delText>gone</w:delText></w:r>{Text("b")}</w:p>";
        TestReport.Check(Count(DocxParagraphFormatter.FormatRange(deleted, 0, 2, bold), "<w:b/>") == 3 && DocxParagraphFormatter.FormatRange(deleted, 0, 2, bold).Contains("<w:delText>gone</w:delText>"), "a tracked deletion is kept, with the format");
        string plainEnd = $"<w:p {W}>{Text("x")}{Begin}{Code(" PAGE ")}{End}{Text("y")}</w:p>";
        TestReport.Check(Count(DocxParagraphFormatter.FormatRange(plainEnd, 0, 1, bold), "<w:b/>") == 1, "text before a field with no result: no part of the field is formatted");
        string box = $"<w:p {W}>{Text("a")}<w:r><w:pict><w:txbxContent><w:p>{Begin}{Code(" PAGE ")}{End}</w:p></w:txbxContent></w:pict></w:r></w:p>";
        TestReport.Check(Count(DocxParagraphFormatter.FormatRange(box, 0, int.MaxValue, bold), "<w:b/>") == 1, "a run holding a text box with a field in it is left as it was");
        string codes = $"<w:p {W}>{End}</w:p>";
        TestReport.Check(Count(DocxParagraphFormatter.FormatRange(codes, 0, int.MaxValue, bold), "<w:b/>") == 1, "a paragraph of a field's end alone gets the format");

        string body = $"<w:p>{Text("top")}</w:p><w:p>{Begin}{Code(" TOC ")}{Separate}{Text("one")}</w:p><w:p>{Text("two")}</w:p><w:p>{End}</w:p>"
            + $"<w:tbl><w:tr><w:tc><w:p>{Text("ab")}{Begin}{Code(" PAGE ")}{Separate}{Text("1")}{End}</w:p></w:tc><w:tc><w:p>{Text("cd")}</w:p></w:tc></w:tr></w:tbl><w:p>{Text("last ")}{Begin}{Code(" PAGE ")}{Separate}{Text("7")}{End}</w:p>";
        string path = WritePackage("format-fields-v1.docx", "", body);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        string[] All() => Enumerable.Range(0, 6).Select(document.BlockXml).ToArray();
        string[] original = All();
        DocxEditOutcome all = document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 5, document.ParagraphText(5, keepsCodes: true).Length, bold));
        string[] formatted = All();
        TestReport.Check(all.Changed && all.SkippedTables == 0 && all.UnformattedRuns == 0
                         && Enumerable.Range(0, 6).All(b => Count(formatted[b], "<w:b/>") == Count(original[b], "<w:r>")), "select all over fields, a table of contents and a table: every run gets the format");
        document.Undo();
        TestReport.Check(All().SequenceEqual(original), "one undo takes it back");
        document.ApplyParagraphEdit(4, new DocxParagraphFormatRange(0, 4, 2, bold));
        TestReport.Check(Count(document.BlockXml(4), "<w:b/>") == 1, "part of a cell holding a field is formatted");
        document.Undo();
        document.Redo();
        document.Undo();
        document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 5, 6, bold));
        string saved = Path.Combine(Path.GetDirectoryName(path)!, "format-fields-saved-v1.docx");
        File.Delete(saved);
        document.SaveEditsAsCopy(saved);
        using DocxWindowedDocument reopened = DocxWindowedDocument.Open(saved, policy);
        reopened.ScanAhead(int.MaxValue);
        TestReport.Check(Enumerable.Range(0, 6).All(b => reopened.BlockXml(b) == formatted[b]), "saved and opened again: the same");
    }

    /// <summary>A table in a format's range is formatted, one holding a field's code too; a styles part the relationships name but the package lacks refuses the style edit.</summary>
    private static void RunTablesAndMissingStylesPartCheck()
    {
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        string tables = WritePackage("format-table-v1.docx", "",
            "<w:p><w:r><w:t>before</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>after</w:t></w:r></w:p>");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(tables, policy))
        {
            document.ScanAhead(int.MaxValue);
            int last = document.BlockCount - 1;
            while (!document.BlockXml(last).Contains("after")) last--;
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, last, 5, new DocxRunFormat(Bold: true)));
            TestReport.Check(outcome.Changed && outcome.SkippedTables == 0 && Enumerable.Range(0, last).Any(b => document.BlockXml(b).Contains("<w:t>cell</w:t>") && document.BlockXml(b).Contains("<w:b/>")),
                             "a table in the range is formatted");
        }
        string field = WritePackage("format-table-field-v1.docx", "",
            "<w:p><w:r><w:t>before</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>after</w:t></w:r></w:p>");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(field, policy))
        {
            document.ScanAhead(int.MaxValue);
            DocxEditOutcome outcome = document.ApplyParagraphEdit(0, new DocxParagraphFormatRange(0, 2, 5, new DocxRunFormat(Bold: true)));
            TestReport.Check(outcome.Changed && outcome.SkippedTables == 0 && document.BlockXml(1).Contains("<w:b/>") && document.BlockXml(2).Contains("<w:b/>"), "a table holding a field's code is formatted");
        }
        string missing = WritePackage("format-no-styles-part-v1.docx", "", "<w:p><w:r><w:t>one</w:t></w:r></w:p>");
        using (System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.Open(missing, System.IO.Compression.ZipArchiveMode.Update))
            zip.GetEntry("word/styles.xml")!.Delete();
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(missing, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(RefusedFor(() => document.ApplyParagraphEdit(0, new DocxParagraphSetStyle(0, "x",
                "<w:style xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:type=\"paragraph\" w:styleId=\"X\"><w:name w:val=\"x\"/></w:style>")), DocxEditRefusal.Style)
                             && !document.HasEdits, "a styles part named but absent refuses the style edit at once (no save that always fails)");
        }
    }

    /// <param name="numbering">The children of w:numbering; null: the package has no such part.</param>
    internal static string WritePackage(string name, string styles, string body, string? numbering = null)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, name);
        File.Delete(path);
        using System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create);
        void Entry(string entry, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>"
            + (numbering is null ? "" : "<Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/>") + "</Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
            + (numbering is null ? "" : "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/>") + "</Relationships>");
        if (numbering is not null) Entry("word/numbering.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:numbering {W}>{numbering}</w:numbering>");
        Entry("word/styles.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:styles {W}>{styles}</w:styles>");
        Entry("word/document.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
        return path;
    }

    private static bool RefusedFor(Action action, DocxEditRefusal reason)
    {
        try { action(); return false; }
        catch (DocxEditRefusedException e) { return e.Reason == reason; }
    }

    private static void RunUnitChecks()
    {
        string p = $"<w:p {W}><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:rPr><w:rFonts w:cs=\"David\"/><w:rtl/></w:rPr><w:t>abcdef</w:t></w:r><w:r><w:t>gh</w:t></w:r></w:p>";
        string bold = DocxParagraphFormatter.FormatRange(p, 2, 4, new DocxRunFormat(Bold: true));
        TestReport.Check(DocxRunEditor.RunTexts(bold).SequenceEqual(["ab", "cd", "ef", "gh"]), "format splits the run at both ends");
        TestReport.Check(bold.Contains("<w:rPr><w:rFonts w:cs=\"David\"/><w:b/><w:bCs/><w:rtl/></w:rPr><w:t>cd</w:t>")
                         && bold.Split(["<w:b/>"], StringSplitOptions.None).Length == 2, "bold + bCs only on the range, in rPr order");
        string all = DocxParagraphFormatter.FormatRange(p, 1, 7, new DocxRunFormat(Italic: true, Underline: true, Color: "ff0000", Highlight: "yellow", FontSizeHalfPoints: 28));
        TestReport.Check(all.Contains("<w:rPr><w:i/><w:iCs/><w:color w:val=\"FF0000\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/><w:highlight w:val=\"yellow\"/><w:u w:val=\"single\"/></w:rPr><w:t>g</w:t>"),
                         "a run without rPr gets every property in schema order");
        string off = DocxParagraphFormatter.FormatRange(all, 1, 7, new DocxRunFormat(Bold: false, Underline: false, Color: "", Highlight: "none", FontSizeHalfPoints: 0, Italic: false));
        TestReport.Check(off.Contains("<w:rPr><w:b w:val=\"0\"/><w:bCs w:val=\"0\"/><w:i w:val=\"0\"/><w:iCs w:val=\"0\"/><w:u w:val=\"none\"/></w:rPr><w:t>g</w:t>")
                         && !off.Contains("w:color") && !off.Contains("w:highlight") && !off.Contains("w:sz"), "turning off writes val=0 / none, removes color, highlight, size");
        TestReport.Check(DocxParagraphFormatter.FormatRange(p, 0, 8, new DocxRunFormat(Bold: true)).Contains("<w:jc w:val=\"right\"/>")
                         && DocxRunEditor.RunTexts(DocxParagraphFormatter.FormatRange(p, 0, 8, new DocxRunFormat(Bold: true))).Count == 2, "a whole-run range splits nothing, merges nothing");
        TestReport.Check(Throws<ArgumentException>(() => DocxParagraphFormatter.FormatRange(p, 0, 1, new DocxRunFormat(Highlight: "orange"))), "a highlight Word does not name is refused");
        TestReport.Check(Throws<ArgumentException>(() => DocxParagraphFormatter.FormatRange(p, 0, 1, new DocxRunFormat(Color: "red"))), "a color that is not hex is refused");
        TestReport.Check(DocxParagraphFormatter.SetStyle(p, "Heading1").Contains("<w:pPr><w:pStyle w:val=\"Heading1\"/><w:jc"), "pStyle goes first in pPr");
        TestReport.Check(DocxParagraphFormatter.SetStyle(DocxParagraphFormatter.SetStyle(p, "Heading1"), "Heading2").Contains("<w:pStyle w:val=\"Heading2\"/><w:jc")
                         && DocxParagraphFormatter.SetStyle(DocxParagraphFormatter.SetStyle(p, "Heading1"), null) == p, "pStyle replaced, removed back to the same bytes");
        TestReport.Check(DocxParagraphFormatter.SetStyle($"<w:p {W}/>", "Heading3") == $"<w:p {W}><w:pPr><w:pStyle w:val=\"Heading3\"/></w:pPr></w:p>", "style on an empty paragraph");
    }

    private static void RunDocumentChecks(WordIndexMode mode)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "format-v1.docx");
        string journals = Path.Combine(folder, "format-journals");
        File.Delete(path);
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        using (System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create))
        {
            void Entry(string name, string text)
            {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
                writer.Write(text);
            }
            Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/></Types>");
            Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
            Entry("word/styles.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:styles {W}>"
                + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
                + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:rPr><w:b/><w:sz w:val=\"36\"/></w:rPr></w:style>"
                + "<w:style w:type=\"character\" w:styleId=\"Strong\"><w:name w:val=\"Strong\"/></w:style></w:styles>");
            Entry("word/document.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>"
                + "<w:p><w:r><w:t>alpha beta</w:t></w:r></w:p><w:bookmarkEnd w:id=\"3\"/>"
                + "<w:p><w:r><w:t>gamma delta</w:t></w:r></w:p>"
                + "<w:p><w:r><w:t>title</w:t></w:r></w:p><w:sectPr/></w:body></w:document>");
        }
        var policy = new WordIndexPolicy { ForcedMode = mode, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "package-save", "format-index") };
        DocxEditHistory? history;
        int title;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            int first = 0, second = Enumerable.Range(1, document.BlockCount - 1).First(b => document.BlockXml(b).Contains("gamma delta"));
            title = second + 1;
            string gap = document.BlockXml(1);
            document.ApplyParagraphEdit(first, new DocxParagraphFormatRange(6, second, 5, new DocxRunFormat(Bold: true, Highlight: "yellow", Color: "C00000")));
            TestReport.Check(document.RunTexts(first).SequenceEqual(["alpha ", "beta"]) && document.RunTexts(second).SequenceEqual(["gamma", " delta"]),
                             "a range over two paragraphs splits runs at its ends only");
            TestReport.Check(document.BlockXml(1) == gap, "markup between the paragraphs kept byte for byte");
            string html = document.RenderBlocks(first, 1)[0].Html;
            TestReport.Check(html.Contains("bold", StringComparison.OrdinalIgnoreCase) || html.Contains("700") || html.Contains("<b"), "the drawing shows bold: " + html);
            TestReport.Check(html.Contains("yellow", StringComparison.OrdinalIgnoreCase) || html.Contains("FFFF00", StringComparison.OrdinalIgnoreCase), "the drawing shows the highlight");
            TestReport.Check(html.Contains("C00000", StringComparison.OrdinalIgnoreCase) || html.Contains("192, 0, 0") || html.Contains("192,0,0"), "the drawing shows the color");
            document.Undo();
            TestReport.Check(document.RunTexts(first).Count == 1 && document.RunTexts(second).Count == 1 && !document.BlockXml(first).Contains("w:b"), "one undo takes back the formatting of both paragraphs");
            document.Redo();
            TestReport.Check(document.BlockXml(first).Contains("<w:b/>"), "redo formats again");

            TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(title, new DocxParagraphSetStyle(title, "heading 9"))), "an unknown style is refused");
            TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(title, new DocxParagraphSetStyle(title, "Strong"))), "a character style's name is not a paragraph style");
            document.ApplyParagraphEdit(title, new DocxParagraphSetStyle(title, "heading 1"));
            TestReport.Check(document.Headings.Any(h => h.BlockIndex == title && h.Level == 1 && h.Text == "title"), "the styled paragraph is a heading in the index");
            document.FlushJournalToDisk();
        }
        // A crash: the journal replays both edits.
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable, "format journal found after the crash");
            TestReport.Check(recovered.BlockXml(0).Contains("<w:b/><w:bCs/><w:color w:val=\"C00000\"/><w:highlight w:val=\"yellow\"/>")
                             && recovered.BlockXml(title).Contains("<w:pStyle w:val=\"Heading1\"/>"), "the journal replays formatting and style");
            recovered.SaveEdits();
            history = recovered.TakeEditHistory();
        }
        using (DocxWindowedDocument saved = DocxWindowedDocument.Open(path, policy))
        {
            saved.ScanAhead(int.MaxValue);
            TestReport.Check(saved.BlockXml(title).Contains("Heading1") && saved.Headings.Any(h => h.BlockIndex == title), "the saved file keeps the style");
            saved.AdoptEditHistory(history!);
            saved.AttachJournal(journals);
            saved.Undo();
            TestReport.Check(!saved.BlockXml(title).Contains("pStyle") && saved.BlockXml(0).Contains("<w:b/>"), "undo across the save takes the style back, one step");
            saved.Undo();
            TestReport.Check(!saved.BlockXml(0).Contains("w:b") && saved.RunTexts(0).Count == 1, "and then the formatting");
            saved.SaveEdits();
        }
    }

    /// <summary>
    /// A style the document lacks comes with its definition (an old notebook, made before its template had headings): drawn
    /// and indexed at once, replayed by the journal, written once into styles.xml by the save, the rest of the part kept.
    /// </summary>
    private static void RunAddedStyleCheck()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save");
        string source = Path.Combine(folder, "format-v1.docx");          // saved by RunDocumentChecks: Normal + Heading1 only
        string path = Path.Combine(folder, "format-added-style-v1.docx");
        string journals = Path.Combine(folder, "format-added-style-journals");
        File.Copy(source, path, overwrite: true);
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        string stylesBefore = StylesXml(path);
        const string definition = "<w:style xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:type=\"paragraph\" w:styleId=\"Heading2\">"
            + "<w:name w:val=\"heading 2\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"1\"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val=\"40\"/></w:rPr></w:style>";
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        int block;
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            block = Enumerable.Range(0, document.BlockCount).First(b => document.BlockXml(b).Contains("gamma"));
            TestReport.Check(Throws<DocxEditRefusedException>(() => document.ApplyParagraphEdit(block, new DocxParagraphSetStyle(block, "heading 2"))),
                             "a missing style without a definition is refused");
            TestReport.Check(Throws<ArgumentException>(() => document.ApplyParagraphEdit(block, new DocxParagraphSetStyle(block, "heading 2", definition.Replace("heading 2", "other")))),
                             "a definition of another name is refused");
            TestReport.Check(RefusedFor(() => document.ApplyParagraphEdit(block, new DocxParagraphSetStyle(block, "heading 2", definition.Replace("w:styleId=\"Heading2\"", "w:styleId=\"Strong\""))), DocxEditRefusal.Style)
                             && document.BlockXml(block).IndexOf("pStyle", StringComparison.Ordinal) < 0,
                             "a definition whose id a character style holds is refused, nothing replaced");
            document.ApplyParagraphEdit(block, new DocxParagraphSetStyle(block, "heading 2", definition));
            string html = document.RenderBlocks(block, 1)[0].Html;
            TestReport.Check(document.Headings.Any(h => h.BlockIndex == block && h.Level == 2), "the added style makes a level-2 heading at once");
            TestReport.Check(html.Contains("bold") && html.Contains("20pt"), "the added style is drawn at once: " + html);
            document.FlushJournalToDisk();
        }
        using (DocxWindowedDocument recovered = DocxWindowedDocument.Open(path, policy))
        {
            recovered.ScanAhead(int.MaxValue);
            recovered.AttachJournal(journals);
            TestReport.Check(recovered.Headings.Any(h => h.BlockIndex == block && h.Level == 2), "the journal replays the added style");
            recovered.SaveEdits();
        }
        string stylesAfter = StylesXml(path);
        int close = stylesBefore.LastIndexOf("</", StringComparison.Ordinal);
        TestReport.Check(stylesAfter.StartsWith(stylesBefore.Substring(0, close), StringComparison.Ordinal)
                         && stylesAfter.Split(["w:styleId=\"Heading2\""], StringSplitOptions.None).Length == 2
                         && System.Xml.Linq.XDocument.Parse(stylesAfter).Root!.Elements().Count() == System.Xml.Linq.XDocument.Parse(stylesBefore).Root!.Elements().Count() + 1,
                         "the save adds the style once to styles.xml, the part's bytes before it kept");
        using (DocxWindowedDocument reopened = DocxWindowedDocument.Open(path, policy))
        {
            reopened.ScanAhead(int.MaxValue);
            TestReport.Check(reopened.Headings.Any(h => h.BlockIndex == block && h.Level == 2), "the saved file has the heading with its style");
        }
    }

    private static string StylesXml(string path)
    {
        using System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry("word/styles.xml")!.Open());
        return reader.ReadToEnd();
    }

    private static bool Throws<T>(Action action) where T : Exception
    {
        try { action(); return false; }
        catch (T) { return true; }
    }
    /// <summary>
    /// Home > Styles: the gallery lists the primary (w:qFormat) paragraph styles not hidden, by w:uiPriority then name, each in its
    /// resolved look; a paragraph's look names its style (the default one when it has no w:pStyle), after a style edit too.
    /// </summary>
    private static void RunQuickStylesCheck()
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "package-save");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "quick-styles-v1.docx");
        File.Delete(path);
        using (System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create))
        {
            void Entry(string name, string text)
            {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
                writer.Write(text);
            }
            Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/></Types>");
            Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
            Entry("word/styles.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:styles {W}>"
                + "<w:style w:type=\"paragraph\" w:styleId=\"Title\"><w:name w:val=\"Title\"/><w:basedOn w:val=\"Normal\"/><w:uiPriority w:val=\"10\"/><w:qFormat/><w:rPr><w:i/><w:color w:val=\"1F3864\"/><w:sz w:val=\"56\"/></w:rPr></w:style>"
                + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style>"
                + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Normal\"/><w:uiPriority w:val=\"9\"/><w:qFormat/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr><w:rPr><w:b/><w:sz w:val=\"36\"/></w:rPr></w:style>"
                + "<w:style w:type=\"paragraph\" w:styleId=\"Quiet\"><w:name w:val=\"Quiet\"/><w:uiPriority w:val=\"1\"/><w:semiHidden/><w:qFormat/></w:style>"
                + "<w:style w:type=\"paragraph\" w:styleId=\"NotPrimary\"><w:name w:val=\"Not Primary\"/><w:qFormat w:val=\"0\"/></w:style>"
                + "<w:style w:type=\"paragraph\" w:styleId=\"Plain\"><w:name w:val=\"Plain\"/></w:style>"
                + "<w:style w:type=\"character\" w:styleId=\"Strong\"><w:name w:val=\"Strong\"/><w:qFormat/></w:style></w:styles>");
            Entry("word/document.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>"
                + "<w:p><w:r><w:t>first</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val=\"Title\"/></w:pPr><w:r><w:t>second</w:t></w:r></w:p><w:sectPr/></w:body></w:document>");
        }
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        IReadOnlyList<DocxQuickStyle> quick = document.QuickStyles();
        TestReport.Check(quick.Select(s => s.Id).SequenceEqual(["Normal", "Heading1", "Title"]),
                         "the gallery: the default first, then primary paragraph styles not hidden by uiPriority (none = last): " + string.Join(",", quick.Select(s => s.Id)));
        TestReport.Check(quick[1] is { Name: "heading 1", Bold: true, SizeHalfPoints: 36, IsDefault: false } && quick[2] is { Italic: true, Color: "1F3864", SizeHalfPoints: 56 }
                         && quick[0].IsDefault, "each gallery style carries its resolved look");
        TestReport.Check(document.ParagraphLooks(0).StyleId == "Normal" && document.ParagraphLooks(1).StyleId == "Title", "a paragraph's look names its style (none = the default)");
        document.ApplyParagraphEdit(0, new DocxParagraphSetStyle(1, "heading 1"));
        TestReport.Check(document.ParagraphLooks(0).StyleId == "Heading1" && document.ParagraphLooks(1).StyleId == "Heading1", "both paragraphs take the style in one edit");
        document.Undo();
        TestReport.Check(document.ParagraphLooks(0).StyleId == "Normal" && document.ParagraphLooks(1).StyleId == "Title", "one undo gives both paragraphs their style back");
    }
}
