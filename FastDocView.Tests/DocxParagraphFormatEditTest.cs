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
        RunCharacterUnitIndentChecks();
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
        public IReadOnlyList<System.Xml.Linq.XElement> StyleIndents(string? styleId) => [];
        public System.Xml.Linq.XElement? LevelIndent(string? styleId, int numId, int level) => null;
        public int CharacterUnit(string? styleId) => 240;
        public (bool IsList, int NumId, int Level) ListOf(string? styleId, int numId, int level) => numId > 0 ? (true, numId, Math.Max(0, level)) : (false, 0, 0);
        public int ListNumId => 7;
    }

    /// <summary>
    /// Indents set over w:ind's character units (leftChars, firstLineChars...), the paragraph's own and inherited: the units go or are
    /// turned off, as they win over the twips in Word. Each paragraph's text names the indents wanted, which real Word must give
    /// (scripts/word-indent-check.ps1 on indent-chars-v1.docx).
    /// </summary>
    private static void RunCharacterUnitIndentChecks()
    {
        static string Ind(string attributes) => attributes.Length == 0 ? "" : "<w:ind " + string.Join(" ", attributes.Split(' ').Select(a => "w:" + a.Replace("=", "=\"") + "\"")) + "/>";
        string styles = "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + string.Concat(new[] { ("SL", "leftChars=300 left=720"), ("SR", "rightChars=300 right=720"), ("SF", "firstLineChars=200 firstLine=480"), ("SH", "left=480 hangingChars=200 hanging=480"), ("SP", "left=720") }.Select(style =>
                $"<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"{style.Item1}\"><w:name w:val=\"{style.Item1}\"/><w:basedOn w:val=\"Normal\"/><w:pPr>{Ind(style.Item2)}</w:pPr></w:style>"));
        DocxParagraphFormat Start(int value) => new() { IndentStart = value };
        DocxParagraphFormat End(int value) => new() { IndentEnd = value };
        DocxParagraphFormat First(int value) => new() { FirstLine = value };
        DocxParagraphFormat Steps(int value) => new() { IndentSteps = value };
        var numbered = new DocxParagraphFormat { List = "number:decimal:%1." };
        // style (rtl: a right-to-left paragraph), own w:ind, the edit, the w:ind written, then left / right / first line wanted in twips
        (string Style, string Held, DocxParagraphFormat Edit, string Written, int Left, int Right, int First)[] cases =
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
            ("", "leftChars=300 left=720 firstLineChars=200 firstLine=480", numbered, "", 720, 0, -360), ("SL", "", numbered, "leftChars=0", 720, 0, -360), ("SF", "", numbered, "hangingChars=0", 720, 0, -360),
        ];
        string body = string.Concat(cases.Select((c, i) => $"<w:p><w:pPr>{(c.Style is "" or "rtl" ? "" : $"<w:pStyle w:val=\"{c.Style}\"/>")}{(c.Style == "rtl" ? "<w:bidi/>" : "")}{Ind(c.Held)}</w:pPr><w:r><w:t>case {i} left {c.Left} right {c.Right} first {c.First}</w:t></w:r></w:p>"));
        string path = DocxFormatEditTest.WritePackage("indent-chars-v1.docx", styles, body);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        string[] before = Enumerable.Range(0, cases.Length).Select(document.BlockXml).ToArray();
        for (int i = 0; i < cases.Length; i++)
        {
            (string style, string held, DocxParagraphFormat edit, string written, int left, int right, int first) = cases[i];
            document.ApplyParagraphEdit(i, new DocxParagraphSetFormat(i, edit));
            string made = System.Text.RegularExpressions.Regex.Match(document.BlockXml(i), "<w:ind[^>]*/>").Value;
            string Sorted(string attributes) => string.Join(" ", attributes.Split([' '], StringSplitOptions.RemoveEmptyEntries).OrderBy(a => a, StringComparer.Ordinal));
            string got = System.Text.RegularExpressions.Regex.Replace(made, "<w:ind |/>|w:|\"", "");
            DocxParagraphLooks looks = document.ParagraphLooks(i);
            TestReport.Check(Sorted(got) == Sorted(written), $"[{style}] {held} + {edit.Encode()} -> {got} (wanted {written})");
            if (edit.List is null) TestReport.Check((looks.IndentStart, looks.IndentEnd, looks.FirstLine) == (left, right, first), $"the page's indents: {looks.IndentStart} {looks.IndentEnd} {looks.FirstLine}");
        }
        string[] after = Enumerable.Range(0, cases.Length).Select(document.BlockXml).ToArray();
        while (document.CanUndo) document.Undo();
        TestReport.Check(Enumerable.Range(0, cases.Length).All(i => document.BlockXml(i) == before[i]), "undone: every paragraph's bytes as they were");
        while (document.CanRedo) document.Redo();
        TestReport.Check(Enumerable.Range(0, cases.Length).All(i => document.BlockXml(i) == after[i]), "redone");
        document.SaveEdits();

        // a list level's own units: turned off under a direct indent, kept when the list is put on
        System.Xml.Linq.XElement Element(string attributes) => System.Xml.Linq.XElement.Parse(Ind(attributes).Replace("<w:ind", $"<w:ind {W}"));
        System.Xml.Linq.XElement level = Element("leftChars=300 left=1080 hanging=360"), ofStyle = Element("leftChars=200 left=480 firstLineChars=200");
        string Text(Dictionary<string, string?> changes) => string.Join(" ", changes.Where(c => c.Value is not null).Select(c => $"{c.Key}={c.Value}"));
        string direct = Text(DocxParagraphIndents.Of(null, "w:", [level], 240).Changes(2000, null, null)), put = Text(DocxParagraphIndents.Of(null, "w:", [ofStyle], 240).ListChanges(level));
        TestReport.Check(direct == "left=2000 leftChars=0", "over a list level in character units: " + direct);
        TestReport.Check(put == "hangingChars=0", "a list in character units put on: the style's first line turned off, the level's start kept: " + put);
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
            TestReport.Check(document.ParagraphLooks(3) is { ListFormat: "decimal", IndentStart: 0 } && Html(3).Contains("1."), "after a plain paragraph it starts a new list: " + Html(3));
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

    private static void RunDocumentChecks()
    {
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
