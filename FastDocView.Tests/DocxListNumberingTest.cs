using System.IO.Compression;
using System.Text.RegularExpressions;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Restart at 1, set the number, continue the previous list. The expected lists and numbers are Word's own (scripts/word-indent-probe.ps1
/// -Part numbers); scripts/word-list-check.ps1 asks Word for the numbers of the files saved here.
/// </summary>
internal static class DocxListNumberingTest
{
    private static readonly WordIndexPolicy Policy = new() { ForcedMode = WordIndexMode.InMemory };
    private static int _files;

    /// <summary>Lists 4 and 5 (nine levels each), 41 a restarted one of 4's, 6 bullets.</summary>
    private static string Numbering()
    {
        string Levels(bool bullet) => string.Concat(Enumerable.Range(0, 9).Select(level => $"<w:lvl w:ilvl=\"{level}\"><w:start w:val=\"1\"/><w:numFmt w:val=\"{(bullet ? "bullet" : new[] { "decimal", "lowerLetter", "lowerRoman" }[level % 3])}\"/><w:lvlText w:val=\"{(bullet ? "•" : $"%{level + 1}.")}\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"{720 * (level + 1)}\" w:hanging=\"360\"/></w:pPr></w:lvl>"));
        string Abstract(int id, bool bullet = false) => $"<w:abstractNum w:abstractNumId=\"{id}\"><w:nsid w:val=\"1A2B3C0{id}\"/><w:multiLevelType w:val=\"hybridMultilevel\"/><w:tmpl w:val=\"5D6E7F0{id}\"/>{Levels(bullet)}</w:abstractNum>";
        string Num(int id) => $"<w:num w:numId=\"{id}\"><w:abstractNumId w:val=\"{id}\"/></w:num>";
        return Abstract(4) + Abstract(5) + Abstract(6, bullet: true) + Num(4) + Num(5) + Num(6)
            + "<w:num w:numId=\"41\"><w:abstractNumId w:val=\"4\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"1\"/></w:lvlOverride></w:num>";
    }

    private const string Styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
        + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"LN\"><w:name w:val=\"LN\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr></w:pPr></w:style>"
        + "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"LI\"><w:name w:val=\"LI\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:numPr><w:numId w:val=\"4\"/></w:numPr><w:ind w:left=\"2500\"/></w:pPr></w:style>";

    /// <summary>"4", "4.1" (list.level), "-" plain, "LN" a style that names list 4, "[ 4 4 ]" one row's cells.</summary>
    private static string Body(string spec)
    {
        static string P(string item)
        {
            if (item == "-") return "<w:p><w:r><w:t>plain</w:t></w:r></w:p>";
            if (item[0] == 'L') return $"<w:p><w:pPr><w:pStyle w:val=\"{item}\"/></w:pPr><w:r><w:t>item</w:t></w:r></w:p>";
            string[] parts = item.Split('.');
            return $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{(parts.Length > 1 ? parts[1] : "0")}\"/><w:numId w:val=\"{parts[0]}\"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>";
        }
        return string.Concat(Regex.Matches(spec, @"\[[^\]]*\]|\S+").Cast<Match>().Select(match => match.Value[0] != '[' ? P(match.Value)
            : "<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid>" + string.Concat(Items(match.Value).Select(_ => "<w:gridCol w:w=\"2000\"/>")) + "</w:tblGrid><w:tr>"
              + string.Concat(Items(match.Value).Select(item => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{P(item)}</w:tc>")) + "</w:tr></w:tbl>")) + "<w:p/>";
        static string[] Items(string cells) => cells.Trim('[', ']').Split([' '], StringSplitOptions.RemoveEmptyEntries);
    }

    private static DocxWindowedDocument Open(string path)
    {
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, Policy);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static string Write(string body, string? name = null) => DocxFormatEditTest.WritePackage(name ?? $"list-numbers-{_files++}-v1.docx", Styles, body, Numbering());

    private static void Set(DocxWindowedDocument document, int first, int last, string list) =>
        document.ApplyParagraphEdit(first, new DocxParagraphSetFormat(last, new DocxParagraphFormat { List = list }));

    private static string Label(DocxWindowedDocument document, int block)
    {
        while (document.FoldListNumbering(100)) { }
        return Regex.Match(document.RenderBlocks(block, 1)[0].Html, "class=\"list-marker[^>]*>(?:<[^>]*>)*([^<]*)").Groups[1].Value.Trim();
    }

    /// <summary>Each paragraph's number and list ("1.4": number 1. of list 4, "a.4.1" level 1), a table's cells without their numbers.</summary>
    private static string Lists(DocxWindowedDocument document, int blocks) => string.Join(" ", Enumerable.Range(0, blocks).Select(block =>
    {
        string xml = document.BlockXml(block);
        IEnumerable<string> lists = Regex.Matches(xml, "<w:p[ >].*?</w:p>").Cast<Match>().Select(p => Regex.Match(p.Value, "<w:numId w:val=\"(\\d+)\"").Groups[1].Value is { Length: > 0 } id
            ? id + (Regex.Match(p.Value, "<w:ilvl w:val=\"([1-9])\"").Groups[1].Value is { Length: > 0 } level ? "." + level : "") : p.Value.Contains("w:pStyle") ? "style" : "-");
        return xml.StartsWith("<w:tbl", StringComparison.Ordinal) ? "[" + string.Join(" ", lists) + "]" : lists.First() == "-" ? "-" : Label(document, block) + lists.First();
    }));

    public static void Run()
    {
        TestReport.Step("Docx list numbering: restart, set the number, continue the previous list");
        RunWordCases();
        RunUndoSaveChecks();
        RunStyleChecks();
        RunRefusals();
        RunJournalChecks();
    }

    private static void RunWordCases()
    {
        // the body; the edits (first-last:list); Word's lists and numbers. A new list is 42, then 43
        foreach ((string body, string edits, string wanted) in new[]
        {
            ("4 4 - 4 4 - - 4", "1-1:restart", "1.4 1.42 - 2.42 3.42 - - 4.42"), ("4 4 5 4 4", "1-1:restart", "1.4 1.42 1.5 2.42 3.42"), ("4 4 41 4 4", "1-1:restart", "1.4 1.42 1.41 2.42 3.42"),
            ("4 4 4.1 4.1 4 4.1", "1-1:restart", "1.4 1.42 a.42.1 b.42.1 2.42 a.42.1"), ("4 4.1 - 4.1 4 4.1", "1-1:restart", "1.4 a.42.1 - b.42.1 2.4 a.4.1"), ("4 [4 4] 4", "0-0:restart", "1.42 [42 42] 2.42"),
            ("4 4 4 4", "1-2:restart", "1.4 1.42 2.42 3.42"), ("4 4 - 4 4", "1-1:restart 1-1:restart", "1.4 1.43 - 2.43 3.43"), ("4 4 4", "1-1:restart=5", "1.4 5.42 6.42"), ("4 4 4", "1-1:restart=0", "1.4 0.42 1.42"),
            ("4 4 - 4", "1-1:previous", "1.4 2.4 - 3.4"), ("4 4 41 4 4", "1-1:previous", "1.4 2.4 1.41 2.4 3.4"), ("4 - - 41 - 41 4", "3-3:previous", "1.4 - - 2.4 - 3.4 4.4"), ("4 5 41 41", "2-2:previous", "1.4 1.5 2.4 3.4"),
            ("4 4 - 5 - 5", "3-3:previous", "1.4 2.4 - 3.4 - 4.4"), ("4 4.1 - 5", "3-3:previous", "1.4 a.4.1 - 2.4"), ("4.1 - 5.1", "2-2:previous", "a.4.1 - b.4.1"), ("4.2 5.1", "1-1:previous", "i.4.2 a.5.1"), ("4 41 41 41", "1-2:previous", "1.4 2.4 3.4 4.4"),
            ("4 4 - 4 4 - - 4", "1-1:restart 1-1:previous", "1.4 2.4 - 3.4 4.4 - - 5.4"), ("4 4 5 4 4", "1-1:restart 1-1:previous", "1.4 2.4 1.5 3.4 4.4"), ("4 4 5 4 4", "1-1:restart 3-3:previous", "1.4 1.42 1.5 2.42 3.42"),
            // Word leaves the items under the joined one on the restarted list (c. in the end): here they go with it
            ("4 4 4.1 4.1 4 4.1", "1-1:restart 1-1:previous", "1.4 2.4 a.4.1 b.4.1 3.4 a.4.1"), ("- 6 4 - 4", "1-4:restart", "- •6 1.42 - 2.42"),
        })
        {
            int blocks = Regex.Matches(body, @"\[[^\]]*\]|\S+").Count;
            string path = Write(Body(body));
            string saved;
            using (DocxWindowedDocument document = Open(path))
            {
                string before = Lists(document, blocks);
                string[] all = edits.Split(' ');
                foreach (string edit in all)
                {
                    Match match = Regex.Match(edit, @"^(\d+)-(\d+):(.*)$");
                    Set(document, int.Parse(match.Groups[1].Value), int.Parse(match.Groups[2].Value), match.Groups[3].Value);
                }
                saved = Lists(document, blocks);
                TestReport.Check(saved == wanted, $"[{body}] {edits}: {saved} (Word: {wanted})");
                while (document.CanUndo) document.Undo();
                bool undone = Lists(document, blocks) == before;
                while (document.CanRedo) document.Redo();
                TestReport.Check(undone && Lists(document, blocks) == saved, "undone and redone");
                document.SaveEdits();
            }
            using DocxWindowedDocument reopened = Open(path);
            TestReport.Check(Lists(reopened, blocks) == saved, "saved and reopened: " + Lists(reopened, blocks));
        }
    }

    private static string NumberingOf(string path)
    {
        using ZipArchive zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry("word/numbering.xml")!.Open());
        return reader.ReadToEnd();
    }

    private static string Nums(string path) => string.Join(" ", Regex.Matches(NumberingOf(path), "<w:num w:numId=\"(\\d+)\"").Cast<Match>().Select(match => match.Groups[1].Value));

    /// <summary>One undo step each, the lists the file keeps after many restarts and undos, across saves.</summary>
    private static void RunUndoSaveChecks()
    {
        string path = Write(Body("4 4 4 4"));
        DocxWindowedDocument document = Open(path);
        // saved, and opened on the saved file with its undo steps, as the host does
        void Save()
        {
            document.SaveEdits();
            DocxEditHistory history = document.TakeEditHistory()!;
            document.Dispose();
            document = Open(path);
            document.AdoptEditHistory(history);
        }
        try
        {
            for (int i = 0; i < 20; i++) Set(document, 1, 1, "restart");
            Save();
            TestReport.Check(Nums(path) == "4 5 6 41 61" && Lists(document, 4) == "1.4 1.61 2.61 3.61", "twenty restarts leave one list in the file: " + Nums(path));
            TestReport.Check(NumberingOf(path).Replace(" />", "/>").Contains("<w:num w:numId=\"61\"><w:abstractNumId w:val=\"4\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"1\"/></w:lvlOverride></w:num>"), "written as Word writes a restart");
            document.Undo();
            TestReport.Check(Lists(document, 4) == "1.4 1.60 2.60 3.60", "one undone after the save: the list left out of the file is back: " + Lists(document, 4));
            for (int i = 0; i < 19; i++) document.Undo();
            TestReport.Check(!document.CanUndo && Lists(document, 4) == "1.4 2.4 3.4 4.4", "each restart one undo step");
            Save();
            TestReport.Check(Nums(path) == "4 5 6 41", "undone and saved: numbering.xml has its own lists alone: " + Nums(path));
            document.Redo();
            Save();
            TestReport.Check(Nums(path) == "4 5 6 41 42" && Lists(document, 4) == "1.4 1.42 2.42 3.42", "redone after the save: the list is written again: " + Nums(path));
        }
        finally { document.Dispose(); }
        using (DocxWindowedDocument reopened = Open(path))
        {
            Set(reopened, 0, 0, "restart=7");
            TestReport.Check(Lists(reopened, 4) == "7.43 1.42 2.42 3.42", "reopened, the first item set to 7: " + Lists(reopened, 4));
            // a list made here, numbered anew: its own w:num goes, its w:abstractNum stays under the new one's
            reopened.ApplyParagraphEdit(4, new DocxParagraphSetFormat(4, new DocxParagraphFormat { List = "new:number:decimal:%1)" }));
            Set(reopened, 4, 4, "restart=3");
            reopened.SaveEdits();
            TestReport.Check(Nums(path) == "4 5 6 41 42 43 45" && NumberingOf(path).Contains("w:val=\"%1)\"") && Label(reopened, 4) == "3)", "an added list numbered anew keeps its look: " + Nums(path));
        }
        using (DocxWindowedDocument reopened = Open(path)) TestReport.Check(Label(reopened, 4) == "3)", "and after a reopen");
    }

    /// <summary>Items by their style: the list becomes the paragraph's own, where it stood.</summary>
    private static void RunStyleChecks()
    {
        string path = Write(Body("LN LI - LI LN"), "list-numbers-styles-v1.docx");
        using DocxWindowedDocument document = Open(path);
        int[] places = [0, 1, 3, 4];
        string Shown() => string.Join(" ", places.Select(block => $"{Label(document, block)}{document.ParagraphLooks(block).ListKind}"));
        string before = string.Join(" ", places.Select(document.BlockXml));
        Set(document, 1, 1, "restart");
        string got = string.Join(" ", places.Select(block => Regex.Match(document.BlockXml(block), "<w:pPr>(.*?)</w:pPr>").Groups[1].Value.Replace("w:", "").Replace("\"", "")));
        TestReport.Check(got == "<pStyle val=LN/> <pStyle val=LI/><numPr><ilvl val=0/><numId val=42/></numPr><ind left=2500/> <pStyle val=LI/><numPr><ilvl val=0/><numId val=42/></numPr><ind left=2500/> <pStyle val=LN/><numPr><ilvl val=0/><numId val=42/></numPr>"
                         && Shown() == "1.number 1.number 2.number 3.number", $"items of styles: {got}; {Shown()}");
        document.Undo();
        TestReport.Check(string.Join(" ", places.Select(document.BlockXml)) == before && Shown() == "1.number 2.number 3.number 4.number", "undone: the styles' list again");
        document.Redo();
        document.SaveEdits();
    }

    private static void RunRefusals()
    {
        using DocxWindowedDocument document = Open(Write(Body("4 - 6 [4 4] 4")));
        bool Refuses(int block, string list)
        {
            try { Set(document, block, block, list); return false; }
            catch (DocxEditRefusedException) { return !document.CanUndo; }
        }
        bool IsBad(DocxParagraphFormat format)
        {
            try { format.Validate(); return false; }
            catch (ArgumentException) { return true; }
        }
        TestReport.Check(Refuses(1, "restart") && Refuses(2, "restart") && Refuses(3, "restart") && Refuses(2, "previous"), "a plain paragraph, a bullet and a table have no number to change");
        TestReport.Check(document.ApplyParagraphEdit(0, new DocxParagraphSetFormat(0, new DocxParagraphFormat { List = "previous" })) is { Changed: false } && !document.CanUndo, "nothing above to continue: no undo step");
        TestReport.Check(IsBad(new DocxParagraphFormat { List = "restart=40000" }) && IsBad(new DocxParagraphFormat { List = "restart", IndentSteps = 1 }) && IsBad(new DocxParagraphFormat { List = "restarted" }), "bad specs");
    }

    private static void RunJournalChecks()
    {
        string path = Write(Body("4 4 - 4 4")), journals = path + "-journals";
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        string made;
        using (DocxWindowedDocument document = Open(path))
        {
            document.AttachJournal(journals);
            Set(document, 1, 1, "restart=3");
            Set(document, 3, 3, "restart");
            Set(document, 3, 3, "previous");
            Set(document, 4, 4, "restart");
            document.Undo();
            made = Lists(document, 5);
            document.FlushJournalToDisk();
        }
        using DocxWindowedDocument recovered = Open(path);
        TestReport.Check(recovered.AttachJournal(journals) == DocxEditJournalState.Recoverable && Lists(recovered, 5) == made && made.StartsWith("1.4 3.42", StringComparison.Ordinal), "recovered from the journal: " + Lists(recovered, 5) + " (was " + made + ")");
        recovered.SaveEdits();
    }
}
