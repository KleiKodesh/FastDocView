using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Word's Layout tab Margins / Orientation / Size (<see cref="DocxSetPageSetup"/>): the w:sectPr of the chosen sections gets the new
/// w:pgSz / w:pgMar in CT_SectPr's order, the sections' layout follows without a whole rescan, one undo step over several sections,
/// undo / redo, the journal replay, the save (reopened with the new page), and the refusals.
/// </summary>
public static class DocxPageSetupEditTest
{
    public static void Run()
    {
        Console.WriteLine("== page setup edits (margins, orientation, size)");
        string folder = Path.Combine(TestReport.OutputDirectory, "page-setup-edit");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "page-setup-v1.docx"), journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        // the element order the editor must keep: w:footnotePr and w:type before, w:cols and w:titlePg after
        var body = new System.Text.StringBuilder();
        for (int i = 0; i < 40; i++)
            body.Append(i == 19 ? "<w:p><w:pPr><w:sectPr><w:type w:val=\"nextPage\"/><w:pgSz w:w=\"11906\" w:h=\"16838\" w:code=\"9\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/><w:cols w:space=\"708\"/></w:sectPr></w:pPr><w:r><w:t>end of one</w:t></w:r></w:p>"
                                : $"<w:p><w:r><w:t xml:space=\"preserve\">line {i}</w:t></w:r></w:p>");
        DocxNoteEditTest.WritePackage(path, body.ToString(), null, "<w:footnotePr><w:numFmt w:val=\"decimal\"/></w:footnotePr><w:titlePg/>");
        var letterNarrow = new DocxSetPageSetup(0, 12240, 15840, false, 720, 720, 720, 720, 708, 708, 0);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(document.SectionOfBlock(5) == 0 && document.SectionOfBlock(19) == 0 && document.SectionOfBlock(20) == 1, "sections of blocks: 0 to 19, then 1");
            TestReport.Check(document.PageSetup(0) == new DocxPageSetup(11906, 16838, false, 1440, 1440, 1440, 1440, 708, 708, 0)
                             && document.PageSetup(1) == DocxPageSetup.Default, "read: A4 with its margins, and Word's defaults for a w:sectPr without w:pgSz / w:pgMar");
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            var (undoBefore, _) = document.EditSteps(100);
            document.ApplyParagraphEdit(0, letterNarrow);
            var (undoAfter, _) = document.EditSteps(100);
            TestReport.Check(undoAfter.Length == undoBefore.Length + 1 && undoAfter.Count(step => step.Kind == DocxEditStepKind.PageSetup) == 1, "one undo step named Page Setup");
            TestReport.Check(document.PageSetup(1) == DocxPageSetup.Default, "the other section is not touched");
            document.ApplyParagraphEdit(0, letterNarrow with { Section = 1 });
            string first = document.BlockXml(19), last = document.BlockXml(document.BlockCount - 1);
            TestReport.Check(first.Contains("<w:type w:val=\"nextPage\"/><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/><w:cols"),
                             "section 1: pgSz / pgMar replaced in place, after w:type and before w:cols, the A4 paper code dropped with the size: " + first);
            TestReport.Check(last.Contains("</w:footnotePr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar ") && last.Contains("/><w:titlePg/>"),
                             "section 2: pgSz / pgMar put after w:footnotePr, before w:titlePg: " + last);
            IReadOnlyList<WordDocumentSection> sections = document.Sections;
            TestReport.Check(sections.Count >= 1 && sections.All(s => s.PageWidthTwips == 12240 && s.PageHeightTwips == 15840 && s.TopMarginTwips == 720 && s.TextWidthTwips == 12240 - 1440),
                             "the sections' layout follows: Letter, text width 10800: " + string.Join(";", sections.Select(s => $"{s.FirstBlockIndex}:{s.PageWidthTwips}x{s.PageHeightTwips} w{s.TextWidthTwips} t{s.TopMarginTwips}")));
            document.ApplyParagraphEdit(0, new DocxSetPageSetup(1, 15840, 12240, true, 720, 720, 720, 720, 708, 708, 0));
            TestReport.Check(document.BlockXml(document.BlockCount - 1).Contains("<w:pgSz w:w=\"15840\" w:h=\"12240\" w:orient=\"landscape\"/>")
                             && document.Sections[document.Sections.Count - 1].PageWidthTwips == 15840 && document.Sections[0].PageWidthTwips == 12240,
                             "landscape: the turned size and w:orient written for the last section only, as LibreOffice's FormatFrameSize writes it");
            int? undoneAt = document.Undo(out DocxUndoneChange? undone);
            int end = document.BlockCount - 1;
            TestReport.Check(undone is { Blocks: [{ IsWhole: false, RenumbersFrom: null, ChangedBlocks: [var from, var to] } told] } && (told.First, told.OldLast, told.NewLast, from, to) == (end, end, end, end, end),
                             $"the undo tells the w:sectPr block alone, not the document: {undone?.Blocks[0]}");
            TestReport.Check(undone.Caret is null && undone.SelectedFrom is null, $"the caret stays where it is, not in the w:sectPr block: {undone.Caret}");
            TestReport.Check(new DocxUndoneChange([], []) { Caret = new(3, 4), SelectedFrom = new(2, 1) }.Then(undone) is { Caret: { Block: 3, Offset: 4 }, SelectedFrom: { Block: 2, Offset: 1 } },
                             "undone together with the typing after it: the caret where the typing's undo leaves it");
            TestReport.Check(document.Sections.All(s => s.PageWidthTwips == 12240), "undo: portrait again");
            TestReport.Check(undoneAt == document.BlockCount - 1 && document.LastUndoRedoKind == DocxEditStepKind.PageSetup,
                             $"the undo names the w:sectPr block and the Page Setup step (the host lays out only that section): {undoneAt} {document.LastUndoRedoKind}");
            document.Redo();
            document.Undo();
            document.Undo();
            document.Undo();
            TestReport.Check(document.PageSetup(0).PageWidth == 11906 && document.BlockXml(19).Contains("w:code=\"9\"") && document.Sections[0].PageWidthTwips == 11906,
                             "undo the first: A4 back, its paper code too");
            document.Redo();
            document.Redo();
            TestReport.Check(document.LiveIndexMatchesFreshScan(out string problem), "the index after the edits equals a fresh scan: " + problem);
            TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, $"page setup edits, undo and redo: no whole rescan ({DocxWindowedDocument.WholeRescansForTest - rescans})");
            int changedBefore = document.BlockCount;
            int stepsNow = document.EditSteps(100).Undo.Length;
            document.ApplyParagraphEdit(0, letterNarrow);
            TestReport.Check(document.EditSteps(100).Undo.Length == stepsNow, "the same setup again changes nothing: no undo step");
            // margins wider than the paper allows: the larger one shrinks (PageOrientationControl::ExecuteOrientationChange)
            document.ApplyParagraphEdit(0, letterNarrow with { Left = 6000, Right = 7000 });
            TestReport.Check(document.PageSetup(0).Left == 6000 && document.PageSetup(0).Right == 12240 - 6000 - DocxSetPageSetup.MinBody,
                             $"too wide margins: the larger shrinks to leave MINBODY ({document.PageSetup(0).Right})");
            document.Undo();
            changedBefore = document.BlockCount;
            foreach (DocxSetPageSetup bad in new[]
                     {
                         letterNarrow with { Section = 2 }, letterNarrow with { PageWidth = 40000 }, letterNarrow with { Left = 6000, Right = 6000, Gutter = 7000 },
                         letterNarrow with { Left = -1 },
                     })
            {
                bool refused = false;
                try { document.ApplyParagraphEdit(0, bad); } catch (DocxEditRefusedException) { refused = true; }
                TestReport.Check(refused && document.BlockCount == changedBefore, "refused, nothing changed: " + bad);
            }
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.PageSetup(1).Top == 720 && document.Sections[0].PageWidthTwips == 12240,
                             "the journal replays the page setup");
            document.SaveEdits();
        }
        using (ZipArchive zip = ZipFile.OpenRead(path))
        {
            XElement sectPr = XDocument.Load(zip.GetEntry("word/document.xml")!.Open()).Root!.Element(w + "body")!.Element(w + "sectPr")!;
            TestReport.Check((string?)sectPr.Element(w + "pgSz")?.Attribute(w + "w") == "12240" && (string?)sectPr.Element(w + "pgMar")?.Attribute(w + "left") == "720"
                             && string.Join(",", sectPr.Elements().Select(e => e.Name.LocalName)) == "footnotePr,pgSz,pgMar,titlePg",
                             "saved: the body's w:sectPr in schema order with the new page: " + sectPr);
        }
        File.Copy(path, Path.Combine(folder, "page-setup-saved-v1.docx"), true);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.Sections.All(s => s.PageWidthTwips == 12240 && s.TopMarginTwips == 720), "reopened: Letter with narrow margins");
        }
        // w:orient that disagrees with the sides: read as it is, kept by other margins as Word keeps it; single-quoted attributes read
        string oddPath = Path.Combine(folder, "page-setup-orient-v1.docx");
        DocxNoteEditTest.WritePackage(oddPath, "<w:p><w:r><w:t>one</w:t></w:r></w:p>", null, "<w:pgSz w:w='12240' w:h = '15840' w:orient='landscape'/><w:pgMar w:top='1000' w:right='1440' w:bottom='1440' w:left='1440' w:header='720' w:footer='720' w:gutter='0'/>");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(oddPath, policy))
        {
            document.ScanAhead(int.MaxValue);
            DocxPageSetup odd = document.PageSetup(0);
            TestReport.Check(odd.PageWidth == 12240 && odd.PageHeight == 15840 && odd.IsLandscape && odd.Top == 1000 && document.Sections[0].PageWidthTwips == 12240,
                             "w:orient=\"landscape\" on a taller page: the flag is read, the sides stay; single quotes and spaces around '=' read: " + odd);
            document.ApplyParagraphEdit(0, new DocxSetPageSetup(0, 12240, 15840, odd.IsLandscape, 720, 720, 720, 720, 720, 720, 0));
            TestReport.Check(document.PageSetup(0).Top == 720 && document.BlockXml(document.BlockCount - 1).Contains("<w:pgSz w:w='12240' w:h = '15840' w:orient='landscape'/>"), "other margins keep the size and the flag: " + document.BlockXml(document.BlockCount - 1));
        }
        // QA: a body without any w:sectPr gets one in the same splice - one undo step, taken back whole
        string barePath = Path.Combine(folder, "page-setup-bare-v1.docx");
        string bareJournals = Path.Combine(folder, "journals-bare");
        if (Directory.Exists(bareJournals)) Directory.Delete(bareJournals, true);
        // a body-level w:bookmarkEnd after the last paragraph (Word writes these): the w:sectPr still goes last, before </w:body>
        DocxNoteEditTest.WritePackage(barePath, "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"tail\"/><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p><w:bookmarkEnd w:id=\"0\"/>", bodySectPr: false);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(barePath, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(bareJournals);
            TestReport.Check(document.PageSetup(0) == DocxPageSetup.Default && document.SectionOfBlock(1) == 0, "no w:sectPr: Word's defaults, section 0");
            int steps = document.EditSteps(100).Undo.Length;
            document.ApplyParagraphEdit(0, new DocxSetPageSetup(0, 11907, 16839, false, 720, 720, 720, 720, 720, 720, 0));
            TestReport.Check(document.EditSteps(100).Undo.Length == steps + 1 && document.PageSetup(0).PageWidth == 11907 && document.Sections[0].PageWidthTwips == 11907,
                             "no w:sectPr: the body's w:sectPr written, one undo step, the layout follows");
            document.Undo();
            TestReport.Check(document.PageSetup(0) == DocxPageSetup.Default && document.LastUndoRedoKind == DocxEditStepKind.PageSetup, "its undo takes the w:sectPr back whole");
            document.Undo();
            TestReport.Check(document.LastUndoRedoKind == DocxEditStepKind.Other, "an undo with nothing to undo: LastUndoRedoKind Other");
            document.Redo();
            document.SaveEdits();
        }
        using (ZipArchive zip = ZipFile.OpenRead(barePath))
        {
            XElement savedBody = XDocument.Load(zip.GetEntry("word/document.xml")!.Open()).Root!.Element(w + "body")!;
            XElement[] children = savedBody.Elements().ToArray();
            TestReport.Check(children.Length >= 2 && children[^2].Name == w + "bookmarkEnd", "saved: the body-level w:bookmarkEnd kept, before the w:sectPr");
            TestReport.Check(savedBody.Elements().Last().Name == w + "sectPr" && (string?)savedBody.Element(w + "sectPr")?.Element(w + "pgSz")?.Attribute(w + "w") == "11907",
                             "saved: the new w:sectPr is the body's last child");
        TestReport.Check(DocxWindowedDocument.BodyChildPrefix("<w:p>") == "w:" && DocxWindowedDocument.BodyChildPrefix("\n<x:tbl a='1'>") == "x:"
                         && DocxWindowedDocument.BodyChildPrefix("<p xmlns='urn'>") == "", "the prefix comes from the block's first element tag");
        // for Word's own open check (docx-package-save.yml)
        Directory.CreateDirectory(Path.Combine(TestReport.OutputDirectory, "package-save"));
        File.Copy(barePath, Path.Combine(TestReport.OutputDirectory, "package-save", "page-setup-bare-v1.docx"), true);
        }
        // for Word and LibreOffice to read back (docx-package-save.yml): section 2 turned landscape with a margin of its own on each side
        string forWord = Path.Combine(TestReport.OutputDirectory, "package-save", "page-setup-v1.docx");
        Directory.CreateDirectory(Path.GetDirectoryName(forWord)!);
        File.Copy(path, forWord, true);
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(forWord, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(0, new DocxSetPageSetup(1, 15840, 12240, true, 1000, 1100, 1200, 1300, 500, 600, 200));
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(forWord, policy))
        {
            document.ScanAhead(int.MaxValue);
            DocxPageSetup second = document.PageSetup(1);
            TestReport.Check(second == new DocxPageSetup(15840, 12240, true, 1000, 1100, 1200, 1300, 500, 600, 200) && document.PageSetup(0).Left == 720,
                             "package-save/page-setup-v1.docx: section 1 Letter narrow, section 2 landscape with its own margins: " + second);
        }
        RunFollowingSection(folder, policy);
        RunGutterAtTop(folder, policy);
        RunTrackedSection(folder, policy);
        RunMissingBodySection(folder, policy);
        RunKeptAsWritten(folder, policy);
        // the schema check (ECMA-376 / Office 2019 schemas, Open XML SDK validator): the saved main document part has no error
        using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(forWord, false))
        {
            var errors = new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019)
                .Validate(package).Where(error => error.Part?.Uri.ToString() == "/word/document.xml").ToList();
            TestReport.Check(errors.Count == 0, "page-setup-v1.docx: word/document.xml valid against the schemas"
                + string.Concat(errors.Take(5).Select(error => $" | {error.Path?.XPath}: {error.Description}")));
        }
    }

    /// <summary>
    /// A section turned, or given another number of columns: the section after it starts on a new page instead of going on (PropertyMap.cxx 1663-1696), in
    /// the live index as in a fresh scan, and back with the undo. Every other section stays as it was; no whole rescan.
    /// </summary>
    private static void RunFollowingSection(string folder, WordIndexPolicy policy)
    {
        const string Portrait = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
        const string TwoColumns = "<w:cols w:num=\"2\" w:space=\"720\"/>";
        string[] sections = ["", "<w:type w:val=\"continuous\"/>", "<w:type w:val=\"continuous\"/>", "<w:type w:val=\"nextColumn\"/>", "<w:type w:val=\"nextColumn\"/>"];
        var body = new System.Text.StringBuilder();
        for (int i = 0; i < 400; i++)
            body.Append(i % 80 == 79 && i < 399 ? $"<w:p><w:pPr><w:sectPr>{sections[i / 80]}{Portrait}{(i / 80 >= 2 ? TwoColumns : "")}</w:sectPr></w:pPr><w:r><w:t>end</w:t></w:r></w:p>" : $"<w:p><w:r><w:t>line {i}</w:t></w:r></w:p>");
        string path = Path.Combine(folder, "following-section-v1.docx");
        DocxNoteEditTest.WritePackage(path, body.ToString(), null, sections[4] + Portrait + TwoColumns);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        string Starts() => string.Join(" ", document.Sections.Select(section => $"{section.FirstBlockIndex}:{section.Start}"));
        string before = Starts();
        TestReport.Check(document.Sections.Count(section => section.Start == WordDocumentSectionStart.NextColumn) == 2, "as opened: " + before);
        int rescans = DocxWindowedDocument.WholeRescansForTest;
        void After(DocxParagraphEdit edit, int section, string what)
        {
            document.ApplyParagraphEdit(0, edit);
            string after = Starts();
            TestReport.Check(document.LiveIndexMatchesFreshScan(out string problem), $"{what}: as a fresh scan {problem}");
            TestReport.Check(document.Sections.First(one => one.FirstBlockIndex == section * 80).Start == WordDocumentSectionStart.NextPage, $"{what}: section {section} starts a page: {after}");
            // an edit before the section, then both undone
            document.ApplyParagraphEdit(3, new DocxParagraphSplit(0, 1));
            TestReport.Check(document.LiveIndexMatchesFreshScan(out problem), $"{what}, then a paragraph more: as a fresh scan {problem}");
            document.Undo();
            document.Undo();
            TestReport.Check(document.LiveIndexMatchesFreshScan(out problem) && Starts() == before, $"{what}, undone: {Starts()} {problem}");
            document.Redo();
            TestReport.Check(document.LiveIndexMatchesFreshScan(out problem) && Starts() == after, $"{what}, redone: {Starts()} {problem}");
            document.Undo();
        }
        DocxSetPageSetup Turned(int section) => new(section, 15840, 12240, true, 1440, 1440, 1440, 1440, 720, 720, 0);
        After(Turned(0), 1, "the first section turned");
        After(Turned(1), 1, "a continuous section turned");
        After(Turned(1), 2, "a continuous section turned");
        After(new DocxSetColumns(2, 3, 720, false), 3, "three columns before a column break");
        After(new DocxSetColumns(3, 3, 720, false), 3, "three columns after a column break");
        TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, $"no whole rescan ({DocxWindowedDocument.WholeRescansForTest - rescans})");
    }

    private const string Turnable = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";

    private static string Lines(int from, int count) => string.Concat(Enumerable.Range(from, count).Select(i => $"<w:p><w:r><w:t>line {i}</w:t></w:r></w:p>"));

    private static DocxSetPageSetup Turn(int section) => new(section, 15840, 12240, true, 1440, 1440, 1440, 1440, 720, 720, 0);

    /// <summary>The edit, its undo and redo: each as a fresh scan has it, the page setup back with the undo, no whole rescan.</summary>
    private static void CheckLocal(DocxWindowedDocument document, DocxParagraphEdit edit, Func<bool> isDone, string what)
    {
        int rescans = DocxWindowedDocument.WholeRescansForTest;
        string before = string.Join("|", document.Sections);
        document.ApplyParagraphEdit(0, edit);
        string after = string.Join("|", document.Sections);
        TestReport.Check(isDone() && document.LiveIndexMatchesFreshScan(out string problem), $"{what}: done, as a fresh scan {(document.LiveIndexMatchesFreshScan(out problem) ? "" : problem)}");
        document.Undo();
        TestReport.Check(!isDone() && string.Join("|", document.Sections) == before && document.LiveIndexMatchesFreshScan(out problem), $"{what}, undone");
        document.Redo();
        TestReport.Check(isDone() && string.Join("|", document.Sections) == after && document.LiveIndexMatchesFreshScan(out problem), $"{what}, redone");
        TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, $"{what}: no whole rescan ({DocxWindowedDocument.WholeRescansForTest - rescans})");
    }

    /// <summary>Tracked changes of the section (w:sectPrChange, holding the old w:sectPr): every Layout command, in a document big enough to be followed locally.</summary>
    private static void RunTrackedSection(string folder, WordIndexPolicy policy)
    {
        const string Change = "<w:sectPrChange w:id=\"1\" w:author=\"a\"><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:cols w:space=\"300\"/></w:sectPr></w:sectPrChange>";
        string path = Path.Combine(folder, "tracked-section-v1.docx");
        DocxNoteEditTest.WritePackage(path, Lines(0, 400) + $"<w:p><w:pPr><w:sectPr>{Turnable}{Change}</w:sectPr></w:pPr></w:p>" + Lines(401, 400), null, Turnable + Change);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        for (int section = 0; section < 2; section++)
        {
            int at = section, block = section == 0 ? 400 : document.BlockCount - 1;
            CheckLocal(document, Turn(section), () => document.PageSetup(at).IsLandscape, $"section {section} with a tracked change, turned");
            CheckLocal(document, new DocxSetColumns(section, 2, 720, true), () => document.Columns(at).Count == 2, $"section {section} with a tracked change, two columns");
            TestReport.Check(document.BlockXml(block).Contains(Change), "the old section stays in its w:sectPrChange: " + document.BlockXml(block));
        }
        CheckLocal(document, new DocxSetNoteProperties(WordDocumentNoteKind.Footnote, "beneathText", "upperRoman", 3, WordDocumentNoteRestart.EachSection),
                   () => document.NoteProperties(WordDocumentNoteKind.Footnote).Start == 3, "note settings over tracked sections");
    }

    /// <summary>A body without a w:sectPr of its own, all of it or what follows the last section break: the last section gets one, the ones before are not touched.</summary>
    private static void RunMissingBodySection(string folder, WordIndexPolicy policy)
    {
        string bare = Path.Combine(folder, "no-section-v1.docx"), tail = Path.Combine(folder, "tail-section-v1.docx"), both = Path.Combine(folder, "control-sections-v1.docx");
        DocxNoteEditTest.WritePackage(bare, Lines(0, 1000), bodySectPr: false);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(bare, policy))
        {
            document.ScanAhead(int.MaxValue);
            CheckLocal(document, Turn(document.SectionOfBlock(3)), () => document.PageSetup(0).IsLandscape && document.Sections[0].PageWidthTwips == 15840, "no w:sectPr at all, turned");
            CheckLocal(document, new DocxSetColumns(0, 2, 720, false), () => document.Columns(0).Count == 2 && document.Sections[0].ColumnCount == 2, "then two columns");
        }
        string empty = Path.Combine(folder, "empty-section-v1.docx"), none = Path.Combine(folder, "no-blocks-v1.docx");
        foreach (string written in new[] { "<w:sectPr/>", "<w:sectPr />", "<w:sectPr w:rsidR=\"00A\" />" })
        {
            DocxNoteEditTest.WritePackage(empty, Lines(0, 400) + $"<w:p><w:pPr>{written}</w:pPr></w:p>" + Lines(401, 200), null, "");
            using DocxWindowedDocument document = DocxWindowedDocument.Open(empty, policy);
            document.ScanAhead(int.MaxValue);
            CheckLocal(document, Turn(0), () => document.PageSetup(0).IsLandscape, $"{written}, turned");
            CheckLocal(document, new DocxSetColumns(0, 2, 720, false), () => document.Columns(0).Count == 2, $"{written}, then two columns");
        }
        DocxNoteEditTest.WritePackage(none, "", bodySectPr: false);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(none, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.PageSetup(document.SectionOfBlock(0)) == DocxPageSetup.Default && document.Columns(document.SectionOfBlock(0)) == DocxColumns.Default, "a body with nothing in it: the defaults");
        }
        DocxNoteEditTest.WritePackage(tail, Lines(0, 400) + $"<w:p><w:pPr><w:sectPr>{Turnable}</w:sectPr></w:pPr></w:p>" + Lines(401, 400), bodySectPr: false);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(tail, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.SectionOfBlock(400) == 0 && document.SectionOfBlock(401) == 1 && document.SectionOfBlock(800) == 1 && document.PageSetup(1) == DocxPageSetup.Default,
                             "after the last section break, no w:sectPr: a section of its own, with the defaults");
            CheckLocal(document, Turn(1), () => document.Sections.Count == 2 && document.Sections[1] is { FirstBlockIndex: 401, PageWidthTwips: 15840 } && document.Sections[0].PageWidthTwips == 12240, "that section turned");
        }
        // (a small change costs a small change: only a command on a section lists them)
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(tail, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(3, new DocxParagraphSplit(0, 1));
            int listed = DocxRandomAccessIndex.SectionsListedForTest;
            foreach (int block in new[] { 5, document.BlockCount - 1 })
            {
                document.ApplyParagraphEdit(block, new DocxParagraphSplit(0, 1));
                document.Undo();
                document.Redo();
            }
            TestReport.Check(DocxRandomAccessIndex.SectionsListedForTest == listed, $"an Enter, its undo and redo, also in the last paragraph, do not list the sections ({DocxRandomAccessIndex.SectionsListedForTest - listed})");
        }
        // two section breaks inside one content control: the index holds the last one, and that one is read and written
        DocxNoteEditTest.WritePackage(both, Lines(0, 3) + $"<w:sdt><w:sdtContent><w:p><w:pPr><w:sectPr>{Turnable}<w:cols w:num=\"3\"/></w:sectPr></w:pPr></w:p><w:p><w:pPr><w:sectPr>{Turnable}</w:sectPr></w:pPr></w:p></w:sdtContent></w:sdt>" + Lines(4, 3), null, Turnable);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(both, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxSetColumns(0, 2, 720, false));
            TestReport.Check(document.Columns(0).Count == 2 && document.Sections[0].ColumnCount == 2 && document.BlockXml(3).Contains("<w:cols w:num=\"3\"/>") && document.LiveIndexMatchesFreshScan(out _),
                             "two section breaks in a content control: the one the view goes by changes: " + document.BlockXml(3));
        }
    }

    /// <summary>What the command does not change stays as the file has it, and is not refused: w:pgSz with its own spelling, sizes and margins no command would write.</summary>
    private static void RunKeptAsWritten(string folder, WordIndexPolicy policy)
    {
        DocxWindowedDocument Opened(string name, string sectPr)
        {
            string path = Path.Combine(folder, name);
            DocxNoteEditTest.WritePackage(path, Lines(0, 3), null, sectPr);
            DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
            document.ScanAhead(int.MaxValue);
            return document;
        }
        static string Section(DocxWindowedDocument document) => document.BlockXml(document.BlockCount - 1);
        static DocxSetPageSetup Same(DocxPageSetup p) => new(0, p.PageWidth, p.PageHeight, p.IsLandscape, p.Top, p.Right, p.Bottom, p.Left, p.Header, p.Footer, p.Gutter);
        const string Size = "<w:pgSz w:w=\"21cm\" w:h=\"16838\" w:orient=\"portrait\" w:code=\"9\" w14:x=\"1\"/>", Margins = "<w:pgMar w:top=\"1in\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
        using (DocxWindowedDocument document = Opened("kept-size-v1.docx", Size + Margins))
        {
            document.ApplyParagraphEdit(0, Same(document.PageSetup(0)) with { Left = 720, Right = 720 });
            TestReport.Check(Section(document).Contains(Size + "<w:pgMar w:top=\"1in\" w:right=\"720\" w:bottom=\"1440\" w:left=\"720\" "), "margins: w:pgSz and the margins not changed stay as written: " + Section(document));
            document.ApplyParagraphEdit(0, Same(document.PageSetup(0)) with { PageWidth = 16838, PageHeight = 11906, IsLandscape = true });
            TestReport.Check(Section(document).Contains("<w:pgSz w:w=\"16838\" w:h=\"11906\" w:orient=\"landscape\" w14:x=\"1\"/>") && Section(document).Contains("w:top=\"1in\""), "turned: the paper code goes, another's attribute stays: " + Section(document));
        }
        using (DocxWindowedDocument document = Opened("kept-odd-v1.docx", "<w:pgSz w:w=\"12240\" w:h=\"40000\"/>" + Margins.Replace("w:left=\"1440\"", "w:left=\"-200\"")))
        {
            document.ApplyParagraphEdit(0, Same(document.PageSetup(0)) with { Top = 720, Bottom = 720 });
            TestReport.Check(document.PageSetup(0) is { PageHeight: 40000, Left: -200, Top: 720 }, "a paper higher than Word writes and a negative margin do not stand in other margins' way: " + document.PageSetup(0));
            document.ApplyParagraphEdit(0, Same(document.PageSetup(0)) with { PageWidth = 40000, PageHeight = 12240, IsLandscape = true });
            TestReport.Check(document.PageSetup(0) is { PageWidth: 40000, PageHeight: 12240, IsLandscape: true, Left: -200 }, "nor in the way of turning it: " + document.PageSetup(0));
            document.ApplyParagraphEdit(0, Same(document.PageSetup(0)) with { PageWidth = 11907, PageHeight = 16839 });
            TestReport.Check(document.PageSetup(0) is { PageWidth: 11907, PageHeight: 16839, Left: -200 }, "nor of another paper: " + document.PageSetup(0));
        }
        using (DocxWindowedDocument document = Opened("kept-widths-v1.docx", "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + Margins.Replace("w:right=\"1440\"", "w:right=\"2880\"").Replace("w:left=\"1440\"", "w:left=\"2880\"")
                   + "<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"6000\" w:space=\"360\"/><w:col w:w=\"3000\"/></w:cols>"))
        {
            DocxColumns now = document.Columns(0);
            document.ApplyParagraphEdit(0, new DocxSetColumns(0, 2, now.Space, true, now.Widths));
            TestReport.Check(document.Columns(0) is { HasSeparator: true, Widths: [{ Width: 6000 }, { Width: 3000 }] }, "a line between columns wider than the text, their widths kept: " + document.Columns(0));
        }
        foreach (string file in new[] { "<w:cols w:num=\"3\" w:space=\"6000\"/>", "<w:cols w:num=\"60\" w:space=\"10\"/>",
                                        "<w:cols w:num=\"2\" w:space=\"40000\" w:equalWidth=\"0\"><w:col w:w=\"3000\" w:space=\"360\"/><w:col w:w=\"3000\" w:space=\"77\"/></w:cols>" })
            using (DocxWindowedDocument document = Opened("kept-columns-v1.docx", file))
            {
                DocxColumns now = document.Columns(0);
                document.ApplyParagraphEdit(0, new DocxSetColumns(0, now.Count, now.Space, true, now.Widths));
                TestReport.Check(Regex.Replace(Section(document), " w:sep=\"1\"", "") == $"<w:sectPr>{file}</w:sectPr>" && document.Columns(0).HasSeparator, "the line alone: one attribute more: " + Section(document));
                document.ApplyParagraphEdit(0, new DocxSetColumns(0, now.Count, now.Space, false, now.Widths));
                TestReport.Check(Section(document) == $"<w:sectPr>{file}</w:sectPr>", "and off again: " + Section(document));
            }
        using (DocxWindowedDocument document = Opened("kept-start-left-v1.docx", "<w:pgMar w:start=\"1300\" w:left=\"1400\" w:top=\"1000\"/>"))
        {
            document.ApplyParagraphEdit(0, Same(document.PageSetup(0)) with { Left = 720 });
            TestReport.Check(document.PageSetup(0) is { Left: 720, Top: 1000 } && Section(document).Contains("<w:pgMar w:start=\"1300\" w:left=\"720\" w:top=\"1000\" w:right=\"1440\" w:bottom=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>"),
                             "w:left is changed beside w:start, and the attributes left out are written: " + Section(document));
        }
    }

    /// <summary>settings.xml w:gutterAtTop: the gutter takes from the height, so margins and columns that fill the width are not cut or refused for it.</summary>
    private static void RunGutterAtTop(string folder, WordIndexPolicy policy)
    {
        string path = Path.Combine(folder, "gutter-top-v1.docx");
        DocxNoteEditTest.WritePackage(path, "<w:p><w:r><w:t>one</w:t></w:r></w:p>");
        using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            zip.GetEntry("word/settings.xml")!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("word/settings.xml").Open());
            writer.Write("<w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:gutterAtTop/></w:settings>");
        }
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy);
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(0, new DocxSetPageSetup(0, 12240, 15840, false, 1440, 5000, 1440, 5000, 720, 720, 3000));
        DocxPageSetup setup = document.PageSetup(0);
        TestReport.Check(document.IsGutterAtTop && setup.Left == 5000 && setup.Right == 5000 && document.Sections[0].TextWidthTwips == 2240, $"a gutter at the top leaves the side margins: {setup}");
        document.ApplyParagraphEdit(0, new DocxSetColumns(0, 2, 720, false, [new DocxColumn(760, 720), new DocxColumn(760, 0)]));
        TestReport.Check(document.Columns(0).Count == 2, "columns as wide as the text beside it: " + document.Columns(0));
    }

    /// <summary>
    /// `--page-setup-read file`: each section's page setup as this reader has it, one PAGESETUP line each (twips), for the CI to
    /// compare with what Word reports for the same file (docx-package-save.yml: a file Word itself saved, and one we saved).
    /// </summary>
    public static void Read(string path)
    {
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        for (int section = 0; section < document.Sections.Count; section++)
        {
            DocxPageSetup p = document.PageSetup(section);
            Console.WriteLine($"PAGESETUP {section + 1} {p.PageWidth} {p.PageHeight} {(p.IsLandscape ? 1 : 0)} {p.Top} {p.Right} {p.Bottom} {p.Left} {p.Header} {p.Footer} {p.Gutter} titlePg={(document.Sections[section].HasTitlePage ? 1 : 0)}");
        }
    }
}
