using System.IO.Compression;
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
            int? undoneAt = document.Undo();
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
                         letterNarrow with { IsLandscape = true }, letterNarrow with { Left = -1 },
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
    }
}
