using System.IO.Compression;
using System.Xml.Linq;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// Word's Layout tab Columns (<see cref="DocxSetColumns"/>): the chosen section's w:sectPr gets the new w:cols in CT_SectPr's order,
/// the sections' layout follows without a whole rescan, one undo step, undo / redo, the journal replay, the save (reopened with the
/// new columns, valid against the schemas), columns of their own widths as Word writes them, and the refusals.
/// </summary>
public static class DocxColumnsEditTest
{
    public static void Run()
    {
        Console.WriteLine("== columns edits (one, two, three, left, right, the Columns dialog)");
        string folder = Path.Combine(TestReport.OutputDirectory, "columns-edit");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "columns-v1.docx"), journals = Path.Combine(folder, "journals");
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        var policy = new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory };
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        // section 1 ends at block 19 (w:pgNumType before w:cols, w:titlePg after it); section 2 is the body's (w:pgSz / w:pgMar, no w:cols)
        var body = new System.Text.StringBuilder();
        for (int i = 0; i < 40; i++)
            body.Append(i == 19 ? "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/><w:pgNumType w:start=\"3\"/><w:cols w:space=\"708\"/><w:titlePg/></w:sectPr></w:pPr><w:r><w:t>end of one</w:t></w:r></w:p>"
                                : $"<w:p><w:r><w:t xml:space=\"preserve\">line {i}</w:t></w:r></w:p>");
        DocxNoteEditTest.WritePackage(path, body.ToString(), null, "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/><w:docGrid w:linePitch=\"360\"/>");
        var two = new DocxSetColumns(0, 2, 720, false);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            TestReport.Check(document.Columns(0) == new DocxColumns(1, 708, false, null) && document.Columns(1) == DocxColumns.Default,
                             "read: one column 708 apart, and Word's default for a w:sectPr without w:cols: " + document.Columns(0) + " / " + document.Columns(1));
            int rescans = DocxWindowedDocument.WholeRescansForTest;
            int stepsBefore = document.EditSteps(100).Undo.Length;
            document.ApplyParagraphEdit(0, two);
            var (undo, _) = document.EditSteps(100);
            TestReport.Check(undo.Length == stepsBefore + 1 && undo[0].Kind == DocxEditStepKind.Columns, "one undo step named Columns: " + string.Join(",", undo.Select(step => step.Kind)));
            string first = document.BlockXml(19);
            TestReport.Check(first.Contains("<w:pgNumType w:start=\"3\"/><w:cols w:num=\"2\" w:space=\"720\"/><w:titlePg/>"),
                             "section 1: w:cols replaced in place, after w:pgNumType and before w:titlePg: " + first);
            TestReport.Check(document.Sections[0].ColumnCount == 2 && document.Sections[0].ColumnSpacingTwips == 720 && document.Columns(1) == DocxColumns.Default,
                             "the layout follows (2 columns 720 apart), the other section is not touched");
            // Three with a line between, on the body's section: w:cols put after w:pgMar, before w:docGrid
            document.ApplyParagraphEdit(0, new DocxSetColumns(1, 3, 720, true));
            string last = document.BlockXml(document.BlockCount - 1);
            TestReport.Check(last.Contains("w:gutter=\"0\"/><w:cols w:num=\"3\" w:space=\"720\" w:sep=\"1\"/><w:docGrid"), "section 2: three columns with a line, before w:docGrid: " + last);
            WordDocumentSection lastSection = document.Sections[document.Sections.Count - 1];
            TestReport.Check(lastSection.ColumnCount == 3 && lastSection.HasColumnSeparator, "the layout follows: three columns with a line");
            // Left (Word's preset: a narrow column on the left): columns of their own widths
            var left = new DocxSetColumns(1, 2, 720, false, [new DocxColumn(2880, 720), new DocxColumn(5760, 0)]);
            document.ApplyParagraphEdit(0, left);
            last = document.BlockXml(document.BlockCount - 1);
            TestReport.Check(last.Contains("<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"2880\" w:space=\"720\"/><w:col w:w=\"5760\"/></w:cols>"),
                             "Left: w:equalWidth=\"0\" with a w:col each, no w:space on w:cols nor on the last w:col (FormatColumns_Impl): " + last);
            TestReport.Check(document.Columns(1) == new DocxColumns(2, 720, false, [new DocxColumn(2880, 720), new DocxColumn(5760, 0)]), "read back: " + document.Columns(1));
            TestReport.Check(document.Sections[document.Sections.Count - 1].ColumnCount == 2, "the layout follows: two columns");
            int? undoneAt = document.Undo(out DocxUndoneChange? undone);
            int end = document.BlockCount - 1;
            TestReport.Check(undone is { Blocks: [{ IsWhole: false, RenumbersFrom: null, ChangedBlocks: [var from, var to] } told] } && (told.First, told.OldLast, told.NewLast, from, to) == (end, end, end, end, end),
                             $"the undo tells the w:sectPr block alone, not the document: {undone?.Blocks[0]}");
            TestReport.Check(undone.Caret is null && undone.SelectedFrom is null, $"the caret stays where it is: {undone.Caret}");
            TestReport.Check(undoneAt == document.BlockCount - 1 && document.LastUndoRedoKind == DocxEditStepKind.Columns && document.Columns(1).Count == 3,
                             $"undo: three columns again, the w:sectPr block and the Columns step named: {undoneAt} {document.LastUndoRedoKind}");
            document.Redo();
            TestReport.Check(document.Columns(1).Widths is { Length: 2 } && document.LastUndoRedoKind == DocxEditStepKind.Columns, "redo: Left again");
            int steps = document.EditSteps(100).Undo.Length;
            document.ApplyParagraphEdit(0, left);
            TestReport.Check(document.EditSteps(100).Undo.Length == steps, "the same columns again change nothing: no undo step");
            // One: Word keeps the spacing and the line
            document.ApplyParagraphEdit(0, new DocxSetColumns(0, 1, 720, true));
            TestReport.Check(document.BlockXml(19).Contains("<w:pgNumType w:start=\"3\"/><w:cols w:space=\"720\" w:sep=\"1\"/><w:titlePg/>") && document.Sections[0].ColumnCount == 1 && !document.Sections[0].HasColumnSeparator && document.Columns(0) is { Count: 1, HasSeparator: true },
                             "One: the line stays in the file, as in Word, and is not laid out: " + document.BlockXml(19));
            document.Undo();
            TestReport.Check(document.LiveIndexMatchesFreshScan(out string problem), "the index after the edits equals a fresh scan: " + problem);
            TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans, $"columns edits, undo and redo: no whole rescan ({DocxWindowedDocument.WholeRescansForTest - rescans})");
            int blocks = document.BlockCount;
            foreach (DocxSetColumns bad in new[]
                     {
                         two with { Section = 2 }, two with { Count = 0 }, two with { Count = DocxSetColumns.MaxColumns + 1 }, two with { Space = -1 },
                         two with { Count = 40, Space = 720 }, two with { Widths = [new DocxColumn(2880, 720)] }, two with { Widths = [new DocxColumn(10, 720), new DocxColumn(5000, 0)] },
                         two with { Widths = [new DocxColumn(6000, 720), new DocxColumn(6000, 0)] },
                         two with { Widths = [] }, two with { Count = 1, Widths = [new DocxColumn(2880, 720)] },
                     })
            {
                bool refused = false;
                try { document.ApplyParagraphEdit(0, bad); } catch (DocxEditRefusedException) { refused = true; }
                TestReport.Check(refused && document.BlockCount == blocks && document.Columns(0).Count == 2, "refused, nothing changed: " + bad.Count + " " + bad.Space + " " + (bad.Widths?.Length ?? -1));
            }
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.AttachJournal(journals) == DocxEditJournalState.Recoverable && document.Columns(0).Count == 2 && document.Columns(1).Widths is { Length: 2 }
                             && document.Sections[0].ColumnCount == 2, "the journal replays the columns edits");
            document.SaveEdits();
        }
        using (ZipArchive zip = ZipFile.OpenRead(path))
        {
            XElement sectPr = XDocument.Load(zip.GetEntry("word/document.xml")!.Open()).Root!.Element(w + "body")!.Element(w + "sectPr")!;
            TestReport.Check(string.Join(",", sectPr.Elements().Select(e => e.Name.LocalName)) == "pgSz,pgMar,cols,docGrid" && sectPr.Element(w + "cols")!.Elements(w + "col").Count() == 2,
                             "saved: the body's w:sectPr in schema order with the new columns: " + sectPr);
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(path, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.Sections[0].ColumnCount == 2 && document.Sections[document.Sections.Count - 1].ColumnCount == 2 && document.Columns(1).Widths![0].Width == 2880,
                             "reopened: both sections with their columns");
        }
        // a body without any w:sectPr gets one in the same splice - one undo step, taken back whole
        string barePath = Path.Combine(folder, "columns-bare-v1.docx"), bareJournals = Path.Combine(folder, "journals-bare");
        if (Directory.Exists(bareJournals)) Directory.Delete(bareJournals, true);
        DocxNoteEditTest.WritePackage(barePath, "<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>", bodySectPr: false);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(barePath, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(bareJournals);
            int steps = document.EditSteps(100).Undo.Length;
            document.ApplyParagraphEdit(0, two);
            TestReport.Check(document.EditSteps(100).Undo.Length == steps + 1 && document.Columns(0).Count == 2 && document.Sections[0].ColumnCount == 2,
                             "no w:sectPr: the body's w:sectPr written with w:cols, one undo step, the layout follows");
            document.Undo();
            TestReport.Check(document.Columns(0) == DocxColumns.Default && document.Sections[0].ColumnCount == 1, "its undo takes the w:sectPr back whole");
        }
        // what Word writes for columns of their own widths, a line between and w:equalWidth spelled out: read and kept as written when another
        // section is edited
        string wordLike = Path.Combine(folder, "columns-word-like-v1.docx");
        const string wordCols = "<w:cols w:num=\"3\" w:sep=\"1\" w:space=\"720\" w:equalWidth=\"0\"><w:col w:w=\"2000\" w:space=\"500\"/><w:col w:w=\"3000\" w:space=\"360\"/><w:col w:w=\"3500\"/></w:cols>";
        DocxNoteEditTest.WritePackage(wordLike, "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>"
                                                + wordCols + "</w:sectPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(wordLike, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.Columns(0) == new DocxColumns(3, 720, true, [new DocxColumn(2000, 500), new DocxColumn(3000, 360), new DocxColumn(3500, 0)])
                             && document.Sections[0].ColumnCount == 3 && document.Sections[0].HasColumnSeparator, "Word's columns of their own widths read: " + document.Columns(0));
            document.ApplyParagraphEdit(0, two with { Section = 1 });
            TestReport.Check(document.BlockXml(0).Contains(wordCols), "the other section's w:cols kept as Word wrote it");
        }
        // what is not modelled in w:cols is kept when the columns change (dogma 10): another namespace's attribute and child
        string extra = Path.Combine(folder, "columns-extra-v1.docx");
        DocxNoteEditTest.WritePackage(extra, "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>"
                                         + "<w:cols w:num=\"2\" w:space=\"500\" xmlns:x=\"urn:example\" x:keep=\"1\"><x:other/><w:col w:w=\"4000\"/></w:cols></w:sectPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p>"
                                         + "<w:p><w:r><w:t>two</w:t></w:r></w:p>");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(extra, policy))
        {
            document.ScanAhead(int.MaxValue);
            // one w:col, w:equalWidth off: one column, as LibreOffice's DomainMapper reads it (w:num ignored)
            TestReport.Check(document.Columns(0) == new DocxColumns(1, 500, false, null), "one w:col read as one column: " + document.Columns(0));
            document.ApplyParagraphEdit(0, new DocxSetColumns(0, 3, 360, true));
            string xml = document.BlockXml(0);
            TestReport.Check(xml.Contains("<w:cols w:num=\"3\" w:space=\"360\" w:sep=\"1\" xmlns:x=\"urn:example\" x:keep=\"1\"><x:other/></w:cols>"),
                             "the unknown attribute and child kept, the old w:col dropped: " + xml);
        }
        // an mc:AlternateContent holding w:col (another set of widths): replaced by the new columns, not kept beside them
        string alternate = Path.Combine(folder, "columns-alternate-v1.docx");
        DocxNoteEditTest.WritePackage(alternate, "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>"
                                             + "<w:cols w:num=\"2\" w:equalWidth=\"0\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:AlternateContent xmlns:ww=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><mc:Choice Requires=\"w14\"><ww:col ww:w=\"3000\" ww:space=\"720\"/><ww:col ww:w=\"5640\"/></mc:Choice><mc:Fallback/></mc:AlternateContent></w:cols></w:sectPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p>"
                                             + "<w:p><w:r><w:t>two</w:t></w:r></w:p>");
        string alternateJournals = Path.Combine(folder, "alternate-journals");
        if (Directory.Exists(alternateJournals)) Directory.Delete(alternateJournals, true);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(alternate, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(alternateJournals);
            document.ApplyParagraphEdit(0, new DocxSetColumns(0, 3, 360, false));
            string xml = document.BlockXml(0);
            TestReport.Check(xml.Contains("<w:cols w:num=\"3\" w:space=\"360\" xmlns:mc=") && !xml.Contains("AlternateContent") && !xml.Contains(":col "),
                             "an mc:AlternateContent with w:col (another prefix, same namespace) dropped for the new columns, w:num 3: " + xml);
            document.SaveEdits();
        }
        // w:col by namespace in each element's own scope: an unprefixed col in WordprocessingML's default namespace is a w:col (replaced);
        // one in another default namespace is not (kept); the same prefix bound to another namespace in one sibling and to
        // WordprocessingML in the next is resolved per sibling (a regex over the whole block took the last binding for both)
        const string wordUri = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        string scoped = Path.Combine(folder, "columns-scoped-v1.docx");
        DocxNoteEditTest.WritePackage(scoped, "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>"
                                          + "<w:cols w:num=\"2\" w:equalWidth=\"0\" xmlns:x=\"urn:example\">"
                                          + "<x:a xmlns:ww=\"urn:other\"><ww:col ww:w=\"1\"/></x:a>"
                                          + $"<x:b xmlns:ww=\"{wordUri}\"><ww:col ww:w=\"3000\"/></x:b>"
                                          + "<x:c><other xmlns=\"urn:example\"><col w=\"2\"/></other></x:c>"
                                          + $"<x:d><col xmlns=\"{wordUri}\" w=\"5640\"/></x:d>"
                                          + $"<x:e xmlns:ww=\"urn:other\" x:note=\" xmlns:ww='{wordUri}'\"><ww:col ww:w=\"3\"/></x:e>"
                                          + "</w:cols></w:sectPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p>"
                                          + "<w:p><w:r><w:t>two</w:t></w:r></w:p>");
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(scoped, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(0, new DocxSetColumns(0, 3, 720, false));
            string xml = document.BlockXml(0);
            TestReport.Check(xml.Contains("<x:a xmlns:ww=\"urn:other\"><ww:col ww:w=\"1\"/></x:a>") && !xml.Contains("<x:b"),
                             "a prefix bound per sibling: the other namespace's col kept, the WordprocessingML one replaced: " + xml);
            TestReport.Check(xml.Contains("<x:c><other xmlns=\"urn:example\"><col w=\"2\"/></other></x:c>") && !xml.Contains("<x:d"),
                             "unprefixed col: in another default namespace kept, in WordprocessingML's default namespace replaced: " + xml);
            TestReport.Check(xml.Contains("<ww:col ww:w=\"3\"/></x:e>"), "a declaration's text inside an attribute value is not a declaration: the col kept: " + xml);
        }
        // for Word to read back (docx-package-save.yml): the rewritten w:cols
        string alternateForWord = Path.Combine(TestReport.OutputDirectory, "package-save", "columns-alternate-v1.docx");
        Directory.CreateDirectory(Path.GetDirectoryName(alternateForWord)!);
        File.Copy(alternate, alternateForWord, true);
        using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(alternateForWord, false))
        {
            var errors = new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019)
                .Validate(package).Where(error => error.Part?.Uri.ToString() == "/word/document.xml").ToList();
            TestReport.Check(errors.Count == 0, "columns-alternate-v1.docx: word/document.xml valid against the schemas"
                + string.Concat(errors.Take(5).Select(error => $" | {error.Path?.XPath}: {error.Description}")));
        }
        // for Word and LibreOffice to read back (docx-package-save.yml): section 1 two columns with a line, section 2 Left as above
        string forWord = Path.Combine(TestReport.OutputDirectory, "package-save", "columns-v1.docx");
        Directory.CreateDirectory(Path.GetDirectoryName(forWord)!);
        File.Copy(path, forWord, true);
        if (Directory.Exists(journals)) Directory.Delete(journals, true);
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(forWord, policy))
        {
            document.ScanAhead(int.MaxValue);
            document.AttachJournal(journals);
            document.ApplyParagraphEdit(0, new DocxSetColumns(0, 2, 360, true));
            document.SaveEdits();
        }
        using (DocxWindowedDocument document = DocxWindowedDocument.Open(forWord, policy))
        {
            document.ScanAhead(int.MaxValue);
            TestReport.Check(document.Columns(0) == new DocxColumns(2, 360, true, null) && document.Columns(1).Widths is { Length: 2 },
                             "package-save/columns-v1.docx: section 1 two columns 360 apart with a line, section 2 Left: " + document.Columns(0) + " / " + document.Columns(1));
        }
        using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(forWord, false))
        {
            var errors = new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019)
                .Validate(package).Where(error => error.Part?.Uri.ToString() == "/word/document.xml").ToList();
            TestReport.Check(errors.Count == 0, "columns-v1.docx: word/document.xml valid against the schemas"
                + string.Concat(errors.Take(5).Select(error => $" | {error.Path?.XPath}: {error.Description}")));
        }
    }

    /// <summary>
    /// `--columns-read file`: each section's columns as this reader has them, one COLUMNS line each (twips), for the CI to compare with
    /// what Word reports for the same file (docx-package-save.yml): count, spacing (Word's TextColumns.Spacing: the first column's space
    /// for columns of their own widths), line, evenly spaced, then the widths.
    /// </summary>
    public static void Read(string path)
    {
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        for (int section = 0; section < document.Sections.Count; section++)
        {
            DocxColumns c = document.Columns(section);
            string widths = c.Widths is null ? "" : " " + string.Join(" ", c.Widths.Select(column => column.Width));
            int spacing = c.Widths is null ? c.Space : c.Widths[0].Space;
            Console.WriteLine($"COLUMNS {section + 1} {c.Count} {(c.Count > 1 ? spacing : 0)} {(c.HasSeparator ? 1 : 0)} {(c.Widths is null ? 1 : 0)}{widths}");
        }
    }
}
