using System.Diagnostics;
using System.Text;
using System.Text.Json;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// "A small change costs a small change": an ordinary action goes through what it changes and what is on screen, never the
/// document. The same content per 250 paragraphs in a document of 1,000 and one of 50,000 (headings, captions counted by SEQ,
/// a REF, one list over the whole document, footnotes, a table, sections, a header with a STYLEREF); every action at the
/// start, in the middle and at the end, its undo and redo too, and the screen read again after each. What the work went
/// through is counted (<see cref="DocxWorkCount"/>: bytes, lookups, list items - never times). A count GROWS when the big
/// document's is over the small one's x 1.5 and a fixed allowance, or when a letter goes over its own ceiling. What grows
/// today stands in edit-work-known.json with its row of the audit; that list only shrinks: a count that grows and is not in
/// it fails, and one in it that no longer grows fails until its line is taken out.
/// A new edit action, or a new list the page reads after an edit, adds its row here.
/// </summary>
public static class DocxEditWorkTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
    private const int Period = 250, Small = 1000, Big = 50000;
    private const int HeadingAt = 0, CaptionAt = 3, ReferenceAt = 5, ListAt = 20, ListItems = 60, TableAt = 100, NoteAt = 125, PlainAt = 201, SectionEndAt = 249;
    private static readonly string[] Places = ["start", "middle", "end"];

    /// <summary>A count, and what it may add in the big document beside small x 1.5: tree depth, a span more or less (256 KB each).</summary>
    private static readonly (string Name, long Allowance, long LetterCeiling, Func<long> Read)[] Counts =
    [
        ("wholeRescans", 0, 0, () => DocxWindowedDocument.WholeRescansForTest),
        ("listSpansFolded", 2, 1, () => DocxCompactBlockTable.ListSpansFoldedForTest),
        ("bytesScanned", 512 << 10, 128 << 10, () => DocxWorkCount.BytesScanned),
        ("bytesRead", 512 << 10, 512 << 10, () => DocxWorkCount.BytesRead),
        ("bytesAdded", 1024, 1024, () => DocxWorkCount.BytesAdded),
        ("lookups", 200, long.MaxValue, () => DocxWorkCount.Lookups),
        ("itemsListed", 16, long.MaxValue, () => DocxWorkCount.ItemsListed),
        ("piecesCopied", 16, 16, () => DocxWorkCount.PiecesCopied),
        ("storiesRendered", 2, 1, () => DocxWorkCount.StoriesRendered),
    ];

    private sealed record Known(string row, string action, string place, string count, string why);

    /// <param name="Block">Where in a period of 250 paragraphs the action is made.</param>
    /// <param name="IsLetter">One letter typed: the ceilings hold for it, whatever the document's size.</param>
    /// <param name="ScreenPlace">The place read after the action, when it is not where the action is made.</param>
    private sealed record EditAction(string Name, int Block, Action<DocxWindowedDocument, int> Make, bool IsLetter = false, bool HasUndo = true, bool IsMadeAtSpanEnd = false);

    private static void Edit(DocxWindowedDocument document, int block, DocxParagraphEdit edit)
    {
        if (!document.ApplyParagraphEdit(block, edit).Changed) throw new InvalidOperationException($"{edit.GetType().Name} at block {block} changed nothing.");
    }

    private static EditAction Letter(string name, int block, int offset = 3, bool isMadeAtSpanEnd = false) =>
        new(name, block, (d, b) => Edit(d, b, new DocxParagraphReplaceText(offset, 0, "x")), IsLetter: true, IsMadeAtSpanEnd: isMadeAtSpanEnd);

    private static readonly EditAction[] Actions =
    [
        Letter("letter", PlainAt),
        Letter("letterAtSpanEnd", PlainAt, isMadeAtSpanEnd: true),
        Letter("letterHeading", HeadingAt),
        Letter("letterCaption", CaptionAt),
        Letter("letterList", ListAt + 30),
        Letter("tableLetter", TableAt),
        new("noteLetter", NoteAt, (d, b) => Edit(d, b, new DocxParagraphEditNote(0, [new DocxNoteStep(0, new DocxParagraphReplaceRange(1, 0, 1, ["x"]))])), IsLetter: true),
        new("enter", PlainAt, (d, b) => Edit(d, b, new DocxParagraphSplit(0, 5))),
        new("enterList", ListAt + 30, (d, b) => Edit(d, b, new DocxParagraphSplit(0, 5))),
        new("join", PlainAt, (d, b) => Edit(d, b, new DocxParagraphJoinNext())),
        new("paste5", PlainAt, (d, b) => Edit(d, b, new DocxParagraphReplaceRange(4, b, 4, ["one", "two", "three", "four", "five"]))),
        new("cut5", PlainAt, (d, b) => Edit(d, b, new DocxParagraphReplaceRange(4, b + 4, 4, [""]))),
        new("deleteRange", PlainAt, (d, b) => Edit(d, b, new DocxParagraphReplaceRange(4, b, 9, [""]))),
        new("bold", PlainAt, (d, b) => Edit(d, b, new DocxParagraphFormatRange(2, b, 9, new DocxRunFormat(Bold: true)))),
        new("setStyle", PlainAt, (d, b) => Edit(d, b, new DocxParagraphSetStyle(b, "Quote"))),
        new("listOn", PlainAt, (d, b) => Edit(d, b, new DocxParagraphSetFormat(b, new DocxParagraphFormat { List = "decimal" }))),
        new("noteInsert", PlainAt, (d, b) => Edit(d, b, new DocxParagraphInsertNote(6))),
        new("noteDelete", NoteAt, (d, b) => Edit(d, b, new DocxParagraphDeleteNote(0))),
        new("sectionInsert", PlainAt, (d, b) => d.SpliceBlocksForTest(b, b, d.BlockXmlForTest(b) + SectionEnd("a section put in"))),
        new("sectionDelete", SectionEndAt, (d, b) => d.SpliceBlocksForTest(b, b, Plain("no section ends here", ""))),
        new("updateStyle", PlainAt, (d, b) => Edit(d, b, new DocxParagraphUpdateStyle(b, "Quote", 0, 5, Format: new DocxRunFormat(Italic: true)))),
        new("findNext", PlainAt, (d, b) => d.FindInParagraphs(b, 64, new DocxParagraphSearch("ordinary")), HasUndo: false),
    ];

    public static void Run()
    {
        TestReport.Step($"Docx: the work of an edit does not grow with the document ({Small} and {Big} paragraphs, counted)");
        bool verified = DocxWindowedDocument.VerifiesTreeBoundsForTest;
        DocxWindowedDocument.VerifiesTreeBoundsForTest = false;     // its own lookups are not the edit's
        var watch = Stopwatch.StartNew();
        try
        {
            var small = MeasureDocument(Small);
            var big = MeasureDocument(Big);
            MeasureReplay(small, 100);
            MeasureReplay(big, 1000);
            Judge(small, big);
        }
        finally
        {
            DocxWorkCount.IsOn = false;
            DocxWindowedDocument.VerifiesTreeBoundsForTest = verified;
        }
        Console.WriteLine($"   {watch.Elapsed.TotalSeconds:F1} s");
    }

    private static string KnownPath => Path.Combine(Path.GetDirectoryName(TestReport.OutputDirectory)!, "FastDocView.Tests", "edit-work-known.json");

    private static void Judge(Dictionary<(string Action, string Place), long[]> small, Dictionary<(string Action, string Place), long[]> big)
    {
        Known[] known = JsonSerializer.Deserialize<Known[]>(File.ReadAllText(KnownPath))!;
        var used = new HashSet<Known>();
        int unknown = 0, stale = 0, right = 0;
        var letters = new HashSet<string>(Actions.Where(a => a.IsLetter).Select(a => a.Name));
        foreach (var ((action, place), bigCounts) in big)
        {
            long[] smallCounts = small[(action, place)];
            for (int i = 0; i < Counts.Length; i++)
            {
                (string count, long allowance, long ceiling, _) = Counts[i];
                bool grows = bigCounts[i] > smallCounts[i] * 3 / 2 + allowance || (letters.Contains(action) && bigCounts[i] > ceiling);
                Known? line = known.FirstOrDefault(k => k.action == action && (k.place == place || k.place == "*") && k.count == count);
                if (line is not null) used.Add(line);
                if (!grows && line is null) { right++; continue; }
                string verdict = !grows ? "FIXED" : line is null ? "GROWS" : "KNOWN";
                if (verdict == "GROWS") unknown++;
                if (verdict == "FIXED") stale++;
                Console.WriteLine($"   WORK {action} {place} {count} small={smallCounts[i]} big={bigCounts[i]}{(line is null ? "" : $" [{line.row}]")} {verdict}");
            }
        }
        foreach (Known line in known.Where(k => !used.Contains(k)))
        {
            stale++;
            Console.WriteLine($"   WORK {line.action} {line.place} {line.count} [{line.row}] names nothing measured");
        }
        TestReport.Check(unknown == 0, $"no count grows with the document but the known ones ({unknown} new; {right} counts stay, {known.Length} known lines)");
        TestReport.Check(stale == 0, $"the known list holds only what still grows ({stale} lines to take out of {Path.GetFileName(KnownPath)})");
    }

    private static Dictionary<(string, string), long[]> MeasureDocument(int paragraphs)
    {
        var results = new Dictionary<(string, string), long[]>();
        string path = Path.Combine(TestReport.OutputDirectory, "edit-work", $"work-{paragraphs}-v1.docx");
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.Delete(path);
        Write(path, paragraphs);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        Edit(document, PlainAt, new DocxParagraphReplaceText(0, 0, "a"));      // the live body made
        TestReport.Check(document.BlockCount == paragraphs + 1, $"{paragraphs} paragraphs made: {document.BlockCount} blocks, {new FileInfo(path).Length >> 10} KB");
        foreach (string place in Places)
        {
            int period = place switch { "start" => 1, "middle" => paragraphs / Period / 2, _ => paragraphs / Period - 1 } * Period;
            foreach (EditAction action in Actions)
            {
                int block = period + action.Block;
                if (action.IsMadeAtSpanEnd) block = PlainBlockAtSpanEnd(document, block);
                Settle(document, block);
                results[(action.Name, place)] = Count(document, block, () => action.Make(document, block));
                if (!action.HasUndo) continue;
                string name = char.ToUpperInvariant(action.Name[0]) + action.Name.Substring(1);
                results[("undo" + name, place)] = Count(document, block, () => document.Undo());
                results[("redo" + name, place)] = Count(document, block, () => document.Redo());
                document.Undo();
            }
        }
        // Enter in the list at the start; nothing folded; then a letter at the end with what the page asks about its paragraph
        int listItem = Period + ListAt, far = paragraphs - Period + PlainAt;
        Settle(document, far);
        Edit(document, listItem, new DocxParagraphSplit(0, 5));
        results[("letterFarBelowListEnter", "end")] = Count(document, far + 1, () => Edit(document, far + 1, new DocxParagraphReplaceText(3, 0, "x")));
        document.Undo();
        document.Undo();
        Settle(document, far);
        Edit(document, listItem, new DocxParagraphSplit(0, 5));
        results[("findFarBelowListEnter", "end")] = Count(document, far + 1, () => document.FindInParagraphs(far + 1, 10, new DocxParagraphSearch("ordinary")));
        document.Undo();
        TestReport.Check(document.LiveIndexMatchesFreshScan(out string problem), $"{paragraphs} paragraphs: every action undone, the index is as a fresh scan finds it {problem}");
        return results;
    }

    /// <summary>A plain paragraph near the end of its scan span: the most a letter's span has to be read again.</summary>
    private static int PlainBlockAtSpanEnd(DocxWindowedDocument document, int block)
    {
        DocxRandomAccessIndex index = document.CurrentIndex;
        int anchor = Math.Min(index.AnchorIndexOf(block) + 1, index.AnchorCount - 1);
        for (int at = index.AnchorAt(anchor).FirstBlock - 20; ; at--)
            if (at % Period is > PlainAt and < SectionEndAt - 5 or > TableAt + 1 and < PlainAt && at % 10 != NoteAt % 10) return at;
    }

    private static void Settle(DocxWindowedDocument document, int block)
    {
        while (document.FoldListNumbering(50)) { }
        ReadScreen(document, block);
    }

    private static long[] Count(DocxWindowedDocument document, int block, Action act)
    {
        DocxWorkCount.Reset();
        DocxWorkCount.IsOn = true;
        long[] before = Counts.Select(c => c.Read()).ToArray();
        act();
        ReadScreen(document, block);
        DocxWorkCount.IsOn = false;
        return Counts.Select((c, i) => c.Read() - before[i]).ToArray();
    }

    /// <summary>What the page reads after an edit: the blocks on screen with their notes, and the page's header and footer.</summary>
    private static void ReadScreen(DocxWindowedDocument document, int block)
    {
        int first = Math.Max(0, Math.Min(block - 10, document.BlockCount - 30));
        document.RenderBlocks(first, 30);
        WordDocumentHeaderFooterSet stories = document.Sections.Last(section => section.FirstBlockIndex <= block).Headers;
        if (stories.HeaderDefault > 0) document.RenderHeaderFooter(stories.HeaderDefault);
        if (stories.FooterDefault > 0) document.RenderHeaderFooter(stories.FooterDefault);
    }

    /// <summary>The journal of a session that did not end, replayed: the work per edit does not grow with the edits before it.</summary>
    private static void MeasureReplay(Dictionary<(string, string), long[]> results, int records)
    {
        string folder = Path.Combine(TestReport.OutputDirectory, "edit-work"), journals = Path.Combine(folder, $"journals-{records}");
        string path = Path.Combine(folder, $"replay-{records}-v1.docx");
        if (Directory.Exists(journals)) Directory.Delete(journals, recursive: true);
        File.Delete(path);
        Write(path, Small);
        using (DocxWindowedDocument document = Open(path))
        {
            document.AttachJournal(journals);
            for (int i = 0; i < records; i++) Edit(document, PlainAt + i % 20, new DocxParagraphReplaceText(0, 0, "r"));
        }
        using DocxWindowedDocument again = Open(path);
        DocxWorkCount.Reset();
        DocxWorkCount.IsOn = true;
        long[] before = Counts.Select(c => c.Read()).ToArray();
        DocxEditJournalState state = again.AttachJournal(journals);
        DocxWorkCount.IsOn = false;
        TestReport.Check(state == DocxEditJournalState.Recoverable && again.EditSteps(records + 1).Undo.Length == records, $"a journal of {records} edits replayed");
        results[("journalReplayPerEdit", "start")] = Counts.Select((c, i) => (c.Read() - before[i]) / records).ToArray();

        static DocxWindowedDocument Open(string path)
        {
            DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(int.MaxValue);
            return document;
        }
    }

    // ── the documents ──

    private static string Plain(string text, string inside) =>
        $"<w:p><w:r><w:t xml:space=\"preserve\">{text} with some ordinary words, enough of them to fill a line and a half of the page as a paragraph of a book does, and a few more after that.</w:t></w:r>{inside}</w:p>";

    private static string Styled(string style, string text) => $"<w:p><w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr>{text}</w:p>";

    private static string Run(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static string Field(string code, string result) =>
        $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>{result}</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static string SectionEnd(string text) => $"<w:p><w:pPr><w:sectPr><w:type w:val=\"nextPage\"/><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:pPr>{Run(text)}</w:p>";

    private static void Write(string path, int paragraphs)
    {
        using var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create);
        void Entry(string name, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + text);
        }
        const string Main = "application/vnd.openxmlformats-officedocument.wordprocessingml.", Relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        string[] parts = ["styles", "numbering", "footnotes", "header1", "footer1"];
        static string TypeOf(string part) => part.TrimEnd('1');
        Entry("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + $"<Override PartName=\"/word/document.xml\" ContentType=\"{Main}document.main+xml\"/>" + string.Concat(parts.Select(p => $"<Override PartName=\"/word/{p}.xml\" ContentType=\"{Main}{TypeOf(p)}+xml\"/>")) + "</Types>");
        Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Relation}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + string.Concat(parts.Select(p => $"<Relationship Id=\"{p}\" Type=\"{Relation}{TypeOf(p)}\" Target=\"{p}.xml\"/>")) + "</Relationships>");
        static string Style(string id, string name, string rest = "") => $"<w:style w:type=\"paragraph\" w:styleId=\"{id}\"><w:name w:val=\"{name}\"/><w:basedOn w:val=\"Normal\"/>{rest}</w:style>";
        Entry("word/styles.xml", $"<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + Style("Heading1", "heading 1", "<w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr>") + Style("Caption", "caption") + Style("Quote", "Quote") + Style("Unused", "Used Nowhere") + "</w:styles>");
        Entry("word/numbering.xml", $"<w:numbering {W}><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
        Entry("word/header1.xml", $"<w:hdr {W}><w:p>{Field("STYLEREF \"Used Nowhere\"", "chapter")}</w:p></w:hdr>");
        Entry("word/footer1.xml", $"<w:ftr {W}><w:p>{Field("PAGE", "1")}</w:p></w:ftr>");
        const string Stories = "<w:headerReference w:type=\"default\" r:id=\"header1\"/><w:footerReference w:type=\"default\" r:id=\"footer1\"/>";
        var body = new StringBuilder($"<w:document {W}><w:body>");
        var notes = new StringBuilder($"<w:footnotes {W}>");
        int note = 2, bookmark = 0;
        for (int i = 0; i < paragraphs; i++)
        {
            int at = i % Period;
            if (at == HeadingAt) body.Append(Styled("Heading1", Run($"Heading {i}")));
            else if (at == CaptionAt)
                body.Append(Styled("Caption", $"<w:bookmarkStart w:id=\"{bookmark}\" w:name=\"figure{i}\"/>{Run("Figure ")}{Field("SEQ Figure", $"{bookmark + 1}")}<w:bookmarkEnd w:id=\"{bookmark++}\"/>"));
            else if (at == ReferenceAt) body.Append($"<w:p>{Run("As shown in ")}{Field($"REF figure{i - ReferenceAt + CaptionAt}", "Figure")}</w:p>");
            else if (at is >= ListAt and < ListAt + ListItems)
                body.Append($"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>{Run($"Item {i} with some ordinary words to fill the line")}</w:p>");
            else if (at == TableAt)
            {
                body.Append("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>");
                for (int row = 0; row < 10; row++)
                    body.Append("<w:tr>").Append(string.Concat(Enumerable.Range(0, 3).Select(cell => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr><w:p>{Run($"cell {row} {cell} of the table")}</w:p></w:tc>"))).Append("</w:tr>");
                body.Append("</w:tbl>");
            }
            else if (at == SectionEndAt)
                body.Append(i == SectionEndAt ? SectionEnd("section end").Replace("<w:type ", Stories + "<w:type ") : SectionEnd("section end"));
            else if (at % 10 == NoteAt % 10)
            {
                body.Append(Plain($"Paragraph {i}", $"<w:r><w:footnoteReference w:id=\"{note}\"/></w:r>"));
                notes.Append($"<w:footnote w:id=\"{note++}\"><w:p><w:r><w:footnoteRef/></w:r>{Run($" note of paragraph {i}")}</w:p></w:footnote>");
            }
            else body.Append(Plain($"Paragraph {i}", ""));
        }
        body.Append("<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:body></w:document>");
        Entry("word/document.xml", body.ToString());
        Entry("word/footnotes.xml", notes.Append("</w:footnotes>").ToString());
    }
}
