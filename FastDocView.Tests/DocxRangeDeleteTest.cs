using System.IO.Compression;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// A delete over many paragraphs: what stays of those between its ends (marks, no emptied runs), that they are not edited one by one, that the index
/// follows without a scan and its records come back with the undo - and, over random deletes, list edits, undos and redos, that the index is what a
/// fresh scan of the body finds.
/// </summary>
public static class DocxRangeDeleteTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private static readonly WordIndexPolicy InMemory = new() { ForcedMode = WordIndexMode.InMemory };

    public static void Run(int edits = 400, int seed = 20261224)
    {
        TestReport.Step("Docx delete over many paragraphs");
        string folder = Path.Combine(TestReport.OutputDirectory, "range-delete");
        Directory.CreateDirectory(folder);
        WhatStays(folder);
        LikeOneByOne();
        PlaceNamed();
        LongParagraphs(folder);
        AfterEmptyParagraph(folder);
        BetweenTheEnds(folder);
        Local(folder);
        LetGo(folder);
        Random(folder, edits, seed);
    }

    private static DocxWindowedDocument Open(string folder, string name, string body, string? styles = null)
    {
        string path = Path.Combine(folder, name);
        File.Delete(path);
        using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            void Entry(string entry, string text)
            {
                using var writer = new StreamWriter(zip.CreateEntry(entry).Open(), new System.Text.UTF8Encoding(false));
                writer.Write(text);
            }
            const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            Entry("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Office}/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Entry("word/document.xml", $"<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
            if (styles is not null)
            {
                Entry("word/_rels/document.xml.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Office}/styles\" Target=\"styles.xml\"/></Relationships>");
                Entry("word/styles.xml", $"<w:styles {W}>{styles}</w:styles>");
            }
        }
        DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
        document.ScanAhead(int.MaxValue);
        return document;
    }

    private static string Deleted(DocxWindowedDocument document, int block, int offset, int endBlock, int endOffset)
    {
        document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(offset, endBlock, endOffset, [""]));
        return document.BlockXmlForTest(block);
    }

    private static string P(string content) => $"<w:p><w:pPr><w:jc w:val=\"both\"/></w:pPr>{content}</w:p>";
    private static string R(string text) => $"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    /// <summary>The marks of the paragraphs between stay in order, their runs and properties go with them (LibreOffice, SwUndoDelete: the nodes between are moved out whole).</summary>
    private static void WhatStays(string folder)
    {
        string between = P("<w:proofErr w:type=\"spellStart\"/>" + R("one ") + "<w:r><w:tab/><w:t>two</w:t><w:br/></w:r><w:proofErr w:type=\"spellEnd\"/>")
                         + P("<w:bookmarkStart w:id=\"1\" w:name=\"a&gt;b\"/>" + R("three") + "<w:commentRangeStart w:id=\"2\"/>") + "<w:p/>"
                         + P(R("four") + "<w:commentRangeEnd w:id=\"2\"/><w:permStart w:id=\"3\" w:edGrp=\"everyone\"/>") + P("<w:permEnd w:id=\"3\"/><w:bookmarkEnd w:id=\"1\"/>" + R("five"));
        long edited = DocxTakenOutParagraphs.EditedForTest;
        using DocxWindowedDocument document = Open(folder, "stays.docx", P(R("first")) + between + P(R("last")) + P(R("after")));
        string joined = Deleted(document, 0, 2, 6, 2);
        const string Marks = "<w:bookmarkStart w:id=\"1\" w:name=\"a&gt;b\"/><w:commentRangeStart w:id=\"2\"/><w:commentRangeEnd w:id=\"2\"/><w:permStart w:id=\"3\" w:edGrp=\"everyone\"/><w:permEnd w:id=\"3\"/><w:bookmarkEnd w:id=\"1\"/>";
        TestReport.Check(joined == P(R("fi") + Marks + R("st")), $"the marks between stay, no emptied run nor spelling mark does: {joined}");
        TestReport.Check(DocxTakenOutParagraphs.EditedForTest == edited, $"none of the paragraphs between is edited ({DocxTakenOutParagraphs.EditedForTest - edited})");
        document.Undo();
        TestReport.Check(document.BlockCount == 9 && document.BlockXmlForTest(2).Contains("three", StringComparison.Ordinal), "undone");

        // one holding more than runs and marks is read and edited on its own, in its place among the marks
        edited = DocxTakenOutParagraphs.EditedForTest;
        using DocxWindowedDocument picture = Open(folder, "stays-picture.docx", P(R("first")) + P("<w:bookmarkStart w:id=\"1\" w:name=\"a\"/>") + P(R("x") + "<w:r><w:sym w:font=\"Symbol\" w:char=\"F0B7\"/></w:r>") + P(R("y") + "<w:bookmarkEnd w:id=\"1\"/>") + P(R("last")));
        joined = Deleted(picture, 0, 2, 4, 2);
        TestReport.Check(joined == P(R("fi") + "<w:bookmarkStart w:id=\"1\" w:name=\"a\"/><w:r><w:sym w:font=\"Symbol\" w:char=\"F0B7\"/></w:r><w:bookmarkEnd w:id=\"1\"/>" + R("st")) && DocxTakenOutParagraphs.EditedForTest == edited + 1,
                         $"a paragraph with a symbol is edited alone, in its place ({DocxTakenOutParagraphs.EditedForTest - edited}): {joined}");
    }

    /// <summary>Every paragraph the pass over the bytes takes leaves what editing it leaves; the others it hands over.</summary>
    private static void LikeOneByOne()
    {
        (string Content, bool Passed)[] cases =
        [
            ("", true), ("<w:r/>", true), ("<w:r></w:r>", true), ("<w:r w:rsidR=\"a>b\"><w:t/></w:r>", true), ("<w:r><w:t xml:space='preserve'> a </w:t></w:r>", true),
            ("<w:bookmarkStart w:name='a>b\"c' w:id=\"1\" /><w:bookmarkEnd w:id=\"1\"/>", true), ("<w:r><w:rPr/><w:lastRenderedPageBreak/><w:t>a</w:t><w:cr/></w:r>", true),
            ("<w:r><w:rPr><w:b/><w:rPrChange w:id=\"5\" w:author=\"A\"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>c</w:t></w:r>", false),
            ("<w:bookmarkStart w:id=\"1\" w:name=\"x\"></w:bookmarkStart>", false), ("<w:r><w:footnoteReference w:id=\"2\"/></w:r>", true),
            ("<w:r><w:t>a</w:t><w:footnoteReference w:id=\"2\"/></w:r>", false), ("<w:r><w:noBreakHyphen/></w:r>", false), ("<w:r><!-- </w:r> --><w:t>z</w:t></w:r>", false),
            ("<w:ins w:id=\"6\" w:author=\"A\"><w:r><w:t>i</w:t></w:r></w:ins>", false), ("<w:hyperlink w:anchor=\"t\"><w:r><w:t>l</w:t></w:r></w:hyperlink>", false),
        ];
        foreach (var (content, isPassed) in cases)
            foreach (string properties in new[] { "", "<w:pPr/>", "<w:pPr><w:pStyle w:val=\"x\"/><w:rPr><w:b/></w:rPr></w:pPr>" })
            {
                string xml = $"<w:p w:rsidR=\"1\">{properties}{content}</w:p>";
                byte[] bytes = System.Text.Encoding.UTF8.GetBytes(xml);
                var pass = new DocxTakenOutParagraphs();
                int length = pass.Pass(bytes);
                string left = string.Concat(pass.WhatStays()), edited = DocxTakenOutParagraphs.WhatStays(xml);
                bool isCutKnown = Enumerable.Range(0, bytes.Length).All(count => new DocxTakenOutParagraphs().Pass(bytes.AsSpan(0, count)) is DocxTakenOutParagraphs.IsCut or DocxTakenOutParagraphs.IsOther
                                                                                 && (!isPassed || new DocxTakenOutParagraphs().Pass(bytes.AsSpan(0, count)) == DocxTakenOutParagraphs.IsCut));
                TestReport.Check((isPassed ? length == bytes.Length && left == edited : length < 0 && left == "") && isCutKnown, $"passed {length}, '{left}' / edited '{edited}', cut anywhere told: {isCutKnown}: {xml}");
            }
        TestReport.Check(new DocxTakenOutParagraphs().Pass(System.Text.Encoding.UTF8.GetBytes("<w:p><w:pPr><w:sectPr/></w:pPr></w:p>")) == DocxTakenOutParagraphs.IsOther, "a section break is not passed over");
    }

    /// <summary>A place past the last paragraph's text names that paragraph, whatever lies between.</summary>
    private static void PlaceNamed()
    {
        int named = -1;
        try { DocxParagraphEditor.ReplaceRange([P(R("a")), P(R("b")), P(R("c")), P(R("d"))], 0, 9, [""]); }
        catch (DocxPlaceOutsideParagraphException outside) { named = outside.Paragraph; }
        TestReport.Check(named == 3, $"a place past the last of four paragraphs is told as the fourth's ({named})");
    }

    /// <summary>Paragraphs cut by the window the range is read in, and one larger than it.</summary>
    private static void LongParagraphs(string folder)
    {
        var body = new System.Text.StringBuilder(P(R("first")));
        var marks = new System.Text.StringBuilder();
        for (int i = 0; i < 60; i++)
        {
            string mark = $"<w:bookmarkStart w:id=\"{i}\" w:name=\"b{i}\"/><w:bookmarkEnd w:id=\"{i}\"/>";
            marks.Append(mark);
            body.Append(P(R(new string('x', i == 30 ? 700_000 : 9_000 + i * 131)) + mark + (i % 7 == 0 ? "<w:hyperlink w:anchor=\"t\">" + R("link") + "</w:hyperlink>" : "")));
        }
        using DocxWindowedDocument document = Open(folder, "long.docx", body + P(R("last")));
        string joined = Deleted(document, 0, 2, 61, 2);
        TestReport.Check(joined == P(R("fi") + marks + R("st")), $"paragraphs cut by the window, and one longer than it, leave their marks ({joined.Length} characters)");
    }

    /// <summary>An empty paragraph written as one tag, with white space or a comment after it in its block, takes the text joined to it inside.</summary>
    private static void AfterEmptyParagraph(string folder)
    {
        using DocxWindowedDocument document = Open(folder, "empty.docx", "<w:p/>\n  " + P(R("one")) + "<w:p/><!-- c -->" + P("<w:bookmarkEnd w:id=\"1\"/>") + "<w:p/>" + P(R("two")));
        TestReport.Check(document.BlockCount == 7, $"seven blocks ({document.BlockCount})");
        string first = "", second = "";
        try
        {
            second = Deleted(document, 2, 0, 4, 0);
            first = Deleted(document, 0, 0, 1, 1);
        }
        catch (DocxEditRefusedException refused) { first = refused.Message; }
        TestReport.Check(first.TrimEnd() == P(R("ne")) && second == "<w:p><w:bookmarkEnd w:id=\"1\"/></w:p><!-- c -->", $"joined inside the paragraph's own tags: {first.TrimEnd()} | {second}");
    }

    /// <summary>A mark between two paragraphs, a table and a content control between the ends; tags closed with white space in them.</summary>
    private static void BetweenTheEnds(string folder)
    {
        string table = "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc>" + P(R("cell")) + "</w:tc></w:tr></w:tbl>", control = "<w:sdt><w:sdtContent>" + P(R("held")) + "</w:sdtContent></w:sdt>";
        using DocxWindowedDocument document = Open(folder, "between.docx", P("<w:bookmarkStart w:id=\"1\" w:name=\"a\"/>" + R("first")) + P(R("two")) + "<w:bookmarkEnd w:id=\"1\"/>" + P(R("three")) + table + P(R("last")) + control + P(R("after")));
        string[] Blocks() => [.. Enumerable.Range(0, document.BlockCount).Select(document.BlockXmlForTest)];
        string[] before = Blocks();
        int last = Array.FindIndex(before, xml => xml.Contains("last", StringComparison.Ordinal));
        string joined = Deleted(document, 0, 2, last, 2), mark = document.BlockXmlForTest(1);
        TestReport.Check(joined == P("<w:bookmarkStart w:id=\"1\" w:name=\"a\"/>" + R("fi") + R("st")) && mark == "<w:bookmarkEnd w:id=\"1\"/>" && document.LiveIndexMatchesFreshScan(out _),
                         $"a mark between two paragraphs stays after the joined one, a table between goes: {joined}{mark}");
        document.Undo();
        TestReport.Check(Blocks().SequenceEqual(before) && document.LiveIndexMatchesFreshScan(out _), "undone, block for block");
        bool isRefused = false;
        try { Deleted(document, 0, 2, before.Length - 2, 2); } catch (DocxEditRefusedException) { isRefused = true; }
        TestReport.Check(isRefused && Blocks().SequenceEqual(before), "a content control between is refused, nothing changed");
        using DocxWindowedDocument spaced = Open(folder, "spaced.docx", P(R("first")) + P(R("x")) + "<w:p><w:pPr><w:jc w:val=\"left\"/></w:pPr ><w:bookmarkStart w:id=\"1\" w:name=\"a\"/>" + R("two") + "</w:p>"
            + "<w:p><w:r><w:rPr><w:b/></w:rPr ><w:t>three</w:t></w:r><w:bookmarkStart w:id=\"2\" w:name=\"b\"/></w:p>" + P(R("four")) + P(R("last") + "<w:bookmarkEnd w:id=\"1\"/><w:bookmarkEnd w:id=\"2\"/>"));
        joined = Deleted(spaced, 0, 2, 5, 2);
        TestReport.Check(joined == P(R("fi") + "<w:bookmarkStart w:id=\"1\" w:name=\"a\"/><w:bookmarkStart w:id=\"2\" w:name=\"b\"/>" + R("st") + "<w:bookmarkEnd w:id=\"1\"/><w:bookmarkEnd w:id=\"2\"/>"),
                         $"properties closed with white space in the tag end there, the marks after them are not lost: {joined}");
    }

    /// <summary>A delete of paragraphs of several index spans, its undo, redo and undo again: no scan of the body, the records put back with their anchors.</summary>
    private static void Local(string folder)
    {
        const string Styles = "<w:style w:type=\"paragraph\" w:styleId=\"Q\"><w:name w:val=\"Q\"/></w:style>";
        string paragraph = "<w:p><w:pPr><w:pStyle w:val=\"Q\"/></w:pPr>" + R("some ordinary text of a paragraph in the middle of a long document") + "</w:p>";
        foreach ((string what, int count, int from, int to) in new[] { ("a third of the body", 24_000, 8_000, 16_000), ("all of it", 9_000, 0, 8_999) })
        {
            using DocxWindowedDocument document = Open(folder, "local.docx", string.Concat(Enumerable.Repeat(paragraph, count)), Styles);
            document.ApplyParagraphEdit(from, new DocxParagraphReplaceText(0, 0, "t"));       // the body held
            int anchors = document.CurrentIndex.AnchorCount, rescans = DocxWindowedDocument.WholeRescansForTest, back = DocxWindowedDocument.BlocksPutBackForTest;
            document.CheckDelete(from, 3, to, 3);
            document.ApplyParagraphEdit(from, new DocxParagraphReplaceRange(3, to, 3, [""]));
            bool deleted = document.BlockCount == count + 1 - (to - from) && document.LiveIndexMatchesFreshScan(out _);
            document.Undo(out DocxUndoneChange? change);
            DocxBlocksChange told = change!.Blocks[0];
            bool undone = document.LiveIndexMatchesFreshScan(out string problem);
            document.Redo();
            bool redone = document.LiveIndexMatchesFreshScan(out _);
            document.Undo();
            TestReport.Check(deleted && undone && redone && document.LiveIndexMatchesFreshScan(out problem) && document.BlockCount == count + 1, $"{what}: deleted, undone, redone and undone, the index is a fresh scan's {problem}");
            TestReport.Check(DocxWindowedDocument.WholeRescansForTest == rescans && DocxWindowedDocument.BlocksPutBackForTest == back + 2 && document.CurrentIndex.AnchorCount == anchors,
                             $"{what}: no scan of the body ({DocxWindowedDocument.WholeRescansForTest - rescans}), the records put back ({DocxWindowedDocument.BlocksPutBackForTest - back}) with their anchors ({document.CurrentIndex.AnchorCount} of {anchors})");
            TestReport.Check(told is { IsWhole: false, Renumbered: null, NotesFrom: null, RenumbersFrom: null } && told.First == from && told.OldLast == from && told.NewLast == to, $"{what}: the undo tells the blocks it put back, and that nothing after them is numbered otherwise ({told})");
        }
    }

    /// <summary>What a delete keeps for its undo after many scattered edits, and that a save, whose index is another, lets go of it though the step is still there.</summary>
    private static void LetGo(string folder)
    {
        const int Blocks = 9_000, Edits = 3_000;
        (DocxEditHistory history, int pieces) = Saved();
        for (int i = 0; i < 5 && DocxBlockRecordTree.LastHeldForTest!.IsAlive; i++) { GC.Collect(); GC.WaitForPendingFinalizers(); }
        TestReport.Check(pieces > Edits && !DocxBlockRecordTree.LastHeldForTest!.IsAlive,
                         $"{pieces} pieces kept for the undo ({(long)pieces * System.Runtime.CompilerServices.Unsafe.SizeOf<DocxBlockRecordTree.Piece>() / 1024} KB), let go of by the save");
        using DocxWindowedDocument again = DocxWindowedDocument.Open(Path.Combine(folder, "let-go.docx"), InMemory);
        again.AdoptEditHistory(history);
        again.ScanAhead(int.MaxValue);
        int blocks = again.BlockCount;
        again.Undo();
        TestReport.Check(blocks == 3 && again.BlockCount == Blocks + 1 && again.LiveIndexMatchesFreshScan(out _), $"and the undo after it brings the blocks back ({blocks}, {again.BlockCount})");

        // (a method of its own: nothing of the document is left on this one's stack)
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        (DocxEditHistory, int) Saved()
        {
            using DocxWindowedDocument document = Open(folder, "let-go.docx", string.Concat(Enumerable.Repeat(P(R("some ordinary text")), Blocks)));
            for (int i = 0; i < Edits; i++) document.ApplyParagraphEdit((int)(i * 2_654_435_761L % Blocks), new DocxParagraphReplaceText(0, 0, "t"));
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceRange(0, Blocks - 1, 0, [""]));
            int count = ((Array)DocxBlockRecordTree.LastHeldForTest!.Target!).Length;
            document.SaveEdits();
            return (document.TakeEditHistory()!, count);
        }
    }

    private static void Random(string folder, int edits, int seed)
    {
        string path = Path.Combine(folder, "random.docx");
        File.Delete(path);
        DocxListEditStressTest.Write(path, 8000, withHeadings: true);
        var random = new Random(seed);
        int keepsFrom = DocxWindowedDocument.KeepsTakenFrom, back = DocxWindowedDocument.BlocksPutBackForTest, made = 0, refused = 0, failures = 0;
        DocxWindowedDocument.KeepsTakenFrom = 1;
        try
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, InMemory);
            document.ScanAhead(int.MaxValue);
            document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "a"));      // the live body made
            TestReport.Check(document.Headings.Count > 200 && document.CurrentIndex.PageAnchors.Length > 100, $"headings ({document.Headings.Count}) and page breaks of a last drawing ({document.CurrentIndex.PageAnchors.Length}) are among the blocks");
            for (int edit = 0; edit < edits && failures == 0; edit++)
            {
                int block = 1 + random.Next(document.BlockCount - 3), kind = random.Next(100);
                string what = "", xml = document.BlockXmlForTest(block);
                try
                {
                    if (kind < 30)
                    {
                        int end = Math.Min(document.BlockCount - 2, block + (random.Next(3) == 0 ? random.Next(2500) : random.Next(60)));
                        what = $"delete {block}..{end}";
                        document.ApplyParagraphEdit(block, new DocxParagraphReplaceRange(0, end, 0, random.Next(4) == 0 ? ["typed", "over"] : [""]));
                        made++;
                    }
                    else if (kind < 65) { what = "undo"; document.Undo(); }
                    else if (kind < 80) { what = "redo"; document.Redo(); }
                    else if (kind < 88) { what = "list item put in"; document.SpliceBlocksForTest(block, block, xml + DocxListEditStressTest.ListItem(random.Next(1, 4), random.Next(3), "new item " + edit)); }
                    else if (kind < 94 && !xml.Contains("sectPr", StringComparison.Ordinal)) { what = "list item changed"; document.SpliceBlocksForTest(block, block, DocxListEditStressTest.ListItem(random.Next(1, 4), random.Next(3), "renumbered " + edit)); }
                    else { what = "drawn"; document.RenderBlocks(block, 1); }
                }
                catch (DocxEditRefusedException) { refused++; continue; }
                // spans left to read for the lists meet the edits after: not every edit is followed by a scan
                if (random.Next(3) == 0) continue;
                if (document.LiveIndexMatchesFreshScan(out string problem)) continue;
                failures++;
                TestReport.Check(false, $"edit {edit} ({what}): {problem}");
            }
        }
        finally { DocxWindowedDocument.KeepsTakenFrom = keepsFrom; }
        back = DocxWindowedDocument.BlocksPutBackForTest - back;
        TestReport.Check(failures == 0 && made > 20 && back > 20, $"{made} random deletes ({refused} refused), undos, redos and list edits between them: the index is a fresh scan's, records put back {back} times");
    }
}
