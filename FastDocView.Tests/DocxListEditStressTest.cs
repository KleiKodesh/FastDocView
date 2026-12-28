using System.Diagnostics;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// List and note numbering through local edits: a body of several anchor spans with lists (levels, a list restarted by a
/// num with a start override, a second list, numbering changed and taken off) and footnotes numbered per section
/// (w:numRestart eachSect). Random edits - list items put in, removed, their level / numId changed, Enter, join, typing,
/// notes put in and deleted, undo / redo - each followed by a whole fresh scan of the body: every block's list label, the
/// anchors, the note counts and every note's label must be what the fresh scan finds.
/// </summary>
public static class DocxListEditStressTest
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    public static void Run(int paragraphs = 8000, int edits = 300, int seed = 20261213)
    {
        TestReport.Step($"Docx list / note numbering through local edits: {paragraphs} paragraphs, {edits} random edits (seed {seed}), a fresh scan after each");
        string folder = Path.Combine(TestReport.OutputDirectory, "list-edit-stress");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "lists-notes-v2.docx");
        File.Delete(path);
        Write(path, paragraphs);
        var random = new Random(seed);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "a"));      // the live body made
        TestReport.Check(document.CurrentIndex.AnchorCount >= 3, $"the body has several anchor spans ({document.CurrentIndex.AnchorCount})");
        var counts = new Dictionary<string, int>();
        int listRescans = 0, failures = 0, unchecked_ = 0;
        var watch = Stopwatch.StartNew();
        for (int edit = 0; edit < edits && failures == 0; edit++)
        {
            int blocks = document.BlockCount;
            int block = 1 + random.Next(blocks - 3);
            string xml = document.BlockXmlForTest(block);
            if (xml.Contains("sectPr", StringComparison.Ordinal) || document.BlockXmlForTest(block + 1).Contains("sectPr", StringComparison.Ordinal)) continue;
            int kind = random.Next(100);
            string what;
            int rescansBefore = DocxWindowedDocument.WholeRescansForTest;
            bool listEdit = true;
            try {
            if (kind < 18) { what = "list item put in"; document.SpliceBlocksForTest(block, block, xml + ListItem(random.Next(1, 4), random.Next(3), "new item " + edit)); }
            else if (kind < 30) { what = "block removed"; document.SpliceBlocksForTest(block, block + 1, document.BlockXmlForTest(block + 1)); }
            else if (kind < 42) { what = "level changed"; document.SpliceBlocksForTest(block, block, ListItem(LevelOrList(xml, random).numId, random.Next(3), "relevelled " + edit)); }
            else if (kind < 52) { what = "numId changed (restart / override list)"; document.SpliceBlocksForTest(block, block, ListItem(random.Next(1, 4), LevelOrList(xml, random).level, "renumbered " + edit)); }
            else if (kind < 58) { what = "numbering taken off"; document.SpliceBlocksForTest(block, block, Plain("plain again " + edit)); }
            else if (kind < 66) { what = "Enter"; document.ApplyParagraphEdit(block, new DocxParagraphSplit(0, 0)); }
            else if (kind < 72) { what = "join"; document.ApplyParagraphEdit(block, new DocxParagraphJoinNext()); }
            else if (kind < 80) { what = "note put in"; listEdit = false; document.ApplyParagraphEdit(block, new DocxParagraphInsertNote(0)); }
            else if (kind < 85) { what = "note deleted"; listEdit = false; if (!xml.Contains("footnoteReference", StringComparison.Ordinal)) continue; document.ApplyParagraphEdit(block, DocxNoteEditTest.DeletionOf(document, block, 0)); }
            else if (kind < 88) { what = "typing"; listEdit = false; document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(0, 0, "t")); }
            else if (kind < 92) { what = "undo"; listEdit = false; document.Undo(); }
            else if (kind < 94) { what = "redo"; listEdit = false; document.Redo(); }
            else
            {
                // range items: a bookmark, a field within one paragraph (PAGE), an index entry (XE), a counted field (SEQ: the
                // counters reach every later block, so this one is not local), a field over two paragraphs
                listEdit = false;
                int which = random.Next(5);
                what = which switch { 0 => "bookmark put in", 1 => "PAGE field put in", 2 => "XE put in", 3 => "SEQ put in", _ => "field over paragraphs put in" };
                document.SpliceBlocksForTest(block, block, which switch
                {
                    0 => Bookmarked("mark" + edit, "bookmarked " + edit),
                    1 => WithField("PAGE", "page " + edit),
                    2 => WithField("XE \"entry " + edit + "\"", "indexed " + edit),
                    3 => WithField("SEQ Figure", "figure " + edit),
                    _ => SpanningField("HYPERLINK \"https://example.org/" + edit + "\"", "link " + edit),
                });
            }
            }
            catch (DocxEditRefusedException) { continue; }     // the paragraph editor does not edit runs holding a field's code yet
            counts[what] = counts.GetValueOrDefault(what) + 1;
            bool fieldsAround = xml.Contains("fldChar", StringComparison.Ordinal) || xml.Contains("instrText", StringComparison.Ordinal)
                                || document.BlockXmlForTest(Math.Max(0, block - 1)).Contains("fldChar", StringComparison.Ordinal);
            if (listEdit && !fieldsAround && DocxWindowedDocument.WholeRescansForTest != rescansBefore) listRescans++;
            if (!listEdit && what.EndsWith("put in", StringComparison.Ordinal) && what != "SEQ put in" && what != "field over paragraphs put in" && what != "note put in")
            {
                counts["range item local" ] = counts.GetValueOrDefault("range item local") + (DocxWindowedDocument.WholeRescansForTest == rescansBefore ? 1 : 0);
            }
            // the second half: several edits (list and not) between fresh scans, so spans left to read meet later edits
            bool check = edit < edits / 2 || edit == edits - 1 || random.Next(5) == 0;
            if (!check) { unchecked_++; continue; }
            if (!document.LiveIndexMatchesFreshScan(out string problem))
            {
                failures++;
                TestReport.Check(false, $"edit {edit} ({what} at block {block}): {problem}");
            }
        }
        Console.WriteLine($"   ({unchecked_} edits made with no fresh scan right after them: several edits between checks)");
        Console.WriteLine($"   {edits} edits + fresh scans in {watch.Elapsed.TotalSeconds:F1} s: {string.Join(", ", counts.OrderBy(c => c.Key).Select(c => $"{c.Key} {c.Value}"))}");
        TestReport.Check(failures == 0, "after every edit: list labels of every block, anchors, note counts and every note's label as a fresh scan finds them");
        TestReport.Check(new[] { "list item put in", "block removed", "level changed", "numId changed (restart / override list)", "numbering taken off", "note put in",
                                 "bookmark put in", "PAGE field put in", "XE put in", "SEQ put in", "field over paragraphs put in" }.All(k => counts.GetValueOrDefault(k) > 0),
                         "every kind of list, note and range-item edit was tried");
        TestReport.Check(counts.GetValueOrDefault("range item local") > 0, $"bookmark / one-paragraph field / XE edits stay local ({counts.GetValueOrDefault("range item local")} without a rescan)");
        TestReport.Check(listRescans == 0, $"list edits keep the index local: {listRescans} whole-body rescans");

        // typing in the paragraph that ends a section (its w:pPr holds the w:sectPr): local, the section carried over
        int sectionEnd = Enumerable.Range(1, document.BlockCount - 2).First(b => document.BlockXmlForTest(b).Contains("<w:sectPr", StringComparison.Ordinal));
        int rescans = DocxWindowedDocument.WholeRescansForTest;
        var typingWatch = Stopwatch.StartNew();
        for (int key = 0; key < 5; key++) document.ApplyParagraphEdit(sectionEnd, new DocxParagraphReplaceText(0, 0, "s"));
        double perKey = typingWatch.Elapsed.TotalMilliseconds / 5;
        bool sectionsMatch = document.LiveIndexMatchesFreshScan(out string sectionProblem);
        // and a splice of the same paragraph with other text, the w:sectPr bytes unchanged
        string sectionXml = document.BlockXmlForTest(sectionEnd);
        document.SpliceBlocksForTest(sectionEnd, sectionEnd, sectionXml.Replace("section end", "the section ends here"));
        int sectionRescans = DocxWindowedDocument.WholeRescansForTest - rescans;     // once, at the end: the typing and the splice
        TestReport.Check(sectionRescans == 0 && sectionsMatch && document.LiveIndexMatchesFreshScan(out string spliceProblem),
                         $"typing in a section-ending paragraph is local ({perKey:F2} ms a key, {sectionRescans} rescans), sections as a fresh scan {sectionProblem}");

        // the w:sectPr moved to the block before (two blocks became two: same counts): local, and the sections are made again
        int remadeBefore = DocxWindowedDocument.SectionsRemadeForTest, moveRescans = DocxWindowedDocument.WholeRescansForTest;
        string endXml = document.BlockXmlForTest(sectionEnd);
        int countBeforeMove = document.BlockCount;
        document.SpliceBlocksForTest(sectionEnd - 1, sectionEnd, endXml + Plain("after the moved section end"));
        bool sameCount = document.BlockCount == countBeforeMove;
        bool movedLocal = DocxWindowedDocument.WholeRescansForTest == moveRescans;
        bool remade = DocxWindowedDocument.SectionsRemadeForTest > remadeBefore;
        bool movedMatches = document.LiveIndexMatchesFreshScan(out string movedProblem);
        TestReport.Check(sameCount && movedLocal && remade && movedMatches,
                         $"a section end moved to another block (same block count {sameCount}) remakes the sections (local {movedLocal}, remade {remade}) {movedProblem}");

        // a refused splice (the index splice returns null: a rescan) and then a splice keeping the w:sectPr where it is: the
        // second remakes nothing
        int moveBack = Enumerable.Range(1, document.BlockCount - 2).First(b => document.BlockXmlForTest(b).Contains("<w:sectPr", StringComparison.Ordinal));
        int rescansAtRefused = DocxWindowedDocument.WholeRescansForTest;
        DocxWindowedDocument.RefuseNextIndexSpliceForTest = true;
        try { document.SpliceBlocksForTest(moveBack, moveBack + 1, document.BlockXmlForTest(moveBack + 1) + document.BlockXmlForTest(moveBack)); }
        finally { DocxWindowedDocument.RefuseNextIndexSpliceForTest = false; }
        bool refusedRescanned = DocxWindowedDocument.WholeRescansForTest == rescansAtRefused + 1;
        int rescansAtKept = DocxWindowedDocument.WholeRescansForTest;
        int keptEnd = Enumerable.Range(1, document.BlockCount - 2).First(b => document.BlockXmlForTest(b).Contains("<w:sectPr", StringComparison.Ordinal));
        int remadeBeforeKept = DocxWindowedDocument.SectionsRemadeForTest;
        document.SpliceBlocksForTest(keptEnd, keptEnd, document.BlockXmlForTest(keptEnd).Replace("section end", "section end kept"));
        int remadeByKept = DocxWindowedDocument.SectionsRemadeForTest - remadeBeforeKept;
        bool keptLocal = DocxWindowedDocument.WholeRescansForTest == rescansAtKept;
        bool keptMatches = document.LiveIndexMatchesFreshScan(out string keptProblem);
        TestReport.Check(refusedRescanned && keptLocal && remadeByKept == 0 && keptMatches,
                         $"a refused splice rescans once ({refusedRescanned}); after it a splice keeping the w:sectPr in place is local ({keptLocal}) and remakes no section ({remadeByKept}) {keptProblem}");

        // the records an edit starts from count the sections a fresh scan finds, the body's final w:sectPr included
        DocxWindowedDocument.RefuseNextIndexSpliceForTest = true;
        try { document.SpliceBlocksForTest(1, 1, document.BlockXmlForTest(1)); }      // a whole rescan: a fresh index
        finally { DocxWindowedDocument.RefuseNextIndexSpliceForTest = false; }
        DocxRandomAccessIndex fresh = document.CurrentIndex;
        int recordSections = fresh.RecordsForEdit()?.Total.Sections ?? -1;
        TestReport.Check(recordSections == fresh.SectionLastBlocks.Length,
                         $"records over a fresh scan count its sections, the final w:sectPr included ({recordSections} / {fresh.SectionLastBlocks.Length})");

        // a list item's text changed, its list and level kept: what the blocks after it are numbered from is made of its own span read again, once
        document.RenderBlocks(document.BlockCount - 2, 1);
        int item = Enumerable.Range(1, 200).First(b => document.BlockXmlForTest(b).Contains("numId w:val=\"1\"", StringComparison.Ordinal));
        var (numId, level) = LevelOrList(document.BlockXmlForTest(item), random);
        int readBefore = DocxCompactBlockTable.ListSpansReadForTest;
        document.SpliceBlocksForTest(item, item, ListItem(numId, level, "same list, other words"));
        document.RenderBlocks(document.BlockCount - 2, 1);
        document.RenderBlocks(document.BlockCount - 2, 1);
        int read = DocxCompactBlockTable.ListSpansReadForTest - readBefore;
        bool neutralMatches = document.LiveIndexMatchesFreshScan(out string neutralProblem);
        TestReport.Check(read == 1 && neutralMatches, $"after a list edit the body's end is drawn with one span read again for its numbers ({read} of {document.CurrentIndex.AnchorCount}) {neutralProblem}");
    }

    internal static (int numId, int level) LevelOrList(string xml, Random random)
    {
        int numId = xml.IndexOf("w:numId w:val=\"", StringComparison.Ordinal) is var at and >= 0 ? xml[at + 15] - '0' : random.Next(1, 4);
        int level = xml.IndexOf("w:ilvl w:val=\"", StringComparison.Ordinal) is var l and >= 0 ? xml[l + 14] - '0' : random.Next(3);
        return (numId, level);
    }

    internal static string ListItem(int numId, int level, string text) =>
        $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"{numId}\"/></w:numPr></w:pPr><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

    private static string Bookmarked(string name, string text) =>
        $"<w:p><w:bookmarkStart w:id=\"{name.GetHashCode() & 0xFFFF}\" w:name=\"{name}\"/><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r><w:bookmarkEnd w:id=\"{name.GetHashCode() & 0xFFFF}\"/></w:p>";

    private static string FieldRuns(string code, string result) =>
        $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>{result}</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static string WithField(string code, string text) =>
        $"<w:p><w:r><w:t xml:space=\"preserve\">{text} </w:t></w:r>{FieldRuns(code, "1")}</w:p>";

    private static string SpanningField(string code, string text) =>
        $"<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>{text}</w:t></w:r></w:p>"
        + $"<w:p><w:r><w:t>{text} goes on</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";

    private static string Plain(string text) => $"<w:p><w:r><w:t xml:space=\"preserve\">{text} with some ordinary text to fill the line.</w:t></w:r></w:p>";

    /// <param name="withHeadings">Headings of two styles and the page breaks of a last drawing among the paragraphs too.</param>
    internal static void Write(string path, int paragraphs, bool withHeadings = false)
    {
        using var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create);
        void Entry(string name, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/><Override PartName=\"/word/footnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/></Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes\" Target=\"footnotes.xml\"/>"
            + (withHeadings ? "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" : "") + "</Relationships>");
        if (withHeadings)
            Entry("word/styles.xml", $"<w:styles {W}>" + string.Concat(new[] { 1, 2 }.Select(level =>
                $"<w:style w:type=\"paragraph\" w:styleId=\"Heading{level}\"><w:name w:val=\"heading {level}\"/><w:pPr><w:outlineLvl w:val=\"{level - 1}\"/></w:pPr></w:style>")) + "</w:styles>");
        // abstract 0: three levels (deeper levels restart when a higher one is used); abstract 1: one level; num 3 restarts
        // abstract 1 at 10 (w:lvlOverride / w:startOverride)
        Entry("word/numbering.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:numbering {W}>"
            + "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl>"
            + "<w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerLetter\"/><w:lvlText w:val=\"%1.%2)\"/></w:lvl>"
            + "<w:lvl w:ilvl=\"2\"><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerRoman\"/><w:lvlText w:val=\"%3.\"/></w:lvl></w:abstractNum>"
            + "<w:abstractNum w:abstractNumId=\"1\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"(%1)\"/></w:lvl>"
            + "<w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"upperLetter\"/><w:lvlText w:val=\"%2.\"/></w:lvl>"
            + "<w:lvl w:ilvl=\"2\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%3.\"/></w:lvl></w:abstractNum>"
            + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"1\"/></w:num>"
            + "<w:num w:numId=\"3\"><w:abstractNumId w:val=\"1\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"10\"/></w:lvlOverride></w:num></w:numbering>");
        var body = new System.Text.StringBuilder($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>");
        var notes = new System.Text.StringBuilder($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:footnotes {W}><w:footnote w:type=\"separator\" w:id=\"0\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type=\"continuationSeparator\" w:id=\"1\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>");
        const string SectionNotes = "<w:footnotePr><w:numRestart w:val=\"eachSect\"/></w:footnotePr>";
        int id = 2;
        for (int i = 0; i < paragraphs; i++)
        {
            if (i > 0 && i % 2500 == 0) { body.Append($"<w:p><w:pPr><w:sectPr>{SectionNotes}<w:type w:val=\"continuous\"/></w:sectPr></w:pPr><w:r><w:t>section end</w:t></w:r></w:p>"); continue; }
            int run = i % 40;
            if (withHeadings && i % 31 == 7)
            {
                body.Append($"<w:p><w:pPr><w:pStyle w:val=\"Heading{1 + i % 2}\"/></w:pPr><w:r>{(i % 3 == 0 ? "<w:lastRenderedPageBreak/>" : "")}<w:t>heading {i}</w:t></w:r></w:p>");
                continue;
            }
            if (withHeadings && i % 53 == 11) { body.Append($"<w:p><w:r><w:t>before </w:t><w:lastRenderedPageBreak/><w:t>after a page break {i}</w:t></w:r></w:p>"); continue; }
            if (run is >= 3 and < 9) body.Append(ListItem(1, run % 3 == 0 ? 0 : run % 3, "first list " + i));
            else if (run is >= 20 and < 23) body.Append(ListItem(2, 0, "second list " + i));
            else if (run is >= 30 and < 32) body.Append(ListItem(3, 0, "restarted list " + i));
            else if (i % 997 == 300) body.Append(Bookmarked("base" + i, "bookmarked paragraph " + i));
            else if (i % 997 == 400) body.Append(WithField("XE \"base " + i + "\"", "indexed paragraph " + i));
            else if (i % 1999 == 600) body.Append(SpanningField("HYPERLINK \"https://example.org/base" + i + "\"", "linked paragraph " + i));
            else if (i == paragraphs / 2) body.Append(WithField("SEQ Table", "table caption " + i));
            else
            {
                body.Append("<w:p><w:r><w:t xml:space=\"preserve\">Paragraph ").Append(i).Append(" with some ordinary text to type in and edit for the numbering test.</w:t></w:r>");
                if (i % 13 == 5)
                {
                    body.Append("<w:r><w:footnoteReference w:id=\"").Append(id).Append("\"/></w:r>");
                    notes.Append("<w:footnote w:id=\"").Append(id).Append("\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> note ").Append(i).Append("</w:t></w:r></w:p></w:footnote>");
                    id++;
                }
                body.Append("</w:p>");
            }
        }
        body.Append($"<w:sectPr>{SectionNotes}</w:sectPr></w:body></w:document>");
        notes.Append("</w:footnotes>");
        Entry("word/document.xml", body.ToString());
        Entry("word/footnotes.xml", notes.ToString());
    }
}
