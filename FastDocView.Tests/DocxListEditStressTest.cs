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
            else if (kind < 85) { what = "note deleted"; listEdit = false; if (!xml.Contains("footnoteReference", StringComparison.Ordinal)) continue; document.ApplyParagraphEdit(block, new DocxParagraphDeleteNote(0)); }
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
            // the second half: several edits (list and not) between fresh scans, so states left to fold meet later edits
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

        // pending fold ranges moved by an edit of blocks [10, 15) that became 3: before stays, inside goes, after shifts by -2
        var movedRanges = DocxWindowedDocument.MovePendingRanges([(0, 5), (5, 5), (8, 4), (12, 2), (13, 6), (20, 5)], (10, 5, 3));
        string movedText = string.Join(" ", movedRanges.Select(r => $"{r.FirstBlock}+{r.BlockCount}"));
        // an insert of 2 blocks at 10 (nothing removed): a range ending at 10 stays, one across 10 is cut there and goes on after
        // the 2 new blocks. Overlapping results (12+2, 12+3) are left as they are: the host redraws the union of the ranges
        string insertText = string.Join(" ", DocxWindowedDocument.MovePendingRanges([(5, 5), (8, 4), (10, 3), (20, 1)], (10, 0, 2)).Select(r => $"{r.FirstBlock}+{r.BlockCount}"));
        TestReport.Check(movedText == "0+5 5+5 8+2 13+4 18+5" && insertText == "5+5 8+2 12+2 12+3 22+1",
                         $"pending list ranges before / ending at / across / inside / after an edit: {movedText}; an insert: {insertText}");

        // a renumber-neutral list edit (a list item's text changed, its list and level kept): folding stops at the first
        // anchor whose state is as before (VS Code TokenizationStateStore.setEndState returns false: nothing after is invalidated)
        while (document.FoldListNumbering(50)) { }
        int item = Enumerable.Range(1, 200).First(b => document.BlockXmlForTest(b).Contains("numId w:val=\"1\"", StringComparison.Ordinal));
        var (numId, level) = LevelOrList(document.BlockXmlForTest(item), random);
        document.SpliceBlocksForTest(item, item, ListItem(numId, level, "same list, other words"));
        int foldedBefore = DocxCompactBlockTable.ListSpansFoldedForTest, steps = 0;
        while (document.FoldListNumbering(1)) steps++;
        int folded = DocxCompactBlockTable.ListSpansFoldedForTest - foldedBefore;
        TestReport.Check(folded == 1 && document.LiveIndexMatchesFreshScan(out string neutralProblem),
                         $"a renumber-neutral list edit folds one span and stops ({folded} of {document.CurrentIndex.AnchorCount} anchors){(folded == 1 ? "" : "")}");
    }

    /// <summary>
    /// A list spanning the whole body (every paragraph an item of one list): an item put in at the top renumbers every item
    /// after it. Timed: the edit, reading the last block right away (the fold runs up to it on demand, VS Code
    /// forceTokenization), and the bounded background steps (VS Code DefaultBackgroundTokenizer) after another such edit,
    /// then reading the end.
    /// </summary>
    public static void RunFold(int paragraphs)
    {
        try { RunFoldSteps(paragraphs); }
        finally
        {
            DocxCompactBlockTable.FoldStepPartsForTest = null;
            DocxBodyBlockScanner.MeasuresAllocationForTest = false;
        }
    }

    private static void RunFoldSteps(int paragraphs)
    {
        TestReport.Step($"Docx list fold: one list over {paragraphs} paragraphs, an item put in at the top");
        string folder = Path.Combine(TestReport.OutputDirectory, "list-edit-stress");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, $"one-list-{paragraphs}-v1.docx");
        File.Delete(path);
        WriteOneList(path, paragraphs);
        using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        document.ScanAhead(int.MaxValue);
        document.ApplyParagraphEdit(1, new DocxParagraphReplaceText(0, 0, "a"));      // the live body made
        int last = document.BlockCount - 1;
        document.RenderBlocks(last, 1);
        static double Ms(Action action) { var watch = Stopwatch.StartNew(); action(); return watch.Elapsed.TotalMilliseconds; }
        string top = document.BlockXmlForTest(1);
        double edit = Ms(() => document.SpliceBlocksForTest(1, 1, top + ListItem(1, 0, "put in at the top")));
        int foldedBefore = DocxCompactBlockTable.ListSpansFoldedForTest;
        double readEnd = Ms(() => document.RenderBlocks(document.BlockCount - 1, 1));
        int foldedOnDemand = DocxCompactBlockTable.ListSpansFoldedForTest - foldedBefore;
        Console.WriteLine($"   anchors {document.CurrentIndex.AnchorCount}; edit {edit:F2} ms; draw the last block right after {readEnd:F2} ms ({foldedOnDemand} spans folded: a guessed state, VS Code tokenizeHeuristically)");
        TestReport.Check(foldedOnDemand <= 1, $"drawing far past the edit folds no more than its own span ({foldedOnDemand})");
        // the idle steps fold the rest and report the blocks whose labels changed (VS Code onDidChangeTokens)
        var changed = new List<(int FirstBlock, int BlockCount)>();
        var stepTimes = new List<double>();
        DocxCompactBlockTable.FoldStepPartsForTest = [];
        while (true)
        {
            bool more = false;
            stepTimes.Add(Ms(() => more = document.FoldListNumbering(1, changed)));
            if (!more) break;
        }
        PrintSlowestSteps("1 ms", stepTimes);
        int lastBlock = document.BlockCount - 2;      // the last item (the body's last block holds no paragraph)
        bool lastReported = changed.Any(c => c.FirstBlock <= lastBlock && lastBlock < c.FirstBlock + c.BlockCount);
        string lastLabel = string.Join(" ## ", document.RenderBlocks(lastBlock - 1, 2).Select(b => b.Html));
        Console.WriteLine($"   idle steps: {stepTimes.Count}, longest {stepTimes.Max():F2} ms, total {stepTimes.Sum():F2} ms; changed ranges {string.Join(" ", changed.Select(c => $"{c.FirstBlock}+{c.BlockCount}"))}; steps {string.Join(" ", stepTimes.Select(t => t.ToString("F1")))}");
        // the first span holds the edit (the host draws again the visible blocks below an edit); every span after it is reported
        TestReport.Check(lastReported && changed.Count == 1 && changed[0].FirstBlock + changed[0].BlockCount == lastBlock + 1,
                         $"the fold reports the renumbered blocks, the last one included ({changed.Count} ranges, {changed.Sum(c => c.BlockCount)} blocks)");
        bool matches = document.LiveIndexMatchesFreshScan(out string problem);
        TestReport.Check(lastLabel.Contains($">{document.BlockCount - 1}.<", StringComparison.Ordinal) && matches,
                         $"drawn again after the fold, the last item carries its new number {document.BlockCount - 1} {problem}");

        // a far span drawn from a guess, then read through a path that is not a draw (the block's number: the fold is forced up
        // to it, VS Code forceTokenization): the next step still reports it (setTokens fires onDidChangeTokens for forced folds too)
        changed.Clear();
        document.SpliceBlocksForTest(1, 1, document.BlockXmlForTest(1) + ListItem(1, 0, "another at the top"));
        int far = document.BlockCount - 2;
        document.RenderBlocks(far, 1);
        int foldsBeforeRead = DocxCompactBlockTable.ListSpansFoldedForTest;
        TestReport.Check(document.HasListNumberingToFold, "numbers still to fold are told after an edit at the top");
        document.ListLabelForTest(far);
        int forced = DocxCompactBlockTable.ListSpansFoldedForTest - foldsBeforeRead;
        bool toldYet = document.HasListNumberingToFold;       // every state right, the changed labels not handed out
        while (document.FoldListNumbering(0, changed)) { }
        TestReport.Check(toldYet && !document.HasListNumberingToFold, $"labels a read's fold changed count as work until a step hands them out ({toldYet})");
        bool farReported = changed.Any(c => c.FirstBlock <= far && far < c.FirstBlock + c.BlockCount);
        TestReport.Check(forced > 1 && farReported,
                         $"a fold forced by a read is still reported by the next step ({forced} spans folded by the read, far block reported: {farReported})");
        while (document.FoldListNumbering(1, changed)) { }

        // a step stops inside a span (time checked per chunk scanned, the half-scanned span resumed): one big span
        changed.Clear();
        document.SpliceBlocksForTest(1, 1, document.BlockXmlForTest(1) + ListItem(1, 0, "and one more"));
        DocxBodyBlockScanner.MeasuresAllocationForTest = true;
        DocxCompactBlockTable.FeedAllocatedForTest = DocxCompactBlockTable.FedBytesForTest = DocxBodyBlockScanner.CountAllocatedForTest = 0;
        var boundedSteps = new List<double>();
        DocxCompactBlockTable.FoldStepPartsForTest = [];
        int foldsBeforeSteps = DocxCompactBlockTable.ListSpansFoldedForTest;
        while (true)
        {
            bool more = false;
            boundedSteps.Add(Ms(() => more = document.FoldListNumbering(0, changed)));
            if (!more) break;
        }
        int spansStepped = DocxCompactBlockTable.ListSpansFoldedForTest - foldsBeforeSteps;
        PrintSlowestSteps("0 ms", boundedSteps);
        DocxBodyBlockScanner.MeasuresAllocationForTest = false;
        double perChunk = 65536.0 / Math.Max(1, DocxCompactBlockTable.FedBytesForTest);
        Console.WriteLine($"   allocated per 64 KB scanned: Feed {DocxCompactBlockTable.FeedAllocatedForTest * perChunk / 1024:F0} KB, of it counting the list paragraphs {DocxBodyBlockScanner.CountAllocatedForTest * perChunk / 1024:F0} KB (net only)");
        DocxCompactBlockTable.FoldStepPartsForTest = null;
        Console.WriteLine($"   0 ms steps: {boundedSteps.Count} for {spansStepped} spans, longest {boundedSteps.Max():F2} ms, median {boundedSteps.OrderBy(t => t).ElementAt(boundedSteps.Count / 2):F2} ms");
        bool steppedMatches = document.LiveIndexMatchesFreshScan(out string steppedProblem);
        TestReport.Check(boundedSteps.Count > spansStepped && steppedMatches,
                         $"fold steps stop inside a span and resume ({boundedSteps.Count} steps for {spansStepped} spans) {steppedProblem}");

        // a half-scanned fold span goes stale when a read folds its anchor between two steps: the next step drops it
        changed.Clear();
        document.SpliceBlocksForTest(1, 1, document.BlockXmlForTest(1) + ListItem(1, 0, "one more at the top"));
        document.FoldListNumbering(0, changed);         // one unit of the span before the first invalid state
        bool halfScanned = document.HasHalfScannedFoldSpanForTest;
        int droppedBefore = DocxCompactBlockTable.FoldSpansDroppedForTest;
        DocxRandomAccessIndex foldIndex = document.CurrentIndex;
        int firstInvalid = foldIndex.FirstInvalidListAnchor(int.MaxValue) ?? -1;
        if (firstInvalid >= 0) document.ListLabelForTest(foldIndex.AnchorAt(firstInvalid).FirstBlock);     // the read folds that anchor
        int invalidAfterRead = document.CurrentIndex.FirstInvalidListAnchor(int.MaxValue) ?? int.MaxValue;
        while (document.FoldListNumbering(0, changed)) { }
        bool staleMatches = document.LiveIndexMatchesFreshScan(out string staleProblem);
        TestReport.Check(halfScanned && firstInvalid >= 0 && invalidAfterRead > firstInvalid && DocxCompactBlockTable.FoldSpansDroppedForTest > droppedBefore && staleMatches,
                         $"a half-scanned fold span (kept {halfScanned}) whose anchor a read folded (first invalid {firstInvalid} -> {(invalidAfterRead == int.MaxValue ? "none" : invalidAfterRead)}) is dropped, the labels as a fresh scan {staleProblem}");

        // typing in a block inside a pending range: the typed block's part goes (the host draws it), its neighbours stay
        changed.Clear();
        document.SpliceBlocksForTest(1, 1, document.BlockXmlForTest(1) + ListItem(1, 0, "yet one more"));
        int farTyped = document.BlockCount - 200;
        document.ListLabelForTest(farTyped);               // a read folds every state up to there: pending ranges
        bool pendingBefore = document.PendingListRangesForTest().Any(c => c.FirstBlock <= farTyped && farTyped < c.FirstBlock + c.BlockCount);
        int rescansBeforeTyping = DocxWindowedDocument.WholeRescansForTest;
        document.ApplyParagraphEdit(farTyped, new DocxParagraphReplaceText(0, 0, "x"));
        bool typedLocally = DocxWindowedDocument.WholeRescansForTest == rescansBeforeTyping;
        document.FoldListNumbering(0, changed);
        bool typedDropped = !changed.Any(c => c.FirstBlock <= farTyped && farTyped < c.FirstBlock + c.BlockCount);
        bool neighboursKept = changed.Any(c => c.FirstBlock <= farTyped - 1 && farTyped - 1 < c.FirstBlock + c.BlockCount)
                              && changed.Any(c => c.FirstBlock <= farTyped + 1 && farTyped + 1 < c.FirstBlock + c.BlockCount);
        TestReport.Check(pendingBefore && typedLocally && typedDropped && neighboursKept,
                         $"typing in a block of a pending range (pending before {pendingBefore}) drops that block only (local {typedLocally}, dropped {typedDropped}, neighbours kept {neighboursKept})");
        while (document.FoldListNumbering(1, changed)) { }

        // a renumber-neutral edit: the fold confirms the guess, nothing to draw again
        changed.Clear();
        document.SpliceBlocksForTest(5, 5, ListItem(1, 0, "same list, other words"));
        while (document.FoldListNumbering(1, changed)) { }
        TestReport.Check(changed.Count == 0, $"a renumber-neutral list edit reports no block to draw again ({changed.Count} ranges)");
        double readTop = Ms(() => document.RenderBlocks(0, 30));
        double readTopAgain = Ms(() => document.RenderBlocks(0, 30));
        Console.WriteLine($"   draw the top 30 blocks {readTop:F2} ms, again {readTopAgain:F2} ms");
        RunFoldTellsOnlyTheList(folder);
    }

    /// <summary>
    /// What an edit of one list tells: that list's later items, not the text beside it nor another list (LibreOffice
    /// SwNumberTreeNode::NotifyInvalidChildren notifies the changed list's nodes). An undo and a redo too, a nested level, and
    /// an edit made before the index was read to the end.
    /// </summary>
    private static void RunFoldTellsOnlyTheList(string folder)
    {
        const int paragraphs = 30_000, other = 15_000, late = 25_000;
        string path = Path.Combine(folder, "short-lists-v1.docx");
        File.Delete(path);
        // list 1: items 1..3 (the 2nd a level deeper) and two far on; list 2: items at the middle and right beside those
        WriteBody(path, i => i switch
        {
            1 or 3 => ListItem(1, 0, $"item {i}"),
            2 => ListItem(1, 1, "a deeper item"),
            late or late + 1 => ListItem(1, i - late, $"item {i}"),
            other or late + 2 => ListItem(2, 0, $"other list {i}"),
            _ => Plain($"Paragraph {i}"),
        }, paragraphs);
        foreach (bool isWhole in new[] { true, false })
        {
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
            document.ScanAhead(isWhole ? int.MaxValue : 100);
            string what = isWhole ? "the index whole" : "the index not read to the end before the edit";
            List<(int FirstBlock, int BlockCount)> Told()
            {
                var changed = new List<(int FirstBlock, int BlockCount)>();
                while (document.FoldListNumbering(1, changed)) { }
                return changed;
            }
            string Words(List<(int FirstBlock, int BlockCount)> told) => string.Join(" ", told.Select(one => $"{one.FirstBlock}+{one.BlockCount}"));
            document.ApplyParagraphEdit(1, new DocxParagraphSplit(0, 4));
            List<(int, int)> added = Told();
            string? lateItem = document.ListLabelForTest(late + 1), deeper = document.ListLabelForTest(late + 2);
            TestReport.Check(document.CurrentIndex.AnchorCount > 5 && added.SequenceEqual([(late + 1, 2)]) && lateItem == "4." && deeper == "4.a)",
                             $"an Enter in a list of a few items tells its later items only, {what}: {Words(added)} ({lateItem} {deeper}, {document.CurrentIndex.AnchorCount} anchors)");
            document.Undo();
            List<(int, int)> undone = Told();
            lateItem = document.ListLabelForTest(late);
            document.Redo();
            List<(int, int)> redone = Told();
            TestReport.Check(undone.SequenceEqual([(late, 2)]) && lateItem == "3." && redone.SequenceEqual([(late + 1, 2)]) && document.ListLabelForTest(late + 1) == "4.",
                             $"its undo and redo the same, {what}: {Words(undone)} / {Words(redone)}");
            // the other list's edit does not touch this one
            document.ApplyParagraphEdit(other + 1, new DocxParagraphSplit(0, 4));
            List<(int, int)> beside = Told();
            TestReport.Check(beside.SequenceEqual([(late + 4, 1)]) && document.ListLabelForTest(late + 4) == "(3)",
                             $"another list's Enter tells that list's item only, {what}: {Words(beside)}");
            document.ApplyParagraphEdit(100, new DocxParagraphSplit(0, 4));
            List<(int, int)> plain = Told();
            TestReport.Check(plain.Count == 0, $"an Enter in plain text tells nothing, {what}: {Words(plain)}");
            TestReport.Check(document.LiveIndexMatchesFreshScan(out string problem), $"the numbers are a fresh scan's, {what} {problem}");
        }
    }

    /// <summary>A docx of <paramref name="paragraphs"/> paragraphs over two lists: num 1 (1. / 1.a)) and num 2 ((1)).</summary>
    private static void WriteBody(string path, Func<int, string> paragraph, int paragraphs)
    {
        using var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create);
        void Entry(string name, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/></Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/></Relationships>");
        Entry("word/numbering.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:numbering {W}><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl><w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerLetter\"/><w:lvlText w:val=\"%1.%2)\"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId=\"1\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"(%1)\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"1\"/></w:num></w:numbering>");
        var body = new System.Text.StringBuilder($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>");
        for (int i = 0; i < paragraphs; i++) body.Append(paragraph(i));
        Entry("word/document.xml", body.Append("<w:sectPr/></w:body></w:document>").ToString());
    }

    /// <summary>The slowest fold steps with their parts: opening the span, scanning chunks, storing states, finding the first invalid anchor.</summary>
    private static void PrintSlowestSteps(string what, List<double> stepTimes)
    {
        List<double[]> parts = DocxCompactBlockTable.FoldStepPartsForTest!;
        var slowest = stepTimes.Select((t, i) => (t, i)).Where(x => x.i < parts.Count).OrderByDescending(x => x.t).Take(4);
        Console.WriteLine($"   {what} slowest steps (total = open span + scan + store states + first invalid; GC pause within, ms): "
                          + string.Join("; ", slowest.Select(x => $"{x.t:F2} = {parts[x.i][0]:F2} + {parts[x.i][1]:F2} + {parts[x.i][2]:F2} + {parts[x.i][3]:F2}; GC {parts[x.i][4]:F2}")));
        double Sum(int k) => parts.Sum(p => p[k]);
        Console.WriteLine($"   {what} all steps: open span {Sum(0):F1}, scan {Sum(1):F1}, store states {Sum(2):F1}, first invalid {Sum(3):F1}, GC pauses {Sum(4):F1} ms");
        parts.Clear();
    }

    private static void WriteOneList(string path, int paragraphs)
    {
        using var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create);
        void Entry(string name, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/></Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/></Relationships>");
        Entry("word/numbering.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:numbering {W}><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
        var body = new System.Text.StringBuilder($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document {W}><w:body>");
        for (int i = 0; i < paragraphs; i++) body.Append(ListItem(1, 0, $"Item {i} with some ordinary text to fill the line"));
        body.Append("<w:sectPr/></w:body></w:document>");
        Entry("word/document.xml", body.ToString());
    }

    private static (int numId, int level) LevelOrList(string xml, Random random)
    {
        int numId = xml.IndexOf("w:numId w:val=\"", StringComparison.Ordinal) is var at and >= 0 ? xml[at + 15] - '0' : random.Next(1, 4);
        int level = xml.IndexOf("w:ilvl w:val=\"", StringComparison.Ordinal) is var l and >= 0 ? xml[l + 14] - '0' : random.Next(3);
        return (numId, level);
    }

    private static string ListItem(int numId, int level, string text) =>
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

    private static void Write(string path, int paragraphs)
    {
        using var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Create);
        void Entry(string name, string text)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(text);
        }
        Entry("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/><Override PartName=\"/word/footnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/></Types>");
        Entry("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
        Entry("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes\" Target=\"footnotes.xml\"/></Relationships>");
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
