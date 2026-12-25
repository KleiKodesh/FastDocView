using System.Xml.Linq;
using FastDocView.Docx;
using FastDocView.DocxHtml;

namespace FastDocView.Tests;

/// <summary>
/// <see cref="DocxBlockRecordTree"/> against a plain list of block records: random block replacements (removals, inserts,
/// replacements, one-block edits as typing makes them); after each, every block's text length and offset, the prefix
/// sums, group totals, headings, page breaks, note references (numbers counted per kind), anchors, per-node left sums and
/// the red-black rules are checked, what every anchor's span does to the lists, and what stands before it in them.
/// </summary>
internal static class DocxBlockRecordTreeRandomEditTest
{
    private sealed record Block(int Length, long Bytes, string? Heading, int Pages, (WordDocumentNoteKind Kind, int Id, bool Numbered)[] Notes,
                                (int NumId, int Level)[] Items, DocxBlockRecordTree.AnchorFacts? Anchor);

    private static readonly DocxNumberingDefinitions Lists = DocxListFunctionTest.Definitions(new Random(5));

    private const long Origin = 40;

    public static void Run(int edits, int seed)
    {
        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] Block-record tree: {edits} random edits, seed {seed}");
        var random = new Random(seed);
        int noteId = 0;
        Block NewBlock(int i, bool anchorAllowed) => new(random.Next(0, 300), random.Next(5, 400), random.Next(12) == 0 ? "h" + i : null,
            random.Next(15) == 0 ? random.Next(1, 3) : 0,
            random.Next(8) == 0 ? Enumerable.Range(0, random.Next(1, 3)).Select(_ => ((WordDocumentNoteKind)random.Next(2), ++noteId, random.Next(5) > 0)).ToArray() : [],
            random.Next(4) == 0 ? Enumerable.Range(0, random.Next(1, 3)).Select(_ => DocxListFunctionTest.Place(random)).ToArray() : [],
            anchorAllowed && random.Next(20) == 0 ? new DocxBlockRecordTree.AnchorFacts(WordDocumentBlockKind.Paragraph, "s" + i, null, -1) : null);
        var model = Enumerable.Range(0, 3000).Select(i => NewBlock(i, i > 0)).ToList();
        model[0] = model[0] with { Anchor = new DocxBlockRecordTree.AnchorFacts(WordDocumentBlockKind.Paragraph, null, null, -1) };
        long[] starts = Starts(model);
        var tree = new DocxBlockRecordTree(model.Select(b => b.Length).ToArray(), starts.Take(model.Count).ToArray(), starts[model.Count],
                                           Headings(model).ToArray(), Pages(model).ToArray(), Notes(model).ToArray(), AnchorList(model, starts));
        int failures = 0, mostUnread = 0, putBack = 0;
        bool HasItems(IEnumerable<Block> blocks) => blocks.Any(b => b.Items.Length > 0);
        // a body's block 0 always starts a span: its anchor stays through every edit
        void KeepFirst(int first, ref int removed, ref int added) { if (first == 0) { removed = Math.Max(1, removed); added = Math.Max(1, added); } }
        for (int edit = 0; edit < edits && failures < 5; edit++)
        {
            int first = random.Next(0, model.Count + 1);
            int removed = first == model.Count ? 0 : random.Next(0, Math.Min(model.Count - first, edit % 50 == 0 ? 800 : 6) + 1);
            int added = removed == 0 ? random.Next(1, 8) : random.Next(edit % 3 == 0 ? 1 : 0, 8);
            if (edit % 4 == 0 && first < model.Count) { removed = 1; added = 1; }   // typing: one block's record
            if (model.Count - removed + added == 0) added = 1;
            KeepFirst(first, ref removed, ref added);
            var blocks = Enumerable.Range(0, added).Select(i => NewBlock(edit, i > 0)).ToList();
            var keptAnchor = removed > 0 && added > 0 ? model[first].Anchor : null;
            // a third of the edits leave the spans they changed to be read after a later one
            bool isRead = random.Next(3) > 0;
            if (isRead) ReadListSpans(tree, model);
            int unreadBefore = Unread(tree);
            bool listItems = HasItems(blocks) || HasItems(model.Skip(first).Take(removed)) || random.Next(20) == 0;
            // some are taken back: the records put back as they were (blocks without anchors came in their place)
            bool isTakenBack = removed > 0 && added > 0 && random.Next(4) == 0;
            if (isTakenBack) blocks = blocks.Select(b => b with { Anchor = null }).ToList();
            DocxBlockRecordTree.TakenOut? taken = isTakenBack ? tree.Take(first, removed, listItems) : null;
            tree.Replace(first, removed, NewBlocksOf(blocks, listItems));
            if (isRead) mostUnread = Math.Max(mostUnread, Unread(tree) - unreadBefore);
            if (keptAnchor is not null) blocks[0] = blocks[0] with { Anchor = keptAnchor };
            List<Block> before = model.GetRange(first, removed);
            model.RemoveRange(first, removed);
            model.InsertRange(first, blocks);
            string? problem = Compare(tree, model, random);
            if (taken is not null && problem is null)
            {
                if (random.Next(2) == 0) ReadListSpans(tree, model);
                unreadBefore = Unread(tree);
                if (!tree.PutBack(first, added, taken)) problem = "not put back";
                if (isRead) mostUnread = Math.Max(mostUnread, Unread(tree) - unreadBefore);     // (spans taken out unread come back unread)
                model.RemoveRange(first, added);
                model.InsertRange(first, before);
                putBack++;
                problem ??= Compare(tree, model, random) is { } after ? "put back: " + after : null;
            }
            if (problem is not null) { failures++; TestReport.Check(false, $"edit {edit}: {problem}"); }
        }
        TestReport.Check(failures == 0, "block-record tree matches a plain list after every edit (lengths, offsets, sums, group totals, headings, page breaks, numbered notes, anchors, left sums, red-black rules)");
        ReadListSpans(tree, model);
        string? lists = Compare(tree, model, random);
        TestReport.Check(lists is null && Unread(tree) == 0 && putBack > 0, $"every span's list run and the counters before it, all read ({putBack} edits put back) {lists}");
        TestReport.Check(mostUnread is > 0 and <= 2, $"an edit of up to 800 blocks, or its undo, leaves at most two spans to read again for the lists ({mostUnread})");

        // a heading, page break, note or anchor outside the new blocks: refused, the tree as it was
        long version = tree.Version;
        int refusals = 0;
        foreach (DocxBlockRecordTree.NewBlocks bad in new[]
                 {
                     new DocxBlockRecordTree.NewBlocks([5], [5], [new WordDocumentHeading(1, 1, "outside")], [], [], []),
                     new DocxBlockRecordTree.NewBlocks([5], [5], [], [new WordDocumentPageAnchor(-1, true, 0)], [], []),
                     new DocxBlockRecordTree.NewBlocks([5], [5], [], [], [new DocxBlockRecordTree.NoteRecord(2, WordDocumentNoteKind.Footnote, 1, true)], []),
                     new DocxBlockRecordTree.NewBlocks([5, 6], [5, 6], [], [], [], [(0, new DocxBlockRecordTree.AnchorFacts(WordDocumentBlockKind.Paragraph, null, null, -1))]),
                 })
        {
            try { tree.Replace(0, 1, bad); } catch (ArgumentException) { refusals++; }
        }
        TestReport.Check(refusals == 4 && tree.Version == version && Compare(tree, model, new Random(1)) is null,
                         "a heading, page break, note or anchor outside the new blocks is refused, the tree unchanged");

        // a change failing halfway (after its delete, or after its insert) puts back the pieces it touched: the tree as before,
        // and the next change (appendToNode included) as on a tree that never saw it
        int atomicFailures = 0;
        for (int trial = 0; trial < 200; trial++)
        {
            int first = random.Next(0, model.Count), removed = random.Next(trial % 2 == 0 ? 1 : 0, Math.Min(model.Count - first, 5) + 1);
            var blocks = Enumerable.Range(0, random.Next(1, 4)).Select(i => NewBlock(trial, i > 0)).ToList();
            int same = blocks.Count;
            KeepFirst(first, ref removed, ref same);
            bool listItems = HasItems(blocks) || HasItems(model.Skip(first).Take(removed));
            long before = tree.Version;
            if (trial % 2 == 0) tree.FailAfterDeleteForTest = () => throw new InvalidOperationException("test");
            else tree.FailAfterInsertForTest = () => throw new InvalidOperationException("test");
            bool threw = false;
            try { tree.Replace(first, removed, NewBlocksOf(blocks, listItems)); } catch (InvalidOperationException) { threw = true; }
            tree.FailAfterDeleteForTest = tree.FailAfterInsertForTest = null;
            if (!threw || tree.Version != before || Compare(tree, model, random) is { } problem) { if (atomicFailures++ == 0) Console.WriteLine($"   first: trial {trial} threw {threw} version {tree.Version}/{before} {Compare(tree, model, random)}"); continue; }
            // then a change that succeeds, at the same place
            var keptAnchor = removed > 0 ? model[first].Anchor : null;
            tree.Replace(first, removed, NewBlocksOf(blocks, listItems));
            if (keptAnchor is not null) blocks[0] = blocks[0] with { Anchor = keptAnchor };
            model.RemoveRange(first, removed);
            model.InsertRange(first, blocks);
            if (Compare(tree, model, random) is not null) atomicFailures++;
        }
        TestReport.Check(atomicFailures == 0, $"a change failing halfway leaves the tree as it was, the next one applies as usual ({atomicFailures} of 200 differ)");

        // VS Code appendToNode: records put in right after the last change piece extend it (no new piece)
        var appendTree = new DocxBlockRecordTree([1, 2, 3], [0, 1, 2], 3, [], [], [], []);
        appendTree.Replace(3, 0, [4], [], []);
        int piecesAfterFirst = appendTree.PieceCount;
        appendTree.Replace(4, 0, [5, 6], [], []);
        appendTree.Replace(6, 0, [7], [], []);
        TestReport.Check(appendTree.PieceCount == piecesAfterFirst && appendTree.BlockCount == 7 && appendTree.TextBefore(7) == 28 && appendTree.Check() is null,
                         $"records put in at the end of the last change piece extend it (appendToNode): {appendTree.PieceCount} pieces");

        // bookmark name counts (VS Code textModel.ts _decorations: id -> node): duplicate names, a name deleted then put back,
        // a change failing halfway (the counts rebuilt), each lookup as a walk over Bookmarks() finds it
        {
            var marks = new DocxBlockRecordTree(DocxBlockRecordTree.BuildOriginal([1, 1, 1, 1, 1, 1], [0, 1, 2, 3, 4, 5], 6, [], [], [], [],
                bookmarks: [(1, "a"), (3, "a"), (4, "b")]));
            DocxBlockRecordTree.NewBlocks Plain(params (int Block, string Name)[] bookmarks) => new([1], [1], [], [], [], [], Bookmarks: bookmarks);
            int? Walked(string name) => marks.Bookmarks().Where(b => b.Name == name).Select(b => (int?)b.Block).FirstOrDefault();
            var seen = new List<string>();
            void Look(string what, string name, int? expected)
            {
                int? found = marks.BlockOfBookmark(name);
                if (found != expected || found != Walked(name)) seen.Add($"{what}: {name} at {found}, expected {expected}, walk {Walked(name)}");
            }
            Look("start", "a", 1); Look("start", "b", 4); Look("start", "c", null);
            marks.Replace(1, 1, Plain());                   // the first "a" goes: the duplicate answers
            Look("first of two deleted", "a", 3);
            marks.Replace(3, 1, Plain());                   // the second goes too
            Look("both deleted", "a", null);
            marks.Replace(2, 0, Plain((0, "a")));           // put back
            Look("put back", "a", 2); Look("put back", "b", 5);
            marks.FailAfterDeleteForTest = () => throw new InvalidOperationException("test");
            try { marks.Replace(2, 1, Plain()); } catch (InvalidOperationException) { }
            marks.FailAfterDeleteForTest = null;
            Look("after a failed change", "a", 2); Look("after a failed change", "b", 5);
            marks.Replace(2, 1, Plain());
            Look("deleted after the failure", "a", null);
            TestReport.Check(seen.Count == 0, $"bookmark lookups by name: duplicates, delete and put back, a failed change ({string.Join("; ", seen)})");
        }

        // the original buffer is shared and never written: a tree started from it changes facts and list runs of its own
        byte[] RunOf(params (int NumId, int Level)[] items) => DocxListFunctionTest.RunOf(Lists, items);
        DocxIndexAnchor[] anchors = [new(0, 0, -1, WordDocumentBlockKind.Paragraph, null, RunOf((1, 0))), new(2, 2, 1, WordDocumentBlockKind.Paragraph, "A", RunOf((1, 0), (2, 1))),
                                     new(4, 4, 3, WordDocumentBlockKind.Paragraph, "B", RunOf((3, 0)))];
        DocxBlockRecordTree.OriginalRecords original = DocxBlockRecordTree.BuildOriginal([1, 1, 1, 1, 1, 1], [0, 1, 2, 3, 4, 5], 6, [], [], [], anchors);
        var started = new DocxBlockRecordTree(original);
        static string Text(byte[]? run) => run is null ? "-" : Convert.ToHexString(run);
        string Facts(DocxBlockRecordTree t) => string.Join("|", Enumerable.Range(0, t.Total.Anchors).Select(t.AnchorAt).Select(a => $"{a.FirstBlock}:{a.PreviousStyleId}:{Text(a.ListRun)}"));
        string untouched = Facts(new DocxBlockRecordTree(original));
        started.SetAnchorFacts(2, new DocxBlockRecordTree.AnchorFacts(WordDocumentBlockKind.Paragraph, "changed", null, -1));
        started.ListItemsChangedIn(4);
        started.ListItemsChangedIn(0);
        started.SetListRun(0, RunOf((1, 0), (1, 1)));
        started.Replace(1, 1, [3], [], []);
        int ownBefore = started.OwnOriginalFactsForTest;
        started.Replace(2, 2, [3], [], []);      // original record 2 (an anchor with own facts) leaves the tree: its own facts go
        int ownAfter = started.OwnOriginalFactsForTest;
        var second = new DocxBlockRecordTree(original);
        TestReport.Check(ownAfter == ownBefore - 1 && Facts(second) == untouched && Facts(started) != untouched && started.Check() is null && second.Check() is null,
                         $"a tree over the shared original buffer writes nothing into it ({Facts(second)} vs {untouched}; the edited tree {Facts(started)}; own facts {ownBefore} -> {ownAfter})");
    }

    /// <summary>What the blocks of each anchor of <paramref name="model"/> do to the lists: up to the next one.</summary>
    private static Dictionary<int, byte[]> RunsOf(List<Block> model)
    {
        var runs = new Dictionary<int, byte[]>();
        for (int i = 0; i < model.Count;)
        {
            int anchor = i;
            var items = new List<(int, int)>();
            do items.AddRange(model[i++].Items); while (i < model.Count && model[i].Anchor is null);
            if (model[anchor].Anchor is not null) runs[anchor] = DocxListFunctionTest.RunOf(Lists, items);
        }
        return runs;
    }

    private static int Unread(DocxBlockRecordTree tree) => tree.Anchors().Count(anchor => anchor.ListRun is null);

    /// <summary>Reads the spans the edits left unread, as the block table does: the first first.</summary>
    private static void ReadListSpans(DocxBlockRecordTree tree, List<Block> model)
    {
        Dictionary<int, byte[]> runs = RunsOf(model);
        int last = tree.Total.Anchors - 1;
        while (tree.FirstUnreadListSpan(last) is { } unread) tree.SetListRun(unread, runs[tree.BlockOfAnchor(unread)]);
        if (tree.AnchorAt(last).ListRun is null) tree.SetListRun(last, runs[tree.BlockOfAnchor(last)]);
    }

    private static DocxBlockRecordTree.NewBlocks NewBlocksOf(List<Block> blocks, bool listItems = false) =>
        new(blocks.Select(b => b.Length).ToArray(), blocks.Select(b => b.Bytes).ToArray(), Headings(blocks), Pages(blocks),
            blocks.SelectMany((b, i) => b.Notes.Select(n => new DocxBlockRecordTree.NoteRecord(i, n.Kind, n.Id, n.Numbered))).ToArray(),
            blocks.Select((b, i) => (i, b.Anchor)).Where(x => x.Anchor is not null).Select(x => (x.i, x.Anchor! with { ListRun = RunsOf(blocks)[x.i] })).ToArray(), ListItems: listItems);

    private static long[] Starts(List<Block> model)
    {
        var starts = new long[model.Count + 1];
        starts[0] = Origin;
        for (int i = 0; i < model.Count; i++) starts[i + 1] = starts[i] + model[i].Bytes;
        return starts;
    }

    private static IEnumerable<WordDocumentHeading> Headings(List<Block> blocks) =>
        blocks.Select((b, i) => (b, i)).Where(x => x.b.Heading is not null).Select(x => new WordDocumentHeading(x.i, 1, x.b.Heading!));

    private static IEnumerable<WordDocumentPageAnchor> Pages(List<Block> blocks) =>
        blocks.SelectMany((b, i) => Enumerable.Range(0, b.Pages).Select(k => new WordDocumentPageAnchor(i, k == 0, 0)));

    private static IEnumerable<DocxNoteReference> Notes(List<Block> blocks)
    {
        int foot = 0, end = 0;
        for (int i = 0; i < blocks.Count; i++)
            foreach (var n in blocks[i].Notes)
                yield return new DocxNoteReference(i, n.Kind, n.Id, !n.Numbered ? 0 : n.Kind == WordDocumentNoteKind.Footnote ? ++foot : ++end);
    }

    private static DocxIndexAnchor[] AnchorList(List<Block> blocks, long[] starts)
    {
        Dictionary<int, byte[]> runs = RunsOf(blocks);
        return blocks.Select((b, i) => (b, i)).Where(x => x.b.Anchor is not null)
              .Select(x => new DocxIndexAnchor(x.i, starts[x.i], x.i > 0 ? starts[x.i - 1] : -1, x.b.Anchor!.PreviousBlockKind, x.b.Anchor.PreviousStyleId, runs[x.i]))
              .ToArray();
    }

    private static string? Compare(DocxBlockRecordTree tree, List<Block> model, Random random)
    {
        if (tree.Check() is { } broken) return broken;
        if (tree.BlockCount != model.Count) return $"{tree.BlockCount} blocks, model {model.Count}";
        long[] starts = Starts(model);
        for (int k = 0; k < 20; k++)
        {
            int block = random.Next(0, model.Count);
            if (tree.TextLengthOf(block) != model[block].Length) return $"block {block} length";
            if (tree.TextBefore(block) != model.Take(block).Sum(b => (long)b.Length)) return $"text before {block}";
            if (tree.OffsetOf(block) != starts[block]) return $"offset of {block}";
        }
        if (tree.OffsetOf(model.Count) != starts[model.Count]) return "body end";
        int[] totals = new int[(model.Count + 63) / 64];
        for (int i = 0; i < model.Count; i++) totals[i / 64] += model[i].Length;
        if (!tree.GroupTotals(64).SequenceEqual(totals)) return "group totals";
        if (string.Join("|", tree.Headings().Select(h => $"{h.BlockIndex}:{h.Text}")) != string.Join("|", Headings(model).Select(h => $"{h.BlockIndex}:{h.Text}"))) return "headings";
        WordDocumentPageAnchor[] expected = Pages(model).Select((p, i) => p with { PageIndex = i + 1 }).ToArray();
        if (!tree.PageAnchors().SequenceEqual(expected)) return "page breaks";
        DocxNoteReference[] notes = Notes(model).ToArray();
        if (!tree.NoteReferences().SequenceEqual(notes)) return "note references";
        for (int k = 0; k < 10 && notes.Length > 0; k++)
        {
            int i = random.Next(notes.Length);
            if (tree.NoteAt(i) != notes[i]) return $"note {i}";
            int block = random.Next(model.Count);
            if (!tree.NotesInBlocks(block, Math.Min(model.Count - 1, block + 30)).SequenceEqual(notes.Where(n => n.BlockIndex >= block && n.BlockIndex <= block + 30))) return $"notes in blocks {block}..";
        }
        DocxIndexAnchor[] anchors = AnchorList(model, starts);
        DocxIndexAnchor[] treeAnchors = tree.Anchors();
        if (treeAnchors.Length != anchors.Length) return $"{treeAnchors.Length} anchors, model {anchors.Length}";
        for (int i = 0; i < anchors.Length; i++)
        {
            DocxIndexAnchor a = anchors[i], b = treeAnchors[i];
            if (a.FirstBlock != b.FirstBlock || a.Offset != b.Offset || (a.FirstBlock > 0 && a.PreviousBlockOffset != b.PreviousBlockOffset) || a.PreviousStyleId != b.PreviousStyleId
                || (b.ListRun is { } run && !run.AsSpan().SequenceEqual(a.ListRun)))
                return $"anchor {i}";
            if (tree.AnchorsBefore(a.FirstBlock + 1) != i + 1) return $"anchors before {a.FirstBlock + 1}";
        }
        // what stands before an anchor in the lists, as counting every item before it finds it
        int at = random.Next(anchors.Length);
        if (tree.FirstUnreadListSpan(at) is null
            && DocxListFunctionTest.DifferenceAt(Lists, model.Take(anchors[at].FirstBlock).SelectMany(b => b.Items), tree.ListStartOf(at)) is { } wrong) return $"before anchor {at}: {wrong}";
        return null;
    }
}
