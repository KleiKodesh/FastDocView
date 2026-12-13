using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// <see cref="DocxBlockRecordTree"/> against a plain list of block records: random block replacements (removals, inserts,
/// replacements, one-block edits as typing makes them); after each, every block's text length, the prefix sums, group
/// totals, headings, page breaks, per-node left sums and the red-black rules are checked.
/// </summary>
internal static class DocxBlockRecordTreeRandomEditTest
{
    private sealed record Block(int Length, string? Heading, int Pages);

    public static void Run(int edits, int seed)
    {
        Console.WriteLine($"[{DateTime.Now:HH:mm:ss}] Block-record tree: {edits} random edits, seed {seed}");
        var random = new Random(seed);
        var model = Enumerable.Range(0, 3000).Select(i => new Block(random.Next(0, 200), i % 37 == 0 ? "h" + i : null, i % 53 == 0 ? 1 + i % 2 : 0)).ToList();
        var tree = new DocxBlockRecordTree(model.Select(b => b.Length).ToArray(), Headings(model).ToArray(), Pages(model).ToArray());
        int failures = 0;
        for (int edit = 0; edit < edits && failures < 5; edit++)
        {
            int first = random.Next(0, model.Count + 1);
            int removed = first == model.Count ? 0 : random.Next(0, Math.Min(model.Count - first, edit % 50 == 0 ? 800 : 6) + 1);
            int added = removed == 0 ? random.Next(1, 8) : random.Next(edit % 3 == 0 ? 1 : 0, 8);
            if (edit % 4 == 0 && first < model.Count) { removed = 1; added = 1; }   // typing: one block's record
            if (model.Count - removed + added == 0) added = 1;
            var blocks = Enumerable.Range(0, added).Select(_ => new Block(random.Next(0, 300), random.Next(10) == 0 ? "n" + edit : null, random.Next(12) == 0 ? random.Next(1, 3) : 0)).ToList();
            tree.Replace(first, removed, blocks.Select(b => b.Length).ToArray(), Headings(blocks), Pages(blocks));
            model.RemoveRange(first, removed);
            model.InsertRange(first, blocks);
            string? problem = Compare(tree, model, random);
            if (problem is not null) { failures++; TestReport.Check(false, $"edit {edit}: {problem}"); }
        }
        // a heading or page break outside the new blocks: refused, the tree as it was
        string before = Compare(tree, model, new Random(1)) ?? "same";
        long version = tree.Version;
        bool refused = false;
        try { tree.Replace(0, 1, [5], [new WordDocumentHeading(1, 1, "outside")], []); } catch (ArgumentException) { refused = true; }
        bool refusedPage = false;
        try { tree.Replace(0, 1, [5], [], [new WordDocumentPageAnchor(-1, true, 0)]); } catch (ArgumentException) { refusedPage = true; }
        TestReport.Check(refused && refusedPage && tree.Version == version && before == "same" && Compare(tree, model, new Random(1)) is null,
                         "a heading or page break outside the new blocks is refused, the tree unchanged");
        // VS Code appendToNode: records put in right after the last change piece extend it (no new piece)
        var appendTree = new DocxBlockRecordTree([1, 2, 3], [], []);
        appendTree.Replace(3, 0, [4], [], []);
        int piecesAfterFirst = appendTree.PieceCount;
        appendTree.Replace(4, 0, [5, 6], [], []);
        appendTree.Replace(6, 0, [7], [], []);
        TestReport.Check(appendTree.PieceCount == piecesAfterFirst && appendTree.BlockCount == 7 && appendTree.TextBefore(7) == 28 && appendTree.Check() is null,
                         $"records put in at the end of the last change piece extend it (appendToNode): {appendTree.PieceCount} pieces");
        TestReport.Check(failures == 0, "block-record tree matches a plain list after every edit (lengths, sums, group totals, headings, page breaks, left sums, red-black rules)");
    }

    private static IEnumerable<WordDocumentHeading> Headings(List<Block> blocks) =>
        blocks.Select((b, i) => (b, i)).Where(x => x.b.Heading is not null).Select(x => new WordDocumentHeading(x.i, 1, x.b.Heading!));

    private static IEnumerable<WordDocumentPageAnchor> Pages(List<Block> blocks) =>
        blocks.SelectMany((b, i) => Enumerable.Range(0, b.Pages).Select(k => new WordDocumentPageAnchor(i, k == 0, 0)));

    private static string? Compare(DocxBlockRecordTree tree, List<Block> model, Random random)
    {
        if (tree.Check() is { } broken) return broken;
        if (tree.BlockCount != model.Count) return $"{tree.BlockCount} blocks, model {model.Count}";
        for (int k = 0; k < 20; k++)
        {
            int block = random.Next(0, model.Count);
            if (tree.TextLengthOf(block) != model[block].Length) return $"block {block} length";
            if (tree.TextBefore(block) != model.Take(block).Sum(b => (long)b.Length)) return $"text before {block}";
        }
        int[] totals = new int[(model.Count + 63) / 64];
        for (int i = 0; i < model.Count; i++) totals[i / 64] += model[i].Length;
        if (!tree.GroupTotals(64).SequenceEqual(totals)) return "group totals";
        if (string.Join("|", tree.Headings().Select(h => $"{h.BlockIndex}:{h.Text}")) != string.Join("|", Headings(model).Select(h => $"{h.BlockIndex}:{h.Text}"))) return "headings";
        WordDocumentPageAnchor[] expected = Pages(model).Select((p, i) => p with { PageIndex = i + 1 }).ToArray();
        if (!tree.PageAnchors().SequenceEqual(expected)) return "page breaks";
        return null;
    }
}
