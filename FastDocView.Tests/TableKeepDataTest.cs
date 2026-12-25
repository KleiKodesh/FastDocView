using System.Text.RegularExpressions;

namespace FastDocView.Tests;

/// <summary>
/// What the paged view's kept tables go by (docs/paged-view/PAGINATION-CONTRACT.md §3): data-row-keep on each row whose first
/// paragraph keeps, and the compatibility mode Word opens the file in, for .docx, .doc, .rtf and .odt. The files are the ones
/// Word's pages were read from (test-data/paged-tables, make-table-keep-fixtures.py); where rows go is wordPagesCheck.mjs's part.
/// </summary>
public static class TableKeepDataTest
{
    public static void Run()
    {
        TestReport.Step("Kept tables: data-row-keep and the compatibility mode, .docx / .doc / .rtf / .odt");
        const string formats = "Kept 48K, KeptByStyle 48K, Over64Rows 130K, SecondCell 48-, AllButLast 47K 1-, PlainHeader 1- 47K, TitleShort 48K, TitleFull 60K, TitleTall 64K";
        Check("table-keep-formats-mode-15-v1.docx", 15, formats);
        Check("table-keep-formats-no-mode-v1.docx", 12, formats);
        Check("table-keep-formats-no-mode-word-v1.doc", 11, formats);
        Check("table-keep-formats-no-mode-word-v1.rtf", 11, formats);
        // the rows of an .odt keep only where its settings.xml says so (TableRowKeep), which Word does not write and LibreOffice does
        Check("table-keep-formats-no-mode-word-v1.odt", 15, "Kept 48-, KeptByStyle 48-, Over64Rows 130-, TitleFull 60-");
        // a keep that a style gives a paragraph with formatting of its own is marked as such: the table does not keep as one then (pagedFlow.ts keepsAsOne)
        TestReport.Check(KeepsByStyle("TitleByStyle") == 60 && KeepsByStyle("TitleByStyleOnly") == 0 && KeepsByStyle("TitleUpTo64") == 0,
            $"table-row-rules-v1.docx: data-row-keep=\"style\" on the 60 rows whose paragraphs have a spacing of their own beside the style ({KeepsByStyle("TitleByStyle")}), on none with the style alone ({KeepsByStyle("TitleByStyleOnly")}) or that keep themselves ({KeepsByStyle("TitleUpTo64")})");
        // the first cell's first paragraph: empty, after a grid gap (w:gridBefore), hidden in a merged cell; the second line does not count
        Check("table-keep-rules-mode-11-v1.docx", 11, "SecondLine 24-, FirstLine 24K, EmptyKeeps 48K, EmptyPlain 48-, GridBefore 48K, MergedKeeps 48K, MergedPlain " + string.Join(" ", Enumerable.Repeat("1K 1-", 24)));
        Check("table-keep-rules-mode-14-v1.docx", 14, "FirstRows 20K 28-, TwoHeaders 2- 46K, KeptHeader 48K");
        // the last row keeps like any other, and a cell merged into the one above decides its row's keep, in all four formats
        foreach ((string file, int mode) in new[] { ("table-keep-last-rows-v1.docx", 15), ("table-keep-last-rows-no-mode-v1.docx", 12), ("table-keep-last-rows-word-v1.doc", 11), ("table-keep-last-rows-word-v1.rtf", 11), ("table-keep-last-rows-libreoffice-v1.odt", 15) })
            Check(file, mode, "LastKeeps 37- 1K, LastTwoKeep 36- 2K, AllKeepFit 38K, AllKeepOneMore 39K, LastPlain 37K 1-, OneRow 1K, "
                  // (LibreOffice saves the hidden cell of a vertical merge empty)
                  + (file.EndsWith(".odt") ? $"MergedFirstKeeps {string.Join(" ", Enumerable.Repeat("1K 1-", 24))}, " : "MergedFirstKeeps 48K, ") + "MergedFirstPlain 48-");
        Check("table-keep-last-rows-word-v1.odt", 15, "LastKeeps 38-, AllKeepFit 38-, OneRow 1-");
        NestedTableFirst();
    }

    private static string Fixture(string file) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-tables", file));

    private static List<string> Blocks(string file, out int? mode)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(Fixture(file), new WordIndexPolicy { ForcedMode = WordIndexMode.InMemory });
        while (!document.IsIndexComplete) document.ScanAhead(1000);
        mode = (document as IWordDocumentWithCompatibilityMode)?.WordCompatibilityMode;
        return document.RenderBlocks(0, document.BlockCount).Select(block => block.Html).ToList();
    }

    // the rows of each case ("<case> row <n>" is a row's text) in runs: 47K 1- = 47 rows that keep, one that does not
    private static void Check(string file, int expectedMode, string expected)
    {
        if (!File.Exists(Fixture(file))) { TestReport.Check(false, $"test-data/paged-tables/{file} present"); return; }
        var keeps = new Dictionary<string, List<char>>();
        List<string> blocks = Blocks(file, out int? mode);
        foreach (string html in blocks)
            foreach (Match row in Regex.Matches(html, "<tr([^>]*)>(.*?)</tr>", RegexOptions.Singleline))
            {
                Match name = Regex.Match(row.Groups[2].Value, @">(\w+) row \d+");
                if (!name.Success) continue;
                if (!keeps.TryGetValue(name.Groups[1].Value, out List<char>? rows)) keeps[name.Groups[1].Value] = rows = [];
                rows.Add(row.Groups[1].Value.Contains("data-row-keep") ? 'K' : '-');
            }
        TestReport.Check(mode == expectedMode, $"{file}: compatibility mode {expectedMode} (got {mode?.ToString() ?? "none"})");
        foreach (string one in expected.Split(", "))
        {
            string name = one[..one.IndexOf(' ')], got = keeps.TryGetValue(name, out List<char>? rows) ? Runs(rows) : "no rows";
            TestReport.Check(got == one[(name.Length + 1)..], $"{file} {name}: rows keep {one[(name.Length + 1)..]} (got {got})");
        }
    }

    private static string Runs(List<char> rows)
    {
        var runs = new List<(char Keep, int Count)>();
        foreach (char keep in rows)
            if (runs.Count > 0 && runs[^1].Keep == keep) runs[^1] = (keep, runs[^1].Count + 1);
            else runs.Add((keep, 1));
        return string.Join(" ", runs.Select(run => $"{run.Count}{run.Keep}"));
    }

    private static int KeepsByStyle(string name) => Blocks("table-row-rules-v1.docx", out _).Sum(html => Regex.Matches(html, $"<tr[^>]* data-row-keep=\"style\"[^>]*>(?:(?!</tr>).)*>{name} row", RegexOptions.Singleline).Count);

    // a table nested first in the cell: no text frame there, the row does not keep whatever the paragraphs say (LibreOffice tabfrm.cxx SwRowFrame::ShouldRowKeepWithNext)
    private static void NestedTableFirst()
    {
        int KeepingRows(string file, string text) => Blocks(file, out _).Where(html => html.Contains(text)).Sum(html => Regex.Matches(html, "<tr[^>]* data-row-keep").Count);
        foreach ((string file, string name) in new[] { ("table-keep-nested-v1.docx", "NestedFree"), ("table-keep-more-rules-v1.docx", "NestedAlone") })
            TestReport.Check(KeepingRows(file, name) == 0, $"{file} {name}: a table first in the cell, no row keeps ({KeepingRows(file, name)})");
    }
}
