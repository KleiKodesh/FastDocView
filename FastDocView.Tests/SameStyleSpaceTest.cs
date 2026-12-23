using System.Text.RegularExpressions;
using FastDocView;

namespace FastDocView.Tests;

/// <summary>
/// "Don't add space between paragraphs of the same style" on both of two paragraphs, on one, over a table's cells, in a box, and the space at
/// the top of a page, for every format: LibreOffice's rule (sw/source/core/layout/flowfrm.cxx SwFlowFrame::CalcUpperSpace,
/// CalcAddLowerSpaceAsLastInTableCell, lcl_PartiallyCollapseUpper; frmtool.cxx GetSpacingValuesOfFrame). The pairs also as LibreOffice
/// 24.2.7 lays the .docx and .odt out; what its later source adds (cells, a page's top) is by reading. Fixtures:
/// test-data/paged-spacing/make-same-style-space-fixture.py.
/// </summary>
internal static class SameStyleSpaceTest
{
    // pair (30 pt after, 20 pt before) -> what is left where the larger space counts, and where the sum does
    private static readonly (string pair, int larger, int sum)[] Pairs =
    [
        ("both", 0, 0), ("first", 20, 20), ("second", 30, 50), ("none", 30, 50), ("first, none before,", 0, 0), ("no style", 0, 0), ("default style", 0, 0),
        ("two styles", 30, 50), ("from style", 0, 0), ("from style, first off,", 30, 50),
    ];

    // a continuous section is a section of LibreOffice's own; an .odt's text:section edges are not in the index (NOTES.md)
    private static readonly (string pair, int larger, int sum)[] WordPairs =
        [.. Pairs, ("box both", 0, 0), ("box first", 20, 20), ("box second", 30, 50), ("box none", 30, 50), ("section", 30, 50)];

    private static readonly (string text, int before, int after)[] Table =
        [("before the table", 0, 30), ("cell one", 0, 0), ("cell two", 0, 0), ("row two, one", 0, 0), ("row three, another style", 20, 0), ("after the table", 20, 0)];

    private static readonly (string pair, int larger, int sum)[] MorePairs =
    [
        ("first larger", 40, 0), ("second larger", 30, 0), ("none larger", 40, 0), ("auto first", 40, 0), ("auto both", 0, 0), ("auto none", 14, 0), ("unknown style", 0, 0), ("control", 0, 0),
    ];

    private static readonly (string text, int before, int after)[] MoreTables =
        [.. new[] { "Same", "Normal" }.SelectMany(style => new (string, int, int)[]
        {
            (style == "Same" ? "table one, before" : "table two, before", 0, 30), ($"{style} cell one", 0, 0), ($"{style} cell two", 0, 0), ($"{style} row two, one", 0, 0),
            ($"{style} row three, two paragraphs", 0, 0), ($"{style} the second", 0, 30), (style == "Same" ? "table one, after" : "table two, after", 20, 0),
        })];

    // the first paragraph of a page (40 pt before, 30 pt after the one above it): the pages view takes a drawn space above off itself
    private static (string text, int before, int after)[] PageTops(int mode) =>
    [
        ("text start", 20, 0), ("break first two", mode == 15 ? 0 : 10, 0), ("break second two", 0, 0), ("break other two", mode == 15 ? 0 : 40, 0),
        ("page section two", 40, 0), ("go on two", 0, 0), ("go on three", 20, 0),
    ];

    public static void Run()
    {
        string samples = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-spacing");
        Check(Path.Combine(samples, "same-style-space-v1.docx"), WordPairs, [.. Table, ("page two", 0, 0)], isSum: false);
        Check(Path.Combine(samples, "same-style-space-sum-v1.docx"), WordPairs, [.. Table, ("page two", 0, 0)], isSum: true);
        foreach (int mode in new[] { 15, 14, 12 }) Check(Path.Combine(samples, $"same-style-space-more-{mode}-v1.docx"), MorePairs, MoreTables, isSum: false);
        foreach (int mode in new[] { 15, 14 }) Check(Path.Combine(samples, $"same-style-space-page-{mode}-v1.docx"), [], PageTops(mode), isSum: false);
        Check(Path.Combine(samples, "same-style-space-word-v1.rtf"), WordPairs, [.. Table, ("page two", 0, 0)], isSum: false);
        Check(Path.Combine(samples, "same-style-space-word-sum-v1.rtf"), WordPairs, [.. Table, ("page two", 20, 0)], isSum: true);
        // .doc: a box's paragraphs are boxes of their own to us, not compared
        Check(Path.Combine(samples, "same-style-space-word-v1.doc"), WordPairs.Where(pair => !pair.pair.StartsWith("box")).ToArray(), [.. Table, ("page two", 0, 0)], isSum: false);
        Check(Path.Combine(samples, "same-style-space-word-more-v1.doc"), MorePairs, MoreTables, isSum: false);
        Check(Path.Combine(samples, "same-style-space-v1.odt"), Pairs, [.. Table, ("page two", 20, 0)], isSum: false);
        Check(Path.Combine(samples, "same-style-space-sum-v1.odt"), Pairs, [.. Table, ("page two", 20, 0)], isSum: true);
    }

    private static void Check(string path, (string pair, int larger, int sum)[] pairs, (string text, int before, int after)[] table, bool isSum)
    {
        using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(path);
        while (!document.IsIndexComplete) document.ScanAhead(1000);
        // block by block: what a window drawn alone shows must not depend on the blocks beside it
        string html = string.Concat(Enumerable.Range(0, document.BlockCount).Select(block => document.RenderBlocks(block, 1)[0].Html));
        string whole = string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html));
        var wrong = new List<string>();
        foreach ((string pair, int larger, int sum) in pairs)
        {
            double after = SpaceOf(html, pair + " one").after, before = SpaceOf(html, pair + " two").before;
            double gap = isSum || pair.StartsWith("box") ?          // a box: padding, which never merges
after + before : Math.Max(after, before);
            if (!(Math.Abs(gap - (isSum ? sum : larger)) <= 0.6)) wrong.Add($"{pair}: {after} + {before}, LibreOffice {(isSum ? sum : larger)}");
        }
        foreach ((string text, int before, int after) in table)
            if (SpaceOf(html, text) is var space && !(Math.Abs(space.before - before) <= 0.6 && Math.Abs(space.after - after) <= 0.6)) wrong.Add($"{text}: {space.before} / {space.after}, LibreOffice {before} / {after}");
        TestReport.Check(wrong.Count == 0, $"{Path.GetFileName(path)}: the space between paragraphs of one style as in LibreOffice {string.Join("; ", wrong)}");
        TestReport.Check(html == whole, $"{Path.GetFileName(path)}: the same HTML block by block and in one window");
    }

    /// <summary>The space a paragraph leaves above and below: its margins, or in a box its padding (towards the box's own line that is the border's distance, 1 pt).</summary>
    private static (double before, double after) SpaceOf(string html, string text)
    {
        Match paragraph = Regex.Match(html, "<(?:p|h[1-6])\\b([^>]*)>(?:(?!</p>).)*?>?" + Regex.Escape(text) + "<", RegexOptions.Singleline);
        if (!paragraph.Success) return (double.NaN, double.NaN);
        string css = paragraph.Groups[1].Value;
        double Points(string pattern) => Regex.Match(css, pattern) is { Success: true } match ? double.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture) : 0;
        double before = Points("margin-top:([-\\d.]+)pt"), after = Points("margin-bottom:([-\\d.]+)pt");
        Match padding = Regex.Match(css, "padding:([\\d.]+)pt [\\d.]+pt ([\\d.]+)pt");
        if (padding.Success)
        {
            before += Math.Max(0, double.Parse(padding.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture));
            after += Math.Max(0, double.Parse(padding.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture));
        }
        return (before, after);
    }
}
