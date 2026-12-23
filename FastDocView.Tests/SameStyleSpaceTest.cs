using System.Text.RegularExpressions;
using FastDocView;

namespace FastDocView.Tests;

/// <summary>
/// "Don't add space between paragraphs of the same style" on both of two paragraphs, on one, over a table's cells, in a box and in a story, for
/// every format: the space our HTML leaves against the one Word leaves (test-data/paged-spacing/make-same-style-space-fixture.py; Word's
/// numbers: word-pdf.yml with paragraphInfo, the difference between two lines' tops less the line's height).
/// </summary>
internal static class SameStyleSpaceTest
{
    // pair -> what Word leaves where the larger space counts, and where the sum does
    private static readonly (string pair, int larger, int sum)[] Pairs =
    [
        ("both", 0, 0), ("first", 0, 20), ("second", 30, 30), ("none", 30, 50), ("first, none before,", 0, 0), ("no style", 0, 0), ("default style", 0, 0),
        ("two styles", 30, 50), ("from style", 0, 0), ("from style, first off,", 30, 30), ("box both", 0, 0), ("box first", 0, 20), ("box second", 30, 30), ("box none", 30, 50),
        ("section", 0, 0),
    ];

    // .doc: Word's own save keeps the cells' spaces (word-pdf.yml with saveAs doc); a box's paragraphs are boxes of their own to us, not compared
    private static readonly (string text, int before, int after)[] DocTable =
        [("before the table", 0, 0), ("cell one", 20, 30), ("cell two", 20, 30), ("row two, one", 20, 30), ("row three, another style", 20, 30), ("after the table", 20, 0)];

    // .odt: LibreOffice's rule (sw/source/core/layout/flowfrm.cxx SwFlowFrame::CalcUpperSpace, CalcAddLowerSpaceAsLastInTableCell; frmtool.cxx
    // GetSpacingValuesOfFrame); the pairs also as LibreOffice 24.2.7 lays the files out. Its "section" keeps the space (30 / 50), ours does not: NOTES.md
    private static readonly (string pair, int larger, int sum)[] OdtPairs =
    [
        ("both", 0, 0), ("first", 20, 20), ("second", 30, 50), ("none", 30, 50), ("first, none before,", 0, 0), ("no style", 0, 0), ("default style", 0, 0),
        ("two styles", 30, 50), ("from style", 0, 0), ("from style, first off,", 30, 50),
    ];
    private static readonly (string text, int before, int after)[] OdtTable =
        [("before the table", 0, 30), ("cell one", 0, 0), ("cell two", 0, 0), ("row two, one", 0, 0), ("row three, another style", 20, 0), ("after the table", 20, 0)];

    private static readonly (string pair, int larger, int sum)[] MorePairs =
    [
        ("first larger", 10, 0), ("second larger", 30, 0), ("none larger", 40, 0), ("auto first", 26, 0), ("auto both", 0, 0), ("auto none", 14, 0), ("unknown style", 0, 0), ("control", 0, 0),
    ];

    // paragraph -> its space before and after beside a cell's edge, as Word lays the table out
    private static readonly (string text, int before, int after)[] Table =
    [
        ("before the table", 0, 0), ("cell one", 0, 0), ("cell two", 0, 30), ("row two, one", 20, 0), ("row three, another style", 20, 0), ("after the table", 20, 0),
    ];

    private static readonly (string text, int before, int after)[] MoreTables =
    [
        ("table one, before", 0, 0), ("Same cell one", 0, 0), ("Same cell two", 0, 30), ("Same row two, one", 20, 0), ("Same row three, two paragraphs", 20, 0), ("Same the second", 0, 30), ("table one, after", 20, 0),
        ("table two, before", 0, 0), ("Normal cell one", 0, 0), ("Normal cell two", 0, 0), ("Normal row two, one", 0, 0), ("Normal row three, two paragraphs", 0, 0), ("Normal the second", 0, 30), ("table two, after", 0, 0),
    ];

    public static void Run()
    {
        string samples = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-spacing");
        Check(Path.Combine(samples, "same-style-space-v1.docx"), Pairs, Table, isSum: false);
        Check(Path.Combine(samples, "same-style-space-sum-v1.docx"), Pairs, Table, isSum: true);
        foreach (int mode in new[] { 15, 14, 12 }) Check(Path.Combine(samples, $"same-style-space-more-{mode}-v1.docx"), MorePairs, MoreTables, isSum: false);
        Check(Path.Combine(samples, "same-style-space-word-v1.rtf"), Pairs, Table, isSum: false);
        Check(Path.Combine(samples, "same-style-space-word-sum-v1.rtf"), Pairs, Table, isSum: true);
        Check(Path.Combine(samples, "same-style-space-word-v1.doc"), Pairs.Where(pair => !pair.pair.StartsWith("box")).ToArray(), DocTable, isSum: false);
        Check(Path.Combine(samples, "same-style-space-v1.odt"), OdtPairs, OdtTable, isSum: false);
        Check(Path.Combine(samples, "same-style-space-sum-v1.odt"), OdtPairs, OdtTable, isSum: true);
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
            if (Math.Abs(gap - (isSum ? sum : larger)) > 0.6) wrong.Add($"{pair}: {after} + {before}, Word {(isSum ? sum : larger)}");
        }
        foreach ((string text, int before, int after) in table)
            if (SpaceOf(html, text) is var space && (Math.Abs(space.before - before) > 0.6 || Math.Abs(space.after - after) > 0.6)) wrong.Add($"{text}: {space.before} / {space.after}, Word {before} / {after}");
        TestReport.Check(wrong.Count == 0, $"{Path.GetFileName(path)}: the space between paragraphs of one style as in {(path.EndsWith(".odt") ? "LibreOffice" : "Word")} {string.Join("; ", wrong)}");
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
