using System.Globalization;
using System.Text.RegularExpressions;

namespace FastDocView.Tests;

/// <summary>
/// Contextual spacing (test-data/paged-spacing/make-contextual-spacing-fixture.py): a paragraph with it has no space of its own beside a paragraph of its style, and the
/// other one's space stays. LibreOffice does: flowfrm.cxx SwFlowFrame::CalcUpperSpace, frmtool.cxx GetSpacingValuesOfFrame (measured in its PDF of the same files, NOTES.md).
/// </summary>
public static class ContextualSpacingTest
{
    /// <summary>A case's words, and what each has above and below it in points.</summary>
    private static readonly (string Case, string Spaces)[] Expected =
    [
        ("samesmallboth", "A 6 0, B 0 4"), ("samesmallfirst", "A 6 0, B 14 4"), ("samesmallsecond", "A 6 10, B 0 4"), ("samesmallnone", "A 6 10, B 14 4"),
        ("samelargeboth", "A 6 0, B 0 4"), ("samelargefirst", "A 6 0, B 14 4"), ("samelargesecond", "A 6 18, B 0 4"), ("samelargenone", "A 6 18, B 14 4"),
        ("othersmallboth", "A 6 10, B 14 4"), ("otherlargefirst", "A 6 18, B 14 4"), ("otherlargesecond", "A 6 18, B 14 4"),
        // the two spaces after differ: nothing is taken back, so neither paragraph lies over the other
        ("unequalzero", "A 0 0, B 0 10"), ("unequalmore", "A 0 0, B 0 16"), ("unequalless", "A 0 0, B 0 4"), ("three", "A 2 0, B 0 0, C 0 9"), ("lastout", "A 2 0, B 0 15, C 4 9"),
        ("bystyle", "A 8 0, B 0 10"), ("bystylespaced", "A 8 0, B 0 10"), ("bystyleoffsecond", "A 8 0, B 8 10"),
        // no style named is the default one
        ("nostyle", "A 0 0, B 0 4"), ("normalnamed", "A 0 0, B 0 4"),
        ("autoboth", "A 14 0, B 0 14"), ("autofirst", "A 14 0, B 14 14"), ("autosecond", "A 14 14, B 0 14"), ("list", "A 6 0, B 0 4"), ("listone", "A 6 0, B 0 4"), ("listsecond", "A 6 10, B 0 4"),
        ("cellboth", "A 6 0, B 0 4"), ("cellfirst", "A 6 0, B 14 4"), ("cellsecond", "A 6 10, B 0 4"), ("cellnone", "A 6 10, B 14 4"),
        // in one box the space between the two is its padding
        ("box", "A 6 0, B 0 4"), ("boxfirst", "A 6 0, B 14 4"), ("boxsecond", "A 6 10, B 0 4"),
        ("sectioncontinuousboth", "A 6 10, B 14 4"), ("sectionnextpageboth", "A 6 0, B 0 4"), ("empty", "A 6 0, B 0 4"),
    ];

    public static void Run()
    {
        TestReport.Step("Contextual spacing: each paragraph drops its own space beside one of its style");
        string samples = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "test-data", "paged-spacing");
        // the .doc files are Word's own, saved from the .docx (scripts/word-contextual-spacing-probe.ps1)
        foreach (string file in new[] { "contextual-spacing-v1.docx", "contextual-spacing-add-v1.docx", "contextual-spacing-v1.doc", "contextual-spacing-add-v1.doc" })
        {
            using IWordWindowedDocument document = WordWindowedDocumentOpener.Open(Path.Combine(samples, file));
            string html = string.Concat(document.RenderBlocks(0, document.BlockCount).Select(block => block.Html));
            // with the compatibility option automatic spacing is 5 points, not 14
            bool adds = file.Contains("-add-");
            var wrong = new List<string>();
            // .doc: automatic spacing is not read and two paragraphs' boxes are not joined into one, with or without this setting
            bool isBinary = file.EndsWith(".doc", StringComparison.Ordinal);
            int cases = 0;
            foreach ((string name, string spaces) in Expected)
            {
                if (isBinary && (name.StartsWith("auto") || name.StartsWith("box"))) continue;
                cases++;
                string expected = adds && name.StartsWith("auto") ? spaces.Replace("14", "5") : spaces;
                string drawn = string.Join(", ", expected.Split(", ").Select(one => one[0] + " " + SpacesOf(html, name + one[0])));
                if (drawn != expected) wrong.Add($"{name}: {drawn}, not {expected}");
            }
            TestReport.Check(wrong.Count == 0, $"{file}: {cases} cases {string.Join("; ", wrong)}");
            TestReport.Check(!Regex.IsMatch(html, @"margin-(top|bottom):(-|calc)"), $"{file}: no space is taken back");
        }
    }

    /// <summary>The space above and below the paragraph with this word: its margins, or the padding where a box joins it to its neighbour.</summary>
    private static string SpacesOf(string html, string word)
    {
        int at = html.IndexOf(">" + word + "<", StringComparison.Ordinal);
        if (at < 0) return "not drawn";
        string tag = html.Substring(html.LastIndexOf("<p ", at, StringComparison.Ordinal)); tag = tag.Substring(0, tag.IndexOf('>'));
        double Points(string pattern) => Regex.Match(tag, pattern) is { Success: true } found ? double.Parse(found.Groups[1].Value, CultureInfo.InvariantCulture) : 0;
        double above = Points(@"margin-top:(-?[\d.]+)pt"), below = Points(@"margin-bottom:(-?[\d.]+)pt");
        if (word.StartsWith("box", StringComparison.Ordinal) && Regex.Match(tag, @"padding:([\d.]+)pt [\d.]+pt ([\d.]+)pt") is { Success: true } padding)
        {
            if (word.EndsWith("B", StringComparison.Ordinal)) above += double.Parse(padding.Groups[1].Value, CultureInfo.InvariantCulture);
            else below += double.Parse(padding.Groups[2].Value, CultureInfo.InvariantCulture);
        }
        return string.Create(CultureInfo.InvariantCulture, $"{above} {below}");
    }
}
