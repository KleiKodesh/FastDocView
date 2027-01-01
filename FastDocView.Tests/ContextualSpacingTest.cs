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
        // the .doc and .rtf files are Word's own, saved from the .docx (scripts/word-contextual-spacing-probe.ps1); .odt: LibreOffice's
        foreach (string file in new[] { "contextual-spacing-v1.docx", "contextual-spacing-add-v1.docx", "contextual-spacing-v1.doc", "contextual-spacing-add-v1.doc",
                                       "contextual-spacing-v1.rtf", "contextual-spacing-add-v1.rtf", "contextual-spacing-v1.odt", "contextual-spacing-add-v1.odt" })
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
                // spaces added up, the setting on the second alone: LibreOffice keeps its space before (CalcUpperSpace's FIXME; Word does not)
                if (adds && name.EndsWith("second") && name != "bystyleoffsecond" && !name.StartsWith("other")) expected = expected.Replace("B 0", name == "autosecond" ? "B 5" : "B 14");
                // in a cell the lower one holds both spaces (WordParagraphFormatting.AddSpaceOf)
                if (adds && name is "cellsecond" or "cellnone") expected = expected.Replace("B 14", "B 24");
                string drawn = string.Join(", ", expected.Split(", ").Select(one => one[0] + " " + SpacesOf(html, name + one[0])));
                if (drawn != expected) wrong.Add($"{name}: {drawn}, not {expected}");
            }
            TestReport.Check(wrong.Count == 0, $"{file}: {cases} cases {string.Join("; ", wrong)}");
            if (file.EndsWith(".docx", StringComparison.Ordinal)) CompareWithWord(samples, file, html, adds);
            if (!isBinary)
            {
                string TagOf(string word) { int at = html.IndexOf(">" + word + "<", StringComparison.Ordinal), tag = html.LastIndexOf("<p ", at, StringComparison.Ordinal); return html.Substring(tag, at - tag); }
                TestReport.Check(!TagOf("boxA").Contains("border-bottom") && !TagOf("boxB").Contains("border-top") && TagOf("boxoneA").Contains("border-bottom"), $"{file}: two paragraphs in one box, no line between them");
            }
            TestReport.Check(!Regex.IsMatch(html, @"margin-(top|bottom):(-|calc)"), $"{file}: no space is taken back");
        }
    }

    /// <summary>
    /// The space between a case's first two paragraphs against the one real Word leaves (contextual-spacing-word.txt), but for the differences where layout goes by
    /// LibreOffice (NOTES.md "Contextual spacing"); one of those that is none any more fails too.
    /// </summary>
    private static void CompareWithWord(string samples, string file, string html, bool adds)
    {
        // the first alone: Word takes its space after off the second's space before; the second alone, spaces added up: Word drops its space before; a continuous
        // section break: Word reaches over it. Spaces added up: automatic spacing is other numbers in Word, with or without the setting (not of this rule)
        string[] different = adds ? ["samesmallsecond", "samelargesecond", "listsecond", "boxsecond", "cellsecond", "autofirst", "autosecond", "autonone", "sectioncontinuousboth"]
                                  : ["samesmallfirst", "samelargefirst", "bystyleoffsecond", "autofirst", "boxfirst", "cellfirst", "sectioncontinuousboth"];
        Dictionary<string, (int Page, double Top)> word = File.ReadLines(Path.Combine(samples, "contextual-spacing-word.txt")).Select(line => line.Split(' ')).Where(line => line[0] == file)
            .ToDictionary(line => line[1], line => (int.Parse(line[2], CultureInfo.InvariantCulture), double.Parse(line[3], CultureInfo.InvariantCulture)));
        var wrong = new List<string>();
        int compared = 0;
        foreach (string name in Expected.Select(one => one.Case).Append("autonone"))
        {
            if (name is "empty" || word[name + "A"].Page != word[name + "B"].Page) continue;           // a paragraph between the two, or a page's end
            double Side(string letter, int side) => double.Parse(SpacesOf(html, name + letter).Split(' ')[side], CultureInfo.InvariantCulture);
            double after = Side("A", 1), before = Side("B", 0), inWord = word[name + "B"].Top - word[name + "A"].Top - 20;          // every line is 20 points high
            // a box's padding adds to the space; in a cell the larger margin counts, which holds both
            double ours = adds && !name.StartsWith("cell") ? after + before : Math.Max(after, before);
            compared++;
            if (Math.Abs(ours - inWord) < 1.3 == different.Contains(name)) wrong.Add($"{name}: {ours}, Word {inWord}");
        }
        TestReport.Check(compared > 30 && wrong.Count == 0, $"{file}: {compared} spaces against real Word's, {different.Length} known to differ {string.Join("; ", wrong)}");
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
