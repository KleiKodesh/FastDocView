using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// Characters put at a place an offset does not tell, so that an ordinary edit can be made at that place, and taken out again after it: beside what has
/// no length in a paragraph's text (the end of a field that runs over several paragraphs), the place is then one of the text.
/// </summary>
internal static class DocxPlaceMarks
{
    private const char Mark = '\uE001';
    /// <summary>On a run made for the characters: taken off again, the run too when nothing was put in it.</summary>
    private const string MadeAttribute = " fdvPlace=\"1\"";
    private static readonly Regex MadeRun = new(@"<(?:\w+:)?r" + MadeAttribute + @"(?:\s*/>|>)", RegexOptions.CultureInvariant);

    public static string Characters(int count) => new(Mark, count);

    /// <summary>A run of the paragraph's holding <paramref name="count"/> characters.</summary>
    public static string Run(string prefix, string? look, int count) => $"<{prefix}r{MadeAttribute}>{look}<{prefix}t>{Characters(count)}</{prefix}t></{prefix}r>";

    /// <summary>
    /// The paragraphs an edit between two of the characters made, without them: the first is at <paramref name="offset"/> of the first
    /// paragraph, the second after the <paramref name="lengthAfter"/> characters the edit put in the last one.
    /// </summary>
    public static List<string> Removed(List<string> made, int offset, int lengthAfter)
    {
        int last = made.Count - 1;
        made[last] = DocxParagraphEditor.ReplaceText(made[last], last == 0 ? offset + 1 + lengthAfter : lengthAfter, 1, "");
        made[0] = DocxParagraphEditor.ReplaceText(made[0], offset, 1, "");
        return made.ConvertAll(WithoutMade);
    }

    /// <summary>The paragraph without the runs made for the characters that are empty now (one stays where the paragraph has no other); the others are runs like any.</summary>
    public static string WithoutMade(string xml)
    {
        for (Match made = MadeRun.Match(xml); made.Success; made = MadeRun.Match(xml))
        {
            List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
            int run = runs.FindIndex(one => one.start == made.Index);
            bool isEmpty = run >= 0 && runs[run].text.Length == 0 && runs.Count > 1 && !DocxNoteEditor.ReferenceRuns(xml, runs).Any(one => one.start == made.Index);
            xml = isEmpty ? xml.Remove(runs[run].start, runs[run].end - runs[run].start) : xml.Remove(xml.IndexOf(MadeAttribute, made.Index, StringComparison.Ordinal), MadeAttribute.Length);
        }
        return xml;
    }
}
