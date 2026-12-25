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
    /// <paramref name="edit"/> made of the paragraph with one character behind the first <paramref name="noteMarks"/> of the notes' marks at <paramref name="offset"/> (they have
    /// no length: an offset does not say on which side of them it is), at the place after it; null: there are none. Text put there has the look of the text around the mark, not the mark's.
    /// In LibreOffice the mark is a character, so its place says the side (sw/source/core/txtnode/ndtxt.cxx SwTextNode::InsertText).
    /// </summary>
    public static List<string>? BehindNoteMarks(string xml, int offset, int noteMarks, Func<string, List<string>> edit)
    {
        if (noteMarks <= 0) return null;
        string stands = xml;
        if (DocxNoteFields.TakenFrom(ref stands) is { } fields) return BehindNoteMarks(stands, offset, noteMarks, edit) is { } withoutFields ? fields.Restored(withoutFields) : null;
        List<(int start, int end, int position, int length)> here = DocxNoteEditor.ReferenceRuns(xml, DocxRunEditor.Runs(xml)).FindAll(mark => mark.length == 0 && mark.position == offset);
        if (here.Count == 0) return null;
        (int start, int end, _, _) = here[Math.Min(noteMarks, here.Count) - 1];
        string prefix = DocxEditXmlTags.Read(xml)[0].Prefix;
        string? look = DocxParagraphEditor.WithoutReferenceLook(DocxParagraphEditor.RunPropertiesOf(xml.Substring(start, end - start)), prefix);
        List<string> made = edit(xml.Insert(end, Run(prefix, look, 1)));
        made[0] = DocxParagraphEditor.ReplaceText(made[0], offset, 1, "");
        return made.ConvertAll(WithoutMade);
    }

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
