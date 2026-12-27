using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>A paragraph's note marks and fields as a find sees them: a match of the search's words (<see cref="DocxParagraphSearch"/>) or of a plain text (<see cref="DocxPlainFind"/>) runs across none, an expression's may take a numbered mark or a field whole (<see cref="DocxTextFind"/>).</summary>
public static class DocxParagraphFind
{
    /// <summary>In <see cref="MarkPlaces"/>, the end of a field that is one character of the text: a sign no letter matches (<see cref="DocxTextFind"/>), and nothing the search's words run across.</summary>
    internal const int FieldMark = -1;

    /// <summary>
    /// The spans of the paragraph's note reference marks in its text, as pairs [start0, end0, start1, end1, ...]: a numbered
    /// mark has no length (start == end), a custom mark (w:customMarkFollows) is its own text. Word counts a reference mark
    /// as a character of the text (its find code ^2 / ^f matches it), so a plain match never runs across one, nor takes
    /// part of a custom mark: such a match is passed over (<see cref="SpansMark"/>); one taking a whole custom mark is a
    /// match (its replace deletes the note with its mark, as a deletion over it does). VS Code's injected text is
    /// different - not content, searched through - but here the mark is the note's place in the text, and a replace
    /// across it would have to move or drop the note.
    /// </summary>
    public static int[] MarkPlaces(string paragraphXml)
    {
        if (DocxNoteFields.TakenFrom(ref paragraphXml) is not null && DocxNoteFields.PlacesIn(paragraphXml) is { Count: > 0 } fields)
        {
            int[] notes = MarkPlaces(paragraphXml);
            if (notes.Length == 0) return [.. fields.SelectMany(place => new[] { place, FieldMark })];
            // in the order of the text; a note stands before the field at its place
            return [.. Enumerable.Range(0, notes.Length / 2).Select(i => (From: notes[2 * i], To: notes[2 * i + 1])).Concat(fields.Select(place => (From: place, To: FieldMark)))
                .OrderBy(mark => mark.From).SelectMany(mark => new[] { mark.From, mark.To })];
        }
        // most paragraphs hold no note: no run parse for them (find goes through the whole document)
        if (paragraphXml.IndexOf("noteReference", StringComparison.Ordinal) < 0) return [];
        List<(int start, int end, int position, int length)> references = DocxNoteEditor.ReferenceRuns(paragraphXml, DocxRunEditor.Runs(paragraphXml));
        if (references.Count == 0) return [];
        var places = new int[references.Count * 2];
        for (int i = 0; i < references.Count; i++)
        {
            places[2 * i] = references[i].position;
            places[2 * i + 1] = references[i].position + references[i].length;
        }
        return places;
    }

    /// <summary>
    /// A match [start, start + length) runs across a note mark of <paramref name="marks"/> (<see cref="MarkPlaces"/>): a
    /// numbered mark strictly inside it, or part of a custom mark's text (overlapping it without taking all of it).
    /// </summary>
    internal static bool SpansMark(int[]? marks, int start, int length)
    {
        if (marks is null) return false;
        int end = start + length;
        for (int i = 0; i + 1 < marks.Length; i += 2)
        {
            int from = marks[i], to = marks[i + 1];
            if (to == FieldMark) { if (from >= start && from < end) return true; }
            else if (from == to) { if (from > start && from < end) return true; }
            else if (start < to && end > from && !(start <= from && end >= to)) return true;
        }
        return false;
    }
}
