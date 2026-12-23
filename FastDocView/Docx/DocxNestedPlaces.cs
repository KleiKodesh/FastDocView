using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// A place of an edit told with its side: beside a link that holds a field's code, or a simple field, an offset does not tell where the
/// place is, as these have no length in a paragraph's text (<see cref="DocxLinks.LeftWhole"/>). <see cref="Of"/> makes one number of the offset and of how many of them
/// at that offset are before the place; <see cref="DocxParagraphReplaceText.Offset"/>, <see cref="DocxParagraphInsertNote"/>'s and <see cref="DocxInsertTable"/>'s, and both ends of a
/// <see cref="DocxParagraphReplaceRange"/> / <see cref="DocxParagraphReplaceRangeFormatted"/> take it instead of an offset, as they take <see cref="DocxParagraphReplaceRange.DocumentEdge"/>.
/// A number like any other to the journal, so an edit made again goes to the same side.
/// In LibreOffice the two sides are two places, as a field is one character of the text (sw/source/core/txtnode/ndtxt.cxx SwTextNode::InsertText).
/// </summary>
public static class DocxNestedPlace
{
    /// <summary>As the count: past all that stand there.</summary>
    public const int PastAll = Sides - 1;
    private const int Sides = 64;
    /// <summary>The largest offset that can be told with a side.</summary>
    public const int MaxOffset = (int.MaxValue - 2 - PastAll) / Sides;

    /// <summary>The place at <paramref name="offset"/> after the first <paramref name="nestedBefore"/> of the links and fields without a length there (0: before them all).</summary>
    public static int Of(int offset, int nestedBefore)
    {
        if (offset < 0 || offset > MaxOffset) throw new ArgumentOutOfRangeException(nameof(offset), offset, "Not an offset that can be told with a side.");
        if (nestedBefore < 0) throw new ArgumentOutOfRangeException(nameof(nestedBefore), nestedBefore, "The links before a place are counted from 0.");
        return -2 - offset * Sides - Math.Min(nestedBefore, PastAll);
    }

    /// <summary>Whether the number tells a side (else it is an offset, or <see cref="DocxParagraphReplaceRange.DocumentEdge"/>).</summary>
    public static bool IsSided(int place) => place < DocxParagraphReplaceRange.DocumentEdge;
    /// <summary>The offset alone.</summary>
    public static int OffsetOf(int place) => IsSided(place) ? (-2 - place) / Sides : place;
    /// <summary>How many are before the place; null for one that does not tell.</summary>
    internal static int? NestedBefore(int place) => IsSided(place) ? (-2 - place) % Sides : null;
    /// <summary>Whether the place is past all that stands at <paramref name="offset"/>.</summary>
    internal static bool IsPastAllAt(int place, int offset) => place == Of(offset, PastAll);
    /// <summary>The place <paramref name="by"/> characters earlier (a table's place in its cell's paragraph), its side kept.</summary>
    internal static int Earlier(int place, int by) => IsSided(place) ? place + by * Sides : place - by;
}

/// <summary>
/// The edits at a place told with its side (<see cref="DocxNestedPlace"/>): the place is made one of the text by characters put there, the edit
/// is made as any other, and the characters go again. So the rules of links, note marks, looks and splits are the ones of every edit.
/// Text put in there is outside the link on either side (LibreOffice: txtatr2.cxx SwTextAttrNesting sets DontExpand and
/// DontExpandStartAttr on a link; ndtxt.cxx SwTextNode::Update and InsertText). Side by side with LibreOffice and Word: NOTES.md "Text inside links".
/// </summary>
internal static class DocxNestedPlaces
{
    private const char Mark = '\uE001';
    /// <summary>On a run made for the characters: taken off again, the run too when nothing was put in it.</summary>
    private const string MadeAttribute = " fdvPlace=\"1\"";
    private static readonly Regex MadeRun = new(@"<(?:\w+:)?r" + MadeAttribute + @"(?:\s*/>|>)", RegexOptions.CultureInvariant);

    /// <summary>What has no length in the text, in order: the links left whole and the simple fields that are no link; each with its place in the text.</summary>
    private static List<(int Start, int End, int Position)> Nested(string xml, List<(int start, int end, string text)> runs)
    {
        var found = new List<(int, int, int)>();
        if (xml.IndexOf("hyperlink", StringComparison.Ordinal) < 0 && xml.IndexOf("fldSimple", StringComparison.Ordinal) < 0) return found;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        void Add(int parent)
        {
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, parent))
            {
                if (DocxLinks.IsLink(xml, tags, child)) { Add(child); continue; }
                if (tags[child].Prefix != tags[0].Prefix || tags[child].LocalName is not ("hyperlink" or "fldSimple") || tags[child].Kind != DocxEditXmlTagKind.Open) continue;
                int start = tags[child].Start;
                found.Add((start, tags[DocxEditXmlTags.CloseOf(tags, child)].End, runs.Where(run => run.end <= start).Sum(run => run.text.Length)));
            }
        }
        if (tags[0].Kind == DocxEditXmlTagKind.Open) Add(0);
        return found;
    }

    /// <summary>The paragraph with <paramref name="count"/> characters at the place, or null: nothing without a length stands there, the offset tells the place.</summary>
    private static string? Marked(string xml, int offset, int nestedBefore, int count)
    {
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        int total = runs.Sum(run => run.text.Length);
        if (offset < 0 || offset > total) throw new DocxPlaceOutsideParagraphException(nameof(offset), $"Offset {offset} is outside the paragraph's {total} characters.");
        List<(int Start, int End, int Position)> nested = Nested(xml, runs).Where(one => one.Position == offset).ToList();
        if (nested.Count == 0) return null;
        int before = Math.Min(nestedBefore, nested.Count);
        int from = before > 0 ? nested[before - 1].End : 0, to = before < nested.Count ? nested[before].Start : xml.Length;
        string marks = new(Mark, count);

        // the run whose text ends at the place, on its side: one with text before an empty one, never a note's reference mark
        int chosen = -1, position = 0;
        List<(int start, int end, int position, int length)> references = DocxNoteEditor.ReferenceRuns(xml, runs);
        for (int run = 0; run < runs.Count && position <= offset; run++)
        {
            position += runs[run].text.Length;
            if (position != offset || runs[run].start < from || runs[run].end > to || references.Any(one => one.start == runs[run].start)) continue;
            if (runs[run].text.Length > 0 || chosen < 0 || runs[chosen].text.Length == 0) chosen = run;
        }
        int place;
        string? look;
        if (chosen >= 0)
        {
            // a link whose text ends there: beside it
            DocxLinks.Link? around = DocxLinks.Of(xml, runs).Where(link => chosen >= link.FirstRun && chosen < link.EndRun && link.TextEnd == offset && link.Start >= from && link.End <= to)
                .Select(link => (DocxLinks.Link?)link).FirstOrDefault();
            if (around is null) return DocxRunEditor.Apply(xml, new DocxRunInsertText(chosen, runs[chosen].text.Length, marks));
            place = around.Value.End;
            look = DocxLinks.PropertiesOutside(DocxParagraphEditor.RunPropertiesOf(xml.Substring(runs[chosen].start, runs[chosen].end - runs[chosen].start)));
        }
        else
        {
            // no run of the text there: one with the look of the link's nearest run, as beside a link whose text counts
            (int start, int end, _) = nested[Math.Max(before - 1, 0)];
            place = before > 0 ? end : start;
            look = LookOf(xml.Substring(start, end - start), isLast: before > 0);
        }
        string prefix = DocxEditXmlTags.Read(xml)[0].Prefix;
        return xml.Insert(place, $"<{prefix}r{MadeAttribute}>{look}<{prefix}t>{marks}</{prefix}t></{prefix}r>");
    }

    /// <summary>The run properties of an element's first or last run, less the character style (the link's own look).</summary>
    private static string? LookOf(string element, bool isLast)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(element);
        int run = isLast ? tags.FindLastIndex(IsRun) : tags.FindIndex(IsRun);
        return run < 0 ? null : DocxLinks.PropertiesOutside(DocxParagraphEditor.RunPropertiesOf(element.Substring(tags[run].Start, tags[DocxEditXmlTags.CloseOf(tags, run)].End - tags[run].Start)));
        bool IsRun(DocxEditXmlTag tag) => tag.LocalName == "r" && tag.Prefix == tags[0].Prefix && tag.Kind == DocxEditXmlTagKind.Open;
    }

    /// <summary>The paragraph without the runs made for the characters that are empty now (one stays where the paragraph has no other); the others are runs like any.</summary>
    private static string WithoutMade(string xml)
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

    /// <summary>The paragraph without the character at <paramref name="offset"/>.</summary>
    private static string WithoutMark(string xml, int offset) => DocxParagraphEditor.ReplaceText(xml, offset, 1, "");

    /// <summary>
    /// <paramref name="edit"/> (the paragraph, an offset in it → the paragraphs it becomes) at a place told with its side, which puts
    /// <paramref name="lengthAfter"/> characters in the last of them before what was after the place.
    /// </summary>
    public static List<string> At(string paragraphXml, int place, int lengthAfter, Func<string, int, List<string>> edit)
    {
        int offset = DocxNestedPlace.OffsetOf(place);
        return Marked(paragraphXml, offset, DocxNestedPlace.NestedBefore(place) ?? 0, 2) is not { } marked ? edit(paragraphXml, offset)
            : Unmarked(edit(marked, offset + 1), offset, lengthAfter);
    }

    private static List<string> Unmarked(List<string> made, int offset, int lengthAfter)
    {
        int last = made.Count - 1;
        made[last] = WithoutMark(made[last], last == 0 ? offset + 1 + lengthAfter : lengthAfter);
        made[0] = WithoutMark(made[0], offset);
        for (int i = 0; i < made.Count; i++) made[i] = WithoutMade(made[i]);
        return made;
    }

    /// <summary>
    /// <see cref="DocxParagraphEditor.ReplaceRange"/> with an end told with its side: the links and fields between the two ends go as the text does.
    /// </summary>
    public static List<string> ReplaceRange(IReadOnlyList<string> paragraphs, int start, int end, IReadOnlyList<string> lines, bool runsIn, bool runsOut)
    {
        if (paragraphs.Count == 0) throw new ArgumentException("No paragraphs to replace.", nameof(paragraphs));
        int from = DocxNestedPlace.OffsetOf(start), to = DocxNestedPlace.OffsetOf(end), last = paragraphs.Count - 1;
        int? before = DocxNestedPlace.NestedBefore(start);
        int endBefore = DocxNestedPlace.NestedBefore(end) ?? 0;
        bool isOneOffset = last == 0 && from == to;
        if (isOneOffset) before ??= 0;
        if (isOneOffset && (start == end || endBefore <= before) && !runsIn && !runsOut)
            return At(paragraphs[0], DocxNestedPlace.Of(from, before!.Value), lines[lines.Count - 1].Length, (xml, at) => DocxParagraphEditor.ReplaceRange([xml], at, at, lines));

        List<string> marked = paragraphs.ToList();
        // the end first: the links before it keep their offsets. One that takes nothing at its offset is an end like any other
        if (endBefore > 0 && !runsOut && Marked(marked[last], to, endBefore, 1) is { } withEnd) { marked[last] = withEnd; to++; }
        if (before is null || runsIn || Marked(marked[0], from, before.Value, 3) is not { } withStart)
            return DocxParagraphEditor.ReplaceRange(marked, from, to, lines, runsIn, runsOut).ConvertAll(WithoutMade);
        marked[0] = withStart;
        if (last == 0) to += 3;
        // the third character goes with the range, so what stands right after the place is inside it; the text then goes between the two left
        List<string> joined = DocxParagraphEditor.ReplaceRange(marked, from + 2, to, [""], false, runsOut);
        return Unmarked(DocxParagraphEditor.ReplaceRange(joined, from + 1, from + 1, lines), from, lines[lines.Count - 1].Length);
    }
}
