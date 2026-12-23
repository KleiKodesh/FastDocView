namespace FastDocView.Docx;

/// <summary>
/// A place of an edit told with its side: beside a link that holds a field's code, or a simple field, an offset does not tell where the
/// place is, as these have no length in a paragraph's text (<see cref="DocxLinks.LeftWhole"/>). <see cref="Of"/> makes one number of the offset and of how many of them
/// at that offset are before the place; <see cref="DocxParagraphReplaceText.Offset"/>, <see cref="DocxParagraphInsertNote"/>'s and <see cref="DocxInsertTable"/>'s, and both ends of a
/// <see cref="DocxParagraphReplaceRange"/> / <see cref="DocxParagraphReplaceRangeFormatted"/> take it instead of an offset, as they take <see cref="DocxParagraphReplaceRange.DocumentEdge"/>.
/// A number like any other to the journal, so an edit made again goes to the same side; an older version would not know it, and what is typed over a selection
/// to a link's end changed with it (<see cref="DocxParagraphEditor.ReplaceRange"/>): the journal's format version has to rise when this lands.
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
    /// <summary>
    /// What has no length in the text, in order: the links left whole and the simple fields that are no link; each with its place in the text. One that
    /// shows nothing (an index entry, a link whose text is all deleted with tracking) is not among them: the page, which counts what it draws, cannot tell its sides.
    /// </summary>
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
                if (tags[child].Prefix != tags[0].Prefix || tags[child].LocalName is not ("hyperlink" or "fldSimple") || (tags[child].Kind != DocxEditXmlTagKind.Open && tags[child].LocalName == "hyperlink")) continue;
                int start = tags[child].Start, close = DocxEditXmlTags.CloseOf(tags, child);
                if (DocxLinks.IsLinkElement(xml, tags, child) ? !DocxNoteFields.HasResult(tags, child, close, xml) : !DocxNoteFields.IsShown(xml, tags, child)) continue;
                found.Add((start, tags[close].End, runs.Where(run => run.end <= start).Sum(run => run.text.Length)));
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
        List<(int Start, int End, int Position)> all = Nested(xml, runs), nested = all.Where(one => one.Position == offset).ToList();
        if (nested.Count == 0) return null;
        int before = Math.Min(nestedBefore, nested.Count);
        int from = before > 0 ? nested[before - 1].End : 0, to = before < nested.Count ? nested[before].Start : xml.Length;
        string marks = DocxPlaceMarks.Characters(count);

        // the run whose text ends at the place, on its side: one with text before an empty one, never a note's reference mark
        int chosen = -1, position = 0;
        List<(int start, int end, int position, int length)> references = DocxNoteEditor.ReferenceRuns(xml, runs);
        for (int run = 0; run < runs.Count && position <= offset; run++)
        {
            position += runs[run].text.Length;
            if (position != offset || runs[run].start < from || runs[run].end > to || references.Any(one => one.start == runs[run].start)) continue;
            if (runs[run].text.Length > 0 || chosen < 0 || runs[chosen].text.Length == 0) chosen = run;
        }
        int place = chosen >= 0 ? runs[chosen].end : before > 0 ? nested[before - 1].End : nested[0].Start;
        // at the edge of links whose text counts, nothing shown between the place and the edge: outside them, as at every link's edge
        int inside = place;
        foreach (DocxLinks.Link link in Enumerable.Reverse(DocxLinks.Of(xml, runs)))      // from the innermost out
        {
            if (place <= link.Start || place >= link.End) continue;
            bool Shows(int start, int end) => runs.Any(run => run.text.Length > 0 && run.start >= start && run.end <= end) || all.Any(one => one.Start >= start && one.End <= end);
            if (!Shows(place, link.End)) place = link.End;
            else if (!Shows(link.Start, place)) place = link.Start;
            else break;
        }
        if (chosen >= 0 && place == inside) return DocxRunEditor.Apply(xml, new DocxRunInsertText(chosen, runs[chosen].text.Length, marks));
        string? look;
        if (chosen >= 0) look = DocxLinks.PropertiesOutside(DocxParagraphEditor.RunPropertiesOf(xml.Substring(runs[chosen].start, runs[chosen].end - runs[chosen].start)));
        else
        {
            // no run of the text there: one with the look of the link's nearest run, as beside a link whose text counts
            (int start, int end, _) = nested[Math.Max(before - 1, 0)];
            look = LookOf(xml.Substring(start, end - start), isLast: before > 0);
        }
        string prefix = DocxEditXmlTags.Read(xml)[0].Prefix;
        return xml.Insert(place, DocxPlaceMarks.Run(prefix, look, count));
    }

    /// <summary>The run properties of an element's first or last run, less the character style (the link's own look).</summary>
    private static string? LookOf(string element, bool isLast)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(element);
        int run = isLast ? tags.FindLastIndex(IsRun) : tags.FindIndex(IsRun);
        return run < 0 ? null : DocxLinks.PropertiesOutside(DocxParagraphEditor.RunPropertiesOf(element.Substring(tags[run].Start, tags[DocxEditXmlTags.CloseOf(tags, run)].End - tags[run].Start)));
        bool IsRun(DocxEditXmlTag tag) => tag.LocalName == "r" && tag.Prefix == tags[0].Prefix && tag.Kind == DocxEditXmlTagKind.Open;
    }

    /// <summary>Whether a place of a table's text is its very end: past the links and fields that stand there, when it tells its side.</summary>
    public static bool IsEndOfTable(DocxTableText table, int place)
    {
        if (DocxNestedPlace.OffsetOf(place) < table.Text.Length) return false;
        if (DocxNestedPlace.NestedBefore(place) is not { } before || table.Paragraphs.Count == 0) return true;
        DocxTableText.Paragraph last = table.Paragraphs[table.Paragraphs.Count - 1];
        string xml = table.XmlOf(last);
        return Nested(xml, DocxRunEditor.Runs(xml)).Count(one => one.Position == last.TextLength) <= before;
    }

    /// <summary>
    /// <paramref name="edit"/> (the paragraph, an offset in it → the paragraphs it becomes) at a place told with its side, which puts
    /// <paramref name="lengthAfter"/> characters in the last of them before what was after the place.
    /// </summary>
    public static List<string> At(string paragraphXml, int place, int lengthAfter, Func<string, int, List<string>> edit)
    {
        int offset = DocxNestedPlace.OffsetOf(place);
        return Marked(paragraphXml, offset, DocxNestedPlace.NestedBefore(place) ?? 0, 2) is not { } marked ? edit(paragraphXml, offset)
            : DocxPlaceMarks.Removed(edit(marked, offset + 1), offset, lengthAfter);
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
        string? withStart = runsIn ? null : Marked(marked[0], from, before ?? 0, 3);
        // nothing at the start: what stands at the end is after the text, so lines are put in where it shows, once the range is gone; a text for a paragraph
        // that has none too (it would go into the first run there is, past what stands at the end)
        if (withStart is null && (lines.Count > 1 || (last > 0 && from == 0 && lines[0].Length > 0 && DocxRunEditor.Runs(marked[0]).All(run => run.text.Length == 0))))
            return At(DocxParagraphEditor.ReplaceRange(marked, from, to, [""], runsIn, runsOut).ConvertAll(DocxPlaceMarks.WithoutMade)[0], DocxNestedPlace.Of(from, 0), lines[lines.Count - 1].Length,
                (xml, at) => DocxParagraphEditor.ReplaceRange([xml], at, at, lines));
        if (before is null || withStart is null) return DocxParagraphEditor.ReplaceRange(marked, from, to, lines, runsIn, runsOut).ConvertAll(DocxPlaceMarks.WithoutMade);
        marked[0] = withStart;
        if (last == 0) to += 3;
        // the third character goes with the range, so what stands right after the place is inside it; the text then goes between the two left
        List<string> joined = DocxParagraphEditor.ReplaceRange(marked, from + 2, to, [""], false, runsOut);
        return DocxPlaceMarks.Removed(DocxParagraphEditor.ReplaceRange(joined, from + 1, from + 1, lines), from, lines[lines.Count - 1].Length);
    }
}
