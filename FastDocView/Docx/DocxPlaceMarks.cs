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
    /// The paragraph with characters at the place that has <paramref name="places"/> of the things without length at <paramref name="offset"/> before it
    /// (<see cref="DocxParagraphEdit.PlacesBefore"/>), in a run of their own with the look typed text takes there; null: no such thing stands there, the offset says the place. In
    /// LibreOffice each of them is a character, so an index says the side (sw/source/core/txtnode/ndtxt.cxx SwTextNode::InsertText).
    /// One character, right before the place; for a paragraph split there, or a note put there (<paramref name="splits"/>), two, one on each side of it, so that what stands behind the place
    /// goes along: not at the paragraph's end, where nothing does.
    /// </summary>
    /// <param name="xml">Its fields are out of it (<see cref="DocxNoteFields.TakenFrom"/>).</param>
    public static (string Xml, int Before, int Marks)? At(string xml, int offset, int places, bool splits)
    {
        List<DocxRangeContent.Item> here = DocxRangeContent.PlacesAt(xml, offset);
        if (here.Count == 0) return null;
        int before = Math.Max(0, Math.Min(places, here.Count));
        bool isAtEnd = before == here.Count && offset == DocxParagraphEditor.Text(xml).Length;
        int marks = splits && !isAtEnd ? 2 : 1;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        string prefix = tags[0].Prefix;
        int run = DocxParagraphEditor.LastRunBefore(xml, tags, before == 0 ? here[0].Start : here[before - 1].End);
        // the run before a place at the start is the one behind it, as for typed text
        if (run < 0) run = DocxParagraphEditor.LastRunBefore(xml, tags, xml.Length);
        string? look = run < 0 ? DocxParagraphMark.LookOf(xml, tags) : DocxParagraphEditor.WithoutReferenceLook(DocxParagraphEditor.LookOfRun(xml, tags, run), prefix);
        string made = Run(prefix, look, marks);
        if (isAtEnd) return (xml.Insert(tags[DocxEditXmlTags.CloseOf(tags, 0)].Start, made), before, marks);
        (xml, int place) = before == 0 ? Beside(xml, here[0], isBehind: false) : Beside(xml, here[before - 1], isBehind: true);
        return (xml.Insert(place, made), before, marks);
    }

    /// <summary>The paragraph with the run split that goes on over a place: a look that begins or ends there is the whole look of runs. Itself where no run does.</summary>
    internal static string SplitAt(string xml, int offset, int places)
    {
        List<DocxRangeContent.Item> here = DocxRangeContent.PlacesAt(xml, offset);
        if (here.Count == 0) return xml;
        int before = Math.Max(0, Math.Min(places, here.Count));
        return (before == 0 ? Beside(xml, here[0], isBehind: false) : Beside(xml, here[before - 1], isBehind: true)).Xml;
    }

    /// <summary>
    /// Between two runs right before or behind <paramref name="item"/>, whose run is split when it holds more; and there outside a link that begins or ends with it
    /// (<see cref="DocxLinks.OutsideAt"/>) and outside the bookmarks, permissions and comments' ranges that do (ndtxt.cxx SwTextNode::Update: a bookmark never grows, #i29942#).
    /// </summary>
    private static (string Xml, int Place) Beside(string xml, DocxRangeContent.Item item, bool isBehind)
    {
        int place = isBehind ? item.End : item.Start;
        if (item.Kind == DocxRangeContent.ItemKind.Object)
        {
            string run = xml.Substring(item.RunStart, item.RunEnd - item.RunStart);
            List<DocxEditXmlTag> held = DocxEditXmlTags.Read(run);
            List<int> contents = DocxEditXmlTags.ChildrenOf(held, 0).FindAll(child => held[child].LocalName != "rPr");
            int at = contents.FindIndex(content => item.RunStart + held[content].Start == item.Start) + (isBehind ? 1 : 0);
            if (at == 0) place = item.RunStart;
            else if (at == contents.Count) place = item.RunEnd;
            else
            {
                string close = $"</{held[0].Name}>";
                xml = xml.Insert(place, close + run.Substring(0, held[contents[0]].Start));
                place += close.Length;
            }
        }
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        while (true)
        {
            int beside = isBehind ? tags.FindIndex(tag => tag.Start == place) : tags.FindIndex(tag => tag.End == place);
            if (beside < 0) return (xml, place);
            bool isLink = tags[beside].Kind == (isBehind ? DocxEditXmlTagKind.Close : DocxEditXmlTagKind.Open) && tags[beside].LocalName is "hyperlink" or "fldSimple";
            if (isLink || (tags[beside].Kind == DocxEditXmlTagKind.Empty
                && (isBehind ? tags[beside].LocalName is "bookmarkEnd" or "permEnd" or "commentRangeEnd" : tags[beside].LocalName is "bookmarkStart" or "permStart" or "commentRangeStart")))
                place = isBehind ? tags[beside].End : tags[beside].Start;
            else return (xml, place);
        }
    }

    /// <summary>
    /// <paramref name="edit"/> made at the place that has <paramref name="places"/> of the things at <paramref name="offset"/> before it, null: not told; it gets the paragraph and the offset
    /// that says the place. For an edit that leaves one paragraph and puts no text before the place.
    /// </summary>
    public static string Edited(string xml, int offset, int? places, Func<string, int, string> edit)
    {
        if (places is not { } told) return edit(xml, offset);
        string stands = xml;
        if (DocxNoteFields.TakenFrom(ref stands) is { } fields) return fields.Edited(xml, stands, without => Edited(without, offset, places, edit));
        // (one on each side: at a link's end between text and a picture the place is in the link)
        return At(xml, offset, told, splits: true) is not { } marked ? edit(xml, offset)
            : marked.Marks == 2 ? Removed([edit(marked.Xml, offset + 1)], offset, 0)[0] : Removed([edit(marked.Xml, offset + 1)], offset)[0];
    }

    /// <summary>Text typed before all the things at <paramref name="offset"/>: the character put between makes the offset one before other text, where typed text goes on in the run before it.</summary>
    public static string TypedBefore(string xml, int offset, string text, bool typedOver)
    {
        if (At(xml, offset, 0, splits: false) is not { } marked) return DocxParagraphEditor.ReplaceText(xml, offset, 0, text, null, typedOver: typedOver);
        return Removed([DocxParagraphEditor.ReplaceText(marked.Xml, offset, 0, text, null, typedOver: typedOver)], offset + text.Length)[0];
    }

    /// <summary>The paragraphs an edit behind the one character at <paramref name="offset"/> of the first made, without it.</summary>
    public static List<string> Removed(List<string> made, int offset)
    {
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
