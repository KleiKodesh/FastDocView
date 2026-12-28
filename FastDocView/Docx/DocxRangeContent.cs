using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// The part of one paragraph a deletion takes: its text [<paramref name="From"/>, <paramref name="To"/>), and what beside that text counts none. A place in the text alone does not
/// tell on which side of such an item an edge is: <see cref="StartItems"/> and <see cref="EndItems"/> say how many of the items at that place come before it
/// (null: the item at an edge is outside the range).
/// </summary>
internal readonly record struct DocxRangePart(int From, int To)
{
    /// <summary>The range comes from before the paragraph, goes on after it: what stands at that edge is in it.</summary>
    public bool IsOpenBefore { get; init; }
    public bool IsOpenAfter { get; init; }
    public int? StartItems { get; init; }
    public int? EndItems { get; init; }
    /// <summary>An object anchored at the range's very start, its very end goes too (<see cref="DocxRangeContent"/>).</summary>
    public bool TakesAnchoredAtStart { get; init; }
    public bool TakesAnchoredAtEnd { get; init; }
    /// <summary>A find's match does not say what counts no text, so a replace does not take it: the objects and marks stay.</summary>
    public bool KeepsObjects { get; init; }
    public bool KeepsLinks { get; init; }

    public static DocxRangePart Whole => new(0, int.MaxValue) { IsOpenBefore = true, IsOpenAfter = true };

    private bool IsOfItemsOnly => From == To && !IsOpenBefore && !IsOpenAfter;
    /// <summary>Nothing at all is in it.</summary>
    public bool IsEmpty => IsOfItemsOnly && !(StartItems is { } start && EndItems is { } end && start < end);

    /// <summary>Whether it takes the item that comes <paramref name="index"/>-th at <paramref name="position"/> of the text.</summary>
    public bool Takes(int position, int index, bool isAnchored)
    {
        isAnchored &= !IsOfItemsOnly;
        return (IsOpenBefore || position > From || (position == From && (isAnchored ? TakesAnchoredAtStart : StartItems is { } start && index >= start)))
            && (IsOpenAfter || position < To || (position == To && (isAnchored ? TakesAnchoredAtEnd : EndItems is { } end && index < end)));
    }

    /// <summary>Whether a note's custom mark, the text [<paramref name="from"/>, <paramref name="to"/>), is all in it (Word deletes a note with its reference mark).</summary>
    public bool TakesText(int from, int to) => (IsOpenBefore || from >= From) && (IsOpenAfter || to <= To);
}

/// <summary>The edges of a range among the items at its two places (<see cref="DocxParagraphReplaceRange"/>).</summary>
internal readonly record struct DocxRangeItems(int? Start, int? End);

/// <summary>
/// What a deletion takes beside text: pictures and other objects, symbols, content controls, formulas, note references, links left whole, and the marks that stand
/// in the range with both their ends. LibreOffice (sw/source/core): in the line all of them are characters of the text and go with it (txtnode/ndtxt.cxx SwTextNode::EraseText
/// destroys an attribute that has its own character; a content control's lock is "mostly just remembered", inc/formatcontentcontrol.hxx); an object anchored at a character
/// goes when its anchor is strictly inside the range, at the range's edge only when that paragraph is selected to its end there (undo/undobj.cxx
/// SwUndoSaveContent::DelContentIndex, IsDestroyFrameAnchoredAtChar); a bookmark by <see cref="Paired"/>. Tracked insertions, comments' marks and references and
/// fields are not touched here. Word next to it: NOTES.md "What a deletion takes beside the text".
/// </summary>
internal static class DocxRangeContent
{
    internal enum ItemKind : byte { Object, Container, NoteReference, Link }

    /// <summary>
    /// One item without length, [Start, End) of the paragraph's XML, the <paramref name="Index"/>-th at <paramref name="Position"/> of the text. An object is content of the
    /// run that opens at RunStart.
    /// </summary>
    internal readonly record struct Item(ItemKind Kind, int Start, int End, int Position, int Index, bool IsAnchored = false, int RunStart = -1, int RunEnd = -1, bool IsBalanced = true, string Name = "");

    /// <summary>Where a mark's end stands in the range.</summary>
    internal enum Side : byte { AtStart, Inside, AtEnd }

    /// <summary>One end of a bookmark or a permission in the range: the <paramref name="Ordinal"/>-th such end of its paragraph.</summary>
    internal readonly record struct Mark(int Ordinal, string Key, bool IsStart, Side Side, bool IsKeptInParagraph = false, bool IsOutOfOrder = false);

    /// <summary>False: the paragraph surely holds none of these (plain text and notes: a search, no tags read).</summary>
    private static bool MayHoldItems(string xml) =>
        xml.IndexOf("noteReference", StringComparison.Ordinal) >= 0 || DocxLinks.MayHold(xml) || Named.IsMatch(xml);
    private static readonly Regex Named = new(@"<(?:[A-Za-z_][\w.-]*:)?(?:drawing|pict|object|AlternateContent|sym|noBreakHyphen|softHyphen|ptab|pgNum|ruby|sdt|smartTag|customXml|dir|bdo|oMath|oMathPara|(?:day|month|year)(?:Short|Long))[\s/>]",
        RegexOptions.CultureInvariant);

    private static bool MayHoldMarks(string xml) => xml.IndexOf("bookmark", StringComparison.Ordinal) >= 0 || xml.IndexOf("perm", StringComparison.Ordinal) >= 0;

    private static bool IsObject(string name) => name is "drawing" or "pict" or "object" or "AlternateContent" or "sym" or "noBreakHyphen" or "softHyphen" or "ptab" or "pgNum" or "ruby"
        or "dayShort" or "monthShort" or "yearShort" or "dayLong" or "monthLong" or "yearLong";
    private static bool IsContainer(string name) => name is "sdt" or "smartTag" or "customXml" or "dir" or "bdo" or "oMath" or "oMathPara";
    internal static bool HoldsDrawing(string name) => name is "drawing" or "pict" or "object" or "AlternateContent";

    private static readonly Regex Anchored = new(@"<wp:anchor[\s>]|position\s*:\s*absolute", RegexOptions.CultureInvariant);
    /// <summary>Whether a drawing (<see cref="HoldsDrawing"/>) floats: it is anchored at its place in the text, and no character of it.</summary>
    internal static bool IsAnchored(string drawing) => Anchored.IsMatch(drawing);

    /// <summary>The paragraph's items in order.</summary>
    internal static List<Item> Items(string xml)
    {
        var items = new List<Item>();
        if (!MayHoldItems(xml)) return items;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return items;
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        var found = new List<Item>();
        foreach ((int start, int end, int position, bool isBalanced) in DocxLinks.LeftWhole(xml, runs))
            found.Add(new Item(ItemKind.Link, start, end, position, 0, IsBalanced: isBalanced, Name: "link"));
        HashSet<int> references = [], customMarks = [];
        foreach ((int start, int end, int position, int length) in DocxNoteEditor.ReferenceRuns(xml, runs))
            if (length > 0) customMarks.Add(start);
            else { found.Add(new Item(ItemKind.NoteReference, start, end, position, 0, Name: "note")); references.Add(start); }
        int run = 0, before = 0;
        void Under(int parent)
        {
            int close = DocxEditXmlTags.CloseOf(tags, parent);
            for (int child = parent + 1, childClose; child < close; child = childClose + 1)
            {
                childClose = DocxEditXmlTags.CloseOf(tags, child);
                string name = tags[child].LocalName;
                if (run < runs.Count && runs[run].start == tags[child].Start)
                {
                    if (!references.Contains(tags[child].Start)) InRun(child, childClose);
                    before += runs[run++].text.Length;
                }
                else if (IsContainer(name)) found.Add(new Item(ItemKind.Container, tags[child].Start, tags[childClose].End, before, 0, IsBalanced: DocxLinks.HoldsWholeFields(xml, tags, child, childClose), Name: name));
                else if (DocxLinks.IsLink(xml, tags, child)) Under(child);
            }
        }
        void InRun(int open, int close)
        {
            int at = before;
            for (int part = open + 1, partClose; part < close; part = partClose + 1)
            {
                partClose = DocxEditXmlTags.CloseOf(tags, part);
                string name = tags[part].LocalName;
                // (a numbered reference in a run with text is a character of it; one alone in its run is found above, a custom mark is text)
                if (IsObject(name) || (name is "footnoteReference" or "endnoteReference" && !customMarks.Contains(tags[part].Start)))
                    found.Add(new Item(ItemKind.Object, tags[part].Start, tags[partClose].End, at, 0,
                        IsAnchored: HoldsDrawing(name) && IsAnchored(xml.Substring(tags[part].Start, tags[partClose].End - tags[part].Start)), RunStart: tags[open].Start, RunEnd: tags[close].End, Name: name));
                else if (name == "t") at += tags[part].Kind == DocxEditXmlTagKind.Empty ? 0 : DocxEditXmlText.Unescape(xml.Substring(tags[part].End, tags[partClose].Start - tags[part].End)).Length;
                else if (name is "tab" or "br" or "cr") at++;
            }
        }
        Under(0);
        found.Sort((a, b) => a.Start.CompareTo(b.Start));
        int index = 0;
        for (int i = 0; i < found.Count; i++)
        {
            index = i > 0 && found[i].Position == found[i - 1].Position ? index : 0;
            items.Add(found[i] with { Index = index });
            // (what stands for a field of a note is no item of the page's)
            if (found[i].Kind != ItemKind.Link || !DocxNoteFields.IsStand(xml, found[i].Start, xml.IndexOf('>', found[i].Start))) index++;
        }
        return items;
    }

    /// <summary>How many of the items at <paramref name="position"/> stand up to the <paramref name="noteMarks"/>-th note mark there, it too.</summary>
    internal static int ItemsUpToNoteMark(string xml, int position, int noteMarks)
    {
        List<Item> marks = Items(xml).FindAll(item => item.Position == position && item.Kind == ItemKind.NoteReference);
        return marks.Count == 0 ? 0 : marks[Math.Min(noteMarks, marks.Count) - 1].Index + 1;
    }

    /// <summary>
    /// The paragraph without the items <paramref name="part"/> takes (the marks in them stay in their place), and the ends of bookmarks and permissions that stand in it, for
    /// <see cref="Paired"/>. Its text is as it was: a custom note mark is the caller's.
    /// </summary>
    internal static string WithoutItems(string xml, DocxRangePart part, List<Mark> marks, out bool tookReference, out bool tookAny)
    {
        tookReference = tookAny = false;
        if (part.IsEmpty) return xml;
        List<Item> items = Items(xml);
        bool IsTaken(Item item) => !(item.Kind is ItemKind.Object or ItemKind.Container ? part.KeepsObjects : item.Kind == ItemKind.Link && part.KeepsLinks)
                                   && part.Takes(item.Position, item.Index, item.IsAnchored);
        if (!part.KeepsObjects && MayHoldMarks(xml)) FindMarks(xml, items, part, IsTaken, marks);
        for (int i = items.Count - 1; i >= 0; i--)
        {
            Item item = items[i];
            if (!IsTaken(item)) continue;
            if (!item.IsBalanced)
                throw new DocxEditRefusedException(item.Kind == ItemKind.Link ? "A link holding one end of a field is not deleted: the field's other end would stay."
                    : "A content control holding one end of a field is not deleted: the field's other end would stay.", DocxEditRefusal.Field);
            tookAny = true;
            tookReference |= item.Kind == ItemKind.NoteReference;
            if (item.Kind != ItemKind.Object)
            {
                xml = xml.Substring(0, item.Start) + (item.Kind == ItemKind.NoteReference ? "" : MarksIn(xml.Substring(item.Start, item.End - item.Start), withComments: true)) + xml.Substring(item.End);
                continue;
            }
            // the run's objects together: a run that then holds nothing goes with them
            string run = xml.Substring(item.RunStart, item.RunEnd - item.RunStart);
            for (; ; i--)
            {
                if (IsTaken(items[i])) run = run.Remove(items[i].Start - item.RunStart, items[i].End - items[i].Start);
                if (i == 0 || items[i - 1].Kind != ItemKind.Object || items[i - 1].RunStart != item.RunStart) break;
            }
            xml = xml.Substring(0, item.RunStart) + (DocxParagraphEditor.IsEmptyRun(run) ? "" : run) + xml.Substring(item.RunEnd);
        }
        return xml;
    }

    private static void FindMarks(string xml, List<Item> items, DocxRangePart part, Func<Item, bool> isTaken, List<Mark> marks)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        int run = 0, position = 0, item = 0, ordinal = 0, endIndex = part.EndItems ?? 0;
        int startIndex = part.StartItems ?? (items.FindLast(one => one.Position == part.From) is { End: > 0 } last ? last.Index + 1 : 0);
        foreach (int tag in MarkTags(tags))
        {
            int at = tags[tag].Start;
            for (; run < runs.Count && runs[run].end <= at; run++) position += runs[run].text.Length;
            while (item < items.Count && items[item].End <= at) item++;
            Side? side;
            if (item < items.Count && items[item].Start < at) side = isTaken(items[item]) ? Side.Inside : null;
            else
            {
                int index = item > 0 && items[item - 1].Position == position ? items[item - 1].Index + 1 : 0;
                int toStart = part.IsOpenBefore ? 1 : position != part.From ? position.CompareTo(part.From) : index.CompareTo(startIndex);
                int toEnd = part.IsOpenAfter ? -1 : position != part.To ? position.CompareTo(part.To) : index.CompareTo(endIndex);
                side = toStart < 0 || toEnd > 0 ? null : toStart == 0 ? Side.AtStart : toEnd == 0 ? Side.AtEnd : Side.Inside;
            }
            if (side is { } stands && KeyOf(xml, tags[tag]) is { } key)
                marks.Add(new Mark(ordinal, key, tags[tag].LocalName is "bookmarkStart" or "permStart", stands, IsReferenceTarget(xml, tags[tag])));
            ordinal++;
        }
    }

    /// <summary>
    /// Which of the ends in the range go, those of a bookmark (or permission, which LibreOffice reads as one: writerfilter DomainMapper_Impl.cxx startOrEndPermissionRange) that has both in it.
    /// LibreOffice, SwUndoSaveContent::DelContentIndex: with an end inside the range it goes; a point goes at the range's start too, not at its end; one that
    /// covers the range exactly goes only when the range is whole paragraphs, else it stays as a point; a mark with one end in the range stays, that end where the range was
    /// (docbm.cxx MarkManager::deleteMarks). A heading's or numbered item's reference mark stays when the range is in one paragraph (#i92125#).
    /// </summary>
    internal static HashSet<int> Paired(IReadOnlyList<Mark> marks, bool isOneParagraph, bool isWholeParagraphs)
    {
        var going = new HashSet<int>();
        var open = new Dictionary<string, List<int>>(StringComparer.Ordinal);
        var alone = new Dictionary<string, int>(StringComparer.Ordinal);
        void Pair(int start, int end)
        {
            if (isOneParagraph && (marks[start].IsKeptInParagraph || marks[end].IsKeptInParagraph)) return;
            Side from = marks[start].Side, to = marks[end].Side;
            if (from == Side.Inside || to == Side.Inside || (from == to ? from == Side.AtStart : isWholeParagraphs)) { going.Add(start); going.Add(end); }
        }
        for (int i = 0; i < marks.Count; i++)
        {
            if (!open.TryGetValue(marks[i].Key, out List<int>? starts)) open[marks[i].Key] = starts = [];
            if (marks[i].IsStart)
            {
                // (what stood between the paragraphs or in a table is told beside the paragraphs, not in its order)
                if (alone.TryGetValue(marks[i].Key, out int end) && (marks[i].IsOutOfOrder || marks[end].IsOutOfOrder)) { alone.Remove(marks[i].Key); Pair(i, end); }
                else starts.Add(i);
            }
            else if (starts.Count > 0) { Pair(starts[starts.Count - 1], i); starts.RemoveAt(starts.Count - 1); }
            else alone[marks[i].Key] = i;
        }
        return going;
    }

    /// <summary>What stays of a range, in order, without the ends that go (<see cref="Paired"/>).</summary>
    internal static void TakeOutPaired(List<(string Xml, List<Mark> Marks)> stays, bool isOneParagraph, bool isWholeParagraphs)
    {
        List<Mark> all = [.. stays.SelectMany(stay => stay.Marks)];
        if (all.Count < 2) return;
        HashSet<int> going = Paired(all, isOneParagraph, isWholeParagraphs);
        if (going.Count == 0) return;
        int first = 0;
        for (int i = 0; i < stays.Count; i++)
        {
            List<Mark> marks = stays[i].Marks;
            var ordinals = new HashSet<int>();
            for (int mark = 0; mark < marks.Count; mark++) if (going.Contains(first + mark)) ordinals.Add(marks[mark].Ordinal);
            first += marks.Count;
            stays[i] = (WithoutMarks(stays[i].Xml, ordinals), marks);
        }
    }

    /// <summary>All the marks' ends of an XML fragment that lies inside the range.</summary>
    internal static void MarksInside(string xml, List<Mark> marks, bool isOutOfOrder = false)
    {
        if (!MayHoldMarks(xml)) return;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        int ordinal = 0;
        foreach (int tag in MarkTags(tags))
        {
            if (KeyOf(xml, tags[tag]) is { } key) marks.Add(new Mark(ordinal, key, tags[tag].LocalName is "bookmarkStart" or "permStart", Side.Inside, IsOutOfOrder: isOutOfOrder));
            ordinal++;
        }
    }

    /// <summary>The fragment without the ends <paramref name="ordinals"/> name.</summary>
    internal static string WithoutMarks(string xml, HashSet<int> ordinals)
    {
        if (ordinals.Count == 0) return xml;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        var made = new StringBuilder(xml.Length);
        int copied = 0, ordinal = 0;
        foreach (int tag in MarkTags(tags))
            if (ordinals.Contains(ordinal++))
            {
                made.Append(xml, copied, tags[tag].Start - copied);
                copied = tags[DocxEditXmlTags.CloseOf(tags, tag)].End;
            }
        return made.Append(xml, copied, xml.Length - copied).ToString();
    }

    /// <summary>The ends of bookmarks and permissions as tags, in order; those in a text box or another object are its own.</summary>
    private static IEnumerable<int> MarkTags(List<DocxEditXmlTag> tags)
    {
        for (int i = 0; i < tags.Count; i++)
        {
            if (tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            string name = tags[i].LocalName;
            if (name is "bookmarkStart" or "bookmarkEnd" or "permStart" or "permEnd") yield return i;
            else if (HoldsDrawing(name)) i = DocxEditXmlTags.CloseOf(tags, i);
        }
    }

    /// <summary>What stays of a content control, a link or a table that goes: the marks in it, whose other ends may stand outside (<paramref name="withComments"/>: and comments').</summary>
    internal static string MarksIn(string xml, bool withComments)
    {
        if (!MayHoldMarks(xml) && !(withComments && xml.IndexOf("comment", StringComparison.Ordinal) >= 0)) return "";
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        var kept = new StringBuilder();
        int runOpen = -1;
        for (int i = 0; i < tags.Count; i++)
        {
            if (tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            string name = tags[i].LocalName;
            if (HoldsDrawing(name)) { i = DocxEditXmlTags.CloseOf(tags, i); continue; }
            if (name == "r") runOpen = i;
            if (name is "bookmarkStart" or "bookmarkEnd" or "permStart" or "permEnd" || (withComments && name is "commentRangeStart" or "commentRangeEnd"))
                kept.Append(xml, tags[i].Start, tags[DocxEditXmlTags.CloseOf(tags, i)].End - tags[i].Start);
            else if (withComments && name == "commentReference" && runOpen >= 0)
                kept.Append($"<{tags[runOpen].Prefix}r>").Append(xml, tags[i].Start, tags[DocxEditXmlTags.CloseOf(tags, i)].End - tags[i].Start).Append($"</{tags[runOpen].Prefix}r>");
        }
        return kept.ToString();
    }

    private static readonly Regex Id = new(@"\s(?:[A-Za-z_][\w.-]*:)?id\s*=\s*(?:""(?<v>[^""]*)""|'(?<v>[^']*)')", RegexOptions.CultureInvariant);
    private static readonly Regex ReferenceTarget = new(@"\s(?:[A-Za-z_][\w.-]*:)?name\s*=\s*[""']__Ref(?:Heading|NumPara)__", RegexOptions.CultureInvariant);

    private static string? KeyOf(string xml, DocxEditXmlTag tag) =>
        Id.Match(xml.Substring(tag.Start, tag.End - tag.Start)) is { Success: true } id ? tag.LocalName[0] + id.Groups["v"].Value : null;

    private static bool IsReferenceTarget(string xml, DocxEditXmlTag tag) => tag.LocalName == "bookmarkStart" && ReferenceTarget.IsMatch(xml.Substring(tag.Start, tag.End - tag.Start));
}
