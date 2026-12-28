using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// The part of one paragraph a deletion takes: its text [<paramref name="From"/>, <paramref name="To"/>), and what beside that text counts none. A place in the text alone does not
/// tell on which side of such an item an edge is: <see cref="StartPlaces"/> and <see cref="EndPlaces"/> say how many of those with a place of their own there (<see cref="DocxRangeContent.Item.HasPlace"/>)
/// come before it (null: the item at an edge is outside the range).
/// </summary>
internal readonly record struct DocxRangePart(int From, int To)
{
    /// <summary>The range comes from before the paragraph, goes on after it: what stands at that edge is in it.</summary>
    public bool IsOpenBefore { get; init; }
    public bool IsOpenAfter { get; init; }
    public int? StartPlaces { get; init; }
    public int? EndPlaces { get; init; }
    /// <summary>An object anchored at the range's very start, its very end goes too (<see cref="DocxRangeContent"/>).</summary>
    public bool TakesAnchoredAtStart { get; init; }
    public bool TakesAnchoredAtEnd { get; init; }
    /// <summary>A find's match does not say what counts no text, so a replace does not take it: the objects and marks stay.</summary>
    public bool KeepsObjects { get; init; }
    public bool KeepsLinks { get; init; }

    public static DocxRangePart Whole => new(0, int.MaxValue) { IsOpenBefore = true, IsOpenAfter = true };

    private bool IsOfItemsOnly => From == To && !IsOpenBefore && !IsOpenAfter;
    /// <summary>Nothing at all is in it.</summary>
    public bool IsEmpty => IsOfItemsOnly && !(StartPlaces is { } start && EndPlaces is { } end && start < end);

    /// <summary>
    /// Whether it takes the item at <paramref name="position"/> of the text that has <paramref name="index"/> of those with a place before it. An anchored one has no place: between two it is in the
    /// range with both, at an edge as <see cref="TakesAnchoredAtStart"/> and <see cref="TakesAnchoredAtEnd"/> say.
    /// </summary>
    public bool Takes(int position, int index, bool isAnchored) =>
        (IsOpenBefore || position > From || (position == From && (StartPlaces is { } start && (isAnchored ? index > start : index >= start) || (isAnchored && TakesAnchoredAtStart))))
        && (IsOpenAfter || position < To || (position == To && (EndPlaces is { } end && index < end || (isAnchored && TakesAnchoredAtEnd))));

    /// <summary>Whether a note's custom mark, the text [<paramref name="from"/>, <paramref name="to"/>), is all in it (Word deletes a note with its reference mark).</summary>
    public bool TakesText(int from, int to) => (IsOpenBefore || from >= From) && (IsOpenAfter || to <= To);
}

/// <summary>The edges of a range among the things without length at its two places (<see cref="DocxParagraphEdit.PlacesBefore"/>, <see cref="DocxParagraphEdit.EndPlacesBefore"/>).</summary>
public readonly record struct DocxRangePlaces(int? Start, int? End)
{
    public static DocxRangePlaces Of(DocxParagraphEdit edit) => new(edit.PlacesBefore, edit.EndPlacesBefore);
    /// <summary>The place where the range began, once what is in it went.</summary>
    public DocxRangePlaces AtStart => new(Start, Start);
}

/// <summary>What stands beside a caret that counts no text (<see cref="DocxWindowedDocument.ThingBeside"/>).</summary>
public enum DocxThingBeside : byte
{
    /// <summary>Nothing: the key takes the text's character.</summary>
    Nothing,
    /// <summary>A picture, a symbol, a note's mark, a formula: one press takes it.</summary>
    Deleted,
    /// <summary>A tracked insertion, a link left whole: it holds text the offsets do not count, and a key is refused.</summary>
    Kept,
    /// <summary>
    /// A content control: the key takes nothing. LibreOffice: its two ends are characters of the text that do not go alone (DocumentContentOperationsManager.cxx sw::CalcBreaks), so the press
    /// (delete.cxx SwWrtShell::DelLeft / DelRight) only leaves the cursor on the end's other side, inside it, where it looks the same. Its text is not edited here, so there is no such place.
    /// </summary>
    Control,
}

/// <summary>
/// What a deletion takes beside text: pictures and other objects, symbols, content controls, formulas, note references, links left whole, and the marks that stand
/// in the range with both their ends. LibreOffice (sw/source/core): in the line all of them are characters of the text and go with it (txtnode/ndtxt.cxx SwTextNode::EraseText
/// destroys an attribute that has its own character; a content control's lock is "mostly just remembered", inc/formatcontentcontrol.hxx); an object anchored at a character
/// goes when its anchor is strictly inside the range, at the range's edge only when that paragraph is selected to its end there (undo/undobj.cxx
/// SwUndoSaveContent::DelContentIndex, IsDestroyFrameAnchoredAtChar); a bookmark by <see cref="Paired"/>. Tracked insertions (they have a place, <see cref="Item.HasPlace"/>), comments' marks and references and
/// fields are not touched here. Word next to it: NOTES.md "What a deletion takes beside the text".
/// </summary>
internal static class DocxRangeContent
{
    internal enum ItemKind : byte { Object, Container, NoteReference, Link, Insertion }

    /// <summary>
    /// One item without length, [Start, End) of the paragraph's XML, at <paramref name="Position"/> of the text with <paramref name="Index"/> of those that have a place there before it.
    /// An object is content of the run that opens at RunStart.
    /// </summary>
    internal readonly record struct Item(ItemKind Kind, int Start, int End, int Position, int Index, bool IsAnchored = false, int RunStart = -1, int RunEnd = -1, bool IsBalanced = true, string Name = "", bool IsStand = false)
    {
        /// <summary>
        /// Whether the caret has a place on each side of it. LibreOffice: it is a character of the text (thints.cxx GetCharOfTextAttr); Word: scripts/word-caret-places-probe.ps1. An object anchored at a place in the text
        /// has none, nor has what stands for a field of a note.
        /// </summary>
        public bool HasPlace => !IsAnchored && !IsStand;
        /// <summary>Whether it holds text the offsets do not count: no press beside it takes it (<see cref="DocxThingBeside.Kept"/>, <see cref="DocxThingBeside.Control"/>).</summary>
        public bool IsKept => this is not ({ Kind: ItemKind.Object or ItemKind.NoteReference } or { Kind: ItemKind.Container, Name: "oMath" or "oMathPara", IsBalanced: true });
        /// <summary>How many of those with a place are before what comes right after it.</summary>
        public int After => HasPlace ? Index + 1 : Index;
    }

    /// <summary>Where a mark's end stands in the range.</summary>
    internal enum Side : byte { AtStart, Inside, AtEnd }

    /// <summary>One end of a bookmark or a permission in the range: the <paramref name="Ordinal"/>-th such end of its paragraph.</summary>
    internal readonly record struct Mark(int Ordinal, string Key, bool IsStart, Side Side, bool IsKeptInParagraph = false);

    /// <summary>False: the paragraph surely holds none of these (plain text and notes: a search, no tags read).</summary>
    internal static bool MayHoldItems(string xml) =>
        xml.IndexOf("noteReference", StringComparison.Ordinal) >= 0 || DocxLinks.MayHold(xml) || Named.IsMatch(xml);
    private static readonly Regex Named = new(@"<(?:[A-Za-z_][\w.-]*:)?(?:drawing|pict|object|AlternateContent|sym|noBreakHyphen|softHyphen|ptab|pgNum|ruby|sdt|smartTag|customXml|dir|bdo|oMath|oMathPara|ins|moveTo|(?:day|month|year)(?:Short|Long))[\s/>]",
        RegexOptions.CultureInvariant);

    // ("Range": a tracked move's and a tracked custom XML's)
    private static bool MayHoldMarks(string xml) => xml.IndexOf("bookmark", StringComparison.Ordinal) >= 0 || xml.IndexOf("perm", StringComparison.Ordinal) >= 0 || xml.IndexOf("Range", StringComparison.Ordinal) >= 0;
    /// <summary>
    /// A mark with two ends that go together or not at all (<see cref="Paired"/>). The ends of a tracked move or of tracked custom XML too: Word (scripts/word-cells-marks-probe.ps1, run) leaves one whose other end stands
    /// outside what it deletes, in cells and in the text; a file with half a move it opens as an insertion or a deletion.
    /// </summary>
    private static bool IsMark(string name) => name is "bookmarkStart" or "bookmarkEnd" or "permStart" or "permEnd" || IsTrackedRange(name);
    private static bool IsTrackedRange(string name) => name is "moveFromRangeStart" or "moveFromRangeEnd" or "moveToRangeStart" or "moveToRangeEnd" or "customXmlInsRangeStart" or "customXmlInsRangeEnd"
        or "customXmlDelRangeStart" or "customXmlDelRangeEnd" or "customXmlMoveFromRangeStart" or "customXmlMoveFromRangeEnd" or "customXmlMoveToRangeStart" or "customXmlMoveToRangeEnd";
    private static bool IsStart(string name) => name.EndsWith("Start", StringComparison.Ordinal);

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
                else if (name is "ins" or "moveTo") { if (HoldsRun(child, childClose)) found.Add(new Item(ItemKind.Insertion, tags[child].Start, tags[childClose].End, before, 0, Name: name)); }
                else if (DocxLinks.IsLink(xml, tags, child)) Under(child);
            }
        }
        // (one with nothing drawn in it has no place: Word's own is of its letters)
        bool HoldsRun(int open, int close)
        {
            for (int i = open + 1; i < close; i++)
                if (tags[i].LocalName is "del" or "moveFrom" && tags[i].Kind == DocxEditXmlTagKind.Open) i = DocxEditXmlTags.CloseOf(tags, i);
                else if (tags[i].LocalName == "r") return true;
            return false;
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
        for (int i = 0; i < found.Count; i++)
        {
            Item item = found[i] with { Index = i > 0 && found[i].Position == found[i - 1].Position ? items[i - 1].After : 0 };
            items.Add(item with { IsStand = item.Kind == ItemKind.Link && DocxNoteFields.IsStand(xml, item.Start, xml.IndexOf('>', item.Start)) });
        }
        return items;
    }

    /// <summary>
    /// What a key that deletes finds right before (<paramref name="backward"/>) or behind the caret, of what has no length. What draws nothing there (an empty control, one of hidden text) is gone over, as nobody
    /// sees it beside the caret: <paramref name="places"/> is then the count at the side of what the key acts on.
    /// </summary>
    /// <param name="isDrawn">Whether anything is drawn of the one thing in a paragraph, given as it is drawn (<see cref="ForDrawing"/>): the paragraph's properties and that thing.</param>
    internal static DocxThingBeside Beside(string paragraphXml, int offset, ref int places, bool backward, Func<string, bool> isDrawn)
    {
        DocxNoteFields? fields = DocxNoteFields.TakenFrom(ref paragraphXml);
        string xml = paragraphXml;
        List<Item> all = Items(paragraphXml).FindAll(item => item.HasPlace);
        int first = all.FindIndex(item => item.Position == offset), count = all.Count(item => item.Position == offset);
        for (places = Math.Max(0, Math.Min(places, count)); ; places += backward ? -1 : 1)
        {
            int at = places - (backward ? 1 : 0);
            if (at < 0 || at >= count) return DocxThingBeside.Nothing;
            if (isDrawn(AloneForDrawing(xml, all[first + at], fields))) return all[first + at]is { Name: "sdt" } ? DocxThingBeside.Control : all[first + at].IsKept ? DocxThingBeside.Kept : DocxThingBeside.Deleted;
        }
    }

    /// <summary>The paragraph with nothing in it but its properties and one item (an object in a run of its run's look), as it is drawn.</summary>
    private static string AloneForDrawing(string xml, Item item, DocxNoteFields? fields)
    {
        string thing = xml.Substring(item.Start, item.End - item.Start);
        if (item.RunStart >= 0) thing = DocxParagraphEditor.RunHolding(xml.Substring(item.RunStart, item.RunEnd - item.RunStart), thing);
        string alone = ForDrawing(DocxParagraphEditor.WithContent(xml, _ => thing));
        return fields?.Restored([alone])[0] ?? alone;
    }

    /// <summary>
    /// What a copy of [<paramref name="from"/>, <paramref name="to"/>) of a paragraph takes of what counts no text: what stands inside it, and at its two ends what the counts of
    /// <see cref="DocxParagraphEdit.PlacesBefore"/> put in it. <paramref name="placesBefore"/> null: all at the start; <paramref name="endPlacesBefore"/> null: none at the end, but at the paragraph's own end all.
    /// </summary>
    internal readonly struct Taken(string xml, int from, int to, int length, int? placesBefore, int? endPlacesBefore)
    {
        // (read only where a count tells a side)
        private readonly List<Item> _items = placesBefore is null or 0 && endPlacesBefore is null or 0 ? [] : Items(xml);

        /// <summary>Whether what stands at <paramref name="position"/> of the text and at <paramref name="start"/> of the XML is taken.</summary>
        internal bool Takes(int position, int start)
        {
            if (position < from || position > to) return false;
            int before = position > from && position < to ? 0 : _items.FindAll(item => item.HasPlace && item.Position == position && item.End <= start).Count;
            return (position > from || before >= (placesBefore ?? 0)) && (position < to || (endPlacesBefore is { } end ? before < end : to >= length));
        }
    }

    /// <summary>How many of those stand at <paramref name="offset"/>.</summary>
    internal static int CountAt(string paragraphXml, int offset)
    {
        DocxNoteFields.TakenFrom(ref paragraphXml);
        return PlacesAt(paragraphXml, offset).Count;
    }

    /// <summary>Those with a place of their own at <paramref name="offset"/> of the text (<see cref="Item.HasPlace"/>), in order: what <see cref="DocxParagraphEdit.PlacesBefore"/> counts. The paragraph's fields are out of it, or none is in it.</summary>
    internal static List<Item> PlacesAt(string xml, int offset) => Items(xml).FindAll(item => item.Position == offset && item.HasPlace);

    /// <summary>On the element of each of those in the XML a paragraph is drawn from (never in a document): the renderer puts <see cref="DocxHtml.DocxBlockHtmlRenderer.PlaceAttribute"/> on what it draws of it.</summary>
    internal const string DrawnAttribute = "fdvDrawnPlace", DrawnKept = "kept";
    /// <summary>For tests: drawn without them.</summary>
    internal static bool IsUnmarkedForTest;

    /// <summary>
    /// The paragraph as it is drawn: every one with a place of its own marked, so that the page counts them as the edits do, whatever each shows. Itself when it holds none.
    /// </summary>
    /// <param name="xml">Its fields are out of it, or none is in it.</param>
    internal static string ForDrawing(string xml)
    {
        if (IsUnmarkedForTest) return xml;
        List<Item> items = Items(xml);
        for (int i = items.Count - 1; i >= 0; i--)
        {
            if (!items[i].HasPlace) continue;
            int at = items[i].Start + 1;
            while (xml[at] is not ('>' or '/' or ' ' or '\t' or '\r' or '\n')) at++;
            xml = xml.Insert(at, $" {DrawnAttribute}=\"{(items[i].IsKept ? DrawnKept : "1")}\"");
        }
        return xml;
    }

    /// <summary>False: the block surely holds none of these, nor a field: it is drawn as it is (<see cref="DocxNoteFields.ForDrawing"/>), told from its bytes, no tags read.</summary>
    internal static bool MayBeMarkedForDrawing(ReadOnlySpan<byte> block)
    {
        for (int at = 0; block.Slice(at).IndexOf((byte)'<') is var open and >= 0;)
        {
            at += open + 1;
            ReadOnlySpan<byte> name = block.Slice(at);
            int length = 0, prefix = 0;
            while (length < name.Length && name[length] is not ((byte)'>' or (byte)'/' or (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n')) if (name[length++] == ':') prefix = length;
            name = name.Slice(prefix, length - prefix);
            if (name.Length < 3) { if (name.Length < 2 || name.SequenceEqual("br"u8)) continue; }
            else if (name.SequenceEqual("rPr"u8) || name.SequenceEqual("pPr"u8) || name.SequenceEqual("tab"u8)) continue;
            foreach (byte[] known in MarkedNames) if (name.SequenceEqual(known)) return true;
        }
        return false;
    }
    private static readonly byte[][] MarkedNames = Array.ConvertAll(
    [
        "drawing", "pict", "object", "AlternateContent", "sym", "noBreakHyphen", "softHyphen", "ptab", "pgNum", "ruby", "dayShort", "monthShort", "yearShort", "dayLong", "monthLong", "yearLong",
        "sdt", "smartTag", "customXml", "dir", "bdo", "oMath", "oMathPara", "ins", "moveTo", "footnoteReference", "endnoteReference", "fldChar", "fldSimple", "hyperlink",
    ], System.Text.Encoding.ASCII.GetBytes);

    /// <summary>The same count of a paragraph as it is, fields in it.</summary>
    internal static int PlaceCount(string paragraphXml, int offset)
    {
        DocxNoteFields.TakenFrom(ref paragraphXml);
        return PlacesAt(paragraphXml, offset).Count;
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
        bool IsTaken(Item item) => item.Kind != ItemKind.Insertion && !(item.Kind is ItemKind.Object or ItemKind.Container ? part.KeepsObjects : item.Kind == ItemKind.Link && part.KeepsLinks)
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
                xml = xml.Substring(0, item.Start) + (item.Kind == ItemKind.NoteReference ? "" : MarksIn(xml.Substring(item.Start, item.End - item.Start), withOwnComments: true)) + xml.Substring(item.End);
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
        int run = 0, position = 0, item = 0, ordinal = 0, endIndex = part.EndPlaces ?? 0;
        int startIndex = part.StartPlaces ?? (items.FindLast(one => one.Position == part.From) is { End: > 0 } last ? last.After : 0);
        foreach (int tag in MarkTags(tags))
        {
            int at = tags[tag].Start;
            for (; run < runs.Count && runs[run].end <= at; run++) position += runs[run].text.Length;
            while (item < items.Count && items[item].End <= at) item++;
            Side? side;
            if (item < items.Count && items[item].Start < at) side = isTaken(items[item])
                // (a tracked insertion in the range stays, not the marks of a pair in it)
                || (items[item].Kind == ItemKind.Insertion && part.Takes(items[item].Position, items[item].Index, isAnchored: false)) ? Side.Inside : null;
            else
            {
                int index = item > 0 && items[item - 1].Position == position ? items[item - 1].After : 0;
                int toStart = part.IsOpenBefore ? 1 : position != part.From ? position.CompareTo(part.From) : index.CompareTo(startIndex);
                int toEnd = part.IsOpenAfter ? -1 : position != part.To ? position.CompareTo(part.To) : index.CompareTo(endIndex);
                side = toStart < 0 || toEnd > 0 ? null : toStart == 0 ? Side.AtStart : toEnd == 0 ? Side.AtEnd : Side.Inside;
            }
            if (side is { } stands && KeyOf(xml, tags[tag]) is { } key)
                marks.Add(new Mark(ordinal, key, IsStart(tags[tag].LocalName), stands, IsReferenceTarget(xml, tags[tag])));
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
        void Pair(int start, int end)
        {
            if (isOneParagraph && (marks[start].IsKeptInParagraph || marks[end].IsKeptInParagraph)) return;
            Side from = marks[start].Side, to = marks[end].Side;
            if (from == Side.Inside || to == Side.Inside || (from == to ? from == Side.AtStart : isWholeParagraphs)) { going.Add(start); going.Add(end); }
        }
        for (int i = 0; i < marks.Count; i++)
        {
            if (!open.TryGetValue(marks[i].Key, out List<int>? starts)) open[marks[i].Key] = starts = [];
            if (marks[i].IsStart) starts.Add(i);
            else if (starts.Count > 0) { Pair(starts[starts.Count - 1], i); starts.RemoveAt(starts.Count - 1); }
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
    internal static void MarksInside(string xml, List<Mark> marks)
    {
        if (!MayHoldMarks(xml)) return;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        int ordinal = 0;
        foreach (int tag in MarkTags(tags))
        {
            if (KeyOf(xml, tags[tag]) is { } key) marks.Add(new Mark(ordinal, key, IsStart(tags[tag].LocalName), Side.Inside));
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
            if (IsMark(name)) yield return i;
            else if (HoldsDrawing(name)) i = DocxEditXmlTags.CloseOf(tags, i);
        }
    }

    /// <summary>What stays of a content control, a link or a table that goes: the marks in it, whose other ends may stand outside, and comments' (<paramref name="withOwnComments"/>: also of a comment
    /// that has its ends and its reference in it, which goes with a table, as in Word: scripts/word-marks-order-probe.ps1, run. One of which a part is outside stays whole, never one end of it alone).</summary>
    internal static string MarksIn(string xml, bool withOwnComments)
    {
        if (!MayHoldMarks(xml) && xml.IndexOf("comment", StringComparison.Ordinal) < 0) return "";
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        HashSet<string>? own = withOwnComments ? null : OwnComments(xml, tags);
        bool Stays(int tag) => own is null || KeyOf(xml, tags[tag]) is not { } key || !own.Contains(key);
        var kept = new StringBuilder();
        int runOpen = -1;
        for (int i = 0; i < tags.Count; i++)
        {
            if (tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            string name = tags[i].LocalName;
            if (HoldsDrawing(name)) { i = DocxEditXmlTags.CloseOf(tags, i); continue; }
            if (name == "r") runOpen = i;
            if (IsMark(name) || (name is "commentRangeStart" or "commentRangeEnd" && Stays(i)))
                kept.Append(xml, tags[i].Start, tags[DocxEditXmlTags.CloseOf(tags, i)].End - tags[i].Start);
            else if (name == "commentReference" && runOpen >= 0 && Stays(i))
                kept.Append($"<{tags[runOpen].Prefix}r>").Append(xml, tags[i].Start, tags[DocxEditXmlTags.CloseOf(tags, i)].End - tags[i].Start).Append($"</{tags[runOpen].Prefix}r>");
        }
        return kept.ToString();
    }

    /// <summary>The comments with their reference in the fragment and none of their range's ends alone in it.</summary>
    private static HashSet<string> OwnComments(string xml, List<DocxEditXmlTag> tags)
    {
        HashSet<string> referred = [], oneEnd = [];
        foreach (DocxEditXmlTag tag in tags)
        {
            if (tag.Kind == DocxEditXmlTagKind.Close || !tag.LocalName.StartsWith("comment", StringComparison.Ordinal) || KeyOf(xml, tag) is not { } key) continue;
            if (tag.LocalName == "commentReference") referred.Add(key);
            else if (tag.LocalName is "commentRangeStart" or "commentRangeEnd" && !oneEnd.Remove(key)) oneEnd.Add(key);
        }
        referred.ExceptWith(oneEnd);
        return referred;
    }

    /// <summary>
    /// What stood between two blocks, both in what is replaced: the marks, which go on in the paragraph that is made, in their order (ECMA-376 Part 1 EG_RunLevelElts holds them beside runs as well as between
    /// blocks), a proofing mark not; <paramref name="rest"/>: what stands between blocks alone (an w:altChunk).
    /// </summary>
    internal static string MarksBetween(string xml, out string rest)
    {
        rest = "";
        if (string.IsNullOrWhiteSpace(xml)) return "";
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        string marks = "";
        for (int i = 0; i < tags.Count; i++)
        {
            int close = DocxEditXmlTags.CloseOf(tags, i);
            string name = tags[i].LocalName, one = xml.Substring(tags[i].Start, tags[close].End - tags[i].Start);
            if (IsMark(name) || name is "commentRangeStart" or "commentRangeEnd") marks += one;
            else if (name != "proofErr") rest += one;
            i = close;
        }
        return marks;
    }

    private static readonly Regex Id = new(@"\s(?:[A-Za-z_][\w.-]*:)?id\s*=\s*(?:""(?<v>[^""]*)""|'(?<v>[^']*)')", RegexOptions.CultureInvariant);
    private static readonly Regex ReferenceTarget = new(@"\s(?:[A-Za-z_][\w.-]*:)?name\s*=\s*[""']__Ref(?:Heading|NumPara)__", RegexOptions.CultureInvariant);

    private static string? KeyOf(string xml, DocxEditXmlTag tag) =>
        Id.Match(xml.Substring(tag.Start, tag.End - tag.Start)) is { Success: true } id
            ? (IsTrackedRange(tag.LocalName) ? tag.LocalName.Substring(0, tag.LocalName.IndexOf("Range", StringComparison.Ordinal)) + " " : tag.LocalName.Substring(0, 1)) + id.Groups["v"].Value : null;

    private static bool IsReferenceTarget(string xml, DocxEditXmlTag tag) => tag.LocalName == "bookmarkStart" && ReferenceTarget.IsMatch(xml.Substring(tag.Start, tag.End - tag.Start));
}
