using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// Restart at 1, set the number, continue the previous list (<see cref="DocxParagraphLists.Renumbering"/>). Word's stored form is written: a
/// restarted list is a w:num of its own over the same w:abstractNum with a w:startOverride, and the items after it that belong to it name that
/// num. LibreOffice marks the one paragraph instead (sw/source/core/doc/docnum.cxx SwDoc::SetNumRuleStart sets IsListRestart,
/// SwDoc::SetNodeNumStart its value) and makes Word's form only on export (sw/source/filter/ww8/wrtw8num.cxx OverrideNumRule,
/// docxattributeoutput.cxx OverrideNumberingDefinition); its SwDoc::ReplaceNumRule moves every item of a list to another in one undo step, as here.
/// Which items follow is Word's, measured (scripts/word-indent-probe.ps1 -Part numbers).
/// </summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>A list item: its own w:numId or its style's, its level.</summary>
    private readonly record struct ListItem(int NumId, int Level, bool IsBullet);

    /// <summary>
    /// Reads the body's list items a stretch at a time, either way from a block: the bytes are searched for w:numId and for the names of the
    /// styles that name a list, and only the blocks with one are read as XML (all of them when the default style names one). Nothing of the body is kept but the distinct paragraph
    /// properties met (a document's thousands of items share a few).
    /// </summary>
    private sealed class ListItemScan
    {
        private const int StretchBytes = 256 * 1024;
        private readonly DocxWindowedDocument _document;
        private readonly DocxLiveBody _live;
        private readonly DocxPieceTree _tree;
        private readonly List<byte[]> _needles = [Encoding.ASCII.GetBytes("numId")];
        private readonly Dictionary<string, ListItem?> _byProperties = new(StringComparer.Ordinal);

        public ListItemScan(DocxWindowedDocument document, DocxLiveBody live)
        {
            (_document, _live, _tree) = (document, live, live.Tree);
            if (document._styles.NumberingOf(null).numId > 0)
            {
                // the default style names a list: every paragraph may be an item
                _needles = [Encoding.ASCII.GetBytes("w:p")];      // (without the "<": a hit is past its block's first byte)
                return;
            }
            foreach ((string id, XElement _) in document._styles.ParagraphStyles())
                if (document._styles.NumberingOf(id).numId > 0) _needles.Add(Encoding.UTF8.GetBytes("\"" + DocxEditXmlText.EscapeAttribute(id) + "\""));
        }

        public string Xml(int block)
        {
            long start = _tree.BlockStartOffset(block);
            return _live.ReadString(start, _tree.BlockEndOffset(block) - start);
        }

        /// <summary>The blocks from <paramref name="first"/> to the body's end that may hold a list item, in order.</summary>
        public IEnumerable<int> Forward(int first)
        {
            for (int from = first; from < _tree.BlockCount;)
            {
                long start = _tree.BlockStartOffset(from);
                int to = Math.Max(from + 1, _tree.BlocksBefore(start + StretchBytes));
                foreach (int block in Hits(from, to)) yield return block;
                from = to;
            }
        }

        /// <summary>The blocks before <paramref name="end"/> that may hold a list item, the nearest first.</summary>
        public IEnumerable<int> Backward(int end)
        {
            for (int to = end; to > 0;)
            {
                int from = Math.Min(to - 1, _tree.BlocksBefore(_tree.BlockStartOffset(to - 1) - StretchBytes));
                List<int> blocks = Hits(from, to);
                for (int i = blocks.Count - 1; i >= 0; i--) yield return blocks[i];
                to = from;
            }
        }

        private List<int> Hits(int from, int to)
        {
            long start = _tree.BlockStartOffset(from);
            byte[] bytes = _live.Read(start, _tree.BlockEndOffset(to - 1) - start);
            var blocks = new List<int>();
            // each needle's next place; the nearest of them says the block, and the search goes on after that block
            var next = new int[_needles.Count];
            for (int at = 0; at < bytes.Length;)
            {
                int nearest = int.MaxValue;
                for (int i = 0; i < next.Length; i++)
                {
                    if (next[i] < at || at == 0)
                    {
                        int found = bytes.AsSpan(at).IndexOf(_needles[i]);
                        next[i] = found < 0 ? int.MaxValue : at + found;
                    }
                    nearest = Math.Min(nearest, next[i]);
                }
                if (nearest == int.MaxValue) break;
                int block = _tree.BlocksBefore(start + nearest) - 1;
                blocks.Add(block);
                at = (int)(_tree.BlockEndOffset(block) - start);
            }
            return blocks;
        }

        /// <summary>
        /// The block's paragraphs in order: the paragraph itself, or those of its table's cells or content control (Word counts and renumbers
        /// them too; a text box's are a story of their own).
        /// </summary>
        public static List<(int Start, int End)> Paragraphs(string xml)
        {
            var paragraphs = new List<(int Start, int End)>();
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
            for (int i = 0; i < tags.Count; i++)
            {
                if (tags[i].Kind == DocxEditXmlTagKind.Close || tags[i].LocalName != "p" || tags[i].Prefix != "w:") continue;
                int close = DocxEditXmlTags.CloseOf(tags, i);
                paragraphs.Add((tags[i].Start, tags[close].End));
                i = close;
            }
            return paragraphs;
        }

        /// <summary>The paragraph's list, null when it is no item.</summary>
        public ListItem? ItemOf(string paragraph)
        {
            string key = OwnProperties(paragraph);
            if (key.Length > 0 && _byProperties.TryGetValue(key, out ListItem? known)) return known;
            (int numId, int level) = DocxParagraphPropertyXml.DirectNumbering(paragraph, "w:");
            (bool isList, bool isBullet, int listNumId, int listLevel) = _document.ListOfLocked(DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(paragraph, "pStyle"), "w:val"), numId, level);
            ListItem? item = isList ? new ListItem(listNumId, Math.Min(8, Math.Max(0, listLevel)), isBullet) : null;
            if (key.Length > 0) _byProperties[key] = item;
            return item;
        }

        /// <summary>
        /// The w:pPr right after the paragraph's start tag, up to its first end tag (a w:pPrChange's, which comes after the paragraph's own
        /// properties), "-" when the paragraph holds none; "" when another place has one: it may be a text box's.
        /// </summary>
        private static string OwnProperties(string paragraph)
        {
            int start = DocxEditXmlTags.TagEnd(paragraph, 0);
            while (start < paragraph.Length && char.IsWhiteSpace(paragraph[start])) start++;
            if (string.CompareOrdinal(paragraph, start, "<w:pPr", 0, 6) != 0) return paragraph.IndexOf("<w:pPr", start, StringComparison.Ordinal) < 0 ? "-" : "";
            int tagEnd = DocxEditXmlTags.TagEnd(paragraph, start);
            int end = paragraph[tagEnd - 2] == '/' ? tagEnd : paragraph.IndexOf("</w:pPr>", tagEnd, StringComparison.Ordinal);
            return end < 0 ? "" : paragraph.Substring(start, end - start);
        }
    }

    /// <summary>
    /// <see cref="DocxParagraphLists.Renumbering"/> on the range's first numbered item: that item and those after it that go with it get one
    /// w:num, in one splice (one undo step; blocks between them are taken over by reference). Refused when the range has no such item.
    /// </summary>
    private DocxEditOutcome RenumberListLocked(DocxLiveBody live, int blockIndex, DocxParagraphSetFormat edit)
    {
        if (edit.EndBlock < blockIndex) throw new ArgumentException("The range ends before it starts.");
        if (!HasParagraphLocked(blockIndex, edit.EndBlock)) throw new DocxEditRefusedException("The numbers of a list in table cells are not changed yet.");
        var scan = new ListItemScan(this, live);
        int first = -1;
        ListItem item = default;
        for (int block = blockIndex; block <= edit.EndBlock && first < 0; block++)
            if (_blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph && scan.ItemOf(scan.Xml(block).TrimStart()) is { IsBullet: false } found) (first, item) = (block, found);
        if (first < 0) throw new DocxEditRefusedException("No numbered list item is selected.");

        (bool continues, int startAt) = DocxParagraphLists.Renumbering(edit.Format.List!)!.Value;
        int numId;
        if (!continues) numId = RestartedNumIdLocked(item, startAt);
        else if (ListToContinueLocked(scan, first, item) is { } above) (first, item, numId) = above;
        else return new DocxEditOutcome(false) { HasListItem = true };
        bool changed = GiveNumLocked(live, scan, first, item, numId, out int[]? changedBlocks);
        return new DocxEditOutcome(changed) { HasListItem = true, ChangedBlocks = changedBlocks };
    }

    /// <summary>
    /// A new w:num that counts <paramref name="item"/>'s level from <paramref name="startAt"/>: the item's own abstractNum (which other lists may
    /// share) and its num's own levels, as Word writes it; the num's other starts stay behind with it.
    /// </summary>
    private int RestartedNumIdLocked(ListItem item, int startAt)
    {
        XNamespace w = DocxStyleCascade.W;
        DocxNumberingDefinitions numbering = _parts.Numbering;
        XElement held = numbering.NumOf(item.NumId) ?? throw new DocxEditRefusedException("The list has no definition of its own.");
        int numId = numbering.MaxIds.NumId + 1;
        static int LevelOf(XElement element) => DocxStyleCascade.TwipsAttribute(element, "ilvl") ?? 0;
        var overrides = held.Elements(w + "lvlOverride").Where(level => level.Element(w + "lvl") is not null)
            .Select(level => new XElement(w + "lvlOverride", new XAttribute(w + "ilvl", LevelOf(level)), new XElement(level.Element(w + "lvl")!))).ToList();
        XElement? own = overrides.LastOrDefault(level => LevelOf(level) == item.Level);
        if (own is null) overrides.Add(own = new XElement(w + "lvlOverride", new XAttribute(w + "ilvl", item.Level)));
        own.AddFirst(new XElement(w + "startOverride", new XAttribute(w + "val", startAt)));
        var num = new XElement(w + "num", new XAttribute(XNamespace.Xmlns + "w", w.NamespaceName), new XAttribute(w + "numId", numId),
            new XElement(w + "abstractNumId", new XAttribute(w + "val", (string?)held.Element(w + "abstractNumId")?.Attribute(w + "val") ?? "0")), overrides.OrderBy(LevelOf));
        numbering.Add(null, num);
        _addedLists.Add((null, num));
        return numId;
    }

    /// <summary>The lists an undo history brought that the file does not have, and whether the journal holds them.</summary>
    private readonly List<(XElement? AbstractNum, XElement Num)> _listsNotInFile = [];
    private bool _areListsJournaled;

    /// <summary>The lists added before the save (<see cref="DocxEditHistory"/>): still ours, those the file did not get known again.</summary>
    private void AdoptAddedListsLocked(IReadOnlyList<(XElement? AbstractNum, XElement Num)> lists)
    {
        if (lists.Count == 0) return;
        DocxNumberingDefinitions numbering = _parts.Numbering;
        foreach ((XElement? abstractNum, XElement num) in lists)
        {
            if (DocxStyleCascade.TwipsAttribute(num, "numId") is { } numId && numbering.NumOf(numId) is null)
            {
                numbering.Add(abstractNum, num);
                _listsNotInFile.Add((abstractNum, num));
            }
            _addedLists.Add((abstractNum, num));
        }
    }

    /// <summary>
    /// The list above that Continue Previous List joins <paramref name="item"/> to, and the item it joins from: the nearest one of the same
    /// abstractNum, else the nearest; only one with an item at the item's level or above it. An item with one of its own list above it goes on
    /// counting already (null) - unless that list was restarted: then it is taken from its first item, which is what Word's numbers show.
    /// </summary>
    private (int First, ListItem Item, int NumId)? ListToContinueLocked(ListItemScan scan, int first, ListItem item)
    {
        DocxNumberingDefinitions numbering = _parts.Numbering;
        int? ofItem = numbering.AbstractIdOf(item.NumId);
        bool isRestarted = Enumerable.Range(0, 9).Any(level => numbering.StartOverrideOf(item.NumId, level) is not null);
        int? nearest = null;
        foreach (int block in scan.Backward(first))
        {
            string xml = scan.Xml(block);
            List<(int Start, int End)> paragraphs = ListItemScan.Paragraphs(xml);
            for (int i = paragraphs.Count - 1; i >= 0; i--)
            {
                if (scan.ItemOf(xml.Substring(paragraphs[i].Start, paragraphs[i].End - paragraphs[i].Start)) is not { IsBullet: false } above) continue;
                if (above.NumId == item.NumId)
                {
                    if (!isRestarted || nearest is not null) return null;
                    // the restarted list from here; an item in a cell cannot be the one the page starts from, but its list is the same
                    if (above.Level <= item.Level) (first, item) = (block, above);
                    continue;
                }
                if (above.Level > item.Level) continue;
                if (numbering.AbstractIdOf(above.NumId) == ofItem) return (first, item, above.NumId);
                nearest ??= above.NumId;
            }
        }
        return nearest is { } other ? (first, item, other) : null;
    }

    /// <summary>
    /// <paramref name="numId"/> on <paramref name="item"/> in block <paramref name="first"/> and on the items after it of the same num at its
    /// level or deeper, up to the first one of that num at a level above it.
    /// </summary>
    private bool GiveNumLocked(DocxLiveBody live, ListItemScan scan, int first, ListItem item, int numId, out int[]? changedBlocks)
    {
        var context = new ParagraphFormatContext(this, numId);
        var shapes = new Dictionary<string, string>(StringComparer.Ordinal);
        DocxPieceTree tree = live.Tree;
        DocxPieceRunBuilder builder = live.NewRunBuilder();
        var changed = new List<int>();
        int last = -1;
        long kept = 0;
        bool isOver = false;
        foreach (int block in scan.Forward(first))
        {
            string xml = scan.Xml(block);
            var changes = new List<(int, int, string)>();
            foreach ((int start, int end) in ListItemScan.Paragraphs(xml))
            {
                string paragraph = xml.Substring(start, end - start);
                if (scan.ItemOf(paragraph) is not { } held || held.NumId != item.NumId) continue;
                if (held.Level < item.Level)
                {
                    if (last < 0 && changes.Count == 0) continue;       // a table: before the list's first item in it
                    isOver = true;
                    break;
                }
                changes.Add((start, end, Numbered(paragraph, held)));
            }
            if (changes.Count > 0)
            {
                long blockStart = tree.BlockStartOffset(block);
                if (last < 0) first = block;
                else builder.AddExisting(kept, blockStart);
                string made = DocxTableEditor.Splice(xml, changes);
                builder.Add(Encoding.UTF8.GetBytes(last < 0 ? DocxLiveBody.TrimLeadingBodyWhitespace(made) : made), OneBlock);
                kept = tree.BlockEndOffset(block);
                last = block;
                if (changed.Count > 0 && changed[changed.Count - 1] == block - 1) changed[changed.Count - 1] = block;
                else { changed.Add(block); changed.Add(block); }
            }
            if (isOver) break;
        }
        changedBlocks = null;
        if (last < 0) return false;
        SpliceRunLocked(live, first, last, builder);
        // not marked on the undo step (MarkLastChangedBlocks): items this did not change can show other numbers too, so an undo draws what is shown again
        // more ranges than an edit tells: the whole of them as one, so that the page redraws from the first (which may stand before the range)
        changedBlocks = changed.Count <= 2 * DocxEditOutcome.MaxChangedBlockRanges ? changed.ToArray() : [first, last];
        return true;

        string Numbered(string paragraph, ListItem held)
        {
            if (DocxParagraphPropertyXml.Head(paragraph) is not { } split) return DocxParagraphPropertyXml.WithNumId(paragraph, numId, held.Level, context);
            string properties = split.Head.Substring(split.TagEnd);
            if (!shapes.TryGetValue(properties, out string? made))
            {
                string numbered = DocxParagraphPropertyXml.WithNumId("<w:p>" + properties + "</w:p>", numId, held.Level, context);
                made = shapes[properties] = numbered.Substring(5, numbered.Length - 11);
            }
            return string.Concat(split.Head.Substring(0, split.TagEnd), made, split.Tail);
        }
    }
}
