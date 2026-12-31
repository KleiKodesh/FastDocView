using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.DocxHtml;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>Home > Paragraph: paragraph properties over a range (<see cref="DocxParagraphSetFormat"/>), Sort, and a paragraph's look.</summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>The list each Bullets / Numbering / Multilevel spec made last (a bullet list is shared; a number list continues from the paragraph above).</summary>
    private readonly Dictionary<string, int> _formatListNumIds = new(StringComparer.Ordinal);

    /// <param name="listNumId">The list a paragraph is put in: asked for at the first one, so a range that takes none makes no list (a definition no journal record brings back).</param>
    private sealed class ParagraphFormatContext(DocxWindowedDocument document, Func<int>? listNumId = null) : IDocxParagraphFormatContext
    {
        private int? _listNumId;
        public int ListNumId => _listNumId ??= listNumId?.Invoke() ?? 0;
        public string? StyleWithList(string? styleId, bool isListed)
        {
            bool isDefault = styleId is null || styleId == document._styles.DefaultParagraphStyleId;
            if (isListed) return isDefault ? document.BuiltInStyleLocked("List Paragraph") ?? styleId : styleId;
            return !isDefault && styleId == document._styles.ParagraphStyleIdByName("List Paragraph") ? null : styleId;
        }
        /// <summary>A paragraph asked about was a list item.</summary>
        public bool HasListItem { get; private set; }
        public bool IsRightToLeft(string? styleId) => document._styles.ResolveParagraphStyle(styleId).IsRightToLeft;
        private int? _move;
        /// <summary>The paragraphs just before and after the one being formatted (null: none, or not a paragraph of the same cell).</summary>
        public Func<(string? Before, string? After)>? Around { get; set; }
        public int IndentMove(DocxParagraphIndents first, int steps)
        {
            if (_move is { } known) return known;
            (string? before, string? after) = Around?.Invoke() ?? default;
            var stops = new List<int>();
            foreach (string? beside in new[] { before, after })
                if (beside is not null) stops.AddRange(DocxParagraphPropertyXml.IndentsOf(beside, this).Stops);
            int position = first.Position;
            for (int i = 0; i < Math.Abs(steps); i++) position += DocxParagraphIndents.Step(position, steps > 0, document._styles.Compatibility.DefaultTabStopTwips, stops);
            _move = position - first.Position;
            return _move.Value;
        }
        private readonly Dictionary<string, IReadOnlyList<XElement>> _indents = new(StringComparer.Ordinal);
        private IReadOnlyList<XElement> _tableIndents = [];
        public IReadOnlyList<XElement> IndentsElsewhere { get; private set; } = [];
        private DocxTableText.Table? _table;
        private DocxTableCellConditions? _conditions;
        /// <summary>The parts of the table's style that indent.</summary>
        private DocxTableConditions _indentingParts;
        private DocxTableText.Cell? _cell;
        /// <summary>
        /// The table style of the cell the next paragraph is in and the style's parts that apply there ("" in the body): their w:ind is under
        /// the paragraph style's (<see cref="DocxStyleCascade.ResolveParagraphStyleInTable"/>).
        /// </summary>
        public string TableStyle { get; private set; } = "";
        /// <summary>The next paragraph is in <paramref name="cell"/> of <paramref name="text"/> (null: in the body).</summary>
        public void InCell(DocxTableText? text, DocxTableText.Cell? cell)
        {
            if (ReferenceEquals(cell, _cell)) return;
            _cell = cell;
            if (!ReferenceEquals(cell?.Row.Table, _table))
            {
                _table = cell?.Row.Table;
                _conditions = cell is null ? null : new DocxTableCellConditions(text!, cell.Row.Table, document._styles);
                _indentingParts = DocxTableConditions.None;
                if (_conditions?.StyleId is { } tableStyle)
                    foreach ((string _, XElement held) in document._styles.ChainOf(tableStyle))
                        foreach (XElement part in held.Elements(DocxStyleCascade.W + "tblStylePr"))
                            if (IndentOf(part) is not null)
                                foreach ((DocxTableConditions condition, string type) in DocxTableConditionOrder.Layers)
                                    if (type == (string?)part.Attribute(DocxStyleCascade.W + "type")) _indentingParts |= condition;
            }
            // cells that differ in parts that indent nothing are alike (Table Grid: every cell)
            DocxTableConditions conditions = _indentingParts == DocxTableConditions.None ? DocxTableConditions.None : _conditions!.Of(cell!) & _indentingParts;
            string style = _conditions?.StyleId is { } id ? id + "\u0001" + ((int)conditions).ToString(CultureInfo.InvariantCulture) + "\u0001" : "";
            if (style == TableStyle) return;
            TableStyle = style;
            _indents.Clear();
            // each style's whole-table part, then the parts for the cell in their order (DocxStyleCascade.TableStyleTextLayers)
            var chain = _conditions?.StyleId is { } styleId ? document._styles.ChainOf(styleId) : [];
            var indents = chain.Select(held => IndentOf(held.Style)).OfType<XElement>().ToList();
            var elsewhere = new List<XElement>();
            foreach ((DocxTableConditions condition, string type) in DocxTableConditionOrder.Layers)
                foreach ((string _, XElement held) in chain)
                    foreach (XElement part in held.Elements(DocxStyleCascade.W + "tblStylePr"))
                        if ((string?)part.Attribute(DocxStyleCascade.W + "type") == type && IndentOf(part) is { } indent)
                            ((conditions & condition) != 0 ? indents : elsewhere).Add(indent);
            (_tableIndents, IndentsElsewhere) = (indents, elsewhere);
        }
        private static XElement? IndentOf(XElement style) => style.Element(DocxStyleCascade.W + "pPr")?.Element(DocxStyleCascade.W + "ind");
        public IReadOnlyList<XElement> StyleIndents(string? styleId)
        {
            styleId ??= document._styles.DefaultParagraphStyleId;
            if (_indents.TryGetValue(styleId ?? "", out IReadOnlyList<XElement>? held)) return held;
            var indents = new List<XElement>();
            if (document.DefaultIndentLocked() is { } ofDocument) indents.Add(ofDocument);
            indents.AddRange(_tableIndents);
            indents.AddRange(document._styles.ChainOf(styleId).Select(style => IndentOf(style.Style)).OfType<XElement>());
            return _indents[styleId ?? ""] = indents;
        }
        public int IndentsUnderStyleList(string? styleId)
        {
            int above = 0;
            foreach ((string _, XElement style) in Enumerable.Reverse(document._styles.ChainOf(styleId ?? document._styles.DefaultParagraphStyleId)))
            {
                if (IndentOf(style) is not null) above++;
                if (style.Element(DocxStyleCascade.W + "pPr")?.Element(DocxStyleCascade.W + "numPr")?.Element(DocxStyleCascade.W + "numId") is not null) return StyleIndents(styleId).Count - above;
            }
            return StyleIndents(styleId).Count;
        }
        public XElement? LevelIndent(string? styleId, int numId, int level)
        {
            (bool isList, _, int listNumId, int listLevel) = document.ListOfLocked(styleId, numId, level);
            DocxNumberingDefinitions numbering = document._parts.Numbering;
            return isList && numbering.AbstractIdOf(listNumId) is { } abstractId
                ? numbering.LevelOf(listNumId, abstractId, Math.Min(Math.Max(listLevel, 0), 8))?.ParagraphProperties?.Element(DocxStyleCascade.W + "ind") : null;
        }
        public int CharacterUnit(string? styleId) => document._styles.ResolveParagraphStyle(styleId).RunFormatting.FontSizeHalfPoints is > 0 and int size ? size * 10 : 200;
        public (bool IsList, int NumId, int Level) ListOf(string? styleId, int numId, int level)
        {
            (bool isList, _, int resolvedNumId, int resolvedLevel) = document.ListOfLocked(styleId, numId, level);
            HasListItem |= isList;
            return (isList, resolvedNumId, resolvedLevel);
        }
    }

    private (bool IsRead, XElement? Indent) _defaultIndent;

    /// <summary>
    /// The w:ind of styles.xml's w:docDefaults / w:pPrDefault, read on first use: a forward-only reader that stops at the first w:style
    /// (CT_Styles puts w:docDefaults first). No edit changes it.
    /// </summary>
    private XElement? DefaultIndentLocked()
    {
        if (_defaultIndent.IsRead) return _defaultIndent.Indent;
        XNamespace w = DocxStyleCascade.W;
        XElement? indent = null;
        if (_parts.PartNames.Styles is { } name && _parts.ReadPartBytes(name) is { } bytes)
        {
            using var reader = System.Xml.XmlReader.Create(new MemoryStream(bytes, writable: false), new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Ignore });
            try
            {
                while (reader.Read())
                {
                    if (reader.NodeType != System.Xml.XmlNodeType.Element || reader.NamespaceURI != w.NamespaceName) continue;
                    if (reader.LocalName == "style") break;
                    if (reader.LocalName != "docDefaults") continue;
                    indent = ((XElement)XNode.ReadFrom(reader)).Element(w + "pPrDefault")?.Element(w + "pPr")?.Element(w + "ind");
                    break;
                }
            }
            catch (System.Xml.XmlException) { }     // a broken part: what the cascade could not read either
        }
        _defaultIndent = (true, indent);
        return indent;
    }

    /// <summary>
    /// The paragraphs blockIndex..EndBlock with the format's properties: one splice, one undo step. Paragraphs of one w:pPr
    /// are formatted once (VS Code-like: the cost is in the distinct shapes, not in the paragraph count).
    /// </summary>
    private DocxEditOutcome SetParagraphFormatLocked(DocxLiveBody live, int blockIndex, DocxParagraphSetFormat edit)
    {
        edit.Format.Validate();
        DocxParagraphFormat format = edit.Format.Decided(() => ParagraphsOfRangeLocked(live, blockIndex, edit).FirstOrDefault() is { } paragraph ? ParagraphLooksLocked(paragraph) : null,
            kind => DocxParagraphFormat.IsWholeRange(ParagraphsOfRangeLocked(live, blockIndex, edit).Select(paragraph => ListItemLocked(kind, paragraph))),
            sides => AreBorderedLocked(ParagraphsOfRangeLocked(live, blockIndex, edit), sides));
        // a marker the paragraph does not hold is refused before a list is made for it
        if (format.DeleteTextStart > 0) DocxParagraphEditor.ReplaceText(CurrentBlockXmlLocked(blockIndex).TrimStart(), 0, format.DeleteTextStart, "");
        // looked for before the body changes: the paragraph above is the one above the range
        string? above = format.List is { } list && list != "none" && !list.StartsWith("bullet:", StringComparison.Ordinal) ? ListAboveLocked(live, StartOfFirstParagraphLocked(live, blockIndex, edit.Offset)) : null;
        var context = new ParagraphFormatContext(this, () => FormatListNumIdLocked(format.List!, above));
        var shapes = new Dictionary<string, string>(StringComparer.Ordinal);
        int tables = 0;
        bool inTable = false;
        bool setsIndents = format.IndentStart is not null || format.IndentEnd is not null || format.FirstLine is not null || format.IndentSteps != 0 || format.List is not null;
        string? BodyParagraph(int block) => block >= 0 && block < _blocks.BlockCount && _blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph ? CurrentBlockXmlLocked(block).TrimStart() : null;
        string Formatted(int block, string held)
        {
            if (format.IndentSteps != 0 && !inTable) context.Around = () => (BodyParagraph(block - 1), BodyParagraph(block + 1));
            // the body's whitespace before a block (the first of a range holds it) stays before it
            int start = held.IndexOf('<');
            string lead = start > 0 ? held.Substring(0, start) : "", xml = start > 0 ? held.Substring(start) : held;
            if (format.DeleteTextStart > 0 && block == blockIndex) xml = DocxParagraphEditor.ReplaceText(xml, 0, format.DeleteTextStart, "");
            if (DocxParagraphPropertyXml.Head(xml) is not { } split) return lead + DocxParagraphPropertyXml.Apply(xml, format, context);
            // the start tag is not part of the shape: Word gives each paragraph a w14:paraId of its own
            string prefix = DocxParagraphPropertyXml.PrefixOf(xml), opening = $"<{prefix}p>", closing = $"</{prefix}p>", properties = split.Head.Substring(split.TagEnd);
            string shape = context.TableStyle + opening + properties;
            if (!shapes.TryGetValue(shape, out string? made))
            {
                string formatted = DocxParagraphPropertyXml.Apply(opening + properties + closing, format, context);
                made = shapes[shape] = formatted.Substring(opening.Length, formatted.Length - opening.Length - closing.Length);
            }
            return string.Concat(lead, split.Head.Substring(0, split.TagEnd), made, split.Tail);
        }
        // LibreOffice does: every paragraph of the range alike, in cells and content controls too (sw/source/core/edit/ednumber.cxx SwEditShell::SetCurNumRule,
        // docnum.cxx SwDoc::SetNumRule: the nodes from the selection's start to its end)
        bool changed = ReplaceParagraphsLocked(live, blockIndex, edit.EndBlock, Formatted, countTable: () => tables++, inTable: (edit.Offset, edit.EndOffset), takesControls: true,
            editTable: (block, text, textStart, cells) =>
            {
                var indented = new HashSet<DocxTableText.Cell>();
                inTable = true;
                try
                {
                    return DocxTableEditor.EditParagraphs(text, block == blockIndex ? edit.Offset - textStart : 0, PlaceFrom(textStart, block == edit.EndBlock ? edit.EndOffset : int.MaxValue), cells, (at, paragraph) =>
                    {
                        // (one in a cell merged away has no neighbours that are drawn)
                        if (at < 0) { context.InCell(null, null); context.Around = () => (null, null); }
                        if (!setsIndents || at < 0) return Formatted(block, paragraph);
                        DocxTableText.Cell cell = text.Paragraphs[at].Cell;
                        // a content control's own paragraphs are the body's
                        bool isInCell = !text.IsControl || !text.IsOwn(text.Paragraphs[at]);
                        context.InCell(isInCell ? text : null, isInCell ? cell : null);
                        context.Around = () => AroundInCell(text, at) is var (before, after) && isInCell ? (before, after)
                            : (before ?? (at == 0 ? BodyParagraph(block - 1) : null), after ?? (at == text.Paragraphs.Count - 1 ? BodyParagraph(block + 1) : null));
                        string made = Formatted(block, paragraph);
                        if (isInCell && !ReferenceEquals(made, paragraph) && DocxParagraphPropertyXml.Child(made, "ind") != DocxParagraphPropertyXml.Child(paragraph, "ind")) indented.Add(cell);
                        return made;
                    }, more: () => DocxTableCellConditions.MarksOf(text, indented, _styles));
                }
                finally
                {
                    inTable = false;
                    context.InCell(null, null);
                }
            });
        return new DocxEditOutcome(changed, 0, tables) { HasListItem = context.HasListItem };
    }

    /// <summary>The paragraphs of the same cell just before and after the one at <paramref name="at"/>.</summary>
    private static (string? Before, string? After) AroundInCell(DocxTableText table, int at) =>
        (table.Paragraphs[at].IsJoinedToPrevious ? table.XmlOf(table.Paragraphs[at - 1]) : null,
         at + 1 < table.Paragraphs.Count && table.Paragraphs[at + 1].IsJoinedToPrevious ? table.XmlOf(table.Paragraphs[at + 1]) : null);

    /// <summary>
    /// Every one of these paragraphs has all of <paramref name="sides"/>, and there is one: Word takes borders away only then, else it puts them on all
    /// (scripts/word-mixed-toggles-probe.ps1; LibreOffice has no such button, a border picked is set: svx tbcontrl.cxx DispatchBorderItem).
    /// Stops at the first without; paragraphs of one w:pPr are looked at once.
    /// </summary>
    private bool AreBorderedLocked(IEnumerable<string> paragraphs, string[] sides)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (string xml in paragraphs)
        {
            if (!seen.Add(DocxParagraphPropertyXml.Head(xml) is { } split ? split.Head.Substring(split.TagEnd) : "")) continue;
            string[] has = ParagraphLooksLocked(xml).Borders;
            if (!sides.All(side => Array.IndexOf(has, side) >= 0)) return false;
        }
        return seen.Count > 0;
    }

    /// <summary>
    /// The paragraphs a format is set on, a table's and a content control's too, read as they are asked for (LibreOffice looks at every text node of the range, whatever cell
    /// it is in: ednumber.cxx SwEditShell::SelectionHasBullet, SelectionHasNumber); over cells of one table those of the selected cells. A table or control that is not edited has none.
    /// </summary>
    private IEnumerable<string> ParagraphsOfRangeLocked(DocxLiveBody live, int first, DocxParagraphSetFormat edit)
    {
        for (int block = first; block <= edit.EndBlock; block++)
        {
            if (_blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph) { yield return CurrentBlockXmlLocked(block).TrimStart(); continue; }
            bool isTable = IsTableLocked(block);
            if (!isTable && _blocks.BlockKindOf(block) != WordDocumentBlockKind.ContentControl) continue;
            int from = block == first ? edit.Offset : 0, to = block == edit.EndBlock ? edit.EndOffset : int.MaxValue, textStart = 0;
            DocxTableText? text;
            DocxTableEditor.SelectedCells? cells = null;
            try
            {
                if (isTable) { TableRowsRead? read = first == edit.EndBlock ? RowsOfSelectionLocked(live, block, from, to, keepsCodes: true, out cells) : RowsOfRangeLocked(live, block, from, to, keepsCodes: true); text = read?.Table; textStart = read?.TextStart ?? 0; }
                else text = DocxTableText.Read(CurrentBlockXmlLocked(block).TrimStart(), keepsCodes: true);
            }
            catch (DocxEditRefusedException) { continue; }
            if (text is null || text.Paragraphs.Count == 0) continue;
            if (cells is not null)
            {
                foreach (DocxTableText.Paragraph one in text.Paragraphs) if (cells.Hold(one.Start)) yield return text.XmlOf(one);
                yield break;
            }
            int last = to == int.MaxValue ? text.Paragraphs.Count - 1 : text.ParagraphAt(to - textStart);
            for (int i = text.ParagraphAt(from - textStart); i <= last; i++) yield return text.XmlOf(text.Paragraphs[i]);
        }
    }

    /// <summary>Whether a paragraph is an item of a list of <paramref name="kind"/> ("bullet", "number", "list": either), and whether it has text.</summary>
    private (bool Is, Func<bool> HasText) ListItemLocked(string kind, string xml)
    {
        (bool isList, bool isBullet, int numId, int level) = ListOfParagraphLocked(xml);
        // a level that counts with nothing (w:numFmt none) is a list, but neither a bullet nor a number (SwNumFormat IsItemize, IsEnumeration)
        bool isOfKind = isList && (kind == "list" || isBullet == (kind == "bullet") && LevelFormatLocked(numId, level) != "none");
        return (isOfKind, () => DocxParagraphEditor.Text(xml).Length > 0);
    }

    /// <summary>The list a paragraph is an item of, by its own w:numPr or its style's.</summary>
    private (bool IsList, bool IsBullet, int NumId, int Level) ListOfParagraphLocked(string xml)
    {
        string prefix = DocxParagraphPropertyXml.PrefixOf(xml);
        (int numId, int level) = DocxParagraphPropertyXml.DirectNumbering(xml, prefix);
        return ListOfLocked(DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(xml, "pStyle"), prefix + "val"), numId, level);
    }

    private string? LevelFormatLocked(int numId, int level) =>
        _parts.Numbering.AbstractIdOf(numId) is { } abstractId ? _parts.Numbering.LevelOf(numId, abstractId, Math.Min(Math.Max(level, 0), 8))?.Format : null;

    /// <summary>Where the paragraph at <paramref name="offset"/> of a block's text starts in the body.</summary>
    private long StartOfFirstParagraphLocked(DocxLiveBody live, int blockIndex, int offset)
    {
        long start = _blocks.BlockStartOffset(blockIndex);
        if (_blocks.BlockKindOf(blockIndex) == WordDocumentBlockKind.Paragraph) return start;
        if (IsTableLocked(blockIndex))
        {
            if (RowsOfRangeLocked(live, blockIndex, offset, offset, keepsCodes: true) is not { } read) return start;
            int at = read.Table.Paragraphs[read.Table.ParagraphAt(offset - read.TextStart)].Start;
            return start + read.Rows.StartOf(read.First) + Encoding.UTF8.GetByteCount(read.Table.Xml.Substring(read.Head.Length, at - read.Head.Length));
        }
        string xml = live.ReadString(start, _blocks.BlockEndOffset(blockIndex) - start);
        DocxTableText control = DocxTableText.Read(xml, keepsCodes: true);
        return control.Paragraphs.Count == 0 ? start : start + Encoding.UTF8.GetByteCount(xml.Substring(0, control.Paragraphs[control.ParagraphAt(offset)].Start));
    }

    /// <summary>
    /// The paragraph above a place whose list a new one goes on with: the nearest that is an item, empty ones without a list passed over; null when one with text and no list
    /// comes first. LibreOffice does: sw/source/core/doc/docnum.cxx <c>SwDoc::SearchNumRule</c>, back over every paragraph whatever cell it is in, until one has a list or text.
    /// </summary>
    private string? ListAboveLocked(DocxLiveBody live, long before) => ListAboveIn(DocxParagraphsBefore.In(live.Read, _blocks.BlockStartOffset(0), before));

    private string? ListAboveIn(IEnumerable<string> paragraphsBefore)
    {
        foreach (string paragraph in paragraphsBefore)
        {
            if (IsListItemLocked(paragraph)) return paragraph;
            if (DocxParagraphsBefore.HoldsContent(paragraph)) return null;
        }
        return null;
    }

    private bool IsListItemLocked(string xml) => ListOfParagraphLocked(xml).IsList;

    /// <summary>
    /// The w:numId a Bullets / Numbering / Multilevel press gives: a bullet spec's one list; a number spec joins the number list of the
    /// item above (the file's own lists too) when its first level is this spec's, or any with
    /// <see cref="DocxParagraphLists.ContinuePrefix"/>, none with "new:" (<see cref="DocxParagraphLists.WithoutNew"/>); a multilevel spec joins its own last list there; else a new list counting
    /// from 1. Deterministic (a journal replay makes the same ids).
    /// </summary>
    /// <param name="above">The item above (<see cref="ListAboveLocked"/>), of the body or of the same header; null: none.</param>
    private int FormatListNumIdLocked(string spec, string? above)
    {
        bool joinsAny = spec.StartsWith(DocxParagraphLists.ContinuePrefix, StringComparison.Ordinal);
        if (joinsAny) spec = spec.Substring(DocxParagraphLists.ContinuePrefix.Length);
        (spec, int? newFrom) = DocxParagraphLists.WithoutNew(spec);
        (string Format, string Text)[] levels = DocxParagraphLists.Levels(spec);
        bool isKnown = _formatListNumIds.TryGetValue(spec, out int known);
        if (spec.StartsWith("bullet:", StringComparison.Ordinal)) { if (isKnown) return known; }
        else if (newFrom is null && above is not null && NumberListOfLocked(above) is { } listAbove)
        {
            if (joinsAny || (isKnown && listAbove == known)) return listAbove;
            if (spec.StartsWith("number:", StringComparison.Ordinal) && _parts.Numbering.AbstractIdOf(listAbove) is { } abstractId
                && _parts.Numbering.LevelOf(listAbove, abstractId, 0) is { } first && (first.Format, first.Text) == levels[0]) return listAbove;
        }
        DocxNumberingDefinitions numbering = _parts.Numbering;
        (int numId, int newAbstractId) = FreeListIdsLocked();
        (XElement abstractNum, XElement num) = DocxParagraphLists.Definition(spec, numId, newAbstractId, newFrom ?? 1);
        numbering.Add(abstractNum, num);
        _addedLists.Add((abstractNum, num));
        return _formatListNumIds[spec] = numId;
    }

    /// <summary>The number (not bullet) list the paragraph is an item of, by its own w:numPr or its style's; null for none.</summary>
    private int? NumberListOfLocked(string xml)
    {
        (bool isList, bool isBullet, int listNumId, _) = ListOfParagraphLocked(xml);
        return isList && !isBullet ? listNumId : null;
    }

    /// <summary>Word's Sort over paragraphs: see <see cref="DocxParagraphSort"/>. Reads the range's paragraphs (the selection) once.</summary>
    private DocxEditOutcome SortParagraphsLocked(DocxLiveBody live, int blockIndex, DocxParagraphSort sort)
    {
        if (sort.EndBlock < blockIndex) throw new ArgumentException("The range ends before it starts.");
        var paragraphs = new List<(string Xml, string Text)>();
        for (int block = blockIndex; block <= sort.EndBlock; block++)
        {
            if (_blocks.BlockKindOf(block) != WordDocumentBlockKind.Paragraph) throw new DocxEditRefusedException("Only paragraphs are sorted: the selection holds a table or other content.");
            string xml = CurrentBlockXmlLocked(block);
            if (DocxParagraphPropertyXml.Child(xml, "sectPr") is not null) throw new DocxEditRefusedException("A section break lies in the selection: it is not sorted.");
            paragraphs.Add((xml, DocxParagraphEditor.Text(xml)));
        }
        if (paragraphs.Count < 2) return new DocxEditOutcome(false);
        CompareInfo compare = CultureInfo.InvariantCulture.CompareInfo;
        int Compare((string Xml, string Text) a, (string Xml, string Text) b) => compare.Compare(a.Text.Trim(), b.Text.Trim(), CompareOptions.IgnoreCase);
        List<(string Xml, string Text)> sorted = sort.Descending
            ? paragraphs.OrderByDescending(p => p, Comparer<(string Xml, string Text)>.Create(Compare)).ToList()
            : paragraphs.OrderBy(p => p, Comparer<(string Xml, string Text)>.Create(Compare)).ToList();
        // each paragraph moves with the body whitespace before it (the range's first block is trimmed by the splice)
        bool changed = ReplaceParagraphsLocked(live, blockIndex, sort.EndBlock, (block, _) => sorted[block - blockIndex].Xml);
        return new DocxEditOutcome(changed);
    }

    /// <summary>
    /// Home > Styles' gallery: the document's Quick Styles (<see cref="DocxQuickStyle"/>), by w:uiPriority then name (ECMA-376 Part 1
    /// 17.7.4.19: ascending priority, styles without one last), the default paragraph style first (Word's gallery opens with Normal; from
    /// memory, not checked). Reads styles.xml only (never the body). LibreOffice keeps w:qFormat /
    /// w:uiPriority / w:semiHidden only to write them back (sw/source/writerfilter/dmapper/StyleSheetTable.cxx:569-601), so Word's
    /// meaning stands.
    /// </summary>
    public IReadOnlyList<DocxQuickStyle> QuickStyles()
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                XNamespace w = DocxStyleCascade.W;
                var styles = new List<DocxQuickStyle>();
                foreach ((string id, XElement style) in _styles.ParagraphStyles())
                {
                    if (style.Element(w + "qFormat") is not { } primary || !DocxStyleCascade.IsOn(primary.Attribute(w + "val"))) continue;
                    if (style.Element(w + "hidden") is { } hidden && DocxStyleCascade.IsOn(hidden.Attribute(w + "val"))) continue;
                    if (style.Element(w + "semiHidden") is { } semiHidden && DocxStyleCascade.IsOn(semiHidden.Attribute(w + "val"))) continue;
                    int priority = int.TryParse((string?)style.Element(w + "uiPriority")?.Attribute(w + "val"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int p) ? p : int.MaxValue;
                    WordRunFormatting run = _styles.ResolveParagraphStyle(id).RunFormatting;
                    styles.Add(new DocxQuickStyle(id, (string?)style.Element(w + "name")?.Attribute(w + "val") ?? id, id == _styles.DefaultParagraphStyleId,
                        priority, run.FontSizeHalfPoints, run.IsBold, run.IsItalic, run.IsUnderlined, run.IsAllCaps, run.ColorHex, run.FontName, IsCustomStyle(style)));
                }
                styles.Sort((a, b) => a.IsDefault != b.IsDefault ? (a.IsDefault ? -1 : 1) : a.UiPriority != b.UiPriority ? a.UiPriority.CompareTo(b.UiPriority) : string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase));
                return styles;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>
    /// Those of Word's built-in paragraph styles <paramref name="names"/> ("heading 1", "Title") the document has not, in the look they get on their first use
    /// (<see cref="BuiltInStyleLocked"/>): the gallery offers them too, nothing is added to the document. Id: Word's own.
    /// </summary>
    public IReadOnlyList<DocxQuickStyle> MissingBuiltInStyles(IEnumerable<string> names)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                XNamespace w = DocxStyleCascade.W;
                var styles = new List<DocxQuickStyle>();
                foreach (string name in names)
                {
                    if (_styles.ParagraphStyleIdByName(name) is not null || DocxBuiltInStyles.Named(name, "paragraph") is not { } definition) continue;
                    var chain = new List<XElement>();       // the nearest first, down to the document's own
                    XElement? style = definition;
                    while (style is not null && style.Attribute(w + "default") is null && (style == definition || _styles.ParagraphStyleIdByName(DocxBuiltInStyles.NameOf(style)) is null))
                    {
                        chain.Add(style);
                        style = (string?)style.Element(w + "basedOn")?.Attribute(w + "val") is { } on ? DocxBuiltInStyles.WithId(on) : null;
                    }
                    WordRunFormatting run = _styles.DocumentDefaults.Clone().RunFormatting;
                    string? held = style is null ? null : style.Attribute(w + "default") is not null ? _styles.DefaultParagraphStyleId : _styles.ParagraphStyleIdByName(DocxBuiltInStyles.NameOf(style));
                    foreach (XElement layer in _styles.ChainOf(held).Select(layer => layer.Style).Concat(Enumerable.Reverse(chain)))
                        DocxStyleCascade.ApplyRunProperties(run, layer.Element(w + "rPr"), _parts.Theme, WordStyleLayer.ParagraphStyle);
                    DocxStyleCascade.ResolveToggles(run);
                    int priority = int.TryParse(Value(definition, "uiPriority"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int p) ? p : int.MaxValue;
                    styles.Add(new DocxQuickStyle((string)definition.Attribute(w + "styleId")!, name, false, priority, run.FontSizeHalfPoints, run.IsBold, run.IsItalic, run.IsUnderlined, run.IsAllCaps, run.ColorHex, run.FontName));
                }
                return styles;
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The paragraph's resolved look: its style's paragraph properties with its own on top, its list and its level.</summary>
    /// <param name="offset">In a table: the place whose paragraph is meant (past its text - typing not saved yet - the last one).</param>
    public DocxParagraphLooks ParagraphLooks(int blockIndex, int offset = 0)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try { return ParagraphLooksAtLocked(blockIndex, offset); }
            finally { _releasableFile?.Release(); }
        }
    }

    private DocxParagraphLooks ParagraphLooksAtLocked(int blockIndex, int offset)
    {
        ThrowUnlessParagraphOrTable(blockIndex);
        // (once the document is edited its rows are known or read once: a caret moved about in the table then reads its row)
        if (_live is { } live && IsTableLocked(blockIndex))
        {
            int place = (int)Math.Min(offset, TableRowsLocked(live, blockIndex).TextTotal - 1);
            TableRowsRead read = RowsOfRangeLocked(live, blockIndex, place, place, keepsCodes: false) ?? throw new DocxEditRefusedException("The table has no text to edit.");
            return ParagraphLooksLocked(read.Table.XmlOf(read.Table.Paragraphs[read.Table.ParagraphAt(place - read.TextStart)]));
        }
        string xml = CurrentBlockXmlLocked(blockIndex).TrimStart();
        if (IsTableLocked(blockIndex))
        {
            DocxTableText table = DocxTableText.Read(xml);
            xml = table.XmlOf(table.Paragraphs[table.ParagraphAt(Math.Min(offset, table.Text.Length))]);
        }
        return ParagraphLooksLocked(xml);
    }

    /// <summary>The resolved look of one paragraph's XML (a body, cell or note paragraph).</summary>
    private DocxParagraphLooks ParagraphLooksLocked(string xml)
    {
        string prefix = DocxParagraphPropertyXml.PrefixOf(xml);
        string? styleId = DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(xml, "pStyle"), prefix + "val");
        WordParagraphFormatting formatting = _styles.ResolveParagraphStyle(styleId).Clone();
        if (DocxParagraphPropertyXml.Head(xml) is { } split && split.Head.Length > 0)
        {
            // the w:pPr alone, its prefix declared (a block's XML has no namespace declarations of its own)
            int start = split.Head.IndexOf('>') + 1;
            string pPr = split.Head.Substring(start).TrimStart();
            if (pPr.StartsWith("<w:pPr", StringComparison.Ordinal) && prefix == "w:")
            {
                try
                {
                    string declared = pPr.Insert(6, $" xmlns:w=\"{DocxStyleCascade.W.NamespaceName}\"");
                    DocxStyleCascade.ApplyParagraphProperties(formatting, XElement.Parse(declared));
                }
                catch (System.Xml.XmlException) { }        // another prefix inside: the style's look stands
            }
        }
        (int numId, int level) = DocxParagraphPropertyXml.DirectNumbering(xml, prefix);
        (bool isList, bool isBullet, int listNumId, int listLevel) = ListOfLocked(styleId, numId, level);
        string? listFormat = null, listText = null;
        if (isList && _parts.Numbering.AbstractIdOf(listNumId) is { } abstractId
            && _parts.Numbering.LevelOf(listNumId, abstractId, Math.Min(Math.Max(listLevel, 0), 8)) is { } definition)
            (listFormat, listText) = (definition.Format, definition.Text);
        var borders = new List<string>();
        if (formatting.BorderTopCss is not (null or "none")) borders.Add("top");
        if (formatting.BorderBottomCss is not (null or "none")) borders.Add("bottom");
        if (formatting.BorderLeftCss is not (null or "none")) borders.Add("left");
        if (formatting.BorderRightCss is not (null or "none")) borders.Add("right");
        if (formatting.BorderBetweenCss is not (null or "none")) borders.Add("between");
        string alignment = formatting.Alignment switch
        {
            WordParagraphAlignment.Center => "center", WordParagraphAlignment.End => "right",
            WordParagraphAlignment.Justify => "both", _ => "left",
        };
        string lineRule = formatting.IsLineSpacingAuto ? "auto" : formatting.IsLineSpacingExact ? "exact" : "atLeast";
        int line = formatting.LineSpacingTwipsOrAuto > 0 ? formatting.LineSpacingTwipsOrAuto : 240;
        return new DocxParagraphLooks(alignment, formatting.IsRightToLeft, formatting.LeftIndentTwips, formatting.RightIndentTwips,
            formatting.FirstLineIndentTwips, formatting.SpaceBeforeTwips, formatting.SpaceAfterTwips, line, lineRule, formatting.ShadingHex,
            borders.ToArray(), isList ? (isBullet ? "bullet" : "number") : null, listFormat, listText, isList ? listLevel : 0, styleId ?? _styles.DefaultParagraphStyleId);
    }
}
