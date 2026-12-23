using System.Globalization;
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

    private sealed class ParagraphFormatContext(DocxWindowedDocument document, int listNumId) : IDocxParagraphFormatContext
    {
        public int ListNumId => listNumId;
        /// <summary>A paragraph asked about was a list item.</summary>
        public bool HasListItem { get; private set; }
        public bool IsRightToLeft(string? styleId) => document._styles.ResolveParagraphStyle(styleId).IsRightToLeft;
        public int DefaultTabStop => document._styles.Compatibility.DefaultTabStopTwips;

        /// <summary>Increase / Decrease Indent changes the levels of the range's list items (<see cref="DocxParagraphFormat.IndentSteps"/>), else it moves every paragraph's indent.</summary>
        public bool MovesLevels { get; init; }
        /// <summary>An item at the last level that way: none of the range moves.</summary>
        private sealed class NoLevelLeftException : Exception;

        /// <summary>
        /// LibreOffice sw/source/core/doc/docnum.cxx SwDoc::NumUpDown: "Only promote or demote if all selected paragraphs are promotable resp.
        /// demotable" (Word moves those that can, scripts/word-indent-probe.ps1 -Part keys).
        /// </summary>
        public DocxIndentStepKind IndentStepOf(bool isListItem, bool canMove)
        {
            if (!MovesLevels) return DocxIndentStepKind.Indent;
            if (!isListItem) return DocxIndentStepKind.None;
            return canMove ? DocxIndentStepKind.Level : throw new NoLevelLeftException();
        }

        /// <summary><paramref name="edit"/> over a range, or <paramref name="unchanged"/> when its items cannot all move: an edit throws before it puts anything in the body.</summary>
        public static T Stepped<T>(Func<T> edit, Func<T> unchanged)
        {
            try { return edit(); }
            catch (NoLevelLeftException) { return unchanged(); }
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
            if (document.DefaultPropertiesLocked()?.Element(DocxStyleCascade.W + "ind") is { } ofDocument) indents.Add(ofDocument);
            indents.AddRange(_tableIndents);
            indents.AddRange(document._styles.ChainOf(styleId).Select(style => IndentOf(style.Style)).OfType<XElement>());
            return _indents[styleId ?? ""] = indents;
        }
        public DocxInheritedProperty Inherited(string? styleId, string property, int numId = -1, int level = -1) => Inherited(styleId, property, numId, level, asksParts: false);
        /// <param name="asksParts">Which parts of the table style the cell gets is worked out (one paragraph's look): nothing is unsure.</param>
        public DocxInheritedProperty Inherited(string? styleId, string property, int numId, int level, bool asksParts)
        {
            XElement? Of(XElement? holder) => holder?.Element(DocxStyleCascade.W + "pPr")?.Element(DocxStyleCascade.W + property);
            var under = new List<XElement>();
            bool isUnsure = false;
            if (document.DefaultPropertiesLocked()?.Element(DocxStyleCascade.W + property) is { } ofDocument) under.Add(ofDocument);
            if (_conditions?.StyleId is { } tableStyle)
            {
                List<(string Id, XElement Style)> chain = document._styles.ChainOf(tableStyle);
                DocxTableConditions conditions = asksParts ? _conditions.Of(_cell!) : DocxTableConditions.None;
                var ofTable = chain.Select(style => Of(style.Style)).ToList();
                foreach ((DocxTableConditions condition, string type) in DocxTableConditionOrder.Layers)
                    if (!asksParts || (conditions & condition) != 0)
                        ofTable.AddRange(chain.SelectMany(style => style.Style.Elements(DocxStyleCascade.W + "tblStylePr")).Where(part => (string?)part.Attribute(DocxStyleCascade.W + "type") == type).Select(Of));
                int before = under.Count;
                under.AddRange(ofTable.OfType<XElement>());
                isUnsure = !asksParts && under.Count > before;
            }
            var over = new List<XElement>();
            // a list's level gives tab stops: the paragraph's own list over every style, a style's under the style that names it (as its w:ind)
            XElement? ofLevel = property == "tabs" ? LevelProperties(styleId, numId, level)?.Element(DocxStyleCascade.W + property) : null;
            var styles = document._styles.ChainOf(styleId ?? document._styles.DefaultParagraphStyleId);
            int naming = ofLevel is null || numId > 0 ? -1 : styles.FindLastIndex(style => style.Style.Element(DocxStyleCascade.W + "pPr")?.Element(DocxStyleCascade.W + "numPr")?.Element(DocxStyleCascade.W + "numId") is not null);
            for (int i = 0; i < styles.Count; i++)
            {
                if (i == naming) over.Add(ofLevel!);
                if (Of(styles[i].Style) is { } held) over.Add(held);
            }
            if (ofLevel is not null && naming < 0) over.Add(ofLevel);
            return isUnsure ? new DocxInheritedProperty(under, over) : new DocxInheritedProperty([], [.. under, .. over]);
        }
        public bool IsHeadingStyle(string? styleId) => document.IsHeadingStyleLocked(styleId);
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
        public XElement? LevelIndent(string? styleId, int numId, int level) => LevelProperties(styleId, numId, level)?.Element(DocxStyleCascade.W + "ind");
        private XElement? LevelProperties(string? styleId, int numId, int level)
        {
            (bool isList, _, int listNumId, int listLevel) = document.ListOfLocked(styleId, numId, level);
            DocxNumberingDefinitions numbering = document._parts.Numbering;
            return isList && numbering.AbstractIdOf(listNumId) is { } abstractId
                ? numbering.LevelOf(listNumId, abstractId, Math.Min(Math.Max(listLevel, 0), 8))?.ParagraphProperties : null;
        }
        public int CharacterUnit(string? styleId) => document._styles.ResolveParagraphStyle(styleId).RunFormatting.FontSizeHalfPoints is > 0 and int size ? size * 10 : 200;
        public (bool IsList, int NumId, int Level) ListOf(string? styleId, int numId, int level)
        {
            (bool isList, _, int resolvedNumId, int resolvedLevel) = document.ListOfLocked(styleId, numId, level);
            HasListItem |= isList;
            return (isList, resolvedNumId, resolvedLevel);
        }
    }

    private (bool IsRead, XElement? Properties) _defaultProperties;

    /// <summary>
    /// The w:pPr of styles.xml's w:docDefaults / w:pPrDefault, read on first use: a forward-only reader that stops at the first w:style
    /// (CT_Styles puts w:docDefaults first). No edit changes it.
    /// </summary>
    private XElement? DefaultPropertiesLocked()
    {
        if (_defaultProperties.IsRead) return _defaultProperties.Properties;
        XNamespace w = DocxStyleCascade.W;
        XElement? properties = null;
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
                    properties = ((XElement)XNode.ReadFrom(reader)).Element(w + "pPrDefault")?.Element(w + "pPr");
                    break;
                }
            }
            catch (System.Xml.XmlException) { }     // a broken part: what the cascade could not read either
        }
        _defaultProperties = (true, properties);
        return properties;
    }

    /// <summary>
    /// The paragraphs blockIndex..EndBlock with the format's properties: one splice, one undo step. Paragraphs of one w:pPr
    /// are formatted once (VS Code-like: the cost is in the distinct shapes, not in the paragraph count).
    /// </summary>
    private DocxEditOutcome SetParagraphFormatLocked(DocxLiveBody live, int blockIndex, DocxParagraphSetFormat edit)
    {
        DocxParagraphFormat format = edit.Format;
        format.Validate();
        if (format.List is { } renumbered && DocxParagraphLists.Renumbering(renumbered) is not null) return RenumberListLocked(live, blockIndex, edit);
        // a marker the paragraph does not hold is refused before a list is made for it
        if (format.DeleteTextStart > 0) DocxParagraphEditor.ReplaceText(CurrentBlockXmlLocked(blockIndex).TrimStart(), 0, format.DeleteTextStart, "");
        // nothing in the range can hold a list: refused before one is made (a definition no journal record brings back)
        if (format.List is not null && !HasParagraphLocked(blockIndex, edit.EndBlock)) throw new DocxEditRefusedException("A list is not made in table cells yet.");
        int listNumId = format.List is { } list && list != "none" ? FormatListNumIdLocked(list, blockIndex, edit) : 0;
        var context = new ParagraphFormatContext(this, listNumId) { MovesLevels = format.IndentSteps != 0 && (format.ListItemsOnly || CaretParagraphLocked(blockIndex, edit).Item is not null) };
        return ParagraphFormatContext.Stepped(() => SetParagraphFormatLocked(live, blockIndex, edit, context), () => new DocxEditOutcome(false) { HasListItem = true });
    }

    /// <summary>The paragraph of the range the caret is in (<see cref="DocxParagraphFormat.CaretAtStart"/>): where its first line begins, and its level when it is a list item.</summary>
    private (int TextStart, int? Item) CaretParagraphLocked(int blockIndex, DocxParagraphSetFormat edit)
    {
        (int block, int offset) = edit.Format.CaretAtStart ? (blockIndex, edit.Offset) : (edit.EndBlock, edit.EndOffset);
        bool isTable = IsTableLocked(block);
        if (!isTable && _blocks.BlockKindOf(block) != WordDocumentBlockKind.Paragraph) return default;
        string xml = CurrentBlockXmlLocked(block).TrimStart();
        var context = new ParagraphFormatContext(this, 0);
        if (isTable)
        {
            DocxTableText table = DocxTableText.Read(xml, keepsCodes: true);
            DocxTableText.Paragraph paragraph = table.Paragraphs[table.ParagraphAt(Math.Min(offset, table.Text.Length))];
            context.InCell(table, paragraph.Cell);
            xml = table.XmlOf(paragraph);
        }
        return CaretParagraphLocked(xml, context);
    }

    private static (int TextStart, int? Item) CaretParagraphLocked(string xml, ParagraphFormatContext context)
    {
        string prefix = DocxParagraphPropertyXml.PrefixOf(xml);
        (int numId, int level) = DocxParagraphPropertyXml.DirectNumbering(xml, prefix);
        (bool isList, _, int current) = context.ListOf(DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(xml, "pStyle"), prefix + "val"), numId, level);
        return (DocxParagraphPropertyXml.IndentsOf(xml, context).TextStart, isList ? Math.Min(8, Math.Max(0, current)) : null);
    }

    private DocxEditOutcome SetParagraphFormatLocked(DocxLiveBody live, int blockIndex, DocxParagraphSetFormat edit, ParagraphFormatContext context)
    {
        DocxParagraphFormat format = edit.Format;
        var shapes = new Dictionary<string, string>(StringComparer.Ordinal);
        int tables = 0;
        // what a cell's table style gives counts
        bool readsTableStyle = format.Switches is not null || format.OutlineLevel is not null || format.Tabs is not null || format.Borders is not null;
        bool setsIndents = format.IndentStart is not null || format.IndentEnd is not null || format.FirstLine is not null || format.IndentSteps != 0;
        string Formatted(int block, string held)
        {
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
        // a list in a cell is not made: the page draws no number or bullet there (a list label is the block's, and a table is one block)
        bool changed = ReplaceParagraphsLocked(live, blockIndex, edit.EndBlock, Formatted, countTable: () => tables++,
            editTable: format.List is not null || format.ListItemsOnly ? null : (block, xml) =>
            {
                DocxTableText text = DocxTableText.Read(xml, keepsCodes: true);
                var indented = new HashSet<DocxTableText.Cell>();
                try
                {
                    return DocxTableEditor.EditParagraphs(text, block == blockIndex ? edit.Offset : 0, block == edit.EndBlock ? edit.EndOffset : int.MaxValue, (at, paragraph) =>
                    {
                        DocxTableText.Cell cell = text.Paragraphs[at].Cell;
                        if (setsIndents || readsTableStyle) context.InCell(text, cell);
                        if (!setsIndents) return Formatted(block, paragraph);
                        string made = Formatted(block, paragraph);
                        if (!ReferenceEquals(made, paragraph) && DocxParagraphPropertyXml.Child(made, "ind") != DocxParagraphPropertyXml.Child(paragraph, "ind")) indented.Add(cell);
                        return made;
                    }, more: () => DocxTableCellConditions.MarksOf(text, indented, _styles));
                }
                finally
                {
                    context.InCell(null, null);
                }
            });
        return new DocxEditOutcome(changed, 0, tables) { HasListItem = context.HasListItem };
    }

    /// <summary>
    /// The list that numbers the chapters and the styles its levels name (<see cref="DocxNumberingDefinitions.ChapterList"/>), as the file had it when it was first asked
    /// for (LibreOffice chooses it once, on import).
    /// </summary>
    private (int NumId, HashSet<string> Styles) ChapterListLocked() => _chapterList ??= _parts.Numbering.ChapterList(id =>
    {
        if (_styles.ChainOf(id) is not { Count: > 0 } chain) return null;
        XElement? properties = chain[chain.Count - 1].Style.Element(DocxStyleCascade.W + "pPr");
        return (DocxStyleCascade.TwipsAttribute(properties?.Element(DocxStyleCascade.W + "outlineLvl"), "val"),
                DocxStyleCascade.TwipsAttribute(properties?.Element(DocxStyleCascade.W + "numPr")?.Element(DocxStyleCascade.W + "ilvl"), "val"));
    });
    private (int NumId, HashSet<string> Styles)? _chapterList;

    /// <summary>
    /// A paragraph of the style keeps the style's outline level: LibreOffice turns the dialog's box off for a style that is a level of the chapter
    /// numbering (sw/source/ui/chrdlg/pardlg.cxx SwParaDlg::PageCreated, numpara.cxx SwParagraphNumTabPage::DisableOutline), and for no other.
    /// </summary>
    private bool IsHeadingStyleLocked(string? styleId) => styleId is not null && ChapterListLocked().Styles.Contains(styleId);

    private bool HasParagraphLocked(int first, int last)
    {
        for (int block = first; block <= last; block++)
            if (_blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph) return true;
        return false;
    }

    /// <summary>
    /// The w:numId a Bullets / Numbering / Multilevel command gives. A button's spec (<see cref="DocxParagraphLists.ContinuePrefix"/>) joins the list of its
    /// kind just above the caret's paragraph, the file's own too, else starts a new one whose levels are moved by where that paragraph's text began
    /// - for a list item, by how far its number stood from the new list's (LibreOffice wrtsh1.cxx SwWrtShell::NumOrBulletOn, SwNumRule::ChangeIndent). A library's bullet
    /// spec has one list, its number spec joins the list above when that one's first level is the spec's; "new:" (<see cref="DocxParagraphLists.WithoutNew"/>) joins none.
    /// Bullet lists that are not moved share one definition: nothing tells them apart. Deterministic (a journal replay makes the same ids).
    /// </summary>
    private int FormatListNumIdLocked(string spec, int blockIndex, DocxParagraphSetFormat edit)
    {
        bool isButton = spec.StartsWith(DocxParagraphLists.ContinuePrefix, StringComparison.Ordinal);
        if (isButton) spec = spec.Substring(DocxParagraphLists.ContinuePrefix.Length);
        (spec, int? newFrom) = DocxParagraphLists.WithoutNew(spec);
        (string Format, string Text)[] levels = DocxParagraphLists.Levels(spec);
        bool isKnown = _formatListNumIds.TryGetValue(spec, out int known), isBullet = spec.StartsWith("bullet:", StringComparison.Ordinal);
        if (newFrom is null && (isButton || !isBullet) && ListAboveLocked(edit.Format.CaretAtStart ? blockIndex : edit.EndBlock, isBullet) is { } above)
        {
            if (isButton || (isKnown && above == known)) return above;
            if (spec.StartsWith("number:", StringComparison.Ordinal) && _parts.Numbering.AbstractIdOf(above) is { } abstractId
                && _parts.Numbering.LevelOf(above, abstractId, 0) is { } first && (first.Format, first.Text) == levels[0]) return above;
        }
        int moved = 0;
        if (isButton && CaretParagraphLocked(blockIndex, edit) is { TextStart: not 0 } caret) moved = caret.TextStart - (caret.Item is { } level ? DocxParagraphLists.LabelPosition(spec, level) : 0);
        if (isBullet && moved == 0 && isKnown) return known;
        DocxNumberingDefinitions numbering = _parts.Numbering;
        (int maxNum, int maxAbstract) = numbering.MaxIds;
        (XElement abstractNum, XElement num) = DocxParagraphLists.Definition(spec, maxNum + 1, maxAbstract + 1, newFrom ?? 1, moved);
        numbering.Add(abstractNum, num);
        _addedLists.Add((abstractNum, num));
        if (!isBullet || moved == 0) _formatListNumIds[spec] = maxNum + 1;
        return maxNum + 1;
    }

    /// <summary>
    /// The list a new item at <paramref name="blockIndex"/> goes on with: that of the paragraph above, empty ones passed over, when it is of the kind asked for by its
    /// first level and does not number the chapters; null for none. LibreOffice sw/source/core/doc/docnum.cxx SwDoc::SearchNumRule with
    /// nNonEmptyAllowed 0; a table's last paragraph counts as there. Reads the paragraph above and the empty ones between.
    /// </summary>
    private int? ListAboveLocked(int blockIndex, bool isBullet)
    {
        for (int above = blockIndex - 1; above >= 0; above--)
        {
            bool isTable = IsTableLocked(above);
            if (!isTable && _blocks.BlockKindOf(above) != WordDocumentBlockKind.Paragraph) return null;
            string xml = CurrentBlockXmlLocked(above).TrimStart();
            List<(int Start, int End)> paragraphs = isTable ? ListItemScan.Paragraphs(xml) : [(0, xml.Length)];
            for (int i = paragraphs.Count - 1; i >= 0; i--)
            {
                string paragraph = xml.Substring(paragraphs[i].Start, paragraphs[i].End - paragraphs[i].Start), prefix = DocxParagraphPropertyXml.PrefixOf(paragraph);
                (int numId, int level) = DocxParagraphPropertyXml.DirectNumbering(paragraph, prefix);
                (bool isList, _, int listNumId, _) = ListOfLocked(DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(paragraph, "pStyle"), prefix + "val"), numId, level);
                if (isList) return listNumId != ChapterListLocked().NumId && IsBulletListLocked(listNumId) == isBullet ? listNumId : null;
                if (DocxParagraphEditor.Text(paragraph, keepsCodes: true).Length > 0 || new[] { "drawing", "pict", "object" }.Any(name => paragraph.Contains($"<{prefix}{name}"))) return null;
            }
        }
        return null;
    }

    /// <summary>A bullet list by its first level (SvxNumberFormat::IsItemize).</summary>
    private bool IsBulletListLocked(int numId) => _parts.Numbering.AbstractIdOf(numId) is { } abstractId && _parts.Numbering.LevelOf(numId, abstractId, 0) is { Format: "bullet" };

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

    /// <summary>The paragraph's resolved look: its style's paragraph properties with its own on top, its list and its level.</summary>
    /// <param name="offset">In a table: the place whose paragraph is meant (past its text - typing not saved yet - the last one).</param>
    public DocxParagraphLooks ParagraphLooks(int blockIndex, int offset = 0)
    {
        lock (_readLock)
        {
            ThrowIfSavedOver();
            try
            {
                ThrowUnlessParagraphOrTable(blockIndex);
                string xml = CurrentBlockXmlLocked(blockIndex).TrimStart();
                var context = new ParagraphFormatContext(this, 0);
                if (IsTableLocked(blockIndex))
                {
                    DocxTableText table = DocxTableText.Read(xml);
                    DocxTableText.Paragraph paragraph = table.Paragraphs[table.ParagraphAt(Math.Min(offset, table.Text.Length))];
                    context.InCell(table, paragraph.Cell);
                    xml = table.XmlOf(paragraph);
                }
                return ParagraphLooksLocked(xml, context);
            }
            finally { _releasableFile?.Release(); }
        }
    }

    /// <summary>The resolved look of one paragraph's XML (a body, cell or note paragraph).</summary>
    private DocxParagraphLooks ParagraphLooksLocked(string xml, ParagraphFormatContext? context = null)
    {
        context ??= new ParagraphFormatContext(this, 0);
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
        bool tabTypesTab = false;
        if (isList && _parts.Numbering.AbstractIdOf(listNumId) is { } abstractId
            && _parts.Numbering.LevelOf(listNumId, abstractId, Math.Min(Math.Max(listLevel, 0), 8)) is { } definition)
        {
            (listFormat, listText) = (definition.Format, definition.Text);
            tabTypesTab = definition.Format == "none" && listLevel < 8 && _parts.Numbering.LevelOf(listNumId, abstractId, Math.Max(listLevel, 0) + 1) is { Format: "none" } next
                && StartOf(definition) == StartOf(next);
        }
        static int StartOf(DocxNumberingDefinitions.LevelDefinition of)
        {
            XElement? ind = of.ParagraphProperties?.Element(DocxStyleCascade.W + "ind");
            return int.TryParse((string?)(ind?.Attribute(DocxStyleCascade.W + "left") ?? ind?.Attribute(DocxStyleCascade.W + "start")), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int start) ? start : 0;
        }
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
        DocxInheritedProperty Under(string name) => context.Inherited(styleId, name, numId, level, asksParts: true);
        string? Given(string name) => DocxParagraphPropertyXml.SwitchValue(Under(name), name);
        IEnumerable<XElement> Layers(string name)
        {
            foreach (XElement held in Under(name).Sure) yield return held;
            if (DocxParagraphPropertyXml.Child(xml, name) is { } child && prefix == "w:")
                yield return XElement.Parse($"<w:pPr xmlns:w=\"{DocxStyleCascade.W.NamespaceName}\">{child}</w:pPr>").Elements().First();
        }
        var stops = new SortedDictionary<int, (string Alignment, string Leader)>();
        foreach (XElement tabs in Layers("tabs")) DocxTabStops.Add(stops, tabs);
        return new DocxParagraphLooks(alignment, formatting.IsRightToLeft, formatting.LeftIndentTwips, formatting.RightIndentTwips,
            formatting.FirstLineIndentTwips, formatting.SpaceBeforeTwips, formatting.SpaceAfterTwips, line, lineRule, formatting.ShadingHex,
            borders.ToArray(), isList ? (isBullet ? "bullet" : "number") : null, listFormat, listText, isList ? listLevel : 0, styleId ?? _styles.DefaultParagraphStyleId)
        {
            Switches = DocxParagraphFormat.SwitchNames.Where(name => (DocxParagraphPropertyXml.Child(xml, name) is { } own
                ? DocxParagraphPropertyXml.Attribute(own, prefix + "val") is not ("0" or "false" or "off") : Given(name) == "1")).ToArray(),
            OutlineLevel = int.TryParse(DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(xml, "outlineLvl"), prefix + "val") ?? Given("outlineLvl"),
                NumberStyles.None, CultureInfo.InvariantCulture, out int outline) && outline <= 9 ? outline : 9,
            IsHeadingStyle = IsHeadingStyleLocked(styleId), TabTypesTab = tabTypesTab, TabStops = DocxTabStops.Texts(stops), DefaultTabStop = _styles.Compatibility.DefaultTabStopTwips,
            BorderLines = new[] { "top", "bottom", "left", "right", "between" }.Select(side => DocxParagraphPropertyXml.BorderLine(Layers("pBdr"), side) is { } drawn ? $"{side}:{drawn}" : null).OfType<string>().ToArray(),
        };
    }
}
