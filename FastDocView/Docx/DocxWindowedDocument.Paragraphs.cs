using System.Globalization;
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
        public (int IndentStart, bool RightToLeft) StyleLook(string? styleId)
        {
            WordParagraphFormatting style = document._styles.ResolveParagraphStyle(styleId);
            return (style.LeftIndentTwips, style.IsRightToLeft);
        }
        public IReadOnlyList<XElement> StyleIndents(string? styleId) => document._styles.ChainOf(styleId ?? document._styles.DefaultParagraphStyleId)
            .Select(style => style.Style.Element(DocxStyleCascade.W + "pPr")?.Element(DocxStyleCascade.W + "ind")).OfType<XElement>().ToList();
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

    /// <summary>
    /// The paragraphs blockIndex..EndBlock with the format's properties: one splice, one undo step. Paragraphs of one head (start tag +
    /// w:pPr) are formatted once (VS Code-like: the cost is in the distinct shapes, not in the paragraph count).
    /// </summary>
    private DocxEditOutcome SetParagraphFormatLocked(DocxLiveBody live, int blockIndex, DocxParagraphSetFormat edit)
    {
        DocxParagraphFormat format = edit.Format;
        format.Validate();
        // a marker the paragraph does not hold is refused before a list is made for it
        if (format.DeleteTextStart > 0) DocxParagraphEditor.ReplaceText(CurrentBlockXmlLocked(blockIndex).TrimStart(), 0, format.DeleteTextStart, "");
        // nothing in the range can hold a list: refused before one is made (a definition no journal record brings back)
        if (format.List is not null && !HasParagraphLocked(blockIndex, edit.EndBlock)) throw new DocxEditRefusedException("A list is not made in table cells yet.");
        int listNumId = format.List is { } list && list != "none" ? FormatListNumIdLocked(list, blockIndex) : 0;
        var context = new ParagraphFormatContext(this, listNumId);
        var heads = new Dictionary<string, string>(StringComparer.Ordinal);
        int tables = 0;
        string Formatted(int block, string held)
        {
            // the body's whitespace before a block (the first of a range holds it) stays before it
            int start = held.IndexOf('<');
            string lead = start > 0 ? held.Substring(0, start) : "", xml = start > 0 ? held.Substring(start) : held;
            if (format.DeleteTextStart > 0 && block == blockIndex) xml = DocxParagraphEditor.ReplaceText(xml, 0, format.DeleteTextStart, "");
            if (DocxParagraphPropertyXml.Head(xml) is not { } split) return lead + DocxParagraphPropertyXml.Apply(xml, format, context);
            if (!heads.TryGetValue(split.Head, out string? head))
            {
                string prefix = DocxParagraphPropertyXml.PrefixOf(xml);
                string closing = $"</{prefix}p>";
                string formatted = DocxParagraphPropertyXml.Apply(split.Head + closing, format, context);
                head = heads[split.Head] = formatted.Substring(0, formatted.Length - closing.Length);
            }
            return lead + head + split.Tail;
        }
        // a list in a cell is not made: the page draws no number or bullet there (a list label is the block's, and a table is one block)
        bool changed = ReplaceParagraphsLocked(live, blockIndex, edit.EndBlock, Formatted, countTable: () => tables++,
            editTable: format.List is not null || format.ListItemsOnly ? null : (block, xml) => DocxTableEditor.EditParagraphs(xml, block == blockIndex ? edit.Offset : 0,
                block == edit.EndBlock ? edit.EndOffset : int.MaxValue, (paragraph, _, _, _) => Formatted(block, paragraph)));
        return new DocxEditOutcome(changed, 0, tables) { HasListItem = context.HasListItem };
    }

    private bool HasParagraphLocked(int first, int last)
    {
        for (int block = first; block <= last; block++)
            if (_blocks.BlockKindOf(block) == WordDocumentBlockKind.Paragraph) return true;
        return false;
    }

    /// <summary>
    /// The w:numId a Bullets / Numbering / Multilevel press gives: a bullet spec's one list; a number spec joins the number list of the
    /// paragraph just above (the file's own lists too) when its first level is this spec's, or any with
    /// <see cref="DocxParagraphLists.ContinuePrefix"/>, none with "new:" (<see cref="DocxParagraphLists.WithoutNew"/>); a multilevel spec joins its own last list there; else a new list counting
    /// from 1. Deterministic (a journal replay makes the same ids).
    /// </summary>
    private int FormatListNumIdLocked(string spec, int blockIndex)
    {
        bool joinsAny = spec.StartsWith(DocxParagraphLists.ContinuePrefix, StringComparison.Ordinal);
        if (joinsAny) spec = spec.Substring(DocxParagraphLists.ContinuePrefix.Length);
        (spec, int? newFrom) = DocxParagraphLists.WithoutNew(spec);
        (string Format, string Text)[] levels = DocxParagraphLists.Levels(spec);
        bool isKnown = _formatListNumIds.TryGetValue(spec, out int known);
        if (spec.StartsWith("bullet:", StringComparison.Ordinal)) { if (isKnown) return known; }
        else if (newFrom is null && NumberListAboveLocked(blockIndex) is { } above)
        {
            if (joinsAny || (isKnown && above == known)) return above;
            if (spec.StartsWith("number:", StringComparison.Ordinal) && _parts.Numbering.AbstractIdOf(above) is { } abstractId
                && _parts.Numbering.LevelOf(above, abstractId, 0) is { } first && (first.Format, first.Text) == levels[0]) return above;
        }
        DocxNumberingDefinitions numbering = _parts.Numbering;
        (int maxNum, int maxAbstract) = numbering.MaxIds;
        (XElement abstractNum, XElement num) = DocxParagraphLists.Definition(spec, maxNum + 1, maxAbstract + 1, newFrom ?? 1);
        numbering.Add(abstractNum, num);
        _addedLists.Add((abstractNum, num));
        return _formatListNumIds[spec] = maxNum + 1;
    }

    /// <summary>The number (not bullet) list the paragraph above is an item of, by its own w:numPr or its style's; null for none.</summary>
    private int? NumberListAboveLocked(int blockIndex)
    {
        int above = blockIndex - 1;
        if (above < 0 || _blocks.BlockKindOf(above) != WordDocumentBlockKind.Paragraph) return null;
        string xml = CurrentBlockXmlLocked(above).TrimStart();
        string prefix = DocxParagraphPropertyXml.PrefixOf(xml);
        (int numId, int level) = DocxParagraphPropertyXml.DirectNumbering(xml, prefix);
        (bool isList, bool isBullet, int listNumId, _) = ListOfLocked(DocxParagraphPropertyXml.Attribute(DocxParagraphPropertyXml.Child(xml, "pStyle"), prefix + "val"), numId, level);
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
                if (IsTableLocked(blockIndex))
                {
                    DocxTableText table = DocxTableText.Read(xml);
                    xml = table.XmlOf(table.Paragraphs[table.ParagraphAt(Math.Min(offset, table.Text.Length))]);
                }
                return ParagraphLooksLocked(xml);
            }
            finally { _releasableFile?.Release(); }
        }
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
