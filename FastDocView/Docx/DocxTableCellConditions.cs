using System.Globalization;
using System.Xml.Linq;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// The table style's conditional parts (w:tblStylePr) each cell of a table block gets, from the model an edit reads
/// (<see cref="DocxTableText"/>): what the page's drawing decides from the parsed table (<see cref="DocxBlockHtmlRenderer"/>), by the
/// same rules (<see cref="DocxTableConditionOrder.OfRow"/>, <see cref="DocxTableConditionOrder.OfCell"/>).
/// </summary>
internal sealed class DocxTableCellConditions
{
    private static readonly XNamespace W = DocxStyleCascade.W;
    private readonly DocxTableText _text;
    private readonly DocxTableText.Table _table;
    private readonly DocxStyleCascade _styles;
    private readonly int _look, _rowBand, _columnBand;
    private Dictionary<DocxTableText.Row, DocxTableConditions>? _rows;

    /// <summary>The table's style, null for none (a nested table has no part of the outer one's: Word, scripts/word-indent-probe.ps1 -Part cells).</summary>
    public string? StyleId { get; }

    public DocxTableCellConditions(DocxTableText text, DocxTableText.Table table, DocxStyleCascade styles) : this(text, table, styles, byLookAlone: false) { }

    private DocxTableCellConditions(DocxTableText text, DocxTableText.Table table, DocxStyleCascade styles, bool byLookAlone)
    {
        _styles = styles;
        (_text, _table) = (text, table);
        XElement? own = Properties(text, table.PropertiesStart, table.PropertiesEnd);
        StyleId = (string?)own?.Element(W + "tblStyle")?.Attribute(W + "val");
        List<XElement> layers = styles.TableStyleProperties(StyleId, "tblPr").ToList();
        if (own is not null) layers.Add(own);
        XElement? Last(string name) => layers.Select(layer => layer.Element(W + name)).LastOrDefault(element => element is not null);
        _look = DocxTableConditionOrder.LookBits(Last("tblLook"));
        foreach ((int bit, DocxTableConditions condition) in DocxTableConditionOrder.LookParts)
            if (!byLookAlone && (_look & bit) != 0 && !styles.HasTableConditionalPart(StyleId, condition)) _look &= ~bit;
        _rowBand = Math.Max(1, DocxStyleCascade.TwipsAttribute(Last("tblStyleRowBandSize"), "val") ?? 1);
        _columnBand = Math.Max(1, DocxStyleCascade.TwipsAttribute(Last("tblStyleColBandSize"), "val") ?? 1);
    }

    /// <summary>The row's: every row of the table worked out once, on the first question.</summary>
    public DocxTableConditions Of(DocxTableText.Row row)
    {
        if (_rows is null)
        {
            _rows = new Dictionary<DocxTableText.Row, DocxTableConditions>(_table.Rows.Count);
            for (int i = 0; i < _table.Rows.Count; i++) _rows[_table.Rows[i]] = DocxTableConditionOrder.OfRow(_table.RowsBefore + i, _table.RowsBefore + _table.Rows.Count + _table.RowsAfter, IsHeader(_table.Rows[i]), _look, _rowBand);
        }
        return _rows[row];
    }

    private bool IsHeader(DocxTableText.Row row) =>
        row.PropertiesStart >= 0 && _text.Xml.IndexOf("tblHeader", row.PropertiesStart, row.PropertiesEnd - row.PropertiesStart, StringComparison.Ordinal) >= 0
        && Properties(_text, row.PropertiesStart, row.PropertiesEnd)?.Element(W + "tblHeader") is { } header && DocxStyleCascade.IsOn(header.Attribute(W + "val"));

    /// <summary>The cell's: its row's, its column's and the corner's. Cells are counted, a w:gridBefore / w:gridAfter gap as one.</summary>
    public DocxTableConditions Of(DocxTableText.Cell cell)
    {
        DocxTableText.Row row = cell.Row;
        int before = row.GridBefore > 0 ? 1 : 0;
        return DocxTableConditionOrder.OfCell(Of(row), row.Cells.IndexOf(cell) + before, row.Cells.Count + before + (row.GridAfter > 0 ? 1 : 0), _look, _columnBand);
    }

    /// <summary>A w:tblPr / w:trPr with its direct children and their attributes, null for none (the block's XML declares no namespaces to parse it by).</summary>
    private static XElement? Properties(DocxTableText text, int start, int end)
    {
        if (start < 0) return null;
        string xml = text.Xml.Substring(start, end - start);
        var properties = new XElement(W + "properties");
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        if (tags[0].Kind != DocxEditXmlTagKind.Open) return properties;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].Prefix != text.Prefix) continue;
            var element = new XElement(W + tags[child].LocalName);
            foreach (KeyValuePair<string, string> attribute in DocxParagraphPropertyXml.AttributesOf(xml.Substring(tags[child].Start, tags[child].End - tags[child].Start)))
                if (text.Prefix.Length > 0 && attribute.Key.StartsWith(text.Prefix, StringComparison.Ordinal))
                    element.SetAttributeValue(W + attribute.Key.Substring(text.Prefix.Length), DocxEditXmlText.Unescape(attribute.Value));
            properties.Add(element);
        }
        return properties;
    }

    // ---- w:cnfStyle ----

    /// <summary>
    /// The parts of the row and column, corner parts with the column's: Word names the row's on w:trPr, the cell's on w:tcPr.
    /// </summary>
    private const DocxTableConditions RowParts = DocxTableConditions.FirstRow | DocxTableConditions.LastRow | DocxTableConditions.Band1Horizontal | DocxTableConditions.Band2Horizontal;

    // w:cnfStyle (ECMA-376 Part 1 §17.4.7 / §17.4.8) goes on the rows and cells whose table style part indents in character units. Word works
    // out for itself which part a cell gets, but reads a paragraph's w:leftChars="0" as turning the part's units off only when the row, the
    // cell or the paragraph names the part (measured: any one of the three is enough), so a row or cell whose indents an edit writes, or that
    // an edit makes or brings to another part, needs it. Word writes it too, on w:trPr. Other tables stay as they are.
    // LibreOffice only keeps the element (DomainMapper.cxx LN_CT_TrPrBase_cnfStyle: a grab bag).

    /// <summary>The parts of the table's style that indent in character units: none for nearly every table.</summary>
    private DocxTableConditions InUnits { get; init; }

    private DocxTableCellConditions? _byLook;
    /// <summary>
    /// The parts as Word names them in w:cnfStyle: a first row or column asked for by w:tblLook is one, though the style has no part for it
    /// (the page counts it as a band then).
    /// </summary>
    private DocxTableCellConditions ByLook => _byLook ??= new(_text, _table, _styles, byLookAlone: true);

    /// <summary>The marks <paramref name="cells"/> (their paragraphs' w:ind written by an edit) need, as changes to the block's XML.</summary>
    public static List<(int Start, int End, string Xml)> MarksOf(DocxTableText text, IEnumerable<DocxTableText.Cell> cells, DocxStyleCascade styles)
    {
        var changes = new List<(int Start, int End, string Xml)>();
        foreach (IGrouping<DocxTableText.Table, DocxTableText.Cell> table in cells.GroupBy(cell => cell.Row.Table))
        {
            DocxTableConditions inUnits = PartsInUnits(StyleOf(text, table.Key), styles);
            if (inUnits == DocxTableConditions.None) continue;
            var conditions = new DocxTableCellConditions(text, table.Key, styles) { InUnits = inUnits };
            var rows = new HashSet<DocxTableText.Row>();
            foreach (DocxTableText.Cell cell in table)
            {
                if (rows.Add(cell.Row)) conditions.Mark(changes, cell.Row, needed: true);
                conditions.Mark(changes, cell, needed: true);
            }
        }
        return changes;
    }

    /// <summary>Whether a row or a cell of the table may need a mark: a command that moves rows then looks at all those after it (<see cref="WithMarks"/>).</summary>
    public static bool HasMarks(DocxTableText text, DocxTableText.Table table, DocxStyleCascade styles) => PartsInUnits(StyleOf(text, table), styles) != DocxTableConditions.None;

    /// <summary>
    /// <paramref name="edited"/> - the block after a command on <paramref name="table"/>'s rows, columns or cells - with the marks of the rows
    /// it made, changed or brought to another part put right: written where a paragraph turns units off, taken away where they name a part
    /// the row or cell no longer has.
    /// </summary>
    public static string WithMarks(DocxTableText before, DocxTableText.Table table, string edited, DocxStyleCascade styles)
    {
        DocxTableConditions inUnits = PartsInUnits(StyleOf(before, table), styles);
        if (inUnits == DocxTableConditions.None) return edited;
        DocxTableText after = DocxTableText.Read(edited, keepsCodes: true);
        // the edit lies inside the table: it still starts where it did
        if (after.Tables.Prepend(after.Root).FirstOrDefault(held => held.Start == table.Start) is not { } made) return edited;
        DocxTableCellConditions was = new(before, table, styles), now = new(after, made, styles) { InUnits = inUnits };
        bool IsSame(int old, int row) => string.CompareOrdinal(before.Xml, table.Rows[old].Start, edited, made.Rows[row].Start,
            Math.Max(table.Rows[old].End - table.Rows[old].Start, made.Rows[row].End - made.Rows[row].Start)) == 0
            && table.Rows[old].End - table.Rows[old].Start == made.Rows[row].End - made.Rows[row].Start;
        int above = 0, below = 0, common = Math.Min(table.Rows.Count, made.Rows.Count);
        while (above < common && IsSame(above, above)) above++;
        while (below < common - above && IsSame(table.Rows.Count - 1 - below, made.Rows.Count - 1 - below)) below++;
        var changes = new List<(int Start, int End, string Xml)>();
        for (int i = 0; i < made.Rows.Count; i++)
        {
            DocxTableText.Row row = made.Rows[i];
            int old = i < above ? i : i >= made.Rows.Count - below ? i - made.Rows.Count + table.Rows.Count : -1;
            if (old >= 0 && was.Of(table.Rows[old]) == now.Of(row)) continue;
            now.Mark(changes, row, TurnsUnitsOff(edited, row.Start, row.End));
            foreach (DocxTableText.Cell cell in row.Cells) now.Mark(changes, cell, TurnsUnitsOff(edited, cell.Start, cell.End));
        }
        changes.Sort((a, b) => a.Start.CompareTo(b.Start));
        return DocxTableEditor.Splice(edited, changes);
    }

    private static bool TurnsUnitsOff(string xml, int start, int end) => xml.IndexOf("Chars=\"0\"", start, end - start, StringComparison.Ordinal) >= 0;

    private void Mark(List<(int Start, int End, string Xml)> changes, DocxTableText.Row row, bool needed) =>
        Mark(changes, row.PropertiesStart, row.PropertiesEnd, "trPr", () => RowPropertiesPlace(_text, row), Of(row), () => ByLook.Of(row), needed);

    private void Mark(List<(int Start, int End, string Xml)> changes, DocxTableText.Cell cell, bool needed) =>
        Mark(changes, cell.PropertiesStart, cell.PropertiesEnd, "tcPr", () => cell.OpenEnd, Of(cell) & ~RowParts, () => ByLook.Of(cell) & ~RowParts, needed);

    private void Mark(List<(int Start, int End, string Xml)> changes, int start, int end, string properties, Func<int> place, DocxTableConditions parts, Func<DocxTableConditions> partsByLook, bool needed)
    {
        needed &= (parts & InUnits) != 0;
        // nothing to write and nothing written: nearly every row and cell
        if (!needed && (start < 0 || _text.Xml.IndexOf("cnfStyle", start, end - start, StringComparison.Ordinal) < 0)) return;
        string p = _text.Prefix, value = Convert.ToString((int)parts, 2).PadLeft(12, '0'), element = $"<{p}cnfStyle {p}val=\"{value}\"/>";
        if (start < 0)
        {
            changes.Add((place(), place(), $"<{p}{properties}>{element}</{p}{properties}>"));
            return;
        }
        string held = _text.Xml.Substring(start, end - start);
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(held);
        List<int> children = tags[0].Kind == DocxEditXmlTagKind.Open ? DocxEditXmlTags.ChildrenOf(tags, 0) : [];
        List<int> marks = children.Where(child => tags[child].LocalName == "cnfStyle").ToList();
        DocxTableConditions among = properties == "trPr" ? RowParts : ~RowParts;
        // one that names the parts (Word's own names those of w:tblLook), or none and none needed, stays as it is
        if (marks.Count == 0 ? !needed : marks.Count == 1 && (NamesParts(held, tags[marks[0]], parts, among) || NamesParts(held, tags[marks[0]], partsByLook(), among))) return;
        if (!needed && marks.Count == children.Count) { changes.Add((start, end, "")); return; }
        if (marks.Count > 0) held = DocxTableEditor.WithoutChildren(held, "cnfStyle");
        // the first child of both (CT_TcPr's sequence; CT_TrPr takes any order)
        if (needed) held = tags[0].Kind == DocxEditXmlTagKind.Empty ? $"<{p}{properties}>{element}</{p}{properties}>" : held.Insert(tags[0].End, element);
        changes.Add((start, end, held));
    }

    /// <summary>
    /// Whether a w:cnfStyle names these parts, of those a row or a cell's column has (<paramref name="among"/>): by w:val's twelve bits, or by the attributes Word 2010
    /// and later write beside or instead of it (§17.3.1.8). A cell's may name its row's part as well.
    /// </summary>
    private static bool NamesParts(string xml, DocxEditXmlTag mark, DocxTableConditions parts, DocxTableConditions among)
    {
        const DocxTableConditions Corners = DocxTableConditions.NorthWestCell | DocxTableConditions.NorthEastCell | DocxTableConditions.SouthWestCell | DocxTableConditions.SouthEastCell;
        var named = DocxTableConditions.None;
        if (DocxTableText.ValueOf(xml, mark, "val") is { Length: 12 } bits && bits.All(bit => bit is '0' or '1')) named = (DocxTableConditions)Convert.ToInt32(bits, 2);
        else
            foreach ((string name, DocxTableConditions part) in PartNames)
                if (DocxTableText.ValueOf(xml, mark, name) is "1" or "true" or "on") named |= part;
        return ((named ^ parts) & among & ~Corners) == 0;
    }

    private static readonly (string Name, DocxTableConditions Part)[] PartNames =
    [
        ("firstRow", DocxTableConditions.FirstRow), ("lastRow", DocxTableConditions.LastRow), ("firstColumn", DocxTableConditions.FirstColumn), ("lastColumn", DocxTableConditions.LastColumn),
        ("oddVBand", DocxTableConditions.Band1Vertical), ("evenVBand", DocxTableConditions.Band2Vertical), ("oddHBand", DocxTableConditions.Band1Horizontal), ("evenHBand", DocxTableConditions.Band2Horizontal),
    ];

    private static string? StyleOf(DocxTableText text, DocxTableText.Table table) =>
        (string?)Properties(text, table.PropertiesStart, table.PropertiesEnd)?.Element(W + "tblStyle")?.Attribute(W + "val");

    /// <summary>Where a row without w:trPr takes one: after its w:tblPrEx (CT_Row).</summary>
    private static int RowPropertiesPlace(DocxTableText text, DocxTableText.Row row)
    {
        if (row.PropertiesStart >= 0) return row.PropertiesStart;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(text.Xml.Substring(row.Start, (row.Cells.Count > 0 ? row.Cells[0].Start : row.End) - row.Start));
        for (int i = 1; i < tags.Count; i++)
            if (tags[i].LocalName == "tblPrEx" && tags[i].Kind != DocxEditXmlTagKind.Open) return row.Start + tags[i].End;
        return row.OpenEnd;
    }

    /// <summary>The parts of a table style that indent in character units.</summary>
    private static DocxTableConditions PartsInUnits(string? styleId, DocxStyleCascade styles)
    {
        var parts = DocxTableConditions.None;
        if (styleId is null) return parts;
        foreach ((string _, XElement style) in styles.ChainOf(styleId))
            foreach (XElement part in style.Elements(W + "tblStylePr"))
                if (DocxParagraphIndents.HasUnits(part.Element(W + "pPr")?.Element(W + "ind")))
                    foreach ((DocxTableConditions condition, string type) in DocxTableConditionOrder.Layers)
                        if (type == (string?)part.Attribute(W + "type")) parts |= condition;
        return parts;
    }
}
