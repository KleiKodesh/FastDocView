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
    private readonly int _look, _rowBand, _columnBand;

    /// <summary>The table's style, null for none (a nested table has no part of the outer one's: Word, scripts/word-indent-probe.ps1 -Part cells).</summary>
    public string? StyleId { get; }

    public DocxTableCellConditions(DocxTableText text, DocxTableText.Table table, DocxStyleCascade styles)
    {
        (_text, _table) = (text, table);
        XElement? own = Properties(text, table.PropertiesStart, table.PropertiesEnd);
        StyleId = (string?)own?.Element(W + "tblStyle")?.Attribute(W + "val");
        List<XElement> layers = styles.TableStyleProperties(StyleId, "tblPr").ToList();
        if (own is not null) layers.Add(own);
        XElement? Last(string name) => layers.Select(layer => layer.Element(W + name)).LastOrDefault(element => element is not null);
        _look = DocxTableConditionOrder.LookBits(Last("tblLook"));
        foreach ((int bit, DocxTableConditions condition) in DocxTableConditionOrder.LookParts)
            if ((_look & bit) != 0 && !styles.HasTableConditionalPart(StyleId, condition)) _look &= ~bit;
        _rowBand = Math.Max(1, DocxStyleCascade.TwipsAttribute(Last("tblStyleRowBandSize"), "val") ?? 1);
        _columnBand = Math.Max(1, DocxStyleCascade.TwipsAttribute(Last("tblStyleColBandSize"), "val") ?? 1);
    }

    public DocxTableConditions Of(DocxTableText.Row row)
    {
        XElement? header = Properties(_text, row.PropertiesStart, row.PropertiesEnd)?.Element(W + "tblHeader");
        return DocxTableConditionOrder.OfRow(_table.Rows.IndexOf(row), _table.Rows.Count, header is not null && DocxStyleCascade.IsOn(header.Attribute(W + "val")), _look, _rowBand);
    }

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

    /// <summary>
    /// The table block with w:cnfStyle (ECMA-376 Part 1 §17.4.7 / §17.4.8) written on the rows and cells whose table style part indents in
    /// character units. Word works out for itself which part a cell gets, but reads a paragraph's w:leftChars="0" as turning the part's
    /// units off only when the row, the cell or the paragraph names the part (measured: any one of the three is enough), so a row or
    /// cell an edit makes, or brings to the first place, needs it. Word writes it too, on w:trPr. Other tables are given back as they are.
    /// LibreOffice only keeps the element (DomainMapper.cxx LN_CT_TrPrBase_cnfStyle: a grab bag).
    /// </summary>
    public static string WithMarks(string tableXml, DocxStyleCascade styles)
    {
        if (tableXml.IndexOf("tblStyle", StringComparison.Ordinal) < 0) return tableXml;
        DocxTableText text = DocxTableText.Read(tableXml, keepsCodes: true);
        var changes = new List<(int Start, int End, string Xml)>();
        foreach (DocxTableText.Table table in text.Tables.Prepend(text.Root))
        {
            var conditions = new DocxTableCellConditions(text, table, styles);
            DocxTableConditions inUnits = PartsInUnits(conditions.StyleId, styles);
            if (inUnits == DocxTableConditions.None) continue;
            foreach (DocxTableText.Row row in table.Rows)
            {
                DocxTableConditions ofRow = conditions.Of(row);
                if ((ofRow & inUnits) != 0) Mark(row.PropertiesStart, row.PropertiesEnd, "trPr", RowPropertiesPlace(text, row), ofRow);
                foreach (DocxTableText.Cell cell in row.Cells)
                {
                    DocxTableConditions ofCell = conditions.Of(cell) & ~RowParts;
                    if ((ofCell & inUnits) != 0) Mark(cell.PropertiesStart, cell.PropertiesEnd, "tcPr", cell.OpenEnd, ofCell);
                }
            }
        }
        if (changes.Count == 0) return tableXml;
        // a nested table's changes lie inside the outer one's rows: no two overlap, but they come out of order
        changes.Sort((a, b) => a.Start.CompareTo(b.Start));
        return DocxTableEditor.Splice(tableXml, changes);

        void Mark(int start, int end, string properties, int place, DocxTableConditions parts)
        {
            string p = text.Prefix, element = $"<{p}cnfStyle {p}val=\"{Convert.ToString((int)parts, 2).PadLeft(12, '0')}\"/>";
            string held = start < 0 ? "" : tableXml.Substring(start, end - start);
            string marked;
            if (held.Length > 0)
            {
                List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(held);
                if (tags[0].Kind == DocxEditXmlTagKind.Open)
                    foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
                        if (tags[child].LocalName == "cnfStyle" && DocxTableText.ValueOf(held, tags[child], "val") == Convert.ToString((int)parts, 2).PadLeft(12, '0')) return;
                held = DocxTableEditor.WithoutChildren(held, "cnfStyle");
                tags = DocxEditXmlTags.Read(held);
                // the first child of both (CT_TcPr's sequence; CT_TrPr takes any order)
                marked = tags[0].Kind == DocxEditXmlTagKind.Empty ? $"<{p}{properties}>{element}</{p}{properties}>" : held.Insert(tags[0].End, element);
            }
            else
            {
                (start, end) = (place, place);
                marked = $"<{p}{properties}>{element}</{p}{properties}>";
            }
            changes.Add((start, end, marked));
        }
    }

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
