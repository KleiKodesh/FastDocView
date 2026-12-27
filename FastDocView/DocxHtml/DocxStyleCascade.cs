using System.Globalization;
using System.Xml.Linq;
using FastDocView.Html;

namespace FastDocView.DocxHtml;

/// <summary>
/// word/styles.xml resolver (ECMA-376 Part 1 §17.7): document defaults → the style chain through
/// w:basedOn → direct pPr/rPr. styles.xml is small, so it is loaded fully once per document; it
/// also tells which styles are headings (w:outlineLvl or built-in "heading N" names) and whether
/// the document reads right-to-left by default.
/// </summary>
public sealed class DocxStyleCascade
{
    public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private readonly Dictionary<string, XElement> _stylesById = new(StringComparer.Ordinal);
    /// <summary>styles.xml cut into its styles, each parsed when first looked up (<see cref="TryGetStyle"/>); null when the part was parsed whole.</summary>
    private readonly DocxStylesPartSlices? _slices;
    private readonly Dictionary<string, WordParagraphFormatting> _resolvedParagraphStyles = new(StringComparer.Ordinal);
    private readonly Dictionary<string, List<XElement>> _styleChains = new(StringComparer.Ordinal);
    private readonly Dictionary<(string tableStyleId, DocxTableConditions conditions), List<XElement>> _tableCellProperties = new();
    private readonly Dictionary<string, bool> _turningStyles = new(StringComparer.Ordinal);
    private readonly string? _defaultParagraphStyleId;
    private readonly string? _defaultCharacterStyleId;
    private readonly DocxTheme? _theme;

    public WordParagraphFormatting DocumentDefaults { get; } = new();

    /// <summary>w:docDefaults as the part has it, null: it has none.</summary>
    public XElement? DefaultsElement { get; }

    /// <summary>The pagination properties of w:docDefaults' pPr (<see cref="ResolvePagination"/>).</summary>
    private readonly DocxParagraphPagination _defaultPagination;
    private readonly Dictionary<string, DocxParagraphPagination> _resolvedPaginations = new(StringComparer.Ordinal);

    /// <summary>settings.xml compatibility options that change the cascade (table style vs default paragraph style).</summary>
    public DocxCompatibilitySettings Compatibility { get; init; } = DocxCompatibilitySettings.Default;

    /// <summary>The document theme (fonts + colors) the cascade resolves theme references through; null = no theme part.</summary>
    public DocxTheme? Theme => _theme;

    /// <summary>The cascade over styles.xml cut into its styles: only w:docDefaults is parsed now, each style when first used.</summary>
    internal DocxStyleCascade(DocxStylesPartSlices slices, DocxTheme? theme = null)
    {
        _theme = theme;
        _slices = slices;
        DocumentDefaults.RunFormatting.UsesWordOpenTypeDefaults = true;
        XElement? documentDefaults = slices.DocumentDefaults is { } defaults ? slices.Parse(defaults) : null;
        DefaultsElement = documentDefaults;
        ApplyRunProperties(DocumentDefaults.RunFormatting, documentDefaults?.Element(W + "rPrDefault")?.Element(W + "rPr"), _theme, WordStyleLayer.DocumentDefaults);
        ResolveToggles(DocumentDefaults.RunFormatting);
        ApplyParagraphProperties(DocumentDefaults, documentDefaults?.Element(W + "pPrDefault")?.Element(W + "pPr"), _theme);
        _defaultPagination = ApplyPagination(DocxParagraphPagination.None, documentDefaults?.Element(W + "pPrDefault")?.Element(W + "pPr"));
        _defaultParagraphStyleId = slices.DefaultParagraphStyleId;
        _defaultCharacterStyleId = slices.DefaultCharacterStyleId;
    }

    /// <summary>Styles the part has that an edit deleted: not read from their slices again.</summary>
    private readonly HashSet<string> _removedStyles = new(StringComparer.Ordinal);

    /// <summary>The w:style with that id: parsed now from its slice when the part was cut.</summary>
    private bool TryGetStyle(string styleId, out XElement style)
    {
        if (_stylesById.TryGetValue(styleId, out style!)) return true;
        if (_removedStyles.Contains(styleId)) return false;
        if (_slices is null || !_slices.StylesById.TryGetValue(styleId, out DocxStylesPartSlices.Slice slice)) return false;
        XElement parsed = _slices.Parse(slice);
        if (parsed.Name != W + "style") return false;              // broken bytes: as if absent
        _stylesById[styleId] = style = parsed;
        return true;
    }

    public DocxStyleCascade(XDocument? stylesDocument, DocxTheme? theme = null)
    {
        _theme = theme;
        DocumentDefaults.RunFormatting.UsesWordOpenTypeDefaults = true;
        XElement? root = stylesDocument?.Root;
        if (root is null) return;

        XElement? documentDefaults = root.Element(W + "docDefaults");
        DefaultsElement = documentDefaults;
        ApplyRunProperties(DocumentDefaults.RunFormatting, documentDefaults?.Element(W + "rPrDefault")?.Element(W + "rPr"), _theme, WordStyleLayer.DocumentDefaults);
        ResolveToggles(DocumentDefaults.RunFormatting);
        ApplyParagraphProperties(DocumentDefaults, documentDefaults?.Element(W + "pPrDefault")?.Element(W + "pPr"), _theme);
        _defaultPagination = ApplyPagination(DocxParagraphPagination.None, documentDefaults?.Element(W + "pPrDefault")?.Element(W + "pPr"));

        foreach (XElement style in root.Elements(W + "style"))
        {
            string? id = (string?)style.Attribute(W + "styleId");
            if (id is null) continue;
            _stylesById[id] = style;
            string? type = (string?)style.Attribute(W + "type");
            // IsOn treats a missing attribute as "on" (right for <w:b/>); a missing w:default means NOT default.
            bool isDefault = style.Attribute(W + "default") is { } defaultAttribute && IsOn(defaultAttribute);
            if (isDefault && type == "paragraph") _defaultParagraphStyleId = id;
            if (isDefault && type == "character") _defaultCharacterStyleId = id;
        }
    }

    /// <summary>
    /// The style id a STYLEREF names: by w:name (case-insensitive, as Word matches style names; built-in "heading 1" also as
    /// "Heading 1"), else by id; null when no style has it.
    /// </summary>
    public string? StyleIdByName(string name)
    {
        if (_slices is not null)
            foreach (string id in _slices.StylesById.Keys) TryGetStyle(id, out _);     // a name lookup reads every style (STYLEREF fields only)
        foreach (KeyValuePair<string, XElement> pair in _stylesById)
            if (string.Equals((string?)pair.Value.Element(W + "name")?.Attribute(W + "val"), name, StringComparison.OrdinalIgnoreCase)) return pair.Key;
        return _stylesById.ContainsKey(name) ? name : null;
    }

    /// <summary>
    /// Every paragraph style (w:type paragraph or none) with its w:style element: the part's, sliced ones parsed now, and those
    /// edits added. styles.xml only (the Styles gallery), never the body.
    /// </summary>
    public IEnumerable<(string Id, XElement Style)> ParagraphStyles()
    {
        if (_slices is not null)
            foreach (string id in _slices.StylesById.Keys) TryGetStyle(id, out _);
        foreach (KeyValuePair<string, XElement> pair in _stylesById)
            if (((string?)pair.Value.Attribute(W + "type") ?? "paragraph") == "paragraph") yield return (pair.Key, pair.Value);
    }

    /// <summary>Counts the styles added, changed and removed: what was drawn at another version may look otherwise.</summary>
    internal int Version { get; private set; }

    /// <summary>
    /// A style an edit added or changed (in place of the one with its id; the save writes it to the part): known from now on; the resolved
    /// styles are worked out again (a style chain may have looked for it).
    /// </summary>
    public void AddStyle(XElement style)
    {
        Version++;
        string id = (string?)style.Attribute(W + "styleId") ?? throw new ArgumentException("The style has no w:styleId.", nameof(style));
        _stylesById[id] = style;
        _removedStyles.Remove(id);
        _resolvedParagraphStyles.Clear();
        _styleChains.Clear();
        _tableCellProperties.Clear();
        _turningStyles.Clear();
        _resolvedPaginations.Clear();
    }

    /// <summary>The style is gone: one <see cref="AddStyle"/> added taken back, or one of the part deleted by an edit.</summary>
    public void RemoveStyle(string styleId)
    {
        Version++;
        _stylesById.Remove(styleId);
        _removedStyles.Add(styleId);
        _resolvedParagraphStyles.Clear();
        _styleChains.Clear();
        _tableCellProperties.Clear();
        _turningStyles.Clear();
        _resolvedPaginations.Clear();
    }

    /// <summary>Every style's id and w:style element, sliced ones parsed now (a style deleted: those that name it). Never the body.</summary>
    public List<(string Id, XElement Style)> AllStyles()
    {
        if (_slices is not null)
            foreach (string id in _slices.StylesById.Keys) TryGetStyle(id, out _);
        return _stylesById.Select(pair => (pair.Key, pair.Value)).ToList();
    }

    /// <summary>The w:style's XML with its main namespace declared under the prefix w; null when no style has this id.</summary>
    public string? DefinitionOf(string styleId)
    {
        if (!TryGetStyle(styleId, out XElement style)) return null;
        return TextOf(style);
    }

    /// <summary>A w:style's XML, readable on its own: its main namespace declared under the prefix w.</summary>
    public static string TextOf(XElement style)
    {
        var copy = new XElement(style);
        copy.SetAttributeValue(XNamespace.Xmlns + "w", W.NamespaceName);
        return copy.ToString(SaveOptions.DisableFormatting);
    }

    /// <summary>The ids of the style and the styles it is based on, the furthest first.</summary>
    public List<(string Id, XElement Style)> ChainOf(string? styleId) =>
        StyleChain(styleId).Select(style => ((string)style.Attribute(W + "styleId")!, style)).ToList();

    /// <summary>The style's w:type ("paragraph", "character", "table", "numbering"), or null when no style has this id.</summary>
    public string? StyleTypeOf(string styleId) => TryGetStyle(styleId, out XElement style) ? (string?)style.Attribute(W + "type") ?? "paragraph" : null;

    /// <summary>The style's w:name, or null when no style has this id.</summary>
    public string? NameOf(string styleId) => TryGetStyle(styleId, out XElement style) ? (string?)style.Element(W + "name")?.Attribute(W + "val") : null;

    /// <summary>The default paragraph style's id (w:default="1"), or null.</summary>
    public string? DefaultParagraphStyleId => _defaultParagraphStyleId;

    /// <summary>
    /// The id of the paragraph style named <paramref name="name"/> (w:name, case ignored, as Word matches built-in names); null when
    /// no paragraph style has it. Never matched by id: a localized Word writes other ids for its built-in styles.
    /// </summary>
    public string? ParagraphStyleIdByName(string name) => StyleIdByName(name, "paragraph");

    /// <summary>As <see cref="ParagraphStyleIdByName"/>, of a style of <paramref name="type"/> ("paragraph", "table", ...).</summary>
    public string? StyleIdByName(string name, string type)
    {
        if (_slices is not null)
            foreach (string id in _slices.StylesById.Keys) TryGetStyle(id, out _);     // a name lookup reads every style (style edits only)
        foreach (KeyValuePair<string, XElement> pair in _stylesById)
            if (((string?)pair.Value.Attribute(W + "type") ?? "paragraph") == type
                && string.Equals((string?)pair.Value.Element(W + "name")?.Attribute(W + "val"), name, StringComparison.OrdinalIgnoreCase))
                return pair.Key;
        return null;
    }

    /// <summary>The paragraph style resolved through its chain (cached), without direct formatting.</summary>
    public WordParagraphFormatting ResolveParagraphStyle(string? styleId)
    {
        string key = ParagraphStyleOrDefault(styleId);
        if (_resolvedParagraphStyles.TryGetValue(key, out WordParagraphFormatting? cached)) return cached;

        WordParagraphFormatting formatting = DocumentDefaults.Clone();
        foreach (XElement style in StyleChain(key))
        {
            ApplyParagraphProperties(formatting, style.Element(W + "pPr"), _theme);
            ApplyRunProperties(formatting.RunFormatting, style.Element(W + "rPr"), _theme, WordStyleLayer.ParagraphStyle);
        }
        ResolveToggles(formatting.RunFormatting);
        _resolvedParagraphStyles[key] = formatting;
        return formatting;
    }

    /// <summary>
    /// Inside a table, Word layers the table style's pPr/rPr between the document defaults and the paragraph style
    /// ([MS-OI29500] / ECMA-376 §17.7.2): the whole-table part first, then the conditional parts that apply to the cell
    /// (<see cref="DocxTableConditionOrder.Layers"/>). Then LibreOffice's Word rule (DomainMapperTableHandler.cxx, "a very
    /// strange compatibility rule"): unless settings.xml has overrideTableStyleFontSizeAndJustification, a paragraph in the
    /// default paragraph style whose size is 11 or 12 pt takes the table style's size, and one whose alignment is left takes
    /// the table style's. Cached per (table style, conditions, paragraph style).
    /// </summary>
    public WordParagraphFormatting ResolveParagraphStyleInTable(string? tableStyleId, string? styleId, DocxTableConditions conditions = DocxTableConditions.None)
    {
        if (tableStyleId is null) return ResolveParagraphStyle(styleId);
        string paragraphStyle = ParagraphStyleOrDefault(styleId);
        string key = tableStyleId + "\u0001" + ((int)conditions).ToString(CultureInfo.InvariantCulture) + "\u0001" + paragraphStyle;
        if (_resolvedParagraphStyles.TryGetValue(key, out WordParagraphFormatting? cached)) return cached;
        WordParagraphFormatting formatting = DocumentDefaults.Clone();
        foreach ((XElement? pPr, XElement? rPr) in TableStyleTextLayers(tableStyleId, conditions))
        {
            ApplyParagraphProperties(formatting, pPr, _theme);
            ApplyRunProperties(formatting.RunFormatting, rPr, _theme, WordStyleLayer.TableStyle);
        }
        WordParagraphFormatting tableOnly = formatting.Clone();
        foreach (XElement style in StyleChain(paragraphStyle))
        {
            ApplyParagraphProperties(formatting, style.Element(W + "pPr"), _theme);
            ApplyRunProperties(formatting.RunFormatting, style.Element(W + "rPr"), _theme, WordStyleLayer.ParagraphStyle);
        }
        if (!Compatibility.OverridesTableStyleFontSizeAndJustification && paragraphStyle == (_defaultParagraphStyleId ?? ""))
        {
            WordParagraphFormatting paragraphOnly = ResolveParagraphStyle(styleId);
            if (paragraphOnly.RunFormatting.FontSizeHalfPoints is 22 or 24 && tableOnly.RunFormatting.FontSizeHalfPoints != DocumentDefaults.RunFormatting.FontSizeHalfPoints)
                formatting.RunFormatting.FontSizeHalfPoints = tableOnly.RunFormatting.FontSizeHalfPoints;
            if (paragraphOnly.Alignment is WordParagraphAlignment.Start && tableOnly.Alignment is { } tableAlignment)
                formatting.Alignment = tableAlignment;
        }
        ResolveToggles(formatting.RunFormatting);
        _resolvedParagraphStyles[key] = formatting;
        return formatting;
    }

    /// <summary>The table style's pPr / rPr pairs in layering order: each chain style's whole-table part, then the applying conditional parts.</summary>
    private IEnumerable<(XElement? pPr, XElement? rPr)> TableStyleTextLayers(string tableStyleId, DocxTableConditions conditions)
    {
        List<XElement> chain = StyleChain(tableStyleId);
        foreach (XElement style in chain) yield return (style.Element(W + "pPr"), style.Element(W + "rPr"));
        foreach (XElement part in TableConditionalParts(chain, conditions)) yield return (part.Element(W + "pPr"), part.Element(W + "rPr"));
    }

    /// <summary>A border element's w:space (points, ST_PointMeasure) in twips; null when absent or not a number.</summary>
    private static int? BorderSpaceTwips(XElement? border)
        => border?.Attribute(W + "space") is { } space && int.TryParse(space.Value, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int points)
            ? Math.Max(0, points) * 20 : null;

    private static IEnumerable<XElement> TableConditionalParts(List<XElement> chain, DocxTableConditions conditions)
    {
        if (conditions == DocxTableConditions.None) yield break;
        foreach ((DocxTableConditions condition, string type) in DocxTableConditionOrder.Layers)
        {
            if ((conditions & condition) == 0) continue;
            foreach (XElement style in chain)
                foreach (XElement part in style.Elements(W + "tblStylePr"))
                    if ((string?)part.Attribute(W + "type") == type) yield return part;
        }
    }

    /// <summary>Whether the table style (through its chain, its conditional parts too) says a direction of text: w:rtl or w:bidi.</summary>
    public bool TurnsText(string tableStyleId)
    {
        if (!_turningStyles.TryGetValue(tableStyleId, out bool turns))
            _turningStyles[tableStyleId] = turns = StyleChain(tableStyleId).Any(style => style.Descendants().Any(property => property.Name == W + "rtl" || property.Name == W + "bidi"));
        return turns;
    }

    /// <summary>Whether the table style (through its chain) has a conditional part of this type.</summary>
    public bool HasTableConditionalPart(string? tableStyleId, DocxTableConditions condition)
        => tableStyleId is not null && TableConditionalParts(StyleChain(tableStyleId), condition).Any();

    /// <summary>The cell properties (w:tcPr) a table style gives a cell: whole-table first, then the applying conditional parts.</summary>
    public List<XElement> TableStyleCellProperties(string? tableStyleId, DocxTableConditions conditions)
    {
        if (tableStyleId is null) return [];
        if (_tableCellProperties.TryGetValue((tableStyleId, conditions), out List<XElement>? cached)) return cached;
        var layers = new List<XElement>();
        _tableCellProperties[(tableStyleId, conditions)] = layers;
        List<XElement> chain = StyleChain(tableStyleId);
        foreach (XElement style in chain) if (style.Element(W + "tcPr") is { } tcPr) layers.Add(tcPr);
        foreach (XElement part in TableConditionalParts(chain, conditions)) if (part.Element(W + "tcPr") is { } tcPr) layers.Add(tcPr);
        return layers;
    }

    /// <summary>A table style's own w:tblPr / w:tcPr children through its basedOn chain, most specific last (borders, cell margins, shading).</summary>
    public IEnumerable<XElement> TableStyleProperties(string? tableStyleId, string elementName)
    {
        foreach (XElement style in StyleChain(tableStyleId))
            if (style.Element(W + elementName) is { } properties) yield return properties;
    }

    /// <summary>Full paragraph formatting: style chain + direct pPr (+ its paragraph-mark rPr as the base run).</summary>
    public WordParagraphFormatting ResolveParagraph(string? styleId, XElement? directParagraphProperties, string? tableStyleId = null,
                                                    DocxTableConditions tableConditions = DocxTableConditions.None,
                                                    XElement? numberingParagraphProperties = null)
    {
        WordParagraphFormatting formatting = ResolveParagraphStyleInTable(tableStyleId, styleId, tableConditions).Clone();
        if (numberingParagraphProperties is not null) ApplyNumberingLevel(formatting, styleId, numberingParagraphProperties, directParagraphProperties);
        ApplyParagraphProperties(formatting, directParagraphProperties, _theme);
        ResolveToggles(formatting.RunFormatting);
        formatting.StyleKey = ParagraphStyleOrDefault(styleId);
        return formatting;
    }

    /// <summary>
    /// A paragraph's pagination properties through the same layers as <see cref="ResolveParagraph"/>: document defaults, the
    /// table style's parts, the paragraph style chain, the numbering level, the direct pPr; each layer that names a property
    /// replaces it (CT_OnOff, ECMA-376 17.3.1.15 keepNext, 17.3.1.14 keepLines, 17.3.1.23 pageBreakBefore, 17.3.1.44
    /// widowControl). LibreOffice reads them as ParaKeepTogether, ParaSplit = !keepLines, BreakType PAGE_BEFORE and
    /// ParaWidows / ParaOrphans 2 or 0 (DomainMapper.cxx:1817-1825, 2075-2081). Widow control is on unless a layer turns it
    /// off: LibreOffice's Word import gives the document defaults widows / orphans 2 (StyleSheetTable.cxx:2138-2141).
    /// The style part is cached per (table style, conditions, paragraph style).
    /// <paramref name="isAfterEnter"/>: as the paragraph an Enter here makes has them, without what this one says itself (DocxParagraphEditor.Split).
    /// </summary>
    public DocxParagraphPagination ResolvePagination(string? styleId, XElement? directParagraphProperties, string? tableStyleId = null,
                                                     DocxTableConditions tableConditions = DocxTableConditions.None, XElement? numberingParagraphProperties = null, bool isAfterEnter = false)
    {
        string paragraphStyle = ParagraphStyleOrDefault(styleId);
        string key = tableStyleId is null ? paragraphStyle
                   : tableStyleId + "\u0001" + ((int)tableConditions).ToString(CultureInfo.InvariantCulture) + "\u0001" + paragraphStyle;
        if (!_resolvedPaginations.TryGetValue(key, out DocxParagraphPagination flags))
        {
            flags = _defaultPagination;
            if (tableStyleId is not null)
                foreach ((XElement? pPr, _) in TableStyleTextLayers(tableStyleId, tableConditions)) flags = ApplyPagination(flags, pPr);
            foreach (XElement style in StyleChain(paragraphStyle)) flags = ApplyPagination(flags, style.Element(W + "pPr"));
            _resolvedPaginations[key] = flags;
        }
        return ApplyPagination(ApplyPagination(flags, numberingParagraphProperties), directParagraphProperties, isAfterEnter);
    }

    /// <summary>
    /// Whether a paragraph that keeps with the next one (<see cref="ResolvePagination"/>) does so by its style or the document defaults, not by itself:
    /// LibreOffice's GetKeep(bInParents=false). What a table style says is set on the paragraph itself by the import
    /// (DomainMapperTableHandler.cxx ApplyParagraphPropertiesFromTableStyle), unless the paragraph's own style says something. A paragraph
    /// with nothing of its own but the style has the style's own set for its own (SwContentNode::GetSwAttrSet), so what that style itself
    /// says, not one it is based on, counts as the paragraph's; seen in soffice 24.2 (TitleByStyle, TitleByStyleOnly of table-row-rules-v1.docx).
    /// </summary>
    public bool IsKeepOfStyle(string? styleId, XElement? directParagraphProperties, string? tableStyleId, DocxTableConditions tableConditions)
    {
        if (directParagraphProperties?.Element(W + "keepNext") is not null) return false;
        List<XElement> chain = [.. StyleChain(ParagraphStyleOrDefault(styleId))];
        if (chain.Any(style => style.Element(W + "pPr")?.Element(W + "keepNext") is not null))
            return directParagraphProperties?.Elements().Any(property => property.Name != W + "pStyle") == true || chain[chain.Count - 1].Element(W + "pPr")?.Element(W + "keepNext") is null;
        return tableStyleId is null || !TableStyleTextLayers(tableStyleId, tableConditions).Any(layer => layer.Item1?.Element(W + "keepNext") is not null);
    }

    /// <summary>
    /// The paragraph style a w:pStyle value names, else the default one ("" = none): Word gives a paragraph naming a style that does
    /// not exist, or of another type, the default paragraph style, in a table's cell too (word-pdf.yml paragraphInfo, run 50972111652:
    /// test-data/paged-tables/unknown-style-format-v1.docx's font, size, spacing, indents and alignment, unknown-style-keep-v1.docx's
    /// keep with next). Every layer that starts from the paragraph's style asks here.
    /// </summary>
    internal string ParagraphStyleOrDefault(string? styleId) => styleId is not null && StyleTypeOf(styleId) == "paragraph" ? styleId : _defaultParagraphStyleId ?? "";

    private static DocxParagraphPagination ApplyPagination(DocxParagraphPagination flags, XElement? pPr, bool isAfterEnter = false)
    {
        if (pPr is null) return flags;
        static DocxParagraphPagination Set(DocxParagraphPagination flags, DocxParagraphPagination flag, bool isOn) => isOn ? flags | flag : flags & ~flag;
        if (!isAfterEnter)
        {
            if (pPr.Element(W + "keepNext") is { } keepNext) flags = Set(flags, DocxParagraphPagination.KeepNext, IsOn(keepNext.Attribute(W + "val")));
            if (pPr.Element(W + "keepLines") is { } keepLines) flags = Set(flags, DocxParagraphPagination.KeepLines, IsOn(keepLines.Attribute(W + "val")));
            if (pPr.Element(W + "pageBreakBefore") is { } pageBreak) flags = Set(flags, DocxParagraphPagination.PageBreakBefore, IsOn(pageBreak.Attribute(W + "val")));
        }
        if (pPr.Element(W + "widowControl") is { } widowControl) flags = Set(flags, DocxParagraphPagination.WidowControlOff, !IsOn(widowControl.Attribute(W + "val")));
        return flags;
    }

    /// <summary>The paragraph tag's pagination attributes (docs/paged-view/PAGINATION-CONTRACT.md §3), or null when it has none.</summary>
    public static string? PaginationAttributes(DocxParagraphPagination flags)
    {
        if (flags == DocxParagraphPagination.None) return null;
        var attributes = new List<string>(4);
        if ((flags & DocxParagraphPagination.KeepNext) != 0) attributes.Add("data-keep-next");
        if ((flags & DocxParagraphPagination.KeepLines) != 0) attributes.Add("data-keep-lines");
        if ((flags & DocxParagraphPagination.WidowControlOff) != 0) attributes.Add("data-widow-control=\"0\"");
        if ((flags & DocxParagraphPagination.PageBreakBefore) != 0) attributes.Add("data-page-break-before");
        return string.Join(" ", attributes);
    }

    /// <summary>
    /// The paragraph style that goes on after an empty rest of a paragraph of <paramref name="styleId"/> (null: the default style; w:next, ECMA-376 Part 1 §17.7.4.10), or null when it is
    /// the same one. The styles it is based on do not hand theirs down.
    /// </summary>
    public string? NextStyleOf(string? styleId)
    {
        styleId ??= _defaultParagraphStyleId;
        if (styleId is null || !TryGetStyle(styleId, out XElement style) || StyleTypeOf(styleId) != "paragraph") return null;
        string? next = (string?)style.Element(W + "next")?.Attribute(W + "val");
        return next is null || next == styleId || StyleTypeOf(next) != "paragraph" ? null : next;
    }

    /// <summary>The row properties (w:trPr) a table style gives a row: its whole-table part, then the applying conditional parts.</summary>
    public IEnumerable<XElement> TableStyleRowProperties(string? tableStyleId, DocxTableConditions conditions)
    {
        if (tableStyleId is null) yield break;
        List<XElement> chain = StyleChain(tableStyleId);
        foreach (XElement style in chain) if (style.Element(W + "trPr") is { } trPr) yield return trPr;
        foreach (XElement part in TableConditionalParts(chain, conditions)) if (part.Element(W + "trPr") is { } trPr) yield return trPr;
    }

    /// <summary>
    /// A list paragraph's numbering level pPr (17.9.23: indents, tab stops) between the style and the direct pPr. Numbering
    /// that comes from the paragraph style leaves the style's own indents in charge (LibreOffice DomainMapper_Impl
    /// finishParagraph: "when numbering is defined by the paragraph style, then the para-style indents have priority");
    /// direct numbering (numPr in the paragraph) overrides them, and direct w:ind overrides both.
    /// </summary>
    private void ApplyNumberingLevel(WordParagraphFormatting formatting, string? styleId, XElement levelProperties, XElement? directProperties)
    {
        bool isFromStyle = directProperties?.Element(W + "numPr")?.Element(W + "numId") is null;
        int left = formatting.LeftIndentTwips, firstLine = formatting.FirstLineIndentTwips;
        ApplyParagraphProperties(formatting, levelProperties, _theme);
        if (!isFromStyle) return;
        foreach (XElement style in StyleChain(ParagraphStyleOrDefault(styleId)))
        {
            if (style.Element(W + "pPr")?.Element(W + "ind") is not { } ind) continue;
            if (ind.Attribute(W + "start") is not null || ind.Attribute(W + "left") is not null) formatting.LeftIndentTwips = left;
            if (ind.Attribute(W + "hanging") is not null || ind.Attribute(W + "firstLine") is not null) formatting.FirstLineIndentTwips = firstLine;
        }
    }

    /// <summary>Run formatting: paragraph base → character style chain → direct rPr, toggle properties combined per §17.7.3 (<see cref="WordToggleLayers"/>).</summary>
    public WordRunFormatting ResolveRun(WordRunFormatting paragraphBase, XElement? directRunProperties)
    {
        WordRunFormatting formatting = paragraphBase.Clone();
        formatting.IsParagraphShapedAsComplexScript = false;
        string? characterStyleId = (string?)directRunProperties?.Element(W + "rStyle")?.Attribute(W + "val") ?? _defaultCharacterStyleId;
        foreach (XElement style in StyleChain(characterStyleId)) ApplyRunProperties(formatting, style.Element(W + "rPr"), _theme, WordStyleLayer.CharacterStyle);
        ApplyRunProperties(formatting, directRunProperties, _theme, WordStyleLayer.Direct);
        ResolveToggles(formatting);
        return formatting;
    }

    /// <summary>
    /// The toggle layers → the resolved flags. Bold / italic come from b / i or from bCs / iCs depending on
    /// whether the run is complex script (w:rtl): in Word 16, a run with w:rtl draws all its text with
    /// bCs / iCs / szCs / the cs font, and a run without it uses b / i / sz / ascii even for Hebrew letters
    /// (checked by PDF export of a synthetic document, 2026-10-28). LibreOffice keeps the pairs apart too
    /// (DomainMapper.cxx: b → CharWeight, bCs → CharWeightComplex; i → CharPosture, iCs → CharPostureComplex).
    /// </summary>
    public static void ResolveToggles(WordRunFormatting formatting)
    {
        bool isComplexScript = formatting.UsesComplexScriptProperties;
        WordToggleLayers toggles = formatting.Toggles;
        formatting.IsBold = toggles.IsOn(isComplexScript ? WordToggleProperty.BoldComplexScript : WordToggleProperty.Bold);
        formatting.IsItalic = toggles.IsOn(isComplexScript ? WordToggleProperty.ItalicComplexScript : WordToggleProperty.Italic);
        formatting.IsAllCaps = toggles.IsOn(WordToggleProperty.Caps);
        formatting.IsSmallCaps = toggles.IsOn(WordToggleProperty.SmallCaps);
        formatting.IsStrikethrough = toggles.IsOn(WordToggleProperty.Strike);
        formatting.IsEmboss = toggles.IsOn(WordToggleProperty.Emboss);
        formatting.IsImprint = toggles.IsOn(WordToggleProperty.Imprint);
        formatting.IsOutline = toggles.IsOn(WordToggleProperty.Outline);
        formatting.IsShadow = toggles.IsOn(WordToggleProperty.Shadow);
        formatting.IsHidden = toggles.IsOn(WordToggleProperty.Vanish) || formatting.IsWebHidden;
    }

    /// <summary>
    /// A numbering level's w:rPr as CSS for its label (only what the level sets). A bullet whose symbol-font character was
    /// mapped to a Unicode bullet drops the symbol font, which would draw another glyph for it.
    /// </summary>
    public string LevelRunCss(XElement? levelRunProperties, bool isBulletMapped)
    {
        if (levelRunProperties is null) return "";
        var empty = new WordRunFormatting { UsesWordOpenTypeDefaults = true };   // Word's OpenType defaults diff away; only what the level sets is written
        WordRunFormatting formatting = empty.Clone();
        ApplyRunProperties(formatting, levelRunProperties, _theme, WordStyleLayer.Direct);
        ResolveToggles(formatting);
        if (isBulletMapped) { formatting.FontName = null; formatting.ComplexScriptFontName = null; formatting.EastAsianFontName = null; }
        string latin = formatting.ToCss(empty);
        // the complex-script set (bCs / iCs / szCs / the cs font), used by a label drawn in it (WordListLabelScript)
        WordRunFormatting complex = formatting.Clone();
        complex.IsRightToLeft = true;
        ResolveToggles(complex);
        string complexCss = complex.ToCss(new WordRunFormatting { IsRightToLeft = true, UsesWordOpenTypeDefaults = true });
        string css = complexCss == latin ? latin : latin + LevelCssComplexSeparator + complexCss;
        return isBulletMapped ? LevelCssLatinLabel + css : css;    // a recoded symbol bullet stays Latin (its symbol code is strong LTR)
    }

    /// <summary>Starts the level CSS of a recoded symbol bullet: the label draws in the Latin set whatever the direction.</summary>
    public const char LevelCssLatinLabel = '\u0003';

    public static bool IsLatinLabel(string levelCss) => levelCss.Length > 0 && levelCss[0] == LevelCssLatinLabel;

    /// <summary>Between the Latin and the complex-script CSS of <see cref="LevelRunCss"/> (only when they differ).</summary>
    public const char LevelCssComplexSeparator = '\u0002';

    /// <summary>The level CSS for the set the label draws in.</summary>
    public static string LevelCssFor(string levelCss, bool usesComplexScript)
    {
        if (IsLatinLabel(levelCss)) levelCss = levelCss.Substring(1);
        int separator = levelCss.IndexOf(LevelCssComplexSeparator);
        return separator < 0 ? levelCss : usesComplexScript ? levelCss.Substring(separator + 1) : levelCss.Substring(0, separator);
    }

    /// <summary>Heading level 1-9 for a style id, or 0 when the style is not a heading.</summary>
    public int HeadingLevelOf(string? styleId)
    {
        if (styleId is null) return 0;
        int outline = ResolveParagraphStyle(styleId).OutlineLevel;
        if (outline is >= 0 and <= 8) return outline + 1;
        if (!TryGetStyle(styleId, out XElement style)) return 0;
        string? name = ((string?)style.Element(W + "name")?.Attribute(W + "val"))?.ToLowerInvariant();
        if (name is not null && name.StartsWith("heading ", StringComparison.Ordinal)
            && int.TryParse(name.Substring(8), NumberStyles.Integer, CultureInfo.InvariantCulture, out int level) && level is >= 1 and <= 9)
            return level;
        return 0;
    }

    /// <summary>Numbering a paragraph inherits from its style (numId, ilvl); (-1, 0) when none.</summary>
    public (int numId, int level) NumberingOf(string? styleId)
    {
        WordParagraphFormatting formatting = ResolveParagraphStyle(styleId);
        return (formatting.NumberingId, formatting.NumberingLevel);
    }

    /// <summary>The numId a numbering style (w:type numbering, what w:numStyleLink names) gives, its own or its base's; -1 when none.</summary>
    public int NumberingStyleNumId(string styleId)
    {
        int numId = -1;
        foreach (XElement style in StyleChain(styleId))
            if (int.TryParse((string?)style.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + "numId")?.Attribute(W + "val"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id)) numId = id;
        return numId;
    }

    public bool IsDocumentRightToLeft => ResolveParagraphStyle(null).IsRightToLeft || DocumentDefaults.RunFormatting.IsRightToLeft;

    /// <summary>A style and its basedOn ancestors, base first — cached per style (asked for every run and paragraph).</summary>
    private List<XElement> StyleChain(string? styleId)
    {
        if (styleId is null) return [];
        if (_styleChains.TryGetValue(styleId, out List<XElement>? cached)) return cached;
        List<XElement> built = BuildStyleChain(styleId);
        _styleChains[styleId] = built;
        return built;
    }

    /// <summary>Whether the paragraph style or a style it is based on has w:framePr (a drop cap can come from a style).</summary>
    public bool HasDropCapStyle(string? styleId) => ResolveParagraphStyle(styleId).DropCapLines > 0;

    private List<XElement> BuildStyleChain(string? styleId)
    {
        var chain = new List<XElement>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        while (styleId is not null && seen.Add(styleId) && TryGetStyle(styleId, out XElement style) && chain.Count < 32)
        {
            chain.Add(style);
            styleId = (string?)style.Element(W + "basedOn")?.Attribute(W + "val");
        }
        chain.Reverse();                                   // base first, most specific last
        return chain;
    }

    // ── property application (shared with the block renderer for direct formatting) ─────

    public static void ApplyParagraphProperties(WordParagraphFormatting formatting, XElement? pPr) => ApplyParagraphProperties(formatting, pPr, null);

    public static void ApplyParagraphProperties(WordParagraphFormatting formatting, XElement? pPr, DocxTheme? theme)
    {
        if (pPr is null) return;
        // w:bidi sets the paragraph's direction only: it does not make its runs complex script (Word 16 draws a bidi paragraph's
        // run without w:rtl with the ascii font / b / sz — PDF export check, 2026-10-28).
        if (pPr.Element(W + "bidi") is { } bidi) formatting.IsRightToLeft = IsOn(bidi.Attribute(W + "val"));
        if ((string?)pPr.Element(W + "jc")?.Attribute(W + "val") is { } jc)
            formatting.Alignment = jc switch
            {
                "center" => WordParagraphAlignment.Center,
                "right" or "end" => WordParagraphAlignment.End,
                "both" or "distribute" => WordParagraphAlignment.Justify,
                _ => WordParagraphAlignment.Start,
            };
        if (pPr.Element(W + "ind") is { } ind)
        {
            if ((TwipsAttribute(ind, "start") ?? TwipsAttribute(ind, "left")) is { } left) formatting.LeftIndentTwips = left;
            if ((TwipsAttribute(ind, "end") ?? TwipsAttribute(ind, "right")) is { } right) formatting.RightIndentTwips = right;
            if (TwipsAttribute(ind, "hanging") is { } hanging) formatting.FirstLineIndentTwips = -hanging;
            else if (TwipsAttribute(ind, "firstLine") is { } firstLine) formatting.FirstLineIndentTwips = firstLine;
        }
        if (pPr.Element(W + "spacing") is { } spacing)
        {
            // beforeAutospacing / afterAutospacing win over before / after in the same element; an explicit before / after in a
            // later layer overrides an inherited auto value (LibreOffice DomainMapper / DomainMapper_Impl: "apply INHERITED
            // autospacing only if top margin is not set").
            if (TwipsAttribute(spacing, "before") is { } before) { formatting.SpaceBeforeTwips = WordParagraphFormatting.WordSpace(before); formatting.IsSpaceBeforeAuto = false; }
            if (TwipsAttribute(spacing, "after") is { } after) { formatting.SpaceAfterTwips = WordParagraphFormatting.WordSpace(after); formatting.IsSpaceAfterAuto = false; }
            if (spacing.Attribute(W + "beforeAutospacing") is { } beforeAuto) formatting.IsSpaceBeforeAuto = IsOn(beforeAuto);
            if (spacing.Attribute(W + "afterAutospacing") is { } afterAuto) formatting.IsSpaceAfterAuto = IsOn(afterAuto);
            if (TwipsAttribute(spacing, "line") is { } line)
            {
                formatting.LineSpacingTwipsOrAuto = line;
                string lineRule = (string?)spacing.Attribute(W + "lineRule") ?? "auto";
                formatting.IsLineSpacingAuto = lineRule == "auto";
                formatting.IsLineSpacingExact = lineRule == "exact";   // ST_LineSpacingRule: auto, exact, atLeast (17.18.48)
            }
        }
        if (TwipsAttribute(pPr.Element(W + "outlineLvl"), "val") is { } outline) formatting.OutlineLevel = outline;
        if (pPr.Element(W + "pBdr") is { } borders)
        {
            formatting.BorderTopCss = DocxTableFormatting.BorderCss(borders.Element(W + "top"), theme) ?? formatting.BorderTopCss;
            formatting.BorderBottomCss = DocxTableFormatting.BorderCss(borders.Element(W + "bottom"), theme) ?? formatting.BorderBottomCss;
            formatting.BorderLeftCss = DocxTableFormatting.BorderCss(borders.Element(W + "start") ?? borders.Element(W + "left"), theme) ?? formatting.BorderLeftCss;
            formatting.BorderRightCss = DocxTableFormatting.BorderCss(borders.Element(W + "end") ?? borders.Element(W + "right"), theme) ?? formatting.BorderRightCss;
            formatting.BorderBetweenCss = DocxTableFormatting.BorderCss(borders.Element(W + "between"), theme) ?? formatting.BorderBetweenCss;
            // w:space: the distance from the text in points (ECMA-376 17.3.4, ST_PointMeasure); Word's heading of hon-yosef.doc
            // (its .doc twin: dptSpace) has its bottom line 4 pt below the text (word-pdf.yml paragraphInfo DistanceFromBottom); a side
            // element replaces the whole side: one without w:space takes the default (null), not the style's
            if ((borders.Element(W + "top")) is { } topSide) formatting.BorderTopSpaceTwips = BorderSpaceTwips(topSide);
            if ((borders.Element(W + "bottom")) is { } bottomSide) formatting.BorderBottomSpaceTwips = BorderSpaceTwips(bottomSide);
            if ((borders.Element(W + "start") ?? borders.Element(W + "left")) is { } startSide) formatting.BorderLeftSpaceTwips = BorderSpaceTwips(startSide);
            if ((borders.Element(W + "end") ?? borders.Element(W + "right")) is { } endSide) formatting.BorderRightSpaceTwips = BorderSpaceTwips(endSide);
        }
        // w:framePr dropCap (ST_DropCap none / drop / margin, §17.3.1.11), lines, hSpace — read as LibreOffice's DomainMapper.cxx
        // LN_CT_FramePr_dropCap / _lines / _hSpace does; DomainMapper_Impl.cxx finishParagraph: lines outside 1..127 → 2.
        if (pPr.Element(W + "framePr") is { } frame)
        {
            string? dropCap = (string?)frame.Attribute(W + "dropCap");
            if (dropCap is "drop" or "margin")
            {
                int lines = TwipsAttribute(frame, "lines") ?? 0;
                formatting.DropCapLines = lines is > 0 and < 128 ? lines : 2;
                formatting.IsDropCapInMargin = dropCap == "margin";
                formatting.DropCapDistanceTwips = Math.Max(0, TwipsAttribute(frame, "hSpace") ?? 0);
            }
            else formatting.DropCapLines = 0;                  // a framePr without a drop cap replaces an inherited one
        }
        // w:suppressAutoHyphens (§17.3.1.34): LibreOffice DomainMapper.cxx LN_CT_PPrBase_suppressAutoHyphens → ParaIsHyphenation = !val.
        if (pPr.Element(W + "suppressAutoHyphens") is { } suppressHyphens) formatting.IsAutoHyphenationSuppressed = IsOn(suppressHyphens.Attribute(W + "val"));
        if (pPr.Element(W + "contextualSpacing") is { } contextual) formatting.IsContextualSpacing = IsOn(contextual.Attribute(W + "val"));
        if (pPr.Element(W + "shd") is { } shading) formatting.ShadingHex = FillHex(shading, theme);
        if (pPr.Element(W + "tabs") is { } tabs)
        {
            // Flow view has no ruler; the first explicit stop (relative to the indent) becomes tab-size.
            int? firstStop = tabs.Elements(W + "tab")
                .Where(tab => (string?)tab.Attribute(W + "val") is not ("clear" or "bar"))
                .Select(tab => TwipsAttribute(tab, "pos")).Where(position => position > 0).Min();
            if (firstStop is { } stop) formatting.FirstTabStopTwips = Math.Max(120, stop - formatting.LeftIndentTwips);
            // Stops merge across layers: a later layer adds or replaces the stop at a position, "clear" removes it (§17.3.1.37).
            var stops = new List<WordTabStop>(formatting.TabStops);
            foreach (XElement tab in tabs.Elements(W + "tab"))
            {
                if (TwipsAttribute(tab, "pos") is not { } position) continue;
                string alignment = (string?)tab.Attribute(W + "val") ?? "left";
                stops.RemoveAll(existing => existing.PositionTwips == position);
                if (alignment != "clear") stops.Add(new WordTabStop(position, alignment, (string?)tab.Attribute(W + "leader") ?? "none"));
            }
            stops.Sort((a, b) => a.PositionTwips.CompareTo(b.PositionTwips));
            formatting.TabStops = stops.ToArray();
        }
        if (pPr.Element(W + "numPr") is { } numPr)
        {
            formatting.NumberingId = TwipsAttribute(numPr.Element(W + "numId"), "val") ?? -1;
            formatting.NumberingLevel = TwipsAttribute(numPr.Element(W + "ilvl"), "val") ?? 0;
        }
        // pPr/rPr formats the paragraph mark only (§17.3.1.29), not the paragraph's runs: the renderer uses it for the list
        // label and the height of an empty paragraph (DocxBlockHtmlRenderer.RenderParagraph).
    }

    /// <param name="layer">Where <paramref name="rPr"/> sits in the style hierarchy: toggle properties combine per layer (<see cref="WordToggleLayers"/>);
    /// call <see cref="ResolveToggles"/> after the last layer.</param>
    public static void ApplyRunProperties(WordRunFormatting formatting, XElement? rPr, DocxTheme? theme, WordStyleLayer layer)
    {
        if (rPr is null) return;
        foreach (XElement property in rPr.Elements())
        {
            string name = property.Name.LocalName;
            switch (name)
            {
                case "b": formatting.Toggles.Set(layer, WordToggleProperty.Bold, IsOn(property.Attribute(W + "val"))); break;
                case "bCs": formatting.Toggles.Set(layer, WordToggleProperty.BoldComplexScript, IsOn(property.Attribute(W + "val"))); break;
                case "i": formatting.Toggles.Set(layer, WordToggleProperty.Italic, IsOn(property.Attribute(W + "val"))); break;
                case "iCs": formatting.Toggles.Set(layer, WordToggleProperty.ItalicComplexScript, IsOn(property.Attribute(W + "val"))); break;
                case "u": ApplyUnderline(formatting, property, theme); break;
                case "em":
                    // ST_Em (§17.18.24): dot / comma / circle above the glyphs, underDot below; CSS text-emphasis draws the same marks.
                    string? emphasis = (string?)property.Attribute(W + "val");
                    formatting.EmphasisMarkCss = emphasis switch { "dot" or "underDot" => "filled dot", "comma" => "filled sesame", "circle" => "open circle", _ => null };
                    formatting.IsEmphasisMarkBelow = emphasis == "underDot";
                    break;
                case "strike": formatting.Toggles.Set(layer, WordToggleProperty.Strike, IsOn(property.Attribute(W + "val"))); break;
                case "dstrike": formatting.IsDoubleStrikethrough = IsOn(property.Attribute(W + "val")); break;   // not a toggle property
                case "vanish": formatting.Toggles.Set(layer, WordToggleProperty.Vanish, IsOn(property.Attribute(W + "val"))); break;
                case "webHidden": formatting.IsWebHidden = IsOn(property.Attribute(W + "val")); break;
                case "smallCaps": formatting.Toggles.Set(layer, WordToggleProperty.SmallCaps, IsOn(property.Attribute(W + "val"))); break;
                case "position" when layer == WordStyleLayer.DocumentDefaults: break;      // Word ignores it there (LibreOffice DomainMapper.cxx LN_EG_RPrBase_position: not under IsDocDefaultsImport)
                case "position": formatting.PositionHalfPoints = TwipsAttribute(property, "val") ?? formatting.PositionHalfPoints; break;
                case "outline": formatting.Toggles.Set(layer, WordToggleProperty.Outline, property.Name.Namespace != W || IsOn(property.Attribute(W + "val"))); break;
                case "shadow" when property.Name.Namespace == W:
                    formatting.Toggles.Set(layer, WordToggleProperty.Shadow, IsOn(property.Attribute(W + "val")));
                    if (!IsOn(property.Attribute(W + "val"))) formatting.TextEffectShadowCss = null;
                    break;
                // Word 2010 w14:shadow / w14:glow ([MS-DOCX] CT_Shadow, CT_Glow): drawn as text-shadow layers. LibreOffice keeps
                // both only in the character grab bag and draws neither (DomainMapper.cxx:3747-3748, TextEffectsHandler); Word is the reference.
                case "shadow": case "glow":
                    formatting.TextEffectShadowCss = TextEffectShadowCss(rPr, theme);
                    break;
                case "w" when property.Name.Namespace == W:
                    // w:w ST_TextScale (17.3.2.43): percent, 1..600; outside that LibreOffice reads 100 (DomainMapper.cxx:2495-2506)
                    string? scale = ((string?)property.Attribute(W + "val"))?.TrimEnd('%');
                    formatting.CharacterScalePercent = int.TryParse(scale, NumberStyles.Integer, CultureInfo.InvariantCulture, out int percent) && percent is >= 1 and <= 600 ? percent : 100;
                    break;
                case "emboss": formatting.Toggles.Set(layer, WordToggleProperty.Emboss, IsOn(property.Attribute(W + "val"))); break;
                case "imprint": formatting.Toggles.Set(layer, WordToggleProperty.Imprint, IsOn(property.Attribute(W + "val"))); break;
                case "bdr": formatting.BorderCss = DocxTableFormatting.BorderCss(property, theme); break;
                case "textFill":
                    ApplyTextFill(formatting, property, theme);
                    break;
                case "textOutline":
                    // Word 2010 text outline ([MS-DOCX] 2.5.26): w14:w = ST_LineWidth in EMU (12700 per pt; absent = no width);
                    // fill = noFill (no outline) / solidFill / gradFill (its first stop's colour).
                    long outlineEmu = long.TryParse(property.Attributes().FirstOrDefault(a => a.Name.LocalName == "w")?.Value, out long emu) ? emu : 0;
                    XElement? outlineFill = property.Elements().FirstOrDefault(e => e.Name.LocalName is "solidFill" or "gradFill" or "noFill");
                    formatting.TextOutlineWidthPt = outlineFill is null || outlineFill.Name.LocalName == "noFill" ? 0 : outlineEmu / 12700.0;
                    formatting.TextOutlineColorHex = outlineFill is null ? null : TextEffectColorHex(outlineFill, theme);
                    break;
                // Word 2010 OpenType typography ([MS-DOCX] 2.6.3 CT_Ligatures / CT_NumForm / CT_NumSpacing / CT_OnOff / CT_StylisticSets,
                // w14-namespaced val attributes): drawn by WordRunFormatting.OpenTypeCss. LibreOffice keeps all five only in the
                // character grab bag (DomainMapper.cxx:3753-3757, TextEffectsHandler.cxx:420-463, 726-751) and draws none of them.
                case "ligatures": formatting.Ligatures = AnyNamespaceValue(property); break;
                case "numForm": formatting.NumberForm = AnyNamespaceValue(property) is { } form && form is "lining" or "oldStyle" ? form : null; break;
                case "numSpacing": formatting.NumberSpacing = AnyNamespaceValue(property) is { } spacing && spacing is "proportional" or "tabular" ? spacing : null; break;
                case "cntxtAlts": formatting.IsContextualAlternates = IsOnValue(AnyNamespaceValue(property)); break;
                case "stylisticSets":
                    // CT_StyleSet: id = the set number (ssNN, 1..20 in OpenType), val = on / off (default on)
                    var sets = new List<string>();
                    foreach (XElement set in property.Elements().Where(e => e.Name.LocalName == "styleSet"))
                        if (int.TryParse(set.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int setId)
                            && setId is >= 1 and <= 20 && IsOnValue(AnyNamespaceValue(set)))
                            sets.Add("'ss" + setId.ToString("00", CultureInfo.InvariantCulture) + "' 1");
                    formatting.StylisticSetsCss = sets.Count == 0 ? null : string.Join(",", sets);
                    break;
                case "reflection": formatting.ReflectionCss = ReflectionCss(property); break;
                // w14:scene3d / w14:props3d (3-D text: camera, light rig, bevel, extrusion, contour, material): not drawn - see NOTES.md
                // "3-D text". Word 16 rasterises the whole run as a lit 3-D picture; with Word's own front camera the extrusion is
                // hidden behind the letters and the bevel only shades their face, so the plain letters in the run colour are the nearest CSS.
                case "caps": formatting.Toggles.Set(layer, WordToggleProperty.Caps, IsOn(property.Attribute(W + "val"))); break;
                case "spacing": formatting.CharacterSpacingTwips = TwipsAttribute(property, "val") ?? formatting.CharacterSpacingTwips; break;
                // a character style's counts for nothing: Word 16 draws and saves such a run as one without it (word-digits-in-hebrew-probe.ps1, ask-character-style-drawn);
                // LibreOffice reads none at all (DomainMapper.cxx LN_EG_RPrBase_rtl), it goes by the letters
                case "rtl" when layer == WordStyleLayer.CharacterStyle: break;
                case "rtl": formatting.IsRightToLeft = IsOn(property.Attribute(W + "val")); break;
                // w:cs (§17.3.2.7): use the complex-script properties for this run's text whatever its characters (Word 16: like w:rtl, without the direction).
                case "cs": formatting.IsComplexScript = IsOn(property.Attribute(W + "val")); break;
                case "vertAlign":
                    string? vertical = (string?)property.Attribute(W + "val");
                    formatting.IsSuperscript = vertical == "superscript";
                    formatting.IsSubscript = vertical == "subscript";
                    break;
                case "sz": formatting.FontSizeHalfPoints = TwipsAttribute(property, "val") ?? formatting.FontSizeHalfPoints; break;
                case "szCs": formatting.ComplexScriptFontSizeHalfPoints = TwipsAttribute(property, "val") ?? formatting.ComplexScriptFontSizeHalfPoints; break;
                case "color":
                    // themeColor (+ tint / shade) supersedes val when the theme resolves it (§17.3.2.6); val is Word's precomputed fallback.
                    formatting.ColorHex = DocxTheme.ResolveColorHex(property, "val", theme);
                    formatting.TextFillCss = null;   // a later layer's colour replaces an inherited w14 fill
                    break;
                case "highlight": formatting.HighlightCssColor = WordHtmlText.HighlightCss((string?)property.Attribute(W + "val")); break;
                case "shd":
                    formatting.ShadingHex = FillHex(property, theme);
                    break;
                case "lang": formatting.Language = (string?)property.Attribute(W + "val") ?? formatting.Language; break;   // §17.3.2.20: val = Latin text
                case "rFonts":
                    // The theme attribute wins over the explicit one (rFonts §17.3.2.26: "If the asciiTheme attribute is also
                    // specified, then this attribute shall be ignored"); a theme slot that resolves to nothing falls back to the explicit face.
                    formatting.FontName = theme?.FontFor((string?)property.Attribute(W + "asciiTheme")) ?? (string?)property.Attribute(W + "ascii")
                                       ?? theme?.FontFor((string?)property.Attribute(W + "hAnsiTheme")) ?? (string?)property.Attribute(W + "hAnsi")
                                       ?? ThemelessFont(property, theme, "asciiTheme", "hAnsiTheme") ?? formatting.FontName;
                    formatting.ComplexScriptFontName = theme?.FontFor((string?)property.Attribute(W + "cstheme")) ?? (string?)property.Attribute(W + "cs") ?? ThemelessFont(property, theme, "cstheme") ?? formatting.ComplexScriptFontName;
                    formatting.EastAsianFontName = theme?.FontFor((string?)property.Attribute(W + "eastAsiaTheme")) ?? (string?)property.Attribute(W + "eastAsia") ?? formatting.EastAsianFontName;
                    if ((string?)property.Attribute(W + "hint") is { } hint) formatting.IsEastAsianHint = hint == "eastAsia";   // ST_Hint: default / eastAsia / cs
                    break;
            }
        }
    }

    /// <summary>
    /// The font shown for a theme font in a file without a theme part: a plain serif, not the font the text would have without it. LibreOffice sets an empty name over the inherited one
    /// (sw/source/writerfilter/dmapper/DomainMapper.cxx lcl_attribute with DomainMapper_Impl.cxx getFontNameForTheme) and changes the name alone (editeng/source/items/textitem.cxx
    /// SvxFontItem::PutValue): the kind stays the default font's, a serif, and the font is looked for by its kind (vcl/source/font/PhysicalFontCollection.cxx FindFontFamily,
    /// PhysicalFontFamily.cxx CalcType). Null: the file has a theme, or names no theme font here.
    /// </summary>
    private static string? ThemelessFont(XElement fonts, DocxTheme? theme, params string[] attributes) =>
        theme is not { HasFonts: true } && attributes.Any(attribute => fonts.Attribute(W + attribute) is not null) ? "Times New Roman" : null;

    /// <summary>
    /// w:u (§17.3.2.40). The pattern (ST_Underline §17.18.99) → CSS: double; dotted / dottedHeavy → dotted; the dash
    /// family (dash, dashLong, dotDash, dotDotDash and their Heavy forms) → dashed (CSS has one dash pattern; LibreOffice
    /// keeps DASH / LONGDASH / DASHDOT / DASHDOTDOT apart — DomainMapper::handleUnderlineType); wave / wavyHeavy /
    /// wavyDouble → wavy (CSS has no double wave); thick and every *Heavy → a thicker line; words → single, but not
    /// under spaces ("no underline beneath any space character (breaking or non-breaking)"); none → off.
    /// A w:u without w:val leaves the pattern as inherited — LibreOffice only sets the underline from the val attribute,
    /// and Word 16 draws no line for a bare &lt;w:u/&gt; (PDF export check, 2026-10-28). color / themeColor (+ tint / shade)
    /// → text-decoration-color; themeColor supersedes color; "auto" = the text color.
    /// </summary>
    private static void ApplyUnderline(WordRunFormatting formatting, XElement underline, DocxTheme? theme)
    {
        if ((string?)underline.Attribute(W + "val") is { } pattern)
        {
            formatting.IsUnderlined = pattern != "none";
            formatting.IsUnderlineWordsOnly = pattern == "words";
            formatting.UnderlineStyleCss = pattern switch
            {
                "double" => "double",
                "dotted" or "dottedHeavy" => "dotted",
                "dash" or "dashedHeavy" or "dashLong" or "dashLongHeavy" or "dotDash" or "dashDotHeavy" or "dotDotDash" or "dashDotDotHeavy" => "dashed",
                "wave" or "wavyHeavy" or "wavyDouble" => "wavy",
                _ => null,                                        // single, words, thick
            };
            formatting.IsUnderlineThick = pattern is "thick" or "dottedHeavy" or "dashedHeavy" or "dashLongHeavy" or "dashDotHeavy" or "dashDotDotHeavy" or "wavyHeavy";
        }
        if (underline.Attribute(W + "color") is not null || underline.Attribute(W + "themeColor") is not null)
            formatting.UnderlineColorHex = DocxTheme.ResolveColorHex(underline, "color", theme);
    }

    /// <summary>A w:shd's fill as "RRGGBB" (themeFill + tint / shade first, then fill), or null for auto / clear / white.</summary>
    public static string? FillHex(XElement shading) => FillHex(shading, null);

    /// <summary>
    /// The color a w:shd paints (§17.3.5 / ST_Shd §17.18.78), as LibreOffice's CellColorHandler computes it: the pattern's
    /// share of the pattern color (w:color / themeColor; auto = black) mixed over the fill (w:fill / themeFill; auto = white):
    /// clear = fill only, solid = color only, pctN = N %, pct12 / pct37 / pct62 / pct87 = 12.5 / 37.5 / 62.5 / 87.5 %, stripes
    /// and crosses ≈ 33.3 %; per channel (color·p + fill·(1000 − p)) / 1000. nil = no shading. A result of white is no background.
    /// </summary>
    public static string? FillHex(XElement shading, DocxTheme? theme)
    {
        string pattern = (string?)shading.Attribute(W + "val") ?? "clear";
        if (pattern == "nil") return null;
        string? fill = DocxTheme.ResolveColorHex(shading, "fill", theme, "themeFill", "themeFillTint", "themeFillShade");
        int share = PatternShare(pattern);
        string? result;
        if (share == 0) result = fill;
        else
        {
            int foreground = HexToRgb(DocxTheme.ResolveColorHex(shading, "color", theme) ?? "000000");
            int background = HexToRgb(fill ?? "FFFFFF");
            int Mix(int shift) => (((foreground >> shift) & 0xFF) * share + ((background >> shift) & 0xFF) * (1000 - share)) / 1000;
            result = (Mix(16) << 16 | Mix(8) << 8 | Mix(0)).ToString("X6", CultureInfo.InvariantCulture);
        }
        return result is not null && !result.Equals("FFFFFF", StringComparison.OrdinalIgnoreCase) ? result : null;
    }

    /// <summary>ST_Shd → the pattern color's share in thousandths (LibreOffice CellColorHandler::getProperties nWW8BrushStyle).</summary>
    private static int PatternShare(string pattern) => pattern switch
    {
        "clear" => 0,
        "solid" => 1000,
        "pct12" => 125, "pct37" => 375, "pct62" => 625, "pct87" => 875,
        "horzStripe" or "vertStripe" or "reverseDiagStripe" or "diagStripe" or "horzCross" or "diagCross"
            or "thinHorzStripe" or "thinVertStripe" or "thinReverseDiagStripe" or "thinDiagStripe" or "thinHorzCross" or "thinDiagCross" => 333,
        _ when pattern.StartsWith("pct", StringComparison.Ordinal) && int.TryParse(pattern.Substring(3), NumberStyles.Integer, CultureInfo.InvariantCulture, out int percent) => percent * 10,
        _ => 0,
    };

    private static int HexToRgb(string hex) => int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int rgb) ? rgb : 0;

    /// <summary>"RRGGBB" of a w14 text-effect fill (solidFill, or a gradFill's first stop), theme colours and their
    /// lumMod/tint/shade/alpha transforms included. w14 writes the DrawingML colour elements with namespaced
    /// attributes (w14:val), so they are re-read as plain DrawingML colours.</summary>
    private static string? TextEffectColorHex(XElement fill, DocxTheme? theme)
    {
        XElement? colorParent = fill.Name.LocalName == "gradFill"
            ? fill.Descendants().FirstOrDefault(e => e.Name.LocalName == "gs")
            : fill;
        return colorParent is null ? null : DocxDrawingColor.Hex(WithoutAttributeNamespaces(colorParent), theme);
    }

    /// <summary>
    /// Word 2010 text fill ([MS-DOCX] CT_FillTextEffect: noFill / solidFill / gradFill, DrawingML colours with
    /// w14-namespaced attributes). An opaque solid fill is the run colour; a translucent one an rgba colour (LibreOffice
    /// imports the solid colour and its alpha as character transparency: DomainMapper.cxx:3716-3741, TextEffectsHandler.cxx:860-946);
    /// a gradient (which LibreOffice keeps only in the grab bag) is drawn as a CSS gradient clipped to the glyphs.
    /// </summary>
    private static void ApplyTextFill(WordRunFormatting formatting, XElement textFill, DocxTheme? theme)
    {
        XElement? fill = textFill.Elements().FirstOrDefault(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill");
        formatting.IsTextFillNone = fill?.Name.LocalName == "noFill";
        formatting.TextFillCss = null;
        if (fill is null || formatting.IsTextFillNone) return;
        XElement plain = W14AsDrawingML(fill);
        if (plain.Name.LocalName == "solidFill")
        {
            if (DocxDrawingColor.Resolve(plain, theme) is not { } color) return;
            formatting.ColorHex = color.Css.Substring(1);
            if (color.Opacity < 1) formatting.TextFillCss = "color:" + Rgba(color) + ";";
            return;
        }
        var stops = new List<(double position, DocxResolvedColor color)>();
        foreach (XElement stop in plain.Element("gsLst")?.Elements("gs") ?? [])
            if (DocxDrawingColor.Resolve(stop, theme) is { } stopColor)
                stops.Add((Math.Max(0, Math.Min(1, (LongAttribute(stop, "pos") ?? 0) / 100000.0)), stopColor));
        if (stops.Count == 0) return;
        stops.Sort((a, b) => a.position.CompareTo(b.position));
        formatting.ColorHex = stops[0].color.Css.Substring(1);   // what shows where background-clip:text is not drawn
        string stopList = string.Join(",", stops.Select(s => Rgba(s.color) + " " + (s.position * 100).ToString("0.##", CultureInfo.InvariantCulture) + "%"));
        string gradient;
        if (plain.Element("path") is { } path)
        {
            // a path gradient: stop 0 at the centre of fillToRect (as for shapes: DocxShapeReader, oox fillproperties.cxx:530-536)
            XElement? rect = path.Element("fillToRect");
            double centerX = Math.Max(0, Math.Min(100, (100000.0 + (LongAttribute(rect, "l") ?? 0) - (LongAttribute(rect, "r") ?? 0)) / 2 / 1000));
            double centerY = Math.Max(0, Math.Min(100, (100000.0 + (LongAttribute(rect, "t") ?? 0) - (LongAttribute(rect, "b") ?? 0)) / 2 / 1000));
            string shape = (string?)path.Attribute("path") == "circle" ? "circle" : "ellipse";
            gradient = "radial-gradient(" + shape + " farthest-corner at " + centerX.ToString("0.##", CultureInfo.InvariantCulture) + "% "
                       + centerY.ToString("0.##", CultureInfo.InvariantCulture) + "%," + stopList + ")";
        }
        else
        {
            // a:lin ang: 60000ths of a degree clockwise from left-to-right; CSS 0deg points up, 90deg left-to-right
            double angle = (LongAttribute(plain.Element("lin"), "ang") ?? 0) / 60000.0 + 90;
            gradient = "linear-gradient(" + angle.ToString("0.##", CultureInfo.InvariantCulture) + "deg," + stopList + ")";
        }
        // a second, empty layer clipped to the border box: background-color (a highlight or shading) is clipped by the LAST
        // layer, so it stays behind the letters instead of being cut to their shape
        formatting.TextFillCss = "background-image:" + gradient + ",none;-webkit-background-clip:text,border-box;background-clip:text,border-box;color:transparent;";
    }

    /// <summary>
    /// w14:shadow and w14:glow of <paramref name="rPr"/> as CSS text-shadow layers ([MS-DOCX] CT_Shadow: blurRad, dist in EMU,
    /// dir in 60000ths of a degree clockwise from the x axis, a DrawingML colour with its alpha; CT_Glow: rad + colour). The
    /// glow is listed first (drawn on top of the shadow). The shadow's sx / sy / kx / ky (scale and skew) have no text-shadow
    /// form and are not drawn. Null when neither is set.
    /// </summary>
    private static string? TextEffectShadowCss(XElement rPr, DocxTheme? theme)
    {
        var glow = new List<string>();
        var shadow = new List<string>();
        foreach (XElement effect in rPr.Elements())
        {
            if (effect.Name.Namespace == W || effect.Name.LocalName is not ("shadow" or "glow")) continue;
            XElement plain = W14AsDrawingML(effect);
            string colorCss = DocxDrawingColor.Resolve(plain, theme) is { } color ? Rgba(color) : "rgba(0,0,0,0.4)";
            if (effect.Name.LocalName == "glow")
            {
                double radius = (LongAttribute(plain, "rad") ?? 0) / 12700.0;
                if (radius <= 0) continue;
                // a glow is solid near the glyph and fades out to rad: two blurred copies, the narrow one for the solid part
                glow.Add("0 0 " + Points(radius / 2) + " " + colorCss);
                glow.Add("0 0 " + Points(radius) + " " + colorCss);
            }
            else
            {
                double distance = (LongAttribute(plain, "dist") ?? 0) / 12700.0, blurRadius = (LongAttribute(plain, "blurRad") ?? 0) / 12700.0;
                double radians = (LongAttribute(plain, "dir") ?? 0) / 60000.0 * Math.PI / 180;
                shadow.Add(Points(distance * Math.Cos(radians)) + " " + Points(distance * Math.Sin(radians)) + " " + Points(blurRadius) + " " + colorCss);
            }
        }
        glow.AddRange(shadow);
        return glow.Count == 0 ? null : string.Join(",", glow);
    }

    private static string Points(double value) => Math.Abs(value) < 0.005 ? "0" : value.ToString("0.##", CultureInfo.InvariantCulture) + "pt";

    private static string Rgba(DocxResolvedColor color)
    {
        if (color.Opacity >= 1) return color.Css;
        int rgb = HexToRgb(color.Css.Substring(1));
        return "rgba(" + (rgb >> 16) + "," + ((rgb >> 8) & 0xFF) + "," + (rgb & 0xFF) + "," + Math.Max(0, color.Opacity).ToString("0.###", CultureInfo.InvariantCulture) + ")";
    }

    private static long? LongAttribute(XElement? element, string name)
        => long.TryParse((string?)element?.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out long value) ? value : null;

    /// <summary>
    /// A w14 effect element re-read as plain DrawingML: namespace-free attributes, and w14:alpha turned into DrawingML's
    /// a:alpha. w14:alpha is the TRANSPARENCY (Word's "Transparency 60%" writes 60000), the opposite of a:alpha's opacity:
    /// LibreOffice imports it as character transparency (DomainMapper.cxx:3733-3737, TextEffectsHandler.cxx:943-946) and
    /// writes CharTransparence back as w14:alpha (docxattributeoutput.cxx:3825-3828).
    /// </summary>
    private static XElement W14AsDrawingML(XElement element)
    {
        XElement plain = WithoutAttributeNamespaces(element);
        foreach (XElement alpha in plain.DescendantsAndSelf("alpha"))
            if (long.TryParse((string?)alpha.Attribute("val"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long transparency))
                alpha.SetAttributeValue("val", (100000 - Math.Max(0, Math.Min(100000, transparency))).ToString(CultureInfo.InvariantCulture));
        return plain;
    }

    private static XElement WithoutAttributeNamespaces(XElement element) =>
        new(element.Name.LocalName,
            element.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => new XAttribute(a.Name.LocalName, a.Value)),
            element.Elements().Select(WithoutAttributeNamespaces));

    /// <summary>The val attribute of a w14 element, whatever its namespace prefix.</summary>
    private static string? AnyNamespaceValue(XElement element) => element.Attributes().FirstOrDefault(a => a.Name.LocalName == "val")?.Value;

    /// <summary>An ST_OnOff value: missing = on.</summary>
    private static bool IsOnValue(string? value) => value is null || Docx.DocxOnOff.IsOn(value);

    /// <summary>
    /// w14:reflection ([MS-DOCX] CT_Reflection, DrawingML's a:reflection: stA / endA opacity and stPos / endPos position of the
    /// fade, in 1000ths of a percent of the reflected text's height; dist in EMU; dir the offset direction in 60000ths of a
    /// degree) as a -webkit-box-reflect value: a mirror image below the text (above for dir 270 degrees), its fade a mask that
    /// starts at the baseline. Word 16 draws the reflection per line, mirrored at the baseline, as tall as the text above it
    /// (XPS output, 2026-11-16). blurRad, sx / sy / kx / ky (Word's presets keep sx 100 %, sy -100 %, no skew) and fadeDir
    /// are not drawn. LibreOffice keeps w14:reflection only in the grab bag (DomainMapper.cxx:3749, TextEffectsHandler.cxx:566-612).
    /// </summary>
    private static string ReflectionCss(XElement reflection)
    {
        double Value(string name, double fallback)
            => double.TryParse(reflection.Attributes().FirstOrDefault(a => a.Name.LocalName == name)?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) ? v : fallback;
        static string Number(double value) => value.ToString("0.###", CultureInfo.InvariantCulture);
        double startOpacity = Math.Max(0, Math.Min(1, Value("stA", 100000) / 100000)), endOpacity = Math.Max(0, Math.Min(1, Value("endA", 0) / 100000));
        double startPosition = Math.Max(0, Math.Min(100, Value("stPos", 0) / 1000)), endPosition = Math.Max(0, Math.Min(100, Value("endPos", 100000) / 1000));
        double distance = Value("dist", 0) / 12700;
        double direction = ((Value("dir", 5400000) / 60000) % 360 + 360) % 360;
        string side = direction is > 180 and < 360 ? "above" : "below";
        // the mask is laid over the text before it is mirrored: its bottom edge (the baseline) is the side next to the text
        return side + " " + (Math.Abs(distance) < 0.005 ? "0" : Number(distance) + "pt") + " linear-gradient(to " + (side == "below" ? "top" : "bottom")
               + ",rgba(0,0,0," + Number(startOpacity) + ") " + Number(startPosition) + "%,rgba(0,0,0," + Number(endOpacity) + ") " + Number(endPosition) + "%)";
    }

    public static bool IsOn(XAttribute? value)
    {
        string? text = (string?)value;
        return text is null || Docx.DocxOnOff.IsOn(text);
    }

    public static int? TwipsAttribute(XElement? element, string attributeName)
    {
        string? text = (string?)element?.Attribute(W + attributeName);
        return text is not null && int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;
    }
}

/// <summary>A paragraph's pagination properties (<see cref="DocxStyleCascade.ResolvePagination"/>); None = Word's defaults (widow control on).</summary>
[Flags]
public enum DocxParagraphPagination : byte
{
    None = 0,
    KeepNext = 1,
    KeepLines = 2,
    PageBreakBefore = 4,
    WidowControlOff = 8,
}
