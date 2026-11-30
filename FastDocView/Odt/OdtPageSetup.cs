using System.Xml;

namespace FastDocView.Odt;

/// <summary>
/// The page layout of each master page of an OpenDocument text: style:master-page (style:page-layout-name) ->
/// style:page-layout -> style:page-layout-properties (fo:page-width / fo:page-height, the fo:margin-* sides - LibreOffice writes
/// its loext:margin-gutter inside them -, style:columns, style:writing-mode) and style:header-style / style:footer-style
/// (style:header-footer-properties fo:min-height). Read from styles.xml (or a flat .fodt's head, stopping at office:body) with
/// XmlReader: page layouts and master pages only. A paragraph or table whose style names a master page (style:master-page-name)
/// starts a section with that page's layout; the text before the first such block uses the default master page "Standard"
/// (LibreOffice's default page style), or the first master page.
/// </summary>
public sealed class OdtPageSetup
{
    private const string StyleNamespace = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
    private const string FoNamespace = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
    private const string SvgNamespace = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
    private const string OfficeNamespace = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    private const string LibreOfficeNamespace = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";

    private readonly Dictionary<string, WordDocumentSection> _masterPageLayouts = new(StringComparer.Ordinal);

    /// <summary>
    /// What the file does not say takes Word's default (the rule when Word and LibreOffice differ): Letter (8.5 x 11 in) with
    /// 1 in margins on every side and one column (<see cref="WordDocumentPageSetup"/>). LibreOffice is cited only for how the
    /// attributes are read; its own default page style (A4 / 2 cm in a metric locale, docdesc.cxx:68-113) is not followed.
    /// </summary>
    public WordDocumentSection DefaultLayout { get; private set; } = WordDocumentPageSetup.DefaultSections[0] with { Start = WordDocumentSectionStart.NextPage };

    public static OdtPageSetup Empty { get; } = new();

    /// <summary>
    /// The layout of a master page's page layout as a section starting a new page (its FirstBlockIndex is 0, to be set by the
    /// caller), or null when the master page is not known.
    /// </summary>
    public WordDocumentSection? LayoutOfMasterPage(string? masterPageName)
        => masterPageName is not null && _masterPageLayouts.TryGetValue(masterPageName, out WordDocumentSection layout) ? layout : null;

    public static OdtPageSetup Read(Stream xml)
    {
        var collector = new Collector();
        try
        {
            using XmlReader reader = WordDocumentXml.CreateReader(xml, tolerateUndeclaredPrefixes: true);
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element) continue;
                if (reader.LocalName == "body" && reader.NamespaceURI == OfficeNamespace) break;      // .fodt: the text follows
                collector.Visit(reader);
            }
        }
        catch (XmlException) { }          // malformed: keep what was read
        return collector.Finish();
    }

    /// <summary>One style:page-layout as read (null = the attribute was absent).</summary>
    private sealed class PageLayoutValues
    {
        public int? PageWidth, PageHeight, MarginLeft, MarginRight, MarginTop, MarginBottom, Margin;
        public int ColumnCount = 1, ColumnGap = -1;
        public int FirstColumnEndIndent = -1, SecondColumnStartIndent = -1, ColumnElements;
        public bool HasColumnSeparator, IsRightToLeft;
        public int HeaderHeight, FooterHeight;
    }

    /// <summary>
    /// Collects page layouts and master pages from the elements of a styles pass it is shown (each start element, in
    /// document order) - lets the styles.xml pass that reads the named styles take the page setup in the same pass.
    /// </summary>
    internal sealed class Collector
    {
        private readonly Dictionary<string, PageLayoutValues> _layouts = new(StringComparer.Ordinal);
        private readonly List<(string master, string layout, bool hasHeader, bool hasFooter, bool hasFirst)> _masterLayouts = new();
        private PageLayoutValues? _currentLayout;
        private int _currentLayoutDepth = -1;
        private bool _isInHeaderStyle, _isInFooterStyle;
        private int _currentMaster = -1, _currentMasterDepth = -1;

        /// <summary>The reader is on a start element; its attributes are read, the reader is not moved.</summary>
        public void Visit(XmlReader reader)
        {
            int depth = reader.Depth;
            if (_currentLayout is not null && depth <= _currentLayoutDepth) _currentLayout = null;
            if (_currentMaster >= 0 && depth <= _currentMasterDepth) _currentMaster = -1;
            if (_currentMaster >= 0 && depth == _currentMasterDepth + 1)
            {
                // the master page's header / footer children (ODF 1.3 part 3 16.10-16.13): their presence switches the header on;
                // style:display is not read by LibreOffice (XMLTextHeaderFooterContext.cxx:49), so it is not here either;
                // style:header-first / loext:header-first (XMLTextMasterPageContext.cxx:224-231) give the first page its own
                var master = _masterLayouts[_currentMaster];
                bool isStyle = reader.NamespaceURI == StyleNamespace, isLibreOffice = reader.NamespaceURI == LibreOfficeNamespace;
                if (isStyle && reader.LocalName == "header") master.hasHeader = true;
                else if (isStyle && reader.LocalName == "footer") master.hasFooter = true;
                else if ((isStyle || isLibreOffice) && reader.LocalName is "header-first" or "footer-first") master.hasFirst = true;
                _masterLayouts[_currentMaster] = master;
                return;
            }
            if (reader.NamespaceURI != StyleNamespace) return;
            switch (reader.LocalName)
            {
                case "page-layout":
                    _currentLayout = null;
                    _isInHeaderStyle = _isInFooterStyle = false;
                    if (reader.GetAttribute("name", StyleNamespace) is { } name) _layouts[name] = _currentLayout = new PageLayoutValues();
                    _currentLayoutDepth = depth;
                    break;
                case "page-layout-properties" when _currentLayout is { } layout && depth == _currentLayoutDepth + 1:
                {
                    layout.PageWidth = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("page-width", FoNamespace));
                    layout.PageHeight = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("page-height", FoNamespace));
                    layout.Margin = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("margin", FoNamespace));
                    layout.MarginLeft = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("margin-left", FoNamespace));
                    layout.MarginRight = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("margin-right", FoNamespace));
                    layout.MarginTop = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("margin-top", FoNamespace));
                    layout.MarginBottom = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("margin-bottom", FoNamespace));
                    // style:writing-mode (PageMasterStyleMap.cxx:102): rl-tb / rl lay the page right to left
                    layout.IsRightToLeft = reader.GetAttribute("writing-mode", StyleNamespace) is "rl-tb" or "rl";
                    break;
                }
                case "columns" when _currentLayout is { } layout && depth == _currentLayoutDepth + 2:
                    ReadColumns(reader, out layout.ColumnCount, out layout.ColumnGap);
                    break;
                case "column" when _currentLayout is { } layout && depth == _currentLayoutDepth + 3:
                    ReadColumnIndents(reader, layout.ColumnElements++, ref layout.FirstColumnEndIndent, ref layout.SecondColumnStartIndent);
                    break;
                case "column-sep" when _currentLayout is { } layout && depth == _currentLayoutDepth + 3:
                    layout.HasColumnSeparator = IsSeparatorDrawn(reader);
                    break;
                case "header-style" when _currentLayout is not null && depth == _currentLayoutDepth + 1:
                    _isInHeaderStyle = true; _isInFooterStyle = false;
                    break;
                case "footer-style" when _currentLayout is not null && depth == _currentLayoutDepth + 1:
                    _isInFooterStyle = true; _isInHeaderStyle = false;
                    break;
                case "header-footer-properties" when _currentLayout is { } layout && depth == _currentLayoutDepth + 2:
                {
                    // fo:min-height (or svg:height, a fixed height) is LibreOffice's HeaderHeight / FooterHeight directly
                    // (PageMasterStyleMap.cxx:167-168): the header frame's height, the spacing to the body (fo:margin-bottom,
                    // :173) included - the layout takes the spacing out of that height (hffrm.cxx:114-123 FormatPrt)
                    int height = Math.Max(0, WordDocumentPageSetup.ParseTwips(reader.GetAttribute("height", SvgNamespace))
                                             ?? WordDocumentPageSetup.ParseTwips(reader.GetAttribute("min-height", FoNamespace)) ?? 0);
                    if (_isInHeaderStyle) layout.HeaderHeight = height;
                    else if (_isInFooterStyle) layout.FooterHeight = height;
                    break;
                }
                case "master-page":
                    if (reader.GetAttribute("name", StyleNamespace) is { } master && reader.GetAttribute("page-layout-name", StyleNamespace) is { } layoutName)
                    {
                        _masterLayouts.Add((master, layoutName, false, false, false));
                        _currentMaster = _masterLayouts.Count - 1;
                        _currentMasterDepth = depth;
                    }
                    break;
            }
        }

        public OdtPageSetup Finish()
        {
            var setup = new OdtPageSetup();
            foreach ((string master, string layoutName, bool hasHeader, bool hasFooter, bool hasFirst) in _masterLayouts)
                if (_layouts.TryGetValue(layoutName, out PageLayoutValues? layout) && !setup._masterPageLayouts.ContainsKey(master))
                    setup._masterPageLayouts[master] = Layout(layout, hasHeader, hasFooter, hasFirst);
            string? defaultMaster = setup.LayoutOfMasterPage("Standard") is not null ? "Standard" : _masterLayouts.Count > 0 ? _masterLayouts[0].master : null;
            if (setup.LayoutOfMasterPage(defaultMaster) is { } layout0) setup.DefaultLayout = layout0;
            return setup;
        }

        private static WordDocumentSection Layout(PageLayoutValues layout, bool hasHeader, bool hasFooter, bool hasFirst)
        {
            // loext:margin-gutter is already inside fo:margin-left (or fo:margin-right with a right-to-left gutter,
            // fo:margin-top with GutterAtTop): LibreOffice writes the margin with the gutter and subtracts it on import
            // (xmloff PageMasterImportPropMapper.cxx:412-452), so the text width and the column start are the
            // margins as written, wherever the gutter is.
            // Missing values take Word's defaults (the rule when Word and LibreOffice differ): Letter, 1 in margins.
            const int WordMargin = WordDocumentPageSetup.DefaultMarginTwips;
            int left = layout.MarginLeft ?? layout.Margin ?? WordMargin, right = layout.MarginRight ?? layout.Margin ?? WordMargin;
            int pageWidth = layout.PageWidth is > 0 and <= 31680 * 2 ? layout.PageWidth.Value : WordDocumentPageSetup.LetterPageWidthTwips;
            // fo:page-width / fo:page-height are the size as laid out: style:print-orientation is a flag of its own (IsLandscape,
            // PageMasterStyleMap.cxx:48-53; Writer keeps it in SID_ATTR_PAGE, unomap1.cxx:554, apart from the size), so a
            // landscape page already stores its turned size
            int pageHeight = layout.PageHeight is > 0 and <= 31680 * 2 ? layout.PageHeight.Value : WordDocumentPageSetup.LetterPageHeightTwips;
            int top = WordDocumentPageSetup.VerticalMargin(layout.MarginTop ?? layout.Margin ?? WordMargin);
            int bottom = WordDocumentPageSetup.VerticalMargin(layout.MarginBottom ?? layout.Margin ?? WordMargin);
            // With a header the page's fo:margin-top is the paper's top to the header, and the body starts below the header's
            // frame (its height includes the spacing to the body): the Word model's header distance and top margin. LibreOffice's
            // Word import is the inverse (writerfilter PropertyMap.cxx:1153-1159: page top margin = w:header, header height =
            // w:top - w:header). The same at the bottom with a footer.
            int headerDistance = -1, footerDistance = -1;
            if (hasHeader && top >= 0) { headerDistance = top; top = WordDocumentPageSetup.VerticalMargin(top + layout.HeaderHeight); }
            if (hasFooter && bottom >= 0) { footerDistance = bottom; bottom = WordDocumentPageSetup.VerticalMargin(bottom + layout.FooterHeight); }
            int columnCount = Math.Max(1, layout.ColumnCount);
            int gap = columnCount > 1 ? ColumnGap(layout.ColumnGap, layout.FirstColumnEndIndent, layout.SecondColumnStartIndent) : -1;
            return new WordDocumentSection(0, WordDocumentPageSetup.TextWidth(layout.PageWidth ?? WordDocumentPageSetup.LetterPageWidthTwips, left, right, 0), WordDocumentPageSetup.ColumnLeft(left, 0), top, bottom,
                pageWidth, pageHeight, columnCount, gap, columnCount > 1 && layout.HasColumnSeparator, WordDocumentSectionStart.NextPage,
                layout.IsRightToLeft, hasFirst, IsColumnBalanceOff: columnCount > 1, headerDistance, footerDistance);
            // IsColumnBalanceOff: Writer balances only a section's columns (RES_COLUMNBALANCE is a section attribute, read for
            // section frames only: sectfrm.cxx:1538, 2349, 2486; txtprmap.cxx:1014 is the section map); page columns fill in turn
        }
    }

    /// <summary>
    /// style:columns (ODF 1.3 part 3 17.12): fo:column-count (0 = one column) and fo:column-gap, as LibreOffice reads them
    /// (XMLTextColumnsContext.cxx:211-221, 265-268). The gap is -1 when absent (taken from the style:column indents then).
    /// </summary>
    internal static void ReadColumns(XmlReader reader, out int count, out int gap)
    {
        count = int.TryParse(reader.GetAttribute("column-count", FoNamespace), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int parsed)
                && parsed is > 0 and <= short.MaxValue ? parsed : 1;
        gap = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("column-gap", FoNamespace)) is >= 0 and var value ? value : -1;
    }

    /// <summary>A style:column's fo:end-indent (the first column) / fo:start-indent (the second): the space between them without a fo:column-gap.</summary>
    internal static void ReadColumnIndents(XmlReader reader, int ordinal, ref int firstEndIndent, ref int secondStartIndent)
    {
        if (ordinal == 0) firstEndIndent = Math.Max(0, WordDocumentPageSetup.ParseTwips(reader.GetAttribute("end-indent", FoNamespace)) ?? 0);
        else if (ordinal == 1) secondStartIndent = Math.Max(0, WordDocumentPageSetup.ParseTwips(reader.GetAttribute("start-indent", FoNamespace)) ?? 0);
    }

    /// <summary>The space between columns: fo:column-gap, else the first column's end indent plus the second's start indent; -1 = not known.</summary>
    internal static int ColumnGap(int gap, int firstEndIndent, int secondStartIndent)
        => gap >= 0 ? gap : firstEndIndent >= 0 && secondStartIndent >= 0 ? firstEndIndent + secondStartIndent : -1;

    /// <summary>
    /// style:column-sep (17.14): its presence switches the separator on (XMLTextColumnsContext.cxx:328), a style:style of "none"
    /// draws no line (the line style 0, :45-47).
    /// </summary>
    internal static bool IsSeparatorDrawn(XmlReader reader) => reader.GetAttribute("style", StyleNamespace) != "none";
}
