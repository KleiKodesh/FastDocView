using System.Xml;

namespace FastDocView.Odt;

/// <summary>
/// The page layout of each master page of an OpenDocument text: style:master-page (style:page-layout-name) ->
/// style:page-layout -> style:page-layout-properties (fo:page-width / fo:page-height, the fo:margin-* sides - LibreOffice writes
/// its loext:margin-gutter inside them -, style:columns, style:writing-mode, style:num-format) and style:header-style /
/// style:footer-style (style:header-footer-properties fo:min-height), with the master page's header / footer stories (ids
/// numbered as <see cref="OdtHeaderFooterStories"/> reads them back; their content is not built here). Read from styles.xml
/// (or a flat .fodt's head, stopping at office:body) with XmlReader: page layouts and master pages only. A paragraph or table whose style names a master page (style:master-page-name)
/// starts a section with that page's layout; the text before the first such block uses the default master page "Standard"
/// (LibreOffice's default page style), or the first master page.
/// </summary>
public sealed class OdtPageSetup
{
    private const string StyleNamespace = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
    private const string FoNamespace = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
    private const string SvgNamespace = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
    private const string OfficeNamespace = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";

    private readonly Dictionary<string, WordDocumentSection> _masterPageLayouts = new(StringComparer.Ordinal);

    /// <summary>
    /// What the file does not say takes Word's default (the rule when Word and LibreOffice differ): Letter (8.5 x 11 in) with
    /// 1 in margins on every side and one column (<see cref="WordDocumentPageSetup"/>). LibreOffice is cited only for how the
    /// attributes are read; its own default page style (A4 / 2 cm in a metric locale, docdesc.cxx:68-113) is not followed.
    /// </summary>
    public WordDocumentSection DefaultLayout { get; private set; } = WordDocumentPageSetup.DefaultSections[0] with { Start = WordDocumentSectionStart.NextPage };

    public static OdtPageSetup Empty { get; } = new();

    /// <summary>
    /// The default master page's page layout has style:page-usage="mirrored" (ODF 1.3 part 3 19.505: left pages mirror right
    /// pages): even pages swap the left and right margins, Word's mirrored margins (LibreOffice saves w:mirrorMargins so -
    /// test-data/paged-sides/mirror-margins-v1.docx - and xmloff PageMasterImportContext reads it as PageStyleLayout_MIRRORED).
    /// </summary>
    public bool IsDefaultMirrored { get; private set; }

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
        public string? NumberFormat, NumberLetterSync;
        public bool IsMirrored;
        public string? Border, BorderTop, BorderLeft, BorderBottom, BorderRight, BorderLineWidth, BorderLineWidthTop, BorderLineWidthLeft, BorderLineWidthBottom, BorderLineWidthRight;
        public int? Padding, PaddingTop, PaddingLeft, PaddingBottom, PaddingRight;
    }

    /// <summary>One header / footer element of a master page as read: its story id, style:display="false", child elements.</summary>
    private struct StoryValues
    {
        public int Id;
        public bool IsHidden, HasContent;
    }

    /// <summary>One style:master-page as read: its names and its header / footer elements by kind (the first of each).</summary>
    private sealed class MasterPageValues(string? name, string? layoutName)
    {
        public readonly string? Name = name, LayoutName = layoutName;
        public readonly StoryValues[] Stories = new StoryValues[OdtHeaderFooterStories.KindCount];
    }

    /// <summary>
    /// Collects page layouts and master pages from the elements of a styles pass it is shown (each start element, in
    /// document order) - lets the styles.xml pass that reads the named styles take the page setup in the same pass.
    /// </summary>
    internal sealed class Collector
    {
        private readonly Dictionary<string, PageLayoutValues> _layouts = new(StringComparer.Ordinal);
        private readonly List<MasterPageValues> _masterPages = new();
        private PageLayoutValues? _currentLayout;
        private int _currentLayoutDepth = -1;
        private bool _isInHeaderStyle, _isInFooterStyle;
        private int _currentMaster = -1, _currentMasterDepth = -1;
        private int _currentStoryKind = -1, _currentStoryDepth = -1;
        private int _storyCount;                       // header / footer elements of every master page so far (the story ids)

        /// <summary>The reader is on a start element; its attributes are read, the reader is not moved.</summary>
        public void Visit(XmlReader reader)
        {
            int depth = reader.Depth;
            if (_currentLayout is not null && depth <= _currentLayoutDepth) _currentLayout = null;
            if (_currentStoryKind >= 0 && depth <= _currentStoryDepth) _currentStoryKind = -1;
            if (_currentMaster >= 0 && depth <= _currentMasterDepth) _currentMaster = -1;
            if (_currentStoryKind >= 0)
            {
                // an element inside a header / footer: it has content (LibreOffice switches an empty one off:
                // XMLTextHeaderFooterContext.cxx:182-187, no child context created)
                if (depth == _currentStoryDepth + 1) _masterPages[_currentMaster].Stories[_currentStoryKind].HasContent = true;
                return;
            }
            if (_currentMaster >= 0 && depth == _currentMasterDepth + 1)
            {
                // the master page's header / footer children (ODF 1.3 part 3 16.10-16.13; header-first / footer-first, and LibreOffice's
                // loext:header-first before ODF 1.3: XMLTextMasterPageContext.cxx:224-231). Every one is a story, numbered in document
                // order over all master pages (OdtHeaderFooterStories reads them back the same way). LibreOffice takes the first
                // style:header / style:footer only, and a -left / -first one only after its style:header / style:footer (:202-233).
                if (OdtHeaderFooterStories.KindOf(reader.NamespaceURI, reader.LocalName) is not { } kind) return;
                int id = ++_storyCount;
                MasterPageValues master = _masterPages[_currentMaster];
                int defaultKind = OdtHeaderFooterStories.IsFooter(kind) ? (int)OdtHeaderFooterKind.Footer : (int)OdtHeaderFooterKind.Header;
                bool isTaken = master.Stories[(int)kind].Id != 0 || ((int)kind != defaultKind && master.Stories[defaultKind].Id == 0);
                if (isTaken) return;
                master.Stories[(int)kind] = new StoryValues { Id = id, IsHidden = reader.GetAttribute("display", StyleNamespace) == "false" };
                _currentStoryKind = (int)kind;
                _currentStoryDepth = depth;
                return;
            }
            if (reader.NamespaceURI != StyleNamespace) return;
            switch (reader.LocalName)
            {
                case "page-layout":
                    _currentLayout = null;
                    _isInHeaderStyle = _isInFooterStyle = false;
                    if (reader.GetAttribute("name", StyleNamespace) is { } name)
                        _layouts[name] = _currentLayout = new PageLayoutValues { IsMirrored = reader.GetAttribute("page-usage", StyleNamespace) == "mirrored" };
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
                    // style:num-format / style:num-letter-sync: the page numbers' format (PageMasterStyleMap.cxx:50-51, NumberingType)
                    layout.NumberFormat = reader.GetAttribute("num-format", StyleNamespace);
                    layout.NumberLetterSync = reader.GetAttribute("num-letter-sync", StyleNamespace);
                    // the page border (PageMasterStyleMap.cxx fo:border*, fo:padding*, style:border-line-width*)
                    layout.Border = reader.GetAttribute("border", FoNamespace);
                    layout.BorderTop = reader.GetAttribute("border-top", FoNamespace);
                    layout.BorderLeft = reader.GetAttribute("border-left", FoNamespace);
                    layout.BorderBottom = reader.GetAttribute("border-bottom", FoNamespace);
                    layout.BorderRight = reader.GetAttribute("border-right", FoNamespace);
                    layout.BorderLineWidth = reader.GetAttribute("border-line-width", StyleNamespace);
                    layout.BorderLineWidthTop = reader.GetAttribute("border-line-width-top", StyleNamespace);
                    layout.BorderLineWidthLeft = reader.GetAttribute("border-line-width-left", StyleNamespace);
                    layout.BorderLineWidthBottom = reader.GetAttribute("border-line-width-bottom", StyleNamespace);
                    layout.BorderLineWidthRight = reader.GetAttribute("border-line-width-right", StyleNamespace);
                    layout.Padding = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("padding", FoNamespace));
                    layout.PaddingTop = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("padding-top", FoNamespace));
                    layout.PaddingLeft = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("padding-left", FoNamespace));
                    layout.PaddingBottom = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("padding-bottom", FoNamespace));
                    layout.PaddingRight = WordDocumentPageSetup.ParseTwips(reader.GetAttribute("padding-right", FoNamespace));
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
                    // every master page is followed (its header / footer elements count as stories); one without a page layout
                    // name gives no section layout (the default page's is used)
                    _masterPages.Add(new MasterPageValues(reader.GetAttribute("name", StyleNamespace), reader.GetAttribute("page-layout-name", StyleNamespace)));
                    _currentMaster = _masterPages.Count - 1;
                    _currentMasterDepth = depth;
                    break;
            }
        }

        public OdtPageSetup Finish()
        {
            var setup = new OdtPageSetup();
            foreach (MasterPageValues master in _masterPages)
                if (master.Name is { } name && master.LayoutName is { } layoutName && _layouts.TryGetValue(layoutName, out PageLayoutValues? layout) && !setup._masterPageLayouts.ContainsKey(name))
                    setup._masterPageLayouts[name] = Layout(layout, HeadersOf(master));
            string? defaultMaster = setup.LayoutOfMasterPage("Standard") is not null ? "Standard"
                                    : _masterPages.FirstOrDefault(master => master.Name is not null && master.LayoutName is not null)?.Name;
            if (setup.LayoutOfMasterPage(defaultMaster) is { } layout0) setup.DefaultLayout = layout0;
            setup.IsDefaultMirrored = _masterPages.FirstOrDefault(master => master.Name == defaultMaster)?.LayoutName is { } defaultLayout
                                      && _layouts.TryGetValue(defaultLayout, out PageLayoutValues? values) && values.IsMirrored;
            return setup;
        }

        /// <summary>
        /// A master page's stories as the section's set. A header is on when its style:header has content (an empty one is
        /// switched off: XMLTextHeaderFooterContext.cxx:182-187; style:display is not read on import, :49). Even pages use
        /// style:header-left (LibreOffice stops sharing the content with it, :58-68), the first page style:header-first
        /// (FirstIsShared off, :70-82); without one they share the header. A -left / -first one with style:display="false" is the
        /// content LibreOffice keeps while the header is shared (XMLTextMasterPageExport.cxx:157-178 writes display="false" exactly
        /// then): shared. ODF has no link to the previous section: a master page defines all of its stories.
        /// </summary>
        private static (WordDocumentHeaderFooterSet headers, bool hasFirst) HeadersOf(MasterPageValues master)
        {
            StoryValues[] stories = master.Stories;
            int Default(OdtHeaderFooterKind kind) => stories[(int)kind] is { Id: > 0, HasContent: true } story ? story.Id : 0;
            int Shared(int defaultId, OdtHeaderFooterKind kind) => defaultId != 0 && stories[(int)kind] is { Id: > 0, IsHidden: false } story ? story.Id : defaultId;
            int header = Default(OdtHeaderFooterKind.Header), footer = Default(OdtHeaderFooterKind.Footer);
            var headers = new WordDocumentHeaderFooterSet(header, Shared(header, OdtHeaderFooterKind.HeaderFirst), Shared(header, OdtHeaderFooterKind.HeaderLeft),
                                                          footer, Shared(footer, OdtHeaderFooterKind.FooterFirst), Shared(footer, OdtHeaderFooterKind.FooterLeft));
            return (headers, headers.HeaderFirst != headers.HeaderDefault || headers.FooterFirst != headers.FooterDefault);
        }

        private static WordDocumentSection Layout(PageLayoutValues layout, (WordDocumentHeaderFooterSet headers, bool hasFirst) stories)
        {
            bool hasHeader = stories.headers.HeaderDefault != 0, hasFooter = stories.headers.FooterDefault != 0;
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
            // The page border sits inside the margins and the text inside the border and its padding (Writer's page print area:
            // SwBorderAttrs::CalcTop_ = margin + SvxBoxItem::CalcLineSpace(bEvenIfNoLine) = line width + distance, frmtool.cxx:2366 /
            // 2503, editeng frmitems.cxx:3717-3756: the padding counts with no line too). In the Word model: a border from the page
            // edge at the margin, and margins grown by the line and the padding.
            var (topSide, topInset) = PageBorderSide(layout.BorderTop ?? layout.Border, layout.BorderLineWidthTop ?? layout.BorderLineWidth, layout.PaddingTop ?? layout.Padding, top);
            var (leftSide, leftInset) = PageBorderSide(layout.BorderLeft ?? layout.Border, layout.BorderLineWidthLeft ?? layout.BorderLineWidth, layout.PaddingLeft ?? layout.Padding, left);
            var (bottomSide, bottomInset) = PageBorderSide(layout.BorderBottom ?? layout.Border, layout.BorderLineWidthBottom ?? layout.BorderLineWidth, layout.PaddingBottom ?? layout.Padding, bottom);
            var (rightSide, rightInset) = PageBorderSide(layout.BorderRight ?? layout.Border, layout.BorderLineWidthRight ?? layout.BorderLineWidth, layout.PaddingRight ?? layout.Padding, right);
            var pageBorders = new WordDocumentPageBorders(topSide, leftSide, bottomSide, rightSide, IsFromPageEdge: true);
            left += leftInset; right += rightInset;
            if (top >= 0) top += topInset;
            if (bottom >= 0) bottom += bottomInset;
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
                layout.IsRightToLeft, stories.hasFirst, IsColumnBalanceOff: columnCount > 1, headerDistance, footerDistance,
                PageNumberFormat: OdtPageNumberFormat.SectionFormat(layout.NumberFormat, layout.NumberLetterSync), Headers: stories.headers,
                PageBorders: pageBorders.IsShown ? pageBorders : default, AreColumnsOfPage: columnCount > 1);
            // IsColumnBalanceOff: Writer balances only a section's columns (RES_COLUMNBALANCE is a section attribute, read for
            // section frames only: sectfrm.cxx:1538, 2349, 2486; txtprmap.cxx:1014 is the section map); page columns fill in turn
        }
    }

    /// <summary>
    /// One side of a page border (fo:border* as xmloff bordrhdl.cxx:178-269 reads it: a width - a length or thin / middle / thick,
    /// 1 / 35 / 88 hundredths of a mm (:35-37) -, a style and a colour, in any order) as the Word model's side, from the page edge at
    /// the margin; and how far the text moves in: the line and the padding (twips). A double line is three widths in the Word model
    /// (two lines and the gap): style:border-line-width's inner line when given, else a third of the whole.
    /// </summary>
    private static (WordDocumentPageBorderSide Side, int InsetTwips) PageBorderSide(string? border, string? lineWidths, int? padding, int marginTwips)
    {
        int inset = Math.Max(0, padding ?? 0);
        if (border is null) return (default, inset);
        string? style = null, color = null;
        int? width = null;
        foreach (string token in border.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
        {
            switch (token)
            {
                case "thin": width ??= 1; continue;                // twips of 1 / 35 / 88 hundredths of a mm
                case "middle": width ??= 20; continue;
                case "thick": width ??= 50; continue;
                case "none" or "hidden": style ??= "none"; continue;
                case "solid": style ??= "single"; continue;
                case "double" or "double-thin": style ??= "double"; continue;
                case "dotted": style ??= "dotted"; continue;
                case "dashed" or "fine-dashed": style ??= token == "dashed" ? "dashed" : "dashSmallGap"; continue;
                case "dash-dot": style ??= "dotDash"; continue;
                case "dash-dot-dot": style ??= "dotDotDash"; continue;
                case "groove": style ??= "threeDEngrave"; continue;
                case "ridge": style ??= "threeDEmboss"; continue;
                case "inset": style ??= "inset"; continue;
                case "outset": style ??= "outset"; continue;
            }
            if (token.Length == 7 && token[0] == '#') { color ??= token.Substring(1).ToUpperInvariant(); continue; }
            if (WordDocumentPageSetup.ParseTwips(token) is >= 0 and var twips) width ??= twips;
        }
        if (style is null or "none" || width is not > 0) return (default, inset);
        int lineTwips = width.Value;
        int eighths = (int)Math.Round(lineTwips * 2 / 5.0);
        if (style == "double")
        {
            string[]? widths = lineWidths?.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
            eighths = widths is { Length: 3 } && WordDocumentPageSetup.ParseTwips(widths[0]) is > 0 and var innerTwips
                ? (int)Math.Round(innerTwips * 2 / 5.0) : (int)Math.Round(eighths / 3.0);
        }
        var side = new WordDocumentPageBorderSide(style, Math.Max(1, eighths), color, (int)Math.Round(Math.Max(0, marginTwips) / 20.0));
        return (side, inset + lineTwips);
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
