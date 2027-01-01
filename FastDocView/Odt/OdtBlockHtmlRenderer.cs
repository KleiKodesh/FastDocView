using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FastDocView.Html;
using FastDocView.DocxHtml;

namespace FastDocView.Odt;

/// <summary>
/// Renders one OpenDocument block (text:p, text:h or table:table) to HTML with resolved formatting,
/// and the bodies of the notes it references. Notes are inline in ODF (text:note inside the
/// paragraph): the reference becomes &lt;sup class="note-reference" data-note-kind data-note-number&gt;
/// with the number counted at index time, and the text:note-body is rendered separately as a
/// <see cref="WordDocumentNoteHtml"/> delivered with the block. No page layout; images are placeholders.
/// </summary>
public sealed partial class OdtBlockHtmlRenderer
{
    private static readonly XNamespace TextNs = OdtStyleCascade.Text;
    private static readonly XNamespace TableNs = OdtStyleCascade.Table;
    private static readonly XNamespace StyleNs = OdtStyleCascade.Style;
    internal static readonly XNamespace DrawNs = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
    private static readonly XNamespace XLinkNs = "http://www.w3.org/1999/xlink";
    private static readonly XNamespace LibreOfficeNs = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";

    /// <summary>Inline elements the renderer handles; anything else renders its text content (fields) — the audit counts the rest.</summary>
    public static readonly HashSet<string> HandledInlineElements =
    [
        "text:span", "text:s", "text:tab", "text:line-break", "text:soft-page-break", "text:a", "text:note", "text:note-citation", "text:note-body",
        "text:bookmark", "text:bookmark-start", "text:bookmark-end", "text:reference-mark", "text:reference-mark-start", "text:reference-mark-end",
        "text:number", "draw:frame", "draw:a", "office:annotation", "office:annotation-end", "text:change", "text:change-start", "text:change-end",
        "text:alphabetical-index-mark", "text:alphabetical-index-mark-start", "text:alphabetical-index-mark-end", "text:toc-mark",
        "text:toc-mark-start", "text:toc-mark-end", "text:user-index-mark", "text:user-index-mark-start", "text:user-index-mark-end",
        "text:bibliography-mark", "text:meta", "text:ruby", "text:ruby-base", "text:ruby-text", "text:hidden-text",
        // fields: their current text is rendered
        "text:page-number", "text:page-count", "text:date", "text:time", "text:sequence", "text:sequence-ref", "text:bookmark-ref",
        "text:reference-ref", "text:note-ref", "text:chapter", "text:title", "text:subject", "text:author-name", "text:file-name",
        "text:variable-get", "text:variable-set", "text:user-field-get", "text:user-defined", "text:initial-creator", "text:creation-date",
        "text:word-count", "text:character-count", "text:paragraph-count", "text:hidden-paragraph", "text:conditional-text", "text:placeholder",
        "text:drop-down", "text:text-input", "text:expression", "text:sender-firstname", "text:sender-lastname",
        "text:description", "text:keywords", "text:creation-time", "text:modification-date", "text:modification-time",
        "text:table-count", "text:image-count", "text:object-count",
        "draw:custom-shape", "draw:rect", "draw:line", "draw:g", "draw:ellipse", "draw:circle", "draw:polygon", "draw:polyline", "draw:path", "draw:connector",
        "draw:measure", "draw:caption", "draw:regular-polygon", "draw:control", "draw:text-box", "draw:image", "draw:object", "draw:object-ole",
    ];

    private readonly OdtStyleCascade _styles;
    private string? _listLabel;
    private int _listLevel;
    private string _listLayout = "";   // the label's level geometry (OdtListStyle.Level.Layout)
    private List<OdtNoteReference> _blockNotes = new();
    private int _nextNote;
    private int _noteBodyDepth;
    private List<WordDocumentNoteHtml>? _renderedNotes;

    /// <summary>False: a block's notes carry their keys only (kind, number, label) - their bodies are not rendered.</summary>
    public bool RendersNoteBodies { get; set; } = true;
    private bool _isInsideLink;      // HTML forbids a link inside a link: an inner one renders its text only
    private int _textBoxDepth;       // inside a text box / shape: paragraphs are block spans (no <p> inside a <p>)
    private bool _isParagraphRightToLeft;

    internal static readonly XNamespace XlinkNs = "http://www.w3.org/1999/xlink";
    private static readonly XNamespace OfficeNs = OdtStyleCascade.Office;
    private static readonly XNamespace SvgNs = OdtStyleCascade.Svg;
    private XElement? _currentBlock;

    public OdtBlockHtmlRenderer(OdtStyleCascade styles) => _styles = styles;

    /// <summary>settings.xml TabsRelativeToIndent (<see cref="OdtPackage.ReadTabsRelativeToIndent"/>): stops count from the start indent.</summary>
    public bool AreTabStopsRelativeToIndent { get; set; } = true;

    /// <inheritdoc cref="IWordDocumentWithParagraphSpacing.UsesLargerParagraphSpacing"/>
    public bool UsesLargerParagraphSpacing { get; set; }
    private WordParagraphFormatting? _paragraphAbove;           // the paragraph drawn right above in the same cell, text box or note
    private bool _isInContainer;                                // in one of them
    /// <summary>The paragraph block right above (-1) or below (1) the one being drawn, its style and list level; null: none.</summary>
    public Func<int, (string? StyleName, int ListLevel)?>? ParagraphBeside { get; set; }
    /// <summary>
    /// How much of the space over the paragraph being drawn is its own, points: all but what the space after of the one above it takes. In a cell, text box, note, header or footer. An object placed from the paragraph counts from
    /// above it (LibreOffice flowfrm.cxx SwFlowFrame::GetUpperSpaceAmountConsideredForPrevFrame), as in the other formats (WordParagraphFloats.SpaceUnderAbove).
    /// </summary>
    private double _spaceUnderAbovePt;

    /// <summary>A header or footer about to be rendered block by block: its paragraphs stand in one box, as those of a cell.</summary>
    public void BeginStory() => (_isInContainer, _paragraphAbove) = (true, null);

    /// <summary>settings.xml DoNotCaptureDrawObjsOnPage (<see cref="OdtPackage.ReadSettingFlags"/>): an object the text runs through may stand past the page's edge.</summary>
    public bool LeavesObjectsOffPage { get; set; }

    /// <summary>Computes the fields LibreOffice recomputes when it prints (<see cref="OdtFieldComputer"/>); null: every field shows its saved text.</summary>
    internal OdtFieldComputer? Fields { get; set; }

    /// <summary>The text: elements <see cref="OdtFieldComputer.Compute"/> may give a text for.</summary>
    private static readonly HashSet<string> ComputedFieldNames =
    [
        "sequence", "variable-set", "variable-get", "user-field-get", "expression", "conditional-text", "hidden-text", "bookmark-ref", "reference-ref",
        "sequence-ref", "note-ref", "chapter", "date", "time", "title", "subject", "description", "keywords", "initial-creator", "creation-date",
        "creation-time", "modification-date", "modification-time", "user-defined", "file-name",
        "word-count", "character-count", "paragraph-count", "table-count", "image-count", "object-count",
    ];

    /// <summary>The text: elements whose shown text may differ from the saved one: what search asks the computer for (same set).</summary>
    internal static IReadOnlyCollection<string> ComputedFieldElementNames => ComputedFieldNames;

    /// <summary>A computed field's text, run like a text node (drop cap, script pieces).</summary>
    private void AppendComputedField(StringBuilder html, string value, WordRunFormatting current)
    {
        if (_dropCapRemaining != 0 && value.Length > 0) value = TakeDropCap(value, current);
        AppendScriptPieces(html, value, current, -1);
    }

    /// <summary>The block being rendered (its index names the pictures stored inside it); -1 when unknown.</summary>
    /// <summary>The text width (points) of the section of the block being rendered: the column a floating object picks its nearer edge in (0 = unknown).</summary>
    public double ColumnWidthPt { get; set; }
    /// <summary>Where that column starts from the page's left edge (points; -1 = not known).</summary>
    public double ColumnLeftPt { get; set; } = -1;
    /// <summary>The page of what is being rendered: sizes in percent are of it (<see cref="Html.WordRelativeSize"/>).</summary>
    public Html.WordPageBox PageBox { get; set; }
    public int CurrentBlockIndex { get; set; } = -1;

    /// <summary>
    /// Picture ids (<see cref="IWordWindowedDocument.ReadPicture"/>): "p:" + the package entry a draw:image's xlink:href names,
    /// or "b:" + block index + ":" + ordinal for office:binary-data inside the block (flat files) - the ordinal counts the
    /// frames' first draw:image elements that carry binary data, in document order (<see cref="BinaryPictureImages"/>).
    /// </summary>
    public const string PackagePicturePrefix = "p:", BinaryPicturePrefix = "b:";

    /// <summary>The draw:image elements of a block whose office:binary-data a "b:" picture id counts, in document order.</summary>
    public static IEnumerable<XElement> BinaryPictureImages(XElement block)
        => block.Descendants(DrawNs + "frame").Select(frame => frame.Element(DrawNs + "image")).Where(image => image?.Element(OfficeNs + "binary-data") is not null)!;

    /// <param name="listLevel">List depth (0-based) of a list paragraph, -1 otherwise.</param>
    /// <param name="notes">The note references of this block, in order (from the index).</param>
    public (string html, IReadOnlyList<WordDocumentNoteHtml> notes) Render(XElement block, string? listLabel, int listLevel, string listLayout,
                                                                          ReadOnlySpan<OdtNoteReference> notes)
    {
        var html = new StringBuilder(1024);
        _listLayout = listLayout;
        _listLabel = listLabel;
        _listLevel = listLevel;
        _blockNotes = notes.ToArray().ToList();
        _nextNote = 0;
        _isInsideLink = false;
        _renderedNotes = notes.Length == 0 ? null : new List<WordDocumentNoteHtml>(notes.Length);
        _currentBlock = block;
        if (IsNotesOnly && notes.Length > 0 && IsPlainNoteParagraph(block))
        {
            // only the notes are wanted and the paragraph around them is plain text: each note's body is rendered as the full
            // render would (the same order, the paragraph's direction) and the paragraph itself is not built
            bool outerIsRightToLeft = _isParagraphRightToLeft;
            _isParagraphRightToLeft = _styles.ResolveParagraph((string?)block.Attribute(TextNs + "style-name")).Formatting.IsRightToLeft;
            foreach (XElement note in block.Descendants(TextNs + "note"))
                if (!note.Ancestors(TextNs + "note").Any()) AppendNote(note, html);
            _isParagraphRightToLeft = outerIsRightToLeft;
            _currentBlock = null;
            return ("", (IReadOnlyList<WordDocumentNoteHtml>?)_renderedNotes ?? []);
        }
        RenderBlock(block, html, isTopLevel: true);
        _currentBlock = null;
        return (html.ToString(), (IReadOnlyList<WordDocumentNoteHtml>?)_renderedNotes ?? []);
    }

    /// <summary>Set by the notes pane's renders: a plain paragraph's own HTML is not built (<see cref="IsPlainNoteParagraph"/>).</summary>
    public bool IsNotesOnly { get; set; }

    /// <summary>
    /// A text:p / text:h holding only text, spans, spaces, tabs, line breaks, bookmarks and notes (and no hidden-paragraph
    /// condition): nothing in it but its notes reaches a note's HTML (no field advances, no drawing reorders the notes, no link
    /// or drop cap is open around a note). A note body's own content is not looked at - it is rendered either way.
    /// </summary>
    private bool IsPlainNoteParagraph(XElement block)
    {
        if (block.Name != TextNs + "p" && block.Name != TextNs + "h") return false;
        if (Fields?.IsParagraphHidden(block) == true) return false;
        if (_styles.ResolveParagraph((string?)block.Attribute(TextNs + "style-name")).Formatting.DropCapLines > 0) return false;
        return IsPlainNoteContent(block);
    }

    private static bool IsPlainNoteContent(XElement element)
    {
        foreach (XElement child in element.Elements())
        {
            if (child.Name.Namespace != TextNs) return false;
            switch (child.Name.LocalName)
            {
                case "note": if (!IsPlainNoteContent(child)) return false; break;
                case "note-body": break;                                   // rendered on its own either way
                case "span": case "note-citation": if (!IsPlainNoteContent(child)) return false; break;
                case "s": case "tab": case "line-break": case "soft-page-break": case "bookmark": case "bookmark-start": case "bookmark-end": break;
                default: return false;
            }
        }
        return true;
    }

    private void RenderBlock(XElement block, StringBuilder html, bool isTopLevel)
    {
        if (block.Name == TextNs + "p" || block.Name == TextNs + "h") RenderParagraph(block, html, isTopLevel);
        else if (block.Name == TableNs + "table") RenderTable(block, html, isTopLevel);
        else if (block.Name == TextNs + "list") RenderNestedList(block, html, 0);
        else if (block.Name.Namespace == DrawNs) RenderDrawingBlock(block, html);
        else if (block.Name == TextNs + "section" || block.Name == TextNs + "index-title" || block.Name == TextNs + "index-body")
            foreach (XElement child in block.Elements()) RenderBlock(child, html, isTopLevel: false);
        else if (block.Name.LocalName is "table-of-content" or "alphabetical-index" or "illustration-index" or "table-index" or "object-index" or "user-index" or "bibliography")
        {
            if (block.Element(TextNs + "index-body") is { } body) RenderBlock(body, html, isTopLevel: false);
        }
    }

    /// <summary>A page-anchored frame or shape standing between paragraphs: drawn in the flow where it stands (the flow view has no page), in a paragraph of its own.</summary>
    private void RenderDrawingBlock(XElement drawing, StringBuilder html)
    {
        string tag = HoldsBoxTable(drawing) ? "div" : "p";
        _paragraphAbove = null;
        WordHtmlText.AppendOpenTag(html, tag, "", tag == "div" ? "word-paragraph-block" : null, null);
        RenderInline(new XNode[] { drawing }, html, null, _styles.DefaultParagraph.Formatting.RunFormatting, _styles.DefaultParagraph.Formatting.RunFormatting, hasLabel: false);
        html.Append("</").Append(tag).Append('>');
    }

    /// <summary>The paragraph right below `paragraph` in its cell, text box, note or story; those of a list are paragraphs of it. Null: a table or the end.</summary>
    private static XElement? ParagraphBelow(XElement paragraph)
    {
        XElement? at = paragraph;
        XElement? next;
        while ((next = at.ElementsAfterSelf().FirstOrDefault()) is null)
            if ((at = at.Parent) is null || (at.Name != TextNs + "list" && at.Name != TextNs + "list-item")) return null;
        while (next is not null && (next.Name == TextNs + "list" || next.Name == TextNs + "list-item")) next = next.Elements().FirstOrDefault();
        return next is not null && (next.Name == TextNs + "p" || next.Name == TextNs + "h") ? next : null;
    }

    private void RenderParagraph(XElement paragraph, StringBuilder html, bool isTopLevel)
    {
        if (Fields?.IsParagraphHidden(paragraph) == true) return;          // text:hidden-paragraph with a true condition: not printed
        string? styleName = (string?)paragraph.Attribute(TextNs + "style-name");
        OdtStyleCascade.OdtParagraphStyle style = _styles.ResolveParagraph(styleName);
        WordParagraphFormatting formatting = style.Formatting;
        bool isHeading = paragraph.Name == TextNs + "h";
        int level = 1;
        if (isHeading && int.TryParse((string?)paragraph.Attribute(TextNs + "outline-level"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) && parsed >= 1) level = parsed;
        string tag = _textBoxDepth > 0 ? "span" : isHeading && level <= 6 ? "h" + level : HoldsBoxTable(paragraph) ? "div" : "p";

        // label-alignment mode: the level's fo:margin-left / fo:text-indent indent the paragraph (ODF 1.2 19.881), its tab
        // stop is where the text after a listtab starts. Older label-width-and-position lists keep the per-level step below.
        int[]? layout = isTopLevel && _listLevel >= 0 ? ParseLayout(_listLayout) : null;
        if (layout is not null)
        {
            formatting = formatting.Clone();
            formatting.LeftIndentTwips = layout[0];
            formatting.IsLeftIndentPhysical = false;
            formatting.FirstLineIndentTwips = layout[1];
            if (layout[2] >= 0) formatting.TabStops = [.. formatting.TabStops.Append(new WordTabStop(layout[2] - (AreTabStopsRelativeToIndent ? layout[0] : 0), "left", "none")).OrderBy(stop => stop.PositionTwips)];
        }
        // ODT stops count from the start indent (unless settings.xml says otherwise); the tab data and the list label take them
        // from the text area's edge
        if (layout is null) formatting = formatting.Clone();
        formatting.AreTabStopsRelativeToIndent = AreTabStopsRelativeToIndent;
        if (formatting.TabStops.Length > 0 && AreTabStopsRelativeToIndent)
        {
            int indent = formatting.StartIndentTwips;
            formatting.TabStops = [.. formatting.TabStops.Select(stop => stop with { PositionTwips = stop.PositionTwips + indent }).OrderBy(stop => stop.PositionTwips)];
        }
        if (formatting.RunFormatting.Hyphenate == true)
        {
            formatting = formatting.Clone();
            formatting.IsHyphenated = true;                     // ODT has no document switch: fo:hyphenate on the paragraph style
        }
        double outerSpaceUnderAbove = _spaceUnderAbovePt;
        WordParagraphFormatting? outerAbove = _paragraphAbove;
        bool outerHidesText = _hidesText;
        _hidesText = false;
        (bool IsHidden, bool ShowsText) outerStyle = (_isHiddenByStyle, _showsText);
        (_isHiddenByStyle, _showsText) = (formatting.RunFormatting.IsHidden, false);
        _spaceUnderAbovePt = 0;
        if (_isInContainer)
        {
            WordParagraphFormatting? above = _paragraphAbove;
            if (_paragraphAbove is not null) formatting.ResolveContextualSpacingWith(_paragraphAbove, UsesLargerParagraphSpacing);
            if ((formatting.IsContextualSpacing || formatting.BorderGroupKey is not null) && ParagraphBelow(paragraph) is { } next)
            {
                WordParagraphFormatting below = _styles.ResolveParagraph((string?)next.Attribute(TextNs + "style-name")).Formatting;
                formatting.DropsSpaceAfter = formatting.IsContextualSpacing && below.StyleKey == formatting.StyleKey;
                formatting.IsBorderJoinedBelow = formatting.BorderGroupKey is { } box && below.BorderGroupKey == box;
            }
            formatting.IsBorderJoinedAbove = above?.IsBorderJoinedBelow == true;
            formatting.AddSpaceOf(_paragraphAbove, UsesLargerParagraphSpacing);
            _paragraphAbove = formatting;
            int over = formatting.DropsSpaceBefore ? 0 : formatting.SpaceBeforeTwips + formatting.SpaceAddedAboveTwips, under = above is null || above.DropsSpaceAfter ? 0 : above.SpaceAfterTwips;
            _spaceUnderAbovePt = Math.Max(0, over - under) / 20.0;
        }
        else if (isTopLevel && ParagraphBeside is { } beside && (formatting.IsContextualSpacing || formatting.BorderGroupKey is not null))
        {
            WordParagraphFormatting? Of((string? StyleName, int ListLevel)? paragraph) => paragraph is { } one ? _styles.ResolveParagraph(one.StyleName).Formatting : null;
            (string?, int ListLevel)? upper = beside(-1), lower = beside(1);
            WordParagraphFormatting? above = Of(upper), below = Of(lower);
            if (formatting.IsContextualSpacing)
                formatting.ResolveContextualSpacing(above is not null && above.StyleKey == formatting.StyleKey, below is not null && below.StyleKey == formatting.StyleKey, UsesLargerParagraphSpacing, () => above!.IsContextualSpacing);
            // (the indents of a list, one for a level, are not its paragraphs' own)
            if (style.Formatting.BorderGroupKey is { } box)
            {
                formatting.IsBorderJoinedAbove = above?.BorderGroupKey == box && upper!.Value.ListLevel == _listLevel;
                formatting.IsBorderJoinedBelow = below?.BorderGroupKey == box && lower!.Value.ListLevel == _listLevel;
            }
        }
        string css = formatting.ToCss() + (_textBoxDepth > 0 ? "display:block;" : "");
        if (isTopLevel && _listLevel >= 0 && layout is null)
        {
            // list indentation: list-level positions are not read; one step of 0.25in per level plus the label
            css += "margin-inline-start:" + ((formatting.LeftIndentTwips + 360 * (_listLevel + 1)) / 20.0).ToString("0.#", CultureInfo.InvariantCulture) + "pt;";
        }
        OdtStyleCascade.OdtBlockPagination? pagination = isTopLevel && _textBoxDepth == 0 ? _styles.PaginationOf("paragraph", styleName) : null;
        string? paginationAttributes = pagination is { } blockPagination ? OpenPagination(html, blockPagination, "paragraph", styleName) : null;
        string? attributes = (formatting.ParagraphAttributes, paginationAttributes) switch
        {
            (null, var paged) => paged,
            (var own, null) => own,
            (var own, var paged) => own + " " + paged,
        };
        int tagStart = html.Length;
        double outerLineEm = _paragraphLineEm;                    // a paragraph inside this one (a text box) keeps its own
        _paragraphLineEm = 0;
        WordHtmlText.AppendOpenTag(html, tag, css, _textBoxDepth > 0 ? "text-box-paragraph" : tag == "div" ? "word-paragraph-block" : null, formatting.IsRightToLeft,
                                   attributes);
        bool outerIsRightToLeft = _isParagraphRightToLeft;
        int outerDropCap = _dropCapRemaining;
        WordParagraphFormatting? outerDropCapFormat = _dropCapFormat;
        (StringBuilder? target, int insertAt, StringBuilder? captured) outerDropCapCapture = (_dropCapTarget, _dropCapInsertAt, _dropCapCaptured);
        _dropCapRemaining = formatting.DropCapLines > 0 ? formatting.DropCapCharacterCount : 0;
        _dropCapFormat = formatting;
        _dropCapCaptured = null;
        _isParagraphRightToLeft = formatting.IsRightToLeft;
        (Dictionary<XText, int>? offsets, bool[]? complex) outerScript = (_paragraphTextOffsets, _paragraphTextIsComplex);
        ClassifyParagraphScript(paragraph);
        bool hasLabel = false;
        if (isTopLevel && _listLabel is { Length: > 0 } label)
        {
            string? labelCss = LabelCss(formatting.RunFormatting, (string?)paragraph.Attribute(LibreOfficeNs + "marker-style-name"), label, formatting.IsRightToLeft);
            if (layout is not null)
                WordListLabelHtml.Append(html, label, labelCss, layout[3] switch { 1 => WordListLabelSuffix.Space, 2 => WordListLabelSuffix.Nothing, _ => WordListLabelSuffix.Tab },
                                         formatting, WordListLabelHtml.DefaultTabStopTwips);
            else WordListLabelHtml.Append(html, label, labelCss, WordListLabelSuffix.Space, formatting, WordListLabelHtml.DefaultTabStopTwips);
            hasLabel = true;
        }
        _dropCapTarget = html;
        int contentStart = _dropCapInsertAt = html.Length;                       // the initial goes here, before any span the paragraph opens
        RenderInline(paragraph, html, styleName, formatting.RunFormatting, formatting.RunFormatting, hasLabel);
        FinishDropCap();                                      // a paragraph shorter than the drop cap: what there is
        if (WordLastLineHtml.EndsWithBreak(html, contentStart, out _)) html.Append(WordLastLineHtml.Apart(""));      // the line after it: the paragraph's own height
        _dropCapRemaining = outerDropCap;
        _dropCapFormat = outerDropCapFormat;
        (_dropCapTarget, _dropCapInsertAt, _dropCapCaptured) = outerDropCapCapture;
        _isParagraphRightToLeft = outerIsRightToLeft;
        _spaceUnderAbovePt = outerSpaceUnderAbove;
        (_paragraphTextOffsets, _paragraphTextIsComplex) = outerScript;
        // proportional line spacing: a multiple of the largest single line of the text's faces (the paragraph's own when none)
        formatting.SetAutoLineHeight(html, tagStart, _paragraphLineEm > 0 ? _paragraphLineEm
                                                     : WordParagraphFormatting.SingleLineHeightEmOf(formatting.RunFormatting.EffectiveFontName));
        _paragraphLineEm = outerLineEm;
        bool isGone = _isHiddenByStyle ? !_showsText : _hidesText && !WordDrawnHtml.DrawsSomething(html.ToString(contentStart, html.Length - contentStart));
        _hidesText = outerHidesText;
        (_isHiddenByStyle, _showsText) = outerStyle;
        html.Append("</").Append(tag).Append('>');
        // a paragraph of hidden text alone is not there, without a line and without its spaces (LibreOffice txtfrm.cxx SwTextFrame::IsHiddenNow; an .odt does not say whether its mark is hidden)
        if (isGone) { html.Length = tagStart; _paragraphAbove = outerAbove; }
        if (pagination is { } after) ClosePagination(html, after);
    }

    /// <summary>
    /// The paged view's data for a top-level paragraph or table (docs/paged-view/PAGINATION-CONTRACT.md): a column break before
    /// it as a span.column-break ahead of the element (written here), and the element's attributes, returned: data-keep-next
    /// (fo:keep-with-next), data-keep-lines (a paragraph's fo:keep-together; a table's style:may-break-between-rows false),
    /// data-widow-control="0" (paragraphs: fo:widows and fo:orphans both at most 1) and data-page-break-before (fo:break-before
    /// page) - not on a block whose style names a master page: its section starts the page already (one break, not two).
    /// </summary>
    private string? OpenPagination(StringBuilder html, OdtStyleCascade.OdtBlockPagination pagination, string family, string? styleName)
    {
        if (pagination.BreakBefore == OdtStyleCascade.OdtBreak.Column) html.Append("<span class=\"column-break\"></span>");
        var attributes = new StringBuilder();
        void Add(string attribute) => (attributes.Length > 0 ? attributes.Append(' ') : attributes).Append(attribute);
        if (pagination.BreakBefore == OdtStyleCascade.OdtBreak.Page && _styles.MasterPageNameOf(family, styleName) is null) Add("data-page-break-before");
        if (pagination.IsKeepWithNext) Add("data-keep-next");
        if (pagination.IsKeepTogether) Add("data-keep-lines");
        if (pagination.IsWidowControlOff) Add("data-widow-control=\"0\"");
        return attributes.Length > 0 ? attributes.ToString() : null;
    }

    /// <summary>
    /// A break after the block (fo:break-after page / column): the next block starts a page or column, so the marker follows the
    /// element inside this block's HTML - a span.page-break or span.column-break after its closing tag, which the paginator breaks
    /// before as it does for one inside the text (the flow view draws span.page-break as its dashed rule).
    /// </summary>
    private static void ClosePagination(StringBuilder html, OdtStyleCascade.OdtBlockPagination pagination)
    {
        if (pagination.BreakAfter == OdtStyleCascade.OdtBreak.Page) html.Append("<span class=\"page-break\"></span>");
        else if (pagination.BreakAfter == OdtStyleCascade.OdtBreak.Column) html.Append("<span class=\"column-break\"></span>");
    }

    private int _dropCapRemaining;                       // characters of the paragraph drop cap still to wrap (-1 = the first word)
    private WordParagraphFormatting? _dropCapFormat;
    private StringBuilder? _dropCapTarget, _dropCapCaptured;   // the paragraph's html and the initial's characters taken so far (each piece in its span's look)
    private int _dropCapInsertAt;

    /// <summary>
    /// Takes the paragraph drop cap's characters from the start of <paramref name="value"/> (style:length characters, or the first
    /// word), wherever they are: they may run across several text nodes and spans (LibreOffice SwDropPortion takes the first
    /// characters of the paragraph text whatever their attributes - sw/source/core/text/txtdrop.cxx SwTextFormatter::CalcDropLen /
    /// NewDropPortion count over the paragraph string). Returns the rest of the text.
    /// </summary>
    private string TakeDropCap(string value, WordRunFormatting current)
    {
        int take;
        bool isDone;
        if (_dropCapRemaining < 0)
        {
            take = 0;
            while (take < value.Length && !char.IsWhiteSpace(value[take])) take++;
            isDone = take < value.Length;
        }
        else
        {
            take = Math.Min(_dropCapRemaining, value.Length);
            if (take > 0 && take < value.Length && char.IsHighSurrogate(value[take - 1])) take++;
            _dropCapRemaining -= take;
            isDone = _dropCapRemaining <= 0;
        }
        if (take > 0)
        {
            _dropCapCaptured ??= new StringBuilder();
            // the piece in its span's look, at the paragraph's size: the drop-cap span sets the initial's size
            WordRunFormatting look = current;
            if (current.FontSizeHalfPoints != _dropCapFormat!.RunFormatting.FontSizeHalfPoints
                || current.ComplexScriptFontSizeHalfPoints != _dropCapFormat.RunFormatting.ComplexScriptFontSizeHalfPoints)
            {
                look = current.Clone();
                look.FontSizeHalfPoints = _dropCapFormat.RunFormatting.FontSizeHalfPoints;
                look.ComplexScriptFontSizeHalfPoints = _dropCapFormat.RunFormatting.ComplexScriptFontSizeHalfPoints;
            }
            string css = look.ToCss(_dropCapFormat.RunFormatting);
            if (css.Length > 0) _dropCapCaptured.Append("<span style=\"").Append(css).Append("\">");
            WordHtmlText.AppendScaled(_dropCapCaptured, WordHtmlText.Encode(value.Substring(0, take)), current.CharacterScalePercent);
            if (css.Length > 0) _dropCapCaptured.Append("</span>");
        }
        if (isDone) FinishDropCap();
        return value.Substring(take);
    }

    /// <summary>Puts the captured initial in its drop-cap span at the paragraph's start; nothing when none was captured.</summary>
    private void FinishDropCap()
    {
        _dropCapRemaining = 0;
        if (_dropCapCaptured is not { Length: > 0 } captured || _dropCapTarget is null) { _dropCapCaptured = null; return; }
        var span = new StringBuilder(captured.Length + 96);
        WordDropCapHtml.Open(span, _dropCapFormat!);
        span.Append(captured);
        WordDropCapHtml.Close(span);
        _dropCapTarget.Insert(Math.Min(_dropCapInsertAt, _dropCapTarget.Length), span.ToString());
        _dropCapCaptured = null;
    }

    /// <summary>
    /// The label's own look after the paragraph's: the level's text:style-name character style (LibreOffice draws the number
    /// portion with it: xmlnumi.cxx:276-278 CharStyleName) and a kept symbol bullet font (OdtListStyle.Level.Layout's tail).
    /// Under the character style: the paragraph mark's automatic text style, loext:marker-style-name (txtparai.cxx:1650-1652,
    /// :1765-1771 -> ListAutoFormat; LibreOffice draws it under the level's character style, which wins item by item:
    /// sw/source/core/text/txtfld.cxx:334-383 checkApplyParagraphMarkFormatToNumbering. The ApplyParagraphMarkFormatToNumbering
    /// setting that gates it there is not read: LibreOffice writes the attribute only for the Word imports that set it).
    /// The Latin or complex-script set follows the label's characters and the paragraph's direction (WordListLabelScript;
    /// a recoded symbol bullet counts as its symbol code, strong left-to-right).
    /// </summary>
    private string? LabelCss(WordRunFormatting paragraphRun, string? markerStyle, string label, bool isParagraphRightToLeft)
    {
        int look = _listLayout.IndexOf(OdtListStyle.LayoutLabelLookSeparator);
        string[] parts = look < 0 ? [] : _listLayout.Substring(look + 1).Split(OdtListStyle.LayoutLabelLookSeparator);
        // the script first: the text styles pick fo:font-weight or style:font-weight-complex (and size, font) by it
        bool isLatinBullet = parts.Length > 2 && parts[2] == "L";
        WordRunFormatting labelRun = WordListLabelScript.WithScript(paragraphRun, !isLatinBullet && WordListLabelScript.UsesComplexScript(label, isParagraphRightToLeft));
        if (markerStyle is { Length: > 0 }) labelRun = _styles.ApplySpan(labelRun, markerStyle, isComplexStrict: true);
        if (parts.Length > 0 && parts[0].Length > 0) labelRun = _styles.ApplySpan(labelRun, parts[0], isComplexStrict: true);
        string css = ReferenceEquals(labelRun, paragraphRun) && !labelRun.HasBaselineShift ? "" : labelRun.ToCssInParagraph(paragraphRun);
        if (parts.Length > 1 && parts[1].Length > 0) css += "font-family:'" + WordHtmlText.Encode(parts[1].Replace("'", "")) + "';";
        return css.Length > 0 ? css : null;
    }

    /// <summary>"margin,indent,tab,follow" (OdtListStyle.Level.Layout), null when empty or damaged.</summary>
    private static int[]? ParseLayout(string layout)
    {
        int look = layout.IndexOf(OdtListStyle.LayoutLabelLookSeparator);
        string[] parts = (look < 0 ? layout : layout.Substring(0, look)).Split(',');
        if (parts.Length != 4) return null;
        var values = new int[4];
        for (int i = 0; i < 4; i++)
            if (!int.TryParse(parts[i], NumberStyles.Integer, CultureInfo.InvariantCulture, out values[i])) return null;
        return values;
    }

    /// <summary>
    /// Text in the set LibreOffice draws each piece with (WordTextScript): in a right-to-left paragraph the run's formatting is
    /// the complex-script set, so an English piece switches to the western font / size / weight; in a left-to-right paragraph a
    /// Hebrew piece switches to the complex-script set.
    /// </summary>
    private void AppendScriptPieces(StringBuilder html, string value, WordRunFormatting current, int paragraphOffset)
    {
        if (value.Length == 0) return;
        // (the paragraph's own tag does not hide it: text shown again in it would be hidden too)
        if (_isHiddenByStyle && current.IsHidden)
        {
            NoteFace(value, current);
            html.Append("<span style=\"display:none;\">").Append(WordEastAsianText.Encode(value, current)).Append("</span>");
            return;
        }
        if (paragraphOffset >= 0 && _paragraphTextIsComplex is { } complex && paragraphOffset + value.Length <= complex.Length)
        {
            // the paragraph-wide split (ClassifyParagraphScript): a piece may start or end inside this text node
            for (int start = 0; start < value.Length;)
            {
                bool isComplex = complex[paragraphOffset + start];
                int end = start + 1;
                while (end < value.Length && complex[paragraphOffset + end] == isComplex) end++;
                WordRunFormatting pieceRun = isComplex == current.UsesComplexScriptProperties ? current : WordListLabelScript.WithScript(current, isComplex);
                string piece = WordEastAsianText.Encode(value.Substring(start, end - start), pieceRun);
                string css = ReferenceEquals(pieceRun, current) ? "" : pieceRun.ToCss(current);
                NoteFace(value.Substring(start, end - start), pieceRun);
                if (css.Length > 0) html.Append("<span style=\"").Append(css).Append("\">");
                WordHtmlText.AppendScaled(html, piece, current.CharacterScalePercent);
                if (css.Length > 0) html.Append("</span>");
                start = end;
            }
            return;
        }
        if (WordTextScript.PieceEnd(value, 0, _isParagraphRightToLeft, out bool firstIsComplex) == value.Length && firstIsComplex == current.UsesComplexScriptProperties)
        {
            NoteFace(value, current);
            WordHtmlText.AppendScaled(html, WordEastAsianText.Encode(value, current), current.CharacterScalePercent);
            return;
        }
        for (int start = 0; start < value.Length;)
        {
            int end = WordTextScript.PieceEnd(value, start, _isParagraphRightToLeft, out bool isComplex);
            WordRunFormatting pieceRun = isComplex == current.UsesComplexScriptProperties ? current : WordListLabelScript.WithScript(current, isComplex);
            string piece = WordEastAsianText.Encode(value.Substring(start, end - start), pieceRun);
            string css = ReferenceEquals(pieceRun, current) ? "" : pieceRun.ToCss(current);
            NoteFace(value.Substring(start, end - start), pieceRun);
            if (css.Length > 0) html.Append("<span style=\"").Append(css).Append("\">");
            WordHtmlText.AppendScaled(html, piece, current.CharacterScalePercent);
            if (css.Length > 0) html.Append("</span>");
            start = end;
        }
    }

    /// <summary>The largest single line (em) of the faces of the paragraph being written's shown text so far; 0 = none yet.</summary>
    private double _paragraphLineEm;

    /// <summary>Some of the paragraph being written is hidden text.</summary>
    private bool _hidesText;

    /// <summary>The paragraph being written has a style that hides its text; some of it is shown all the same.</summary>
    private bool _isHiddenByStyle, _showsText;

    /// <summary>A piece of shown text in <paramref name="run"/>'s face: its single line may set the paragraph's (LibreOffice draws a
    /// line as high as its fonts' ascent + descent, hhea: its PDF of line-height-fonts-v1.odt spaces Liberation Serif / Sans 1.150 em,
    /// Carlito 1.22, DejaVu Sans 1.165).</summary>
    private void NoteFace(string text, WordRunFormatting run)
    {
        if (run.IsHidden) _hidesText = true;
        else if (!string.IsNullOrWhiteSpace(text))
        {
            _showsText = true;
            _paragraphLineEm = Math.Max(_paragraphLineEm, WordParagraphFormatting.SingleLineHeightEmOf(run.EffectiveFontName));
        }
    }

    private Dictionary<XText, int>? _paragraphTextOffsets;     // each text node of the current paragraph -> its offset in the paragraph text
    private bool[]? _paragraphTextIsComplex;                    // per character of the paragraph text: drawn in the complex-script set

    /// <summary>
    /// The script split over the whole paragraph text, as LibreOffice does it: SwScriptInfo::InitScriptInfo runs one
    /// direction / script scanner over the text node's whole string (sw/source/core/text/porlay.cxx:1368, 1467-1469), not per
    /// portion, so an English run broken by a span is still one left-to-right run. The text is built in the order RenderInline
    /// visits it; notes, frames and shapes stand as one neutral anchor character (CH_TXTATR_BREAKWORD), as in the node text.
    /// </summary>
    private void ClassifyParagraphScript(XElement paragraph)
    {
        var text = new StringBuilder();
        var offsets = new Dictionary<XText, int>();
        var pending = new Stack<IEnumerator<XNode>>();
        pending.Push(paragraph.Nodes().GetEnumerator());
        while (pending.Count > 0)
        {
            IEnumerator<XNode> nodes = pending.Peek();
            if (!nodes.MoveNext()) { pending.Pop(); continue; }
            if (nodes.Current is XText node) { offsets[node] = text.Length; text.Append(node.Value); continue; }
            if (nodes.Current is not XElement element) continue;
            XName name = element.Name;
            if (name.Namespace == TextNs)
            {
                switch (name.LocalName)
                {
                    case "s": text.Append(' ', int.TryParse((string?)element.Attribute(TextNs + "c"), out int c) && c > 0 ? Math.Min(c, 1000) : 1); continue;
                    case "tab": text.Append('\t'); continue;
                    case "line-break": text.Append('\n'); continue;
                    case "note": case "number": text.Append('\u0001'); continue;
                    case "bookmark": case "bookmark-start": case "reference-mark": case "reference-mark-start":
                    case "soft-page-break": case "bookmark-end":
                    case "reference-mark-end": case "change": case "change-start": case "change-end": case "toc-mark": case "toc-mark-start": case "toc-mark-end":
                    case "alphabetical-index-mark": case "alphabetical-index-mark-start": case "alphabetical-index-mark-end": case "user-index-mark":
                    case "user-index-mark-start": case "user-index-mark-end": case "bibliography-mark": case "ruby-text": case "hidden-text": case "hidden-paragraph":
                        continue;
                    default: pending.Push(element.Nodes().GetEnumerator()); continue;
                }
            }
            if (name.Namespace == DrawNs)
            {
                if (name.LocalName == "a") pending.Push(element.Nodes().GetEnumerator());
                else text.Append('\u0001');
            }
        }
        string value = text.ToString();
        var isComplex = new bool[value.Length];
        for (int start = 0; start < value.Length;)
        {
            int end = WordTextScript.PieceEnd(value, start, _isParagraphRightToLeft, out bool complex);
            if (complex) for (int k = start; k < end; k++) isComplex[k] = true;
            start = end;
        }
        _paragraphTextOffsets = offsets;
        _paragraphTextIsComplex = isComplex;
    }

    /// <summary>
    /// A piece of text in a paragraph whose style raises or lowers it: the span that does (the paragraph's element cannot,
    /// <see cref="WordRunFormatting.WithoutBaselineShift"/>). In such a paragraph each piece is raised by itself and the text:span around
    /// it never, so that one inside another is raised once, and one set back to the baseline stands on it. The lines under and through the text
    /// go with the piece, to stand at its own height (LibreOffice's PDF: right under raised text). False, and nothing written, elsewhere.
    /// </summary>
    private static bool OpenRaised(StringBuilder html, WordRunFormatting current, WordRunFormatting paragraphBase)
    {
        if (!paragraphBase.HasBaselineShift || current.ToCss(current.WithoutBaselineShift()) is not { Length: > 0 } css) return false;
        html.Append("<span style=\"").Append(css).Append("\">");
        return true;
    }

    private void RenderInline(XElement container, StringBuilder html, string? paragraphStyle, WordRunFormatting paragraphBase,
                              WordRunFormatting current, bool hasLabel)
        => RenderInline(container.Nodes(), html, paragraphStyle, paragraphBase, current, hasLabel);

    private void RenderInline(IEnumerable<XNode> nodes, StringBuilder html, string? paragraphStyle, WordRunFormatting paragraphBase,
                              WordRunFormatting current, bool hasLabel)
    {
        foreach (XNode node in nodes)
        {
            if (node is XText text)
            {
                string value = text.Value;
                int offset = _paragraphTextOffsets is not null && _paragraphTextOffsets.TryGetValue(text, out int at) ? at : -1;
                // the paragraph drop cap: its first characters (or first word) in the drop-cap span, across text nodes and spans
                if (_dropCapRemaining != 0 && value.Length > 0) value = TakeDropCap(value, current);
                bool isRaised = value.Length > 0 && OpenRaised(html, current, paragraphBase);
                AppendScriptPieces(html, value, current, offset < 0 ? -1 : offset + text.Value.Length - value.Length);
                if (isRaised) html.Append("</span>");
                continue;
            }
            if (node is not XElement element) continue;
            XName name = element.Name;
            if (name.Namespace == TextNs)
            {
                string? computed = Fields is { } fields && ComputedFieldNames.Contains(name.LocalName) ? fields.Compute(element) : null;
                if (computed is not null && name.LocalName is not ("bookmark-ref" or "reference-ref"))
                {
                    bool isRaised = OpenRaised(html, current, paragraphBase);
                    AppendComputedField(html, computed, current);
                    if (isRaised) html.Append("</span>");
                    continue;
                }
                switch (name.LocalName)
                {
                    case "span":
                    {
                        string? spanStyle = (string?)element.Attribute(TextNs + "style-name");
                        WordRunFormatting run = spanStyle is null ? current
                            : ReferenceEquals(current, paragraphBase) ? _styles.ResolveSpan(paragraphStyle, current, spanStyle)
                            : _styles.ApplySpan(current, spanStyle);                // nested span: over its parent span, not cached
                        string css = !paragraphBase.HasBaselineShift ? run.ToCss(current) : ReferenceEquals(run, current) ? "" : run.WithoutBaselineShift().ToCss(current.WithoutBaselineShift(), WordDecorationOutput.None);
                        int openedAt = html.Length;
                        if (css.Length > 0) html.Append("<span style=\"").Append(css).Append("\">");
                        int contentAt = html.Length;
                        RenderInline(element, html, paragraphStyle, paragraphBase, run, hasLabel);
                        if (css.Length > 0) WordEmptyRunHtml.CloseSpan(html, openedAt, contentAt);
                        continue;
                    }
                    case "s":
                    {
                        int spaces = int.TryParse((string?)element.Attribute(TextNs + "c"), out int c) && c > 0 ? Math.Min(c, 1000) : 1;
                        if (_dropCapRemaining != 0)                            // spaces are characters of the paragraph text: counted, or end the word
                        {
                            string rest = TakeDropCap(new string(' ', spaces), current);
                            spaces = rest.Length;
                        }
                        bool isRaised = OpenRaised(html, current, paragraphBase);
                        html.Append(' ', spaces);
                        if (isRaised) html.Append("</span>");
                        continue;
                    }
                    // a tab, a line break or a note ends the drop cap (LibreOffice txtdrop.cxx SwTextNode::GetDropLen :157-165 stops at
                    // CH_TAB, CH_BREAK and text attributes such as a note's anchor)
                    case "tab":
                    {
                        if (_dropCapRemaining != 0) FinishDropCap();
                        bool isRaised = OpenRaised(html, current, paragraphBase);
                        html.Append('\t');
                        if (isRaised) html.Append("</span>");
                        continue;
                    }
                    case "line-break": if (_dropCapRemaining != 0) FinishDropCap(); html.Append("<br>"); continue;
                    case "note":
                    {
                        if (_dropCapRemaining != 0) FinishDropCap();
                        AppendNote(element, html);
                        continue;
                    }
                    case "number": if (!hasLabel) html.Append(WordHtmlText.Encode(element.Value)).Append(' '); continue;
                    case "bookmark": case "bookmark-start": case "reference-mark": case "reference-mark-start":
                        // the jump target of in-document links (ODF 1.3 part 3 6.2.1 / 6.2.2, text:name)
                        if ((string?)element.Attribute(TextNs + "name") is { Length: > 0 } bookmark)
                            html.Append("<span class=\"bookmark\" id=\"").Append(WordHtmlText.Encode(DocxBlockHtmlRenderer.BookmarkElementId(bookmark))).Append("\"></span>");
                        continue;
                    case "a":
                    {
                        // text:a xlink:href (ODF 1.3 part 3 6.1.8): "#name" is a bookmark in this document; only safe targets become links
                        string? link = DocxBlockHtmlRenderer.LinkTag((string?)element.Attribute(XLinkNs + "href"), (string?)element.Attribute(OfficeNs + "title"));
                        if (link is not null && !_isInsideLink) html.Append(link);
                        bool wasInsideLink = _isInsideLink;
                        _isInsideLink |= link is not null;
                        RenderInline(element, html, paragraphStyle, paragraphBase, current, hasLabel);
                        _isInsideLink = wasInsideLink;
                        if (link is not null && !wasInsideLink) html.Append("</a>");
                        continue;
                    }
                    case "page-number": case "page-count":
                    {
                        // the page fields (text:page-number, text:page-count): placeholders the paged view fills per page
                        if (PageFieldPlaceholder(element) is not { } placeholder) { RenderInline(element, html, paragraphStyle, paragraphBase, current, hasLabel); continue; }
                        if (_dropCapRemaining != 0) FinishDropCap();
                        bool isRaised = OpenRaised(html, current, paragraphBase);
                        html.Append(placeholder);
                        if (isRaised) html.Append("</span>");
                        continue;
                    }
                    case "sequence-ref" or "note-ref" when OdtFieldComputer.IsPageReference(element) && Fields?.PageReferenceTargetBlock(element) is int target:
                    {
                        // a caption / note reference by page: the page of the block holding its target
                        if (_dropCapRemaining != 0) FinishDropCap();
                        bool isRaised = OpenRaised(html, current, paragraphBase);
                        html.Append(PagePlaceholderHtml("PAGEREF", element.Value, block: target, format: PageReferenceFormat(element)));
                        if (isRaised) html.Append("</span>");
                        continue;
                    }
                    case "bookmark-ref": case "reference-ref":
                    {
                        // cross-references (ODF 1.3 part 3 7.7.5 / 7.7.6, text:ref-name): their current text, linked to the target
                        string? refName = (string?)element.Attribute(TextNs + "ref-name");
                        string? link = _isInsideLink ? null : DocxBlockHtmlRenderer.LinkTag("#" + refName, null);
                        if (refName is not { Length: > 0 }) link = null;
                        if (link is not null) { html.Append(link); _isInsideLink = true; }
                        if (refName is { Length: > 0 } && OdtFieldComputer.IsPageReference(element))
                        {
                            // by page: a PAGEREF placeholder naming the bookmark / reference mark (FindBookmark finds both)
                            if (_dropCapRemaining != 0) FinishDropCap();
                            bool isRaised = OpenRaised(html, current, paragraphBase);
                            html.Append(PagePlaceholderHtml("PAGEREF", element.Value, bookmark: refName, format: PageReferenceFormat(element)));
                            if (isRaised) html.Append("</span>");
                        }
                        else if (computed is not null)
                        {
                            bool isRaised = OpenRaised(html, current, paragraphBase);
                            AppendComputedField(html, computed, current);
                            if (isRaised) html.Append("</span>");
                        }
                        else RenderInline(element, html, paragraphStyle, paragraphBase, current, hasLabel);
                        if (link is not null) { html.Append("</a>"); _isInsideLink = false; }
                        continue;
                    }
                    case "soft-page-break": case "bookmark-end":
                    case "reference-mark-end": case "change": case "change-start": case "change-end": case "toc-mark": case "toc-mark-start": case "toc-mark-end":
                    case "alphabetical-index-mark": case "alphabetical-index-mark-start": case "alphabetical-index-mark-end": case "user-index-mark":
                    case "user-index-mark-start": case "user-index-mark-end": case "bibliography-mark": case "ruby-text": case "hidden-text": case "hidden-paragraph":
                        continue;
                    default:
                        RenderInline(element, html, paragraphStyle, paragraphBase, current, hasLabel);     // text:a, text:meta, ruby base, fields: their text
                        continue;
                }
            }
            if (name.Namespace == DrawNs)
            {
                if (name.LocalName == "a") { RenderInline(element, html, paragraphStyle, paragraphBase, current, hasLabel); continue; }
                if (name.LocalName == "frame") { AppendFrame(element, html); continue; }
                if (IsDrawnShape(element)) { AppendShape(element, html); continue; }
                continue;                                                   // controls, objects: not rendered
            }
            // office:annotation (comments) and unknown namespaces render nothing
        }
    }

    /// <summary>
    /// A text:page-number / text:page-count as a page placeholder (docs/paged-view/PAGINATION-CONTRACT.md §5): PAGE / NUMPAGES,
    /// the field's own style:num-format as data-format (none written: the page style's format, txtflde.cxx:2644-2648). A page
    /// number of another page (text:select-page previous / next, or a text:page-adjust offset: txtfldi.cxx:807-823) has no
    /// placeholder form: null, the saved text stays.
    /// </summary>
    private static string? PageFieldPlaceholder(XElement field)
    {
        bool isCount = field.Name.LocalName == "page-count";
        if (!isCount)
        {
            if ((string?)field.Attribute(TextNs + "select-page") is "previous" or "next") return null;
            if (int.TryParse((string?)field.Attribute(TextNs + "page-adjust"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int adjust) && adjust != 0) return null;
        }
        string? format = OdtPageNumberFormat.FieldFormat((string?)field.Attribute(StyleNs + "num-format"), (string?)field.Attribute(StyleNs + "num-letter-sync"));
        return PagePlaceholderHtml(isCount ? "NUMPAGES" : "PAGE", field.Value, format: format);
    }

    /// <summary>A reference by page in Arabic ("page"), or in the target page's own format ("as-page-style": no data-format), reffld.cxx:675-700.</summary>
    private static string? PageReferenceFormat(XElement field) => OdtFieldComputer.ReferenceFormatOf(field) == "page" ? "Arabic" : null;

    /// <summary>
    /// The page placeholder: what the producer saved as its text (the flow view shows it, search finds it in the saved bytes), "#"
    /// when it saved none; the paged view replaces it. The same shape as the Word fields' (WordFieldEvaluator.PlaceholderHtml).
    /// </summary>
    internal static string PagePlaceholderHtml(string field, string savedText, string? bookmark = null, int block = -1, string? format = null)
    {
        var html = new StringBuilder("<span class=\"field-page-placeholder\" title=\"").Append(field).Append("\" data-field=\"").Append(field).Append('"');
        if (bookmark is not null) html.Append(" data-bookmark=\"").Append(WordHtmlText.Encode(bookmark)).Append('"');
        if (block >= 0) html.Append(" data-block=\"").Append(block.ToString(CultureInfo.InvariantCulture)).Append('"');
        if (format is not null) html.Append(" data-format=\"").Append(WordHtmlText.Encode(format)).Append('"');
        return html.Append('>').Append(savedText.Length > 0 ? WordHtmlText.Encode(savedText) : "#").Append("</span>").ToString();
    }

    /// <summary>A text box as a placed box (<see cref="AppendTextBox"/>); an image as a picture; an object as a placeholder.</summary>
    private void AppendFrame(XElement frame, StringBuilder html)
    {
        if (frame.Element(DrawNs + "text-box") is { } textBox) { AppendTextBox(frame, textBox, html); return; }
        if (frame.Element(DrawNs + "object") is { } formulaObject && Formulas?.Invoke(formulaObject) is { } formula && WordMathMlHtml.Append(html, formula)) return;
        if (frame.Element(DrawNs + "object") is { } embedded && Charts?.Invoke(embedded) is { } chart) { AppendChart(frame, chart, html); return; }
        if (frame.Element(DrawNs + "image") is { } image) { AppendPicture(frame, image, html); return; }
        html.Append("<span class=\"unsupported\">[image]</span>");
    }

    /// <summary>The formula of a draw:object (its MathML math:math: inline in a flat file, else the sub-document's content.xml, read on demand); null when the object is not a formula.</summary>
    internal Func<XElement, XElement?>? Formulas { get; set; }

    /// <summary>The chart of a draw:object (its sub-document read on demand, <see cref="OdtChart"/>); null when the object is not a chart - its preview picture is shown.</summary>
    internal Func<XElement, DocxHtml.DocxChart?>? Charts { get; set; }

    /// <summary>A chart drawn as SVG in the frame's box, placed like a picture (the same renderer .docx charts use).</summary>
    private void AppendChart(XElement frame, DocxHtml.DocxChart chart, StringBuilder html)
    {
        (double width, double height) = FrameSize(frame);
        WordPictureLayout layout = WithContour(frame, Placement(frame, width, height), width, height, null);
        WordShapeHtml.OpenFrame(html, layout, growsWithText: false);
        html.Append(chart.Svg(width, height));
        WordShapeHtml.CloseFrame(html);
    }

    /// <summary>The bytes of an office:binary-data picture (base64), or null when they do not decode.</summary>
    public static byte[]? BinaryPictureBytes(XElement binary) => DecodeBase64LikeLibreOffice(binary.Value);

    /// <summary>
    /// office:binary-data decoded as LibreOffice decodes it (comphelper/source/misc/base64.cxx Base64::decodeSomeChars):
    /// characters outside the base64 alphabet (white space) are skipped, only complete groups of four are decoded, an
    /// unfinished last group (missing '=' padding, as in LibreOffice's own tdf145542 test files) is dropped, not refused.
    /// Null when nothing decodes.
    /// </summary>
    private static bool IsBase64Character(char c) => c is >= 'A' and <= 'Z' or >= 'a' and <= 'z' or >= '0' and <= '9' or '+' or '/' or '=';

    internal static byte[]? DecodeBase64LikeLibreOffice(string text)
    {
        var kept = new System.Text.StringBuilder(text.Length);
        foreach (char c in text)
            if (IsBase64Character(c)) kept.Append(c);
        kept.Length -= kept.Length % 4;
        if (kept.Length == 0) return null;
        try { return Convert.FromBase64String(kept.ToString()); }
        catch (FormatException) { return null; }
    }

    /// <summary>True when an office:binary-data picture is a format a browser shows (its first bytes' signature).</summary>
    private static bool BinaryPictureFormatIsShown(XElement binary)
    {
        // the first 16 base64 characters are 12 bytes: enough for every signature WordPictureHtml.ExtensionOf knows; decoded the
        // way ReadPicture decodes the whole (white space skipped, an unpadded end tolerated)
        string head = new string(binary.Value.Where(IsBase64Character).Take(16).ToArray());
        return DecodeBase64LikeLibreOffice(head) is { } bytes && WordPictureHtml.ExtensionOf(bytes).Length > 0;
    }

    /// <summary>
    /// A draw:frame's picture at svg:width / svg:height, placed as <see cref="WordPictureHtml"/> describes. text:anchor-type
    /// (ODF 1.3 part 3 19.759; the element attribute wins over the graphic property, default "paragraph"): as-char is in the
    /// line. Otherwise the graphic style (20.400 style:wrap: parallel / dynamic / biggest / left / right = text beside,
    /// none = above and below, run-through = through the text; 20.298 style:horizontal-pos: left / center / right, from-left
    /// with svg:x) and its fo:margin-* (the gap to the text). The bytes: office:binary-data inside draw:image (flat files),
    /// else the package entry xlink:href names (read on demand). The first draw:image is used (LibreOffice writes an SVG
    /// with its PNG fallback as two images of one frame; the first is the preferred one).
    /// </summary>
    private void AppendPicture(XElement frame, XElement image, StringBuilder html)
    {
        string? pictureId = null;
        if (image.Element(OfficeNs + "binary-data") is { } binary)
        {
            if (CurrentBlockIndex >= 0 && _currentBlock is not null && BinaryPictureFormatIsShown(binary))
            {
                int ordinal = 0;
                foreach (XElement candidate in BinaryPictureImages(_currentBlock)) { if (candidate == image) break; ordinal++; }
                pictureId = BinaryPicturePrefix + CurrentBlockIndex.ToString(CultureInfo.InvariantCulture) + ":" + ordinal.ToString(CultureInfo.InvariantCulture);
            }
        }
        else if ((string?)image.Attribute(XlinkNs + "href") is { Length: > 0 } href && !href.Contains(':'))
        {
            string part = href.StartsWith("./", StringComparison.Ordinal) ? href.Substring(2) : href;
            if (WordPictureHtml.ContentTypeOf(part) is not null) pictureId = PackagePicturePrefix + part;
        }
        (double width, double height) = FrameSize(frame);
        WordPictureLayout layout = WithContour(frame, Placement(frame, width, height), width, height, null);
        if (pictureId is not null && GraphicProperty(frame, OdtStyleCascade.Fo + "clip") is { } clip && ClipLengths(clip) is { } lengths
            && PictureSizeOf(pictureId) is { } size)
            layout = layout with { Crop = WordPictureCrop.FromLengths(lengths.Left, lengths.Top, lengths.Right, lengths.Bottom, size.W, size.H) };
        WordPictureHtml.Append(html, layout, pictureId);
    }

    /// <summary>
    /// fo:clip "rect(top, right, bottom, left)" (ODF 1.3 part 3 20.179; ODF 1.0 wrote it without commas) in points: lengths cut
    /// from the picture's own size, negative = padding, "auto" = 0 - as LibreOffice reads it (xmloff
    /// XMLClipPropertyHandler.cxx:60-107: comma or space separated, exactly four values, and a value over 400000 hundredths of
    /// a millimetre ignored as nonsense). Null when it is not such a rect.
    /// </summary>
    internal static (double Top, double Right, double Bottom, double Left)? ClipLengths(string clip)
    {
        clip = clip.Trim();
        if (clip.Length <= 6 || !clip.StartsWith("rect(", StringComparison.Ordinal) || clip[clip.Length - 1] != ')') return null;
        string inner = clip.Substring(5, clip.Length - 6);
        string[] parts = inner.Split(new[] { inner.IndexOf(',') >= 0 ? ',' : ' ' }, StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length != 4) return null;
        var points = new double[4];
        for (int i = 0; i < 4; i++)
        {
            string part = parts[i].Trim();
            if (part == "auto") continue;
            if (OdtStyleCascade.Twips(part) is not { } twips) return null;
            points[i] = Math.Abs(twips) > 400000 * 72 * 20 / 2540.0 ? 0 : twips / 20.0;
        }
        return (points[0], points[1], points[2], points[3]);
    }

    /// <summary>
    /// A frame's width and height in points. style:rel-width / style:rel-height in percent are what counts, svg:width / svg:height only what they were when last saved (LibreOffice
    /// XMLTextFrameContext.cxx:925-1010, fly.cxx SwFlyFrame::CalcRel; tdf148897.odt: 70 % beside 14.019 cm): of the text between the margins, or of the page (loext:rel-width-rel / rel-height-rel "page").
    /// "scale" and "scale-min" keep the frame in proportion to its other side. In a table cell or a text box the percent is of that, which is not known here: the saved length stays.
    /// </summary>
    private (double Width, double Height) FrameSize(XElement frame)
    {
        double width = Points((string?)frame.Attribute(SvgNs + "width")), height = Points((string?)frame.Attribute(SvgNs + "height"));
        string? across = (string?)frame.Attribute(OdtStyleCascade.Style + "rel-width"), down = (string?)frame.Attribute(OdtStyleCascade.Style + "rel-height");
        if ((across ?? down) is null) return (width, height);
        (double drawnWidth, double drawnHeight) = RelativeSize(frame, across, down).On(PageBox, width, height);
        if (across is "scale" or "scale-min" && height > 0) drawnWidth = width * drawnHeight / height;
        else if (down is "scale" or "scale-min" && width > 0) drawnHeight = height * drawnWidth / width;
        // not larger than the page, a picture in proportion (flylay.cxx SwFlyFreeFrame::CheckClip; keepwithnext-fullheight.fodt: 100 % of 2229.5 pt, 1662.4 pt wide beside a page 1635.1 pt high)
        double fits = Math.Min(PageBox.WidthPt > 0 && drawnWidth > 0 ? Math.Min(1, PageBox.WidthPt / drawnWidth) : 1, PageBox.HeightPt > 0 && drawnHeight > 0 ? Math.Min(1, PageBox.HeightPt / drawnHeight) : 1);
        if (fits < 1 && frame.Element(DrawNs + "image") is not null) return (drawnWidth * fits, drawnHeight * fits);
        return (drawnWidth, drawnHeight);
    }

    private WordRelativeSize RelativeSize(XElement frame, string? across, string? down)
    {
        if (frame.Ancestors().Any(one => one.Name == DrawNs + "text-box" || one.Name == TableNs + "table-cell")) return default;
        static double Percent(string? value) => value is not null && value.EndsWith("%", StringComparison.Ordinal)
            && double.TryParse(value.Substring(0, value.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent) ? percent : 0;
        WordSizeOrigin Of(string name) => _styles.GraphicProperty((string?)frame.Attribute(DrawNs + "style-name"), LibreOfficeNs + name) is "page" ? WordSizeOrigin.Page : WordSizeOrigin.Margin;
        return new WordRelativeSize(Percent(across), Of("rel-width-rel"), Percent(down), Of("rel-height-rel"));
    }

    private static double Points(string? length) => length is not null && OdtStyleCascade.Twips(length) is { } twips ? twips / 20.0 : 0;

    /// <summary>A graphic property of a frame / shape through its draw:style-name (parent chain, then the default graphic style).</summary>
    private string? GraphicProperty(XElement element, XName attribute) => _styles.GraphicProperty((string?)element.Attribute(DrawNs + "style-name"), attribute);

    /// <summary>
    /// Where a frame or shape sits, for <see cref="WordPictureHtml.AppendPlacement"/> (pictures, text boxes, shapes share it).
    /// text:anchor-type (ODF 1.3 part 3 19.759; the element attribute wins over the graphic property, default "paragraph"):
    /// as-char is in the line. Otherwise the graphic style: 20.400 style:wrap (parallel / dynamic / biggest / left / right = text
    /// beside, none = above and below, run-through = through the text; "left: text wraps around the left side of the shape",
    /// so the object goes right); 20.298 style:horizontal-pos (left / center / right, from-left with svg:x - physical sides;
    /// inside / outside / from-inside follow page parity, taken as an odd page) and fo:margin-* (the gap to the text).
    /// Text on both sides (parallel / dynamic / biggest) cannot be laid out in CSS (see NOTES.md): the object floats flush to its
    /// side and the text runs along the other (<see cref="WordPictureHtml.AppendPlacement"/>). Without a horizontal position or a one-sided wrap
    /// the object goes to the paragraph's start side (right in a right-to-left paragraph) - our choice, the spec gives no
    /// default. style:vertical-pos from-top with svg:y below a paragraph / character anchor (20.397 / 20.398) is added to the
    /// top gap (a float cannot move up; page / frame relations are ignored - the flow view has no page).
    /// </summary>
    private WordPictureLayout Placement(XElement element, double width, double height)
        => Placement(element, width, height, Points((string?)element.Attribute(SvgNs + "x")), Points((string?)element.Attribute(SvgNs + "y")));

    /// <param name="x">The object's left edge from its anchor (a frame's svg:x; a shape's snap rectangle).</param>
    /// <param name="y">The object's top edge from its anchor.</param>
    private WordPictureLayout Placement(XElement element, double width, double height, double x, double y)
    {
        string? Property(XNamespace ns, string name) => GraphicProperty(element, ns + name);
        string anchor = (string?)element.Attribute(TextNs + "anchor-type") ?? Property(TextNs, "anchor-type") ?? "paragraph";
        string? wrapValue = Property(OdtStyleCascade.Style, "wrap");
        WordPictureWrap wrap = anchor == "as-char" ? WordPictureWrap.Inline : wrapValue switch
        {
            "parallel" or "dynamic" or "biggest" or "left" or "right" => WordPictureWrap.Square,
            "run-through" => WordPictureWrap.None,
            _ => WordPictureWrap.TopAndBottom,
        };
        string? position = Property(OdtStyleCascade.Style, "horizontal-pos");
        WordPictureSide start = _isParagraphRightToLeft ? WordPictureSide.Right : WordPictureSide.Left;
        WordPictureSide side = position switch
        {
            "right" or "outside" => WordPictureSide.Right,
            "center" => WordPictureSide.Center,
            "left" or "inside" or "from-left" or "from-inside" => WordPictureSide.Left,
            _ => wrapValue switch { "left" => WordPictureSide.Right, "right" => WordPictureSide.Left, _ => start },
        };
        double offset = position is "from-left" or "from-inside" ? Math.Max(0, x) : 0;
        double all = Points(Property(OdtStyleCascade.Fo, "margin"));
        double Gap(string name) => Property(OdtStyleCascade.Fo, "margin-" + name) is { } value ? Points(value) : all;
        double top = Gap("top");
        if (wrap != WordPictureWrap.Inline && Property(OdtStyleCascade.Style, "vertical-pos") == "from-top"
            && Property(OdtStyleCascade.Style, "vertical-rel") is null or "paragraph" or "paragraph-content" or "char" or "line")
            top += Math.Max(0, y);
        bool isOfParagraph = Property(OdtStyleCascade.Style, "vertical-pos") is null or "from-top" or "top" && Property(OdtStyleCascade.Style, "vertical-rel") is null or "paragraph" or "paragraph-content";
        // on the page, for the paged view, in DrawingML's names (ODF 1.3 part 3 20.290, 20.398; xmloff txtprhdl.cxx pXML_HoriRel_Enum, pXML_VertRel_Enum); "paragraph-content" is taken as the paragraph
        string? down = Property(OdtStyleCascade.Style, "vertical-pos");
        string? acrossArea = Property(OdtStyleCascade.Style, "horizontal-rel") switch
        {
            "page" => "page", "page-content" => "margin", "page-start-margin" => "leftMargin", "page-end-margin" => "rightMargin",
            null or "paragraph" or "paragraph-content" => "column", _ => null,
        };
        string? downArea = Property(OdtStyleCascade.Style, "vertical-rel") switch
        {
            "page" => "page", "page-content" => "margin", "page-content-top" => "topMargin", "page-content-bottom" => "bottomMargin",
            null or "paragraph" or "paragraph-content" => "paragraph", _ => null,
        };
        string? acrossAlign = position is "left" or "center" or "right" or "inside" or "outside" ? position : null;
        string? downAlign = down switch { "top" or "bottom" => down, "middle" => "center", _ => null };
        bool isOnPage = acrossArea is "page" or "margin" && downArea is "page" or "margin" && acrossAlign is null && downAlign is null && down != "below";
        WordPictureTextSides sides = wrapValue switch { "left" => WordPictureTextSides.LeftOnly, "right" => WordPictureTextSides.RightOnly, _ => WordPictureTextSides.Both };
        return new WordPictureLayout(width, height, wrap, side, top, Gap("right"), Gap("bottom"), Gap("left"), offset, sides,
                                     RaisedPt: isOfParagraph ? _spaceUnderAbovePt : 0,
                                     ColumnWidthPt: ColumnWidthPt, ColumnLeftPt: ColumnLeftPt,
                                     // ODF 1.3 part 3 20.290 style:horizontal-rel: paragraph / page text area = the column; page / its start margin = the page edge; its end margin = the right margin area
                                     OffsetOrigin: Property(OdtStyleCascade.Style, "horizontal-rel") switch
                                     {
                                         null or "paragraph" or "paragraph-content" or "page-content" => WordPictureOffsetOrigin.Column,
                                         "page" or "page-start-margin" => WordPictureOffsetOrigin.Page,
                                         "page-end-margin" => WordPictureOffsetOrigin.EndMargin,
                                         _ => WordPictureOffsetOrigin.Other,
                                     },
                                     PageLeftPt: isOnPage ? x : double.NaN, PageLeftFromMargin: acrossArea == "margin", PageTopPt: isOnPage ? y : double.NaN, PageTopFromMargin: downArea == "margin",
                                     StoryLeft: acrossArea is null ? null : new WordStoryPlace(acrossArea, acrossAlign, x),
                                     StoryTop: downArea is null || down == "below" ? null : new WordStoryPlace(downArea, downAlign, y),
                                     // 20.342 style:run-through; none: in front (xmloff XMLOpaquePropHdl_Impl, sw SvxOpaqueItem)
                                     IsBehindText: Property(OdtStyleCascade.Style, "run-through") == "background",
                                     // anchoredobjectposition.cxx GetInfoAboutObj: by the document's setting, and always where the object follows the text's flow
                                     IsKeptOnPage: !LeavesObjectsOffPage || Property(OdtStyleCascade.Style, "flow-with-text") == "true",
                                     CellPlace: Property(OdtStyleCascade.Style, "flow-with-text") == "true" ? WordCellPlace.InCell : WordCellPlace.OnPageOrParagraph);
    }

    // -- text boxes and shapes -------------------------------------------------------------

    /// <summary>
    /// A draw:frame with a draw:text-box as a box where it is anchored (<see cref="Placement"/>), through the shared
    /// <see cref="WordPictureHtml.OpenTextBox"/>. Size: the frame's svg:width / svg:height; fo:min-height of the text box
    /// "overrides the height of a text box specified by the svg:height" (ODF 1.3 part 3 19.240) and the box grows with its
    /// text - LibreOffice xmloff XMLTextFrameContext.cxx:950-1010 reads fo:min-width / fo:min-height as the size with
    /// bMinWidth / bMinHeight, :637-661 sets SizeType::MIN only for text boxes. Percentages: <see cref="FrameSize"/>.
    /// Look from the graphic style: fo:padding(-*), fo:border (first side found), fill (<see cref="FillCss"/>). The box's own
    /// paragraphs go through <see cref="RenderParagraph"/>; lists and tables in a text box are not drawn (search skips them too).
    /// </summary>
    private void AppendTextBox(XElement frame, XElement textBox, StringBuilder html)
    {
        (double width, double height) = FrameSize(frame);
        bool grows = false;
        // on the text box (19.240 / 19.241), else in the frame's graphic style (20.212 / 20.213 - LibreOffice 25.x writes it there)
        string? minWidth = (string?)textBox.Attribute(OdtStyleCascade.Fo + "min-width") ?? GraphicProperty(frame, OdtStyleCascade.Fo + "min-width");
        string? minHeight = (string?)textBox.Attribute(OdtStyleCascade.Fo + "min-height") ?? GraphicProperty(frame, OdtStyleCascade.Fo + "min-height");
        if (minWidth is not null) width = Math.Max(width, minWidth.Contains('%') ? RelativeSize(frame, minWidth, null).On(PageBox, width, height).WidthPt : Points(minWidth));
        if (minHeight is not null)
        {
            height = minHeight.Contains('%') ? RelativeSize(frame, null, minHeight).On(PageBox, width, height).HeightPt : Points(minHeight);
            grows = true;
        }
        (string? borderColor, double borderWidth, bool borderDash) = Border(frame);
        WordPictureLayout layout = WithContour(frame, Placement(frame, width, height), width, height, null);
        var box = new StringBuilder();
        WordPictureHtml.OpenTextBox(box, layout,
                                    new WordTextBoxStyle(Padding(frame, "left"), Padding(frame, "top"), Padding(frame, "right"), Padding(frame, "bottom"),
                                                         borderColor, borderWidth, borderDash, FillCss(frame, isTextBox: true), 0, null, grows, GrowsInWidth: minWidth is not null),
                                    // a frame that goes on on the next page (a floating table's): the paged view cuts it, no other, and none that stands at the foot of the text
                                    // (LibreOffice fly.cxx SwFlyFrame::IsFlySplitAllowed; nor one in columns: pagedFlow.ts)
                                    (string?)frame.Attribute(LibreOfficeNs + "may-break-between-pages") is "true"
                                        && !(GraphicProperty(frame, OdtStyleCascade.Style + "vertical-pos") == "bottom" && GraphicProperty(frame, OdtStyleCascade.Style + "vertical-rel") == "page-content") ? "text-box text-box-splits" : "text-box");
        // draw:textarea-vertical-align (Writer frames: TextVerticalAdjust, sdpropls.cxx:149): the box a flex column
        string? vertical = GraphicProperty(frame, OdtStyleCascade.Draw + "textarea-vertical-align");
        bool painted = GraphicProperty(frame, OdtStyleCascade.Draw + "fill") is "gradient" or "hatch" or "bitmap";
        string extra = (painted ? "position:relative;isolation:isolate;" : "")
                     + (vertical is "middle" or "bottom" or "justify"
                        ? (layout.Wrap == WordPictureWrap.Inline ? "display:inline-flex;" : "display:flex;") + "flex-direction:column;justify-content:"
                          + (vertical == "middle" ? "center" : vertical == "bottom" ? "flex-end" : "space-between") + ";"
                        : "");
        int styleAt = box.ToString().LastIndexOf("\">", StringComparison.Ordinal);
        html.Append(box.ToString(0, styleAt)).Append(extra).Append(box.ToString(styleAt, box.Length - styleAt));
        AppendFrameFill(frame, html, width, height);
        AppendOwnParagraphs(textBox, html);
        WordPictureHtml.CloseTextBox(html);
    }

    /// <summary>The blocks of a text box or shape (paragraphs, lists, tables), rendered as block spans by the normal renderers.</summary>
    private void AppendOwnParagraphs(XElement container, StringBuilder html)
    {
        // _isInsideLink is kept: a box inside a text:a is inside that <a> in the HTML too (no link inside a link)
        string? savedLabel = _listLabel; int savedLevel = _listLevel; bool savedLink = _isInsideLink;
        _listLabel = null; _listLevel = -1;
        _textBoxDepth++;
        (bool wasInContainer, WordParagraphFormatting? outerAbove, _isInContainer, _paragraphAbove) = (_isInContainer, _paragraphAbove, true, null);
        foreach (XElement child in container.Elements()) RenderBoxBlock(child, html);
        (_isInContainer, _paragraphAbove) = (wasInContainer, outerAbove);
        _textBoxDepth--;
        _listLabel = savedLabel; _listLevel = savedLevel; _isInsideLink = savedLink;
    }

    private double Padding(XElement element, string side)
        => GraphicProperty(element, OdtStyleCascade.Fo + ("padding-" + side)) is { } value ? Points(value) : Points(GraphicProperty(element, OdtStyleCascade.Fo + "padding"));

    /// <summary>fo:border (else the first of its sides) as colour / width / dashed; "none" or unset = no border.</summary>
    private (string? color, double width, bool dash) Border(XElement element)
    {
        string? value = GraphicProperty(element, OdtStyleCascade.Fo + "border");
        foreach (string side in new[] { "top", "left", "bottom", "right" })
            value ??= GraphicProperty(element, OdtStyleCascade.Fo + ("border-" + side));
        if (value is null) return (null, 0, false);
        string? color = null; double width = 0; bool dash = false;
        foreach (string part in value.Split(' '))
        {
            if (part.Length == 0) continue;
            if (part[0] == '#') color = Color(part);
            else if (part is "dashed" or "dotted") dash = true;
            else if (part is "none" or "hidden") return (null, 0, false);
            else if (OdtStyleCascade.Twips(part) is { } twips) width = twips / 20.0;
        }
        return (color ?? "#000000", width, dash);
    }

    private static string? Color(string? value) => value is { Length: 7 } && value[0] == '#' && value.Skip(1).All(Uri.IsHexDigit) ? value : null;

    /// <summary>
    /// The fill as a CSS background: draw:fill (ODF 1.3 part 3 20.118; LibreOffice sdpropls.cxx:115-119 maps draw:fill,
    /// draw:fill-color, draw:fill-gradient-name) solid = draw:fill-color (20.119), gradient = the named draw:gradient's
    /// draw:start-color to draw:end-color (GradientStyle.cxx:101-104) as a linear gradient at draw:angle (axial / radial /
    /// square styles, border and steps are approximated as linear); none / hatch / bitmap = no fill. A text box without
    /// draw:fill keeps fo:background-color (Writer frames). Null = transparent.
    /// </summary>
    private string? FillCss(XElement element, bool isTextBox)
    {
        string? fill = GraphicProperty(element, OdtStyleCascade.Draw + "fill");
        if (fill is null) return isTextBox ? Color(GraphicProperty(element, OdtStyleCascade.Fo + "background-color")) : null;
        if (fill == "solid") return Color(GraphicProperty(element, OdtStyleCascade.Draw + "fill-color"));
        return null;                                    // gradient / hatch / bitmap: an SVG layer under the text (AppendFrameFill)
    }

    private static string Css(double value) => value.ToString("0.##", CultureInfo.InvariantCulture);


    private void AppendNote(XElement note, StringBuilder html)
    {
        WordDocumentNoteKind kind = (string?)note.Attribute(TextNs + "note-class") == "endnote" ? WordDocumentNoteKind.Endnote : WordDocumentNoteKind.Footnote;
        // the scanner records only notes with a body, outside other notes: consume references the same way
        bool isIndexed = _noteBodyDepth == 0 && note.Element(TextNs + "note-body") is not null;
        if (_noteBodyDepth > 0) return;                                     // a note inside a note body: not shown
        OdtNoteReference? reference = isIndexed && _nextNote < _blockNotes.Count ? _blockNotes[_nextNote++] : null;
        int number = reference?.Number ?? 0;
        string label = reference?.Label ?? ((string?)note.Element(TextNs + "note-citation"))?.Trim() ?? "*";
        string kindName = kind == WordDocumentNoteKind.Footnote ? "footnote" : "endnote";
        html.Append("<sup class=\"note-reference\" data-note-kind=\"").Append(kindName).Append("\" data-note-number=\"")
            .Append(number.ToString(CultureInfo.InvariantCulture)).Append("\">").Append(WordHtmlText.Encode(label)).Append("</sup>");
        if (reference is null || _renderedNotes is null) return;
        if (!RendersNoteBodies) { _renderedNotes.Add(new WordDocumentNoteHtml(kind, number, label, "")); return; }   // the note's key only

        // the body, rendered on its own (draft view: notes pane), never inline
        string? savedLabel = _listLabel; int savedLevel = _listLevel;
        _listLabel = null; _listLevel = -1;
        // the note's own provisional flag (its computed fields over the partial index); the block's is merged back after it
        bool blockUsedIncompleteIndex = Fields?.UsedIncompleteIndex == true;
        if (Fields is not null) Fields.UsedIncompleteIndex = false;
        var body = new StringBuilder(256);
        bool isFirst = true;
        (bool wasInContainer, WordParagraphFormatting? outerAbove, _isInContainer, _paragraphAbove) = (_isInContainer, _paragraphAbove, true, null);
        foreach (XElement child in note.Element(TextNs + "note-body")?.Elements() ?? [])
        {
            int before = body.Length;
            _noteBodyDepth++;
            RenderBlock(child, body, isTopLevel: false);
            _noteBodyDepth--;
            if (isFirst && body.Length > before)
            {
                // the note's mark at the start of its first paragraph, as Word's notes pane shows it
                int afterOpenTag = body.ToString().IndexOf('>', before) + 1;
                body.Insert(afterOpenTag, "<span class=\"note-mark\">" + WordHtmlText.Encode(label) + "</span>");
                isFirst = false;
            }
        }
        (_isInContainer, _paragraphAbove) = (wasInContainer, outerAbove);
        _listLabel = savedLabel; _listLevel = savedLevel;
        bool isProvisional = Fields?.UsedIncompleteIndex == true;
        if (Fields is not null) Fields.UsedIncompleteIndex = blockUsedIncompleteIndex || isProvisional;
        _renderedNotes.Add(new WordDocumentNoteHtml(kind, number, label, WordPictureLines.Mark(body.ToString()), isProvisional));
    }

    /// <summary>A list inside a table cell or a note: not flattened by the index; items get a bullet / their order number.</summary>
    private void RenderNestedList(XElement list, StringBuilder html, int depth)
    {
        int ordinal = 0;
        foreach (XElement item in list.Elements())
        {
            bool isItem = item.Name == TextNs + "list-item";
            if (isItem) ordinal++;
            bool isFirstParagraph = true;
            foreach (XElement child in item.Elements())
            {
                if (child.Name == TextNs + "list") { RenderNestedList(child, html, depth + 1); isFirstParagraph = false; continue; }
                string? savedLabel = _listLabel; int savedLevel = _listLevel;
                _listLabel = isItem && isFirstParagraph ? "•" : null;
                _listLevel = depth;
                RenderParagraphAsListItem(child, html);
                _listLabel = savedLabel; _listLevel = savedLevel;
                isFirstParagraph = false;
            }
        }
    }

    private void RenderParagraphAsListItem(XElement paragraph, StringBuilder html)
    {
        if (paragraph.Name != TextNs + "p" && paragraph.Name != TextNs + "h") { RenderBlock(paragraph, html, isTopLevel: false); return; }
        RenderParagraph(paragraph, html, isTopLevel: true);
    }

    // ── tables ────────────────────────────────────────────────────────────────────────

    private void RenderTable(XElement table, StringBuilder html, bool isTopLevel)
    {
        string? tableStyleName = (string?)table.Attribute(TableNs + "style-name");
        (string tableCss, bool? isRightToLeft) = _styles.TableCss(tableStyleName);
        OdtStyleCascade.OdtBlockPagination? pagination = isTopLevel && _textBoxDepth == 0 ? _styles.PaginationOf("table", tableStyleName) : null;
        WordHtmlText.AppendOpenTag(html, "table", tableCss, null, isRightToLeft, pagination is { } tablePagination ? OpenPagination(html, tablePagination, "table", tableStyleName) : null);
        var widths = new List<string?>();
        CollectColumns(table, widths);
        if (widths.Any(w => w is not null))
        {
            html.Append("<colgroup>");
            foreach (string? width in widths) html.Append(width is null ? "<col>" : "<col style=\"width:" + width + "\">");
            html.Append("</colgroup>");
        }
        var underMerge = new WordRowsUnderMerge();
        foreach ((XElement row, bool isHeaderRow) in Rows(table, isHeader: false))
        {
            underMerge.BeginRow();
            string? rowStyleName = (string?)row.Attribute(TableNs + "style-name");
            int rowHeight = _styles.RowHeightTwips(rowStyleName);
            int rowOpen = html.Length;
            WordTableRowHeight.AppendRowOpen(html, rowHeight);
            // the paged view's row data: a row that may not split (fo:keep-together always) and the rows of table:table-header-rows
            // (ODF 1.3 part 3 9.1.7: repeated on every page the table runs onto)
            string rowAttributes = (_styles.IsRowKeptTogether(rowStyleName) || !WordTableRowHeight.MaySplit(rowHeight) ? " data-cant-split" : "") + (isHeaderRow ? " data-header-row" : "");
            if (rowAttributes.Length > 0) html.Insert(rowOpen + 3, rowAttributes);
            foreach (XElement cell in row.Elements())
            {
                if (cell.Name != TableNs + "table-cell") continue;          // table:covered-table-cell: part of a span
                html.Append("<td");
                if ((int?)cell.Attribute(TableNs + "number-columns-spanned") is > 1 and var columns) html.Append(" colspan=\"").Append(columns).Append('"');
                if ((int?)cell.Attribute(TableNs + "number-rows-spanned") is > 1 and var rows) { html.Append(" rowspan=\"").Append(rows).Append('"'); underMerge.Cell(rows); }
                string cellCss = _styles.CellCss((string?)cell.Attribute(TableNs + "style-name"));
                if (cellCss.Length > 0) html.Append(" style=\"").Append(cellCss).Append('"');
                html.Append('>');
                string? savedLabel = _listLabel; int savedLevel = _listLevel;
                _listLabel = null; _listLevel = -1;
                var content = new StringBuilder();
                (bool wasInContainer, _isInContainer, _paragraphAbove) = (_isInContainer, true, null);
                foreach (XElement child in cell.Elements()) RenderBlock(child, content, isTopLevel: false);
                (_isInContainer, _paragraphAbove) = (wasInContainer, null);
                WordTableRowHeight.AppendCellContent(html, content.ToString(), (int?)cell.Attribute(TableNs + "number-rows-spanned") > 1 ? 0 : rowHeight);
                _listLabel = savedLabel; _listLevel = savedLevel;
                html.Append("</td>");
            }
            underMerge.EndRow(html, rowOpen, hasHeight: rowHeight != 0);
            html.Append("</tr>");
        }
        html.Append("</table>");
        if (pagination is { } after) ClosePagination(html, after);
    }

    /// <summary>table:table-column (number-columns-repeated), also inside column groups / header columns.</summary>
    private void CollectColumns(XElement container, List<string?> widths)
    {
        foreach (XElement child in container.Elements())
        {
            if (child.Name == TableNs + "table-column")
            {
                int repeat = Math.Min(1024, Math.Max(1, (int?)child.Attribute(TableNs + "number-columns-repeated") ?? 1));
                string? width = _styles.ColumnWidthCss((string?)child.Attribute(TableNs + "style-name"));
                for (int i = 0; i < repeat; i++) widths.Add(width);
            }
            else if (child.Name.LocalName is "table-columns" or "table-column-group" or "table-header-columns") CollectColumns(child, widths);
        }
    }

    /// <summary>table:table-row, also inside header rows / row groups / table:table-rows; whether it is a header row.</summary>
    private static IEnumerable<(XElement row, bool isHeader)> Rows(XElement container, bool isHeader)
    {
        foreach (XElement child in container.Elements())
        {
            if (child.Name == TableNs + "table-row") yield return (child, isHeader);
            else if (child.Name.LocalName is "table-rows" or "table-row-group" or "table-header-rows")
                foreach ((XElement row, bool isHeaderRow) in Rows(child, isHeader || child.Name.LocalName == "table-header-rows")) yield return (row, isHeaderRow);
        }
    }
}
