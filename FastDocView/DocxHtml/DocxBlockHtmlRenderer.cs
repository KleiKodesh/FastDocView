using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FastDocView.Docx;
using FastDocView.Html;

namespace FastDocView.DocxHtml;

/// <summary>
/// Renders one body-level block element (w:p, w:tbl, w:sdt, …) or a footnote/endnote body to HTML
/// with resolved formatting. No page layout: paragraphs flow, page and section breaks become thin
/// rules, tabs are real tab characters sized by the paragraph's first tab stop. Note references
/// show the number counted at index time and carry data-note-kind / data-note-number so the host
/// can pair them with the notes delivered alongside the block. Images are placeholders.
/// </summary>
public sealed class DocxBlockHtmlRenderer
{
    /// <summary>The text width (points) of the section of the block being rendered: the column a floating object picks its nearer edge in (0 = unknown).</summary>
    public double ColumnWidthPt { get; set; }
    /// <summary>Where that column starts from the page's left edge (points; -1 = not known).</summary>
    public double ColumnLeftPt { get; set; } = -1;
    /// <summary>The page of what is being rendered: sizes in percent are of it (<see cref="Html.WordRelativeSize"/>).</summary>
    public Html.WordPageBox PageBox { get; set; }
    /// <summary>Set when a drawing's size or side, or a table's place, was worked out from the section's page (a size in percent, an offset across, a table wider than the text): not final while the section is not known.</summary>
    public bool UsedSection { get; set; }
    private static readonly XNamespace W = DocxStyleCascade.W;

    /// <summary>(kind, note id in footnotes.xml/endnotes.xml) → its number and label, or null when unknown.</summary>
    public delegate (int number, string label)? NoteLabelResolver(WordDocumentNoteKind kind, int noteId);

    private readonly DocxStyleCascade _styles;
    private readonly NoteLabelResolver? _noteLabels;
    private readonly Dictionary<XElement, DocxBlockListLabel> _listLabels = new();    // the index-time labels of the block being rendered, by its paragraphs
    private string? _currentNoteLabel;    // inside a note body: the label its w:footnoteRef/w:endnoteRef shows
    private WordDocumentNoteKind _currentNoteKind;
    private string? _tableStyleId;        // inside a table: its style, layered under paragraph styles
    private DocxTableConditions _tableConditions;   // inside a table cell: the table style's conditional parts that apply to it
    private int _textBoxDepth;

    /// <summary>settings.xml compatibility option w:ulTrailSpace: underline the spaces that end a paragraph too.</summary>
    private bool UnderlinesTrailingSpaces => _styles.Compatibility.UnderlinesTrailingSpaces;            // inside a text box paragraphs become block spans (a <p> may not hold a <p>)

    private readonly IReadOnlyDictionary<string, string>? _hyperlinkTargets;   // the main part's r:id -> URL
    private readonly IReadOnlyDictionary<string, string>? _footnoteHyperlinkTargets;   // footnotes.xml.rels (a note's r:ids point there)
    private readonly IReadOnlyDictionary<string, string>? _endnoteHyperlinkTargets;    // endnotes.xml.rels
    private IReadOnlyDictionary<string, string>? _currentHyperlinkTargets;      // the relationships of the part being rendered
    private string? _activeLinkOpenTag;                                         // inside a w:hyperlink or a HYPERLINK field result: its <a> tag
    private Fields.WordFieldStack _fields;                                      // complex fields open here (w:fldChar begin … end, w:fldSimple)

    /// <summary>What fields Word saved without a result are computed from (document properties, bookmarks); null: nothing beyond the code.</summary>
    public Fields.WordFieldContext? FieldContext { get; init; }
    private readonly PictureSource? _pictures;
    private WordDocumentNoteKind? _currentPicturePart;                         // null = the main part; a note kind = that notes part

    /// <summary>A picture's id (for <see cref="IWordWindowedDocument.ReadPicture"/>) by its r:embed in a part (null = the main part, else that notes part); null when the browser cannot show it.</summary>
    public delegate string? PictureSource(WordDocumentNoteKind? part, string relationshipId);

    /// <summary>A part a drawing names by r:id in a part (chart, diagram data / drawing): its type, name and XML; null when absent.</summary>
    public Func<WordDocumentNoteKind?, string, (string Type, string PartName, System.Xml.Linq.XDocument Xml)?>? RelatedPart { get; init; }

    /// <summary>A picture's original size in points by its r:embed in a part (tiled picture fills).</summary>
    public Func<WordDocumentNoteKind?, string, (double WidthPt, double HeightPt)?>? PictureSize { get; init; }

    /// <summary>The id of a picture another part (a diagram drawing) names by r:embed.</summary>
    public Func<string, string, string?>? PartPictureId { get; init; }

    public DocxBlockHtmlRenderer(DocxStyleCascade styles, NoteLabelResolver? noteLabels = null, IReadOnlyDictionary<string, string>? hyperlinkTargets = null,
                                 IReadOnlyDictionary<string, string>? footnoteHyperlinkTargets = null, IReadOnlyDictionary<string, string>? endnoteHyperlinkTargets = null,
                                 PictureSource? pictures = null)
    {
        _pictures = pictures;
        _styles = styles;
        _noteLabels = noteLabels;
        _hyperlinkTargets = hyperlinkTargets;
        _footnoteHyperlinkTargets = footnoteHyperlinkTargets;
        _endnoteHyperlinkTargets = endnoteHyperlinkTargets;
        _fields = new Fields.WordFieldStack();
    }

    private Fields.WordFieldStack NewFieldStack(bool counts)
        => new(FieldContext) { LinkTagOf = HyperlinkFieldTag, Counters = counts ? new Fields.WordFieldSequenceCounters() : null };

    /// <param name="listLabels">The labels counted at index time ("3.", "ב.") of the list items in the block (null, empty: none).</param>
    /// <param name="neighbours">The paragraphs around a body block (read with the window): border groups, deleted paragraph marks and contextual spacing reach across blocks.</param>
    public string Render(XElement block, IReadOnlyList<DocxBlockListLabel>? listLabels = null, DocxBlockNeighbours neighbours = default)
    {
        var html = new StringBuilder(1024);
        if (block.Name == W + "p" && neighbours.Next is not null && (JoinsNextParagraph(block) || IsDropCapJoiningNext(block, neighbours.Next)))
            return "";                                           // its text is drawn at the start of the next block (MergedBefore / drop cap there)
        _blockNeighbours = neighbours;
        SetListLabels(block, listLabels);
        _currentHyperlinkTargets = _hyperlinkTargets;
        _currentPicturePart = null;
        // Fields begun in an earlier block and the field counters there (recorded at index time): a HYPERLINK result that runs
        // on into this block stays a link, a code that runs on stays hidden, a SEQ without a result counts on from there.
        _fields = NewFieldStack(counts: true);
        _fields.Restore(neighbours.OpenFields);
        _drawnFields.Clear();
        _drawnBlock = block;
        if (FieldContext is { } context) context.CurrentParagraph = ParagraphBeingDrawn;
        // code notes per open field, as the RTF renderer: a restored field past its separator has none left, one in its code starts empty
        _instructionNoteReferences.Clear();
        _instructionNoteStarts.Clear();
        for (int i = 0; i < _fields.Depth; i++) _instructionNoteStarts.Push(_fields.Fields[i].IsSeparated ? int.MaxValue : 0);
        // (the body's blocks are put apart by the pages and the flow view, a story's stand in one box)
        if (!_isStory) _paragraphAbove = default;
        Run(RenderBlock(block, html));
        if (!_isStory) _paragraphAbove = default;
        _blockNeighbours = default;
        _activeLinkOpenTag = null;
        _listLabels.Clear();
        (_drawnBlock, _drawnParagraph, _paragraphPlaces) = (null, null, null);
        _paragraphEndOf = null;                                    // keep no element of the rendered block alive
        _paragraphEndTexts.Clear();
        return html.ToString();
    }

    private void SetListLabels(XElement block, IReadOnlyList<DocxBlockListLabel>? labels)
    {
        _listLabels.Clear();
        if (labels is not { Count: > 0 }) return;
        int paragraph = 0, next = 0;
        foreach ((XElement element, _) in DocxBlockParagraphs.In(block))
        {
            if (labels[next].Paragraph == paragraph++) _listLabels[element] = labels[next++];
            if (next == labels.Count) return;
        }
    }

    /// <summary>A footnote/endnote body (the w:footnote / w:endnote element); its w:footnoteRef shows <paramref name="label"/>.</summary>
    public string RenderNote(XElement note, WordDocumentNoteKind kind, string label)
    {
        var html = new StringBuilder(512);
        _currentNoteLabel = label;
        _currentNoteKind = kind;
        // a note's r:ids point into its own part's relationships (footnotes.xml.rels / endnotes.xml.rels)
        _currentHyperlinkTargets = kind == WordDocumentNoteKind.Footnote ? _footnoteHyperlinkTargets : _endnoteHyperlinkTargets;
        _currentPicturePart = kind;
        _fields = NewFieldStack(counts: false);
        _paragraphAbove = default;
        Run(RenderBlocks(note.Elements(), html));
        _activeLinkOpenTag = null;
        _currentNoteLabel = null;
        return html.ToString();
    }

    /// <summary>Plain text of a block.</summary>
    public static string PlainText(XElement block)
    {
        var text = new StringBuilder();
        foreach (XElement element in block.Descendants())
        {
            if (element.Name == W + "t") text.Append(element.Value);
            else if (element.Name == W + "tab") text.Append(' ');
        }
        return text.ToString().Trim();
    }

    // ── the walk ─────────────────────────────────────────────────────────────────────
    // Block content nests without bound (tables in cells, text boxes in runs, tables in text boxes…), so
    // the walk keeps its own stack instead of the call stack: each render step is an iterator that
    // writes its HTML in document order and yields a nested step where the nested content goes; Run
    // finishes that step before resuming the outer one. Any nesting depth renders in order.

    private readonly record struct RenderStep(IEnumerable<RenderStep> Steps);

    private static void Run(IEnumerable<RenderStep> root)
    {
        var stack = new Stack<IEnumerator<RenderStep>>();
        stack.Push(root.GetEnumerator());
        while (stack.Count > 0)
        {
            IEnumerator<RenderStep> top = stack.Peek();
            if (top.MoveNext()) stack.Push(top.Current.Steps.GetEnumerator());
            else stack.Pop().Dispose();
        }
    }

    /// <summary>
    /// Sibling blocks (a cell, a text box, a note, a content control): consecutive paragraphs share border groups, and a
    /// paragraph whose mark is deleted joins the paragraph after it.
    /// </summary>
    /// <param name="startsContainer">These blocks begin a table cell or a text box, or are those of a content control that does: Word drops the automatic spacing before its first paragraph.</param>
    /// <param name="endsContainer">The same of its end, and the spacing after its last paragraph.</param>
    /// <param name="outside">A content control: the blocks around it, which its first and last paragraph stand beside.</param>
    private IEnumerable<RenderStep> RenderBlocks(IEnumerable<XElement> blocks, StringBuilder html, bool startsContainer = false, bool endsContainer = false, Func<int, XElement?>? outside = null)
    {
        if (startsContainer) _paragraphAbove = default;                 // each cell and each text box, of several in one paragraph too, begins anew
        List<XElement> siblings = blocks.ToList();
        var merged = new List<XElement>();
        for (int i = 0; i < siblings.Count; i++)
        {
            int at = i;
            XElement block = siblings[i];
            XElement? next = i + 1 < siblings.Count && siblings[i + 1].Name == W + "p" ? siblings[i + 1] : null;
            if (block.Name == W + "p" && next is not null && JoinsNextParagraph(block))
            {
                merged.Add(block);
                if (IsHiddenWhole(block)) yield return new(RenderHiddenParagraph(block, html));
                continue;
            }
            if (block.Name == W + "p" && next is not null && IsDropCapJoiningNext(block, next)) continue;   // drawn by the next paragraph
            DocxBlockNeighbours outer = _blockNeighbours;
            int firstOfGroup = i - merged.Count;                       // the group starts at the first joined paragraph
            XElement? before = firstOfGroup > 0 && siblings[firstOfGroup - 1].Name == W + "p" ? siblings[firstOfGroup - 1] : null;
            _blockNeighbours = new DocxBlockNeighbours(before, next, merged.Count > 0 ? merged.ToArray() : null,
                                                       IsFirstInContainer: startsContainer && BlockBeside(siblings, firstOfGroup, -1, null) is null,
                                                       IsLastInContainer: endsContainer && BlockBeside(siblings, i, 1, null) is null,
                                                       Beside: direction => BlockBeside(siblings, direction < 0 ? firstOfGroup : at, direction, outside));
            merged.Clear();
            yield return new(RenderBlock(block, html));
            _blockNeighbours = outer;
        }
    }

    /// <summary>A paragraph hidden whole: a place without a line, no room and no caret, that holds its text for the edits, which count by the text of the block.</summary>
    private IEnumerable<RenderStep> RenderHiddenParagraph(XElement paragraph, StringBuilder html)
    {
        html.Append("<p class=\"hidden-paragraph\" style=\"display:none;\">");
        yield return new(RenderInlineChildren(paragraph, html, HiddenBase(paragraph)));
        html.Append("</p>");
    }

    /// <summary>The block that is drawn next to sibling <paramref name="from"/>, above (-1) or below (1) it: markup without content (a bookmark, a proofing mark) is none.</summary>
    internal static XElement? BlockBeside(IReadOnlyList<XElement> siblings, int from, int direction, Func<int, XElement?>? outside)
    {
        for (int i = from + direction; i >= 0 && i < siblings.Count; i += direction)
            if (siblings[i].Name == W + "p" || siblings[i].Name == W + "tbl" || siblings[i].Name == W + "sdt") return siblings[i];
        return outside?.Invoke(direction);
    }

    /// <summary>
    /// The paragraph above (-1) or below (1) that contextual spacing goes by, null when none or a table stands there. LibreOffice does: flowfrm.cxx
    /// <c>lcl_IdenticalStyles</c> compares two text frames; a content control is none there, so the paragraph at its edge is taken.
    /// </summary>
    private static XElement? ParagraphBeside(DocxBlockNeighbours neighbours, int direction)
    {
        XElement? beside = neighbours.Beside?.Invoke(direction);
        while (beside is not null && beside.Name == W + "sdt")
        {
            List<XElement> inside = beside.Element(W + "sdtContent")?.Elements().ToList() ?? [];
            beside = BlockBeside(inside, direction < 0 ? inside.Count : -1, direction, null);
        }
        return beside?.Name == W + "p" ? beside : null;
    }

    private void ResolveContextualSpacing(WordParagraphFormatting formatting, DocxBlockNeighbours neighbours)
    {
        XElement? above = ParagraphBeside(neighbours, -1), below = ParagraphBeside(neighbours, 1);
        static string? StyleIdOf(XElement paragraph) => (string?)paragraph.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val");
        bool IsSameStyle(XElement? beside) => beside is not null && _styles.StyleKeyOf(StyleIdOf(beside)) == formatting.StyleKey;
        formatting.ResolveContextualSpacing(IsSameStyle(above), IsSameStyle(below), !_styles.Compatibility.DoesNotUseHtmlParagraphAutoSpacing,
                                            () => _styles.ResolveParagraph(StyleIdOf(above!), above!.Element(W + "pPr"), _tableStyleId, _tableConditions).IsContextualSpacing);
    }

    private DocxBlockNeighbours _blockNeighbours;      // the paragraphs around the paragraph being rendered
    private WordParagraphsAbove _paragraphAbove;    // the paragraph drawn right above in the same cell, text box, note or block
    private int _cellDepth;                              // > 0 inside a table cell
    private bool _isTrimmingTrailingSpaces;              // the current paragraph drops its trailing spaces (table cell, compatibility mode 11-14)

    private void ResolveAutoSpacing(WordParagraphFormatting formatting, DocxBlockNeighbours neighbours)
        => formatting.ResolveAutoSpacing(!_styles.Compatibility.DoesNotUseHtmlParagraphAutoSpacing, neighbours.IsFirstInContainer, neighbours.IsLastInContainer,
                                         () => IsSameList(formatting, neighbours.Previous), () => IsSameList(formatting, neighbours.Next));

    private bool IsSameList(WordParagraphFormatting formatting, XElement? neighbour)
    {
        if (formatting.NumberingId <= 0 || neighbour is null) return false;
        XElement? pPr = neighbour.Element(W + "pPr");
        return _styles.ResolveParagraph((string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val"), pPr, _tableStyleId, _tableConditions).NumberingId == formatting.NumberingId;
    }

    /// <summary>Whether the paragraph's first content is a page or column break (w:br type="page" / "column").</summary>
    private static bool StartsWithPageOrColumnBreak(XElement paragraph)
    {
        foreach (XElement element in paragraph.Descendants())
        {
            string name = element.Name.LocalName;
            if (name == "br") return (string?)element.Attribute(W + "type") is "page" or "column";
            if (name is "t" or "tab" or "ptab" or "cr" or "sym" or "drawing" or "pict" or "object" or "footnoteReference" or "endnoteReference" or "noBreakHyphen")
                return false;
        }
        return false;
    }

    /// <summary>
    /// A paragraph that gives the next one its text: its mark is a tracked deletion or move-away (pPr/rPr/w:del or w:moveFrom) - in Word's final view its text joins the paragraph after it, which keeps its own paragraph
    /// properties (Open-Xml-PowerTools AcceptDeletedAndMoveFromParagraphMarks: the merged paragraph takes the last paragraph's pPr) - or it is hidden whole (<see cref="IsHiddenWhole"/>).
    /// </summary>
    public bool JoinsNextParagraph(XElement paragraph)
        => paragraph.Element(W + "pPr")?.Element(W + "rPr") is { } markProperties && (markProperties.Element(W + "del") is not null || markProperties.Element(W + "moveFrom") is not null) || IsHiddenWhole(paragraph);

    /// <summary>
    /// A paragraph whose mark and text are hidden (w:vanish, their own or a style's, as Word's "z-Top of Form"): nothing is left of it, no line and no space (Word 16: scripts/word-hidden-paragraphs-probe.ps1); one whose mark is
    /// not hidden keeps its line. One of shown text with a hidden mark (a style separator) has its own line here (NOTES.md "Hidden paragraphs").
    /// </summary>
    private bool IsHiddenWhole(XElement paragraph)
    {
        WordRunFormatting style = HiddenBase(paragraph);
        bool IsHidden(XElement? properties)
            => properties?.Element(W + "vanish") is { } vanish ? DocxStyleCascade.IsOn(vanish.Attribute(W + "val"))
               : (properties?.Element(W + "rStyle") is null ? style : _styles.ResolveRun(style, properties)).Toggles.IsOn(WordToggleProperty.Vanish);
        if (!IsHidden(paragraph.Element(W + "pPr")?.Element(W + "rPr"))) return false;
        foreach (XElement part in paragraph.Descendants())
            if (part.Name.LocalName == "oMath" || part.Name == W + "r" && IsRenderedRun(part, paragraph) && !IsHidden(part.Element(W + "rPr")) && part.Elements().Any(child => child.Name.LocalName is not ("rPr" or "lastRenderedPageBreak" or "delText")))
                return false;
        return true;
    }
    /// <summary>What the runs of a paragraph hidden whole go by: its own style, not that of the paragraph its text joins.</summary>
    private WordRunFormatting HiddenBase(XElement paragraph) => _styles.ResolveParagraphStyle((string?)paragraph.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val")).RunFormatting;

    /// <summary>The drop-cap formatting of a framed initial paragraph (w:framePr dropCap, direct or from its style), or null.</summary>
    private WordParagraphFormatting? DropCapOf(XElement? paragraph)
    {
        if (paragraph is null || paragraph.Name != W + "p") return null;
        XElement? pPr = paragraph.Element(W + "pPr");
        string? styleId = (string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val");
        if (pPr?.Element(W + "framePr") is null && !_styles.HasDropCapStyle(styleId)) return null;
        WordParagraphFormatting formatting = _styles.ResolveParagraph(styleId, pPr, _tableStyleId, _tableConditions, null);
        return formatting.DropCapLines > 0 ? formatting : null;
    }

    /// <summary>
    /// A drop-cap frame paragraph followed by a text paragraph is drawn inside that paragraph (LibreOffice
    /// DomainMapper_Impl.cxx finishParagraph: the saved DropCap goes onto the next, unframed paragraph). Two drop caps in a
    /// row ("old _and_ new DropCap must not occur") keep the first as an ordinary paragraph.
    /// </summary>
    private bool IsDropCapJoiningNext(XElement paragraph, XElement next) => DropCapOf(paragraph) is not null && DropCapOf(next) is null;

    private WordParagraphFrame? FrameOf(XElement? paragraph)
    {
        XElement? pPr = paragraph?.Element(W + "pPr");
        return paragraph is null ? null : _styles.ResolveParagraph((string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val"), pPr, _tableStyleId, _tableConditions).Frame;
    }

    /// <summary>The border group key of a neighbouring paragraph (resolved in the same table context), or null.</summary>
    private string? BorderGroupKeyOf(XElement? paragraph)
    {
        if (paragraph is null) return null;
        XElement? pPr = paragraph.Element(W + "pPr");
        return _styles.ResolveParagraph((string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val"), pPr, _tableStyleId, _tableConditions).BorderGroupKey;
    }

    private bool _isStory;
    private Dictionary<XElement, string>? _storyFrames;    // a header's or footer's: the first paragraph of each frame, and what opens it
    private readonly HashSet<XElement> _frameEnds = [];

    /// <summary>
    /// The frames of a header or footer that is about to be rendered: which paragraphs begin and end one. Those in content controls count (their text is the story's), those in
    /// tables do not (LibreOffice DomainMapper_Impl.cxx CheckUnregisteredFrameConversion). A story is short and drawn whole; the body's blocks, drawn one by one, stay in the text.
    /// </summary>
    public void FindStoryFrames(IEnumerable<XElement> blocks)
    {
        _isStory = true;
        _storyFrames = null;
        _frameEnds.Clear();
        List<XElement> drawn = [];
        void Collect(IEnumerable<XElement> elements)
        {
            foreach (XElement element in elements)
                if (element.Name == W + "sdt") Collect(element.Element(W + "sdtContent")?.Elements() ?? []);
                else if (element.Name == W + "tbl" || element.Name == W + "p" && !JoinsNextParagraph(element)) drawn.Add(element);   // (that one is drawn in the next)
        }
        Collect(blocks);
        foreach ((int first, int last, string open) in WordParagraphFrame.OfStory(drawn.ConvertAll(block => (block.Name == W + "p" ? StoryFormatting(block) : null, block.Descendants(W + "t").Any())),
                                                                                  ColumnWidthPt, PageBox.TextTopPt, textGoesRound: _styles.Compatibility.CompatibilityMode >= 15))
        {
            (_storyFrames ??= [])[drawn[first]] = open;
            _frameEnds.Add(drawn[last]);
        }
    }

    private WordParagraphFormatting StoryFormatting(XElement paragraph)
        => _styles.ResolveParagraph((string?)paragraph.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val"), paragraph.Element(W + "pPr"), null, default);

    private IEnumerable<RenderStep> RenderBlock(XElement block, StringBuilder html)
    {
        if (block.Name == W + "p")
        {
            if (_storyFrames?.TryGetValue(block, out string? open) == true) html.Append(open);
            // (right before a table too nothing is left of a hidden one: the same probe. The last one of a cell or of the body stays)
            bool mayBeGone = _blockNeighbours.Next is null && _blockNeighbours.Beside?.Invoke(1)?.Name == W + "tbl" && JoinsNextParagraph(block);
            int start = html.Length;
            yield return new(RenderParagraph(block, html));
            if (mayBeGone)
            {
                string drawn = html.ToString(start, html.Length - start);
                int inside = drawn.IndexOf('>') + 1, end = drawn.LastIndexOf("</", StringComparison.Ordinal);
                if (end >= inside && !WordDrawnHtml.DrawsSomething(drawn.Substring(inside, end - inside))) html.Length = start;
            }
            if (_frameEnds.Contains(block)) html.Append(WordParagraphFrame.Close);
        }
        else if (block.Name == W + "tbl") yield return new(RenderTable(block, html));
        else if (block.Name == W + "sdt")
        {
            XElement? content = block.Element(W + "sdtContent");
            if (content is not null) yield return new(RenderBlocks(content.Elements(), html, _blockNeighbours.IsFirstInContainer, _blockNeighbours.IsLastInContainer, _blockNeighbours.Beside));
        }
        // w:sectPr, bookmarks, proofing marks and other body children render nothing.
    }

    private IEnumerable<RenderStep> RenderParagraph(XElement paragraph, StringBuilder html)
    {
        _drawnParagraph = paragraph;
        XElement? pPr = paragraph.Element(W + "pPr");
        string? styleId = (string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val");
        DocxListLabel? listLabel = _listLabels.TryGetValue(paragraph, out DocxBlockListLabel counted) ? counted.Label : null;
        XElement? levelProperties = listLabel is { } listed ? LevelParagraphProperties(listed.LevelParagraphXml) : null;
        WordParagraphFormatting formatting = _styles.ResolveParagraph(styleId, pPr, _tableStyleId, _tableConditions, levelProperties);
        DocxBlockNeighbours neighbours = _blockNeighbours;
        _blockNeighbours = default;                                  // nested blocks (text boxes) start fresh
        ResolveAutoSpacing(formatting, neighbours);
        // Compatibility mode 15+: a paragraph that starts with a page / column break has no space before (LibreOffice
        // DomainMapper.cxx: deferred break on the first run → top margin 0 when GetWordCompatibilityMode() > 14).
        if (_styles.Compatibility.CompatibilityMode > 14 && _styles.Compatibility.HasCompatibilityMode && StartsWithPageOrColumnBreak(paragraph))
            formatting.SpaceBeforeTwips = 0;
        // Compatibility mode 11-14 (stated in settings.xml): trailing spaces, tabs and no-break spaces of a table-cell
        // paragraph are removed (LibreOffice DomainMapper_Impl, tdf#77417: 0 < mode <= 14 inside a table).
        bool outerTrimming = _isTrimmingTrailingSpaces;
        _isTrimmingTrailingSpaces = _cellDepth > 0 && _styles.Compatibility.HasCompatibilityMode && _styles.Compatibility.CompatibilityMode <= 14;
        if (formatting.BorderGroupKey is { } borderGroup)
        {
            formatting.IsBorderJoinedAbove = BorderGroupKeyOf(neighbours.Previous) == borderGroup;
            formatting.IsBorderJoinedBelow = BorderGroupKeyOf(neighbours.Next) == borderGroup;
        }
        if (formatting.Frame is { IsInline: false } frame && _storyFrames is null && _cellDepth == 0 && _textBoxDepth == 0)
        {
            formatting.BodyFrame = frame;
            formatting.SharesFrame = frame.Equals(FrameOf(neighbours.Previous)) || frame.Equals(FrameOf(neighbours.Next));
            formatting.BodyFrameTextLeftPt = PageBox.TextLeftPt;
        }
        if (formatting.IsContextualSpacing)
            ResolveContextualSpacing(formatting, neighbours);
        bool hasFrames = _isStory && _cellDepth == 0 && _textBoxDepth == 0;
        WordParagraphsAbove paragraphsAbove = _paragraphAbove;
        formatting.AddSpaceOf(paragraphsAbove.Of(formatting, hasFrames), !_styles.Compatibility.DoesNotUseHtmlParagraphAutoSpacing);
        _paragraphAbove = default;                                      // (a text box in it begins anew)
        formatting.IsHyphenated = _styles.Compatibility.IsAutoHyphenation && !formatting.IsAutoHyphenationSuppressed;
        XElement? dropCapParagraph = formatting.DropCapLines == 0 && DropCapOf(neighbours.Previous) is not null ? neighbours.Previous : null;
        int headingLevel = formatting.OutlineLevel is >= 0 and <= 8 ? formatting.OutlineLevel + 1 : _styles.HeadingLevelOf(styleId);
        string tag = _textBoxDepth > 0 ? "span" : headingLevel is >= 1 and <= 6 ? "h" + headingLevel : "p";
        formatting.RunFormatting.IsParagraphShapedAsComplexScript = formatting.IsRightToLeft;
        formatting.DefaultTabStopTwips = _styles.Compatibility.DefaultTabStopTwips;
        string css = formatting.ToCss() + (_textBoxDepth > 0 ? "display:block;" : "");
        // The paragraph mark's own run properties (pPr/rPr) format the list label and give an empty paragraph its height.
        // Resolved only when used: for a label, or when the paragraph is empty.
        bool hasLabel = listLabel is { Text.Length: > 0 };
        bool isEmpty = pPr?.Element(W + "rPr") is not null && !HasVisibleContent(paragraph);
        WordRunFormatting? mark = hasLabel || isEmpty ? _styles.ResolveRun(formatting.RunFormatting, pPr?.Element(W + "rPr")) : null;
        int markSize = isEmpty ? mark!.EffectiveFontSizeHalfPoints : 0;
        if (markSize > 0 && markSize != formatting.RunFormatting.EffectiveFontSizeHalfPoints)
            css += "font-size:" + (markSize / 2.0).ToString("0.#", CultureInfo.InvariantCulture) + "pt;";

        int outerInlineDepth = _openInline.Count;
        (bool wasInsideRun, _isInsideRun) = (_isInsideRun, false);  // a text box's paragraph, in a run of a ruby too, has its own runs
        // Word stretches a justified line that ends in a manual line break (LibreOffice: DoNotJustifyLinesWithManualBreak is
        // off unless settings.xml has doNotExpandShiftReturn). CSS justifies a line before a forced break by text-align-last,
        // which would also stretch the paragraph's real last line — so the lines up to the last manual break go in a block of
        // their own with text-align-last:justify, and the rest stays an ordinary last line.
        XElement? outerJustifiedBreak = _justifiedBreak;
        _justifiedBreak = _textBoxDepth == 0 && formatting.Alignment == WordParagraphAlignment.Justify
                          && !_styles.Compatibility.DoesNotExpandShiftReturn ? LastManualBreak(paragraph) : null;

        // keep-with-next, keep-lines, widow control, page break before: data for the paged view (docs/paged-view/PAGINATION-CONTRACT.md
        // §3); a text box paragraph is not in the page flow
        string? attributes = formatting.ParagraphAttributes;
        if (_textBoxDepth == 0 && DocxStyleCascade.PaginationAttributes(_styles.ResolvePagination(styleId, pPr, _tableStyleId, _tableConditions, levelProperties)) is { } pagination)
            attributes = attributes is null ? pagination : attributes + " " + pagination;
        if (_textBoxDepth == 0 && AfterEnterAttributes(formatting, styleId, pPr, levelProperties, dropCapParagraph is not null) is { } afterEnter)
            attributes = attributes is null ? afterEnter : attributes + " " + afterEnter;
        // the multiple in the line height, for the app's page, which draws another line spacing at the key
        if (_textBoxDepth == 0 && formatting.HasAutoLineHeight && formatting.LineSpacingTwipsOrAuto is > 0 and not 240)
            attributes = (attributes is null ? "" : attributes + " ") + "data-line=\"" + formatting.LineSpacingTwipsOrAuto.ToString(CultureInfo.InvariantCulture) + "\"";
        int tagStart = html.Length;
        double outerLineEm = _paragraphLineEm;                     // a paragraph inside this one (a text box) keeps its own
        _paragraphLineEm = 0;
        RunLinePlan outerRunLines = _runLines;
        // (of one hidden whole nothing stands here: what this block draws is its own text, and is typed in)
        List<XElement> joinedBefore = neighbours.MergedBefore?.Where(joined => !IsHiddenWhole(joined)).ToList() ?? [];
        _runLines = PlanRunLines([.. joinedBefore, paragraph], formatting);
        string outerRightToLeftLook = _rightToLeftLook;
        _rightToLeftLook = formatting.IsRightToLeft && _textBoxDepth == 0 ? ClearedLook(RightToLeftAlone, null, formatting.RunFormatting) : "";
        if (_rightToLeftLook.Length > 0) attributes = (attributes is null ? "" : attributes + " ") + ClearedAttribute(_rightToLeftLook).TrimStart();
        WordHtmlText.AppendOpenTag(html, tag, css, _textBoxDepth > 0 ? "text-box-paragraph" : null, formatting.IsRightToLeft, attributes);
        _isParagraphRightToLeft = formatting.IsRightToLeft;
        _baselineShift = 0;
        if (_justifiedBreak is not null) html.Append("<span class=\"justified-lines\" style=\"display:block;text-align-last:justify\">");
        if (listLabel is { Text.Length: > 0 } label)
        {
            // Word draws the number with the mark's formatting plus the level's rPr (§17.9.6), then the level's suffix (§17.9.28).
            // the Latin or complex-script set by the label's characters and the paragraph's direction (WordListLabelScript;
            // a recoded symbol bullet is judged by its symbol code, strong left-to-right)
            bool usesComplexScript = !DocxStyleCascade.IsLatinLabel(label.LevelCss) && WordListLabelScript.UsesComplexScript(label.Text, formatting.IsRightToLeft);
            WordRunFormatting labelMark = mark!;
            if (labelMark.UsesComplexScriptProperties != usesComplexScript)
            {
                labelMark = WordListLabelScript.WithScript(labelMark, usesComplexScript);
                DocxStyleCascade.ResolveToggles(labelMark);
            }
            if (label.IsOnBaseline && formatting.RunFormatting.HasBaselineShift) labelMark = labelMark.WithoutBaselineShift();
            string levelCss = DocxStyleCascade.LevelCssFor(label.LevelCss, usesComplexScript);
            string labelCss = labelMark.ToCssInParagraph(formatting.RunFormatting) + levelCss;
            string labelAttributes = LabelAttributes(levelCss, labelMark.HiddenSize(formatting.RunFormatting));
            // in a paragraph without a strut (PlanRunLines) the label is part of its first line like a run: its own line-height
            if (!labelCss.Contains("line-height"))
            {
                // an exact line is its value whatever stands in it (itrform2.cxx SwTextFormatter::CalcRealHeight, Fix), also where the text itself is all in the paragraph's face
                if (formatting.HasExactLines) labelCss = "line-height:0;" + labelCss;
                else if (_runLines.Multiple > 0)
                {
                    // the face drawn: the last font-family of the label's css (the level's own font, else the mark's)
                    int family = labelCss.LastIndexOf("font-family:'", StringComparison.Ordinal);
                    string? face = family >= 0 && labelCss.IndexOf('\'', family + 13) is var close and > 0 ? labelCss.Substring(family + 13, close - family - 13) : labelMark.EffectiveFontName;
                    labelCss = "line-height:" + (_runLines.Multiple * WordParagraphFormatting.SingleLineHeightEmOf(face)).ToString(WordParagraphFormatting.LineHeightEmFormat, CultureInfo.InvariantCulture) + ";" + labelCss;
                }
            }
            WordListLabelSuffix suffix = label.Suffix switch { DocxListLabelSuffix.Space => WordListLabelSuffix.Space, DocxListLabelSuffix.Nothing => WordListLabelSuffix.Nothing, _ => WordListLabelSuffix.Tab };
            WordListLabelHtml.Append(html, label.Text, labelCss.Length > 0 ? labelCss : null, suffix, formatting, _styles.Compatibility.DefaultTabStopTwips, label.Alignment, legacy: label.Legacy,
                                     paragraphInBlock: ReferenceEquals(paragraph, _drawnBlock) ? null : counted.Paragraph, attributes: labelAttributes);
        }
        if (dropCapParagraph is not null)
        {
            // The initial's runs keep their font and color but not the size and raised position Word gives them to fill the
            // frame: the drop-cap span sizes the initial (LibreOffice resets CharHeight / CharEscapement the same way).
            WordDropCapHtml.Open(html, DropCapOf(dropCapParagraph)!);
            _isInDropCap = true;
            yield return new(RenderInlineChildren(dropCapParagraph, html, formatting.RunFormatting));
            _isInDropCap = false;
            WordDropCapHtml.Close(html);
        }
        int contentStart = html.Length;
        foreach (XElement joined in joinedBefore)                           // paragraphs whose deleted marks joined them to this one
            yield return new(RenderInlineChildren(joined, html, formatting.RunFormatting));
        WordRunFormatting? outerBreakRun = _lastBreakRun;
        yield return new(RenderInlineChildren(paragraph, html, formatting.RunFormatting));
        if (WordLastLineHtml.EndsWithBreak(html, contentStart, out int lineAt)) AppendLastLine(html, lineAt, formatting.RunFormatting, pPr?.Element(W + "rPr"));
        _lastBreakRun = outerBreakRun;
        if (WordEmptyRunHtml.PlacesAtEnd(html) <= contentStart && _textBoxDepth == 0 && joinedBefore.Count == 0 && !HasVisibleContent(paragraph)) AppendTypedLook(html, paragraph, formatting.RunFormatting, pPr?.Element(W + "rPr"));
        if (_justifiedBreak is not null) html.Append("</span>");      // after-justified-lines (or justified-lines when the break was not reached)
        _justifiedBreak = outerJustifiedBreak;
        _isInsideRun = wasInsideRun;
        _isTrimmingTrailingSpaces = outerTrimming;
        _openInline.RemoveRange(outerInlineDepth, _openInline.Count - outerInlineDepth);
        // auto line spacing: a multiple of the largest single line of the text's faces (the mark's when it has none); exact spacing
        // over runs of line-height 0 keeps the tag's exact value
        if (_runLines.ExactLineCss is null) formatting.SetAutoLineHeight(html, tagStart, _runLines.Multiple > 0 ? _runLines.StrutEm : _paragraphLineEm > 0 ? _paragraphLineEm
                                                     : WordParagraphFormatting.SingleLineHeightEmOf((mark ?? formatting.RunFormatting).EffectiveFontName));
        _paragraphLineEm = outerLineEm;
        _runLines = outerRunLines;
        _rightToLeftLook = outerRightToLeftLook;
        html.Append("</").Append(tag).Append('>');
        _paragraphAbove = paragraphsAbove.Then(formatting, hasFrames);

        // A w:sectPr inside pPr ends a section: in a flow view that is a rule, not a new page.
        if (pPr?.Element(W + "sectPr") is not null && _textBoxDepth == 0) html.Append("<hr class=\"section-break\">");
    }

    /// <summary>
    /// What the second half of the paragraph has otherwise after an Enter (DocxParagraphEditor.Split), for a host that draws the Enter itself before the file has it: data-enter-pagination -
    /// its pagination attributes without the "data-" (what the paragraph says itself stays with the first half); data-enter-space="none" -
    /// no space between the halves (contextual spacing): the first has no margin-bottom, the second no margin-top, everything else of the two margins stays; not where the empty second half gets another style ("end");
    /// data-enter-read - only the file tells how the halves look: "always" (a box or a frame joined over both, automatic spacing, an initial), "end" (an empty second half gets the style's next one).
    /// Null: a copy of the paragraph is right.
    /// </summary>
    private string? AfterEnterAttributes(WordParagraphFormatting formatting, string? styleId, XElement? pPr, XElement? levelProperties, bool hasInitial)
    {
        if (formatting.BorderGroupKey is not null || formatting.BodyFrame is not null || formatting.IsSpaceBeforeAuto || formatting.IsSpaceAfterAuto || formatting.DropCapLines > 0 || hasInitial) return "data-enter-read=\"always\"";
        string? attributes = _styles.NextStyleOf(styleId) is null ? null : "data-enter-read=\"end\"";
        void Add(string attribute) => attributes = attributes is null ? attribute : attributes + " " + attribute;
        if (pPr is not null && (pPr.Element(W + "pageBreakBefore") ?? pPr.Element(W + "keepNext") ?? pPr.Element(W + "keepLines")) is not null)
        {
            DocxParagraphPagination Of(bool isAfterEnter) => _styles.ResolvePagination(styleId, pPr, _tableStyleId, _tableConditions, levelProperties, isAfterEnter) & ~DocxParagraphPagination.WidowControlOff;
            if (Of(true) is var after && after != Of(false)) Add("data-enter-pagination=\"" + (DocxStyleCascade.PaginationAttributes(after)?.Replace("data-", "") ?? "") + "\"");
        }
        // both halves have this one's style and setting (WordParagraphFormatting.ResolveContextualSpacing)
        if (formatting.IsContextualSpacing) Add("data-enter-space=\"none\"");
        return attributes;
    }

    private readonly Dictionary<string, XElement?> _levelParagraphProperties = new(StringComparer.Ordinal);   // one per numbering level

    private WordRunFormatting? _lastBreakRun;                    // the last manual break's run; null: in a link or a field (text typed after it is outside)

    /// <summary>Whether text in the two formattings stands in lines of one height, on the baseline.</summary>
    private static bool HasSameLine(WordRunFormatting one, WordRunFormatting other)
        => one.EffectiveFontSizeHalfPoints == other.EffectiveFontSizeHalfPoints && string.Equals(one.EffectiveFontName, other.EffectiveFontName, StringComparison.OrdinalIgnoreCase)
           && !one.IsSuperscript && !one.IsSubscript && !other.IsSuperscript && !other.IsSubscript && one.PositionHalfPoints == other.PositionHalfPoints;

    /// <summary>
    /// The empty line after the break that ends the paragraph (<see cref="WordLastLineHtml"/>), as high as the paragraph mark's formatting makes it. Text typed there
    /// takes the break's run (DocxRunEditor: the run before the place), so the line stands in that run where the two make lines of one height; else after it, and
    /// the app lets the file say what the text typed there looks like.
    /// </summary>
    private void AppendLastLine(StringBuilder html, int lineAt, WordRunFormatting paragraphBase, XElement? markProperties)
    {
        WordRunFormatting mark = markProperties is null ? paragraphBase : _styles.ResolveRun(paragraphBase, markProperties);
        if (_lastBreakRun is { } run && HasSameLine(run, mark)) { html.Insert(WordLastLineHtml.InRunAt(html, lineAt), WordLastLineHtml.Filler); return; }
        WordLastLineHtml.RemoveEmptyRuns(html, lineAt);
        string css = WordLastLineHtml.MarkCss(mark, paragraphBase);
        if (_runLines.ExactLineCss is { } exact) css = exact + css;
        else if (_runLines.Multiple > 0)
            css = "line-height:" + (_runLines.Multiple * WordParagraphFormatting.SingleLineHeightEmOf(mark.EffectiveFontName)).ToString(WordParagraphFormatting.LineHeightEmFormat, CultureInfo.InvariantCulture) + ";" + css;
        html.Append(WordLastLineHtml.Apart(css));
    }

    private XElement? LevelParagraphProperties(string xml)
    {
        if (xml.Length == 0) return null;
        if (!_levelParagraphProperties.TryGetValue(xml, out XElement? element))
        {
            try { element = XElement.Parse(xml); }
            catch (System.Xml.XmlException) { element = null; }       // a damaged index entry costs the level indents, not the block
            _levelParagraphProperties[xml] = element;
        }
        return element;
    }

    /// <summary>Whether a paragraph draws anything besides its mark (text, tabs, breaks, symbols, drawings, note references).</summary>
    private static bool HasVisibleContent(XElement paragraph)
    {
        foreach (XElement element in paragraph.Descendants())
        {
            string name = element.Name.LocalName;
            if (name is "t" or "tab" or "ptab" or "br" or "cr" or "sym" or "drawing" or "pict" or "object" or "footnoteReference" or "endnoteReference" or "noBreakHyphen" or "oMath")
                return true;
        }
        return false;
    }

    private IEnumerable<RenderStep> RenderInlineChildren(XElement container, StringBuilder html, WordRunFormatting paragraphBase)
    {
        foreach (XElement child in container.Elements())
        {
            string name = child.Name.LocalName;
            int from = html.Length;
            switch (name)
            {
                case "r": yield return new(RenderRun(child, html, paragraphBase)); break;
                case "fldSimple":
                    yield return new(RenderSimpleField(child, html, paragraphBase));
                    break;
                case Docx.DocxNoteFields.DrawnStart: _drawnFields.Push((html.Length, Docx.DocxNoteFields.DrawnClass)); break;
                case Docx.DocxNoteFields.DrawnRangeStart: _drawnFields.Push((html.Length, Docx.DocxNoteFields.DrawnRangeClass)); break;
                case Docx.DocxNoteFields.DrawnEnd when _drawnFields.Count > 0:
                {
                    // (one whose drawing is not whole elements gets none: the page does not type in that paragraph)
                    (int start, string drawnClass) = _drawnFields.Pop();
                    if (ShownFields is { } shown && drawnClass == Docx.DocxNoteFields.DrawnClass && child.Ancestors().Contains(_drawnBlock)) shown.Add(ShownText(html.ToString(start, html.Length - start)));
                    if (!Docx.DocxNoteFields.IsWholeElements(html.ToString(start, html.Length - start))) break;
                    html.Insert(start, $"<span class=\"{drawnClass}\">").Append("</span>");
                    break;
                }
                case "hyperlink" when LinkOpenTagOf(child) is { } linkTag:
                {
                    string? outerLink = _activeLinkOpenTag;
                    _activeLinkOpenTag = linkTag;
                    yield return new(RenderInlineChildren(child, html, paragraphBase));
                    _activeLinkOpenTag = outerLink;
                    break;
                }
                case "bookmarkStart" when (string?)child.Attribute(W + "name") is { Length: > 0 } bookmark && !bookmark.StartsWith("_GoBack", StringComparison.Ordinal):
                    html.Append("<span class=\"bookmark\" id=\"").Append(WordHtmlText.Encode(BookmarkElementId(bookmark))).Append("\"></span>");
                    break;
                case "hyperlink": case "ins": case "moveTo": case "smartTag": case "sdt": case "customXml": case "dir": case "bdo":
                    XElement inner = name == "sdt" ? child.Element(W + "sdtContent") ?? child : child;
                    yield return new(RenderInlineChildren(inner, html, paragraphBase));
                    break;
                case "AlternateContent":
                    if (ChosenAlternative(child) is { } chosen) yield return new(RenderInlineChildren(chosen, html, paragraphBase));
                    break;
                case "oMath" or "oMathPara" when WordOfficeMathHtml.IsMathZone(child):
                    // Office Math (ECMA-376 22.1) as MathML; a math run's w:rPr resolves like any run's
                    WordOfficeMathHtml.Append(html, child, runProperties => MathRunCss(paragraphBase, runProperties), _styles.Compatibility.Math);
                    break;
                // Tracked changes show as Word's "final" view: w:del / w:moveFrom hidden, w:ins / w:moveTo shown.
                // w:pPr, bookmarks, proofErr, commentRange, move ranges… render nothing.
            }
            MarkPlace(child, html, from);
        }
    }

    /// <summary>
    /// On what is drawn of a thing that has a place of its own in the text but no length there (a picture, a symbol, a control, an insertion: <see cref="Docx.DocxRangeContent.Item.HasPlace"/>), nothing drawn too: the page
    /// counts these beside a caret. The attribute last in the tag of the one element drawn when that has others (a bare tag, a ruby's, is known by its literal), else what is drawn is in an element of this name, which has no look: a view that is not edited takes both out by a pattern
    /// (<c>&lt;/?fdv-place&gt;</c>, <c> data-place&gt;</c>) and has the HTML as it is without them, its text not cut (the app's censoring reads from tag to tag).
    /// One that shows letters no press beside it takes (<see cref="Docx.DocxRangeContent.Item.IsKept"/>) says so: <c>&lt;fdv-place kept&gt;</c>, <c> data-place="kept"&gt;</c>.
    /// </summary>
    internal const string PlaceAttribute = "data-place", PlaceElement = "fdv-place";

    /// <summary>Asked for (a key that deletes beside one): how many of the things drawn since show anything.</summary>
    internal int? DrawnPlaces { get; set; }

    private void MarkPlace(XElement thing, StringBuilder html, int from)
    {
        if (thing.Attribute(Docx.DocxRangeContent.DrawnAttribute) is not { } marked) return;
        string drawn = html.ToString(from, html.Length - from);
        bool isDrawn = (DrawnPlaces is not null || marked.Value == Docx.DocxRangeContent.DrawnKept) && !_openInline.Exists(around => around.open.Contains(WordDrawnHtml.HiddenCss)) && WordDrawnHtml.DrawsSomething(drawn);
        if (isDrawn) DrawnPlaces++;
        // (not whole: its letters, which are none of the paragraph's as an edit counts it, keep the page from typing there)
        if (!Docx.DocxNoteFields.IsWholeElements(drawn, out bool isOne)) return;
        bool isKept = marked.Value == Docx.DocxRangeContent.DrawnKept && isDrawn;
        int tagEnd = drawn.IndexOf('>');      // (the renderer writes no '>' in an attribute, nor "/>": WordHtmlText.Encode)
        if (!isOne || drawn.IndexOf(' ', 0, tagEnd) < 0) { html.Insert(from, $"<{PlaceElement}{(isKept ? " kept" : "")}>").Append($"</{PlaceElement}>"); return; }
        html.Insert(from + tagEnd, " " + PlaceAttribute + (isKept ? "=\"kept\"" : ""));
    }

    /// <summary>
    /// In a paragraph that draws nothing, the element of the run its first letter goes into (DocxParagraphEditor.RunAt: the first one; without one the letter has the mark's look): a host that
    /// draws the key itself types in it. An empty inline element alone in a paragraph makes no line (CSS 2 9.4.2), so the paragraph's own line stays its height.
    /// </summary>
    private void AppendTypedLook(StringBuilder html, XElement paragraph, WordRunFormatting paragraphBase, XElement? markProperties)
    {
        XElement? run = paragraph.Descendants(W + "r").FirstOrDefault();
        if (run is null ? markProperties is null : run.Parent != paragraph) return;      // (in a link or a content control: the text goes beside it, or not as a run of its own)
        WordRunFormatting look = _styles.ResolveRun(paragraphBase, run is null ? markProperties : run.Element(W + "rPr"));
        if (look.IsHidden) return;
        string css = look.ToCssInParagraph(paragraphBase, WordDecorationOutput.StrikeOnly) + WordHtmlText.RunDirectionCss(look.IsRightToLeft, _isParagraphRightToLeft), underline = look.UnderlineCss();
        if (css.Length > 0) html.Append("<span style=\"").Append(css).Append("\">");
        if (underline.Length > 0) html.Append("<span style=\"").Append(underline).Append("\"></span>");
        if (css.Length > 0) html.Append("</span>");
    }

    private bool _isInDropCap;              // rendering a drop-cap frame paragraph's runs inside the next paragraph
    private bool _isParagraphRightToLeft;   // the paragraph being rendered: a right-to-left run in a left-to-right one is embedded

    // (the app's page writes the same spans itself at a key, fastDocViewFormatDrawing.ts: a change here runs its scenario format-drawing, NOTES.md "The page's copies")
    private IEnumerable<RenderStep> RenderRun(XElement run, StringBuilder html, WordRunFormatting paragraphBase)
    {
        XElement? rPr = run.Element(W + "rPr");
        WordRunFormatting formatting = _styles.ResolveRun(paragraphBase, rPr);
        if (_isInDropCap)
        {
            formatting.FontSizeHalfPoints = paragraphBase.FontSizeHalfPoints;
            formatting.ComplexScriptFontSizeHalfPoints = paragraphBase.ComplexScriptFontSizeHalfPoints;
            formatting.PositionHalfPoints = paragraphBase.PositionHalfPoints;
        }
        // The underline is drawn on the text pieces inside the run (not under word-only spaces, not under the paragraph's
        // trailing spaces); the strikethrough stays on the run's span, so the two never have to share one style.
        // (an initial fills its frame, not raised by the paragraph's own position; a run inside a run, a ruby's, stands in what raises that one)
        // in a paragraph whose style raises its text a run that only holds a ruby leaves the raise to the runs in it: each may be raised or not
        bool leavesRaise = paragraphBase.HasBaselineShift && !_isInsideRun && !_isInDropCap && run.Elements().Any(e => e.Name.LocalName == "ruby")
                           && run.Elements().All(e => e.Name.LocalName is "ruby" or "rPr" or "lastRenderedPageBreak");
        _rubyRaiseOf = leavesRaise ? paragraphBase : null;
        string css = (leavesRaise ? formatting.WithoutBaselineShift().ToCssInParagraph(paragraphBase, WordDecorationOutput.StrikeOnly) : _isInDropCap || _isInsideRun ? formatting.ToCss(paragraphBase, WordDecorationOutput.StrikeOnly) : formatting.ToCssInParagraph(paragraphBase, WordDecorationOutput.StrikeOnly)) + WordHtmlText.RunDirectionCss(formatting.IsRightToLeft, _isParagraphRightToLeft) + BaselineShiftCss;
        string cleared = _isInDropCap || _isInsideRun || _textBoxDepth > 0 || _baselineShift != 0 ? "" : ClearedLookAttribute(rPr, formatting, paragraphBase, css);
        if (!_isInDropCap && !css.Contains("line-height") && run.Parent?.Name.LocalName != "rt")      // a ruby guide sits above the line
        {
            if (_runLines.ExactLineCss is { } exact) css = exact + css;
            else if (_runLines.TrailingSpaces?.Contains(run) == true) css = "line-height:0;" + css;
            else if (_runLines.Multiple > 0 && (run.Elements().Any(e => e.Name.LocalName is not ("t" or "rPr" or "lastRenderedPageBreak" or "proofErr")) || !string.IsNullOrWhiteSpace(string.Concat(run.Elements(W + "t").Select(t => t.Value))) || _runLines.SpacesOfText?.Contains(run) == true))   // white space sets no line (a field's output, a tab, a symbol: the run's)
                css = "line-height:" + (_runLines.Multiple * WordParagraphFormatting.SingleLineHeightEmOf(formatting.EffectiveFontName)).ToString(WordParagraphFormatting.LineHeightEmFormat, CultureInfo.InvariantCulture) + ";" + css;
        }
        bool hasSpan = css.Length > 0 || cleared.Length > 0;
        string openTag = "<span style=\"" + css + "\"" + (formatting.HiddenSize(paragraphBase) is { } hidden ? HiddenSizeAttribute(hidden) : "") + cleared + ">";
        if (hasSpan) { html.Append(openTag); _openInline.Add((openTag, "</span>")); }
        // A link is opened inside each run of the link (not around them), so it never crosses a run's span.
        string? linkTag = _activeLinkOpenTag ?? ActiveFieldLink();
        if (linkTag is not null) { html.Append(linkTag); _openInline.Add((linkTag, "</a>")); }
        if (run.Element(W + "br") is not null || run.Element(W + "cr") is not null)
            _lastBreakRun = linkTag is null && _drawnFields.Count == 0 ? formatting : null;
        int contentAt = html.Length;
        yield return new(RenderRunChildren(run, html, formatting));
        string opened = (hasSpan ? openTag : "") + linkTag;
        // nothing drawn in it: no element (WordEmptyRunHtml). Opened again after the paragraph's last break, it stays only where the paragraph ends there: that line is the run's
        int drawnEnd = opened.Length > 0 ? WordEmptyRunHtml.PlacesAtEnd(html) : 0;
        if (opened.Length > 0 && WordEmptyRunHtml.EndsWith(html, drawnEnd, opened) && (drawnEnd == contentAt || IsTextAfter(run)))
        {
            html.Remove(drawnEnd - opened.Length, opened.Length);
            _openInline.RemoveRange(_openInline.Count - (hasSpan ? 1 : 0) - (linkTag is null ? 0 : 1), (hasSpan ? 1 : 0) + (linkTag is null ? 0 : 1));
            yield break;
        }
        if (linkTag is not null) { html.Append("</a>"); _openInline.RemoveAt(_openInline.Count - 1); }
        if (hasSpan) { html.Append("</span>"); _openInline.RemoveAt(_openInline.Count - 1); }
    }

    /// <summary>Whether the paragraph draws anything after <paramref name="run"/> (asked at most once a paragraph: of the run with its last manual break).</summary>
    private bool IsTextAfter(XElement run)
    {
        if (run.Ancestors(W + "p").FirstOrDefault() is not { } paragraph) return false;
        return paragraph.Descendants(W + "r").SkipWhile(one => one != run).Skip(1).Any(one => IsRenderedRun(one, paragraph)
            && one.Elements().Any(e => e.Name.LocalName is not ("rPr" or "lastRenderedPageBreak" or "proofErr" or "fldChar" or "instrText") && (e.Name != W + "t" || e.Value.Length > 0)));
    }

    private XElement? _justifiedBreak;                      // a justified paragraph's last manual line break (lines before it are stretched)

    /// <summary>The paragraph's last manual line break (w:br without a type or textWrapping, w:cr) outside deletions.</summary>
    private static XElement? LastManualBreak(XElement paragraph)
    {
        XElement? last = null;
        foreach (XElement element in paragraph.Descendants())
        {
            bool isBreak = element.Name == W + "cr" || element.Name == W + "br" && (string?)element.Attribute(W + "type") is null or "textWrapping";
            if (!isBreak || element.Parent?.Name != W + "r") continue;
            XElement? owner = element.Parent.Parent;
            while (owner is not null && owner.Name != W + "p" && owner.Name != W + "del" && owner.Name != W + "moveFrom" && owner.Name != W + "ruby") owner = owner.Parent;
            if (owner == paragraph) last = element;
        }
        return last;
    }

    private readonly List<(string open, string close)> _openInline = new();   // inline tags around the current position (closed and reopened at the last justified break)

    /// <summary>A table for formula fields: cells by row and cell index (w:tc order), their text as the reading view shows it.</summary>
    private sealed class DocxFieldTable(List<XElement> rows, int row, int column) : Fields.IWordFieldTable
    {
        private readonly Dictionary<int, List<XElement>> _cells = new();
        private List<XElement> Cells(int r) => _cells.TryGetValue(r, out var cells) ? cells : _cells[r] = In(rows[r], "tc").ToList();
        public int RowCount => rows.Count;
        public int ColumnCount(int r) => Cells(r).Count;
        public string? CellText(int r, int c) => r < rows.Count && c < Cells(r).Count ? PlainText(Cells(r)[c]) : null;
        public int CurrentRow => row;
        public int CurrentColumn => column;
    }

    /// <summary>The innermost HYPERLINK field whose result is being rendered, as an &lt;a&gt; tag.</summary>
    private string? ActiveFieldLink() => _fields.ActiveLink;

    private bool FieldOutputShows() => _fields.OutputShows;

    /// <summary>ADVANCE \u / \d: points the paragraph's later runs are raised (negative: lowered), as a relative offset.</summary>
    private double _baselineShift;
    private string BaselineShiftCss => _baselineShift == 0 ? "" : "position:relative;top:" + (-_baselineShift).ToString(System.Globalization.CultureInfo.InvariantCulture) + "pt;";


    /// <summary>Where the fields that have an element of their own (their class with it) began in the HTML (<see cref="Docx.DocxNoteFields.ForDrawing"/>).</summary>
    private readonly Stack<(int Start, string Class)> _drawnFields = new();
    /// <summary>The block <see cref="Render"/> draws (a paragraph joined to it by a deleted mark is another).</summary>
    private XElement? _drawnBlock;
    /// <summary>The paragraph being drawn, and where each of the block's stands (made when a field asks first).</summary>
    private XElement? _drawnParagraph;
    private Dictionary<XElement, int>? _paragraphPlaces;

    private int? ParagraphBeingDrawn()
    {
        if (_drawnBlock is not { } block || block.Name == W + "p") return null;
        if (_paragraphPlaces is null)
        {
            _paragraphPlaces = new();
            foreach ((XElement paragraph, _) in DocxBlockParagraphs.In(block)) _paragraphPlaces.Add(paragraph, _paragraphPlaces.Count);
        }
        for (XElement? at = _drawnParagraph; at is not null; at = at.Parent) if (_paragraphPlaces.TryGetValue(at, out int place)) return place;
        return null;
    }
    /// <summary>Asked for (a copy): gets the text each field of the block that is one character shows, in order; null for a page's number, which the page alone knows.</summary>
    internal List<string?>? ShownFields { get; set; }

    private static string? ShownText(string fieldHtml) => fieldHtml.IndexOf("field-page-placeholder", StringComparison.Ordinal) >= 0 ? null
        : System.Net.WebUtility.HtmlDecode(System.Text.RegularExpressions.Regex.Replace(System.Text.RegularExpressions.Regex.Replace(fieldHtml, "<br\\b[^>]*>", "\n"), "<[^>]+>", ""));

    /// <summary>
    /// w:fldSimple (17.16.19): the instruction in w:instr, its runs the cached result; w:dirty / w:fldLock as on w:fldChar.
    /// Rendered through the same field stack as complex fields.
    /// </summary>
    private IEnumerable<RenderStep> RenderSimpleField(XElement field, StringBuilder html, WordRunFormatting paragraphBase)
    {
        _fields.Begin(IsOn(field.Attribute(W + "dirty")), IsOn(field.Attribute(W + "fldLock")));
        _fields.AppendInstruction((string?)field.Attribute(W + "instr") ?? "");
        bool hasResult = HasSimpleFieldResult(field);
        if (hasResult)
        {
            Fields.WordFieldOutput output = _fields.Separate();
            if (FieldOutputShows()) AppendFieldOutput(html, output, _fields.CurrentFieldLink, paragraphBase);
            yield return new(RenderInlineChildren(field, html, paragraphBase));
        }
        Fields.WordFieldOutput end = _fields.End(out string? linkTag);
        if (_fields.Route() == Fields.WordFieldTextRoute.Visible) AppendFieldOutput(html, end, linkTag, paragraphBase);
    }

    /// <summary>Whether a w:fldSimple holds a result (any run content inside it).</summary>
    internal static bool HasSimpleFieldResult(XElement field) => field.Elements().Any(e => e.Name.LocalName is "r" or "hyperlink" or "fldSimple" or "smartTag" or "ins" or "sdt" or "customXml");

    internal static bool IsOn(XAttribute? attribute) => attribute is not null && (string)attribute is "1" or "true" or "on";

    private WordRunFormatting? _rubyRaiseOf;                // the paragraph's own formatting, for a run that leaves its raise to its ruby's runs
    private bool _isInsideRun;                              // inside a run's own children that are runs again (a ruby's base and guide)

    /// <summary>A field's computed result or page placeholder, in the field's link when it has one and no link is open.
    /// <paramref name="outsideRunIn"/>: the paragraph's own run formatting for a field that stands in no run: raised as the style says.</summary>
    private void AppendFieldOutput(StringBuilder html, Fields.WordFieldOutput output, string? linkTag, WordRunFormatting? outsideRunIn = null)
    {
        _baselineShift += output.BaselineShiftPt;
        if (output.Text is null && output.Html is null) return;
        // (at a separator the field itself is the innermost: only a link around it counts as open)
        bool wrap = linkTag is not null && _activeLinkOpenTag is null && (_fields.Depth > 0 && _fields.Fields[_fields.Depth - 1].LinkTag == linkTag ? _fields.OuterActiveLink : ActiveFieldLink()) is null;
        if (wrap) html.Append(linkTag);
        string raise = outsideRunIn?.BaselineShiftCss ?? "";
        if (raise.Length > 0) html.Append("<span style=\"").Append(raise).Append("\">");
        if (output.Html is { } markup) AppendWithNoteMarks(html, markup);
        else html.Append(WordHtmlText.Encode(output.Text!));
        if (raise.Length > 0) html.Append("</span>");
        if (wrap) html.Append("</a>");
    }

    private static readonly string NoteMarkPlaceholderText = Fields.WordFieldRuby.NoteMarkPlaceholder.ToString();
    private static bool IsNoteReference(string name) => name is "footnoteReference" or "endnoteReference";

    /// <summary>The note references met inside field codes, in order; each is a placeholder in its code (as for .doc and RTF).</summary>
    private readonly List<XElement> _instructionNoteReferences = new();
    /// <summary>Where each open field's own code notes start in <see cref="_instructionNoteReferences"/> (dropped when it ends).</summary>
    private readonly Stack<int> _instructionNoteStarts = new();

    /// <summary>A field's HTML with each note placeholder of its code swapped for that note's mark (an EQ draws them in place).</summary>
    private void AppendWithNoteMarks(StringBuilder html, string markup)
    {
        foreach (char c in markup)
        {
            if (c != Fields.WordFieldRuby.NoteMarkPlaceholder) { html.Append(c); continue; }
            int start = _instructionNoteStarts.Count > 0 ? Math.Min(_instructionNoteStarts.Peek(), _instructionNoteReferences.Count) : 0;
            if (start >= _instructionNoteReferences.Count) continue;
            XElement reference = _instructionNoteReferences[start];
            _instructionNoteReferences.RemoveAt(start);
            AppendNoteReference(html, reference.Name.LocalName == "footnoteReference" ? WordDocumentNoteKind.Footnote : WordDocumentNoteKind.Endnote, reference);
        }
    }

    /// <summary>w:ffData of a form field's w:fldChar begin (17.16.17): checkbox state, drop-down entries and selection, text default.</summary>
    internal static Fields.WordFormFieldState? FormFieldState(XElement fieldCharacter)
    {
        if (fieldCharacter.Element(W + "ffData") is not { } data) return null;
        if (data.Element(W + "checkBox") is { } checkBox)
        {
            // w:checked overrides w:default (17.16.7 / 17.16.11); a bare w:checked is on
            XElement? state = checkBox.Element(W + "checked") ?? checkBox.Element(W + "default");
            bool isChecked = state is not null && ((string?)state.Attribute(W + "val") is null or "1" or "true" or "on");
            return new Fields.WordFormFieldState { IsChecked = isChecked };
        }
        if (data.Element(W + "ddList") is { } list)
        {
            var entries = list.Elements(W + "listEntry").Select(e => (string?)e.Attribute(W + "val") ?? "").ToList();
            // w:result (17.16.29) is the selected entry, else w:default (17.16.12), else the first
            int selected = int.TryParse((string?)list.Element(W + "result")?.Attribute(W + "val") ?? (string?)list.Element(W + "default")?.Attribute(W + "val"), out int s) ? s : 0;
            return new Fields.WordFormFieldState { Entries = entries, SelectedEntry = selected };
        }
        if (data.Element(W + "textInput") is { } input)
            return new Fields.WordFormFieldState { DefaultText = (string?)input.Element(W + "default")?.Attribute(W + "val") };
        return null;
    }

    /// <summary>w:hyperlink (r:id → the relationship's target, w:anchor → a bookmark, w:tooltip) or a w:fldSimple HYPERLINK, as an &lt;a&gt; tag; null when it has no safe target.</summary>
    private string? LinkOpenTagOf(XElement element)
    {
        string? target = null;
        XNamespace relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        if ((string?)element.Attribute(relationships + "id") is { } id && _currentHyperlinkTargets is not null) _currentHyperlinkTargets.TryGetValue(id, out target);
        if ((string?)element.Attribute(W + "anchor") is { Length: > 0 } anchor) target = (target ?? "") + "#" + anchor;
        return LinkTag(target, (string?)element.Attribute(W + "tooltip"));
    }

    /// <summary>
    /// A HYPERLINK field instruction, parsed as LibreOffice does (DomainMapper_Impl FIELD_HYPERLINK): the first plain part
    /// is the URL (a doubled backslash is one backslash), \l "name" appends "#name", \o "text" is the tooltip, \t / \m /
    /// \n / \h are ignored here.
    /// </summary>
    internal static string? HyperlinkFieldTag(string instruction)
    {
        List<string> parts = FieldInstructionParts(instruction);
        if (parts.Count == 0) return null;
        // Cross-references: REF / PAGEREF / NOTEREF <bookmark> with \h link to the bookmark (ECMA-376 REF field, docx4java
        // mirror: "\h Creates a hyperlink to the bookmarked paragraph"; Microsoft's PAGEREF help says the same of its \h);
        // without \h Word shows the result but it is not a link.
        if (parts[0].ToUpperInvariant() is "REF" or "PAGEREF" or "NOTEREF")
            return parts.Count > 1 && !parts[1].StartsWith("\\", StringComparison.Ordinal) && parts.Skip(2).Any(part => part.Equals("\\h", StringComparison.OrdinalIgnoreCase))
                ? LinkTag("#" + parts[1], null)
                : null;
        // GOTOBUTTON bookmark text (17.16.5.26): jumps to the bookmark
        if (parts[0].Equals("GOTOBUTTON", StringComparison.OrdinalIgnoreCase))
            return parts.Count > 1 ? LinkTag("#" + parts[1], null) : null;
        if (!parts[0].Equals("HYPERLINK", StringComparison.OrdinalIgnoreCase)) return null;
        string url = "", anchors = "", tooltip = "";
        for (int i = 1; i < parts.Count; i++)
        {
            switch (parts[i])
            {
                case "\\l": if (++i < parts.Count) anchors += "#" + parts[i]; break;
                case "\\o": if (++i < parts.Count) tooltip = parts[i]; break;
                case "\\t": i++; break;
                case "\\m": case "\\n": case "\\h": break;
                default: url = parts[i].Replace("\\\\", "\\"); break;
            }
        }
        return LinkTag(url + anchors, tooltip);
    }

    /// <summary>A field instruction split into words; a quoted part is one word (quotes removed).</summary>
    private static List<string> FieldInstructionParts(string instruction)
    {
        var parts = new List<string>();
        int i = 0;
        while (i < instruction.Length)
        {
            while (i < instruction.Length && char.IsWhiteSpace(instruction[i])) i++;
            if (i >= instruction.Length) break;
            if (instruction[i] == '"')
            {
                int close = instruction.IndexOf('"', i + 1);
                if (close < 0) close = instruction.Length;
                parts.Add(instruction.Substring(i + 1, close - i - 1));
                i = close + 1;
            }
            else
            {
                int start = i;
                while (i < instruction.Length && !char.IsWhiteSpace(instruction[i])) i++;
                parts.Add(instruction.Substring(start, i - start));
            }
        }
        return parts;
    }

    /// <summary>
    /// An &lt;a&gt; tag for a link target, or null when the target is not safe to follow. Only http, https and mailto URLs and
    /// in-document anchors (#bookmark → the bookmark's element id) become links; anything else (javascript:, file:, data:,
    /// relative paths) renders as plain text. Links into a library app (WordLibraryAppLink: otzaria://, zayit://, book://...)
    /// are kept as written and marked data-app-link: the host opens them inside itself, never in a browser.
    /// </summary>
    internal static string? LinkTag(string? target, string? tooltip)
    {
        if (string.IsNullOrWhiteSpace(target)) return null;
        target = target!.Trim();
        string href;
        bool isAppLink = false;
        if (target.StartsWith("#", StringComparison.Ordinal)) href = "#" + BookmarkElementId(target.Substring(1));
        // links into a library app (Otzaria, Zayit, KitveiHakodesh's own): the host routes them itself, in place
        else if (WordLibraryAppLink.IsLibraryAppLink(target))
        {
            href = target;
            isAppLink = true;
        }
        else if (Uri.TryCreate(target, UriKind.Absolute, out Uri? uri) && uri.Scheme is "http" or "https" or "mailto") href = uri.AbsoluteUri;
        else return null;
        var tag = new StringBuilder(isAppLink ? "<a class=\"link app-link\" data-app-link=\"1\" href=\"" : "<a class=\"link\" href=\"").Append(WordHtmlText.Encode(href)).Append('"');
        if (!string.IsNullOrEmpty(tooltip)) tag.Append(" title=\"").Append(WordHtmlText.Encode(tooltip!)).Append('"');
        if (!href.StartsWith("#", StringComparison.Ordinal) && !isAppLink) tag.Append(" rel=\"noopener noreferrer\" target=\"_blank\"");
        return tag.Append('>').ToString();
    }

    /// <summary>The HTML id a bookmark gets; links to it use "#" + this id.</summary>
    internal static string BookmarkElementId(string bookmarkName) => "bookmark-" + Uri.EscapeDataString(bookmarkName);

    /// <summary>
    /// What a run is without its direct formatting (<see cref="Docx.DocxRunFormat.Clear"/>), for the app's page, which draws "clear formatting" at the key: a character style's look, or that of
    /// w:rtl text, whose size, face and bold may not be the paragraph's (<see cref="_rightToLeftLook"/>: a right-to-left paragraph says it once for its runs). The line under it, which is not
    /// on its span, comes first. Written only where it is not what the paragraph says; no value: as it is drawn now; "none": as the paragraph looks.
    /// </summary>
    private string ClearedLookAttribute(XElement? rPr, WordRunFormatting formatting, WordRunFormatting paragraphBase, string css)
    {
        string look = ClearedLook(rPr, formatting, paragraphBase);
        if (look == _rightToLeftLook) return "";
        return look.Length == 0 ? " data-cleared=\"none\"" : formatting.UnderlineCss() + css == look + WordHtmlText.RunDirectionCss(formatting.IsRightToLeft, _isParagraphRightToLeft) ? " data-cleared=\"\"" : ClearedAttribute(look);
    }

    private static string ClearedAttribute(string look) => " data-cleared=\"" + look + "\"";

    private string ClearedLook(XElement? rPr, WordRunFormatting? formatting, WordRunFormatting paragraphBase)
    {
        if (formatting is null || rPr is not null && rPr.Elements().Any(property => !Docx.DocxRunFormat.KeptByClear(property.Name.LocalName, property.Name.Namespace == W)))
            formatting = _styles.ResolveRun(paragraphBase, new XElement(rPr!.Name, rPr.Elements().Where(property => Docx.DocxRunFormat.KeptByClear(property.Name.LocalName, property.Name.Namespace == W))));
        return formatting.UnderlineCss() + formatting.ToCssInParagraph(paragraphBase, WordDecorationOutput.StrikeOnly);
    }

    /// <summary>What a w:rtl run of the right-to-left paragraph being drawn looks like without direct formatting; "": as the paragraph.</summary>
    private string _rightToLeftLook = "";
    private static readonly XElement RightToLeftAlone = new(W + "rPr", new XElement(W + "rtl"));

    private static string HiddenSizeAttribute(string size) => " data-own-size=\"" + size + "\"";

    /// <summary>
    /// What a label's look does not tell the app's page, which draws a format of the paragraph's mark at the key: how many of its declarations, the last ones, are its
    /// level's (data-level-css; only where one of them could be taken for the mark's), and a raised mark's own size (<see cref="WordRunFormatting.HiddenSize"/>).
    /// </summary>
    private static string LabelAttributes(string levelCss, string? hiddenSize)
    {
        bool isTold = levelCss.Contains("font-weight:") || levelCss.Contains("font-style:") || levelCss.Contains("text-decoration") || levelCss.Contains("vertical-align:") || levelCss.Contains("font-size:");
        return (isTold ? " data-level-css=\"" + levelCss.Count(c => c == ';').ToString(System.Globalization.CultureInfo.InvariantCulture) + "\"" : "") + (hiddenSize is null ? "" : HiddenSizeAttribute(hiddenSize));
    }

    private static readonly XElement JustifiedBreakReached = new(W + "tab");

    /// <summary>The largest single line (em) of the faces of the paragraph being written's text so far; 0 = no text yet.</summary>
    private double _paragraphLineEm;

    /// <summary>
    /// The paragraph's run lines (WordParagraphLineBoxes, the .doc renderer's, as Word draws hon-yosef.doc): when its runs'
    /// runs are not all in its own face and size, <see cref="Multiple"/> > 0 - each run gets the multiple times its face's em as
    /// its own line-height and the paragraph no strut (<see cref="StrutEm"/> 0: WordParagraphLineBoxes says why); the
    /// white-space runs at its end add no line. <see cref="SpacesOfText"/>: runs of white space beside a run that looks the same, which are one portion with it and have its line.
    /// </summary>
    private readonly record struct RunLinePlan(double Multiple, double StrutEm, HashSet<XElement>? TrailingSpaces, string? ExactLineCss = null, HashSet<XElement>? SpacesOfText = null);
    private RunLinePlan _runLines;

    // (copied in the app's page, as RenderRun is: format-drawing and join-at-key)
    private RunLinePlan PlanRunLines(IReadOnlyList<XElement> paragraphs, WordParagraphFormatting formatting)
    {
        bool isExact = formatting.HasExactLines;
        if (!formatting.HasAutoLineHeight && !isExact) return default;
        WordRunFormatting baseRun = formatting.RunFormatting;
        static double Points(WordRunFormatting run, double fallback) => run.EffectiveFontSizeHalfPoints > 0 ? run.EffectiveFontSizeHalfPoints / 2.0 : fallback;
        double basePoints = Points(baseRun, 10);
        bool isUniform = true;
        var trailing = new List<XElement>();
        bool hasText = false, endsWithBreak = false;
        // Writer leaves a portion of blanks alone out of the line's height (porlay.cxx SwLineLayout::CalcLine, lcl_HasOnlyBlanks), and neighbours of the same attributes are
        // one portion however the file cuts them into runs (thints.cxx SwpHints::MergePortions): blanks beside a run that looks the same have its line
        HashSet<XElement>? spacesOfText = null;
        var alone = new List<XElement>();                       // the blanks just read, of one look, beside nothing of it yet
        (XElement Run, WordRunFormatting Look)? previous = null;
        bool isPreviousBlank = false, isRightToLeft = formatting.IsRightToLeft;
        void Join(XElement space) { (spacesOfText ??= new()).Add(space); trailing.Remove(space); }
        bool LooksAsPrevious(XElement run, WordRunFormatting look)
            => previous is { } before && HasSameLook(before.Look, look, baseRun, isRightToLeft, IsBreak(before.Run.Elements().LastOrDefault(IsDrawn)) || IsBreak(run.Elements().FirstOrDefault(IsDrawn))) && run.Ancestors(W + "hyperlink").FirstOrDefault() == before.Run.Ancestors(W + "hyperlink").FirstOrDefault();
        static bool IsDrawn(XElement child) => child.Name.LocalName is not ("rPr" or "lastRenderedPageBreak" or "proofErr") && (child.Name != W + "t" || child.Value.Length > 0);
        static bool IsBreak(XElement? child) => child?.Name.LocalName is "br" or "cr";
        void Place(XElement run, WordRunFormatting look, bool isBlank)
        {
            bool isOneWithPrevious = (isBlank || isPreviousBlank) && LooksAsPrevious(run, look);
            if (!isBlank)
            {
                if (isOneWithPrevious) alone.ForEach(Join);
                alone.Clear();
            }
            else if (!isOneWithPrevious) { alone.Clear(); alone.Add(run); }
            else if (alone.Count == 0) Join(run);               // (the blanks before it are the text's too)
            else alone.Add(run);
            (previous, isPreviousBlank) = ((run, look), isBlank);
        }
        // the paragraph and those its deleted marks joined to it, as RenderInlineChildren reaches their runs
        foreach (XElement run in paragraphs.SelectMany(paragraph => paragraph.Descendants(W + "r").Where(run => IsRenderedRun(run, paragraph))))
        {
            string text = string.Concat(run.Elements(W + "t").Select(t => t.Value));
            if (run.Elements().LastOrDefault(e => e.Name.LocalName is not ("rPr" or "lastRenderedPageBreak") && (e.Name != W + "t" || e.Value.Length > 0)) is { } last)
                endsWithBreak = last.Name.LocalName is "br" or "cr";
            bool isDrawnOtherwise = run.Elements().Any(e => e.Name.LocalName is not ("t" or "rPr" or "lastRenderedPageBreak" or "proofErr" or "fldChar" or "instrText"));
            if (text.Length == 0 && !isDrawnOtherwise) continue;
            WordRunFormatting runFormatting = _styles.ResolveRun(baseRun, run.Element(W + "rPr"));
            if (runFormatting.IsHidden) continue;
            bool isWhiteSpace = string.IsNullOrWhiteSpace(text);
            if (isWhiteSpace && text.Length > 0) trailing.Add(run);
            Place(run, runFormatting, isWhiteSpace && !isDrawnOtherwise);
            if (isWhiteSpace) continue;
            trailing.Clear();
            if (runFormatting.IsSuperscript || runFormatting.IsSubscript) continue;
            hasText = true;
            isUniform &= Math.Abs(Points(runFormatting, basePoints) - basePoints) < 0.01
                         && string.Equals(runFormatting.EffectiveFontName, baseRun.EffectiveFontName, StringComparison.OrdinalIgnoreCase);
        }
        // the empty line after a break that ends the paragraph is its mark's (AppendLastLine): a run of its own
        if (endsWithBreak && paragraphs[paragraphs.Count - 1].Element(W + "pPr")?.Element(W + "rPr") is { } markProperties
            && !HasSameLine(_styles.ResolveRun(baseRun, markProperties), baseRun)) (isUniform, hasText) = (false, true);
        if (!hasText) return default;
        HashSet<XElement>? spaces = trailing.Count > 0 ? new HashSet<XElement>(trailing) : null;
        // exact spacing in a paragraph of other faces: each run carries the exact value and the paragraph no strut (WordParagraphLineBoxes)
        // (and text its style raises by points would make the exact line higher: LibreOffice itrform2.cxx SwTextFormatter::CalcRealHeight, Fix)
        if (isExact) return isUniform && baseRun.PositionHalfPoints == 0 ? default : new RunLinePlan(0, 0, null, "line-height:0;");
        // a style that raises the text: a line of raised runs alone has the paragraph's strut to give it its height (they add none themselves)
        if (baseRun.IsSuperscript || baseRun.IsSubscript) return new RunLinePlan(0, 0, spaces);
        return isUniform ? new RunLinePlan(0, 0, spaces) : new RunLinePlan(formatting.AutoLineMultiple, 0, spaces, SpacesOfText: spacesOfText);
    }

    /// <summary>Whether two runs of a paragraph are drawn alike; at a break between them the underline is not asked, as none is drawn under a break.</summary>
    private static bool HasSameLook(WordRunFormatting one, WordRunFormatting other, WordRunFormatting paragraphBase, bool isParagraphRightToLeft, bool isAtBreak)
        => ReferenceEquals(one, other) || WordHtmlText.RunDirectionCss(one.IsRightToLeft, isParagraphRightToLeft) == WordHtmlText.RunDirectionCss(other.IsRightToLeft, isParagraphRightToLeft) && one.CharacterScalePercent == other.CharacterScalePercent && one.HiddenSize(paragraphBase) == other.HiddenSize(paragraphBase)
           && one.ToCssInParagraph(paragraphBase, WordDecorationOutput.StrikeOnly) == other.ToCssInParagraph(paragraphBase, WordDecorationOutput.StrikeOnly)
           && (isAtBreak || one.UnderlineCss() == other.UnderlineCss() && one.IsUnderlined == other.IsUnderlined);

    /// <summary>A run drawn in its paragraph's lines: not in a text box (its own paragraphs), deleted text, a ruby guide (above
    /// the line), or the side of an mc:AlternateContent not drawn (<see cref="ChosenAlternative"/>).</summary>
    private bool IsRenderedRun(XElement run, XElement paragraph)
    {
        for (XElement? up = run.Parent, below = run; up is not null && up != paragraph; below = up, up = up.Parent)
        {
            if (up.Name.LocalName is "txbxContent" or "del" or "moveFrom" or "rt") return false;
            if (up.Name.LocalName == "AlternateContent" && ChosenAlternative(up) != below) return false;
        }
        return true;
    }

    /// <summary>
    /// Run text with the run's underline drawn the way Word draws it (Word 16 PDF export, 2026-10-28): under spaces
    /// between words and under tabs, but not under the spaces that end the paragraph (unless the compatibility option
    /// w:ulTrailSpace asks for them); with w:u words only under the non-space characters (ST_Underline "words": no line
    /// under breaking or non-breaking spaces).
    /// </summary>
    private void AppendRunText(StringBuilder html, XElement textElement, WordRunFormatting formatting)
    {
        string text = textElement.Value;
        // the faces of shown text set the line (deleted text and hidden runs draw nothing)
        if (!formatting.IsHidden && textElement.Name.LocalName != "delText" && !string.IsNullOrWhiteSpace(text))
            _paragraphLineEm = Math.Max(_paragraphLineEm, WordParagraphFormatting.SingleLineHeightEmOf(formatting.EffectiveFontName));
        if (_isTrimmingTrailingSpaces && text.Length > 0 && IsTrimmedSpace(text[text.Length - 1]) && IsInParagraphEnd(textElement))
            text = text.TrimEnd(' ', '\t', '\u00A0');
        if (!formatting.IsUnderlined) { AppendScriptText(html, text, formatting); return; }
        int contentEnd = text.Length;
        if (contentEnd > 0 && char.IsWhiteSpace(text[contentEnd - 1]) && !UnderlinesTrailingSpaces && IsInParagraphEnd(textElement))
            while (contentEnd > 0 && char.IsWhiteSpace(text[contentEnd - 1])) contentEnd--;
        string underline = formatting.UnderlineCss();
        if (!formatting.IsUnderlineWordsOnly)
        {
            if (contentEnd > 0) AppendUnderlined(html, text.Substring(0, contentEnd), formatting, underline);
        }
        else
        {
            for (int start = 0; start < contentEnd;)
            {
                bool isSpace = char.IsWhiteSpace(text[start]);
                int end = start + 1;
                while (end < contentEnd && char.IsWhiteSpace(text[end]) == isSpace) end++;
                if (isSpace) AppendScriptText(html, text.Substring(start, end - start), formatting);
                else AppendUnderlined(html, text.Substring(start, end - start), formatting, underline);
                start = end;
            }
        }
        if (contentEnd < text.Length) AppendScriptText(html, text.Substring(contentEnd), formatting);
    }

    private static bool IsTrimmedSpace(char c) => c is ' ' or '\t' or '\u00A0';

    private static void AppendUnderlined(StringBuilder html, string text, WordRunFormatting formatting, string underlineCss)
    {
        html.Append("<span style=\"").Append(underlineCss).Append("\">");
        AppendScriptText(html, text, formatting);
        html.Append("</span>");
    }

    /// <summary>A non-text run child (tab, symbol, hyphen) under the run's underline; a word-only underline skips tabs.</summary>
    private static void AppendUnderlinedMarkup(StringBuilder html, string markup, WordRunFormatting formatting, bool isSpace)
    {
        if (!formatting.IsUnderlined || (isSpace && formatting.IsUnderlineWordsOnly)) { html.Append(markup); return; }
        html.Append("<span style=\"").Append(formatting.UnderlineCss()).Append("\">").Append(markup).Append("</span>");
    }

    private XElement? _paragraphEndOf;                              // the paragraph _paragraphEndTexts was computed for
    private readonly HashSet<XElement> _paragraphEndTexts = new();   // its w:t elements that nothing visible follows
    private readonly Dictionary<XElement, XElement> _rubyTextOriginals = new();   // a ruby's copied w:t -> the w:t it stands for (DocxRubyText)

    /// <summary>
    /// Whether nothing visible follows <paramref name="textElement"/> in its paragraph (only spaces, properties, deletions).
    /// One backward walk per paragraph, on first need: the w:t elements from the end back to the last visible content.
    /// </summary>
    private bool IsInParagraphEnd(XElement textElement)
    {
        // a ruby's copied text (DocxRubyText) sits where its original does
        if (_rubyTextOriginals.TryGetValue(textElement, out XElement? original)) textElement = original;
        XElement? paragraph = textElement.Parent;
        while (paragraph is not null && paragraph.Name != W + "p") paragraph = paragraph.Parent;
        if (paragraph is null) return false;
        if (_paragraphEndOf != paragraph)
        {
            _paragraphEndOf = paragraph;
            _paragraphEndTexts.Clear();
            // Backward document order without materialising the paragraph: last child first, descending into the last child.
            var pending = new Stack<XElement>();
            for (XNode? node = paragraph.LastNode; node is not null; node = node.PreviousNode) if (node is XElement child) pending.Push(child);
            var reversed = new Stack<XElement>(pending);           // reversed order: last child on top
            pending.Clear();
            while (reversed.Count > 0)
            {
                XElement element = reversed.Pop();
                string name = element.Name.LocalName;
                if (element.Name.Namespace == W && name is "del" or "moveFrom" or "rPr" or "pPr" or "instrText") continue;   // not shown: skip the subtree
                if (name == "t")
                {
                    _paragraphEndTexts.Add(element);
                    if (!string.IsNullOrWhiteSpace(element.Value)) break;
                    continue;
                }
                if (name is "tab" or "ptab" or "br" or "cr" or "sym" or "drawing" or "pict" or "object" or "noBreakHyphen"
                    or "footnoteReference" or "endnoteReference") break;
                for (XNode? node = element.FirstNode; node is not null; node = node.NextNode) if (node is XElement child) reversed.Push(child);
            }
        }
        return _paragraphEndTexts.Contains(textElement);
    }

    /// <summary>A math run's CSS against its paragraph. Math is drawn by its own font rules, not by the run's OpenType settings, so
    /// it keeps the paragraph's shaping form (no ligature CSS of its own).</summary>
    private string? MathRunCss(WordRunFormatting paragraphBase, XElement? runProperties)
    {
        WordRunFormatting run = _styles.ResolveRun(paragraphBase, runProperties);
        run.IsParagraphShapedAsComplexScript = paragraphBase.IsParagraphShapedAsComplexScript;
        return (_isInsideRun ? run.ToCss(paragraphBase, WordDecorationOutput.StrikeOnly) : run.ToCssInParagraph(paragraphBase, WordDecorationOutput.StrikeOnly)) is { Length: > 0 } css ? css : null;
    }

    /// <summary>Text; East Asian characters switch to the run's East Asian face when it differs (<see cref="WordEastAsianText"/>).</summary>
    private static void AppendScriptText(StringBuilder html, string text, WordRunFormatting formatting)
        => WordHtmlText.AppendScaled(html, WordHtmlText.WithWordScriptShaping(WordEastAsianText.Encode(text, formatting), formatting.ShapesHebrewApart), formatting.CharacterScalePercent, formatting.ReflectionCss);

    private IEnumerable<RenderStep> RenderRunChildren(XElement run, StringBuilder html, WordRunFormatting formatting)
    {
        foreach (XElement child in run.Elements())
        {
            string childName = child.Name.LocalName;
            int from = html.Length;
            // inside a field's code (a nested field's result there is part of the code) or a result replaced by a placeholder /
            // computed text: nothing shows
            if (_fields.Depth > 0 && childName is not ("fldChar" or "instrText" or "rPr" or "AlternateContent")
                && _fields.Route(childName is "t" ? child.Value : childName is "tab" or "ptab" ? "\t" : IsNoteReference(childName) ? NoteMarkPlaceholderText : childName is "br" or "cr" ? "" : null) is var route
                && route != Fields.WordFieldTextRoute.Visible)
            {
                // a note reference in a field's code: a placeholder in the code (the keyword rule and an EQ's drawn mark need its place)
                if (route == Fields.WordFieldTextRoute.Instruction && IsNoteReference(childName)) _instructionNoteReferences.Add(child);
                MarkPlace(child, html, from);
                continue;
            }
            switch (childName)
            {
                case "t": case "delText": AppendRunText(html, child, formatting); break;
                case "tab": AppendUnderlinedMarkup(html, "\t", formatting, isSpace: true); break;
                case "ptab":
                    // an absolute position tab (17.3.3.23): aligned against the margin or the indent, not to a stop; the page's tab
                    // pass reads data-ptab (alignment, leader, relativeTo)
                    html.Append("<span data-ptab=\"").Append((string?)child.Attribute(W + "alignment") switch { "center" => 'c', "right" => 'r', _ => 'l' })
                        .Append(' ').Append((string?)child.Attribute(W + "leader") switch { "dot" => "d", "hyphen" => "h", "underscore" => "u", "middleDot" => "m", _ => "-" })
                        .Append(' ').Append((string?)child.Attribute(W + "relativeTo") == "indent" ? 'i' : 'm').Append("\">");
                    AppendUnderlinedMarkup(html, "\t", formatting, isSpace: true);
                    html.Append("</span>");
                    break;
                case "br" or "cr" when child == _justifiedBreak:
                    // the last manual break ends the justified block's last line: a <br> as any other, one character to who reads the page (the notebook's
                    // editor), and the line's height where nothing stands before it. A forced break's line is stretched by text-align-last too.
                    html.Append("<br>");
                    for (int i = _openInline.Count - 1; i >= 0; i--) html.Append(_openInline[i].close);
                    // the rest is an ordinary last line; its own block keeps it from taking the paragraph's first-line indent again
                    html.Append("</span><span class=\"after-justified-lines\" style=\"display:block;text-indent:0\">");
                    foreach ((string openTag, _) in _openInline) html.Append(openTag);
                    _justifiedBreak = JustifiedBreakReached;               // reached: the paragraph's closing </span> ends after-justified-lines
                    break;
                case "br":
                    // ST_BrType (17.18.4): page, column, textWrapping (the default); a column break is a marker the paged view breaks at
                    html.Append((string?)child.Attribute(W + "type") switch
                    {
                        "page" => "<span class=\"page-break\" data-break-waits></span>",
                        "column" => "<span class=\"column-break\" data-break-waits></span>",
                        _ => "<br>",
                    });
                    break;
                case "cr": html.Append("<br>"); break;
                case "noBreakHyphen": AppendUnderlinedMarkup(html, "‑", formatting, isSpace: false); break;
                case "softHyphen": html.Append('­'); break;
                case "sym": AppendUnderlinedMarkup(html, RenderSymbol(child), formatting, isSpace: false); break;
                case "footnoteReference": AppendNoteReference(html, WordDocumentNoteKind.Footnote, child); break;
                case "endnoteReference": AppendNoteReference(html, WordDocumentNoteKind.Endnote, child); break;
                case "footnoteRef": case "endnoteRef":
                    // the number at the start of a note body
                    if (_currentNoteLabel is not null)
                        html.Append("<span class=\"note-mark\">").Append(WordHtmlText.Encode(_currentNoteLabel)).Append("</span>");
                    break;
                case "ruby":
                {
                    // w:ruby (phonetic guide): the base text with its guide above it - HTML ruby, the guide drawn above the base
                    // (search reads it as Word's Find: DocxRubyText.SearchText)
                    html.Append("<ruby>");
                    bool wasInsideRun = _isInsideRun;
                    WordRunFormatting around = formatting;
                    if (_rubyRaiseOf is { } paragraphRun)
                    {
                        around = formatting.Clone();                       // its runs are raised by the paragraph's style, not by the run around them
                        (around.IsSuperscript, around.IsSubscript, around.PositionHalfPoints) = (paragraphRun.IsSuperscript, paragraphRun.IsSubscript, paragraphRun.PositionHalfPoints);
                    }
                    else _isInsideRun = true;
                    XElement? rubyBase = child.Element(W + "rubyBase"), rubyText = child.Element(W + "rt");
                    // brackets and commas change the text as Word prints it (DocxRubyText)
                    if (_rubyTextOriginals.Count > 256) _rubyTextOriginals.Clear();      // only the ruby being drawn is asked about: stay bounded
                    XElement? guideRest = null;
                    if (rubyBase is not null && rubyText is not null) (rubyBase, rubyText, guideRest) = DocxRubyText.AsWordPrints(rubyBase, rubyText, _rubyTextOriginals);
                    if (guideRest is not null)
                    {
                        // a guide's rest after its comma, on the base line: marked so the app's search highlight reads it after the
                        // guide, as Word's Find does (Fields.WordFieldRuby.GuideRestClass, the same markup in all three formats)
                        html.Append("<span class=\"").Append(Fields.WordFieldRuby.GuideRestClass).Append("\">");
                        yield return new(RenderInlineChildren(guideRest, html, around));
                        html.Append("</span>");
                    }
                    if (rubyBase is not null) yield return new(RenderInlineChildren(rubyBase, html, around));
                    if (rubyText is not null)
                    {
                        // w:rubyAlign as .doc / RTF's EQ jc (Fields.WordFieldRuby: the same markup for all three)
                        XElement? rubyProperties = child.Element(W + "rubyPr");
                        string style = Fields.WordFieldRuby.AlignCss((string?)rubyProperties?.Element(W + "rubyAlign")?.Attribute(W + "val"));
                        // w:hps is the guide's size (Word draws a guide run without w:sz at it - ruby-v1 guide3, 12 pt; LibreOffice
                        // takes hps for the rt runs' height: sw/source/writerfilter/dmapper/DomainMapper.cxx:2426-2430); a run's w:sz still wins
                        if (int.TryParse((string?)rubyProperties?.Element(W + "hps")?.Attribute(W + "val"), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int guideHalfPoints) && guideHalfPoints > 0)
                            style = "font-size:" + (guideHalfPoints / 2m).ToString(System.Globalization.CultureInfo.InvariantCulture) + "pt;" + style;
                        html.Append(style.Length > 0 ? "<rt style=\"" + style + "\">" : "<rt>");
                        yield return new(RenderInlineChildren(rubyText, html, around));
                        html.Append("</rt>");
                    }
                    html.Append("</ruby>");
                    _isInsideRun = wasInsideRun;
                    break;
                }
                case "drawing": case "pict": case "object":
                    yield return new(AppendDrawing(html, child));
                    break;
                case "AlternateContent":
                    // mc:AlternateContent: the first choice this renderer can show, else the fallback — never both.
                    // The chosen branch's children are run children: walked in place, not copied (a copy clones recursively).
                    if (ChosenAlternative(child) is { } chosen) yield return new(RenderRunChildren(chosen, html, formatting));
                    break;
                case "pgNum": case "commentReference": case "annotationRef": break;   // no pages; comments are not shown in a reading view
                // separator lines of the notes part, field codes, layout hints: nothing to show
                case "fldChar":
                    switch ((string?)child.Attribute(W + "fldCharType"))
                    {
                        case "begin": _instructionNoteStarts.Push(_instructionNoteReferences.Count); _fields.Begin(IsOn(child.Attribute(W + "dirty")), IsOn(child.Attribute(W + "fldLock")), FormFieldState(child)); break;
                        case "separate":
                        {
                            Fields.WordFieldOutput output = _fields.Separate();
                            // shown when the fields around it show (the field itself now suppresses its cached result)
                            if (!output.IsEmpty && FieldOutputShows()) AppendFieldOutput(html, output, _fields.CurrentFieldLink);
                            // the code is complete: its notes the output did not place are not drawn (Word draws none); notes met
                            // from here on (in a result inside an outer code) are the outer field's, so its end takes none
                            if (_instructionNoteStarts.Count > 0)
                            {
                                int own = _instructionNoteStarts.Pop();
                                if (own < _instructionNoteReferences.Count) _instructionNoteReferences.RemoveRange(own, _instructionNoteReferences.Count - own);
                                _instructionNoteStarts.Push(int.MaxValue);
                            }
                            break;
                        }
                        case "end":
                        {
                            Fields.WordFieldOutput output = _fields.End(out string? linkTag);
                            if (_fields.Route() == Fields.WordFieldTextRoute.Visible) AppendFieldOutput(html, output, linkTag);
                            // the notes of this field's code its output did not place are not drawn (Word draws none)
                            if (_instructionNoteStarts.Count > 0 && _instructionNoteStarts.Pop() is var own && own < _instructionNoteReferences.Count)
                                _instructionNoteReferences.RemoveRange(own, _instructionNoteReferences.Count - own);
                            if (_fields.Depth == 0) { _instructionNoteReferences.Clear(); _instructionNoteStarts.Clear(); }
                            break;
                        }
                    }
                    break;
                case "instrText":
                    _fields.AppendInstruction(child.Value);
                    break;
                // the separator character (a separator note's content): drawn by the paged view itself; a zero-width character in the
                // run's formatting keeps its line, as Word sizes the separator paragraph by it (the .doc path's 0x03)
                case "separator": case "continuationSeparator": html.Append('\u200B'); break;
                case "rPr": case "lastRenderedPageBreak": break;
            }
            MarkPlace(child, html, from);
        }
    }

    /// <summary>
    /// A drawing's text boxes (kept by <see cref="Docx.DocxDrawingStripper"/>) render as framed inline
    /// blocks; a drawing without text is an image placeholder.
    /// </summary>
    private IEnumerable<RenderStep> AppendDrawing(StringBuilder html, XElement drawing)
    {
        List<XElement> textBoxes = OutermostTextBoxes(drawing);
        XElement? layoutElement = drawing.Elements().FirstOrDefault(e => e.Name.LocalName == Docx.DocxDrawingStripper.PictureLayoutElementName);
        if (layoutElement is not null && IsDrawnShape(layoutElement))
        {
            yield return new(AppendShapes(html, layoutElement, textBoxes));
            yield break;
        }
        if (textBoxes.Count == 0)
        {
            if (drawing.Elements().FirstOrDefault(e => e.Name.LocalName == Docx.DocxDrawingStripper.PictureLayoutElementName) is { } picture)
                AppendPicture(html, picture);
            else html.Append("<span class=\"unsupported\">[image]</span>");
            yield break;
        }
        // A text box inside a link is not part of the link (no <a> inside <a>, no blocks inside <a>); its own fields start fresh.
        string? outerLink = _activeLinkOpenTag;
        Fields.WordFieldStack outerFields = _fields;
        _activeLinkOpenTag = null;
        _fields = new(FieldContext) { LinkTagOf = HyperlinkFieldTag, Counters = outerFields.Counters };   // the text box's own fields, the same counters
        bool outerIsRightToLeft = _isParagraphRightToLeft;   // the text box's own paragraphs set it; the outer runs need theirs back
        _textBoxDepth++;
        XElement? boxLayout = drawing.Elements().FirstOrDefault(e => e.Name.LocalName == Docx.DocxDrawingStripper.PictureLayoutElementName && e.Attribute("textBox") is not null);
        foreach (XElement textBox in textBoxes)
        {
            // a chain of linked boxes: the box with wps:txbx id holds the w:txbxContent, the others carry wps:linkedTxbx id + seq
            // and no content (LibreOffice oox/source/shape/WpsContext.cxx:892-926), so each box renders only the text it holds.
            if (boxLayout is not null) WordPictureHtml.OpenTextBox(html, DrawingLayout(boxLayout), TextBoxStyle(boxLayout));
            else html.Append("<span class=\"text-box\">");
            yield return new(RenderBlocks(textBox.Elements(), html, startsContainer: true, endsContainer: true));
            WordPictureHtml.CloseTextBox(html);
            boxLayout = null;   // a second box in one drawing (a group) has no layout of its own here
        }
        _activeLinkOpenTag = outerLink;
        _fields = outerFields;
        _textBoxDepth--;
        _isParagraphRightToLeft = outerIsRightToLeft;
    }

    /// <summary>
    /// Whether a drawing is drawn as shapes (<see cref="WordShapeHtml"/>): a VML shape without a picture, or DrawingML shapes /
    /// groups - except one plain rectangle text box with only literal colours and no style reference, which keeps the text-box
    /// rendering (<see cref="WordPictureHtml.OpenTextBox"/>: its border and fill are CSS, it grows with its text).
    /// </summary>
    private static bool IsDrawnShape(XElement layout)
    {
        if ((string?)layout.Attribute("kind") == "vml") return layout.Attribute("vmlShape") is not null;
        if (layout.Element("shapes") is not { } tree) return false;
        List<XElement> top = tree.Elements().ToList();
        if (top.Count == 1 && top[0].Name.LocalName == "wsp" && top[0].Element("txbx") is not null && top[0].Element("style") is null)
        {
            XElement? properties = top[0].Element("spPr");
            string? preset = (string?)properties?.Element("prstGeom")?.Attribute("prst");
            bool plain = (preset is null or "rect") && properties?.Element("custGeom") is null
                      && properties?.Descendants().Any(e => e.Name.LocalName is "schemeClr" or "gradFill" or "sysClr" or "prstClr" or "headEnd" or "tailEnd") != true;
            // a WordArt (a:prstTxWarp other than textNoShape) is drawn, not boxed
            if (plain && DocxWordArt.FromTextWarp(top[0].Element("bodyPr")?.Element("prstTxWarp")) is null) return false;
        }
        return true;
    }

    /// <summary>
    /// A drawing of shapes: the frame placed like a picture, every outline in one SVG, each shape's text box over its outline
    /// (in the drawing's text box order) and group pictures at their boxes. A single shape whose text grows keeps the text in
    /// the frame's flow. Text boxes no shape claims render after as plain boxes, so all text shows once.
    /// </summary>
    private IEnumerable<RenderStep> AppendShapes(StringBuilder html, XElement layout, List<XElement> textBoxes)
    {
        WordPictureLayout placement = DrawingLayout(layout);
        List<WordShape> shapes;
        if ((string?)layout.Attribute("kind") == "vml")
        {
            Dictionary<string, string> style = VmlStyle(layout);
            double width = placement.WidthPt, height = placement.HeightPt;
            WordShape shape;
            if ((string?)layout.Attribute("vmlShape") == "group")
                shape = null!;   // drawn below as the whole group
            else if ((string?)layout.Attribute("vmlShape") == "line")
            {
                (double x1, double y1) = VmlPoint((string?)layout.Attribute("from"));
                (double x2, double y2) = VmlPoint((string?)layout.Attribute("to"));
                width = Math.Abs(x2 - x1); height = Math.Abs(y2 - y1);
                shape = DocxShapeReader.ReadVml(layout, style, width, height);
                shape.FlipHorizontal ^= x2 < x1; shape.FlipVertical ^= y2 < y1;
                placement = placement with { WidthPt = width, HeightPt = height };
            }
            else shape = DocxShapeReader.ReadVml(layout, style, width, height);
            shapes = shape is null ? DocxShapeReader.ReadVmlGroup(layout, width, height, embed => _pictures is not null ? _pictures(_currentPicturePart, embed) : null) : [shape];
        }
        else if (layout.Element("shapes")!.Element("chartex") is { } chartEx)
        {
            WordShapeHtml.OpenFrame(html, placement, growsWithText: false);
            if (RelatedPart is not null && DocxDrawingParts.ChartEx(id => RelatedPart(_currentPicturePart, id), (string?)chartEx.Attribute("id") ?? "", _styles.Theme) is { CanDraw: true } model)
                html.Append(model.Svg(placement.WidthPt, placement.HeightPt));
            WordShapeHtml.CloseFrame(html);
            yield break;
        }
        else if (layout.Element("shapes")!.Element("chart") is { } chart)
        {
            WordShapeHtml.OpenFrame(html, placement, growsWithText: false);
            html.Append(DrawChart(chart, placement.WidthPt, placement.HeightPt));
            WordShapeHtml.CloseFrame(html);
            yield break;
        }
        else if (layout.Element("shapes")!.Element("diagram") is { } diagram)
            shapes = DiagramShapes(diagram, placement.WidthPt, placement.HeightPt) ?? [];
        else
            shapes = DocxShapeReader.Read(layout.Element("shapes")!, placement.WidthPt, placement.HeightPt, _styles.Theme,
                                          embed => _pictures is not null ? _pictures(_currentPicturePart, embed) : null,
                                          embed => PictureSize?.Invoke(_currentPicturePart, embed));
        // DrawingML WordArt: its text box text laid on the warp's outlines (DocxWordArt); the box text is drawn there instead
        var wordArtTexts = new HashSet<int>();
        foreach (WordShape shape in shapes)
            if (shape.WordArtShapeType > 0 && shape.TextIndex >= 0 && shape.TextIndex < textBoxes.Count)
            {
                XElement content = textBoxes[shape.TextIndex];
                string text = string.Join("\n", content.Descendants().Where(e => e.Name == W + "p").Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value))));
                XElement? runProperties = content.Descendants(W + "rPr").FirstOrDefault();
                XElement? fonts = runProperties?.Element(W + "rFonts");
                string? font = (string?)fonts?.Attribute(W + "ascii") ?? (string?)fonts?.Attribute(W + "cs")
                             ?? _styles.Theme.FontFor((string?)fonts?.Attribute(W + "asciiTheme") ?? "minorHAnsi");
                // the run's colour: w14:textFill's solid colour (Word 2010 text effects), else w:color
                XElement? textFill = runProperties?.Elements().FirstOrDefault(e => e.Name.LocalName == "textFill")?.Elements().FirstOrDefault(e => e.Name.LocalName == "solidFill");
                string? color = textFill?.Elements().FirstOrDefault(e => e.Name.LocalName == "srgbClr")?.Attributes().FirstOrDefault(a => a.Name.LocalName == "val")?.Value is { Length: 6 } hex ? "#" + hex.ToUpperInvariant()
                              : (string?)runProperties?.Element(W + "color")?.Attribute(W + "val") is { Length: 6 } colorHex ? "#" + colorHex.ToUpperInvariant() : null;
                DocxWordArt.Apply(shape, shape.WordArtShapeType, shape.WordArtAdjust ?? [], text, font, color);
                wordArtTexts.Add(shape.TextIndex);
                shape.TextIndex = -1;
            }
        List<WordShape> withText = shapes.Where(s => s.TextIndex >= 0 && s.TextIndex < textBoxes.Count).ToList();
        bool inFlow = shapes.Count == 1 && withText.Count == 1 && withText[0].TextStyle.GrowsWithText && withText[0].RotationDegrees == 0;

        string? outerLink = _activeLinkOpenTag;
        Fields.WordFieldStack outerFields = _fields;
        _activeLinkOpenTag = null;
        _fields = new(FieldContext) { LinkTagOf = HyperlinkFieldTag, Counters = outerFields.Counters };   // the text box's own fields, the same counters
        bool outerIsRightToLeft = _isParagraphRightToLeft;
        _textBoxDepth++;
        WordShapeHtml.OpenFrame(html, placement, inFlow);
        WordShapeHtml.AppendGeometry(html, shapes, placement.WidthPt, placement.HeightPt, stretches: inFlow);
        foreach (WordShape shape in shapes)
        {
            if (shape.Geometry == WordShapeGeometry.Picture) { WordShapeHtml.AppendPicture(html, shape); continue; }
            if (shape.DrawingTextHtml is { } drawingText)
            {
                WordShapeHtml.AppendDrawingText(html, shape, drawingText);
                continue;
            }
            if (shape.TextIndex < 0 || shape.TextIndex >= textBoxes.Count) continue;
            WordShapeHtml.OpenShapeText(html, shape, inFlow);
            yield return new(RenderBlocks(textBoxes[shape.TextIndex].Elements(), html, startsContainer: true, endsContainer: true));
            WordShapeHtml.CloseShapeText(html);
        }
        WordShapeHtml.CloseFrame(html);
        var claimed = new HashSet<int>(withText.Select(s => s.TextIndex));
        claimed.UnionWith(wordArtTexts);
        for (int i = 0; i < textBoxes.Count; i++)
        {
            if (claimed.Contains(i)) continue;
            html.Append("<span class=\"text-box\">");
            yield return new(RenderBlocks(textBoxes[i].Elements(), html, startsContainer: true, endsContainer: true));
            WordPictureHtml.CloseTextBox(html);
        }
        _activeLinkOpenTag = outerLink;
        _fields = outerFields;
        _textBoxDepth--;
        _isParagraphRightToLeft = outerIsRightToLeft;
    }

    /// <summary>A VML point "x,y" (lengths with units, LibreOffice vmlshape.cxx reads from / to the same way: unverified detail) in points.</summary>
    private static (double x, double y) VmlPoint(string? value)
    {
        string[] parts = (value ?? "0,0").Split(',');
        return (parts.Length > 0 ? VmlLengthPoints(parts[0]) : 0, parts.Length > 1 ? VmlLengthPoints(parts[1]) : 0);
    }

    private static Dictionary<string, string> VmlStyle(XElement picture)
    {
        var style = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (string declaration in ((string?)picture.Attribute("style") ?? "").Split(';'))
        {
            int colon = declaration.IndexOf(':');
            if (colon > 0) style[declaration.Substring(0, colon).Trim()] = declaration.Substring(colon + 1).Trim();
        }
        return style;
    }

    private const double EmuPerPoint = 12700;   // ECMA-376 20.1.2.1 (ST_Coordinate): 914400 EMU per inch, 72 pt per inch

    /// <summary>
    /// A DrawingML picture (the layout <see cref="Docx.DocxDrawingStripper"/> kept) at its wp:extent, wrapped and placed as
    /// <see cref="WordPictureHtml"/> describes. wrapText left / right (ECMA-376 20.4.3.7: text only on that side) floats it to
    /// the other side; without wp:align a posOffset from the column (relativeFrom column / margin) places it from the left -
    /// left of the column's middle is not known here, so an offset picture floats left at that offset.
    /// </summary>
    private void AppendPicture(StringBuilder html, XElement picture)
    {
        string? embed = (string?)picture.Attribute("embed");
        string? pictureId = embed is { Length: > 0 } && _pictures is not null ? _pictures(_currentPicturePart, embed) : null;
        WordPictureHtml.Append(html, DrawingLayout(picture) with { Effects = DocxPictureEffects.Read(picture.Element("effects"), _styles.Theme) }, pictureId);
    }

    /// <summary>The placement of a drawing (picture or text box) from the layout element the stripper kept.</summary>
    private WordPictureLayout DrawingLayout(XElement picture)
    {
        if ((string?)picture.Attribute("kind") == "vml") return VmlPictureLayout(picture);
        double Emu(string name) => double.TryParse((string?)picture.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value / EmuPerPoint : 0;
        string? wrap = (string?)picture.Attribute("wrap");
        WordPictureWrap pictureWrap = (string?)picture.Attribute("kind") != "anchor" ? WordPictureWrap.Inline
            : wrap switch
            {
                "wrapSquare" or "wrapTight" or "wrapThrough" => WordPictureWrap.Square,
                "wrapTopAndBottom" => WordPictureWrap.TopAndBottom,
                _ => WordPictureWrap.None,
            };
        string? align = (string?)picture.Attribute("align");
        WordPictureSide side = align switch
        {
            "right" or "outside" => WordPictureSide.Right,
            "center" => WordPictureSide.Center,
            "left" or "inside" => WordPictureSide.Left,
            _ => (string?)picture.Attribute("wrapText") switch { "left" => WordPictureSide.Right, "right" => WordPictureSide.Left, _ => WordPictureSide.Left },
        };
        double offset = align is null && picture.Attribute("posOffset") is not null ? Math.Max(0, Emu("posOffset")) : 0;
        double Percent(string name) => double.TryParse((string?)picture.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value / 1000 : 0;
        UsedSection |= Percent("sizeRelH") > 0 || Percent("sizeRelV") > 0 || offset > 0;
        (double width, double height) = new WordRelativeSize(Percent("sizeRelH"), WordRelativeSize.Origin((string?)picture.Attribute("sizeRelFromH")), Percent("sizeRelV"), WordRelativeSize.Origin((string?)picture.Attribute("sizeRelFromV")))
            .On(PageBox, Emu("cx"), Emu("cy"), fitsText: picture.Attribute("autoFit") is not null, hasVerticalText: (string?)picture.Attribute("vert") is not (null or "horz"));
        return new WordPictureLayout(width, height, pictureWrap, side, Emu("distT"), Emu("distR"), Emu("distB"), Emu("distL"), offset,
                                     TextSidesOf((string?)picture.Attribute("wrapText")),
                                     WordPictureContour.FromWordUnits(WordPictureContour.ParsePairs((string?)picture.Attribute("wrapPolygon")), width, height),
                                     ColumnWidthPt, OriginOfDrawing((string?)picture.Attribute("relativeFrom")), ColumnLeftPt,
                                     new WordPictureCrop(Emu("cropl") * EmuPerPoint / SourceRectangleWhole, Emu("cropt") * EmuPerPoint / SourceRectangleWhole,
                                                         Emu("cropr") * EmuPerPoint / SourceRectangleWhole, Emu("cropb") * EmuPerPoint / SourceRectangleWhole))
               with { VerticalOffsetPt = Vertical((string?)picture.Attribute("relativeFromV"), (string?)picture.Attribute("alignV"), Emu("posOffsetV")).offset,
                      LineAlignment = Vertical((string?)picture.Attribute("relativeFromV"), (string?)picture.Attribute("alignV"), 0).alignment,
                      FromParagraphTop = (string?)picture.Attribute("relativeFromV") == "paragraph" }
               with { PageLeftPt = PagePlace(wrap, align, (string?)picture.Attribute("relativeFrom"), picture.Attribute("posOffset") is null ? null : Emu("posOffset")),
                      PageLeftFromMargin = (string?)picture.Attribute("relativeFrom") == "margin",
                      PageTopPt = PagePlace(wrap, (string?)picture.Attribute("alignV"), (string?)picture.Attribute("relativeFromV"), picture.Attribute("posOffsetV") is null ? null : Emu("posOffsetV")),
                      PageTopFromMargin = (string?)picture.Attribute("relativeFromV") == "margin" }
               with { StoryLeft = StoryPlace((string?)picture.Attribute("relativeFrom"), "column", align, Emu("posOffset")),
                      StoryTop = StoryPlace((string?)picture.Attribute("relativeFromV"), "paragraph", (string?)picture.Attribute("alignV"), Emu("posOffsetV")),
                      IsBehindText = (string?)picture.Attribute("behindDoc") is "1" or "true" or "on",
                      CellPlace = (string?)picture.Attribute("layoutInCell") is "0" or "false" or "off" ? WordCellPlace.OnPage : WordCellPlace.InCell };
    }

    /// <summary>One axis of a header / footer object's place; names outside the schema's letters never reach the CSS.</summary>
    private static WordStoryPlace StoryPlace(string? relativeFrom, string defaultOrigin, string? align, double offsetPt)
    {
        static bool IsName(string? value) => value is { Length: > 0 } && value.All(c => c is >= 'a' and <= 'z' or >= 'A' and <= 'Z');
        return new WordStoryPlace(IsName(relativeFrom) ? relativeFrom! : defaultOrigin, IsName(align) ? align : null, offsetPt);
    }

    /// <summary>VML's mso-position-*-relative as DrawingML's area name (text = the column / paragraph, *-margin-area = *Margin).</summary>
    private static string? VmlStoryOrigin(string? relative, string textOrigin) => relative switch
    {
        null or "text" => textOrigin,
        "char" => "character",
        "left-margin-area" => "leftMargin",
        "right-margin-area" => "rightMargin",
        "top-margin-area" => "topMargin",
        "bottom-margin-area" => "bottomMargin",
        "inner-margin-area" => "insideMargin",
        "outer-margin-area" => "outsideMargin",
        _ => relative,
    };

    /// <summary>
    /// A wrapNone anchor (the text runs through it: LibreOffice WrapTextMode_THROUGH, GraphicImport.cxx:1689-1691) placed by a
    /// posOffset from the page edge or the margin (ST_RelFromH / ST_RelFromV page = PAGE_FRAME, margin = PAGE_PRINT_AREA:
    /// GraphicHelpers.cxx:65-70, 100-105): its offset, which the paged view draws on the page (WordPictureHtml --page-left /
    /// --page-top); NaN otherwise (aligned, or from the column, paragraph, character or line).
    /// </summary>
    private static double PagePlace(string? wrap, string? align, string? relativeFrom, double? offsetPt)
        => wrap == "wrapNone" && align is null && relativeFrom is "page" or "margin" && offsetPt is { } offset ? offset : double.NaN;

    /// <summary>
    /// wp:positionV (ECMA-376 Part 1 20.4.2.11; ST_RelFromV 20.4.3.5, ST_AlignV 20.4.3.2): a posOffset from the paragraph or line
    /// moves the object down from its anchor; align top / center / bottom against the line aligns it to that line (inside /
    /// outside are page-only). Anything relative to the page or a margin waits for the paged view (0, as before).
    /// LibreOffice reads the same pairs (sw/source/writerfilter/dmapper/GraphicImport.cxx: positionV relativeFrom / posOffset).
    /// </summary>
    internal static (double offset, WordPictureLineAlignment alignment) Vertical(string? relativeFrom, string? align, double offsetPt)
        => relativeFrom switch
        {
            "line" when align is not null => (0, align switch { "center" => WordPictureLineAlignment.Center, "bottom" => WordPictureLineAlignment.Bottom, _ => WordPictureLineAlignment.Top }),
            "paragraph" or "line" when align is null => (offsetPt, WordPictureLineAlignment.None),
            _ => (0, WordPictureLineAlignment.None),
        };

    /// <summary>a:srcRect's whole side: 100000 (1000ths of a percent; LibreOffice fillproperties.cxx:108-117 divides by MAX_PERCENT).</summary>
    private const double SourceRectangleWhole = 100000;

    /// <summary>
    /// A VML v:imagedata crop fraction: "Nf" = N / 65536 (LibreOffice vmlshape.cxx:118-128 lclConvertCrop, which reads only
    /// this form) or a plain fraction (VML's own notation, kept by Word's web archives); 0 when absent or unreadable.
    /// </summary>
    private static double VmlCropFraction(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return 0;
        string text = value!.Trim();
        bool isFixed = text.EndsWith("f", StringComparison.Ordinal);
        return double.TryParse(isFixed ? text.Substring(0, text.Length - 1) : text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
            ? isFixed ? number / 65536 : number : 0;
    }

    /// <summary>
    /// A wps text box's look from the layout element. Sources checked online 2026-11-03 against LibreOffice core master:
    /// unset insets = lIns / rIns 91440 EMU, tIns / bIns 45720 EMU ("Defaults from the spec", oox/source/shape/WpsContext.cxx:700-702,
    /// 254 / 127 hundredths of a mm). a:ln without w: LibreOffice keeps no width (oox/source/drawingml/linepropertiescontext.cxx:46)
    /// and converts that to 0 (lineproperties.cxx:562) = the thinnest line; drawn here as 0.25pt. rot is in 60000ths of a degree
    /// clockwise (include/oox/drawingml/drawingmltypes.hxx:53 PER_DEGREE, :184). vert (textbodypropertiescontext.cxx:133-158):
    /// eaVert = TB_RL, vert = TB_RL90 (vertical-rl), vert270 = BT_LR (bottom to top), mongolianVert = TB_LR (vertical-lr),
    /// wordArtVert = STACKED (upright letters); wordArtVertRtl is not handled by LibreOffice either, so it stays horizontal.
    /// The ECMA-376 text itself was not consulted; these facts are LibreOffice's reading of it.
    /// </summary>
    private static WordTextBoxStyle TextBoxStyle(XElement layout)
    {
        double Inset(string name, double fallback)
            => double.TryParse((string?)layout.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value / EmuPerPoint : fallback / EmuPerPoint;
        static string? Color(string? value) => value is { Length: 6 } && value.All(Uri.IsHexDigit) ? "#" + value : null;
        string? lineFill = (string?)layout.Attribute("lineFill");
        string? border = (string?)layout.Attribute("line") is null ? null : lineFill == "none" ? null : Color(lineFill) ?? "#000000";
        double.TryParse((string?)layout.Attribute("rot"), NumberStyles.Float, CultureInfo.InvariantCulture, out double rotation);
        string? vert = (string?)layout.Attribute("vert");
        string? dash = (string?)layout.Attribute("dash");
        return new WordTextBoxStyle(Inset("lIns", 91440), Inset("tIns", 45720), Inset("rIns", 91440), Inset("bIns", 45720),
                                    border, Inset("lineW", 0), dash is not null && dash != "solid", Color((string?)layout.Attribute("fill")),
                                    rotation / 60000, vert switch
                                    {
                                        "eaVert" or "vert" => "writing-mode:vertical-rl;",
                                        "vert270" => "writing-mode:sideways-lr;",
                                        "mongolianVert" => "writing-mode:vertical-lr;",
                                        "wordArtVert" => "writing-mode:vertical-rl;text-orientation:upright;",
                                        _ => null,
                                    },
                                    layout.Attribute("autoFit") is not null);
    }

    /// <summary>
    /// A VML picture's layout from its shape's style (LibreOffice oox vmlshapecontext.cxx setStyle: width, height, position,
    /// mso-position-horizontal, margin-left, mso-wrap-distance-*) and w10:wrap, as LibreOffice reads them (oox vmlshape.cxx):
    /// position static (the default) = in the line (lcl_SetAnchorType: "static ... means anchored inline"); absolute /
    /// relative = anchored, and then (lcl_setSurround) w10:wrap square / tight / through = text beside it, side left / right =
    /// text only on that side; topAndBottom = above and below; no wrap = through the text (WrapTextMode_THROUGH).
    /// mso-position-horizontal left / right / center / inside / outside (inside = left, outside = right); without it
    /// margin-left is the offset from the left.
    /// </summary>
    private WordPictureLayout VmlPictureLayout(XElement picture)
    {
        var style = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (string declaration in ((string?)picture.Attribute("style") ?? "").Split(';'))
        {
            int colon = declaration.IndexOf(':');
            if (colon > 0) style[declaration.Substring(0, colon).Trim()] = declaration.Substring(colon + 1).Trim();
        }
        double Length(string name) => style.TryGetValue(name, out string? value) ? VmlLengthPoints(value) : 0;
        string position = style.TryGetValue("position", out string? positionValue) ? positionValue : "static";
        bool isAnchored = position is "absolute" or "relative";
        string? wrap = (string?)picture.Attribute("wrap");
        WordPictureWrap pictureWrap = !isAnchored ? WordPictureWrap.Inline : wrap switch
        {
            "square" or "tight" or "through" => WordPictureWrap.Square,
            "topAndBottom" => WordPictureWrap.TopAndBottom,
            _ => WordPictureWrap.None,
        };
        style.TryGetValue("mso-position-horizontal", out string? horizontal);
        WordPictureSide side = horizontal switch
        {
            "right" or "outside" => WordPictureSide.Right,
            "center" => WordPictureSide.Center,
            "left" or "inside" => WordPictureSide.Left,
            _ => (string?)picture.Attribute("wrapText") switch { "left" => WordPictureSide.Right, "right" => WordPictureSide.Left, _ => WordPictureSide.Left },
        };
        double offset = isAnchored && horizontal is null or "absolute" ? Math.Max(0, Length("margin-left")) : 0;
        // the size in percent: mso-width-percent / mso-height-percent in tenths of a percent (LibreOffice vmlshape.cxx:816-838)
        double Percent(string name) => style.TryGetValue(name, out string? value) && double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double percent) ? percent / 10 : 0;
        string? Relative(string name) => style.TryGetValue(name, out string? value) ? value : null;
        UsedSection |= Percent("mso-width-percent") > 0 || Percent("mso-height-percent") > 0 || offset > 0;
        (double width, double height) = new WordRelativeSize(Percent("mso-width-percent"), WordRelativeSize.Origin(Relative("mso-width-relative")), Percent("mso-height-percent"), WordRelativeSize.Origin(Relative("mso-height-relative")))
            .On(PageBox, Length("width"), Length("height"), fitsText: picture.Attribute("autoFit") is not null || Relative("mso-fit-shape-to-text") == "t", hasVerticalText: picture.Attribute("verticalText") is not null);
        // wrapcoords: x,y pairs in Word's 21600 space over the shape (see NOTES.md "Two-sided and contour wrap"); only for tight / through
        string? coords = wrap is "tight" or "through" ? (string?)picture.Attribute("wrapcoords") : null;
        return new WordPictureLayout(width, height, pictureWrap, side, Length("mso-wrap-distance-top"), Length("mso-wrap-distance-right"),
                                     Length("mso-wrap-distance-bottom"), Length("mso-wrap-distance-left"), offset,
                                     TextSidesOf((string?)picture.Attribute("wrapText")),
                                     WordPictureContour.FromWordUnits(WordPictureContour.ParsePairs(coords), width, height),
                                     ColumnWidthPt, OriginOfVml(style.TryGetValue("mso-position-horizontal-relative", out string? relative) ? relative : null), ColumnLeftPt,
                                     new WordPictureCrop(VmlCropFraction((string?)picture.Attribute("vmlcropleft")), VmlCropFraction((string?)picture.Attribute("vmlcroptop")),
                                                         VmlCropFraction((string?)picture.Attribute("vmlcropright")), VmlCropFraction((string?)picture.Attribute("vmlcropbottom"))))
               with
               {
                   // mso-position-vertical-relative: text (the default) = the paragraph, line; margin-top the offset (vmlshapecontext.cxx setStyle)
                   VerticalOffsetPt = isAnchored && (style.TryGetValue("mso-position-vertical-relative", out string? vertical) ? vertical : "text") is "text" or "line"
                                      && !style.ContainsKey("mso-position-vertical") ? Length("margin-top") : 0,
                   FromParagraphTop = isAnchored && (style.TryGetValue("mso-position-vertical-relative", out string? relativeTo) ? relativeTo : "text") == "text",
                   StoryLeft = StoryPlace(VmlStoryOrigin(relative, "column"), "column", horizontal is "absolute" ? null : horizontal, Length("margin-left")),
                   StoryTop = StoryPlace(VmlStoryOrigin(style.TryGetValue("mso-position-vertical-relative", out string? relativeDown) ? relativeDown : null, "paragraph"), "paragraph",
                                         style.TryGetValue("mso-position-vertical", out string? verticalAlign) && verticalAlign != "absolute" ? verticalAlign : null, Length("margin-top")),
                   IsBehindText = style.TryGetValue("z-index", out string? order) && order.StartsWith("-", StringComparison.Ordinal),
               };
    }

    /// <summary>
    /// wp:positionH relativeFrom (ECMA-376 Part 1 20.4.3.4 ST_RelFromH): column / margin = the column's edge; page, leftMargin,
    /// insideMargin = the page edge (inside on an odd page); rightMargin / outsideMargin = the right margin area; character = none.
    /// </summary>
    private static WordPictureOffsetOrigin OriginOfDrawing(string? relativeFrom) => relativeFrom switch
    {
        null or "column" or "margin" => WordPictureOffsetOrigin.Column,
        "page" or "leftMargin" or "insideMargin" => WordPictureOffsetOrigin.Page,
        "rightMargin" or "outsideMargin" => WordPictureOffsetOrigin.EndMargin,
        _ => WordPictureOffsetOrigin.Other,
    };

    /// <summary>VML mso-position-horizontal-relative: text (the default) / margin = the column; page, left-margin-area, inner-margin-area = the page edge; right / outer margin areas = the right margin area; char = none.</summary>
    private static WordPictureOffsetOrigin OriginOfVml(string? relative) => relative switch
    {
        null or "text" or "margin" => WordPictureOffsetOrigin.Column,
        "page" or "left-margin-area" or "inner-margin-area" => WordPictureOffsetOrigin.Page,
        "right-margin-area" or "outer-margin-area" => WordPictureOffsetOrigin.EndMargin,
        _ => WordPictureOffsetOrigin.Other,
    };

    /// <summary>
    /// wp:wrapSquare / wrapTight / wrapThrough wrapText (ECMA-376 Part 1 20.4.3.7 ST_WrapText: bothSides, left = "text shall only
    /// wrap around the left side", right, largest) and VML w10:wrap side (Part 4 19.3.2.6 wrap, ST_WrapSide both / left / right / largest)
    /// as the sides the text may use; LibreOffice GraphicImport.cxx:389-399 maps them to PARALLEL / LEFT / RIGHT / DYNAMIC.
    /// </summary>
    private static WordPictureTextSides TextSidesOf(string? wrapText) => wrapText switch
    {
        "left" => WordPictureTextSides.LeftOnly,
        "right" => WordPictureTextSides.RightOnly,
        _ => WordPictureTextSides.Both,
    };

    /// <summary>A VML style length in points: CSS units pt / in / cm / mm / pc / px (96 per inch); 0 when it has another or none.</summary>
    internal static double VmlLengthPoints(string value)
    {
        value = value.Trim();
        int unitAt = value.Length;
        while (unitAt > 0 && char.IsLetter(value[unitAt - 1])) unitAt--;
        if (!double.TryParse(value.Substring(0, unitAt), NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) return 0;
        return value.Substring(unitAt).ToLowerInvariant() switch
        {
            "pt" => number,
            "in" => number * 72,
            "cm" => number * 72 / 2.54,
            "mm" => number * 72 / 25.4,
            "pc" => number * 12,
            "px" => number * 72 / 96,
            _ => 0,
        };
    }

    /// <summary>
    /// The drawing's w:txbxContent elements that are not inside another one (nested ones render with their
    /// outer box). One walk with its own stack that does not enter a text box: linear in the drawing's size.
    /// </summary>
    private static List<XElement> OutermostTextBoxes(XElement drawing)
    {
        var textBoxes = new List<XElement>();
        var pending = new Stack<XElement>();
        pending.Push(drawing);
        while (pending.Count > 0)
        {
            XElement element = pending.Pop();
            if (element.Name == W + "txbxContent") { textBoxes.Add(element); continue; }
            // pushed last child first so boxes come out in document order
            for (XNode? node = element.LastNode; node is not null; node = node.PreviousNode)
                if (node is XElement child) pending.Push(child);
        }
        return textBoxes;
    }

    /// <summary>
    /// mc:AlternateContent → the first mc:Choice (all its requirements are WordprocessingML extensions we degrade gracefully), else
    /// mc:Fallback - and the Fallback too when the Choice is a drawing this library does not draw: a chartex chart DocxChartEx cannot draw (a region map without a "clear" geography cache) or a
    /// SmartArt without a drawing part (DocxDrawingParts.DiagramDrawing).
    /// </summary>
    private XElement? ChosenAlternative(XElement alternateContent)
    {
        XElement? choice = alternateContent.Elements().FirstOrDefault(e => e.Name.LocalName == "Choice");
        XElement? fallback = alternateContent.Elements().FirstOrDefault(e => e.Name.LocalName == "Fallback");
        if (choice is not null && fallback is not null && !CanDraw(choice)) return fallback;
        return choice ?? fallback;
    }

    private bool CanDraw(XElement choice)
    {
        foreach (XElement shapes in choice.Descendants().Where(e => e.Name.LocalName == "shapes" && e.Parent?.Name.LocalName == Docx.DocxDrawingStripper.PictureLayoutElementName))
        {
            if (shapes.Element("chartex") is { } chartEx && (RelatedPart is null || DocxDrawingParts.ChartEx(id => RelatedPart(_currentPicturePart, id), (string?)chartEx.Attribute("id") ?? "", _styles.Theme) is not { CanDraw: true })) return false;
            if (shapes.Element("diagram") is { } diagram && (RelatedPart is null || DocxDrawingParts.DiagramDrawing(id => RelatedPart(_currentPicturePart, id), diagram) is null)) return false;
        }
        return true;
    }

    /// <summary>A SmartArt's shapes from its drawing part, else laid out from its data and layout parts (empty when neither: the drawing keeps its size, nothing drawn).</summary>
    private List<WordShape>? DiagramShapes(XElement diagram, double width, double height)
    {
        if (RelatedPart is null || DocxDrawingParts.DiagramDrawing(id => RelatedPart(_currentPicturePart, id), diagram, width * 12700, height * 12700, _styles.Theme) is not { } drawing) return null;
        return DocxShapeReader.Read(new XElement("shapes", drawing.Tree), width, height, _styles.Theme,
                                    embed => PartPictureId?.Invoke(drawing.PartName, embed), null);
    }

    /// <summary>A chart drawn as SVG from its part's cached values (DocxChart); empty when the part is missing.</summary>
    private string DrawChart(XElement chart, double width, double height)
        => RelatedPart is not null && DocxDrawingParts.Chart(id => RelatedPart(_currentPicturePart, id), (string?)chart.Attribute("id") ?? "", _styles.Theme) is { } model
           ? model.Svg(width, height) : "";

    /// <summary>
    /// A custom mark's run text as the editor counts it (DocxRunEditor.Segments: w:t its text, w:tab and w:br / w:cr one
    /// character each, anything else nothing): before the reference, and all of it. Read from the run's elements (local names,
    /// as Segments reads its tags), never by serializing the run.
    /// </summary>
    internal static (int before, int length) CustomMarkSpan(XElement run, XElement reference)
    {
        int before = 0, length = 0;
        bool seen = false;
        foreach (XElement child in run.Elements())
        {
            if (child == reference) seen = true;
            int size = child.Name.LocalName switch { "t" => child.Value.Length, "tab" or "br" or "cr" => 1, _ => 0 };
            length += size;
            if (!seen) before += size;
        }
        return (before, length);
    }

    private void AppendNoteReference(StringBuilder html, WordDocumentNoteKind kind, XElement reference)
    {
        int.TryParse((string?)reference.Attribute(W + "id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int noteId);
        (int number, string label)? resolved = _noteLabels?.Invoke(kind, noteId);
        string kindName = kind == WordDocumentNoteKind.Footnote ? "footnote" : "endnote";
        bool isCustomMark = reference.Attribute(W + "customMarkFollows") is { } custom && DocxStyleCascade.IsOn(custom);
        html.Append("<sup class=\"note-reference\" data-note-kind=\"").Append(kindName)
            .Append("\" data-note-number=\"").Append(resolved?.number ?? 0).Append("\" data-note-id=\"").Append(noteId).Append('"');
        // a custom mark spans its run's text as the service counts it (DocxNoteEditor.ReferenceRuns: the whole run's text -
        // w:t, w:tab, a break - from the run's start): its length, and how much of it comes before this reference, so find
        // in the page passes over a match taking part of it, as the service's does (DocxParagraphFind.MarkPlaces)
        if (isCustomMark && reference.Parent is { } run)
        {
            (int before, int length) = CustomMarkSpan(run, reference);
            html.Append(" data-note-mark-length=\"").Append(length).Append('"');
            if (before > 0) html.Append(" data-note-mark-before=\"").Append(before).Append('"');
        }
        html.Append('>');
        if (!isCustomMark) html.Append(WordHtmlText.Encode(resolved?.label ?? "*"));     // a custom mark is the run text that follows
        html.Append("</sup>");
    }

    /// <summary>
    /// w:sym (§17.3.3.30): the character in its own font, as LibreOffice does (DomainMapper LN_EG_RunInnerContent_sym: the run
    /// font becomes w:font with the symbol character set and the character is kept as written). Symbol fonts map their glyphs
    /// at U+F020-F0FF, so a code written without the F0 high byte is moved there. Without w:font the private-use offset is
    /// dropped (the plain character is the best guess).
    /// </summary>
    private static string RenderSymbol(XElement symbol)
    {
        string? font = (string?)symbol.Attribute(W + "font");
        if (SymbolCharacter((string?)symbol.Attribute(W + "char"), font) is not { } character) return "";
        if (string.IsNullOrEmpty(font)) return WordHtmlText.Encode(character.ToString());
        return "<span style=\"font-family:'" + WordHtmlText.CssFontName(font!) + "'\">" + WordHtmlText.Encode(character.ToString()) + "</span>";
    }

    /// <summary>The character a w:sym draws (its w:char, a symbol font's private-use form with a w:font), or null: the one rule the
    /// renderer and the search (DocxSearchTextScanner, WordXmlSearchText) read a symbol by.</summary>
    internal static char? SymbolCharacter(string? code, string? font)
    {
        if (code is not { Length: > 0 and <= 4 } || !int.TryParse(code, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int value) || value == 0) return null;
        if (string.IsNullOrEmpty(font)) { if (value >= 0xF000) value -= 0xF000; }
        else if (value < 0x100) value += 0xF000;
        return (char)value;
    }

    // ── tables ───────────────────────────────────────────────────────────────────────

    /// <summary>
    /// A table's rows ("tr") or a row's cells ("tc"), those in content controls and custom XML around them too (ECMA-376 CT_SdtRow, CT_SdtCell, CT_CustomXmlRow, CT_CustomXmlCell). LibreOffice draws
    /// each of them as any other row and cell (run).
    /// </summary>
    private static IEnumerable<XElement> In(XElement holder, string name)
    {
        var open = new Stack<IEnumerator<XElement>>();
        open.Push(holder.Elements().GetEnumerator());
        while (open.Count > 0)
        {
            if (!open.Peek().MoveNext()) { open.Pop(); continue; }
            XElement child = open.Peek().Current;
            if (child.Name == W + name) yield return child;
            else if (child.Name == W + "customXml") open.Push(child.Elements().GetEnumerator());
            else if (child.Name == W + "sdt" && child.Element(W + "sdtContent") is { } content) open.Push(content.Elements().GetEnumerator());
        }
    }

    private IEnumerable<RenderStep> RenderTable(XElement table, StringBuilder html)
    {
        XElement? tblPr = table.Element(W + "tblPr");
        string? tableStyleId = (string?)tblPr?.Element(W + "tblStyle")?.Attribute(W + "val");
        // The table style's tblPr first, the table's own tblPr last: the later one wins per property.
        var tablePropertyLayers = _styles.TableStyleProperties(tableStyleId, "tblPr").ToList();
        if (tblPr is not null) tablePropertyLayers.Add(tblPr);
        XElement? Last(string name) => LastTableProperty(tablePropertyLayers, name);

        bool isRightToLeft = Last("bidiVisual") is { } bidi && DocxStyleCascade.IsOn(bidi.Attribute(W + "val"));
        var tableCss = new StringBuilder();
        int columnsWidth = 0;
        if (DocxTableFormatting.WidthCss(Last("tblW")) is { } width) tableCss.Append("width:").Append(width).Append(';');
        else if ((columnsWidth = OwnColumnsWidth(table)) > 0) tableCss.Append("--columns-width:").Append(WordParagraphFormatting.TwipsToPt(columnsWidth)).Append("pt;");
        // the width in points, of a table that stands in the text itself: where it goes on a page when it is wider than the text
        int statedWidth = columnsWidth > 0 ? columnsWidth : IsInCellOrTextBox(table) || (string?)Last("tblW")?.Attribute(W + "type") is "pct" or "auto" or "nil" ? 0 : DocxStyleCascade.TwipsAttribute(Last("tblW"), "w") ?? 0;
        tableCss.Append(TablePlacementCss(Last("jc"), Last("tblInd"), Last("tblCellMar"), table, statedWidth, isRightToLeft));
        if (DocxStyleCascade.TwipsAttribute(Last("tblCellSpacing"), "w") is { } spacing and > 0)
            tableCss.Append("border-collapse:separate;border-spacing:").Append(WordParagraphFormatting.TwipsToPt(spacing * 2)).Append("pt;");
        if ((string?)Last("tblLayout")?.Attribute(W + "type") == "fixed") tableCss.Append("table-layout:fixed;");
        DocxTableFormatting.Borders tableBorders = DocxTableFormatting.TableBorders(tablePropertyLayers, _styles.Theme);
        string cellPadding = DocxTableFormatting.CellMarginCss(Last("tblCellMar"), isRightToLeft);
        string? outerTableStyle = _tableStyleId;
        DocxTableConditions outerConditions = _tableConditions;
        _tableStyleId = tableStyleId;
        int look = DocxTableConditionOrder.LookBits(Last("tblLook"));
        // LibreOffice (DomainMapperTableHandler): a look bit whose conditional part the style lacks is dropped (it changes band counting)
        foreach ((int bit, DocxTableConditions condition) in new[] { (0x020, DocxTableConditions.FirstRow), (0x040, DocxTableConditions.LastRow),
                                                                      (0x080, DocxTableConditions.FirstColumn), (0x100, DocxTableConditions.LastColumn) })
            if ((look & bit) != 0 && !_styles.HasTableConditionalPart(tableStyleId, condition)) look &= ~bit;
        int rowBandSize = Math.Max(1, DocxStyleCascade.TwipsAttribute(Last("tblStyleRowBandSize"), "val") ?? 1);
        int columnBandSize = Math.Max(1, DocxStyleCascade.TwipsAttribute(Last("tblStyleColBandSize"), "val") ?? 1);

        List<XElement> rows = In(table, "tr").ToList();
        // the columns' widths, for the page's selection of cells (NOTES.md, "Selecting table cells"); the cells of a text box are not edited
        WordHtmlText.AppendOpenTag(html, "table", tableCss.ToString(), null, isRightToLeft, _textBoxDepth == 0 ? $"data-grid=\"{string.Join(" ", GridOf(table, rows))}\"" : null);
        int headerRowEnd = _textBoxDepth == 0 ? HeaderRowEnd(rows, tableStyleId, look) : 0;   // rows before it repeat on each page
        var underMerge = new WordRowsUnderMerge();
        bool IsDrawn(XElement row) => row.Element(W + "trPr")?.Element(W + "del") is null;
        int firstDrawnRow = rows.FindIndex(IsDrawn), lastDrawnRow = rows.FindLastIndex(IsDrawn);
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            XElement? trPr = rows[rowIndex].Element(W + "trPr");
            // A deleted row (trPr/w:del) is gone in Word's final view (Open-Xml-PowerTools RevisionProcessor accepts it by removing the row).
            if (trPr?.Element(W + "del") is not null) continue;
            // Row height: a minimum unless hRule="exact" (LibreOffice MeasureHandler: only "exact" is fixed;
            // absent or "auto"/"atLeast" is a minimum). A table row's CSS height is already a minimum.
            int? rowHeight = DocxStyleCascade.TwipsAttribute(trPr?.Element(W + "trHeight"), "val");
            bool isExactHeight = rowHeight is > 0 && (string?)trPr?.Element(W + "trHeight")?.Attribute(W + "hRule") == "exact";
            underMerge.BeginRow();
            int rowOpen = html.Length;
            html.Append("<tr");
            if (rowHeight is > 0) html.Append(" style=\"height:").Append(WordParagraphFormatting.TwipsToPt(rowHeight.Value)).Append("pt\"");
            // pagination data for the paged view (PAGINATION-CONTRACT.md §3): w:cantSplit (17.4.6, LibreOffice
            // TablePropertiesHandler.cxx:149-155 IsSplitAllowed = !cantSplit), a row of exact height, which never splits either
            // (WordTableRowHeight.MaySplit), and the repeated header rows
            if (_textBoxDepth == 0 && (isExactHeight || (trPr?.Element(W + "cantSplit") is { } cantSplit && DocxStyleCascade.IsOn(cantSplit.Attribute(W + "val"))))) html.Append(" data-cant-split");
            if (rowIndex < headerRowEnd) html.Append(" data-header-row");
            html.Append('>');
            // w:gridBefore / w:gridAfter: grid columns the row leaves empty before its first / after its last cell.
            int gridBefore = GridSkip(trPr, "gridBefore");
            if (gridBefore > 0) AppendGridGap(html, gridBefore, trPr?.Element(W + "wBefore"));
            int column = gridBefore, drawnColumn = gridBefore;
            DocxTableConditions rowConditions = RowConditions(rowIndex, rows.Count, trPr, look, rowBandSize);
            List<XElement> cells = In(rows[rowIndex], "tc").ToList();
            // LibreOffice counts cells, not grid columns, and the gridBefore / gridAfter gaps are cells of their own.
            int cellCount = cells.Count + (gridBefore > 0 ? 1 : 0) + (GridSkip(trPr, "gridAfter") > 0 ? 1 : 0);
            int cellIndex = gridBefore > 0 ? 1 : 0;
            foreach (XElement cell in cells)
            {
                XElement? tcPr = cell.Element(W + "tcPr");
                int span = DocxStyleCascade.TwipsAttribute(tcPr?.Element(W + "gridSpan"), "val") ?? 1;
                string? verticalMerge = tcPr?.Element(W + "vMerge") is { } merge ? ((string?)merge.Attribute(W + "val") ?? "continue") : null;
                DocxTableConditions conditions = CellConditions(rowConditions, cellIndex++, cellCount, look, columnBandSize);
                if (tcPr?.Element(W + "cellDel") is not null) continue;      // a deleted cell (AcceptDeletedCellsTransform removes it)
                if (verticalMerge == "continue") { column += span; continue; }
                _tableConditions = conditions;

                int rowSpan = verticalMerge == "restart" ? CountVerticalMergeSpan(rows, rowIndex, column) : 1;
                underMerge.Cell(rowSpan);
                html.Append("<td");
                if (span > 1) html.Append(" colspan=\"").Append(span).Append('"');
                if (rowSpan > 1) html.Append(" rowspan=\"").Append(rowSpan).Append('"');
                // its grid column, where the cells drawn before it in the row do not tell it (below a cell merged down)
                if (column != drawnColumn && _textBoxDepth == 0) html.Append(" data-column=\"").Append(column).Append('"');
                drawnColumn = column + span;
                int lastRow = rowSpan == 1 ? rowIndex : LastMergedRow(rows, rowIndex, rowSpan);
                DocxTableFormatting.CellEdges edges = new(IsTop: rowIndex == firstDrawnRow, IsBottom: lastRow == lastDrawnRow, IsStart: column == gridBefore, IsEnd: ReferenceEquals(cell, cells[cells.Count - 1]));
                string cellCss = DocxTableFormatting.CellCss(tcPr, tableBorders, edges, _styles.Theme, _styles.TableStyleCellProperties(tableStyleId, conditions),
                                                             rowSpan == 1 ? null : () => LastMergedCellBottom(rows[lastRow], column, (index, count) =>
                                                                 CellConditions(RowConditions(lastRow, rows.Count, rows[lastRow].Element(W + "trPr"), look, rowBandSize), index, count, look, columnBandSize)))
                               + cellPadding + DocxTableFormatting.CellMarginCss(tcPr?.Element(W + "tcMar"), isRightToLeft)
                               + (tcPr?.Element(W + "noWrap") is { } noWrap && DocxStyleCascade.IsOn(noWrap.Attribute(W + "val")) ? "white-space:nowrap;" : "");
                if (cellCss.Length > 0) html.Append(" style=\"").Append(cellCss).Append('"');
                html.Append('>');
                // An exact row height clips what does not fit, as Word does. A cell merged down over several
                // rows is as tall as all of them, so only a single-row cell is clipped to this row's height.
                bool isClipped = isExactHeight && rowSpan == 1;
                if (isClipped) html.Append("<div style=\"max-height:").Append(WordParagraphFormatting.TwipsToPt(rowHeight!.Value)).Append("pt;overflow:hidden\">");
                // a formula field in this cell computes over this table (17.16.3.1 cell references)
                Fields.IWordFieldTable? outerTable = FieldContext?.Table;
                if (FieldContext is not null) FieldContext.Table = new DocxFieldTable(rows, rowIndex, cells.IndexOf(cell));
                _cellDepth++;
                yield return new(RenderBlocks(cell.Elements(), html, startsContainer: true, endsContainer: true));
                _paragraphAbove = default;
                _cellDepth--;
                if (FieldContext is not null) FieldContext.Table = outerTable;
                if (isClipped) html.Append("</div>");
                html.Append("</td>");
                column += span;
            }
            int gridAfter = GridSkip(trPr, "gridAfter");
            if (gridAfter > 0) AppendGridGap(html, gridAfter, trPr?.Element(W + "wAfter"));
            underMerge.EndRow(html, rowOpen, hasHeight: rowHeight is > 0);
            html.Append("</tr>");
        }
        html.Append("</table>");
        _tableStyleId = outerTableStyle;
        _tableConditions = outerConditions;
    }

    /// <summary>
    /// Where the rows that repeat at the top of each page end (an index into the rows): after the leading rows with
    /// w:tblHeader on (17.4.49; a header row after a row without it does not repeat: LibreOffice
    /// DomainMapperTableManager.cxx:234-262 counts only while every row so far is a header); with none of them, the table style's first-row part sets tblHeader and the first-row look is on → the first row
    /// (DomainMapperTableHandler.cxx:461-467), unless the first row says tblHeader="0" (DomainMapperTableManager.cxx:264-269).
    /// Deleted rows are not drawn and not counted.
    /// </summary>
    private int HeaderRowEnd(List<XElement> rows, string? tableStyleId, int look)
    {
        int end = 0, firstDrawn = -1;
        bool? firstRowHeader = null;
        for (int i = 0; i < rows.Count; i++)
        {
            XElement? trPr = rows[i].Element(W + "trPr");
            if (trPr?.Element(W + "del") is not null) continue;
            XElement? header = trPr?.Element(W + "tblHeader");
            bool isHeader = header is not null && DocxStyleCascade.IsOn(header.Attribute(W + "val"));
            if (firstDrawn < 0) { firstDrawn = i; if (header is not null) firstRowHeader = isHeader; }
            if (!isHeader) break;
            end = i + 1;
        }
        if (end > 0 || firstDrawn < 0 || firstRowHeader == false || (look & 0x020) == 0) return end;
        foreach (XElement trPr in _styles.TableStyleRowProperties(tableStyleId, DocxTableConditions.FirstRow))
            if (trPr.Element(W + "tblHeader") is { } styleHeader && DocxStyleCascade.IsOn(styleHeader.Attribute(W + "val"))) return firstDrawn + 1;
        return 0;
    }

    /// <summary>
    /// The row's conditional parts, as LibreOffice decides them (DomainMapperTableHandler::endTableGetCellProperties): a header
    /// row (w:tblHeader) or the first row with the first-row look → firstRow; the last row with the last-row look → lastRow;
    /// any other row is banded unless noHBand — odd bands are band1, counted after the first row when it is styled. The band
    /// size w:tblStyleRowBandSize (§17.7.6.7) groups rows per band (LibreOffice ignores it; 1 by default).
    /// </summary>
    private static DocxTableConditions RowConditions(int rowIndex, int rowCount, XElement? trPr, int look, int bandSize)
    {
        if (trPr?.Element(W + "tblHeader") is { } header && DocxStyleCascade.IsOn(header.Attribute(W + "val"))) return DocxTableConditions.FirstRow;
        if (rowIndex == 0 && (look & 0x020) != 0) return DocxTableConditions.FirstRow;
        if (rowIndex == rowCount - 1 && rowIndex > 0 && (look & 0x040) != 0) return DocxTableConditions.LastRow;
        if ((look & 0x200) != 0) return DocxTableConditions.None;
        int band = (rowIndex - ((look & 0x020) != 0 ? 1 : 0)) / bandSize;
        return band % 2 == 0 ? DocxTableConditions.Band1Horizontal : DocxTableConditions.Band2Horizontal;
    }

    /// <summary>The cell's column part (first / last column or a vertical band) added to its row's, plus the corner cell parts.</summary>
    private static DocxTableConditions CellConditions(DocxTableConditions row, int cellIndex, int cellCount, int look, int bandSize)
    {
        DocxTableConditions column = DocxTableConditions.None;
        if (cellIndex == 0 && (look & 0x080) != 0) column = DocxTableConditions.FirstColumn;
        else if (cellIndex == cellCount - 1 && cellIndex > 0 && (look & 0x100) != 0) column = DocxTableConditions.LastColumn;
        else if ((look & 0x400) == 0)
        {
            int band = (cellIndex - ((look & 0x080) != 0 ? 1 : 0)) / bandSize;
            column = band % 2 == 0 ? DocxTableConditions.Band1Vertical : DocxTableConditions.Band2Vertical;
        }
        DocxTableConditions conditions = row | column;
        if (conditions == (DocxTableConditions.FirstColumn | DocxTableConditions.FirstRow)) conditions |= DocxTableConditions.NorthWestCell;
        else if (conditions == (DocxTableConditions.FirstColumn | DocxTableConditions.LastRow)) conditions |= DocxTableConditions.SouthWestCell;
        else if (conditions == (DocxTableConditions.LastColumn | DocxTableConditions.FirstRow)) conditions |= DocxTableConditions.NorthEastCell;
        else if (conditions == (DocxTableConditions.LastColumn | DocxTableConditions.LastRow)) conditions |= DocxTableConditions.SouthEastCell;
        return conditions;
    }

    private static int GridSkip(XElement? trPr, string name) => Math.Max(0, DocxStyleCascade.TwipsAttribute(trPr?.Element(W + name), "val") ?? 0);

    /// <summary>The empty, borderless grid columns a row skips (w:gridBefore / w:gridAfter), w:wBefore / w:wAfter wide.</summary>
    private static void AppendGridGap(StringBuilder html, int columns, XElement? width)
    {
        html.Append("<td class=\"grid-gap\"");
        if (columns > 1) html.Append(" colspan=\"").Append(columns).Append('"');
        html.Append(" style=\"border:none;padding:0;");
        if (DocxTableFormatting.WidthCss(width) is { } css) html.Append("width:").Append(css).Append(';');
        html.Append("\"></td>");
    }

    /// <summary>
    /// Where the table sits across the column. w:jc (ECMA-376 17.4.28): center / right / end move it, as LibreOffice maps them
    /// (ConversionHelper.cxx convertTableJustification: center = CENTER, right and end = RIGHT, anything else = left with the
    /// indent); like the indent it is read in the table's own direction (bidiVisual tables run from the right, LibreOffice
    /// DomainMapperTableManager.cxx: bidiVisual = WritingMode RL_TB). w:tblInd (17.4.51) only for a start-aligned table.
    /// Before Word 2013 (compatibilityMode below 15) the indent places the first cell's TEXT, so the table's edge is the
    /// indent less the first cell's start margin (LibreOffice DomainMapperTableHandler.cxx, "nMode &lt; 15": nLeftMargin -
    /// nLeftBorderDistance, the first row's first cell's margin winning over the table's; no indent given = no shift). Its left margin whatever the table's direction:
    /// the left border distance is taken there (PROP_LEFT_BORDER_DISTANCE), and w:start and w:left are both that (CellMarginHandler.cxx lcl_sprm).
    /// </summary>
    private string TablePlacementCss(XElement? justification, XElement? indentElement, XElement? tableCellMargins, XElement table, int widthTwips, bool isRightToLeft)
    {
        UsedSection |= widthTwips > 0;
        bool staysAtLeft = PageBox.IsRightToLeft && _styles.Compatibility.CompatibilityMode >= 15;
        string? value = (string?)justification?.Attribute(W + "val");
        if (value == "center") return "margin-inline:auto;" + (staysAtLeft ? WordTableSides.AtLeft(widthTwips, ColumnWidthPt, isRightToLeft) : WordTableSides.Centered(widthTwips, ColumnWidthPt));
        if (value is "right" or "end") return "margin-inline-start:auto;" + (staysAtLeft ? WordTableSides.AtLeft(widthTwips, ColumnWidthPt, isRightToLeft) : WordTableSides.AtEnd(widthTwips, ColumnWidthPt));
        // start-aligned: from the table's own start edge, whatever the direction of the paragraphs around it (a bidiVisual
        // table in a left-to-right document starts at the right, a plain one in a right-to-left document at the left)
        if (DocxStyleCascade.TwipsAttribute(indentElement, "w") is not { } indent) indent = 0;
        else if (_styles.Compatibility.CompatibilityMode < 15)
        {
            XElement? firstCellMargins = (In(table, "tr").FirstOrDefault() is { } firstRow ? In(firstRow, "tc").FirstOrDefault() : null)?.Element(W + "tcPr")?.Element(W + "tcMar");
            static int? StartMargin(XElement? margins) => DocxStyleCascade.TwipsAttribute(margins?.Element(W + "start") ?? margins?.Element(W + "left"), "w");
            indent -= Math.Max(0, StartMargin(firstCellMargins) ?? StartMargin(tableCellMargins) ?? DocxTableFormatting.DefaultSideMarginTwips);
        }
        return WordTableSides.StartCss(indent) + (staysAtLeft && isRightToLeft ? WordTableSides.AtLeft(widthTwips, ColumnWidthPt - indent / 20.0, true) : WordTableSides.AtStart(widthTwips, indent, ColumnWidthPt));
    }

    private bool IsInCellOrTextBox(XElement table) => _textBoxDepth > 0 || table.Ancestors(W + "tc").Any();

    private static XElement? LastTableProperty(List<XElement> layers, string name)
        => layers.Select(layer => layer.Element(W + name)).LastOrDefault(element => element is not null);

    /// <summary>
    /// The columns' width in twips of a table that says no width of its own ("auto"); 0: a column has none, or it stands in a cell or a text box. A page draws it that wide, also past the text area
    /// (LibreOffice DomainMapperTableManager.cxx <c>endOfRowAction</c>: TABLE_WIDTH is the grid's sum, FIX); by CSS alone it would be squeezed into it. The continuous view fits its column.
    /// </summary>
    private int OwnColumnsWidth(XElement table)
    {
        if (IsInCellOrTextBox(table)) return 0;
        long sum = 0;
        foreach (XElement column in table.Element(W + "tblGrid")?.Elements(W + "gridCol") ?? [])
        {
            if (DocxStyleCascade.TwipsAttribute(column, "w") is not (> 0 and var width)) return 0;
            sum += width;
        }
        return (int)Math.Min(sum, int.MaxValue);
    }

    private static List<int> GridOf(XElement table, List<XElement> rows)
    {
        static int SpanOf(XElement cell) => DocxStyleCascade.TwipsAttribute(cell.Element(W + "tcPr")?.Element(W + "gridSpan"), "val") ?? 1;
        int columns = 0;
        foreach (XElement row in rows)
            columns = Math.Max(columns, GridSkip(row.Element(W + "trPr"), "gridBefore") + In(row, "tc").Sum(SpanOf) + GridSkip(row.Element(W + "trPr"), "gridAfter"));
        return DocxTableEditor.GridOf(table.Element(W + "tblGrid")?.Elements(W + "gridCol").Select(one => DocxStyleCascade.TwipsAttribute(one, "w") ?? 0) ?? [], columns, OwnWidth);

        int OwnWidth(int column)
        {
            foreach (XElement row in rows)
            {
                int at = GridSkip(row.Element(W + "trPr"), "gridBefore");
                foreach (XElement cell in In(row, "tc"))
                {
                    int span = SpanOf(cell);
                    if (at == column && span == 1 && cell.Element(W + "tcPr")?.Element(W + "tcW") is { } width && (string?)width.Attribute(W + "type") is null or "dxa"
                        && DocxStyleCascade.TwipsAttribute(width, "w") is { } own and > 0) return own;
                    at += span;
                    if (at > column) break;
                }
            }
            return 0;
        }
    }

    /// <summary>The row a cell merged down over `rowSpan` rows ends in; deleted rows are none of them.</summary>
    private static int LastMergedRow(List<XElement> rows, int startRow, int rowSpan)
    {
        int last = startRow;
        for (int row = startRow + 1; rowSpan > 1 && row < rows.Count; row++)
            if (rows[row].Element(W + "trPr")?.Element(W + "del") is null) { last = row; rowSpan--; }
        return last;
    }

    /// <summary>
    /// The line under a merged cell is its last cell's, in the row it ends in: that one's own ("nil": none), else what the table's style gives a cell there - a last row, a band (Word 16: merged-bottom-style-v1.docx). LibreOffice
    /// DomainMapperTableHandler.cxx endTableGetCellProperties ("Only consider the bottom border setting from the last merged cell") reads the cell's own alone, and the style's line is missing there.
    /// </summary>
    private string? LastMergedCellBottom(XElement row, int targetColumn, Func<int, int, DocxTableConditions> conditionsAt)
    {
        int gridBefore = GridSkip(row.Element(W + "trPr"), "gridBefore"), column = gridBefore, index = gridBefore > 0 ? 1 : 0;
        List<XElement> cells = In(row, "tc").ToList();
        int count = cells.Count + index + (GridSkip(row.Element(W + "trPr"), "gridAfter") > 0 ? 1 : 0);
        foreach (XElement cell in cells)
        {
            XElement? tcPr = cell.Element(W + "tcPr");
            if (column == targetColumn)
                return DocxTableFormatting.CellBorders(tcPr, _styles.Theme, _styles.TableStyleCellProperties(_tableStyleId, conditionsAt(index, count))).Bottom;
            column += DocxStyleCascade.TwipsAttribute(tcPr?.Element(W + "gridSpan"), "val") ?? 1;
            index++;
        }
        return null;
    }

    /// <summary>
    /// How many drawn rows a merged cell goes over: a deleted row is none of them (LibreOffice makes no frame for one while changes are hidden, tabfrm.cxx <c>SwTabFrame::SwTabFrame</c>, "skip lines
    /// deleted with track changes"), and counted, the cell would push those of the row after the merge aside.
    /// </summary>
    private static int CountVerticalMergeSpan(List<XElement> rows, int startRow, int targetColumn)
    {
        int span = 1;
        for (int rowIndex = startRow + 1; rowIndex < rows.Count; rowIndex++)
        {
            if (rows[rowIndex].Element(W + "trPr")?.Element(W + "del") is not null) continue;
            int column = GridSkip(rows[rowIndex].Element(W + "trPr"), "gridBefore");
            bool continues = false;
            foreach (XElement cell in In(rows[rowIndex], "tc"))
            {
                XElement? tcPr = cell.Element(W + "tcPr");
                int cellSpan = DocxStyleCascade.TwipsAttribute(tcPr?.Element(W + "gridSpan"), "val") ?? 1;
                if (column == targetColumn)
                {
                    continues = tcPr?.Element(W + "vMerge") is { } merge && ((string?)merge.Attribute(W + "val") ?? "continue") == "continue";
                    break;
                }
                column += cellSpan;
            }
            if (!continues) break;
            span++;
        }
        return span;
    }
}

/// <summary>
/// The paragraphs next to a block that change how it is drawn: the paragraph before and after (border groups) and the
/// paragraphs before it whose deleted marks join them to it. A body block gets them from the window reader (one adjacent
/// block each side, plus the chain of joined paragraphs); blocks inside a cell or a text box from their siblings.
/// </summary>
/// <param name="Beside">The block drawn above (-1) or below (1), a table or a content control too; asked by a paragraph with contextual spacing alone, and read then.</param>
public readonly record struct DocxBlockNeighbours(XElement? Previous, XElement? Next, XElement[]? MergedBefore,
                                                  bool IsFirstInContainer = false, bool IsLastInContainer = false, string? OpenFields = null, Func<int, XElement?>? Beside = null);
