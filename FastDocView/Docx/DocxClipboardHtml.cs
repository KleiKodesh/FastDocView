using System.Globalization;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// A selection's paragraphs as the HTML a copy puts on the clipboard beside its plain text (VS Code's copy writes text/plain and
/// text/html together: src/vs/editor/browser/controller/editContext/clipboardUtils.ts, ClipboardEventUtils.setTextData; the HTML
/// there is the colourised lines, here Word-like paragraphs). Each paragraph is an <c>h1</c>-<c>h6</c> (Word's heading styles)
/// or a <c>p</c>, with its alignment and direction; list items are <c>li</c> in nested <c>ul</c> / <c>ol</c> (bullet or number,
/// by the level's w:numFmt); each run a <c>span</c> with its direct formatting inline (bold, italic, underline, colour, highlight -
/// also as Word's <c>mso-highlight</c> - size, font). The styles the copy uses are rules in its own style sheet, as in Word's copy (scripts/word-copied-sheet-probe.ps1);
/// a paragraph says what is not its style's.
/// Built one paragraph at a time from its XML (no document read): the caller reads the blocks in windows.
/// </summary>
internal sealed class DocxClipboardHtml
{
    private readonly StringBuilder _html = new();
    /// <summary>The open lists, outermost first: "ul" or "ol" per level.</summary>
    private readonly List<string> _lists = [];

    private readonly Func<string?, int> _headingLevelOf;
    private readonly Func<string?, int, int, (bool IsList, bool IsBullet, int NumId, int Level, System.Xml.Linq.XElement? LevelProperties)> _listOf;
    private readonly Func<string?, bool> _styleIsRightToLeft;
    private bool _isRightToLeft;      // the paragraph being written
    private Html.WordRunFormatting _letters = new();      // what its runs look like where they say nothing
    private readonly string? _titleStyleId, _subtitleStyleId;
    /// <summary>The rules of the styles used so far, and the class each has, by style id and tag ("": the tag's own rule).</summary>
    private readonly StringBuilder _sheet = new();
    private readonly Dictionary<(string? Style, string Tag), string> _styleClasses = [];
    private readonly HashSet<string> _selectors = new(StringComparer.Ordinal);
    private readonly Dictionary<string, Html.WordParagraphFormatting> _styleLooks = new(StringComparer.Ordinal);

    private readonly DocxHtml.DocxStyleCascade _tableStyles;
    private readonly IReadOnlyDictionary<string, string>? _linkTargets;
    private readonly HashSet<string> _copiedTableStyles = new(StringComparer.Ordinal);

    /// <param name="headingLevelOf">A paragraph style's heading level (1-9; 0: not a heading).</param>
    /// <param name="listOf">A paragraph's list from its style and direct w:numPr (numId / ilvl, -1 when not set): whether it is a list item, a bullet one, at which level, and the level's w:pPr.</param>
    /// <param name="styleIsRightToLeft">Whether a paragraph of that style (null: the default) runs right to left without a direct w:bidi.</param>
    /// <param name="linkTargets">Where the document's links lead, by relationship.</param>
    /// <param name="titleStyleId">The document's "Title" style and (<paramref name="subtitleStyleId"/>) "Subtitle" (null: none): they have no HTML tag, so they carry Word's class for them.</param>
    public DocxClipboardHtml(Func<string?, int> headingLevelOf, Func<string?, int, int, (bool IsList, bool IsBullet, int NumId, int Level, System.Xml.Linq.XElement? LevelProperties)> listOf, Func<string?, bool> styleIsRightToLeft,
        string? titleStyleId = null, string? subtitleStyleId = null, DocxHtml.DocxStyleCascade? tableStyles = null, IReadOnlyDictionary<string, string>? linkTargets = null)
    {
        _linkTargets = linkTargets;
        _tableStyles = tableStyles ?? new DocxHtml.DocxStyleCascade((System.Xml.Linq.XDocument?)null);
        _headingLevelOf = headingLevelOf;
        _listOf = listOf;
        _styleIsRightToLeft = styleIsRightToLeft;
        _titleStyleId = titleStyleId;
        _subtitleStyleId = subtitleStyleId;
    }

    /// <summary>Word's highlight names (ST_HighlightColor) as CSS colours.</summary>
    private static readonly Dictionary<string, string> HighlightCss = new(StringComparer.Ordinal)
    {
        ["black"] = "#000000", ["blue"] = "#0000FF", ["cyan"] = "#00FFFF", ["green"] = "#00FF00", ["magenta"] = "#FF00FF", ["red"] = "#FF0000",
        ["yellow"] = "#FFFF00", ["white"] = "#FFFFFF", ["darkBlue"] = "#000080", ["darkCyan"] = "#008080", ["darkGreen"] = "#008000",
        ["darkMagenta"] = "#800080", ["darkRed"] = "#800000", ["darkYellow"] = "#808000", ["darkGray"] = "#808080", ["lightGray"] = "#C0C0C0",
    };

    /// <summary>
    /// Paragraph <paramref name="paragraphXml"/>'s text from <paramref name="from"/> to <paramref name="to"/> (edit offsets, as
    /// <see cref="DocxParagraphFormatter.RangeText"/>: nested runs - links, content controls - whole when they start in the range).
    /// </summary>
    public void AddParagraph(string paragraphXml, int from, int to, int? placesBefore = null, int? endPlacesBefore = null, string? tableStyleId = null)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].LocalName != "p") throw new DocxEditRefusedException("Only paragraphs are edited.");
        string prefix = tags[0].Prefix;
        string properties = ParagraphProperties(paragraphXml, tags, prefix);
        string? styleId = Value(properties, prefix, "pStyle");
        int numId = Int(Value(properties, prefix, "numId")) ?? -1;
        int level = Int(Value(properties, prefix, "ilvl")) ?? -1;
        (bool isList, bool isBullet, _, int listLevel, System.Xml.Linq.XElement? levelProperties) = _listOf(styleId, numId, level);
        // (a style of another name with an outline level is a p of its class, as Word writes it: scripts/word-copied-sheet-probe.ps1, run)
        int heading = !isList && _headingLevelOf(styleId) is > 0 and var ofLevel && string.Equals(_tableStyles.NameOf(styleId!), "heading " + ofLevel.ToString(CultureInfo.InvariantCulture), StringComparison.OrdinalIgnoreCase) ? ofLevel : 0;
        string tag = heading is >= 1 and <= 6 ? "h" + heading.ToString(CultureInfo.InvariantCulture) : isList ? "li" : "p";

        // the lists this paragraph sits in: closed down to its level, opened up to it (nested ul / ol)
        int depth = isList ? Math.Min(Math.Max(listLevel, 0), 8) + 1 : 0;
        string kind = isBullet ? "ul" : "ol";
        while (_lists.Count > depth || (_lists.Count == depth && depth > 0 && _lists[depth - 1] != kind)) CloseList();
        while (_lists.Count < depth) { _lists.Add(kind); _html.Append('<').Append(kind).Append('>'); }

        var style = new StringBuilder();
        bool rightToLeft = _isRightToLeft = Value(properties, prefix, "bidi", allowEmpty: true) is { } bidi ? IsOn(bidi) : _styleIsRightToLeft(styleId);
        Html.WordParagraphFormatting look = _tableStyles.ResolveParagraph(styleId, PlacingOf(properties, prefix), tableStyleId, numberingParagraphProperties: levelProperties);
        _letters = look.RunFormatting;
        // what its style's rule says is not said again
        Html.WordParagraphFormatting ofStyle = StyleLook(styleId);
        string? align = (Value(properties, prefix, "jc") ?? (look.Alignment == ofStyle.Alignment ? null : AlignmentValue(look.Alignment))) switch
        {
            "center" => "center",
            "both" or "distribute" or "thaiDistribute" or "lowKashida" or "mediumKashida" or "highKashida" => "justify",
            "left" => rightToLeft ? "right" : "left",     // w:jc left / right are the start / end sides in a right-to-left paragraph (Word)
            "right" => rightToLeft ? "left" : "right",
            "start" => rightToLeft ? "right" : "left",
            "end" => rightToLeft ? "left" : "right",
            _ => null,
        };
        if (align is not null) style.Append("text-align:").Append(align).Append(';');
        AppendPlacing(style, look, rightToLeft, depth, ofStyle);
        _html.Append('<').Append(tag);
        string className = ClassOf(styleId, tag);
        if (className.Length > 0) _html.Append(" class=\"").Append(className).Append('"');
        _html.Append(" dir=\"").Append(rightToLeft ? "rtl" : "ltr").Append('"');
        int attributesEnd = _html.Length;
        AppendRuns(paragraphXml, tags, prefix, from, to, placesBefore, endPlacesBefore);
        string runsHtml = _html.ToString(attributesEnd, _html.Length - attributesEnd);
        string kept = WithBlanksKept(runsHtml);
        _html.Length = attributesEnd;
        if (kept != runsHtml) style.Append("white-space:pre-wrap;");
        if (style.Length > 0) _html.Append(" style=\"").Append(Encode(style.ToString())).Append('"');
        _html.Append('>').Append(kept);
        _html.Append("</").Append(tag).Append('>');
    }

    /// <summary>
    /// A part of ONE paragraph: its letters alone, with all of the look they have there, as Word's own copy (scripts/word-pasted-line-probe.ps1, run: a <c>p</c>, of one word too, parts the line it is
    /// pasted into; a <c>span</c> goes into it, and the paragraph's look stays with its mark). A paragraph taken without its mark is such a part too.
    /// </summary>
    public void AddLetters(string paragraphXml, int from, int to, int? placesBefore = null, int? endPlacesBefore = null, string? tableStyleId = null)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].LocalName != "p") throw new DocxEditRefusedException("Only paragraphs are edited.");
        string prefix = tags[0].Prefix, properties = ParagraphProperties(paragraphXml, tags, prefix);
        Html.WordParagraphFormatting look = _tableStyles.ResolveParagraph(Value(properties, prefix, "pStyle"), null, tableStyleId);
        _letters = look.RunFormatting;
        _isRightToLeft = false;      // (nothing around them says a direction: each run its own)
        int start = _html.Length;
        AppendRuns(paragraphXml, tags, prefix, from, to, placesBefore, endPlacesBefore);
        string runsHtml = _html.ToString(start, _html.Length - start), kept = WithBlanksKept(runsHtml);
        _html.Length = start;
        if (runsHtml.Length == 0) return;
        var style = new StringBuilder();
        AppendLetters(style, _letters, Value(properties, prefix, "bidi", allowEmpty: true) is { } bidi ? IsOn(bidi) : look.IsRightToLeft);
        if (kept != runsHtml) style.Append("white-space:pre-wrap;");
        _html.Append("<span style=\"").Append(Encode(style.ToString())).Append("\">").Append(kept).Append("</span>");
    }

    private static string Points(double points) => points.ToString("0.##", CultureInfo.InvariantCulture) + "pt";

    /// <summary>
    /// Where the paragraph and its lines stand, as Word writes it and reads it (scripts/word-copied-indents-probe.ps1, run): the margins by the PAGE's sides, also right to left; a paragraph that says no
    /// spacing gets HTML's own. A list item (<paramref name="depth"/>: the lists it is in) stands 36 pt further in for each list, its first line 18 pt back, and Word adds its margin to that;
    /// its text-indent Word does not read, only mso-text-indent-alt, and neither there nor as an item's whole indent a 0 (with Keep Source Formatting): a twip stands for it. <paramref name="known"/>: what its style's rule says already; null: this is the rule.
    /// </summary>
    private static void AppendPlacing(StringBuilder style, Html.WordParagraphFormatting look, bool rightToLeft, int depth, Html.WordParagraphFormatting? known)
    {
        const int ListStepTwips = 720, ListHangingTwips = -360;
        void Add(string name, int twips) => style.Append(name).Append(':').Append(Points(twips / 20.0)).Append(';');
        void Space(string side, int twips, bool isAuto, int? knownTwips, bool? isKnownAuto)
        {
            if (isAuto) { if (isKnownAuto != true) style.Append("mso-margin-").Append(side).Append("-alt:auto;"); }
            else if (isKnownAuto != false || knownTwips != twips) Add("margin-" + side, twips);
        }
        Space("top", look.SpaceBeforeTwips, look.IsSpaceBeforeAuto, known?.SpaceBeforeTwips, known?.IsSpaceBeforeAuto);
        Space("bottom", look.SpaceAfterTwips, look.IsSpaceAfterAuto, known?.SpaceAfterTwips, known?.IsSpaceAfterAuto);
        // (the rule's sides are its style's direction's)
        bool isKnownSide = known is not null && known.IsRightToLeft == rightToLeft;
        int start = (depth > 0 && look.LeftIndentTwips == 0 ? 1 : look.LeftIndentTwips) - depth * ListStepTwips, knownStart = known?.LeftIndentTwips ?? 0, knownEnd = known?.RightIndentTwips ?? 0;
        if (!isKnownSide && knownStart != knownEnd) (knownStart, knownEnd) = (knownEnd, knownStart);
        if (known is null || start != knownStart) Add(rightToLeft ? "margin-right" : "margin-left", start);
        if (known is null || look.RightIndentTwips != knownEnd) Add(rightToLeft ? "margin-left" : "margin-right", look.RightIndentTwips);
        int knownFirst = known?.FirstLineIndentTwips ?? 0;
        if (depth == 0) { if (look.FirstLineIndentTwips != knownFirst) Add("text-indent", look.FirstLineIndentTwips); }
        else
        {
            if (knownFirst != 0) Add("text-indent", 0);
            if (look.FirstLineIndentTwips != ListHangingTwips) Add("mso-text-indent-alt", look.FirstLineIndentTwips == 0 ? 1 : look.FirstLineIndentTwips);
        }
        if (known is not null && (known.LineSpacingTwipsOrAuto, known.IsLineSpacingAuto, known.IsLineSpacingExact) == (look.LineSpacingTwipsOrAuto, look.IsLineSpacingAuto, look.IsLineSpacingExact)) return;
        if (!look.HasAutoLineHeight) { Add("line-height", look.LineSpacingTwipsOrAuto); if (look.IsLineSpacingExact) style.Append("mso-line-height-rule:exactly;"); }
        else style.Append("line-height:").Append((look.AutoLineMultiple * 100).ToString("0.##", CultureInfo.InvariantCulture)).Append("%;");
    }

    /// <summary>
    /// A style's letters. Word reads one set for each kind of script (scripts/word-copied-indents-probe.ps1, run): the style's own direction's as plain CSS, which every program reads,
    /// the other one's, where it differs, by Word's names (mso-ansi- for Latin letters, mso-bidi- for right-to-left ones). The font always by both: said once Word takes it for the Latin letters
    /// alone, the others stay Normal's (a size, bold and italic said once are both's; scripts/word-pasted-letters-probe.ps1, run).
    /// </summary>
    private static void AppendLetters(StringBuilder style, Html.WordRunFormatting letters, bool rightToLeft)
    {
        foreach (string one in Letters(letters, rightToLeft)) style.Append(one);
    }

    /// <summary>The same, each of its parts whole: the fonts, the sizes, bold, italic, the underline, the colour.</summary>
    private static IEnumerable<string> Letters(Html.WordRunFormatting letters, bool rightToLeft)
    {
        string other = rightToLeft ? "mso-ansi-" : "mso-bidi-";
        string Both(string name, string own, string others) => $"{name}:{own};" + (others != own ? $"{other}{name}:{others};" : "");
        (string Own, string Other) Pair(string latin, string complex) => rightToLeft ? (complex, latin) : (latin, complex);
        var fonts = new StringBuilder();
        AppendFonts(fonts, Quoted(letters.FontName ?? WordsFont), Quoted(letters.ComplexScriptFontName ?? WordsFont), rightToLeft);
        yield return fonts.ToString();
        (string size, string otherSize) = Pair(Size(letters.FontSizeHalfPoints), Size(letters.ComplexScriptFontSizeHalfPoints));
        yield return Both("font-size", size, otherSize);
        string Toggled(Html.WordToggleProperty property, string on) => letters.Toggles.IsOn(property) ? on : "normal";
        (string weight, string otherWeight) = Pair(Toggled(Html.WordToggleProperty.Bold, "bold"), Toggled(Html.WordToggleProperty.BoldComplexScript, "bold"));
        yield return Both("font-weight", weight, otherWeight);
        (string slant, string otherSlant) = Pair(Toggled(Html.WordToggleProperty.Italic, "italic"), Toggled(Html.WordToggleProperty.ItalicComplexScript, "italic"));
        yield return Both("font-style", slant, otherSlant);
        yield return letters.IsUnderlined ? "text-decoration:underline;" : "text-decoration:none;";
        yield return "color:" + (letters.ColorHex is { Length: 6 } color ? "#" + color : "windowtext") + ";";
    }

    private const string WordsFont = "Times New Roman";      // where neither the styles nor the document's defaults name one (Word, run)
    private const int WordsSizeHalfPoints = 20;      // as well for a w:sz (ECMA-376 17.3.2.38)
    private static string Size(int halfPoints) => Points((halfPoints > 0 ? halfPoints : WordsSizeHalfPoints) / 2.0);

    /// <summary>The fonts of both kinds of letters: the own kind's plain, which every program reads, and both by Word's names.</summary>
    private static void AppendFonts(StringBuilder style, string latin, string complex, bool isComplex)
    {
        style.Append("font-family:").Append(isComplex ? complex : latin).Append(';');
        if (isComplex && latin != complex) style.Append("mso-ascii-font-family:").Append(latin).Append(";mso-hansi-font-family:").Append(latin).Append(';');
        style.Append("mso-bidi-font-family:").Append(complex).Append(';');
    }

    /// <summary>What of the paragraph's own properties says where it stands (w:spacing, w:ind, and w:numPr: whether its list is its own or its style's), in a w:pPr.</summary>
    private static System.Xml.Linq.XElement PlacingOf(string properties, string prefix)
    {
        System.Xml.Linq.XNamespace w = DocxHtml.DocxStyleCascade.W;
        var placing = new System.Xml.Linq.XElement(w + "pPr");
        if (Value(properties, prefix, "numId") is { } numId) placing.Add(new System.Xml.Linq.XElement(w + "numPr", new System.Xml.Linq.XElement(w + "numId", new System.Xml.Linq.XAttribute(w + "val", numId))));
        foreach (string name in new[] { "spacing", "ind" })
            if (ElementAt(properties, prefix, name) is var (start, end) && end > 0)
            {
                var element = new System.Xml.Linq.XElement(w + name);
                foreach ((string attribute, string value) in AttributesOf(properties, start, end))
                    if (attribute.StartsWith(prefix, StringComparison.Ordinal) && attribute.IndexOf(':', prefix.Length) < 0) element.SetAttributeValue(w + attribute.Substring(prefix.Length), value);
                placing.Add(element);
            }
        return placing;
    }

    /// <summary>Text in the style sheet: in quotes, what would end it, the rule or the sheet as Word's escapes: four digits, no blank after them.</summary>
    private static string Quoted(string text) => "\"" + Regex.Replace(text, @"[\p{Cc}""\\{}<>,;]", one => "\\" + ((int)one.Value[0]).ToString("X4", CultureInfo.InvariantCulture)) + "\"";
    /// <summary>The look the style alone gives, resolved once for a copy.</summary>
    private Html.WordParagraphFormatting StyleLook(string? styleId)
    {
        if (!_styleLooks.TryGetValue(styleId ?? "", out Html.WordParagraphFormatting? look)) _styleLooks[styleId ?? ""] = look = _tableStyles.ResolveParagraph(styleId, null);
        return look;
    }
    private static string? AlignmentValue(Html.WordParagraphAlignment? alignment) => alignment switch
    {
        Html.WordParagraphAlignment.Center => "center", Html.WordParagraphAlignment.Justify => "both", Html.WordParagraphAlignment.End => "end", Html.WordParagraphAlignment.Start => "start", _ => null,
    };

    /// <summary>
    /// The class of a paragraph of this style ("": none, a heading's rule is its tag's), its rule put in the sheet the first time: all of the style's look, as Word's clipboard has it, since to Word what a rule leaves out is
    /// HTML's own. Word makes of it the document's own style of the name, or a new one with this look; Keep Source Formatting gives the paragraphs the look (scripts/word-copied-sheet-probe.ps1, run).
    /// </summary>
    private string ClassOf(string? styleId, string tag)
    {
        if (styleId == _tableStyles.DefaultParagraphStyleId) styleId = null;
        string kind = tag[0] == 'h' ? tag : "";
        if (_styleClasses.TryGetValue((styleId, kind), out string? name)) return name;
        if (_selectors.Count == 0 && (styleId is not null || kind.Length > 0)) ClassOf(null, "p");      // Normal's always: the page takes from a rule what is not Normal's (fastDocViewPasteStyles.ts)
        bool isNamed = false;
        name = kind.Length > 0 && !_selectors.Contains(kind) ? ""
             : styleId is null ? "MsoNormal" : styleId == _titleStyleId ? "MsoTitle" : styleId == _subtitleStyleId ? "MsoSubtitle" : null;
        if (name is null) { isNamed = true; name = "fdv-style-" + (_styleClasses.Count + 1).ToString(CultureInfo.InvariantCulture); }
        _styleClasses[(styleId, kind)] = name;
        string selector = kind.Length == 0 ? $"p.{name}, li.{name}" : name.Length == 0 ? kind : kind + "." + name;
        _selectors.Add(selector);
        Html.WordParagraphFormatting look = StyleLook(styleId);
        _sheet.Append(selector).Append(" {");
        if (isNamed && _tableStyles.NameOf(styleId!) is { Length: > 0 } styleName) _sheet.Append("mso-style-name:").Append(Quoted(styleName)).Append(';');
        AppendPlacing(_sheet, look, look.IsRightToLeft, 0, null);
        AppendLetters(_sheet, look.RunFormatting, look.IsRightToLeft);
        if (look.Alignment is { } alignment)
            _sheet.Append("text-align:").Append(alignment switch
            {
                Html.WordParagraphAlignment.Center => "center", Html.WordParagraphAlignment.Justify => "justify",
                Html.WordParagraphAlignment.End => look.IsRightToLeft ? "left" : "right", _ => look.IsRightToLeft ? "right" : "left",
            }).Append(';');
        if (look.IsRightToLeft) _sheet.Append("direction:rtl;");
        if (look.ShadingHex is { Length: 6 } shading) _sheet.Append("background:#").Append(shading).Append(';');
        if (look.OutlineLevel >= 0) _sheet.Append("mso-outline-level:").Append((look.OutlineLevel + 1).ToString(CultureInfo.InvariantCulture)).Append(';');
        _sheet.Append("}\n");
        return name;
    }

    /// <summary>A block the editor does not model (a table, a field...): its paragraphs' plain text, one <c>p</c> each.</summary>
    public void AddPlainParagraphs(IEnumerable<string> paragraphs)
    {
        while (_lists.Count > 0) CloseList();
        foreach (string paragraph in paragraphs)
        {
            string text = Encode(paragraph), kept = WithBlanksKept(text);
            _html.Append("<p class=\"").Append(ClassOf(null, "p")).Append(kept == text ? "\">" : "\" style=\"white-space:pre-wrap;\">").Append(kept).Append("</p>");
        }
    }

    /// <summary>Selected cells as a table of them alone; where a row has none between the others an empty one (LibreOffice copies them so, run).</summary>
    public void AddCells(DocxTableText text, DocxTableEditor.SelectedCells cells) =>
        AddTable(text, cells.Range.Table, cells.Range.Table.Rows.Skip(cells.Range.FirstRow).Take(cells.Range.LastRow - cells.Range.FirstRow + 1), [.. cells.Cells]);

    /// <summary>A whole table.</summary>
    public void AddTable(DocxTableText text) => AddTable(text, text.Root);
    private void AddTable(DocxTableText text, DocxTableText.Table table) =>
        AddTable(text, table, table.Rows.Where(row => !row.IsDeleted), [.. table.Rows.SelectMany(row => row.Cells).Where(cell => !cell.IsDeleted)]);

    private void AddTable(DocxTableText text, DocxTableText.Table table, IEnumerable<DocxTableText.Row> rows, HashSet<DocxTableText.Cell> taken)
    {
        while (_lists.Count > 0) CloseList();
        List<(DocxTableText.Row Row, List<DocxTableText.Cell> Cells)> shown = [.. rows.Select(row => (row, row.Cells.FindAll(taken.Contains)))];
        List<int> grid = DocxTableEditor.GridOf(table), edges = [.. shown.SelectMany(row => row.Cells).SelectMany(cell => new[] { cell.Column, cell.Column + cell.Span }).Distinct().OrderBy(edge => edge)];
        int WidthOf(int from, int to) => grid.Skip(from).Take(to - from).Sum();
        var look = new DocxCopiedTableLook(text, table, _tableStyles);
        bool isWhole = table.RowsBefore + table.RowsAfter == 0 && taken.Count == table.Rows.Sum(row => row.Cells.Count);
        _html.Append("<table").Append(look.Table([.. edges.Skip(1).Select((edge, i) => WidthOf(edges[i], edge))], isWhole, _copiedTableStyles)).Append('>');
        int headers = shown.TakeWhile(row => look.IsHeader(row.Row)).Count();
        if (headers > 0) _html.Append("<thead>");
        for (int row = 0; row < shown.Count; row++)
        {
            if (row > 0 && row == headers) _html.Append("</thead>");
            _html.Append("<tr").Append(look.Row(shown[row].Row)).Append('>');
            int at = edges.Count > 0 ? edges[0] : 0;
            // no `cell`: the row has no selected cell there, marked as Word marks the room beside a shorter row
            void Open(int to, int down, DocxTableText.Cell? cell = null)
            {
                int across = edges.IndexOf(to) - edges.IndexOf(at);
                _html.Append("<td");
                if (across > 1) _html.Append(" colspan=\"").Append(across).Append('"');
                if (down > 1) _html.Append(" rowspan=\"").Append(down).Append('"');
                string width = "width:" + (WidthOf(at, to) / 20.0).ToString("0.#", CultureInfo.InvariantCulture) + "pt;";
                _html.Append(cell is null ? " style=\"mso-cell-special:placeholder;border:none;vertical-align:top;" + width + "\"" : look.Cell(cell, row == 0, row + down == shown.Count, at == edges[0], to == edges[edges.Count - 1], width)).Append('>');
                at = to;
            }
            foreach (DocxTableText.Cell cell in shown[row].Cells)
            {
                if (cell.Column > at) { Open(cell.Column, 1); _html.Append("</td>"); }
                bool Goes(int down) => row + down < shown.Count && shown[row + down].Cells.Exists(below => below.Column == cell.Column && below.VerticalMerge == "continue");
                if (cell.VerticalMerge == "continue" && row > 0 && shown[row - 1].Cells.Exists(above => above.Column == cell.Column && above.VerticalMerge.Length > 0)) { at = cell.Column + cell.Span; continue; }
                int rowsDown = 1;
                if (cell.VerticalMerge.Length > 0) while (Goes(rowsDown)) rowsDown++;
                Open(cell.Column + cell.Span, rowsDown, cell);
                AddCellContent(text, cell, look.StyleId);
                _html.Append("</td>");
            }
            if (edges.Count > 0 && at < edges[edges.Count - 1]) { Open(edges[edges.Count - 1], 1); _html.Append("</td>"); }
            _html.Append("</tr>");
        }
        _html.Append(headers > 0 && headers == shown.Count ? "</thead></table>" : "</table>");
    }

    private void AddCellContent(DocxTableText text, DocxTableText.Cell cell, string? tableStyleId)
    {
        for (int i = text.FirstParagraphAfter(cell.Start); i < text.Paragraphs.Count && text.Paragraphs[i].Start < cell.End;)
        {
            DocxTableText.Paragraph paragraph = text.Paragraphs[i];
            if (ReferenceEquals(paragraph.Cell, cell))
            {
                string xml = text.XmlOf(paragraph);
                try { AddParagraph(xml, 0, int.MaxValue, tableStyleId: tableStyleId); }
                catch (DocxEditRefusedException) { AddPlainParagraphs(DocxParagraphFormatter.PlainParagraphs(xml)); }
                i++;
                continue;
            }
            DocxTableText.Table inner = paragraph.Cell.Row.Table;
            while (!ReferenceEquals(inner.Parent, cell)) inner = inner.Parent!.Row.Table;
            AddTable(text, inner);
            i = inner.LastParagraph + 1;
        }
        while (_lists.Count > 0) CloseList();
    }

    /// <summary>
    /// The copy as the page writes it on the clipboard: its styles in a sheet before it, as Word's own. Chromium keeps the sheet and puts the whole page inside the clipboard's fragment (run, 159), where Word reads it all the same.
    /// </summary>
    public override string ToString()
    {
        while (_lists.Count > 0) CloseList();
        return _html.Length == 0 ? "" : $"<html><head><style><!--\n{_sheet}--></style></head><body><!--StartFragment-->{_html}<!--EndFragment--></body></html>";
    }

    private void CloseList()
    {
        _html.Append("</").Append(_lists[_lists.Count - 1]).Append('>');
        _lists.RemoveAt(_lists.Count - 1);
    }

    private void AppendRuns(string paragraphXml, List<DocxEditXmlTag> tags, string prefix, int from, int to, int? placesBefore, int? endPlacesBefore)
    {
        if (DocxNoteFields.TakenFrom(ref paragraphXml) is { } fields)
        {
            (paragraphXml, from, to) = fields.WithResults(fields.WithoutHidden(paragraphXml), from, to);
            tags = DocxEditXmlTags.Read(paragraphXml);
        }
        var direct = new HashSet<int>(DocxRunEditor.RunIndexes(paragraphXml, tags));
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        var range = new DocxRangeContent.Taken(paragraphXml, from, to, runs.Sum(one => one.text.Length), placesBefore, endPlacesBefore);
        int run = 0, position = 0, linkEnd = 0;
        string? link = null;
        bool isInLink = false;
        void Append(int at, string runXml, string text)
        {
            if (text.Length == 0) return;
            if (isInLink && at >= linkEnd) { _html.Append("</a>"); isInLink = false; }
            if (link is not null && !isInLink && at < linkEnd) { _html.Append("<a href=\"").Append(Encode(link)).Append("\">"); isInLink = true; }
            AppendRun(runXml, prefix, text);
        }
        for (int i = 1; i < tags.Count; i++)
        {
            if (tags[i] is { LocalName: "hyperlink", Kind: DocxEditXmlTagKind.Open } && tags[i].Prefix == prefix)
            {
                if (isInLink) { _html.Append("</a>"); isInLink = false; }
                (link, linkEnd) = (LinkOf(paragraphXml, tags[i], prefix), tags[DocxEditXmlTags.CloseOf(tags, i)].Start);
                continue;
            }
            if (tags[i].LocalName != "r" || tags[i].Prefix != prefix || tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            if (tags[i].Kind == DocxEditXmlTagKind.Empty)
            {
                if (direct.Contains(i) && run < runs.Count && runs[run].start == tags[i].Start) run++;      // an empty run: no text
                continue;
            }
            int close = DocxEditXmlTags.CloseOf(tags, i);
            string runXml = paragraphXml.Substring(tags[i].Start, tags[close].End - tags[i].Start);
            if (direct.Contains(i))
            {
                (_, _, string runText) = runs[run++];
                int clipStart = Math.Min(Math.Max(from - position, 0), runText.Length);
                int clipEnd = Math.Min(Math.Max(to - position, clipStart), runText.Length);
                Append(tags[i].Start, runXml, runText.Substring(clipStart, clipEnd - clipStart));
                position += runText.Length;
            }
            else if (range.Takes(position, tags[i].Start)) Append(tags[i].Start, runXml, DocxRunEditor.RunText(runXml, keepsCodes: true));
            i = close;
        }
        if (isInLink) _html.Append("</a>");
    }

    /// <summary>Where a w:hyperlink leads, a bookmark of the document by its name; null: nowhere that is safe to follow (<see cref="DocxHtml.DocxBlockHtmlRenderer.LinkTag"/>).</summary>
    private string? LinkOf(string xml, DocxEditXmlTag tag, string prefix)
    {
        string? target = null, bookmark = null;
        foreach ((string name, string value) in AttributesOf(xml, tag.Start, tag.End))
            if (name == prefix + "anchor") bookmark = value;
            else if (name.EndsWith(":id", StringComparison.Ordinal)) _linkTargets?.TryGetValue(value, out target);
        if (bookmark is { Length: > 0 }) target += "#" + bookmark;
        return DocxHtml.DocxBlockHtmlRenderer.LinkTag(target, null) is null ? null : target!.Trim();
    }

    private void AppendRun(string runXml, string prefix, string text)
    {
        if (text.Length == 0) return;
        string properties = RunProperties(runXml, prefix);
        // its character style: what it changes of the paragraph's letters, then the run's own over it
        if (Value(properties, prefix, "rStyle") is { Length: > 0 } characterStyle)
        {
            bool isRunComplex = IsComplex(properties, prefix);
            System.Xml.Linq.XNamespace w = DocxHtml.DocxStyleCascade.W;
            Html.WordRunFormatting around = _letters, styled = _tableStyles.ResolveRun(around, new System.Xml.Linq.XElement(w + "rPr", new System.Xml.Linq.XElement(w + "rStyle", new System.Xml.Linq.XAttribute(w + "val", characterStyle))));
            string changed = string.Concat(Letters(styled, isRunComplex).Except(Letters(around, isRunComplex)));
            if (changed.Length > 0)
            {
                _html.Append("<span style=\"").Append(Encode(changed)).Append("\">");
                _letters = styled;
                AppendLettersOf(properties, prefix, text);
                _letters = around;
                _html.Append("</span>");
                return;
            }
        }
        AppendLettersOf(properties, prefix, text);
    }

    /// <summary>Right-to-left (w:rtl) and complex-script (w:cs) letters go by bCs, iCs, szCs and the cs font alone (DocxStyleCascade.ResolveToggles).</summary>
    private static bool IsComplex(string properties, string prefix) => new[] { "rtl", "cs" }.Any(name => Value(properties, prefix, name, allowEmpty: true) is { } on && IsOn(on));

    private void AppendLettersOf(string properties, string prefix, string text)
    {
        // right-to-left text in a left-to-right paragraph says so, as in Word's own copy; without it Word pastes it as left-to-right text in another font
        bool turns = !_isRightToLeft && Value(properties, prefix, "rtl", allowEmpty: true) is { } rtl && IsOn(rtl);
        var style = new StringBuilder();
        // what is taken off is said: the style may have it on
        bool isComplex = IsComplex(properties, prefix);
        // Word keeps two sets for a run, whatever letters it has. What is said plainly it takes for both, so the other set's is said by its name: the run's, else what the paragraph gives it (as Word's own copy: a w:b alone is
        // font-weight:bold;mso-bidi-font-weight:normal). What the run says of the other set alone, by that name alone (scripts/word-pasted-letters-probe.ps1, run)
        void Both(string name, string? latin, string? complex, string latinBefore, string complexBefore)
        {
            string? own = isComplex ? complex : latin, others = isComplex ? latin : complex;
            if (own is not null) { style.Append(name).Append(':').Append(own).Append(';'); others ??= isComplex ? latinBefore : complexBefore; }
            if (others is not null && others != own) style.Append(isComplex ? "mso-ansi-" : "mso-bidi-").Append(name).Append(':').Append(others).Append(';');
        }
        string? Toggle(string name, string on) => Value(properties, prefix, name, allowEmpty: true) is { } value ? IsOn(value) ? on : "normal" : null;
        string Before(Html.WordToggleProperty property, string on) => _letters.Toggles.IsOn(property) ? on : "normal";
        Both("font-weight", Toggle("b", "bold"), Toggle("bCs", "bold"), Before(Html.WordToggleProperty.Bold, "bold"), Before(Html.WordToggleProperty.BoldComplexScript, "bold"));
        Both("font-style", Toggle("i", "italic"), Toggle("iCs", "italic"), Before(Html.WordToggleProperty.Italic, "italic"), Before(Html.WordToggleProperty.ItalicComplexScript, "italic"));
        if (Value(properties, prefix, "u") is { } underline) style.Append(underline != "none" ? "text-decoration:underline;" : "text-decoration:none;");
        string? color = Value(properties, prefix, "color");
        if (color is not null && Regex.IsMatch(color, @"\A[0-9A-Fa-f]{6}\z")) style.Append("color:#").Append(color.ToUpperInvariant()).Append(';');
        else if (color == "auto" && _letters.ColorHex is not null) style.Append("color:windowtext;");      // over a style with a colour, as Word's own copy (scripts/word-copied-auto-colour-probe.ps1, run)
        if (Value(properties, prefix, "highlight") is { } highlight && HighlightCss.TryGetValue(highlight, out string? css))
            style.Append("background:").Append(css).Append(";mso-highlight:").Append(highlight).Append(';');
        string? SizeOf(string name) => Int(Value(properties, prefix, name)) is int halfPoints and > 0 ? Size(halfPoints) : null;
        Both("font-size", SizeOf("sz"), SizeOf("szCs"), Size(_letters.FontSizeHalfPoints), Size(_letters.ComplexScriptFontSizeHalfPoints));
        (string? latinFont, string? complexFont) = FontsOf(properties, prefix);
        static string InQuotes(string font) => "'" + font.Replace("'", "") + "'";
        string latinName = InQuotes(latinFont ?? _letters.FontName ?? WordsFont), complexName = InQuotes(complexFont ?? _letters.ComplexScriptFontName ?? WordsFont);
        if ((isComplex ? complexFont : latinFont) is not null) AppendFonts(style, latinName, complexName, isComplex);
        else if (complexFont is not null) style.Append("mso-bidi-font-family:").Append(complexName).Append(';');
        else if (latinFont is not null) style.Append("mso-ascii-font-family:").Append(latinName).Append(";mso-hansi-font-family:").Append(latinName).Append(';');
        if (style.Length > 0 || turns)
        {
            _html.Append("<span").Append(turns ? " dir=\"rtl\"" : "");
            if (style.Length > 0) _html.Append(" style=\"").Append(WebUtility.HtmlEncode(style.ToString())).Append('"');
            _html.Append('>');
        }
        // a break inside the run is a line break (its blanks and tabs: WithBlanksKept)
        string[] lines = text.Split('\n');
        for (int line = 0; line < lines.Length; line++)
        {
            if (line > 0) _html.Append("<br>");
            _html.Append(Encode(lines[line]));
        }
        if (style.Length > 0 || turns) _html.Append("</span>");
    }

    private static readonly Regex Piece = new(@"<[^>]*>|[^<]+", RegexOptions.Compiled);
    private static readonly Regex LineEndsHere = new(@"\G(?:</\w+>)*(?:<br>|\z)", RegexOptions.Compiled);

    /// <summary>
    /// A paragraph's runs with the blanks and tabs HTML would lose marked as Word marks them in its own clipboard HTML (scripts/word-copied-blanks-probe.ps1;
    /// it knows no white-space): repeated blanks, and one at a line's start or end, as no-break ones and a blank in mso-spacerun, a tab in
    /// mso-tab-count around the tab itself, which a browser and LibreOffice keep by the paragraph's white-space. The app's own copy has the
    /// same (fastDocViewCopiedBlanks.ts).
    /// </summary>
    internal static string WithBlanksKept(string runsHtml)
    {
        if (runsHtml.IndexOf(' ') < 0 && runsHtml.IndexOf('\t') < 0) return runsHtml;
        var kept = new StringBuilder(runsHtml.Length + 64);
        bool isStart = true;      // before it stands a blank or the line's start
        for (Match piece = Piece.Match(runsHtml); piece.Success; piece = piece.NextMatch())
        {
            string text = piece.Value;
            if (text[0] == '<') { kept.Append(text); if (text == "<br>") isStart = true; continue; }
            bool isEnd = text[text.Length - 1] == ' ' && LineEndsHere.IsMatch(runsHtml, piece.Index + piece.Length);
            for (int at = 0; at < text.Length;)
            {
                if (text[at] == '\t') { kept.Append("<span style=\"mso-tab-count:1\">\t</span>"); at++; continue; }
                if (text[at] != ' ') { kept.Append(text[at++]); continue; }
                int end = at;
                while (end < text.Length && text[end] == ' ') end++;
                if (end - at == 1 && !(isStart && at == 0) && !(isEnd && end == text.Length)) kept.Append(' ');
                else
                {
                    kept.Append("<span style=\"mso-spacerun:yes\">").Append("&nbsp;");
                    for (int more = at + 2; more < end; more++) kept.Append("&nbsp;");
                    if (end - at > 1) kept.Append(' ');
                    kept.Append("</span>");
                }
                at = end;
            }
            isStart = text[text.Length - 1] == ' ';
        }
        return kept.ToString();
    }

    private static string Encode(string text) => WebUtility.HtmlEncode(text);

    private static bool IsOn(string value) => value is "" or "1" or "true" or "on";

    private static int? Int(string? value) => int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int number) ? number : null;

    /// <summary>The fonts a run's w:rFonts names for Latin letters (ASCII / high ANSI) and for right-to-left ones; null: it does not say (theme fonts not resolved).</summary>
    private static (string? Latin, string? Complex) FontsOf(string properties, string prefix)
    {
        (int start, int end) = ElementAt(properties, prefix, "rFonts");
        if (end == 0) return default;
        var fonts = AttributesOf(properties, start, end).ToList();
        string? Named(string attribute) => fonts.Find(one => one.Name == prefix + attribute).Value is { Length: > 0 } font ? font : null;
        return (Named("ascii") ?? Named("hAnsi"), Named("cs"));
    }

    // (no regular expressions for these: a paragraph asks for some twenty names, more patterns than .NET keeps parsed, so that each was parsed again for every paragraph and run: 2.7 s for 80,000 paragraphs)
    /// <summary>Where the first tag of <paramref name="name"/> in <paramref name="properties"/> begins and ends; (0, 0): there is none.</summary>
    private static (int Start, int End) ElementAt(string properties, string prefix, string name)
    {
        for (int at = properties.IndexOf('<'); at >= 0; at = properties.IndexOf('<', at + 1))
        {
            int over = at + 1 + prefix.Length + name.Length;
            if (over >= properties.Length) return default;
            if (string.CompareOrdinal(properties, at + 1, prefix, 0, prefix.Length) != 0 || string.CompareOrdinal(properties, at + 1 + prefix.Length, name, 0, name.Length) != 0) continue;
            if (properties[over] is not ('/' or '>') && !char.IsWhiteSpace(properties[over])) continue;
            int end = properties.IndexOf('>', over);
            return end < 0 ? default : (at, end + 1);
        }
        return default;
    }

    /// <summary>The attributes of the tag at [<paramref name="start"/>, <paramref name="end"/>), each by its whole name.</summary>
    private static IEnumerable<(string Name, string Value)> AttributesOf(string xml, int start, int end)
    {
        for (int at = start; ;)
        {
            int equals = xml.IndexOf('=', at, end - at);
            if (equals < 0) yield break;
            int first = equals, open = equals + 1;
            while (first > at && char.IsWhiteSpace(xml[first - 1])) first--;
            int last = first;
            while (first > at && !char.IsWhiteSpace(xml[first - 1])) first--;
            while (open < end && xml[open] is not ('"' or '\'')) open++;
            int close = open < end ? xml.IndexOf(xml[open], open + 1, end - open - 1) : -1;
            if (close < 0) yield break;
            yield return (xml.Substring(first, last - first), WebUtility.HtmlDecode(xml.Substring(open + 1, close - open - 1)));
            at = close + 1;
        }
    }

    /// <summary>
    /// The w:val of the first <paramref name="name"/> element in <paramref name="properties"/>; with <paramref name="allowEmpty"/>
    /// "" when the element has no w:val (a toggle on). Null when there is no such element.
    /// </summary>
    private static string? Value(string properties, string prefix, string name, bool allowEmpty = false)
    {
        (int start, int end) = ElementAt(properties, prefix, name);
        if (end == 0) return null;
        foreach ((string attribute, string value) in AttributesOf(properties, start, end))
            if (attribute == prefix + "val") return value;
        return allowEmpty ? "" : null;
    }

    /// <summary>The paragraph's own w:pPr inner XML (its w:rPr - the mark's run properties - left out), "" when it has none.</summary>
    private static string ParagraphProperties(string xml, List<DocxEditXmlTag> tags, string prefix)
    {
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return "";
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            DocxEditXmlTag pPr = tags[child];
            if (pPr.LocalName != "pPr" || pPr.Prefix != prefix) continue;
            if (pPr.Kind == DocxEditXmlTagKind.Empty) return "";
            var inner = new StringBuilder();
            foreach (int property in DocxEditXmlTags.ChildrenOf(tags, child))
            {
                if (tags[property].LocalName is "rPr" or "sectPr" or "pPrChange") continue;
                int end = tags[DocxEditXmlTags.CloseOf(tags, property)].End;
                inner.Append(xml, tags[property].Start, end - tags[property].Start);
            }
            return inner.ToString();
        }
        return "";
    }

    /// <summary>The run's own w:rPr inner XML (its w:rPrChange left out), "" when it has none.</summary>
    private static string RunProperties(string run, string prefix)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return "";
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != "rPr" || tags[child].Prefix != prefix) continue;
            if (tags[child].Kind == DocxEditXmlTagKind.Empty) return "";
            var inner = new StringBuilder();
            foreach (int property in DocxEditXmlTags.ChildrenOf(tags, child))
            {
                if (tags[property].LocalName == "rPrChange") continue;
                int end = tags[DocxEditXmlTags.CloseOf(tags, property)].End;
                inner.Append(run, tags[property].Start, end - tags[property].Start);
            }
            return inner.ToString();
        }
        return "";
    }
}
