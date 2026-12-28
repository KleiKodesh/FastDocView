using System.Globalization;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// A selection's paragraphs as the HTML a copy puts on the clipboard beside its plain text (VS Code's copy writes text/plain and
/// text/html together: src/vs/editor/browser/controller/editContext/clipboardUtils.ts, ClipboardEventUtils.setTextData; the HTML
/// there is the colourised lines, here Word-like paragraphs). Each paragraph is an <c>h1</c>-<c>h6</c> (its style's heading level)
/// or a <c>p</c>, with its alignment and direction; list items are <c>li</c> in nested <c>ul</c> / <c>ol</c> (bullet or number,
/// by the level's w:numFmt); each run a <c>span</c> with its direct formatting inline (bold, italic, underline, colour, highlight -
/// also as Word's <c>mso-highlight</c> - size, font). Inline styles only: the HTML goes where the document's stylesheet is not.
/// Built one paragraph at a time from its XML (no document read): the caller reads the blocks in windows.
/// </summary>
internal sealed class DocxClipboardHtml
{
    private readonly StringBuilder _html = new();
    /// <summary>The open lists, outermost first: "ul" or "ol" per level.</summary>
    private readonly List<string> _lists = [];

    private readonly Func<string?, int> _headingLevelOf;
    private readonly Func<string?, int, int, (bool IsList, bool IsBullet, int NumId, int Level)> _listOf;
    private readonly Func<string?, bool> _styleIsRightToLeft;
    private bool _isRightToLeft;      // the paragraph being written
    private readonly string? _titleStyleId, _subtitleStyleId;
    private readonly Func<string, string?>? _styleCssOf;
    /// <summary>The class each other style got, by style id ("": it needs none).</summary>
    private readonly Dictionary<string, string> _styleClasses = new(StringComparer.Ordinal);

    private readonly DocxHtml.DocxStyleCascade _tableStyles;
    private readonly HashSet<string> _copiedTableStyles = new(StringComparer.Ordinal);

    /// <param name="headingLevelOf">A paragraph style's heading level (1-9; 0: not a heading).</param>
    /// <param name="listOf">A paragraph's list from its style and direct w:numPr (numId / ilvl, -1 when not set): whether it is a list item, a bullet one, at which level.</param>
    /// <param name="styleIsRightToLeft">Whether a paragraph of that style (null: the default) runs right to left without a direct w:bidi.</param>
    /// <param name="titleStyleId">The document's "Title" style and (<paramref name="subtitleStyleId"/>) "Subtitle" (null: none): they have no HTML tag, so they carry Word's class for them.</param>
    /// <param name="styleCssOf">Any other style's rule as Word's clipboard CSS has it (null: none): the style's first paragraph carries it in <c>data-word-style</c>, all of them its class.</param>
    public DocxClipboardHtml(Func<string?, int> headingLevelOf, Func<string?, int, int, (bool IsList, bool IsBullet, int NumId, int Level)> listOf, Func<string?, bool> styleIsRightToLeft,
        string? titleStyleId = null, string? subtitleStyleId = null, Func<string, string?>? styleCssOf = null, DocxHtml.DocxStyleCascade? tableStyles = null)
    {
        _tableStyles = tableStyles ?? new DocxHtml.DocxStyleCascade((System.Xml.Linq.XDocument?)null);
        _headingLevelOf = headingLevelOf;
        _listOf = listOf;
        _styleIsRightToLeft = styleIsRightToLeft;
        _titleStyleId = titleStyleId;
        _subtitleStyleId = subtitleStyleId;
        _styleCssOf = styleCssOf;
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
    public void AddParagraph(string paragraphXml, int from, int to, bool startsPastNested = false, bool? endsPastNested = null, string? tableStyleId = null)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].LocalName != "p") throw new DocxEditRefusedException("Only paragraphs are edited.");
        string prefix = tags[0].Prefix;
        string properties = ParagraphProperties(paragraphXml, tags, prefix);
        string? styleId = Value(properties, prefix, "pStyle");
        int numId = Int(Value(properties, prefix, "numId")) ?? -1;
        int level = Int(Value(properties, prefix, "ilvl")) ?? -1;
        (bool isList, bool isBullet, _, int listLevel) = _listOf(styleId, numId, level);
        int heading = isList ? 0 : _headingLevelOf(styleId);
        string tag = heading is >= 1 and <= 6 ? "h" + heading.ToString(CultureInfo.InvariantCulture) : isList ? "li" : "p";

        // the lists this paragraph sits in: closed down to its level, opened up to it (nested ul / ol)
        int depth = isList ? Math.Min(Math.Max(listLevel, 0), 8) + 1 : 0;
        string kind = isBullet ? "ul" : "ol";
        while (_lists.Count > depth || (_lists.Count == depth && depth > 0 && _lists[depth - 1] != kind)) CloseList();
        while (_lists.Count < depth) { _lists.Add(kind); _html.Append('<').Append(kind).Append('>'); }

        var style = new StringBuilder();
        bool rightToLeft = _isRightToLeft = Value(properties, prefix, "bidi", allowEmpty: true) is { } bidi ? IsOn(bidi) : _styleIsRightToLeft(styleId);
        string? align = Value(properties, prefix, "jc") switch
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
        // Word gives a paragraph that says nothing HTML's own spacing, and one with no class HTML's own style and font, Times New Roman (scripts/word-paste-ours-check.ps1)
        Html.WordParagraphFormatting look = _tableStyles.ResolveParagraph(styleId, SpacingOf(properties, prefix), tableStyleId);
        void Space(string side, int twips, bool isAuto) { if (!isAuto) style.Append("margin-").Append(side).Append(':').Append((twips / 20.0).ToString("0.##", CultureInfo.InvariantCulture)).Append("pt;"); }
        Space("top", look.SpaceBeforeTwips, look.IsSpaceBeforeAuto);
        Space("bottom", look.SpaceAfterTwips, look.IsSpaceAfterAuto);
        _html.Append('<').Append(tag);
        if (heading is 0 && (styleId is null || styleId == _tableStyles.DefaultParagraphStyleId)) _html.Append(" class=\"MsoNormal\"");
        else if (tag == "p" && styleId is not null)
        {
            if (styleId == _titleStyleId) _html.Append(" class=\"MsoTitle\"");
            else if (styleId == _subtitleStyleId) _html.Append(" class=\"MsoSubtitle\"");
            else AppendStyleClass(styleId);
        }
        _html.Append(" dir=\"").Append(rightToLeft ? "rtl" : "ltr").Append('"');
        int attributesEnd = _html.Length;
        AppendRuns(paragraphXml, tags, prefix, from, to, startsPastNested, endsPastNested);
        string runsHtml = _html.ToString(attributesEnd, _html.Length - attributesEnd);
        string kept = WithBlanksKept(runsHtml);
        _html.Length = attributesEnd;
        if (kept != runsHtml) style.Append("white-space:pre-wrap;");
        if (style.Length > 0) _html.Append(" style=\"").Append(style).Append('"');
        _html.Append('>').Append(kept);
        _html.Append("</").Append(tag).Append('>');
    }

    /// <summary>The paragraph's own w:spacing alone in a w:pPr; null: it has none.</summary>
    private static System.Xml.Linq.XElement? SpacingOf(string properties, string prefix)
    {
        Match element = Regex.Match(properties, $@"<{Regex.Escape(prefix)}spacing(?=[\s/>])[^>]*>");
        if (!element.Success) return null;
        System.Xml.Linq.XNamespace w = DocxHtml.DocxStyleCascade.W;
        return new System.Xml.Linq.XElement(w + "pPr", new System.Xml.Linq.XElement(w + "spacing", Regex.Matches(element.Value, $@"\s{Regex.Escape(prefix)}(\w+)=""([^""]*)""").Cast<Match>()
            .Select(one => new System.Xml.Linq.XAttribute(w + one.Groups[1].Value, WebUtility.HtmlDecode(one.Groups[2].Value)))));
    }

    private void AppendStyleClass(string styleId)
    {
        string? css = null;
        if (!_styleClasses.TryGetValue(styleId, out string? name))
        {
            css = _styleCssOf?.Invoke(styleId);
            _styleClasses[styleId] = name = css is null ? "" : "fdv-style-" + (_styleClasses.Count + 1).ToString(CultureInfo.InvariantCulture);
        }
        if (name.Length == 0) return;
        _html.Append(" class=\"").Append(name).Append('"');
        if (css is not null) _html.Append(" data-word-style=\"").Append(Encode(css)).Append('"');
    }

    /// <summary>A block the editor does not model (a table, a field...): its paragraphs' plain text, one <c>p</c> each.</summary>
    public void AddPlainParagraphs(IEnumerable<string> paragraphs)
    {
        while (_lists.Count > 0) CloseList();
        foreach (string paragraph in paragraphs)
        {
            string text = Encode(paragraph), kept = WithBlanksKept(text);
            _html.Append(kept == text ? "<p>" : "<p style=\"white-space:pre-wrap;\">").Append(kept).Append("</p>");
        }
    }

    /// <summary>Selected cells as a table of them alone; where a row has none between the others an empty one (LibreOffice 24.2.7.2 copies them so, run).</summary>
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

    /// <summary>The HTML so far, the open lists closed, as a fragment (the page wraps it for the clipboard).</summary>
    public override string ToString()
    {
        while (_lists.Count > 0) CloseList();
        return _html.ToString();
    }

    private void CloseList()
    {
        _html.Append("</").Append(_lists[_lists.Count - 1]).Append('>');
        _lists.RemoveAt(_lists.Count - 1);
    }

    private void AppendRuns(string paragraphXml, List<DocxEditXmlTag> tags, string prefix, int from, int to, bool startsPastNested, bool? endsPastNested)
    {
        if (DocxNoteFields.TakenFrom(ref paragraphXml) is { } fields)
        {
            (paragraphXml, from, to) = fields.WithResults(fields.WithoutHidden(paragraphXml), from, to);
            tags = DocxEditXmlTags.Read(paragraphXml);
        }
        var direct = new HashSet<int>(DocxRunEditor.RunIndexes(paragraphXml, tags));
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        bool endsPast = endsPastNested ?? to >= runs.Sum(one => one.text.Length);
        int run = 0, position = 0;
        for (int i = 1; i < tags.Count; i++)
        {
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
                AppendRun(runXml, prefix, runText.Substring(clipStart, clipEnd - clipStart));
                position += runText.Length;
            }
            else if (DocxParagraphFormatter.IsNestedIn(position, from, to, startsPastNested, endsPast)) AppendRun(runXml, prefix, DocxRunEditor.RunText(runXml, keepsCodes: true));
            i = close;
        }
    }

    private void AppendRun(string runXml, string prefix, string text)
    {
        if (text.Length == 0) return;
        string properties = RunProperties(runXml, prefix);
        // right-to-left text in a left-to-right paragraph says so, as in Word's own copy; without it Word pastes it as left-to-right text in another font
        bool turns = !_isRightToLeft && Value(properties, prefix, "rtl", allowEmpty: true) is { } rtl && IsOn(rtl);
        var style = new StringBuilder();
        if (Value(properties, prefix, "b", allowEmpty: true) is { } bold && IsOn(bold)) style.Append("font-weight:bold;");
        if (Value(properties, prefix, "i", allowEmpty: true) is { } italic && IsOn(italic)) style.Append("font-style:italic;");
        if (Value(properties, prefix, "u") is { } underline && underline != "none") style.Append("text-decoration:underline;");
        if (Value(properties, prefix, "color") is { } color && Regex.IsMatch(color, @"\A[0-9A-Fa-f]{6}\z")) style.Append("color:#").Append(color.ToUpperInvariant()).Append(';');
        if (Value(properties, prefix, "highlight") is { } highlight && HighlightCss.TryGetValue(highlight, out string? css))
            style.Append("background:").Append(css).Append(";mso-highlight:").Append(highlight).Append(';');
        if (Int(Value(properties, prefix, "sz")) is int halfPoints and > 0)
            style.Append("font-size:").Append((halfPoints / 2.0).ToString("0.#", CultureInfo.InvariantCulture)).Append("pt;");
        if (FontOf(properties, prefix) is { } font) style.Append("font-family:'").Append(font.Replace("'", "")).Append("';");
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

    /// <summary>The font a run's w:rFonts names: the complex-script one for right-to-left text first, then ASCII / high ANSI (theme fonts not resolved).</summary>
    private static string? FontOf(string properties, string prefix)
    {
        Match element = Regex.Match(properties, $@"<{Regex.Escape(prefix)}rFonts\b[^>]*>");
        if (!element.Success) return null;
        bool complex = Regex.IsMatch(properties, $@"<{Regex.Escape(prefix)}rtl\b(?![^>]*{Regex.Escape(prefix)}val=""(?:0|false|off)"")");
        foreach (string attribute in complex ? new[] { "cs", "ascii", "hAnsi" } : new[] { "ascii", "hAnsi", "cs" })
        {
            Match value = Regex.Match(element.Value, $@"\b{Regex.Escape(prefix)}{attribute}=""([^""]+)""");
            if (value.Success) return WebUtility.HtmlDecode(value.Groups[1].Value);
        }
        return null;
    }

    /// <summary>
    /// The w:val of the first <paramref name="name"/> element in <paramref name="properties"/>; with <paramref name="allowEmpty"/>
    /// "" when the element has no w:val (a toggle on). Null when there is no such element.
    /// </summary>
    private static string? Value(string properties, string prefix, string name, bool allowEmpty = false)
    {
        Match element = Regex.Match(properties, $@"<{Regex.Escape(prefix)}{name}(?=[\s/>])[^>]*>");
        if (!element.Success) return null;
        Match value = Regex.Match(element.Value, $@"\b{Regex.Escape(prefix)}val=""([^""]*)""");
        return value.Success ? WebUtility.HtmlDecode(value.Groups[1].Value) : allowEmpty ? "" : null;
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
