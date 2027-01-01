using System.Globalization;
using System.Text;
using FastDocView.Html;
using FastDocView.DocxHtml;

namespace FastDocView.Rtf;

/// <summary>
/// Renders one indexed RTF block to HTML: restores the block's group-state stack, parses only the block's bytes and
/// turns the parser's events into paragraphs (or one table row) with inline formatting. Footnote groups inside the
/// block become a reference &lt;sup class="note-reference"&gt; plus a <see cref="WordDocumentNoteHtml"/> delivered
/// with the block (Word's draft view). Pictures, objects and equations are placeholders.
/// </summary>
internal sealed class RtfBlockHtmlRenderer : RtfSink
{
    private sealed class TableLevel
    {
        public readonly List<string> Cells = new();
        public readonly StringBuilder Cell = new();
        /// <summary>The rows read so far that are drawn as one table: a nested one's when the cell around it goes on, outer ones while a cell merged down ties them.</summary>
        public readonly List<ReadRow> PendingRows = new();
    }

    private sealed record ReadRow(RtfCellDefinition[] Cells, RtfBorder[] RowBorders, bool IsRightToLeft, string[] Html, int HeightTwips, WordCellMargins Margins, int Left = 0, int Alignment = 0, RtfRowPagination Pagination = default);

    /// <summary>Where paragraphs go: the block (or a note body) and the paragraph being built.</summary>
    private sealed class Flow
    {
        public readonly StringBuilder Output = new();
        public readonly StringBuilder Inline = new();
        public bool HasInline;
        public readonly WordParagraphLineBoxes LineBoxes = new();   // the paragraph's runs' lines (noted where they sit in Inline)
        public (int position, string html, bool hasTab)? ListText;   // a \listtext label waiting for its paragraph
        public readonly List<TableLevel> Tables = new();
        public readonly WordMergedRows MergedRows = new();      // of its outer rows
        public string? OpenLink;            // the <a> tag of a link field whose result is being read in this flow
        public bool IsTextBox;              // a {\shptxt}: its paragraphs are block spans (no <p> inside a <p>)
    }

    private readonly RtfParser _parser;
    private readonly RtfDocumentTables _tables;
    private readonly WordRunFormatting _documentRun;
    private Flow _flow = new();
    private Flow _bodyFlow = new();

    // the open run: text not yet written, and the state it was read in
    private readonly StringBuilder _runText = new();
    private RtfGroupState _runState;
    private StringBuilder? _listTextTarget;

    // per block
    private RtfNoteReference[] _blockNotes = [];
    // marks of notes met inside a field code, until the field's HTML places them (an EQ code's placeholders); the rest are dropped
    // when the field ends: Word 16 draws no mark for a note in a non-EQ field's code, though the note keeps its number and text
    // (test-data/word-ruby/note-in-field-code-v1.rtf.pdf and note-in-field-v1.rtf.pdf, case C)
    /// <summary>The marks of notes met inside open field codes, in order (each a placeholder in its code).</summary>
    private readonly List<string> _instructionNoteMarks = new();
    /// <summary>Per open field (0 = outermost): where its own code notes start in <see cref="_instructionNoteMarks"/>; past its separator: none (int.MaxValue).</summary>
    private readonly List<int> _instructionNoteStarts = new();
    private int _nextNote;
    private List<WordDocumentNoteHtml>? _renderedNotes;

    /// <summary>False: a block's notes carry their keys only (kind, number, label), not their bodies.</summary>
    public bool RendersNoteBodies { get; set; } = true;
    private string? _indexListLabel;
    private bool _isFirstParagraph;

    // fields open here (restored per block from the index), and per open field the flow its link was opened in (null: no link)
    private RtfFieldTracker _fields;
    private readonly List<(int depth, Flow? linkFlow)> _fieldLinks = new();

    /// <summary>What fields Word saved without a result are computed from (the {\info} properties, bookmarks); null: the code only.</summary>
    public Fields.WordFieldContext? FieldContext
    {
        get => _fieldContext;
        set { _fieldContext = value; _fields = new RtfFieldTracker(value, counts: true); }
    }
    private Fields.WordFieldContext? _fieldContext;

    public RtfBlockHtmlRenderer(RtfDocumentTables tables)
    {
        _tables = tables;
        _parser = new RtfParser(this, tables, readsHeaderTables: false);
        _documentRun = DocumentRunFormatting(tables);
        _fields = new RtfFieldTracker(null, counts: true);
    }

    /// <summary>The run formatting the stylesheet gives the whole document (\deff font, 12 pt — \fs default 24).</summary>
    public static WordRunFormatting DocumentRunFormatting(RtfDocumentTables tables)
        => new() { FontName = tables.FontName(tables.DefaultFont), FontSizeHalfPoints = 24 };

    /// <summary>After <see cref="Render"/>: a drop-cap frame paragraph the block ended with, to be drawn at the start of the next paragraph.</summary>
    public (WordParagraphFormatting format, string html)? PendingDropCap { get; private set; }

    /// <summary>Before <see cref="Render"/>: a drop-cap frame paragraph the previous block ended with (its <see cref="PendingDropCap"/>).</summary>
    public (WordParagraphFormatting format, string html)? IncomingDropCap { get; set; }

    /// <summary>Set by the notes pane's renders: top-level body paragraphs are not built (their HTML is dropped anyway).</summary>
    public bool IsNotesOnly { get; set; }

    public (string html, IReadOnlyList<WordDocumentNoteHtml> notes) Render(Stream file, RtfRandomAccessIndex index, RtfCompactBlockTable table, int blockIndex)
    {
        PendingDropCap = null;
        _blockIndex = blockIndex;
        _pictureOrdinal = 0; _hasDrawnListTextBullet = false;
        _bodyFlow = new Flow();
        _flow = _bodyFlow;
        _runText.Clear();
        _listTextTarget = null;
        ReadOnlySpan<RtfNoteReference> notes = index.NoteReferencesInBlock(blockIndex);
        _blockNotes = notes.ToArray();
        _nextNote = 0;
        _instructionNoteMarks.Clear();
        _renderedNotes = notes.Length == 0 ? null : new List<WordDocumentNoteHtml>(notes.Length);
        _indexListLabel = table.ListLabelOf(blockIndex);
        _lastWritten = null;
        _isBorderJoinedAbove = index.IsBorderJoinedToNext(blockIndex - 1);
        _isBorderJoinedBelow = index.IsBorderJoinedToNext(blockIndex);
        _sharesFrame = index.SharesFrame(blockIndex);
        UsesLargerParagraphSpacing = index.UsesLargerParagraphSpacing;
        bool IsParagraph(int block) => block >= 0 && block < index.BlockCount && table.BlockKindOf(block) == WordDocumentBlockKind.Paragraph;
        int ListOf(int block) => IsParagraph(block) ? table.ListOf(block) : 0;
        AwaitsNextBlock = false;
        _resolveContextualSpacing = formatting =>
        {
            bool IsSameStyle(int block) => IsParagraph(block) && !StartsOnPageOfSectionBefore(Math.Max(block, blockIndex)) && table.StyleOf(block).ToString(System.Globalization.CultureInfo.InvariantCulture) == formatting.StyleKey;
            AwaitsNextBlock = blockIndex == index.BlockCount - 1;
            formatting.ResolveContextualSpacing(IsSameStyle(blockIndex - 1), IsSameStyle(blockIndex + 1), UsesLargerParagraphSpacing, () => table.IsContextualSpacing(blockIndex - 1));
        };
        (_listAbove, _listBelow) = (ListOf(blockIndex - 1), ListOf(blockIndex + 1));
        _isFirstParagraph = true;
        _fields.Restore(table.FieldStateOf(blockIndex));
        _fieldLinks.Clear();
        for (int i = 0; i < _fields.Depth; i++) _fieldLinks.Add((0, null));
        _instructionNoteStarts.Clear();
        for (int i = 0; i < _fields.Depth; i++) _instructionNoteStarts.Add(_fields.IsSeparatedAt(i) ? int.MaxValue : 0);
        // a link field whose result runs in from an earlier block stays a link here
        if (_fields.ActiveLink is { } runningLink && _fieldLinks.Count > 0) { _flow.OpenLink = runningLink; _flow.Inline.Append(runningLink); _fieldLinks[_fieldLinks.Count - 1] = (0, _flow); }
        _textBoxOuterFlow = null;
        _textBoxShape = null;

        _parser.RestoreSnapshot(table.SnapshotOf(blockIndex));
        _parser.Run(file, table.BlockStartOffset(blockIndex), table.BlockEndOffset(blockIndex));

        // a block that ends without a terminator (the last one) or a row left open
        while (_flow != _bodyFlow) EndNote(isEndnote: false);
        FlushRun();
        if (_flow.HasInline) EmitParagraph(_parser.Current, isSectionEnd: false);
        CloseOpenTables();
        return (_bodyFlow.Output.ToString(), (IReadOnlyList<WordDocumentNoteHtml>?)_renderedNotes ?? []);
    }

    /// <summary>
    /// A header / footer story (<see cref="RtfHeaderFooterTable"/>): only its group's bytes are parsed, from the parser snapshot the
    /// index kept at its start, with no field open and no list label or merge from the index (those are the body's). Its paragraphs
    /// and rows in order; PAGE / NUMPAGES / \chpgn as page placeholders. Its pictures' ids are "hf{id}:{ordinal}".
    /// </summary>
    public string RenderStory(Stream file, RtfHeaderFooterTable stories, int id)
    {
        PendingDropCap = null;
        IncomingDropCap = null;
        _blockIndex = -1;
        _storyId = id;
        _storyParagraphs = [];
        _pictureOrdinal = 0; _hasDrawnListTextBullet = false;
        _bodyFlow = new Flow();
        _flow = _bodyFlow;
        _runText.Clear();
        _listTextTarget = null;
        _blockNotes = [];
        _nextNote = 0;
        _instructionNoteMarks.Clear();
        _renderedNotes = null;
        _indexListLabel = null;
        _lastWritten = null;
        _storyTextAbove = null;
        _isBorderJoinedAbove = _isBorderJoinedBelow = false;
        _listAbove = _listBelow = 0;
        _resolveContextualSpacing = null;
        _isFirstParagraph = true;
        _fields.Restore(null);
        _fieldLinks.Clear();
        _instructionNoteStarts.Clear();
        _textBoxOuterFlow = null;
        _textBoxShape = null;
        try
        {
            _parser.RestoreSnapshot(stories.SnapshotOf(id));
            _parser.Run(file, stories.StartOf(id), stories.EndOf(id));
            while (_flow != _bodyFlow) EndNote(isEndnote: false);
            FlushRun();
            if (_flow.HasInline) EmitParagraph(_parser.Current, isSectionEnd: false);
            CloseOpenTables();
            AppendStoryFrames(_bodyFlow.Output);
            return _bodyFlow.Output.ToString();
        }
        finally { _storyId = 0; _storyParagraphs = null; }
    }

    /// <summary>The story being rendered by <see cref="RenderStory"/> (0 = a body block): its pictures' ids name it.</summary>
    private int _storyId;

    /// <summary>The paragraphs of that story, tables' left out: where each stands in its HTML.</summary>
    private List<(int Start, int End, WordParagraphFormatting Formatting, bool HasText)>? _storyParagraphs;

    /// <summary>The last paragraph of that story that stands in no frame, while nothing but frames comes after it, and where the HTML ends then.</summary>
    private (WordParagraphFormatting Formatting, int End)? _storyTextAbove;

    /// <summary>The picture id prefix of a header / footer story's pictures.</summary>
    public const string StoryPicturePrefix = "hf";

    /// <summary>Picture <paramref name="ordinal"/> of header / footer story <paramref name="id"/>, its data read (the story parsed again).</summary>
    public RtfPicture? ReadStoryPicture(Stream file, RtfHeaderFooterTable stories, int id, int ordinal)
    {
        _capturedPictureOrdinal = ordinal;
        _capturedPicture = null;
        try { RenderStory(file, stories, id); return _capturedPicture; }
        finally { _capturedPictureOrdinal = -1; _capturedPicture = null; }
    }

    /// <summary>\chpgn: a PAGE field's placeholder (the paged view fills it per page), as LibreOffice turns it into a PAGE field.</summary>
    public override void PageNumberSymbol(in RtfGroupState state)
    {
        if (!_fields.IsIdle && !_fields.ResultShowsHere) return;
        AppendFieldMarkup(new Fields.WordFieldOutput(null, Fields.WordFieldEvaluator.PlaceholderHtml(Fields.WordFieldInstruction.Parse("PAGE")), false), null, int.MaxValue);
    }

    // ── runs ─────────────────────────────────────────────────────────────────────────

    public override void Text(ReadOnlySpan<char> text, in RtfGroupState state)
    {
        // (a note inside a field code is not part of that code: Shows would add its text to it)
        if (!_parser.IsNoteInFieldInstruction && !_fields.IsIdle && !_fields.Shows(text)) return;                 // a replaced result (page placeholder, recomputed, hidden)
        if (_runText.Length > 0 && !HasSameCharacterFormatting(_runState, state)) FlushRun();
        _runState = state;
        _runText.Append(text.ToArray());
        if (_listTextTarget is null) _flow.HasInline = true;
    }

    private static bool HasSameCharacterFormatting(in RtfGroupState a, in RtfGroupState b)
        => (a.Flags & RtfStateFlags.CharacterMask) == (b.Flags & RtfStateFlags.CharacterMask)
           && a.Underline == b.Underline && a.Font == b.Font && a.ComplexFont == b.ComplexFont && a.EastAsianFont == b.EastAsianFont
           && a.FontSize == b.FontSize && a.ComplexFontSize == b.ComplexFontSize
           && a.ForegroundColor == b.ForegroundColor && a.BackgroundColor == b.BackgroundColor && a.ShadingColor == b.ShadingColor
           && a.Highlight == b.Highlight && a.Position == b.Position && a.CharacterSpacing == b.CharacterSpacing && a.CharacterScale == b.CharacterScale
           && a.UnderlineColor == b.UnderlineColor && a.EmphasisMark == b.EmphasisMark && a.CharacterPatternColor == b.CharacterPatternColor
           && a.CharacterShading == b.CharacterShading && a.CharacterBorder.Equals(b.CharacterBorder);

    /// <summary>
    /// In a paragraph without a strut (WordParagraphLineBoxes: mixed runs, lineEm 0, or exact spacing on each run) the label is part
    /// of its first line like a run: its list-marker span gets its own line-height - the exact value, or the multiple times the em
    /// of the last face its HTML names (the document run's otherwise), as the .doc / .docx paths.
    /// </summary>
    private void GiveLabelItsLine(StringBuilder html, int labelStart, WordParagraphFormatting formatting, double lineEm)
    {
        bool isExact = formatting.HasExactLines;                    // also where the text is all in the paragraph's face (.docx's renderer the same)
        if (!isExact && (lineEm != 0 || !formatting.HasAutoLineHeight)) return;
        const string Open = "<span class=\"list-marker\"";
        if (html.Length < labelStart + Open.Length || html.ToString(labelStart, Open.Length) != Open) return;
        string label = html.ToString(labelStart, html.Length - labelStart);
        if (label.Contains("<img") || label.Substring(0, Math.Max(0, label.IndexOf('>'))).Contains("line-height")) return;   // a picture, or a line-height of its own
        string lineHeight;
        if (isExact) lineHeight = "line-height:0;";
        else
        {
            int family = label.LastIndexOf("font-family:'", StringComparison.Ordinal);
            string? face = family >= 0 && label.IndexOf('\'', family + 13) is var close and > 0 ? label.Substring(family + 13, close - family - 13) : _documentRun.EffectiveFontName;
            lineHeight = "line-height:" + (formatting.AutoLineMultiple * WordParagraphFormatting.SingleLineHeightEmOf(face)).ToString(WordParagraphFormatting.LineHeightEmFormat, System.Globalization.CultureInfo.InvariantCulture) + ";";
        }
        // the marker's own box is of the document's font: its line is that of the label's size (Word 16: a 10 pt line under the document's 12 pt was 2.7 pt too high)
        string[] sizes = [.. System.Text.RegularExpressions.Regex.Matches(label, "[\";]font-size:([0-9.]+pt);").Cast<System.Text.RegularExpressions.Match>().Select(match => match.Groups[1].Value).Distinct()];
        if (!isExact && sizes.Length == 1) lineHeight += "font-size:" + sizes[0] + ";";
        int at = labelStart + Open.Length;
        if (html.ToString(at, Math.Min(8, html.Length - at)) == " style=\"") html.Insert(at + 8, lineHeight);
        else html.Insert(at, " style=\"" + lineHeight + "\"");
    }

    private void FlushRun()
    {
        if (_runText.Length == 0) return;
        string text = _runText.ToString();
        _runText.Clear();
        StringBuilder target = _listTextTarget ?? _flow.Inline;
        // \rtlch marks a right-to-left run (RTF 1.5 spec); inside an \ltrpar paragraph it is an RTL embedding, as w:rtl is
        bool isRunRightToLeft = _runState.RunType is RtfRunType.RightToLeftFirst or RtfRunType.LeftToRightThenRightToLeft;
        WordRunFormatting runFormatting;
        if (_listTextTarget is null)
        {
            runFormatting = RunFormatting(_runState, IsComplexScript(text));
        }
        else
        {
            // Word's flat label ({\listtext} / {\pntext}): drawn in the Latin or complex-script set as a list number is
            // (WordListLabelScript); the group starts with \plain, so its complex-script slots are the reset ones unless set.
            string labelText = text.Replace("\t", "");
            bool isComplexLabel = WordListLabelScript.UsesComplexScript(labelText, _runState.Has(RtfStateFlags.RightToLeftParagraph));
            runFormatting = RunFormatting(_runState, isComplexLabel, complexSlotsAreOwn: true);
            // a symbol-font bullet: Symbol recoded to Unicode in the text's font, Wingdings keeps its code (WordSymbolFontBullet)
            (string resolved, bool keepsFont) = WordSymbolFontBullet.Resolve(labelText, runFormatting.FontName);
            if (labelText.Length > 0 && resolved != labelText)
            {
                text = text.Replace(labelText, resolved);
                if (!keepsFont) runFormatting.FontName = _documentRun.FontName;
            }
        }
        if (_runState.DropCapLines > 0)
        {
            // the size and raised position Word gives the initial to fill its frame: the drop-cap span sizes it instead
            runFormatting.FontSizeHalfPoints = runFormatting.ComplexScriptFontSizeHalfPoints = runFormatting.EastAsianFontSizeHalfPoints = _documentRun.FontSizeHalfPoints;
            runFormatting.PositionHalfPoints = 0;
        }
        string css = runFormatting.ToCss(_documentRun) + BaselineShiftCss
                     + WordHtmlText.RunDirectionCss(isRunRightToLeft, _runState.Has(RtfStateFlags.RightToLeftParagraph));
        string encoded = WordHtmlText.WithWordScriptShaping(WordEastAsianText.Encode(text, runFormatting));
        WordParagraphLineBoxes? lines = _listTextTarget is null && !runFormatting.IsHidden ? _flow.LineBoxes : null;
        bool isLine = !string.IsNullOrWhiteSpace(text), hasOwnLineHeight = css.Contains("line-height");
        int styleAt = -1;
        if (css.Length > 0) { target.Append("<span style=\""); styleAt = target.Length; target.Append(css).Append("\">"); }
        int textStart = target.Length;
        WordHtmlText.AppendScaled(target, encoded, _runState.CharacterScale);
        if (isLine) lines?.Note(runFormatting, styleAt, textStart, target.Length, hasOwnLineHeight);
        else lines?.NoteSpace(styleAt, hasOwnLineHeight);
        if (css.Length > 0) target.Append("</span>");
    }

    /// <summary>Hebrew / Arabic text takes the complex-script slot (Word picks the slot by the characters' script).</summary>
    private static bool IsComplexScript(string text)
    {
        foreach (char c in text)
            if (c is >= '\u0590' and <= '\u08FF' or >= '\uFB1D' and <= '\uFDFF' or >= '\uFE70' and <= '\uFEFF') return true;
        return false;
    }

    /// <param name="complexSlotsAreOwn">The complex-script slots hold their own values even when not set in the group (a label group
    /// that starts with \plain: \fs alone does not size its complex-script text - Word 16, list-bullets-v1.rtf "1." draws at \afs 24).</param>
    private WordRunFormatting RunFormatting(in RtfGroupState state, bool isComplex, bool complexSlotsAreOwn = false)
    {
        bool complexFont = isComplex && (complexSlotsAreOwn || state.Has(RtfStateFlags.ComplexFontSet));
        bool complexSize = isComplex && (complexSlotsAreOwn || state.Has(RtfStateFlags.ComplexSizeSet));
        var run = new WordRunFormatting
        {
            IsBold = isComplex && (complexSlotsAreOwn || state.Has(RtfStateFlags.ComplexBoldSet)) ? state.Has(RtfStateFlags.ComplexBold) : state.Has(RtfStateFlags.Bold),
            IsItalic = isComplex && (complexSlotsAreOwn || state.Has(RtfStateFlags.ComplexItalicSet)) ? state.Has(RtfStateFlags.ComplexItalic) : state.Has(RtfStateFlags.Italic),
            FontName = _tables.FontName(complexFont ? state.ComplexFont : state.Font),
            FontSizeHalfPoints = complexSize ? state.ComplexFontSize : state.FontSize,
            IsStrikethrough = state.Has(RtfStateFlags.Strike),
            IsSuperscript = state.Has(RtfStateFlags.Superscript),
            IsSubscript = state.Has(RtfStateFlags.Subscript),
            IsHidden = state.Has(RtfStateFlags.Hidden),
            IsAllCaps = state.Has(RtfStateFlags.AllCaps),
            IsSmallCaps = state.Has(RtfStateFlags.SmallCaps),
            IsOutline = state.Has(RtfStateFlags.Outline),
            IsShadow = state.Has(RtfStateFlags.Shadow),
            IsEmboss = state.Has(RtfStateFlags.Emboss),
            IsImprint = state.Has(RtfStateFlags.Imprint),
            PositionHalfPoints = state.Position,
            CharacterSpacingTwips = state.CharacterSpacing,
            CharacterScalePercent = state.CharacterScale,
            ColorHex = _tables.ColorHex(state.ForegroundColor),
            HighlightCssColor = HighlightCss(state.Highlight),
            // \chcbpat fill + \chcfpat pattern colour at \chshdng hundredths of a percent, mixed as w:shd (WordShadingColor)
            ShadingHex = WordShadingColor.Mix(_tables.ColorHex(state.CharacterPatternColor), _tables.ColorHex(state.ShadingColor), state.CharacterShading / 10),
            UnderlineColorHex = _tables.ColorHex(state.UnderlineColor),
            BorderCss = BorderCss(state.CharacterBorder),
            // the .docx w:em mapping (DocxStyleCascade): dot / under dot = filled dot, comma = filled sesame, circle = open circle
            EmphasisMarkCss = state.EmphasisMark switch { 1 or 4 => "filled dot", 2 => "filled sesame", 3 => "open circle", _ => null },
            IsEmphasisMarkBelow = state.EmphasisMark == 4,
        };
        // East Asian characters (WordEastAsianText): the run's \dbch\af face, else the document's \stshfdbch; in a right-to-left /
        // complex-script run too, with the Latin slot's size, bold and italic (Word 16, test-data/rtf-east-asian/rtf-east-asian-runs-v1:
        // \fs / \b after \rtlch size and bold only the complex-script text; LibreOffice keeps them apart the same way,
        // rtfdispatchvalue.cxx:171-187 FS / AFS -> sz or szCs by RunType)
        int eastAsianFont = state.EastAsianFont >= 0 ? state.EastAsianFont : _tables.DefaultEastAsianFont;
        if (eastAsianFont >= 0) run.EastAsianFontName = _tables.FontName(eastAsianFont);
        run.EastAsianFontSizeHalfPoints = state.FontSize;
        run.HasEastAsianBoldItalic = true;
        run.IsBoldEastAsian = state.Has(RtfStateFlags.Bold);
        run.IsItalicEastAsian = state.Has(RtfStateFlags.Italic);
        if (run.HighlightCssColor is null && run.ShadingHex is null) run.HighlightCssColor = HexCss(_tables.ColorHex(state.BackgroundColor));   // \chcbpat (w:shd) wins over \cb
        if (state.Underline != RtfUnderline.None)
        {
            run.IsUnderlined = true;
            run.UnderlineStyleCss = state.Underline switch
            {
                RtfUnderline.Double => "double", RtfUnderline.Dotted => "dotted", RtfUnderline.Dashed => "dashed", RtfUnderline.Wave => "wavy", _ => null,
            };
            run.IsUnderlineThick = state.Underline == RtfUnderline.Thick;
        }
        return run;
    }

    private static string? HexCss(string? hex) => hex is null ? null : "#" + hex;

    /// <summary>
    /// One RTF border as CSS, as the .docx border path writes it (DocxTableFormatting.BorderCss): \brdrwN twips (LibreOffice
    /// rtfdispatchvalue.cxx:1032-1041 BRDRW -> eighths of a point, the same width), 0.5 pt when not given (the .docx sz default),
    /// \brdrcfN from the colour table, auto = black. Null = no border set, "none" = \brdrnone.
    /// </summary>
    private string? BorderCss(in RtfBorder border)
    {
        if (border.Style == RtfBorderStyle.Absent) return null;
        if (border.Style == RtfBorderStyle.None) return "none";
        double points = border.Width > 0 ? Math.Max(0.25, border.Width / 20.0) : 0.5;
        string style = border.Style switch { RtfBorderStyle.Double => "double", RtfBorderStyle.Dotted => "dotted", RtfBorderStyle.Dashed => "dashed", _ => "solid" };
        return points.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture) + "pt " + style + " " + (HexCss(_tables.ColorHex(border.Color)) ?? "#000");
    }

    /// <summary>A drawn border's \brsp (twips), else null (the default padding).</summary>
    private static int? BorderSpace(in RtfBorder border) => border.Style is RtfBorderStyle.Absent or RtfBorderStyle.None || border.Space == 0 ? null : border.Space;

    /// <summary>
    /// \brdrsh on any drawn side shadows the box (Word has one shadow per paragraph box: .docx w:shadow, which LibreOffice turns into
    /// one SvxShadowItem, DomainMapper / PropertyMap "ParaShadowFormat"): as wide as the widest shadowed line, in that line's colour.
    /// </summary>
    private void SetBorderShadow(WordParagraphFormatting formatting, in RtfGroupState state)
    {
        foreach (RtfBorder border in new[] { state.BorderRight, state.BorderBottom, state.BorderTop, state.BorderLeft })
        {
            if (border.IsShadowed == 0 || border.Style is RtfBorderStyle.Absent or RtfBorderStyle.None) continue;
            double points = border.Width > 0 ? Math.Max(0.25, border.Width / 20.0) : 0.5;
            if (points <= formatting.BorderShadowWidthPt) continue;
            formatting.BorderShadowWidthPt = points;
            formatting.BorderShadowColorCss = HexCss(_tables.ColorHex(border.Color)) ?? "#000";
        }
    }

    /// <summary>\highlightN — the RTF 1.5 spec's fixed palette (LibreOffice's RTF export writes the same ico numbers).</summary>
    private static string? HighlightCss(byte index) => index switch
    {
        1 => "black", 2 => "blue", 3 => "cyan", 4 => "lime", 5 => "magenta", 6 => "red", 7 => "yellow",
        9 => "#000080", 10 => "#008080", 11 => "#008000", 12 => "#800080", 13 => "#800000", 14 => "#808000", 15 => "#808080", 16 => "#c0c0c0",
        _ => null,
    };

    // ── paragraphs ───────────────────────────────────────────────────────────────────

    public override void ParagraphEnd(in RtfGroupState state, bool isSectionEnd)
    {
        if (_listTextTarget is not null) return;                         // a \par inside \listtext: ignored
        FlushRun();
        EmitParagraph(state, isSectionEnd);
    }

    /// <summary>Only the empty bookmark spans of <see cref="BookmarkStart"/> and <see cref="BookmarkEnd"/>, or nothing.</summary>
    private static bool HoldsOnlyBookmarks(StringBuilder inline) =>
        inline.Length == 0 || System.Text.RegularExpressions.Regex.IsMatch(inline.ToString(), "^(<span class=\"bookmark[^>]*></span>)*$");

    /// <param name="endsCell">The last paragraph of its cell.</param>
    private void EmitParagraph(in RtfGroupState state, bool isSectionEnd, bool endsCell = false)
    {
        bool isInTable = (_flow == _bodyFlow || _flow.IsTextBox) && (state.IsInTable || _flow.Tables.Count > 0 && _flow.Tables[0].Cells.Count > 0);
        bool isTopLevel = _flow == _bodyFlow && !isInTable;
        if (IsNotesOnly && isTopLevel)
        {
            // only the notes are wanted: the body paragraph is dropped with the same state changes as below (a note's HTML is
            // built in its own flow and never reads the body's output)
            string? link = _flow.OpenLink;
            _flow.Inline.Clear(); _flow.LineBoxes.Clear();
            _flow.HasInline = false;
            _flow.ListText = null;
            if (link is not null) _flow.Inline.Append(link);
            if (state.DropCapLines <= 0) { _isFirstParagraph = false; IncomingDropCap = null; PendingDropCap = null; }
            _baselineShift = 0;
            return;
        }
        WordParagraphFormatting formatting = ParagraphFormatting(state);
        if (isInTable) FlushNestedTablesAbove(Math.Max(1, (int)state.NestingLevel)); else FlushOuterRows();       // a nested table ended: the cell goes on below it
        bool isFirst = isInTable ? CellOf(Math.Max(1, (int)state.NestingLevel)).Cell.Length == 0 : _flow.IsTextBox ? _flow.Output.Length == 0 : isTopLevel && _blockIndex == 0 && _isFirstParagraph;
        // (between two paragraphs of one cell, text box or note: JoinPrevious)
        formatting.ResolveAutoSpacing(UsesLargerParagraphSpacing, isFirst, endsCell, () => isTopLevel && formatting.NumberingId > 0 && _listAbove == formatting.NumberingId,
                                      () => isTopLevel && formatting.NumberingId > 0 && _listBelow == formatting.NumberingId);
        int outline = isTopLevel ? (state.OutlineLevel is >= 0 and <= 8 ? state.OutlineLevel : state.OutlineLevel == 9 ? -1 : _tables.OutlineLevelOfStyle(state.Style)) : -1;
        string tag = _flow.IsTextBox ? "span" : outline is >= 0 and <= 5 ? "h" + (outline + 1) : "p";
        if (isTopLevel && _storyParagraphs is null && formatting.Frame is { IsInline: false })
            (formatting.BodyFrame, formatting.SharesFrame, formatting.BodyFrameTextLeftPt) = (formatting.Frame, _sharesFrame, PageBox.TextLeftPt);
        if (isTopLevel && formatting.IsContextualSpacing) _resolveContextualSpacing?.Invoke(formatting);
        if (isTopLevel && formatting.BorderGroupKey is not null)
        {
            formatting.IsBorderJoinedAbove = _isBorderJoinedAbove;
            formatting.IsBorderJoinedBelow = _isBorderJoinedBelow;
        }

        // nothing but the end of a section is no list item (RtfRandomAccessIndexBuilder.ParagraphEnd): Word saves a {\listtext} copy with it all the same
        if (isTopLevel && isSectionEnd && _flow.ListText is not null && HoldsOnlyBookmarks(_flow.Inline)) _flow.ListText = null;

        // a link field whose result spans paragraphs: closed with each paragraph and reopened in the next
        string? openLink = _flow.OpenLink;
        if (openLink is not null) _flow.Inline.Append("</a>");
        // A drop-cap frame paragraph (\dropcapli) is not drawn where it stands: its runs go into a drop-cap span at the start
        // of the next top-level paragraph (Word keeps the initial in a paragraph of its own; the .docx / .doc paths join the two
        // the same way). The windowed document carries it across a block edge (PendingDropCap / IncomingDropCap).
        if (isTopLevel && formatting.DropCapLines > 0 && _flow.ListText is null)
        {
            PendingDropCap = (formatting, _flow.Inline.ToString() + (openLink is not null ? "</a>" : ""));
            _flow.LineBoxes.Clear();                                       // the initial is drawn in its own span: its face sets no line
            _flow.Inline.Clear();
            _flow.HasInline = false;
            if (openLink is not null) _flow.Inline.Append(openLink);
            _baselineShift = 0;                                            // the text paragraph stays the block's first
            return;
        }
        // a paragraph whose text and mark (\v at its \par) are both hidden is not there, without a line and without its spaces (Word 16: scripts/word-hidden-paragraphs-probe.ps1); the last one of a cell or a section stays
        if (state.Has(RtfStateFlags.Hidden) && !endsCell && !isSectionEnd && !WordDrawnHtml.DrawsSomething(_flow.Inline.ToString()))
        {
            _flow.Inline.Clear();
            _flow.LineBoxes.Clear();
            _flow.HasInline = false;
            _flow.ListText = null;
            if (openLink is not null) _flow.Inline.Append(openLink);
            if (isTopLevel) _isFirstParagraph = false;
            _baselineShift = 0;
            return;
        }
        (WordParagraphFormatting format, string html)? dropCap = isTopLevel ? IncomingDropCap ?? PendingDropCap : null;
        if (isTopLevel) { IncomingDropCap = null; PendingDropCap = null; }
        // a header's paragraph after a frame goes on from the one before it (WordParagraphsAbove); right under another one: JoinPrevious
        bool isFramed = formatting.Frame is { IsInline: false };
        if (isTopLevel && _storyParagraphs is not null && !isFramed && _storyTextAbove is { } text && text.End == _flow.Output.Length) formatting.AddSpaceOf(text.Formatting, UsesLargerParagraphSpacing);
        var html = new StringBuilder(_flow.Inline.Length + 64);
        int tagStart = html.Length;
        AppendParagraphTag(html, tag, formatting, _flow.IsTextBox, isTopLevel ? PaginationAttributes(state) : null);
        // the run properties at its \par (or \cell) are the paragraph mark's: an empty paragraph's line is theirs
        WordRunFormatting mark = RunFormatting(state, state.Has(RtfStateFlags.RightToLeftParagraph));
        if (WordLastLineHtml.EndsWithBreak(_flow.Inline, 0, out _))
            _flow.LineBoxes.NoteLastLine(_flow.Inline, mark, _documentRun);
        // auto line spacing: a multiple of the largest single line of the text's faces (the paragraph's own when it has none)
        // (each run its own line when they differ: WordParagraphLineBoxes)
        double lineEm = _flow.LineBoxes.ApplyRuns(_flow.Inline, formatting, _documentRun, mark);   // runs are written against the document run
        double? tagLineEm = _flow.LineBoxes.IsExactWithRunsZero ? null : lineEm;
        if (tagLineEm is { } single) formatting.SetAutoLineHeight(html, tagStart, single);
        int tagLength = html.Length - tagStart;
        if (dropCap is { } initial)
        {
            WordDropCapHtml.Open(html, initial.format);
            html.Append(initial.html);
            WordDropCapHtml.Close(html);
        }
        // The label sits at the first-line position and a tab after it reaches the next stop (WordListLabelHtml): the flat
        // \listtext label Word wrote (its \tab = the tab suffix, RTF 1.5 \listtext), or the label counted at index time
        // (its \levelfollow); \leveljc places the label.
        RtfDocumentTables.ListLevelDefinition? listLevel = RtfListNumbering.LevelOf(_tables, state.ListOverride, state.ListLevel);
        WordListLabelAlignment labelAlignment = listLevel?.Justification switch { 1 => WordListLabelAlignment.Center, 2 => WordListLabelAlignment.End, _ => WordListLabelAlignment.Start };
        if (_flow.ListText is { } listText)
        {
            int labelAt = _flow.LineBoxes.Shifted(listText.position);
            html.Append(_flow.Inline.ToString(0, labelAt));                     // net48 has no Append(StringBuilder, int, int)
            int labelStart = html.Length;
            WordListLabelHtml.Append(html, listText.html, PictureBulletCss(state, isTopLevel), listText.hasTab ? WordListLabelSuffix.Tab : WordListLabelSuffix.Nothing, formatting,
                                     WordListLabelHtml.DefaultTabStopTwips, labelAlignment, isLabelHtml: true, legacy: listLevel?.Legacy);
            GiveLabelItsLine(html, labelStart, formatting, lineEm);
            html.Append(_flow.Inline.ToString(labelAt, _flow.Inline.Length - labelAt));
            _flow.ListText = null;
        }
        else
        {
            if (isTopLevel && _isFirstParagraph && _indexListLabel is { Length: > 0 } label)
            {
                int labelStart = html.Length;
                WordListLabelHtml.Append(html, label, CountedLabelCss(state, label, listLevel), listLevel?.Follow switch { 1 => WordListLabelSuffix.Space, 2 => WordListLabelSuffix.Nothing, _ => WordListLabelSuffix.Tab },
                                         formatting, WordListLabelHtml.DefaultTabStopTwips, labelAlignment, legacy: listLevel?.Legacy);
                GiveLabelItsLine(html, labelStart, formatting, lineEm);
            }
            html.Append(_flow.Inline);
        }
        html.Append("</").Append(tag).Append('>');
        bool hasStoryText = isTopLevel && _storyParagraphs is not null && System.Text.RegularExpressions.Regex.IsMatch(_flow.Inline.ToString(), "(^|>)[^<]");
        if (isSectionEnd && isTopLevel) html.Append("<hr class=\"section-break\">");
        _flow.Inline.Clear();
        _flow.LineBoxes.Clear();
        _flow.HasInline = false;
        if (openLink is not null) _flow.Inline.Append(openLink);
        if (isTopLevel) _isFirstParagraph = false;
        _baselineShift = 0;                                            // an ADVANCE up / down shift lasts to the paragraph end

        if (isInTable)
        {
            int level = Math.Max(1, (int)state.NestingLevel);
            StringBuilder cell = CellOf(level).Cell;
            JoinPrevious(cell, html, tagStart, tagLength, tag, formatting, tagLineEm);
            cell.Append(html);
        }
        else
        {
            // (a header's paragraphs stand in one box too; the body's are blocks, put apart by the pages and the flow view. Two frames, or one and the text, are not one under the other)
            if (!isTopLevel) JoinPrevious(_flow.Output, html, tagStart, tagLength, tag, formatting, tagLineEm);
            else if (_storyParagraphs is { Count: var above })
            {
                int length = _flow.Output.Length;
                if (_lastWritten is { } last && !Equals(last.Formatting.Frame, formatting.Frame)) _lastWritten = null;
                JoinPrevious(_flow.Output, html, tagStart, tagLength, tag, formatting, tagLineEm);
                // (the tag of the one before written again: that one ends where it did, and so much further)
                if (above > 0 && _flow.Output.Length != length) _storyParagraphs[above - 1] = _storyParagraphs[above - 1] with { End = _storyParagraphs[above - 1].End + _flow.Output.Length - length };
                _storyParagraphs.Add((_flow.Output.Length, _flow.Output.Length + html.Length, formatting, hasStoryText));
                _storyTextAbove = !isFramed ? (formatting, _flow.Output.Length + html.Length) : _storyTextAbove is { } before && before.End == length ? (before.Formatting, _flow.Output.Length + html.Length) : null;
            }
            _flow.Output.Append(html);
        }
    }

    private void AppendParagraphTag(StringBuilder html, string tag, WordParagraphFormatting formatting, bool isTextBox, string? pagination = null)
        => WordHtmlText.AppendOpenTag(html, tag, formatting.ToCss() + (isTextBox ? "display:block;" : ""), isTextBox ? "text-box-paragraph" : null, formatting.IsRightToLeft,
                                      (formatting.ParagraphAttributes, pagination) switch
                                      {
                                          (null, var keep) => keep,
                                          (var other, null) => other,
                                          (var other, var keep) => other + " " + keep,
                                      });

    /// <summary>
    /// The paged view's attributes of a top-level paragraph (docs/paged-view/PAGINATION-CONTRACT.md §3): \keepn, \keep, widow control
    /// off, \pagebb. Widow control is the paragraph's \widctlpar / \nowidctlpar, else the document's \widowctrl, else off (RTF 1.5
    /// spec: \nowidctlpar overrides the document-level \widowctrl, \widctlpar its absence). As every other paragraph property they are
    /// the ones written with the paragraph: "if a paragraph style is specified, style properties must be specified with the paragraph"
    /// (RTF 1.5 spec, \sN), so the style sheet is not read for them. Only body paragraphs (blocks) carry them: LibreOffice drops \keep
    /// inside a table (rtfdispatchflag.cxx:513-515), and a row is laid out by its own \trkeep. Null when there are none.
    /// </summary>
    private string? PaginationAttributes(in RtfGroupState state)
    {
        bool isWidowControl = (state.Keep & RtfParagraphKeep.WidowControlOn) != 0 || (state.Keep & RtfParagraphKeep.WidowControlOff) == 0 && _tables.IsWidowControl;
        if ((state.Keep & (RtfParagraphKeep.KeepWithNext | RtfParagraphKeep.KeepTogether)) == 0 && isWidowControl && !state.Has(RtfStateFlags.PageBreakBefore)) return null;
        var attributes = new StringBuilder();
        if ((state.Keep & RtfParagraphKeep.KeepWithNext) != 0) attributes.Append(" data-keep-next");
        if ((state.Keep & RtfParagraphKeep.KeepTogether) != 0) attributes.Append(" data-keep-lines");
        if (!isWidowControl) attributes.Append(" data-widow-control=\"0\"");
        if (state.Has(RtfStateFlags.PageBreakBefore)) attributes.Append(" data-page-break-before");
        return attributes.ToString(1, attributes.Length - 1);
    }

    /// <summary>The last paragraph written inside a cell, text box or note: where its open tag is, to re-draw it joined to the next one.</summary>
    private sealed record WrittenParagraph(StringBuilder Target, int TagStart, int TagLength, int End, string Tag, bool IsTextBox, WordParagraphFormatting Formatting, double? LineEm);
    private WrittenParagraph? _lastWritten;

    /// <summary>
    /// What two paragraphs that follow each other in a cell, a text box or a note do to each other (the block itself is read whole, so no index is needed). Border groups: a paragraph with
    /// the same borders and indents right after the last one written to the same place joins its box, as Word prints them
    /// (borders-cell-groups-v1 Word PDF) and LibreOffice frmtool.cxx SwBorderAttrs::JoinWithCmp :2566-2582: the previous
    /// paragraph's open tag is re-drawn open at the bottom, this one's open at the top. "Auto" space: none between two of one list (WordParagraphFormatting.ResolveAutoSpacing).
    /// Two spaces added up: WordParagraphFormatting.AddSpaceOf.
    /// </summary>
    private void JoinPrevious(StringBuilder target, StringBuilder html, int tagStart, int tagLength, string tag, WordParagraphFormatting formatting, double? lineEm)
    {
        if (_lastWritten is { } last && ReferenceEquals(last.Target, target) && last.End == target.Length)
        {
            bool isOneBox = formatting.BorderGroupKey is { } key && last.Formatting.BorderGroupKey == key;
            bool isOneList = formatting.NumberingId > 0 && last.Formatting.NumberingId == formatting.NumberingId && (formatting.IsSpaceBeforeAuto || last.Formatting.IsSpaceAfterAuto);
            if (isOneBox) last.Formatting.IsBorderJoinedBelow = formatting.IsBorderJoinedAbove = true;
            if (isOneList && last.Formatting.IsSpaceAfterAuto) last.Formatting.SpaceAfterTwips = 0;
            if (isOneList && formatting.IsSpaceBeforeAuto) formatting.SpaceBeforeTwips = 0;
            bool dropsAbove = formatting.ResolveContextualSpacingWith(last.Formatting, UsesLargerParagraphSpacing);
            if (dropsAbove) last.Formatting.DropsSpaceAfter = true;
            formatting.AddSpaceOf(last.Formatting, UsesLargerParagraphSpacing);
            if (isOneBox || isOneList || dropsAbove || formatting.DropsSpaceBefore || formatting.SpaceAddedAboveTwips > 0)
            {
                var previous = new StringBuilder();
                AppendParagraphTag(previous, last.Tag, last.Formatting, last.IsTextBox);
                if (last.LineEm is { } above) last.Formatting.SetAutoLineHeight(previous, 0, above);
                target.Remove(last.TagStart, last.TagLength).Insert(last.TagStart, previous.ToString());
                var current = new StringBuilder();
                AppendParagraphTag(current, tag, formatting, _flow.IsTextBox);
                if (lineEm is { } own) formatting.SetAutoLineHeight(current, 0, own);
                html.Remove(tagStart, tagLength).Insert(tagStart, current.ToString());
                tagLength = current.Length;
            }
        }
        _lastWritten = new WrittenParagraph(target, target.Length + tagStart, tagLength, target.Length + html.Length, tag, _flow.IsTextBox, formatting, lineEm);
    }

    /// <summary>A picture bullet drawn from {\listtext}: the paragraph mark's run size and font (the state at its \par), which its height follows.</summary>
    private string? PictureBulletCss(in RtfGroupState state, bool isTopLevel)
        => isTopLevel && _isFirstParagraph && _indexListLabel is { } label && WordListLabelHtml.PictureOf(label) is not null
           ? RunFormatting(state, false).ToCss(_documentRun) : null;

    /// <summary>
    /// A label counted at index time (no \listtext): the paragraph mark's formatting (the state at its \par) plus the level's own
    /// \listlevel character formatting, in the Latin or complex-script set the label picks (WordListLabelScript) - what Word 16
    /// writes when it re-saves such a file (list-bullets-nolisttext-v1.rtf: "1." = mark \f \fs + level \b \cf).
    /// </summary>
    private string? CountedLabelCss(in RtfGroupState state, string label, RtfDocumentTables.ListLevelDefinition? level)
    {
        if (WordListLabelHtml.PictureOf(label) is not null) return RunFormatting(state, false).ToCss(_documentRun);
        // a symbol-font bullet is judged by its symbol code, strong left-to-right (as the .docx path: DocxStyleCascade.IsLatinLabel)
        bool isSymbolBullet = level is { NumberFormat: 23 } && _tables.FontName(level.Font) is not null;
        bool isComplex = !isSymbolBullet && WordListLabelScript.UsesComplexScript(label, state.Has(RtfStateFlags.RightToLeftParagraph));
        WordRunFormatting run = RunFormatting(state, isComplex);
        if (level is not null)
        {
            sbyte bold = isComplex ? level.ComplexBold : level.Bold, italic = isComplex ? level.ComplexItalic : level.Italic;
            int size = isComplex ? level.ComplexFontSize : level.FontSize;
            if (bold >= 0) run.IsBold = bold == 1;
            if (italic >= 0) run.IsItalic = italic == 1;
            if (size > 0) run.FontSizeHalfPoints = (short)size;
            if (_tables.ColorHex(level.Color) is { } color) run.ColorHex = color;
            if (isComplex && _tables.FontName(level.ComplexFont) is { } complexFont) run.FontName = complexFont;
        }
        // the level's \f: a Wingdings bullet keeps it; a Symbol bullet was recoded at index time and draws in the text's font
        if (!isComplex && level is not null && _tables.FontName(level.Font) is { } font
            && (level.NumberFormat != 23 || SymbolFontCss(label, level) is not null))
            run.FontName = font;
        string css = run.ToCss(_documentRun);
        return css.Length > 0 ? css : null;
    }

    /// <summary>A Wingdings / Webdings bullet keeps its code (WordSymbolFontBullet) and is drawn in the level's font.</summary>
    private string? SymbolFontCss(string label, RtfDocumentTables.ListLevelDefinition? listLevel)
    {
        if (listLevel is null || _tables.FontName(listLevel.Font) is not { } font) return null;
        foreach (char c in label)
            if (c is >= (char)0xF020 and <= (char)0xF0FF) return "font-family:'" + font.Replace("'", "") + "';";
        return null;
    }

    /// <summary>The paragraph's frame; distances to the text alone make none (rtfdocumentimpl.cxx RTFFrame::hasProperties).</summary>
    internal static WordParagraphFrame? FrameOf(in RtfGroupState state)
    {
        RtfFrameFlags across = state.Frame & RtfFrameFlags.AlignXMask, down = state.Frame & RtfFrameFlags.AlignYMask;
        if (state.DropCapLines > 0 || state.FrameX == 0 && state.FrameY == 0 && state.FrameWidth == 0 && state.FrameHeight == 0
            && (state.Frame & (RtfFrameFlags.AcrossMask | RtfFrameFlags.DownMask | RtfFrameFlags.WrapMask)) is 0 or RtfFrameFlags.AcrossText or RtfFrameFlags.DownMargin
            && across is 0 or RtfFrameFlags.Left or RtfFrameFlags.HasX && down is 0 or RtfFrameFlags.InLine or RtfFrameFlags.HasY) return null;
        return new()
        {
            Width = state.FrameWidth, Height = Math.Abs((int)state.FrameHeight), IsHeightExact = state.FrameHeight < 0,
            X = across == RtfFrameFlags.HasX ? state.FrameX : null, Y = down == RtfFrameFlags.HasY ? state.FrameY : null,
            AlignX = across switch { RtfFrameFlags.Left => "left", RtfFrameFlags.Center => "center", RtfFrameFlags.Right => "right", RtfFrameFlags.Inside => "inside", RtfFrameFlags.Outside => "outside", _ => null },
            AlignY = down switch { RtfFrameFlags.Top => "top", RtfFrameFlags.Middle => "center", RtfFrameFlags.Bottom => "bottom", RtfFrameFlags.InsideDown => "inside", RtfFrameFlags.OutsideDown => "outside", RtfFrameFlags.InLine => "inline", _ => null },
            OriginX = (state.Frame & RtfFrameFlags.AcrossMask) switch { RtfFrameFlags.AcrossMargin => "margin", RtfFrameFlags.AcrossPage => "page", _ => "text" },
            OriginY = (state.Frame & RtfFrameFlags.DownMask) switch { RtfFrameFlags.DownPage => "page", RtfFrameFlags.DownText => "text", _ => "margin" },
            Wrap = (state.Frame & RtfFrameFlags.WrapMask) switch { RtfFrameFlags.NotBeside => "notBeside", RtfFrameFlags.NoWrap => "none", RtfFrameFlags.Around => "around", RtfFrameFlags.Through => "through", RtfFrameFlags.Tight => "tight", _ => "auto" },
            SpaceX = state.FrameHorizontalDistance, SpaceY = state.FrameVerticalDistance,
        };
    }

    /// <summary>Puts a story's framed paragraphs in their frames: what opens and closes them is written into its HTML, the last frame first.</summary>
    private void AppendStoryFrames(StringBuilder html)
    {
        List<(int Start, int End, WordParagraphFormatting? Formatting, bool HasText)> parts = [];      // no formatting: what stands between paragraphs, a table
        int at = 0;
        foreach ((int start, int end, WordParagraphFormatting formatting, bool hasText) in _storyParagraphs!)
        {
            if (start > at) parts.Add((at, start, null, true));
            parts.Add((start, end, formatting, hasText));
            at = end;
        }
        if (at < html.Length) parts.Add((at, html.Length, null, true));
        foreach ((int first, int last, string open) in WordParagraphFrame.OfStory(parts.ConvertAll(part => (part.Formatting, part.HasText)), ColumnWidthPt, PageBox.TextTopPt, textGoesRound: false).Reverse())
            html.Insert(parts[last].End, WordParagraphFrame.Close).Insert(parts[first].Start, open);
    }

    private WordParagraphFormatting ParagraphFormatting(in RtfGroupState state)
    {
        bool rtl = state.Has(RtfStateFlags.RightToLeftParagraph);
        var formatting = new WordParagraphFormatting
        {
            IsRightToLeft = rtl,
            // \ql / \qr are physical sides: Hebrew paragraphs in real files are \rtlpar\qr (start). \lin / \rin are the logical ones.
            Alignment = state.Alignment switch
            {
                RtfAlignment.Left => rtl ? WordParagraphAlignment.End : WordParagraphAlignment.Start,
                RtfAlignment.Right => rtl ? WordParagraphAlignment.Start : WordParagraphAlignment.End,
                RtfAlignment.Center => WordParagraphAlignment.Center,
                RtfAlignment.Justify => WordParagraphAlignment.Justify,
                _ => null,
            },
            LeftIndentTwips = state.Has(RtfStateFlags.HasStartIndent) ? state.StartIndent : rtl ? state.RightIndent : state.LeftIndent,
            RightIndentTwips = state.Has(RtfStateFlags.HasEndIndent) ? state.EndIndent : rtl ? state.LeftIndent : state.RightIndent,
            FirstLineIndentTwips = state.FirstLineIndent,
            SpaceBeforeTwips = WordParagraphFormatting.WordRtfSpace(state.SpaceBefore),
            SpaceAfterTwips = WordParagraphFormatting.WordRtfSpace(state.SpaceAfter),
            IsSpaceBeforeAuto = (state.Keep & RtfParagraphKeep.AutoSpaceBefore) != 0,
            IsSpaceAfterAuto = (state.Keep & RtfParagraphKeep.AutoSpaceAfter) != 0,
            IsContextualSpacing = (state.Keep & RtfParagraphKeep.ContextualSpacing) != 0,
            StyleKey = state.Style.ToString(System.Globalization.CultureInfo.InvariantCulture),
            NumberingId = state.ListOverride,
            // \cbpat fill + \cfpat pattern colour at \shading hundredths of a percent, mixed as the .docx pPr w:shd
            ShadingHex = WordShadingColor.Mix(_tables.ColorHex(state.ParagraphPatternColor), _tables.ColorHex(state.ParagraphBackgroundColor), state.ParagraphShading / 10),
            // \brdrl / \brdrr -> w:pBdr left / right (LibreOffice rtfdispatchflag.cxx:762-795), the physical sides (Word), as .docx and .doc
            BorderTopCss = BorderCss(state.BorderTop),
            BorderBottomCss = BorderCss(state.BorderBottom),
            BorderLeftCss = BorderCss(state.BorderLeft),
            BorderRightCss = BorderCss(state.BorderRight),
            BorderBetweenCss = BorderCss(state.BorderBetween),
            BorderTopSpaceTwips = BorderSpace(state.BorderTop),
            BorderBottomSpaceTwips = BorderSpace(state.BorderBottom),
            BorderLeftSpaceTwips = BorderSpace(state.BorderLeft),
            BorderRightSpaceTwips = BorderSpace(state.BorderRight),
            DropCapLines = state.DropCapLines,
            IsDropCapInMargin = state.Has(RtfStateFlags.DropCapInMargin),
            DropCapDistanceTwips = state.FrameHorizontalDistance,
            Frame = FrameOf(state),
            FrameTextDirection = (state.Frame & RtfFrameFlags.TextMask) switch { RtfFrameFlags.Down => "tbRl", RtfFrameFlags.Up => "btLr", RtfFrameFlags.DownTurned => "tbRlV", _ => null },
            IsAutoHyphenationSuppressed = state.Has(RtfStateFlags.NoAutoHyphenation),
        };
        formatting.IsHyphenated = _tables.IsAutoHyphenation && !formatting.IsAutoHyphenationSuppressed;
        SetBorderShadow(formatting, state);
        formatting.RunFormatting.Language = WordLanguageIds.TagOf(state.Language != 0 ? state.Language : _tables.DefaultLanguage);
        formatting.TabStops = _parser.TabStops.Count > 0 ? _parser.TabStops.ToArray() : [];
        formatting.DefaultTabStopTwips = _tables.DefaultTabStopTwips;
        // \slN: none / 1000 = auto; with \slmult1 a multiple of 240; else negative = exactly, positive = at least (RTF 1.5 spec)
        if (state.LineSpacing != 0 && state.LineSpacing != 1000)
        {
            if (state.Has(RtfStateFlags.LineSpacingMultiple)) { formatting.LineSpacingTwipsOrAuto = Math.Abs(state.LineSpacing); formatting.IsLineSpacingAuto = true; }
            else { formatting.LineSpacingTwipsOrAuto = Math.Abs(state.LineSpacing); formatting.IsLineSpacingAuto = false; formatting.IsLineSpacingExact = state.LineSpacing < 0; }   // \sl: negative = exactly, positive = at least (RTF 1.5)
        }
        return formatting;
    }

    public override void Break(RtfWord word, in RtfGroupState state)
    {
        FlushRun();
        StringBuilder target = _listTextTarget ?? _flow.Inline;
        if (word == RtfWord.Page) target.Append("<span class=\"page-break\"></span>");
        // \column: a column break (RTF 1.5 spec "Special Characters"); the paged view breaks the column there, or the page in a section
        // without columns (LibreOffice rtfdispatchsymbol.cxx:520-540 sends a page break then)
        else if (word == RtfWord.Column) target.Append("<span class=\"column-break\"></span>");
        else if (word == RtfWord.Line)
        {
            // a line that holds nothing but its break has the break's height (LibreOffice porlay.cxx SwLineLayout::CalcLine: a break counts where nothing else does)
            WordParagraphLineBoxes? lines = target == _flow.Inline && WordLastLineHtml.IsAtLineStart(target, 0) ? _flow.LineBoxes : null;
            int start = target.Length;
            target.Append((state.Flags & RtfStateFlags.LineBreakClearMask) switch
            {
                RtfStateFlags.LineBreakClearLeft => "<br style=\"clear:left\">",
                RtfStateFlags.LineBreakClearRight => "<br style=\"clear:right\">",
                RtfStateFlags.LineBreakClearMask => "<br style=\"clear:both\">",
                _ => "<br>",
            });
            lines?.Note(RunFormatting(state, isComplex: false), -1, start, target.Length, hasOwnLineHeight: false);
        }
        _flow.HasInline = true;
    }

    public override void Embedded(RtfEmbeddedKind kind, in RtfGroupState state)
    {
        FlushRun();
        (_listTextTarget ?? _flow.Inline).Append(kind switch
        {
            RtfEmbeddedKind.Equation => "<span class=\"unsupported\">[equation]</span>",
            RtfEmbeddedKind.Object => "<span class=\"unsupported\">[object]</span>",
            _ => "<span class=\"unsupported\">[image]</span>",
        });
        _flow.HasInline = true;
    }

    public override bool WantsMath => true;

    public override bool WantsObjects => true;

    /// <summary>An {\object}: an embedded Excel chart drawn as SVG at the object's size (the \result preview is not shown); any other object shows its \result preview picture.</summary>
    public override void Object(byte[] group, in RtfGroupState state)
    {
        if (ReadChart(group) is not { } found)
        {
            // not a chart: the object's saved preview picture (its result group), else a placeholder
            if (RtfObjectChart.ResultPictureOffset(group) is { } at)
                using (var bytes = new MemoryStream(group, writable: false)) Picture(new RtfParser(this, _tables, readsHeaderTables: false).ReadPictureAt(bytes, at, WantsPictureData), state);
            else Embedded(RtfEmbeddedKind.Object, state);
            return;
        }
        FlushRun();
        StringBuilder html = _listTextTarget ?? _flow.Inline;
        WordShapeHtml.OpenFrame(html, new WordPictureLayout(found.WidthPt, found.HeightPt, WordPictureWrap.Inline, WordPictureSide.Left, 0, 0, 0, 0), growsWithText: false);
        html.Append(found.Chart.Svg(found.WidthPt, found.HeightPt));
        WordShapeHtml.CloseFrame(html);
        _flow.HasInline = true;
    }

    /// <summary>The chart of the group <see cref="_parser"/> just captured, read once per document (<see cref="RtfDocumentTables.ReadCharts"/>).
    /// The chart is shared: its Svg keeps layout state while drawing, safe because a document renders under its read lock.</summary>
    private RtfObjectChart.Found? ReadChart(byte[] group)
    {
        var key = (_parser.CapturedGroupOffset, group.Length);
        Dictionary<(long, int), RtfObjectChart.Found?> charts = _tables.ReadCharts;
        lock (charts) if (charts.TryGetValue(key, out RtfObjectChart.Found? known)) return known;
        RtfObjectChart.Found? found = RtfObjectChart.Read(group);
        lock (charts)
        {
            if (charts.Count >= RtfDocumentTables.ReadChartLimit) charts.Clear();
            charts[key] = found;
        }
        return found;
    }

    private WordOfficeMathSettings? _mathSettings;     // the document's {\mmathPr} (header tables)

    /// <summary>An equation ({\mmath}) as MathML; one that cannot be read keeps the equation mark.</summary>
    public override void Equation(byte[] group, in RtfGroupState state)
    {
        if (RtfOfficeMath.ToOmml(group, state.CodePage, _tables.ColorHex) is not { } equation) { Embedded(RtfEmbeddedKind.Equation, state); return; }
        FlushRun();
        _mathSettings ??= WordOfficeMathSettings.FromRtf(_tables.MathProperties, _tables.FontName);
        WordOfficeMathHtml.Append(_listTextTarget ?? _flow.Inline, equation, WordOfficeMathHtml.RunColorCss, _mathSettings);
        _flow.HasInline = true;
    }

    public override bool WantsPictures => true;
    public override bool WantsPictureData => _capturedPictureOrdinal >= 0;

    private int _blockIndex;
    private bool _sharesFrame;                                 // the block's paragraph stands in one frame with the block before or after (from the index)
    /// <inheritdoc cref="IWordDocumentWithParagraphSpacing.UsesLargerParagraphSpacing"/>
    public bool UsesLargerParagraphSpacing { get; set; }
    private Action<WordParagraphFormatting>? _resolveContextualSpacing;   // of the block's paragraph, by the blocks before and after it; null: a story
    /// <summary>The block drawn last goes by the one after it, and the index knows none yet.</summary>
    public bool AwaitsNextBlock { get; private set; }
    /// <summary>Whether a section begins at the block on the page of the one before (<see cref="WordDocumentPageSetup.StartsOnSamePage"/>).</summary>
    public Func<int, bool> StartsOnPageOfSectionBefore { get; set; } = _ => false;
    private int _listAbove, _listBelow;                        // the list (\ls) of the paragraph blocks before and after this one, 0: none
    private bool _isBorderJoinedAbove, _isBorderJoinedBelow;   // the block's paragraph shares its border box with the block before / after (from the index)
    private int _pictureOrdinal;                 // pictures met in this block so far (their ids count them)
    private bool _hasDrawnListTextBullet;        // the {\listtext} picture bullet is drawn once per block
    private int _capturedPictureOrdinal = -1;    // >= 0: ReadPicture wants that picture's bytes
    private RtfPicture? _capturedPicture;

    /// <summary>
    /// A {\pict} in the text: an inline picture at its goal size. A {\shp} with a picture floats as the shape's placement
    /// says (meanings in RtfParser.ReadShape): \shpwr 1 = above and below, 2 / 4 / 5 = beside, 3 = through the text; \shpwr
    /// not given is drawn above and below (a block - our choice, the shape group gives no wrap); \shpwrk 1 / 2 = text only
    /// on that side; \shpwr 4 / 5 along its wrap polygon (else its outline); posh 1 / 4 left, 2 centre, 3 / 5 right, else at \shpleft from the left. Its id is the block and the
    /// picture's place among the block's pictures.
    /// </summary>
    public override void Picture(in RtfPicture picture, in RtfGroupState state)
    {
        string? pictureId = PictureIdOf(picture);
        FlushRun();
        // Word's flat {\listtext} copy of a picture bullet: drawn as the level's picture bullet (its size follows the label's font)
        if (_listTextTarget is { } listTextTarget && _isFirstParagraph && _indexListLabel is { } indexLabel && WordListLabelHtml.PictureOf(indexLabel) is { } bullet)
        {
            if (_hasDrawnListTextBullet) return;
            _hasDrawnListTextBullet = true;
            WordListLabelHtml.AppendPicture(listTextTarget, bullet);
            _flow.HasInline = true;
            return;
        }
        WordPictureLayout layout = new(picture.WidthTwips / 20.0, picture.HeightTwips / 20.0, WordPictureWrap.Inline, WordPictureSide.Left, 0, 0, 0, 0);
        if (picture.Placement is { } shape) layout = ShapeLayout(shape, layout.WidthPt, layout.HeightPt);
        WordPictureHtml.Append(_listTextTarget ?? _flow.Inline, layout with { Crop = picture.Crop, Effects = picture.Effects ?? picture.Placement?.PictureEffects }, pictureId);
        _flow.HasInline = true;
    }

    /// <summary>The next picture's id (the block and its place among the block's pictures); the one <see cref="ReadPicture"/> asked for is kept.</summary>
    private string? PictureIdOf(in RtfPicture picture)
    {
        int ordinal = _pictureOrdinal++;
        if (ordinal == _capturedPictureOrdinal) _capturedPicture = picture;
        return picture.Extension.Length > 0 && WordPictureHtml.ContentTypeOf(picture.Extension) is not null
            ? (_storyId > 0 ? StoryPicturePrefix + _storyId.ToString(CultureInfo.InvariantCulture) : _blockIndex.ToString(CultureInfo.InvariantCulture)) + ":" + ordinal.ToString(CultureInfo.InvariantCulture)
            : null;
    }

    /// <summary>A floating shape's placement (meanings in RtfParser.OpenShape), size in points.</summary>
    /// <summary>The text width (points) of the section of the block being rendered: the column a floating object picks its nearer edge in (0 = unknown).</summary>
    public double ColumnWidthPt { get; set; }
    /// <summary>Where that column starts from the page's left edge (points; -1 = not known).</summary>
    public double ColumnLeftPt { get; set; } = -1;
    /// <summary>The page of what is being rendered: sizes in percent are of it (<see cref="Html.WordRelativeSize"/>).</summary>
    public Html.WordPageBox PageBox { get; set; }

    private WordPictureLayout ShapeLayout(RtfShapePlacement shape, double widthPt, double heightPt)
    {
        const double EmuPerPoint = 12700;
        WordPictureWrap wrap = shape.Wrap switch { 2 or 4 or 5 => WordPictureWrap.Square, 3 => WordPictureWrap.None, _ => WordPictureWrap.TopAndBottom };
        WordPictureSide side = shape.HorizontalPosition switch
        {
            1 or 4 => WordPictureSide.Left,
            2 => WordPictureSide.Center,
            3 or 5 => WordPictureSide.Right,
            _ => shape.WrapSide switch { 1 => WordPictureSide.Right, _ => WordPictureSide.Left },
        };
        double offset = shape.HorizontalPosition == 0 ? Math.Max(0, shape.Left / 20.0) : 0;
        bool isOnPage = shape.HorizontalRelation is 0 or 1 && shape.VerticalRelation is 0 or 1 && shape.HorizontalPosition == 0 && shape.VerticalPosition == 0;
        // \shpwrk: 1 = text only on the left, 2 = only on the right, 0 / 3 both / largest (rtfdispatchvalue.cxx:1205-1224 -> ST_WrapText)
        WordPictureTextSides sides = shape.WrapSide switch { 1 => WordPictureTextSides.LeftOnly, 2 => WordPictureTextSides.RightOnly, _ => WordPictureTextSides.Both };
        // \shpwr 4 tight / 5 through (Word 97 RTF for Drawing Objects: "5 Wrap through"; Word's through = tight plus the
        // polygon's holes - MS-DOC FSPA wr 5 "wrap tightly, but allow holes") along pWrapPolygonVertices (rtfsdrimport.cxx:856-885).
        // LibreOffice reads 5 as THROUGH = text over the object (rtfdispatchvalue.cxx:1255-1257); Word does not.
        IReadOnlyList<IReadOnlyList<(double X, double Y)>>? contour = shape.Wrap is 4 or 5 ? WordPictureContour.FromWordUnits(shape.WrapPolygon, widthPt, heightPt) : null;
        return new WordPictureLayout(widthPt, heightPt, wrap, side, shape.WrapTop / EmuPerPoint, shape.WrapRight / EmuPerPoint,
                                     shape.WrapBottom / EmuPerPoint, shape.WrapLeft / EmuPerPoint, offset, sides, contour,
                                     ColumnWidthPt, shape.HorizontalRelation switch { 1 => WordPictureOffsetOrigin.Page, 3 => WordPictureOffsetOrigin.Other, _ => WordPictureOffsetOrigin.Column }, ColumnLeftPt)
        {
            // from the paragraph / line: \shptop moves it down from its anchor; posv 1 / 2 / 3 against the line aligns it there
            // (posrelv 3 = TEXT_LINE, rtfsdrimport.cxx posrelv; the same tables as .doc, ww8graf.cxx:2393-2420); page / margin: paged view
            AlignsToLineTop = true,
            FromParagraphTop = shape.VerticalRelation == 2,
            VerticalOffsetPt = shape.VerticalRelation is 2 or 3 && shape.VerticalPosition == 0 ? shape.Top / 20.0 : 0,
            LineAlignment = shape.VerticalRelation == 3 ? shape.VerticalPosition switch { 1 => WordPictureLineAlignment.Top, 2 => WordPictureLineAlignment.Center, 3 => WordPictureLineAlignment.Bottom, _ => WordPictureLineAlignment.None }
                                                        : WordPictureLineAlignment.None,
            // on the page, for the paged view: the names of the .doc's (DocBinaryFloatingPictures.WithContour)
            PageLeftPt = isOnPage ? shape.Left / 20.0 : double.NaN, PageLeftFromMargin = shape.HorizontalRelation == 0,
            PageTopPt = isOnPage ? shape.Top / 20.0 : double.NaN, PageTopFromMargin = shape.VerticalRelation == 0,
            StoryLeft = shape.HorizontalRelation switch { 0 => "margin", 1 => "page", 2 => "column", _ => null } is { } acrossArea ? new WordStoryPlace(acrossArea, Alignment(shape.HorizontalPosition, "left", "right"), shape.Left / 20.0) : null,
            StoryTop = shape.VerticalRelation switch { 0 => "margin", 1 => "page", 2 => "paragraph", _ => null } is { } downArea ? new WordStoryPlace(downArea, Alignment(shape.VerticalPosition, "top", "bottom"), shape.Top / 20.0) : null,
            IsBehindText = shape.IsBehindText, CellPlace = shape.IsLaidOutInCell ? WordCellPlace.InCell : WordCellPlace.OnPage,
            IsKeptOnPage = true,   // LibreOffice (only its .docx import sets DoNotCaptureDrawObjsOnPage, WriterFilter.cxx setTargetDocument); Word cuts it at the paper's edge (NOTES.md)
        };
        static string? Alignment(int position, string start, string end) => position switch { 1 => start, 2 => "center", 3 => end, 4 => "inside", 5 => "outside", _ => null };
    }

    /// <summary>WordArt text centred in its font and size (msdffdef.hxx:121-125 gtextUNICODE / gtextSize / gtextFont), known once the shape closed.</summary>
    private static void WrapWordArt(RtfShapePlacement shape)
    {
        foreach (RtfShapePlacement child in shape.Children) WrapWordArt(child);
        if (!shape.IsWordArt || shape.TextHtml is null) return;
        var style = new StringBuilder("display:block;text-align:center;");
        if (shape.WordArtFont is { Length: > 0 } font) style.Append("font-family:'").Append(WordHtmlText.Encode(font.Replace("'", ""))).Append("';");
        if (shape.IsTextEffect && RtfShapeDrawing.FillColorCss(shape) is { } color) style.Append("color:").Append(color).Append(';');
        if (shape.WordArtSizePt > 0) style.Append("font-size:").Append(shape.WordArtSizePt.ToString("0.##", CultureInfo.InvariantCulture)).Append("pt;");
        shape.TextHtml = "<span class=\"word-art\" style=\"" + style + "\">" + shape.TextHtml + "</span>";
    }

    // ── drawing objects ({\shp} / {\shpgrp}) ────────────────────────────────────────

    private Flow? _textBoxOuterFlow;

    public override void ShapeStart(in RtfGroupState state) => FlushRun();

    private RtfShapePlacement? _textBoxShape;

    public override void TextBoxStart(RtfShapePlacement shape)
    {
        FlushRun();
        _textBoxShape = shape;
        _textBoxOuterFlow = _flow;
        _flow = new Flow { IsTextBox = true }; _lastWritten = null;
    }

    public override void TextBoxParagraphEnd(in RtfGroupState state)
    {
        if (_listTextTarget is not null) return;
        FlushRun();
        EmitParagraph(state, isSectionEnd: false);
    }

    public override void TextBoxEnd()
    {
        if (_textBoxOuterFlow is null) return;
        FlushRun();
        if (_flow.HasInline) EmitParagraph(_parser.Current, isSectionEnd: false);
        CloseOpenTables();
        string html = _flow.Output.ToString();
        _flow = _textBoxOuterFlow; _lastWritten = null;
        _textBoxOuterFlow = null;
        if (_textBoxShape is not null) _textBoxShape.TextHtml = html;
        _textBoxShape = null;
    }

    /// <summary>
    /// A drawing object: a lone pib picture as before (<see cref="Picture"/>); a plain rectangle text box (shapeType unset, 1 or
    /// 202 = msosptTextBox, not rotated) as a <see cref="WordPictureHtml.OpenTextBox"/> box with the shape's line as its border
    /// and its fill; anything else - other shapes, groups - as <see cref="WordShapeHtml"/>: one frame at the root's placement,
    /// every outline in one SVG, each text box over its shape, group pictures at their box. A group child's box is its relLeft..
    /// relBottom in the group's groupLeft..groupBottom, scaled to the group's own box (LibreOffice rtfsdrimport.cxx:1036-1053).
    /// </summary>
    public override void ShapeEnd(RtfShapePlacement root, in RtfGroupState state)
    {
        FlushRun();
        WrapWordArt(root);
        (double width, double height) = root.RelativeSize.On(PageBox, Math.Max(0, root.Right - root.Left) / 20.0, Math.Max(0, root.Bottom - root.Top) / 20.0, fitsText: root.FitsShapeToText, root.HasVerticalText);
        if (!root.IsGroup && !root.HasText && root.Picture is { } picture)
        {
            Picture(picture with
            {
                WidthTwips = width > 0 ? (int)Math.Round(width * 20) : picture.WidthTwips,
                HeightTwips = height > 0 ? (int)Math.Round(height * 20) : picture.HeightTwips,
                Placement = root,
            }, state);
            return;
        }
        StringBuilder target = _listTextTarget ?? _flow.Inline;
        WordPictureLayout layout = ShapeLayout(root, width, height);
        if (!root.IsGroup && root.HasText && root.ShapeType is -1 or 1 or 202 && root.FillType == 0 && root.FillPicture is null && root.RotationDegrees == 0 && !root.FlipHorizontal && !root.FlipVertical)
        {
            WordTextBoxStyle style = RtfShapeDrawing.TextStyle(root);
            style = style with
            {
                BorderColor = RtfShapeDrawing.LineColorCss(root), BorderWidthPt = RtfShapeDrawing.LineWidthPt(root),
                FillColor = RtfShapeDrawing.FillColorCss(root), GrowsWithText = root.FitsShapeToText,
            };
            WordPictureHtml.OpenTextBox(target, layout, style);
            target.Append(root.TextHtml);
            WordPictureHtml.CloseTextBox(target);
            _flow.HasInline = true;
            return;
        }
        var shapes = new List<WordShape>();
        var texts = new List<string>();
        RtfShapeDrawing.Collect(root, 0, 0, width, height, shapes, texts, (in RtfPicture p) => PictureIdOf(p));
        bool inFlow = !root.IsGroup && texts.Count == 1 && root.FitsShapeToText && root.RotationDegrees == 0;
        // a tight wrap without a wrap polygon follows the shape's own outline
        if (root.Wrap is 4 or 5 && layout.Wrap == WordPictureWrap.Square && layout.Contour is null) layout = layout with { Contour = WordShapeHtml.Outlines(shapes) };
        WordShapeHtml.OpenFrame(target, layout, inFlow);
        WordShapeHtml.AppendGeometry(target, shapes, width, height, stretches: inFlow);
        foreach (WordShape shape in shapes)
        {
            if (shape.Geometry == WordShapeGeometry.Picture) { WordShapeHtml.AppendPicture(target, shape); continue; }
            if (shape.TextIndex < 0) continue;
            WordShapeHtml.OpenShapeText(target, shape, inFlow);
            target.Append(texts[shape.TextIndex]);
            WordShapeHtml.CloseShapeText(target);
        }
        WordShapeHtml.CloseFrame(target);
        _flow.HasInline = true;
    }

    /// <summary>The bytes of picture <paramref name="ordinal"/> of block <paramref name="blockIndex"/>: the block parsed again, that picture kept.</summary>
    public RtfPicture? ReadPicture(Stream file, RtfRandomAccessIndex index, RtfCompactBlockTable table, int blockIndex, int ordinal)
    {
        _capturedPictureOrdinal = ordinal;
        _capturedPicture = null;
        try { Render(file, index, table, blockIndex); return _capturedPicture; }
        finally { _capturedPictureOrdinal = -1; _capturedPicture = null; }
    }

    // ── list text (Word's flat label for readers without list support) ───────────────

    // fields and bookmarks

    public override void FieldStart(int depth)
    {
        _fields.Start(depth);
        _fieldLinks.Add((depth, null));
        _instructionNoteStarts.Add(_instructionNoteMarks.Count);
    }

    public override void FieldModifier(RtfWord word)
    {
        if (word == RtfWord.FieldLock) _fields.Lock(); else _fields.Private();
    }

    public override void FormField(Fields.WordFormFieldState state) => _fields.Form(state);

    public override void FieldInstruction(string instruction) => _fields.Instruction(instruction);

    /// <summary>A computed result or placeholder, in the current run's formatting, in the field's link when no link is open.</summary>

    /// <summary>ADVANCE \u / \d: points the paragraph's later runs are raised (negative: lowered), as a relative offset.</summary>
    private double _baselineShift;
    private string BaselineShiftCss => _baselineShift == 0 ? "" : "position:relative;top:" + (-_baselineShift).ToString(System.Globalization.CultureInfo.InvariantCulture) + "pt;";

    /// <summary>
    /// A field's output with its own code notes (the marks from <paramref name="noteStart"/> on) at its placeholders; the rest
    /// of them are dropped (Word draws none). int.MaxValue: the field has no code notes left (past its separator).
    /// </summary>
    private void AppendFieldOutput(Fields.WordFieldOutput output, string? link, int noteStart)
    {
        AppendFieldMarkup(output, link, noteStart);
        if (noteStart < _instructionNoteMarks.Count) _instructionNoteMarks.RemoveRange(noteStart, _instructionNoteMarks.Count - noteStart);
    }

    private void AppendFieldMarkup(Fields.WordFieldOutput output, string? link, int noteStart)
    {
        if (output.IsEmpty || _listTextTarget is not null) return;
        FlushRun();
        _baselineShift += output.BaselineShiftPt;
        if (output.Text is null && output.Html is null) return;
        bool wrap = link is not null && _flow.OpenLink is null;
        if (wrap) _flow.Inline.Append(link);
        int outputStart = _flow.Inline.Length;
        WordRunFormatting outputRun = RunFormatting(_parser.Current, output.Text is { } shown && IsComplexScript(shown));
        if (output.Html is { } markup)
        {
            // note marks from the field's code (RtfParser.IsNoteInFieldInstruction) where its placeholders landed; unshown ones dropped
            if (markup.IndexOf(Fields.WordFieldRuby.NoteMarkPlaceholder) >= 0)
                foreach (char c in markup)
                {
                    if (c != Fields.WordFieldRuby.NoteMarkPlaceholder) _flow.Inline.Append(c);
                    else if (noteStart < _instructionNoteMarks.Count) { _flow.Inline.Append(_instructionNoteMarks[noteStart]); _instructionNoteMarks.RemoveAt(noteStart); }
                }
            else _flow.Inline.Append(markup);
        }
        else
        {
            string css = RunFormatting(_parser.Current, IsComplexScript(output.Text!)).ToCss(_documentRun);
            string encoded = WordHtmlText.Encode(output.Text!);
            if (css.Length == 0) _flow.Inline.Append(encoded); else _flow.Inline.Append("<span style=\"").Append(css).Append("\">").Append(encoded).Append("</span>");
        }
        // the output is a run of the paragraph's lines (WordParagraphLineBoxes): wrapped with its own line when the lines differ
        if (!outputRun.IsHidden) _flow.LineBoxes.Note(outputRun, -1, outputStart, _flow.Inline.Length, false);
        if (wrap) _flow.Inline.Append("</a>");
        _flow.HasInline = true;
    }

    /// <summary>
    /// The result of a HYPERLINK (\l "bookmark" = in-document) or REF / PAGEREF / NOTEREF ... \h field becomes a link, read
    /// with the .docx field rules (DocxBlockHtmlRenderer.HyperlinkFieldTag: Word writes the same instruction text in every
    /// format); only safe targets. A link inside a link renders its text only.
    /// </summary>
    public override void FieldResultStart()
    {
        if (_fields.Depth == 0) return;
        Fields.WordFieldOutput output = _fields.ResultStart(out string? link);
        // the code is complete: its notes go to this output (or nowhere); notes met from here on are an outer code's
        int own = _instructionNoteStarts.Count >= _fields.Depth ? _instructionNoteStarts[_fields.Depth - 1] : int.MaxValue;
        AppendFieldOutput(output, link, own);
        if (_instructionNoteStarts.Count >= _fields.Depth) _instructionNoteStarts[_fields.Depth - 1] = int.MaxValue;
        if (_listTextTarget is not null || _flow.OpenLink is not null || _fields.Innermost is not { SuppressesResult: false, IsInsideInstruction: false, LinkTag: { } tag }) return;
        if (!_fields.ResultShowsHere) return;
        FlushRun();
        _flow.Inline.Append(tag);
        _flow.OpenLink = tag;
        _fieldLinks[_fieldLinks.Count - 1] = (_fieldLinks[_fieldLinks.Count - 1].depth, _flow);
    }

    public override void GroupClosed(int depth)
    {
        if (_fields.IsIdle) return;
        int before = _fields.Depth;
        var outputs = new List<(Fields.WordFieldOutput output, string? link, int noteStart)>();
        _fields.GroupClosed(depth, (output, link) => outputs.Add((output, link, _fields.EndedFieldIndex < _instructionNoteStarts.Count ? _instructionNoteStarts[_fields.EndedFieldIndex] : int.MaxValue)));
        // each ended field's own code notes (those after its start) end with it, placed by its output or dropped
        int lowestStart = int.MaxValue;
        for (int i = _fields.Depth; i < _instructionNoteStarts.Count; i++) lowestStart = Math.Min(lowestStart, _instructionNoteStarts[i]);
        for (int ended = before - _fields.Depth; ended > 0 && _fieldLinks.Count > 0; ended--)
        {
            Flow? linkFlow = _fieldLinks[_fieldLinks.Count - 1].linkFlow;
            _fieldLinks.RemoveAt(_fieldLinks.Count - 1);
            if (linkFlow is null) continue;
            FlushRun();
            linkFlow.Inline.Append("</a>");
            linkFlow.OpenLink = null;
        }
        foreach ((Fields.WordFieldOutput output, string? link, int noteStart) in outputs) AppendFieldOutput(output, link, noteStart);
        if (lowestStart < _instructionNoteMarks.Count) _instructionNoteMarks.RemoveRange(lowestStart, _instructionNoteMarks.Count - lowestStart);
        if (_instructionNoteStarts.Count > _fields.Depth) _instructionNoteStarts.RemoveRange(_fields.Depth, _instructionNoteStarts.Count - _fields.Depth);
    }

    /// <summary>{\*\bkmkend name}: an empty marker where the bookmark ends (REF without a result reads up to it).</summary>
    public override void BookmarkEnd(string name)
    {
        FlushRun();
        (_listTextTarget ?? _flow.Inline).Append("<span class=\"bookmark-end\" data-bookmark=\"").Append(WordHtmlText.Encode(name)).Append("\"></span>");
    }

    /// <summary>{\*\bkmkstart name}: the jump target of in-document links.</summary>
    public override void BookmarkStart(string name)
    {
        FlushRun();
        (_listTextTarget ?? _flow.Inline).Append("<span class=\"bookmark\" id=\"").Append(WordHtmlText.Encode(DocxBlockHtmlRenderer.BookmarkElementId(name))).Append("\"></span>");
    }

    public override void ListTextStart()
    {
        FlushRun();
        _listTextTarget = new StringBuilder();
    }

    public override void ListTextEnd()
    {
        FlushRun();
        StringBuilder? label = _listTextTarget;
        _listTextTarget = null;
        if (label is null) return;
        // a list paragraph the index counted: Word prints its re-counted label, not this saved copy (EmitParagraph draws the
        // counted one); a picture bullet's copy is still drawn as the level's picture (Picture above). Without a list Word can
        // resolve, the saved copy stays.
        if (ReferenceEquals(_flow, _bodyFlow) && _isFirstParagraph && _indexListLabel is { } counted && WordListLabelHtml.PictureOf(counted) is null) { _flow.HasInline = true; return; }
        string text = label.ToString();
        string html = text.Replace("\t", "");
        if (html.Length == 0) return;
        _flow.ListText = (_flow.Inline.Length, html, text.Contains('\t'));     // drawn by EmitParagraph, which knows the indents
        _flow.HasInline = true;
    }

    // ── tables ───────────────────────────────────────────────────────────────────────

    private TableLevel CellOf(int level)
    {
        while (_flow.Tables.Count < level) _flow.Tables.Add(new TableLevel());
        return _flow.Tables[level - 1];
    }

    public override void TextBoxCellEnd(in RtfGroupState state, bool isNested) { if (_listTextTarget is null) CellEnd(state, isNested); }
    public override void TextBoxRowEnd(in RtfGroupState state, bool isNested) { if (_listTextTarget is null) RowEnd(state, isNested); }

    public override void CellEnd(in RtfGroupState state, bool isNested)
    {
        if (_flow != _bodyFlow && !_flow.IsTextBox) return;               // tables inside notes: text only; a text box draws its own
        FlushRun();
        int level = isNested ? Math.Max(2, (int)state.NestingLevel) : 1;
        // the paragraph a cell ends with has its line when it is empty too, but right after a table in the cell (Word 16: scripts/word-cell-ends-probe.ps1; LibreOffice the same)
        bool isAfterTable = _flow.Tables.Skip(level).Any(table => table.PendingRows.Count > 0);
        if (_flow.HasInline || !isAfterTable)
        {
            var inCell = state;
            inCell.Set(RtfStateFlags.InTable, true);
            inCell.NestingLevel = (byte)level;
            EmitParagraph(inCell, isSectionEnd: false, endsCell: true);
        }
        FlushNestedTablesAbove(level);
        TableLevel table = CellOf(level);
        table.Cells.Add(table.Cell.ToString());
        table.Cell.Clear(); _lastWritten = null;              // a new cell: no border group across cells
    }

    public override void RowEnd(in RtfGroupState state, bool isNested)
    {
        if (_flow != _bodyFlow && !_flow.IsTextBox) return;
        FlushRun();
        int level = isNested ? Math.Max(2, (int)state.NestingLevel) : 1;
        if (_flow.HasInline)
        {
            var inCell = state;
            inCell.Set(RtfStateFlags.InTable, true);
            inCell.NestingLevel = (byte)level;
            EmitParagraph(inCell, isSectionEnd: false);
        }
        CloseRow(level);
    }

    /// <summary>A block (or text box) ends: rows left open are closed, nested tables drawn into their cells, innermost first.</summary>
    private void CloseOpenTables()
    {
        for (int level = _flow.Tables.Count; level >= 1; level--)
        {
            FlushNestedTablesAbove(level);
            if (_flow.Tables[level - 1].Cells.Count > 0 || _flow.Tables[level - 1].Cell.Length > 0) CloseRow(level);
        }
        FlushNestedTablesAbove(1);
        FlushOuterRows();
    }

    /// <summary>Draws the nested tables deeper than <paramref name="level"/> whose rows are all read into the cell that holds them.</summary>
    private void FlushNestedTablesAbove(int level)
    {
        for (int nested = _flow.Tables.Count; nested > Math.Max(1, level); nested--)
        {
            TableLevel table = _flow.Tables[nested - 1];
            if (table.PendingRows.Count == 0) continue;
            var html = new StringBuilder(256);
            AppendNestedTable(html, table.PendingRows);
            table.PendingRows.Clear();
            CellOf(nested - 1).Cell.Append(html);
        }
    }

    /// <summary>
    /// Closes a row. An outer row is drawn alone, or with the rows a cell merged down ties to it (<see cref="WordMergedRows"/>: what the index makes one block); a nested row (\nestrow) waits in its level
    /// until the cell around it goes on, and its table is drawn whole.
    /// </summary>
    private void CloseRow(int level)
    {
        TableLevel table = CellOf(level);
        if (table.Cell.Length > 0) { table.Cells.Add(table.Cell.ToString()); table.Cell.Clear(); _lastWritten = null; }
        string[] cellsHtml = table.Cells.ToArray();
        table.Cells.Clear();
        if (level > 1)
        {
            // Word writes the nested row's definition ({\*\nesttableprops}) right before its \nestrow
            table.PendingRows.Add(new ReadRow(_parser.NestedCells.ToArray(), _parser.NestedRowBorders.ToArray(), _parser.IsNestedRowRightToLeft, cellsHtml, _parser.NestedRowHeightTwips, _parser.NestedRowMargins));
            return;
        }
        var row = new ReadRow(_parser.Cells.ToArray(), _parser.RowBorders.ToArray(), _parser.IsRowRightToLeft, cellsHtml, _parser.RowHeightTwips, _parser.RowMargins, _parser.RowLeftTwips, _parser.RowAlignment, _parser.RowPagination);
        if (!_flow.MergedRows.Follow(MergedCellsOf(row.Cells, row.Left, _flow.MergedRows.IsOpen))) DrawOuterRows();
        table.PendingRows.Add(row);
        if (!_flow.MergedRows.IsOpen) DrawOuterRows();
    }

    /// <summary>Something else than a row follows.</summary>
    private void FlushOuterRows()
    {
        _flow.MergedRows.Clear();
        if (_flow.Tables.Count > 0) DrawOuterRows();
    }

    private void DrawOuterRows()
    {
        List<ReadRow> rows = CellOf(1).PendingRows;
        if (rows.Count == 0) return;
        // An outer row is as wide as its cells (\cellx are right edges from the column's left, the first cell starts at \trleft -
        // LibreOffice rtfdocumentimpl.cxx: cell width = cellx - previous, first = cellx - trleft; trleft = the table indent);
        // \trqc / \trqr centre it / put it at the right.
        ReadRow first = rows[0];
        int rowLeft = first.Left, rowWidth = first.Cells.Length > 0 ? first.Cells[first.Cells.Length - 1].Boundary - rowLeft : 0;
        var body = new StringBuilder(256);
        WordMergedRows.Grid? grid = null;
        if (rows.Count > 1)
        {
            grid = Lay(rows, out bool hasEdges);
            if (hasEdges)
            {
                (rowLeft, rowWidth) = (grid.Start, grid.End - grid.Start);
                WordMergedRows.AppendColumns(body, grid);
            }
        }
        WordRowLines lines = AppendRows(body, rows, grid, hasRowAttributes: true);
        string css = "table-layout:fixed;" + (rowWidth > 0 ? "width:" + WordParagraphFormatting.TwipsToPt(rowWidth) + "pt;" : "")
                   + (first.Alignment switch
                   {
                       // \trleft, \trql and \trqr count from the row's own start, the right one of a right-to-left row, in every section (Word 16: scripts/word-rtl-rows-probe.ps1)
                       1 => "margin-inline:auto;" + WordTableSides.Centered(rowWidth, ColumnWidthPt),
                       2 => "margin-inline-start:auto;" + WordTableSides.AtEnd(rowWidth, ColumnWidthPt),
                       _ => WordTableSides.StartCss(rowLeft) + WordTableSides.AtStart(rowWidth, rowLeft, ColumnWidthPt),
                   }) + lines.Css;
        WordHtmlText.AppendOpenTag(_flow.Output, "table", css, "table-row", first.IsRightToLeft);
        _flow.Output.Append(body).Append("</table>");
        rows.Clear();
    }

    /// <summary>A nested table, all its rows read: one &lt;table&gt;.</summary>
    private void AppendNestedTable(StringBuilder html, List<ReadRow> rows)
    {
        WordHtmlText.AppendOpenTag(html, "table", "table-layout:fixed;", "nested-table", rows[0].IsRightToLeft);
        WordMergedRows.Grid grid = Lay(rows, out bool hasEdges);
        if (hasEdges && !grid.IsAlike) WordMergedRows.AppendColumns(html, grid);
        AppendRows(html, rows, grid, hasRowAttributes: false);
        html.Append("</table>");
    }

    /// <summary>
    /// The cells of a row by its definition: \clmgf + \clmrg are one cell, \clvmgf begins a cell merged down, \clvmrg goes on in one. None when no cell is merged down and
    /// <paramref name="isAsked"/> is false (nearly every row).
    /// </summary>
    internal static List<WordRowCell> MergedCellsOf(IReadOnlyList<RtfCellDefinition> cells, int rowLeft, bool isAsked)
    {
        var found = new List<WordRowCell>();
        if (!isAsked && !cells.Any(cell => (cell.Merge & RtfCellMerge.VerticalFirst) != 0)) return found;
        for (int i = 0, end; i < cells.Count; i = end)
        {
            end = CellsTogether(cells, i);
            found.Add(new WordRowCell(i, i == 0 ? rowLeft : cells[i - 1].Boundary, cells[end - 1].Boundary, (cells[i].Merge & RtfCellMerge.VerticalFirst) != 0,
                                      (cells[i].Merge & (RtfCellMerge.VerticalContinue | RtfCellMerge.VerticalFirst)) == RtfCellMerge.VerticalContinue, end - i));
        }
        return found;
    }

    /// <summary>The cell after those merged across with cell <paramref name="first"/>.</summary>
    private static int CellsTogether(IReadOnlyList<RtfCellDefinition> cells, int first)
    {
        int end = first + 1;
        while (end < cells.Count && (cells[end].Merge & RtfCellMerge.Continue) != 0 && (cells[end].Merge & RtfCellMerge.First) == 0) end++;
        return end;
    }

    /// <summary>The rows on one set of columns; <paramref name="hasEdges"/> false: a row's definition does not say where its cells stand (or gives one no width), and they are counted off.</summary>
    private static WordMergedRows.Grid Lay(List<ReadRow> rows, out bool hasEdges)
    {
        var placed = rows.Select(row => (IReadOnlyList<WordRowCell>)MergedCellsOf(row.Cells, row.Left, isAsked: true)).ToList();
        hasEdges = placed.Zip(rows, (cells, row) => row.Html.Length <= row.Cells.Length && cells.Count > 0 && cells.All(cell => cell.End - cell.Start > 3)).All(isPlaced => isPlaced);
        return WordMergedRows.Lay(hasEdges ? placed : rows.Select(row => (IReadOnlyList<WordRowCell>)CountedCells(row)).ToList());
    }

    private const int CountedCellWidth = 1000;

    private static List<WordRowCell> CountedCells(ReadRow row)
    {
        List<WordRowCell> cells = MergedCellsOf(row.Cells, row.Left, isAsked: true).Select(cell => cell with { Start = cell.Index * CountedCellWidth, End = (cell.Index + cell.Columns) * CountedCellWidth }).ToList();
        for (int i = row.Cells.Length; i < row.Html.Length; i++) cells.Add(new WordRowCell(i, i * CountedCellWidth, (i + 1) * CountedCellWidth));
        return cells;
    }

    /// <summary>The &lt;tr&gt;s; <paramref name="grid"/> null: one row, which stands alone. Returns the lines over the first and under the last.</summary>
    private WordRowLines AppendRows(StringBuilder html, List<ReadRow> rows, WordMergedRows.Grid? grid, bool hasRowAttributes)
    {
        var lines = new WordRowLines();
        var underMerge = new WordRowsUnderMerge();
        for (int r = 0; r < rows.Count; r++)
        {
            ReadRow row = rows[r];
            int rowOpen = html.Length;
            WordTableRowHeight.AppendRowOpen(html, row.HeightTwips);
            // \trkeep / \trhdr (the paged view's row attributes, PAGINATION-CONTRACT.md §3), right after "<tr"
            if (hasRowAttributes && (row.Pagination & RtfRowPagination.HeaderRow) != 0) html.Insert(rowOpen + 3, " data-header-row");
            if (hasRowAttributes && ((row.Pagination & RtfRowPagination.CantSplit) != 0 || !WordTableRowHeight.MaySplit(row.HeightTwips))) html.Insert(rowOpen + 3, " data-cant-split");
            WordMergedRows.Place[] places = grid?.Rows[r] ?? WordMergedRows.Alone(CountedCells(row));
            underMerge.BeginRow();
            foreach (WordMergedRows.Place place in places) underMerge.Cell(place.Rows);
            AppendRowCells(html, rows, r, places, ref lines);
            underMerge.EndRow(html, rowOpen, hasHeight: row.HeightTwips != 0);
            html.Append("</tr>");
        }
        return lines;
    }

    /// <summary>
    /// The &lt;td&gt;s of row <paramref name="r"/> from its definition: width (\cellx - the previous edge), the text of the cells merged into another dropped, as Word and LibreOffice do,
    /// fill (\clcbpat, \clshdng), \clvertalc / b, and the borders (\clbrdr*, else the row's \trbrdr*; none named = no line, as Word draws it). The line under a cell merged down is its last cell's.
    /// </summary>
    private void AppendRowCells(StringBuilder html, List<ReadRow> rows, int r, WordMergedRows.Place[] places, ref WordRowLines lines)
    {
        ReadRow row = rows[r];
        RtfCellDefinition[] cells = row.Cells;
        foreach (WordMergedRows.Place place in places)
        {
            int i = place.Index;
            RtfCellDefinition cell = i < cells.Length ? cells[i] : default;
            var css = new StringBuilder();
            cell.Margins.Over(row.Margins).AppendCss(css);
            if (i < cells.Length)
            {
                int last = CellsTogether(cells, i) - 1, width = cells[last].Boundary - (i == 0 ? row.Left : cells[i - 1].Boundary);
                if (width > 0) css.Append("width:").Append(WordParagraphFormatting.TwipsToPt(width)).Append("pt;");
                if (CellFillCss(cell) is { } fill) css.Append("background:").Append(fill).Append(';');
                if (cell.VerticalAlignment != 0) css.Append("vertical-align:").Append(cell.VerticalAlignment == 1 ? "middle" : "bottom").Append(';');
                if (DocxTableFormatting.TextDirectionCss(TextDirectionName(cell.TextDirection)) is { } direction) css.Append(direction);
                ReadRow lastRow = rows[place.LastRow];
                RtfCellDefinition lowest = place.LastIndex < lastRow.Cells.Length ? lastRow.Cells[place.LastIndex] : cell;
                if (HasBorders(row) || HasBorders(lastRow))
                {
                    string over = AppendCellBorder(css, "top", cell.Top, row.RowBorders[0], row.RowBorders[4]);
                    string under = AppendCellBorder(css, "bottom", lowest.Bottom, lastRow.RowBorders[2], lastRow.RowBorders[4]);
                    lines.Add(r == 0 ? over : null, place.LastRow == rows.Count - 1 ? under : null);
                    AppendCellBorder(css, "left", cell.Left, i == 0 ? row.RowBorders[1] : row.RowBorders[5], default);
                    AppendCellBorder(css, "right", cells[last].Right, last == cells.Length - 1 ? row.RowBorders[3] : row.RowBorders[5], default);
                }
            }
            WordMergedRows.AppendGaps(html, place);
            html.Append("<td");
            if (place.Columns > 1) html.Append(" colspan=\"").Append(place.Columns.ToString(CultureInfo.InvariantCulture)).Append('"');
            if (place.Rows > 1) html.Append(" rowspan=\"").Append(place.Rows.ToString(CultureInfo.InvariantCulture)).Append('"');
            if (css.Length > 0) html.Append(" style=\"").Append(css).Append('"');
            html.Append('>');
            if (i < row.Html.Length) WordTableRowHeight.AppendCellContent(html, row.Html[i], place.Rows == 1 ? row.HeightTwips : WordMergedRows.HeightOver(rows.Skip(r).Take(place.Rows).Select(one => one.HeightTwips)));
            html.Append("</td>");
        }
    }

    /// <summary>A row that names no border at all has no lines (Word 16: scripts/word-borderless-tables-probe.ps1; LibreOffice the same).</summary>
    private static bool HasBorders(ReadRow row) =>
        row.RowBorders.Any(border => border.Style != RtfBorderStyle.Absent)
        || row.Cells.Any(cell => cell.Top.Style != RtfBorderStyle.Absent || cell.Left.Style != RtfBorderStyle.Absent || cell.Bottom.Style != RtfBorderStyle.Absent || cell.Right.Style != RtfBorderStyle.Absent);

    /// <summary>\cltx* as the .docx ST_TextDirection name LibreOffice maps it to (rtfdispatchflag.cxx:486-500).</summary>
    private static string? TextDirectionName(RtfCellTextDirection direction) => direction switch
    {
        RtfCellTextDirection.TopToBottomRightToLeft => "tbRl",
        RtfCellTextDirection.BottomToTopLeftToRight => "btLr",
        RtfCellTextDirection.LeftToRightTopToBottomVertical => "lrTbV",
        RtfCellTextDirection.TopToBottomRightToLeftVertical => "tbRlV",
        _ => null,
    };

    /// <summary>One side: the cell's own border, else the row's for that side (\trbrdrt / b / l / r, inner \trbrdrh / v), else none.</summary>
    private string AppendCellBorder(StringBuilder css, string side, in RtfBorder own, in RtfBorder row, in RtfBorder inner)
    {
        string value = BorderCss(own) ?? BorderCss(row) ?? BorderCss(inner) ?? "none";
        css.Append("border-").Append(side).Append(':').Append(value).Append(';');
        return value;
    }

    /// <summary>
    /// The cell fill: \clcbpat, darkened by \clshdng (hundredths of a percent of the pattern colour - black, the auto colour - over
    /// the fill; LibreOffice rtfdispatchvalue.cxx:477-540 maps it to w:shd pctN, which Word draws as that mix).
    /// </summary>
    private string? CellFillCss(in RtfCellDefinition cell)
    {
        string? fill = _tables.ColorHex(cell.Shading);
        if (cell.ShadingPercent <= 0) return fill is null ? null : WordHtmlColor.Css(fill);
        int baseColor = fill is { Length: 6 } ? int.Parse(fill, NumberStyles.HexNumber, CultureInfo.InvariantCulture) : 0xFFFFFF;
        double keep = 1 - cell.ShadingPercent / 10000.0;
        int Mix(int shift) => (int)Math.Round(((baseColor >> shift) & 0xFF) * keep);
        return "#" + (Mix(16) << 16 | Mix(8) << 8 | Mix(0)).ToString("X6", CultureInfo.InvariantCulture);
    }

    // ── notes ────────────────────────────────────────────────────────────────────────

    public override void FootnoteStart()
    {
        FlushRun();
        _flow = new Flow();
        // the note's own provisional flag: the block's so far is kept aside and merged back at the note's end
        _blockUsedIncompleteIndex = _fieldContext?.UsedIncompleteIndex == true;
        if (_fieldContext is not null) _fieldContext.UsedIncompleteIndex = false;
    }

    private bool _blockUsedIncompleteIndex;

    public override void FootnoteMark(in RtfGroupState state)
    {
        if (_flow == _bodyFlow) return;                                   // the reference is written where the note group ends
        FlushRun();
        RtfNoteReference? reference = _nextNote < _blockNotes.Length ? _blockNotes[_nextNote] : null;
        _flow.Inline.Append("<span class=\"note-mark\">").Append(WordHtmlText.Encode(reference?.Label ?? "")).Append("</span>");
        _flow.HasInline = true;
    }

    public override void FootnoteEnd(bool isEndnote) => EndNote(isEndnote);

    private void EndNote(bool isEndnote)
    {
        FlushRun();
        if (_flow.HasInline) EmitParagraph(_parser.Current, isSectionEnd: false);
        string body = _flow.Output.ToString();
        _flow = _bodyFlow;
        // provisional when its own fields read the partial index (WordDocumentNoteHtml.IsProvisional); the block's flag includes it
        bool isProvisional = _fieldContext?.UsedIncompleteIndex == true;
        if (_fieldContext is not null) _fieldContext.UsedIncompleteIndex = _blockUsedIncompleteIndex || isProvisional;
        // a note in a result the reader replaces is not a note at all (the index neither numbers nor lists it)
        if (!_parser.IsNoteInFieldInstruction && _fields.IsInReplacedResult) return;
        RtfNoteReference? reference = _nextNote < _blockNotes.Length ? _blockNotes[_nextNote++] : null;
        WordDocumentNoteKind kind = reference?.Kind ?? (isEndnote ? WordDocumentNoteKind.Endnote : WordDocumentNoteKind.Footnote);
        int number = reference?.Number ?? 0;
        string label = reference?.Label ?? "*";
        string kindName = kind == WordDocumentNoteKind.Footnote ? "footnote" : "endnote";
        string mark = "<sup class=\"note-reference\" data-note-kind=\"" + kindName + "\" data-note-number=\""
                      + number.ToString(CultureInfo.InvariantCulture) + "\">" + (number > 0 ? WordHtmlText.Encode(label) : "") + "</sup>";
        // a note inside a field code: its mark goes where the code's placeholder lands in the field's HTML (AppendFieldOutput)
        if (_parser.IsNoteInFieldInstruction) _instructionNoteMarks.Add(mark);
        else
        {
            _flow.Inline.Append(mark);
            _flow.HasInline = true;
        }
        _renderedNotes?.Add(RendersNoteBodies ? new WordDocumentNoteHtml(kind, number, label, WordPictureLines.Mark(body), isProvisional) : new WordDocumentNoteHtml(kind, number, label, ""));
    }
}
