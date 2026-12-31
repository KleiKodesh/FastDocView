using System.Text;
using System.Text.RegularExpressions;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>
/// Run formatting to set on a range of text. Each property left null is not touched. Values set:
/// <list type="bullet">
/// <item><see cref="Bold"/> / <see cref="Italic"/>: <c>w:b</c> + <c>w:bCs</c> / <c>w:i</c> + <c>w:iCs</c> (the complex-script twin too, so
/// Hebrew text shows it: the Cs twin is the complex-script one, LibreOffice maps it to the complex font weight / posture,
/// sw/source/writerfilter/dmapper/DomainMapper.cxx:2268-2274); false writes <c>w:val="0"</c>, which turns off a bold or
/// italic that comes from the style (ECMA-376 Part 1 §17.3.2.1, §17.3.2.16, toggle properties §17.7.3: a value set in
/// direct formatting is used as is; LibreOffice sets the normal weight for val 0, DomainMapper.cxx:2333-2340).</item>
/// <item><see cref="Underline"/>: <c>w:u w:val="single"</c>, false <c>w:val="none"</c> (§17.3.2.40, ST_Underline §17.18.99).</item>
/// <item><see cref="Color"/>: <c>w:color</c>, six hex digits RRGGBB or "auto" (§17.3.2.6, ST_HexColor §17.18.38); "" removes it.</item>
/// <item><see cref="Highlight"/>: <c>w:highlight</c>, one of Word's named colors only (§17.3.2.15, ST_HighlightColor §17.18.40,
/// <see cref="HighlightColors"/>; the list as in LibreOffice sw/source/writerfilter/ooxml/model.xml:10978, which also takes "auto"); "" or
/// "none" removes it.</item>
/// <item><see cref="FontSizeHalfPoints"/>: <c>w:sz</c> + <c>w:szCs</c> in half-points (§17.3.2.38, §17.3.2.39); 0 removes both.
/// Range 2..3277: Word's ST_HpsMeasure ([MS-OI29500] Part 1 §17.18.42). Word sizes a run with <c>w:rtl</c> / <c>w:cs</c> by
/// <c>w:szCs</c> and others by <c>w:sz</c> ([MS-OI29500] §17.3.2.38), so both are written.</item>
/// <item><see cref="UnderlineStyle"/>: <c>w:u</c> with that ST_Underline value (§17.18.99, <see cref="UnderlineStyles"/>; Word's Home >
/// Font underline menu); "none" turns an underline off. Wins over <see cref="Underline"/> when both are set.</item>
/// <item><see cref="Strike"/>: <c>w:strike</c> (§17.3.2.37); on removes <c>w:dstrike</c> (Word's Font dialog: the two exclude each other),
/// false writes <c>w:val="0"</c>.</item>
/// <item><see cref="VertAlign"/>: <c>w:vertAlign</c> "superscript" / "subscript" (§17.3.2.42, ST_VerticalAlignRun §17.18.96);
/// "baseline" removes it (one element: the two exclude each other, as Word's Ctrl+= / Ctrl+Shift+=).</item>
/// <item><see cref="FontName"/>: <c>w:rFonts</c> with ascii, hAnsi, eastAsia and cs all that face (§17.3.2.26; the Cs face draws Hebrew,
/// so all four are set, theme fonts dropped); "" removes it.</item>
/// <item><see cref="GrowSteps"/>: Grow / Shrink Font (Ctrl+Shift+&gt; / &lt;) as LibreOffice's: that many steps of 2 pt (<see cref="GrowHalfPoints"/>) from the
/// size the run shows - of its script, its own or its styles' - written as both <c>w:sz</c> and <c>w:szCs</c> (sw/source/uibase/shells/txtattr.cxx
/// FN_GROW_FONT_SIZE; NOTES.md "Editing: paragraph marks and properties"). One paragraph's XML formatted alone, without a document's styles: the other
/// script's, or <see cref="GrowBaseHalfPoints"/> (the size shown at the selection's start).</item>
/// <item><see cref="ChangeCase"/>: Word's Change Case (Home > Font Aa): the range's characters themselves change ("lower", "upper",
/// "sentence", "title" = Capitalize Each Word, "toggle"), one character for one (lengths and offsets kept); text without case
/// (Hebrew) stays. It depends on the text, so whole paragraphs are not formatted by shape (<see cref="DependsOnText"/>).</item>
/// </list>
/// <item><see cref="Clear"/>: Word's "Clear character formatting" (Ctrl+Space, Selection.Font.Reset): every direct run
/// property is removed first (the fields above, if any, are set after it), the text then looks as its paragraph style and
/// character style say. Kept: the character style (<c>w:rStyle</c>: a style, not direct formatting) and what describes the text
/// rather than its look - language (<c>w:lang</c>, <c>w:noProof</c>), writing direction / complex script (<c>w:rtl</c>, <c>w:cs</c>),
/// <c>w:specVanish</c>, <c>w:oMath</c> and the tracked change (<c>w:rPrChange</c>). As LibreOffice's Clear Direct Formatting,
/// which resets every character attribute but the languages and keeps the writing direction (tdf#40496) and the character
/// style: sw/source/uibase/shells/textsh1.cxx, FN_FORMAT_RESET, aResetableSetRange.</item>
/// </list>
/// Toggling is the caller's choice: it knows what the selection shows and sends true or false.
/// </summary>
public sealed record DocxRunFormat(bool? Bold = null, bool? Italic = null, bool? Underline = null, string? Color = null,
                                   string? Highlight = null, int? FontSizeHalfPoints = null, bool Clear = false)
{
    public string? UnderlineStyle { get; init; }
    public bool? Strike { get; init; }
    public string? VertAlign { get; init; }
    public string? FontName { get; init; }
    public string? ChangeCase { get; init; }
    public int? GrowSteps { get; init; }
    /// <summary>
    /// The two sets of letters a run has apart, as Word keeps them: <see cref="Bold"/>, <see cref="Italic"/>, <see cref="FontSizeHalfPoints"/> and <see cref="FontName"/> are the Latin
    /// letters' alone (<c>w:b</c>, <c>w:i</c>, <c>w:sz</c>, <c>w:rFonts</c> ascii and hAnsi), the four below the right-to-left ones' (<c>w:bCs</c>, <c>w:iCs</c>, <c>w:szCs</c>, <c>w:rFonts</c> cs).
    /// Off: the first four are both sets', the others are not given. A paste's runs alone say it (NOTES.md "A paste keeps both sets of letters").
    /// </summary>
    public bool SetsApart { get; init; }
    public bool? BidiBold { get; init; }
    public bool? BidiItalic { get; init; }
    public int? BidiFontSizeHalfPoints { get; init; }
    public string? BidiFontName { get; init; }
    /// <summary>The size (half-points) <see cref="GrowSteps"/> starts from for a run without its own <c>w:sz</c>.</summary>
    public int GrowBaseHalfPoints { get; init; } = 22;

    /// <summary>Whether the edit reads the text itself (a change of case), not only the runs' markup.</summary>
    public bool DependsOnText => ChangeCase is not null;

    /// <summary>ST_Underline (ECMA-376 Part 1 §17.18.99).</summary>
    public static readonly IReadOnlyList<string> UnderlineStyles =
    [
        "single", "words", "double", "thick", "dotted", "dottedHeavy", "dash", "dashedHeavy", "dashLong", "dashLongHeavy", "dotDash",
        "dashDotHeavy", "dotDotDash", "dashDotDotHeavy", "wave", "wavyHeavy", "wavyDouble", "none",
    ];
    public static readonly IReadOnlyList<string> CaseChanges = ["lower", "upper", "sentence", "title", "toggle"];

    /// <summary>Half-points of one step, the smallest size too, and the largest (LibreOffice, sw/source/uibase/shells/txtattr.cxx: nFontInc 40 twips; nFontMaxSz 19998, which its export writes as 2000).</summary>
    private const int SizeStep = 4, LargestSize = 2000;

    /// <summary><paramref name="halfPoints"/> grown (or shrunk) by <paramref name="steps"/> steps of 2 pt, kept in 2..1000 pt (txtattr.cxx SwTextShell::ExecCharAttrArgs, FN_GROW_FONT_SIZE).</summary>
    public static int GrowHalfPoints(int halfPoints, int steps) => (int)Math.Min(Math.Max(halfPoints + (long)steps * SizeStep, SizeStep), LargestSize);

    /// <summary>The direct run properties <see cref="Clear"/> keeps (see the type's summary).</summary>
    private static readonly HashSet<string> KeptOnClear = new(StringComparer.Ordinal) { "rStyle", "lang", "noProof", "rtl", "cs", "specVanish", "oMath", "rPrChange" };

    /// <summary>Whether <see cref="Clear"/> keeps a run property (its local name; another namespace's: never, e.g. w14 effects).</summary>
    internal static bool KeptByClear(string localName, bool wordNamespace) => wordNamespace && KeptOnClear.Contains(localName);

    /// <summary>ST_HighlightColor (ECMA-376 Part 1 §17.18.40): the only values <c>w:highlight</c> takes.</summary>
    public static readonly IReadOnlyList<string> HighlightColors =
    [
        "black", "blue", "cyan", "green", "magenta", "red", "yellow", "white", "darkBlue", "darkCyan",
        "darkGreen", "darkMagenta", "darkRed", "darkYellow", "darkGray", "lightGray", "none",
    ];

    /// <summary>Throws <see cref="ArgumentException"/> for a value Word's XML does not take, or when nothing is set.</summary>
    public void Validate()
    {
        if (!Clear && Bold is null && Italic is null && Underline is null && Color is null && Highlight is null && FontSizeHalfPoints is null
            && UnderlineStyle is null && Strike is null && VertAlign is null && FontName is null && ChangeCase is null && GrowSteps is null
            && BidiBold is null && BidiItalic is null && BidiFontSizeHalfPoints is null && BidiFontName is null)
            throw new ArgumentException("The format sets nothing.");
        if (!SetsApart && (BidiBold is not null || BidiItalic is not null || BidiFontSizeHalfPoints is not null || BidiFontName is not null))
            throw new ArgumentException("The right-to-left letters' own formatting without the sets apart.");
        if (Color is { Length: > 0 } color && color != "auto" && !Regex.IsMatch(color, @"\A[0-9A-Fa-f]{6}\z"))
            throw new ArgumentException($"Color \"{color}\" is not six hex digits (RRGGBB) or \"auto\".");
        if (Highlight is { Length: > 0 } highlight && !HighlightColors.Contains(highlight))
            throw new ArgumentException($"Highlight \"{highlight}\" is not one of Word's highlight colors ({string.Join(", ", HighlightColors)}).");
        foreach (int? given in new[] { FontSizeHalfPoints, BidiFontSizeHalfPoints })
            if (given is int size && size != 0 && (size < 2 || size > 3277))
                throw new ArgumentException($"Font size {size} half-points is outside Word's 2..3277 ([MS-OI29500] §17.18.42).");
        if (UnderlineStyle is not null && !UnderlineStyles.Contains(UnderlineStyle))
            throw new ArgumentException($"Underline \"{UnderlineStyle}\" is not an ST_Underline value.");
        if (VertAlign is not null && VertAlign is not ("superscript" or "subscript" or "baseline"))
            throw new ArgumentException($"Vertical alignment \"{VertAlign}\" is not superscript, subscript or baseline.");
        if (ChangeCase is not null && !CaseChanges.Contains(ChangeCase))
            throw new ArgumentException($"Change case \"{ChangeCase}\" is not one of {string.Join(", ", CaseChanges)}.");
        foreach (string? given in new[] { FontName, BidiFontName })
            if (given is { Length: > 0 } font && (font.Length > 31 || font.Any(char.IsControl)))
                throw new ArgumentException($"Font name \"{font}\" is not a font name (at most 31 characters, ST_String §17.3.2.26).");
        if (GrowBaseHalfPoints < 2 || GrowBaseHalfPoints > 3277)
            throw new ArgumentException($"Grow base {GrowBaseHalfPoints} half-points is outside 2..3277.");
    }
}

/// <summary>
/// Bold, italic, ... over a range of text in one paragraph: <paramref name="Offset"/> of this paragraph to
/// <paramref name="EndOffset"/> of paragraph <paramref name="EndBlock"/> (offsets in the paragraphs' text, as
/// <see cref="DocxParagraphReplaceText"/>). Runs are split at the range's ends; a table's cell paragraphs are formatted as the
/// body's (an end in a table: an offset in its text); body-level markup between is kept as it is. One change of the body: one undo step, one journal record.
/// </summary>
/// <paramref name="ResetParagraphs"/>: Word's Home > Font "Clear All Formatting" (the eraser, Selection.ClearFormatting): every
/// paragraph all of whose text is in the range is reset as well (<see cref="DocxParagraphFormatter.ResetParagraph"/>: its style stays, no direct
/// paragraph formatting) - with the run formatting, one undo step.
/// <paramref name="ToDocumentEnd"/>: the selection goes on to the document's end (Ctrl+A, Ctrl+Shift+End), its last mark included; a drag to
/// the last text's end has the same place and leaves it.
public sealed record DocxParagraphFormatRange(int Offset, int EndBlock, int EndOffset, DocxRunFormat Format, bool ResetParagraphs = false, bool ToDocumentEnd = false) : DocxParagraphEdit
{
    /// <summary>
    /// At <see cref="Offset"/> stands content without a length in the text (a note's mark, a tracked insertion, a content control): whether the range starts after it.
    /// Null: not told; then such content is left, but at a paragraph's start, where the range takes it.
    /// </summary>
    public bool? StartsPastNested { get; init; }

    /// <summary>The same at <see cref="EndOffset"/>: whether the range takes it. Null: not told; then it is left.</summary>
    public bool? EndsPastNested { get; init; }
}

/// <summary>
/// The paragraph style of this paragraph through paragraph <paramref name="EndBlock"/> (paragraphs only; other blocks kept):
/// <c>w:pStyle</c> (ECMA-376 Part 1 §17.3.1.27). The style is found by its <c>w:name</c> (<paramref name="StyleName"/>, case
/// ignored, e.g. Word's built-in "heading 1"), never by its id: Word identifies its built-in styles by name, and a localized
/// Word gives them other ids (LibreOffice does the same, sw/source/writerfilter/dmapper/StyleSheetTable.cxx:1620-1650,
/// ConvertStyleName: the Word name, not the id, picks the built-in style). The id found is written. The document's default
/// paragraph style, and null, remove <c>w:pStyle</c>; "Normal" when no style has that name too.
/// A name no paragraph style has needs <paramref name="StyleDefinition"/>: a whole <c>w:style</c> element (type paragraph,
/// that name, its namespace declared on it) that the document gets - the renderer knows it at once and the save adds it to
/// the styles part (a notebook made before its template had headings). Its id must be free (refused when any style holds it).
/// </summary>
/// <param name="Offset">Where the range starts in a first block that is a table (its text, <see cref="DocxTableText"/>): the cells'
/// paragraphs from there on; no meaning in a paragraph (a style is the whole paragraph's).</param>
/// <param name="EndOffset">Where it ends in a last block that is a table.</param>
public sealed record DocxParagraphSetStyle(int EndBlock, string? StyleName, string? StyleDefinition = null, int Offset = 0, int EndOffset = int.MaxValue) : DocxParagraphEdit;

/// <summary>What an edit did: <see cref="Changed"/> false when it changed nothing (no undo step, no journal record);
/// <see cref="UnformattedRuns"/>: runs in the range a format edit left as they were (inside content controls, tracked insertions, ...:
/// v1 scope); <see cref="SkippedTables"/>: tables in the range left as they were (text the editor does not model; a list in cells).</summary>
/// <param name="NoteOrdinal">An inserted note: its reference's place among the block's note references (body order), else -1.</param>
public readonly record struct DocxEditOutcome(bool Changed, int UnformattedRuns = 0, int SkippedTables = 0, int Replaced = 0, int NoteOrdinal = -1)
{
    /// <summary>The edit the journal keeps instead of the one applied (a replace: the places it changed, not the search), null: the same.</summary>
    internal DocxParagraphEdit? JournalAs { get; init; }
    /// <summary>The block <see cref="JournalAs"/> starts at, when it is another than the applied edit's.</summary>
    internal int? JournalBlock { get; init; }
    /// <summary>A table edit, or one over selected cells: the block the caret goes to, and the offset in it (the new table's or row's first cell, the text after a deleted table).</summary>
    public int CaretBlock { get; init; }
    public int CaretOffset { get; init; }
    /// <summary>The edit was over selected cells: <see cref="CaretBlock"/> and <see cref="CaretOffset"/> say where the caret goes on.</summary>
    public bool IsOfCells { get; init; }
    /// <summary>After pasted cells were put over selected ones these are selected again: from here to <see cref="CaretOffset"/>; -1: a bare caret.</summary>
    public int SelectedFrom { get; init; } = -1;
    /// <summary>What an edit over cells, over several paragraphs of a cell or of a pasted table did to the text of its table, in order; null: not told here.</summary>
    public DocxCellsTextChange[]? TextChanges { get; init; }
    /// <summary>Pasted cells that had no column to go to: the table is not made wider.</summary>
    public int CellsLeftOut { get; init; }
    /// <summary>Where an undo and a redo of it leave the caret, when the edit made tells more than the edit asked; null: <see cref="DocxStepCarets.Of"/>.</summary>
    internal DocxStepCarets? Carets { get; init; }
    /// <summary>Paragraph properties over a range: it holds a list item (one already at its last level too).</summary>
    public bool HasListItem { get; init; }
    /// <summary>
    /// A replace that kept the block count: the blocks it really changed, as [first, last] pairs in order (adjacent blocks
    /// joined), so a view lays out only those again (LibreOffice: SwTextFrame::InvalidateRange_ marks only the frames of the
    /// changed nodes). Null when unknown, when the count changed, or past <see cref="MaxChangedBlockRanges"/> pairs: the
    /// edit's whole range then. Bounded, never the whole document's data.
    /// </summary>
    public int[]? ChangedBlocks { get; init; }
    /// <summary>
    /// What the edit changed, told exactly as its undo and redo tell it (<see cref="DocxBlocksChange"/>), several changes in the order they were made: the
    /// blocks changed (the ones beside them too when those draw otherwise), and which blocks after them show another number. Empty: nothing.
    /// </summary>
    public DocxBlocksChange[] Told { get => _told ?? []; init => _told = value; }
    private readonly DocxBlocksChange[]? _told;
    /// <summary>The names of the parts of the package a header or footer command changed beside the body, as <see cref="DocxUndoneChange.Parts"/> tells its undo; empty: none.</summary>
    public string[] Parts { get => _parts ?? []; init => _parts = value; }
    private readonly string[]? _parts;
    /// <summary>Replace All of a plain text or an expression: the range replaced holds no match of the find any more, so nobody has to search it again. False: it may
    /// hold some (the new text makes one), or some were left out.</summary>
    public bool HasNoMatchLeft { get; init; }
    /// <summary>Replace: matches left as they were, in content controls whose text is not the user's to change (locked, bound to data, a prompt, a list).</summary>
    public int LeftOutMatches { get; init; }
    /// <summary>Replace All: where the places it was given (<see cref="DocxParagraphReplacePlain.Keep"/>) are now, one inside a match after its new text.</summary>
    public int[]? Kept { get; init; }
    /// <summary>The most [first, last] pairs <see cref="ChangedBlocks"/> carries.</summary>
    public const int MaxChangedBlockRanges = 4096;
}

/// <summary>
/// Run formatting and paragraph styles by splicing a paragraph's XML (bytes the edit does not touch stay as they were).
/// Runs are split at the range's ends, never merged; only the paragraph's own runs, its links' too (see <see cref="DocxRunEditor"/>), are formatted.
/// </summary>
public static class DocxParagraphFormatter
{
    /// <summary>
    /// The order of <c>w:rPr</c>'s children: EG_RPrBase then rPrChange (ECMA-376 Part 1 §17.3.2.28; LibreOffice
    /// sw/source/writerfilter/ooxml/model.xml, define EG_RPrBase, line 13784). New elements go before the first later one
    /// present; elements of other namespaces (w14:*, which EG_RPrBase lists after oMath) count as just before rPrChange.
    /// </summary>
    internal static readonly string[] RunPropertyOrder =
    [
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss",
        "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs",
        "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
        "specVanish", "oMath", "rPrChange",
    ];

    /// <summary>
    /// The paragraph with <paramref name="format"/> set on its text from <paramref name="from"/> to <paramref name="to"/>: one
    /// read of the paragraph, each run spliced once (split at the range's ends, its properties set). A range end inside a
    /// surrogate pair is refused (a pair is never split). A field's code and a tracked deletion in the range get the look too, their
    /// content kept (Word formats a selected field whole: its result made anew has the look of its code).
    /// </summary>
    public static string FormatRange(string paragraphXml, int from, int to, DocxRunFormat format) => FormatRange(paragraphXml, from, to, new RunLooks(format), out _);

    /// <summary>
    /// The look of text put in, over that text alone: a picture, a note's mark or a content control right beside it, with no length in the text, keeps its own. In LibreOffice the attributes are
    /// set from the first new character to the last (DocumentContentOperationsManager.cxx lcl_InsAttr), and those are characters of their own. To int.MaxValue: the paragraph's mark too.
    /// </summary>
    internal static string FormatTyped(string paragraphXml, int from, int to, RunLooks looks) => FormatRange(paragraphXml, from, to, looks, out _, startsPast: true, endsPast: false);

    /// <summary>One format's edits: each run look (w:rPr's inner XML) set once - a document has many runs, few looks.</summary>
    /// <param name="sizesOf">The sizes (half-points: w:sz, w:szCs) a paragraph style and a character style give a run, for <see cref="DocxRunFormat.GrowSteps"/>.</param>
    internal sealed class RunLooks(DocxRunFormat format, Func<string?, string?, (int size, int complexScriptSize)>? sizesOf = null)
    {
        private const int MaxLooks = 4096;
        public readonly DocxRunFormat Format = format;

        /// <summary>The same without the change of case.</summary>
        public RunLooks WithoutCase() => Format.ChangeCase is null ? this : new(Format with { ChangeCase = null }, sizesOf);

        private readonly Dictionary<(string? paragraphStyle, bool isComplex, string prefix, string look), string> _made = [];
        private string? _paragraphStyle;
        /// <summary>Whether the text whose look comes next is of a complex script (Hebrew, Arabic): it shows w:szCs. Only a size step depends on it.</summary>
        public bool IsComplexText;

        /// <summary>The paragraph whose looks come next: only a size step depends on it.</summary>
        public void Begin(string paragraphXml) => _paragraphStyle = sizesOf is null || Format.GrowSteps is null ? null : DocxParagraphStyles.StyleIdOf(paragraphXml);

        /// <summary>A run's properties (inner XML) with the format; null for none left.</summary>
        public string? Properties(string prefix, string look) => WithFormat(look, prefix, Format, IsComplexText,
            sizesOf is null || Format.GrowSteps is null ? null : sizesOf(_paragraphStyle, DocxParagraphStyles.CharacterStyleIdOf(look, prefix)));

        /// <summary>The whole w:rPr for a run whose own is <paramref name="look"/> inside; "" for none.</summary>
        public string Formatted(string prefix, string look)
        {
            if (_made.TryGetValue((_paragraphStyle, IsComplexText, prefix, look), out string? made)) return made;
            made = Properties(prefix, look) is { } properties ? $"<{prefix}rPr>{properties}</{prefix}rPr>" : "";
            if (_made.Count >= MaxLooks) _made.Clear();
            return _made[(_paragraphStyle, IsComplexText, prefix, look)] = made;
        }
    }

    /// <summary>
    /// The same with a format's <paramref name="looks"/> kept over many paragraphs. Runs in tracked changes, content controls and links left whole get it as well, and notes' marks and
    /// pictures in the line: in LibreOffice they are all characters of the paragraph's text, and a range's attributes are set from its first to its last one, whatever else is on
    /// them (sw/source/core/doc/DocumentContentOperationsManager.cxx lcl_InsAttr). <paramref name="unplacedRuns"/>: runs with text left because it is not told on
    /// which side of them the range starts or ends (<see cref="DocxParagraphFormatRange.StartsPastNested"/>).
    /// </summary>
    internal static string FormatRange(string paragraphXml, int from, int to, RunLooks looks, out int unplacedRuns, bool? startsPast = null, bool? endsPast = null)
    {
        string stands = paragraphXml;
        if (DocxNoteFields.TakenFrom(ref stands) is not { } fields) return FormatRangeAsItStands(paragraphXml, from, to, looks, out unplacedRuns, startsPast, endsPast);
        int unplaced = 0;
        string formatted = fields.Edited(paragraphXml, stands, xml => fields.Formatted(xml, from, to, looks, out unplaced, startsPast, endsPast));
        unplacedRuns = unplaced;
        return formatted;
    }

    /// <summary>The same on the paragraph as its runs are: its fields taken out, or one it holds an end of left (its code counts nothing, its result is text).</summary>
    internal static string FormatRangeAsItStands(string paragraphXml, int from, int to, RunLooks looks, out int unplacedRuns, bool? startsPast = null, bool? endsPast = null)
    {
        DocxRunFormat format = looks.Format;
        format.Validate();
        looks.Begin(paragraphXml);
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        List<DocxRunEditor.RunRead> runs = DocxRunEditor.ReadAllRuns(paragraphXml, tags);
        unplacedRuns = 0;
        int total = 0;
        foreach (DocxRunEditor.RunRead read in runs) if (!read.IsNested) total += read.Text.Length;
        bool isWhole = from == 0 && to == int.MaxValue;
        bool withMark = to == int.MaxValue;      // the range goes on past the paragraph: its mark is in it
        if (withMark) to = total;                // to the paragraph's end
        if (from < 0 || to < from || to > total)
            throw new DocxPlaceOutsideParagraphException(nameof(to), $"Range {from}..{to} is outside the paragraph's {total} characters.");
        looks.IsComplexText = false;
        bool startsBefore = !(startsPast ?? from > 0), endsAfter = endsPast ?? withMark;      // of what has no length at the range's ends
        if (from == to && !isWhole && !(startsBefore && endsAfter)) return withMark ? DocxParagraphMark.WithFormat(paragraphXml, tags, looks) : paragraphXml;
        string prefix = tags[0].Prefix;
        // a change of case: the paragraph's text with the range changed (the text before it says where sentences and words start)
        string? cased = format.ChangeCase is null ? null : CasedText(runs, from, to, startsBefore, endsAfter, format.ChangeCase);
        var result = new System.Text.StringBuilder(paragraphXml.Length + 64);
        int copied = 0, position = 0;
        var fields = new Stack<bool>();      // the fields open here: whether their begin is in the range
        bool[]? isComplex = format.GrowSteps is null ? null : AreComplex(paragraphXml, runs);
        // the run's look alone changes: its w:rPr is put in, the rest copied as it is
        void PutLook(DocxRunEditor.RunRead run)
        {
            if (run.PropertiesStart < 0)
            {
                string held = paragraphXml.Substring(run.Start, run.End - run.Start);
                result.Append(paragraphXml, copied, run.Start - copied).Append(DocxRunEditor.SetRunProperties(held, looks.Properties(prefix, RunPropertiesOf(held))));
                copied = run.End;
                return;
            }
            result.Append(paragraphXml, copied, run.PropertiesStart - copied)
                  .Append(looks.Formatted(prefix, paragraphXml.Substring(run.InnerStart, run.InnerEnd - run.InnerStart)));
            copied = run.PropertiesEnd;
        }
        int at = 0, textStart = 0;      // the run's place in the text with the nested runs' in it
        foreach (DocxRunEditor.RunRead read in runs)
        {
            if (isComplex is not null) looks.IsComplexText = isComplex[at++];
            int casedAt = textStart;
            textStart += read.Text.Length;
            if (read.IsNested || read.IsMark)
            {
                if (!IsNestedIn(position, from, to, !startsBefore, endsAfter))
                {
                    if (read.Text.Length > 0 && (startsPast is null && position == from && from > 0 && !withMark || endsPast is null && position == to && from < to)) unplacedRuns++;
                    continue;
                }
                if (read.IsNoteMark)
                {
                    string mark = paragraphXml.Substring(read.Start, read.End - read.Start);
                    result.Append(paragraphXml, copied, read.Start - copied).Append(DocxRunEditor.SetRunProperties(mark, MarkLook(RunPropertiesOf(mark), prefix, looks)));
                    copied = read.End;
                }
                else if (cased is not null && string.CompareOrdinal(cased, casedAt, read.Text, 0, read.Text.Length) != 0)
                {
                    string nested = DocxRunEditor.WithText(paragraphXml.Substring(read.Start, read.End - read.Start), cased.Substring(casedAt, read.Text.Length));
                    result.Append(paragraphXml, copied, read.Start - copied).Append(DocxRunEditor.SetRunProperties(nested, looks.Properties(prefix, RunPropertiesOf(nested))));
                    copied = read.End;
                }
                else if (read.PropertiesStart >= 0) PutLook(read);
                continue;
            }
            (int start, int end, string text) = (read.Start, read.End, read.Text);
            int runFrom = Math.Max(from, position) - position, runTo = Math.Min(to, position + text.Length) - position;
            if (read.Code != DocxRunEditor.RunCode.None)
            {
                bool isInRange = position >= from && (position < to || (to == total && position == to));
                if (read.Code == DocxRunEditor.RunCode.FieldBegin) fields.Push(isInRange);
                // a field's end mark goes with its begin (one begun in a paragraph before: by its own place)
                else if (read.Code == DocxRunEditor.RunCode.FieldEnd && fields.Count > 0) isInRange = fields.Pop() && position <= to;
                if (!isInRange) continue;
                PutLook(read);
                continue;
            }
            position += text.Length;
            // outside the range, or no text; an empty line's run holds the look the text typed there gets (a note's mark or a picture alone in the line keeps its own)
            if (runFrom >= runTo) { if (withMark && total == 0 && DocxParagraphEditor.IsEmptyRun(paragraphXml.Substring(start, end - start))) PutLook(read); continue; }
            bool isRecased = cased is not null && string.CompareOrdinal(cased, casedAt, text, 0, text.Length) != 0;
            if (runFrom == 0 && runTo == text.Length && !isRecased)
            {
                PutLook(read);
                continue;
            }
            string run = paragraphXml.Substring(start, end - start);
            if (isRecased) run = DocxRunEditor.WithText(run, cased!.Substring(casedAt, text.Length));
            string before = "", after = "";
            if (runTo < text.Length) (run, after) = DocxRunEditor.SplitRun(run, runTo, keepsCodes: true);
            if (runFrom > 0) (before, run) = DocxRunEditor.SplitRun(run, runFrom, keepsCodes: true);
            string formatted = DocxRunEditor.SetRunProperties(run, looks.Properties(prefix, RunPropertiesOf(run)));
            result.Append(paragraphXml, copied, start - copied).Append(before).Append(formatted).Append(after);
            copied = end;
        }
        string made = result.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString();
        // the paragraph's properties come before its runs: where they were in the tags read
        return withMark ? DocxParagraphMark.WithFormat(made, tags, looks) : made;
    }

    /// <summary>
    /// A note's mark with the format: how its number stands (raised, by w:vertAlign or its character style) is not the text's. LibreOffice puts the mark's character style over the look of
    /// the text it is in (sw/source/core/text/txtftn.cxx SwFootnoteSave: SetDiffFnt with the anchor's), so neither clearing nor "not raised" lowers it.
    /// </summary>
    private static string? MarkLook(string look, string prefix, RunLooks looks)
    {
        string? made = looks.Properties(prefix, look);
        if (looks.Format.VertAlign is null && !looks.Format.Clear) return made;
        string? raised = null;
        List<DocxEditXmlTag> tags = look.Length == 0 ? [] : DocxEditXmlTags.Read($"<{prefix}rPr>{look}</{prefix}rPr>");
        foreach (int child in tags.Count == 0 ? [] : DocxEditXmlTags.ChildrenOf(tags, 0).ToList())
            if (tags[child].LocalName == "vertAlign") raised = Regex.Match($"<{prefix}rPr>{look}".Substring(tags[child].Start), "val\\s*=\\s*[\"'](\\w+)").Groups[1].Value;
        return WithFormat(made ?? "", prefix, new DocxRunFormat { VertAlign = string.IsNullOrEmpty(raised) ? "baseline" : raised }, false, null);
    }

    /// <summary>The runs' text, the nested ones' too, with the range changed to <paramref name="mode"/>.</summary>
    private static string CasedText(List<DocxRunEditor.RunRead> runs, int from, int to, bool startsBefore, bool endsAfter, string mode)
    {
        int position = 0, at = 0, start = -1, end = -1;
        foreach (DocxRunEditor.RunRead run in runs)
        {
            int length = run.Text.Length;
            if (run.IsNested ? IsNestedIn(position, from, to, !startsBefore, endsAfter) : position < to && position + length > from)
            {
                if (start < 0) start = run.IsNested ? at : at + Math.Max(from - position, 0);
                end = run.IsNested ? at + length : at + Math.Min(to - position, length);
            }
            if (!run.IsNested) position += length;
            at += length;
        }
        string text = string.Concat(runs.Select(run => run.Text));
        return start < 0 ? text : DocxCaseChange.Apply(text, start, end, mode);
    }

    /// <summary>
    /// Whether each run's text is of a complex script: by its first letter; one without letters goes with the text before it (digits do in LibreOffice too:
    /// i18nutil/source/utility/scriptchangescanner.cxx, <see cref="WordTextScript"/>), else with the first after it; a paragraph without letters: by the run's w:rtl or w:cs.
    /// </summary>
    private static bool[] AreComplex(string paragraphXml, List<DocxRunEditor.RunRead> runs)
    {
        var made = new bool[runs.Count];
        bool? before = null;
        for (int i = 0; i < runs.Count; i++)
        {
            if (IsComplex(runs[i].Text) is { } own)
            {
                if (before is null) for (int earlier = 0; earlier < i; earlier++) made[earlier] = own;
                before = own;
            }
            made[i] = before ?? false;
        }
        if (before is null)
            for (int i = 0; i < runs.Count; i++) made[i] = runs[i].PropertiesStart >= 0 && IsMarkedComplex(paragraphXml.Substring(runs[i].InnerStart, runs[i].InnerEnd - runs[i].InnerStart));
        return made;
    }

    /// <summary>Whether a run's properties (inside its w:rPr) say w:rtl or w:cs, neither written off; not those it had before a tracked change (w:rPrChange).</summary>
    private static bool IsMarkedComplex(string properties)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(properties);
        for (int i = 0; i < tags.Count; i = DocxEditXmlTags.CloseOf(tags, i) + 1)
            if (tags[i].LocalName is "rtl" or "cs"
                && (DocxParagraphPropertyXml.Attribute(properties.Substring(tags[i].Start, tags[i].End - tags[i].Start), tags[i].Prefix + "val") is not { } value || DocxOnOff.IsOn(value))) return true;
        return false;
    }

    /// <summary>The script of the text's first letter: whether a complex one; null for a text without letters.</summary>
    internal static bool? IsComplex(string text)
    {
        foreach (char c in text)
            if (WordTextScript.IsComplexScript(c)) return true;
            else if (WordTextScript.IsStrongLeftToRight(c)) return false;
        return null;
    }

    /// <summary>
    /// Runs of the paragraph in the range <paramref name="from"/>..<paramref name="to"/> (from included, to excluded: a nested run at the range's end comes after it) that are not its own
    /// (inside a content control, a tracked insertion, a smart tag, ...): their text is not counted in the
    /// paragraph's offsets - a nested run sits at the offset of the own runs' text before it.
    /// </summary>
    public static int NestedRunCount(string paragraphXml, int from, int to)
    {
        if (DocxNoteFields.TakenFrom(ref paragraphXml) is { } fields) paragraphXml = fields.WithoutHidden(paragraphXml);
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        return tags.Count == 0 || tags[0].Kind == DocxEditXmlTagKind.Empty ? 0 : NestedRunCount(tags, DocxRunEditor.ReadRuns(paragraphXml, tags, keepsCodes: true), from, to);
    }

    private static int NestedRunCount(List<DocxEditXmlTag> tags, List<DocxRunEditor.RunRead> runs, int from, int to)
    {
        string prefix = tags[0].Prefix;
        int count = 0, run = 0, position = 0, direct = 0;
        for (int i = 1; i < tags.Count; i++)
        {
            if (tags[i].LocalName != "r" || tags[i].Prefix != prefix || tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            if (direct < runs.Count && runs[direct].Start == tags[i].Start) { direct++; continue; }      // the paragraph's own run
            while (run < runs.Count && runs[run].End <= tags[i].Start) position += runs[run++].Text.Length;
            if (position >= from && position < to) count++;
        }
        return count;
    }

    /// <summary>Whether nested content (no length) at <paramref name="position"/> is in [<paramref name="from"/>, <paramref name="to"/>), as <see cref="RangeText"/> tells.</summary>
    internal static bool IsNestedIn(int position, int from, int to, bool startsPast, bool endsPast) =>
        (startsPast ? position > from : position >= from) && (endsPast ? position <= to : position < to);

    /// <summary>
    /// The paragraph's text from <paramref name="from"/> to <paramref name="to"/> of its edit offsets (its own runs'
    /// text, its links' too), with the text of nested runs (content control, tracked insertion, ...) in document order: a
    /// nested run sits at a zero-width position p and counts when from &lt;= p &lt; to, as in <see cref="NestedRunCount"/>;
    /// a <paramref name="to"/> at or past the paragraph's end takes what sits at its end too. A text box's paragraphs
    /// (inside a direct run, the drawing's anchor) follow the paragraph's text one per line, as the page copy has them,
    /// when the anchor run starts in the range. <see cref="DocxEditRefusedException"/> for a block that is not a paragraph.
    /// </summary>
    /// <param name="placesBefore">How many of what has a place and no length at <paramref name="from"/> are before the range's start, and so not taken (<see cref="DocxParagraphEdit.PlacesBefore"/>); null: none.</param>
    /// <param name="endPlacesBefore">How many of those at <paramref name="to"/> are before the range's end, and so taken; null: not told, taken at the paragraph's end only.</param>
    public static string RangeText(string paragraphXml, int from, int to, int? placesBefore = null, int? endPlacesBefore = null)
    {
        if (DocxNoteFields.TakenFrom(ref paragraphXml) is { } fields) (paragraphXml, from, to) = fields.WithResults(fields.WithoutHidden(paragraphXml), from, to);
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].LocalName != "p") throw new DocxEditRefusedException("Only paragraphs are edited.");
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return "";
        string prefix = tags[0].Prefix;
        var direct = new HashSet<int>(DocxRunEditor.RunIndexes(paragraphXml, tags));
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        var range = new DocxRangeContent.Taken(paragraphXml, from, to, runs.Sum(r => r.text.Length), placesBefore, endPlacesBefore);
        var text = new StringBuilder();
        var textBoxes = new StringBuilder();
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
            if (direct.Contains(i))
            {
                (int start, int end, string runText) = runs[run++];
                if (range.Takes(position, start)) AppendTextBoxes(paragraphXml, tags, i, close, prefix, textBoxes);
                int clipStart = Math.Min(Math.Max(from - position, 0), runText.Length);
                int clipEnd = Math.Min(Math.Max(to - position, clipStart), runText.Length);
                text.Append(runText, clipStart, clipEnd - clipStart);
                position += runText.Length;
            }
            else if (range.Takes(position, tags[i].Start))
            {
                text.Append(DocxRunEditor.RunText(paragraphXml.Substring(tags[i].Start, tags[close].End - tags[i].Start), keepsCodes: true));
                AppendTextBoxes(paragraphXml, tags, i, close, prefix, textBoxes);      // a text box anchored in a content control
            }
            i = close;      // what is inside a run is its own
        }
        return text.Append(textBoxes).ToString();
    }

    /// <summary>The paragraphs of text boxes inside run tags[open..close] (mc:Fallback copies skipped), each as "\n" + its text.</summary>
    private static void AppendTextBoxes(string xml, List<DocxEditXmlTag> tags, int open, int close, string prefix, StringBuilder into)
    {
        for (int i = open + 1; i < close; i++)
        {
            if (tags[i].LocalName == "Fallback" && tags[i].Kind == DocxEditXmlTagKind.Open) { i = DocxEditXmlTags.CloseOf(tags, i); continue; }
            if (tags[i].LocalName != "p" || tags[i].Prefix != prefix || tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            int end = tags[i].Kind == DocxEditXmlTagKind.Empty ? i : DocxEditXmlTags.CloseOf(tags, i);
            string paragraph = xml.Substring(tags[i].Start, tags[end].End - tags[i].Start);
            string? text = null;
            try { text = RangeText(paragraph, 0, int.MaxValue); }
            catch (DocxEditRefusedException)
            {
                // a field or tracked deletion in the text box's paragraph: its text read plainly
                foreach (string line in PlainParagraphs(paragraph)) into.Append('\n').Append(line);
            }
            if (text != null) into.Append('\n').Append(text);
            i = end;
        }
    }

    /// <summary>
    /// The text of every paragraph in a block's XML (a table's cells, a text box's paragraphs; mc:Fallback copies skipped), in
    /// document order: w:t text (raw tab / newline kept, as <see cref="DocxRunEditor"/> reads it), a tab and a break inside a
    /// run as '\t' and '\n'; field codes and deleted text are not text. Read by tags: no namespace declarations needed, so a
    /// block's bytes as the reader holds them do. Nothing for a block without paragraphs (a body-level bookmark).
    /// </summary>
    public static List<string> PlainParagraphs(string xml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        if (tags.Count == 0) return [];
        string prefix = tags[0].Prefix;     // WordprocessingML's own elements (DrawingML's a:t is not a paragraph's text)
        var paragraphs = new List<StringBuilder>();
        var open = new Stack<StringBuilder>();
        int runDepth = 0;
        for (int i = 0; i < tags.Count; i++)
        {
            DocxEditXmlTag tag = tags[i];
            if (tag.LocalName == "Fallback" && tag.Kind == DocxEditXmlTagKind.Open) { i = DocxEditXmlTags.CloseOf(tags, i); continue; }
            if (tag.Prefix != prefix) continue;
            switch (tag.LocalName)
            {
                case "p":
                    if (tag.Kind == DocxEditXmlTagKind.Close) { if (open.Count > 0) open.Pop(); break; }
                    var paragraph = new StringBuilder();
                    paragraphs.Add(paragraph);
                    if (tag.Kind == DocxEditXmlTagKind.Open) open.Push(paragraph);
                    break;
                case "r":
                    if (tag.Kind == DocxEditXmlTagKind.Open) runDepth++;
                    else if (tag.Kind == DocxEditXmlTagKind.Close && runDepth > 0) runDepth--;
                    break;
                case "t" when tag.Kind == DocxEditXmlTagKind.Open && open.Count > 0 && runDepth > 0:
                {
                    int close = DocxEditXmlTags.CloseOf(tags, i);
                    open.Peek().Append(DocxEditXmlText.Unescape(xml.Substring(tag.End, tags[close].Start - tag.End)));
                    i = close;
                    break;
                }
                case "tab" when tag.Kind == DocxEditXmlTagKind.Empty && open.Count > 0 && runDepth > 0: open.Peek().Append('\t'); break;
                case "br" or "cr" when tag.Kind == DocxEditXmlTagKind.Empty && open.Count > 0 && runDepth > 0: open.Peek().Append('\n'); break;
            }
        }
        return paragraphs.Select(p => p.ToString()).ToList();
    }

    /// <summary>The paragraph with <c>w:pStyle</c> set to <paramref name="styleId"/> (null removes it), first in <c>w:pPr</c>.</summary>
    public static string SetStyle(string paragraphXml, string? styleId)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        return tags.Count == 0 || tags[0].LocalName != "p" ? throw new DocxEditRefusedException("Only paragraphs take a paragraph style.")
            : DocxParagraphPropertyXml.SetChild(paragraphXml, "pStyle", styleId is null ? null : $"<{tags[0].Prefix}pStyle {tags[0].Prefix}val=\"{DocxEditXmlText.EscapeAttribute(styleId)}\"/>");
    }

    /// <summary>The <c>w:pPr</c> children that come before <c>w:numPr</c> (ECMA-376 Part 1 §17.3.1.26, CT_PPrBase order).</summary>
    private static readonly HashSet<string> BeforeNumbering = new(StringComparer.Ordinal) { "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl" };

    /// <summary>
    /// The paragraph made an item of list <paramref name="numId"/> at level <paramref name="level"/> (0-8): its <c>w:numPr</c>
    /// (§17.3.1.19: <c>w:ilvl</c>, <c>w:numId</c>) set in place of one it had, where CT_PPrBase's order puts it.
    /// </summary>
    public static string SetNumbering(string paragraphXml, int numId, int level)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].LocalName != "p" || tags[0].Kind == DocxEditXmlTagKind.Close)
            throw new DocxEditRefusedException("Only paragraphs are list items.");
        string prefix = tags[0].Prefix;
        string Number(int value) => value.ToString(System.Globalization.CultureInfo.InvariantCulture);
        string element = $"<{prefix}numPr><{prefix}ilvl {prefix}val=\"{Number(Math.Min(Math.Max(level, 0), 8))}\"/><{prefix}numId {prefix}val=\"{Number(numId)}\"/></{prefix}numPr>";
        string xml = paragraphXml;
        if (tags[0].Kind == DocxEditXmlTagKind.Empty)
        {
            int slash = xml.LastIndexOf('/', tags[0].End - 1);
            return xml.Substring(0, slash) + $"><{prefix}pPr>{element}</{prefix}pPr></{tags[0].Name}>" + xml.Substring(tags[0].End);
        }
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            DocxEditXmlTag pPr = tags[child];
            if (pPr.LocalName != "pPr" || pPr.Prefix != prefix) continue;
            if (pPr.Kind == DocxEditXmlTagKind.Empty)
                return xml.Substring(0, pPr.Start) + $"<{prefix}pPr>{element}</{prefix}pPr>" + xml.Substring(pPr.End);
            int insertAt = pPr.End;
            foreach (int property in DocxEditXmlTags.ChildrenOf(tags, child))
            {
                DocxEditXmlTag tag = tags[property];
                int end = tags[DocxEditXmlTags.CloseOf(tags, property)].End;
                if (tag.LocalName == "numPr" && tag.Prefix == prefix)
                    return xml.Substring(0, tag.Start) + element + xml.Substring(end);
                if (tag.Prefix == prefix && BeforeNumbering.Contains(tag.LocalName)) insertAt = end;
            }
            return xml.Substring(0, insertAt) + element + xml.Substring(insertAt);
        }
        return xml.Substring(0, tags[0].End) + $"<{prefix}pPr>{element}</{prefix}pPr>" + xml.Substring(tags[0].End);
    }

    /// <summary>The paragraph's own <c>w:numPr</c> (§17.3.1.19) taken away: it is no list item by direct formatting.</summary>
    public static string RemoveNumbering(string paragraphXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        return tags.Count == 0 || tags[0].LocalName != "p" || tags[0].Kind != DocxEditXmlTagKind.Open ? paragraphXml : DocxParagraphPropertyXml.SetChild(paragraphXml, "numPr", null);
    }

    /// <summary>The inner XML of the run's <c>w:rPr</c>, "" when it has none.</summary>
    private static string RunPropertiesOf(string run)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return "";
        foreach (int property in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[property].LocalName != "rPr") continue;
            DocxEditXmlTag open = tags[property];
            return open.Kind == DocxEditXmlTagKind.Empty ? "" : run.Substring(open.End, tags[DocxEditXmlTags.CloseOf(tags, property)].Start - open.End);
        }
        return "";
    }

    /// <summary>The run properties' inner XML with <paramref name="format"/> set; null when nothing is left. <paramref name="styleSizes"/>: what the run's styles give, null for not known.</summary>
    private static string? WithFormat(string properties, string prefix, DocxRunFormat format, bool isComplexText, (int size, int complexScriptSize)? styleSizes)
    {
        string Element(string name, string? value) => value is null ? $"<{prefix}{name}/>" : $"<{prefix}{name} {prefix}val=\"{value}\"/>";
        if (format.Clear) properties = KeepChildren(properties, prefix, "rPr", DocxRunFormat.KeptByClear);
        if (format.SetsApart)
        {
            void One(string name, string? value) => properties = Set(properties, prefix, name, value);
            void Toggle(string name, bool? on) { if (on is bool isOn) One(name, Element(name, isOn ? null : "0")); }
            void Size(string name, int? halfPoints) { if (halfPoints is int given) One(name, given == 0 ? null : Element(name, given.ToString(System.Globalization.CultureInfo.InvariantCulture))); }
            Toggle("b", format.Bold); Toggle("bCs", format.BidiBold); Toggle("i", format.Italic); Toggle("iCs", format.BidiItalic);
            Size("sz", format.FontSizeHalfPoints); Size("szCs", format.BidiFontSizeHalfPoints);
            if (format.FontName is not null || format.BidiFontName is not null)
            {
                // one element for both: the faces of the set that is not given stay
                string own = Regex.Match(properties, $@"<{Regex.Escape(prefix)}rFonts\b([^>]*?)/?>").Groups[1].Value;
                void Face(string? font, string names, params string[] written)
                {
                    if (font is null) return;
                    own = Regex.Replace(own, $@"\s+{Regex.Escape(prefix)}(?:{names})\s*=\s*(?:""[^""]*""|'[^']*')", "");
                    if (font.Length > 0) foreach (string name in written) own += $" {prefix}{name}=\"{DocxEditXmlText.EscapeAttribute(font)}\"";
                }
                Face(format.FontName, "ascii|hAnsi|asciiTheme|hAnsiTheme", "ascii", "hAnsi");
                Face(format.BidiFontName, "cs|cstheme", "cs");
                One("rFonts", own.Trim().Length == 0 ? null : $"<{prefix}rFonts{own.TrimEnd()}/>");
            }
            format = format with { SetsApart = false, Bold = null, Italic = null, FontSizeHalfPoints = null, FontName = null };
        }
        if (format.Bold is bool bold)
            properties = Set(Set(properties, prefix, "b", Element("b", bold ? null : "0")), prefix, "bCs", Element("bCs", bold ? null : "0"));
        if (format.Italic is bool italic)
            properties = Set(Set(properties, prefix, "i", Element("i", italic ? null : "0")), prefix, "iCs", Element("iCs", italic ? null : "0"));
        if (format.Underline is bool underline)
            properties = Set(properties, prefix, "u", Element("u", underline ? "single" : "none"));
        if (format.Color is string color)
            properties = Set(properties, prefix, "color", color.Length == 0 ? null : Element("color", color == "auto" ? color : color.ToUpperInvariant()));
        if (format.Highlight is string highlight)
            properties = Set(properties, prefix, "highlight", highlight is "" or "none" ? null : Element("highlight", highlight));
        if (format.UnderlineStyle is string underlineStyle)
            properties = Set(properties, prefix, "u", Element("u", underlineStyle));
        if (format.Strike is bool strike)
        {
            properties = Set(properties, prefix, "strike", Element("strike", strike ? null : "0"));
            if (strike) properties = Set(properties, prefix, "dstrike", null);
        }
        if (format.VertAlign is string vertAlign)
            properties = Set(properties, prefix, "vertAlign", vertAlign == "baseline" ? null : Element("vertAlign", vertAlign));
        if (format.FontName is string font)
        {
            string face = DocxEditXmlText.EscapeAttribute(font);
            properties = Set(properties, prefix, "rFonts", font.Length == 0 ? null
                : $"<{prefix}rFonts {prefix}ascii=\"{face}\" {prefix}hAnsi=\"{face}\" {prefix}eastAsia=\"{face}\" {prefix}cs=\"{face}\"/>");
        }
        if (format.GrowSteps is int steps && steps != 0)
        {
            // the size the text shows (w:szCs for Hebrew and Arabic, w:sz for the others: §17.3.2.38 / §17.3.2.39), its own or its styles', grown, for every script
            // (txtattr.cxx FN_GROW_FONT_SIZE: GetItemOfScript, then PutItemForScriptType LATIN | ASIAN | COMPLEX); no styles known: the other one
            int? OwnSize(string name)
            {
                Match own = Regex.Match(properties, $@"<{Regex.Escape(prefix)}{name}\s+{Regex.Escape(prefix)}val=""(\d+)""");
                return own.Success && int.TryParse(own.Groups[1].Value, out int value) ? value : null;
            }
            int? latin = OwnSize("sz"), complex = OwnSize("szCs");
            int shown = (isComplexText ? complex ?? styleSizes?.complexScriptSize ?? latin : latin ?? styleSizes?.size ?? complex) ?? format.GrowBaseHalfPoints;
            string grown = DocxRunFormat.GrowHalfPoints(shown, steps).ToString(System.Globalization.CultureInfo.InvariantCulture);
            properties = Set(Set(properties, prefix, "sz", Element("sz", grown)), prefix, "szCs", Element("szCs", grown));
        }
        if (format.FontSizeHalfPoints is int size)
        {
            string value = size.ToString(System.Globalization.CultureInfo.InvariantCulture);
            properties = Set(Set(properties, prefix, "sz", size == 0 ? null : Element("sz", value)), prefix, "szCs", size == 0 ? null : Element("szCs", value));
        }
        return properties.Trim().Length == 0 ? null : properties;
    }

    /// <summary>
    /// <paramref name="properties"/> (the inner XML of a <paramref name="wrapper"/> element) with only the children
    /// <paramref name="keep"/> takes (local name, in WordprocessingML's namespace), in their order and bytes.
    /// </summary>
    private static string KeepChildren(string properties, string prefix, string wrapper, Func<string, bool, bool> keep)
    {
        if (properties.Length == 0) return properties;
        string wrapped = $"<{prefix}{wrapper}>{properties}</{prefix}{wrapper}>";
        int shift = prefix.Length + wrapper.Length + 2;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(wrapped);
        var kept = new StringBuilder(properties.Length);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            DocxEditXmlTag tag = tags[child];
            if (!keep(tag.LocalName, tag.Prefix == prefix)) continue;
            int start = tag.Start - shift, end = tags[DocxEditXmlTags.CloseOf(tags, child)].End - shift;
            kept.Append(properties, start, end - start);
        }
        return kept.ToString();
    }

    /// <summary>
    /// The direct paragraph properties "Clear All Formatting" keeps: the paragraph's style (<c>w:pStyle</c>), list (<c>w:numPr</c>), writing direction
    /// (<c>w:bidi</c>, <c>w:textDirection</c>), its section (<c>w:sectPr</c>: a section break, structure), frame and table-style
    /// conditional markers (<c>w:framePr</c>, <c>w:cnfStyle</c>, <c>w:divId</c>) and the tracked change (<c>w:pPrChange</c>).
    /// As LibreOffice's Clear Direct Formatting (sw/source/uibase/shells/textsh1.cxx, FN_FORMAT_RESET): RES_FRAMEDIR (writing
    /// direction) excluded from the reset (tdf#40496); the list and a page break before it that is on are kept in sw/source/core/doc/docfmt.cxx lcl_RstAttr;
    /// the style is no attribute of the paragraph there. (Word's own takes the style away.)
    /// </summary>
    private static readonly HashSet<string> ParagraphPropertiesKept = new(StringComparer.Ordinal)
        { "pStyle", "numPr", "bidi", "textDirection", "sectPr", "framePr", "cnfStyle", "divId", "pPrChange" };

    /// <summary>
    /// Whether clearing all formatting over this range takes the paragraph's own properties too: over all of its text or at a caret; one of which only a part is
    /// selected keeps them, the first and last of several too (LibreOffice: sw/source/core/doc/docfmt.cxx SwDoc::ResetAttrs, the nodes lcl_RstAttr goes over).
    /// </summary>
    internal static bool IsResetBy(string paragraphXml, int from, int to)
    {
        if (from == to || (from == 0 && to == int.MaxValue)) return true;
        if (from != 0) return false;
        DocxNoteFields.TakenFrom(ref paragraphXml);
        return to >= DocxRunEditor.ReadRuns(paragraphXml, DocxEditXmlTags.Read(paragraphXml), keepsCodes: true).Sum(run => run.Text.Length);
    }

    /// <summary>
    /// "Clear All Formatting" on a paragraph: every direct paragraph property
    /// removed but <see cref="ParagraphPropertiesKept"/>, and the paragraph mark's run properties (<c>w:pPr/w:rPr</c>) cleared as
    /// <see cref="DocxRunFormat.Clear"/> clears a run. The runs' own properties are not touched (the range's format does that).
    /// </summary>
    public static string ResetParagraph(string paragraphXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].LocalName != "p" || tags[0].Kind == DocxEditXmlTagKind.Close)
            throw new DocxEditRefusedException("Only paragraphs are reset.");
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return paragraphXml;
        string prefix = tags[0].Prefix;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            DocxEditXmlTag pPr = tags[child];
            if (pPr.LocalName != "pPr" || pPr.Prefix != prefix) continue;
            if (pPr.Kind == DocxEditXmlTagKind.Empty) return paragraphXml;
            int close = DocxEditXmlTags.CloseOf(tags, child);
            var kept = new StringBuilder();
            foreach (int property in DocxEditXmlTags.ChildrenOf(tags, child))
            {
                DocxEditXmlTag tag = tags[property];
                int end = tags[DocxEditXmlTags.CloseOf(tags, property)].End;
                if (tag.Prefix == prefix && tag.LocalName == "rPr")
                {
                    string inner = tag.Kind == DocxEditXmlTagKind.Empty ? "" : paragraphXml.Substring(tag.End, tags[DocxEditXmlTags.CloseOf(tags, property)].Start - tag.End);
                    // the mark's tracked insertion / deletion / move (CT_ParaRPr) is a revision, not formatting: kept
                    string cleared = KeepChildren(inner, prefix, "rPr", (name, word) => DocxRunFormat.KeptByClear(name, word)
                                                  || (word && name is "ins" or "del" or "moveFrom" or "moveTo"));
                    if (cleared.Length > 0) kept.Append($"<{prefix}rPr>").Append(cleared).Append($"</{prefix}rPr>");
                }
                else if (tag.Prefix == prefix && (ParagraphPropertiesKept.Contains(tag.LocalName) || (tag.LocalName == "pageBreakBefore" && DocxStylePut.IsOn(paragraphXml, tags, property))))
                    kept.Append(paragraphXml, tag.Start, end - tag.Start);
            }
            string replacement = kept.Length == 0 ? "" : $"<{prefix}pPr>{kept}</{prefix}pPr>";
            return paragraphXml.Substring(0, pPr.Start) + replacement + paragraphXml.Substring(tags[close].End);
        }
        return paragraphXml;
    }

    /// <summary>
    /// <paramref name="properties"/> (rPr's inner XML) with its <paramref name="localName"/> element replaced by
    /// <paramref name="element"/> (null removes it); a new one goes in its place in <see cref="RunPropertyOrder"/>.
    /// </summary>
    internal static string Set(string properties, string prefix, string localName, string? element)
    {
        // wrapped so the reader sees one element with the properties as children
        string wrapped = $"<{prefix}rPr>{properties}</{prefix}rPr>";
        int shift = prefix.Length + 5;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(wrapped);
        int rank = Array.IndexOf(RunPropertyOrder, localName);
        int insertAt = properties.Length;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            DocxEditXmlTag tag = tags[child];
            int start = tag.Start - shift, end = tags[DocxEditXmlTags.CloseOf(tags, child)].End - shift;
            if (tag.LocalName == localName && tag.Prefix == prefix)
            {
                string held = properties.Substring(start, end - start);
                // the same already, only written with a space before its end (as .NET's XML writer does): its bytes stay
                return element is not null && held.EndsWith(" />", StringComparison.Ordinal) && held.Substring(0, held.Length - 3) + "/>" == element ? properties
                    : properties.Substring(0, start) + element + properties.Substring(end);
            }
            int childRank = tag.Prefix == prefix ? Array.IndexOf(RunPropertyOrder, tag.LocalName) : RunPropertyOrder.Length - 1;
            if (childRank > rank && insertAt == properties.Length) insertAt = start;
        }
        return element is null ? properties : properties.Substring(0, insertAt) + element + properties.Substring(insertAt);
    }
}
