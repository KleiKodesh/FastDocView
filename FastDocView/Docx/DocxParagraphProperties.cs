using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FastDocView.DocxHtml;

namespace FastDocView.Docx;

/// <summary>
/// Word's Home > Paragraph group and Paragraph dialog as direct paragraph properties (<c>w:pPr</c>, ECMA-376 Part 1 §17.3.1):
/// every field left null is not touched. Twips throughout (1/20 pt).
/// <list type="bullet">
/// <item><see cref="Alignment"/>: <c>w:jc</c> ST_Jc "left" / "center" / "right" / "both" ("" removes it). Logical, as the renderer
/// reads it (DocxStyleCascade.ApplyParagraphProperties: left = start, right = end, so a bidi paragraph's "left" is drawn on the right);
/// the page turns Word's visual buttons (Align Left / Right) into the logical value from the paragraph's direction.</item>
/// <item><see cref="RightToLeft"/>: <c>w:bidi</c> (§17.3.1.6).</item>
/// <item><see cref="IndentStart"/>, <see cref="IndentEnd"/>, <see cref="FirstLine"/> (negative = hanging): <c>w:ind</c> (§17.3.1.12),
/// written as w:left / w:right / w:firstLine / w:hanging (transitional names); character units that would win over them go (<see cref="DocxParagraphIndents"/>).</item>
/// <item><see cref="IndentSteps"/>: Increase (+) / Decrease (-) Indent, by the caret's paragraph (<see cref="CaretAtStart"/>) as LibreOffice
/// (sw/source/uibase/shells/textsh1.cxx SID_INC_INDENT): a list item there, and the range's list items change level, nothing else of them (docnum.cxx
/// SwDoc::NumUpDown: none does when one of them is at the last level that way); else every paragraph's start indent moves by itself, an item's too
/// (<see cref="DocxParagraphIndents.Moved"/>). With <see cref="ListItemsOnly"/> (Tab / Shift+Tab over a selection) always the levels.</item>
/// <item><see cref="SpaceBefore"/>, <see cref="SpaceAfter"/>, <see cref="Line"/> + <see cref="LineRule"/> ("auto" 240ths of a line,
/// "exact", "atLeast"): <c>w:spacing</c> (§17.3.1.33).</item>
/// <item><see cref="Shading"/>: <c>w:shd</c> clear with fill RRGGBB (§17.3.1.31); "" removes it.</item>
/// <item><see cref="Borders"/>: <c>w:pBdr</c> (§17.3.1.24): "none", or comma-separated sides (top, bottom, left, right, between) each with "+" (single 1/2 pt
/// line), "+:style:size:space:color" (<see cref="BorderStyles"/>, eighths of a point, points from the text, RRGGBB or auto; each left empty: as the side has it,
/// with the rest of its line, w:shadow and the like, kept) or "-" (removed). A line the styles
/// give is taken away by a side of w:val="none", one equal to theirs is not written (LibreOffice docxattributeoutput.cxx impl_borderLine).</item>
/// <item><see cref="Tabs"/>: <c>w:tabs</c> (§17.3.1.38): every tab stop the paragraph is to have, "position:alignment:leader" comma-separated, "" none. Only what differs
/// from the styles is written, one of theirs that is to go as w:val="clear" (docxattributeoutput.cxx DocxAttributeOutput::ParaTabStop).</item>
/// <item><see cref="Switches"/>: the on / off properties of Word's Line and Page Breaks tab and "Don't add space between paragraphs of the same
/// style", comma-separated, each with "+" or "-" (<see cref="SwitchNames"/>). One the styles already give is taken off the paragraph, another
/// is written (off as w:val="0"), as Word writes them; LibreOffice writes each item set (docxattributeoutput.cxx FormatKeep, ParaWidows).</item>
/// <item><see cref="OutlineLevel"/>: <c>w:outlineLvl</c> (§17.3.1.20) 0 to 8, 9 = body text; a paragraph whose style numbers the chapters keeps the style's (<see cref="DocxNumberingDefinitions.ChapterList"/>).</item>
/// <item><see cref="List"/>: <c>w:numPr</c> (§17.3.1.19): "none", "bullet:&lt;char&gt;", "number:&lt;ST_NumberFormat&gt;:&lt;lvlText&gt;" ("continue:" before it: joins the number list above)
/// or "multilevel:&lt;scheme&gt;" (<see cref="DocxParagraphLists"/>); on a numbered item "restart", "restart=N" or "previous" (<see cref="DocxParagraphLists.Renumbering"/>).</item>
/// </list>
/// </summary>
public sealed record DocxParagraphFormat
{
    public string? Alignment { get; init; }
    public bool? RightToLeft { get; init; }
    public int? IndentStart { get; init; }
    public int? IndentEnd { get; init; }
    public int? FirstLine { get; init; }
    public int IndentSteps { get; init; }
    /// <summary><see cref="IndentSteps"/> for the range's list items alone: plain paragraphs and tables stay as they are.</summary>
    public bool ListItemsOnly { get; init; }
    /// <summary>The caret is at the range's start (selected backward), else at its end: its paragraph decides what <see cref="IndentSteps"/> and <see cref="List"/> do.</summary>
    public bool CaretAtStart { get; init; }
    public int? SpaceBefore { get; init; }
    public int? SpaceAfter { get; init; }
    public int? Line { get; init; }
    public string? LineRule { get; init; }
    public string? Shading { get; init; }
    public string? Borders { get; init; }
    public string? List { get; init; }
    public string? Switches { get; init; }
    public int? OutlineLevel { get; init; }
    public string? Tabs { get; init; }
    /// <summary>This many characters at the start of the first paragraph's text deleted in the same edit (a list marker typed as text: "1. ").</summary>
    public int DeleteTextStart { get; init; }

    /// <summary>What <see cref="Switches"/> can name: the elements of w:pPr (§17.3.1.15, .14, .23, .44, .35, .34, .9).</summary>
    public static readonly string[] SwitchNames = ["keepNext", "keepLines", "pageBreakBefore", "widowControl", "suppressLineNumbers", "suppressAutoHyphens", "contextualSpacing"];

    /// <summary>The lines a side can have (§17.18.2 ST_Border): those LibreOffice's Borders page offers (border.cxx FillLineListBox_Impl) and Word's thick, triple and waves.</summary>
    public static readonly string[] BorderStyles =
    [
        "single", "dotted", "dashed", "dashSmallGap", "dotDash", "dotDotDash", "double", "triple", "thick", "wave", "doubleWave", "thinThickSmallGap", "thinThickMediumGap",
        "thinThickLargeGap", "thickThinSmallGap", "thickThinMediumGap", "thickThinLargeGap", "threeDEmboss", "threeDEngrave", "outset", "inset",
    ];

    private static readonly string[] Sides = ["top", "bottom", "left", "right", "between"];

    /// <summary>Refuses a value Word's schema does not have (nothing changes then).</summary>
    public void Validate()
    {
        if (Alignment is not (null or "" or "left" or "center" or "right" or "both")) throw new ArgumentException($"Alignment \"{Alignment}\" is not left, center, right or both.");
        if (LineRule is not (null or "auto" or "exact" or "atLeast")) throw new ArgumentException($"Line rule \"{LineRule}\" is not auto, exact or atLeast.");
        if (Line is <= 0) throw new ArgumentException("Line spacing must be positive.");
        if (SpaceBefore is < 0 || SpaceAfter is < 0) throw new ArgumentException("Paragraph spacing cannot be negative.");
        if (IndentSteps is < -9 or > 9) throw new ArgumentException("Indent steps out of range.");
        if (DeleteTextStart is < 0 or > 16) throw new ArgumentException("A typed list marker is at most 16 characters.");
        if (Shading is { Length: > 0 } fill && !Regex.IsMatch(fill, "^[0-9A-Fa-f]{6}$")) throw new ArgumentException($"Shading \"{fill}\" is not RRGGBB.");
        if (Borders is { } borders && borders != "none")
            foreach (string side in borders.Split(','))
            {
                Match match = Regex.Match(side, "^([a-z]+)(?:-|\\+(?::([A-Za-z]*):([0-9]{0,2}):([0-9]{0,2}):(?:auto|[0-9A-Fa-f]{6})?)?)$");
                if (!match.Success || Array.IndexOf(Sides, match.Groups[1].Value) < 0) throw new ArgumentException($"Border \"{side}\" is not a side with +, a line or -.");
                static int? Given(Group value) => value.Length == 0 ? null : int.Parse(value.Value, CultureInfo.InvariantCulture);
                if (match.Groups[2].Length > 0 && Array.IndexOf(BorderStyles, match.Groups[2].Value) < 0 || Given(match.Groups[3]) is < 2 or > 96 || Given(match.Groups[4]) > 31)
                    throw new ArgumentException($"Border \"{side}\" is not a line Word has.");
            }
        if (Tabs is { } tabs) DocxTabStops.Parse(tabs);
        if (Switches is { } switches)
        {
            string[] set = switches.Split(',');
            foreach (string one in set)
                if (one.Length < 2 || one[one.Length - 1] is not ('+' or '-') || Array.IndexOf(SwitchNames, one.Substring(0, one.Length - 1)) < 0)
                    throw new ArgumentException($"\"{one}\" is not a paragraph switch with + or -.");
            if (set.Select(one => one.Substring(0, one.Length - 1)).Distinct().Count() != set.Length) throw new ArgumentException($"A paragraph switch is named twice in \"{switches}\".");
        }
        if (OutlineLevel is < 0 or > 9) throw new ArgumentException("An outline level is 0 to 9.");
        if (List is not { } list || list == "none") return;
        if (DocxParagraphLists.Renumbering(list) is null) DocxParagraphLists.Levels(list);
        else if (this != new DocxParagraphFormat { List = list, CaretAtStart = CaretAtStart }) throw new ArgumentException("A list is numbered anew in an edit of its own.");
    }

    /// <summary>One line, for the edit journal (key=value;..., values escaped).</summary>
    public string Encode()
    {
        var text = new StringBuilder();
        void Add(string key, string? value) { if (value is not null) text.Append(key).Append('=').Append(Uri.EscapeDataString(value)).Append(';'); }
        string? Number(int? value) => value?.ToString(CultureInfo.InvariantCulture);
        Add("jc", Alignment); Add("bidi", RightToLeft is { } rtl ? (rtl ? "1" : "0") : null);
        Add("start", Number(IndentStart)); Add("end", Number(IndentEnd)); Add("first", Number(FirstLine));
        Add("steps", IndentSteps == 0 ? null : Number(IndentSteps));
        Add("items", ListItemsOnly ? "1" : null); Add("caret", CaretAtStart ? "1" : null);
        Add("before", Number(SpaceBefore)); Add("after", Number(SpaceAfter)); Add("line", Number(Line)); Add("rule", LineRule);
        Add("shd", Shading); Add("bdr", Borders); Add("list", List); Add("set", Switches); Add("outline", Number(OutlineLevel)); Add("tabs", Tabs);
        Add("cut", DeleteTextStart == 0 ? null : Number(DeleteTextStart));
        return text.ToString();
    }

    public static DocxParagraphFormat Decode(string text)
    {
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (string pair in text.Split([';'], StringSplitOptions.RemoveEmptyEntries))
        {
            int equals = pair.IndexOf('=');
            if (equals <= 0) throw new InvalidDataException("Bad paragraph format record.");
            values[pair.Substring(0, equals)] = Uri.UnescapeDataString(pair.Substring(equals + 1));
        }
        string? S(string key) => values.TryGetValue(key, out string? value) ? value : null;
        int? N(string key) => S(key) is { } value ? int.Parse(value, CultureInfo.InvariantCulture) : null;
        return new DocxParagraphFormat
        {
            Alignment = S("jc"), RightToLeft = S("bidi") is { } bidi ? bidi == "1" : null,
            IndentStart = N("start"), IndentEnd = N("end"), FirstLine = N("first"), IndentSteps = N("steps") ?? 0, ListItemsOnly = S("items") == "1", CaretAtStart = S("caret") == "1",
            SpaceBefore = N("before"), SpaceAfter = N("after"), Line = N("line"), LineRule = S("rule"),
            Shading = S("shd"), Borders = S("bdr"), List = S("list"), Switches = S("set"), OutlineLevel = N("outline"), Tabs = S("tabs"), DeleteTextStart = N("cut") ?? 0,
        };
    }
}

/// <summary>Paragraph properties (<see cref="DocxParagraphFormat"/>) on this paragraph through <paramref name="EndBlock"/>; one undo step.</summary>
/// <param name="Offset">As <see cref="DocxParagraphSetStyle"/>: where the range starts in a first block that is a table.</param>
/// <param name="EndOffset">Where it ends in a last block that is a table.</param>
public sealed record DocxParagraphSetFormat(int EndBlock, DocxParagraphFormat Format, int Offset = 0, int EndOffset = int.MaxValue) : DocxParagraphEdit;

/// <summary>
/// Word's Home > Paragraph > Sort (Sort Text, paragraphs, type Text): the paragraphs of this one through <paramref name="EndBlock"/>
/// put in order of their text (stable; empty paragraphs first ascending, as Word); one undo step. Only paragraphs: a table or a
/// section break in the range refuses it.
/// </summary>
public sealed record DocxParagraphSort(int EndBlock, bool Descending = false) : DocxParagraphEdit;

/// <summary>A paragraph's resolved look (style + direct properties) for the ribbon's state and the Paragraph dialog.</summary>
public sealed record DocxParagraphLooks(
    string Alignment, bool RightToLeft, int IndentStart, int IndentEnd, int FirstLine, int SpaceBefore, int SpaceAfter,
    int Line, string LineRule, string? Shading, string[] Borders, string? ListKind, string? ListFormat, string? ListText, int ListLevel,
    string? StyleId = null)
{
    /// <summary>The <see cref="DocxParagraphFormat.SwitchNames"/> that are on.</summary>
    public string[] Switches { get; init; } = [];
    /// <summary>0 to 8, 9 = body text.</summary>
    public int OutlineLevel { get; init; } = 9;
    /// <summary>The style numbers the chapters: its outline level is the style's own (<see cref="DocxNumberingDefinitions.ChapterList"/>).</summary>
    public bool IsHeadingStyle { get; init; }
    /// <summary>
    /// Tab at the item's start types a tab: its level and the next have no number and one indent, so a level down would show nothing
    /// (LibreOffice sw/source/core/doc/number.cxx sw::NumDownChangesIndent, asked by edtwin.cxx KEY_TAB).
    /// </summary>
    public bool TabTypesTab { get; init; }
    /// <summary>The tab stops in effect, as <see cref="DocxParagraphFormat.Tabs"/> names them.</summary>
    public string[] TabStops { get; init; } = [];
    /// <summary>The document's default tab distance (settings.xml w:defaultTabStop), twips.</summary>
    public int DefaultTabStop { get; init; } = 720;
    /// <summary>The sides with a line: "side:style:size:space:color", as <see cref="DocxParagraphFormat.Borders"/> names them.</summary>
    public string[] BorderLines { get; init; } = [];
}

/// <summary>A paragraph's tab stops: position in twips from the leading edge, with alignment and leader (§17.3.1.37, §17.18.84, §17.18.86).</summary>
internal static class DocxTabStops
{
    /// <summary>More w:tab elements than this and Word reports the file as damaged (LibreOffice docxattributeoutput.cxx ParaTabStop).</summary>
    private const int Most = 64;
    private static readonly string[] Alignments = ["left", "center", "right", "decimal", "bar", "num"];
    private static readonly string[] Leaders = ["none", "dot", "hyphen", "underscore", "heavy", "middleDot"];

    public static SortedDictionary<int, (string Alignment, string Leader)> Parse(string spec)
    {
        var stops = new SortedDictionary<int, (string, string)>();
        foreach (string one in spec.Split([','], StringSplitOptions.RemoveEmptyEntries))
        {
            string[] parts = one.Split(':');
            if (parts.Length != 3 || !int.TryParse(parts[0], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int position) || position is < -31680 or > 31680
                || Array.IndexOf(Alignments, parts[1]) < 0 || Array.IndexOf(Leaders, parts[2]) < 0 || stops.ContainsKey(position)) throw new ArgumentException($"\"{one}\" is not a tab stop.");
            stops[position] = (parts[1], parts[2]);
        }
        if (stops.Count > Most) throw new ArgumentException($"A paragraph has at most {Most} tab stops.");
        return stops;
    }

    /// <summary>Puts one layer's w:tabs over those before it: a stop at the same place is replaced, "clear" takes it away.</summary>
    public static void Add(SortedDictionary<int, (string Alignment, string Leader)> stops, System.Xml.Linq.XElement tabs)
    {
        foreach (System.Xml.Linq.XElement tab in tabs.Elements(DocxStyleCascade.W + "tab"))
        {
            if (!int.TryParse((string?)tab.Attribute(DocxStyleCascade.W + "pos"), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int position)) continue;
            string alignment = (string?)tab.Attribute(DocxStyleCascade.W + "val") ?? "left";
            if (alignment == "clear") stops.Remove(position);
            else stops[position] = (alignment == "start" ? "left" : alignment == "end" ? "right" : alignment, (string?)tab.Attribute(DocxStyleCascade.W + "leader") ?? "none");
        }
    }

    public static string[] Texts(SortedDictionary<int, (string Alignment, string Leader)> stops) =>
        stops.Select(stop => $"{stop.Key.ToString(CultureInfo.InvariantCulture)}:{stop.Value.Alignment}:{stop.Value.Leader}").ToArray();

    /// <summary>
    /// The paragraph's own w:tabs for it to have the stops of <paramref name="spec"/>, null when its styles give just those. What a table style
    /// may give is cleared or written in any case. The clears come first when there are more than Word takes, as in LibreOffice's ParaTabStop.
    /// </summary>
    public static string? Element(string prefix, string spec, DocxInheritedProperty inherited)
    {
        SortedDictionary<int, (string Alignment, string Leader)> wanted = Parse(spec), sure = new(), all = new();
        foreach (System.Xml.Linq.XElement tabs in inherited.Unsure) Add(all, new System.Xml.Linq.XElement(tabs.Name, tabs.Elements().Where(tab => (string?)tab.Attribute(DocxStyleCascade.W + "val") != "clear")));
        foreach (System.Xml.Linq.XElement tabs in inherited.Sure) { Add(sure, tabs); Add(all, tabs); }
        string At(int position) => $"{prefix}pos=\"{position.ToString(CultureInfo.InvariantCulture)}\"";
        var written = all.Keys.Where(position => !wanted.ContainsKey(position)).Select(position => (Position: position, Xml: $"<{prefix}tab {prefix}val=\"clear\" {At(position)}/>"))
            .Concat(wanted.Where(stop => !(sure.TryGetValue(stop.Key, out var held) && held == stop.Value)).Select(stop => (Position: stop.Key,
                Xml: $"<{prefix}tab {prefix}val=\"{stop.Value.Alignment}\"{(stop.Value.Leader == "none" ? "" : $" {prefix}leader=\"{stop.Value.Leader}\"")} {At(stop.Key)}/>")))
            .Take(Most).OrderBy(tab => tab.Position).ToList();
        return written.Count == 0 ? null : $"<{prefix}tabs>{string.Concat(written.Select(tab => tab.Xml))}</{prefix}tabs>";
    }
}

/// <summary>
/// One w:pPr child in the layers under a paragraph, lowest first. Unsure: document defaults and every part of a cell's table style when that style has it
/// (which parts apply is not asked); Sure: what goes over them.
/// </summary>
internal sealed record DocxInheritedProperty(IReadOnlyList<System.Xml.Linq.XElement> Unsure, IReadOnlyList<System.Xml.Linq.XElement> Sure);

/// <summary>
/// A Quick Style of Home > Styles' gallery: a paragraph style marked primary (w:qFormat, ECMA-376 Part 1 17.7.4.14) and not hidden
/// (w:hidden 17.7.4.4, w:semiHidden 17.7.4.16), with its look resolved through its chain (size in half-points, 0 = default; color
/// RRGGBB or null; font or null). IsCustom: the user's own (w:customStyle), renamed and deleted freely. UiPriority: w:uiPriority (17.7.4.19), int.MaxValue when absent (sorted last).
/// </summary>
public sealed record DocxQuickStyle(string Id, string Name, bool IsDefault, int UiPriority, int SizeHalfPoints, bool Bold, bool Italic,
    bool Underline, bool AllCaps, string? Color, string? FontName, bool IsCustom = false);

/// <summary>The list definitions the Bullets / Numbering / Multilevel List libraries make (nine levels each).</summary>
public static class DocxParagraphLists
{
    /// <summary>
    /// Before a bullet or number spec: the Bullets / Numbering button (LibreOffice sw/source/uibase/wrtsh/wrtsh1.cxx SwWrtShell::NumOrBulletOn): it
    /// joins the list of that kind just above the caret's paragraph whatever its format, else starts a new one moved to where the text began,
    /// and the paragraphs' own indents go. A library pick has no prefix, leaves the indents and joins only a list of its own format.
    /// </summary>
    internal const string ContinuePrefix = "continue:";

    /// <summary>
    /// "restart" (at the level's own start), "restart=N" (Set Numbering Value: N, 0 to 32767), on the caret's paragraph, and "previous" (Continue
    /// Previous List) on every paragraph of the range; null for any other spec. StartAt null: the level's own.
    /// </summary>
    internal static (bool Continues, int? StartAt)? Renumbering(string spec)
    {
        if (spec == "previous") return (true, null);
        Match match = Regex.Match(spec, "^restart(?:=([0-9]{1,5}))?$");
        if (!match.Success) return null;
        if (!match.Groups[1].Success) return (false, null);
        int start = int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);
        return start <= short.MaxValue ? (false, start) : throw new ArgumentException($"A list starts at 0 to {short.MaxValue}, not {start}.");
    }

    /// <summary>
    /// "new:" or "new=N:" before a number spec: a list of its own counting from N (1), whatever is above - a marker typed as text
    /// ("3. "): the list shows the number typed. LibreOffice does the same (sw/source/core/edit/autofmt.cxx SwAutoFormat::BuildEnum:
    /// SetStart from the typed digits, SetNumRuleMode::CreateNewList). Returns the spec without it and the start, null when absent.
    /// </summary>
    internal static (string Spec, int? Start) WithoutNew(string spec)
    {
        Match match = Regex.Match(spec, "^new(?:=([0-9]{1,3}))?:(number:.*)$", RegexOptions.Singleline);
        return match.Success ? (match.Groups[2].Value, match.Groups[1].Success ? int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture) : 1) : (spec, null);
    }

    /// <summary>
    /// Each level's (numFmt, lvlText) for a list spec. Bullets: the chosen character on level 0, then Word's "o" and "▪" in turn;
    /// numbers: the chosen format on level 0, then lowerLetter, lowerRoman, decimal in turn (Word's saved numbering.xml).
    /// Multilevel schemes are Word's List Library (measured in Word 16.0.20625): "decimal" 1. 1.1. 1.1.1., "outline" 1) a) i) (1) (a) (i)
    /// 1. a. i., "hebrew" the Hebrew library's א. א.1. א.1.א. (hebrew1 and decimal in turn).
    /// "continue:" before a bullet or number spec (the buttons): see <see cref="ContinuePrefix"/>.
    /// </summary>
    public static (string Format, string Text)[] Levels(string spec)
    {
        if (spec.StartsWith(ContinuePrefix + "number:", StringComparison.Ordinal) || spec.StartsWith(ContinuePrefix + "bullet:", StringComparison.Ordinal)) spec = spec.Substring(ContinuePrefix.Length);
        spec = WithoutNew(spec).Spec;
        string[] parts = spec.Split([':'], 3);
        var levels = new (string, string)[9];
        string[] cycle = ["decimal", "lowerLetter", "lowerRoman"];
        switch (parts[0])
        {
            case "bullet" when parts.Length == 2 && parts[1].Length is > 0 and <= 2:
                string[] bullets = [parts[1], "o", "\u25AA"];
                for (int level = 0; level < 9; level++) levels[level] = ("bullet", bullets[level % 3]);
                return levels;
            case "number" when parts.Length == 3 && NumberFormats.Contains(parts[1]) && parts[2].Contains("%1") && parts[2].Length <= 16:
                for (int level = 0; level < 9; level++)
                    levels[level] = level == 0 ? (parts[1], parts[2]) : (cycle[level % 3], $"%{level + 1}.");
                return levels;
            case "multilevel" when parts.Length == 2 && parts[1] is "decimal" or "outline" or "hebrew":
                for (int level = 0; level < 9; level++)
                {
                    var text = new StringBuilder();
                    for (int i = 0; i <= level; i++) text.Append('%').Append(i + 1).Append('.');
                    levels[level] = parts[1] switch
                    {
                        "decimal" => ("decimal", text.ToString()),
                        "hebrew" => (level % 2 == 0 ? "hebrew1" : "decimal", text.ToString()),
                        _ => (cycle[level % 3], level < 3 ? $"%{level + 1})" : level < 6 ? $"(%{level + 1})" : $"%{level + 1}."),
                    };
                }
                return levels;
            default: throw new ArgumentException($"List \"{spec}\" is not a bullet, number or multilevel list.");
        }
    }

    /// <summary>The ST_NumberFormat values the Numbering library offers (§17.18.59).</summary>
    private static readonly HashSet<string> NumberFormats = new(StringComparer.Ordinal)
        { "decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter", "hebrew1", "hebrew2", "decimalZero" };

    /// <summary>
    /// Where a level stands, as Word 16.0.20625 writes it (measured: ListGalleries and a saved numbering.xml). Bullets and numbers:
    /// 720 twips a level, hanging 360, the roman levels below the first right-aligned and hanging 180; Hebrew letters centred on the
    /// first level, lower roman right-aligned. Multilevel: 360 a level, hanging 360; "1.1.1." hangs wider each level.
    /// </summary>
    private static (int Left, int Hanging, string Justification) Placement(string spec, int level, string format)
    {
        if (spec == "multilevel:decimal") { (int left, int hanging) = DecimalOutline[level]; return (left, hanging, "left"); }
        if (spec == "multilevel:hebrew") return (360 * (level + 1), 360, "center");
        if (spec.StartsWith("multilevel", StringComparison.Ordinal)) return (360 * (level + 1), 360, "left");
        if (format == "lowerRoman") return (720 * (level + 1), level == 0 ? 360 : 180, "right");
        return (720 * (level + 1), 360, format == "hebrew1" ? "center" : "left");
    }
    private static readonly (int Left, int Hanging)[] DecimalOutline =
        [(360, 360), (792, 432), (1224, 504), (1728, 648), (2232, 792), (2736, 936), (3240, 1080), (3744, 1224), (4320, 1440)];

    /// <summary>Where level <paramref name="level"/>'s number stands in a list of <paramref name="spec"/>, twips.</summary>
    internal static int LabelPosition(string spec, int level) => Placement(spec, level, Levels(spec)[level].Format) is var placed ? placed.Left - placed.Hanging : 0;

    /// <summary>A w:abstractNum with nine levels for <paramref name="spec"/> and its w:num; each level placed as Word places it (<see cref="Placement"/>), <paramref name="moved"/> twips further in.</summary>
    internal static (System.Xml.Linq.XElement AbstractNum, System.Xml.Linq.XElement Num) Definition(string spec, int numId, int abstractId, int start = 1, int moved = 0)
    {
        System.Xml.Linq.XNamespace w = DocxHtml.DocxStyleCascade.W;
        (string Format, string Text)[] levels = Levels(spec);
        var abstractNum = new System.Xml.Linq.XElement(w + "abstractNum", new System.Xml.Linq.XAttribute(System.Xml.Linq.XNamespace.Xmlns + "w", w.NamespaceName),
            new System.Xml.Linq.XAttribute(w + "abstractNumId", abstractId),
            new System.Xml.Linq.XElement(w + "multiLevelType", new System.Xml.Linq.XAttribute(w + "val", spec.StartsWith("multilevel", StringComparison.Ordinal) ? "multilevel" : "hybridMultilevel")));
        for (int level = 0; level < 9; level++)
            abstractNum.Add(new System.Xml.Linq.XElement(w + "lvl", new System.Xml.Linq.XAttribute(w + "ilvl", level),
                new System.Xml.Linq.XElement(w + "start", new System.Xml.Linq.XAttribute(w + "val", level == 0 ? start : 1)),
                new System.Xml.Linq.XElement(w + "numFmt", new System.Xml.Linq.XAttribute(w + "val", levels[level].Format)),
                new System.Xml.Linq.XElement(w + "lvlText", new System.Xml.Linq.XAttribute(w + "val", levels[level].Text)),
                new System.Xml.Linq.XElement(w + "lvlJc", new System.Xml.Linq.XAttribute(w + "val", Placement(spec, level, levels[level].Format).Justification)),
                new System.Xml.Linq.XElement(w + "pPr", new System.Xml.Linq.XElement(w + "ind",
                    new System.Xml.Linq.XAttribute(w + "left", Placement(spec, level, levels[level].Format).Left + moved), new System.Xml.Linq.XAttribute(w + "hanging", Placement(spec, level, levels[level].Format).Hanging)))));
        var num = new System.Xml.Linq.XElement(w + "num", new System.Xml.Linq.XAttribute(System.Xml.Linq.XNamespace.Xmlns + "w", w.NamespaceName),
            new System.Xml.Linq.XAttribute(w + "numId", numId),
            new System.Xml.Linq.XElement(w + "abstractNumId", new System.Xml.Linq.XAttribute(w + "val", abstractId)));
        return (abstractNum, num);
    }
}

/// <summary>What one Increase / Decrease Indent does to a paragraph: nothing, its list level, its start indent.</summary>
internal enum DocxIndentStepKind { None, Level, Indent }

/// <summary>What <see cref="DocxParagraphPropertyXml.Apply"/> needs from the document.</summary>
internal interface IDocxParagraphFormatContext
{
    /// <summary>The style's resolved direction.</summary>
    bool IsRightToLeft(string? styleId);
    /// <summary>The w:ind of the layers under a paragraph of the style: w:pPrDefault, its table's styles, the style's chain; the furthest first.</summary>
    IReadOnlyList<System.Xml.Linq.XElement> StyleIndents(string? styleId);
    /// <summary>How many of <see cref="StyleIndents"/> lie under the list a style of the chain names: those of the layers before that style (all, when none names one).</summary>
    int IndentsUnderStyleList(string? styleId);
    /// <summary>The w:ind of the table style's parts for other cells than the paragraph's.</summary>
    IReadOnlyList<System.Xml.Linq.XElement> IndentsElsewhere { get; }
    /// <summary>The w:ind of the paragraph's list level (by its direct numPr, else its style's), null for none.</summary>
    System.Xml.Linq.XElement? LevelIndent(string? styleId, int numId, int level);
    /// <summary>The font size of the style's text (null: the default paragraph style's) in twips: Word's character unit is the default style's for the start and end indent, the paragraph's for the first line (measured at 8, 10, 12 and 16 pt).</summary>
    int CharacterUnit(string? styleId);
    /// <summary>The paragraph's list from its direct numPr (numId / ilvl, -1 when not set) and its style's.</summary>
    (bool IsList, int NumId, int Level) ListOf(string? styleId, int numId, int level);
    /// <summary>The w:numId the range's list items get (made once per edit).</summary>
    int ListNumId { get; }
    /// <summary>What the layers under the paragraph (document defaults, table style, styles; its list's level for w:tabs) have of <paramref name="property"/>.</summary>
    DocxInheritedProperty Inherited(string? styleId, string property, int numId = -1, int level = -1);
    /// <summary>The style numbers the chapters: its outline level is not changed on a paragraph.</summary>
    bool IsHeadingStyle(string? styleId);
    /// <summary>What Increase / Decrease Indent does to a paragraph of the range (<see cref="DocxIndentStepKind"/>); <paramref name="canMove"/>: a list item not at the last level that way.</summary>
    DocxIndentStepKind IndentStepOf(bool isListItem, bool canMove);
    /// <summary>The document's default tab distance, twips: what Increase / Decrease Indent moves by.</summary>
    int DefaultTabStop { get; }
}

/// <summary>
/// Splices paragraph properties into a paragraph's XML: every byte not changed is kept. New children go where CT_PPrBase's sequence
/// puts them (ECMA-376 Part 1 §17.3.1.26; order checked on datypic's schema page of CT_PPrBase, then CT_PPr's rPr, sectPr, pPrChange).
/// </summary>
internal static class DocxParagraphPropertyXml
{
    internal static readonly string[] Order =
    [
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
        "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi",
        "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
        "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
    ];

    /// <summary>CT_PBdr's sequence: top, left, bottom, right, between, bar (§17.3.1.24).</summary>
    internal static readonly string[] BorderOrder = ["top", "left", "bottom", "right", "between", "bar"];

    /// <summary>The paragraph with <paramref name="format"/> applied.</summary>
    public static string Apply(string paragraphXml, DocxParagraphFormat format, IDocxParagraphFormatContext context)
    {
        string xml = paragraphXml;
        string prefix = PrefixOf(xml);
        string? styleId = Attribute(Child(xml, "pStyle"), prefix + "val");
        if (format.Alignment is { } jc)
            xml = SetChild(xml, "jc", jc.Length == 0 ? null : $"<{prefix}jc {prefix}val=\"{jc}\"/>");
        if (format.RightToLeft is { } rtl)
            xml = SetChild(xml, "bidi", rtl ? $"<{prefix}bidi/>" : context.IsRightToLeft(styleId) ? $"<{prefix}bidi {prefix}val=\"0\"/>" : null);
        if (format.IndentStart is not null || format.IndentEnd is not null || format.FirstLine is not null)
        {
            xml = SetChild(xml, "ind", WithAttributes(Child(xml, "ind"), prefix, "ind", IndentsOf(xml, prefix, styleId, context).Changes(format.IndentStart, format.IndentEnd, format.FirstLine)));
        }
        if (format.Switches is { } switches)
            foreach (string one in switches.Split(','))
            {
                string name = one.Substring(0, one.Length - 1), value = one[one.Length - 1] == '+' ? "1" : "0";
                xml = SetChild(xml, name, SwitchValue(context.Inherited(styleId, name), name) == value ? null : value == "1" ? $"<{prefix}{name}/>" : $"<{prefix}{name} {prefix}val=\"0\"/>");
            }
        if (format.OutlineLevel is { } outline && !context.IsHeadingStyle(styleId))
            xml = SetChild(xml, "outlineLvl", SwitchValue(context.Inherited(styleId, "outlineLvl"), "outlineLvl") == Number(outline) ? null : $"<{prefix}outlineLvl {prefix}val=\"{Number(outline)}\"/>");
        if (format.List is { } list)
        {
            (int numId, int level) = DirectNumbering(xml, prefix);
            (bool isList, _, int current) = context.ListOf(styleId, numId, level);
            if (list == "none")
            {
                // the list alone goes, no indent (LibreOffice docnum.cxx SwDoc::DelNumRules)
                xml = SetChild(xml, "numPr", null);
                // a list item by its style: Word's numId 0 takes the style's list away (§17.9.18 numId: 0 removes numbering)
                if (context.ListOf(styleId, -1, -1).IsList) xml = SetChild(xml, "numPr", NumPr(prefix, 0, 0));
            }
            else
            {
                if (!isList) current = 0;
                Dictionary<string, string?> changes = ListIndentChanges(xml, prefix, styleId, context, context.ListNumId, current, list.StartsWith(DocxParagraphLists.ContinuePrefix, StringComparison.Ordinal));
                xml = isList && numId > 0 ? WithDirectNumId(xml, prefix, context.ListNumId) : SetChild(xml, "numPr", NumPr(prefix, context.ListNumId, current));
                if (changes.Count > 0) xml = SetChild(xml, "ind", WithAttributes(Child(xml, "ind"), prefix, "ind", changes));
            }
        }
        if (format.IndentSteps != 0)
        {
            (int numId, int level) = DirectNumbering(xml, prefix);
            (bool isList, int listNumId, int current) = context.ListOf(styleId, numId, level);
            int newLevel = Math.Min(8, Math.Max(0, current + format.IndentSteps));
            DocxIndentStepKind kind = context.IndentStepOf(isList, isList && newLevel != current);
            if (kind == DocxIndentStepKind.Level)
            {
                if (numId > 0)
                {
                    Dictionary<string, string?> changes = ListIndentChanges(xml, prefix, styleId, context, numId, newLevel, resets: false);
                    xml = SetChild(xml, "numPr", NumPr(prefix, listNumId, newLevel));
                    if (changes.Count > 0) xml = SetChild(xml, "ind", WithAttributes(Child(xml, "ind"), prefix, "ind", changes));
                }
                else xml = WithNumId(xml, listNumId, newLevel, context);
            }
            else if (kind == DocxIndentStepKind.Indent)
            {
                DocxParagraphIndents indents = IndentsOf(xml, prefix, styleId, context);
                int moved = indents.Moved(format.IndentSteps, context.DefaultTabStop);
                if (moved != (indents.Start ?? 0)) xml = SetChild(xml, "ind", WithAttributes(Child(xml, "ind"), prefix, "ind", indents.Changes(moved, null, null)));
            }
        }
        if (format.SpaceBefore is not null || format.SpaceAfter is not null || format.Line is not null)
        {
            var changes = new Dictionary<string, string?>();
            if (format.SpaceBefore is { } before) { changes["before"] = Number(before); changes["beforeAutospacing"] = null; changes["beforeLines"] = null; }
            if (format.SpaceAfter is { } after) { changes["after"] = Number(after); changes["afterAutospacing"] = null; changes["afterLines"] = null; }
            if (format.Line is { } line) { changes["line"] = Number(line); changes["lineRule"] = format.LineRule ?? "auto"; }
            xml = SetChild(xml, "spacing", WithAttributes(Child(xml, "spacing"), prefix, "spacing", changes));
        }
        if (format.Shading is { } fill)
            xml = SetChild(xml, "shd", fill.Length == 0 ? null : $"<{prefix}shd {prefix}val=\"clear\" {prefix}color=\"auto\" {prefix}fill=\"{fill.ToUpperInvariant()}\"/>");
        if (format.Borders is { } borders) xml = SetChild(xml, "pBdr", Borders(Child(xml, "pBdr"), prefix, borders, context.Inherited(styleId, "pBdr")));
        if (format.Tabs is { } tabs)
        {
            (int numId, int level) = DirectNumbering(xml, prefix);
            xml = SetChild(xml, "tabs", DocxTabStops.Element(prefix, tabs, context.Inherited(styleId, "tabs", numId, level)));
        }
        return xml;
    }

    /// <summary>
    /// A switch's "1" / "0" or w:outlineLvl's number from the last layer that gives it; Word's default when none does (widow control on,
    /// ECMA-376 §17.3.1.44; body text). Null when only a table style may give it: the value is written then.
    /// </summary>
    internal static string? SwitchValue(DocxInheritedProperty inherited, string property)
    {
        System.Xml.Linq.XElement? held = inherited.Sure.LastOrDefault();
        if (held is null && inherited.Unsure.Count > 0) return null;
        if (property == "outlineLvl") return (string?)held?.Attribute(DocxStyleCascade.W + "val") ?? "9";
        return (held is null ? property == "widowControl" : DocxStyleCascade.IsOn(held.Attribute(DocxStyleCascade.W + "val"))) ? "1" : "0";
    }

    /// <summary>A side's line in the layers, "style:size:space:color", the last one's; null when none is drawn.</summary>
    internal static string? BorderLine(IEnumerable<System.Xml.Linq.XElement> layers, string side)
    {
        if (BorderOf(layers, side) is not { } held) return null;
        string Of(string name, string missing) => (string?)held.Attribute(DocxStyleCascade.W + name) ?? missing;
        return Of("val", "single") is "none" or "nil" ? null : $"{Of("val", "single")}:{Of("sz", "4")}:{Of("space", "0")}:{Of("color", "auto")}";
    }

    private static System.Xml.Linq.XElement? BorderOf(IEnumerable<System.Xml.Linq.XElement> layers, string side) => layers
        .Select(borders => borders.Element(DocxStyleCascade.W + (side == "left" ? "start" : side == "right" ? "end" : side)) ?? borders.Element(DocxStyleCascade.W + side))
        .LastOrDefault(held => held is not null);

    /// <summary>A paragraph's indents as they stand, its layers under them.</summary>
    internal static DocxParagraphIndents IndentsOf(string xml, IDocxParagraphFormatContext context)
    {
        string prefix = PrefixOf(xml);
        return IndentsOf(xml, prefix, Attribute(Child(xml, "pStyle"), prefix + "val"), context);
    }

    private static DocxParagraphIndents IndentsOf(string xml, string prefix, string? styleId, IDocxParagraphFormatContext context)
    {
        (int numId, int level) = DirectNumbering(xml, prefix);
        return IndentsOf(xml, prefix, styleId, numId, level, context);
    }

    private static DocxParagraphIndents IndentsOf(string xml, string prefix, string? styleId, int numId, int level, IDocxParagraphFormatContext context)
    {
        return DocxParagraphIndents.Of(Child(xml, "ind"), prefix, InheritedIndents(context, styleId, numId, level), context.CharacterUnit(null), context.CharacterUnit(styleId), context.IndentsElsewhere);
    }

    /// <summary>
    /// What the paragraph's own w:ind goes over: its own list's level over every style. A style's list goes where the style that names it
    /// stands: over the document default, the table style and the styles it is based on, under its own w:ind and those of styles based on it
    /// (Word, scripts/word-indent-probe.ps1 -Part cells and order).
    /// </summary>
    private static IReadOnlyList<System.Xml.Linq.XElement> InheritedIndents(IDocxParagraphFormatContext context, string? styleId, int numId, int level)
    {
        IReadOnlyList<System.Xml.Linq.XElement> styles = context.StyleIndents(styleId);
        if (context.LevelIndent(styleId, numId, level) is not { } ofLevel) return styles;
        int under = numId > 0 ? styles.Count : context.IndentsUnderStyleList(styleId);
        return [.. styles.Take(under), ofLevel, .. styles.Skip(under)];
    }

    private static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);

    private static string NumPr(string prefix, int numId, int level)
        => $"<{prefix}numPr><{prefix}ilvl {prefix}val=\"{Number(level)}\"/><{prefix}numId {prefix}val=\"{Number(numId)}\"/></{prefix}numPr>";

    private static Dictionary<string, string?> ListIndentChanges(string xml, string prefix, string? styleId, IDocxParagraphFormatContext context, int numId, int level, bool resets) =>
        IndentsOf(xml, prefix, styleId, context).ListOnChanges(context.StyleIndents(styleId).Concat(context.IndentsElsewhere), context.LevelIndent(styleId, numId, level), resets);

    /// <summary>The paragraph's own w:numId changed, the rest of its w:numPr as it is.</summary>
    private static string WithDirectNumId(string xml, string prefix, int numId)
    {
        string numPr = Child(xml, "numPr")!;
        DocxEditXmlTag tag = DocxEditXmlTags.Read(numPr).First(t => t.LocalName == "numId" && t.Prefix == prefix && t.Kind != DocxEditXmlTagKind.Close);
        string element = $"<{prefix}numId {prefix}val=\"{Number(numId)}\"{(tag.Kind == DocxEditXmlTagKind.Empty ? "/" : "")}>";
        return SetChild(xml, "numPr", numPr.Substring(0, tag.Start) + element + numPr.Substring(tag.End));
    }

    /// <summary>
    /// A list item given list <paramref name="numId"/> at <paramref name="level"/>, where that level stands for it: its own w:numId changed, or its
    /// style's list taken over as its own - which goes over the style's indents, so an indent the style has over the list is written on the paragraph.
    /// </summary>
    internal static string WithNumId(string xml, int numId, int level, IDocxParagraphFormatContext context)
    {
        string prefix = PrefixOf(xml);
        if (DirectNumbering(xml, prefix).NumId >= 0) return WithDirectNumId(xml, prefix, numId);
        DocxParagraphIndents before = IndentsOf(xml, prefix, Attribute(Child(xml, "pStyle"), prefix + "val"), -1, level, context);
        xml = SetChild(xml, "numPr", NumPr(prefix, numId, level));
        DocxParagraphIndents after = IndentsOf(xml, context);
        int start = before.Start ?? 0, first = before.TextStart - start;
        int? newStart = start == (after.Start ?? 0) ? null : start, newFirst = first == after.TextStart - (after.Start ?? 0) ? null : first;
        return newStart is null && newFirst is null ? xml
            : SetChild(xml, "ind", WithAttributes(Child(xml, "ind"), prefix, "ind", after.Changes(newStart, null, newFirst)));
    }

    /// <summary>The paragraph's own w:numPr numId / ilvl (-1 when not set).</summary>
    internal static (int NumId, int Level) DirectNumbering(string paragraphXml, string prefix)
    {
        string? numPr = Child(paragraphXml, "numPr");
        if (numPr is null) return (-1, -1);
        (int numId, int level) = (-1, -1);
        foreach (DocxEditXmlTag tag in DocxEditXmlTags.Read(numPr))
        {
            if (tag.Prefix != prefix || tag.Kind == DocxEditXmlTagKind.Close || tag.LocalName is not ("numId" or "ilvl")) continue;
            int value = int.TryParse(Attribute(numPr.Substring(tag.Start, tag.End - tag.Start), prefix + "val"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int number) ? number : -1;
            if (tag.LocalName == "numId") { if (numId < 0) numId = value; }
            else if (level < 0) level = value;
        }
        return (numId, level);
    }

    private static string? Borders(string? held, string prefix, string spec, DocxInheritedProperty inherited)
    {
        if (spec == "none") (held, spec) = (null, "top-,bottom-,left-,right-,between-");
        var sides = new Dictionary<string, string>(StringComparer.Ordinal);
        if (held is not null)
        {
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(held);
            if (tags[0].Kind == DocxEditXmlTagKind.Open)
                foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
                    sides[tags[child].LocalName == "start" ? "left" : tags[child].LocalName == "end" ? "right" : tags[child].LocalName]
                        = held.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start)
                              .Replace($"<{prefix}start", $"<{prefix}left").Replace($"<{prefix}end", $"<{prefix}right");
        }
        foreach (string side in spec.Split(','))
        {
            string name = side.Substring(0, side.IndexOfAny(['+', '-']));
            // only a table style may give the side: written in any case
            bool isUnsure = BorderLine(inherited.Unsure, name) is not null && BorderOf(inherited.Sure, name) is null;
            string? beneath = isUnsure || BorderLine(inherited.Sure, name) is null ? null : BorderAttributes(BorderOf(inherited.Sure, name)!, prefix);
            string? attributes = null;
            if (side[name.Length] == '+')
            {
                string? shown = sides.TryGetValue(name, out string? own) ? own.Substring(1 + prefix.Length + name.Length) : beneath ?? (isUnsure ? BorderAttributes(BorderOf(inherited.Unsure, name)!, prefix) : null);
                bool isLine = side.Length > name.Length + 1;
                attributes = BorderAttributes((isLine ? side.Substring(name.Length + 2) : "single:4:1:auto").Split(':'), isLine ? shown : null, prefix);
            }
            if (!isUnsure && string.Equals(beneath, attributes, StringComparison.OrdinalIgnoreCase)) { sides.Remove(name); continue; }
            sides[name] = $"<{prefix}{name}{attributes ?? $" {prefix}val=\"none\" {prefix}sz=\"0\" {prefix}space=\"0\" {prefix}color=\"auto\""}/>";
        }
        if (sides.Count == 0) return null;
        var xml = new StringBuilder($"<{prefix}pBdr>");
        foreach (string name in BorderOrder) if (sides.TryGetValue(name, out string? element)) xml.Append(element);
        return xml.Append($"</{prefix}pBdr>").ToString();
    }

    private static string BorderAttributes(System.Xml.Linq.XElement held, string prefix) => BorderAttributes(["", "", "", ""],
        string.Concat(held.Attributes().Where(a => a.Name.Namespace == DocxStyleCascade.W).Select(a => $" {prefix}{a.Name.LocalName}=\"{DocxEditXmlText.EscapeAttribute(a.Value)}\"")), prefix);

    /// <summary>
    /// A side's attributes: <paramref name="line"/> (style, size, space, color; "": as it is) over those of the line it is laid on, whose others
    /// stay (w:shadow, w:frame; a theme colour until another colour is given).
    /// </summary>
    private static string BorderAttributes(string[] line, string? held, string prefix)
    {
        List<(string Name, string Value)> all = held is null ? []
            : Regex.Matches(held, "\\s([^\\s=/>]+)\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')").Cast<Match>().Select(match => (match.Groups[1].Value, (match.Groups[2].Value + match.Groups[3].Value).Replace("\"", "&quot;"))).ToList();
        string? Held(string name) => all.Where(attribute => attribute.Name == prefix + name).Select(attribute => attribute.Value).FirstOrDefault();
        if (Held("val") is "none" or "nil") all.Clear();
        string color = Held("color") ?? "auto";
        if (line[3].Length > 0 && !string.Equals(line[3], color, StringComparison.OrdinalIgnoreCase))
        {
            all.RemoveAll(attribute => attribute.Name.StartsWith(prefix + "theme", StringComparison.Ordinal));
            color = line[3] == "auto" ? "auto" : line[3].ToUpperInvariant();
        }
        string Or(string given, string name, string missing) => given.Length > 0 ? given : Held(name) ?? missing;
        var made = new StringBuilder($" {prefix}val=\"{Or(line[0], "val", "single")}\" {prefix}sz=\"{Or(line[1], "sz", "4")}\" {prefix}space=\"{Or(line[2], "space", "0")}\" {prefix}color=\"{color}\"");
        foreach ((string name, string value) in all)
            if (name != prefix + "val" && name != prefix + "sz" && name != prefix + "space" && name != prefix + "color") made.Append(' ').Append(name).Append("=\"").Append(value).Append('"');
        return made.ToString();
    }

    /// <summary>The paragraph's prefix ("w:").</summary>
    internal static string PrefixOf(string paragraphXml)
    {
        paragraphXml = paragraphXml.TrimStart();
        int end = 1;
        while (end < paragraphXml.Length && !char.IsWhiteSpace(paragraphXml[end]) && paragraphXml[end] is not ('/' or '>')) end++;
        string name = paragraphXml.Substring(1, end - 1);
        int colon = name.IndexOf(':');
        if ((colon < 0 ? name : name.Substring(colon + 1)) != "p") throw new DocxEditRefusedException("Only paragraphs take paragraph properties.");
        return colon < 0 ? "" : name.Substring(0, colon + 1);
    }

    /// <summary>A w:pPr child's whole XML, null when the paragraph has none.</summary>
    internal static string? Child(string paragraphXml, string localName)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].Kind != DocxEditXmlTagKind.Open) return null;
        string prefix = tags[0].Prefix;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != "pPr" || tags[child].Prefix != prefix) continue;
            if (tags[child].Kind == DocxEditXmlTagKind.Empty) return null;
            foreach (int property in DocxEditXmlTags.ChildrenOf(tags, child))
                if (tags[property].LocalName == localName && tags[property].Prefix == prefix)
                    return paragraphXml.Substring(tags[property].Start, tags[DocxEditXmlTags.CloseOf(tags, property)].End - tags[property].Start);
            return null;
        }
        return null;
    }

    /// <summary>An attribute's raw value in an element's start tag, null when absent.</summary>
    internal static string? Attribute(string? elementXml, string qualifiedName)
    {
        foreach (KeyValuePair<string, string> attribute in AttributesOf(elementXml))
            if (attribute.Key == qualifiedName) return attribute.Value;
        return null;
    }

    /// <summary>The start tag's attributes in order (qualified name, raw value), in one pass; none for null.</summary>
    internal static List<KeyValuePair<string, string>> AttributesOf(string? elementXml)
    {
        var attributes = new List<KeyValuePair<string, string>>();
        if (elementXml is null) return attributes;
        int at = elementXml.IndexOf('<') + 1;
        while (at < elementXml.Length && !char.IsWhiteSpace(elementXml[at]) && elementXml[at] is not ('/' or '>')) at++;
        while (true)
        {
            while (at < elementXml.Length && char.IsWhiteSpace(elementXml[at])) at++;
            int name = at;
            while (at < elementXml.Length && !char.IsWhiteSpace(elementXml[at]) && elementXml[at] is not ('=' or '/' or '>')) at++;
            int nameEnd = at;
            while (at < elementXml.Length && char.IsWhiteSpace(elementXml[at])) at++;
            if (nameEnd == name || at >= elementXml.Length || elementXml[at] != '=') return attributes;
            at++;
            while (at < elementXml.Length && char.IsWhiteSpace(elementXml[at])) at++;
            int close = at < elementXml.Length && elementXml[at] is '"' or '\'' ? elementXml.IndexOf(elementXml[at], at + 1) : -1;
            if (close < 0) return attributes;
            attributes.Add(new(elementXml.Substring(name, nameEnd - name), elementXml.Substring(at + 1, close - at - 1)));
            at = close + 1;
        }
    }

    /// <summary>
    /// An empty element <paramref name="localName"/> with <paramref name="held"/>'s attributes, each in <paramref name="changes"/> set
    /// (null removes it); null when no attribute is left.
    /// </summary>
    private static string? WithAttributes(string? held, string prefix, string localName, Dictionary<string, string?> changes)
    {
        List<KeyValuePair<string, string>> attributes = AttributesOf(held);
        foreach (KeyValuePair<string, string?> change in changes)
        {
            int at = attributes.FindIndex(pair => pair.Key == prefix + change.Key);
            if (change.Value is null) { if (at >= 0) attributes.RemoveAt(at); }
            else if (at >= 0) attributes[at] = new(prefix + change.Key, change.Value);
            else attributes.Add(new(prefix + change.Key, change.Value));
        }
        if (attributes.Count == 0) return null;
        var xml = new StringBuilder("<").Append(prefix).Append(localName);
        foreach (KeyValuePair<string, string> pair in attributes) xml.Append(' ').Append(pair.Key).Append("=\"").Append(pair.Value.Replace("\"", "&quot;")).Append('"');
        return xml.Append("/>").ToString();
    }

    /// <summary>
    /// The paragraph with its w:pPr child <paramref name="localName"/> replaced by <paramref name="element"/> (null removes it),
    /// a new one placed by <see cref="Order"/>; a w:pPr left empty is removed.
    /// </summary>
    internal static string SetChild(string paragraphXml, string localName, string? element)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].LocalName != "p" || tags[0].Kind == DocxEditXmlTagKind.Close)
            throw new DocxEditRefusedException("Only paragraphs take paragraph properties.");
        string prefix = tags[0].Prefix;
        string xml = paragraphXml;
        if (tags[0].Kind == DocxEditXmlTagKind.Empty)
        {
            if (element is null) return xml;
            int slash = xml.LastIndexOf('/', tags[0].End - 1);
            return xml.Substring(0, slash) + $"><{prefix}pPr>{element}</{prefix}pPr></{tags[0].Name}>" + xml.Substring(tags[0].End);
        }
        int rank = Array.IndexOf(Order, localName);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            DocxEditXmlTag pPr = tags[child];
            if (pPr.LocalName != "pPr" || pPr.Prefix != prefix) continue;
            if (pPr.Kind == DocxEditXmlTagKind.Empty)
                return element is null ? xml : xml.Substring(0, pPr.Start) + $"<{prefix}pPr>{element}</{prefix}pPr>" + xml.Substring(pPr.End);
            int close = DocxEditXmlTags.CloseOf(tags, child);
            int insertAt = tags[close].Start;
            List<int> properties = DocxEditXmlTags.ChildrenOf(tags, child);
            foreach (int property in properties)
            {
                DocxEditXmlTag tag = tags[property];
                int end = tags[DocxEditXmlTags.CloseOf(tags, property)].End;
                if (tag.LocalName == localName && tag.Prefix == prefix)
                {
                    if (element is null && properties.Count == 1) return xml.Substring(0, pPr.Start) + xml.Substring(tags[close].End);
                    return xml.Substring(0, tag.Start) + element + xml.Substring(end);
                }
                int childRank = tag.Prefix == prefix ? Array.IndexOf(Order, tag.LocalName) : -1;
                if (childRank > rank && insertAt == tags[close].Start) insertAt = tag.Start;
            }
            return element is null ? xml : xml.Substring(0, insertAt) + element + xml.Substring(insertAt);
        }
        if (element is null) return xml;
        return xml.Substring(0, tags[0].End) + $"<{prefix}pPr>{element}</{prefix}pPr>" + xml.Substring(tags[0].End);
    }

    /// <summary>
    /// The paragraph's head: its start tag through its w:pPr (what a paragraph format reads and writes), and the rest; the head
    /// alone is a paragraph once closed (<c>head + "&lt;/w:p&gt;"</c>), its start tag ends at TagEnd. Null for a self-closed paragraph.
    /// </summary>
    internal static (string Head, int TagEnd, string Tail)? Head(string paragraphXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].Kind != DocxEditXmlTagKind.Open) return null;
        int split = tags[0].End;
        if (tags.Count > 1 && tags[1].LocalName == "pPr" && tags[1].Prefix == tags[0].Prefix && tags[1].Kind != DocxEditXmlTagKind.Close)
            split = tags[DocxEditXmlTags.CloseOf(tags, 1)].End;
        // a w:pPr after another child (a writer's own order): no head; the whole paragraph is formatted
        else if (DocxEditXmlTags.ChildrenOf(tags, 0).Any(child => tags[child].LocalName == "pPr" && tags[child].Prefix == tags[0].Prefix)) return null;
        return (paragraphXml.Substring(0, split), tags[0].End, paragraphXml.Substring(split));
    }
}
