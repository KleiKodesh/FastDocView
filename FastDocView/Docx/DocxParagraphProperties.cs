using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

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
/// <item><see cref="IndentSteps"/>: Increase (+) / Decrease (-) Indent: a list item changes level, any other paragraph moves its
/// start indent to the next / previous multiple of 720 twips (Word's default tab stop, 0.5"). With <see cref="ListItemsOnly"/>
/// (Tab / Shift+Tab over a selection) only the list items change.</item>
/// <item><see cref="SpaceBefore"/>, <see cref="SpaceAfter"/>, <see cref="Line"/> + <see cref="LineRule"/> ("auto" 240ths of a line,
/// "exact", "atLeast"): <c>w:spacing</c> (§17.3.1.33).</item>
/// <item><see cref="Shading"/>: <c>w:shd</c> clear with fill RRGGBB (§17.3.1.31); "" removes it.</item>
/// <item><see cref="Borders"/>: <c>w:pBdr</c> (§17.3.1.24): "none", or comma-separated sides each with "+" (single 1/2 pt line)
/// or "-" (removed): top, bottom, left, right, between.</item>
/// <item><see cref="List"/>: <c>w:numPr</c> (§17.3.1.19): "none", "bullet:&lt;char&gt;", "number:&lt;ST_NumberFormat&gt;:&lt;lvlText&gt;" ("continue:" before it: joins the number list above)
/// or "multilevel:&lt;scheme&gt;" (<see cref="DocxParagraphLists"/>).</item>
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
    public int? SpaceBefore { get; init; }
    public int? SpaceAfter { get; init; }
    public int? Line { get; init; }
    public string? LineRule { get; init; }
    public string? Shading { get; init; }
    public string? Borders { get; init; }
    public string? List { get; init; }
    /// <summary>This many characters at the start of the first paragraph's text deleted in the same edit (a list marker typed as text: "1. ").</summary>
    public int DeleteTextStart { get; init; }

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
                if (side.Length < 2 || side[side.Length - 1] is not ('+' or '-') || Array.IndexOf(Sides, side.Substring(0, side.Length - 1)) < 0)
                    throw new ArgumentException($"Border \"{side}\" is not a side with + or -.");
        if (List is { } list && list != "none") DocxParagraphLists.Levels(list);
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
        Add("items", ListItemsOnly ? "1" : null);
        Add("before", Number(SpaceBefore)); Add("after", Number(SpaceAfter)); Add("line", Number(Line)); Add("rule", LineRule);
        Add("shd", Shading); Add("bdr", Borders); Add("list", List);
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
            IndentStart = N("start"), IndentEnd = N("end"), FirstLine = N("first"), IndentSteps = N("steps") ?? 0, ListItemsOnly = S("items") == "1",
            SpaceBefore = N("before"), SpaceAfter = N("after"), Line = N("line"), LineRule = S("rule"),
            Shading = S("shd"), Borders = S("bdr"), List = S("list"), DeleteTextStart = N("cut") ?? 0,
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
    string? StyleId = null);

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
    /// Before a number spec: the Numbering button, which joins the number list of the paragraph above whatever its format, else
    /// starts a new list (Word's ApplyNumberDefault, measured: under "b)" it gives "c)", after a plain paragraph "1."). A library pick
    /// has no prefix and joins only a list of its own format.
    /// </summary>
    internal const string ContinuePrefix = "continue:";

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
    /// "continue:" before a number spec (the Numbering button): see <see cref="ContinuePrefix"/>.
    /// </summary>
    public static (string Format, string Text)[] Levels(string spec)
    {
        if (spec.StartsWith(ContinuePrefix + "number:", StringComparison.Ordinal)) spec = spec.Substring(ContinuePrefix.Length);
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

    /// <summary>A w:abstractNum with nine levels for <paramref name="spec"/> and its w:num; each level placed as Word places it (<see cref="Placement"/>).</summary>
    internal static (System.Xml.Linq.XElement AbstractNum, System.Xml.Linq.XElement Num) Definition(string spec, int numId, int abstractId, int start = 1)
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
                    new System.Xml.Linq.XAttribute(w + "left", Placement(spec, level, levels[level].Format).Left), new System.Xml.Linq.XAttribute(w + "hanging", Placement(spec, level, levels[level].Format).Hanging)))));
        var num = new System.Xml.Linq.XElement(w + "num", new System.Xml.Linq.XAttribute(System.Xml.Linq.XNamespace.Xmlns + "w", w.NamespaceName),
            new System.Xml.Linq.XAttribute(w + "numId", numId),
            new System.Xml.Linq.XElement(w + "abstractNumId", new System.Xml.Linq.XAttribute(w + "val", abstractId)));
        return (abstractNum, num);
    }
}

/// <summary>What <see cref="DocxParagraphPropertyXml.Apply"/> needs from the document.</summary>
internal interface IDocxParagraphFormatContext
{
    /// <summary>The style's resolved start indent (twips) and direction.</summary>
    (int IndentStart, bool RightToLeft) StyleLook(string? styleId);
    /// <summary>The w:ind of the style's chain, the furthest layer first.</summary>
    IReadOnlyList<System.Xml.Linq.XElement> StyleIndents(string? styleId);
    /// <summary>The w:ind of the paragraph's list level (by its direct numPr, else its style's), null for none.</summary>
    System.Xml.Linq.XElement? LevelIndent(string? styleId, int numId, int level);
    /// <summary>The font size of the style's text in twips: Word's character unit (12 pt text: leftChars 100 = 12 pt, measured) where no w:left etc. stands beside it.</summary>
    int CharacterUnit(string? styleId);
    /// <summary>The paragraph's list from its direct numPr (numId / ilvl, -1 when not set) and its style's.</summary>
    (bool IsList, int NumId, int Level) ListOf(string? styleId, int numId, int level);
    /// <summary>The w:numId the range's list items get (made once per edit).</summary>
    int ListNumId { get; }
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
            xml = SetChild(xml, "bidi", rtl ? $"<{prefix}bidi/>" : context.StyleLook(styleId).RightToLeft ? $"<{prefix}bidi {prefix}val=\"0\"/>" : null);
        if (format.IndentStart is not null || format.IndentEnd is not null || format.FirstLine is not null)
        {
            (int numId, int level) = DirectNumbering(xml, prefix);
            var indents = DocxParagraphIndents.Of(Child(xml, "ind"), prefix, InheritedIndents(context, styleId, numId, level), context.CharacterUnit(styleId));
            xml = SetChild(xml, "ind", WithAttributes(Child(xml, "ind"), prefix, "ind", indents.Changes(format.IndentStart, format.IndentEnd, format.FirstLine)));
        }
        if (format.List is { } list)
        {
            (int numId, int level) = DirectNumbering(xml, prefix);
            if (list == "none")
            {
                xml = SetChild(xml, "numPr", null);
                // a list item by its style: Word's numId 0 takes the style's list away (§17.9.18 numId: 0 removes numbering)
                if (context.ListOf(styleId, -1, -1).IsList) xml = SetChild(xml, "numPr", NumPr(prefix, 0, 0));
            }
            else
            {
                (bool isList, _, int current) = context.ListOf(styleId, numId, level);
                xml = SetChild(xml, "numPr", NumPr(prefix, context.ListNumId, isList ? current : 0));
                // the list's own indent shows: a direct start indent / first line would hide it (Word drops them too: not checked),
                // and so would the style's in character units, which Word puts over the level's twips (measured): turned off
                string? ind = Child(xml, "ind");
                Dictionary<string, string?> changes = DocxParagraphIndents.Of(ind, prefix, context.StyleIndents(styleId), 0)
                    .ListChanges(context.LevelIndent(styleId, context.ListNumId, isList ? current : 0));
                xml = SetChild(xml, "ind", WithAttributes(ind, prefix, "ind", changes));
            }
        }
        if (format.IndentSteps != 0)
        {
            (int numId, int level) = DirectNumbering(xml, prefix);
            (bool isList, int listNumId, int current) = context.ListOf(styleId, numId, level);
            if (isList)
            {
                int moved = Math.Min(8, Math.Max(0, current + format.IndentSteps));
                // at the first / last level already: nothing to write (without ListItemsOnly written as ever: older journals replay the same)
                if (moved != current || !format.ListItemsOnly) xml = SetChild(xml, "numPr", NumPr(prefix, listNumId, moved));
            }
            else if (!format.ListItemsOnly)
            {
                string? ind = Child(xml, "ind");
                var indents = DocxParagraphIndents.Of(ind, prefix, InheritedIndents(context, styleId, numId, level), context.CharacterUnit(styleId));
                int inheritedStart = context.StyleLook(styleId).IndentStart, indent = indents.Start ?? inheritedStart;
                const int Step = 720;
                int moved = format.IndentSteps > 0 ? (FloorDiv(indent, Step) + format.IndentSteps) * Step
                                                   : Math.Max(0, (CeilDiv(indent, Step) + format.IndentSteps) * Step);
                // nothing to take away: no direct w:ind is made for a zero the style gives already
                if (moved != 0 || ind is not null || indent != 0) xml = SetChild(xml, "ind", WithAttributes(ind, prefix, "ind", indents.Changes(moved, null, null)));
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
        if (format.Borders is { } borders) xml = SetChild(xml, "pBdr", Borders(Child(xml, "pBdr"), prefix, borders));
        return xml;
    }

    /// <summary>What the paragraph's own w:ind goes over: its own list's level over the style, the style's list under it (DocxStyleCascade.ApplyNumberingLevel).</summary>
    private static IReadOnlyList<System.Xml.Linq.XElement> InheritedIndents(IDocxParagraphFormatContext context, string? styleId, int numId, int level)
    {
        IReadOnlyList<System.Xml.Linq.XElement> styles = context.StyleIndents(styleId);
        if (context.LevelIndent(styleId, numId, level) is not { } ofLevel) return styles;
        return numId > 0 ? [.. styles, ofLevel] : [ofLevel, .. styles];
    }

    private static int FloorDiv(int a, int b) => (int)Math.Floor(a / (double)b);
    private static int CeilDiv(int a, int b) => (int)Math.Ceiling(a / (double)b);
    private static string Number(int value) => value.ToString(CultureInfo.InvariantCulture);

    private static string NumPr(string prefix, int numId, int level)
        => $"<{prefix}numPr><{prefix}ilvl {prefix}val=\"{Number(level)}\"/><{prefix}numId {prefix}val=\"{Number(numId)}\"/></{prefix}numPr>";

    /// <summary>The paragraph's own w:numPr numId / ilvl (-1 when not set).</summary>
    internal static (int NumId, int Level) DirectNumbering(string paragraphXml, string prefix)
    {
        string? numPr = Child(paragraphXml, "numPr");
        if (numPr is null) return (-1, -1);
        static int Value(string? text) => int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : -1;
        Match numId = Regex.Match(numPr, $"<{Regex.Escape(prefix)}numId\\b[^>]*\\b{Regex.Escape(prefix)}val=\"([^\"]*)\"");
        Match ilvl = Regex.Match(numPr, $"<{Regex.Escape(prefix)}ilvl\\b[^>]*\\b{Regex.Escape(prefix)}val=\"([^\"]*)\"");
        return (numId.Success ? Value(numId.Groups[1].Value) : -1, ilvl.Success ? Value(ilvl.Groups[1].Value) : -1);
    }

    private static string? Borders(string? held, string prefix, string spec)
    {
        if (spec == "none") return null;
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
            string name = side.Substring(0, side.Length - 1);
            if (side[side.Length - 1] == '+') sides[name] = $"<{prefix}{name} {prefix}val=\"single\" {prefix}sz=\"4\" {prefix}space=\"1\" {prefix}color=\"auto\"/>";
            else sides.Remove(name);
        }
        if (sides.Count == 0) return null;
        var xml = new StringBuilder($"<{prefix}pBdr>");
        foreach (string name in BorderOrder) if (sides.TryGetValue(name, out string? element)) xml.Append(element);
        return xml.Append($"</{prefix}pBdr>").ToString();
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
        if (elementXml is null) return null;
        int tagEnd = elementXml.IndexOf('>');
        Match match = Regex.Match(tagEnd < 0 ? elementXml : elementXml.Substring(0, tagEnd), $"\\s{Regex.Escape(qualifiedName)}\\s*=\\s*[\"']([^\"']*)[\"']");
        return match.Success ? match.Groups[1].Value : null;
    }

    /// <summary>
    /// An empty element <paramref name="localName"/> with <paramref name="held"/>'s attributes, each in <paramref name="changes"/> set
    /// (null removes it); null when no attribute is left.
    /// </summary>
    private static string? WithAttributes(string? held, string prefix, string localName, Dictionary<string, string?> changes)
    {
        var attributes = new List<KeyValuePair<string, string>>();
        if (held is not null)
        {
            int tagEnd = held.IndexOf('>');
            foreach (Match match in Regex.Matches(held.Substring(0, tagEnd), "\\s([\\w:.-]+)\\s*=\\s*(\"[^\"]*\"|'[^']*')"))
                attributes.Add(new(match.Groups[1].Value, match.Groups[2].Value.Substring(1, match.Groups[2].Value.Length - 2)));
        }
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
    /// alone is a paragraph once closed (<c>head + "&lt;/w:p&gt;"</c>). Null for a self-closed paragraph.
    /// </summary>
    internal static (string Head, string Tail)? Head(string paragraphXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].Kind != DocxEditXmlTagKind.Open) return null;
        int split = tags[0].End;
        if (tags.Count > 1 && tags[1].LocalName == "pPr" && tags[1].Prefix == tags[0].Prefix && tags[1].Kind != DocxEditXmlTagKind.Close)
            split = tags[DocxEditXmlTags.CloseOf(tags, 1)].End;
        // a w:pPr after another child (a writer's own order): no head; the whole paragraph is formatted
        else if (DocxEditXmlTags.ChildrenOf(tags, 0).Any(child => tags[child].LocalName == "pPr" && tags[child].Prefix == tags[0].Prefix)) return null;
        return (paragraphXml.Substring(0, split), paragraphXml.Substring(split));
    }
}
