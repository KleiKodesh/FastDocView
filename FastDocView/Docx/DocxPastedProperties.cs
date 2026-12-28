using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// The properties of a table, a row or a cell as a copy carries them beside its HTML (<see cref="DocxClipboardHtml"/>) and a paste brings them (<see cref="DocxPastedTable.Properties"/>):
/// a w:tblPr, w:trPr or w:tcPr with the w: prefix, a table's style by its name. What another program put there is a word like any other: only elements and values that WordprocessingML
/// has are taken (ECMA-376 wml.xsd CT_TblPrBase, CT_TrPrBase, CT_TcPrBase), in its order. What the paste works out itself (columns, merging) and what marks a tracked change is left out.
/// </summary>
internal static class DocxPastedProperties
{
    private static readonly string[] Sides = ["top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl"], Margins = ["top", "start", "left", "bottom", "end", "right"];
    /// <summary>The children an element may have here, in the schema's order; none: it has attributes only.</summary>
    private static readonly Dictionary<string, string[]> Children = new(StringComparer.Ordinal)
    {
        ["tblPr"] = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd",
            "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription"],
        ["trPr"] = ["cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden"],
        ["tcPr"] = ["tcW", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark"],
        ["tblBorders"] = [.. Sides.Take(8)], ["tcBorders"] = Sides, ["tblCellMar"] = Margins, ["tcMar"] = Margins,
        // what a table style has besides
        ["style"] = ["name", "basedOn", "uiPriority", "semiHidden", "unhideWhenUsed", "qFormat", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr"],
        ["tblStylePr"] = ["pPr", "rPr", "tblPr", "trPr", "tcPr"],
        ["pPr"] = ["keepNext", "keepLines", "pageBreakBefore", "widowControl", "shd", "bidi", "spacing", "ind", "contextualSpacing", "jc"],
        ["rPr"] = ["rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "color", "spacing", "sz", "szCs", "u", "shd", "vertAlign", "rtl", "cs"],
    };

    /// <summary>The longest one read: far past any program's.</summary>
    private const int MostLength = 1 << 16;

    /// <summary>The children of <paramref name="xml"/>, a w:tblPr, w:trPr or w:tcPr, in the schema's order; empty for one that cannot be read.</summary>
    /// <param name="styleOf">What to write for the table style named there; null: the style is left out.</param>
    public static List<(string Name, string Xml)> Read(string? xml, string prefix, Func<string, string?>? styleOf = null) =>
        Tags(xml) is { } tags && tags[0].Prefix == prefix && tags[0].LocalName is "tblPr" or "trPr" or "tcPr" ? Held(xml!, tags, 0, prefix, styleOf) : [];

    /// <summary>The definition of a table style, only what such a one has (<paramref name="xml"/>: a w:style), its w:basedOn and w:styleId as they are; null: it is none.</summary>
    public static string? Style(string? xml)
    {
        if (Tags(xml) is not { } tags || tags[0] is not { Prefix: "w:", LocalName: "style" }) return null;
        string? made = Element(xml!, tags, 0, "", "w:", null);
        return made is null || !made.Contains(" w:type=\"table\"") || !made.Contains(" w:styleId=\"") || !made.Contains("<w:name ") ? null : made.Insert("<w:style".Length, $" xmlns:w=\"{DocxHtml.DocxStyleCascade.W}\"");
    }

    /// <summary>As a copy carries them: "" for none.</summary>
    public static string Of(string xml, string prefix, string name, Func<string, string?>? styleOf = null) => Written(name, Read(xml, prefix, styleOf));

    public static string Written(string name, IReadOnlyCollection<(string Name, string Xml)> children) => children.Count == 0 ? "" : $"<w:{name}>{string.Concat(children.Select(child => child.Xml))}</w:{name}>";

    private static List<DocxEditXmlTag>? Tags(string? xml)
    {
        if (string.IsNullOrEmpty(xml) || xml!.Length > MostLength) return null;
        // (one that is not well formed is not taken in part)
        try { System.Xml.Linq.XElement.Parse(xml.IndexOf("xmlns:w=", StringComparison.Ordinal) >= 0 ? xml : $"<x xmlns:w=\"w\">{xml}</x>"); }
        catch (System.Xml.XmlException) { return null; }
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        return tags.Count == 0 ? null : tags;
    }

    private static List<(string Name, string Xml)> Held(string xml, List<DocxEditXmlTag> tags, int at, string prefix, Func<string, string?>? styleOf)
    {
        var held = new List<(string Name, string Xml)>();
        if (tags[at].Kind != DocxEditXmlTagKind.Open) return held;
        string parent = tags[at].LocalName;
        string[] names = Children[parent];
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, at))
        {
            string name = tags[child].LocalName;
            if (tags[child].Prefix != prefix || Array.IndexOf(names, name) < 0 || name != "tblStylePr" && held.Exists(one => one.Name == name)) continue;
            if (Element(xml, tags, child, parent, prefix, styleOf) is { } element && !(name == "tblStylePr" && held.Exists(one => TypeOf(one.Xml) == TypeOf(element)))) held.Add((name, element));
        }
        return [.. held.OrderBy(one => Array.IndexOf(names, one.Name))];
    }

    private static string TypeOf(string part) => part.Substring(0, part.IndexOf('>'));

    /// <param name="parent">The element it is in, which says what it is: a side of a border or of the margins, the spacing of a paragraph or of letters.</param>
    private static string? Element(string xml, List<DocxEditXmlTag> tags, int at, string parent, string prefix, Func<string, string?>? styleOf)
    {
        string name = tags[at].LocalName;
        var element = new StringBuilder("<w:").Append(name);
        var written = new HashSet<string>(StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> attribute in DocxParagraphPropertyXml.AttributesOf(xml.Substring(tags[at].Start, tags[at].End - tags[at].Start)))
        {
            if (!attribute.Key.StartsWith(prefix, StringComparison.Ordinal)) continue;
            string own = attribute.Key.Substring(prefix.Length), value = DocxEditXmlText.Unescape(attribute.Value);
            if (name == "tblStyle")
            {
                if (own != "val" || styleOf?.Invoke(value) is not { } style) return null;
                value = style;
            }
            // (an element is nothing without what it says first of all; without another word it is as if that were not written)
            else if (!IsValue(parent, name, own, value = InWhole(parent, name, own, value))) { if (own is "val" or "type" or "hRule" or "w") return null; continue; }
            if (!written.Add(own)) return null;
            element.Append(" w:").Append(own).Append("=\"").Append(DocxEditXmlText.EscapeAttribute(value)).Append('"');
        }
        if (!Children.ContainsKey(name))
            return written.Contains("val") || IsToggle(name) || written.Count > 0 && !(name is "shd" or "u" or "color" || IsBorder(parent)) ? element.Append("/>").ToString() : null;
        if (name == "tblStylePr" && !written.Contains("type")) return null;
        List<(string Name, string Xml)> held = Held(xml, tags, at, prefix, styleOf);
        return held.Count == 0 ? null : element.Append('>').Append(string.Concat(held.Select(one => one.Xml))).Append("</w:").Append(name).Append('>').ToString();
    }

    private static bool IsBorder(string parent) => parent is "tblBorders" or "tcBorders";

    private static bool IsToggle(string name) => name is "semiHidden" or "unhideWhenUsed" or "qFormat" or "keepNext" or "keepLines" or "pageBreakBefore" or "widowControl" or "bidi" or "contextualSpacing"
        or "b" or "bCs" or "i" or "iCs" or "caps" or "smallCaps" or "strike" or "rtl" or "cs" or "bidiVisual" or "cantSplit" or "tblHeader" or "hidden" or "noWrap" or "tcFitText" or "hideMark";

    /// <summary>The most a width or a distance is here, 22 inches: the most Word's own dialogs and its layout take (scripts/word-table-limits-probe.ps1: past 32,767 a number comes back as another one).</summary>
    internal const int MostTwips = 31680;

    private static readonly Regex Number = new(@"\A-?\d{1,7}\z", RegexOptions.Compiled), Measure = new(@"\A(-?\d{1,7}(?:\.\d{1,3})?)(pt|cm|mm|in|pc|pi)\z", RegexOptions.Compiled), Percent = new(@"\A\d{1,3}(\.\d{1,3})?%\z", RegexOptions.Compiled),
        Hex = new(@"\A[0-9A-Fa-f]+\z", RegexOptions.Compiled), Color = new(@"\A(auto|[0-9A-Fa-f]{6})\z", RegexOptions.Compiled),
        Pattern = new(@"\A(nil|clear|solid|pct(5|10|12|15|20|25|30|35|37|40|45|50|55|60|62|65|70|75|80|85|87|90|95)|(horz|vert|reverseDiag|diag|thinHorz|thinVert|thinReverseDiag|thinDiag)Stripe|(horz|diag|thinHorz|thinDiag)Cross)\z", RegexOptions.Compiled),
        Underline = new(@"\A(none|words|single|double|thick|dotted|dottedHeavy|dash|dashedHeavy|dashLong|dashLongHeavy|dotDash|dashDotHeavy|dotDotDash|dashDotDotHeavy|wave|wavyHeavy|wavyDouble)\z", RegexOptions.Compiled),
        Part = new(@"\A(wholeTable|firstRow|lastRow|firstCol|lastCol|band[12](Vert|Horz)|[ns][ew]Cell)\z", RegexOptions.Compiled), Font = new(@"\A(major|minor)(EastAsia|Bidi|Ascii|HAnsi)\z", RegexOptions.Compiled),
        // (the lines of ST_Border; its pictures, which are for a page's border, are none in a table)
        Line = new(@"\A(nil|none|single|thick|double|dotted|dashed|dotDash|dotDotDash|triple|(thinThick|thickThin|thinThickThin)(Small|Medium|Large)Gap|wave|doubleWave|dashSmallGap|dashDotStroked|threeDEmboss|threeDEngrave|outset|inset)\z", RegexOptions.Compiled);

    /// <summary>Whether an attribute of that element may have the value: element by element as wml.xsd has them (CT_TblWidth, CT_Border, CT_Shd, ...), within what Word reads as written.</summary>
    private static bool IsValue(string parent, string element, string attribute, string value) => element switch
    {
        "style" => attribute switch { "type" => value == "table", "styleId" => IsName(value), "customStyle" => IsOnOff(value), _ => false },
        "tblStylePr" => attribute == "type" && Part.IsMatch(value),
        "name" or "basedOn" => attribute == "val" && IsName(value),
        "tblCaption" or "tblDescription" => attribute == "val" && value.Length <= 4096,
        "uiPriority" => attribute == "val" && IsWhole(value, 0, 99),
        "tblStyleRowBandSize" or "tblStyleColBandSize" => attribute == "val" && IsWhole(value, 0, 99),
        "tblOverlap" => attribute == "val" && value is "never" or "overlap",
        "tblLayout" => attribute == "type" && value is "fixed" or "autofit",
        "vertAlign" => attribute == "val" && value is "baseline" or "superscript" or "subscript",
        "vAlign" => attribute == "val" && value is "top" or "center" or "both" or "bottom",
        "textDirection" => attribute == "val" && value is "lrTb" or "tbRl" or "btLr" or "lrTbV" or "tbRlV" or "tbLrV" or "tb" or "rl" or "lr" or "tbV" or "rlV" or "lrV",
        // CT_JcTable; a paragraph's CT_Jc has more
        "jc" => attribute == "val" && (value is "left" or "center" or "right" or "start" or "end"
            || parent == "pPr" && value is "both" or "distribute" or "mediumKashida" or "highKashida" or "lowKashida" or "thaiDistribute"),
        "tblW" or "tcW" => attribute == "w" ? IsTwips(value, 0) || Percent.IsMatch(value) && Decimal(value.TrimEnd('%')) * 50 <= MostTwips : attribute == "type" && IsWidthType(value),
        "tblInd" => attribute == "w" ? IsTwips(value) : attribute == "type" && IsWidthType(value),
        "tblCellSpacing" => attribute == "w" ? IsTwips(value, 0) : attribute == "type" && IsWidthType(value),
        "trHeight" => attribute == "val" ? IsTwips(value, 0) : attribute == "hRule" && value is "auto" or "exact" or "atLeast",
        "tblLook" => attribute switch
        {
            "val" => value.Length == 4 && Hex.IsMatch(value), "firstRow" or "lastRow" or "firstColumn" or "lastColumn" or "noHBand" or "noVBand" => IsOnOff(value), _ => false,
        },
        "tblpPr" => attribute switch
        {
            "leftFromText" or "rightFromText" or "topFromText" or "bottomFromText" => IsTwips(value, 0), "tblpX" or "tblpY" => IsTwips(value),
            "horzAnchor" or "vertAnchor" => value is "margin" or "page" or "text", "tblpXSpec" => value is "left" or "center" or "right" or "inside" or "outside",
            "tblpYSpec" => value is "inline" or "top" or "center" or "bottom" or "inside" or "outside", _ => false,
        },
        "spacing" when parent == "rPr" => attribute == "val" && IsTwips(value),
        "spacing" => attribute switch
        {
            "before" or "after" => IsTwips(value, 0), "line" => IsTwips(value), "beforeLines" or "afterLines" => IsWhole(value, 0, MostTwips),
            "beforeAutospacing" or "afterAutospacing" => IsOnOff(value), "lineRule" => value is "auto" or "exact" or "atLeast", _ => false,
        },
        "ind" => attribute switch
        {
            "left" or "right" or "start" or "end" => IsTwips(value), "firstLine" or "hanging" => IsTwips(value, 0),
            "leftChars" or "rightChars" or "startChars" or "endChars" or "firstLineChars" or "hangingChars" => IsWhole(value, -MostTwips, MostTwips), _ => false,
        },
        // half points, up to Word's 1638 points
        "sz" or "szCs" => attribute == "val" && IsWhole(value, 2, 3276),
        "rFonts" => attribute switch
        {
            "ascii" or "hAnsi" or "eastAsia" or "cs" => value.Length is > 0 and <= 64, "asciiTheme" or "hAnsiTheme" or "eastAsiaTheme" or "cstheme" => Font.IsMatch(value), _ => false,
        },
        "color" => attribute == "val" ? Color.IsMatch(value) : IsThemeColor(attribute, value),
        "u" => attribute switch { "val" => Underline.IsMatch(value), "color" => Color.IsMatch(value), _ => IsThemeColor(attribute, value) },
        "shd" => attribute switch
        {
            "val" => Pattern.IsMatch(value), "color" or "fill" => Color.IsMatch(value),
            "themeFill" or "themeFillTint" or "themeFillShade" => IsThemeColor(attribute == "themeFill" ? "themeColor" : attribute.Replace("Fill", ""), value), _ => IsThemeColor(attribute, value),
        },
        _ when IsToggle(element) => attribute == "val" && IsOnOff(value),
        _ when IsBorder(parent) => attribute switch
        {
            // (Word reads a width's lowest byte, and a space past 31 points as none)
            "val" => Line.IsMatch(value), "sz" => IsWhole(value, 0, 255), "space" => IsWhole(value, 0, 31), "color" => Color.IsMatch(value), "shadow" or "frame" => IsOnOff(value), _ => IsThemeColor(attribute, value),
        },
        _ when parent is "tblCellMar" or "tcMar" => attribute == "w" ? IsTwips(value, 0) : attribute == "type" && IsWidthType(value),
        _ => false,
    };

    private static bool IsOnOff(string value) => value is "0" or "1" or "true" or "false" or "on" or "off";
    private static bool IsName(string value) => value.Length is > 0 and <= 255;
    private static bool IsWidthType(string value) => value is "nil" or "pct" or "dxa" or "auto";
    private static bool IsThemeColor(string attribute, string value) => attribute switch
    {
        "themeColor" => value is "dark1" or "light1" or "dark2" or "light2" or "accent1" or "accent2" or "accent3" or "accent4" or "accent5" or "accent6" or "hyperlink" or "followedHyperlink"
            or "none" or "background1" or "text1" or "background2" or "text2",
        "themeTint" or "themeShade" => value.Length == 2 && Hex.IsMatch(value),
        _ => false,
    };
    private static bool IsWhole(string value, int least, int most) => Number.IsMatch(value) && int.Parse(value, CultureInfo.InvariantCulture) is var number && number >= least && number <= most;
    private static double Decimal(string value) => double.Parse(value, CultureInfo.InvariantCulture);
    private static bool IsTwips(string value, int least = -MostTwips) => IsWhole(value, least, MostTwips);

    /// <summary>
    /// Whether the attribute may have a measure with its unit (wml.xsd ST_TwipsMeasure, ST_SignedTwipsMeasure, ST_MeasurementOrPercent, ST_HpsMeasure, whose number counts half points). A border's width and
    /// space (ST_EighthPointMeasure, ST_PointMeasure), a count and hundredths of a letter or a line are bare numbers: with a unit they are no value.
    /// </summary>
    private static bool IsMeasure(string parent, string element, string attribute) => element switch
    {
        "tblW" or "tcW" or "tblInd" or "tblCellSpacing" => attribute == "w",
        "trHeight" or "sz" or "szCs" => attribute == "val",
        "tblpPr" => attribute is "leftFromText" or "rightFromText" or "topFromText" or "bottomFromText" or "tblpX" or "tblpY",
        "spacing" => parent == "rPr" ? attribute == "val" : attribute is "before" or "after" or "line",
        "ind" => attribute is "left" or "right" or "start" or "end" or "firstLine" or "hanging",
        _ => parent is "tblCellMar" or "tcMar" && attribute == "w",
    };

    /// <summary>A measure with its unit as the whole number Word writes, in twips, a letter's size in half points; anything else as it is.</summary>
    private static string InWhole(string parent, string element, string attribute, string value)
    {
        if (!IsMeasure(parent, element, attribute) || Measure.Match(value) is not { Success: true } match) return value;
        double twips = Decimal(match.Groups[1].Value) * (match.Groups[2].Value switch { "pt" => 20, "in" => 1440, "cm" => 1440 / 2.54, "mm" => 1440 / 25.4, _ => 240 });
        return Math.Round(element is "sz" or "szCs" ? twips / 10 : twips).ToString(CultureInfo.InvariantCulture);
    }
}
