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
        ["tblBorders"] = Sides, ["tcBorders"] = Sides, ["tblCellMar"] = Margins, ["tcMar"] = Margins,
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
        string? made = Element(xml!, tags, 0, "w:", null);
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
        string[] names = Children[tags[at].LocalName];
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, at))
        {
            string name = tags[child].LocalName;
            if (tags[child].Prefix != prefix || Array.IndexOf(names, name) < 0 || name != "tblStylePr" && held.Exists(one => one.Name == name)) continue;
            if (Element(xml, tags, child, prefix, styleOf) is { } element && !(name == "tblStylePr" && held.Exists(one => TypeOf(one.Xml) == TypeOf(element)))) held.Add((name, element));
        }
        return [.. held.OrderBy(one => Array.IndexOf(names, one.Name))];
    }

    private static string TypeOf(string part) => part.Substring(0, part.IndexOf('>'));

    private static string? Element(string xml, List<DocxEditXmlTag> tags, int at, string prefix, Func<string, string?>? styleOf)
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
            else if (!IsValue(name, own, value)) { if (own is "val" or "type" or "hRule") return null; continue; }
            if (!written.Add(own)) return null;
            element.Append(" w:").Append(own).Append("=\"").Append(DocxEditXmlText.EscapeAttribute(value)).Append('"');
        }
        if (!Children.ContainsKey(name))
            return written.Contains("val") || IsToggle(name) || written.Count > 0 && !(name is "shd" or "u" or "color" || IsLine(name, tags, at)) ? element.Append("/>").ToString() : null;
        if (name == "tblStylePr" && !written.Contains("type")) return null;
        List<(string Name, string Xml)> held = Held(xml, tags, at, prefix, styleOf);
        return held.Count == 0 ? null : element.Append('>').Append(string.Concat(held.Select(one => one.Xml))).Append("</w:").Append(name).Append('>').ToString();
    }

    /// <summary>A side of a border, which has to say its line; a margin's names are the same.</summary>
    private static bool IsLine(string name, List<DocxEditXmlTag> tags, int at)
    {
        if (Array.IndexOf(Sides, name) < 0) return false;
        while (--at >= 0) if (tags[at].LocalName is "tblBorders" or "tcBorders" or "tblCellMar" or "tcMar") return tags[at].LocalName is "tblBorders" or "tcBorders";
        return false;
    }

    private static bool IsToggle(string name) => name is "semiHidden" or "unhideWhenUsed" or "qFormat" or "keepNext" or "keepLines" or "pageBreakBefore" or "widowControl" or "bidi" or "contextualSpacing"
        or "b" or "bCs" or "i" or "iCs" or "caps" or "smallCaps" or "strike" or "rtl" or "cs" or "bidiVisual" or "cantSplit" or "tblHeader" or "hidden" or "noWrap" or "tcFitText" or "hideMark";

    private static readonly Regex Number = new(@"\A-?\d{1,7}\z", RegexOptions.Compiled), Width = new(@"\A-?\d{1,7}(\.\d{1,3})?(%|pt|cm|mm|in|pc|pi)?\z", RegexOptions.Compiled),
        Hex = new(@"\A[0-9A-Fa-f]{1,8}\z", RegexOptions.Compiled), Color = new(@"\A(auto|[0-9A-Fa-f]{6})\z", RegexOptions.Compiled),
        Pattern = new(@"\A(nil|clear|solid|pct(5|10|12|15|20|25|30|35|37|40|45|50|55|60|62|65|70|75|80|85|87|90|95)|(horz|vert|reverseDiag|diag|thinHorz|thinVert|thinReverseDiag|thinDiag)Stripe|(horz|diag|thinHorz|thinDiag)Cross)\z", RegexOptions.Compiled),
        Underline = new(@"\A(single|double|thick|dotted|dottedHeavy|dash|dashedHeavy|dashLong|dashLongHeavy|dotDash|dashDotHeavy|dotDotDash|dashDotDotHeavy|wave|wavyHeavy|wavyDouble)\z", RegexOptions.Compiled),
        Part = new(@"\A(wholeTable|firstRow|lastRow|firstCol|lastCol|band[12](Vert|Horz)|[ns][ew]Cell)\z", RegexOptions.Compiled), Font = new(@"\A(major|minor)(EastAsia|Bidi|Ascii|HAnsi)\z", RegexOptions.Compiled),
        // (the lines of ST_Border; its pictures, which are for a page's border, are none in a table)
        Line = new(@"\A(nil|none|single|thick|double|dotted|dashed|dotDash|dotDotDash|triple|(thinThick|thickThin|thinThickThin)(Small|Medium|Large)Gap|wave|doubleWave|dashSmallGap|dashDotStroked|threeDEmboss|threeDEngrave|outset|inset)\z", RegexOptions.Compiled);

    /// <summary>Whether an attribute of that element may have the value (the simple types of wml.xsd).</summary>
    private static bool IsValue(string element, string attribute, string value) => attribute switch
    {
        "val" => element switch
        {
            "tblCaption" or "tblDescription" => value.Length <= 4096,
            "tblOverlap" => value is "never" or "overlap",
            "jc" => value is "left" or "center" or "right" or "start" or "end" || value == "both",
            "name" or "basedOn" => value.Length is > 0 and <= 255,
            "spacing" or "sz" or "szCs" => Width.IsMatch(value),
            "uiPriority" => Number.IsMatch(value),
            "color" => Color.IsMatch(value),
            "u" => value is "none" or "words" || Underline.IsMatch(value),
            "vertAlign" => value is "baseline" or "superscript" or "subscript",
            "shd" => Pattern.IsMatch(value),
            "trHeight" => Width.IsMatch(value),
            "tblStyleRowBandSize" or "tblStyleColBandSize" => Number.IsMatch(value),
            "tblLook" => Hex.IsMatch(value),
            "textDirection" => value is "lrTb" or "tbRl" or "btLr" or "lrTbV" or "tbRlV" or "tbLrV" or "tb" or "rl" or "lr" or "tbV" or "rlV" or "lrV",
            "vAlign" => value is "top" or "center" or "both" or "bottom",
            _ when IsToggle(element) => IsOnOff(value),
            _ => Line.IsMatch(value),
        },
        "w" => Width.IsMatch(value),
        "type" => element == "style" ? value == "table" : element == "tblStylePr" ? Part.IsMatch(value) : element == "tblLayout" ? value is "fixed" or "autofit" : value is "nil" or "pct" or "dxa" or "auto",
        "hRule" => value is "auto" or "exact" or "atLeast",
        "styleId" => element == "style" && value.Length is > 0 and <= 255,
        "customStyle" => element == "style" && IsOnOff(value),
        "before" or "after" or "line" or "left" or "right" or "start" or "end" or "firstLine" or "hanging" => element is "spacing" or "ind" && Width.IsMatch(value),
        "beforeLines" or "afterLines" or "leftChars" or "rightChars" or "startChars" or "endChars" or "firstLineChars" or "hangingChars" => element is "spacing" or "ind" && Number.IsMatch(value),
        "beforeAutospacing" or "afterAutospacing" => element == "spacing" && IsOnOff(value),
        "lineRule" => value is "auto" or "exact" or "atLeast",
        "ascii" or "hAnsi" or "eastAsia" or "cs" => element == "rFonts" && value.Length is > 0 and <= 64,
        "asciiTheme" or "hAnsiTheme" or "eastAsiaTheme" or "cstheme" => element == "rFonts" && Font.IsMatch(value),
        "sz" or "space" => Number.IsMatch(value) && value[0] != '-',
        "color" or "fill" => Color.IsMatch(value),
        "shadow" or "frame" or "firstRow" or "lastRow" or "firstColumn" or "lastColumn" or "noHBand" or "noVBand" => IsOnOff(value),
        "themeTint" or "themeShade" or "themeFillTint" or "themeFillShade" => Hex.IsMatch(value) && value.Length <= 2,
        "themeColor" or "themeFill" => value is "dark1" or "light1" or "dark2" or "light2" or "accent1" or "accent2" or "accent3" or "accent4" or "accent5" or "accent6" or "hyperlink" or "followedHyperlink"
            or "none" or "background1" or "text1" or "background2" or "text2",
        "leftFromText" or "rightFromText" or "topFromText" or "bottomFromText" or "tblpX" or "tblpY" => element == "tblpPr" && Width.IsMatch(value),
        "horzAnchor" or "vertAnchor" => value is "margin" or "page" or "text",
        "tblpXSpec" or "tblpYSpec" => value is "left" or "center" or "right" or "inside" or "outside" or "inline" or "top" or "bottom",
        _ => false,
    };

    private static bool IsOnOff(string value) => value is "0" or "1" or "true" or "false" or "on" or "off";
}
