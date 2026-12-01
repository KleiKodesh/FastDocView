using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Markup;

/// <summary>
/// How the Torat Emet program frames each part of a combined view (MixedDisplay), read from its own code (bh3.exe 2023-11, the routine that reads
/// [General] / [FileN]; strings "CommonPrefix", ":0%", ":1%", "&lt;span style=\"background-color:#%06x; color:#%06x; \"&gt;&lt;b&gt;&lt;small&gt;&amp;nbsp;%s&amp;nbsp;...")
/// and checked against every cached part page of toratemetfreeware.com/online (the Torah combined views, 2026-11-30):
/// <list type="bullet">
/// <item>Sizes: ":0%" in a Prefix / Suffix becomes the commentary size, ":1%" the translation size. Commentary = (10000 / ExtraZoomMainPerush) *
/// ExtraZoomPerush / 100, translation = commentary * ExtraZoomNikud / 100 (integer arithmetic; the program's defaults 180, 90, 125 give 49% and 61%,
/// as the site draws them). File1 with Zoom=0 ("user control") draws its verse in a span of ExtraZoomMainPerush (180%); every later part sits
/// inside it on the site, so a part's percent is of that span.</item>
/// <item>A part after File1 gets, after its Prefix, a title box - the Title without a leading "פירוש " / "תרגום ", on a background of the part's
/// colour mixed 30% toward the page background (white), in white, bold and small (MefareshNameDisplayMode, default 2) - and its text in the
/// part's colour (a span closed after the Suffix). A doubled apostrophe in Prefix / Suffix / Title is a double quote (רש''י = רש"י).</item>
/// <item>Colours: part N (1-based [FileN]) takes colour N-1 of a ten-colour list, the list repeated once (parts 12-18 = colours 1-7), black
/// after that. The program reads the list from its settings (TextColor2, 3, 4, 11, 5, 6, 7, 8, 9, 10; colour 0 = black for File1); the site was
/// written with different values for the 5th and 10th; the values below are the program's built-in defaults (187,125,11 and 18,162,173), which its export draws.</item>
/// <item>FONTn (the user's font n) and the invalid "color=#xxx" (an equals sign for the colon, dropped by the browser on the site) are dropped;
/// the HTML is never drawn raw: it goes through the web-archive renderer's sanitizer and the result is cut at a marker.</item>
/// </list>
/// </summary>
internal static class ToratEmetInterleaveFrame
{
    private const char Marker = '\uE000';

    /// <summary>The program's zoom settings ([General] ExtraZoomMainPerush / ExtraZoomPerush / ExtraZoomNikud), at their built-in defaults.</summary>
    public const int MainZoom = 180, CommentaryZoom = 90, TranslationZoom = 125;
    public static int CommentaryPercent => 10000 / MainZoom * CommentaryZoom / 100;
    public static int TranslationPercent => CommentaryPercent * TranslationZoom / 100;

    /// <summary>The part colours as the site draws them (index = part number - 2, repeated once).</summary>
    private static readonly (int R, int G, int B)[] Colors =
    [
        (51, 119, 204), (126, 26, 238), (27, 141, 92), (187, 125, 11), (180, 100, 180),
        (206, 99, 34), (117, 72, 176), (117, 72, 52), (76, 65, 107), (18, 162, 173),
    ];

    /// <summary>The colour of part <paramref name="index"/> (0-based [FileN] index; 0 = File1, black).</summary>
    public static (int R, int G, int B) ColorOf(int index) => index <= 0 ? (0, 0, 0) : index <= 10 ? Colors[index - 1] : index <= 17 ? Colors[index - 11] : (0, 0, 0);

    /// <summary>The title box's background: the part colour mixed 30% toward white (integer arithmetic: 51,119,204 -> #709fdb).</summary>
    public static string BoxBackground(int index)
    {
        (int r, int g, int b) = ColorOf(index);
        static int Mix(int c) => (c * 70 + 255 * 30) / 100;
        return "#" + Mix(r).ToString("x2") + Mix(g).ToString("x2") + Mix(b).ToString("x2");
    }

    /// <summary>The Title as the box shows it: a leading "פירוש " or "תרגום " removed, a doubled apostrophe a double quote.</summary>
    public static string BoxTitle(string title)
    {
        string text = title.Replace("''", "\"");
        foreach (string word in new[] { "פירוש ", "תרגום " }) text = text.Replace(word, "");
        return text;
    }

    /// <summary>":0%" / ":1%" (the program's size macros) as percents, a doubled apostrophe a double quote.</summary>
    public static string Expand(string html) => html.Replace("''", "\"")
        .Replace(":0%", ":" + CommentaryPercent.ToString(CultureInfo.InvariantCulture) + "%")
        .Replace(":1%", ":" + TranslationPercent.ToString(CultureInfo.InvariantCulture) + "%");

    private static readonly Regex StyleAttribute = new("style\\s*=\\s*(\"[^\"]*\"|'[^']*')", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>
    /// The HTML before and after the text of part <paramref name="index"/>: Prefix, title box and colour span (not for File1), then Suffix and the
    /// colour span's end; sanitized (the sanitizer closes what stays open).
    /// </summary>
    public static (string before, string after) Build(int index, string title, string prefix, string suffix, int number = 0)
    {
        string before = MapStyles(Expand(prefix)), after = MapStyles(Expand(suffix));
        if (index > 0)
        {
            int colorIndex = number > 1 ? number - 1 : index;        // the part's colour is by its [FileN] number (a book with [File1] [File2] [File4] draws the third part as File4)
            (int r, int g, int b) = ColorOf(colorIndex);
            before += "<span style=\"background-color:" + BoxBackground(colorIndex) + ";color:#ffffff\"><b><small>&nbsp;" + Escape(BoxTitle(title)) + "&nbsp;</small></b></span>&nbsp;"
                    + "<span style=\"color:rgb(" + r + "," + g + "," + b + ")\">";
            after += "</span>";
        }
        if (before.Length == 0 && after.Length == 0) return ("", "");
        string html = MarkupBlockRenderer.Render("", before + Marker + after);
        int at = html.IndexOf(Marker);
        return at < 0 ? (html, "") : (html.Substring(0, at), html.Substring(at + 1));
    }

    /// <summary>CommonPrefix / CommonSuffix / CommonMiddle: the same expansion and sanitizer, as one piece of HTML.</summary>
    public static string BuildCommon(string html) => html.Length == 0 ? "" : MarkupBlockRenderer.Render("", MapStyles(Expand(html)));

    /// <summary>True when the HTML ends with a line break (br or p), ignoring end tags and white space after it: the next part starts a new line.</summary>
    public static bool EndsWithBreak(string html)
    {
        int end = html.Length;
        while (true)
        {
            while (end > 0 && char.IsWhiteSpace(html[end - 1])) end--;
            if (end == 0 || html[end - 1] != '>') return false;
            int open = html.LastIndexOf('<', end - 1);
            if (open < 0) return false;
            string tag = html.Substring(open, end - open).ToLowerInvariant();
            if (tag.StartsWith("</", StringComparison.Ordinal) && !tag.StartsWith("</p", StringComparison.Ordinal)) { end = open; continue; }
            return Regex.IsMatch(tag, "^</?(br|p)\\b");
        }
    }

    internal static string MapStyles(string html) => StyleAttribute.Replace(html, match =>
    {
        string quoted = match.Groups[1].Value;
        var css = new StringBuilder();
        foreach (string declaration in quoted.Substring(1, quoted.Length - 2).Split(';'))
        {
            int separator = declaration.IndexOf(':');
            if (separator <= 0) continue;                          // "color=#3377cc": invalid CSS, the browser drops it on the site
            string name = declaration.Substring(0, separator).Trim().ToLowerInvariant();
            string value = declaration.Substring(separator + 1).Trim();
            if (value.Length == 0) continue;
            if (Regex.IsMatch(value, "^(FONT|COLOR)\\d+$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)) continue;
            if (name == "font-family") continue;                   // the user's fonts: our page font stays
            if (name == "font-size" && value.EndsWith("%", StringComparison.Ordinal)
                && (!double.TryParse(value.Substring(0, value.Length - 1).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent) || percent < 1 || percent > 400)) continue;
            css.Append(name).Append(':').Append(value).Append(';');
        }
        return "style=\"" + css.ToString().Replace("\"", "") + "\"";
    });

    private static string Escape(string text) => text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");
}
