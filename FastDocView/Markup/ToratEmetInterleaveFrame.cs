using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Markup;

/// <summary>
/// The HTML an interleave source is framed with (its Prefix before the verse, its Suffix after it; CommonPrefix / CommonSuffix / CommonMiddle
/// around and between the parts of a verse). Never drawn raw: Prefix + a marker + Suffix go through the web-archive renderer's sanitizer
/// (<see cref="MarkupBlockRenderer.Render(string, string, bool, WebArchiveStylesheet?)"/>: no script, no event handler, no unsafe URL, inline
/// style through <see cref="WebArchiveStylesheet.SanitizeInline"/>; the open span is closed), and the result is cut at the marker.
/// The original program's style placeholders are mapped first (inferred from the 93 Books files, no documentation found):
/// <c>color=#xxx</c> (an equals sign for the colon in every file) is read as <c>color:</c>; <c>font-family:FONTn</c> (the user's font n of
/// the original program) and <c>color:COLORn</c> are dropped (our page font stays); <c>font-size</c> under 50% (0% and 1% in the files:
/// a relative step of the original, never invisible text) is dropped; 50%-400% is kept.
/// </summary>
internal static class ToratEmetInterleaveFrame
{
    private const char Marker = '\uE000';

    private static readonly Regex StyleAttribute = new("style\\s*=\\s*(\"[^\"]*\"|'[^']*')", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    public static (string before, string after) Build(string prefix, string suffix)
    {
        if (prefix.Length == 0 && suffix.Length == 0) return ("", "");
        string fragment = MapStyles(prefix) + Marker + MapStyles(suffix);
        string html = MarkupBlockRenderer.Render("", fragment);
        int at = html.IndexOf(Marker);
        return at < 0 ? (html, "") : (html.Substring(0, at), html.Substring(at + 1));
    }

    internal static string MapStyles(string html) => StyleAttribute.Replace(html, match =>
    {
        string quoted = match.Groups[1].Value;
        var css = new StringBuilder();
        foreach (string declaration in quoted.Substring(1, quoted.Length - 2).Split(';'))
        {
            int separator = declaration.IndexOfAny([':', '=']);
            if (separator <= 0) continue;
            string name = declaration.Substring(0, separator).Trim().ToLowerInvariant();
            string value = declaration.Substring(separator + 1).Trim();
            if (value.Length == 0) continue;
            if (Regex.IsMatch(value, "^(FONT|COLOR)\\d+$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)) continue;
            if (name == "font-size" && value.EndsWith("%", StringComparison.Ordinal)
                && double.TryParse(value.Substring(0, value.Length - 1).Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double percent)
                && (percent < 50 || percent > 400)) continue;
            css.Append(name).Append(':').Append(value).Append(';');
        }
        return "style=\"" + css.ToString().Replace("\"", "") + "\"";
    });
}
