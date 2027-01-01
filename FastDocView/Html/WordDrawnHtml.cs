using System.Text.RegularExpressions;

namespace FastDocView.Html;

/// <summary>What of the HTML a renderer wrote is seen: a hidden run's text is in it too.</summary>
internal static class WordDrawnHtml
{
    /// <summary>
    /// Whether anything of whole elements is seen: all is, but a hidden run's element, and one that only holds others (<see cref="HoldsOnly"/>) and has no letter in it - an empty control, a bookmark. An empty
    /// text box, a line, a page break are seen without a letter. The page tells the same (notebookDomText.ts drawnIn).
    /// </summary>
    public static bool DrawsSomething(string html)
    {
        int depth = 0, hiddenAt = -1;
        for (int at = 0; at < html.Length;)
        {
            if (html[at] != '<')
            {
                if (hiddenAt < 0) return true;
                at = html.IndexOf('<', at);
                if (at < 0) return false;
            }
            Match tag = DrawnTag.Match(html, at);
            at += tag.Length;
            if (tag.Groups["shut"].Success) { if (--depth == hiddenAt) hiddenAt = -1; continue; }
            if (hiddenAt < 0 && tag.Value.IndexOf(HiddenCss, StringComparison.Ordinal) >= 0) hiddenAt = depth;
            string name = tag.Groups["name"].Value;
            if (hiddenAt < 0 && !HoldsOnly(name, tag.Value)) return true;
            if (!tag.Groups["empty"].Success && name is not ("br" or "img" or "wbr" or "input" or "hr")) depth++;
            else if (hiddenAt == depth) hiddenAt = -1;
        }
        return false;
    }
    /// <summary>An element that shows nothing by itself: a run's, a link's, a field's, a place's, a bookmark's.</summary>
    private static bool HoldsOnly(string name, string tag) => name is "a" or DocxHtml.DocxBlockHtmlRenderer.PlaceElement or "wbr" || name == "span" && (tag.IndexOf(" class=\"", StringComparison.Ordinal) < 0 || HoldingClass.IsMatch(tag));
    private static readonly Regex HoldingClass = new("\\sclass=\"(?:(?:bookmark|mark-line|(?:after-)?justified-lines|range-field|field-[\\w-]+)(?: |(?=\")))+\"", RegexOptions.CultureInvariant);
    /// <summary>In the style of a hidden run (<see cref="WordRunFormatting.IsHidden"/>).</summary>
    public const string HiddenCss = "display:none";
    private static readonly Regex DrawnTag = new("\\G<(?<shut>/)?(?<name>[A-Za-z][\\w-]*)[^>]*?(?<empty>/)?>", RegexOptions.CultureInvariant);
}
