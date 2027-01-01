using System.Text;

namespace FastDocView.Html;

/// <summary>
/// A picture with nothing written beside it in its line: the line is as high as the picture, whatever the size of the paragraph's mark (LibreOffice porlay.cxx SwLineLayout::CalcLine: the greatest height of the
/// line's portions, and the mark is none; Word 16 the same, scripts/word-picture-line-probe.ps1). On the baseline it would have the room below it that the mark's font takes there; it stands on the line's
/// bottom, as a drawn shape does (<see cref="WordShapeHtml"/>). With text beside it, it stays on the baseline.
/// A line here ends at a break or the paragraph's end: where the browser ends one between a picture and its text is not known. Work: one pass over the HTML of a block that holds a picture.
/// </summary>
internal static class WordPictureLines
{
    private const string Style = "vertical-align:bottom;";

    public static string Mark(string html)
    {
        if (html.IndexOf("class=\"word-picture", StringComparison.Ordinal) < 0) return html;
        var pictures = new List<int>();                             // where the styles of the line's pictures begin
        var alone = new List<int>();
        bool hasMore = false;
        void EndLine()
        {
            if (!hasMore) alone.AddRange(pictures);
            pictures.Clear();
            hasMore = false;
        }
        for (int at = 0; at < html.Length;)
        {
            if (html[at] != '<')
            {
                if (html[at] is not (' ' or '\t' or '\n' or '\r')) hasMore = true;
                at++;
                continue;
            }
            int end = html.IndexOf('>', at);
            if (end < 0) break;
            string name = WordWholeWords.NameAt(html, at), tag = html.Substring(at, end - at);
            switch (name)
            {
                case "br": EndLine(); break;
                case "svg": at = EndOf(html, at, "</svg>"); continue;           // a picture's effects: no part of the line (a shape's own stands in its span)
                case "span" or "img" when IsOutOfLine(tag): at = name == "img" ? end + 1 : WordWholeWords.EndOfSpan(html, at); continue;
                case "span" or "img" when tag.Contains("class=\"word-picture") && !tag.Contains("word-picture-bullet"):
                    if (tag.IndexOf(" style=\"", StringComparison.Ordinal) is var style and >= 0) pictures.Add(at + style + " style=\"".Length);
                    at = name == "img" ? end + 1 : WordWholeWords.EndOfSpan(html, at);
                    continue;
                case "span" when tag.Contains("word-shape"): at = WordWholeWords.EndOfSpan(html, at); continue;      // it stands on the line's bottom already
                case "span" when tag.Contains("text-box") || tag.Contains("list-marker"): hasMore = true; at = WordWholeWords.EndOfSpan(html, at); continue;
                case "span" or "/span" or "a" or "/a" or "ins" or "/ins" or "bdi" or "/bdi" or "bdo" or "/bdo": break;
                case DocxHtml.DocxBlockHtmlRenderer.PlaceElement or "/" + DocxHtml.DocxBlockHtmlRenderer.PlaceElement: break;       // a place the caret can stand at in a page that is edited: nothing is drawn there
                case "p" or "/p" or "div" or "/div" or "table" or "/table" or "tr" or "/tr" or "td" or "/td" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6" or "/h1" or "/h2" or "/h3" or "/h4" or "/h5" or "/h6": EndLine(); break;
                default: hasMore = true; break;                                 // a formula, a ruby and what else is drawn in a line
            }
            at = end + 1;
        }
        EndLine();
        if (alone.Count == 0) return html;
        var marked = new StringBuilder(html, html.Length + alone.Count * Style.Length);
        for (int i = alone.Count - 1; i >= 0; i--) marked.Insert(alone[i], Style);
        return marked.ToString();
    }

    /// <summary>Beside the text or on the page: in no line.</summary>
    private static bool IsOutOfLine(string tag) => tag.Contains("float:left") || tag.Contains("float:right") || tag.Contains("position:absolute") || tag.Contains("--page-top:") || tag.Contains("display:block");

    private static int EndOf(string html, int at, string close) => html.IndexOf(close, at, StringComparison.Ordinal) is var found and >= 0 ? found + close.Length : html.Length;
}
