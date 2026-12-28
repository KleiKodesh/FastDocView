using System.Text;

namespace FastDocView.Html;

/// <summary>
/// A run that draws nothing gets no element: an empty inline element is as high as its own size in the browser, and made the line it stands in as high as that. In LibreOffice it is
/// no part of the line: the import adds text only for a w:t and what else is a character (writerfilter OOXMLFastContextHandler::text, DomainMapper_Impl::appendTextPortion), and a
/// line is as high as its portions (porlay.cxx SwLineLayout::CalcLine; a bookmark's portion is passed over there). Word 16 gives the line no more height either (scripts/word-empty-runs-probe.ps1).
/// The file keeps the run. (In a .docx paragraph that draws nothing one stays, for the page to type in: DocxBlockHtmlRenderer.AppendTypedLook.)
/// </summary>
internal static class WordEmptyRunHtml
{
    private const string BookmarkOpen = "<span class=\"bookmark\"", BookmarkClose = "></span>";

    /// <summary>Where the marks begin that end the html, of what draws nothing but has a place in the text (DocxBlockHtmlRenderer.PlaceElement): they are nothing drawn. The html's end without any.</summary>
    public static int PlacesAtEnd(StringBuilder html)
    {
        for (int at = html.Length; ;)
            if (at >= WordLastLineHtml.PlaceClose.Length && Matches(html, at - WordLastLineHtml.PlaceClose.Length, WordLastLineHtml.PlaceClose)) at -= WordLastLineHtml.PlaceClose.Length;
            else if (at >= WordLastLineHtml.PlaceOpen.Length && Matches(html, at - WordLastLineHtml.PlaceOpen.Length, WordLastLineHtml.PlaceOpen)) at -= WordLastLineHtml.PlaceOpen.Length;
            else return at;
    }

    /// <summary>Whether <paramref name="openTags"/> end the html at <paramref name="end"/>: nothing was drawn in the elements they opened.</summary>
    public static bool EndsWith(StringBuilder html, int end, string openTags)
    {
        int at = end - openTags.Length;
        return at >= 0 && Matches(html, at, openTags);
    }

    /// <summary>Closes the span opened at <paramref name="openedAt"/>, its content from <paramref name="contentAt"/> on: taken out when that is nothing, or bookmarks alone (they stay).</summary>
    public static void CloseSpan(StringBuilder html, int openedAt, int contentAt)
    {
        int at = contentAt;
        while (at < html.Length && Matches(html, at, BookmarkOpen))
        {
            while (html[at] != '>') at++;      // (the name is encoded)
            if (!Matches(html, at, BookmarkClose)) break;
            at += BookmarkClose.Length;
        }
        if (at == html.Length) html.Remove(openedAt, contentAt - openedAt); else html.Append("</span>");
    }

    private static bool Matches(StringBuilder html, int at, string text)
    {
        if (at + text.Length > html.Length) return false;
        for (int i = 0; i < text.Length; i++) if (html[at + i] != text[i]) return false;
        return true;
    }
}
