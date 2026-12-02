using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Markup;

/// <summary>
/// A Torat Emet cross-book reference: the text a book's runtime-link markers (#rlp / #rls, default "(=" "=)") enclose, such as
/// "דברים ו-ז" or "שמות כ''ב כ''ד": a book name, a chapter and a verse in Hebrew numerals. The program links it to that book's
/// chapter heading and verse label: "#bm:&lt;UniqueId&gt;-#&lt;book&gt; פרק-&lt;chapter&gt;-{&lt;verse&gt;}!" (its exported pages hold 91,342 such
/// links). The book is found by the host (the library's book whose title is the name); this class only reads the reference and
/// writes the link: <c>#torat-emet:&lt;book&gt;/&lt;anchor&gt;</c>, the anchor being the program's ("דברים פרק-ו-{ז}", <see cref="MarkupWindowedDocument.FindBookmark"/>).
/// </summary>
public static class ToratEmetReference
{
    public const string LinkPrefix = "#torat-emet:";

    /// <summary>A link to a book by its UniqueId: <c>#torat-emet-id:&lt;UniqueId&gt;/&lt;anchor&gt;</c> (the program's "#bm:&lt;UniqueId&gt;-#&lt;anchor&gt;").</summary>
    public const string IdLinkPrefix = "#torat-emet-id:";

    // the program's export marker before a link's text: "<!--exa" / "<!--exb" and the target "<n>|bm:<UniqueId>-#<anchor>|" in the book's code page, each byte as two letters A-P (low nibble first)
    private static readonly Regex ExportMarker = new("<!--ex[ab](?<code>(?:[A-P]{2})+)-->", RegexOptions.CultureInvariant);

    /// <summary>
    /// A line's export markers as links: the text after a "bm:" marker (to the next marker or the end of the line) is the link text, as the program's pages draw it
    /// (<c>&lt;a href="#bm:0001161-#..."&gt;</c>); a marker of another kind ("145||") and its text are left as they were (the marker is a comment).
    /// </summary>
    public static string ApplyExportMarkers(string text)
    {
        if (text.IndexOf("<!--ex", StringComparison.Ordinal) < 0) return text;
        MatchCollection markers = ExportMarker.Matches(text);
        if (markers.Count == 0) return text;
        var result = new StringBuilder(text.Length + 64);
        int done = 0;
        for (int i = 0; i < markers.Count; i++)
        {
            Match marker = markers[i];
            string? href = ExportTarget(marker.Groups["code"].Value);
            if (href is null) continue;
            int end = i + 1 < markers.Count ? markers[i + 1].Index : text.Length, start = marker.Index + marker.Length;
            result.Append(text, done, marker.Index - done);
            int linkEnd = end;
            while (linkEnd > start && text[linkEnd - 1] is '\r' or '\n') linkEnd--;     // the line's break stays outside the link
            result.Append("<a href=\"").Append(href).Append("\">").Append(text, start, linkEnd - start).Append("</a>");
            done = linkEnd;
        }
        return result.Append(text, done, text.Length - done).ToString();
    }

    private static string? ExportTarget(string code)
    {
        var bytes = new byte[code.Length / 2];
        for (int i = 0; i < bytes.Length; i++) bytes[i] = (byte)(((code[2 * i + 1] - 'A') << 4) | (code[2 * i] - 'A'));
        string target = MarkupTextEncoding.FromCodePage(MarkupTextEncoding.HebrewWindows).GetString(bytes);
        int at = target.IndexOf("|bm:", StringComparison.Ordinal);
        if (at < 0) return null;
        string rest = target.Substring(at + 4).TrimEnd('|');
        int hash = rest.IndexOf("-#", StringComparison.Ordinal);
        if (hash <= 0 || hash + 2 >= rest.Length) return null;
        string id = rest.Substring(0, hash);
        foreach (char c in id) if (c is < '0' or > '9') return null;
        return IdLinkPrefix + id + "/" + Uri.EscapeDataString(rest.Substring(hash + 2));
    }

    /// <summary>The UniqueId and the anchor of a link <see cref="ApplyExportMarkers"/> wrote; false for any other href.</summary>
    public static bool TryReadId(string href, out int uniqueId, out string anchor)
    {
        uniqueId = 0; anchor = "";
        if (!href.StartsWith(IdLinkPrefix, StringComparison.Ordinal)) return false;
        string rest = href.Substring(IdLinkPrefix.Length);
        int slash = rest.IndexOf('/');
        if (slash <= 0 || !int.TryParse(rest.Substring(0, slash), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out uniqueId)) return false;   // a string: net48 has no span overload
        anchor = Uri.UnescapeDataString(rest.Substring(slash + 1));
        return anchor.Length > 0;
    }

    // a name (letters, spaces, quotes), then chapter and verse: "ו-ז", "ו ז", "כ"ב, כ"ד", "יג-ח/ז" (the link is to the first verse); numerals are Hebrew letters with optional quotes
    private static readonly Regex Shape = new(
        @"^\s*(?<name>[א-ת][א-ת'""׳״ ]*?)\s+(?<chapter>[א-ת'""׳״]{1,6})\s*(?:-|,|\s)\s*(?<verse>[א-ת'""׳״]{1,6})(?:\s*/\s*[א-ת'""׳״]{1,6})*\s*[.:]?\s*$",
        RegexOptions.CultureInvariant);

    /// <summary>The link of a reference's text (tags and nikud ignored), or null when it is no book-chapter-verse reference.</summary>
    public static string? LinkOf(string text)
    {
        string plain = Plain(text);
        Match match = Shape.Match(plain);
        if (!match.Success) return null;
        string name = Collapse(match.Groups["name"].Value);
        string chapter = Numeral(match.Groups["chapter"].Value), verse = Numeral(match.Groups["verse"].Value);
        if (name.Length == 0 || chapter.Length == 0 || verse.Length == 0) return null;
        string anchor = name + " פרק-" + chapter + "-{" + verse + "}";     // "<book> פרק-<chapter>-{<verse>}"
        return LinkPrefix + Uri.EscapeDataString(name) + "/" + Uri.EscapeDataString(anchor);
    }

    /// <summary>The book name and the anchor of a link this class wrote; false for any other href.</summary>
    public static bool TryRead(string href, out string book, out string anchor)
    {
        book = anchor = "";
        if (!href.StartsWith(LinkPrefix, StringComparison.Ordinal)) return false;
        string rest = href.Substring(LinkPrefix.Length);
        int slash = rest.IndexOf('/');
        if (slash <= 0) return false;
        book = Uri.UnescapeDataString(rest.Substring(0, slash));
        anchor = Uri.UnescapeDataString(rest.Substring(slash + 1));
        return book.Length > 0 && anchor.Length > 0;
    }

    /// <summary>A numeral without its quote marks (gershayim / geresh, ASCII or Hebrew); empty when no letter is left.</summary>
    private static string Numeral(string text)
    {
        var letters = new StringBuilder(text.Length);
        foreach (char c in text) if (c is >= 'א' and <= 'ת') letters.Append(c);
        return letters.Length <= 4 ? letters.ToString() : "";
    }

    /// <summary>The text without tags and nikud / cantillation marks, a doubled apostrophe a double quote.</summary>
    private static string Plain(string text)
    {
        var plain = new StringBuilder(text.Length);
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c == '<') { int close = text.IndexOf('>', i + 1); if (close > i) { i = close; continue; } }
            if (c is >= '֑' and <= 'ׇ' && c != '־') continue;
            plain.Append(c);
        }
        return plain.ToString().Replace("''", "\"").Replace("&nbsp;", " ");
    }

    private static string Collapse(string text) => string.Join(" ", text.Split([' '], StringSplitOptions.RemoveEmptyEntries));
}
