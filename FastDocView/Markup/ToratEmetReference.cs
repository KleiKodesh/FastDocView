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

    // a name (letters, spaces, quotes), then chapter and verse: "ו-ז", "ו ז", "כ"ב, כ"ד"; numerals are Hebrew letters with optional quotes
    private static readonly Regex Shape = new(
        @"^\s*(?<name>[א-ת][א-ת'""׳״ ]*?)\s+(?<chapter>[א-ת'""׳״]{1,6})\s*(?:-|,|\s)\s*(?<verse>[א-ת'""׳״]{1,6})\s*[.:]?\s*$",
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
