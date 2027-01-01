using System.Globalization;
using System.Text;

namespace FastDocView.Html;

/// <summary>
/// Whether the words of a block beside a floating object stay whole. The page breaks a word wider than its line between its letters (overflow-wrap: anywhere),
/// and the line it goes by is the gap beside the object: every word wider than the gap was cut there. LibreOffice puts such a word below the object, whole
/// (portxt.cxx SwTextPortion::Format_, case B2), and so does Word. In CSS that is overflow-wrap: normal, which lets a word wider than the whole column run
/// over it; so a paragraph that may be beside an object is marked data-whole-words only when each of its words surely fits its lines (the stylesheet does the rest).
/// "small": they fit a narrow window's lines too, for the flow view, whose column narrows with its window.
/// What cannot be judged from the HTML is not marked and breaks as everywhere else. An object's text stands in its own block alone (every view draws a block
/// as a formatting context of its own), so a block without one is not looked at further. Work: one pass over the HTML of a block that holds an object.
/// </summary>
internal static class WordWholeWords
{
    private const string Attribute = " data-whole-words", SmallAttribute = " data-whole-words=\"small\"";
    /// <summary>The narrowest lines (points) the flow view's words are kept whole for.</summary>
    public const double SmallWidthPt = 160;

    /// <summary>Whether the block holds an object the text goes around.</summary>
    public static bool HasObject(string html) => html.IndexOf("float:left", StringComparison.Ordinal) >= 0 || html.IndexOf("float:right", StringComparison.Ordinal) >= 0;

    /// <summary>The block with its paragraphs marked; <paramref name="columnWidthPt"/>: the text column of its section;
    /// <paramref name="documentRun"/>: the look the stylesheet gives text that states none (<see cref="WordDocumentHtmlStylesheet.Build"/>).</summary>
    public static string Mark(string html, double columnWidthPt, WordRunFormatting documentRun)
    {
        if (columnWidthPt <= 0 || !HasObject(html)) return html;
        Look unstated = new(documentRun.EffectiveFontSizeHalfPoints > 0 ? documentRun.EffectiveFontSizeHalfPoints / 2.0 : WordDocumentHtmlStylesheet.UnstatedFontSizePt, 0,
                            WordFontMetrics.Of(documentRun.EffectiveFontName));
        StringBuilder? marked = null;
        int copied = 0, tables = 0;
        for (int at = html.IndexOf('<'); at >= 0; at = at < html.Length ? html.IndexOf('<', at) : -1)
        {
            int end = html.IndexOf('>', at);
            if (end < 0) break;
            string name = NameAt(html, at);
            if (name == "table") tables++;                          // a cell's width is not known here
            else if (name == "/table") tables--;
            else if (tables == 0 && (name == "p" || name == "div" && html.IndexOf("class=\"word-paragraph-block\"", at, end - at, StringComparison.Ordinal) >= 0))
            {
                double widest = WidestWord(html, at, name, unstated, columnWidthPt, out int close, out double lineWidth);
                if (widest <= lineWidth)
                {
                    marked ??= new StringBuilder(html.Length + 32);
                    marked.Append(html, copied, end - copied).Append(widest <= lineWidth - columnWidthPt + SmallWidthPt ? SmallAttribute : Attribute);
                    copied = end;
                }
                at = close;
                continue;
            }
            at = end + 1;
        }
        return marked is null ? html : marked.Append(html, copied, html.Length - copied).ToString();
    }

    private readonly record struct Look(double SizePt, double SpacingPt, WordFontMetrics? Face);

    /// <summary>
    /// No less than the width of the paragraph's widest word (points), +infinity where the HTML does not tell. A word is all that stands between two spaces: the places
    /// inside it where a line may also end (after a hyphen or a slash, between two Chinese characters, at a soft hyphen or a zero-width space) are not looked for.
    /// </summary>
    /// <param name="lineWidthPt">The width of the narrowest of the paragraph's lines without an object.</param>
    private static double WidestWord(string html, int start, string paragraph, Look look, double columnWidthPt, out int close, out double lineWidthPt)
    {
        double widest = 0, word = 0;
        bool isKnown = true;
        int alphabet = 0;                                           // the last letter's
        lineWidthPt = columnWidthPt;
        var open = new Stack<(string name, Look look)>();
        for (int at = start; ;)
        {
            if (at >= html.Length) { close = html.Length; return double.PositiveInfinity; }
            char c = html[at];
            if (c == '<')
            {
                int end = html.IndexOf('>', at);
                if (end < 0) { close = html.Length; return double.PositiveInfinity; }
                string name = NameAt(html, at);
                if (name.StartsWith("/", StringComparison.Ordinal))
                {
                    if (open.Count == 0 || open.Peek().name != name.Substring(1)) isKnown = false;
                    else look = open.Pop().look;
                    if (name.Length == paragraph.Length + 1 && string.CompareOrdinal(name, 1, paragraph, 0, paragraph.Length) == 0)
                    {
                        close = end + 1;
                        return isKnown ? Math.Max(widest, word) : double.PositiveInfinity;
                    }
                }
                else if (name is "img" or "br") { }                 // (a line may end beside a picture and does at a break: the word is taken as going on)
                else
                {
                    string tag = html.Substring(at, end - at);
                    if (name == "span" && IsBox(tag))               // an object or a box in the line: its text has lines of its own
                    {
                        at = EndOfSpan(html, at);
                        continue;
                    }
                    open.Push((name, look));
                    if (at == start) lineWidthPt -= Taken(StyleOf(tag), ref isKnown);
                    else if (name is not ("span" or "a" or "ins" or "del" or "b" or "i" or "u" or "s" or "strong" or "em" or "small" or "sup" or "sub" or "bdi" or "bdo" or DocxHtml.DocxBlockHtmlRenderer.PlaceElement)) isKnown = false;
                    isKnown &= Apply(StyleOf(tag), isParagraph: at == start, ref look);
                }
                at = end + 1;
                continue;
            }
            if (c is ' ' or '\t' or '\n' or '\r')
            {
                widest = Math.Max(widest, word);
                word = 0;
                at++;
                continue;
            }
            int length = 1;
            double letters = LettersOf(c);
            if (c == '&' && html.IndexOf(';', at, Math.Min(10, html.Length - at)) is var last and > 0)
            {
                length = last - at + 1;
                letters = html[at + 1] == '#' ? 2 : 1;
            }
            // a mark stands over its letter; alone at the word's start, or behind a letter of another alphabet (a Hebrew point on a Latin letter), the browser draws it
            // by itself, with a letter spacing of its own
            else if (word > 0 && WordFontMetrics.IsNonSpacingMark(c)) letters = AlphabetOf(c) is var own && (own == 0 || own == alphabet) ? 0 : 1;
            else alphabet = AlphabetOf(c);
            double em = look.Face is { } face && face.Has(c) ? Math.Max(1, Math.Max(face.Advance(c), face.Advance(char.ToUpperInvariant(c))) * BoldWidening)
                        : UnknownFaceEm;
            word += letters * em * look.SizePt + (letters > 0 ? look.SpacingPt : 0);
            at += length;
        }
    }

    private const double BoldWidening = 1.15;                       // the regular face is asked
    private const double UnknownFaceEm = 1.25;                      // a bold W of DejaVu Sans is 1.1 em

    /// <summary>How many letters of one em the character may be as wide as.</summary>
    private static double LettersOf(char c) => c switch
    {
        'ß' or 'ŉ' or 'ǰ' or 'և' => 2,                              // two letters as capitals
        '⸺' => 2, '⸻' => 3,
        >= 'ﬀ' and <= 'ﬗ' => 3,                                     // ligatures: letters again as capitals
        >= '\uFDF0' and <= '\uFDFF' => 12,                          // whole Arabic phrases in one character
        _ => 1,                                                     // (half a surrogate pair too)
    };

    /// <summary>1: Hebrew, 2: Arabic, 0: any other, and the marks that go with every alphabet (accents).</summary>
    private static int AlphabetOf(char c) => c switch
    {
        >= '\u0590' and <= '\u05FF' or >= '\uFB1D' and <= '\uFB4F' => 1,
        >= '\u0600' and <= '\u06FF' or >= '\u0750' and <= '\u077F' or >= '\u08A0' and <= '\u08FF' or >= '\uFB50' and <= '\uFDFF' or >= '\uFE70' and <= '\uFEFC' => 2,
        _ => 0,
    };

    private static bool IsBox(string tag) => tag.Contains("float:") || tag.Contains("text-box") || tag.Contains("word-shape") || tag.Contains("drop-cap") || tag.Contains("word-picture") || tag.Contains("list-marker");

    internal static int EndOfSpan(string html, int start)
    {
        int depth = 0;
        for (int at = start; at >= 0; at = html.IndexOf('<', at + 1))
        {
            string name = NameAt(html, at);
            if (name == "span") depth++;
            else if (name == "/span" && --depth == 0) return html.IndexOf('>', at) + 1;
        }
        return html.Length;
    }

    private static string StyleOf(string tag)
    {
        int style = tag.IndexOf(" style=\"", StringComparison.Ordinal);
        return style < 0 ? "" : tag.Substring(style + 8, tag.IndexOf('"', style + 8) - style - 8);
    }

    /// <summary>What the paragraph's own indents and distances take from its narrowest line, points; <paramref name="isKnown"/> false: something this does not know.</summary>
    private static double Taken(string style, ref bool isKnown)
    {
        double taken = 0;
        foreach (string declaration in style.Split(';'))
        {
            int colon = declaration.IndexOf(':');
            if (colon < 0) continue;
            string property = declaration.Substring(0, colon);
            if (property is "margin-inline-start" or "margin-inline-end" or "text-indent" or "padding-left" or "padding-right")
            {
                if (!Points(declaration, colon + 1, out double points)) isKnown = false;
                else taken += Math.Max(0, points);
            }
            else if (property == "padding" && declaration.Substring(colon + 1).Split(' ') is { Length: > 1 } sides)
            {
                if (!Points(sides[1], 0, out double right) | !Points(sides[sides.Length > 3 ? 3 : 1], 0, out double left)) isKnown = false;
                else taken += right + left;
            }
            else if (property is "border-left" or "border-right") taken += 6;       // Word's widest line is 6 pt
            // a side of the lines this does not judge ("margin", "margin-left", "border", one "padding" for all): only what is above and below them is known to take nothing
            else if (property.StartsWith("margin", StringComparison.Ordinal) || property.StartsWith("padding", StringComparison.Ordinal) || property.StartsWith("border", StringComparison.Ordinal))
                isKnown &= property.EndsWith("-top", StringComparison.Ordinal) || property.EndsWith("-bottom", StringComparison.Ordinal);
            else if (property is "max-width" or "inline-size" or "max-inline-size" or "left" or "right" or "zoom") isKnown = false;
        }
        return taken;
    }

    /// <summary>What the element's style changes in its letters' width; false: something this does not know.</summary>
    private static bool Apply(string style, bool isParagraph, ref Look look)
    {
        foreach (string declaration in style.Split(';'))
        {
            int colon = declaration.IndexOf(':');
            if (colon < 0) continue;
            switch (declaration.Substring(0, colon))
            {
                case "font-size":
                    if (declaration.EndsWith("smaller", StringComparison.Ordinal)) break;
                    if (!Points(declaration, colon + 1, out double size)) return false;
                    look = look with { SizePt = size };
                    break;
                case "letter-spacing":
                    if (!Points(declaration, colon + 1, out double spacing)) return false;
                    look = look with { SpacingPt = Math.Max(0, spacing) };
                    break;
                case "font-family":
                    look = look with { Face = WordFontMetrics.Of(declaration.Substring(colon + 1).Split(',')[0].Trim(' ', '\'')) };
                    break;
                case "transform" or "width" or "min-width" or "position" or "white-space" or "word-spacing" or "font" or "font-stretch" or "columns": return false;
                case "display" when !declaration.EndsWith(":none", StringComparison.Ordinal) && !declaration.EndsWith(":block", StringComparison.Ordinal): return false;
                case "border" or "border-left" or "border-right" or "padding" or "padding-left" or "padding-right" or "margin" or "margin-left" or "margin-right"
                    or "margin-inline-start" or "margin-inline-end" or "text-indent" when !isParagraph: return false;
            }
        }
        return true;
    }

    private static bool Points(string text, int from, out double points)
    {
        points = 0;
        return text.EndsWith("pt", StringComparison.Ordinal)
               && double.TryParse(text.Substring(from, text.Length - 2 - from), NumberStyles.Float, CultureInfo.InvariantCulture, out points);
    }

    /// <summary>The name of the tag at <paramref name="at"/>, a closing one's with its slash (with hyphens: the caret's marks, DocxBlockHtmlRenderer.PlaceElement).</summary>
    internal static string NameAt(string html, int at)
    {
        int end = at + 1;
        if (end < html.Length && html[end] == '/') end++;
        while (end < html.Length && (char.IsLetterOrDigit(html[end]) || html[end] == '-')) end++;
        return html.Substring(at + 1, end - at - 1);
    }
}
