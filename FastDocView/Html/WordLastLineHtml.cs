using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Html;

/// <summary>
/// The empty last line of a paragraph that ends with a manual line break. HTML draws none: a &lt;br&gt; only ends the line before it, so the paragraph was one line too
/// low and a caret after the break had no place (the browser took it to the line before, or to the next paragraph). LibreOffice formats that line (frmform.cxx
/// SwTextFrame::Format_ goes on while a new line is asked for; itrform2.cxx sets it after CH_BREAK) and gives it the height of the paragraph mark's formatting in .docx,
/// .rtf and .doc (porlay.cxx SwLineLayout::CalcLine, "for empty last line, line height is based on paragraph marker formatting", itratr.cxx SwAttrIter::SeekToEnd; the
/// flag is set in SettingsTable.cxx ApplyProperties and ww8par.cxx), of the paragraph's own in .odt. Here a second &lt;br&gt; of the class <see cref="Class"/> holds the
/// line, the browser's own means for it: one it takes away itself when a letter is typed there, and that draws nothing where text follows the break. It is no character
/// of the text.
/// </summary>
internal static class WordLastLineHtml
{
    public const string Class = "last-line";
    private const string AfterJustifiedLines = "<span class=\"after-justified-lines\"";

    /// <summary>The filler in what it stands in: its line has that look.</summary>
    public const string Filler = "<br class=\"" + Class + "\">";
    /// <summary>
    /// The filler in a span of its own, outside the break's run: a &lt;br&gt; has the line-height of what holds it, whatever its own style says (Chromium), and one that
    /// follows a span takes no click.
    /// </summary>
    public const string ApartOpen = "<span class=\"mark-line\"";
    public static string Apart(string css) => ApartOpen + (css.Length == 0 ? ">" : " style=\"" + css + "\">") + Filler + "</span>";

    /// <summary>The formatting of the paragraph mark's line: its font and size, not raised, nothing drawn on it.</summary>
    public static string MarkCss(WordRunFormatting mark, WordRunFormatting paragraphBase)
    {
        WordRunFormatting line = mark.Clone();
        line.IsSuperscript = line.IsSubscript = line.IsHidden = false;
        line.PositionHalfPoints = paragraphBase.PositionHalfPoints;
        return line.ToCssInParagraph(paragraphBase, WordDecorationOutput.None);
    }

    /// <summary>
    /// Whether the html written from <paramref name="start"/> on ends with a line break, nothing drawn after it. Read from its end back over the tags there alone.
    /// <paramref name="lineAt"/>: where the empty line begins, right after the break in its run, or in a justified paragraph the start of the box after it.
    /// </summary>
    public static bool EndsWithBreak(StringBuilder html, int start, out int lineAt)
    {
        lineAt = -1;
        int at = html.Length;
        while (at > start && html[at - 1] == '>')
        {
            int open = at - 1;
            while (open >= start && html[open] != '<') open--;
            if (open < start) return false;
            string tag = html.ToString(open, at - open);
            if (tag == "<br>" || tag.StartsWith("<br ", StringComparison.Ordinal) && !tag.Contains(Class))
            {
                if (lineAt < 0) lineAt = at;
                return true;
            }
            if (tag.StartsWith(AfterJustifiedLines, StringComparison.Ordinal))
                lineAt = at;
            else if (tag is not ("</span>" or "</a>" or "</sup>" or PlaceOpen or PlaceClose) && !tag.StartsWith("<span style=", StringComparison.Ordinal)
                     && !tag.StartsWith("<span class=\"bookmark\"", StringComparison.Ordinal) && !tag.StartsWith("<a ", StringComparison.Ordinal)) return false;
            at = open;
        }
        return false;
    }

    /// <summary>The place in the break's run for a line that begins at <paramref name="lineAt"/>: in the run opened again there, if any.</summary>
    public static int InRunAt(StringBuilder html, int lineAt)
    {
        for (int at = lineAt; ;)
            if (Matches(html, at, Place)) at += Place.Length;
            else if (Matches(html, at, PlaceOpen)) at += PlaceOpen.Length;
            else if (Matches(html, at, "<span style=")) { while (html[at] != '>') at++; lineAt = ++at; }
            else return lineAt;
    }

    // (what draws nothing but has a place in the text, DocxBlockHtmlRenderer.PlaceElement, keeps its mark: that has no line of its own)
    internal const string PlaceOpen = "<" + DocxHtml.DocxBlockHtmlRenderer.PlaceElement + ">", PlaceClose = "</" + DocxHtml.DocxBlockHtmlRenderer.PlaceElement + ">", Place = PlaceOpen + PlaceClose;
    private static readonly Regex EmptyRun = new($"<span style=\"[^\"]*\">(?<places>(?:{Place})*)</span>", RegexOptions.Compiled);
    private static readonly Regex EmptyPlace = new($"<span style=\"[^\"]*\" {DocxHtml.DocxBlockHtmlRenderer.PlaceAttribute}>(?:{Place})*</span>|{PlaceOpen}(?:{Place})+{PlaceClose}", RegexOptions.Compiled);

    /// <summary>Takes out the empty runs of the line that begins at <paramref name="lineAt"/>, the last of the html: they draw nothing, but make the line as high as theirs.</summary>
    public static void RemoveEmptyRuns(StringBuilder html, int lineAt)
    {
        string line = html.ToString(lineAt, html.Length - lineAt);
        for (string kept = line; ; line = kept)
        {
            kept = EmptyPlace.Replace(EmptyRun.Replace(line, "${places}"), Place);
            if (kept.Length == line.Length) break;
        }
        html.Length = lineAt;
        html.Append(line);
    }

    /// <summary>Whether nothing was drawn yet in the line the html written from <paramref name="start"/> on ends in.</summary>
    public static bool IsAtLineStart(StringBuilder html, int start) => html.Length == start || EndsWithBreak(html, start, out _);

    private static bool Matches(StringBuilder html, int at, string text)
    {
        if (at + text.Length > html.Length) return false;
        for (int i = 0; i < text.Length; i++) if (html[at + i] != text[i]) return false;
        return true;
    }
}
