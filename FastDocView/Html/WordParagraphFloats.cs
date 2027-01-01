using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Html;

/// <summary>
/// Floats placed from their paragraph's top (vertical position relative to the paragraph: DrawingML positionV paragraph, VML
/// text, .doc by / posrelv 2, RTF \shpbypara / posrelv 2) are lifted to the start of their paragraph: Word measures the offset
/// from the paragraph's top line, wherever the anchor sits in it, while a CSS float starts on the line of its place in the text
/// (Word 16's PDF of test-data/word-shapes/floating-v1: tblate, anchored late in its paragraph). Line-relative floats stay on
/// their line. <see cref="WordPictureHtml.AppendPlacement"/> marks the frames; this runs once per rendered block.
/// </summary>
internal static class WordParagraphFloats
{
    /// <summary>The style declaration marking a float to lift (a custom property: no effect on layout).</summary>
    public const string Marker = "--word-float:paragraph;";
    private const string Done = "--word-float:lifted;   ";

    /// <summary>A block's HTML as it is handed out: its floats lifted, a picture alone in its line on the line's bottom, its paragraphs beside an object told whether their words stay whole.</summary>
    /// <param name="isStory">All of a header or footer, whose paragraphs stand in one box: an object placed from one begins where the space of the one above it ends.</param>
    public static string Finish(string html, double columnWidthPt, WordRunFormatting documentRun, bool isStory = false) => WordWholeWords.Mark(WordPictureLines.Mark(Hoist(html, isStory)), columnWidthPt, documentRun);

    /// <summary>The block's HTML with every marked float moved to just after its paragraph's opening tag (the &lt;p&gt; or heading that holds it, not across a text box or shape).</summary>
    public static string Hoist(string html, bool isStory = false)
    {
        if (html.IndexOf(Marker, StringComparison.Ordinal) < 0) return html;
        var text = new StringBuilder(html);
        for (int marker = IndexOf(text, Marker, 0); marker >= 0; marker = IndexOf(text, Marker, marker + 1))
        {
            int start = LastIndexOf(text, "<", marker);
            if (isStory && ParagraphOpenEnd(text, start) is var holder and >= 0 && SpaceUnderAbove(text, holder) is var raised and > 0) Raise(text, start, marker, raised);
            int end = FrameEnd(text, start);
            int paragraph = ParagraphOpenEnd(text, start);
            ReplaceAt(text, marker, Done);   // same length: positions stay
            if (end < 0 || paragraph < 0 || paragraph == start) continue;
            string frame = text.ToString(start, end - start);
            text.Remove(start, end - start);
            text.Insert(paragraph, frame);
            marker = paragraph;
        }
        return text.Replace(Done, "").ToString();   // the markers go: the page sees only the frame's own style
    }

    /// <summary>
    /// How much of the space over the paragraph whose content starts at `contentStart` is its own, points: all but what the space after of the paragraph above takes. A place from the paragraph counts from above it
    /// (LibreOffice anchoredobjectposition.cxx GetTopForObjPos, flowfrm.cxx GetUpperSpaceAmountConsideredForPrevFrame). The paragraph above is the one before frames too; a table, or the story's top, has no such space.
    /// </summary>
    private static double SpaceUnderAbove(StringBuilder text, int contentStart)
    {
        int open = LastIndexOf(text, "<", contentStart - 1);
        double over = Margin(text.ToString(open, contentStart - open), "top"), under = 0;
        int before = open;
        while (before >= 7 && StartsWith(text, before - 7, "</span>")) before = FrameStart(text, before);
        foreach (string close in (string[])["</p>", "</h1>", "</h2>", "</h3>", "</h4>", "</h5>", "</h6>"])
        {
            if (!StartsWith(text, before - close.Length, close)) continue;
            int above = LastIndexOf(text, "<" + close.Substring(2, close.Length - 3), before - close.Length), tagEnd = above < 0 ? -1 : IndexOf(text, ">", above);
            if (tagEnd >= 0) under = Margin(text.ToString(above, tagEnd - above), "bottom");
        }
        return Math.Round(Math.Max(0, over - under), 2);
    }

    private static double Margin(string tag, string side)
        => Regex.Match(tag, "margin-" + side + ":([0-9.]+)pt") is { Success: true } margin ? double.Parse(margin.Groups[1].Value, CultureInfo.InvariantCulture) : 0;

    /// <summary>Where the &lt;span&gt; that ends at `end` starts.</summary>
    private static int FrameStart(StringBuilder text, int end)
    {
        int depth = 0;
        for (int at = end - 7; at >= 0; at--)
        {
            if (text[at] != '<') continue;
            if (StartsWith(text, at, "</span>")) depth++;
            else if (StartsWith(text, at, "<span") && --depth == 0) return at;
        }
        return 0;
    }

    /// <summary>The object whose tag starts at `start` stands `raised` points higher: its last margin above it, less that.</summary>
    private static void Raise(StringBuilder text, int start, int marker, double raised)
    {
        string css = text.ToString(start, marker - start);
        Match top = Regex.Match(css, "margin-top:([^;]*);", RegexOptions.RightToLeft), all = Regex.Match(css, "[;\"]margin:([-0-9.]+)pt", RegexOptions.RightToLeft);
        string now = top.Success && (!all.Success || top.Index > all.Index) ? top.Groups[1].Value : all.Success ? all.Groups[1].Value + "pt" : "0pt", less = raised.ToString("0.##", CultureInfo.InvariantCulture);
        text.Insert(marker + Marker.Length, Regex.Match(now, "^([-0-9.]+)pt$") is { Success: true } points
            ? "margin-top:" + (double.Parse(points.Groups[1].Value, CultureInfo.InvariantCulture) - raised).ToString("0.##", CultureInfo.InvariantCulture) + "pt;" : "margin-top:calc(" + now + " - " + less + "pt);");
    }

    private static void ReplaceAt(StringBuilder text, int at, string value)
    {
        for (int i = 0; i < value.Length; i++) text[at + i] = value[i];
    }

    /// <summary>The end (exclusive) of the element opening at <paramref name="start"/>: an &lt;img&gt;'s tag, a &lt;span&gt; through its matching close.</summary>
    private static int FrameEnd(StringBuilder text, int start)
    {
        if (start < 0) return -1;
        if (StartsWith(text, start, "<img")) return IndexOf(text, ">", start) is var close and >= 0 ? close + 1 : -1;
        if (!StartsWith(text, start, "<span")) return -1;
        int depth = 0;
        for (int at = start; at < text.Length; at++)
        {
            if (text[at] != '<') continue;
            if (StartsWith(text, at, "<span")) depth++;
            else if (StartsWith(text, at, "</span>") && --depth == 0) return at + 7;
        }
        return -1;
    }

    /// <summary>
    /// Where the content of the paragraph holding <paramref name="frame"/> starts (just after its &lt;p ...&gt;), or -1 when
    /// the frame is not directly in a paragraph's text (inside a text box or shape, whose paragraphs are spans).
    /// </summary>
    private static int ParagraphOpenEnd(StringBuilder text, int frame)
    {
        // a paragraph is <p> or a heading <h1>..<h6> (the renderers' paragraph tags)
        int open = -1, nameLength = 0;
        for (int at = frame - 1; at >= 0 && open < 0; at--)
        {
            if (text[at] != '<' || at + 3 >= text.Length) continue;
            int length = text[at + 1] == 'p' ? 1 : text[at + 1] == 'h' && text[at + 2] is >= '1' and <= '6' ? 2 : 0;
            if (length > 0 && text[at + 1 + length] is ' ' or '>') { open = at; nameLength = length; }
        }
        if (open < 0 || IndexOf(text, "</" + text.ToString(open + 1, nameLength) + ">", open) is var close and >= 0 && close < frame) return -1;
        int contentStart = IndexOf(text, ">", open) + 1;
        if (contentStart <= 0 || contentStart > frame) return -1;
        // the spans still open between the paragraph and the frame: runs may be left, a text box or shape may not
        var openSpans = new Stack<bool>();
        for (int at = contentStart; at < frame; at++)
        {
            if (text[at] != '<') continue;
            if (StartsWith(text, at, "<span"))
            {
                int tagEnd = IndexOf(text, ">", at);
                string tag = tagEnd < 0 ? "" : text.ToString(at, tagEnd - at);
                openSpans.Push(tag.Contains("text-box") || tag.Contains("word-shape"));
            }
            else if (StartsWith(text, at, "</span>") && openSpans.Count > 0) openSpans.Pop();
        }
        return openSpans.Contains(true) ? -1 : contentStart;
    }

    private static bool StartsWith(StringBuilder text, int at, string value)
    {
        if (at < 0 || at + value.Length > text.Length) return false;
        for (int i = 0; i < value.Length; i++) if (text[at + i] != value[i]) return false;
        return true;
    }

    private static int IndexOf(StringBuilder text, string value, int from)
    {
        for (int at = Math.Max(0, from); at + value.Length <= text.Length; at++) if (StartsWith(text, at, value)) return at;
        return -1;
    }

    private static int LastIndexOf(StringBuilder text, string value, int before)
    {
        for (int at = Math.Min(before, text.Length - value.Length); at >= 0; at--) if (StartsWith(text, at, value)) return at;
        return -1;
    }
}
