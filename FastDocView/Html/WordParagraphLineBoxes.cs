using System.Globalization;
using System.Text;

namespace FastDocView.Html;

/// <summary>
/// The line heights of one auto-spaced paragraph's runs. Word sizes each line by its own runs: a run's line is the multiple
/// times its face's single line times its size (Word's PDF of test-data/paged-real/hon-yosef.doc, page 13: a paragraph of 10 pt
/// David runs with one 13 pt Calibri dot has 11.3 pt lines, 10 x 0.9839 x 1.15, and only the dot's line is 6.9 pt taller).
/// CSS gives every line box a strut of the paragraph's own font and line-height, so one unitless value on the paragraph makes
/// every line at least the paragraph font's line. When the runs' lines differ, each run gets its own line-height (unitless:
/// the multiple times its face's single line), text without a span of its own is wrapped in one, and the paragraph's
/// line-height becomes 0. A strut of any height sticks out: the browser stands the paragraph font's box and each run's on one
/// baseline, and fonts share out a line between ascent and descent differently (Calibri's win metrics 0.952 / 0.269 em, David's
/// 0.735 / 0.249 - word-pdf.yml fontMetrics), so 13 pt Calibri and 13 pt David boxes of 14.7 pt each made hon-yosef.doc's
/// lines 15.98 pt (measured 20.5-21 px; Word 14.7 pt); a zero strut is a point inside every text box. Only a paragraph whose
/// runs all have its own face and size keeps one value. White space sets no line, and a white-space span at the paragraph's
/// end none at all.
/// </summary>
internal sealed class WordParagraphLineBoxes
{
    // At: a span's style content start (End -1) or a bare text range's start; Points: the run's own size, 0 = the paragraph's
    private readonly List<(int At, int End, double FaceEm, double Points, string? Face)> _runs = new();
    private readonly List<int> _trailingSpaceStyles = new();
    private readonly List<int> _spaceStyles = new();                // every white-space span's style content start
    private readonly List<(int At, int Length)> _inserted = new();
    private readonly WordRunFormatting? _paragraphRun, _mark;
    // the spans of raised text, each from its open tag to past its close (written by the caller right after Note)
    private readonly List<(int At, int End, double FaceEm, double Points, string? Face)> _raised = new();
    // raised white space (its span), and line breaks that stand outside any span
    private readonly List<(int At, int End, double Points)> _raisedSpaces = new();
    private readonly List<(int At, int End, WordRunFormatting Run)> _breaks = new();
    private const string SpanOpen = "<span style=\"", SpanClose = "</span>";
    private bool _hasText;                                          // a shown run was noted, also one that adds no line
    private readonly Func<WordRunFormatting>? _markOf;

    /// <param name="paragraphRun">The paragraph's own run formatting (its tag's font and size); null: given to <see cref="ApplyRuns"/>.</param>
    /// <param name="mark">The paragraph mark's, when it differs: an empty paragraph's line is the mark's face.</param>
    /// <param name="markOf">The paragraph mark's formatting, asked for only when the paragraph has no text.</param>
    public WordParagraphLineBoxes(WordRunFormatting? paragraphRun = null, WordRunFormatting? mark = null, Func<WordRunFormatting>? markOf = null)
    {
        _paragraphRun = paragraphRun;
        _mark = mark;
        _markOf = markOf;
    }

    private static double PointsOf(WordRunFormatting run) => run.EffectiveFontSizeHalfPoints > 0 ? run.EffectiveFontSizeHalfPoints / 2.0 : 0;

    /// <summary>
    /// A shown run of text: written as a span whose style attribute's content starts at <paramref name="styleAt"/>, or bare text
    /// from <paramref name="textStart"/> to <paramref name="textEnd"/> (pass styleAt -1). A run with a line-height of its own
    /// (super / subscript: 0) adds no line itself: in a paragraph without a strut a span around it does (<see cref="RaisedLineCss"/>).
    /// </summary>
    public void Note(WordRunFormatting run, int styleAt, int textStart, int textEnd, bool hasOwnLineHeight)
    {
        _trailingSpaceStyles.Clear();
        _hasText = true;
        if (hasOwnLineHeight)
        {
            if (styleAt >= 0) _raised.Add((styleAt - SpanOpen.Length, textEnd + SpanClose.Length, WordParagraphFormatting.SingleLineHeightEmOf(run.EffectiveFontName), PointsOf(run), run.EffectiveFontName));
            return;
        }
        double faceEm = WordParagraphFormatting.SingleLineHeightEmOf(run.EffectiveFontName);
        _runs.Add(styleAt >= 0 ? (styleAt, -1, faceEm, PointsOf(run), run.EffectiveFontName) : (textStart, textEnd, faceEm, PointsOf(run), run.EffectiveFontName));
    }

    /// <summary>
    /// A list label written by <see cref="WordListLabelHtml.Append"/> from <paramref name="labelStart"/>: Word's first line holds
    /// it like a run, so its outer span gets the label face's line-height (a picture bullet sets its line by its height).
    /// </summary>
    public void NoteListLabel(StringBuilder html, int labelStart, WordRunFormatting label)
    {
        const string Open = "<span class=\"list-marker\"";
        if (html.Length < labelStart + Open.Length || html.ToString(labelStart, Open.Length) != Open) return;
        if (html.ToString(labelStart, Math.Min(html.Length - labelStart, 512)).Contains("<img")) return;
        int at = labelStart + Open.Length;
        bool hasStyle = html.Length >= at + 8 && html.ToString(at, 8) == " style=\"";
        // a super / subscript label (line-height 0 of its own) adds no line, as such a run
        if (hasStyle && html.ToString(at + 8, Math.Max(0, html.ToString(at + 8, html.Length - at - 8).IndexOf('"'))).Contains("line-height")) return;
        double faceEm = WordParagraphFormatting.SingleLineHeightEmOf(label.EffectiveFontName);
        // End -2: no style attribute yet, one is written at At
        _runs.Add(hasStyle ? (at + 8, -1, faceEm, PointsOf(label), label.EffectiveFontName) : (at, -2, faceEm, PointsOf(label), label.EffectiveFontName));
    }

    /// <summary>
    /// A run of only white space written as a span (its style content at <paramref name="styleAt"/>). At the paragraph's end it
    /// adds no line: Word's PDF of hon-yosef.doc page 13, a paragraph of 13 pt David ending in a 16 pt space, keeps its last line
    /// 14.8 pt like the others. Raised (a line-height of its own) and written up to <paramref name="textEnd"/>, it is raised by its own size.
    /// </summary>
    public void NoteSpace(WordRunFormatting run, int styleAt, int textEnd, bool hasOwnLineHeight)
    {
        if (styleAt < 0) return;
        if (hasOwnLineHeight) _raisedSpaces.Add((styleAt - SpanOpen.Length, textEnd + SpanClose.Length, PointsOf(run)));
        else { _trailingSpaceStyles.Add(styleAt); _spaceStyles.Add(styleAt); }
    }

    /// <summary>A line break of <paramref name="run"/> written outside any span, from <paramref name="start"/> to <paramref name="end"/>: without a strut a blank line it ends is as high as
    /// the run's (<see cref="EndsBlankLine"/>).</summary>
    public void NoteBreak(WordRunFormatting run, int start, int end) => _breaks.Add((start, end, run));

    /// <summary>Forgets what was noted (a paragraph's runs moved elsewhere, e.g. into a drop-cap span).</summary>
    public void Clear()
    {
        _runs.Clear();
        _raised.Clear();
        _raisedSpaces.Clear();
        _breaks.Clear();
        _hasText = false;
        _trailingSpaceStyles.Clear();
        _spaceStyles.Clear();
        _inserted.Clear();
    }

    /// <summary>
    /// Sets the paragraph's line-height (its open tag at <paramref name="tagStart"/> in the same <paramref name="html"/>): see
    /// <see cref="ApplyRuns"/>. Call before anything else is inserted into the paragraph's html.
    /// </summary>
    public void Apply(StringBuilder html, int tagStart, WordParagraphFormatting formatting)
    {
        double em = ApplyRuns(html, formatting);
        if (!IsExactWithRunsZero) formatting.SetAutoLineHeight(html, tagStart, em);
    }

    /// <summary>
    /// After <see cref="ApplyRuns"/>: an exact-spaced paragraph whose runs have mixed faces or sizes; its tag keeps the exact
    /// line-height (the strut) and every run got line-height 0, so each line is exactly that high. Word's notes of hon-yosef.doc
    /// (exact 10 pt, 9 pt David text in a 10 pt Calibri paragraph) are 10 pt apart; the fonts' boxes on one baseline made our
    /// lines 11.5 pt with the exact value on the tag and the runs, and 10.3 pt (Windows' fonts) with it on the runs alone.
    /// </summary>
    public bool IsExactWithRunsZero { get; private set; }

    /// <summary>
    /// Writes the runs' own line-heights into <paramref name="runs"/> (where they were noted) when their lines differ from each
    /// other or from the paragraph's own, and returns the single line (em) for the paragraph's tag
    /// (<see cref="WordParagraphFormatting.SetAutoLineHeight"/>): 0 then (no strut), the largest face's when every run has the
    /// paragraph's own face and size, the mark's (else the paragraph run's) face when there is no text.
    /// </summary>
    public double ApplyRuns(StringBuilder runs, WordParagraphFormatting formatting, WordRunFormatting? paragraphRun = null)
    {
        _inserted.Clear();
        IsExactWithRunsZero = false;
        WordRunFormatting baseRun = paragraphRun ?? _paragraphRun ?? formatting.RunFormatting;
        double baseFaceEm = WordParagraphFormatting.SingleLineHeightEmOf(baseRun.EffectiveFontName);
        bool isRaised = baseRun.IsSuperscript || baseRun.IsSubscript;
        if (_runs.Count == 0 && isRaised && _hasText) return baseFaceEm;         // text raised by the style: the paragraph's own line, not the mark's
        // a note's mark alone takes the line it stands in, and so does a line break
        if (_breaks.Count + _raised.Count > 0)
        {
            string written = runs.ToString();
            _breaks.RemoveAll(one => !EndsBlankLine(written, one.At));
            _raised.RemoveAll(run => OnlyOneBreak.IsMatch(written.Substring(run.At, run.End - run.At)) && !EndsBlankLine(written, run.At));
        }
        _raised.RemoveAll(run => string.IsNullOrWhiteSpace(NoteMarksAndTags.Replace(runs.ToString(run.At, Math.Min(run.End, runs.Length) - run.At), "")));
        // all of it raised, by the runs themselves: the lines are theirs, not the mark's (LibreOffice swfont.cxx SwSubFont::CalcEscHeight)
        bool isAllRaised = _runs.Count == 0 && _raised.Count > 0;
        if (_runs.Count == 0 && !isAllRaised)
        {
            // an empty paragraph is its mark's line: the mark's face at the mark's size, over the paragraph's size (Word: hon-yosef.doc's
            // empty para 2, a 13 pt David mark in a 13 pt Calibri paragraph, is 14.7 pt high - word-pdf.yml paragraphInfo)
            WordRunFormatting mark = _mark ?? _markOf?.Invoke() ?? formatting.RunFormatting;
            double markPoints = PointsOf(mark), paragraphPoints = PointsOf(baseRun);
            double scale = markPoints > 0 && paragraphPoints > 0 ? markPoints / paragraphPoints : 1;
            return WordParagraphFormatting.SingleLineHeightEmOf(mark.EffectiveFontName) * scale;
        }
        if (formatting.HasAutoLineHeight)
            for (int i = _trailingSpaceStyles.Count - 1; i >= 0; i--) Insert(runs, _trailingSpaceStyles[i], "line-height:0;");
        double basePoints = PointsOf(baseRun) is > 0 and var points ? points : 10;
        var shown = isAllRaised ? _raised : _runs;
        double largestFaceEm = shown.Max(run => run.FaceEm);
        bool isUniform = shown.All(run => (run.Points <= 0 || Math.Abs(run.Points - basePoints) < 0.01)
                                          && string.Equals(run.Face, baseRun.EffectiveFontName, StringComparison.OrdinalIgnoreCase));
        // (raised by its points the text would make an exact line higher: LibreOffice itrform2.cxx SwTextFormatter::CalcRealHeight, Fix)
        if ((!isUniform || baseRun.PositionHalfPoints != 0) && !isAllRaised && !formatting.HasAutoLineHeight && formatting.IsLineSpacingExact && formatting.LineSpacingTwipsOrAuto > 0)
        {
            // the paragraph keeps its exact line (the strut) and every run none, white space too: each line is exactly that high
            var edits = _runs.Select(run => (run.At, run.End)).Concat(_spaceStyles.Select(at => (At: at, End: -1)))
                             .OrderByDescending(edit => edit.At).ToList();
            foreach ((int at, int end) in edits)
            {
                if (end == -2) Insert(runs, at, " style=\"line-height:0;\"");
                else if (end < 0) Insert(runs, at, "line-height:0;");
                else { Insert(runs, end, "</span>"); Insert(runs, at, "<span style=\"line-height:0;\">"); }
            }
            IsExactWithRunsZero = true;
            return largestFaceEm;
        }
        if (isUniform || !formatting.HasAutoLineHeight) return largestFaceEm;
        // a style that raises the text: a line of raised runs alone has the paragraph's strut to give it its height (they add none themselves)
        if (isRaised) return Math.Max(baseFaceEm, largestFaceEm);
        double multiple = formatting.AutoLineMultiple;
        // (from the end, so that no place before moves; End -3: a span around what stands there: raised text or white space, a line break)
        var lines = _runs.Select(run => (run.At, run.End, Line: LineHeightCss(multiple * run.FaceEm), After: 0, run.Points))
                         .Concat(_raised.Select(run => (run.At, End: -3, Line: RaisedLineCss(multiple, run.FaceEm, run.Points, run.Face, baseRun), After: run.End, run.Points)))
                         .Concat(_raisedSpaces.Where(run => IsSmaller(run.Points, PointsOf(baseRun))).Select(run => (run.At, End: -3, Line: SizeCss(run.Points), After: run.End, run.Points)))
                         .Concat(_breaks.Select(run => (run.At, End: -3, Line: RaisedLineCss(multiple, run.Run, baseRun), After: run.End, Points: 0.0))).OrderByDescending(line => line.At);
        foreach ((int at, int end, string lineHeight, int after, double runPoints) in lines)
        {
            if (end == -3)
            {
                Insert(runs, after, SpanClose);
                if (runPoints > 0) WithRaisedSize(runs, at, after, runPoints, PointsOf(baseRun));
                Insert(runs, at, SpanOpen + lineHeight + "\">");
                continue;
            }
            if (end == -2) Insert(runs, at, " style=\"" + lineHeight + "\"");
            else if (end < 0) Insert(runs, at, lineHeight);
            else { Insert(runs, end, "</span>"); Insert(runs, at, "<span style=\"" + lineHeight + "\">"); }
        }
        return 0;
    }

    private static readonly System.Text.RegularExpressions.Regex NoteMarksAndTags =
        new("<sup class=\"note-[^>]*>.*?</sup>|<span class=\"note-[^>]*>.*?</span>|<(?!br\\b)[^>]*>", System.Text.RegularExpressions.RegexOptions.Singleline | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>A run that writes one line break and nothing else.</summary>
    private static readonly System.Text.RegularExpressions.Regex OnlyOneBreak = new("^(<(?!br\\b)[^>]*>)*<br[^>]*>(<(?!br\\b)[^>]*>)*$", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>
    /// Whether nothing stands in the line that a break at <paramref name="at"/> ends. LibreOffice sw/source/core/text/porrst.cxx SwBreakPortion::Format: a break has the height of the line so
    /// far, its own font's only where that is none.
    /// </summary>
    private static bool EndsBlankLine(string written, int at)
    {
        int start = at == 0 ? -1 : written.LastIndexOf("<br", at - 1, StringComparison.Ordinal);
        for (int i = Math.Max(0, start); i < at; i++)
        {
            if (written[i] != '<') { if (!char.IsWhiteSpace(written[i])) return false; continue; }
            if (string.CompareOrdinal(written, i, "<img", 0, 4) == 0 || string.CompareOrdinal(written, i, "<svg", 0, 4) == 0 || string.CompareOrdinal(written, i, "<math", 0, 5) == 0) return false;
            i = written.IndexOf('>', i);
            if (i < 0) return true;
        }
        return true;
    }

    private static string LineHeightCss(double em) => "line-height:" + em.ToString(WordParagraphFormatting.LineHeightEmFormat, CultureInfo.InvariantCulture) + ";";

    /// <summary>
    /// The style of the span around raised text in a paragraph whose lines are their runs' own (no strut): the text itself has line-height 0, so a line
    /// of raised text alone had no height and was drawn over the one before it. The span is the run as it would stand unraised, its size and face included,
    /// so it takes the same line as a run beside it that is not raised: a mixed line is as high as its largest font, raised or not (LibreOffice sw/source/core/txtnode/swfont.cxx
    /// SwSubFont::CalcEscAscent and CalcEscHeight: an automatic escapement has the unshrunk font's ascent and descent). The paragraph's strut
    /// cannot do this: it would be in every line, also those without raised text (the class's summary says what that does to mixed faces).
    /// </summary>
    public static string RaisedLineCss(double multiple, double faceEm, double points, string? face, WordRunFormatting paragraphRun)
    {
        string css = LineHeightCss(multiple * faceEm);
        if (HasSizeOfItsOwn(points, PointsOf(paragraphRun))) css += SizeCss(points);
        return string.Equals(face, paragraphRun.EffectiveFontName, StringComparison.OrdinalIgnoreCase) || face is null ? css : css + "font-family:'" + WordHtmlText.CssFontName(face) + "';";
    }

    private static string SizeCss(double points) => "font-size:" + points.ToString("0.##", CultureInfo.InvariantCulture) + "pt;";

    /// <summary>(a paragraph without a size, 0: the document names none, and the run's is written as an ordinary run's is)</summary>
    private static bool HasSizeOfItsOwn(double points, double paragraphPoints) => points > 0 && Math.Abs(points - paragraphPoints) >= 0.01;

    private const string Smaller = "font-size:smaller;";

    /// <summary>The raised text's css inside a line span of the run's own size: drawn as large as it is without the span, where "smaller" counts from the paragraph's size (not known: from the run's).</summary>
    private static string RaisedSizeCss(double points, double paragraphPoints)
        => paragraphPoints > 0 && HasSizeOfItsOwn(points, paragraphPoints) ? "font-size:" + (paragraphPoints / points / 1.2 * 100).ToString("0.##", CultureInfo.InvariantCulture) + "%;" : Smaller;

    private void WithRaisedSize(StringBuilder html, int spanAt, int spanEnd, double points, double paragraphPoints)
    {
        string css = RaisedSizeCss(points, paragraphPoints);
        if (css == Smaller) return;
        int at = spanAt + html.ToString(spanAt, spanEnd - spanAt).IndexOf(Smaller, StringComparison.Ordinal);
        if (at < spanAt) return;
        html.Remove(at, Smaller.Length).Insert(at, css);
        _inserted.Add((at, css.Length - Smaller.Length));
    }

    /// <summary>For a renderer that writes the lines as it goes (.docx): the span around raised white space smaller than the paragraph's text: it sets no line, and
    /// raised by the paragraph's size it pushed smaller lines; empty for other white space.</summary>
    public static string RaisedSpaceCss(WordRunFormatting run, WordRunFormatting paragraphRun) => IsSmaller(PointsOf(run), PointsOf(paragraphRun)) ? SizeCss(PointsOf(run)) : "";

    private static bool IsSmaller(double points, double paragraphPoints) => points > 0 && points < paragraphPoints - 0.01;

    /// <summary>For a renderer that writes the lines as it goes (.docx): the raised run's own css, as it stands inside that span.</summary>
    public static string RaisedRunCss(string css, WordRunFormatting run, WordRunFormatting paragraphRun)
        => css.Replace(Smaller, RaisedSizeCss(PointsOf(run), PointsOf(paragraphRun)));

    /// <summary>For a renderer that writes the lines as it goes (.docx).</summary>
    public static string RaisedLineCss(double multiple, WordRunFormatting run, WordRunFormatting paragraphRun)
        => RaisedLineCss(multiple, WordParagraphFormatting.SingleLineHeightEmOf(run.EffectiveFontName), PointsOf(run), run.EffectiveFontName, paragraphRun);

    private void Insert(StringBuilder html, int at, string text)
    {
        html.Insert(at, text);
        _inserted.Add((at, text.Length));
    }

    /// <summary>Where a position taken before <see cref="ApplyRuns"/> is now (what was inserted before it moves it; at it, not).</summary>
    public int Shifted(int position) => position + _inserted.Where(insert => insert.At < position).Sum(insert => insert.Length);
}
