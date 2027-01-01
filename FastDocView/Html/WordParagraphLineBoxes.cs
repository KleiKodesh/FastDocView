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
    /// (super / subscript: 0) adds no line.
    /// </summary>
    public void Note(WordRunFormatting run, int styleAt, int textStart, int textEnd, bool hasOwnLineHeight)
    {
        _trailingSpaceStyles.Clear();
        _hasText = true;
        if (hasOwnLineHeight) return;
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
    /// 14.8 pt like the others.
    /// </summary>
    public void NoteSpace(int styleAt, bool hasOwnLineHeight)
    {
        if (styleAt >= 0 && !hasOwnLineHeight) { _trailingSpaceStyles.Add(styleAt); _spaceStyles.Add(styleAt); }
    }

    /// <summary>
    /// The paragraph's html, written up to here, ends with a manual break: writes the empty line after it (<see cref="WordLastLineHtml"/>), a run of its own in the
    /// paragraph mark's formatting.
    /// </summary>
    public void NoteLastLine(StringBuilder html, WordRunFormatting mark, WordRunFormatting paragraphRun)
    {
        int at = html.Length + WordLastLineHtml.ApartOpen.Length;
        html.Append(WordLastLineHtml.Apart(WordLastLineHtml.MarkCss(mark, paragraphRun)));
        double faceEm = WordParagraphFormatting.SingleLineHeightEmOf(mark.EffectiveFontName);
        bool hasStyle = html[at] == ' ';
        _trailingSpaceStyles.Clear();
        _runs.Add((hasStyle ? at + " style=\"".Length : at, hasStyle ? -1 : -2, faceEm, PointsOf(mark), mark.EffectiveFontName));
    }

    /// <summary>Forgets what was noted (a paragraph's runs moved elsewhere, e.g. into a drop-cap span).</summary>
    public void Clear()
    {
        _runs.Clear();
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
    /// <param name="ownMark">The paragraph mark's formatting, where it was not known when the paragraph began.</param>
    public double ApplyRuns(StringBuilder runs, WordParagraphFormatting formatting, WordRunFormatting? paragraphRun = null, WordRunFormatting? ownMark = null)
    {
        _inserted.Clear();
        IsExactWithRunsZero = false;
        WordRunFormatting baseRun = paragraphRun ?? _paragraphRun ?? formatting.RunFormatting;
        double baseFaceEm = WordParagraphFormatting.SingleLineHeightEmOf(baseRun.EffectiveFontName);
        bool isRaised = baseRun.IsSuperscript || baseRun.IsSubscript;
        if (_runs.Count == 0 && isRaised && _hasText) return baseFaceEm;         // text raised by the style: the paragraph's own line, not the mark's
        if (_runs.Count == 0)
        {
            // an empty paragraph is its mark's line: the mark's face at the mark's size, over the paragraph's size (Word: hon-yosef.doc's
            // empty para 2, a 13 pt David mark in a 13 pt Calibri paragraph, is 14.7 pt high - word-pdf.yml paragraphInfo)
            WordRunFormatting mark = ownMark ?? _mark ?? _markOf?.Invoke() ?? formatting.RunFormatting;
            double markPoints = PointsOf(mark), paragraphPoints = PointsOf(baseRun);
            double scale = markPoints > 0 && paragraphPoints > 0 ? markPoints / paragraphPoints : 1;
            return WordParagraphFormatting.SingleLineHeightEmOf(mark.EffectiveFontName) * scale;
        }
        if (formatting.HasAutoLineHeight)
            for (int i = _trailingSpaceStyles.Count - 1; i >= 0; i--) Insert(runs, _trailingSpaceStyles[i], "line-height:0;");
        double basePoints = PointsOf(baseRun) is > 0 and var points ? points : 10;
        double largestFaceEm = _runs.Max(run => run.FaceEm);
        bool isUniform = _runs.All(run => (run.Points <= 0 || Math.Abs(run.Points - basePoints) < 0.01)
                                          && string.Equals(run.Face, baseRun.EffectiveFontName, StringComparison.OrdinalIgnoreCase));
        // (raised by its points the text would make an exact line higher: LibreOffice itrform2.cxx SwTextFormatter::CalcRealHeight, Fix)
        if ((!isUniform || baseRun.PositionHalfPoints != 0) && formatting.HasExactLines)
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
        for (int i = _runs.Count - 1; i >= 0; i--)
        {
            (int at, int end, double faceEm, _, _) = _runs[i];
            string lineHeight = "line-height:" + (multiple * faceEm).ToString(WordParagraphFormatting.LineHeightEmFormat, CultureInfo.InvariantCulture) + ";";
            if (end == -2) Insert(runs, at, " style=\"" + lineHeight + "\"");
            else if (end < 0) Insert(runs, at, lineHeight);
            else { Insert(runs, end, "</span>"); Insert(runs, at, "<span style=\"" + lineHeight + "\">"); }
        }
        return 0;
    }

    private void Insert(StringBuilder html, int at, string text)
    {
        html.Insert(at, text);
        _inserted.Add((at, text.Length));
    }

    /// <summary>Where a position taken before <see cref="ApplyRuns"/> is now (what was inserted before it moves it; at it, not).</summary>
    public int Shifted(int position) => position + _inserted.Where(insert => insert.At < position).Sum(insert => insert.Length);
}
