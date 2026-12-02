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
/// line-height becomes the smallest run line over its own size - a strut no line is taller than for it.
/// </summary>
internal sealed class WordParagraphLineBoxes
{
    private readonly List<(int At, int End, double FaceEm)> _runs = new();   // End -1: a span's style="..." insertion point; else a bare text range
    private double _largestFaceEm, _smallestLinePoints = double.MaxValue, _largestLinePoints;
    private readonly double _baseFaceEm, _basePoints, _emptyFaceEm;

    /// <param name="paragraphRun">The paragraph's own run formatting (its tag's font and size).</param>
    /// <param name="mark">The paragraph mark's, when it differs: an empty paragraph's line is the mark's face.</param>
    public WordParagraphLineBoxes(WordRunFormatting paragraphRun, WordRunFormatting? mark = null)
    {
        _baseFaceEm = WordParagraphFormatting.SingleLineHeightEmOf(paragraphRun.EffectiveFontName);
        _emptyFaceEm = mark is null ? _baseFaceEm : WordParagraphFormatting.SingleLineHeightEmOf(mark.EffectiveFontName);
        _basePoints = PointsOf(paragraphRun, null);
    }

    /// <summary>The largest single line (em) of the faces noted; 0 = no text.</summary>
    public double LargestFaceEm => _largestFaceEm;

    private double PointsOf(WordRunFormatting run, double? fallback)
        => run.EffectiveFontSizeHalfPoints > 0 ? run.EffectiveFontSizeHalfPoints / 2.0 : fallback ?? 10;

    /// <summary>
    /// A shown run of text: written as a span whose style attribute's content starts at <paramref name="styleAt"/>, or bare text
    /// from <paramref name="textStart"/> to <paramref name="textEnd"/> (pass styleAt -1). A run with a line-height of its own
    /// (super / subscript: 0) adds no line.
    /// </summary>
    public void Note(WordRunFormatting run, int styleAt, int textStart, int textEnd, bool hasOwnLineHeight)
    {
        _trailingSpaceStyles.Clear();
        if (hasOwnLineHeight) return;
        double faceEm = WordParagraphFormatting.SingleLineHeightEmOf(run.EffectiveFontName);
        double line = faceEm * PointsOf(run, _basePoints);
        _largestFaceEm = Math.Max(_largestFaceEm, faceEm);
        _smallestLinePoints = Math.Min(_smallestLinePoints, line);
        _largestLinePoints = Math.Max(_largestLinePoints, line);
        _runs.Add(styleAt >= 0 ? (styleAt, -1, faceEm) : (textStart, textEnd, faceEm));
    }

    /// <summary>
    /// A run of only white space written as a span (its style content at <paramref name="styleAt"/>). At the paragraph's end it
    /// adds no line: Word's PDF of hon-yosef.doc page 13, a paragraph of 13 pt David ending in a 16 pt space, keeps its last line
    /// 14.8 pt like the others.
    /// </summary>
    public void NoteSpace(int styleAt, bool hasOwnLineHeight)
    {
        if (styleAt >= 0 && !hasOwnLineHeight) _trailingSpaceStyles.Add(styleAt);
    }

    private readonly List<int> _trailingSpaceStyles = new();

    /// <summary>
    /// Sets the paragraph's line-height (its open tag at <paramref name="tagStart"/>): the largest face's single line when every
    /// run's line is the same as the paragraph's own; else each run's own line-height and the smallest run line as the strut.
    /// Call before anything else is inserted into the paragraph's html.
    /// </summary>
    public void Apply(StringBuilder html, int tagStart, WordParagraphFormatting formatting)
    {
        if (_runs.Count > 0 && formatting.HasAutoLineHeight)
            for (int i = _trailingSpaceStyles.Count - 1; i >= 0; i--) html.Insert(_trailingSpaceStyles[i], "line-height:0;");
        if (_runs.Count == 0)
        {
            formatting.SetAutoLineHeight(html, tagStart, _emptyFaceEm);
            return;
        }
        double baseLine = _baseFaceEm * _basePoints;
        bool isUniform = _largestLinePoints - _smallestLinePoints < 0.01 && Math.Abs(_largestLinePoints - baseLine) < 0.01;
        if (isUniform || !formatting.HasAutoLineHeight)
        {
            formatting.SetAutoLineHeight(html, tagStart, _largestFaceEm);
            return;
        }
        double multiple = formatting.AutoLineMultiple;
        for (int i = _runs.Count - 1; i >= 0; i--)
        {
            (int at, int end, double faceEm) = _runs[i];
            string lineHeight = "line-height:" + (multiple * faceEm).ToString("0.###", CultureInfo.InvariantCulture) + ";";
            if (end < 0) html.Insert(at, lineHeight);
            else html.Insert(end, "</span>").Insert(at, "<span style=\"" + lineHeight + "\">");
        }
        formatting.SetAutoLineHeight(html, tagStart, _smallestLinePoints / _basePoints);
    }
}
