using System.Text;

namespace FastDocView.Docx;

/// <summary>One bounded find step over paragraphs: hit blocks (ascending) and their match counts; where to go on.</summary>
public sealed record DocxFindStep(int[] HitBlocks, int[] HitCounts, int NextBlock, bool ReachedEnd);

/// <summary>One paragraph's matches and the text they are places in (as the edit offsets count it).</summary>
public sealed record DocxFoundPlaces(string Text, IReadOnlyList<WordSearchSpan> Spans);

/// <summary>
/// Replace: every match of <paramref name="Search"/> that can be replaced (<see cref="WordSearchSpan.IsReplaceable"/>) in
/// paragraphs <c>blockIndex</c>..<paramref name="EndBlock"/> (<paramref name="Occurrence"/> -1), or only match number
/// <paramref name="Occurrence"/> of paragraph <c>blockIndex</c> (Replace one), becomes <paramref name="Replacement"/>, literally.
/// One change of the body: one undo step, one index update; the journal keeps it as <see cref="DocxParagraphReplaceSpans"/>.
/// </summary>
public sealed record DocxParagraphReplaceFound(int EndBlock, DocxParagraphSearch Search, string Replacement, int Occurrence = -1) : DocxParagraphEdit;

/// <summary>The places a replace changed in one paragraph: [start, length, start, length, ...], ascending, as its text was before.</summary>
public sealed record DocxReplacedPlaces(int Block, int[] StartsAndLengths);

/// <summary>A replace as the journal keeps it: the places it changed (<paramref name="Places"/> by block, ascending), not what was searched for.</summary>
public sealed record DocxParagraphReplaceSpans(int EndBlock, DocxReplacedPlaces[] Places, string Replacement) : DocxParagraphEdit;

/// <summary>
/// Find / replace in an edited document: what the in-document search finds (<see cref="WordDocumentSearchMatcher"/>: niqqud and
/// teamim ignored, the maqaf a space, quote glyphs and letter case folded; or a query language, <see cref="IWordSearchSpanQuery"/>), with
/// each match's place in the paragraph's text as the edit offsets count it (<see cref="DocxParagraphEditor.Text"/>). The marks inside a match, and on its last letter, belong to it. A match never
/// spans paragraphs or a line break, nor runs across a note's mark (<see cref="DocxParagraphFind.MarkPlaces"/>). Not thread safe.
/// </summary>
public sealed class DocxParagraphSearch
{
    private readonly WordDocumentSearchMatcher _matcher;
    private readonly IWordSearchSpanQuery? _query;
    private readonly StringBuilder _line = new();     // a query language's text: the paragraph up to a line break, normalised
    private int[] _places = new int[256];             // the raw offset of each normalised character of the line
    private int _length;

    /// <param name="query">The text as typed.</param>
    /// <param name="language">The query language's reading of it, or null: <paramref name="query"/> is found as a substring.</param>
    public DocxParagraphSearch(string query, IWordSearchSpanQuery? language = null)
    {
        _matcher = new WordDocumentSearchMatcher(query, new WordDocumentSearchOptions(MatchCase: false));
        _query = language;
    }

    /// <summary>The matches of a paragraph; none in one the editor does not model (it is not replaced either).</summary>
    public List<WordSearchSpan> SpansIn(string paragraphXml) => SpansIn(paragraphXml, out _);

    /// <inheritdoc cref="SpansIn(string)"/>
    public List<WordSearchSpan> SpansIn(string paragraphXml, out string text)
    {
        try { text = DocxParagraphEditor.Text(paragraphXml); }
        catch (DocxEditRefusedException) { text = ""; return []; }
        List<WordSearchSpan> found = SpansInText(text);
        if (found.Count == 0) return found;
        int[] marks = DocxParagraphFind.MarkPlaces(paragraphXml);
        if (marks.Length > 0) found.RemoveAll(span => DocxParagraphFind.SpansMark(marks, span.Start, span.Length));
        return found;
    }

    /// <summary>The matches in a paragraph's text, ascending, never overlapping (leftmost first, as the in-document search counts them).</summary>
    internal List<WordSearchSpan> SpansInText(string text)
    {
        var found = new List<WordSearchSpan>();
        if (_query is null && _matcher.IsEmpty) return found;
        _matcher.Reset();
        _line.Clear();
        _length = 0;
        int seen = 0;
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c is '\r' or '\n' or '\u0007' or '\u000B' or '\u000C')      // as WordDocumentSearchMatcher.FeedTextCharacter
            {
                if (_query is null) _matcher.Separator(); else AddLineMatches(text, found);
                _length = 0;
                continue;
            }
            if (WordDocumentSearchMatcher.IsIgnoredMark(c)) continue;
            if (c == '\t') c = ' ';                                             // the search reads a tab as a space
            if (_length == _places.Length) Array.Resize(ref _places, _length * 2);
            _places[_length++] = i;
            // '<', '>', '&' are this text's own signs: the language would read HTML tags and entities in them
            if (_query is not null) { _line.Append(c is '\0' or '<' or '>' or '&' ? ' ' : char.ToLowerInvariant(WordDocumentSearchMatcher.Fold(c))); continue; }
            _matcher.Feed(c);
            if (_matcher.Count == seen) continue;
            seen = _matcher.Count;
            found.Add(Place(text, _length - _matcher.NeedleLength, _matcher.NeedleLength, isReplaceable: true));
        }
        if (_query is not null) AddLineMatches(text, found);
        return found;
    }

    private void AddLineMatches(string text, List<WordSearchSpan> found)
    {
        if (_line.Length == 0) return;
        foreach (WordSearchSpan span in _query!.MatchSpans(_line.ToString())) found.Add(Place(text, span.Start, span.Length, span.IsReplaceable));
        _line.Clear();
    }

    /// <summary>Normalised characters [start, start + length) of the line as a place in the text, the marks on the last letter included.</summary>
    private WordSearchSpan Place(string text, int start, int length, bool isReplaceable)
    {
        int from = _places[start], end = _places[start + length - 1] + 1;
        // paseq, sof pasuq and nun hafukha are ignored by the search too, but stand after the letter: they stay
        while (end < text.Length && WordDocumentSearchMatcher.IsIgnoredMark(text[end]) && text[end] is not ('\u05C0' or '\u05C3' or '\u05C6')) end++;
        return new WordSearchSpan(from, end - from, isReplaceable);
    }

    /// <summary>
    /// The paragraph with each place replaced, from the last to the first so the earlier offsets hold; the new text joins the
    /// run its match started in, and a custom note mark a match covers whole goes with its note, as typing over it does
    /// (<see cref="DocxParagraphEditor.ReplaceTextDeletingNotes"/>). Refused: a replacement holding a line end (one paragraph stays one).
    /// </summary>
    internal static string ReplacePlaces(string paragraphXml, int[] startsAndLengths, string replacement)
    {
        if (replacement.IndexOfAny(['\r', '\n']) >= 0)
            throw new DocxEditRefusedException("A replacement holding a line end is not made: find / replace keeps one paragraph one paragraph.");
        for (int i = startsAndLengths.Length - 2; i >= 0; i -= 2)
            paragraphXml = DocxParagraphEditor.ReplaceTextDeletingNotes(paragraphXml, startsAndLengths[i], startsAndLengths[i + 1], replacement);
        return paragraphXml;
    }
}
