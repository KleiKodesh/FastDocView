using System.Runtime.CompilerServices;
using System.Xml;
using System.Xml.Linq;

namespace FastDocView;

/// <summary>
/// In-document search options. <see cref="MatchCase"/> true (the default) compares letters exactly, as the app's
/// book-view search does (Hebrew has no case); false folds both sides with <see cref="char.ToLowerInvariant"/>.
/// Footnotes / endnotes are never part of a block's search: a block counts only its own text (what its HTML shows - the
/// note reference mark, not the note body); notes are searched on their own with <see cref="IWordWindowedDocument.SearchNotes"/>.
/// </summary>
/// <param name="Query">A query language that is more than a substring (wildcards, fuzzy words, several words...): when set, the
/// search is not "the query as typed occurs" but "<see cref="IWordSearchQuery.CountMatches"/> says a paragraph matches" - the
/// caller's own rules over each paragraph's text (the same marks and quotes folded as for a substring search). Null = the
/// substring search, unchanged and as fast as ever.</param>
public sealed record WordDocumentSearchOptions(bool MatchCase = true, IWordSearchQuery? Query = null)
{
    public static readonly WordDocumentSearchOptions Default = new();
}

/// <summary>A caller's own match rules over one paragraph's text (see <see cref="WordDocumentSearchOptions.Query"/>). Must be
/// thread safe: one instance serves every file searched at once.</summary>
public interface IWordSearchQuery
{
    /// <summary>How many times the paragraph matches (0 = it does not). The text is one paragraph / cell / line.</summary>
    int CountMatches(string paragraph);
}

/// <summary>One match's place in the text it was found in. <see cref="IsReplaceable"/> false: a word found on its own, of a
/// query of several words that do not stand together there - shown as found, never replaced.</summary>
public readonly record struct WordSearchSpan(int Start, int Length, bool IsReplaceable = true);

/// <summary>A query language that also tells where its matches are (find / replace in an edited document, <see cref="Docx.DocxParagraphSearch"/>).</summary>
public interface IWordSearchSpanQuery : IWordSearchQuery
{
    /// <summary>The matches of the paragraph, ascending and never overlapping; empty when it does not match. The text as <see cref="IWordSearchQuery.CountMatches"/> gets it.</summary>
    IReadOnlyList<WordSearchSpan> MatchSpans(string paragraph);
}

/// <summary>
/// One bounded step of an in-document search. <see cref="HitBlocks"/>: the blocks of the scanned range whose text holds
/// the query, ascending; <see cref="HitCounts"/>, parallel to it: how many times the query occurs in each (the block's own
/// text only - the app's search steps match by match, as the book view does per line). For
/// <see cref="IWordWindowedDocument.SearchNotes"/> the "blocks" are note indexes (positions in
/// <see cref="IWordWindowedDocument.NoteReferences"/>) and the counts are each note's own. Occurrences never overlap (leftmost first, as the app's highlighter marks them). <see cref="NextBlock"/>:
/// where the next call continues; -1 once <see cref="ReachedEnd"/> (the index is complete and every block / note was scanned).
/// Only numbers are produced - no text is kept.
/// <see cref="ProvisionalBlocks"/>: blocks (for <see cref="IWordWindowedDocument.SearchNotes"/>: notes, <see cref="WordDocumentNoteHtml.IsProvisional"/>) of the scanned range (ascending, hit or not) whose searched text used something only
/// the final index knows - the same facts that mark a rendered block provisional (<see cref="WordDocumentBlockHtml.IsProvisional"/>:
/// a field reading the partial index, a web-archive sheet rule needing an end not indexed yet). Their counts may change: the host
/// searches them again once the index is complete (the same refresh signal as the provisional blocks it refetches) and replaces
/// their hits. Always empty on a complete index.
/// </summary>
public sealed record WordDocumentSearchBatch(int[] HitBlocks, int[] HitCounts, int NextBlock, bool ReachedEnd)
{
    public int[] ProvisionalBlocks { get; init; } = [];

    internal static WordDocumentSearchBatch Finish(List<int> hits, List<int> counts, int scannedEnd, bool isIndexComplete, int blockCount,
                                                   SortedSet<int>? provisional = null)
    {
        bool reachedEnd = isIndexComplete && scannedEnd >= blockCount;
        return new WordDocumentSearchBatch(hits.ToArray(), counts.ToArray(), reachedEnd ? -1 : scannedEnd, reachedEnd)
        {
            // kept even when this batch completed the index: its blocks were read while it was still building (the batch that ends
            // the pass) - a block read over the complete index reads no partial data, so it is never listed
            ProvisionalBlocks = provisional is null || provisional.Count == 0 ? [] : provisional.ToArray(),
        };
    }

    internal static readonly WordDocumentSearchBatch Nothing = new([], [], -1, true);
}

/// <summary>
/// The search's text comparison - the SAME normalisation as the KitveiHakodesh app's book-view search
/// (Core SeforimDbLineTextScan.NormalizeQuery / CountIn and vue-frontend utils/hebrewTextProcessing.ts
/// removeDiacriticsForSearch): Hebrew marks U+0591-U+05C7 except the maqaf are dropped; the maqaf U+05BE is a
/// space; every double-quote glyph (" U+05F4 U+201C U+201D U+201E) is '"'; every single-quote glyph
/// (' U+05F3 U+2018 U+2019 U+201A `) is '\''; the query is trimmed; letters compare exactly. Final letters are NOT folded
/// (the app does not fold them either). One KMP automaton fed character by character: no normalised copy is built.
/// <see cref="Separator"/> ends a paragraph / cell so a match never joins two of them. Every occurrence is counted
/// (<see cref="Count"/>); occurrences never overlap - after a match the automaton starts over, which is the leftmost
/// non-overlapping set the app's highlighter marks.
/// </summary>
public sealed class WordDocumentSearchMatcher
{
    private readonly string _needle;
    private readonly int[] _fail;
    private readonly bool _foldCase;
    private int _state;
    private int _count;
    private readonly IWordSearchQuery? _query;                        // a query language: the text is kept per block and judged by it
    private readonly System.Text.StringBuilder? _text;               // ... the block's text, paragraphs split by '\n'
    private bool _textChanged;
    private readonly List<System.Text.StringBuilder>? _captured;   // text capture (WordDocumentText): one entry per block / note
    private System.Text.StringBuilder? _entry;                       // the entry the current block / note writes to

    /// <summary>
    /// A matcher that matches nothing and instead keeps the raw text it is fed (<see cref="WordDocumentText"/>): the
    /// first character after a <see cref="Reset"/> opens a new entry and <see cref="Count"/> becomes that entry's number
    /// (1-based), so every block / note with text is a "hit" whose count names its text (<see cref="CapturedText"/>).
    /// A block re-fed by a fallback simply opens a fresh entry; the batch's final counts point at the right ones.
    /// Separators become line breaks inside the entry.
    /// </summary>
    internal static WordDocumentSearchMatcher ForTextCapture() => new(new List<System.Text.StringBuilder>());

    private WordDocumentSearchMatcher(List<System.Text.StringBuilder> captured)
    {
        _needle = "";
        _fail = [];
        _captured = captured;
    }

    internal bool IsCapturingText => _captured is not null;

    /// <summary>The text of capture entry <paramref name="count"/> (a batch's hit count), without trailing line breaks.</summary>
    internal string CapturedText(int count) => _captured![count - 1].ToString().TrimEnd('\n');

    /// <summary>The count of a block read in two parts: <paramref name="before"/>, the first part's, and what was fed since the last <see cref="Reset"/>. Capturing, the texts become one entry.</summary>
    internal int CountWith(int before)
    {
        if (before == 0) return Count;
        if (_captured is null) return before + Count;
        if (_entry is not null)
        {
            System.Text.StringBuilder first = _captured[before - 1];
            if (first.Length > 0 && first[first.Length - 1] != '\n') first.Append('\n');
            first.Append(_entry);
        }
        return before;
    }

    /// <summary>Text capture: the next characters extend entry <paramref name="count"/> (a block's later texts, e.g. .odt charts).</summary>
    internal void ResumeCapture(int count)
    {
        _entry = _captured![count - 1];
        Count = count;
        Separator();
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private void Capture(char c)
    {
        if (_entry is null)
        {
            _entry = new System.Text.StringBuilder();
            _captured!.Add(_entry);
            Count = _captured.Count;
        }
        _entry.Append(c);
    }

    public WordDocumentSearchMatcher(string query, WordDocumentSearchOptions? options = null)
    {
        _foldCase = !(options ?? WordDocumentSearchOptions.Default).MatchCase;
        _query = options?.Query;
        if (_query is not null) { _text = new System.Text.StringBuilder(); _needle = ""; _fail = []; return; }
        _needle = Normalize(query ?? "", _foldCase);
        _fail = new int[_needle.Length];
        for (int i = 1, k = 0; i < _needle.Length; i++)
        {
            while (k > 0 && _needle[i] != _needle[k]) k = _fail[k - 1];
            if (_needle[i] == _needle[k]) k++;
            _fail[i] = k;
        }
    }

    /// <summary>The characters a match has after the normalisation (a plain search; 0 with a query language).</summary>
    internal int NeedleLength => _needle.Length;

    public bool IsEmpty => _needle.Length == 0 && _captured is null && _query is null;

    /// <summary>How many (non-overlapping) occurrences of the needle were seen since the last <see cref="Reset"/>.</summary>
    public int Count
    {
        get { if (_query is not null && _textChanged) JudgeText(); return _count; }
        private set => _count = value;
    }

    /// <summary>A query language's count: the sum over the block's paragraphs, judged when asked (never per character).</summary>
    private void JudgeText()
    {
        _textChanged = false;
        string text = _text!.ToString();
        int count = 0;
        int start = 0;
        while (start <= text.Length)
        {
            int end = text.IndexOf('\n', start);
            if (end < 0) end = text.Length;
            if (end > start) count += _query!.CountMatches(start == 0 && end == text.Length ? text : text.Substring(start, end - start));
            start = end + 1;
        }
        _count = count;
    }

    /// <summary>True once the needle was seen since the last <see cref="Reset"/>.</summary>
    public bool Found => Count > 0;

    public void Reset() { _state = 0; _count = 0; _entry = null; if (_text is not null) { _text.Clear(); _textChanged = false; } }

    /// <summary>The partial match and count, to undo a feed that turned out to need another reader (<see cref="RestoreState"/>).</summary>
    internal (int state, int count) SaveState() => (_text is null ? _state : _text.Length, _count);

    internal void RestoreState((int state, int count) saved)
    {
        if (_text is null) _state = saved.state; else { _text.Length = saved.state; _textChanged = true; }
        _count = saved.count;
    }

    /// <summary>A point to undo text back to (<see cref="RollBack"/>): partial match, count and, when capturing, the captured text.</summary>
    internal readonly record struct Position(int State, int Count, System.Text.StringBuilder? Entry, int EntryLength, int CapturedCount);

    internal Position Mark() => new(_text is null ? _state : _text.Length, _count, _entry, _entry?.Length ?? 0, _captured?.Count ?? 0);

    /// <summary>Forgets everything fed since <paramref name="position"/> (text that turned out not to be shown, e.g. a hidden paragraph).</summary>
    internal void RollBack(Position position)
    {
        if (_text is null) _state = position.State; else { _text.Length = position.State; _textChanged = true; }
        _count = position.Count;
        if (_captured is null) return;
        if (_captured.Count > position.CapturedCount) _captured.RemoveRange(position.CapturedCount, _captured.Count - position.CapturedCount);
        _entry = position.Entry;
        if (_entry is not null) _entry.Length = position.EntryLength;
    }

    /// <summary>A paragraph / cell / line boundary: the partial match is dropped.</summary>
    public void Separator()
    {
        _state = 0;
        if (_text is { Length: > 0 } && _text[_text.Length - 1] != '\n') _text.Append('\n');
        if (_entry is { Length: > 0 } entry && entry[entry.Length - 1] != '\n') entry.Append('\n');
    }

    public static bool IsIgnoredMark(char c) => c >= '֑' && c <= 'ׇ' && c != '־';

    public static char Fold(char c) => c switch
    {
        '־' => ' ',
        '"' or '״' or '“' or '”' or '„' => '"',
        '\'' or '׳' or '‘' or '’' or '‚' or '`' => '\'',
        _ => c,
    };

    private static string Normalize(string query, bool foldCase)
    {
        var text = new System.Text.StringBuilder(query.Length);
        foreach (char c in query.Trim())
        {
            if (IsIgnoredMark(c)) continue;
            char folded = Fold(c);
            text.Append(foldCase ? char.ToLowerInvariant(folded) : folded);
        }
        return text.ToString();
    }

    /// <summary>One character of document text (raw: the marks and quotes are normalised here).</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void Feed(char c)
    {
        if (_captured is not null) { Capture(c); return; }
        if (IsIgnoredMark(c)) return;
        c = Fold(c);
        if (_foldCase) c = char.ToLowerInvariant(c);
        if (_text is not null) { _text.Append(c == (char)0 ? ' ' : c); _textChanged = true; return; }
        while (_state > 0 && _needle[_state] != c) _state = _fail[_state - 1];
        if (_needle[_state] == c) _state++;
        if (_state == _needle.Length) { Count++; _state = 0; }
    }

    public void Feed(ReadOnlySpan<char> text)
    {
        foreach (char c in text) FeedTextCharacter(c);
    }

    /// <summary>One character of a text run: a line / paragraph control character is a separator, anything else <see cref="Feed(char)"/>.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void FeedTextCharacter(char c)
    {
        if (c is '\r' or '\n' or '\u0007' or '\u000B' or '\u000C') Separator(); else Feed(c);
    }

    /// <summary>
    /// Already-decoded text as UTF-8 bytes (markup and entities resolved by the caller), decoded here character by
    /// character - the same characters <see cref="Feed(ReadOnlySpan{char})"/> gets from the decoded string, with no
    /// string built. A malformed sequence feeds U+FFFD per bad byte.
    /// </summary>
#if NET
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]   // optimised from the first call: a search runs in short bursts
#endif
    public void FeedUtf8(ReadOnlySpan<byte> text)
    {
        int length = text.Length;
        FirstLetterBytes? skip = _captured is null && _query is null && _needle.Length > 0 ? _firstLetterBytes ??= FirstLetterBytes.For(_needle[0], _foldCase) : null;
        if (skip is { IsUsable: false }) skip = null;
        for (int i = 0; i < length;)
        {
            if (_state == 0 && skip is not null)
            {
                // no match under way: only a character that is the needle's first letter can change anything, so jump
                // (vectorised, on the raw bytes) to the next place one can start; a lead byte is always a character boundary
                int next = skip.IndexIn(text.Slice(i));
                if (next < 0) return;
                i += next;
            }
            int b = text[i];
            if (b < 0x80) { FeedTextCharacter((char)b); i++; continue; }
            int codePoint;
            if ((b & 0xE0) == 0xC0 && i + 1 < length && (text[i + 1] & 0xC0) == 0x80)
            { codePoint = ((b & 0x1F) << 6) | (text[i + 1] & 0x3F); i += 2; }
            else if ((b & 0xF0) == 0xE0 && i + 2 < length && (text[i + 1] & 0xC0) == 0x80 && (text[i + 2] & 0xC0) == 0x80)
            { codePoint = ((b & 0x0F) << 12) | ((text[i + 1] & 0x3F) << 6) | (text[i + 2] & 0x3F); i += 3; }
            else if ((b & 0xF8) == 0xF0 && i + 3 < length && (text[i + 1] & 0xC0) == 0x80 && (text[i + 2] & 0xC0) == 0x80 && (text[i + 3] & 0xC0) == 0x80)
            { codePoint = ((b & 0x07) << 18) | ((text[i + 1] & 0x3F) << 12) | ((text[i + 2] & 0x3F) << 6) | (text[i + 3] & 0x3F); i += 4; }
            else { codePoint = 0xFFFD; i++; }
            FeedCodePoint(codePoint);
        }
    }

    private FirstLetterBytes? _firstLetterBytes;

    /// <summary>
    /// The UTF-8 bytes where a plain search's needle can start: every character that <see cref="Feed(char)"/> turns into the
    /// needle's first letter (marks, quote folding and case folding applied), as its full encoding when there is one such
    /// character, else as the set of their lead bytes. Built once per first letter and case mode in the process.
    /// </summary>
    private sealed class FirstLetterBytes
    {
        private readonly byte[] _sequence = [];   // the one form's encoding
        private readonly byte[] _leads = [];      // several forms: their distinct lead bytes

        /// <summary>False: no skipping (a first letter that is a surrogate half or U+FFFD can come from malformed or 4-byte text).</summary>
        public bool IsUsable { get; }

        private static readonly Dictionary<(char, bool), FirstLetterBytes> Built = new();

        public static FirstLetterBytes For(char first, bool foldCase)
        {
            lock (Built)
            {
                if (!Built.TryGetValue((first, foldCase), out FirstLetterBytes? bytes)) Built[(first, foldCase)] = bytes = new FirstLetterBytes(first, foldCase);
                return bytes;
            }
        }

        private FirstLetterBytes(char first, bool foldCase)
        {
            if (char.IsSurrogate(first) || first == '�') return;
            var forms = new List<char>();
            for (int c = 0; c <= char.MaxValue; c++)
            {
                char character = (char)c;
                if (char.IsSurrogate(character) || IsIgnoredMark(character)) continue;
                char folded = Fold(character);
                if (foldCase) folded = char.ToLowerInvariant(folded);
                if (folded == first) forms.Add(character);
            }
            if (forms.Count == 0) return;
            var encoding = System.Text.Encoding.UTF8;
            if (forms.Count == 1) _sequence = encoding.GetBytes(new[] { forms[0] });
            else
            {
                var leads = new SortedSet<byte>();
                foreach (char form in forms) leads.Add(encoding.GetBytes(new[] { form })[0]);
                _leads = [.. leads];
            }
            IsUsable = true;
        }

        public int IndexIn(ReadOnlySpan<byte> text) => _sequence.Length > 0 ? text.IndexOf(_sequence)
            : _leads.Length switch
            {
                1 => text.IndexOf(_leads[0]),
                2 => text.IndexOfAny(_leads[0], _leads[1]),
                3 => text.IndexOfAny(_leads[0], _leads[1], _leads[2]),
                _ => text.IndexOfAny(_leads),
            };
    }

    /// <summary>One Unicode scalar: a supplementary one is fed as its two UTF-16 halves, as a string holds it.</summary>
    public void FeedCodePoint(int codePoint)
    {
        if (codePoint < 0x10000) { FeedTextCharacter((char)codePoint); return; }
        codePoint -= 0x10000;
        Feed((char)(0xD800 + (codePoint >> 10)));
        Feed((char)(0xDC00 + (codePoint & 0x3FF)));
    }

    /// <summary>
    /// An HTML fragment walked exactly as the app's search walks a line's HTML (SeforimDbLineTextScan.CountIn): tags
    /// skipped, a stray '>' dropped, a quote entity becomes its quote, any other entity one sentinel character.
    /// </summary>
    public void FeedHtml(string html) => FeedHtml(html, separatesParagraphs: false);

    /// <summary>
    /// <see cref="FeedHtml(string)"/>; with <paramref name="separatesParagraphs"/> a paragraph-level tag (p, div, li, td,
    /// th, tr, table, h1-h6, br, blockquote, ul, ol) is a <see cref="Separator"/> - a match never joins two paragraphs,
    /// as in the block search.
    /// </summary>
    public void FeedHtml(string html, bool separatesParagraphs)
    {
        int i = 0, length = html.Length;
        while (i < length)
        {
            char ch = html[i];
            if (ch == '<')
            {
                int close = html.IndexOf('>', i + 1);
                if (close < 0) break;
                if (separatesParagraphs && IsParagraphTag(html, i + 1, close)) Separator();
                i = close + 1;
                continue;
            }
            if (ch == '>') { i++; continue; }
            if (ch == '&')
            {
                int entityEnd = -1;
                for (int j = i + 1; j < length && j <= i + 12; j++)
                {
                    char c = html[j];
                    if (c == ';') { entityEnd = j; break; }
                    if (c is ' ' or '\t' or '\n' or '<') break;
                }
                if (entityEnd >= 0)
                {
                    if (_captured is not null)
                    {
                        // the capture keeps the character the entity stands for (the matcher's one sentinel would be noise)
                        foreach (char decoded in System.Net.WebUtility.HtmlDecode(html.Substring(i, entityEnd - i + 1))) Feed(decoded);
                        i = entityEnd + 1;
                        continue;
                    }
                    Feed(html.Substring(i, entityEnd - i + 1).ToLowerInvariant() switch
                    {
                        "&quot;" or "&#34;" or "&#x22;" => '"',
                        "&apos;" or "&#39;" or "&#x27;" => '\'',
                        _ => '\0',
                    });
                    i = entityEnd + 1;
                    continue;
                }
            }
            Feed(ch);
            i++;
        }
    }

    private static bool IsParagraphTag(string html, int start, int end)
    {
        if (start < end && html[start] == '/') start++;
        int nameEnd = start;
        while (nameEnd < end && char.IsLetterOrDigit(html[nameEnd])) nameEnd++;
        switch (nameEnd - start)
        {
            case 1: return char.ToLowerInvariant(html[start]) == 'p';
            case 2:
                string two = html.Substring(start, 2).ToLowerInvariant();
                return two is "li" or "td" or "th" or "tr" or "br" or "ul" or "ol" || (two[0] == 'h' && two[1] is >= '1' and <= '6');
            case 3: return string.Compare(html, start, "div", 0, 3, StringComparison.OrdinalIgnoreCase) == 0;
            case 5: return string.Compare(html, start, "table", 0, 5, StringComparison.OrdinalIgnoreCase) == 0;
            case 10: return string.Compare(html, start, "blockquote", 0, 10, StringComparison.OrdinalIgnoreCase) == 0;
            default: return false;
        }
    }
}

/// <summary>
/// The ONE block-text path of a document: <see cref="IWordWindowedDocument.Search"/> and <see cref="WordDocumentText"/>
/// (GetText) both read blocks only through <see cref="ScanBlocks"/> - they must stay one path, so upgrading the search
/// text upgrades GetText and the other way round (DocumentTextTest compares them block by block). The notes have one path too: SearchNotes and
/// GetNotes both scan through <see cref="WordDocumentNoteSearch"/>.
/// </summary>
internal interface IWordDocumentSearchScan
{
    WordDocumentSearchBatch ScanBlocks(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan);
}

/// <summary>
/// The notes search every format shares (<see cref="IWordWindowedDocument.SearchNotes"/>): each note's rendered HTML as
/// the notes pane shows it (<see cref="WordWindowedDocumentHostExtensions.RenderNotesForDisplay"/>), walked as the app's
/// highlighter walks it (tags skipped, an entity one character, Hebrew marks dropped) with paragraph tags as separators.
/// Only the notes of the batch are rendered (a bounded page at a time), never all of them.
/// </summary>
internal static class WordDocumentNoteSearch
{
    private const int NotesPerRender = 50;

    public static WordDocumentSearchBatch Search(IWordWindowedDocument document, string query, WordDocumentSearchOptions options, int fromNote, int maxNotesToScan)
        => Search(document, new WordDocumentSearchMatcher(query, options), fromNote, maxNotesToScan);

    /// <summary>The same scan with a caller's matcher (<see cref="WordDocumentText"/> captures the text through it).</summary>
    public static WordDocumentSearchBatch Search(IWordWindowedDocument document, WordDocumentSearchMatcher matcher, int fromNote, int maxNotesToScan)
    {
        if (matcher.IsEmpty) return WordDocumentSearchBatch.Nothing;
        fromNote = Math.Max(0, fromNote);
        bool isIndexComplete = document.IsIndexComplete;       // read first: once complete, the note count below is final
        int known = document.NoteReferences.Count;
        int end = (int)Math.Min(known, (long)fromNote + Math.Max(1, maxNotesToScan));
        var hits = new List<int>();
        var counts = new List<int>();
        var provisional = new SortedSet<int>();    // notes drawn with what only the final index knows: searched again by the host
        for (int first = fromNote; first < end; first += NotesPerRender)
        {
            IReadOnlyList<WordDocumentNoteHtml> notes = document.RenderNotesForDisplay(first, Math.Min(NotesPerRender, end - first));
            for (int i = 0; i < notes.Count; i++)
            {
                matcher.Reset();
                matcher.FeedHtml(notes[i].Html, separatesParagraphs: true);
                if (matcher.Count > 0) { hits.Add(first + i); counts.Add(matcher.Count); }
                if (notes[i].IsProvisional) provisional.Add(first + i);
            }
            if (notes.Count == 0) break;
        }
        return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromNote), isIndexComplete, known, provisional);
    }
}

/// <summary>
/// Plain text of one block's XML for the search, straight from its bytes (no XElement tree, no rendering): a
/// forward-only <see cref="XmlReader"/> over the block's byte range, with the part root's namespace declarations as
/// context. Paragraph ends are separators. A malformed block feeds what precedes its first error.
/// </summary>
internal sealed class WordXmlSearchText
{
    public const string WordprocessingNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public const string WordprocessingStrictNamespace = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    public const string OdfTextNamespace = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
    public const string MarkupCompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    public const string DiagramNamespace = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    public const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    public const string ChartExNamespace = "http://schemas.microsoft.com/office/drawing/2014/chartex";
    public const string VmlNamespace = "urn:schemas-microsoft-com:vml";
    public const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public const string OdfOfficeNamespace = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    public const string OdfDrawingNamespace = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
    public const string OdfTableNamespace = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";

    /// <summary>
    /// Where an .odt element sits, as far as the renderer (<c>OdtBlockHtmlRenderer</c>) shows its text: paragraph content,
    /// a draw:frame's children, a draw:text-box's children, or a note body (blocks again).
    /// </summary>
    internal enum OdfTextContext : byte { Paragraph, Frame, TextBox, NoteBody, Shape, ShapeGroup, BoxContent }

    /// <summary>
    /// Whether the renderer shows nothing of an element that opens in <paramref name="context"/> (it is skipped whole), and
    /// the context it opens (null: none). In a paragraph: only the text namespace and draw:a / draw:frame render
    /// (svg:title / svg:desc, shapes, images, controls and every other namespace render nothing), and text:ruby-text /
    /// text:hidden-text / text:hidden-paragraph are hidden; of a frame only its draw:text-box, of a text box only its
    /// text:p / text:h; of a drawn shape (draw:custom-shape / draw:rect / draw:ellipse / draw:line) only its text:p / text:h;
    /// of a draw:g only the shapes the renderer draws. Outside a paragraph (a note body, between
    /// blocks) nothing extra is skipped.
    /// </summary>
    /// <summary>An element's local name as bytes for <see cref="IsHiddenOdf"/>; the rules' names are short ASCII, so a longer or non-ASCII name is none of them.</summary>
    private static ReadOnlySpan<byte> AsciiName(string name, byte[] buffer)
    {
        if (name.Length > buffer.Length) return "?"u8;
        for (int i = 0; i < name.Length; i++)
        {
            if (name[i] > 127) return "?"u8;
            buffer[i] = (byte)name[i];
        }
        return buffer.AsSpan(0, name.Length);
    }

    internal static bool IsHiddenOdf(OdfTextContext? context, bool isText, bool isDrawing, ReadOnlySpan<byte> localName, out OdfTextContext? opens, bool isTable = false)
    {
        opens = null;
        if (isText && (WordXmlBytes.Is(localName, "p") || WordXmlBytes.Is(localName, "h"))) { opens = OdfTextContext.Paragraph; return context is OdfTextContext.Frame or OdfTextContext.ShapeGroup; }
        if (isText && WordXmlBytes.Is(localName, "note-body")) opens = OdfTextContext.NoteBody;
        // a block that is a drawing (a page-anchored frame or shape between paragraphs) is read like one inside a paragraph
        if (context is null && isDrawing) context = OdfTextContext.Paragraph;
        switch (context)
        {
            case OdfTextContext.Paragraph:
                if (isText) return WordXmlBytes.Is(localName, "ruby-text") || WordXmlBytes.Is(localName, "hidden-text") || WordXmlBytes.Is(localName, "hidden-paragraph");
                if (isDrawing && WordXmlBytes.Is(localName, "a")) return false;
                if (isDrawing && WordXmlBytes.Is(localName, "frame")) { opens = OdfTextContext.Frame; return false; }
                return !IsDrawnShapeOdf(isDrawing, localName, out opens);
            case OdfTextContext.ShapeGroup:
                return !IsDrawnShapeOdf(isDrawing, localName, out opens);
            case OdfTextContext.Shape:
                // text:p / text:h returned above; a shape's lists show (ODF 1.3 part 3 10.3: shapes hold text:p and text:list);
                // draw:enhanced-geometry, svg:title / svg:desc, glue points ... hidden
                if (isText && WordXmlBytes.Is(localName, "list")) { opens = OdfTextContext.BoxContent; return false; }
                return true;
            case OdfTextContext.Frame:
                if (isDrawing && WordXmlBytes.Is(localName, "text-box")) { opens = OdfTextContext.TextBox; return false; }
                return true;
            case OdfTextContext.TextBox:
                // text:p / text:h returned above; lists, tables and sections in a text box are drawn (OdtBlockHtmlRenderer.RenderBoxBlock)
                if ((isText && (WordXmlBytes.Is(localName, "list") || WordXmlBytes.Is(localName, "section"))) || (isTable && WordXmlBytes.Is(localName, "table")))
                { opens = OdfTextContext.BoxContent; return false; }
                return true;
            default:
                return false;
        }
    }

    /// <summary>A shape <see cref="Odt.OdtBlockHtmlRenderer"/> draws, and the context its children are read in (null: none of its text shows).</summary>
    private static bool IsDrawnShapeOdf(bool isDrawing, ReadOnlySpan<byte> localName, out OdfTextContext? opens)
    {
        opens = null;
        if (!isDrawing) return false;
        if (WordXmlBytes.Is(localName, "custom-shape") || WordXmlBytes.Is(localName, "rect") || WordXmlBytes.Is(localName, "ellipse")
            || WordXmlBytes.Is(localName, "circle") || WordXmlBytes.Is(localName, "line") || WordXmlBytes.Is(localName, "polygon")
            || WordXmlBytes.Is(localName, "polyline") || WordXmlBytes.Is(localName, "path") || WordXmlBytes.Is(localName, "connector")
            || WordXmlBytes.Is(localName, "measure") || WordXmlBytes.Is(localName, "caption") || WordXmlBytes.Is(localName, "regular-polygon"))
        { opens = OdfTextContext.Shape; return true; }
        if (WordXmlBytes.Is(localName, "g")) { opens = OdfTextContext.ShapeGroup; return true; }
        return false;
    }

    private readonly XmlParserContext _context;
    private readonly XmlReaderSettings _settings;

    public WordXmlSearchText(string rootOpenTag)
    {
        var names = new NameTable();
        var namespaces = new XmlNamespaceManager(names);
        // the root tag's own declarations, read by a parser (never by hand)
        string rootName = Docx.DocxXmlFragment.RootElementName(rootOpenTag);
        using (var root = XmlReader.Create(new StringReader(rootOpenTag + "</" + rootName + ">"), new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore }))
        {
            root.MoveToContent();
            if (root.MoveToFirstAttribute())
                do
                {
                    if (root.Prefix == "xmlns") namespaces.AddNamespace(root.LocalName, root.Value);
                    else if (root.Name == "xmlns") namespaces.AddNamespace("", root.Value);
                } while (root.MoveToNextAttribute());
        }
        _context = new XmlParserContext(names, namespaces, null, XmlSpace.None);
        _settings = new XmlReaderSettings
        {
            ConformanceLevel = ConformanceLevel.Fragment, DtdProcessing = DtdProcessing.Ignore, CheckCharacters = false,
            IgnoreComments = true, IgnoreProcessingInstructions = true, NameTable = names,
        };
    }

    private XmlReader Open(byte[] bytes, int start, int length) => XmlReader.Create(new MemoryStream(bytes, start, length, writable: false), _settings, _context);

    private static bool IsWordprocessing(string ns) => ns is WordprocessingNamespace or WordprocessingStrictNamespace;

    /// <summary>
    /// A .docx body block: the character content of w:t (w:delText, field codes w:instrText and everything else are not
    /// text Word shows); w:tab a space; w:br / w:cr and the end of each w:p separators; w:pPr / w:rPr and mc:Fallback skipped.
    /// </summary>
    public void FeedOoxml(byte[] bytes, int start, int length, WordDocumentSearchMatcher matcher, List<string>? drawingRelationshipIds = null,
                          Docx.DocxSearchFields? fields = null)
    {
        try
        {
            using XmlReader reader = Open(bytes, start, length);
            int textDepth = -1;
            int instructionDepth = -1;             // the open w:instrText
            var simpleFields = new List<(int depth, bool separated)>();   // open w:fldSimple elements
            bool skipped = false;                  // Skip() already moved to the next node
            int rowDepth = -1, rowPropertiesDepth = -1;    // the last w:tr begun, its w:trPr while open
            bool rubyGuideHasComma = false;        // the last ruby guide had a comma: Word's Find reads it as written and not its base
            int rubyBaseDepth = -1;                // the open w:rubyBase (its ")" are not drawn)
            int boxDepth = -1;                     // the open w:txbxContent: its paragraphs are not the block's
            if (fields is not null) fields.Paragraph = -1;
            void CountParagraph()                  // of the element met, also in a row that is skipped
            {
                if (reader.Depth <= boxDepth) boxDepth = -1;
                if (fields is null || boxDepth >= 0 || !IsWordprocessing(reader.NamespaceURI)) return;
                if (reader.LocalName == "p") fields.Paragraph++;
                else if (reader.LocalName == "txbxContent" && !reader.IsEmptyElement) boxDepth = reader.Depth;
            }
            while (skipped ? !reader.EOF : reader.Read())
            {
                skipped = false;
                switch (reader.NodeType)
                {
                    case XmlNodeType.Element:
                        // properties (w:pPr tab stops) and the fallback copy of mc:AlternateContent are not text
                        if (reader.LocalName == "Fallback" && reader.NamespaceURI == MarkupCompatibilityNamespace) { reader.Skip(); skipped = true; continue; }
                        // VML WordArt: the v:textpath string is the text it shows
                        if (reader.LocalName == "textpath" && reader.NamespaceURI == VmlNamespace && reader.GetAttribute("string") is { Length: > 0 } wordArt) { matcher.Separator(); matcher.Feed(wordArt.AsSpan()); matcher.Separator(); }
                        // a SmartArt (dgm:relIds r:dm) or chart (c:chart r:id) drawing: its part's text is fed after the block
                        if (drawingRelationshipIds is not null && reader.LocalName == "relIds" && reader.NamespaceURI == DiagramNamespace && reader.GetAttribute("dm", RelationshipsNamespace) is { } diagram)
                            drawingRelationshipIds.Add(reader.GetAttribute("lo", RelationshipsNamespace) is { Length: > 0 } layout ? diagram + " " + layout : diagram);
                        if (drawingRelationshipIds is not null && reader.LocalName == "chart" && reader.NamespaceURI is ChartNamespace or ChartExNamespace && reader.GetAttribute("id", RelationshipsNamespace) is { } chart) drawingRelationshipIds.Add(chart);
                        if (!IsWordprocessing(reader.NamespaceURI)) break;
                        CountParagraph();
                        // properties, the source of a tracked move (Word's final view hides it) and a ruby's guide (read below:
                        // searched before its base, as Word's Find) are not body text
                        if (reader.LocalName == "rt" && !reader.IsEmptyElement)
                        {
                            // searched before its base, as Word's Find reads a phonetic guide (DocxRubyText.SearchText, as DocxSearchTextScanner)
                            var guide = (XElement)XNode.ReadFrom(reader);
                            string guideText = string.Concat(guide.Descendants().Where(e => e.Name.LocalName == "t").Select(e => e.Value));
                            matcher.Feed(DocxHtml.DocxRubyText.SearchText(guideText, out rubyGuideHasComma).AsSpan());
                            skipped = true;
                            continue;
                        }
                        if (reader.LocalName is "pPr" or "rPr" or "moveFrom" or "rt") { reader.Skip(); skipped = true; continue; }
                        if (reader.LocalName == "tr") { if (!reader.IsEmptyElement) rowDepth = reader.Depth; }
                        else if (reader.LocalName == "trPr") { if (!reader.IsEmptyElement && reader.Depth == rowDepth + 1) rowPropertiesDepth = reader.Depth; }
                        else if (reader.LocalName == "del" && rowPropertiesDepth >= 0 && reader.Depth == rowPropertiesDepth + 1)
                        {
                            // a row whose deletion is tracked is not drawn (DocxBlockHtmlRenderer): on to its end
                            while (reader.Read() && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == rowDepth))
                            {
                                while (reader.NodeType == XmlNodeType.Element && reader.LocalName == "Fallback" && reader.NamespaceURI == MarkupCompatibilityNamespace) reader.Skip();
                                if (reader.NodeType == XmlNodeType.Element) CountParagraph();
                            }
                            rowPropertiesDepth = -1;
                            skipped = true;
                            continue;
                        }
                        if (reader.LocalName == "rubyBase")
                        {
                            // the base as Word prints it, every ")" dropped; after a guide with a comma Word's Find reads none of it
                            if (rubyGuideHasComma) { rubyGuideHasComma = false; reader.Skip(); skipped = true; continue; }
                            if (!reader.IsEmptyElement) rubyBaseDepth = reader.Depth;
                        }
                        if (fields is not null)
                        {
                            // a w:fldSimple's result starts at its first run-level child (the renderer separates before rendering any)
                            if (simpleFields.Count > 0 && !simpleFields[simpleFields.Count - 1].separated && reader.Depth == simpleFields[simpleFields.Count - 1].depth + 1
                                && reader.LocalName is "r" or "hyperlink" or "fldSimple" or "smartTag" or "ins" or "sdt" or "customXml")
                            {
                                simpleFields[simpleFields.Count - 1] = (simpleFields[simpleFields.Count - 1].depth, true);
                                fields.Separate(matcher);
                            }
                            switch (reader.LocalName)
                            {
                                case "fldChar":
                                {
                                    string? type = reader.GetAttribute("fldCharType", reader.NamespaceURI);
                                    bool dirty = IsOn(reader.GetAttribute("dirty", reader.NamespaceURI)), locked = IsOn(reader.GetAttribute("fldLock", reader.NamespaceURI));
                                    Fields.WordFormFieldState? form = null;
                                    if (!reader.IsEmptyElement)
                                    {
                                        form = DocxHtml.DocxBlockHtmlRenderer.FormFieldState((XElement)XNode.ReadFrom(reader));
                                        skipped = true;
                                    }
                                    if (type == "begin") fields.Begin(dirty, locked, form);
                                    else if (type == "separate") fields.Separate(matcher);
                                    else if (type == "end") fields.End(matcher);
                                    continue;
                                }
                                case "instrText":
                                    if (!reader.IsEmptyElement) instructionDepth = reader.Depth;
                                    continue;
                                case "fldSimple":
                                    fields.Begin(IsOn(reader.GetAttribute("dirty", reader.NamespaceURI)), IsOn(reader.GetAttribute("fldLock", reader.NamespaceURI)), null);
                                    fields.Instruction(reader.GetAttribute("instr", reader.NamespaceURI) ?? "");
                                    if (reader.IsEmptyElement) fields.End(matcher);
                                    else simpleFields.Add((reader.Depth, false));
                                    continue;
                                case "txbxContent":
                                    if (!reader.IsEmptyElement) fields.EnterTextBox(reader.Depth);
                                    continue;
                            }
                        }
                        if (reader.LocalName == "t" && !reader.IsEmptyElement) textDepth = reader.Depth;
                        else if (reader.LocalName == "tab") { if (fields is null || fields.Shows("\t")) matcher.Feed(' '); }
                        else if (reader.LocalName == "sym" && IsWordprocessing(reader.NamespaceURI))
                        {
                            // a symbol in a run is drawn (DocxBlockHtmlRenderer.RenderSymbol), so searched
                            if (DocxHtml.DocxBlockHtmlRenderer.SymbolCharacter(reader.GetAttribute("char", reader.NamespaceURI), reader.GetAttribute("font", reader.NamespaceURI)) is { } character
                                && (fields is null || fields.IsIdle || fields.Shows(character.ToString())))
                                matcher.Feed(character);
                        }
                        else if (reader.LocalName is "br" or "cr") { if (fields is null || fields.Shows("")) matcher.Separator(); }
                        else if (reader.LocalName is "footnoteReference" or "endnoteReference" && IsWordprocessing(reader.NamespaceURI))
                        {
                            // the note's mark: a match never crosses it (in a field's code: a placeholder in the code, no mark)
                            if (fields is null || fields.Shows(FastDocView.Fields.WordFieldRuby.NoteMarkPlaceholderText)) matcher.Separator();
                        }
                        else if (reader.LocalName == "p" && reader.IsEmptyElement) matcher.Separator();
                        break;
                    case XmlNodeType.EndElement:
                        if (reader.Depth == rubyBaseDepth) rubyBaseDepth = -1;
                        if (reader.Depth == rowPropertiesDepth) rowPropertiesDepth = -1;
                        if (reader.Depth == textDepth) textDepth = -1;
                        else if (reader.Depth == instructionDepth) instructionDepth = -1;
                        else if (reader.LocalName == "p" && IsWordprocessing(reader.NamespaceURI)) { matcher.Separator(); rubyGuideHasComma = false; }   // a guide never reaches past its paragraph
                        else if (fields is not null && simpleFields.Count > 0 && reader.Depth == simpleFields[simpleFields.Count - 1].depth)
                        {
                            simpleFields.RemoveAt(simpleFields.Count - 1);
                            fields.End(matcher);
                        }
                        fields?.Closed(reader.Depth);
                        break;
                    case XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace:
                        if (instructionDepth >= 0) fields?.Instruction(reader.Value);
                        else if (textDepth >= 0 && (fields is null || fields.IsIdle || fields.Shows(reader.Value)))
                            matcher.Feed((rubyBaseDepth >= 0 ? reader.Value.Replace(")", "") : reader.Value).AsSpan());
                        break;
                }
            }
        }
        catch (XmlException) { /* keep what precedes the error */ }
    }

    private static bool IsOn(string? value) => value is "1" or "true" or "on";

    /// <summary>
    /// An .odt / .fodt body block: character data inside text:p / text:h; text:s = its text:c spaces, text:tab a space,
    /// text:line-break and paragraph ends separators. Skipped: text:note-citation (the note's label), office:annotation
    /// (comments), text:note-body (the note's text: the block's HTML shows only its mark), and what the renderer does not show
    /// (<see cref="IsHiddenOdf"/>: svg:title / svg:desc, shapes, images, other namespaces inside a paragraph...).
    /// </summary>
    /// <paramref name="paragraphHidden"/>: whether the block's text:p / text:h with this ordinal (document order, the block
    /// itself 0, skipped subtrees counted) is not printed; asked only for a paragraph holding its own text:hidden-paragraph,
    /// whose text is then taken back.
    public void FeedOdf(byte[] bytes, int start, int length, WordDocumentSearchMatcher matcher, Func<int, string?>? computedFieldText = null, IReadOnlyCollection<string>? computedFieldNames = null,
                        Func<int, bool>? paragraphHidden = null)
    {
        try
        {
            using XmlReader reader = Open(bytes, start, length);
            int paragraphDepth = 0;
            bool lastWasSpace = false;
            bool skipped = false;                  // Skip() already moved to the next node
            var contexts = new List<(int depth, OdfTextContext context)>();   // what the renderer shows inside the open elements
            byte[] localBytes = new byte[32];
            int fieldOrdinal = 0;                  // computed fields (OdtFieldComputer) by ordinal in document order, skipped subtrees included
            int paragraphOrdinal = 0;              // text:p / text:h in document order, skipped subtrees included
            var paragraphs = new List<(int depth, int ordinal, WordDocumentSearchMatcher.Position mark, bool lastWasSpace, bool hasHidden)>();   // the open fed ones
            bool IsParagraph(XmlReader at) => at.NamespaceURI == OdfTextNamespace && at.LocalName is "p" or "h";
            void MarkHidden()
            {
                // a text:hidden-paragraph belongs to the nearest paragraph around it
                if (paragraphs.Count > 0) paragraphs[paragraphs.Count - 1] = paragraphs[paragraphs.Count - 1] with { hasHidden = true };
            }
            bool IsComputed(XmlReader at) => computedFieldNames is not null && at.NamespaceURI == OdfTextNamespace && computedFieldNames.Contains(at.LocalName);
            void SkipCounting()
            {
                // Skip(), counting the computed fields inside; leaves the reader on the element's end (the loop's Read moves past it)
                if (reader.IsEmptyElement) { reader.Skip(); skipped = true; return; }
                bool isParagraph = IsParagraph(reader);
                if (isParagraph && paragraphs.Count > 0 && paragraphs[paragraphs.Count - 1].depth == reader.Depth) paragraphs.RemoveAt(paragraphs.Count - 1);   // its end is never read
                using (XmlReader subtree = reader.ReadSubtree())
                {
                    subtree.Read();
                    int innerParagraphs = isParagraph ? 1 : 0;   // open paragraphs inside the skipped subtree: a hidden-paragraph there is theirs
                    while (subtree.Read())
                    {
                        if (subtree.NodeType == XmlNodeType.EndElement) { if (IsParagraph(subtree)) innerParagraphs--; continue; }
                        if (subtree.NodeType != XmlNodeType.Element) continue;
                        if (IsComputed(subtree)) fieldOrdinal++;
                        if (IsParagraph(subtree)) { paragraphOrdinal++; if (!subtree.IsEmptyElement) innerParagraphs++; }
                        else if (innerParagraphs == 0 && subtree.NamespaceURI == OdfTextNamespace && subtree.LocalName == "hidden-paragraph") MarkHidden();
                    }
                }
                skipped = false;
            }
            while (skipped ? !reader.EOF : reader.Read())
            {
                skipped = false;
                switch (reader.NodeType)
                {
                    case XmlNodeType.Element:
                    {
                        OdfTextContext? context = contexts.Count == 0 ? null : contexts[contexts.Count - 1].context;
                        if (paragraphHidden is not null && reader.NamespaceURI == OdfTextNamespace && reader.LocalName == "hidden-paragraph") MarkHidden();
                        if (IsParagraph(reader))
                        {
                            int ordinal = paragraphOrdinal++;
                            if (paragraphHidden is not null && !reader.IsEmptyElement) paragraphs.Add((reader.Depth, ordinal, matcher.Mark(), lastWasSpace, false));
                        }
                        if (IsComputed(reader))
                        {
                            int ordinal = fieldOrdinal++;
                            bool shownHere = paragraphDepth > 0 && contexts.Count > 0 && contexts[contexts.Count - 1].context == OdfTextContext.Paragraph;
                            if (shownHere && computedFieldText!(ordinal) is { } shown)
                            {
                                foreach (char c in shown)
                                {
                                    if (c is ' ' or '\t' or '\r' or '\n') { if (!lastWasSpace) matcher.Feed(' '); lastWasSpace = true; }
                                    else { matcher.Feed(c); lastWasSpace = false; }
                                }
                                SkipCounting(); continue;
                            }
                        }
                        ReadOnlySpan<byte> local = AsciiName(reader.LocalName, localBytes);
                        if (IsHiddenOdf(context, reader.NamespaceURI == OdfTextNamespace, reader.NamespaceURI == OdfDrawingNamespace, local, out OdfTextContext? opens, reader.NamespaceURI == OdfTableNamespace))
                        { SkipCounting(); continue; }
                        if (opens is { } opened && !reader.IsEmptyElement) contexts.Add((reader.Depth, opened));
                    }
                        if (reader.NamespaceURI == OdfTextNamespace)
                        {
                            switch (reader.LocalName)
                            {
                                case "p" or "h":
                                    matcher.Separator();
                                    if (!reader.IsEmptyElement) paragraphDepth++;
                                    break;
                                case "s":
                                    int spaces = int.TryParse(reader.GetAttribute("c", OdfTextNamespace), out int c) && c > 0 ? c : 1;
                                    for (int i = 0; i < spaces; i++) matcher.Feed(' ');
                                    break;
                                case "tab": matcher.Feed(' '); break;
                                case "line-break": matcher.Separator(); break;
                                case "note-citation": matcher.Separator(); SkipCounting(); continue;   // the note's mark: a match never crosses it
                                case "tracked-changes": SkipCounting(); continue;
                                case "note-body":
                                    matcher.Separator();
                                    if (contexts.Count > 0 && contexts[contexts.Count - 1].depth == reader.Depth) contexts.RemoveAt(contexts.Count - 1);   // never closes: skipped whole
                                    SkipCounting(); continue;
                            }
                        }
                        else if (reader.NamespaceURI == OdfOfficeNamespace && reader.LocalName == "annotation") { SkipCounting(); continue; }
                        break;
                    case XmlNodeType.EndElement:
                        if (contexts.Count > 0 && contexts[contexts.Count - 1].depth == reader.Depth) contexts.RemoveAt(contexts.Count - 1);
                        if (paragraphs.Count > 0 && paragraphs[paragraphs.Count - 1].depth == reader.Depth && IsParagraph(reader))
                        {
                            var paragraph = paragraphs[paragraphs.Count - 1];
                            paragraphs.RemoveAt(paragraphs.Count - 1);
                            if (paragraph.hasHidden && paragraphHidden!(paragraph.ordinal)) { matcher.RollBack(paragraph.mark); lastWasSpace = paragraph.lastWasSpace; }   // not printed: not found
                        }
                        if (reader.NamespaceURI == OdfTextNamespace && reader.LocalName is "p" or "h") { paragraphDepth--; matcher.Separator(); }
                        break;
                    case XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.SignificantWhitespace:
                        // ODF 1.3 part 3 6.1.2: white space in paragraph text (space, tab, CR, LF) collapses to one space;
                        // only paragraph content is text (not white space between a frame's / text box's / note body's children)
                        if (paragraphDepth > 0 && contexts.Count > 0 && contexts[contexts.Count - 1].context == OdfTextContext.Paragraph)
                            foreach (char c in reader.Value)
                            {
                                if (c is ' ' or '\t' or '\r' or '\n') { if (!lastWasSpace) matcher.Feed(' '); lastWasSpace = true; }
                                else { matcher.Feed(c); lastWasSpace = false; }
                            }
                        break;
                    case XmlNodeType.Whitespace:
                        if (paragraphDepth > 0 && contexts.Count > 0 && contexts[contexts.Count - 1].context == OdfTextContext.Paragraph && !lastWasSpace) { matcher.Feed(' '); lastWasSpace = true; }
                        break;
                }
            }
        }
        catch (XmlException) { /* keep what precedes the error */ }
    }
}
