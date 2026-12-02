using System.Text;

namespace FastDocView.Markup;

/// <summary>
/// The book files of the Torat Emet collection, read as .txt: line 1 is metadata (<c>&amp;Key=Value&amp;Key=Value...</c>), a few
/// metadata lines may follow (blank, <c>// comment</c>, <c>[Section]</c>, <c>key=value</c>), then the text. A line that starts
/// with a mark and a space is a heading (dollar = book title, hash = title, at and caret = sub-title, tilde = chapter) or, for the
/// exclamation mark, plain text whose mark is hidden. Inline formatting is a small whitelist of tags; every other tag is dropped, its
/// text kept. The metadata head is one hidden block of the document (block 0), shown as a small header instead.
/// </summary>
public sealed class ToratEmetHead
{
    /// <summary>Where the head ends (text coordinates): the start of the first line that is not metadata.</summary>
    public long HeadEndOffset { get; }
    public IReadOnlyList<KeyValuePair<string, string>> Metadata { get; }
    /// <summary>The note lines right after the title (see <see cref="ToratEmetNotes"/>), in text order: hidden from the text, shown in the header line.</summary>
    public IReadOnlyList<ToratEmetNote> Notes { get; }

    public ToratEmetHead(long headEndOffset, IReadOnlyList<KeyValuePair<string, string>> metadata, IReadOnlyList<ToratEmetNote>? notes = null)
    {
        HeadEndOffset = headEndOffset;
        Metadata = metadata;
        Notes = notes ?? [];
    }

    /// <summary>False for a book without line-1 metadata: nothing is hidden, block 0 is an ordinary line.</summary>
    public bool HasHead => Metadata.Count > 0;

    public string? Get(string key)
    {
        foreach (KeyValuePair<string, string> pair in Metadata)
            if (string.Equals(pair.Key, key, StringComparison.OrdinalIgnoreCase)) return pair.Value;
        return null;
    }

    /// <summary>ForcedBookName: the document's title, null when the file has none (the first title heading is then the title).</summary>
    public string? BookName => NonEmpty(Get("ForcedBookName"));
    public string? Source => NonEmpty(Get("TextSource"));
    public string? Author => NonEmpty(Get("RavMechaber")) ?? NonEmpty(Get("Mehaber"));
    public string? SpecialTitle => NonEmpty(Get("SpecialTitle"));

    // Every setting the files carry, parsed and kept even when no feature uses it yet. Defaults are the program's own (Config.txt [BooksParameters]).
    /// <summary>PutNewLinesAsIs: only an explicit 1 keeps the file's line structure; 0 or absent = blank and whitespace-only lines are dropped (user decision 2026-11-05, not Config.txt's default of 1).</summary>
    public bool IsNewLinesAsIs => (Get("PutNewLinesAsIs") ?? Get("PutNewlinesAsIs"))?.Trim() == "1";
    /// <summary>LastLevelIndex (default 0): 1 or more = the lowest heading level (tilde) is in the table of contents; 0 = it is not. Value 2 is treated like 1 (its extra meaning is unknown).</summary>
    public int LastLevelIndex => Number("LastLevelIndex", 0);
    public bool SearchInTitles => Flag("SearchInTitles", true);
    public int PasukIndMode => Number("PasukIndMode", 0);
    public string? GroupId => NonEmpty(Get("GroupId"));
    public string? Group => NonEmpty(Get("Group"));
    public bool ChainFolderName => Flag("ChainFolderName", true);
    public bool HiddenFromIndex => Flag("HiddenFromIndex", false);
    public bool MixedDisplay => Flag("MixedDisplay", false);
    public string? CosmeticsType => NonEmpty(Get("CosmeticsType"));

    /// <summary>The CosmeticsType display rules (<see cref="ToratEmetDisplayRules"/>), compiled once per head.</summary>
    public ToratEmetDisplayRules DisplayRules => _displayRules ??= ToratEmetDisplayRules.Compile(CosmeticsType);
    private ToratEmetDisplayRules? _displayRules;

    /// <summary>
    /// The brackets whose doubled runs are the book's own markup: a CosmeticsType "#repN=" rule names a run of one bracket ("[[", "{{{", "&lt;&lt;" ...)
    /// inside a FROM ("#rep=[[=  (^^]]=)": the original program shows "[[" as " ("). Runs of these brackets are never collapsed, so the rules still meet them.
    /// </summary>
    public string RuleBrackets => DisplayRules.RuleBrackets;
    public string? Haskamot => NonEmpty(Get("Haskamot"));
    public string? FilesGotFrom => NonEmpty(Get("FilesGotFrom"));
    public string? Comments => NonEmpty(Get("Comments"));
    public string? ParagraphPrefix => NonEmpty(Get("ParagraphPrefix"));
    public string? SourceUrl => NonEmpty(Get("SourceUrl"));
    public string? CreateIndex => NonEmpty(Get("CreateIndex"));
    public string? UniqueId => NonEmpty(Get("UniqueId"));
    /// <summary>The first-line option wrap=1 (a documented option; its effect in the original program is not documented).</summary>
    public bool IsWrap => Flag("wrap", false);
    public string? Rav => NonEmpty(Get("rav"));

    private bool Flag(string key, bool fallback) => (Get(key) ?? (key == "PutNewLinesAsIs" ? Get("PutNewlinesAsIs") : null))?.Trim() is { Length: > 0 } value ? value != "0" : fallback;
    private int Number(string key, int fallback) => int.TryParse(Get(key)?.Trim(), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int value) ? value : fallback;

    private static string? NonEmpty(string? value) => string.IsNullOrWhiteSpace(value) ? null : value!.Trim();
}

public static class ToratEmetFormat
{
    /// <summary>
    /// The decision is made on the detection sample only (the same bytes on a first open, a one-pass open and a rebuild), so a file's result never
    /// changes. Real heads are under 2.5 KB (1,530 files); in 687 user books with a line-1 option the first heading mark is within 31 lines except
    /// one at line 101 (53 KB in), so heading marks are looked for in <see cref="MarkSearchLines"/> lines of the whole sample.
    /// </summary>
    public const int MarkSearchLines = 200;
    /// <summary>Where the path rule looks for line 1's end (see ToratEmetPathRule).</summary>
    public const int HeadSearchBytes = 32 * 1024;
    /// <summary>A "$ " title line without line-1 metadata must be within this many lines.</summary>
    public const int TitleSearchLines = 100;

    /// <summary>The keys of line 1 (the corpus' whole vocabulary plus the two lowercase options, wrap and rav); an "&amp;word=" that is not one is part of the value.</summary>
    private static readonly string[] KnownKeys =
    {
        "UniqueId", "CosmeticsType", "TextSource", "LastLevelIndex", "ForcedBookName", "GroupId", "SearchInTitles", "PutNewLinesAsIs",
        "PutNewlinesAsIs", "Comments", "HiddenFromIndex", "MixedDisplay", "RavMechaber", "FilesGotFrom", "Haskamot", "SpecialTitle",
        "ChainFolderName", "PasukIndMode", "Mehaber", "CreateIndex", "ParagraphPrefix", "SourceUrl", "Group", "CommentSZ", "rav", "wrap",
    };

    /// <summary>Inline tags that are drawn, with only their checked style (<see cref="ToratEmetDisplayRules.Css(string)"/>: colour, size ...); everything else is dropped.</summary>
    internal static readonly HashSet<string> FormattingTags = new(StringComparer.Ordinal)
        { "b", "i", "u", "big", "small", "sup", "sub", "br", "span", "strong", "em", "s", "strike", "nobr", "p", "blockquote", "center", "div", "a" };

    /// <summary>Block tags that may span lines: reopened on each line with data-c / data-m (<see cref="Stylesheet"/>).</summary>
    private static readonly HashSet<string> SpanningBlockTags = new(StringComparer.Ordinal) { "blockquote", "center", "div" };

    /// <summary>Heading level of a line mark (dollar 1, hash 2, at and caret 3, tilde 4), -1 for the exclamation mark (text, mark hidden), 0 for any other character.</summary>
    public static int LevelOfMark(int mark) => mark switch
    {
        '$' => 1, '#' => 2, '@' => 3, '^' => 3, '~' => 4, '!' => -1, _ => 0,
    };

    /// <summary>True when the line starts with a mark and a space: the mark and the space are not shown.</summary>
    public static bool HasMark(string line, out int level)
    {
        level = line.Length >= 2 && line[1] == ' ' ? LevelOfMark(line[0]) : 0;
        return level != 0;
    }

    /// <summary>
    /// Reads the head from the detection sample of a .txt, or null when the file is not a Torat Emet book. Two ways in:
    /// (a) line 1 starts with an ampersand and holds a known "Key=" (wrap and rav count): a book when a heading-mark line (dollar, hash, at, caret or
    /// tilde and a space) follows within <see cref="MarkSearchLines"/> lines, or when the line holds only wrap / rav options (a book in the format that
    /// draws plain: line 1 is a hidden head); no title line is needed. (b) no line-1 metadata (and line 1 is not an ampersand line): a dollar title line within
    /// <see cref="TitleSearchLines"/> lines and at least one hash, at or tilde heading line; the head is then empty. Single-byte and UTF-8 text only.
    /// </summary>
    public static ToratEmetHead? TryReadHead(ReadOnlySpan<byte> sample, int bomLength, Encoding encoding)
    {
        if (encoding.CodePage is MarkupTextEncoding.Utf16LittleEndian or MarkupTextEncoding.Utf16BigEndian) return null;
        if (bomLength >= sample.Length) return null;
        var lines = new List<(int start, int length)>();
        for (int at = bomLength; at < sample.Length && lines.Count < MarkSearchLines + 1;)
        {
            int next = sample.Slice(at, sample.Length - at).IndexOfAny((byte)'\r', (byte)'\n');
            if (next < 0) break;                              // the line does not end inside the sample: not counted
            lines.Add((at, next));
            at += next;
            if (at + 1 < sample.Length && sample[at] == '\r' && sample[at + 1] == '\n') at++;
            at++;
        }
        if (lines.Count == 0) return null;
        bool startsWithAmpersand = lines[0].length > 0 && sample[lines[0].start] == (byte)'&';
        List<KeyValuePair<string, string>> pairs = startsWithAmpersand
            ? ParseKeyValueLine(encoding.GetString(sample.Slice(lines[0].start, lines[0].length).ToArray())) : [];
        if (startsWithAmpersand && pairs.Count == 0) return null;   // an unrecognised ampersand line: plain text

        if (pairs.Count == 0)
        {
            // the title must be the first line that is not blank and not a "//" comment (a README with a "$ cmd" line further down is not a book)
            bool hasTitle = false, hasSubHeading = false, isFirstContentSeen = false;
            for (int i = 0; i < lines.Count; i++)
            {
                ReadOnlySpan<byte> line = sample.Slice(lines[i].start, lines[i].length);
                bool isBlank = true;
                foreach (byte b in line) if (b != 32 && b != 9) { isBlank = false; break; }
                if (!isFirstContentSeen && !isBlank && !(line.Length >= 2 && line[0] == (byte)47 && line[1] == (byte)47))
                {
                    isFirstContentSeen = true;
                    hasTitle = i < TitleSearchLines && line.Length >= 2 && line[0] == (byte)36 && line[1] == (byte)32;
                    if (!hasTitle) return null;
                    continue;
                }
                if (line.Length >= 2 && line[1] == (byte)32 && line[0] is (byte)35 or (byte)64 or (byte)126) hasSubHeading = true;
            }
            return hasTitle && hasSubHeading ? new ToratEmetHead(lines[0].start, pairs) : null;
        }

        bool optionsOnly = IsOptionsOnly(pairs);
        int headLines = 1;
        for (; headLines < lines.Count; headLines++)
        {
            string line = encoding.GetString(sample.Slice(lines[headLines].start, lines[headLines].length).ToArray());
            if (!IsMetadataLine(line, pairs)) break;
        }
        // a later settings line before the first mark line (one book repeats its "&Key=" line after a stray line): the head runs
        // through it and its values win key by key - the program hides everything up to it and draws with its options
        // (toratemetfreeware.com/online f_01963: no settings text shown, the later line's display rules applied)
        for (int i = headLines, last = Math.Min(lines.Count - 1, headLines + 3); i < last; i++)   // close to the head only, and never its last sampled line
        {
            if (lines[i].length >= 2 && sample[lines[i].start + 1] == (byte)' ' && "$#@^~".IndexOf((char)sample[lines[i].start]) >= 0) break;
            if (lines[i].length == 0 || sample[lines[i].start] != (byte)'&') continue;
            List<KeyValuePair<string, string>> later = ParseKeyValueLine(encoding.GetString(sample.Slice(lines[i].start, lines[i].length).ToArray()));
            if (later.Count == 0) continue;
            foreach (KeyValuePair<string, string> pair in later)
            {
                int known = pairs.FindIndex(p => p.Key.Equals(pair.Key, StringComparison.OrdinalIgnoreCase));
                if (known >= 0) pairs[known] = pair; else pairs.Add(pair);
            }
            headLines = i + 1;
            while (headLines < lines.Count && IsMetadataLine(encoding.GetString(sample.Slice(lines[headLines].start, lines[headLines].length).ToArray()), pairs)) headLines++;
        }
        if (headLines >= lines.Count) return null;
        bool hasMark = false;
        for (int i = headLines; i < lines.Count && !hasMark; i++)
            hasMark = lines[i].length >= 2 && sample[lines[i].start + 1] == (byte)' ' && "$#@^~".IndexOf((char)sample[lines[i].start]) >= 0;
        if (!hasMark && !optionsOnly) return null;
        return new ToratEmetHead(lines[headLines].start, pairs, FindNotes(sample, lines, headLines, encoding));
    }

    /// <summary>
    /// The note lines of a book with a head: the plain, listed lines within the first <see cref="ToratEmetNotes.MaximumNonBlankLines"/> non-blank lines after the title
    /// (<paramref name="titleLine"/>, the first line after the head), with only blank lines, comment lines and other notes between, when a section heading follows
    /// in the sample. No heading after them = the lines are the book's text (a book with only a title keeps everything).
    /// </summary>
    private static List<ToratEmetNote> FindNotes(ReadOnlySpan<byte> sample, List<(int start, int length)> lines, int titleLine, Encoding encoding)
    {
        var notes = new List<ToratEmetNote>();
        if (titleLine + 1 >= lines.Count || !IsTitleLine(sample.Slice(lines[titleLine].start, lines[titleLine].length))) return notes;
        int nonBlank = 0, last = -1;
        for (int i = titleLine + 1; i < lines.Count - 1 && nonBlank < ToratEmetNotes.MaximumNonBlankLines; i++)
        {
            string line = encoding.GetString(sample.Slice(lines[i].start, lines[i].length).ToArray());
            string text = line.Trim();
            if (text.Length == 0) continue;
            nonBlank++;
            if (text.StartsWith("//", StringComparison.Ordinal)) continue;
            if (HasMark(line, out _) || !ToratEmetNotes.TryMatch(line, out string display)) break;     // text, a heading or an unlisted line ends the notes
            notes.Add(new ToratEmetNote(lines[i].start, lines[i + 1].start, display));
            last = i;
        }
        if (notes.Count == 0) return notes;
        for (int i = last + 1; i < lines.Count; i++)
            if (lines[i].length >= 2 && sample[lines[i].start + 1] == (byte)' ' && "#@^~".IndexOf((char)sample[lines[i].start]) >= 0) return notes;
        return [];
    }

    private static bool IsTitleLine(ReadOnlySpan<byte> line) => line.Length >= 2 && line[0] == (byte)'$' && line[1] == (byte)' ';

    /// <summary>Line 1 holds only the wrap / rav options: such a file is in the format even when it has no heading mark.</summary>
    private static bool IsOptionsOnly(List<KeyValuePair<string, string>> pairs)
    {
        foreach (KeyValuePair<string, string> pair in pairs)
            if (!string.Equals(pair.Key, "wrap", StringComparison.OrdinalIgnoreCase) && !string.Equals(pair.Key, "rav", StringComparison.OrdinalIgnoreCase)) return false;
        return true;
    }

    /// <summary>"&amp;Key=Value&amp;Key=Value": a key is a known name between an ampersand and "="; everything up to the next known key is the value ('=' and '&amp;' inside it stay).</summary>
    internal static List<KeyValuePair<string, string>> ParseKeyValueLine(string line)
    {
        var pairs = new List<KeyValuePair<string, string>>();
        int valueStart = 0;
        string? key = null;
        for (int i = 0; i < line.Length; i++)
        {
            if (line[i] != '&') continue;
            int equals = line.IndexOf('=', i + 1);
            if (equals < 0) break;
            string name = line.Substring(i + 1, equals - i - 1);
            if (!IsKnownKey(name)) continue;
            if (key is not null) pairs.Add(new(key, line.Substring(valueStart, i - valueStart).Trim()));
            key = name; valueStart = equals + 1;
        }
        if (key is not null) pairs.Add(new(key, line.Substring(valueStart).Trim()));
        return pairs;
    }

    private static bool IsKnownKey(string name)
    {
        foreach (string known in KnownKeys) if (string.Equals(name, known, StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    /// <summary>A line of the head that is clearly metadata: blank, "// comment", "[Section]", "key=value", or a copy of the "&amp;Key=" line (even with tags around it).</summary>
    private static bool IsMetadataLine(string line, List<KeyValuePair<string, string>> pairs)
    {
        string text = line.Trim();
        if (text.Length == 0 || text.StartsWith("//", StringComparison.Ordinal)) return true;
        if (text[0] == '[' && text[text.Length - 1] == ']' && text.IndexOf('[', 1) < 0) return true;
        if (text[0] < 128 && (char.IsLetter(text[0]) || text[0] == '_'))
        {
            int i = 0;
            while (i < text.Length && text[i] < 128 && (char.IsLetterOrDigit(text[i]) || text[i] == '_')) i++;
            int nameEnd = i;
            while (i < text.Length && text[i] == ' ') i++;
            if (i < text.Length && text[i] == '=')
            {
                pairs.Add(new(text.Substring(0, nameEnd), text.Substring(i + 1).Trim().Trim('"')));
                return true;
            }
        }
        for (int amp = text.IndexOf('&'); amp >= 0; amp = text.IndexOf('&', amp + 1))
        {
            int equals = text.IndexOf('=', amp + 1);
            if (equals > 0 && IsKnownKey(text.Substring(amp + 1, equals - amp - 1))) return true;
        }
        return false;
    }

    // -- rendering ------------------------------------------------------------------------

    /// <summary>
    /// The metadata header shown in place of the hidden head: ONE quiet line above the title - the book's short name (only when it adds to the
    /// title heading), the special title, the author, the source and the notes (<see cref="ToratEmetNotes"/>), separated by a middle dot. Nothing to show = an empty block (hidden by the stylesheet).
    /// </summary>
    public static string RenderHeader(ToratEmetHead head, string? firstTitle)
    {
        var parts = new List<string>();
        if (head.BookName is { } name && !IsSameText(name, firstTitle)) parts.Add(name);
        if (head.SpecialTitle is { } special) parts.Add(special);
        if (head.Author is { } author) parts.Add(author);
        if (head.Source is { } source) parts.Add(source);
        foreach (ToratEmetNote note in head.Notes) parts.Add(note.Text);
        return parts.Count == 0 ? "<div class=\"text-line te-meta\"></div>" : "<div class=\"text-line te-meta\">" + Escape(string.Join(" · ", parts)) + "</div>";
    }

    private static bool IsSameText(string a, string? b) => b is not null && string.Equals(a.Trim(), b.Trim(), StringComparison.OrdinalIgnoreCase);

    /// <summary>The title of the tab and of the table of contents: the first title heading (the full title), else ForcedBookName, else null (the file name stays).</summary>
    public static string? TitleOf(ToratEmetHead head, IReadOnlyList<WordDocumentHeading> headings)
    {
        foreach (WordDocumentHeading heading in headings) if (heading.Level == 1) return heading.Text;
        return head.BookName;
    }

    private static string Escape(string text) => text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

    public const string Stylesheet =
        "\n@property --te-body { syntax: '<length>'; inherits: true; initial-value: 16px; }"   // a registered length: "1em" below computes to px once, so book sizes (ToratEmetDisplayRules.BodyPixels) never compound
        + "\n.word-document { --te-body: 1em; }"
        // a block (blockquote, center, div box) that spans lines is reopened on each line: data-c = continued from the line before (no top
        // edge), data-m = goes on in the next line (no bottom edge), so the lines draw as one block, as on the program's single page
        + "\n.word-document [data-c] { margin-top: 0 !important; padding-top: 0 !important; border-top-width: 0 !important; border-top-left-radius: 0 !important; border-top-right-radius: 0 !important; }"
        + "\n.word-document [data-m] { margin-bottom: 0 !important; padding-bottom: 0 !important; border-bottom-width: 0 !important; border-bottom-left-radius: 0 !important; border-bottom-right-radius: 0 !important; }"
        + "\n.word-document .te-hidden { display: none; }"   // a line the program never draws in the text (**INDEX_WRITE=: table of contents only)
        + "\n.word-document .te-para { display: block; height: .3em; }"   // a paragraph break (<p>): breathing room before / after a note, never a whole empty line
        // a line whose whole text is one wrapper (a small note, an enlarged verse): the wrapper is the line's block, so its lines are spaced
        // for ITS size (the reader's spacing), not for the full-size line around it (small notes looked scattered, Chafetz Chaim)
        + "\n.word-document [data-te-block] { display: block; }"
        + "\n.word-document .te-meta { white-space: normal; margin: 0 0 .3em; color: var(--fdv-muted, #666); font-size: .8em; }"
        + "\n.word-document .te-meta:empty { display: none; }"
        + "\n.word-document .te-heading > h1, .word-document .te-heading > h2, .word-document .te-heading > h3, .word-document .te-heading > h4 { margin: .4em 0 .2em; border: 0; padding: 0; font-family: var(--header-font, inherit); font-weight: calc(var(--font-weight, 400) + 300); }"   // the book view's headings (readingColumn.css): the reader's header font, 300 heavier than the body; the shared stylesheet resets headings to inherit, so the size steps are set here
        + "\n.word-document .te-label { font-size: .85em; font-weight: 600; opacity: .35; }"   // a verse label as the book view draws its labels (BookViewLinesContent .line[data-alt-toc]::before)
        + "\n.word-document .te-heading::after { content: none !important; }"
        // the same for a line whose text sits in a box (div / blockquote / center): the space after the block was an empty line between the box's lines
        + "\n.word-document .text-line:has(> div, > blockquote, > center)::after { content: none !important; }"   // the page gives every .text-line a zero-width-space ::after (an empty run keeps a line height): after a block-level heading it became a whole extra line, the gap after every heading
        // a heading that holds a box (Chavruta's introduction inside its frame): no heading margins - they were gaps in the frame
        + "\n.word-document .te-heading > :is(h1, h2, h3, h4):has(> div, > blockquote, > center) { margin: 0; }"
        + "\n.word-document .te-heading > h1 { font-size: 1.6em; }"
        + "\n.word-document .te-heading > h2 { font-size: 1.35em; }"
        + "\n.word-document .te-heading > h3 { font-size: 1.15em; }"
        + "\n.word-document .te-heading > h4 { font-size: 1em; }"
        + "\n.word-document .te-heading > hr.te-rule { margin: .3em 0; border: 0; border-top: 1px solid currentColor; opacity: .5; }";

    /// <summary>
    /// One line of text: the mark (and its space) removed, a heading line wrapped in its h2-h5, the formatting whitelist drawn (the tags still
    /// open from earlier lines first), everything else dropped. Never raw HTML: only tags this method writes. As the program's pages draw it
    /// (toratemetfreeware.com/online): a heading (not the dollar title) bold, underlined, in <see cref="ToratEmetDisplayRules.TitleColor"/> at its
    /// level's size inside the book's frame (prN / suN); a "! label" line's label (its first line) bold in that colour at the label size, then a
    /// space and the text. Only the look changes: the text (search, GetText: <see cref="ShownText"/>) is the same.
    /// </summary>
    public static string RenderLine(string openTags, string line, ToratEmetDisplayRules? rules = null)
    {
        rules ??= ToratEmetDisplayRules.None;
        int end = line.Length;
        while (end > 0 && (line[end - 1] == '\n' || line[end - 1] == '\r')) end--;
        string content = TrimBlankTail(line.Substring(0, end));
        int level = 0;
        if (HasMark(content, out int markLevel))
        {
            level = markLevel; content = content.Substring(2);
            if (markLevel < 0) return RenderLabelLine(openTags, content, rules);
        }
        string body = RenderInline(openTags, content, rules);
        // headings look like the app's book view headings (user's choice 2026-11-30): plain hN in the reader's header font, not the program's
        // blue underlined pixel sizes and rule frames
        if (level > 0) return "<div class=\"text-line te-heading\"><h" + level + ">" + (body.Length == 0 ? "<br>" : body) + "</h" + level + "></div>";
        // an empty line is not drawn (no blank gaps in the text); line breaks at the very start or end of a line add no empty line either
        if (IsVisiblyEmpty(body)) return HiddenLine;
        // also a break right inside a box's edge (Chavruta's frame closes with "<br>&nbsp;": the break was a second empty line)
        return ToratEmetInterleaveDocument.WithoutEmptyLines("<div class=\"text-line\">" + WithBlockWrapper(TrimEdgeBreaks(body)) + "</div>");
    }

    /// <summary>The line's html without "&lt;br&gt;" tags (and white space) before its first or after its last text: a line block already breaks.</summary>
    private static string TrimEdgeBreaks(string body)
    {
        const string Br = "<br>";
        int start = 0, end = body.Length;
        while (true)
        {
            while (start < end && char.IsWhiteSpace(body[start])) start++;
            if (end - start >= Br.Length && string.CompareOrdinal(body, start, Br, 0, Br.Length) == 0) { start += Br.Length; continue; }
            break;
        }
        while (true)
        {
            while (end > start && char.IsWhiteSpace(body[end - 1])) end--;
            if (end - start >= Br.Length && string.CompareOrdinal(body, end - Br.Length, Br, 0, Br.Length) == 0) { end -= Br.Length; continue; }
            break;
        }
        return start == 0 && end == body.Length ? body : body.Substring(start, end - start);
    }

    /// <summary>
    /// A "! label" block (mark removed): the label line drawn as the site draws it - a span at the label size, bold, in the title colour, the
    /// book's pr1 / su1 spans around the label text - then one space and the merged text line (the same text <see cref="MergeLabelBreak"/> gives).
    /// The tags still open from earlier lines apply to the text.
    /// </summary>
    private static string RenderLabelLine(string openTags, string content, ToratEmetDisplayRules rules)
    {
        int labelEnd = content.IndexOfAny(['\r', '\n']);
        string label = labelEnd < 0 ? content : content.Substring(0, labelEnd);
        string merged = MergeLabelBreak(content);
        if (label.Trim().Length == 0 || !merged.StartsWith(label, StringComparison.Ordinal))
        {
            string plain = RenderInline(openTags, merged, rules);
            return IsVisiblyEmpty(plain) ? HiddenLine : "<div class=\"text-line\">" + TrimEdgeBreaks(plain) + "</div>";
        }
        string rest = merged.Substring(label.Length);
        bool hasSpace = rest.Length > 0 && rest[0] == ' ';
        if (hasSpace) rest = rest.Substring(1);
        string text = RenderInline(openTags, rest, rules);
        // the verse label as the book view draws its labels (user's choice 2026-11-30): small, semi-bold, faded - not the program's blue frame
        return "<div class=\"text-line\"><span class=\"te-label\">" + RenderInline("", label, rules) + "</span>" + (hasSpace ? " " : "") + TrimEdgeBreaks(text) + "</div>";
    }

    /// <summary>
    /// True when the line shows nothing: outside its tags only white space and no-break spaces (Chok LeYisrael's "&lt;j&gt;" is a 200% span of
    /// spaces - a tall empty line), and no box, rule or picture that draws by itself.
    /// </summary>
    private static bool IsVisiblyEmpty(string html)
    {
        for (int i = 0; i < html.Length; i++)
        {
            char c = html[i];
            if (c == '<')
            {
                int close = html.IndexOf('>', i + 1);
                if (close < 0) return false;
                string tag = html.Substring(i, close - i + 1);
                if (tag.StartsWith("<div", StringComparison.Ordinal) || tag.StartsWith("<blockquote", StringComparison.Ordinal) || tag.StartsWith("<center", StringComparison.Ordinal)
                    || tag.StartsWith("<hr", StringComparison.Ordinal) || tag.StartsWith("<img", StringComparison.Ordinal)) return false;
                i = close;
                continue;
            }
            if (c == '&' && string.CompareOrdinal(html, i, "&nbsp;", 0, 6) == 0) { i += 5; continue; }
            if (!char.IsWhiteSpace(c) && c != ' ') return false;
        }
        return true;
    }

    /// <summary>The line without its mark: what a search matches (the same removal as <see cref="RenderLine"/>).</summary>
    public static string WithoutMark(string line)
    {
        line = TrimBlankTail(line);
        return HasMark(line, out int level) ? (level < 0 ? MergeLabelBreak(line.Substring(2)) : line.Substring(2)) : line;
    }

    /// <summary>The text a line shows (what search and GetText read): the mark removed, tags and macros dropped as <see cref="RenderInline"/> drops them, a "&lt;" or "&gt;" that is no tag kept.</summary>
    public static string ShownText(string line)
    {
        string html = RenderInline("", WithoutMark(line));
        var text = new StringBuilder(html.Length);
        for (int i = 0; i < html.Length; i++)
        {
            if (html[i] == '<') { int close = html.IndexOf('>', i); if (close > i) { i = close; continue; } }    // only the whitelist tags RenderInline writes
            text.Append(html[i]);
        }
        return System.Net.WebUtility.HtmlDecode(text.ToString());
    }

    /// <summary>Heading text after display rules that wrote markup: the text it draws, entities left for the caller to decode (tags dropped as <see cref="RenderInline"/> drops them, a literal "&lt;" kept as an entity).</summary>
    internal static string DroppedTags(string text)
    {
        string html = RenderInline("", text);
        var result = new StringBuilder(html.Length);
        for (int i = 0; i < html.Length; i++)
        {
            if (html[i] == '<') { int close = html.IndexOf('>', i); if (close > i) { i = close; continue; } }
            result.Append(html[i]);
        }
        return result.ToString();
    }

    /// <summary>A block that absorbed blank lines after its text (PutNewLinesAsIs=0, or a label waiting for its text) loses them: the trailing white space goes when a line break is inside the block's text.</summary>
    private static string TrimBlankTail(string content)
    {
        int end = content.Length;
        while (end > 0 && content[end - 1] is '\r' or '\n') end--;
        if (content.IndexOfAny(['\r', '\n'], 0, end) < 0) return content.Substring(0, end);
        while (end > 0 && content[end - 1] is '\r' or '\n' or ' ' or '\t') end--;
        return content.Substring(0, end);
    }

    /// <summary>A label block holds the label line and the line merged into it: the line break between them becomes one space (a break at the very end stays for the caller to trim).</summary>
    private static string MergeLabelBreak(string content)
    {
        int end = content.Length;
        while (end > 0 && (content[end - 1] == '\n' || content[end - 1] == '\r')) end--;
        int at = content.IndexOfAny(['\r', '\n']);
        if (at < 0 || at >= end) return content;
        int after = at;
        while (after < content.Length && content[after] is '\r' or '\n' or ' ' or '\t') after++;     // blank lines between the label and its text collapse too
        return content.Substring(0, at) + " " + content.Substring(after);
    }

    /// <summary>The bracket characters whose runs collapse to one (user, 2026-11-29): ASCII ( ) [ ] { } &lt; &gt; and the ornate / full-width forms.</summary>
    private const string CollapsedBrackets = "()[]{}<>﴾﴿（）［］｛｝＜＞";

    /// <summary>
    /// A run of the same bracket in the text becomes one bracket: "((" or "(((" shows "(" (also [ ] { } and &lt; &gt; used as text). Tags,
    /// comments and macros are copied as they are (a "&lt;" that opens a tag is syntax, never part of a run), with the same tag test as
    /// <see cref="RenderInline"/>. A leading "! {verse}" label is copied as is. The line marks ($ # @ ^ ~ !) are no brackets. A bracket in <paramref name="ruleBrackets"/> (<see cref="ToratEmetHead.RuleBrackets"/>: the book's own markup) keeps its runs. Used by the one text path of a Torat Emet block (drawing, search, text) and on heading text; per block. Standalone (text in, text out) so a merge of several books (interleave) can call it on each source line with that source book's <see cref="ToratEmetHead.RuleBrackets"/> - never on the merge file's own Prefix / Suffix HTML or option lines.
    /// </summary>
    public static string CollapseBracketRuns(string text, string ruleBrackets, bool hasTags = true, string? only = null)
    {
        if (!HasBracketRun(text)) return text;
        var result = new StringBuilder(text.Length);
        char last = ' ';                                  // the last literal character written
        int i = 0;
        if (text.StartsWith("! {", StringComparison.Ordinal))      // a "! {verse}" label: the label is the format's syntax (also for the interleave merge), copied as is
        {
            int close = text.IndexOf('}', 3);
            while (close >= 0 && close + 1 < text.Length && text[close + 1] == '}') close++;
            if (close >= 0) { result.Append(text, 0, close + 1); i = close + 1; }
        }
        while (i < text.Length)
        {
            char c = text[i];
            if (hasTags && c == '<' && TagEnd(text, i) is int tagEnd and >= 0)
            {
                result.Append(text, i, tagEnd - i);
                i = tagEnd;                                   // a tag between two brackets does not end the run: "(<b>(" shows one, as the heading text (tags dropped) does
                continue;
            }
            if (c == last && CollapsedBrackets.IndexOf(c) >= 0 && ruleBrackets.IndexOf(c) < 0 && (only is null || only.IndexOf(c) >= 0)) { i++; continue; }
            result.Append(c); last = c; i++;
        }
        return result.ToString();
    }

    internal static bool IsCollapsedBracket(char c) => CollapsedBrackets.IndexOf(c) >= 0;

    private static bool HasBracketRun(string text)
    {
        for (int i = 1; i < text.Length; i++) if (text[i] == text[i - 1] && CollapsedBrackets.IndexOf(text[i]) >= 0) return true;
        return false;
    }

    /// <summary>Where the tag, comment or macro starting at <paramref name="i"/> ends (exclusive), as <see cref="RenderInline"/> reads it; -1 = a literal "&lt;".</summary>
    private static int TagEnd(string text, int i)
    {
        char d = i + 1 < text.Length ? text[i + 1] : ' ';
        if (d == '!' && string.CompareOrdinal(text, i, "<!--", 0, 4) == 0)
        {
            int close = text.IndexOf("-->", i + 2, Math.Min(text.Length - i - 2, MarkupBlockScanner.MaximumCommentBytes + 5), StringComparison.Ordinal);
            if (close < 0 && text.Length - i - 4 > MarkupBlockScanner.MaximumCommentBytes) return -1;
            return close < 0 ? text.Length : close + 3;
        }
        if (d == '!' || d == '?')
        {
            int close = text.IndexOf('>', i + 2, Math.Min(text.Length - i - 2, MarkupBlockScanner.MaximumCommentBytes + 1));
            if (close < 0 && text.Length - i - 2 > MarkupBlockScanner.MaximumCommentBytes) return -1;
            return close < 0 ? text.Length : close + 1;
        }
        char first = d == '/' ? (i + 2 < text.Length ? text[i + 2] : ' ') : d;
        int tagEnd = IsTagStart(first) ? FindTagEnd(text, i) : -1;
        return tagEnd < 0 ? -1 : tagEnd + 1;
    }

    internal static string RenderInline(string openTags, string content, ToratEmetDisplayRules? rules = null)
    {
        string text = openTags + content;
        var html = new StringBuilder(text.Length + 16);
        var open = new List<string>();
        var openAt = new List<int>();          // where each open tag's attributes go (data-m is added there at the end)
        int i = 0;
        while (i < text.Length)
        {
            if (text[i] != '<') { int next = text.IndexOf('<', i); if (next < 0) next = text.Length; html.Append(text, i, next - i); i = next; continue; }
            char d = i + 1 < text.Length ? text[i + 1] : '\0';
            if (d == '!' && string.CompareOrdinal(text, i, "<!--", 0, 4) == 0)
            {
                int close = text.IndexOf("-->", i + 2, Math.Min(text.Length - i - 2, MarkupBlockScanner.MaximumCommentBytes + 5), StringComparison.Ordinal);
                if (close < 0 && text.Length - i - 4 > MarkupBlockScanner.MaximumCommentBytes) { html.Append("&lt;"); i++; continue; }
                i = close < 0 ? text.Length : close + 3;
                continue;
            }
            if (d == '!' || d == '?')
            {
                int close = text.IndexOf('>', i + 2, Math.Min(text.Length - i - 2, MarkupBlockScanner.MaximumCommentBytes + 1));
                if (close < 0 && text.Length - i - 2 > MarkupBlockScanner.MaximumCommentBytes) { html.Append("&lt;"); i++; continue; }
                i = close < 0 ? text.Length : close + 1;
                continue;
            }
            bool isEnd = d == '/';
            char first = isEnd ? (i + 2 < text.Length ? text[i + 2] : '\0') : d;
            int tagEnd = IsTagStart(first) ? FindTagEnd(text, i) : -1;
            if (tagEnd < 0) { html.Append("&lt;"); i++; continue; }
            string tag = text.Substring(i, tagEnd + 1 - i);
            (string name, _, bool isSelfClosing) = MarkupBlockScanner.ParseTag(tag);
            i = tagEnd + 1;
            if (name == "img") { if (!isEnd && ImageTag(tag) is { } picture) html.Append(picture); continue; }   // a picture of the book (its pics folder): the relative source, size and title only
            if (!FormattingTags.Contains(name)) continue;           // a macro or unknown tag: dropped, its text stays
            if (name == "a" && !isEnd && LinkTarget(tag) is null) continue;    // only a cross-book reference is a link; any other a is dropped, its text stays
            if (name == "p") { if (!isEnd) html.Append(ParagraphGap); continue; }   // a paragraph break: a small gap, not a whole empty line (an open p never spans)
            if (isEnd)
            {
                int at = open.LastIndexOf(name);
                if (at < 0) continue;
                for (int k = open.Count - 1; k >= at; k--) html.Append("</").Append(open[k]).Append('>');
                open.RemoveRange(at, open.Count - at);
                openAt.RemoveRange(at, openAt.Count - at);
            }
            else
            {
                string css = name == "br" ? "" : (rules ?? ToratEmetDisplayRules.None).Css(ToratEmetDisplayRules.TagStyle(tag));
                string? align = name == "div" ? AttributeOf(tag, "align")?.Trim().ToLowerInvariant() : null;
                if (align is "center" or "left" or "right" or "justify") css = "text-align:" + align + (css.Length > 0 ? ";" + css : "");      // <div align=center>, as the program's page draws it
                html.Append('<').Append(name);
                int attributesAt = html.Length;
                if (SpanningBlockTags.Contains(name) && i <= openTags.Length) html.Append(" data-c");   // reopened from the line before
                // a link: only a cross-book reference this library wrote (ToratEmetReference) keeps its target; any other a is plain text
                if (name == "a" && LinkTarget(tag) is { } href) html.Append(" class=\"link\" href=\"").Append(href.Replace("\"", "&quot;")).Append('"');
                if (css.Length > 0) html.Append(" style=\"").Append(css).Append('"');
                html.Append('>');
                if (name != "br" && !isSelfClosing) { open.Add(name); openAt.Add(attributesAt); }
            }
        }
        for (int k = open.Count - 1; k >= 0; k--)
            if (SpanningBlockTags.Contains(open[k])) html.Insert(openAt[k], " data-m");                  // goes on in the next line
        for (int k = open.Count - 1; k >= 0; k--) html.Append("</").Append(open[k]).Append('>');
        string drawn = html.ToString();
        // a sized span holding only spaces (Chok LeYisrael's "<j>": a 200% space between a translation's phrases) is a plain space: its size
        // set the height of whatever line it fell on - the uneven gaps
        return drawn.IndexOf("font-size", StringComparison.Ordinal) < 0 ? drawn : SizedSpace.Replace(drawn, "$1");
    }

    /// <summary>
    /// A picture tag as drawn: <c>&lt;img src="../pics/x.png" width= height= title= alt=&gt;</c>, the source with forward slashes. Only a relative source is kept (no scheme, no
    /// drive, no leading slash), so a book cannot point the page at another site; the style attribute (float, margins) is dropped. Null when there is no usable source.
    /// </summary>
    internal static string? ImageTag(string tag)
    {
        string? source = AttributeOf(tag, "src")?.Trim().Replace('\\', '/');
        if (string.IsNullOrEmpty(source) || source.IndexOf(':') >= 0 || source[0] == '/' || source.IndexOf('"') >= 0 || source.IndexOf('<') >= 0) return null;   // net48: no char Contains / StartsWith
        var picture = new StringBuilder("<img src=\"").Append(source).Append('"');
        foreach (string name in new[] { "width", "height" })
            if (AttributeOf(tag, name)?.Trim() is { Length: > 0 and <= 6 } size && size.All(c => c is >= '0' and <= '9' or '%')) picture.Append(' ').Append(name).Append("=\"").Append(size).Append('"');
        foreach (string name in new[] { "title", "alt" })
            if (AttributeOf(tag, name)?.Trim() is { Length: > 0 } text)
                picture.Append(' ').Append(name).Append("=\"").Append(text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;")).Append('"');
        return picture.Append('>').ToString();
    }

    private static string? AttributeOf(string tag, string name)
    {
        var match = System.Text.RegularExpressions.Regex.Match(tag, "\\s" + name + "\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)'|([^\\s>]+))", System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);
        return !match.Success ? null : match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Success ? match.Groups[2].Value : match.Groups[3].Value;
    }

    private static readonly System.Text.RegularExpressions.Regex SizedSpace = new(
        "<span style=\"[^\"]*font-size:[^\"]*\">((?:\\s|&nbsp;)*)</span>", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>An a tag's href when it is a cross-book reference link (<see cref="ToratEmetReference.LinkPrefix"/>); null otherwise.</summary>
    private static string? LinkTarget(string tag)
    {
        int at = tag.IndexOf("href=\"" + ToratEmetReference.LinkPrefix, StringComparison.Ordinal);
        if (at < 0) at = tag.IndexOf("href=\"" + ToratEmetReference.IdLinkPrefix, StringComparison.Ordinal);
        if (at < 0) return null;
        int start = at + 6, end = tag.IndexOf('"', start);
        return end < 0 ? null : tag.Substring(start, end - start);
    }

    /// <summary>A paragraph break (&lt;p&gt;) as drawn: a small block gap (<see cref="Stylesheet"/> .te-para).</summary>
    private const string ParagraphGap = "<span class=\"te-para\"></span>";

    private static readonly HashSet<string> InlineWrappers = new(StringComparer.Ordinal) { "span", "small", "big", "b", "i", "u", "strong", "em", "nobr" };

    /// <summary>
    /// The line's html with the innermost element that holds ALL of it (a chain of single wrappers: a sized span around small text...)
    /// marked data-te-block (display: block): its lines then take their height from its own size. Unchanged when the text is not one wrapper.
    /// </summary>
    private static string WithBlockWrapper(string body)
    {
        int start = 0, end = body.Length, chosen = -1;
        while (start < end && body[start] == '<')
        {
            int gt = body.IndexOf('>', start);
            if (gt < 0 || gt >= end) break;
            (string name, bool isEnd, bool isSelfClosing) = MarkupBlockScanner.ParseTag(body.Substring(start, gt - start + 1));
            if (isEnd || isSelfClosing || !InlineWrappers.Contains(name)) break;
            string close = "</" + name + ">";
            if (end - (gt + 1) < close.Length || string.CompareOrdinal(body, end - close.Length, close, 0, close.Length) != 0 || !ClosesOnlyAtEnd(body, gt + 1, end - close.Length, name)) break;
            chosen = gt;
            start = gt + 1;
            end -= close.Length;
        }
        return chosen < 0 ? body : body.Insert(chosen, " data-te-block");
    }

    /// <summary>True when, between <paramref name="from"/> and <paramref name="to"/>, every &lt;name&gt; opened is closed again (the wrapper is not closed early).</summary>
    private static bool ClosesOnlyAtEnd(string html, int from, int to, string name)
    {
        int depth = 0;
        for (int i = html.IndexOf('<', from); i >= 0 && i < to; i = html.IndexOf('<', i + 1))
        {
            int gt = html.IndexOf('>', i);
            if (gt < 0 || gt >= to) break;
            (string tagName, bool isEnd, bool isSelfClosing) = MarkupBlockScanner.ParseTag(html.Substring(i, gt - i + 1));
            if (tagName != name || isSelfClosing) continue;
            depth += isEnd ? -1 : 1;
            if (depth < 0) return false;
        }
        return depth == 0;
    }

    private const string IndexWrite = "**INDEX_WRITE=";

    /// <summary>A block the program does not draw in the text (its lines are all table-of-contents writes): an empty hidden row.</summary>
    public const string HiddenLine = "<div class=\"text-line te-hidden\"></div>";

    /// <summary>
    /// The text without its "**INDEX_WRITE=html" lines: the program writes that html into its table of contents only, never into the text
    /// (105 books; their exported pages show nothing there). Drawing, search and text all read the block through this.
    /// </summary>
    public static string WithoutIndexWrites(string content)
    {
        if (content.IndexOf(IndexWrite, StringComparison.Ordinal) < 0) return content;
        var kept = new StringBuilder(content.Length);
        int at = 0;
        while (at < content.Length)
        {
            int newline = content.IndexOf('\n', at);
            int end = newline < 0 ? content.Length : newline + 1;
            if (!content.AsSpan(at, end - at).TrimStart(" \t").StartsWith(IndexWrite.AsSpan(), StringComparison.Ordinal)) kept.Append(content, at, end - at);
            at = end;
        }
        return kept.ToString();
    }

    /// <summary>True when every non-blank line of the block is an "**INDEX_WRITE=" line.</summary>
    public static bool IsIndexWriteOnly(string content) =>
        content.IndexOf(IndexWrite, StringComparison.Ordinal) >= 0 && WithoutIndexWrites(content).Trim().Length == 0;

    /// <summary>
    /// The tags left open after <see cref="RenderInline"/> draws <paramref name="openTags"/> + <paramref name="content"/>, as their original
    /// opening tags in order (the same tag walk: comments skipped, only <see cref="FormattingTags"/> kept, an end tag closes back to its
    /// latest match). The open stack of the next line (MarkupBlockScanner, books whose rules write tags).
    /// </summary>
    internal static string UnclosedTags(string openTags, string content)
    {
        string text = openTags + content;
        var open = new List<(string Name, string Tag)>();
        int i = 0;
        while (i < text.Length)
        {
            int lt = text.IndexOf('<', i);
            if (lt < 0) break;
            i = lt;
            char d = i + 1 < text.Length ? text[i + 1] : '\0';
            if (d == '!' && string.CompareOrdinal(text, i, "<!--", 0, 4) == 0)
            {
                int close = text.IndexOf("-->", i + 2, Math.Min(text.Length - i - 2, MarkupBlockScanner.MaximumCommentBytes + 5), StringComparison.Ordinal);
                if (close < 0 && text.Length - i - 4 > MarkupBlockScanner.MaximumCommentBytes) { i++; continue; }
                i = close < 0 ? text.Length : close + 3;
                continue;
            }
            if (d == '!' || d == '?')
            {
                int close = text.IndexOf('>', i + 2, Math.Min(text.Length - i - 2, MarkupBlockScanner.MaximumCommentBytes + 1));
                if (close < 0 && text.Length - i - 2 > MarkupBlockScanner.MaximumCommentBytes) { i++; continue; }
                i = close < 0 ? text.Length : close + 1;
                continue;
            }
            bool isEnd = d == '/';
            char first = isEnd ? (i + 2 < text.Length ? text[i + 2] : '\0') : d;
            int tagEnd = IsTagStart(first) ? FindTagEnd(text, i) : -1;
            if (tagEnd < 0) { i++; continue; }
            string tag = text.Substring(i, tagEnd + 1 - i);
            (string name, _, bool isSelfClosing) = MarkupBlockScanner.ParseTag(tag);
            i = tagEnd + 1;
            if (!FormattingTags.Contains(name) || name == "p") continue;
            if (isEnd)
            {
                int at = open.FindLastIndex(o => o.Name == name);
                if (at >= 0) open.RemoveRange(at, open.Count - at);
            }
            else if (name != "br" && !isSelfClosing) open.Add((name, tag));
        }
        if (open.Count == 0) return "";
        var result = new StringBuilder();
        foreach ((_, string tag) in open) result.Append(tag);
        return result.ToString();
    }

    /// <summary>The opening tags of an <see cref="UnclosedTags"/> string, one by one (a tag ends at its first '&gt;' outside quotes).</summary>
    internal static IEnumerable<string> SplitTags(string tags)
    {
        int i = 0;
        while (i < tags.Length)
        {
            int end = tags[i] == '<' ? FindTagEnd(tags, i) : -1;
            if (end < 0) yield break;
            yield return tags.Substring(i, end + 1 - i);
            i = end + 1;
        }
    }

    /// <summary>A tag name starts with a letter; the collection's size macros (like 90 or 150 between angle brackets) with a digit.</summary>
    private static bool IsTagStart(char c) => c is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9';

    private static int FindTagEnd(string text, int start)
    {
        bool quoted = false; char quote = '\0', lastNonSpace = 'a';
        int limit = Math.Min(text.Length, start + MarkupBlockScanner.MaximumTagUnits);
        for (int i = start + 1; i < limit; i++)
        {
            char c = text[i];
            if (quoted) { if (c == quote) quoted = false; }
            else if (c == '>') return i;
            else if ((c == '"' || c == '\'') && lastNonSpace == '=') { quoted = true; quote = c; }
            if (c > ' ') lastNonSpace = c;
        }
        return -1;
    }
}
