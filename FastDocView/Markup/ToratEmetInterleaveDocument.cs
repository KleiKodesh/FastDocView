using System.Text;
using FastDocView.Html;

namespace FastDocView.Markup;

/// <summary>
/// A Torat Emet interleave file (<see cref="ToratEmetInterleaveFile"/>, "combined view") read as ONE stream: the base book (File1) in order,
/// and after each verse of it the same verse of every other source book, each framed by its Prefix / Suffix. Each source is an ordinary
/// <see cref="MarkupWindowedDocument"/> (the same Torat Emet pipeline as a single book: marks, labels, tag whitelist, bracket runs with ITS
/// own head's rules); the interleave adds only an alignment (<see cref="ToratEmetInterleaveAlignment"/>) - per output block the source and
/// its block range - built on demand as the reader moves on and saved as a sidecar once complete. A window renders only its own blocks of
/// each source. Search and GetText read the drawn HTML of the same blocks (one path).
/// </summary>
public sealed class ToratEmetInterleaveDocument : IWordWindowedDocument, IWordDocumentSearchScan, IWordDocumentWithTitle
{
    /// <summary>Output blocks known before the first open returns (as <see cref="MarkupWindowedDocument.OnDemandFirstBlockCount"/>).</summary>
    public const int OnDemandFirstBlockCount = 100;

    private readonly object _gate = new();
    private readonly ToratEmetInterleaveFile _file;
    private readonly ToratEmetInterleaveAlignment _alignment;
    private readonly MarkupWindowedDocument?[] _documents;     // per source (same path = same instance), null = missing / unreadable
    private readonly string?[] _failures;                      // why a source could not be opened
    private readonly string[] _framesBefore, _framesAfter;
    private readonly string _commonPrefixHtml, _commonSuffixHtml, _commonMiddleHtml;
    private readonly ToratEmetDisplayRules _rules;             // the interleave file's own display rules, interleave sizes: every source is drawn with them
    private readonly double _mainScale;                        // File1 Zoom=0: the verse and every part after it in ExtraZoomMainPerush
    private readonly string? _sidecarPath;
    private readonly long _length, _lastWriteTicks;
    private bool _isSaved;

    public string FilePath { get; }
    public WordIndexDecision Decision { get; }
    public ToratEmetInterleaveFile InterleaveFile => _file;
    public bool IsRightToLeft { get; }
    public string Stylesheet { get; }

    private ToratEmetInterleaveDocument(string filePath, ToratEmetInterleaveFile file, MarkupWindowedDocument?[] documents, string?[] failures,
                                        ToratEmetInterleaveAlignment alignment, WordIndexDecision decision, string? sidecarPath, long length, long lastWriteTicks)
    {
        FilePath = filePath;
        _file = file;
        _documents = documents;
        _failures = failures;
        _alignment = alignment;
        Decision = decision;
        _sidecarPath = sidecarPath;
        _length = length;
        _lastWriteTicks = lastWriteTicks;
        _isSaved = alignment.IsLoaded;
        MarkupWindowedDocument? baseDocument = documents[alignment.BaseSource];
        IsRightToLeft = baseDocument?.IsRightToLeft ?? true;
        Stylesheet = (baseDocument?.Stylesheet ?? WordDocumentHtmlStylesheet.Build(new WordRunFormatting(), IsRightToLeft) + ToratEmetFormat.Stylesheet) + InterleaveStylesheet;
        _framesBefore = new string[file.Sources.Count];
        _framesAfter = new string[file.Sources.Count];
        for (int i = 0; i < file.Sources.Count; i++)
            (_framesBefore[i], _framesAfter[i]) = ToratEmetInterleaveFrame.Build(i, file.Sources[i].Title, file.Sources[i].Prefix, file.Sources[i].Suffix, file.Sources[i].Number);
        _commonPrefixHtml = ToratEmetInterleaveFrame.BuildCommon(file.CommonPrefix);
        _commonSuffixHtml = ToratEmetInterleaveFrame.BuildCommon(file.CommonSuffix);
        _commonMiddleHtml = ToratEmetInterleaveFrame.BuildCommon(file.CommonMiddle);
        // the interleave file's CosmeticsType (an "=id" reference resolved as a book's is) rules the whole view: the site draws its headings by it and
        // applies ITS replacements - never a source book's own - to every part (Rashi's "{{" shows the view's bold small mix colour, Or HaChaim's "(" no small)
        _rules = ToratEmetCosmeticsReference.Resolve(file.Head, filePath, file.Encoding).DisplayRules.ForMixedView();
        _mainScale = file.Sources[alignment.BaseSource].Zoom == 0 ? ToratEmetInterleaveFrame.MainZoom / 100.0 : 1;
    }

    private const string InterleaveStylesheet =
        "\n.word-document .te-interleave-joined { display: none; }"
        + "\n.word-document .te-interleave-missing { color: var(--fdv-muted, #666); font-style: italic; font-size: .9em; }"
        // breathing room before and after each section (the verse, each commentary) instead of the program's empty lines
        + "\n.word-document .te-interleave-part { margin-block: .25em; }"
        // a commentary sits in the program's 180% span (its own sizes, 49% / 61%, are of that): the big span must not set the line height
        // (every line of small text got a 180% line), and small text must not shrink it either: the reader's spacing at the BODY size
        // (--te-body, the page's own font size computed once), whatever the commentary's size
        + "\n.word-document .te-interleave-part .te-scale { line-height: 0; }"
        + "\n.word-document .te-interleave-part .te-scale * { line-height: calc(var(--line-height, 1.7) * var(--te-body, 1em)); }";

    /// <summary>What opening the file would do: an interleave index is a sidecar; it is cached when a valid one is saved.</summary>
    public static WordIndexDecision Decide(string filePath, WordIndexPolicy policy)
    {
        var info = new FileInfo(filePath);
        bool isInMemory = policy.ForcedMode == WordIndexMode.InMemory;
        bool hasCached = !isInMemory && ToratEmetInterleaveFile.TryRead(filePath) is { } file
                         && ToratEmetInterleaveAlignment.TryLoad(policy.IndexPathFor(filePath), info.Length, info.LastWriteTimeUtc.Ticks, SourcePaths(filePath, file)) is not null;
        return new WordIndexDecision(filePath, isInMemory ? WordIndexMode.InMemory : WordIndexMode.Sidecar, hasCached, info.Length, 0, "Torat Emet interleave file");
    }

    /// <summary>Each source's full path; "" for a name that is not a plain file in the interleave file's own folder (rooted, "..", invalid characters).</summary>
    private static string[] SourcePaths(string filePath, ToratEmetInterleaveFile file)
    {
        string folder = Path.GetDirectoryName(Path.GetFullPath(filePath)) ?? "";
        return file.Sources.Select(s =>
        {
            try
            {
                if (Path.IsPathRooted(s.FileName)) return "";
                string full = Path.GetFullPath(Path.Combine(folder, s.FileName));
                return string.Equals(Path.GetDirectoryName(full), folder, StringComparison.OrdinalIgnoreCase) ? full : "";
            }
            catch (Exception exception) when (exception is ArgumentException or NotSupportedException or PathTooLongException) { return ""; }
        }).ToArray();
    }

    public static ToratEmetInterleaveDocument Open(string filePath, WordIndexPolicy? policy = null, CancellationToken cancellation = default)
    {
        policy ??= WordIndexPolicy.Default;
        ToratEmetInterleaveFile file = ToratEmetInterleaveFile.TryRead(filePath) ?? throw new InvalidDataException("Not a Torat Emet interleave file.");
        var info = new FileInfo(filePath);
        string[] paths = SourcePaths(filePath, file);
        var documents = new MarkupWindowedDocument?[paths.Length];
        var failures = new string?[paths.Length];
        var opened = new Dictionary<string, MarkupWindowedDocument>(StringComparer.OrdinalIgnoreCase);
        try
        {
            for (int i = 0; i < paths.Length; i++)
            {
                if (paths[i].Length == 0) { failures[i] = "not a file name in this folder"; continue; }
                if (opened.TryGetValue(paths[i], out MarkupWindowedDocument? shared)) { documents[i] = shared; continue; }
                if (!File.Exists(paths[i])) { failures[i] = "missing"; continue; }
                try { documents[i] = opened[paths[i]] = MarkupWindowedDocument.OpenInterleaveSource(paths[i], policy, cancellation); }
                catch (Exception exception) when (exception is IOException or InvalidDataException or UnauthorizedAccessException or NotSupportedException) { failures[i] = exception.Message; }
            }
            int baseSource = Array.FindIndex(documents, d => d is not null);
            if (baseSource < 0) throw new FileNotFoundException("None of the books this combined view reads was found next to it (" + string.Join(", ", file.Sources.Select(s => s.FileName)) + ").", paths[0]);
            bool isInMemory = policy.ForcedMode == WordIndexMode.InMemory;
            string? sidecarPath = isInMemory ? null : policy.IndexPathFor(filePath);
            ToratEmetInterleaveAlignment alignment = (sidecarPath is null ? null : ToratEmetInterleaveAlignment.TryLoad(sidecarPath, info.Length, info.LastWriteTimeUtc.Ticks, paths))
                                                     is { } loaded && documents[loaded.BaseSource] is not null && failures.All(f => f is null or "missing") ? loaded   // a source that exists but cannot be read now: rebuild
                                                     : new ToratEmetInterleaveAlignment(documents, baseSource, paths);
            var decision = new WordIndexDecision(filePath, isInMemory ? WordIndexMode.InMemory : WordIndexMode.Sidecar, alignment.IsLoaded, info.Length, 0, "Torat Emet interleave file");
            var document = new ToratEmetInterleaveDocument(filePath, file, documents, failures, alignment, decision, sidecarPath, info.Length, info.LastWriteTimeUtc.Ticks);
            lock (document._gate)
            {
                if (!policy.IndexesOnDemand || isInMemory) document.AdvanceLocked(int.MaxValue, cancellation);
                else document.AdvanceLocked(OnDemandFirstBlockCount, cancellation);
            }
            // a caller that wants complete indexes up front (a search host) gets each source's too: a complete alignment (loaded, or
            // done before a source's end) leaves a source's on-demand index unfinished, so it was never saved and every open (and every
            // read deep into the source) scanned that book again from its start. Finished once, the source's sidecar serves later opens.
            if (!policy.IndexesOnDemand && !isInMemory)
                foreach (MarkupWindowedDocument source in opened.Values)
                    while (!source.IsIndexComplete)
                    {
                        cancellation.ThrowIfCancellationRequested();
                        int known = source.KnownBlockCount;
                        if (source.ScanAhead(OnDemandFirstBlockCount) <= known && !source.IsIndexComplete) break;   // no progress: never spin
                    }
            return document;
        }
        catch
        {
            foreach (MarkupWindowedDocument document in opened.Values) document.Dispose();
            throw;
        }
    }

    /// <summary>Runs one request with every source's file handle kept open (released at its end: never held between requests).</summary>
    private T Held<T>(Func<T> request)
    {
        MarkupWindowedDocument[] documents = _documents.Where(d => d is not null).Distinct().ToArray()!;
        int held = 0;
        try
        {
            for (; held < documents.Length; held++) documents[held].BeginHold();
            return request();
        }
        finally { for (int i = 0; i < held; i++) documents[i].EndHold(); }
    }

    /// <summary>Extends the alignment to at least <paramref name="target"/> output blocks (or the end); saves it when complete.</summary>
    private void AdvanceLocked(int target, CancellationToken cancellation = default)
    {
        if (_alignment.IsComplete || _alignment.Count >= target) return;
        Held(() => { _alignment.AdvanceUntil(target, cancellation); return 0; });
        if (_alignment.IsComplete && !_isSaved && _sidecarPath is not null)
        {
            _isSaved = true;
            try { _alignment.Save(_sidecarPath, _length, _lastWriteTicks); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { }   // the sidecar is a cache
        }
    }

    public int BlockCount => KnownBlockCount;
    public int KnownBlockCount { get { lock (_gate) return _alignment.Count; } }
    public bool IsIndexComplete { get { lock (_gate) return _alignment.IsComplete; } }

    public int ScanAhead(int blocks)
    {
        lock (_gate)
        {
            AdvanceLocked((int)Math.Min(int.MaxValue, (long)_alignment.Count + Math.Max(1, blocks)));
            return _alignment.Count;
        }
    }

    /// <summary>The tab title: the base book's title and the view's own name ("Genesis - combined view"), else either one.</summary>
    public string? DocumentTitle
    {
        get
        {
            string? baseTitle = BaseTitle();
            string? name = _file.Head.BookName;
            if (baseTitle is null) return name ?? _file.Title;
            return name is null || name.Trim() == baseTitle.Trim() ? baseTitle : baseTitle + " - " + name;
        }
    }

    private string? BaseTitle()
    {
        MarkupWindowedDocument? baseDocument = _documents[_alignment.BaseSource];
        if (baseDocument is not null) foreach (WordDocumentHeading heading in baseDocument.Headings) if (heading.Level == 1) return heading.Text;
        return _file.Title;
    }

    public IReadOnlyList<WordDocumentHeading> Headings
    {
        get
        {
            lock (_gate)
            {
                MarkupWindowedDocument? baseDocument = _documents[_alignment.BaseSource];
                if (baseDocument is null) return [];
                var result = new List<WordDocumentHeading>();
                foreach (WordDocumentHeading heading in baseDocument.Headings)
                    if (_alignment.OutputOfBaseBlock(heading.BlockIndex) is int block) result.Add(heading with { BlockIndex = block });
                return result;
            }
        }
    }

    public int EstimatedTextLength(int blockIndex)
    {
        lock (_gate)
        {
            if (blockIndex < 0 || blockIndex >= _alignment.Count) return 0;
            ToratEmetInterleaveEntry entry = _alignment[blockIndex];
            if (entry.Kind == ToratEmetInterleaveEntryKind.MissingSource) return 60;
            if (_documents[entry.Source] is not { } document) return 0;
            int total = 0;
            for (int block = entry.Start; block < entry.Start + entry.Count; block++) total += document.EstimatedTextLength(block);
            return total;
        }
    }

    public IReadOnlyList<WordDocumentBlockHtml> RenderBlocks(int firstBlockIndex, int count)
    {
        lock (_gate)
        {
            int first = Math.Max(0, firstBlockIndex), end = (int)Math.Min(_alignment.Count, firstBlockIndex + (long)Math.Max(0, count));
            var result = new List<WordDocumentBlockHtml>(Math.Max(0, end - first));
            return Held(() =>
            {
                for (int block = first; block < end; block++) result.Add(new WordDocumentBlockHtml(block, WordDocumentBlockKind.Paragraph, RenderEntry(block), []));
                return result;
            });
        }
    }

    /// <summary>
    /// One output block's HTML: a base block (header, heading, text outside verses) drawn by the view's rules, a missing-source note, or a verse part as
    /// the program lays it out: the base verse = its label, then the verse (in ExtraZoomMainPerush when File1 has Zoom=0) and CommonPrefix; every later
    /// part = CommonMiddle (not the first), its Prefix, title box, its text in its colour, its Suffix, CommonSuffix after the last. A part the program
    /// writes on the line of the part before it (that part's Suffix + CommonMiddle, or the verse's CommonPrefix, ends without a line break) is drawn
    /// inside that part's block; its own block is empty.
    /// </summary>
    private string RenderEntry(int block)
    {
        ToratEmetInterleaveEntry entry = _alignment[block];
        switch (entry.Kind)
        {
            case ToratEmetInterleaveEntryKind.MissingSource:
            {
                ToratEmetInterleaveSource source = _file.Sources[entry.Source];
                string name = source.Title.Length > 0 ? source.Title + " (" + source.FileName + ")" : source.FileName;
                // "Missing book: <title> (<file>)" - the other books are shown
                return "<div class=\"text-line te-interleave-missing\">" + Escape("קובץ חסר: " + name) + "</div>";
            }
            case ToratEmetInterleaveEntryKind.BaseBlock:
            {
                MarkupWindowedDocument document = _documents[entry.Source]!;
                if (entry.Start == 0 && document.ToratEmet is { HasHead: true }) return ToratEmetFormat.RenderHeader(_file.Head, BaseTitle());
                ToratEmetInterleaveAlignment.EnsureKnown(document, entry.Start);
                var html = new StringBuilder();
                foreach ((string content, string openTags) in document.ReadToratEmetLines(entry.Start, 1)) html.Append(ToratEmetFormat.RenderLine(openTags, _rules.Decode(content), _rules));
                return html.ToString();
            }
            default:
            {
                if (IsJoined(block)) return "<div class=\"text-line te-interleave-joined\"></div>";
                var html = new StringBuilder();
                html.Append("<div class=\"text-line te-interleave-part\" data-te-source=\"").Append(_file.Sources[entry.Source].Number).Append("\">");
                AppendPart(html, block);
                for (int next = block + 1; next < _alignment.Count && IsJoined(next); next++) AppendPart(html.Append(' '), next);
                return WithoutEmptyLines(html.Append("</div>").ToString());
            }
        }
    }

    private static readonly System.Text.RegularExpressions.Regex RepeatedBreaks = new(@"(?:<br\s*/?>\s*){2,}",
        System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);
    private static readonly System.Text.RegularExpressions.Regex LeadingBreaks = new(@"^(<div[^>]*>(?:\s*<(?!br\b)[a-z][^>]*>)*)\s*(?:<br\s*/?>\s*)+",
        System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);
    private static readonly System.Text.RegularExpressions.Regex TrailingBreaks = new(@"(?:<br\s*/?>\s*)+((?:\s*</[a-z]+>)*\s*)$",
        System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>
    /// A verse section without empty lines (user's choice 2026-11-30): the program's frames put two breaks between parts (CommonPrefix "&lt;BR&gt;&lt;BR&gt;",
    /// each Suffix "...&lt;BR&gt;&lt;BR&gt;"); a section is its own row, so breaks at its start or end add only empty lines, and a run of breaks is one.
    /// </summary>
    internal static string WithoutEmptyLines(string html) =>
        TrailingBreaks.Replace(LeadingBreaks.Replace(RepeatedBreaks.Replace(html, "<br>"), "$1"), "$1");

    private bool IsBaseVerse(ToratEmetInterleaveEntry entry) => entry.Source == _alignment.BaseSource && (entry.Flags & ToratEmetInterleaveEntry.FirstPart) != 0;

    /// <summary>A verse part that goes on the line of the part before it (see <see cref="RenderEntry"/>).</summary>
    private bool IsJoined(int block)
    {
        ToratEmetInterleaveEntry entry = _alignment[block];
        if (entry.Kind != ToratEmetInterleaveEntryKind.VersePart || (entry.Flags & ToratEmetInterleaveEntry.FirstPart) != 0 || block == 0) return false;
        ToratEmetInterleaveEntry previous = _alignment[block - 1];
        if (previous.Kind != ToratEmetInterleaveEntryKind.VersePart) return false;
        string tail = IsBaseVerse(previous) ? _file.CommonPrefix : _file.Sources[previous.Source].Suffix + _file.CommonMiddle;
        return !ToratEmetInterleaveFrame.EndsWithBreak(ToratEmetInterleaveFrame.Expand(tail));
    }

    private void AppendPart(StringBuilder html, int block)
    {
        ToratEmetInterleaveEntry entry = _alignment[block];
        MarkupWindowedDocument? document = _documents[entry.Source];
        string scaleOpen = Math.Abs(_mainScale - 1) > 0.001 ? "<span style=\"font-size:" + _mainScale.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture) + "em\">" : "";
        string scaleClose = scaleOpen.Length > 0 ? "</span>" : "";
        bool isLast = (entry.Flags & ToratEmetInterleaveEntry.LastPart) != 0;
        if (IsBaseVerse(entry))
        {
            (string label, string text) = document is null ? ("", "") : PartText(document, entry.Start, entry.Count, _file.Sources[entry.Source].Reshape == 1);
            html.Append(scaleOpen);    // the label inside the verse's size: an enlarged verse has an enlarged label
            if (label.Length > 0)
                html.Append("<span class=\"te-label\">").Append(ToratEmetFormat.RenderInline("", label, _rules)).Append("</span> ");   // the book view's label look (user's choice 2026-11-30)
            html.Append(_framesBefore[entry.Source]).Append(text).Append(_framesAfter[entry.Source]);
            if (!isLast) html.Append(_commonPrefixHtml);
            html.Append(scaleClose);
            return;
        }
        bool isFirstCommentary = block > 0 && IsBaseVerse(_alignment[block - 1]);
        html.Append(scaleOpen.Length > 0 ? scaleOpen.Replace("<span style=", "<span class=\"te-scale\" style=") : "");
        if (!isFirstCommentary) html.Append(_commonMiddleHtml);
        html.Append(_framesBefore[entry.Source]).Append(document is null ? "" : PartText(document, entry.Start, entry.Count, _file.Sources[entry.Source].Reshape == 1).text).Append(_framesAfter[entry.Source]);
        if (isLast) html.Append(_commonSuffixHtml);
        html.Append(scaleClose);
    }

    /// <summary>
    /// A part's text: its lines decoded by the view's rules and drawn inline; the verse label (the first line of a label block) taken out and returned
    /// apart (the base verse shows it once, the other parts not at all). The lines join with a line break, two after a line followed by a blank line,
    /// as the program writes the source's new lines (PutNewLinesAsIs); the last line's trailing breaks are not drawn (the Suffix follows the text).
    /// </summary>
    private (string label, string text) PartText(MarkupWindowedDocument document, int start, int count, bool removesAliyah)
    {
        ToratEmetInterleaveAlignment.EnsureKnown(document, start + count - 1);
        var html = new StringBuilder();
        string label = "";
        bool isFirst = true;
        foreach ((string raw, string openTags) in document.ReadToratEmetLines(start, count))
        {
            string content = _rules.Decode(removesAliyah ? AliyahMark.Replace(raw, "") : raw);
            int end = content.Length, breaks = 0;
            while (end > 0 && content[end - 1] is '\r' or '\n' or ' ' or '\t') { if (content[end - 1] == '\n') breaks++; end--; }
            content = content.Substring(0, end);
            if (ToratEmetFormat.HasMark(content, out int level))
            {
                content = content.Substring(2);
                if (level < 0)
                {
                    (string blockLabel, content) = SplitLabel(content);
                    if (isFirst) label = blockLabel;
                }
            }
            if (content.Trim().Length == 0) continue;   // a blank line: no empty line
            if (!isFirst) html.Append("<br>");     // one break, even after a blank line: no empty lines (user's choice 2026-11-30)
            // a line break left inside the block (PutNewLinesAsIs=0 lines merged into one block): a space, as a book's block draws it
            html.Append(ToratEmetFormat.RenderInline(openTags, content.Replace("\r\n", " ").Replace('\n', ' ').Replace('\r', ' '), _rules));
            isFirst = false;
        }
        return (label, html.ToString());
    }

    /// <summary>
    /// Reshape=1 ("Remove Ole Text", the [FileN] comment): the aliyah box a Torah text carries ("שני" ...) is not drawn - the program's own box markup
    /// (bh3.exe string "&lt;b&gt;&lt;small&gt;&lt;small style='background-color:#7694DA; color:white;'&gt;&amp;nbsp%s&amp;nbsp..."); the site's second Genesis part shows no aliyah.
    /// </summary>
    private static readonly System.Text.RegularExpressions.Regex AliyahMark = new(
        "<b><small><small style='background-color:#7694DA; color:white;'>&nbsp;?[^<]*&nbsp;?</small></small>&nbsp;?</b>",
        System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>A label block (mark removed): the label (its first line, or "{...}" when the text follows on the same line) and the text after it.</summary>
    private static (string label, string rest) SplitLabel(string content)
    {
        int lineEnd = content.IndexOfAny(['\r', '\n']);
        string first = (lineEnd < 0 ? content : content.Substring(0, lineEnd)).TrimEnd();
        int close = first.StartsWith("{", StringComparison.Ordinal) ? first.IndexOf('}') : -1;
        while (close >= 0 && close + 1 < first.Length && first[close + 1] == '}') close++;
        if (close >= 0 && close + 1 < first.Length) return (first.Substring(0, close + 1), content.Substring(close + 1).TrimStart());
        if (lineEnd < 0) return (first, "");
        int after = lineEnd;
        while (after < content.Length && content[after] is '\r' or '\n' or ' ' or '\t') after++;
        return (first, content.Substring(after));
    }

    private static string Escape(string text) => text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

    public WordDocumentSearchBatch Search(string query, WordDocumentSearchOptions options, int fromBlock, int maxBlocksToScan)
        => ((IWordDocumentSearchScan)this).ScanBlocks(new WordDocumentSearchMatcher(query, options), fromBlock, maxBlocksToScan);

    /// <summary>
    /// The block scan shared with <see cref="WordDocumentText"/>: each block's drawn HTML (the same <see cref="RenderEntry"/>) walked as the
    /// app's search walks it - so a match and GetText are exactly what is shown, frames included. The header (block 0) is not searched, as in a book.
    /// </summary>
    WordDocumentSearchBatch IWordDocumentSearchScan.ScanBlocks(WordDocumentSearchMatcher matcher, int fromBlock, int maxBlocksToScan)
    {
        if (matcher.IsEmpty) return WordDocumentSearchBatch.Nothing;
        fromBlock = Math.Max(0, fromBlock);
        lock (_gate)
        {
            long wantedEnd = fromBlock + (long)Math.Max(1, maxBlocksToScan);
            if (_alignment.Count < wantedEnd) AdvanceLocked((int)Math.Min(int.MaxValue, wantedEnd));
            int end = (int)Math.Min(_alignment.Count, wantedEnd);
            return Held(() => ScanLocked(matcher, fromBlock, end));
        }
    }

    private WordDocumentSearchBatch ScanLocked(WordDocumentSearchMatcher matcher, int fromBlock, int end)
    {
        {
            var hits = new List<int>();
            var counts = new List<int>();
            for (int block = fromBlock; block < end; block++)
            {
                ToratEmetInterleaveEntry entry = _alignment[block];
                if (entry.Kind == ToratEmetInterleaveEntryKind.BaseBlock && entry.Start == 0 && _documents[entry.Source]!.ToratEmet is { HasHead: true }) continue;
                matcher.Reset();
                matcher.FeedHtml(RenderEntry(block), separatesParagraphs: true);
                if (matcher.Count > 0) { hits.Add(block); counts.Add(matcher.Count); }
            }
            return WordDocumentSearchBatch.Finish(hits, counts, Math.Max(end, fromBlock), isIndexComplete: _alignment.IsComplete, _alignment.Count, new SortedSet<int>());
        }
    }

    public WordDocumentSearchBatch SearchNotes(string query, WordDocumentSearchOptions options, int fromNote, int maxNotesToScan)
        => WordDocumentNoteSearch.Search(this, query, options, fromNote, maxNotesToScan);

    /// <summary>A missing source or one changed on disk; the interleave file itself changed.</summary>
    public bool HasSourceChanged
    {
        get
        {
            try
            {
                var info = new FileInfo(FilePath);
                if (!info.Exists || info.Length != _length || info.LastWriteTimeUtc.Ticks != _lastWriteTicks) return true;
            }
            catch (IOException) { return true; }
            foreach (MarkupWindowedDocument? document in _documents) if (document is not null && document.HasSourceChanged) return true;
            return false;
        }
    }

    /// <summary>The sources that could not be opened (missing or unreadable), with the reason - shown as a note in the stream.</summary>
    public IReadOnlyList<(ToratEmetInterleaveSource source, string reason)> MissingSources
        => _file.Sources.Select((s, i) => (s, _failures[i])).Where(p => p.Item2 is not null).Select(p => (p.s, p.Item2!)).ToArray();

    public IReadOnlyList<WordDocumentSection> Sections => [];
    public int? FindBookmark(string name) => null;
    public (int footnotes, int endnotes) NoteCounts => (0, 0);
    public IReadOnlyList<WordDocumentNoteReference> NoteReferences => [];
    public IReadOnlyList<WordDocumentNoteHtml> RenderNotes(int firstNoteIndex, int count) => [];
    public WordDocumentPicture? ReadPicture(string pictureId) => null;
    public WordDocumentProperties ReadProperties() => WordDocumentProperties.None;

    public void Dispose()
    {
        lock (_gate)
            foreach (MarkupWindowedDocument document in _documents.Where(d => d is not null).Distinct()!) document.Dispose();
    }
}
