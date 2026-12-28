using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// Applies <see cref="DocxRunEdit"/>s to one paragraph's XML by splicing its text: the bytes an edit does not
/// touch stay exactly as they were, inside the paragraph too (docs/EDITING-PLAN.md). Works on the one block
/// being edited; never on the whole document.
///
/// A run's text is its <c>w:t</c> characters, a <c>w:tab</c> as '\t' and a <c>w:br</c> / <c>w:cr</c> as '\n'
/// (ECMA-376 Part 1 §17.3.3); other run content (pictures, symbols, ...) has no length and is kept. Refused
/// (<see cref="DocxEditRefusedException"/>): a block that is not a paragraph, and runs holding field codes or
/// tracked deletions (<c>w:fldChar</c>, <c>w:instrText</c>, <c>w:delText</c>, <c>w:delInstrText</c>) - but not by an
/// edit of the runs' look alone (<c>keepsCodes</c>): there they are content without length, kept as it is. Runs
/// inside a link (w:hyperlink, a HYPERLINK w:fldSimple) are the paragraph's as its direct ones (<see cref="DocxLinks"/>); those
/// nested in other fields, content controls or revisions are not addressable yet.
/// </summary>
public static class DocxRunEditor
{
    private enum SegmentKind : byte { Text, Tab, Break, Other }

    /// <summary>One direct child of a run: its tag range in the run's XML and its length in the run's text.</summary>
    private readonly record struct Segment(SegmentKind Kind, int ElementStart, int ElementEnd, int ContentStart, int ContentEnd, int StartTagEnd, string Text)
    {
        public int Length => Kind switch { SegmentKind.Text => Text.Length, SegmentKind.Tab or SegmentKind.Break => 1, _ => 0 };
    }

    /// <summary>The text of each addressable run of the paragraph, in order.</summary>
    public static IReadOnlyList<string> RunTexts(string paragraphXml)
    {
        var texts = new List<string>();
        foreach ((int start, int end) in RunRanges(paragraphXml))
        {
            var builder = new StringBuilder();
            foreach (Segment segment in Segments(paragraphXml.Substring(start, end - start), out _, out _))
                builder.Append(segment.Kind switch { SegmentKind.Text => segment.Text, SegmentKind.Tab => "\t", SegmentKind.Break => "\n", _ => "" });
            texts.Add(builder.ToString());
        }
        return texts;
    }

    /// <summary>The paragraph's direct runs (start, end in <paramref name="paragraphXml"/>) and their texts: one read of the paragraph.</summary>
    internal static List<(int start, int end, string text)> Runs(string paragraphXml, bool keepsCodes = false)
    {
        var runs = new List<(int, int, string)>();
        foreach (RunRead run in ReadRuns(paragraphXml, DocxEditXmlTags.Read(paragraphXml), keepsCodes)) runs.Add((run.Start, run.End, run.Text));
        return runs;
    }

    /// <summary>Where the page and column breaks stand in the paragraph's text, each one character (<see cref="Runs"/>).</summary>
    internal static List<int> PageBreaks(string paragraphXml)
    {
        var places = new List<int>();
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        int position = 0;
        foreach (int index in RunIndexes(paragraphXml, tags))
            foreach (Segment segment in Segments(paragraphXml, tags, index, out _, keepsCodes: true))
            {
                if (segment.Kind == SegmentKind.Break && IsPageBreak(paragraphXml.Substring(segment.ElementStart, segment.StartTagEnd - segment.ElementStart))) places.Add(position);
                position += segment.Length;
            }
        return places;
    }

    /// <summary>The tag of a w:br that is no line break (ECMA-376 17.18.3 ST_BrType; textWrapping, or none, is one).</summary>
    internal static bool IsPageBreak(string tag) => PageBreak.IsMatch(tag);
    private static readonly Regex PageBreak = new(@"^<(?:[^\s:>/]+:)?br\s(?:[^>]*\s)?(?:[^\s:>=]+:)?type\s*=\s*[""'](?:page|column)[""']", RegexOptions.CultureInvariant);

    /// <summary>
    /// A direct run as read from its paragraph: its range, its text, and where its properties are - [PropertiesStart, PropertiesEnd)
    /// the whole w:rPr (empty, at the run's content, when it has none), their inner XML [InnerStart, InnerEnd). PropertiesStart -1:
    /// not first in the run, or an empty run tag (edited on its own, <see cref="SetRunProperties"/>).
    /// </summary>
    internal readonly record struct RunRead(int Start, int End, string Text, int PropertiesStart, int PropertiesEnd, int InnerStart, int InnerEnd)
    {
        /// <summary>What a run without text holds of a field or a tracked deletion.</summary>
        public RunCode Code { get; init; }

        /// <summary>Not the paragraph's own run (<see cref="ReadAllRuns"/>): its text has no length in the paragraph's.</summary>
        public bool IsNested { get; init; }

        /// <summary>A note's mark, a picture in the line, a symbol, a hyphen (<see cref="DocxRangeContent.IsObject"/>): a character in LibreOffice, no text here.</summary>
        public bool IsMark { get; init; }

        /// <summary>The run is a note's mark (<see cref="IsMark"/>).</summary>
        public bool IsNoteMark { get; init; }
    }

    internal enum RunCode : byte { None, Other, FieldBegin, FieldEnd }

    /// <summary>The paragraph's direct runs from its <paramref name="tags"/>, read once.</summary>
    internal static List<RunRead> ReadRuns(string paragraphXml, List<DocxEditXmlTag> tags, bool keepsCodes)
    {
        var runs = new List<RunRead>();
        foreach (int index in RunIndexes(paragraphXml, tags)) runs.Add(ReadRun(paragraphXml, tags, index, keepsCodes));
        return runs;
    }

    /// <summary>
    /// <see cref="ReadRuns"/> with the paragraph's other runs in their place (<see cref="RunRead.IsNested"/>): those in a content control, a tracked change, a smart tag, a link left
    /// whole. What is inside a run (a text box's paragraphs) is its own. A content control's properties (w:sdtPr, which has a w:rPr as a run) are given as a run without text.
    /// </summary>
    internal static List<RunRead> ReadAllRuns(string paragraphXml, List<DocxEditXmlTag> tags)
    {
        List<int> own = RunIndexes(paragraphXml, tags);
        string prefix = tags[0].Prefix;
        var runs = new List<RunRead>(own.Count);
        int next = 0;
        for (int i = 1; i < tags.Count; i++)
        {
            DocxEditXmlTag tag = tags[i];
            if (tag.Kind == DocxEditXmlTagKind.Close || tag.Prefix != prefix) continue;
            bool isControl = tag.LocalName == "sdtPr" && tag.Kind == DocxEditXmlTagKind.Open;
            if (!isControl && tag.LocalName != "r") continue;
            bool isOwn = next < own.Count && own[next] == i;
            if (isOwn) next++;
            runs.Add(isOwn ? ReadRun(paragraphXml, tags, i, keepsCodes: true) : ReadRun(paragraphXml, tags, i, keepsCodes: true) with { IsNested = true });
            i = DocxEditXmlTags.CloseOf(tags, i);
        }
        return runs;
    }

    private static RunRead ReadRun(string paragraphXml, List<DocxEditXmlTag> tags, int index, bool keepsCodes)
    {
        DocxEditXmlTag open = tags[index];
        int close = DocxEditXmlTags.CloseOf(tags, index);
        string text = TextOf(Segments(paragraphXml, tags, index, out _, keepsCodes));
        int start = -1, end = -1, innerStart = -1, innerEnd = -1;
        if (open.Kind == DocxEditXmlTagKind.Open)
        {
            int first = index + 1;
            if (first < close && tags[first].LocalName == "rPr")
            {
                int last = DocxEditXmlTags.CloseOf(tags, first);
                (start, end) = (tags[first].Start, tags[last].End);
                (innerStart, innerEnd) = last == first ? (end, end) : (tags[first].End, tags[last].Start);
            }
            else
            {
                bool isLater = false;
                for (int i = first; i < close && !isLater; i = DocxEditXmlTags.CloseOf(tags, i) + 1) isLater = tags[i].LocalName == "rPr";
                if (!isLater) start = end = innerStart = innerEnd = open.End;
            }
        }
        RunCode code = RunCode.None;
        if (text.Length == 0 && open.Kind == DocxEditXmlTagKind.Open)
            for (int i = index + 1; i < close; i = DocxEditXmlTags.CloseOf(tags, i) + 1)
                code = tags[i].LocalName switch
                {
                    "fldChar" => FieldCharOf(paragraphXml, tags[i]),
                    "instrText" or "delText" or "delInstrText" when code == RunCode.None => RunCode.Other,
                    _ => code,
                };
        bool isNoteMark = false, isObject = false;
        if (text.Length == 0 && open.Kind == DocxEditXmlTagKind.Open)
            for (int i = index + 1; i < close; i = DocxEditXmlTags.CloseOf(tags, i) + 1)
            {
                isNoteMark |= tags[i].LocalName is "footnoteReference" or "endnoteReference";
                isObject |= DocxRangeContent.IsObject(tags[i].LocalName) && !(DocxRangeContent.HoldsDrawing(tags[i].LocalName)
                                                                              && DocxRangeContent.IsAnchored(paragraphXml.Substring(tags[i].Start, tags[DocxEditXmlTags.CloseOf(tags, i)].End - tags[i].Start)));
            }
        return new RunRead(open.Start, tags[close].End, text, start, end, innerStart, innerEnd) { Code = code, IsMark = isNoteMark || isObject, IsNoteMark = isNoteMark };
    }

    private static RunCode FieldCharOf(string xml, DocxEditXmlTag tag)
    {
        bool Has(string type) => xml.IndexOf("fldCharType=\"" + type + "\"", tag.Start, tag.End - tag.Start, StringComparison.Ordinal) >= 0
                                 || xml.IndexOf("fldCharType='" + type + "'", tag.Start, tag.End - tag.Start, StringComparison.Ordinal) >= 0;
        return Has("begin") ? RunCode.FieldBegin : Has("end") ? RunCode.FieldEnd : RunCode.Other;
    }

    private static string TextOf(List<Segment> segments)
    {
        if (segments.Count == 0) return "";
        if (segments.Count == 1 && segments[0].Kind == SegmentKind.Text) return segments[0].Text;
        var builder = new StringBuilder();
        foreach (Segment segment in segments)
            builder.Append(segment.Kind switch { SegmentKind.Text => segment.Text, SegmentKind.Tab => "\t", SegmentKind.Break => "\n", _ => "" });
        return builder.ToString();
    }

    /// <summary>One run's text (<paramref name="runXml"/> is a whole w:r element): text, a tab as '\t', a break as '\n'.</summary>
    /// <param name="keepsCodes">A field's code or a tracked deletion in the run is no text (a copy of nested content); else refused.</param>
    internal static string RunText(string runXml, bool keepsCodes = false)
    {
        var builder = new StringBuilder();
        foreach (Segment segment in Segments(runXml, out _, out _, keepsCodes))
            builder.Append(segment.Kind switch { SegmentKind.Text => segment.Text, SegmentKind.Tab => "\t", SegmentKind.Break => "\n", _ => "" });
        return builder.ToString();
    }

    /// <summary>One run's XML split at <paramref name="offset"/> of its text: the two runs (see <see cref="DocxRunSplit"/>).</summary>
    internal static (string first, string second) SplitRun(string run, int offset, bool keepsCodes = false)
    {
        string both = Split(run, offset, keepsCodes);
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(both);
        int firstEnd = tags[DocxEditXmlTags.CloseOf(tags, 0)].End;
        return (both.Substring(0, firstEnd), both.Substring(firstEnd));
    }

    /// <summary>Whether the run holds one text and nothing beside it but its properties.</summary>
    internal static bool IsOneText(string run) => Segments(run, out _, out _) is { Count: 1 } segments && segments[0].Kind == SegmentKind.Text;

    /// <summary><paramref name="run"/> with the text of <paramref name="next"/> behind its own, when the two hold one text each and have the same tag and properties; null: they stay two.</summary>
    internal static string? Joined(string run, string next)
    {
        List<Segment> segments = Segments(run, out _, out int start), added = Segments(next, out _, out int nextStart);
        if (start != nextStart || string.CompareOrdinal(run, 0, next, 0, start) != 0) return null;
        if (segments.Count != 1 || added.Count != 1 || segments[0].Kind != SegmentKind.Text || added[0].Kind != SegmentKind.Text) return null;
        return ReplaceText(run, segments[0], segments[0].Text + added[0].Text);
    }

    /// <summary>One run's XML split at each of <paramref name="places"/> of its text (ascending): a run of one text in one reading, another halved each time, so many places do not each read all of it.</summary>
    internal static List<string> SplitAtEach(string run, IReadOnlyList<int> places)
    {
        var made = new List<string>(places.Count + 1);
        if (places.Count == 0) { made.Add(run); return made; }
        List<Segment> segments = Segments(run, out _, out _);
        if (segments.Count == 1 && segments[0] is { Kind: SegmentKind.Text } only)
        {
            for (int i = 0, from = 0; i <= places.Count; i++)
            {
                int to = i < places.Count ? places[i] : only.Text.Length;
                ThrowIfInsidePair(only.Text, to);
                made.Add(ReplaceText(run, only, only.Text.Substring(from, to - from)));
                from = to;
            }
            return made;
        }
        void Part(string xml, int from, int first, int last)
        {
            if (first == last) { made.Add(xml); return; }
            int middle = (first + last) / 2;
            (string left, string right) = SplitRun(xml, places[middle] - from);
            Part(left, from, first, middle);
            Part(right, places[middle], middle + 1, last);
        }
        Part(run, 0, 0, places.Count);
        return made;
    }

    /// <summary>
    /// One run's XML with its text replaced by <paramref name="text"/> of the same length (a change of case): each text element
    /// whose characters differ is written anew, tabs, breaks and everything else kept.
    /// </summary>
    internal static string WithText(string run, string text)
    {
        List<Segment> segments = Segments(run, out _, out _, keepsCodes: true);
        if (TextLength(segments) != text.Length)
            throw new ArgumentException($"The run's new text has {text.Length} characters, not its {TextLength(segments)}.", nameof(text));
        int position = 0;
        var replacements = new List<(int start, int end, string xml)>();
        foreach (Segment segment in segments)
        {
            if (segment.Kind == SegmentKind.Text && segment.Length > 0)
            {
                string now = text.Substring(position, segment.Length);
                if (!string.Equals(now, segment.Text, StringComparison.Ordinal))
                    replacements.Add((segment.ElementStart, segment.ElementEnd, TextElementFrom(run, segment, now)));
            }
            position += segment.Length;
        }
        for (int i = replacements.Count - 1; i >= 0; i--)
            run = run.Substring(0, replacements[i].start) + replacements[i].xml + run.Substring(replacements[i].end);
        return run;
    }

    /// <summary>One run's XML with its properties replaced (see <see cref="DocxRunSetProperties"/>).</summary>
    internal static string SetRunProperties(string run, string? propertiesXml) => SetProperties(run, propertiesXml);

    /// <summary>The paragraph's XML after <paramref name="edit"/>.</summary>
    public static string Apply(string paragraphXml, DocxRunEdit edit)
    {
        List<(int start, int end)> runs = RunRanges(paragraphXml);
        if (runs.Count == 0 && edit is DocxRunInsertText { RunIndex: 0, Offset: 0 } first)
            return WithFirstRun(paragraphXml, first.Text);
        if (edit.RunIndex < 0 || edit.RunIndex >= runs.Count)
            throw new DocxPlaceOutsideParagraphException(nameof(edit), $"Run {edit.RunIndex} is outside the paragraph's {runs.Count} runs.");
        (int start, int end) = runs[edit.RunIndex];
        string run = paragraphXml.Substring(start, end - start);
        string edited = edit switch
        {
            DocxRunInsertText insert => Insert(run, insert.Offset, insert.Text),
            DocxRunDeleteText delete => Delete(run, delete.Offset, delete.Length),
            DocxRunSplit split => Split(run, split.Offset),
            DocxRunSetProperties properties => SetProperties(run, properties.PropertiesXml),
            _ => throw new ArgumentException($"Unknown edit {edit.GetType().Name}.", nameof(edit)),
        };
        return paragraphXml.Substring(0, start) + edited + paragraphXml.Substring(end);
    }

    /// <summary>
    /// Typing into a paragraph without runs (an empty line): a new run after the paragraph properties, with the look of the
    /// paragraph's mark, as Word types there (<see cref="DocxParagraphMark.LookOf"/>).
    /// </summary>
    private static string WithFirstRun(string paragraphXml, string text)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        DocxEditXmlTag open = tags[0];
        string prefix = open.Prefix;
        string run = $"<{prefix}r>{DocxParagraphMark.LookOf(paragraphXml, tags)}{Pieces(prefix, ValidText(text))}</{prefix}r>";
        if (open.Kind == DocxEditXmlTagKind.Empty)
        {
            int slash = paragraphXml.LastIndexOf('/', open.End - 1);
            return paragraphXml.Substring(0, slash) + ">" + run + $"</{open.Name}>" + paragraphXml.Substring(open.End);
        }
        int insertAt = open.End;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (tags[child].LocalName == "pPr") insertAt = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
        return paragraphXml.Substring(0, insertAt) + run + paragraphXml.Substring(insertAt);
    }

    private static List<(int start, int end)> RunRanges(string paragraphXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        return RunIndexes(paragraphXml, tags).Select(index => (tags[index].Start, tags[DocxEditXmlTags.CloseOf(tags, index)].End)).ToList();
    }

    /// <summary>Whether the paragraph has a run, those of a field's code too (<see cref="Runs"/> refuses such).</summary>
    internal static bool HasRuns(string paragraphXml) => RunIndexes(paragraphXml, DocxEditXmlTags.Read(paragraphXml)).Count > 0;

    /// <summary>The paragraph's runs, its links' in their place, as indexes of their tags.</summary>
    internal static List<int> RunIndexes(string paragraphXml, List<DocxEditXmlTag> tags)
    {
        if (tags.Count == 0 || tags[0].LocalName != "p" || tags[0].Kind == DocxEditXmlTagKind.Close)
            throw new DocxEditRefusedException("Only paragraphs are edited.");
        var runs = new List<int>();
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return runs;
        DocxLinks.AddRuns(paragraphXml, tags, 0, runs);
        return runs;
    }

    /// <summary>The run's children as segments; <paramref name="prefix"/> is its namespace prefix ("w:"), <paramref name="contentStart"/> where new content goes at offset 0 (after w:rPr).</summary>
    private static List<Segment> Segments(string run, out string prefix, out int contentStart, bool keepsCodes = false)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
        prefix = tags[0].Prefix;
        return Segments(run, tags, 0, out contentStart, keepsCodes);
    }

    /// <summary>The same of the run whose tag is tags[<paramref name="index"/>], the positions in <paramref name="run"/> (the text the tags are of).</summary>
    private static List<Segment> Segments(string run, List<DocxEditXmlTag> tags, int index, out int contentStart, bool keepsCodes)
    {
        contentStart = tags[index].End;
        var segments = new List<Segment>();
        if (tags[index].Kind == DocxEditXmlTagKind.Empty) return segments;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, index))
        {
            DocxEditXmlTag open = tags[child];
            DocxEditXmlTag close = tags[DocxEditXmlTags.CloseOf(tags, child)];
            switch (open.LocalName)
            {
                case "rPr":
                    contentStart = close.End;
                    break;
                case "fldChar" or "instrText" when !keepsCodes:
                    throw new DocxEditRefusedException($"Runs holding a field's code (<{open.Name}>) are not edited yet.", DocxEditRefusal.Field);
                case "delText" or "delInstrText" when !keepsCodes:
                    throw new DocxEditRefusedException($"Runs holding a tracked deletion (<{open.Name}>) are not edited yet.", DocxEditRefusal.TrackedChange);
                case "t" when open.Kind == DocxEditXmlTagKind.Open:
                    segments.Add(new Segment(SegmentKind.Text, open.Start, close.End, open.End, close.Start, open.End,
                                             DocxEditXmlText.Unescape(run.Substring(open.End, close.Start - open.End))));
                    break;
                case "tab":
                    segments.Add(new Segment(SegmentKind.Tab, open.Start, close.End, close.End, close.End, open.End, ""));
                    break;
                case "br": case "cr":
                    segments.Add(new Segment(SegmentKind.Break, open.Start, close.End, close.End, close.End, open.End, ""));
                    break;
                default:
                    segments.Add(new Segment(SegmentKind.Other, open.Start, close.End, close.End, close.End, open.End, ""));
                    break;
            }
        }
        return segments;
    }

    private static int TextLength(List<Segment> segments) => segments.Sum(s => s.Length);

    /// <summary>
    /// The one check of every edit's places: none stands inside a character of two units (a surrogate pair; a lone half is no XML, so both are in one text element). Every place in a
    /// paragraph's text ends in a run here: text put in, taken out or replaced, a run split (Enter, a format, a note, a table). Refused, as a place past the paragraph is: it was read
    /// from another text than the file's, so which letter was meant is not known. LibreOffice has no such place: its commands move by whole characters (docnode/node.cxx
    /// SwContentNode::GoNext, GoPrevious ask the break iterator), and txtnode/ndtxt.cxx SwTextNode::EraseText cuts where it is told, unchecked. VS Code widens the range to the pair
    /// (textModel.ts validateRange).
    /// </summary>
    private static void ThrowIfInsidePair(string text, int offset)
    {
        if (SplitsPair(text.AsSpan(), offset)) throw new DocxPlaceOutsideParagraphException(nameof(offset), $"Place {offset} of the text splits a character of two units.");
    }

    /// <summary>Whether a place in the text stands between the two units of one character.</summary>
    internal static bool SplitsPair(ReadOnlySpan<char> text, int at) => at > 0 && at < text.Length && char.IsLowSurrogate(text[at]) && char.IsHighSurrogate(text[at - 1]);

    private static string Insert(string run, int offset, string text)
    {
        text = ValidText(text);
        run = ExpandEmptyRun(run);
        List<Segment> segments = Segments(run, out string prefix, out int contentStart);
        int length = TextLength(segments);
        if (offset < 0 || offset > length) throw new DocxPlaceOutsideParagraphException(nameof(offset), $"Offset {offset} is outside the run's {length} characters.");
        if (text.Length == 0) return run;
        bool plain = text.IndexOf('\t') < 0 && text.IndexOf('\n') < 0;

        int position = 0;
        int insertAt = contentStart;
        foreach (Segment segment in segments)
        {
            int segmentEnd = position + segment.Length;
            if (segment.Kind == SegmentKind.Text && offset >= position && offset <= segmentEnd && (plain || (offset > position && offset < segmentEnd)))
            {
                int within = offset - position;
                ThrowIfInsidePair(segment.Text, within);
                if (plain)
                    return ReplaceText(run, segment, segment.Text.Insert(within, text));
                // A tab or break inside the text: the w:t is split around the new pieces.
                string replacement = TextElement(prefix, segment.Text.Substring(0, within)) + Pieces(prefix, text)
                                     + TextElement(prefix, segment.Text.Substring(within));
                return run.Substring(0, segment.ElementStart) + replacement + run.Substring(segment.ElementEnd);
            }
            if (segmentEnd <= offset) insertAt = segment.ElementEnd;
            if (segmentEnd >= offset && segment.Length > 0) break;
            position = segmentEnd;
        }
        return run.Substring(0, insertAt) + Pieces(prefix, text) + run.Substring(insertAt);
    }

    /// <summary>
    /// The run after all of <paramref name="edits"/> (places in its text, ascending, not overlapping) in one pass: [From, To) taken out
    /// and Text put there; an empty place puts it after the character before. A '\n' in Text is a line break (w:br).
    /// </summary>
    internal static string ReplaceEach(string run, List<(int From, int To, string Text)> edits)
    {
        List<Segment> segments = Segments(run, out string prefix, out _);
        var made = new StringBuilder(run.Length + 64);
        var parts = new List<(string Text, bool IsNew)>();
        int copied = 0, position = 0, next = 0;
        foreach (Segment segment in segments)
        {
            if (segment.Length == 0) continue;
            int end = position + segment.Length, at = position;
            bool isText = segment.Kind == SegmentKind.Text, isTouched = false, hasBreaks = false;
            parts.Clear();
            void Keep(int to)
            {
                if (to > at) parts.Add((isText ? segment.Text.Substring(at - position, to - at) : run.Substring(segment.ElementStart, segment.ElementEnd - segment.ElementStart), false));
            }
            for (int i = next; i < edits.Count; i++)
            {
                (int from, int to, string text) = edits[i];
                if (from == to ? from > end : from >= end) break;
                ThrowIfInsidePair(segment.Text, from - position);
                ThrowIfInsidePair(segment.Text, to - position);
                isTouched = true;
                Keep(from);
                if (from >= position && text.Length > 0)
                {
                    text = ValidText(text);
                    hasBreaks |= text.IndexOf('\t') >= 0 || text.IndexOf('\n') >= 0;
                    parts.Add((text, true));
                }
                at = Math.Max(at, Math.Min(to, end));
            }
            while (next < edits.Count && edits[next].To <= end) next++;
            if (isTouched)
            {
                Keep(end);
                made.Append(run, copied, segment.ElementStart - copied);
                if (isText && !hasBreaks)
                {
                    string text = string.Concat(parts.Select(part => part.Text));
                    if (text.Length > 0) made.Append(TextElementFrom(run, segment, text));
                }
                else
                    foreach ((string text, bool isNew) in parts) made.Append(isNew ? Pieces(prefix, text) : isText ? TextElement(prefix, text) : text);
                copied = segment.ElementEnd;
            }
            position = end;
        }
        return made.Append(run, copied, run.Length - copied).ToString();
    }

    private static string Delete(string run, int offset, int count, bool keepsCodes = false)
    {
        List<Segment> segments = Segments(run, out _, out _, keepsCodes);
        int length = TextLength(segments);
        if (offset < 0 || count < 0 || offset + count > length)
            throw new DocxPlaceOutsideParagraphException(nameof(count), $"Range {offset}+{count} is outside the run's {length} characters.");
        if (count == 0) return run;
        var replacements = new List<(int start, int end, string text)>();
        int position = 0;
        foreach (Segment segment in segments)
        {
            int from = Math.Max(offset, position) - position;
            int to = Math.Min(offset + count, position + segment.Length) - position;
            if (segment.Length > 0 && from < to)
            {
                ThrowIfInsidePair(segment.Text, from);
                ThrowIfInsidePair(segment.Text, to);
                string rest = segment.Kind == SegmentKind.Text ? segment.Text.Remove(from, to - from) : "";
                replacements.Add(rest.Length == 0
                    ? (segment.ElementStart, segment.ElementEnd, "")
                    : (segment.ElementStart, segment.ElementEnd, TextElementFrom(run, segment, rest)));
            }
            position += segment.Length;
        }
        for (int i = replacements.Count - 1; i >= 0; i--)
            run = run.Substring(0, replacements[i].start) + replacements[i].text + run.Substring(replacements[i].end);
        return run;
    }

    /// <summary>
    /// Two runs with the run's start tag and properties: the text before <paramref name="offset"/>, then the rest.
    /// Content without length (a picture, a symbol, ...) goes to one side only, by its position: before the offset
    /// to the first run, at or after it to the second - a picture copied into both would repeat its drawing id.
    /// </summary>
    private static string Split(string run, int offset, bool keepsCodes = false)
    {
        int length = TextLength(Segments(run, out _, out _, keepsCodes));
        if (offset <= 0 || offset >= length) throw new ArgumentOutOfRangeException(nameof(offset), $"A split needs text on both sides: offset {offset} of {length}.");
        string first = Delete(WithoutLengthlessContent(run, position => position >= offset, keepsCodes), offset, length - offset, keepsCodes);
        string second = Delete(WithoutLengthlessContent(run, position => position < offset, keepsCodes), 0, offset, keepsCodes);
        return first + second;
    }

    /// <summary>The run without its content of no length whose text position matches <paramref name="remove"/>.</summary>
    private static string WithoutLengthlessContent(string run, Func<int, bool> remove, bool keepsCodes)
    {
        var removals = new List<Segment>();
        int position = 0;
        foreach (Segment segment in Segments(run, out _, out _, keepsCodes))
        {
            if (segment.Kind == SegmentKind.Other && remove(position)) removals.Add(segment);
            position += segment.Length;
        }
        for (int i = removals.Count - 1; i >= 0; i--)
            run = run.Substring(0, removals[i].ElementStart) + run.Substring(removals[i].ElementEnd);
        return run;
    }

    /// <summary>
    /// The text as it can be written: "\r\n" and "\r" become a break ('\n'; a raw CR in w:t would read back as LF, XML 1.0 §2.11);
    /// a character XML 1.0 forbids (§2.2: controls other than tab / LF, U+FFFE / U+FFFF, a lone surrogate) is refused.
    /// </summary>
    internal static string ValidText(string text)
    {
        text = text.Replace("\r\n", "\n").Replace('\r', '\n');
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            bool valid = c == '\t' || c == '\n' || (c >= 0x20 && c <= 0xD7FF) || (c >= 0xE000 && c <= 0xFFFD);
            if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1])) { i++; continue; }
            if (!valid) throw new ArgumentException($"Character U+{(int)c:X4} at {i} cannot be written to a document.", nameof(text));
        }
        return text;
    }

    private static string SetProperties(string run, string? propertiesXml)
    {
        run = ExpandEmptyRun(run);
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
        string prefix = tags[0].Prefix;
        string properties = propertiesXml is null ? "" : $"<{prefix}rPr>{propertiesXml}</{prefix}rPr>";
        List<int> children = DocxEditXmlTags.ChildrenOf(tags, 0);
        if (children.Count > 0 && tags[children[0]].LocalName == "rPr")
        {
            DocxEditXmlTag open = tags[children[0]];
            DocxEditXmlTag close = tags[DocxEditXmlTags.CloseOf(tags, children[0])];
            return run.Substring(0, open.Start) + properties + run.Substring(close.End);
        }
        return run.Substring(0, tags[0].End) + properties + run.Substring(tags[0].End);
    }

    /// <summary>&lt;w:r/&gt; and &lt;w:r attrs/&gt; as an open and a close tag, so content can go in.</summary>
    private static string ExpandEmptyRun(string run)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
        if (tags[0].Kind != DocxEditXmlTagKind.Empty) return run;
        int slash = run.LastIndexOf('/', tags[0].End - 1);
        return run.Substring(0, slash) + ">" + $"</{tags[0].Name}>" + run.Substring(tags[0].End);
    }

    /// <summary>The text element with new text: the original start tag kept (xml:space added when the text needs it).</summary>
    private static string ReplaceText(string run, Segment segment, string text)
        => run.Substring(0, segment.ElementStart) + TextElementFrom(run, segment, text) + run.Substring(segment.ElementEnd);

    private static string TextElementFrom(string run, Segment segment, string text)
    {
        string startTag = run.Substring(segment.ElementStart, segment.StartTagEnd - segment.ElementStart);
        if (NeedsPreservedSpace(text) && startTag.IndexOf("xml:space", StringComparison.Ordinal) < 0)
            startTag = startTag.Substring(0, startTag.Length - 1) + " xml:space=\"preserve\">";
        string endTag = run.Substring(segment.ContentEnd, segment.ElementEnd - segment.ContentEnd);
        return startTag + DocxEditXmlText.Escape(text) + endTag;
    }

    private static string TextElement(string prefix, string text)
        => text.Length == 0 ? ""
           : NeedsPreservedSpace(text) ? $"<{prefix}t xml:space=\"preserve\">{DocxEditXmlText.Escape(text)}</{prefix}t>"
           : $"<{prefix}t>{DocxEditXmlText.Escape(text)}</{prefix}t>";

    /// <summary>New run content for <paramref name="text"/>: text elements, w:tab for '\t', w:br for '\n'.</summary>
    internal static string Pieces(string prefix, string text)
    {
        var builder = new StringBuilder();
        int start = 0;
        for (int i = 0; i <= text.Length; i++)
        {
            if (i < text.Length && text[i] != '\t' && text[i] != '\n') continue;
            builder.Append(TextElement(prefix, text.Substring(start, i - start)));
            if (i < text.Length) builder.Append(text[i] == '\t' ? $"<{prefix}tab/>" : $"<{prefix}br/>");
            start = i + 1;
        }
        return builder.ToString();
    }

    /// <summary>Leading or trailing white space is dropped by Word without xml:space="preserve" (ECMA-376 Part 1 §17.3.3.31).</summary>
    private static bool NeedsPreservedSpace(string text)
        => text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[text.Length - 1]));
}
