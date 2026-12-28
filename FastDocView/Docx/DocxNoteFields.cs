using System.Text;
using System.Text.RegularExpressions;
using FastDocView.DocxHtml;
using FastDocView.Fields;
using FastDocView.Html;

namespace FastDocView.Docx;

/// <summary>Backspace right after a field that is a range of text (<paramref name="Backward"/>: it ends at <paramref name="Offset"/>), or Delete right before one: the field goes, its text stays (<see cref="DocxNoteFields.WithoutFieldBeside"/>).</summary>
public sealed record DocxParagraphRemoveField(int Offset, bool Backward) : DocxParagraphEdit;

/// <summary>
/// The fields of a note while it is edited. The paragraphs' editors do not model a field's code, so each field is taken out of the
/// paragraph's XML before the edit and put back after it, byte for byte; what stands for it meanwhile gives the edit LibreOffice's rules:
/// <list type="bullet">
/// <item>A field LibreOffice imports as a text field (PAGE, REF, DATE, ... : writerfilter DomainMapper_Impl.cxx lcl_GetFieldConversion) is one
/// character there (CH_TXTATR_BREAKWORD) and here: a tab with a mark in a run of its own. Deleted, the field goes; typed beside, the text is beside it.</item>
/// <item>HYPERLINK, and a field LibreOffice does not know (an ODF_UNHANDLED field mark: ADDIN, QUOTE, ...), is a range of text: a link
/// element, so that <see cref="DocxLinks"/> decides its edges.</item>
/// <item>A field that shows nothing (XE, TC, SET, ...) has no length: a link left whole, which goes with a deletion that runs over it (<see cref="DocxLinks.LeftWhole"/>).</item>
/// <item>Such a range may run over several paragraphs (Enter in it: LibreOffice splits the paragraph and the field mark stays one). Its two ends are then
/// marks without length, which no deletion takes unless it takes both (DocumentContentOperationsManager.cxx CalcBreaks, lcl_DoWithBreaks: it deletes around them).</item>
/// <item>A link whose text all goes, goes, as every link does (<see cref="DocxLinks.WithoutEmptied"/>): what else is in it (an index entry, a tracked deletion) stays without it. Any other range stays, empty, unless
/// the deletion runs past both its ends: a deletion goes around a field mark's own characters (CalcBreaks). Empty it has no length, as one that shows nothing. A field that goes leaves the marks in it (a bookmark's end), as a link does.</item>
/// </list>
/// Which one is decided from the field's XML alone, so a journal replayed later makes the same edit. Side by side: NOTES.md "Fields in an edited note".
/// </summary>
internal sealed class DocxNoteFields
{
    /// <summary>The character a field that is one character counts as in the note's text (LibreOffice's CH_TXTATR_BREAKWORD, U+0001, is not one XML can hold; the page gets this).</summary>
    public const char FieldCharacter = '\uFFFC';
    /// <summary>The mark on what stands for a field: never in a document.</summary>
    private const string Mark = "fdvField";
    /// <summary>On a mark beside a field's stand: the bookmark, comment and permission marks in the field, put there when the field goes.</summary>
    private const string KeptMark = "fdvKept";
    /// <summary>The element drawn around a field that is one character (<see cref="WithDrawnFields"/>).</summary>
    public const string DrawnClass = "field-object";
    /// <summary>The element drawn around a field of the body that is a range of text and no link: the page knows its two ends by it (<see cref="WithoutFieldBeside"/>).</summary>
    public const string DrawnRangeClass = "range-field";

    private enum FieldShape : byte { Character, Range, Hidden, Begin, End }

    private sealed class Field
    {
        public FieldShape Shape;
        public bool IsLink;
        /// <summary>The field whole, or (Range) what stands before its text.</summary>
        public string Open = "";
        /// <summary>Range: what stands after its text.</summary>
        public string Close = "";
        /// <summary>The marks in <see cref="Open"/> and <see cref="Close"/> that stay when the field goes.</summary>
        public string Kept = "";
        /// <summary>Put back into a paragraph: its marks are in it, not beside it.</summary>
        public bool IsRestored;
        /// <summary>Range: it stays when its text all goes (<see cref="KeepEmptied"/>).</summary>
        public bool StaysEmpty;
        /// <summary>Range: its code when it is a w:fldSimple, which cannot run over two paragraphs; null: it is made of w:fldChar.</summary>
        public string? SimpleCode;
    }

    private readonly List<Field> _fields = [];

    // ---- Out of the paragraph and back ----

    /// <summary>
    /// The paragraph with what stands for each field in its place, in one go over its tags (a second one where a field's end shares a run with other content, and one more for each such
    /// field around another). A field that does not start and end among the same runs of the paragraph is left as it is (the editors then refuse the paragraph).
    /// </summary>
    public string Without(string paragraphXml)
    {
        if (AreOut(paragraphXml)) return paragraphXml;
        while (paragraphXml.IndexOf("fldChar", StringComparison.Ordinal) >= 0 || paragraphXml.IndexOf("fldSimple", StringComparison.Ordinal) >= 0)
        {
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
            if (tags.Count == 0 || tags[0].Kind != DocxEditXmlTagKind.Open) break;
            var taken = new Taken(paragraphXml, tags);
            TakeOut(taken, 1, DocxEditXmlTags.CloseOf(tags, 0));
            paragraphXml = taken.Whole();
            if (!taken.HasRunsApart) break;      // the fields of those are whole runs now
        }
        return paragraphXml;
    }

    /// <summary>A paragraph read once, and what is made of it on the way.</summary>
    private sealed class Taken(string xml, List<DocxEditXmlTag> tags)
    {
        public readonly string Xml = xml;
        public readonly List<DocxEditXmlTag> Tags = tags;
        public readonly StringBuilder Made = new(xml.Length);
        /// <summary>A run that a field shares with other content was taken apart: the field is taken out the next time.</summary>
        public bool HasRunsApart;
        public int LastApart = -1;
        private int _copied;

        /// <summary>The paragraph up to <paramref name="start"/>, then <paramref name="text"/>, and on from <paramref name="end"/>.</summary>
        public void Replace(int start, int end, string text)
        {
            Made.Append(Xml, _copied, start - _copied).Append(text);
            _copied = end;
        }
        public string Whole() => Made.Append(Xml, _copied, Xml.Length - _copied).ToString();
    }

    /// <summary>The paragraphs with their fields back in their places; one whose character or link is gone went with the edit.</summary>
    public List<string> Restored(IReadOnlyList<string> paragraphs)
    {
        if (_fields.Count == 0) return [.. paragraphs];
        // the paragraphs an Enter made of a range's text: a link is a link in each, any other field runs over them (its begin in the first, its end in the last) -
        // and so does a link around such a field: closed and begun again, its end would be the inner field's (Word pairs an end with the last field begun)
        var parts = new int[_fields.Count];
        var hasText = new bool[_fields.Count];
        foreach (string paragraph in paragraphs)
        {
            if (paragraph.IndexOf(Mark, StringComparison.Ordinal) < 0) continue;
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraph);
            for (int i = 0; i < tags.Count; i++)
                if (tags[i].LocalName == "hyperlink" && NumberOf(paragraph, tags[i]) is >= 0 and var number && _fields[number].Shape == FieldShape.Range)
                {
                    parts[number]++;
                    hasText[number] |= HasResult(tags, i, DocxEditXmlTags.CloseOf(tags, i), paragraph);
                }
        }
        var isOne = new bool[_fields.Count];
        bool AreEmptied(int number) => _fields[number] is { Shape: FieldShape.Range, StaysEmpty: true } && !hasText[number];
        for (int number = 0; number < _fields.Count; number++) isOne[number] = AreEmptied(number) && parts[number] > 1;
        // its text went, and what stood for it: back where its marks' place is (gone too: the field is)
        if (Enumerable.Range(0, _fields.Count).Any(number => AreEmptied(number) && parts[number] == 0))
            paragraphs = paragraphs.Select(paragraph => KeptMarkElement.Replace(paragraph, place =>
            {
                int number = int.Parse(place.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
                if (!AreEmptied(number) || parts[number] > 0 || _fields[number].IsRestored) return place.Value;
                _fields[number].IsRestored = true;
                return _fields[number].Open + _fields[number].Close + place.Value;
            })).ToList();
        foreach (string paragraph in paragraphs)
        {
            if (paragraph.IndexOf(Mark, StringComparison.Ordinal) < 0) continue;
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraph);
            var open = new Stack<(int Number, int Close)>();
            for (int i = 0; i < tags.Count; i++)
            {
                if (tags[i].LocalName != "hyperlink" || NumberOf(paragraph, tags[i]) is not (>= 0 and var number) || _fields[number].Shape != FieldShape.Range) continue;
                while (open.Count > 0 && open.Peek().Close < i) open.Pop();
                open.Push((number, DocxEditXmlTags.CloseOf(tags, i)));
                if (parts[number] > 1 && !_fields[number].IsLink && hasText[number]) foreach ((int one, _) in open) isOne[one] = true;
            }
        }
        var seen = new int[_fields.Count];
        // all of them back first: a field put back may hold the place of another's marks
        List<string> restored = paragraphs.Select(paragraph => Restored(paragraph, parts, seen, isOne, hasText)).ToList();
        return restored.Select(paragraph => WithKeptMarks(paragraph, field => field.IsRestored ? "" : field.Kept)).ToList();
    }

    /// <summary>The XML with what <paramref name="marksOf"/> gives for a field in the place its <see cref="KeptMark"/> holds.</summary>
    private string WithKeptMarks(string xml, Func<Field, string> marksOf) => xml.IndexOf(KeptMark, StringComparison.Ordinal) < 0 ? xml
        : KeptMarkElement.Replace(xml, kept => marksOf(_fields[int.Parse(kept.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture)]));
    private static readonly Regex KeptMarkElement = new($"<[^<>\\s]*proofErr {KeptMark}=\"(\\d+)\"/>", RegexOptions.CultureInvariant);

    /// <summary>
    /// The paragraph <paramref name="held"/> as <paramref name="edit"/> makes it from what stands for it (<see cref="Without"/>), for <see cref="Restored(IReadOnlyList{string})"/>; itself,
    /// byte for byte, when the edit changes neither the paragraph nor a field in it (a run that held two parts of a field was taken apart).
    /// </summary>
    public string Edited(string held, Func<string, string> edit)
    {
        int first = _fields.Count;
        string stands = Without(held);
        List<(string, string)> before = _fields.Skip(first).Select(field => (field.Open, field.Close)).ToList();
        string edited = edit(stands);
        return edited == stands && _fields.Skip(first).Select(field => (field.Open, field.Close)).SequenceEqual(before) ? held : edited;
    }

    private string Restored(string paragraphXml, int[] parts, int[] seen, bool[] isOne, bool[] hasText)
    {
        // the ranges in one go over the tags, each with the stands in it, then every other field in one more
        while (paragraphXml.IndexOf(Mark, StringComparison.Ordinal) >= 0)
        {
            string xml = paragraphXml;
            var taken = new Taken(xml, DocxEditXmlTags.Read(xml));
            RangesRestored(taken, 0, taken.Tags.Count, parts, seen, isOne, hasText);
            paragraphXml = taken.Whole();
            if (paragraphXml != xml) continue;                    // (one part of a range over several paragraphs may hold another)
            paragraphXml = OthersRestored(xml, taken.Tags);
            if (paragraphXml == xml) break;                       // one of them may hold the stand of a range taken out before it (a simple link to update)
        }
        return paragraphXml;
    }

    private void RangesRestored(Taken taken, int from, int to, int[] parts, int[] seen, bool[] isOne, bool[] hasText)
    {
        (string xml, List<DocxEditXmlTag> tags) = (taken.Xml, taken.Tags);
        for (int at = from; at < to; at++)
        {
            if (tags[at].LocalName != "hyperlink" || NumberOf(xml, tags[at]) is not (>= 0 and var number) || _fields[number] is not { Shape: FieldShape.Range } field) continue;
            int close = DocxEditXmlTags.CloseOf(tags, at);
            bool isGone = !field.StaysEmpty && !(isOne[number] ? hasText[number] : HasResult(tags, at, close, xml));      // its text all went
            if (!isGone) field.IsRestored = true;
            if (!isGone && isOne[number] && parts[number] > 1)
            {
                string inner = tags[at].Kind == DocxEditXmlTagKind.Empty ? "" : xml.Substring(tags[at].End, tags[close].Start - tags[at].End);
                taken.Replace(tags[at].Start, tags[close].End, PartOf(field, inner, ++seen[number] == 1, seen[number] == parts[number], tags[0].Prefix));
            }
            else
            {
                taken.Replace(tags[at].Start, tags[at].End, isGone ? "" : field.Open);
                RangesRestored(taken, at + 1, close, parts, seen, isOne, hasText);
                taken.Replace(close == at ? tags[at].End : tags[close].Start, tags[close].End, isGone ? "" : field.Close);
            }
            at = close;
        }
    }

    private string OthersRestored(string paragraphXml, List<DocxEditXmlTag> tags)
    {
        var restored = new StringBuilder();
        int copied = 0, emptied = 0, runs = -1;
        for (int at = 0; at < tags.Count; at++)
        {
            if (tags[at].LocalName is not ("r" or "hyperlink" or "proofErr") || NumberOf(paragraphXml, tags[at]) is not (>= 0 and var number)) continue;
            Field field = _fields[number];
            int close = DocxEditXmlTags.CloseOf(tags, at);
            string made = field.Open;
            if (tags[at].LocalName != "r") field.IsRestored = true;
            else if ((made = RunRestored(paragraphXml, tags, at, field, () => (runs < 0 ? runs = DocxRunEditor.RunIndexes(paragraphXml, tags).Count : runs) - emptied)).Length == 0) emptied++;
            restored.Append(paragraphXml, copied, tags[at].Start - copied).Append(made);
            copied = tags[close].End;
            at = close;
        }
        return restored.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString();
    }

    /// <summary>One paragraph's part of a field that runs over several; a simple field becomes one made of w:fldChar, as LibreOffice writes every field mark (docxattributeoutput.cxx StartField_Impl).</summary>
    private static string PartOf(Field field, string inner, bool isFirst, bool isLast, string prefix)
    {
        if (field.SimpleCode is null) return (isFirst ? field.Open : "") + inner + (isLast ? field.Close : "");
        string look = "", data = "";
        Match held = Regex.Match(inner, @"<(?<n>(?:[A-Za-z_][\w.-]*:)?fldData)\b[^>]*?(?:/>|>[^<]*</\k<n>>)", RegexOptions.CultureInvariant);
        if (held.Success) (data, inner) = (held.Value, inner.Remove(held.Index, held.Length));
        if (FirstTextProperties(inner, DocxEditXmlTags.Read(inner)) is { } properties) look = properties;
        string Run(string content) => $"<{prefix}r>{look}{content}</{prefix}r>";
        string FieldCharacterOf(string type, string attributes = "", string content = "") =>
            Run(content.Length == 0 ? $"<{prefix}fldChar {prefix}fldCharType=\"{type}\"{attributes}/>" : $"<{prefix}fldChar {prefix}fldCharType=\"{type}\"{attributes}>{content}</{prefix}fldChar>");
        if (isFirst)
        {
            DocxEditXmlTag tag = DocxEditXmlTags.Read(field.Open + field.Close)[0];
            string attributes = string.Concat(new[] { "fldLock", "dirty" }.Where(name => IsOn(field.Open, tag, name)).Select(name => $" {prefix}{name}=\"1\""));
            inner = FieldCharacterOf("begin", attributes, data) + Run($"<{prefix}instrText xml:space=\"preserve\">{DocxEditXmlText.Escape(field.SimpleCode)}</{prefix}instrText>") + FieldCharacterOf("separate") + inner;
        }
        return isLast ? inner + FieldCharacterOf("end") : inner;
    }

    /// <summary>The run that stood for a field: the field, and the text the edit put beside it in runs of its own; a half without anything goes. <paramref name="runsLeft"/>: how many runs the paragraph has yet, those that went so not counted.</summary>
    private static string RunRestored(string xml, List<DocxEditXmlTag> tags, int run, Field field, Func<int> runsLeft)
    {
        string name = tags[run].Name, properties = "";
        var made = new StringBuilder();
        var beside = new StringBuilder();
        void Beside()
        {
            if (beside.Length > 0) made.Append('<').Append(name).Append('>').Append(properties).Append(beside).Append("</").Append(name).Append('>');
            beside.Clear();
        }
        if (tags[run].Kind == DocxEditXmlTagKind.Open)
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, run))
            {
                string whole = Whole(xml, tags, child);
                if (tags[child].LocalName == "rPr") properties = whole;
                else if (tags[child].LocalName == "tab" && NumberOf(xml, tags[child]) >= 0) { Beside(); made.Append(field.Open); field.IsRestored = true; }
                else beside.Append(whole);
            }
        Beside();
        if (made.Length > 0 || runsLeft() > 1) return made.ToString();
        return $"<{name}>{properties}</{name}>";      // the paragraph's only run: one stays to type in
    }

    private static int NumberOf(string xml, DocxEditXmlTag tag) => tag.Kind == DocxEditXmlTagKind.Close ? -1 : NumberOf(xml, tag.Start);
    /// <summary>The number of the field the element opened at <paramref name="tagStart"/> stands for; -1: it is the document's own.</summary>
    private static int NumberOf(string xml, int tagStart)
    {
        int at = xml.IndexOf(Mark + "=\"", tagStart, xml.IndexOf('>', tagStart) - tagStart, StringComparison.Ordinal);
        if (at < 0) return -1;
        int from = at + Mark.Length + 2;
        return int.Parse(xml.Substring(from, xml.IndexOf('"', from) - from), System.Globalization.CultureInfo.InvariantCulture);
    }

    private static string Whole(string xml, List<DocxEditXmlTag> tags, int index) => xml.Substring(tags[index].Start, tags[DocxEditXmlTags.CloseOf(tags, index)].End - tags[index].Start);

    /// <summary><see cref="DocxNoteEditor.ReplaceRange"/> on paragraphs that may hold fields; the paragraphs as they are when it changes nothing.</summary>
    public static IReadOnlyList<string> WithRange(IReadOnlyList<string> paragraphs, int offset, int endOffset, IReadOnlyList<string> lines, DocxRangePlaces places = default, Func<string, string>? afterEnd = null) =>
        WithRange(paragraphs, offset, endOffset, lines, places, afterEnd, null);

    /// <summary><paramref name="finish"/> gets each edited paragraph while its fields still are characters.</summary>
    private static IReadOnlyList<string> WithRange(IReadOnlyList<string> paragraphs, int offset, int endOffset, IReadOnlyList<string> lines, DocxRangePlaces places, Func<string, string>? afterEnd, Func<string, string>? finish)
    {
        var fields = new DocxNoteFields();
        List<string> stands = paragraphs.Select(fields.Without).ToList();
        bool isEmptiedFromBefore = fields.KeepEmptied(stands, offset, endOffset);
        List<string> left = fields.WithoutDeleted(stands, offset, endOffset);
        if (isEmptiedFromBefore && lines.Any(line => line.Length > 0))
        {
            // the text is typed where the selection began, before the field, not over the field's text (a link's end goes on over it: DocxLinks.OutsideAt)
            left = [.. DocxNoteEditor.ReplaceRange(left, offset, endOffset, [""], places)];
            (endOffset, places) = (offset, places.AtStart);
        }
        IReadOnlyList<string> edited = fields.ReplacedBesideEnds(left, offset, endOffset, lines, places, afterEnd);
        if (edited.SequenceEqual(stands)) return paragraphs;
        return fields.Restored(finish is null ? edited : edited.Select(finish).ToList());
    }

    /// <summary>
    /// The paragraphs with a field put in place of the text from <paramref name="offset"/> of the first to <paramref name="endOffset"/> of the last: a character
    /// is typed there, so that the look, the place beside a link or a field and what a deletion takes are typing's, and the field's runs take its place.
    /// </summary>
    public static IReadOnlyList<string> WithField(IReadOnlyList<string> paragraphs, int offset, int endOffset, string code, string result, DocxRangePlaces places = default)
    {
        char stand = '\uE000';
        while (paragraphs.Any(paragraph => paragraph.IndexOf(stand) >= 0)) stand++;
        return WithRange(paragraphs, offset, endOffset, [stand.ToString()], places, null, paragraph => WithFieldAt(paragraph, stand, code, result));
    }

    /// <summary>The paragraph with the field's runs in place of the character <paramref name="stand"/>, where it holds it.</summary>
    public static string WithFieldAt(string paragraph, char stand, string code, string result)
    {
        foreach ((int start, int end, string text) in paragraph.IndexOf(stand) < 0 ? [] : DocxRunEditor.Runs(paragraph))
        {
            int at = text.IndexOf(stand);
            if (at < 0) continue;
            string before = "", run = paragraph.Substring(start, end - start), after = "";
            if (at > 0) (before, run) = DocxRunEditor.SplitRun(run, at);
            if (at + 1 < text.Length) (run, after) = DocxRunEditor.SplitRun(run, 1);
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
            int properties = tags.FindIndex(tag => tag.LocalName == "rPr" && tag.Kind == DocxEditXmlTagKind.Open);
            string look = properties < 0 ? "" : run.Substring(tags[properties].Start, tags[DocxEditXmlTags.CloseOf(tags, properties)].End - tags[properties].Start);
            return paragraph.Substring(0, start) + before + DocxFieldWriter.Complex(tags[0].Prefix, code, result, look) + after + paragraph.Substring(end);
        }
        return paragraph;
    }

    // ---- A paragraph of the body ----

    /// <summary>Whether the paragraph may hold a field to take out (one search: most hold none); not one whose fields are out already, stands in their places, which may still hold a link made of w:fldSimple.</summary>
    public static bool MayHold(string paragraphXml) => paragraphXml.IndexOf("fld", StringComparison.Ordinal) >= 0 && !AreOut(paragraphXml);

    /// <summary>
    /// The paragraph's fields are out of it already, stands in their places (which may hold a link made of w:fldSimple still). Asked where a field is taken out (<see cref="Without"/>), so no caller takes them twice: the
    /// stands have the numbers of the <see cref="DocxNoteFields"/> that took them.
    /// </summary>
    private static bool AreOut(string paragraphXml) => paragraphXml.IndexOf(Mark + "=\"", StringComparison.Ordinal) >= 0;

    /// <summary>
    /// The fields of a paragraph of the body, <paramref name="paragraphXml"/> then being what is left with their stands in it; null: it holds none that stands for
    /// something, or one end of a field that begins or ends in another paragraph (which the paragraph's editors refuse: nothing in it is taken out).
    /// </summary>
    public static DocxNoteFields? TakenFrom(ref string paragraphXml)
    {
        if (!MayHold(paragraphXml)) return null;
        var fields = new DocxNoteFields();
        string stands = fields.Without(paragraphXml);
        if (fields._fields.Count == 0 || fields._fields.Any(field => field.Shape is FieldShape.Begin or FieldShape.End) || HoldsFieldMark(stands)) return null;
        paragraphXml = stands;
        return fields;
    }

    /// <summary>Whether one of them, not a link, is a range of text.</summary>
    public bool HasRanges => _fields.Any(one => one is { Shape: FieldShape.Range, IsLink: false });

    /// <summary>Whether a run of the paragraph still holds a field's mark: of one that is not whole here.</summary>
    private static bool HoldsFieldMark(string xml)
    {
        if (xml.IndexOf("fldChar", StringComparison.Ordinal) < 0) return false;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        bool Holds(int parent) => DocxEditXmlTags.ChildrenOf(tags, parent).Any(child => tags[child].Kind == DocxEditXmlTagKind.Open
            && (tags[child].LocalName == "r" ? DocxEditXmlTags.ChildrenOf(tags, child).Any(content => tags[content].LocalName == "fldChar") : DocxLinks.IsLinkElement(xml, tags, child) && Holds(child)));
        return Holds(0);
    }

    /// <summary>
    /// Before <paramref name="changes"/> (ascending, not overlapping) are made in <paramref name="stands"/> from <see cref="TakenFrom"/>: the ranges that stay, empty, when their text goes, as
    /// <see cref="KeepEmptied"/> tells of one deletion - all but those a change runs past on both sides. The new text goes to the first character replaced, on its side of the field's end
    /// (LibreOffice DocumentContentOperationsManager.cxx ReplaceRange: the parts after a field mark are deleted, the text replaces the first part).
    /// </summary>
    public void KeepEmptiedBy(string stands, IReadOnlyList<(int From, int To, string Text)> changes)
    {
        if (!HasRanges) return;
        int next = 0;
        foreach (DocxLinks.Link link in DocxLinks.Of(stands, DocxRunEditor.Runs(stands)))      // by their begin, an outer one before those in it
        {
            while (next < changes.Count && changes[next].From < link.TextStart) next++;
            if (NumberOf(stands, link.Start) is >= 0 and var number && _fields[number] is { Shape: FieldShape.Range, IsLink: false } field)
                field.StaysEmpty = next == 0 || changes[next - 1].To <= link.TextEnd;
        }
    }

    /// <summary>What <paramref name="edit"/> makes of the paragraph's stands, with the fields back; <paramref name="held"/> itself when it changes nothing.</summary>
    public string Edited(string held, string stands, Func<string, string> edit) => edit(stands) is var edited && edited == stands ? held : Restored([edited])[0];

    /// <summary>
    /// The text from <paramref name="offset"/> of the first paragraph to <paramref name="endOffset"/> of the last replaced by <paramref name="replace"/>, by the same rules as a
    /// note's (<see cref="WithRange"/>); null: no paragraph holds a field. Refused: a field but a link that would run over two paragraphs, which the body's paragraphs do not have edited yet.
    /// </summary>
    /// <param name="runsIn">The range comes from before the first paragraph.</param>
    /// <param name="runsOut">The range goes on past the last one.</param>
    public static List<string>? Replaced(IReadOnlyList<string> paragraphs, int offset, int endOffset, IReadOnlyList<string> lines, bool runsIn, bool runsOut,
        Func<IReadOnlyList<string>, int, int, IReadOnlyList<string>, List<string>> replace)
    {
        if (!paragraphs.Any(MayHold)) return null;
        var fields = new DocxNoteFields();
        List<string> stands = [.. paragraphs];
        for (int i = 0; i < stands.Count; i++)
        {
            int before = fields._fields.Count;
            string stand = MayHold(stands[i]) ? fields.Without(stands[i]) : stands[i];
            if (fields._fields.Skip(before).Any(field => field.Shape is FieldShape.Begin or FieldShape.End) || (fields._fields.Count > before && HoldsFieldMark(stand)))
                throw new DocxEditRefusedException("A field that begins or ends in another paragraph is not edited yet.", DocxEditRefusal.Field);
            stands[i] = stand;
        }
        if (fields._fields.Count == 0) return null;
        bool isEmptiedFromBefore = fields.KeepEmptied(stands, runsIn ? -1 : offset, runsOut ? int.MaxValue : endOffset);
        List<string> left = stands;
        if (isEmptiedFromBefore && lines.Any(line => line.Length > 0)) (left, endOffset) = (replace(left, offset, endOffset, [""]), offset);
        List<string> edited = replace(left, offset, endOffset, lines);
        if (edited.SequenceEqual(stands)) return [.. paragraphs];
        if (edited.Count > 1)
            for (int number = 0; number < fields._fields.Count; number++)
                if (fields._fields[number] is { Shape: FieldShape.Range, IsLink: false } && edited.Count(xml => xml.IndexOf($"hyperlink {Mark}=\"{number}\"", StringComparison.Ordinal) >= 0) > 1)
                    throw new DocxEditRefusedException("A field is not made to run over two paragraphs yet.", DocxEditRefusal.Field);
        return fields.Restored(edited);
    }

    /// <summary>The text of stands from <see cref="TakenFrom"/>: <see cref="FieldCharacter"/> for a field that is one character.</summary>
    public static string TextOfStands(string stands, bool keepsCodes = false) => string.Concat(DocxRunEditor.Runs(stands, keepsCodes).Select(run => TextOfRun(stands, run)));

    private static string TextOfRun(string stands, (int start, int end, string text) run) => run.text == "\t" && NumberOf(stands, run.start) >= 0 ? FieldCharacter.ToString() : run.text;

    /// <summary>The places of the fields that are one character in the text of stands, ascending.</summary>
    public static List<int> PlacesIn(string stands)
    {
        var places = new List<int>();
        int position = 0;
        foreach ((int start, int end, string text) run in DocxRunEditor.Runs(stands))
        {
            if (run.text.Length == 1 && NumberOf(stands, run.start) >= 0) places.Add(position);
            position += run.text.Length;
        }
        return places;
    }

    /// <summary>The elements put around a field that is one character, in the XML a block is drawn from (never in a document): the renderer puts <see cref="DrawnClass"/> there, <see cref="DrawnRangeClass"/> for a range.</summary>
    public const string DrawnStart = "fdvFieldStart", DrawnRangeStart = "fdvRangeStart", DrawnEnd = "fdvFieldEnd";

    /// <summary>
    /// A block of the body as it is drawn: the fields that are one character of its text, in a paragraph or a cell's, between <see cref="DrawnStart"/> and <see cref="DrawnEnd"/>,
    /// so that the page counts each as the edits do, whatever it shows; and what has a place of its own but no length marked (<see cref="DocxRangeContent.ForDrawing"/>). The string itself when there is none.
    /// </summary>
    public static string ForDrawing(string blockXml, bool isTable) => MayHold(blockXml) || DocxRangeContent.MayHoldItems(blockXml) ? WithParagraphs(blockXml, isTable, ParagraphForDrawing) : blockXml;

    /// <summary>Each paragraph of the block an edit can be in as <paramref name="made"/> makes it (itself: nothing to make); the string itself when none is another.</summary>
    private static string WithParagraphs(string blockXml, bool isTable, Func<string, string> made)
    {
        if (!isTable) return made(blockXml);
        DocxTableText table;
        try { table = DocxTableText.Read(blockXml); }
        catch (DocxEditRefusedException) { return blockXml; }      // not edited
        var whole = new StringBuilder();
        int copied = 0;
        foreach (DocxTableText.Paragraph paragraph in table.Paragraphs)
        {
            string held = table.XmlOf(paragraph), now = made(held);
            if (ReferenceEquals(held, now)) continue;
            whole.Append(blockXml, copied, paragraph.Start - copied).Append(now);
            copied = paragraph.End;
        }
        return copied == 0 ? blockXml : whole.Append(blockXml, copied, blockXml.Length - copied).ToString();
    }

    /// <summary>
    /// The block with the text in <paramref name="shownTexts"/> as the saved result of each field that is one character, for a copy: one for each field <see cref="ForDrawing"/> marks, in the
    /// same order, null where the saved one is to stay. Another count (a block that could not be drawn): the block as it is.
    /// </summary>
    public static string WithShown(string blockXml, bool isTable, Func<IReadOnlyList<string?>> shownTexts)
    {
        IReadOnlyList<string?>? texts = null;
        int next = 0;
        string made = !MayHold(blockXml) ? blockXml : WithParagraphs(blockXml, isTable, paragraphXml =>
        {
            string stands = paragraphXml;
            if (TakenFrom(ref stands) is not { } fields || !fields._fields.Any(field => field.Shape == FieldShape.Character)) return paragraphXml;
            texts ??= shownTexts();
            string prefix = DocxEditXmlTags.Read(stands)[0].Prefix;
            foreach (int number in fields.CharactersIn(stands))
            {
                if (next++ is var at && (at >= texts.Count || texts[at] is not { } text)) continue;
                List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(fields._fields[number].Open);
                fields._fields[number].Open = $"<{prefix}fldSimple {prefix}instr=\"SEQ\"><{prefix}r>{FirstTextProperties(fields._fields[number].Open, tags)}<{prefix}t xml:space=\"preserve\">{DocxEditXmlText.Escape(text)}</{prefix}t></{prefix}r></{prefix}fldSimple>";
            }
            return fields.Restored([stands])[0];
        });
        return texts is null || next != texts.Count ? blockXml : made;
    }

    /// <summary>The numbers of the fields that are one character, in the order of the text.</summary>
    private IEnumerable<int> CharactersIn(string stands) =>
        DocxEditXmlTags.Read(stands).Where(tag => tag.LocalName == "tab" && NumberOf(stands, tag) >= 0).Select(tag => NumberOf(stands, tag));

    private static string ParagraphForDrawing(string paragraphXml)
    {
        string stands = paragraphXml;
        DocxNoteFields? fields = TakenFrom(ref stands);
        string marked = DocxRangeContent.ForDrawing(stands);
        if (fields?._fields.Any(IsDrawnApart) != true)
            return ReferenceEquals(marked, stands) ? paragraphXml : fields is null ? marked : fields.Restored([marked])[0];
        string prefix = DocxEditXmlTags.Read(stands)[0].Prefix;
        foreach (Field field in fields._fields)
            if (field.Shape == FieldShape.Character) field.Open = $"<{prefix}{DrawnStart}/>{field.Open}<{prefix}{DrawnEnd}/>";
            else if (IsDrawnApart(field)) (field.Open, field.Close) = ($"<{prefix}{DrawnRangeStart}/>{field.Open}", $"{field.Close}<{prefix}{DrawnEnd}/>");
        return fields.Restored([marked])[0];
    }

    private static bool IsDrawnApart(Field field) => field.Shape == FieldShape.Character || field is { Shape: FieldShape.Range, IsLink: false };

    /// <summary>
    /// The paragraph without the field, a range of text and no link, that ends (<paramref name="backward"/>) or begins at <paramref name="offset"/>, its text left: Backspace right after a field mark, Delete right
    /// before one, nothing selected (LibreOffice delete.cxx SwWrtShell::DelLeft, DelRight: the character there is the field mark's own, docbm.cxx MarkManager::deleteFieldmarkAt). Of
    /// several the outermost, whose mark is next to the caret. Itself: there is none.
    /// </summary>
    public static string WithoutFieldBeside(string paragraphXml, int offset, bool backward)
    {
        string stands = paragraphXml;
        if (TakenFrom(ref stands) is not { HasRanges: true } fields) return paragraphXml;
        foreach (DocxLinks.Link link in DocxLinks.Of(stands, DocxRunEditor.Runs(stands)))
        {
            if (link.TextStart == link.TextEnd || (backward ? link.TextEnd : link.TextStart) != offset || NumberOf(stands, link.Start) is not (>= 0 and var number)) continue;
            if (fields._fields[number] is not { Shape: FieldShape.Range, IsLink: false } field) continue;
            (field.Open, field.Close, field.StaysEmpty) = (field.Kept, "", false);
            return fields.Restored([stands])[0];
        }
        return paragraphXml;
    }

    /// <summary>What a field that is one character shows by its saved result: plain text, no code.</summary>
    private string ResultOf(int number)
    {
        Field field = _fields[number];
        string xml = $"<w:p>{field.Open}</w:p>";
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        var text = new StringBuilder();
        var open = new Stack<bool>();      // whether each open field is past its separator
        for (int i = 1; i < tags.Count; i++)
        {
            if (tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            string? type = tags[i].LocalName == "fldChar" ? AttributeOf(xml, tags[i], "fldCharType") : null;
            if (type == "begin") open.Push(false);
            else if (type == "separate" && open.Count > 0) { open.Pop(); open.Push(true); }
            else if (type == "end" && open.Count > 0) open.Pop();
            else if (tags[i].LocalName is "rPr" or "fldData" or "ffData" or "Fallback") i = DocxEditXmlTags.CloseOf(tags, i);
            else if (open.All(isPast => isPast))
                switch (tags[i].LocalName)
                {
                    case "t" when tags[i].Kind == DocxEditXmlTagKind.Open: text.Append(DocxEditXmlText.Unescape(xml.Substring(tags[i].End, tags[DocxEditXmlTags.CloseOf(tags, i)].Start - tags[i].End))); break;
                    case "tab": text.Append('\t'); break;
                    case "br" or "cr": text.Append('\n'); break;
                }
        }
        return text.ToString();
    }

    /// <summary>
    /// The paragraph (from <see cref="TakenFrom"/>) with each field that is one character as a run of its saved result, for a copy of [<paramref name="from"/>, <paramref name="to"/>)
    /// of its text, which is then [From, To) of what is made (<see cref="WithShown"/> puts the text the page shows there first).
    /// </summary>
    public (string Xml, int From, int To) WithResults(string stands, int from, int to)
    {
        int position = 0, madeFrom = from, copied = 0;
        int madeTo = to;
        var made = new StringBuilder();
        foreach ((int start, int end, string text) in DocxRunEditor.Runs(stands))
        {
            if (text.Length == 1 && NumberOf(stands, start) is >= 0 and var number)
            {
                string result = ResultOf(number), run = stands.Substring(start, end - start);
                List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
                made.Append(stands, copied, start - copied).Append($"<{tags[0].Name}>{PropertiesOf(run, tags, 0)}<{tags[0].Prefix}t xml:space=\"preserve\">{DocxEditXmlText.Escape(result.Replace('\t', ' ').Replace('\n', ' '))}</{tags[0].Prefix}t></{tags[0].Name}>");
                copied = end;
                int grows = result.Length - 1;
                if (position < from) madeFrom += grows;
                if (position < to && to != int.MaxValue) madeTo += grows;
            }
            position += text.Length;
        }
        return (made.Append(stands, copied, stands.Length - copied).ToString(), madeFrom, madeTo);
    }

    /// <summary>Marks the ranges of <paramref name="paragraphs"/> (from <see cref="Without"/>) that stay, empty, when a deletion takes all their text: not a link, nor one the deletion runs past on both sides. True: the deletion takes all the text of one, from a place before it.</summary>
    private bool KeepEmptied(IReadOnlyList<string> paragraphs, int offset, int endOffset)
    {
        bool isEmptiedFromBefore = false;
        if (!_fields.Any(field => field.Shape == FieldShape.Range && !field.IsLink)) return false;
        for (int i = 0; i < paragraphs.Count; i++)
            foreach (DocxLinks.Link link in DocxLinks.Of(paragraphs[i], DocxRunEditor.Runs(paragraphs[i])))
                if (NumberOf(paragraphs[i], link.Start) is >= 0 and var number && _fields[number] is { Shape: FieldShape.Range, IsLink: false } field)
                {
                    bool isFromBefore = i > 0 || link.TextStart > offset;
                    field.StaysEmpty = !(isFromBefore && (i < paragraphs.Count - 1 || link.TextEnd < endOffset));
                    isEmptiedFromBefore |= field.StaysEmpty && isFromBefore && link.TextEnd == endOffset && link.TextEnd > link.TextStart;
                }
        return isEmptiedFromBefore;
    }

    // ---- Fields that run over several paragraphs ----

    /// <summary>
    /// <paramref name="paragraphs"/> (from <see cref="Without"/>) as a deletion from <paramref name="offset"/> of the first to <paramref name="endOffset"/> of the last
    /// finds them: a field both ends of which are inside it goes with it; an end alone stays (<see cref="DocxNoteFields"/>).
    /// </summary>
    public List<string> WithoutDeleted(IReadOnlyList<string> paragraphs, int offset, int endOffset)
    {
        List<string> left = [.. paragraphs];
        if (!_fields.Any(field => field.Shape == FieldShape.Begin) || !_fields.Any(field => field.Shape == FieldShape.End)) return left;
        var begun = new Stack<(int Number, bool IsInside, bool IsTextInside)>();
        var gone = new List<int>();
        for (int i = 0; i < paragraphs.Count; i++)
        {
            List<(int start, int end, string text)>? runs = null;
            foreach (DocxEditXmlTag tag in DocxEditXmlTags.Read(paragraphs[i]))
            {
                if (tag.LocalName != "proofErr" || NumberOf(paragraphs[i], tag) is not (>= 0 and var number)) continue;
                int at = (runs ??= DocxRunEditor.Runs(paragraphs[i])).Where(run => run.end <= tag.Start).Sum(run => run.text.Length);
                // a link goes with its text; any other field only with a deletion past both its ends (KeepEmptied)
                bool isInside = (i > 0 || at > offset) && (i < paragraphs.Count - 1 || at < endOffset);
                bool isTextInside = (i > 0 || at >= offset) && (i < paragraphs.Count - 1 || at <= endOffset);
                if (_fields[number].Shape == FieldShape.Begin) begun.Push((number, isInside, isTextInside));
                else if (begun.Count > 0 && begun.Pop() is var begin && ((begin.IsInside && isInside) || (_fields[begin.Number].IsLink && begin.IsTextInside && isTextInside))) gone.AddRange([begin.Number, number]);
            }
        }
        foreach (int number in gone)
            for (int i = 0; i < left.Count; i++) left[i] = left[i].Replace(EndStand(DocxEditXmlTags.Read(left[i])[0].Prefix, number), "");
        return left;
    }

    /// <summary>
    /// <see cref="DocxNoteEditor.ReplaceRange"/>, the text put in where one end of a field that runs over several paragraphs stands outside that field, as at the edge of one in a
    /// single paragraph (<see cref="DocxLinks.OutsideAt"/>, which does not see such an end: it is a mark between runs, and the text would go on in the run before it).
    /// </summary>
    private IReadOnlyList<string> ReplacedBesideEnds(List<string> paragraphs, int offset, int endOffset, IReadOnlyList<string> lines, DocxRangePlaces places, Func<string, string>? afterEnd)
    {
        if ((lines.Count == 1 && lines[0].Length == 0) || PlaceBesideEnds(paragraphs[0], offset) is not (>= 0 and var place, var look))
            return DocxNoteEditor.ReplaceRange(paragraphs, offset, endOffset, lines, places, afterEnd);
        if (places != default && DocxRangeContent.PlacesAt(paragraphs[0], offset).Count > 0) throw new DocxEditRefusedException("Text is not put beside a picture at the end of a field that runs over several paragraphs.", DocxEditRefusal.Field);
        List<string> marked = [paragraphs[0].Insert(place, DocxPlaceMarks.Run(DocxEditXmlTags.Read(paragraphs[0])[0].Prefix, look, 2)), .. paragraphs.Skip(1)];
        int end = paragraphs.Count == 1 ? endOffset + 2 : endOffset;
        if (paragraphs.Count > 1 || endOffset > offset) marked = [.. DocxNoteEditor.ReplaceRange(marked, offset + 2, end, [""], new(places.Start, places.End))];
        return DocxPlaceMarks.Removed([.. DocxNoteEditor.ReplaceRange(marked, offset + 1, offset + 1, lines, afterEnd: afterEnd)], offset, lines[lines.Count - 1].Length);
    }

    /// <summary>
    /// Where in the XML text at <paramref name="offset"/> is outside the fields that end or begin there and run over several paragraphs: after the last end, else before the
    /// first begin (a field that ends in a paragraph it does not begin in ends before one that goes on from it begins), and outside a link that ends or begins there too; with the look it takes. -1: none stands there.
    /// </summary>
    private (int Place, string? Look) PlaceBesideEnds(string xml, int offset)
    {
        if (!_fields.Any(field => field.Shape is FieldShape.Begin or FieldShape.End)) return (-1, null);
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        int place = -1;
        bool isEnd = false;
        foreach (DocxEditXmlTag tag in DocxEditXmlTags.Read(xml))
        {
            if (tag.LocalName != "proofErr" || NumberOf(xml, tag) is not (>= 0 and var number) || runs.Where(run => run.end <= tag.Start).Sum(run => run.text.Length) != offset) continue;
            if (_fields[number].Shape == FieldShape.End) (place, isEnd) = (tag.End, true);
            else if (_fields[number].Shape == FieldShape.Begin && place < 0) place = tag.Start;
        }
        if (place < 0) return (-1, null);
        foreach (DocxLinks.Link link in DocxLinks.Of(xml, runs))      // an outer one before those in it
            if (link.Start < place && place < link.End && (isEnd ? link.TextEnd : link.TextStart) == offset) { place = isEnd ? link.End : link.Start; break; }
        int beside = runs.FindLastIndex(run => run.end <= place && run.text.Length > 0);
        if (beside < 0) beside = runs.FindIndex(run => run.start >= place && run.text.Length > 0);
        return (place, beside < 0 ? null : DocxLinks.PropertiesOutside(DocxParagraphEditor.RunPropertiesOf(xml.Substring(runs[beside].start, runs[beside].end - runs[beside].start))));
    }

    /// <summary>Refuses an edit of paragraphs <paramref name="first"/> to <paramref name="last"/> when one of them is in <see cref="NotEditedIn"/>.</summary>
    public static void RefuseNotEdited(string noteXml, int first, int last)
    {
        if (NotEditedIn(noteXml, DocxNoteEditor.ParagraphSpans(noteXml)).Any(paragraph => paragraph >= first && paragraph <= last))
            throw new DocxEditRefusedException("A field that begins in a paragraph before ends here.", DocxEditRefusal.Field);
    }

    /// <summary>
    /// The paragraphs of a note not edited for a field that runs over several: where one ends that is not a range of text (its text is LibreOffice's one
    /// character, or drawn from its code), whose code runs on from the paragraph before, or that begins nowhere. The paragraph such a field begins in is refused by its own XML.
    /// </summary>
    public static HashSet<int> NotEditedIn(string noteXml, List<(int start, int end)> paragraphs)
    {
        var refused = new HashSet<int>();
        if (noteXml.IndexOf("fldChar", StringComparison.Ordinal) < 0) return refused;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(noteXml);
        var open = new Stack<OpenField>();
        for (int i = 0, paragraph = 0; i < tags.Count; i++)
        {
            DocxEditXmlTag tag = tags[i];
            if (tag.Kind == DocxEditXmlTagKind.Close || tag.LocalName is not ("fldChar" or "instrText")) continue;
            while (paragraph < paragraphs.Count && paragraphs[paragraph].end <= tag.Start) paragraph++;
            if (tag.LocalName == "instrText")
            {
                if (open.Count > 0 && !open.Peek().IsSeparated && tag.Kind == DocxEditXmlTagKind.Open)
                    open.Peek().Code.Append(DocxEditXmlText.Unescape(noteXml.Substring(tag.End, tags[DocxEditXmlTags.CloseOf(tags, i)].Start - tag.End)));
                continue;
            }
            switch (AttributeOf(noteXml, tag, "fldCharType"))
            {
                case "begin":
                    if (open.Count > 0 && !open.Peek().IsSeparated) open.Peek().HasFieldInCode = true;
                    open.Push(new OpenField { Paragraph = paragraph, IsDirty = IsOn(noteXml, tag, "dirty"), IsLocked = IsOn(noteXml, tag, "fldLock") });
                    break;
                case "separate" when open.Count > 0:
                    open.Peek().IsSeparated = true;
                    open.Peek().IsCodeWhole = open.Peek().Paragraph == paragraph;
                    break;
                case "end":
                    if (open.Count == 0) { refused.Add(paragraph); break; }
                    OpenField field = open.Pop();
                    if (field.Paragraph != paragraph && !(field.IsCodeWhole && ShapeOf(field.Code.ToString(), field.HasFieldInCode, true, field.IsDirty, field.IsLocked) == FieldShape.Range)) refused.Add(paragraph);
                    break;
            }
        }
        return refused;
    }

    private sealed class OpenField
    {
        public int Paragraph;
        public bool IsDirty, IsLocked, IsSeparated, IsCodeWhole, HasFieldInCode;
        public readonly StringBuilder Code = new();
    }

    // ---- Finding the fields ----

    private readonly record struct Place(int Run, int Content);

    /// <summary>The fields among the runs and links from tags[<paramref name="from"/>] to tags[<paramref name="to"/>], one level of the paragraph, taken out, those in a range's text and in a link too.</summary>
    private void TakeOut(Taken taken, int from, int to)
    {
        (string xml, List<DocxEditXmlTag> tags) = (taken.Xml, taken.Tags);
        string prefix = tags[0].Prefix;
        int depth = 0;
        Place begin = default, separate = default;
        bool isSeparated = false, hasFieldInCode = false;
        var code = new StringBuilder();
        for (int child = from; child < to; child = DocxEditXmlTags.CloseOf(tags, child) + 1)
        {
            if (depth == 0 && NumberOf(xml, tags[child]) < 0 && tags[child].LocalName == "fldSimple" && tags[child].Prefix == prefix && !DocxLinks.IsLinkElement(xml, tags, child))
            {
                TakeSimple(taken, child);
                continue;
            }
            if (depth == 0 && DocxLinks.IsLinkElement(xml, tags, child))
            {
                TakeInLink(taken, child);
                continue;
            }
            if (tags[child].LocalName != "r" || tags[child].Prefix != prefix || tags[child].Kind != DocxEditXmlTagKind.Open || NumberOf(xml, tags[child]) >= 0) continue;
            foreach (int content in DocxEditXmlTags.ChildrenOf(tags, child))
            {
                if (tags[content].LocalName == "instrText" && depth == 1 && !isSeparated && tags[content].Kind == DocxEditXmlTagKind.Open)
                    code.Append(DocxEditXmlText.Unescape(xml.Substring(tags[content].End, tags[DocxEditXmlTags.CloseOf(tags, content)].Start - tags[content].End)));
                if (tags[content].LocalName != "fldChar") continue;
                switch (AttributeOf(xml, tags[content], "fldCharType"))
                {
                    case "begin":
                        if (depth++ == 0)
                        {
                            (begin, isSeparated, hasFieldInCode) = (new Place(child, content), false, false);
                            code.Clear();
                        }
                        else if (depth == 2 && !isSeparated) hasFieldInCode = true;
                        break;
                    case "separate":
                        if (depth == 0) return;                          // of a field begun before this paragraph, or among other runs
                        if (depth == 1) (separate, isSeparated) = (new Place(child, content), true);
                        break;
                    case "end":
                        if (depth == 0) TakeEnd(taken, new Place(child, content));
                        else if (--depth == 0) TakeComplex(taken, begin, isSeparated ? separate : null, new Place(child, content), code.ToString(), hasFieldInCode);
                        break;
                }
            }
        }
        // the outermost field that goes on into the next paragraph, then those in its text
        if (depth > 0 && isSeparated && TakeBegin(taken, begin, separate, code.ToString(), hasFieldInCode)) TakeOut(taken, DocxEditXmlTags.CloseOf(tags, separate.Run) + 1, to);
    }

    /// <summary>The fields in a link; a simple link around a field that is a range is taken out too: over two paragraphs it is one field, as a link made of w:fldChar.</summary>
    private void TakeInLink(Taken taken, int link)
    {
        (string xml, List<DocxEditXmlTag> tags) = (taken.Xml, taken.Tags);
        int close = DocxEditXmlTags.CloseOf(tags, link), before = _fields.Count;
        taken.Replace(tags[link].Start, tags[link].Start, "");
        int start = taken.Made.Length;
        bool hadRunsApart = taken.HasRunsApart;
        taken.HasRunsApart = false;
        TakeOut(taken, link + 1, close);
        bool isWhole = !taken.HasRunsApart;      // else its other fields are taken out first
        taken.HasRunsApart |= hadRunsApart;
        if (!isWhole || tags[link].LocalName != "fldSimple" || !(_fields.Skip(before).Any(field => field.Shape == FieldShape.Range)
            || Enumerable.Range(link, close - link).Any(i => tags[i].LocalName == "hyperlink" && NumberOf(xml, tags[i]) is >= 0 and var number && _fields[number].Shape == FieldShape.Range))) return;
        taken.Replace(tags[close].End, tags[close].End, "");
        string whole = taken.Made.ToString(start, taken.Made.Length - start);
        taken.Made.Length = start;
        List<DocxEditXmlTag> own = DocxEditXmlTags.Read(whole);
        (Field field, string? look) = SimpleOf(whole, own, 0);
        int number = Add(field);
        string inner = whole.Substring(own[0].End, own[own.Count - 1].Start - own[0].End);
        taken.Made.Append(StartOf(field, number, tags[0].Prefix, look)).Append(field.Shape == FieldShape.Range ? inner : "").Append(EndOf(field, number, tags[0].Prefix));
    }

    /// <returns>Whether it stands for the field's begin now.</returns>
    private bool TakeBegin(Taken taken, Place begin, Place separate, string code, bool hasFieldInCode)
    {
        (string xml, List<DocxEditXmlTag> tags) = (taken.Xml, taken.Tags);
        if (ShapeOf(code, hasFieldInCode, true, IsOn(xml, tags[begin.Content], "dirty"), IsOn(xml, tags[begin.Content], "fldLock")) != FieldShape.Range) return false;
        if (TakeApart(taken, [.. IsFirst(tags, begin) ? [] : new[] { begin.Run }, .. IsLast(tags, separate) ? [] : new[] { separate.Run }])) return false;
        int start = tags[begin.Run].Start, stop = tags[DocxEditXmlTags.CloseOf(tags, separate.Run)].End;
        TakeWhole(taken, start, stop, new Field { Shape = FieldShape.Begin, IsLink = IsHyperlink(code), Open = xml.Substring(start, stop - start) }, null);
        return true;
    }

    private void TakeEnd(Taken taken, Place end)
    {
        (string xml, List<DocxEditXmlTag> tags) = (taken.Xml, taken.Tags);
        if (TakeApart(taken, IsFirst(tags, end) && IsLast(tags, end) ? [] : [end.Run])) return;
        int start = tags[end.Run].Start, stop = tags[DocxEditXmlTags.CloseOf(tags, end.Run)].End;
        TakeWhole(taken, start, stop, new Field { Shape = FieldShape.End, Open = xml.Substring(start, stop - start) }, null);
    }

    private void TakeSimple(Taken taken, int element)
    {
        List<DocxEditXmlTag> tags = taken.Tags;
        int close = DocxEditXmlTags.CloseOf(tags, element);
        (Field field, string? look) = SimpleOf(taken.Xml, tags, element);
        if (field.Shape == FieldShape.Range) TakeRange(taken, tags[element].Start, tags[element].End, tags[close].Start, tags[close].End, field, element + 1, close);
        else TakeWhole(taken, tags[element].Start, tags[close].End, field, look);
    }

    /// <summary>The field of a w:fldSimple, and the look of its first text.</summary>
    private static (Field Field, string? Look) SimpleOf(string xml, List<DocxEditXmlTag> tags, int element)
    {
        int close = DocxEditXmlTags.CloseOf(tags, element);
        string code = DocxEditXmlText.Unescape(AttributeOf(xml, tags[element], "instr") ?? "");
        var field = new Field { Shape = ShapeOf(code, false, HasResult(tags, element, close, xml), IsOn(xml, tags[element], "dirty"), IsOn(xml, tags[element], "fldLock")), IsLink = IsHyperlink(code), SimpleCode = code };
        if (field.Shape == FieldShape.Range) (field.Open, field.Close) = (xml.Substring(tags[element].Start, tags[element].End - tags[element].Start), xml.Substring(tags[close].Start, tags[close].End - tags[close].Start));
        else field.Open = Whole(xml, tags, element);
        return (field, FirstTextProperties(xml, tags, element, close));
    }

    private void TakeComplex(Taken taken, Place begin, Place? separate, Place end, string code, bool hasFieldInCode)
    {
        (string xml, List<DocxEditXmlTag> tags) = (taken.Xml, taken.Tags);
        bool hasResult = separate is { } from && HasResult(tags, from.Content, end.Content, xml);
        var field = new Field { Shape = ShapeOf(code, hasFieldInCode, hasResult, IsOn(xml, tags[begin.Content], "dirty"), IsOn(xml, tags[begin.Content], "fldLock")), IsLink = IsHyperlink(code) };
        // the field's ends share a run with other content: those runs are taken apart first, one content each
        var shared = new List<int>();
        if (!IsFirst(tags, begin)) shared.Add(begin.Run);
        if (field.Shape == FieldShape.Range && !IsLast(tags, separate!.Value)) shared.Add(separate.Value.Run);
        if (!IsLast(tags, end) || (field.Shape == FieldShape.Range && !IsFirst(tags, end))) shared.Add(end.Run);
        if (TakeApart(taken, shared)) return;
        int start = tags[begin.Run].Start, stop = tags[DocxEditXmlTags.CloseOf(tags, end.Run)].End;
        if (field.Shape != FieldShape.Range)
        {
            field.Open = xml.Substring(start, stop - start);
            TakeWhole(taken, start, stop, field, (separate is { } after ? FirstTextProperties(xml, tags, after.Run, end.Run) : null) ?? PropertiesOf(xml, tags, begin.Run));
            return;
        }
        int text = DocxEditXmlTags.CloseOf(tags, separate!.Value.Run), textStart = tags[text].End, textEnd = tags[end.Run].Start;
        (field.Open, field.Close) = (xml.Substring(start, textStart - start), xml.Substring(textEnd, stop - textEnd));
        TakeRange(taken, start, textStart, textEnd, stop, field, text + 1, end.Run);
    }

    /// <summary>What stands for a field in the place of [<paramref name="start"/>, <paramref name="end"/>), all of it.</summary>
    private void TakeWhole(Taken taken, int start, int end, Field field, string? look)
    {
        int number = Add(field);
        taken.Replace(start, end, StartOf(field, number, taken.Tags[0].Prefix, look) + EndOf(field, number, taken.Tags[0].Prefix));
    }

    /// <summary>What stands for a range around its text, [<paramref name="textStart"/>, <paramref name="textEnd"/>), and for the fields in that: from tags[<paramref name="from"/>] to tags[<paramref name="to"/>].</summary>
    private void TakeRange(Taken taken, int start, int textStart, int textEnd, int end, Field field, int from, int to)
    {
        int number = Add(field);
        taken.Replace(start, textStart, StartOf(field, number, taken.Tags[0].Prefix, null));
        TakeOut(taken, from, to);
        taken.Replace(textEnd, end, EndOf(field, number, taken.Tags[0].Prefix));
    }

    private int Add(Field field)
    {
        field.Kept = MarksIn(WithKeptMarks(field.Open + field.Close, inner => inner.Kept));      // a field in it goes with it: that one's marks too
        _fields.Add(field);
        return _fields.Count - 1;
    }

    /// <summary>What stands for a field, up to its text.</summary>
    private static string StartOf(Field field, int number, string prefix, string? look) => field.Shape switch
    {
        FieldShape.Character => $"<{prefix}r {Mark}=\"{number}\">{look}<{prefix}tab {Mark}=\"{number}\"/></{prefix}r>",
        FieldShape.Range => $"<{prefix}hyperlink {Mark}=\"{number}\">",
        FieldShape.Hidden => HiddenStand(prefix, number),
        _ => EndStand(prefix, number),
    };

    /// <summary>The same after its text, with the place of the marks it leaves.</summary>
    private static string EndOf(Field field, int number, string prefix) => (field.Shape == FieldShape.Range ? $"</{prefix}hyperlink>" : "")
        + (field.Kept.Length > 0 || (field.Shape == FieldShape.Range && !field.IsLink) ? $"<{prefix}proofErr {KeptMark}=\"{number}\"/>" : "");

    private static readonly Regex MarkElement = new(@"<(?:[A-Za-z_][\w.-]*:)?(?:bookmark|commentRange|perm)(?:Start|End)\b[^<>]*/>", RegexOptions.CultureInvariant);
    private static readonly Regex BookmarkMark = new(@"^<(?:[A-Za-z_][\w.-]*:)?bookmark(?:Start|End)\b[^<>]*?\s(?:[A-Za-z_][\w.-]*:)?id\s*=\s*[""'](?<id>[^""']*)[""']", RegexOptions.CultureInvariant);

    /// <summary>The marks in a field that stay when it goes: not those of a bookmark both ends of which are in it, which goes with its text.</summary>
    private static string MarksIn(string fieldXml)
    {
        if (fieldXml.IndexOf("Start", StringComparison.Ordinal) < 0 && fieldXml.IndexOf("End", StringComparison.Ordinal) < 0) return "";
        List<string> marks = MarkElement.Matches(fieldXml).Cast<Match>().Select(mark => mark.Value).ToList();
        string? BookmarkOf(string mark) => BookmarkMark.Match(mark) is { Success: true } bookmark ? bookmark.Groups["id"].Value : null;
        HashSet<string> whole = [.. marks.Select(BookmarkOf).OfType<string>().GroupBy(id => id).Where(ends => ends.Count() > 1).Select(ends => ends.Key)];
        return string.Concat(marks.Where(mark => BookmarkOf(mark) is not { } id || !whole.Contains(id)));
    }

    private static string HiddenStand(string prefix, int number) => $"<{prefix}hyperlink {Mark}=\"{number}\"><{prefix}r><{prefix}instrText/></{prefix}r></{prefix}hyperlink>";

    /// <summary>One end of a field that runs over several paragraphs: a mark between runs, which edits leave where it is.</summary>
    private static string EndStand(string prefix, int number) => $"<{prefix}proofErr {Mark}=\"{number}\"/>";

    /// <summary>Whether a mark of a spelling check is none, but stands for a field's end or for what a field left.</summary>
    internal static bool IsStand(string xml, DocxEditXmlTag proofErr) => IsStand(xml, proofErr.Start, proofErr.End);

    /// <summary>The same of the tag [<paramref name="start"/>, <paramref name="end"/>) of <paramref name="xml"/>.</summary>
    internal static bool IsStand(string xml, int start, int end) =>
        xml.IndexOf(Mark, start, end - start, StringComparison.Ordinal) >= 0 || xml.IndexOf(KeptMark, start, end - start, StringComparison.Ordinal) >= 0;

    private static bool IsFirst(List<DocxEditXmlTag> tags, Place place) => ContentsOf(tags, place.Run).First() == place.Content;
    private static bool IsLast(List<DocxEditXmlTag> tags, Place place) => ContentsOf(tags, place.Run).Last() == place.Content;
    private static IEnumerable<int> ContentsOf(List<DocxEditXmlTag> tags, int run) => DocxEditXmlTags.ChildrenOf(tags, run).Where(child => tags[child].LocalName != "rPr");

    /// <summary>These runs, ascending, taken apart: one content each. False: there is none. (The last may be the first of the field after it as well: it is apart then.)</summary>
    private static bool TakeApart(Taken taken, List<int> runs)
    {
        (string xml, List<DocxEditXmlTag> tags) = (taken.Xml, taken.Tags);
        foreach (int run in runs.Distinct())
        {
            if (taken.LastApart >= run) continue;
            taken.LastApart = run;
            string open = xml.Substring(tags[run].Start, tags[run].End - tags[run].Start) + PropertiesOf(xml, tags, run), close = $"</{tags[run].Name}>";
            taken.Replace(tags[run].Start, tags[DocxEditXmlTags.CloseOf(tags, run)].End, string.Concat(ContentsOf(tags, run).Select(content => open + Whole(xml, tags, content) + close)));
        }
        taken.HasRunsApart |= runs.Count > 0;
        return runs.Count > 0;
    }

    private static string PropertiesOf(string xml, List<DocxEditXmlTag> tags, int run)
    {
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, run)) if (tags[child].LocalName == "rPr") return Whole(xml, tags, child);
        return "";
    }

    /// <summary>The look of the field's first text: of text typed right after the field.</summary>
    private static string? FirstTextProperties(string xml, List<DocxEditXmlTag> tags, int from, int to)
    {
        for (int i = from + 1, run = -1; i < to; i++)
        {
            if (tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            if (tags[i].LocalName == "r") run = i;
            else if (tags[i].LocalName == "t" && run >= 0) return PropertiesOf(xml, tags, run);
        }
        return null;
    }
    private static string? FirstTextProperties(string xml, List<DocxEditXmlTag> tags) => FirstTextProperties(xml, tags, -1, tags.Count);

    /// <summary>Whether anything between the two tags has a length: text, or a field in it, which is one character when it has no text itself; not a field that shows nothing.</summary>
    private static bool HasResult(List<DocxEditXmlTag> tags, int from, int to, string xml)
    {
        for (int i = from + 1; i < to; i++)
        {
            if (tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            switch (tags[i].LocalName)
            {
                case "tab" or "br" or "cr" or "sym" or "drawing" or "pict" or "object":
                case "t" when tags[i].Kind == DocxEditXmlTagKind.Open && tags[i + 1].Start > tags[i].End:
                    return true;
                case "fldSimple":
                    string code = DocxEditXmlText.Unescape(AttributeOf(xml, tags[i], "instr") ?? "");
                    if (IsHidden(code)) i = DocxEditXmlTags.CloseOf(tags, i);
                    else if (!IsHyperlink(code) && !IsTextOfItsOwn(code, xml, tags[i])) return true;      // (a link element without text has no length, nor a field mark)
                    break;
                case "fldChar" when AttributeOf(xml, tags[i], "fldCharType") == "begin":
                    string held = CodeOf(tags, i, to, xml, out int separate, out int end);
                    if (!IsHidden(held) && (IsHyperlink(held) || !IsTextOfItsOwn(held, xml, tags[i]) || HasResult(tags, separate, end, xml))) return true;
                    i = end;
                    break;
            }
        }
        return false;
    }

    /// <summary>The code of the field begun at tags[<paramref name="begin"/>], the tag of its separator (its end: it has none) and of its end (<paramref name="to"/>: not before it).</summary>
    private static string CodeOf(List<DocxEditXmlTag> tags, int begin, int to, string xml, out int separate, out int end)
    {
        separate = -1;
        var code = new StringBuilder();
        bool isSeparated = false;
        int depth = 1;
        for (end = begin + 1; end < to; end++)
        {
            if (tags[end].Kind == DocxEditXmlTagKind.Close) continue;
            if (tags[end].LocalName == "instrText" && depth == 1 && !isSeparated && tags[end].Kind == DocxEditXmlTagKind.Open)
                code.Append(DocxEditXmlText.Unescape(xml.Substring(tags[end].End, tags[DocxEditXmlTags.CloseOf(tags, end)].Start - tags[end].End)));
            if (tags[end].LocalName != "fldChar") continue;
            string? type = AttributeOf(xml, tags[end], "fldCharType");
            if (type == "begin") depth++;
            else if (type == "separate" && depth == 1) (isSeparated, separate) = (true, end);
            else if (type == "end" && --depth == 0) break;
        }
        if (separate < 0) separate = end;
        return code.ToString();
    }

    private static string? AttributeOf(string xml, DocxEditXmlTag tag, string name)
    {
        Match match = Regex.Match(xml.Substring(tag.Start, tag.End - tag.Start), $@"\s(?:[A-Za-z_][\w.-]*:)?{name}\s*=\s*(?:""(?<v>[^""]*)""|'(?<v>[^']*)')", RegexOptions.CultureInvariant);
        return match.Success ? match.Groups["v"].Value : null;
    }
    private static bool IsOn(string xml, DocxEditXmlTag tag, string name) => AttributeOf(xml, tag, name) is "1" or "true" or "on";

    // ---- What a field is ----

    private static bool IsHidden(string code) => WordFieldEvaluator.DisplayOf(WordFieldInstruction.Parse(code).Name) == WordFieldDisplay.Hidden;
    private static bool IsHyperlink(string code) => WordFieldInstruction.Parse(code).Name == "HYPERLINK";

    /// <summary>Whether the field, not a link, is the text it holds (a field mark in LibreOffice): without any it has no length. <paramref name="tag"/>: its w:fldSimple, or its first w:fldChar.</summary>
    private static bool IsTextOfItsOwn(string code, string xml, DocxEditXmlTag tag) => ShapeOf(code, false, true, IsOn(xml, tag, "dirty"), IsOn(xml, tag, "fldLock")) == FieldShape.Range && !IsHyperlink(code);

    private static FieldShape ShapeOf(string code, bool hasFieldInCode, bool hasResult, bool isDirty, bool isLocked)
    {
        if (hasFieldInCode && string.IsNullOrWhiteSpace(code)) return FieldShape.Character;
        WordFieldInstruction instruction = WordFieldInstruction.Parse(code);
        if (WordFieldEvaluator.DisplayOf(instruction.Name) == WordFieldDisplay.Hidden) return FieldShape.Hidden;
        // no text of its own to type in: another is drawn in its place (a section's number too, a field mark in LibreOffice)
        if ((isDirty && !isLocked) || instruction.Name is "SECTION" or "SECTIONPAGES" || WordFieldEvaluator.IsDrawnFromCode(instruction.Name) || WordFieldEvaluator.IsRecomputedAtPrint(instruction)) return FieldShape.Character;
        if (IsTextFieldInLibreOffice(instruction.Name)) return FieldShape.Character;
        // a field mark without text: the page draws nothing for it and, right after its last letter is deleted, does not know of it - so no length
        return hasResult ? FieldShape.Range : instruction.Name == "HYPERLINK" ? FieldShape.Character : FieldShape.Hidden;
    }

    /// <summary>
    /// The fields LibreOffice makes one text field, a picture, an index or nothing of: DomainMapper_Impl.cxx lcl_GetFieldConversion and CloseFieldCommand.
    /// FORMTEXT is not among them (a field mark, its text typed in), and any other name is a field mark of the kind ODF_UNHANDLED: the names its table has
    /// commented out too (ADDRESSBLOCK, ADVANCE, FILESIZE, INFO, MERGESEQ, SECTION, SECTIONPAGES, SKIPIF, USERADDRESS), and NOTEREF, which it has not.
    /// </summary>
    private static bool IsTextFieldInLibreOffice(string name) => name is "=" or "FORMULA" or "PAGE" or "PAGEREF" or "NUMPAGES" or "REF" or "STYLEREF"
        or "SEQ" or "SET" or "ASK" or "AUTONUM" or "AUTONUMLGL" or "AUTONUMOUT" or "AUTHOR" or "DATE" or "TIME" or "COMMENTS" or "CREATEDATE" or "PRINTDATE" or "SAVEDATE" or "DOCPROPERTY"
        or "DOCVARIABLE" or "EDITTIME" or "EQ" or "FILLIN" or "FILENAME" or "GOTOBUTTON" or "IF" or "INCLUDEPICTURE" or "KEYWORDS" or "LASTSAVEDBY" or "MACROBUTTON"
        or "MERGEFIELD" or "MERGEREC" or "NEXT" or "NEXTIF" or "REVNUM" or "SUBJECT" or "SYMBOL" or "TEMPLATE" or "TITLE" or "USERINITIALS" or "USERNAME"
        or "NUMCHARS" or "NUMWORDS" or "TOC" or "INDEX" or "BIBLIOGRAPHY" or "CITATION" or "TC" or "XE" or "FORMCHECKBOX" or "FORMDROPDOWN";

    // ---- Text, format, drawing ----

    /// <summary>The paragraph's text as the edits count it, <see cref="FieldCharacter"/> for a field that is one character.</summary>
    public static string TextOf(string paragraphXml)
    {
        string xml = new DocxNoteFields().Without(paragraphXml);
        return DocxParagraphEditor.Text(xml.IndexOf(Mark, StringComparison.Ordinal) < 0 ? xml
            : Regex.Replace(xml, $"<([^<>\\s]*)tab {Mark}=\"\\d+\"/>", $"<$1t>{FieldCharacter}</$1t>", RegexOptions.CultureInvariant));
    }

    /// <summary>
    /// The format on [<paramref name="from"/>, <paramref name="to"/>) of a paragraph from <see cref="Without"/>, on the fields in it too: every run of a field
    /// gets it, its code's as well (LibreOffice writes a text field's look on each: docxattributeoutput.cxx DoWriteFieldRunProperties; the body does the same, <see cref="DocxParagraphFormatter"/>).
    /// </summary>
    public string Formatted(string xml, int from, int to, DocxParagraphFormatter.RunLooks looks, out int unplacedRuns, bool? startsPast = null, bool? endsPast = null)
    {
        unplacedRuns = 0;
        if (from == to) return xml;
        DocxParagraphFormatter.RunLooks look = looks.WithoutCase();      // a case is of typed letters
        if (xml.IndexOf(Mark, StringComparison.Ordinal) >= 0 && look.Format != new DocxRunFormat())
        {
            List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
            (string prefix, string properties) = PropertiesOf(xml);
            int position = 0;
            foreach ((int start, int end, string text) in runs)
            {
                int number = NumberOf(xml, start);
                if (number >= 0 && position >= from && position < to) _fields[number].Open = LookOn(_fields[number].Open, prefix, properties, look);
                position += text.Length;
            }
            foreach (DocxEditXmlTag tag in DocxEditXmlTags.Read(xml))
            {
                if (tag.LocalName != "proofErr" || NumberOf(xml, tag) is not (>= 0 and var number)) continue;
                int at = runs.Where(run => run.end <= tag.Start).Sum(run => run.text.Length);
                if (_fields[number].Shape == FieldShape.Begin ? at >= from && at < to : at > from && at <= to) _fields[number].Open = LookOn(_fields[number].Open, prefix, properties, look);
            }
            foreach (DocxLinks.Link link in DocxLinks.Of(xml, runs))
            {
                int number = NumberOf(xml, link.Start);
                if (number < 0 || link.TextStart < from || link.TextEnd > to || _fields[number].Close.StartsWith("</", StringComparison.Ordinal)) continue;
                (_fields[number].Open, _fields[number].Close) = (LookOn(_fields[number].Open, prefix, properties, look), LookOn(_fields[number].Close, prefix, properties, look));
            }
        }
        return DocxParagraphFormatter.FormatRangeAsItStands(xml, from, to, looks, out unplacedRuns, startsPast, endsPast);
    }

    /// <summary>Stands without those of fields that show nothing, whose runs are not the document's.</summary>
    public string WithoutHidden(string stands) => _fields.Any(field => field.Shape == FieldShape.Hidden) ? HiddenStandElement.Replace(stands, "") : stands;
    private static readonly Regex HiddenStandElement = new(Regex.Escape(HiddenStand("@", 0)).Replace("@", "[^<>\\s]*").Replace("0", "\\d+"), RegexOptions.CultureInvariant);

    /// <summary>The paragraph's prefix and its whole w:pPr ("" for none).</summary>
    private static (string prefix, string properties) PropertiesOf(string xml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0)) if (tags[child].LocalName == "pPr") return (tags[0].Prefix, Whole(xml, tags, child));
        return (tags[0].Prefix, "");
    }

    private static string LookOn(string fieldXml, string prefix, string properties, DocxParagraphFormatter.RunLooks look)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(fieldXml);
        if (tags[0].LocalName == "fldSimple")
        {
            if (tags[0].Kind == DocxEditXmlTagKind.Empty) return fieldXml;
            int close = tags[DocxEditXmlTags.CloseOf(tags, 0)].Start;
            return fieldXml.Substring(0, tags[0].End) + LookOn(fieldXml.Substring(tags[0].End, close - tags[0].End), prefix, properties, look) + fieldXml.Substring(close);
        }
        // in a paragraph of the same style (a size step starts from it); that one's mark is formatted too, and left out
        string open = $"<{prefix}p>", shut = $"</{prefix}p>";
        string formatted = DocxParagraphFormatter.FormatRangeAsItStands(open + properties + fieldXml + shut, 0, int.MaxValue, look, out _);
        int start = open.Length + PropertiesOf(formatted).properties.Length;
        return formatted.Substring(start, formatted.Length - start - shut.Length);
    }

    /// <summary>
    /// The note's HTML from <paramref name="render"/>, each field that is one character in an element of its own (<see cref="DrawnClass"/>), so
    /// that the page counts it as the edits do whatever it shows; what has a place of its own but no length marked, as in <see cref="ForDrawing"/>. One whose drawing is not whole elements gets none (the page does not type in that paragraph).
    /// </summary>
    public static string WithDrawnFields(string noteXml, Func<string, string> render)
    {
        var fields = new DocxNoteFields();
        var marked = new StringBuilder();
        int copied = 0;
        bool hasPlaces = false;
        foreach ((int start, int end) in DocxNoteEditor.ParagraphSpans(noteXml))
        {
            string stands = fields.Without(noteXml.Substring(start, end - start)), drawn = DocxRangeContent.ForDrawing(stands);
            hasPlaces |= !ReferenceEquals(stands, drawn);
            marked.Append(noteXml, copied, start - copied).Append(drawn);
            copied = end;
        }
        if (!hasPlaces && !fields._fields.Any(field => field.Shape == FieldShape.Character)) return render(noteXml);
        string prefix = DocxEditXmlTags.Read(noteXml).First(DocxNoteEditor.IsStoryRoot).Prefix;
        string named = Mark;
        while (noteXml.IndexOf(named, StringComparison.Ordinal) >= 0) named += "_";      // never a bookmark of the document
        string Name(int number, bool isEnd) => $"{named}{(isEnd ? "End" : "Start")}{number}";
        for (int i = 0; i < fields._fields.Count; i++)
            if (fields._fields[i] is { Shape: FieldShape.Character } field)
                field.Open = $"<{prefix}bookmarkStart {prefix}id=\"0\" {prefix}name=\"{Name(i, false)}\"/>{field.Open}<{prefix}bookmarkStart {prefix}id=\"0\" {prefix}name=\"{Name(i, true)}\"/>";
        string html = render(fields.Restored([marked.Append(noteXml, copied, noteXml.Length - copied).ToString()])[0]);
        for (int i = 0; i < fields._fields.Count; i++)
        {
            if (fields._fields[i].Shape != FieldShape.Character) continue;
            string Drawn(bool isEnd) => $"<span class=\"bookmark\" id=\"{WordHtmlText.Encode(DocxBlockHtmlRenderer.BookmarkElementId(Name(i, isEnd)))}\"></span>";
            int start = html.IndexOf(Drawn(false), StringComparison.Ordinal), end = html.IndexOf(Drawn(true), StringComparison.Ordinal);
            if (start < 0 || end < start) continue;
            string inside = html.Substring(start + Drawn(false).Length, end - start - Drawn(false).Length);
            html = html.Substring(0, start) + (IsWholeElements(inside) ? $"<span class=\"{DrawnClass}\">{inside}</span>" : inside) + html.Substring(end + Drawn(true).Length);
        }
        return html;
    }

    internal static bool IsWholeElements(string html) => IsWholeElements(html, out _);

    /// <param name="isOne">It is one element, nothing beside it.</param>
    internal static bool IsWholeElements(string html, out bool isOne)
    {
        int depth = 0, elements = 0, lastEnd = 0;
        isOne = false;
        foreach (Match tag in Regex.Matches(html, "<(?<shut>/)?(?<name>[A-Za-z][\\w-]*)[^<>]*?(?<empty>/)?>", RegexOptions.CultureInvariant))
        {
            bool isEmpty = tag.Groups["empty"].Success || tag.Groups["name"].Value is "br" or "img" or "wbr" or "input" or "hr";
            if (!isEmpty && (depth += tag.Groups["shut"].Success ? -1 : 1) < 0) return false;
            if (depth > 0) continue;
            elements++;
            lastEnd = tag.Index + tag.Length;
        }
        isOne = depth == 0 && elements == 1 && lastEnd == html.Length && html[0] == '<';
        return depth == 0;
    }
}
