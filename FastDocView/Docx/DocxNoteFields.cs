using System.Text;
using System.Text.RegularExpressions;
using FastDocView.DocxHtml;
using FastDocView.Fields;
using FastDocView.Html;

namespace FastDocView.Docx;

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
/// </list>
/// Which one is decided from the field's XML alone, so a journal replayed later makes the same edit. Side by side: NOTES.md "Fields in an edited note".
/// </summary>
internal sealed class DocxNoteFields
{
    /// <summary>The character a field that is one character counts as in the note's text (LibreOffice's CH_TXTATR_BREAKWORD, U+0001, is not one XML can hold; the page gets this).</summary>
    public const char FieldCharacter = '\uFFFC';
    /// <summary>The mark on what stands for a field: never in a document.</summary>
    private const string Mark = "fdvField";
    /// <summary>The element drawn around a field that is one character (<see cref="WithDrawnFields"/>).</summary>
    public const string DrawnClass = "field-object";

    private enum FieldShape : byte { Character, Range, Hidden, Begin, End }

    private sealed class Field
    {
        public FieldShape Shape;
        public bool IsLink;
        /// <summary>The field whole, or (Range) what stands before its text.</summary>
        public string Open = "";
        /// <summary>Range: what stands after its text.</summary>
        public string Close = "";
        /// <summary>Range: its code when it is a w:fldSimple, which cannot run over two paragraphs; null: it is made of w:fldChar.</summary>
        public string? SimpleCode;
    }

    private readonly List<Field> _fields = [];

    // ---- Out of the paragraph and back ----

    /// <summary>
    /// The paragraph with what stands for each field in its place. A field that does not start and end among the same runs of the paragraph
    /// is left as it is (the editors then refuse the paragraph).
    /// </summary>
    public string Without(string paragraphXml)
    {
        while (paragraphXml.IndexOf("fldChar", StringComparison.Ordinal) >= 0 || paragraphXml.IndexOf("fldSimple", StringComparison.Ordinal) >= 0)
        {
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
            if (tags.Count == 0 || tags[0].Kind != DocxEditXmlTagKind.Open || Next(paragraphXml, tags, 0) is not { } replaced) break;
            paragraphXml = replaced;
        }
        return paragraphXml;
    }

    /// <summary>The paragraphs with their fields back in their places; one whose character or link is gone went with the edit.</summary>
    public List<string> Restored(IReadOnlyList<string> paragraphs)
    {
        // the paragraphs an Enter made of a range's text: a link is a link in each, any other field runs over them (its begin in the first, its end in the last)
        int[] parts = [.. Enumerable.Range(0, _fields.Count).Select(i => _fields[i].Shape != FieldShape.Range || _fields[i].IsLink ? 1 : paragraphs.Sum(one => Occurrences(one, $"hyperlink {Mark}=\"{i}\"")))];
        var seen = new int[_fields.Count];
        return paragraphs.Select(paragraph => Restored(paragraph, parts, seen)).ToList();
    }

    private string Restored(string paragraphXml, int[] parts, int[] seen)
    {
        while (paragraphXml.IndexOf(Mark, StringComparison.Ordinal) >= 0)
        {
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
            int at = tags.FindIndex(tag => tag.LocalName is "r" or "hyperlink" or "proofErr" && NumberOf(paragraphXml, tag) >= 0);
            if (at < 0) break;
            int number = NumberOf(paragraphXml, tags[at]);
            Field field = _fields[number];
            int close = DocxEditXmlTags.CloseOf(tags, at);
            string inner = tags[at].Kind == DocxEditXmlTagKind.Empty ? "" : paragraphXml.Substring(tags[at].End, tags[close].Start - tags[at].End);
            string made = tags[at].LocalName == "r" ? RunRestored(paragraphXml, tags, at, field)
                : field.Shape != FieldShape.Range ? field.Open
                : parts[number] <= 1 ? field.Open + inner + field.Close
                : PartOf(field, inner, ++seen[number] == 1, seen[number] == parts[number], tags[0].Prefix);
            paragraphXml = paragraphXml.Substring(0, tags[at].Start) + made + paragraphXml.Substring(tags[close].End);
        }
        return paragraphXml;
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

    /// <summary>The run that stood for a field: the field, and the text the edit put beside it in runs of its own; a half without anything goes.</summary>
    private static string RunRestored(string xml, List<DocxEditXmlTag> tags, int run, Field field)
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
                else if (tags[child].LocalName == "tab" && NumberOf(xml, tags[child]) >= 0) { Beside(); made.Append(field.Open); }
                else beside.Append(whole);
            }
        Beside();
        if (made.Length > 0 || DocxRunEditor.RunIndexes(xml, tags).Count > 1) return made.ToString();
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

    private static int Occurrences(string text, string part)
    {
        int count = 0;
        for (int at = text.IndexOf(part, StringComparison.Ordinal); at >= 0; at = text.IndexOf(part, at + part.Length, StringComparison.Ordinal)) count++;
        return count;
    }

    private static string Whole(string xml, List<DocxEditXmlTag> tags, int index) => xml.Substring(tags[index].Start, tags[DocxEditXmlTags.CloseOf(tags, index)].End - tags[index].Start);

    /// <summary><see cref="DocxNoteEditor.ReplaceRange"/> on paragraphs that may hold fields; the paragraphs as they are when it changes nothing.</summary>
    public static IReadOnlyList<string> WithRange(IReadOnlyList<string> paragraphs, int offset, int endOffset, IReadOnlyList<string> lines)
    {
        var fields = new DocxNoteFields();
        List<string> stands = paragraphs.Select(fields.Without).ToList();
        IReadOnlyList<string> edited = DocxNoteEditor.ReplaceRange(fields.WithoutDeleted(stands, offset, endOffset), offset, endOffset, lines);
        return edited.SequenceEqual(stands) ? paragraphs : fields.Restored(edited);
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
        var begun = new Stack<(int Number, bool IsInside)>();
        var gone = new List<int>();
        for (int i = 0; i < paragraphs.Count; i++)
        {
            List<(int start, int end, string text)>? runs = null;
            foreach (DocxEditXmlTag tag in DocxEditXmlTags.Read(paragraphs[i]))
            {
                if (tag.LocalName != "proofErr" || NumberOf(paragraphs[i], tag) is not (>= 0 and var number)) continue;
                int at = (runs ??= DocxRunEditor.Runs(paragraphs[i])).Where(run => run.end <= tag.Start).Sum(run => run.text.Length);
                bool isInside = (i > 0 || at >= offset) && (i < paragraphs.Count - 1 || at <= endOffset);
                if (_fields[number].Shape == FieldShape.Begin) begun.Push((number, isInside));
                else if (begun.Count > 0 && begun.Pop() is var begin && begin.IsInside && isInside) gone.AddRange([begin.Number, number]);
            }
        }
        foreach (int number in gone)
            for (int i = 0; i < left.Count; i++) left[i] = left[i].Replace(EndStand(DocxEditXmlTags.Read(left[i])[0].Prefix, number), "");
        return left;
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

    /// <summary>The paragraph with the next field among the children of tags[<paramref name="parent"/>] or of the links in it taken out; null: none left.</summary>
    private string? Next(string xml, List<DocxEditXmlTag> tags, int parent)
    {
        string prefix = tags[0].Prefix;
        int depth = 0;
        Place begin = default, separate = default;
        bool isSeparated = false, hasFieldInCode = false;
        var code = new StringBuilder();
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, parent))
        {
            if (depth == 0 && NumberOf(xml, tags[child]) < 0 && tags[child].LocalName == "fldSimple" && tags[child].Prefix == prefix && !DocxLinks.IsLinkElement(xml, tags, child))
                return SimpleWithout(xml, tags, child);
            if (depth == 0 && DocxLinks.IsLinkElement(xml, tags, child) && Next(xml, tags, child) is { } inLink) return inLink;
            if (tags[child].LocalName != "r" || tags[child].Prefix != prefix || tags[child].Kind != DocxEditXmlTagKind.Open || NumberOf(xml, tags[child]) >= 0) continue;
            foreach (int content in DocxEditXmlTags.ChildrenOf(tags, child))
            {
                if (tags[content].LocalName == "instrText" && depth == 1 && !isSeparated && tags[content].Kind == DocxEditXmlTagKind.Open)
                    code.Append(DocxEditXmlText.Unescape(xml.Substring(tags[content].End, tags[DocxEditXmlTags.CloseOf(tags, content)].Start - tags[content].End)));
                if (tags[content].LocalName != "fldChar") continue;
                switch (AttributeOf(xml, tags[content], "fldCharType"))
                {
                    case "begin":
                        if (depth++ == 0) begin = new Place(child, content);
                        else if (depth == 2 && !isSeparated) hasFieldInCode = true;
                        break;
                    case "separate":
                        if (depth == 0) return null;                     // of a field begun before this paragraph, or among other runs
                        if (depth == 1) (separate, isSeparated) = (new Place(child, content), true);
                        break;
                    case "end":
                        if (depth == 0) return EndWithout(xml, tags, new Place(child, content));
                        if (--depth > 0) break;
                        return ComplexWithout(xml, tags, begin, isSeparated ? separate : null, new Place(child, content), code.ToString(), hasFieldInCode);
                }
            }
        }
        // the outermost field that goes on into the next paragraph
        return depth > 0 && isSeparated ? BeginWithout(xml, tags, begin, separate, code.ToString(), hasFieldInCode) : null;
    }

    private string? BeginWithout(string xml, List<DocxEditXmlTag> tags, Place begin, Place separate, string code, bool hasFieldInCode)
    {
        if (ShapeOf(code, hasFieldInCode, true, IsOn(xml, tags[begin.Content], "dirty"), IsOn(xml, tags[begin.Content], "fldLock")) != FieldShape.Range) return null;
        if (!IsLast(tags, separate)) return TakenApart(xml, tags, separate.Run);
        if (!IsFirst(tags, begin)) return TakenApart(xml, tags, begin.Run);
        int start = tags[begin.Run].Start, stop = tags[DocxEditXmlTags.CloseOf(tags, separate.Run)].End;
        return Replaced(xml, tags, start, stop, new Field { Shape = FieldShape.Begin, Open = xml.Substring(start, stop - start) }, "", null);
    }

    private string EndWithout(string xml, List<DocxEditXmlTag> tags, Place end)
    {
        if (!IsFirst(tags, end) || !IsLast(tags, end)) return TakenApart(xml, tags, end.Run);
        int start = tags[end.Run].Start, stop = tags[DocxEditXmlTags.CloseOf(tags, end.Run)].End;
        return Replaced(xml, tags, start, stop, new Field { Shape = FieldShape.End, Open = xml.Substring(start, stop - start) }, "", null);
    }

    private string SimpleWithout(string xml, List<DocxEditXmlTag> tags, int element)
    {
        int close = DocxEditXmlTags.CloseOf(tags, element);
        bool hasResult = HasResult(tags, element, close, xml);
        string code = DocxEditXmlText.Unescape(AttributeOf(xml, tags[element], "instr") ?? "");
        var field = new Field { Shape = ShapeOf(code, false, hasResult, IsOn(xml, tags[element], "dirty"), IsOn(xml, tags[element], "fldLock")), IsLink = IsHyperlink(code), SimpleCode = code };
        string inner = tags[element].Kind == DocxEditXmlTagKind.Open ? xml.Substring(tags[element].End, tags[close].Start - tags[element].End) : "";
        if (field.Shape == FieldShape.Range) (field.Open, field.Close) = (xml.Substring(tags[element].Start, tags[element].End - tags[element].Start), xml.Substring(tags[close].Start, tags[close].End - tags[close].Start));
        else field.Open = Whole(xml, tags, element);
        return Replaced(xml, tags, tags[element].Start, tags[close].End, field, inner, FirstTextProperties(xml, tags, element, close));
    }

    private string ComplexWithout(string xml, List<DocxEditXmlTag> tags, Place begin, Place? separate, Place end, string code, bool hasFieldInCode)
    {
        bool hasResult = separate is { } from && HasResult(tags, from.Content, end.Content, xml);
        var field = new Field { Shape = ShapeOf(code, hasFieldInCode, hasResult, IsOn(xml, tags[begin.Content], "dirty"), IsOn(xml, tags[begin.Content], "fldLock")) };
        field.IsLink = IsHyperlink(code);
        // the field's ends share a run with other content: those runs are taken apart first, one content each
        var shared = new List<int>();
        if (!IsFirst(tags, begin)) shared.Add(begin.Run);
        if (!IsLast(tags, end)) shared.Add(end.Run);
        if (field.Shape == FieldShape.Range)
        {
            if (!IsLast(tags, separate!.Value)) shared.Add(separate.Value.Run);
            if (!IsFirst(tags, end)) shared.Add(end.Run);
        }
        if (shared.Count > 0)
        {
            foreach (int run in shared.Distinct().OrderByDescending(run => run)) xml = TakenApart(xml, tags, run);
            return xml;
        }
        int start = tags[begin.Run].Start, stop = tags[DocxEditXmlTags.CloseOf(tags, end.Run)].End;
        string? properties = separate is { } after ? FirstTextProperties(xml, tags, after.Run, end.Run) : null;
        if (field.Shape != FieldShape.Range)
        {
            field.Open = xml.Substring(start, stop - start);
            return Replaced(xml, tags, start, stop, field, "", properties ?? PropertiesOf(xml, tags, begin.Run));
        }
        int textStart = tags[DocxEditXmlTags.CloseOf(tags, separate!.Value.Run)].End, textEnd = tags[end.Run].Start;
        (field.Open, field.Close) = (xml.Substring(start, textStart - start), xml.Substring(textEnd, stop - textEnd));
        return Replaced(xml, tags, start, stop, field, xml.Substring(textStart, textEnd - textStart), null);
    }

    private string Replaced(string xml, List<DocxEditXmlTag> tags, int start, int end, Field field, string text, string? properties)
    {
        string prefix = tags[0].Prefix, mark = $"{Mark}=\"{_fields.Count}\"";
        _fields.Add(field);
        string stand = field.Shape switch
        {
            FieldShape.Character => $"<{prefix}r {mark}>{properties}<{prefix}tab {mark}/></{prefix}r>",
            FieldShape.Range => $"<{prefix}hyperlink {mark}>{text}</{prefix}hyperlink>",
            FieldShape.Hidden => HiddenStand(prefix, _fields.Count - 1),
            _ => EndStand(prefix, _fields.Count - 1),
        };
        return xml.Substring(0, start) + stand + xml.Substring(end);
    }

    private static string HiddenStand(string prefix, int number) => $"<{prefix}hyperlink {Mark}=\"{number}\"><{prefix}r><{prefix}instrText/></{prefix}r></{prefix}hyperlink>";

    /// <summary>One end of a field that runs over several paragraphs: a mark between runs, which edits leave where it is.</summary>
    private static string EndStand(string prefix, int number) => $"<{prefix}proofErr {Mark}=\"{number}\"/>";

    private static bool IsFirst(List<DocxEditXmlTag> tags, Place place) => ContentsOf(tags, place.Run).First() == place.Content;
    private static bool IsLast(List<DocxEditXmlTag> tags, Place place) => ContentsOf(tags, place.Run).Last() == place.Content;
    private static IEnumerable<int> ContentsOf(List<DocxEditXmlTag> tags, int run) => DocxEditXmlTags.ChildrenOf(tags, run).Where(child => tags[child].LocalName != "rPr");

    private static string TakenApart(string xml, List<DocxEditXmlTag> tags, int run)
    {
        string open = xml.Substring(tags[run].Start, tags[run].End - tags[run].Start) + PropertiesOf(xml, tags, run), close = $"</{tags[run].Name}>";
        return xml.Substring(0, tags[run].Start) + string.Concat(ContentsOf(tags, run).Select(content => open + Whole(xml, tags, content) + close))
               + xml.Substring(tags[DocxEditXmlTags.CloseOf(tags, run)].End);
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

    private static bool HasResult(List<DocxEditXmlTag> tags, int from, int to, string xml)
    {
        for (int i = from + 1; i < to; i++)
            if (tags[i].Kind != DocxEditXmlTagKind.Close && (tags[i].LocalName is "tab" or "br" or "cr" or "sym" or "drawing" or "pict" or "object"
                || (tags[i].LocalName == "t" && tags[i].Kind == DocxEditXmlTagKind.Open && tags[i + 1].Start > tags[i].End))) return true;
        return false;
    }

    private static string? AttributeOf(string xml, DocxEditXmlTag tag, string name)
    {
        Match match = Regex.Match(xml.Substring(tag.Start, tag.End - tag.Start), $@"\s(?:[A-Za-z_][\w.-]*:)?{name}\s*=\s*(?:""(?<v>[^""]*)""|'(?<v>[^']*)')", RegexOptions.CultureInvariant);
        return match.Success ? match.Groups["v"].Value : null;
    }
    private static bool IsOn(string xml, DocxEditXmlTag tag, string name) => AttributeOf(xml, tag, name) is "1" or "true" or "on";

    // ---- What a field is ----

    private static bool IsHyperlink(string code) => WordFieldInstruction.Parse(code).Name == "HYPERLINK";

    private static FieldShape ShapeOf(string code, bool hasFieldInCode, bool hasResult, bool isDirty, bool isLocked)
    {
        if (hasFieldInCode && string.IsNullOrWhiteSpace(code)) return FieldShape.Character;
        WordFieldInstruction instruction = WordFieldInstruction.Parse(code);
        if (WordFieldEvaluator.DisplayOf(instruction.Name) == WordFieldDisplay.Hidden) return FieldShape.Hidden;
        // no text of its own to type in: none is saved, or another is drawn in its place
        if (!hasResult || (isDirty && !isLocked) || WordFieldEvaluator.IsDrawnFromCode(instruction.Name) || WordFieldEvaluator.IsRecomputedAtPrint(instruction)) return FieldShape.Character;
        return instruction.Name == "HYPERLINK" || !IsTextFieldInLibreOffice(instruction.Name) ? FieldShape.Range : FieldShape.Character;
    }

    /// <summary>
    /// The fields LibreOffice makes one text field, a picture, an index or nothing of: DomainMapper_Impl.cxx lcl_GetFieldConversion and CloseFieldCommand.
    /// FORMTEXT is not among them (a field mark, its text typed in), and any other name is a field mark of the kind ODF_UNHANDLED.
    /// </summary>
    private static bool IsTextFieldInLibreOffice(string name) => name is "=" or "FORMULA" or "PAGE" or "PAGEREF" or "NUMPAGES" or "SECTION" or "SECTIONPAGES" or "REF" or "STYLEREF" or "NOTEREF"
        or "SEQ" or "SET" or "ASK" or "AUTONUM" or "AUTONUMLGL" or "AUTONUMOUT" or "AUTHOR" or "DATE" or "TIME" or "COMMENTS" or "CREATEDATE" or "PRINTDATE" or "SAVEDATE" or "DOCPROPERTY"
        or "DOCVARIABLE" or "EDITTIME" or "EQ" or "FILLIN" or "FILENAME" or "FILESIZE" or "GOTOBUTTON" or "IF" or "INFO" or "INCLUDEPICTURE" or "KEYWORDS" or "LASTSAVEDBY" or "MACROBUTTON"
        or "MERGEFIELD" or "MERGEREC" or "MERGESEQ" or "NEXT" or "NEXTIF" or "SKIPIF" or "REVNUM" or "SUBJECT" or "SYMBOL" or "TEMPLATE" or "TITLE" or "USERADDRESS" or "USERINITIALS" or "USERNAME"
        or "NUMCHARS" or "NUMWORDS" or "TOC" or "INDEX" or "BIBLIOGRAPHY" or "CITATION" or "TC" or "XE" or "ADDRESSBLOCK" or "ADVANCE" or "FORMCHECKBOX" or "FORMDROPDOWN";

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
    public string Formatted(string xml, int from, int to, DocxRunFormat format, out int nestedRuns)
    {
        string counted = xml;
        for (int i = 0; i < _fields.Count; i++) if (_fields[i].Shape == FieldShape.Hidden) counted = Regex.Replace(counted, $"<[^<>\\s]*hyperlink {Mark}=\"{i}\">.*?</[^<>\\s]*hyperlink>", "", RegexOptions.CultureInvariant | RegexOptions.Singleline);
        nestedRuns = DocxParagraphFormatter.NestedRunCount(counted, from, to);
        if (from == to) return xml;
        DocxRunFormat look = format with { ChangeCase = null };      // a case is of typed letters
        if (xml.IndexOf(Mark, StringComparison.Ordinal) >= 0 && look != new DocxRunFormat())
        {
            List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
            string prefix = DocxEditXmlTags.Read(xml)[0].Prefix;
            int position = 0;
            foreach ((int start, int end, string text) in runs)
            {
                int number = NumberOf(xml, start);
                if (number >= 0 && position >= from && position < to) _fields[number].Open = LookOn(_fields[number].Open, prefix, look);
                position += text.Length;
            }
            foreach (DocxEditXmlTag tag in DocxEditXmlTags.Read(xml))
            {
                if (tag.LocalName != "proofErr" || NumberOf(xml, tag) is not (>= 0 and var number)) continue;
                int at = runs.Where(run => run.end <= tag.Start).Sum(run => run.text.Length);
                if (_fields[number].Shape == FieldShape.Begin ? at >= from && at < to : at > from && at <= to) _fields[number].Open = LookOn(_fields[number].Open, prefix, look);
            }
            foreach (DocxLinks.Link link in DocxLinks.Of(xml, runs))
            {
                int number = NumberOf(xml, link.Start);
                if (number < 0 || link.TextStart < from || link.TextEnd > to || _fields[number].Close.StartsWith("</", StringComparison.Ordinal)) continue;
                (_fields[number].Open, _fields[number].Close) = (LookOn(_fields[number].Open, prefix, look), LookOn(_fields[number].Close, prefix, look));
            }
        }
        return DocxParagraphFormatter.FormatRange(xml, from, to, format);
    }

    private static string LookOn(string fieldXml, string prefix, DocxRunFormat look)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(fieldXml);
        if (tags[0].LocalName == "fldSimple")
        {
            if (tags[0].Kind == DocxEditXmlTagKind.Empty) return fieldXml;
            int close = tags[DocxEditXmlTags.CloseOf(tags, 0)].Start;
            return fieldXml.Substring(0, tags[0].End) + LookOn(fieldXml.Substring(tags[0].End, close - tags[0].End), prefix, look) + fieldXml.Substring(close);
        }
        string open = $"<{prefix}p>", shut = $"</{prefix}p>";
        string formatted = DocxParagraphFormatter.FormatRange(open + fieldXml + shut, 0, int.MaxValue, look);
        return formatted.Substring(open.Length, formatted.Length - open.Length - shut.Length);
    }

    /// <summary>
    /// The note's HTML from <paramref name="render"/>, each field that is one character in an element of its own (<see cref="DrawnClass"/>), so
    /// that the page counts it as the edits do whatever it shows. One whose drawing is not whole elements gets none (the page does not type in that paragraph).
    /// </summary>
    public static string WithDrawnFields(string noteXml, Func<string, string> render)
    {
        var fields = new DocxNoteFields();
        var marked = new StringBuilder();
        int copied = 0;
        foreach ((int start, int end) in DocxNoteEditor.ParagraphSpans(noteXml))
        {
            marked.Append(noteXml, copied, start - copied).Append(fields.Without(noteXml.Substring(start, end - start)));
            copied = end;
        }
        if (!fields._fields.Any(field => field.Shape == FieldShape.Character)) return render(noteXml);
        string prefix = DocxEditXmlTags.Read(noteXml).First(tag => tag.LocalName is "footnote" or "endnote").Prefix;
        string Name(int number, bool isEnd) => $"{Mark}{(isEnd ? "End" : "Start")}{number}";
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

    private static bool IsWholeElements(string html)
    {
        int depth = 0;
        foreach (Match tag in Regex.Matches(html, "<(?<shut>/)?(?<name>[A-Za-z][\\w-]*)[^<>]*?(?<empty>/)?>", RegexOptions.CultureInvariant))
        {
            if (tag.Groups["empty"].Success || tag.Groups["name"].Value is "br" or "img" or "wbr" or "input" or "hr") continue;
            depth += tag.Groups["shut"].Success ? -1 : 1;
            if (depth < 0) return false;
        }
        return depth == 0;
    }
}
