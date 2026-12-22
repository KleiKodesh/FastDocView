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

    private enum FieldShape : byte { Character, Range, Hidden }

    private sealed class Field
    {
        public FieldShape Shape;
        public bool IsLink;
        /// <summary>The field whole, or (Range) what stands before its text.</summary>
        public string Open = "";
        /// <summary>Range: what stands after its text.</summary>
        public string Close = "";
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
        for (int i = 0; i < _fields.Count; i++)
        {
            // LibreOffice lets such a field run over two paragraphs; here a paragraph holding one end of a field is not edited, so neither is it made
            if (_fields[i].Shape == FieldShape.Range && !_fields[i].IsLink && paragraphs.Sum(one => Occurrences(one, $"hyperlink {Mark}=\"{i}\"")) > 1)
                throw new DocxEditRefusedException("A field's text is not split into two paragraphs.", DocxEditRefusal.Field);
        }
        return paragraphs.Select(Restored).ToList();
    }

    private string Restored(string paragraphXml)
    {
        while (paragraphXml.IndexOf(Mark, StringComparison.Ordinal) >= 0)
        {
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
            int at = tags.FindIndex(tag => tag.LocalName is "r" or "hyperlink" && NumberOf(paragraphXml, tag) >= 0);
            if (at < 0) break;
            Field field = _fields[NumberOf(paragraphXml, tags[at])];
            int close = DocxEditXmlTags.CloseOf(tags, at);
            string inner = tags[at].Kind == DocxEditXmlTagKind.Empty ? "" : paragraphXml.Substring(tags[at].End, tags[close].Start - tags[at].End);
            string made = tags[at].LocalName == "r" ? RunRestored(paragraphXml, tags, at, field)
                : field.Shape == FieldShape.Hidden ? field.Open : field.Open + inner + field.Close;
            paragraphXml = paragraphXml.Substring(0, tags[at].Start) + made + paragraphXml.Substring(tags[close].End);
        }
        return paragraphXml;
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
                        if (depth == 0) return null;
                        if (--depth > 0) break;
                        return ComplexWithout(xml, tags, begin, isSeparated ? separate : null, new Place(child, content), code.ToString(), hasFieldInCode);
                }
            }
        }
        return null;
    }

    private string SimpleWithout(string xml, List<DocxEditXmlTag> tags, int element)
    {
        int close = DocxEditXmlTags.CloseOf(tags, element);
        bool hasResult = HasResult(tags, element, close, xml);
        string code = DocxEditXmlText.Unescape(AttributeOf(xml, tags[element], "instr") ?? "");
        var field = new Field { Shape = ShapeOf(code, false, hasResult, IsOn(xml, tags[element], "dirty"), IsOn(xml, tags[element], "fldLock")) };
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
            _ => HiddenStand(prefix, _fields.Count - 1),
        };
        return xml.Substring(0, start) + stand + xml.Substring(end);
    }

    private static string HiddenStand(string prefix, int number) => $"<{prefix}hyperlink {Mark}=\"{number}\"><{prefix}r><{prefix}instrText/></{prefix}r></{prefix}hyperlink>";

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
        string html = render(fields.Restored(marked.Append(noteXml, copied, noteXml.Length - copied).ToString()));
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
