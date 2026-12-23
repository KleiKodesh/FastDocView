using FastDocView.Fields;

namespace FastDocView.Docx;

/// <summary>
/// A field put in at <paramref name="Offset"/> of the block's text, in place of the text up to <paramref name="EndOffset"/> of
/// <paramref name="EndBlock"/> (-1: nothing is replaced), with the look of the text there: one undo step (LibreOffice: SwWrtShell::InsertField2Impl
/// deletes the selection inside the same undo, sw/source/uibase/wrtsh/wrtsh2.cxx). <paramref name="Code"/>: the field's code ("SEQ Letter \* ARABIC").
/// <paramref name="Result"/>: what it shows, saved with it; null for a counted field (SEQ, AUTONUM, LISTNUM): counted where it stands.
/// </summary>
public sealed record DocxInsertField(int Offset, string Code, string? Result = null, int EndBlock = -1, int EndOffset = 0) : DocxParagraphEdit;

/// <summary>
/// Insert > Caption: a new paragraph in the Caption style above or below the table around <paramref name="Offset"/>, or the block's paragraph
/// (<paramref name="OfParagraph"/>: the paragraph in a cell too, for a picture there): label, space, number, then the separator and the title.
/// LibreOffice: SwView::InsertCaption (sw/source/uibase/uiview/viewdlg2.cxx), SwFEShell::InsertLabel (core/frmedt/fews.cxx), lcl_InsertLabel
/// (core/doc/doclay.cxx). Differences and their reasons: NOTES.md "Putting fields in".
/// </summary>
/// <param name="Label">The counter's name, shown before the number; "": the title alone, without number or separator (SwCaptionDialog, category "none").</param>
/// <param name="NumberFormat">The \* format of the number ("ARABIC", "hebrew1").</param>
/// <param name="Separator">Between the number and the title; written only with a title.</param>
/// <param name="NumberFirst">The number before the label, <paramref name="NumberSeparator"/> between them (lcl_InsertLabel, bOrderNumberingFirst).</param>
public sealed record DocxInsertCaption(int Offset, bool Above, string Label, string Title = "", string NumberFormat = "ARABIC", string Separator = ": ",
                                       bool NumberFirst = false, string NumberSeparator = "", bool OfParagraph = false) : DocxParagraphEdit
{
    /// <summary>The caption's SEQ code; null: no number.</summary>
    internal string? Code => Label.Length == 0 ? null : $"SEQ {CounterName} \\* {NumberFormat}";

    /// <summary>The label as Word names its counter: "_" for each space (Word 16.0, run 51444830166: "My Label" -> SEQ My_Label).</summary>
    private string CounterName => Label.Replace(' ', '_');

    /// <summary>
    /// Refused: a label Word itself does not take as a caption label (a quote, "\"; run 51444830166), and what the code could not hold as one word.
    /// LibreOffice allows letters, digits, "_" and "." (SwCalc::IsValidVarName, tdf#47427); a label is data, so Word's rule stands.
    /// </summary>
    public void ThrowIfInvalid()
    {
        if (Label.Length > 0 && (Label.Trim() != Label || DocxFieldWriter.Argument(CounterName) != CounterName)) throw new DocxEditRefusedException("A caption's label holds no quotes, \"\\\" or \"=\".");
        if (Label.Length > 0 && WordFieldFormat.NumberFormat(1, NumberFormat) is null) throw new DocxEditRefusedException($"\"{NumberFormat}\" is not a number format of a field.");
        if (Label.Length == 0 && Title.Length == 0) throw new DocxEditRefusedException("A caption without a label and a title is empty.");
        if ((Label + Title + Separator + NumberSeparator).IndexOfAny(['\r', '\n']) >= 0) throw new DocxEditRefusedException("A caption is one paragraph.");
    }
}

/// <summary>The XML of putting fields into paragraphs and captions beside them: splices, every byte they do not add stays as it was.</summary>
internal static class DocxFieldEditor
{
    /// <summary>
    /// The paragraph cut where a field goes at <paramref name="offset"/> of its text: what stands before and after, the namespace prefix, and the
    /// w:rPr of the run the place ends (at the start: the first run with text). A run is split there; at a link's edge the place is beside the
    /// link, as typed text (<see cref="DocxLinks.OutsideAt"/>), at a field's edge beside the field. Refused inside a field's result: Word makes that text again.
    /// </summary>
    internal static (string Before, string After, string Prefix, string? RunProperties) Cut(string paragraphXml, int offset)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].LocalName != "p" || tags[0].Kind == DocxEditXmlTagKind.Close) throw new DocxEditRefusedException("Fields are put into paragraphs only.");
        string prefix = tags[0].Prefix;
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        int total = runs.Sum(r => r.text.Length);
        if (offset < 0 || offset > total) throw new DocxPlaceOutsideParagraphException(nameof(offset), $"Offset {offset} is outside the paragraph's {total} characters.");
        if (tags[0].Kind == DocxEditXmlTagKind.Empty)
        {
            int slash = paragraphXml.LastIndexOf('/', tags[0].End - 1);
            return (paragraphXml.Substring(0, slash) + ">", $"</{tags[0].Name}>" + paragraphXml.Substring(tags[0].End), prefix, null);
        }
        string? properties = DocxStyleFromText.RunPropertiesAt(paragraphXml, offset, prefix);
        int cut = -1, at = 0;
        if (offset == 0 || runs.Count == 0)
        {
            cut = runs.Count > 0 ? runs[0].start : tags[0].End;
            if (runs.Count == 0)
                foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
                    if (tags[child].LocalName == "pPr") cut = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
        }
        else
            foreach ((int start, int end, string text) in runs)
            {
                if (offset <= at + text.Length)
                {
                    if (offset - at < text.Length)
                    {
                        if (FieldAround(tags, paragraphXml, start) is not null) throw InsideField();
                        (string first, string second) = DocxRunEditor.SplitRun(paragraphXml.Substring(start, end - start), offset - at);
                        return (paragraphXml.Substring(0, start) + first, second + paragraphXml.Substring(end), prefix, properties);
                    }
                    cut = end;
                    break;
                }
                at += text.Length;
            }
        if (cut < 0) throw new InvalidOperationException("The place was not found among the runs.");
        if (runs.Count > 0)
        {
            List<DocxLinks.Link> links = DocxLinks.Of(paragraphXml, runs);
            if (links.Count > 0 && DocxLinks.OutsideAt(links, DocxParagraphEditor.RunAt(paragraphXml, offset).runIndex, offset, typedOver: false) is >= 0 and var beside) cut = beside;
        }
        if (FieldAround(tags, paragraphXml, cut) is { } field)
        {
            if (!runs.Any(run => run.start >= cut && run.end <= field.End && run.text.Length > 0)) cut = field.End;
            else if (!runs.Any(run => run.start >= field.Start && run.end <= cut && run.text.Length > 0)) cut = field.Start;
            else throw InsideField();
        }
        return (paragraphXml.Substring(0, cut), paragraphXml.Substring(cut), prefix, properties);
    }

    private static DocxEditRefusedException InsideField() => new("The place is inside a field's result: Word writes that text again.");

    /// <summary>The runs of the outermost complex field around <paramref name="position"/>, from its begin run to its end run; null: none in this paragraph.</summary>
    private static (int Start, int End)? FieldAround(List<DocxEditXmlTag> tags, string xml, int position)
    {
        int depth = 0, start = 0, runStart = 0;
        for (int i = 0; i < tags.Count; i++)
        {
            if (tags[i].LocalName == "r" && tags[i].Kind == DocxEditXmlTagKind.Open) runStart = i;
            if (tags[i].LocalName != "fldChar" || tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            string tag = xml.Substring(tags[i].Start, tags[i].End - tags[i].Start);
            if (tag.Contains("\"begin\"") || tag.Contains("'begin'"))
            {
                if (depth++ == 0) start = tags[runStart].Start;
            }
            else if ((tag.Contains("\"end\"") || tag.Contains("'end'")) && depth > 0 && --depth == 0)
            {
                int end = tags[DocxEditXmlTags.CloseOf(tags, runStart)].End;
                if (position > start && position < end) return (start, end);
            }
        }
        return null;
    }

    /// <summary>
    /// A caption's paragraph. <paramref name="number"/>: what its field shows. Its runs take no direct look but w:rtl where their
    /// text is Hebrew or Arabic; <paramref name="bidi"/>: the w:bidi element the paragraph needs, or "".
    /// </summary>
    internal static string CaptionParagraph(string prefix, DocxInsertCaption caption, string? styleId, bool keepsWithNext, string bidi, string number)
    {
        string Run(string text) => text.Length == 0 ? "" : $"<{prefix}r>{LookOf(text)}{DocxRunEditor.Pieces(prefix, DocxRunEditor.ValidText(text))}</{prefix}r>";
        string LookOf(string text) => IsRightToLeft(text) ? $"<{prefix}rPr><{prefix}rtl/></{prefix}rPr>" : "";
        string title = caption.Code is not null && caption.Title.Length > 0 ? caption.Separator + caption.Title : caption.Title;
        string content = Run(title);
        if (caption.Code is { } code)
        {
            string field = DocxFieldWriter.Complex(prefix, code, number, LookOf(caption.Label + number));
            content = (caption.NumberFirst ? field + Run(caption.NumberSeparator + caption.Label) : Run(caption.Label + " ") + field) + content;
        }
        string style = styleId is null ? "" : $"<{prefix}pStyle {prefix}val=\"{DocxEditXmlText.EscapeAttribute(styleId)}\"/>";
        string properties = style + (keepsWithNext ? $"<{prefix}keepNext/>" : "") + bidi;
        return $"<{prefix}p>{(properties.Length > 0 ? $"<{prefix}pPr>{properties}</{prefix}pPr>" : "")}{content}</{prefix}p>";
    }

    /// <summary>Whether the text holds a letter of a right-to-left script.</summary>
    private static bool IsRightToLeft(string text) => text.Any(c => c is >= '\u0590' and <= '\u08FF' or >= '\uFB1D' and <= '\uFDFF' or >= '\uFE70' and <= '\uFEFC');

    /// <summary>The paragraph kept with the next one; as it was when it is already.</summary>
    internal static string WithKeepNext(string paragraphXml)
    {
        string prefix = DocxParagraphPropertyXml.PrefixOf(paragraphXml);
        return DocxParagraphPropertyXml.Child(paragraphXml, "keepNext") is { } held && DocxParagraphPropertyXml.Attribute(held, prefix + "val") is not ("0" or "false" or "off")
            ? paragraphXml : DocxParagraphPropertyXml.SetChild(paragraphXml, "keepNext", $"<{prefix}keepNext/>");
    }

    /// <summary>Word's "caption" style as Word 16.0.17932 adds it to a new document (GitHub Actions run 51418845058), under <paramref name="id"/>.</summary>
    internal static string CaptionStyle(string id, string? basedOn) =>
        $"<w:style xmlns:w=\"{DocxNoteEditor.WordNamespace}\" w:type=\"paragraph\" w:styleId=\"{id}\"><w:name w:val=\"{CaptionStyleName}\"/>"
        + (basedOn is null ? "" : $"<w:basedOn w:val=\"{DocxEditXmlText.EscapeAttribute(basedOn)}\"/><w:next w:val=\"{DocxEditXmlText.EscapeAttribute(basedOn)}\"/>")
        + "<w:uiPriority w:val=\"35\"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:spacing w:after=\"200\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>"
        + "<w:rPr><w:i/><w:iCs/><w:color w:val=\"0E2841\" w:themeColor=\"text2\"/><w:sz w:val=\"18\"/><w:szCs w:val=\"18\"/></w:rPr></w:style>";

    internal const string CaptionStyleName = "caption";
}
