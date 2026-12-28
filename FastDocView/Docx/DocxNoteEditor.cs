using System.Text.RegularExpressions;
using System.Text;
using System.Xml.Linq;

namespace FastDocView.Docx;

/// <summary>
/// Insert a footnote (Word's Ctrl+Alt+F) or an endnote (Ctrl+Alt+D): a reference at <paramref name="Offset"/> of the paragraph's
/// text and a new note with one empty paragraph that starts with the note's own mark. One splice of the paragraph plus the new
/// note: one undo step.
/// </summary>
/// <param name="NoteId">The new note's id (the journal's, so a replay gives the same); -1: one never given before.</param>
public sealed record DocxParagraphInsertNote(int Offset, WordDocumentNoteKind Kind = WordDocumentNoteKind.Footnote, int NoteId = -1) : DocxParagraphEdit;

/// <summary>
/// Word's "Footnote and Endnote" dialog applied to the whole document: every section's w:footnotePr / w:endnotePr (CT_FtnProps /
/// CT_EdnProps, ECMA-376 Part 1 §17.11.11 numFmt, §17.11.20 numStart, §17.11.19 numRestart, §17.11.21 pos) becomes these
/// values, one undo step. The block given with it is not used (the edit is the document's). <paramref name="Position"/>: a
/// footnote's pageBottom / beneathText, an endnote's sectEnd / docEnd; <paramref name="Format"/>: an ST_NumberFormat name.
/// </summary>
public sealed record DocxSetNoteProperties(WordDocumentNoteKind Kind, string Position, string Format, int Start, WordDocumentNoteRestart Restart) : DocxParagraphEdit
{
    /// <summary>The position Word uses when a section names none (footnotes at the page's bottom, endnotes at the document's end).</summary>
    public static string DefaultPosition(WordDocumentNoteKind kind) => kind == WordDocumentNoteKind.Footnote ? "pageBottom" : "docEnd";

    /// <summary>Values Word's dialog can set: the positions of the kind (ST_FtnPos / ST_EdnPos), a start from 1 (Word's dialog spin box starts at 1).</summary>
    public void ThrowIfInvalid()
    {
        bool position = Kind == WordDocumentNoteKind.Footnote ? Position is "pageBottom" or "beneathText" : Position is "sectEnd" or "docEnd";
        if (!position) throw new DocxEditRefusedException($"A {Kind} cannot be placed at '{Position}'.");
        if (Start < 1 || Start > 16383) throw new DocxEditRefusedException("A note's start number is from 1 to 16383.");
        if (Kind == WordDocumentNoteKind.Endnote && Restart == WordDocumentNoteRestart.EachPage) throw new DocxEditRefusedException("Endnotes do not restart on each page.");
        if (string.IsNullOrEmpty(Format) || !Format.All(char.IsLetterOrDigit)) throw new DocxEditRefusedException("A note number format is an ST_NumberFormat name.");
    }
}

/// <summary>A note kind's properties as the document's last section has them (what Word's dialog shows).</summary>
public sealed record DocxNoteProperties(string Position, string Format, int Start, WordDocumentNoteRestart Restart);

/// <summary>
/// The text of the note referenced <paramref name="Ordinal"/>-th in the paragraph (counting footnote and endnote references
/// in body order, from 0) becomes <paramref name="Lines"/>, one note paragraph per line, as plain text: the note's own mark
/// stays first. A note's own formatting is not kept. One undo step; the body is not touched.
/// </summary>
/// <paramref name="ExpectedNote"/> (not journaled): the note the editor was opened on; refused when the reference now
/// points at another note (an edit elsewhere moved the references meanwhile). Its kind with it: footnotes and endnotes count their ids apart. Null: not checked.
public sealed record DocxParagraphSetNoteText(int Ordinal, string[] Lines, (WordDocumentNoteKind Kind, int NoteId)? ExpectedNote = null) : DocxParagraphEdit;

/// <summary>
/// Edits inside the note referenced <paramref name="Ordinal"/>-th in the paragraph, made in order, one undo step: each is a
/// body edit (<see cref="DocxParagraphReplaceRange"/>, <see cref="DocxParagraphFormatRange"/>, <see cref="DocxParagraphSetFormat"/>)
/// whose blocks are the note's own paragraphs, from 0. Everything they do not touch keeps its formatting; the note's own mark
/// stays first whatever is deleted or typed at its start (Word does not let it be typed into). The body is not touched.
/// </summary>
/// <paramref name="ExpectedNote"/>: as in <see cref="DocxParagraphSetNoteText"/> (not journaled).
public sealed record DocxParagraphEditNote(int Ordinal, DocxNoteStep[] Steps, (WordDocumentNoteKind Kind, int NoteId)? ExpectedNote = null) : DocxParagraphEdit;

/// <summary>One edit of <see cref="DocxParagraphEditNote"/>, from the note's paragraph <paramref name="Paragraph"/> on.</summary>
public sealed record DocxNoteStep(int Paragraph, DocxParagraphEdit Edit)
{
    /// <summary>A replaced range is one press beside a thing without length: refused when that is <see cref="DocxThingBeside.Kept"/>, nothing beside a <see cref="DocxThingBeside.Control"/>. Not journaled: it was made.</summary>
    public bool IsOfOneThing { get; init; }
}

/// <summary>
/// The <paramref name="Ordinal"/>-th note reference of the paragraph is deleted, and with it the note (Word: deleting the
/// reference mark deletes the note). The notes after it are numbered again from the index.
/// </summary>
public sealed record DocxParagraphDeleteNote(int Ordinal) : DocxParagraphEdit;

/// <summary>
/// The XML of note editing: a reference run put into a paragraph or taken out of it, a note made from plain lines and read
/// back as plain lines. Splices the paragraph's own text (every byte an edit does not touch stays as it was).
///
/// Shapes follow what Word and LibreOffice write (LibreOffice sw/source/filter/ww8/docxattributeoutput.cxx:
/// FootnoteEndnoteReference writes &lt;w:footnoteReference w:id/&gt; in its own run; FootnotesEndnotes writes each note as
/// &lt;w:footnote w:id&gt; whose first paragraph starts with a run holding &lt;w:footnoteRef/&gt;, the note's own mark,
/// FootnoteEndnoteRefTag). The mark runs are superscript by direct formatting (w:vertAlign, ECMA-376 Part 1 §17.3.2.42):
/// a notebook has no "footnote reference" character style for w:rStyle to name. Note text is 10 pt, Word's built-in
/// "footnote text" size (as Word 16 makes it).
/// </summary>
/// <summary>The ids of the styles a note's paragraphs and its marks have; null: the document has none, the look is put on them directly.</summary>
public readonly record struct DocxNoteStyles(string? Text, string? Reference);

public static class DocxNoteEditor
{
    internal const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private const string SuperscriptProperties = "<w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr>";
    private const string NoteTextRunProperties = "<w:rPr><w:sz w:val=\"20\"/><w:szCs w:val=\"20\"/></w:rPr>";

    /// <summary>The element names of a note reference in the body.</summary>
    private static bool IsReference(string localName) => localName is "footnoteReference" or "endnoteReference";

    private static string MarkProperties(string? style) => style is null ? SuperscriptProperties : $"<w:rPr><w:rStyle w:val=\"{DocxEditXmlText.EscapeAttribute(style)}\"/></w:rPr>";

    /// <summary>The reference run Word writes for an auto-numbered note (its prefix that of the paragraph).</summary>
    internal static string ReferenceRun(string prefix, WordDocumentNoteKind kind, int noteId, string? style = null, string look = "")
    {
        string name = kind == WordDocumentNoteKind.Footnote ? "footnoteReference" : "endnoteReference";
        return $"<{prefix}r>{(style is null ? SuperscriptProperties.Replace("w:", prefix) : $"<{prefix}rPr><{prefix}rStyle {prefix}val=\"{DocxEditXmlText.EscapeAttribute(style)}\"/>{look}</{prefix}rPr>")}<{prefix}{name} {prefix}id=\"{noteId}\"/></{prefix}r>";
    }

    /// <summary>
    /// The look the element's w:rPr gives (a run's or a paragraph's mark's): the reference put there has it too, as Word's. Its character style's look with it, as the reference's own
    /// (word-edit-fidelity `note-new-styled`, `note-new-link-middle`), since the reference has the notes' style for one; LibreOffice shows the mark so too: the text's
    /// attributes go on over it, the notes' style on top (sw/source/core/text/txtftn.cxx SwFootnoteSave).
    /// </summary>
    /// <param name="lookOfStyle">The w:rPr of a character style with those it is based on; null: styles are left out.</param>
    private static string LookOf(string xml, bool ofMark, string? style, Func<string, XElement?>? lookOfStyle)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        int properties = 0;
        foreach (string name in ofMark ? new[] { "pPr", "rPr" } : ["rPr"])
        {
            if (tags[properties].Kind == DocxEditXmlTagKind.Empty) return "";
            properties = DocxEditXmlTags.ChildrenOf(tags, properties).Where(child => tags[child].LocalName == name).DefaultIfEmpty(-1).First();
            if (properties < 0) return "";
        }
        if (tags[properties].Kind == DocxEditXmlTagKind.Empty) return "";
        List<int> children = DocxEditXmlTags.ChildrenOf(tags, properties);
        string Whole(int child) => xml.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
        string look = string.Concat(children.Where(child => tags[child].LocalName is not ("rStyle" or "rPrChange") && !DocxParagraphMark.IsRevision(tags[child].LocalName)).Select(Whole));
        if (lookOfStyle is null || children.Where(child => tags[child].LocalName == "rStyle").Select(child => DocxParagraphPropertyXml.Attribute(Whole(child), tags[child].Prefix + "val")).FirstOrDefault() is not { } held
            || held == style || lookOfStyle(held) is not { } given) return look;
        string prefix = tags[properties].Prefix;
        foreach (XElement property in given.Elements())
            if (property.Name.Namespace == DocxHtml.DocxStyleCascade.W && property.Name.LocalName is not ("rStyle" or "vertAlign") && !children.Any(child => tags[child].LocalName == property.Name.LocalName && tags[child].Prefix == prefix))
                look = DocxParagraphFormatter.Set(look, prefix, property.Name.LocalName, $"<{prefix}{property.Name.LocalName}{string.Concat(property.Attributes().Where(attribute => attribute.Name.Namespace == property.Name.Namespace).Select(attribute => $" {prefix}{attribute.Name.LocalName}=\"{DocxEditXmlText.EscapeAttribute(attribute.Value)}\""))}/>");
        return look;
    }

    /// <summary>
    /// The paragraph with a reference to note <paramref name="noteId"/> at <paramref name="offset"/> of its text (the offsets
    /// <see cref="DocxParagraphEditor.Text"/> counts): between two runs, or in the middle of a run split there. A paragraph
    /// without runs gets it after its properties.
    /// </summary>
    public static string InsertReference(string paragraphXml, int offset, WordDocumentNoteKind kind, int noteId, string? style = null, Func<string, XElement?>? lookOfStyle = null)
    {
        string stands = paragraphXml;
        if (DocxNoteFields.TakenFrom(ref stands) is { } fields) return fields.Edited(paragraphXml, stands, xml => InsertReference(xml, offset, kind, noteId, style, lookOfStyle));
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].LocalName != "p" || tags[0].Kind == DocxEditXmlTagKind.Close)
            throw new DocxEditRefusedException("Notes are put into paragraphs only.");
        string prefix = tags[0].Prefix;
        string Reference(string look) => ReferenceRun(prefix, kind, noteId, style, look);
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        int total = runs.Sum(r => r.text.Length);
        if (offset < 0 || offset > total) throw new DocxPlaceOutsideParagraphException(nameof(offset), $"Offset {offset} is outside the paragraph's {total} characters.");
        if (runs.Count == 0)
        {
            string reference = Reference(LookOf(paragraphXml, ofMark: true, style, lookOfStyle));
            if (tags[0].Kind == DocxEditXmlTagKind.Empty)
            {
                int slash = paragraphXml.LastIndexOf('/', tags[0].End - 1);
                return paragraphXml.Substring(0, slash) + ">" + reference + $"</{tags[0].Name}>" + paragraphXml.Substring(tags[0].End);
            }
            int insertAt = tags[0].End;
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
                if (tags[child].LocalName == "pPr") insertAt = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
            return paragraphXml.Substring(0, insertAt) + reference + paragraphXml.Substring(insertAt);
        }
        // The run the place ends (typing there continues it); at the paragraph's start before the first run.
        // At a link's edge the mark goes beside the link, as typed text (thints.cxx SwTextNode::InsertHint puts the note's character in with InsertText).
        List<DocxLinks.Link> links = DocxLinks.Of(paragraphXml, runs);
        string LookOfRun(int run) => LookOf(paragraphXml.Substring(runs[run].start, runs[run].end - runs[run].start), ofMark: false, style, lookOfStyle);
        if (links.Count > 0 && DocxParagraphEditor.RunAt(paragraphXml, offset).runIndex is var besideRun && DocxLinks.OutsideAt(links, besideRun, offset, typedOver: false) is >= 0 and var beside)
        {
            // before a link the mark has nothing of the link's own look (its character style), after it has: Word, run 51739203831, `note-new-link-head`, `-tail`
            string held = paragraphXml.Substring(runs[besideRun].start, runs[besideRun].end - runs[besideRun].start);
            bool isBefore = beside <= runs[besideRun].start;
            return paragraphXml.Insert(beside, Reference(LookOf(held, ofMark: false, style, isBefore ? null : lookOfStyle)));
        }
        if (offset == 0) return paragraphXml.Insert(runs[0].start, Reference(LookOfRun(0)));
        int at = 0;
        foreach ((int start, int end, string text) in runs)
        {
            if (offset <= at + text.Length && offset > at)
            {
                int within = offset - at;
                string reference = Reference(LookOf(paragraphXml.Substring(start, end - start), ofMark: false, style, lookOfStyle));
                if (within == text.Length) return paragraphXml.Substring(0, end) + reference + paragraphXml.Substring(end);
                (string first, string second) = DocxRunEditor.SplitRun(paragraphXml.Substring(start, end - start), within);
                return paragraphXml.Substring(0, start) + first + reference + second + paragraphXml.Substring(end);
            }
            at += text.Length;
        }
        throw new InvalidOperationException("The place was not found among the runs.");
    }

    /// <summary>
    /// The paragraph without its reference to note <paramref name="noteId"/> of <paramref name="kind"/> (found by its id, so
    /// references the index does not count - inside a tracked deletion - never shift which one goes). The run holding it
    /// goes when it holds nothing else that shows (only its properties); else only the reference element goes.
    /// </summary>
    public static string RemoveReference(string paragraphXml, WordDocumentNoteKind kind, int noteId)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        string wanted = kind == WordDocumentNoteKind.Footnote ? "footnoteReference" : "endnoteReference";
        for (int i = 0; i < tags.Count; i++)
        {
            DocxEditXmlTag tag = tags[i];
            if (tag.Kind == DocxEditXmlTagKind.Close || tag.LocalName != wanted) continue;
            if (IdOf(paragraphXml.Substring(tag.Start, tag.End - tag.Start)) != noteId) continue;
            int end = tags[DocxEditXmlTags.CloseOf(tags, i)].End;
            // its run: the nearest open w:r before it that closes after it
            for (int r = i - 1; r >= 0; r--)
            {
                if (tags[r].LocalName != "r" || tags[r].Kind != DocxEditXmlTagKind.Open) continue;
                int close = DocxEditXmlTags.CloseOf(tags, r);
                if (close < i) continue;
                bool onlyReference = DocxEditXmlTags.ChildrenOf(tags, r).All(child => child == i || tags[child].LocalName == "rPr");
                if (onlyReference) return paragraphXml.Substring(0, tags[r].Start) + paragraphXml.Substring(tags[close].End);
                break;
            }
            return paragraphXml.Substring(0, tag.Start) + paragraphXml.Substring(end);
        }
        throw new DocxEditRefusedException($"The paragraph has no reference to note {noteId}.");
    }

    /// <summary>The w:id of a reference tag.</summary>
    private static int IdOf(string tag)
    {
        int at = tag.IndexOf("id=", StringComparison.Ordinal);
        while (at > 0 && tag[at - 1] != ':' && !char.IsWhiteSpace(tag[at - 1])) at = tag.IndexOf("id=", at + 3, StringComparison.Ordinal);
        if (at < 0) throw new DocxEditRefusedException("A note reference without an id.");
        char quote = tag[at + 3];
        int close = tag.IndexOf(quote, at + 4);
        return int.Parse(tag.Substring(at + 4, close - at - 4), System.Globalization.CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// The note references of a paragraph with their place in the paragraph's text: what a deletion over that place takes
    /// away with the text (<see cref="DocxParagraphEditor.ReplaceText(string, int, int, string)"/>). A numbered reference
    /// (a run with a reference and no text, as this editor and Word write it) has no length: (start, end) is its whole run.
    /// A custom-mark reference (w:customMarkFollows: the mark is the run's own text after it, ECMA-376 Part 1 §17.11.13)
    /// spans its mark's text, [position, position + length): (start, end) is the reference element only, its mark text is
    /// deleted as text.
    /// </summary>
    internal static List<(int start, int end, int position, int length)> ReferenceRuns(string paragraphXml, List<(int start, int end, string text)> runs)
    {
        var found = new List<(int, int, int, int)>();
        int position = 0;
        foreach ((int start, int end, string text) in runs)
        {
            if (text.Length == 0 && HoldsReference(paragraphXml, start, end)) found.Add((start, end, position, 0));
            else if (text.Length > 0 && CustomMarkReference(paragraphXml, start, end) is (int from, int to)) found.Add((from, to, position, text.Length));
            position += text.Length;
        }
        return found;
    }

    internal static bool HoldsReference(string xml, int start, int end) =>
        xml.IndexOf("footnoteReference", start, end - start, StringComparison.Ordinal) >= 0
        || xml.IndexOf("endnoteReference", start, end - start, StringComparison.Ordinal) >= 0;

    /// <summary>
    /// The w:customMarkFollows attribute itself (any namespace prefix), its value: anchored on the whitespace before the
    /// attribute name, so a longer name ending in it or a value holding it does not count. On or off by <see cref="DocxOnOff"/>.
    /// </summary>
    private static readonly Regex CustomMarkFollows = new(@"\s(?:[A-Za-z_][\w.-]*:)?customMarkFollows\s*=\s*(?:""(?<v>[^""]*)""|'(?<v>[^']*)')", RegexOptions.CultureInvariant);

    /// <summary>The span of a custom-mark reference element in the run [start, end), if it holds one.</summary>
    private static (int start, int end)? CustomMarkReference(string xml, int start, int end)
    {
        if (!HoldsReference(xml, start, end) || xml.IndexOf("customMarkFollows", start, end - start, StringComparison.Ordinal) < 0) return null;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml.Substring(start, end - start));
        for (int i = 0; i < tags.Count; i++)
        {
            DocxEditXmlTag tag = tags[i];
            if (tag.Kind == DocxEditXmlTagKind.Close || tag.LocalName is not ("footnoteReference" or "endnoteReference")) continue;
            string text = xml.Substring(start + tag.Start, tag.End - tag.Start);
            Match custom = CustomMarkFollows.Match(text);
            if (!custom.Success || !DocxOnOff.IsOn(custom.Groups["v"].Value)) return null;
            return (start + tag.Start, start + tags[DocxEditXmlTags.CloseOf(tags, i)].End);
        }
        return null;
    }

    /// <summary>
    /// A block holding a w:sectPr (a paragraph ending a section, or the body's own w:sectPr) with that section's
    /// w:footnotePr / w:endnotePr made <paramref name="properties"/>: the old element of the kind goes, the new one is put where
    /// CT_SectPr's order puts it - after the header / footer references, w:footnotePr before w:endnotePr (ECMA-376 Part 1
    /// §17.6.17; LibreOffice writes the same order, sw/source/filter/ww8/docxattributeoutput.cxx StartSection aOrder). Its
    /// children as LibreOffice writes them (docxattributeoutput.cxx WriteFootnoteEndnotePr): w:pos only when not the default,
    /// w:numFmt, w:numStart when not 1, w:numRestart when not continuous. Null when the block holds no w:sectPr.
    /// </summary>
    public static string? WithNoteProperties(string blockXml, DocxSetNoteProperties properties)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        int section = tags.FindIndex(t => t.LocalName == "sectPr" && t.Kind != DocxEditXmlTagKind.Close);
        if (section < 0) return null;
        DocxEditXmlTag sectPr = tags[section];
        string prefix = sectPr.Prefix;
        string element = NotePropertiesXml(prefix, properties);
        if (sectPr.Kind == DocxEditXmlTagKind.Empty)
        {
            int slash = blockXml.LastIndexOf('/', sectPr.End - 1);
            return blockXml.Substring(0, slash) + ">" + element + $"</{sectPr.Name}>" + blockXml.Substring(sectPr.End);
        }
        string own = properties.Kind == WordDocumentNoteKind.Footnote ? "footnotePr" : "endnotePr";
        string[] before = properties.Kind == WordDocumentNoteKind.Footnote ? ["headerReference", "footerReference"] : ["headerReference", "footerReference", "footnotePr"];
        int insertAt = sectPr.End;
        (int start, int end)? old = null;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
        {
            int close = DocxEditXmlTags.CloseOf(tags, child);
            if (tags[child].LocalName == own) old = (tags[child].Start, tags[close].End);
            else if (before.Contains(tags[child].LocalName)) insertAt = tags[close].End;
        }
        // the old one taken out first, the new one placed by the order (an old one out of order, from another writer, is not kept there)
        if (old is { } found) return WithNoteProperties(blockXml.Substring(0, found.start) + blockXml.Substring(found.end), properties);
        return blockXml.Substring(0, insertAt) + element + blockXml.Substring(insertAt);
    }

    /// <summary>A w:sectPr's XML without its w:footnotePr / w:endnotePr children (any prefix): two sections that differ only there compare equal.</summary>
    internal static string WithoutNoteProperties(string sectPrXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(sectPrXml);
        int section = tags.FindIndex(t => t.LocalName == "sectPr" && t.Kind != DocxEditXmlTagKind.Close);
        if (section < 0) return sectPrXml;
        var result = new StringBuilder(sectPrXml);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section).AsEnumerable().Reverse())
            if (tags[child].LocalName is "footnotePr" or "endnotePr")
                result.Remove(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
        return result.ToString();
    }

    /// <summary>The w:footnotePr / w:endnotePr element of <paramref name="properties"/> (see <see cref="WithNoteProperties"/>).</summary>
    internal static string NotePropertiesXml(string prefix, DocxSetNoteProperties properties, string specialNotes = "")
    {
        string name = properties.Kind == WordDocumentNoteKind.Footnote ? "footnotePr" : "endnotePr";
        var xml = new StringBuilder($"<{prefix}{name}>");
        if (properties.Position != DocxSetNoteProperties.DefaultPosition(properties.Kind)) xml.Append($"<{prefix}pos {prefix}val=\"{properties.Position}\"/>");
        xml.Append($"<{prefix}numFmt {prefix}val=\"{properties.Format}\"/>");
        if (properties.Start != 1) xml.Append($"<{prefix}numStart {prefix}val=\"{properties.Start.ToString(System.Globalization.CultureInfo.InvariantCulture)}\"/>");
        if (properties.Restart != WordDocumentNoteRestart.Continuous)
            xml.Append($"<{prefix}numRestart {prefix}val=\"{(properties.Restart == WordDocumentNoteRestart.EachPage ? "eachPage" : "eachSect")}\"/>");
        return xml.Append(specialNotes).Append($"</{prefix}{name}>").ToString();
    }

    /// <summary>
    /// The note properties of a kind as a block's w:sectPr has them (defaults for what it leaves out: Word's position, decimal /
    /// lower roman, 1, continuous - <see cref="WordDocumentNoteNumberRule.Default"/>); null when the block holds no w:sectPr.
    /// </summary>
    public static DocxNoteProperties? NotePropertiesOf(string blockXml, WordDocumentNoteKind kind)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        int section = tags.FindIndex(t => t.LocalName == "sectPr" && t.Kind != DocxEditXmlTagKind.Close);
        if (section < 0) return null;
        WordDocumentNoteNumberRule rule = WordDocumentNoteNumberRule.Default(kind);
        string position = DocxSetNoteProperties.DefaultPosition(kind);
        if (tags[section].Kind == DocxEditXmlTagKind.Empty) return new DocxNoteProperties(position, rule.Format, rule.Start, rule.Restart);
        string own = kind == WordDocumentNoteKind.Footnote ? "footnotePr" : "endnotePr";
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
        {
            if (tags[child].LocalName != own || tags[child].Kind == DocxEditXmlTagKind.Empty) continue;
            foreach (int property in DocxEditXmlTags.ChildrenOf(tags, child))
            {
                string? value = ValueOf(blockXml.Substring(tags[property].Start, tags[property].End - tags[property].Start));
                if (value is null) continue;
                switch (tags[property].LocalName)
                {
                    case "pos": position = value; break;
                    case "numFmt": rule = rule with { Format = value }; break;
                    case "numStart" when int.TryParse(value, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int start): rule = rule with { Start = start }; break;
                    case "numRestart": rule = rule with { Restart = value switch { "eachSect" => WordDocumentNoteRestart.EachSection, "eachPage" => WordDocumentNoteRestart.EachPage, _ => WordDocumentNoteRestart.Continuous } }; break;
                }
            }
        }
        return new DocxNoteProperties(position, rule.Format, rule.Start, rule.Restart);
    }

    /// <summary>The w:val of a tag (any prefix), null when it has none.</summary>
    private static string? ValueOf(string tag)
    {
        Match value = Regex.Match(tag, @"\s(?:[A-Za-z_][\w.-]*:)?val\s*=\s*(?:""(?<v>[^""]*)""|'(?<v>[^']*)')");
        return value.Success ? value.Groups["v"].Value : null;
    }

    /// <summary>
    /// A note element (w:footnote / w:endnote, namespace declared on it, as <see cref="DocxLiveBody.Notes"/> holds it): one
    /// paragraph per line, the first starting with the note's own mark, then a space and the text (as Word starts a new note).
    /// </summary>
    public static string NoteXml(WordDocumentNoteKind kind, int noteId, IReadOnlyList<string> lines, DocxNoteStyles styles = default)
    {
        string element = kind == WordDocumentNoteKind.Footnote ? "footnote" : "endnote";
        string mark = kind == WordDocumentNoteKind.Footnote ? "footnoteRef" : "endnoteRef";
        var xml = new StringBuilder();
        xml.Append($"<w:{element} xmlns:w=\"{WordNamespace}\" w:id=\"{noteId}\">");
        IReadOnlyList<string> paragraphs = lines.Count == 0 ? [""] : lines;
        for (int i = 0; i < paragraphs.Count; i++)
        {
            xml.Append("<w:p>");
            if (styles.Text is not null) xml.Append($"<w:pPr><w:pStyle w:val=\"{DocxEditXmlText.EscapeAttribute(styles.Text)}\"/></w:pPr>");
            if (i == 0) xml.Append("<w:r>").Append(MarkProperties(styles.Reference)).Append($"<w:{mark}/></w:r>");
            string text = i == 0 ? " " + paragraphs[i] : paragraphs[i];
            if (text.Length > 0)
                xml.Append("<w:r>").Append(styles.Text is null ? NoteTextRunProperties : "").Append("<w:t xml:space=\"preserve\">")
                   .Append(DocxEditXmlText.Escape(CleanText(text))).Append("</w:t></w:r>");
            xml.Append("</w:p>");
        }
        return xml.Append($"</w:{element}>").ToString();
    }

    /// <summary>The element a story edited by these editors is: a note, or a header / footer part's.</summary>
    internal static bool IsStoryRoot(DocxEditXmlTag tag) => tag.LocalName is "footnote" or "endnote" or "hdr" or "ftr";

    /// <summary>
    /// The note's own paragraphs (its direct children: a table's are not among them), each one's place in the note's XML. Of a header or footer
    /// all that stand in no other paragraph, those in its tables and content controls too: headers are often laid out in a table.
    /// </summary>
    internal static List<(int start, int end)> ParagraphSpans(string noteXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(noteXml);
        int root = tags.FindIndex(tag => IsStoryRoot(tag) && tag.Kind == DocxEditXmlTagKind.Open);
        if (root < 0) return [];
        if (tags[root].LocalName is "hdr" or "ftr")
        {
            var spans = new List<(int start, int end)>();
            for (int i = root + 1; i < tags.Count; i++)
            {
                if (tags[i].LocalName != "p" || tags[i].Prefix != tags[root].Prefix || tags[i].Kind == DocxEditXmlTagKind.Close) continue;
                int close = DocxEditXmlTags.CloseOf(tags, i);
                spans.Add((tags[i].Start, tags[close].End));
                i = close;
            }
            return spans;
        }
        return DocxEditXmlTags.ChildrenOf(tags, root).Where(child => tags[child].LocalName == "p")
            .Select(child => (tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End)).ToList();
    }

    /// <summary>
    /// The texts of the note's own paragraphs, as the offsets of <see cref="DocxParagraphEditNote"/> count them (the space after the mark too);
    /// a field that is one character is <see cref="DocxNoteFields.FieldCharacter"/>;
    /// null for one the editor does not model (an end of a field over several paragraphs that is no range of text, a tracked deletion): only that paragraph is not edited.
    /// </summary>
    public static string?[] ParagraphTexts(string noteXml)
    {
        List<(int start, int end)> spans = ParagraphSpans(noteXml);
        HashSet<int> refused = DocxNoteFields.NotEditedIn(noteXml, spans);
        return spans.Select((span, i) =>
        {
            if (refused.Contains(i)) return null;
            try { return DocxNoteFields.TextOf(noteXml.Substring(span.start, span.end - span.start)); }
            catch (DocxEditRefusedException) { return null; }
        }).ToArray();
    }

    /// <summary>Whether nothing lies between the paragraphs <paramref name="first"/>..<paramref name="last"/>: no table, no cell's or content control's edge, no mark.</summary>
    internal static bool AreTogether(string noteXml, List<(int start, int end)> spans, int first, int last)
    {
        for (int i = first + 1; i <= last && i < spans.Count; i++)
            if (!string.IsNullOrWhiteSpace(noteXml.Substring(spans[i - 1].end, spans[i].start - spans[i - 1].end))) return false;
        return true;
    }

    /// <summary>
    /// The paragraphs <paramref name="first"/>..<paramref name="last"/> each as <paramref name="edit"/> makes it, one for one; what lies between stays. A header's over cells and
    /// content controls too (<paramref name="which"/>: which, cells may be selected); a note's tables have their paragraphs not among a note's, so it is refused there.
    /// </summary>
    internal static string EditEach(string noteXml, int first, int last, List<int> which, Func<IReadOnlyList<string>, IReadOnlyList<string>> edit)
    {
        List<(int start, int end)> spans = ParagraphSpans(noteXml);
        if (first < 0 || last < first || last >= spans.Count) throw new DocxEditRefusedException($"The note has no paragraphs {first} to {last}.");
        if (!IsHeaderFooter(noteXml) && !AreTogether(noteXml, spans, first, last)) throw new DocxEditRefusedException("Something that is not text lies between the note's paragraphs.");
        List<(int start, int end)> taken = which.ConvertAll(paragraph => spans[paragraph]);
        IReadOnlyList<string> edited = edit(taken.ConvertAll(span => noteXml.Substring(span.start, span.end - span.start)));
        return DocxTableEditor.Splice(noteXml, [.. taken.Select((span, i) => (span.start, span.end, edited[i]))]);
    }

    /// <summary>Whether the story is a header or a footer, no note.</summary>
    internal static bool IsHeaderFooter(string storyXml) => DocxEditXmlTags.Read(storyXml).Find(IsStoryRoot) is { LocalName: "hdr" or "ftr" };

    /// <summary>
    /// For each of the paragraphs <paramref name="first"/>..<paramref name="last"/> the cell it is in and the outermost table around that (their places in the XML; -1: none).
    /// </summary>
    internal static List<(int Cell, int Table)> PlacesOf(string storyXml, List<(int start, int end)> spans, int first, int last)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(storyXml);
        int root = tags.FindIndex(IsStoryRoot);
        var open = new List<(int Close, bool IsCell, bool IsTable)>();
        var places = new List<(int Cell, int Table)>();
        var starts = new List<int>();
        for (int i = root + 1, paragraph = first; i < tags.Count && paragraph <= last; i++)
        {
            if (tags[i].Kind == DocxEditXmlTagKind.Close) continue;
            while (open.Count > 0 && open[open.Count - 1].Close < i) { open.RemoveAt(open.Count - 1); starts.RemoveAt(starts.Count - 1); }
            if (tags[i].Start == spans[paragraph].start)
            {
                int cell = open.FindLastIndex(one => one.IsCell), table = open.FindIndex(one => one.IsTable);
                places.Add((cell < 0 ? -1 : starts[cell], table < 0 ? -1 : starts[table]));
                paragraph++;
                i = DocxEditXmlTags.CloseOf(tags, i);
            }
            else if (tags[i].Kind == DocxEditXmlTagKind.Open)
            {
                if (tags[i].LocalName == "p") { i = DocxEditXmlTags.CloseOf(tags, i); continue; }
                open.Add((DocxEditXmlTags.CloseOf(tags, i), tags[i].LocalName == "tc", tags[i].LocalName == "tbl"));
                starts.Add(tags[i].Start);
            }
        }
        return places;
    }

    /// <summary>
    /// The note with the paragraphs <paramref name="first"/>..<paramref name="last"/> changed by <paramref name="edit"/>; refused when
    /// the note has no such paragraphs, or anything but paragraphs lies between them.
    /// </summary>
    internal static string EditParagraphs(string noteXml, int first, int last, Func<IReadOnlyList<string>, IReadOnlyList<string>> edit)
    {
        List<(int start, int end)> spans = ParagraphSpans(noteXml);
        if (first < 0 || last < first || last >= spans.Count) throw new DocxEditRefusedException($"The note has no paragraphs {first} to {last}.");
        if (!AreTogether(noteXml, spans, first, last)) throw new DocxEditRefusedException("Something that is not text lies between the note's paragraphs.");
        List<string> paragraphs = spans.GetRange(first, last - first + 1).ConvertAll(span => noteXml.Substring(span.start, span.end - span.start));
        return noteXml.Substring(0, spans[first].start) + string.Concat(edit(paragraphs)) + noteXml.Substring(spans[last].end);
    }

    /// <summary>
    /// The text range of the note's paragraphs replaced (<see cref="DocxParagraphEditor.ReplaceRange"/>), the note's own mark kept out
    /// of it: the mark has no length, so text typed or a paragraph split at the note's start would go into its superscript run or before it.
    /// </summary>
    /// <param name="afterEnd">As <see cref="DocxParagraphEditor"/>'s: a paragraph split off at another's end, in its next style.</param>
    internal static IReadOnlyList<string> ReplaceRange(IReadOnlyList<string> paragraphs, int offset, int endOffset, IReadOnlyList<string> lines, DocxRangePlaces places = default, Func<string, string>? afterEnd = null)
    {
        string gaps = "";
        (string first, string mark) = WithoutOwnMark(paragraphs[0]);
        if (mark.Length == 0) return DocxParagraphEditor.ReplaceRange(paragraphs, ref gaps, offset, endOffset, lines, false, false, afterEnd, places);
        List<string> edited = DocxParagraphEditor.ReplaceRange([first, .. paragraphs.Skip(1)], ref gaps, offset, endOffset, lines, false, false, afterEnd, places);
        edited[0] = WithOwnMark(edited[0], mark);
        return edited;
    }

    /// <summary>The paragraph without the note's own mark, and a run holding the mark ("": none). A mark sharing its run with text is taken out of it, with the run's properties.</summary>
    private static (string paragraph, string mark) WithoutOwnMark(string paragraphXml)
    {
        int at = DocxEditXmlTags.Read(paragraphXml).Where(tag => tag.LocalName is "footnoteRef" or "endnoteRef").Select(tag => tag.Start).DefaultIfEmpty(-1).First();
        if (at < 0) return (paragraphXml, "");
        foreach ((int start, int end, string text) in DocxRunEditor.Runs(paragraphXml))
        {
            if (start > at || at >= end) continue;
            string run = paragraphXml.Substring(start, end - start);
            if (text.Length == 0) return (paragraphXml.Substring(0, start) + paragraphXml.Substring(end), run);
            List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
            string mark = run.Substring(0, tags[0].End), rest = run;
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            {
                (int from, int to) = (tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End);
                if (tags[child].LocalName is "rPr") mark += run.Substring(from, to - from);
                else if (from == at - start) { mark += run.Substring(from, to - from); rest = run.Substring(0, from) + run.Substring(to); }
            }
            return (paragraphXml.Substring(0, start) + rest + paragraphXml.Substring(end), mark + $"</{tags[0].Name}>");
        }
        return (paragraphXml, "");
    }

    /// <summary>The paragraph with the note's own mark as its first content, after its properties.</summary>
    private static string WithOwnMark(string paragraphXml, string mark)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty)
        {
            int slash = paragraphXml.LastIndexOf('/', tags[0].End - 1);
            return paragraphXml.Substring(0, slash) + ">" + mark + $"</{tags[0].Name}>";
        }
        int insertAt = tags[0].End;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (tags[child].LocalName == "pPr") insertAt = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
        return paragraphXml.Insert(insertAt, mark);
    }

    /// <summary>Characters XML 1.0 cannot hold (§2.2) dropped; a tab or line break inside a line becomes a space.</summary>
    private static string CleanText(string text)
    {
        var builder = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            if (c is '\t' or '\n' or '\r') { builder.Append(' '); continue; }
            if (c < ' ' || c is '￾' or '￿') continue;
            builder.Append(c);
        }
        return builder.ToString();
    }

    /// <summary>
    /// A note's text as plain lines, one per paragraph (what the note editor shows): its runs' texts, a tab as a space,
    /// the note's own mark and the one space Word puts after it left out.
    /// </summary>
    public static string[] NoteLines(XElement note)
    {
        XNamespace w = note.Name.Namespace;
        var lines = new List<string>();
        foreach (XElement paragraph in note.Descendants(w + "p"))
        {
            var text = new StringBuilder();
            foreach (XElement element in paragraph.Descendants())
            {
                if (element.Name == w + "t") text.Append(element.Value);
                else if (element.Name == w + "tab") text.Append(' ');
                else if (element.Name == w + "br" || element.Name == w + "cr") text.Append(' ');
            }
            lines.Add(text.ToString());
        }
        if (lines.Count > 0 && lines[0].StartsWith(" ", StringComparison.Ordinal)) lines[0] = lines[0].Substring(1);
        return lines.Count == 0 ? [""] : lines.ToArray();
    }
}
