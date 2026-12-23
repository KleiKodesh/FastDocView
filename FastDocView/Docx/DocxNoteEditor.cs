using System.Text.RegularExpressions;
using System.Text;
using System.Xml.Linq;

namespace FastDocView.Docx;

/// <summary>
/// Insert a footnote (Word's Ctrl+Alt+F) or an endnote (Ctrl+Alt+D): a reference at <paramref name="Offset"/> of the paragraph's
/// text and a new note with one empty paragraph that starts with the note's own mark. One splice of the paragraph plus the new
/// note: one undo step.
/// </summary>
public sealed record DocxParagraphInsertNote(int Offset, WordDocumentNoteKind Kind = WordDocumentNoteKind.Footnote) : DocxParagraphEdit;

/// <summary>
/// Word's "Footnote and Endnote" dialog, "Apply changes to" the whole document or, with <see cref="Sections"/>, some sections: their
/// w:footnotePr / w:endnotePr (CT_FtnProps / CT_EdnProps, ECMA-376 Part 1 §17.11.11 numFmt, §17.11.20 numStart, §17.11.19 numRestart, §17.11.21
/// pos) become these values, the others stay; settings.xml gets the first section's when it is among them. One undo step. The block given with it
/// is not used. <paramref name="Position"/>: a footnote's pageBottom / beneathText, an endnote's sectEnd / docEnd (settings.xml's
/// only, so always the whole document's: Word ignores a section's); <paramref name="Format"/>: an ST_NumberFormat name.
/// </summary>
public sealed record DocxSetNoteProperties(WordDocumentNoteKind Kind, string Position, string Format, int Start, WordDocumentNoteRestart Restart) : DocxParagraphEdit
{
    /// <summary>Only the sections holding a block from First to Last (a selection: every section it touches; a caret: its own); null: the whole document.</summary>
    public (int First, int Last)? Sections { get; init; }

    /// <summary>The position Word uses when a section names none (footnotes at the page's bottom, endnotes at the document's end).</summary>
    public static string DefaultPosition(WordDocumentNoteKind kind) => kind == WordDocumentNoteKind.Footnote ? "pageBottom" : "docEnd";

    /// <summary>Values Word can set: the positions of the kind (ST_FtnPos / ST_EdnPos), a start from 0 to 16383 (scripts/word-note-sections.ps1: 16384 is refused).</summary>
    public void ThrowIfInvalid()
    {
        if (Sections is { } blocks && (blocks.First < 0 || blocks.Last < blocks.First)) throw new DocxEditRefusedException("The sections are named by blocks from first to last.");
        bool position = Kind == WordDocumentNoteKind.Footnote ? Position is "pageBottom" or "beneathText" : Position is "sectEnd" or "docEnd";
        if (!position) throw new DocxEditRefusedException($"A {Kind} cannot be placed at '{Position}'.");
        if (Start < 0 || Start > 16383) throw new DocxEditRefusedException("A note's start number is from 0 to 16383.");
        if (Kind == WordDocumentNoteKind.Endnote && Restart == WordDocumentNoteRestart.EachPage) throw new DocxEditRefusedException("Endnotes do not restart on each page.");
        if (string.IsNullOrEmpty(Format) || !Format.All(char.IsLetterOrDigit)) throw new DocxEditRefusedException("A note number format is an ST_NumberFormat name.");
    }

    /// <summary>
    /// Word refuses a start with "each section" / "each page" ("Footnotes or endnotes must start at 1 if numbering is not continuous", in either
    /// order: scripts/word-note-sections.ps1); LibreOffice's dialog sets the field to 1 and disables it (sw/source/ui/misc/docfnote.cxx
    /// SwEndNoteOptionPage::NumCountHdl). So a restart starts at 1.
    /// </summary>
    internal DocxSetNoteProperties AsWordAllows() => Restart == WordDocumentNoteRestart.Continuous ? this : this with { Start = 1 };
}

/// <summary>A note kind's properties (what Word's dialog shows): the numbering and a footnote's place of a section, an endnote's place of the document.</summary>
public sealed record DocxNoteProperties(string Position, string Format, int Start, WordDocumentNoteRestart Restart);

/// <summary>
/// The text of the note referenced <paramref name="Ordinal"/>-th in the paragraph (counting footnote and endnote references
/// in body order, from 0) becomes <paramref name="Lines"/>, one note paragraph per line, as plain text: the note's own mark
/// stays first. A note's own formatting is not kept. One undo step; the body is not touched.
/// </summary>
/// <paramref name="ExpectedNoteId"/> (not journaled): the note the editor was opened on; refused when the reference now
/// points at another note (an edit elsewhere moved the references meanwhile). -1: not checked.
public sealed record DocxParagraphSetNoteText(int Ordinal, string[] Lines, int ExpectedNoteId = -1) : DocxParagraphEdit;

/// <summary>
/// Edits inside the note referenced <paramref name="Ordinal"/>-th in the paragraph, made in order, one undo step: each is a
/// body edit (<see cref="DocxParagraphReplaceRange"/>, <see cref="DocxParagraphFormatRange"/>, <see cref="DocxParagraphSetFormat"/>)
/// whose blocks are the note's own paragraphs, from 0. Everything they do not touch keeps its formatting; the note's own mark
/// stays first whatever is deleted or typed at its start (Word does not let it be typed into). The body is not touched.
/// </summary>
/// <paramref name="ExpectedNoteId"/>: as in <see cref="DocxParagraphSetNoteText"/> (not journaled).
public sealed record DocxParagraphEditNote(int Ordinal, DocxNoteStep[] Steps, int ExpectedNoteId = -1) : DocxParagraphEdit;

/// <summary>One edit of <see cref="DocxParagraphEditNote"/>, from the note's paragraph <paramref name="Paragraph"/> on.</summary>
public sealed record DocxNoteStep(int Paragraph, DocxParagraphEdit Edit);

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
/// "footnote text" size (from memory, not checked in a source).
/// </summary>
public static class DocxNoteEditor
{
    internal const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private const string SuperscriptProperties = "<w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr>";
    private const string NoteTextRunProperties = "<w:rPr><w:sz w:val=\"20\"/><w:szCs w:val=\"20\"/></w:rPr>";

    /// <summary>The element names of a note reference in the body.</summary>
    private static bool IsReference(string localName) => localName is "footnoteReference" or "endnoteReference";

    /// <summary>The reference run Word writes for an auto-numbered note (its prefix that of the paragraph).</summary>
    internal static string ReferenceRun(string prefix, WordDocumentNoteKind kind, int noteId)
    {
        string name = kind == WordDocumentNoteKind.Footnote ? "footnoteReference" : "endnoteReference";
        return $"<{prefix}r>{SuperscriptProperties.Replace("w:", prefix)}<{prefix}{name} {prefix}id=\"{noteId}\"/></{prefix}r>";
    }

    /// <summary>
    /// The paragraph with a reference to note <paramref name="noteId"/> at <paramref name="offset"/> of its text (the offsets
    /// <see cref="DocxParagraphEditor.Text"/> counts): between two runs, or in the middle of a run split there. A paragraph
    /// without runs gets it after its properties.
    /// </summary>
    public static string InsertReference(string paragraphXml, int offset, WordDocumentNoteKind kind, int noteId)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        if (tags.Count == 0 || tags[0].LocalName != "p" || tags[0].Kind == DocxEditXmlTagKind.Close)
            throw new DocxEditRefusedException("Notes are put into paragraphs only.");
        string prefix = tags[0].Prefix;
        string reference = ReferenceRun(prefix, kind, noteId);
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        int total = runs.Sum(r => r.text.Length);
        if (offset < 0 || offset > total) throw new DocxPlaceOutsideParagraphException(nameof(offset), $"Offset {offset} is outside the paragraph's {total} characters.");
        if (runs.Count == 0)
        {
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
        if (links.Count > 0 && DocxLinks.OutsideAt(links, DocxParagraphEditor.RunAt(paragraphXml, offset).runIndex, offset, typedOver: false) is >= 0 and var beside)
            return paragraphXml.Insert(beside, reference);
        if (offset == 0) return paragraphXml.Substring(0, runs[0].start) + reference + paragraphXml.Substring(runs[0].start);
        int at = 0;
        foreach ((int start, int end, string text) in runs)
        {
            if (offset <= at + text.Length && offset > at)
            {
                int within = offset - at;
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

    private static bool HoldsReference(string xml, int start, int end) =>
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
    /// w:footnotePr / w:endnotePr made <paramref name="properties"/>; the block as it is when the section has these values already. The old element
    /// of the kind goes, the new one is put where CT_SectPr's order puts it - after the header / footer references, w:footnotePr before
    /// w:endnotePr (ECMA-376 Part 1 §17.6.17; LibreOffice writes the same order, sw/source/filter/ww8/docxattributeoutput.cxx StartSection
    /// aOrder). Its children as Word writes them (<see cref="NotePropertiesXml"/>); with none left there is no element. An endnote's place is
    /// not the section's: a w:pos another program left there stays as it is. Null when the block holds no w:sectPr.
    /// </summary>
    public static string? WithNoteProperties(string blockXml, DocxSetNoteProperties properties)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        int section = tags.FindIndex(t => t.LocalName == "sectPr" && t.Kind != DocxEditXmlTagKind.Close);
        if (section < 0) return null;
        string own = ElementName(properties.Kind);
        DocxNoteProperties has = NotePropertiesOf(blockXml, properties.Kind)!;
        if (properties.Kind == WordDocumentNoteKind.Endnote) properties = properties with { Position = has.Position };
        if (has == new DocxNoteProperties(properties.Position, properties.Format, properties.Start, properties.Restart)) return blockXml;
        DocxEditXmlTag sectPr = tags[section];
        if (sectPr.Kind == DocxEditXmlTagKind.Empty)
        {
            string made = NotePropertiesXml(sectPr.Prefix, properties);
            return blockXml.Substring(0, blockXml.LastIndexOf('/', sectPr.End - 1)) + ">" + made + $"</{sectPr.Name}>" + blockXml.Substring(sectPr.End);
        }
        string[] before = properties.Kind == WordDocumentNoteKind.Footnote ? ["headerReference", "footerReference"] : ["headerReference", "footerReference", "footnotePr"];
        int insertAt = sectPr.End;
        string old = "";
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
        {
            int end = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
            if (tags[child].LocalName == own) old = blockXml.Substring(tags[child].Start, end - tags[child].Start);
            else if (before.Contains(tags[child].LocalName)) insertAt = end;
        }
        string element = NotePropertiesXml(sectPr.Prefix, properties, old);
        // the old one taken out where it stood, the new one placed by the order (an old one out of order, from another writer, is not kept there)
        var result = new StringBuilder(blockXml).Insert(insertAt, element);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section).AsEnumerable().Reverse())
            if (tags[child].LocalName == own)
                result.Remove(tags[child].Start + (tags[child].Start >= insertAt ? element.Length : 0), tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
        return result.ToString();
    }

    /// <summary>
    /// settings.xml's w:footnotePr / w:endnotePr (<paramref name="settingXml"/>, its namespace declared on it; null: none) with these values, its
    /// list of the separators kept after them (CT_FtnDocProps / CT_EdnDocProps); as it is when it has them already, null when nothing is left.
    /// </summary>
    internal static string? WithSettingsNoteProperties(string? settingXml, DocxSetNoteProperties properties)
    {
        if (SettingsNotePropertiesOf(settingXml, properties.Kind) == new DocxNoteProperties(properties.Position, properties.Format, properties.Start, properties.Restart)) return settingXml;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(settingXml ?? "");
        string prefix = tags.Count > 0 && tags[0].Prefix.Length > 0 ? tags[0].Prefix : "w:";
        string made = NotePropertiesXml(prefix, properties, settingXml ?? "");
        return made.Length == 0 ? null : made.Insert(made.IndexOf('>'), $" xmlns:{prefix.TrimEnd(':')}=\"{WordNamespace}\"");
    }

    /// <summary>The values settings.xml's w:footnotePr / w:endnotePr holds (<see cref="NotePropertiesOf"/>).</summary>
    internal static DocxNoteProperties SettingsNotePropertiesOf(string? settingXml, WordDocumentNoteKind kind) =>
        NotePropertiesOf("<w:sectPr>" + settingXml + "</w:sectPr>", kind)!;

    internal static string ElementName(WordDocumentNoteKind kind) => kind == WordDocumentNoteKind.Footnote ? "footnotePr" : "endnotePr";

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

    /// <summary>
    /// The w:footnotePr / w:endnotePr element of <paramref name="properties"/>, only the values that are not the kind's default, as Word writes it
    /// (scripts/word-note-sections.ps1: w:pos, w:numFmt, w:numStart, w:numRestart; an endnote's "decimal" is written, its default is lower roman);
    /// "" when nothing is left. From the element there was (<paramref name="old"/>) an unchanged number format
    /// stays as it stands (a custom one's w:format) and the list of the separators is kept.
    /// </summary>
    internal static string NotePropertiesXml(string prefix, DocxSetNoteProperties properties, string old = "")
    {
        string format = $"<{prefix}numFmt {prefix}val=\"{properties.Format}\"/>";
        var list = new StringBuilder();
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(old);
        if (tags.Count > 0 && tags[0].Kind == DocxEditXmlTagKind.Open)
            foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            {
                string xml = old.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
                if (tags[child].LocalName is "footnote" or "endnote") list.Append(xml);
                else if (tags[child].LocalName == "numFmt" && ValueOf(xml) == properties.Format) format = xml;
            }
        string name = ElementName(properties.Kind);
        var inner = new StringBuilder();
        if (properties.Position != DocxSetNoteProperties.DefaultPosition(properties.Kind)) inner.Append($"<{prefix}pos {prefix}val=\"{properties.Position}\"/>");
        if (properties.Format != WordDocumentNoteNumberRule.Default(properties.Kind).Format) inner.Append(format);
        if (properties.Start != 1) inner.Append($"<{prefix}numStart {prefix}val=\"{properties.Start.ToString(System.Globalization.CultureInfo.InvariantCulture)}\"/>");
        if (properties.Restart != WordDocumentNoteRestart.Continuous)
            inner.Append($"<{prefix}numRestart {prefix}val=\"{(properties.Restart == WordDocumentNoteRestart.EachPage ? "eachPage" : "eachSect")}\"/>");
        inner.Append(list);
        return inner.Length == 0 ? "" : $"<{prefix}{name}>{inner}</{prefix}{name}>";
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
    public static string NoteXml(WordDocumentNoteKind kind, int noteId, IReadOnlyList<string> lines)
    {
        string element = kind == WordDocumentNoteKind.Footnote ? "footnote" : "endnote";
        string mark = kind == WordDocumentNoteKind.Footnote ? "footnoteRef" : "endnoteRef";
        var xml = new StringBuilder();
        xml.Append($"<w:{element} xmlns:w=\"{WordNamespace}\" w:id=\"{noteId}\">");
        IReadOnlyList<string> paragraphs = lines.Count == 0 ? [""] : lines;
        for (int i = 0; i < paragraphs.Count; i++)
        {
            xml.Append("<w:p>");
            if (i == 0) xml.Append("<w:r>").Append(SuperscriptProperties).Append($"<w:{mark}/></w:r>");
            string text = i == 0 ? " " + paragraphs[i] : paragraphs[i];
            if (text.Length > 0)
                xml.Append("<w:r>").Append(NoteTextRunProperties).Append("<w:t xml:space=\"preserve\">")
                   .Append(DocxEditXmlText.Escape(CleanText(text))).Append("</w:t></w:r>");
            xml.Append("</w:p>");
        }
        return xml.Append($"</w:{element}>").ToString();
    }

    /// <summary>The note's own paragraphs (its direct children: a table's are not among them), each one's place in the note's XML.</summary>
    internal static List<(int start, int end)> ParagraphSpans(string noteXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(noteXml);
        int root = tags.FindIndex(tag => tag.LocalName is "footnote" or "endnote" && tag.Kind == DocxEditXmlTagKind.Open);
        if (root < 0) return [];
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

    /// <summary>
    /// The note with the paragraphs <paramref name="first"/>..<paramref name="last"/> changed by <paramref name="edit"/>; refused when
    /// the note has no such paragraphs, or anything but paragraphs lies between them.
    /// </summary>
    internal static string EditParagraphs(string noteXml, int first, int last, Func<IReadOnlyList<string>, IReadOnlyList<string>> edit)
    {
        List<(int start, int end)> spans = ParagraphSpans(noteXml);
        if (first < 0 || last < first || last >= spans.Count) throw new DocxEditRefusedException($"The note has no paragraphs {first} to {last}.");
        var paragraphs = new List<string>(last - first + 1);
        for (int i = first; i <= last; i++)
        {
            if (i > first && !string.IsNullOrWhiteSpace(noteXml.Substring(spans[i - 1].end, spans[i].start - spans[i - 1].end)))
                throw new DocxEditRefusedException("Something that is not text lies between the note's paragraphs.");
            paragraphs.Add(noteXml.Substring(spans[i].start, spans[i].end - spans[i].start));
        }
        return noteXml.Substring(0, spans[first].start) + string.Concat(edit(paragraphs)) + noteXml.Substring(spans[last].end);
    }

    /// <summary>
    /// The text range of the note's paragraphs replaced (<see cref="DocxParagraphEditor.ReplaceRange"/>), the note's own mark kept out
    /// of it: the mark has no length, so text typed or a paragraph split at the note's start would go into its superscript run or before it.
    /// </summary>
    internal static IReadOnlyList<string> ReplaceRange(IReadOnlyList<string> paragraphs, int offset, int endOffset, IReadOnlyList<string> lines)
    {
        (string first, string mark) = WithoutOwnMark(paragraphs[0]);
        if (mark.Length == 0) return DocxParagraphEditor.ReplaceRange(paragraphs, offset, endOffset, lines);
        List<string> edited = DocxParagraphEditor.ReplaceRange([first, .. paragraphs.Skip(1)], offset, endOffset, lines);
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
