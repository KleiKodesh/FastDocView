using System.Text.RegularExpressions;
using System.Text;
using System.Xml.Linq;

namespace FastDocView.Docx;

/// <summary>
/// Insert a footnote (Word's Ctrl+Alt+F): a reference at <paramref name="Offset"/> of the paragraph's text and a new note
/// with one empty paragraph that starts with the note's own mark. One splice of the paragraph plus the new note: one undo step.
/// </summary>
public sealed record DocxParagraphInsertNote(int Offset) : DocxParagraphEdit;

/// <summary>
/// The text of the note referenced <paramref name="Ordinal"/>-th in the paragraph (counting footnote and endnote references
/// in body order, from 0) becomes <paramref name="Lines"/>, one note paragraph per line, as plain text: the note's own mark
/// stays first. A note's own formatting is not kept. One undo step; the body is not touched.
/// </summary>
/// <paramref name="ExpectedNoteId"/> (not journaled): the note the editor was opened on; refused when the reference now
/// points at another note (an edit elsewhere moved the references meanwhile). -1: not checked.
public sealed record DocxParagraphSetNoteText(int Ordinal, string[] Lines, int ExpectedNoteId = -1) : DocxParagraphEdit;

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
