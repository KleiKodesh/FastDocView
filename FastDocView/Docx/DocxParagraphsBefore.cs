using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The paragraphs of the body before a place, one after another backwards, whatever cell or content control each is in: read back from the place in pieces, so the work
/// is the paragraphs asked for, not the table or the document above. (Those of a text box are part of the paragraph that holds it.) LibreOffice does: a step to the text
/// node before (sw/source/core/doc/docnum.cxx SwDoc::SearchNumRule, sw::GotoPrevLayoutTextFrame).
/// </summary>
internal static class DocxParagraphsBefore
{
    private const int FirstPiece = 4096, LargestPiece = 1 << 20;

    /// <param name="read">Bytes of the body by start and length.</param>
    /// <param name="bodyStart">Where the body's first block starts.</param>
    public static IEnumerable<string> In(Func<long, long, byte[]> read, long bodyStart, long before)
    {
        byte[] held = [];
        int at = 0, end = -1, depth = 0, piece = FirstPiece;      // looked at down to held[at]; the paragraph open backwards ends at held[end]
        long start = before;                                       // held[0] in the body
        while (true)
        {
            at = at == 0 ? -1 : Array.LastIndexOf(held, (byte)'<', at - 1);
            if (at < 0)
            {
                if (start <= bodyStart) yield break;
                int more = (int)Math.Min(piece, start - bodyStart), kept = end >= 0 ? end : Math.Max(0, Array.IndexOf(held, (byte)'<') is var tag and >= 0 ? tag : held.Length);
                // what was looked at and holds no start of a tag not yet seen is dropped, but for the tail of a tag that starts in the piece before
                byte[] grown = new byte[more + kept];
                start -= more;
                read(start, more).CopyTo(grown, 0);
                Array.Copy(held, 0, grown, more, kept);
                (held, at) = (grown, more);
                if (end >= 0) end += more;
                piece = Math.Min(LargestPiece, piece * 2);
                continue;
            }
            bool isClose = held.AsSpan(at).StartsWith("</w:p"u8), isOpen = !isClose && held.AsSpan(at).StartsWith("<w:p"u8);
            int name = at + (isClose ? 5 : 4);
            if (!isClose && !isOpen || name >= held.Length || held[name] is not ((byte)'>' or (byte)'/' or (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n')) continue;
            int tagEnd = DocxParagraphText.TagEnd(held, name);
            if (tagEnd < 0) yield break;
            if (isClose) { if (depth++ == 0) end = tagEnd + 1; continue; }
            bool isEmpty = held[tagEnd - 1] == '/';
            if (isEmpty ? depth > 0 : --depth > 0) continue;
            if (depth < 0) yield break;      // the place is inside this one: not a place between paragraphs
            yield return Encoding.UTF8.GetString(held, at, (isEmpty ? tagEnd + 1 : end) - at);
            end = -1;
        }
    }

    /// <summary>
    /// Whether a paragraph holds a character as LibreOffice counts them (SwTextNode::Len): text, a tab, a line break, a field, a note's mark, a picture in the line. Not a page or
    /// column break (a property of the paragraph there) nor a picture anchored beside the text.
    /// </summary>
    public static bool HoldsContent(string paragraphXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(paragraphXml);
        for (int i = 1; i < tags.Count; i++)
        {
            DocxEditXmlTag tag = tags[i];
            if (tag.Kind == DocxEditXmlTagKind.Close) continue;
            switch (tag.LocalName)
            {
                case "pPr" or "rPr" or "anchor":
                    if (tag.Kind == DocxEditXmlTagKind.Open) i = DocxEditXmlTags.CloseOf(tags, i);
                    break;
                case "t" or "delText":
                    if (tag.Kind == DocxEditXmlTagKind.Open && i + 1 < tags.Count && tags[i + 1].Start > tag.End) return true;
                    break;
                case "br":
                    if (DocxTableText.ValueOf(paragraphXml, tag, "type") is not ("page" or "column")) return true;
                    break;
                case "pict":
                    int close = tag.Kind == DocxEditXmlTagKind.Open ? DocxEditXmlTags.CloseOf(tags, i) : i;
                    if (paragraphXml.IndexOf("position:absolute", tag.Start, tags[close].End - tag.Start, StringComparison.Ordinal) < 0) return true;
                    i = close;
                    break;
                case "tab" or "ptab" or "cr" or "sym" or "noBreakHyphen" or "softHyphen" or "fldChar" or "fldSimple" or "footnoteReference" or "endnoteReference" or "commentReference" or "inline" or "object" or "oMath":
                    return true;
            }
        }
        return false;
    }
}
