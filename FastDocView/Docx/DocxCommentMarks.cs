using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// Where text goes beside Word's comments. A comment is w:commentRangeStart, its text, w:commentRangeEnd and a run with
/// w:commentReference; none of the three has a length in the paragraph's text, so one offset is before, between and after them.
/// Measured in Word (scripts/word-comments-probe.ps1): text typed where commented text ends goes after its reference and Enter there
/// leaves the marks on the old line; text typed where it starts goes before the start and Enter there takes the start along; at a comment
/// with no text left, before it. LibreOffice does not let text typed at a mark's edge into it either (sw/source/core/txtnode/ndtxt.cxx
/// SwTextNode::Update: "Bookmarks must never grow to either side"), and goes on after all the comments that end at one place
/// (sw/source/uibase/docvw/AnnotationWin.cxx SwAnnotationWin::MoveCaret, CountFollowing).
/// </summary>
internal static class DocxCommentMarks
{
    /// <summary>Quick test: false when the paragraph has no comment marks.</summary>
    public static bool MayHold(string paragraphXml) => paragraphXml.IndexOf("commentR", StringComparison.Ordinal) >= 0;

    /// <summary>Whether [start, end) holds a comment's reference mark.</summary>
    public static bool HoldsReference(string xml, int start, int end) => xml.IndexOf("commentReference", start, end - start, StringComparison.Ordinal) >= 0;

    /// <summary>
    /// Where in the XML, between two of the paragraph's children, text put at <paramref name="offset"/> of its text goes: after the last
    /// comment that ends there, else before the first that starts there. -1 when no comment has its edge there (a link's inside too).
    /// </summary>
    public static int PlaceAt(string paragraphXml, int offset) => PlaceAt(paragraphXml, offset, out _);

    /// <param name="textEnd">Where the child whose text ends at the offset ends; -1 at the paragraph's start.</param>
    private static int PlaceAt(string xml, int offset, out int textEnd)
    {
        textEnd = -1;
        if (!MayHold(xml)) return -1;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return -1;
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        var between = new List<int>();      // the children without text at the offset
        int at = 0, run = 0;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName == "pPr") continue;
            int end = tags[DocxEditXmlTags.CloseOf(tags, child)].End, length = 0;
            for (; run < runs.Count && runs[run].start < end; run++) length += runs[run].text.Length;
            if (length == 0)
            {
                if (at == offset) between.Add(child);
                continue;
            }
            if (at >= offset) break;
            at += length;
            if (at > offset) return -1;
            textEnd = end;
        }
        HashSet<string> started = [], ended = [];
        int afterEnds = -1, beforeStarts = -1;
        foreach (int child in between)
        {
            DocxEditXmlTag tag = tags[child];
            int close = DocxEditXmlTags.CloseOf(tags, child);
            string? ends = null, alone = null;
            if (tag.LocalName == "commentRangeEnd") ended.Add(ends = IdOf(xml, tag));
            if (tag.LocalName == "r")
                for (int i = child + 1; i < close; i++)
                    if (tags[i].LocalName == "commentReference") ends = IdOf(xml, tags[i]);
            // a comment on a place, no text (a reference without a range), at the paragraph's start: the caret there is before it, as Home puts it in LibreOffice
            if (tag.LocalName == "r" && ends is not null && offset == 0 && !started.Contains(ends) && !ended.Contains(ends)) alone = ends;
            if (tag.LocalName == "commentRangeStart" || alone is not null)
            {
                started.Add(alone ?? IdOf(xml, tag));
                if (beforeStarts < 0) beforeStarts = tag.Start;
            }
            else if (ends is not null)
            {
                if (started.Contains(ends)) continue;      // a comment with no text left: the text goes before it
                afterEnds = tags[close].End;
                beforeStarts = -1;
            }
            // something else at the place (a note's mark, a field, a picture): text keeps its side of it
            else if (!DocxParagraphEditor.HoldsNothing(tags, child)) break;
        }
        return beforeStarts >= 0 && afterEnds < 0 ? beforeStarts : afterEnds;
    }

    private static string IdOf(string xml, DocxEditXmlTag tag) => Id.Match(xml, tag.Start, tag.End - tag.Start).Groups["id"].Value;

    private static readonly Regex Id = new(@"\s(?:[A-Za-z_][\w.-]*:)?id\s*=\s*(?:""(?<id>[^""]*)""|'(?<id>[^']*)')", RegexOptions.CultureInvariant);

    /// <summary>
    /// The paragraph with a run to type in at the offset's place and that run's index: an empty run standing there, or a new one with the
    /// look of the text beside it. Null when text typed at the offset goes where it does without comments.
    /// </summary>
    public static (string xml, int runIndex)? WithRunToTypeIn(string paragraphXml, int offset)
    {
        int place = PlaceAt(paragraphXml, offset, out int textEnd);
        if (place < 0 || place == textEnd) return null;
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        int standing = runs.FindIndex(run => (run.end == place || run.start == place) && run.text.Length == 0
            && DocxParagraphEditor.IsEmptyRun(paragraphXml.Substring(run.start, run.end - run.start)));
        return standing >= 0 ? (paragraphXml, standing) : WithNewRun(paragraphXml, place);
    }

    /// <summary>The paragraph with a new empty run at <paramref name="place"/> (<see cref="PlaceAt(string, int)"/>), and its index.</summary>
    public static (string xml, int runIndex) WithNewRun(string paragraphXml, int place)
    {
        string prefix = DocxEditXmlTags.Read(paragraphXml)[0].Prefix;
        string xml = paragraphXml.Insert(place, DocxParagraphEditor.RunWithProperties(prefix, LookAt(paragraphXml, place, prefix)));
        return (xml, DocxRunEditor.Runs(xml).FindIndex(run => run.start == place));
    }

    /// <summary>The run properties text at the place has: those of the text before it, at the paragraph's start of the run after it (one emptied by typing over it too).</summary>
    private static string? LookAt(string xml, int place, string prefix)
    {
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        int run = runs.FindLastIndex(one => one.end <= place && one.text.Length > 0);
        if (run < 0) run = runs.FindIndex(one => one.start >= place && (one.text.Length > 0 || DocxParagraphEditor.IsEmptyRun(xml.Substring(one.start, one.end - one.start))));
        if (run < 0) return null;
        return DocxParagraphEditor.LookBeside(xml, runs[run].start, runs[run].end, prefix);
    }
}
