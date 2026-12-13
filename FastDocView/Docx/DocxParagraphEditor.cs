using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>An edit that changes the paragraphs themselves (docs/EDITING-PLAN.md, step 2b): the block count changes.</summary>
public abstract record DocxParagraphEdit;

/// <summary>
/// Enter: the paragraph is split at <paramref name="Offset"/> of run <paramref name="RunIndex"/> (addressed as in
/// <see cref="DocxRunEdit"/>); the text after it goes to a new paragraph that follows, with the same paragraph properties.
/// </summary>
public sealed record DocxParagraphSplit(int RunIndex, int Offset) : DocxParagraphEdit;

/// <summary>
/// Typing: <paramref name="Length"/> characters of the paragraph's text from <paramref name="Offset"/> replaced by
/// <paramref name="Text"/>. The text is the paragraph's runs' texts one after another (see <see cref="DocxRunEditor.RunTexts"/>);
/// new text joins the run before the place (it takes that run's formatting), at the paragraph's start the first run.
/// <paramref name="ContinuesUndoStep"/>: the editor's typing goes on (the same kind of edit, in the same paragraph, as the
/// one before - VS Code's <c>shouldPushStackElementBetween</c>), so an undo takes this edit back together with the edits
/// before it, one undo step for a run of typed words. In-memory documents only; ignored where it cannot join (another
/// paragraph, an edit in between, after an undo).
/// </summary>
public sealed record DocxParagraphReplaceText(int Offset, int Length, string Text, bool ContinuesUndoStep = false) : DocxParagraphEdit;

/// <summary>
/// Backspace at the start of the next paragraph: the paragraph and the next one become one, with this paragraph's properties.
/// Body-level markup between them (a bookmark's end, ...) is kept, after the joined paragraph.
/// </summary>
public sealed record DocxParagraphJoinNext : DocxParagraphEdit;

/// <summary>
/// Paste, or typing over a selection: the text from <paramref name="Offset"/> of this paragraph to <paramref name="EndOffset"/>
/// of paragraph <paramref name="EndBlock"/> becomes <paramref name="Lines"/>, one paragraph per line (the first line joins
/// the text before, the last the text after). One change of the body: one undo step, one journal record. Body-level
/// markup between the paragraphs (kind Other, no content) is kept, after the new paragraphs.
/// </summary>
public sealed record DocxParagraphReplaceRange(int Offset, int EndBlock, int EndOffset, string[] Lines) : DocxParagraphEdit;

/// <summary>
/// Splits and joins paragraphs by splicing their XML (the bytes an edit does not touch stay as they were).
/// The paragraph's direct children go to one side by position; its properties (<c>w:pPr</c>) are copied to both
/// sides of a split, and the joined paragraph keeps the first paragraph's (as a browser editor does; Word's own rule
/// for which paragraph mark survives was not checked in a source). A side left without a run gets an empty run with
/// its neighbour's properties, so it can be typed into. Refused (<see cref="DocxEditRefusedException"/>): a paragraph
/// that ends a section (<c>w:sectPr</c> in its properties) in a join, as the section break would be lost or moved.
/// </summary>
public static class DocxParagraphEditor
{
    /// <summary>The paragraph's text: its runs' texts one after another (the offsets <see cref="DocxParagraphReplaceText"/> counts).</summary>
    public static string Text(string paragraphXml) => string.Concat(DocxRunEditor.RunTexts(paragraphXml));

    /// <summary>
    /// The run and offset in it for <paramref name="textOffset"/> of the paragraph's text: the run the place ends (the one
    /// typing there continues), at the paragraph's start the first run. (0, 0) for a paragraph without runs.
    /// </summary>
    public static (int runIndex, int offset) RunAt(string paragraphXml, int textOffset)
    {
        IReadOnlyList<string> runs = DocxRunEditor.RunTexts(paragraphXml);
        int total = runs.Sum(r => r.Length);
        if (textOffset < 0 || textOffset > total) throw new ArgumentOutOfRangeException(nameof(textOffset), $"Offset {textOffset} is outside the paragraph's {total} characters.");
        int start = 0;
        for (int run = 0; run < runs.Count; run++)
        {
            int end = start + runs[run].Length;
            if (textOffset <= end && (textOffset > start || run == 0)) return (run, textOffset - start);
            start = end;
        }
        return runs.Count == 0 ? (0, 0) : (runs.Count - 1, runs[runs.Count - 1].Length);
    }

    /// <summary>The paragraph with <paramref name="length"/> characters from <paramref name="offset"/> replaced by <paramref name="text"/>.</summary>
    public static string ReplaceText(string paragraphXml, int offset, int length, string text)
    {
        IReadOnlyList<string> runs = DocxRunEditor.RunTexts(paragraphXml);
        int total = runs.Sum(r => r.Length);
        if (offset < 0 || length < 0 || offset + length > total)
            throw new ArgumentOutOfRangeException(nameof(length), $"Range {offset}+{length} is outside the paragraph's {total} characters.");
        string xml = paragraphXml;
        if (length > 0)
        {
            var starts = new int[runs.Count];
            for (int run = 1; run < runs.Count; run++) starts[run] = starts[run - 1] + runs[run - 1].Length;
            for (int run = runs.Count - 1; run >= 0; run--)        // from the end, so the earlier runs' offsets hold
            {
                int from = Math.Max(offset, starts[run]), to = Math.Min(offset + length, starts[run] + runs[run].Length);
                if (from < to) xml = DocxRunEditor.Apply(xml, new DocxRunDeleteText(run, from - starts[run], to - from));
            }
        }
        if (text.Length == 0) return xml;
        (int runIndex, int within) = RunAt(xml, offset);
        return DocxRunEditor.Apply(xml, new DocxRunInsertText(runIndex, within, text));
    }

    /// <summary>The paragraph's two halves: the text before the place, and the text from it on.</summary>
    public static (string first, string second) Split(string paragraphXml, int runIndex, int offset)
    {
        IReadOnlyList<string> runTexts = DocxRunEditor.RunTexts(paragraphXml);
        string xml = paragraphXml;
        int boundaryRun;                    // the first run of the second half
        if (runTexts.Count == 0)
        {
            if (runIndex != 0 || offset != 0) throw new ArgumentOutOfRangeException(nameof(runIndex), "The paragraph has no runs: only its start splits it.");
            boundaryRun = 0;
        }
        else
        {
            if (runIndex < 0 || runIndex >= runTexts.Count) throw new ArgumentOutOfRangeException(nameof(runIndex), $"Run {runIndex} is outside the paragraph's {runTexts.Count} runs.");
            int length = runTexts[runIndex].Length;
            if (offset < 0 || offset > length) throw new ArgumentOutOfRangeException(nameof(offset), $"Offset {offset} is outside the run's {length} characters.");
            if (offset == 0) boundaryRun = runIndex;
            else if (offset == length) boundaryRun = runIndex + 1;
            else
            {
                xml = DocxRunEditor.Apply(xml, new DocxRunSplit(runIndex, offset));
                boundaryRun = runIndex + 1;
            }
        }

        List<DocxEditXmlTag> tags = ParagraphTags(xml);
        DocxEditXmlTag open = tags[0];
        string prefix = open.Prefix;
        string startTag = xml.Substring(0, open.End);
        string closeTag = $"</{open.Name}>";
        if (open.Kind == DocxEditXmlTagKind.Empty)
        {
            startTag = Regex.Replace(startTag, @"\s*/>$", ">");
            string empty = startTag + RunWithProperties(prefix, null) + closeTag;
            return (empty, WithoutParagraphIds(startTag) + RunWithProperties(prefix, null) + closeTag);
        }

        string properties = "";
        var children = new List<(int start, int end, bool isRun, string? runProperties)>();
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            DocxEditXmlTag tag = tags[child];
            int end = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
            if (tag.LocalName == "pPr" && tag.Prefix == prefix) { properties = xml.Substring(tag.Start, end - tag.Start); continue; }
            bool isRun = tag.LocalName == "r" && tag.Prefix == prefix;
            children.Add((tag.Start, end, isRun, isRun ? RunPropertiesOf(xml.Substring(tag.Start, end - tag.Start)) : null));
        }

        // The boundary in the children: before the boundary run, or (past the last run) after the last child.
        int boundaryChild = children.Count;
        int runsSeen = 0;
        for (int i = 0; i < children.Count; i++)
        {
            if (!children[i].isRun) continue;
            if (runsSeen == boundaryRun) { boundaryChild = i; break; }
            runsSeen++;
        }
        var before = children.Take(boundaryChild).ToList();
        var after = children.Skip(boundaryChild).ToList();
        // The first half ends where the paragraph went on: content without length (a bookmark end, a proofing mark) after
        // the last run before the boundary stays with the first half only when the boundary is past every run.
        string Content(List<(int start, int end, bool isRun, string? runProperties)> side)
            => string.Concat(side.Select(c => xml.Substring(c.start, c.end - c.start)));
        string? lastRunPropertiesBefore = before.LastOrDefault(c => c.isRun).runProperties;
        string? firstRunPropertiesAfter = after.FirstOrDefault(c => c.isRun).runProperties;
        string firstContent = Content(before);
        string secondContent = Content(after);
        if (!before.Any(c => c.isRun)) firstContent += RunWithProperties(prefix, firstRunPropertiesAfter);
        if (!after.Any(c => c.isRun)) secondContent = RunWithProperties(prefix, lastRunPropertiesBefore) + secondContent;

        string first = startTag + WithoutSectionBreak(properties) + firstContent + closeTag;
        string second = WithoutParagraphIds(startTag) + properties + secondContent + closeTag;
        return (first, second);
    }

    /// <summary>
    /// The paragraphs that replace <paramref name="paragraphs"/> (in order) when the text from <paramref name="offset"/> of
    /// the first to <paramref name="endOffset"/> of the last becomes <paramref name="lines"/>: joined, replaced, split
    /// again at each line, with the same rules as <see cref="Join"/>, <see cref="ReplaceText"/> and <see cref="Split"/>.
    /// </summary>
    public static List<string> ReplaceRange(IReadOnlyList<string> paragraphs, int offset, int endOffset, IReadOnlyList<string> lines)
    {
        if (paragraphs.Count == 0) throw new ArgumentException("No paragraphs to replace.", nameof(paragraphs));
        if (lines.Count == 0) throw new ArgumentException("No lines: an empty replacement is one empty line.", nameof(lines));
        // Each paragraph's part of the range deleted on its own, then all joined in one pass: the same XML as joining
        // first and deleting after (a deletion stays inside its runs), in time linear in the range (a select-all delete).
        int last = paragraphs.Count - 1;
        var trimmed = new string[paragraphs.Count];
        for (int i = 0; i <= last; i++)
        {
            int length = Text(paragraphs[i]).Length;
            int from = i == 0 ? offset : 0, to = i == last ? endOffset : length;
            if (from < 0 || to > length || to < from)
                throw new ArgumentOutOfRangeException(nameof(endOffset), $"Range {from}..{to} is outside paragraph {i}'s {length} characters.");
            trimmed[i] = from == to ? paragraphs[i] : ReplaceText(paragraphs[i], from, to - from, "");
        }
        string current = JoinAll(trimmed);
        if (lines[0].Length > 0) current = ReplaceText(current, offset, 0, lines[0]);
        var result = new List<string>();
        int at = offset + lines[0].Length;
        for (int i = 1; i < lines.Count; i++)
        {
            (int run, int runOffset) = RunAt(current, at);
            (string first, string second) = Split(current, run, runOffset);
            result.Add(first);
            current = lines[i].Length > 0 ? ReplaceText(second, 0, 0, lines[i]) : second;
            at = lines[i].Length;
        }
        result.Add(current);
        return result;
    }

    /// <summary>The two paragraphs as one: <paramref name="firstXml"/>'s start tag and properties, then both paragraphs' content.</summary>
    public static string Join(string firstXml, string secondXml) => JoinAll([firstXml, secondXml]);

    /// <summary>
    /// The paragraphs as one, as <see cref="Join"/> one after another would make it, each paragraph read once: the first's
    /// start tag and properties, then every paragraph's content.
    /// </summary>
    public static string JoinAll(IReadOnlyList<string> paragraphs)
    {
        if (paragraphs.Count == 1) return paragraphs[0];
        List<DocxEditXmlTag> firstTags = ParagraphTags(paragraphs[0]);
        if (SectionBreakOf(paragraphs[0], firstTags))
            throw new DocxEditRefusedException("Paragraphs that end a section are not joined yet (the section break would move).");
        var content = new StringBuilder();
        for (int i = 1; i < paragraphs.Count; i++)
        {
            string secondXml = paragraphs[i];
            List<DocxEditXmlTag> secondTags = ParagraphTags(secondXml);
            if (SectionBreakOf(secondXml, secondTags))
                throw new DocxEditRefusedException("Paragraphs that end a section are not joined yet (the section break would move).");
            if (secondTags[0].Kind == DocxEditXmlTagKind.Empty) continue;
            foreach (int child in DocxEditXmlTags.ChildrenOf(secondTags, 0))
            {
                if (secondTags[child].LocalName == "pPr" && secondTags[child].Prefix == secondTags[0].Prefix) continue;
                content.Append(secondXml, secondTags[child].Start, secondTags[DocxEditXmlTags.CloseOf(secondTags, child)].End - secondTags[child].Start);
            }
        }
        string firstXml = paragraphs[0];
        DocxEditXmlTag firstOpen = firstTags[0];
        string first = firstXml;
        if (firstOpen.Kind == DocxEditXmlTagKind.Empty) first = Regex.Replace(firstXml, @"\s*/>$", ">") + $"</{firstOpen.Name}>";
        if (content.Length == 0) return first;
        int closeAt = first.LastIndexOf("</", StringComparison.Ordinal);
        return first.Substring(0, closeAt) + content + first.Substring(closeAt);
    }

    private static List<DocxEditXmlTag> ParagraphTags(string xml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
        if (tags.Count == 0 || tags[0].LocalName != "p" || tags[0].Kind == DocxEditXmlTagKind.Close)
            throw new DocxEditRefusedException("Only paragraphs are split or joined.");
        return tags;
    }

    private static bool SectionBreakOf(string xml, List<DocxEditXmlTag> tags)
    {
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return false;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != "pPr") continue;
            return DocxEditXmlTags.ChildrenOf(tags, child).Any(grandchild => tags[grandchild].LocalName == "sectPr");
        }
        return false;
    }

    /// <summary>The paragraph properties without a section break: only the last paragraph of a section carries it (ECMA-376 Part 1, sectPr).</summary>
    private static string WithoutSectionBreak(string properties)
    {
        if (properties.Length == 0) return properties;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(properties);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return properties;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName != "sectPr") continue;
            int end = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
            return properties.Substring(0, tags[child].Start) + properties.Substring(end);
        }
        return properties;
    }

    /// <summary>
    /// The new paragraph's start tag without the ids Word gives each paragraph (<c>w14:paraId</c>, <c>w14:textId</c>, unique in
    /// the document per [MS-DOCX]; section not checked, from memory) - a copy would repeat them; they are optional.
    /// </summary>
    private static string WithoutParagraphIds(string startTag)
        => Regex.Replace(startTag, @"\s+[A-Za-z0-9_]+:(paraId|textId)\s*=\s*(""[^""]*""|'[^']*')", "");

    private static string? RunPropertiesOf(string run)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return null;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (tags[child].LocalName == "rPr")
                return run.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
        return null;
    }

    private static string RunWithProperties(string prefix, string? runProperties) => $"<{prefix}r>{runProperties}</{prefix}r>";
}
