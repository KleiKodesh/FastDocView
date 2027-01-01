using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>An edit that changes the paragraphs themselves (docs/EDITING-PLAN.md, step 2b): the block count changes.</summary>
public abstract record DocxParagraphEdit
{
    /// <summary>
    /// How many of the things that have a place of their own in the paragraph and no length in its text (a picture in the line, a note's mark, a symbol, a content control ...:
    /// <see cref="DocxRangeContent.Item.HasPlace"/>) and stand at the edit's offset are before the caret, or before the start of the range it replaces: text put in goes right behind
    /// that one, a deletion begins there. In LibreOffice each is a character, so its index says the side (sw/source/core/txtnode/ndtxt.cxx SwTextNode::InsertText). More than there are: all of them.
    /// Null: not told (Find and Replace, which know letters only): text goes before all of them, a deletion leaves them. Read of
    /// <see cref="DocxParagraphReplaceText"/>, <see cref="DocxParagraphReplaceRange"/>, <see cref="DocxParagraphReplaceRangeFormatted"/>, <see cref="DocxParagraphEnter"/>,
    /// <see cref="DocxParagraphInsertNote"/>, <see cref="DocxInsertTable"/>, <see cref="DocxInsertField"/>, <see cref="DocxPasteTable"/> and <see cref="DocxPasteBlocks"/>.
    /// </summary>
    public int? PlacesBefore { get; init; }

    /// <summary>
    /// The same count at the end of the range the edit replaces: how many of the things there are in it. Null: none. A selected picture is a range from its offset to the same offset with
    /// <see cref="PlacesBefore"/> its place among them and this one more.
    /// </summary>
    public int? EndPlacesBefore { get; init; }

    /// <summary>
    /// Typed text: how many characters right before it were typed since the caret was last put elsewhere. The document counts them itself (<see cref="DocxWindowedDocument"/> TypedOnLocked) and its journal
    /// keeps the count; what a host gives is not read. A letter may still turn the stops, spaces and brackets among them (<see cref="DocxTextDirection"/>).
    /// </summary>
    public int TypedBefore { get; init; }

    /// <summary>
    /// Its range was selected by the user, not beside the caret of a Backspace or Delete key, nor a caret's own paragraph: its undo selects
    /// it again, and so does the redo of a format or a style (<see cref="DocxStepCarets"/>). Read of <see cref="DocxParagraphReplaceText"/>,
    /// <see cref="DocxParagraphReplaceRange"/>, <see cref="DocxParagraphReplaceRangeFormatted"/>, <see cref="DocxParagraphFormatRange"/>,
    /// <see cref="DocxParagraphSetStyle"/>, <see cref="DocxParagraphCreateStyle"/>, <see cref="DocxParagraphUpdateStyle"/> and
    /// <see cref="DocxParagraphSetFormat"/>.
    /// </summary>
    public bool OfSelection { get; init; }

    /// <summary>
    /// The selection was moved to its start: that is where its caret is, not at its end. Over cells of a table a delete, Enter, a paste and a field go there
    /// (LibreOffice: the cursor's point; typed text goes into the last cell whichever it is), and an undo selects it again the same way round.
    /// </summary>
    public bool PointIsStart { get; init; }
}

/// <summary>
/// Enter: the paragraph is split at <paramref name="Offset"/> of run <paramref name="RunIndex"/> (addressed as in
/// <see cref="DocxRunEdit"/>); the text after it goes to a new paragraph that follows, with the same paragraph properties.
/// </summary>
public sealed record DocxParagraphSplit(int RunIndex, int Offset) : DocxParagraphEdit;

/// <summary>
/// Enter with a look chosen at the caret and nothing typed with it yet (Word): the paragraph, a table's cell's too, is split at <paramref name="Offset"/>
/// of the block's text; the new mark has the look, at the paragraph's end the next line's too, so what is typed there has it.
/// </summary>
public sealed record DocxParagraphEnter(int Offset, DocxRunFormat Format) : DocxParagraphEdit;

/// <summary>
/// Typing: <paramref name="Length"/> characters of the paragraph's text from <paramref name="Offset"/> replaced by
/// <paramref name="Text"/>. The text is the paragraph's runs' texts one after another (see <see cref="DocxRunEditor.RunTexts"/>);
/// new text joins the run before the place (it takes that run's formatting), at the paragraph's start the first run.
/// <paramref name="ContinuesUndoStep"/>: the editor's typing goes on (the same kind of edit, in the same paragraph, as the
/// one before - VS Code's <c>shouldPushStackElementBetween</c>), so an undo takes this edit back together with the edits
/// before it, one undo step for a run of typed words. In-memory documents only; ignored where it cannot join (another
/// paragraph, an edit in between, after an undo).
/// </summary>
/// <paramref name="ClearFormat"/>: the new text has no direct run formatting (typed after Word's "Clear character formatting"
/// at a caret).
/// <paramref name="Format"/>: the new text's run formatting (Word's caret formatting: Bold pressed at a caret, the text typed
/// next is bold), in the same edit; with <paramref name="ClearFormat"/> the direct formatting is removed first. Typing with
/// a format joins the step before as plain typing does (<paramref name="ContinuesUndoStep"/>).
public sealed record DocxParagraphReplaceText(int Offset, int Length, string Text, bool ContinuesUndoStep = false, bool ClearFormat = false, DocxRunFormat? Format = null) : DocxParagraphEdit;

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
public sealed record DocxParagraphReplaceRange(int Offset, int EndBlock, int EndOffset, string[] Lines) : DocxParagraphEdit
{
    /// <summary>
    /// As Offset, the document's start; as EndOffset, its end (select all, Ctrl+Shift+Home / End; <see cref="DocxParagraphReplaceRangeFormatted"/> too): what stands
    /// there and counts no text (a link left whole, a note reference) goes too. An offset alone does not tell its two sides.
    /// </summary>
    public const int DocumentEdge = -1;
}

/// <summary>A pasted run: its text and the direct formatting it gets (null: it takes the formatting of the text it joins).</summary>
public sealed record DocxPastedRun(string Text, DocxRunFormat? Format = null);

/// <summary>
/// A pasted paragraph: its runs, and the paragraph style its mark carries (by Word name, as <see cref="DocxParagraphSetStyle"/>;
/// null: the paragraph keeps the destination's). <paramref name="StyleDefinition"/>: the style's w:style element when the document may lack it.
/// <paramref name="ListKind"/>: a list item ("bullet" or "number", null: none) at <paramref name="ListLevel"/> (0-8): the paragraph gets a
/// w:numPr of a list the paste adds to the document (<see cref="DocxParagraphFormatter.SetNumbering"/>).
/// </summary>
public sealed record DocxPastedParagraph(DocxPastedRun[] Runs, string? StyleName = null, string? StyleDefinition = null, string? ListKind = null, int ListLevel = 0)
{
    /// <summary>The paragraph's text: its runs' texts one after another.</summary>
    public string Text => string.Concat(Runs.Select(run => run.Text));
}

/// <summary>
/// Rich paste (Word's Keep Source Formatting / Merge Formatting): as <see cref="DocxParagraphReplaceRange"/> with the lines
/// <paramref name="Paragraphs"/>' texts, and in the same change (one undo step, one journal record) each run's formatting
/// applied over its text and each pasted paragraph mark's style set. As Word, a paragraph's style travels with its mark:
/// every pasted paragraph but the last (whose text joins the destination paragraph's rest, and so its mark) gets its style;
/// the last keeps the destination's (Word's rule from memory, not checked in a source).
/// </summary>
public sealed record DocxParagraphReplaceRangeFormatted(int Offset, int EndBlock, int EndOffset, DocxPastedParagraph[] Paragraphs) : DocxParagraphEdit
{
    public string[] Lines => Paragraphs.Length == 0 ? [""] : Paragraphs.Select(paragraph => paragraph.Text).ToArray();
}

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
    public static string Text(string paragraphXml) => Text(paragraphXml, keepsCodes: false);

    /// <summary>The same. <paramref name="keepsCodes"/>: a field's code and a tracked deletion have no text (for an edit of the look), else refused.</summary>
    public static string Text(string paragraphXml, bool keepsCodes) => DocxNoteFields.TakenFrom(ref paragraphXml) is not null ? DocxNoteFields.TextOfStands(paragraphXml, keepsCodes) : string.Concat(DocxRunEditor.Runs(paragraphXml, keepsCodes).Select(run => run.text));

    /// <summary>
    /// The run and offset in it for <paramref name="textOffset"/> of the paragraph's text: the run the place ends (the one
    /// typing there continues), at the paragraph's start the first run. (0, 0) for a paragraph without runs. A field that is one character is one run, as <see cref="Split"/> counts them.
    /// </summary>
    public static (int runIndex, int offset) RunAt(string paragraphXml, int textOffset)
    {
        DocxNoteFields.TakenFrom(ref paragraphXml);
        IReadOnlyList<string> runs = DocxRunEditor.RunTexts(paragraphXml);
        int total = runs.Sum(r => r.Length);
        if (textOffset < 0 || textOffset > total) throw new DocxPlaceOutsideParagraphException(nameof(textOffset), $"Offset {textOffset} is outside the paragraph's {total} characters.");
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
    public static string ReplaceText(string paragraphXml, int offset, int length, string text) => ReplaceText(paragraphXml, offset, length, text, null);

    /// <summary>
    /// <see cref="ReplaceText(string, int, int, string)"/> as the user deletes or types over a range: the note references
    /// strictly inside it go too (find / replace as well: only a custom mark a match covers whole can go, see DocxParagraphFind.SpansMark).
    /// </summary>
    /// <param name="isMatch">A find's match: a link left whole (<see cref="DocxLinks.LeftWhole"/>), a picture and the like inside it stay, it does not say them.</param>
    public static string ReplaceTextDeletingNotes(string paragraphXml, int offset, int length, string text, bool isMatch = false) =>
        ReplaceText(paragraphXml, offset, length, text, length > 0 ? new DocxRangePart(offset, offset + length) { KeepsLinks = isMatch, KeepsObjects = isMatch } : null);

    /// <summary>
    /// A reference over [from, to) of the text goes with a deletion of [start, end): a numbered one (no length) when strictly
    /// inside, a custom mark when the deletion covers its whole mark (Word deletes a note with its reference mark).
    /// </summary>
    private static bool Inside(int from, int to, int start, int end) => from == to ? from > start && from < end : from >= start && to <= end;

    /// <summary>
    /// <see cref="ReplaceText(string, int, int, string)"/>, what <paramref name="part"/> takes beside text deleted with it (<see cref="DocxRangeContent"/>).
    /// </summary>
    /// <param name="marks">Gets the ends of bookmarks in the part, for a range that goes on in other paragraphs; null: the part is all of it, and those with both ends in it go.</param>
    /// <param name="typedOver">The text takes the place of a selection already deleted (<see cref="DocxLinks.OutsideAt"/>); with a length it always does.</param>
    internal static string ReplaceText(string paragraphXml, int offset, int length, string text, DocxRangePart? part, bool typedOver = false, List<DocxRangeContent.Mark>? marks = null)
    {
        if (DocxNoteFields.Replaced([paragraphXml], offset, offset + length, [text], part is { IsOpenBefore: true }, part is { IsOpenAfter: true }, (stands, from, to, lines) =>
                // (a second replacement over the same stands puts text where the first deleted: nothing more to take there)
                [ReplaceText(stands[0], from, to - from, lines[0], from == to && length > 0 ? null : part, typedOver, marks)]) is { } withFields) return withFields[0];
        bool removedReference = false, removedAny = false;
        if (part is { } taken)
        {
            List<DocxRangeContent.Mark> own = marks ?? [];
            paragraphXml = DocxRangeContent.WithoutItems(paragraphXml, taken, own, out removedReference, out removedAny);
            if (marks is null && own.Count > 0)
            {
                bool isWhole = (taken.IsOpenBefore || taken.From == 0) && (taken.IsOpenAfter || taken.To == Text(paragraphXml).Length);
                paragraphXml = DocxRangeContent.WithoutMarks(paragraphXml, [.. DocxRangeContent.Paired(own, isOneParagraph: true, isWhole).Select(mark => own[mark].Ordinal)]);
            }
            // a custom mark's reference; its text is deleted below, as text
            List<(int start, int end, int position, int length)> references = DocxNoteEditor.ReferenceRuns(paragraphXml, DocxRunEditor.Runs(paragraphXml));
            for (int i = references.Count - 1; i >= 0; i--)
                if (references[i].length > 0 && taken.TakesText(references[i].position, references[i].position + references[i].length))
                {
                    paragraphXml = paragraphXml.Substring(0, references[i].start) + paragraphXml.Substring(references[i].end);
                    removedReference = true;
                }
        }
        string replaced = ReplaceTextKeepingRuns(paragraphXml, offset, length, text, typedOver);
        if (removedReference) replaced = WithoutEmptyRuns(replaced);
        return removedReference || removedAny || length > 0 ? DocxLinks.WithoutEmptied(replaced) : replaced;
    }

    /// <summary>
    /// Find / replace: every change (places in the paragraph's text, ascending, not overlapping) made in one pass over the runs. The new text
    /// takes the formatting of the first character it replaces (Word), so it stays on its side of a note mark; an empty place, of
    /// the character before it. Note references inside a change go with it (<see cref="ReplaceTextDeletingNotes"/>). '\n' is a line break.
    /// </summary>
    internal static string ReplaceEach(string paragraphXml, IReadOnlyList<(int From, int To, string Text)> changes)
    {
        if (changes.Count == 0) return paragraphXml;
        string stands = paragraphXml;
        if (DocxNoteFields.TakenFrom(ref stands) is { } fields)
        {
            fields.KeepEmptiedBy(stands, changes);
            return fields.Edited(paragraphXml, stands, xml => ReplaceEach(xml, changes));
        }
        bool removedReference = false;
        if (paragraphXml.IndexOf("noteReference", StringComparison.Ordinal) >= 0)
        {
            List<(int start, int end, int position, int length)> references = DocxNoteEditor.ReferenceRuns(paragraphXml, DocxRunEditor.Runs(paragraphXml));
            int change = changes.Count - 1;
            for (int i = references.Count - 1; i >= 0; i--)
            {
                (int start, int end, int position, int length) = references[i];
                while (change >= 0 && changes[change].From > position) change--;
                if (change < 0) break;
                (int from, int to, _) = changes[change];
                if (from == to || !Inside(position, position + length, from, to)) continue;
                paragraphXml = paragraphXml.Substring(0, start) + paragraphXml.Substring(end);
                removedReference = true;
            }
        }
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        // text put between two characters at a link's edge goes beside the link, not in a run: one change at a time, from the last
        if (changes.Count > 1 && changes.Any(change => change.From == change.To) && DocxLinks.Of(paragraphXml, runs).Count > 0)
        {
            for (int i = changes.Count - 1; i >= 0; i--)
            {
                if (i > 0 && changes[i].From < changes[i - 1].To)
                    throw new DocxPlaceOutsideParagraphException(nameof(changes), $"Range {changes[i].From}..{changes[i].To} is out of order.");
                paragraphXml = ReplaceEach(paragraphXml, [changes[i]]);
            }
            return removedReference ? WithoutEmptyRuns(paragraphXml) : paragraphXml;
        }
        int total = runs.Sum(run => run.text.Length), before = 0;
        foreach ((int from, int to, _) in changes)
        {
            if (from < before || to < from || to > total)
                throw new DocxPlaceOutsideParagraphException(nameof(changes), $"Range {from}..{to} is outside the paragraph's {total} characters, or out of order.");
            before = to;
        }
        var made = new System.Text.StringBuilder(paragraphXml.Length + 64);
        var inRun = new List<(int, int, string)>();
        int copied = 0, runStart = 0, next = 0;
        if (changes.Count == 1 && changes[0].From == changes[0].To && DocxLinks.MayHold(paragraphXml))
        {
            paragraphXml = ReplaceTextKeepingRuns(paragraphXml, changes[0].From, 0, changes[0].Text);
            return removedReference ? WithoutEmptyRuns(paragraphXml) : paragraphXml;
        }
        string atStart = "";
        for (; next < changes.Count && changes[next].To == 0; next++) atStart += changes[next].Text;      // no character before: as typed there
        var emptied = new List<int>();
        int run = -1;
        foreach ((int start, int end, string text) in runs)
        {
            run++;
            int runEnd = runStart + text.Length;
            inRun.Clear();
            for (int i = next; i < changes.Count; i++)
            {
                (int from, int to, string with) = changes[i];
                if (from == to ? from > runEnd : from >= runEnd) break;
                // the text goes to the run of the first character; a run the change goes on into only loses its part
                inRun.Add((Math.Max(from, runStart) - runStart, Math.Min(to, runEnd) - runStart, from >= runStart ? with : ""));
            }
            while (next < changes.Count && changes[next].To <= runEnd) next++;
            if (inRun.Count > 0 && text.Length > 0)
            {
                string edited = DocxRunEditor.ReplaceEach(paragraphXml.Substring(start, end - start), inRun);
                made.Append(paragraphXml, copied, start - copied).Append(edited);
                copied = end;
                // (all of its text went: DocxLinks.WithoutEmptiedRuns)
                if (text.Length > 0 && inRun.All(change => change.Item3.Length == 0) && inRun.Sum(change => change.Item2 - change.Item1) == text.Length) emptied.Add(run);
            }
            runStart = runEnd;
        }
        paragraphXml = DocxLinks.WithoutEmptiedRuns(made.Append(paragraphXml, copied, paragraphXml.Length - copied).ToString(), emptied);
        if (atStart.Length > 0) paragraphXml = ReplaceTextKeepingRuns(paragraphXml, 0, 0, atStart);
        return DocxLinks.WithoutEmptied(removedReference ? WithoutEmptyRuns(paragraphXml) : paragraphXml);
    }

    /// <summary>The paragraph split at each of <paramref name="places"/> of its text (ascending): halved each time, so many places in one long paragraph do not each read all of it.</summary>
    internal static List<string> SplitAtEach(string paragraphXml, IReadOnlyList<int> places)
    {
        var made = new List<string>(places.Count + 1);
        void Part(string xml, int first, int last, int start)
        {
            if (first >= last) { made.Add(xml); return; }
            int middle = (first + last) / 2, at = places[middle] - start;
            List<string> two = ReplaceRange([xml], at, at, ["", ""]);
            Part(two[0], first, middle, start);
            Part(two[1], middle + 1, last, places[middle]);
        }
        Part(paragraphXml, 0, places.Count, 0);
        return made;
    }

    /// <summary>
    /// The paragraph without its runs that hold nothing (no content, at most their properties): a custom mark's run once
    /// its reference and its text went (Word keeps no empty run). Only after a reference was taken out.
    /// </summary>
    internal static string WithoutEmptyRuns(string paragraphXml)
    {
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(paragraphXml);
        for (int i = runs.Count - 1; i >= 0; i--)
        {
            (int start, int end, string text) = runs[i];
            if (text.Length == 0 && EmptyRun.IsMatch(paragraphXml.Substring(start, end - start)))
                paragraphXml = paragraphXml.Substring(0, start) + paragraphXml.Substring(end);
        }
        return paragraphXml;
    }

    private static readonly System.Text.RegularExpressions.Regex EmptyRun = new(
        @"^<(?:\w+:)?r\b[^>]*?(?:/>|>\s*(?:<(?:\w+:)?rPr\b[^>]*/>\s*|<(?:\w+:)?rPr\b[^>]*>.*?</(?:\w+:)?rPr>\s*)?</(?:\w+:)?r>)$",
        System.Text.RegularExpressions.RegexOptions.Singleline | System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    private static string ReplaceTextKeepingRuns(string paragraphXml, int offset, int length, string text, bool typedOver = false)
    {
        IReadOnlyList<string> runs = DocxRunEditor.RunTexts(paragraphXml);
        int total = runs.Sum(r => r.Length);
        if (offset < 0 || length < 0 || offset + length > total)
            throw new DocxPlaceOutsideParagraphException(nameof(length), $"Range {offset}+{length} is outside the paragraph's {total} characters.");
        string xml = paragraphXml;
        int firstRun = -1;     // the run of the first character taken away: the new text has its look
        int linkRun = -1;      // typed over a selection that ends with a whole link: the link gets the text (ndtxt.cxx EraseText keeps an attribute that ends with the range)
        var emptied = new List<int>();      // the runs whose text all goes, from the last
        if (length > 0)
        {
            if (text.Length > 0 && DocxLinks.MayHold(paragraphXml))
                foreach (DocxLinks.Link link in DocxLinks.Of(paragraphXml, DocxRunEditor.Runs(paragraphXml)))
                    if (linkRun < 0 && link.TextStart >= offset && link.TextEnd == offset + length && link.TextEnd > link.TextStart)
                        for (linkRun = link.FirstRun; runs[linkRun].Length == 0;) linkRun++;
            var starts = new int[runs.Count];
            for (int run = 1; run < runs.Count; run++) starts[run] = starts[run - 1] + runs[run - 1].Length;
            for (int run = runs.Count - 1; run >= 0; run--)        // from the end, so the earlier runs' offsets hold
            {
                int from = Math.Max(offset, starts[run]), to = Math.Min(offset + length, starts[run] + runs[run].Length);
                if (from >= to) continue;
                firstRun = run;
                if (to - from == runs[run].Length) emptied.Add(run);
                xml = DocxRunEditor.Apply(xml, new DocxRunDeleteText(run, from - starts[run], to - from));
            }
        }
        // the run the text goes into is needed yet
        bool isFirstEmptied = emptied.Contains(firstRun);
        if (text.Length > 0) emptied.Remove(linkRun >= 0 ? linkRun : firstRun);
        xml = DocxLinks.WithoutEmptiedRuns(xml, emptied);
        if (text.Length == 0) return xml;
        linkRun -= emptied.Count(run => run < linkRun);
        if (linkRun >= 0) return Typed(xml, linkRun, 0, text);
        (int runIndex, int within) = RunAt(xml, offset);
        List<(int start, int end, string text)> now = DocxLinks.MayHold(xml) ? DocxRunEditor.Runs(xml) : [];
        // all of a look typed over: its emptied run gets the text, not the run before it (LibreOffice: wrtsh1.cxx SwWrtShell::Insert, DelRight as a replacement, then Insert2)
        if (firstRun > runIndex && !HoldsReference(xml, firstRun) && (now.Count == 0 || !DocxLinks.Of(xml, now).Any(link => (firstRun >= link.FirstRun && firstRun < link.EndRun) || (runIndex >= link.FirstRun && runIndex < link.EndRun))))
            return Typed(xml, firstRun, 0, text);
        if (isFirstEmptied && firstRun != runIndex)
        {
            xml = DocxLinks.WithoutEmptiedRuns(xml, [firstRun]);
            if (now.Count > 0) now = DocxRunEditor.Runs(xml);
        }
        if (now.Count > 0 && DocxLinks.OutsideAt(DocxLinks.Of(xml, now), runIndex, offset, typedOver || length > 0) is >= 0 and var beside)
        {
            string? look = DocxLinks.PropertiesOutside(RunPropertiesOf(xml.Substring(now[runIndex].start, now[runIndex].end - now[runIndex].start)));
            xml = xml.Insert(beside, RunWithProperties(ParagraphTags(xml)[0].Prefix, look));
            runIndex = DocxRunEditor.Runs(xml).FindIndex(run => run.start == beside);
            return Typed(xml, runIndex, 0, text);
        }
        xml = BesideReference(xml, ref runIndex);
        if (length == 0) xml = BesideHidden(xml, ref runIndex, ref within);
        return Typed(xml, runIndex, within, text);
    }

    /// <summary>
    /// A line put where a selection was, in the look of the selection's first character (<see cref="LookAt"/>), a run of its own where the text there has another; null: in the look of the
    /// text there. In a link it stays the link's.
    /// </summary>
    private static string Put(string xml, int offset, string line, string? look, bool typedOver = false)
    {
        if (look is null) return ReplaceText(xml, offset, 0, line, null, typedOver);
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        // (the run Split gives a half without text, to be typed in)
        if (runs.Count == 1 && runs[0].text.Length == 0 && HoldsNothing(xml)) (xml, runs) = (xml.Remove(runs[0].start, runs[0].end - runs[0].start), []);
        string run = RunWithProperties(ParagraphTags(xml)[0].Prefix, look);
        if (runs.Count == 0) return Typed(JoinContents(xml, [], xml, before: run, takesLast: false), 0, 0, line);
        (int runIndex, int within) = RunAt(xml, offset);
        (int start, int end, string text) = runs[runIndex];
        if (!HoldsReference(xml, runIndex) && (RunPropertiesOf(xml.Substring(start, end - start)) ?? "") == look) return ReplaceText(xml, offset, 0, line, null, typedOver);
        int at = -1;
        if (DocxLinks.MayHold(xml))
        {
            List<DocxLinks.Link> links = DocxLinks.Of(xml, runs);
            at = DocxLinks.OutsideAt(links, runIndex, offset, typedOver);
            if (at < 0 && links.Any(link => runIndex >= link.FirstRun && runIndex < link.EndRun)) return ReplaceText(xml, offset, 0, line, null, typedOver);
        }
        if (at < 0 && within > 0 && within < text.Length)
        {
            xml = DocxRunEditor.Apply(xml, new DocxRunSplit(runIndex, within));
            at = DocxRunEditor.Runs(xml)[runIndex].end;
        }
        else if (at < 0) at = within == 0 ? start : end;
        xml = xml.Insert(at, run);
        return Typed(xml, DocxRunEditor.Runs(xml).FindIndex(one => one.start == at), 0, line);
    }

    /// <summary>
    /// The run properties of the first character of a range over the paragraphs, "" for none: what is typed or pasted over it, one line or several, has its look (Word:
    /// scripts/word-emptied-runs-probe.ps1; LibreOffice: wrtsh1.cxx SwWrtShell::Insert), not a link's nor a note mark's own. Null: no character is in the range.
    /// </summary>
    internal static string? LookOfRange(IEnumerable<string> paragraphs, int offset, int endOffset) => LookAt([.. paragraphs.Select(xml => { DocxNoteFields.TakenFrom(ref xml); return xml; })], offset, endOffset);

    /// <summary>The same, the paragraphs' fields out of them.</summary>
    private static string? LookAt(IReadOnlyList<string> paragraphs, int offset, int endOffset)
    {
        for (int i = 0; i < paragraphs.Count; i++)
        {
            int position = 0, from = i == 0 ? offset : 0;
            foreach ((int start, int end, string text) in DocxRunEditor.Runs(paragraphs[i]))
            {
                int runEnd = position + text.Length;
                position = runEnd;
                if (runEnd <= from) continue;
                if (i == paragraphs.Count - 1 && from >= endOffset) return null;
                string? properties = RunPropertiesOf(paragraphs[i].Substring(start, end - start));
                if (DocxNoteEditor.HoldsReference(paragraphs[i], start, end)) properties = WithoutReferenceLook(properties, ParagraphTags(paragraphs[i])[0].Prefix);
                return DocxLinks.PropertiesOutside(properties) ?? "";
            }
        }
        return null;
    }

    /// <summary>The text put into a run. Letters of the other direction get their runs once the edit is made (<see cref="DocxTextDirection.Directed"/>).</summary>
    private static string Typed(string xml, int runIndex, int offset, string text) => DocxRunEditor.Apply(xml, new DocxRunInsertText(runIndex, offset, DocxRunEditor.ValidText(text)));

    private static bool HoldsReference(string xml, int runIndex)
    {
        (int start, int end, string _) = DocxRunEditor.Runs(xml)[runIndex];
        return DocxNoteEditor.HoldsReference(xml, start, end);
    }

    /// <summary>
    /// Text typed where run <paramref name="runIndex"/> is a note's reference mark (no length: the place before it, at the
    /// paragraph's start) is ordinary text, as in Word - never typed into the mark's run (its reference style, superscript).
    /// It goes into a new run just before the mark, with the mark run's formatting less its character style and vertical
    /// alignment; <paramref name="runIndex"/> then names that new run.
    /// </summary>
    private static string BesideReference(string xml, ref int runIndex)
    {
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        if (runIndex >= runs.Count || runs[runIndex].text.Length > 0) return xml;
        (int start, int end, string _) = runs[runIndex];
        if (!DocxNoteEditor.ReferenceRuns(xml, runs).Any(r => r.length == 0 && r.start == start)) return xml;
        string prefix = ParagraphTags(xml)[0].Prefix;
        string? properties = RunPropertiesOf(xml.Substring(start, end - start));
        return xml.Insert(start, RunWithProperties(prefix, WithoutReferenceLook(properties, prefix)));
    }

    /// <summary>
    /// Text typed at the edge of a run of hidden letters is seen, whichever side of them the caret was (Word: scripts/word-hidden-letters-keys-probe.ps1): it goes into the seen run that begins there, else into one of its own beside them,
    /// with their look but for the hiding; <paramref name="runIndex"/> and <paramref name="within"/> then name its place.
    /// </summary>
    private static string BesideHidden(string xml, ref int runIndex, ref int within)
    {
        if (xml.IndexOf("vanish", StringComparison.Ordinal) < 0) return xml;
        List<(int start, int end, string text)> runs = DocxRunEditor.Runs(xml);
        if (runIndex >= runs.Count || runs[runIndex].text.Length == 0 || within > 0 && within < runs[runIndex].text.Length || !IsHidden(runs[runIndex])) return xml;
        (int start, int end, string _) = runs[runIndex];
        string prefix = ParagraphTags(xml)[0].Prefix;
        string? look = WithoutHiding(RunPropertiesOf(xml.Substring(start, end - start)), prefix);
        if (within == 0) return xml.Insert(start, RunWithProperties(prefix, look));
        runIndex++;
        within = 0;
        return runIndex < runs.Count && runs[runIndex].start == end && runs[runIndex].text.Length > 0 && !IsHidden(runs[runIndex]) ? xml : xml.Insert(end, RunWithProperties(prefix, look));

        bool IsHidden((int start, int end, string text) run) => RunPropertiesOf(xml.Substring(run.start, run.end - run.start)) is { } properties && WithoutHiding(properties, ParagraphTags(xml)[0].Prefix) != properties;
    }

    /// <summary>A run's properties without w:vanish that is on; null when nothing is left.</summary>
    private static string? WithoutHiding(string? properties, string prefix)
    {
        if (properties is null) return null;
        string p = Regex.Escape(prefix), seen = Regex.Replace(properties, $@"<{p}vanish\b(?![^>]*=\s*[""'](0|false|off)[""'])[^>]*?(/>|>\s*</{p}vanish>)", "");
        return Regex.IsMatch(seen, $@"^<{p}rPr\b[^>]*>\s*</{p}rPr>$") ? null : seen;
    }

    /// <summary>A note mark's run properties without what makes it a mark (its character style, its vertical alignment); null when nothing is left.</summary>
    internal static string? WithoutReferenceLook(string? properties, string prefix)
    {
        if (properties is null) return null;
        string p = Regex.Escape(prefix);
        properties = Regex.Replace(properties, $@"<{p}(rStyle|vertAlign)\b[^>]*?(/>|>.*?</{p}\1>)", "", RegexOptions.Singleline);
        return Regex.IsMatch(properties, $@"^<{p}rPr\b[^>]*>\s*</{p}rPr>$") ? null : properties;
    }

    /// <summary>The paragraph's two halves at <paramref name="offset"/> of its text (<see cref="RunAt"/>, <see cref="Split"/>), a field whole in one of them.</summary>
    /// <param name="textGoesOn">Text put in goes on after the place: an empty second half has the look of the text before it, plain too, not the mark's as after an Enter alone (`paste-bold-mark-end`, `mark-enter-end-type`).</param>
    public static (string first, string second) SplitAt(string paragraphXml, int offset, bool textGoesOn = false)
    {
        if (DocxNoteFields.Replaced([paragraphXml], offset, offset, ["", ""], false, false, (stands, from, _, _) => SplitAt(stands[0], from, textGoesOn) is var halves ? [halves.first, halves.second] : []) is { } withFields)
            return (withFields[0], withFields[1]);
        (int run, int within) = RunAt(paragraphXml, offset);
        return Split(paragraphXml, run, within, textGoesOn);
    }

    /// <summary>The paragraph's two halves: the text before the place (<see cref="RunAt"/>), and the text from it on.</summary>
    public static (string first, string second) Split(string paragraphXml, int runIndex, int offset, bool textGoesOn = false)
    {
        string stands = paragraphXml;
        if (DocxNoteFields.TakenFrom(ref stands) is not null)
        {
            int at = DocxRunEditor.RunTexts(stands).Take(runIndex).Sum(run => run.Length) + offset;
            if (DocxNoteFields.Replaced([paragraphXml], at, at, ["", ""], false, false, (held, _, _, _) => Split(held[0], runIndex, offset, textGoesOn) is var halves ? [halves.first, halves.second] : []) is { } withFields)
                return (withFields[0], withFields[1]);
        }
        IReadOnlyList<string> runTexts = DocxRunEditor.RunTexts(paragraphXml);
        string xml = paragraphXml;
        int boundaryRun;                    // the first run of the second half
        if (runTexts.Count == 0)
        {
            if (runIndex != 0 || offset != 0) throw new DocxPlaceOutsideParagraphException(nameof(runIndex), "The paragraph has no runs: only its start splits it.");
            boundaryRun = 0;
        }
        else
        {
            if (runIndex < 0 || runIndex >= runTexts.Count) throw new DocxPlaceOutsideParagraphException(nameof(runIndex), $"Run {runIndex} is outside the paragraph's {runTexts.Count} runs.");
            int length = runTexts[runIndex].Length;
            if (offset < 0 || offset > length) throw new DocxPlaceOutsideParagraphException(nameof(offset), $"Offset {offset} is outside the run's {length} characters.");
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
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            // Enter ends the tracked change of the properties, in both halves (Word; its id would be there twice)
            if (tags[child].LocalName == "pPr" && tags[child].Prefix == prefix)
                properties = DocxParagraphMark.WithoutChange(xml.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start));

        // The first half ends where the paragraph went on: content without length (a bookmark end, a proofing mark) after
        // the last run before the boundary stays with the first half; a link the boundary falls in is in both.
        List<int> runs = DocxRunEditor.RunIndexes(xml, tags);
        (string firstContent, string secondContent) = DocxLinks.Cut(xml, tags, 0, boundaryRun < runs.Count ? runs[boundaryRun] : -1);
        // what a run's look is beside it: outside its link, and not a note's mark's own
        string? LookOf(int run)
        {
            if (run < 0 || run >= runs.Count) return null;
            int close = DocxEditXmlTags.CloseOf(tags, runs[run]);
            string? look = RunPropertiesOf(xml.Substring(tags[runs[run]].Start, tags[close].End - tags[runs[run]].Start));
            if (look is null) return null;
            if (Enumerable.Range(runs[run], close - runs[run]).Any(i => tags[i].LocalName is "footnoteReference" or "endnoteReference")) look = WithoutReferenceLook(look, prefix);
            return DocxEditXmlTags.ChildrenOf(tags, 0).Contains(runs[run]) ? look : DocxLinks.PropertiesOutside(look);
        }
        string? before = LookOf(boundaryRun - 1), after = LookOf(boundaryRun);
        // An empty line's look is its mark's when no run says another.
        if (runTexts.All(text => text.Length == 0) && before is null && after is null) before = after = DocxParagraphMark.LookOf(properties);
        // the marks, as Word leaves them: the new one (the first half's) has the look of the place, the paragraph's own goes on with the second half
        string firstMark = DocxParagraphMark.SetLook(properties, prefix, boundaryRun > 0 ? before : after);
        // a half without a run gets an empty one with the look of the run beside it (LibreOffice: ndtxt.cxx SwTextNode::CutImpl leaves the attributes that end at the
        // place, empty, in the second paragraph)
        if (boundaryRun == 0) firstContent += RunWithProperties(prefix, after);
        if (boundaryRun >= runs.Count) secondContent = RunWithProperties(prefix, textGoesOn && boundaryRun > 0 ? before : before ?? DocxParagraphMark.LookOf(properties)) + secondContent;

        string first = startTag + WithoutSectionBreak(firstMark) + firstContent + closeTag;
        string second = WithoutParagraphIds(startTag) + WithoutKept(properties) + secondContent + closeTag;
        // a link cut where only its emptied runs were left is on one side alone
        return (DocxLinks.WithoutEmptied(first), DocxLinks.WithoutEmptied(second));
    }

    /// <summary>
    /// A w:pPr ("" for none) for what follows an Enter: without the page break before, keep with next and keep lines the paragraph said itself, which stay with the first half
    /// (LibreOffice, sw/source/core/txtnode/ndtxt.cxx SwTextNode::MakeNewTextNode: RES_PAGEDESC, RES_BREAK, RES_KEEP, RES_PARATR_SPLIT, whatever they say).
    /// </summary>
    private static string WithoutKept(string properties)
    {
        if (properties.Length == 0) return properties;
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(properties);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return properties;
        List<int> children = DocxEditXmlTags.ChildrenOf(tags, 0);
        List<int> kept = children.Where(child => tags[child].Prefix != tags[0].Prefix || tags[child].LocalName is not ("pageBreakBefore" or "keepNext" or "keepLines")).ToList();
        if (kept.Count == children.Count) return properties;
        return kept.Count == 0 ? "" : properties.Substring(0, tags[0].End)
            + string.Concat(kept.Select(child => properties.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start))) + $"</{tags[0].Name}>";
    }

    /// <summary>
    /// The paragraphs that replace <paramref name="paragraphs"/> (in order) when the text from <paramref name="offset"/> of
    /// the first to <paramref name="endOffset"/> of the last becomes <paramref name="lines"/>: joined, replaced, split
    /// again at each line, with the same rules as <see cref="Join"/>, <see cref="ReplaceText"/> and <see cref="Split"/>. A range from
    /// the first paragraph's start leaves nothing of it: the last one's properties hold for what is made, unless it goes too (<see cref="Join"/>).
    /// </summary>
    /// <param name="runsIn">The deletion comes in from before the first paragraph (a table's cell before): the note references at its edge go too.</param>
    /// <param name="runsOut">The deletion goes on past the last paragraph (into the next cell): as <paramref name="runsIn"/> at the end.</param>
    /// <param name="afterEnd">A paragraph split off at the end of the one before it, as that one's style has it go on (its next style): asked at each split,
    /// as each line is put in and split after (LibreOffice, sw/source/filter/ascii/parasc.cxx SwASCIIParser::ReadChars; ndtxt.cxx SwTextNode::SplitContentNode, nSplitPos == nTextLen).
    /// It answers the same for the same paragraph.</param>
    /// <param name="places"><see cref="DocxParagraphEdit.PlacesBefore"/>.</param>
    public static List<string> ReplaceRange(IReadOnlyList<string> paragraphs, int offset, int endOffset, IReadOnlyList<string> lines, bool runsIn = false, bool runsOut = false,
        Func<string, string>? afterEnd = null, DocxRangePlaces places = default)
    {
        if (paragraphs.Count <= 2) return ReplaceRange(paragraphs, [], offset, endOffset, lines, runsIn, runsOut, afterEnd, places);
        int last = paragraphs.Count - 1;
        IEnumerable<string> between = paragraphs.Skip(1).Take(last - 1).Select(paragraph => DocxTakenOutParagraphs.WhatStays(paragraph));
        try { return ReplaceRange([paragraphs[0], paragraphs[last]], between, offset, endOffset, lines, runsIn, runsOut, afterEnd, places, look: lines.Any(line => line.Length > 0) ? LookOfRange(paragraphs, offset, endOffset) : null); }
        catch (DocxPlaceOutsideParagraphException exception) when (exception.Paragraph == 1) { throw new DocxPlaceOutsideParagraphException(exception.ParamName ?? "", exception.Detail, last, exception.Block); }
    }

    /// <summary>A paragraph as <see cref="ReplaceRange(IReadOnlyList{string}, int, int, IReadOnlyList{string}, bool, bool, Func{string, string}?, DocxRangePlaces)"/> trims it, a find's match, before it is joined: the first one's end, or the last one's start.</summary>
    internal static string TrimmedForJoin(string paragraphXml, int from, int to, int length, bool isFirst) =>
        // no text to go, and none of what goes without a text (DocxRangeContent.ItemKind: a note's reference, a link; an object and a control stay): most joins
        from == to && !(paragraphXml.Contains("eference", StringComparison.Ordinal) || paragraphXml.Contains("hyperlink", StringComparison.Ordinal) || paragraphXml.Contains("fld", StringComparison.Ordinal)) ? paragraphXml
        : ReplaceText(paragraphXml, from, to - from, "", new DocxRangePart(from, to)
    {
        IsOpenBefore = !isFirst, IsOpenAfter = isFirst, TakesAnchoredAtStart = from == 0, TakesAnchoredAtEnd = to == length, KeepsObjects = true,
    }, marks: []);

    /// <summary>The same over the range's first and last paragraph (one: it is both), with what stays of those between, in order (<see cref="DocxTakenOutParagraphs"/>).</summary>
    /// <param name="ahead">What stays of the range before its first paragraph (it began with a table), and <paramref name="behind"/> its last one: a mark's end never comes before its start.</param>
    internal static List<string> ReplaceRange(IReadOnlyList<string> paragraphs, IEnumerable<string> between, int offset, int endOffset, IReadOnlyList<string> lines, bool runsIn, bool runsOut,
        Func<string, string>? afterEnd, DocxRangePlaces places = default, IEnumerable<string>? ahead = null, IEnumerable<string>? behind = null, string? look = null)
    {
        bool hasText = lines.Any(line => line.Length > 0);
        // the fields out of the range's paragraphs, those between with their own (WhatStays); the text of a second replacement goes where the first deleted
        bool isDeleted = false;
        if (DocxNoteFields.Replaced(paragraphs, offset, endOffset, lines, runsIn, runsOut, (stands, from, to, with) =>
            {
                if (!isDeleted && hasText) look ??= LookAt(stands, from, to);
                List<string> made = isDeleted ? ReplaceRange(stands, [], from, to, with, false, false, afterEnd, places.AtStart, look: look)
                    : ReplaceRange(stands, between, from, to, with, runsIn, runsOut, afterEnd, places, ahead, behind, look);
                isDeleted = true;
                return made;
            }) is { } withFields) return withFields;
        if (paragraphs.Count == 0) throw new ArgumentException("No paragraphs to replace.", nameof(paragraphs));
        if (lines.Count == 0) throw new ArgumentException("No lines: an empty replacement is one empty line.", nameof(lines));
        int last = paragraphs.Count - 1;
        if (places.Start is { } told && (lines.Count > 1 || lines[0].Length > 0))
        {
            // (the look of what is typed over, before any of it goes)
            look ??= LookAt(paragraphs, offset, endOffset);
            // (a range that comes in from before the paragraph has all that stands at its start in it)
            if (runsIn) told = 0;
            if (lines.Count > 1 && (last > 0 || endOffset != offset || runsIn || runsOut || places.End > told))
                // first what goes, then the lines at the place: what stood at the range's end stands at it then
                return ReplaceRange(ReplaceRange(paragraphs, between, offset, endOffset, [""], runsIn, runsOut, null, places, ahead, behind), [], offset, offset, lines, false, false, afterEnd, new(told, told), look: look);
            if ((told > 0 || lines.Count > 1) && DocxPlaceMarks.At(paragraphs[0], offset, told, splits: lines.Count > 1) is { } marked)
            {
                if (marked.Marks == 2) return DocxPlaceMarks.Removed(ReplaceRange([marked.Xml], [], offset + 1, offset + 1, lines, false, false, afterEnd, look: look), offset, lines[lines.Count - 1].Length);
                // the things behind the place count from there on
                List<string> put = ReplaceRange([marked.Xml, .. paragraphs.Skip(1)], between, offset + 1, last == 0 ? endOffset + 1 : endOffset, lines, runsIn, runsOut, afterEnd,
                    new(0, last == 0 && endOffset == offset ? places.End - marked.Before : places.End), ahead, behind, look);
                return DocxPlaceMarks.Removed(put, offset);
            }
        }
        DocxRangePart Part(int i, int from, int to, int length) => new(from, to)
        {
            IsOpenBefore = i > 0 || runsIn, IsOpenAfter = i < last || runsOut, StartPlaces = i == 0 ? places.Start : null, EndPlaces = i == last ? places.End : null,
            // (told of something in the line there, on the other side of the edge: that is not the paragraph's start or end)
            TakesAnchoredAtStart = last > 0 && from == 0 && places.Start is not > 0,
            TakesAnchoredAtEnd = last > 0 && to == length && (places.End is not { } taken || i < last || taken >= DocxRangeContent.PlacesAt(paragraphs[i], to).Count),
        };
        // typed over a selection inside a paragraph: one replacement, so the new text has the look of the old (LibreOffice: wrtsh1.cxx SwWrtShell::Insert, DelRight as a
        // replacement, then Insert2 with its hints expanded; Word's too: note-type-over-look), and a link whose text all goes takes it
        if (paragraphs.Count == 1 && lines.Count == 1 && lines[0].Length > 0 && offset >= 0 && endOffset > offset && !runsIn && !runsOut
            && endOffset <= Text(paragraphs[0]).Length)
        {
            DocxRangePart over = Part(0, offset, endOffset, Text(paragraphs[0]).Length);
            // (what stands right behind the range is kept behind the text)
            return places != default && DocxPlaceMarks.At(paragraphs[0], endOffset, places.End ?? 0, splits: false) is { } behindRange
                ? DocxPlaceMarks.Removed([ReplaceText(behindRange.Xml, offset, endOffset - offset, lines[0], over)], offset + lines[0].Length)
                : [ReplaceText(paragraphs[0], offset, endOffset - offset, lines[0], over)];
        }
        if (hasText) look ??= LookAt(paragraphs, offset, endOffset);
        // The two ends lose their part of the range, each on its own, and are joined with what stays between them.
        bool isWholeParagraphs = true;
        string Trimmed(int i, List<DocxRangeContent.Mark> marks)
        {
            int length = Text(paragraphs[i]).Length;
            int from = i == 0 ? offset : 0, to = i == last ? endOffset : length;
            if (from < 0 || to > length || to < from)
                throw new DocxPlaceOutsideParagraphException(nameof(endOffset), $"Range {from}..{to} is outside paragraph {i}'s {length} characters.", paragraph: i);
            DocxRangePart part = Part(i, from, to, length);
            isWholeParagraphs &= (from == 0 || part.IsOpenBefore) && (to == length || part.IsOpenAfter);
            return part.IsEmpty ? paragraphs[i] : ReplaceText(paragraphs[i], from, to - from, "", part, marks: marks);
        }
        // what stays, in order, each with the ends of bookmarks in it
        var stays = new List<(string Xml, List<DocxRangeContent.Mark> Marks)>();
        void Stays(string xml)
        {
            var marks = new List<DocxRangeContent.Mark>();
            DocxRangeContent.MarksInside(xml, marks);
            stays.Add((xml, marks));
        }
        List<DocxRangeContent.Mark> firstMarks = [], lastMarks = [];
        foreach (string content in ahead ?? []) Stays(content);
        int firstAt = stays.Count;
        stays.Add((Trimmed(0, firstMarks), firstMarks));
        foreach (string content in between) Stays(content);
        int lastAt = last > 0 ? stays.Count : firstAt;
        if (last > 0) stays.Add((Trimmed(last, lastMarks), lastMarks));
        foreach (string content in behind ?? []) Stays(content);
        DocxRangeContent.TakeOutPaired(stays, isOneParagraph: last == 0, isWholeParagraphs);
        string current = stays[firstAt].Xml;
        if (stays.Count > 1)
        {
            string lastTrimmed = stays[lastAt].Xml;
            current = JoinContents(current, stays.Skip(firstAt + 1).Select((stay, i) => firstAt + 1 + i == lastAt ? JoinedContent(stay.Xml) : stay.Xml), lastTrimmed, string.Concat(stays.Take(firstAt).Select(stay => stay.Xml)));
            if (last > 0) current = WithMarkOf(current, lastTrimmed);
        }
        bool isTypedOver = lines.Count == 1 && (last > 0 || endOffset > offset);
        if (lines[0].Length > 0)
            current = places.Start is null ? Put(current, offset, lines[0], look, isTypedOver)
                : DocxPlaceMarks.TypedBefore(current, offset, lines[0].Length, stands => Put(stands, offset, lines[0], look, isTypedOver));
        var result = new List<string>();
        if (lines.Count == 1) { result.Add(current); return result; }
        (int firstRun, int firstRunOffset) = RunAt(current, offset + lines[0].Length);
        // (a rest with nothing in it needs a look for the text put in it, or for what is typed after the last line)
        bool textGoesOn = lines.Skip(1).Any(line => line.Length > 0) && (look is null || lines[lines.Count - 1].Length == 0);
        (string head, string tail) = Split(current, firstRun, firstRunOffset, textGoesOn);
        result.Add(head);
        string Rest(string rest) => afterEnd is not null && HoldsNothing(rest) ? afterEnd(rest) : rest;
        tail = Rest(tail);
        string Same(string rest) => string.Equals(rest, tail, StringComparison.Ordinal) ? tail : rest;
        // Every later line goes before the paragraph's rest (tail) and is split off it again: a plain line's paragraph is the
        // same XML whatever its text, so it is made once with a marker and filled in per line (a 10k-line paste: one split for each rest there is,
        // the styles that follow one another).
        var shapes = new Dictionary<string, ((string Before, string After)? Around, string Next)>(StringComparer.Ordinal);
        ((string Before, string After)? Around, string Next) shape = default;
        string? shapeOf = null;     // the rest shape is of: the same string stays while the lines leave it as it is, so a long rest is not looked up (hashed) for each
        for (int i = 1; i < lines.Count - 1; i++)
        {
            string line = lines[i];
            if (IsPlainLine(line))
            {
                if (!ReferenceEquals(tail, shapeOf))
                {
                    RestCharactersLookedUpForTest += tail.Length;
                    if (!shapes.TryGetValue(tail, out shape)) {
                        string? template = LineTemplate(tail, textGoesOn, look);
                        shapes[tail] = shape = (Around(template), Same(Rest(tail)));
                    }
                    shapeOf = tail;
                }
                if (shape.Around is { } filled)
                {
                    result.Add(string.Concat(filled.Before, DocxEditXmlText.Escape(line), filled.After));
                    tail = shape.Next;
                    continue;
                }
            }
            string withLine = line.Length > 0 ? Put(tail, 0, line, look) : tail;
            (int run, int runOffset) = RunAt(withLine, line.Length);
            (string first, string second) = Split(withLine, run, runOffset, textGoesOn);
            result.Add(first);
            tail = Same(Rest(second));
        }
        string lastLine = lines[lines.Count - 1];
        result.Add(lastLine.Length > 0 ? Put(tail, 0, lastLine, look) : tail);
        return result;
    }

    /// <summary>For tests: the characters of a pasted range's rest that were hashed to find its shape.</summary>
    internal static long RestCharactersLookedUpForTest;

    private const string LineMarker = "\uE000";

    /// <summary>
    /// The paragraph a plain line split off before <paramref name="tail"/> becomes, with <see cref="LineMarker"/> for its text;
    /// null when the split does not leave <paramref name="tail"/> as it was (then each line is split on its own).
    /// </summary>
    private static string? LineTemplate(string tail, bool textGoesOn, string? look)
    {
        if (tail.Contains(LineMarker)) return null;
        string probe = Put(tail, 0, LineMarker, look);
        (int run, int runOffset) = RunAt(probe, LineMarker.Length);
        (string first, string second) = Split(probe, run, runOffset, textGoesOn);
        if (!string.Equals(second, tail, StringComparison.Ordinal)) return null;
        int at = first.IndexOf(LineMarker, StringComparison.Ordinal);
        return at >= 0 && first.IndexOf(LineMarker, at + 1, StringComparison.Ordinal) < 0 ? first : null;
    }

    /// <summary>A line written as one text element the same way whatever its characters: no control character, surrogate, edge space or marker.</summary>
    private static bool IsPlainLine(string line)
    {
        if (line.Length == 0 || char.IsWhiteSpace(line[0]) || char.IsWhiteSpace(line[line.Length - 1])) return false;
        // no tab, break, CR, character XML forbids, pair (a loop: a paste of 100k lines checks every character)
        foreach (char c in line)
            if (c < ' ' || char.IsSurrogate(c) || c == '\uFFFE' || c == '\uFFFF' || c == '\uE000') return false;
        return true;
    }

    /// <summary>The template's XML before and after its one <see cref="LineMarker"/> (a line's paragraph is the two around its text).</summary>
    private static (string Before, string After)? Around(string? template)
    {
        if (template is null || template.IndexOf(LineMarker, StringComparison.Ordinal) is not (>= 0 and var at)
            || template.IndexOf(LineMarker, at + 1, StringComparison.Ordinal) >= 0) return null;
        return (template.Substring(0, at), template.Substring(at + LineMarker.Length));
    }

    /// <summary>
    /// The two paragraphs as one: <paramref name="firstXml"/>'s start tag and properties, then both paragraphs' content; a first
    /// paragraph with nothing in it leaves the properties to the second, unless that has nothing in it either, and keeps its own page break before
    /// (LibreOffice, sw/source/core/doc/docedt.cxx sw_GetJoinFlags: a range from a paragraph's start that does not go on to the other's end joins into that one; sw_JoinText, bJoinPrev).
    /// </summary>
    /// <param name="between">Marks that stood between the two.</param>
    public static string Join(string firstXml, string secondXml, string between = "") => WithMarkOf(JoinContents(firstXml, [between, JoinedContent(secondXml)], secondXml), secondXml);

    /// <summary>
    /// A paragraph made of several, its end the one <paramref name="lastXml"/> had: inserted or deleted in tracked changes when that was, and only then. The ends that are gone take theirs along, in Word
    /// (word-replace-over-ends-probe.ps1, 2026-12-27) and in LibreOffice, where such a change lies over the end itself (sw/source/writerfilter/dmapper/DomainMapper_Impl.cxx CheckParaMarkerRedline).
    /// </summary>
    internal static string WithMarkOf(string xml, string lastXml)
    {
        if (!HasMark(xml) && !HasMark(lastXml)) return xml;
        string? own = DocxParagraphPropertyXml.Child(xml, "rPr");
        string marks = MarksOf(DocxParagraphPropertyXml.Child(lastXml, "rPr"), out _), had = MarksOf(own, out string rest);
        if (marks == had) return xml;
        string prefix = DocxParagraphPropertyXml.PrefixOf(xml);
        // before the run's properties (CT_ParaRPr)
        return DocxParagraphPropertyXml.SetChild(xml, "rPr", marks.Length + rest.Length == 0 ? null : $"<{prefix}rPr>{marks}{rest}</{prefix}rPr>");

        static bool HasMark(string xml) =>
            xml.IndexOf("rPr>", StringComparison.Ordinal) >= 0 && (xml.Contains(":ins ", StringComparison.Ordinal) || xml.Contains(":del ", StringComparison.Ordinal) || xml.Contains(":move", StringComparison.Ordinal));
    }

    /// <summary>
    /// The paragraph with the look <paramref name="lastXml"/>'s mark has, its own tracked marks kept: two paragraphs joined with nothing left in either. LibreOffice, sw/source/core/doc/docedt.cxx
    /// sw_JoinText (the branch for a first one without text: its character attributes reset, the other's put on it); Word's file has the last one's mark too (word-emptied-runs-probe.ps1).
    /// </summary>
    internal static string WithMarkLookOf(string xml, string lastXml)
    {
        string marks = MarksOf(DocxParagraphPropertyXml.Child(xml, "rPr"), out string own);
        MarksOf(DocxParagraphPropertyXml.Child(lastXml, "rPr"), out string look);
        if (own == look) return xml;
        string prefix = DocxParagraphPropertyXml.PrefixOf(xml);
        return DocxParagraphPropertyXml.SetChild(xml, "rPr", marks.Length + look.Length == 0 ? null : $"<{prefix}rPr>{marks}{look}</{prefix}rPr>");
    }

    /// <summary>A mark's properties apart: that it was inserted, deleted or moved in tracked changes, and the <paramref name="rest"/>, its look.</summary>
    private static string MarksOf(string? properties, out string rest)
    {
        rest = "";
        if (properties is null) return "";
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(properties);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return "";
        string marks = "";
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            string element = properties.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
            if (tags[child].LocalName is "ins" or "del" or "moveFrom" or "moveTo") marks += element; else rest += element;
        }
        return marks;
    }

    /// <summary>
    /// A run with <paramref name="text"/> for the paragraph's very end ("": none), when the paragraph does not end in text a run can go on with: new text goes behind whatever stands last, a picture, an
    /// anchor, a mark's end, any element. Word: the same for each of them (word-paragraph-end-probe.ps1, 2026-12-28). LibreOffice: ndtxt.cxx <c>SwTextNode::Update</c> moves neither a bookmark's end,
    /// a tracked change's nor an anchor that stands where text is put in. Null: the last run ends in text, or a link or a field does, whose own rule says where text after it goes. The run looks as the last one with a text (Word: the same).
    /// </summary>
    internal static string? RunAtEnd(string paragraphXml, string text)
    {
        List<DocxEditXmlTag> tags = ParagraphTags(paragraphXml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return null;
        List<int> children = DocxEditXmlTags.ChildrenOf(tags, 0);
        // (marks of a spelling check and runs that hold nothing say nothing)
        int last = children.FindLastIndex(child => tags[child].LocalName is not ("pPr" or "proofErr") && !(tags[child].LocalName == "r" && (HoldsNothing(tags, child) || ContentsOf(child).Count == 0)));
        if (last < 0 || tags[children[last]].LocalName is "hyperlink" or "fldSimple") return null;
        if (tags[children[last]].LocalName == "r")
        {
            List<int> contents = ContentsOf(children[last]);
            if (tags[contents[contents.Count - 1]].LocalName is "t" or "tab" or "br" or "cr" or "fldChar" or "instrText") return null;
        }
        return text.Length == 0 ? "" : RunLikeLast(paragraphXml, text);

        List<int> ContentsOf(int run) => DocxEditXmlTags.ChildrenOf(tags, run).FindAll(content => tags[content].LocalName is not ("rPr" or "lastRenderedPageBreak")
            && !(tags[content].LocalName == "t" && (tags[content].Kind == DocxEditXmlTagKind.Empty || tags[DocxEditXmlTags.CloseOf(tags, content)].Start == tags[content].End)));
    }

    /// <summary>A run with <paramref name="text"/> that looks as the paragraph's last one with a character (<see cref="HoldsCharacter"/>); with none, as its last one; without a run, as its mark.</summary>
    internal static string RunLikeLast(string paragraphXml, string text)
    {
        List<DocxEditXmlTag> tags = ParagraphTags(paragraphXml);
        string prefix = tags[0].Prefix;
        int last = LastRunBefore(paragraphXml, tags, paragraphXml.Length);
        string? look = last < 0 ? DocxParagraphMark.LookOf(paragraphXml, tags) : LookOfRun(paragraphXml, tags, last);
        return $"<{prefix}r>{look}{DocxRunEditor.Pieces(prefix, text)}</{prefix}r>";
    }

    /// <summary>The run's own properties, whole; null: it has none.</summary>
    internal static string? LookOfRun(string paragraphXml, List<DocxEditXmlTag> tags, int run) => DocxEditXmlTags.ChildrenOf(tags, run) is { Count: > 0 } children && tags[children[0]].LocalName == "rPr"
        ? paragraphXml.Substring(tags[children[0]].Start, tags[DocxEditXmlTags.CloseOf(tags, children[0])].End - tags[children[0]].Start) : null;

    /// <summary>The last run before <paramref name="end"/> with a character (<see cref="HoldsCharacter"/>), in a link or a content control too; with none, the last one; -1: no run is there.</summary>
    internal static int LastRunBefore(string paragraphXml, List<DocxEditXmlTag> tags, int end)
    {
        string prefix = tags[0].Prefix;
        int last = -1;
        bool isWithText = false;
        for (int i = 1; i < tags.Count && tags[i].Start < end; i++)
        {
            // (a text box has paragraphs of its own)
            if (tags[i].Kind == DocxEditXmlTagKind.Open && tags[i].LocalName is "drawing" or "pict" or "object" or "AlternateContent") i = DocxEditXmlTags.CloseOf(tags, i);
            else if (tags[i].LocalName == "r" && tags[i].Prefix == prefix && tags[i].Kind == DocxEditXmlTagKind.Open && (HoldsCharacter(paragraphXml, tags, i) is var holds && (holds || !isWithText))) (last, isWithText) = (i, holds);
        }
        return last;
    }

    /// <summary>
    /// Whether the run holds a character of the text: letters, a tab, a break, a symbol, a hyphen, a picture in the line. Not a floating anchor, a note's or a comment's mark: new text behind one looks as the text before it
    /// (word-paragraph-end-probe.ps1 -Looks, 2026-12-28; LibreOffice: an anchor is a place in the text, not a character of it, ndtxt.cxx <c>SwTextNode::Update</c>).
    /// </summary>
    private static bool HoldsCharacter(string xml, List<DocxEditXmlTag> tags, int run) => DocxEditXmlTags.ChildrenOf(tags, run).Exists(content =>
        tags[content].LocalName is "t" or "delText" or "tab" or "br" or "cr" or "sym" or "ptab" or "noBreakHyphen" or "softHyphen" or "pgNum" or "ruby"
        || (DocxRangeContent.HoldsDrawing(tags[content].LocalName) && !DocxRangeContent.IsAnchored(xml.Substring(tags[content].Start, tags[DocxEditXmlTags.CloseOf(tags, content)].End - tags[content].Start))));

    /// <summary>
    /// What a paragraph brings to a join it is not the first of: its children but its properties (refused for a paragraph
    /// that ends a section).
    /// </summary>
    /// <param name="withoutEmptyRuns">Nor its runs that hold nothing, nor marks of a spelling check.</param>
    internal static string JoinedContent(string paragraphXml, bool withoutEmptyRuns = false)
    {
        // most paragraphs: its tag, its properties once, its content and nothing after it
        if (!withoutEmptyRuns && paragraphXml.StartsWith("<w:p", StringComparison.Ordinal) && paragraphXml.EndsWith("</w:p>", StringComparison.Ordinal) && paragraphXml.IndexOf("sectPr", StringComparison.Ordinal) < 0
            && paragraphXml.Length > 4 && paragraphXml[4] is ' ' or '>' && paragraphXml.IndexOf('>') is var open && paragraphXml.IndexOf("</w:pPr>", open, StringComparison.Ordinal) is var properties
            && (properties < 0 ? paragraphXml.IndexOf("<w:pPr", StringComparison.Ordinal) < 0
                : string.CompareOrdinal(paragraphXml, open + 1, "<w:pPr>", 0, 7) == 0 && paragraphXml.IndexOf("<w:pPr", open + 8, StringComparison.Ordinal) < 0))
        {
            int from = properties < 0 ? open + 1 : properties + "</w:pPr>".Length;
            return paragraphXml.Substring(from, paragraphXml.Length - "</w:p>".Length - from);
        }
        List<DocxEditXmlTag> tags = ParagraphTags(paragraphXml);
        if (SectionBreakOf(paragraphXml, tags))
            throw new DocxEditRefusedException("Paragraphs that end a section are not joined yet (the section break would move).");
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return "";
        var content = new StringBuilder();
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
        {
            if (tags[child].LocalName == "pPr" && tags[child].Prefix == tags[0].Prefix) continue;
            if (withoutEmptyRuns && ((tags[child].LocalName == "proofErr" && !DocxNoteFields.IsStand(paragraphXml, tags[child])) || (tags[child].LocalName == "r" && HoldsNothing(tags, child)))) continue;
            content.Append(paragraphXml, tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
        }
        return content.ToString();
    }

    /// <summary>The paragraph with its content (what follows its properties) made another.</summary>
    internal static string WithContent(string paragraphXml, Func<string, string> made)
    {
        List<DocxEditXmlTag> tags = ParagraphTags(paragraphXml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return Opened(paragraphXml, tags[0], made(""));
        int start = tags[0].End, end = tags[DocxEditXmlTags.CloseOf(tags, 0)].Start;
        if (tags[1] is { LocalName: "pPr" } properties && properties.Prefix == tags[0].Prefix) start = tags[DocxEditXmlTags.CloseOf(tags, 1)].End;      // w:pPr is the paragraph's first child (CT_P)
        return paragraphXml.Substring(0, start) + made(paragraphXml.Substring(start, end - start)) + paragraphXml.Substring(end);
    }

    /// <summary>
    /// The first paragraph with the later ones' contents (<see cref="JoinedContent"/>) after its own; when nothing is left in it but something in
    /// <paramref name="lastXml"/>, with the properties of that one but for the page break before, which stays the first's; when nothing is left in either,
    /// with the look of that one's mark (<see cref="WithMarkLookOf"/>).
    /// </summary>
    /// <param name="before">Content that goes before the first one's own.</param>
    /// <param name="takesLast">Whether the properties are <paramref name="lastXml"/>'s, when that is known; null: by what is left, as above.</param>
    internal static string JoinContents(string firstXml, IEnumerable<string> contents, string lastXml, string before = "", bool? takesLast = null)
    {
        List<DocxEditXmlTag> firstTags = ParagraphTags(firstXml);
        if (SectionBreakOf(firstXml, firstTags))
            throw new DocxEditRefusedException("Paragraphs that end a section are not joined yet (the section break would move).");
        if (takesLast ?? (HoldsNothing(firstXml, firstTags) && !HoldsNothing(lastXml)))
        {
            string? pageBreak = DocxParagraphPropertyXml.Child(firstXml, "pageBreakBefore");
            firstXml = DocxParagraphPropertyXml.SetChild(WithPropertiesOf(firstXml, firstTags, lastXml), "pageBreakBefore", pageBreak);
            firstTags = ParagraphTags(firstXml);
        }
        else if (takesLast is null && !ReferenceEquals(firstXml, lastXml) && HoldsNothing(firstXml, firstTags))
        {
            firstXml = WithMarkLookOf(firstXml, lastXml);
            firstTags = ParagraphTags(firstXml);
        }
        var content = new StringBuilder();
        foreach (string part in contents) content.Append(part);
        // by the paragraph's own tags: white space or a comment may follow it in its block
        if (firstTags[0].Kind == DocxEditXmlTagKind.Empty) return Opened(firstXml, firstTags[0], before + content);
        if (before.Length > 0)
        {
            int properties = DocxEditXmlTags.ChildrenOf(firstTags, 0).FindIndex(child => firstTags[child].LocalName == "pPr" && firstTags[child].Prefix == firstTags[0].Prefix);
            firstXml = firstXml.Insert(properties < 0 ? firstTags[0].End : firstTags[DocxEditXmlTags.CloseOf(firstTags, DocxEditXmlTags.ChildrenOf(firstTags, 0)[properties])].End, before);
            firstTags = ParagraphTags(firstXml);
        }
        int closeAt = firstTags[DocxEditXmlTags.CloseOf(firstTags, 0)].Start;
        return firstXml.Substring(0, closeAt) + content + firstXml.Substring(closeAt);
    }

    /// <summary>The paragraph written as one empty tag <paramref name="empty"/> (its first), with content; what follows it in its block stays.</summary>
    private static string Opened(string xml, DocxEditXmlTag empty, string content) =>
        xml.Substring(0, empty.End - 2).TrimEnd() + ">" + content + $"</{empty.Name}>" + xml.Substring(empty.End);

    /// <summary>Whether the paragraph holds nothing drawn: markers between characters and runs without content at most.</summary>
    internal static bool HoldsNothing(string xml) => HoldsNothing(xml, ParagraphTags(xml));

    private static bool HoldsNothing(string xml, List<DocxEditXmlTag> tags)
    {
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return true;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (tags[child].LocalName != "pPr" && !HoldsNothing(tags, child)) return false;
        return true;
    }

    /// <summary>The same of the paragraph's child <paramref name="child"/> (not its properties).</summary>
    internal static bool HoldsNothing(List<DocxEditXmlTag> tags, int child)
    {
        if (tags[child].LocalName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "proofErr" or "permStart" or "permEnd") return true;
        if (tags[child].LocalName != "r") return false;
        foreach (int content in tags[child].Kind == DocxEditXmlTagKind.Empty ? [] : DocxEditXmlTags.ChildrenOf(tags, child))
            if (tags[content].LocalName is not ("rPr" or "lastRenderedPageBreak")
                && !(tags[content].LocalName == "t" && tags[DocxEditXmlTags.CloseOf(tags, content)].Start <= tags[content].End)) return false;
        return true;
    }

    /// <summary>Whether something without a place in the paragraph's text (a picture, a note's mark, an insertion) is the first, or the last, in it: a character there in LibreOffice.</summary>
    internal static bool HasOtherAtEdge(string xml, bool isEnd)
    {
        List<DocxEditXmlTag> tags = ParagraphTags(xml);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return false;
        List<int> children = DocxEditXmlTags.ChildrenOf(tags, 0).FindAll(child => tags[child].LocalName != "pPr" && !HoldsNothing(tags, child));
        if (children.Count == 0) return false;
        int edge = isEnd ? children[children.Count - 1] : children[0];
        if (tags[edge].LocalName == "hyperlink") return false;
        if (tags[edge].LocalName != "r") return true;
        List<int> contents = DocxEditXmlTags.ChildrenOf(tags, edge).FindAll(content => tags[content].LocalName is not ("rPr" or "lastRenderedPageBreak"));
        return tags[isEnd ? contents[contents.Count - 1] : contents[0]].LocalName is not ("t" or "tab" or "br" or "cr" or "fldChar" or "instrText");
    }

    /// <summary>Whether the run <paramref name="runXml"/> holds nothing but its properties.</summary>
    internal static bool IsEmptyRun(string runXml) => EmptyRun.IsMatch(runXml);

    /// <summary>The paragraph with the whole w:pPr of <paramref name="fromXml"/> in place of its own.</summary>
    private static string WithPropertiesOf(string xml, List<DocxEditXmlTag> tags, string fromXml)
    {
        string properties = "";
        List<DocxEditXmlTag> from = ParagraphTags(fromXml);
        if (from[0].Kind != DocxEditXmlTagKind.Empty)
            foreach (int child in DocxEditXmlTags.ChildrenOf(from, 0))
                if (from[child].LocalName == "pPr" && from[child].Prefix == from[0].Prefix)
                    properties = fromXml.Substring(from[child].Start, from[DocxEditXmlTags.CloseOf(from, child)].End - from[child].Start);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty)
            return properties.Length == 0 ? xml : Opened(xml, tags[0], properties);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (tags[child].LocalName == "pPr" && tags[child].Prefix == tags[0].Prefix)
                return xml.Substring(0, tags[child].Start) + properties + xml.Substring(tags[DocxEditXmlTags.CloseOf(tags, child)].End);
        return xml.Insert(tags[0].End, properties);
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
        List<int> children = DocxEditXmlTags.ChildrenOf(tags, 0);
        foreach (int child in children)
        {
            if (tags[child].LocalName != "sectPr") continue;
            if (children.Count == 1) return "";      // Word writes no empty w:pPr
            int end = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
            return properties.Substring(0, tags[child].Start) + properties.Substring(end);
        }
        return properties;
    }

    /// <summary>
    /// The new paragraph's start tag without the ids Word gives each paragraph (<c>w14:paraId</c>, <c>w14:textId</c>, unique in
    /// the document per [MS-DOCX]; section not checked, from memory) - a copy would repeat them; they are optional.
    /// </summary>
    internal static string WithoutParagraphIds(string startTag)
        => Regex.Replace(startTag, @"\s+[A-Za-z0-9_]+:(paraId|textId)\s*=\s*(""[^""]*""|'[^']*')", "");

    internal static string? RunPropertiesOf(string run)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(run);
        if (tags[0].Kind == DocxEditXmlTagKind.Empty) return null;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, 0))
            if (tags[child].LocalName == "rPr")
                return run.Substring(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
        return null;
    }

    /// <summary>A run of the look of <paramref name="run"/> that holds <paramref name="content"/>.</summary>
    internal static string RunHolding(string run, string content)
    {
        string name = run.Substring(1, run.IndexOfAny([' ', '>', '/', '\t', '\r', '\n']) - 1);
        return $"<{name}>{RunPropertiesOf(run)}{content}</{name}>";
    }

    private static string RunWithProperties(string prefix, string? runProperties) => $"<{prefix}r>{runProperties}</{prefix}r>";
}
