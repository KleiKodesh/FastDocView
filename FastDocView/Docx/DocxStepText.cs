using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// One change of the text, as an edit's is told: the text from <paramref name="Offset"/> of <paramref name="Block"/> to <paramref name="EndOffset"/> of <paramref name="EndBlock"/> became <paramref name="Put"/>. Beside that,
/// what stands in the text without a length: how many are before the start and the end at their offsets (<see cref="DocxParagraphEdit.PlacesBefore"/>), and how many were put in at the end of what was put in.
/// </summary>
/// <param name="Lines">How many paragraphs what was put in is on (a change over paragraphs); <paramref name="Put"/> is what it put in the first one, <paramref name="PutLast"/> in the last (null: one paragraph).</param>
public readonly record struct DocxChangedText(int Block, int Offset, int EndBlock, int EndOffset, string Put, int PlacesBefore, int EndPlacesBefore, int Things, int Lines = 1, string? PutLast = null)
{
    /// <summary>In one block before and after.</summary>
    public bool IsInBlock => EndBlock == Block && Lines == 1;
}

/// <summary>
/// What an undo or a redo did to the text. VS Code tells its own by the content changes themselves (textModel.ts _applyUndo -> _applyUndoRedoEdits), so what stood at a place follows it; LibreOffice's
/// step holds the two places its text and its objects stood between (undobj.cxx SwUndRng::SetPaM, an object being a character there).
/// </summary>
/// <param name="IsKnown">False: changes at several places of the body, or blocks that are no paragraphs came or went; what stands in the blocks told is to be read again.</param>
/// <param name="Changes">Null, when known: no text and nothing that stands in it is another, only looks. Several: of one table, a cell each, in order, all told on the text before.</param>
public readonly record struct DocxStepText(bool IsKnown, DocxChangedText[]? Changes)
{
    internal static DocxStepText None => new(true, null);
    internal static DocxStepText Unknown => default;

    /// <summary>This, then <paramref name="next"/>; <paramref name="isInPlace"/>: neither added or took away a block.</summary>
    internal DocxStepText Then(DocxStepText next, bool isInPlace) =>
        !IsKnown || !next.IsKnown || (Changes is not null && (next.Changes is not null || !isInPlace)) ? Unknown : new(true, Changes ?? next.Changes);

    /// <summary>Of a paragraph, as it was and as it is. <paramref name="caret"/>: where the step leaves it, the change's end among letters or things alike (one of two pictures).</summary>
    internal static DocxStepText Of(int block, string before, string after, DocxCaret? caret) => OfParagraphs(block, 1, _ => before, 1, _ => after, caret);

    /// <summary>
    /// Of paragraphs in the place of others, from block <paramref name="first"/> on, one change at one place: read from their two ends up to where they differ, what is between told by its count. A block that is no
    /// paragraph on the way: not known.
    /// </summary>
    internal static DocxStepText OfParagraphs(int first, int wasCount, Func<int, string> was, int nowCount, Func<int, string> now, DocxCaret? caret)
    {
        if (wasCount == 0 || nowCount == 0) return Unknown;
        var held = new Dictionary<(bool IsNow, int At), Side?>();
        Side? Read(bool isNow, int at)
        {
            if (!held.TryGetValue((isNow, at), out Side? side)) held[(isNow, at)] = side = Side.Of((isNow ? now : was)(at));
            return side;
        }
        // (from the first on, from the last back)
        bool? IsSame(int at, bool fromEnd) => Read(false, fromEnd ? wasCount - 1 - at : at) is { } one && Read(true, fromEnd ? nowCount - 1 - at : at) is { } other ? one.IsSame(other) : null;

        // one of either is kept, whatever is the same: the change is in it, or beside it
        int most = Math.Min(wasCount, nowCount) - 1, front = 0, behind = 0;
        if (caret is { } left && nowCount - 1 - (left.Block - first) is var under && under >= 0 && under <= most && left.Block >= first)
        {
            while (behind < under && IsSame(behind, fromEnd: true) == true) behind++;
            if (behind < under) (behind, caret) = (0, null);
        }
        else caret = null;
        while (front < most - behind && IsSame(front, fromEnd: false) is { } isSame) { if (!isSame) break; front++; }
        bool isCaretInLast = caret is { } there && nowCount - 1 - (there.Block - first) == behind;
        while (behind < most - front && IsSame(behind, fromEnd: true) is { } isSame) { if (!isSame) break; behind++; isCaretInLast = false; }

        Joined? Between(bool isNow, int count)
        {
            int left = count - front - behind;
            if (Read(isNow, front) is not { } head || Read(isNow, count - 1 - behind) is not { } last) return null;
            // (a character of its own for what is between: nothing on the other side is the same)
            return left == 1 ? new Joined([head]) : left == 2 ? new Joined([head, last]) : new Joined([head, new Side(isNow ? "\uFFFF" : "\uFFFE", []), last]) { Between = left - 2 };
        }
        if (Between(false, wasCount) is not { } before || Between(true, nowCount) is not { } after) return Unknown;
        if (Changed(before, after, isCaretInLast ? after.LastStart + caret!.Value.Offset : null, caret?.PlacesBefore ?? 0) is not { } change) return None;
        (int line, int offset) = before.PlaceOf(change.Start);
        (int endLine, int endOffset) = before.PlaceOf(change.End);
        (int putLine, _) = after.PlaceOf(change.Start);
        (int putEndLine, int putEnd) = after.PlaceOf(change.PutEnd);
        bool isOne = putLine == putEndLine;
        string put = isOne ? after.Text.Substring(change.Start, change.PutEnd - change.Start) : after.Text.Substring(change.Start, after.Text.IndexOf(DocxTableText.ParagraphMark, change.Start) - change.Start);
        return new(true, [new DocxChangedText(first + front + line, offset, first + front + endLine, endOffset, put, change.PlacesBefore, change.EndPlaces, change.Things,
            putEndLine - putLine + 1, isOne ? null : after.Text.Substring(change.PutEnd - putEnd, putEnd))]);
    }

    /// <summary>
    /// Of a table's rows, a change for each cell in which something is another (<paramref name="textStart"/>: where the rows' text starts in the block's); cells added or taken away: not known.
    /// </summary>
    internal static DocxStepText Of(int block, DocxTableText before, DocxTableText after, DocxCaret? caret, int textStart)
    {
        List<(int First, int Last)> were = Cells(before), are = Cells(after);
        if (were.Count != are.Count) return Unknown;
        var changes = new List<DocxChangedText>();
        for (int i = 0; i < were.Count; i++)
        {
            if (IsSame(were[i], are[i])) continue;
            if (Whole(before, were[i]) is not { } was || Whole(after, are[i]) is not { } now) return Unknown;
            int start = textStart + before.Paragraphs[were[i].First].TextStart;
            int? at = caret is { } left && left.Block == block ? left.Offset - textStart - after.Paragraphs[are[i].First].TextStart : null;
            if (Changed(was, now, at, caret?.PlacesBefore ?? 0) is not { } change) continue;
            changes.Add(new DocxChangedText(block, start + change.Start, block, start + change.End, now.Text.Substring(change.Start, change.PutEnd - change.Start), change.PlacesBefore, change.EndPlaces, change.Things));
        }
        return new(true, changes.Count == 0 ? null : [.. changes]);

        // (paragraphs one after another of one cell: a table in it stands between two of them)
        static List<(int, int)> Cells(DocxTableText table)
        {
            var cells = new List<(int, int)>();
            for (int i = 0, first = 0; i < table.Paragraphs.Count; i++)
                if (i + 1 == table.Paragraphs.Count || !ReferenceEquals(table.Paragraphs[i + 1].Cell, table.Paragraphs[i].Cell)) { cells.Add((first, i)); first = i + 1; }
            return cells;
        }
        bool IsSame((int First, int Last) was, (int First, int Last) now)
        {
            if (was.Last - was.First != now.Last - now.First) return false;
            for (int i = 0; i <= was.Last - was.First; i++)
                if (before.Paragraphs[was.First + i] is var one && after.Paragraphs[now.First + i] is var other
                    && (one.End - one.Start != other.End - other.Start || string.CompareOrdinal(before.Xml, one.Start, after.Xml, other.Start, one.End - one.Start) != 0)) return false;
            return true;
        }
        static Joined? Whole(DocxTableText table, (int First, int Last) cell)
        {
            var sides = new Side[cell.Last - cell.First + 1];
            for (int i = 0; i < sides.Length; i++)
            {
                if (Side.Of(table.XmlOf(table.Paragraphs[cell.First + i])) is not { } side) return null;
                sides[i] = side;
            }
            return new Joined(sides);
        }
    }

    /// <summary>Of a step over blocks not read for it: one that only gives looks is told by its kind.</summary>
    internal static DocxStepText Of(DocxEditStepKind kind) => kind is DocxEditStepKind.Format or DocxEditStepKind.Style or DocxEditStepKind.Paragraph or DocxEditStepKind.List ? None : Unknown;

    /// <summary>Whether a step of this kind is made at one place.</summary>
    internal static bool IsAtOnePlace(DocxEditStepKind kind) => kind is DocxEditStepKind.Typing or DocxEditStepKind.Delete or DocxEditStepKind.NewParagraph or DocxEditStepKind.Paste;

    /// <summary>What stands in a text without a length, and where in the XML it is.</summary>
    private readonly record struct Thing(int Position, string Xml, int Start, int Length)
    {
        /// <summary>The same, whatever its looks: a note's mark and a control are told with their runs, which a format writes in.</summary>
        public bool IsSame(Thing other) => (Length == other.Length && string.CompareOrdinal(Xml, Start, other.Xml, other.Start, Length) == 0) || WithoutLooks == other.WithoutLooks;

        private string WithoutLooks
        {
            get
            {
                string xml = Xml.Substring(Start, Length);
                List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(xml);
                var bare = new StringBuilder();
                int kept = 0;
                for (int i = 0; i < tags.Count; i++)
                {
                    if (tags[i].LocalName != "rPr") continue;
                    bare.Append(xml, kept, tags[i].Start - kept);
                    i = DocxEditXmlTags.CloseOf(tags, i);
                    kept = tags[i].End;
                }
                return bare.Append(xml, kept, xml.Length - kept).ToString();
            }
        }
    }

    /// <summary>A paragraph's text and what stands in it.</summary>
    private sealed class Side(string text, List<Thing> things)
    {
        public readonly string Text = text;
        public readonly List<Thing> Things = things;

        /// <summary>Null: no paragraph, or one whose text can not be read.</summary>
        public static Side? Of(string xml)
        {
            if (!IsParagraph(xml)) return null;
            try
            {
                string text = DocxNoteFields.TakenFrom(ref xml) is null ? string.Concat(DocxRunEditor.Runs(xml, keepsCodes: true).Select(run => run.text)) : DocxNoteFields.TextOfStands(xml, keepsCodes: true);
                return new Side(text, DocxRangeContent.Items(xml).FindAll(item => item.HasPlace).ConvertAll(item => new Thing(item.Position, xml, item.Start, item.End - item.Start)));
            }
            catch (DocxEditRefusedException) { return null; }
        }

        public bool IsSame(Side other)
        {
            if (Text != other.Text || Things.Count != other.Things.Count) return false;
            for (int i = 0; i < Things.Count; i++) if (Things[i].Position != other.Things[i].Position || !Things[i].IsSame(other.Things[i])) return false;
            return true;
        }

        private static bool IsParagraph(string xml)
        {
            int start = 0;
            while (start < xml.Length && char.IsWhiteSpace(xml[start])) start++;
            int end = start;
            while (end < xml.Length && xml[end] is not ('>' or '/') && !char.IsWhiteSpace(xml[end])) end++;
            return end - start > 1 && xml[start] == '<' && xml[end - 1] == 'p' && xml[end - 2] is '<' or ':';
        }
    }

    /// <summary>Paragraphs as one text, a mark between two.</summary>
    private sealed class Joined
    {
        public readonly string Text;
        public readonly List<Thing> Things = [];
        private readonly int[] _starts;
        /// <summary>How many paragraphs the second of three stands for.</summary>
        public int Between = 1;

        public Joined(Side[] sides)
        {
            Text = sides.Length == 1 ? sides[0].Text : string.Join(DocxTableText.ParagraphMark.ToString(), sides.Select(side => side.Text));
            _starts = new int[sides.Length];
            for (int i = 0, start = 0; i < sides.Length; start += sides[i++].Text.Length + 1)
            {
                _starts[i] = start;
                foreach (Thing thing in sides[i].Things) Things.Add(thing with { Position = start + thing.Position });
            }
        }

        public int LastStart => _starts[_starts.Length - 1];

        /// <summary>In which paragraph, counted from the first, a place of <see cref="Text"/> is, and where in it.</summary>
        public (int Line, int Offset) PlaceOf(int at)
        {
            int i = _starts.Length - 1;
            while (_starts[i] > at) i--;
            return (i + (i == 2 ? Between - 1 : 0), at - _starts[i]);
        }
    }

    /// <summary>The text [Start, End) of <paramref name="before"/> became [Start, PutEnd) of <paramref name="after"/>; null: nothing is another. <paramref name="caret"/>: in <paramref name="after"/>, with <paramref name="placesAtCaret"/> things there before it.</summary>
    private static (int Start, int End, int PutEnd, int PlacesBefore, int EndPlaces, int Things)? Changed(Joined before, Joined after, int? caret, int placesAtCaret)
    {
        (string text, string now, List<Thing> was, List<Thing> puts) = (before.Text, after.Text, before.Things, after.Things);
        Thing Was(int fromEnd) => was[was.Count - 1 - fromEnd];
        Thing Put(int fromEnd) => puts[puts.Count - 1 - fromEnd];
        int shorter = Math.Min(text.Length, now.Length), fewer = Math.Min(was.Count, puts.Count), first = 0, last = 0, start = 0, suffix = 0;
        // what stands behind the caret, when it stood there before
        if (caret is { } at && at >= 0 && now.Length - at is var tail && tail >= 0 && tail <= text.Length && string.CompareOrdinal(text, text.Length - tail, now, at, tail) == 0)
        {
            int behind = puts.Count, there = placesAtCaret;
            for (int i = 0; i < puts.Count; i++) if (puts[i].Position < at || (puts[i].Position == at && there-- > 0)) behind--;
            bool stood = behind <= was.Count && (behind == was.Count || text.Length - Was(behind).Position >= tail);
            for (int i = 0; stood && i < behind; i++) stood = text.Length - Was(i).Position == now.Length - Put(i).Position && Was(i).IsSame(Put(i));
            if (stood) (suffix, last) = (tail, behind);
        }
        while (start < shorter - suffix && text[start] == now[start]) start++;
        if (start > 0 && ((start < text.Length && char.IsLowSurrogate(text[start])) || (start < now.Length && char.IsLowSurrogate(now[start])))) start--;
        while (first < fewer - last && was[first].Position == puts[first].Position && was[first].Position <= start && was[first].IsSame(puts[first])) first++;
        if (first < was.Count) start = Math.Min(start, was[first].Position);
        if (first < puts.Count) start = Math.Min(start, puts[first].Position);
        while (suffix < shorter - start && text[text.Length - 1 - suffix] == now[now.Length - 1 - suffix]) suffix++;
        if (suffix > 0 && char.IsLowSurrogate(now[now.Length - suffix])) suffix--;
        while (last < fewer - first && text.Length - Was(last).Position == now.Length - Put(last).Position && text.Length - Was(last).Position <= suffix && Was(last).IsSame(Put(last))) last++;
        if (first + last < was.Count) suffix = Math.Min(suffix, text.Length - Was(last).Position);
        if (first + last < puts.Count) suffix = Math.Min(suffix, now.Length - Put(last).Position);

        int end = text.Length - suffix, putEnd = now.Length - suffix;
        if (start == end && start == putEnd && first + last == was.Count && first + last == puts.Count) return null;
        int placesBefore = 0, endPlaces = 0, things = 0;
        for (int i = 0; i < was.Count - last; i++)
        {
            if (i < first && was[i].Position == start) placesBefore++;
            if (was[i].Position == end) endPlaces++;
        }
        for (int i = first; i < puts.Count - last; i++) if (puts[i].Position == putEnd) things++;
        return (start, end, putEnd, placesBefore, endPlaces, things);
    }
}
