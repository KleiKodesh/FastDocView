using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// The two ends of a content control round blocks of the body, each a block of its own (<see cref="WordDocumentBlockKind.ContentControlStart"/>): inside the control the body's own edits are made as anywhere;
/// here is what an edit over an end does. A file cannot say that a part of a paragraph is in such a control, so what LibreOffice does there (sw/source/writerfilter/dmapper/DomainMapper.cxx
/// LN_CT_SdtBlock_sdtContent: ordinary paragraphs, joined as any) could not be saved; it is done as Word does (scripts/word-body-control-probe.ps1, 2026-12-28): an edit takes both ends or none.
/// </summary>
public sealed partial class DocxWindowedDocument
{
    /// <summary>The ends among the blocks <paramref name="first"/>..<paramref name="last"/> whose other end is not among them: ends of controls begun before, then starts of ones that go on. Work: the ends there are.</summary>
    private List<int> UnpairedControlEndsLocked(int first, int last)
    {
        var unpaired = new List<int>();
        if (last < first || _index is not { } index) return unpaired;
        var starts = 0;
        foreach ((int block, bool isStart) in index.ControlEdgesIn(first, last))
        {
            if (isStart) { unpaired.Add(block); starts++; }
            else if (starts > 0) { unpaired.RemoveAt(unpaired.Count - 1); starts--; }
            else unpaired.Add(block);
        }
        return unpaired;
    }

    private bool IsControlEdgeLocked(int block) => block >= 0 && block < _blocks.BlockCount && _blocks.BlockKindOf(block).IsControlEdge();

    /// <summary>
    /// A whole document's range takes the controls it begins and ends in too: their ends before the first paragraph and after the last one are in it.
    /// </summary>
    private void WithControlEndsOfWholeLocked(ref int blockIndex, int offset, ref int endBlock, int endOffset)
    {
        if (offset != DocxParagraphReplaceRange.DocumentEdge || endOffset != DocxParagraphReplaceRange.DocumentEdge) return;
        while (IsControlEdgeLocked(blockIndex - 1)) blockIndex--;
        while (IsControlEdgeLocked(endBlock + 1)) endBlock++;
    }

    /// <summary>
    /// What a range that takes one end of a control and not the other becomes: the end stays, and each side of it has its own part of the range, never joined over it. The new text goes to where the range
    /// begins (Word gives it a paragraph of its own when that is before the control).
    /// </summary>
    private List<ReplacedPart> RangeOverControlEndsLocked(DocxLiveBody live, int blockIndex, int offset, int endBlock, int endOffset, string[] lines, DocxPastedParagraph[]? pastedParagraphs, DocxRangePlaces places, int typedBefore, List<int> ends)
    {
        int first = ends[0], last = ends[ends.Count - 1];
        List<ReplacedPart> parts = RangeReplacedLocked(live, blockIndex, offset, first - 1, DocxParagraphReplaceRange.DocumentEdge, lines, pastedParagraphs, new DocxRangePlaces(places.Start, null), typedBefore, isPart: true);
        // what lies between two such ends goes: its marks with those of the part behind
        var between = new DocxTakenOutParagraphs();
        var gaps = new StringBuilder();
        for (int i = 0; i < ends.Count; i++)
        {
            parts.Add(new ReplacedPart(LiveBlockLocked(live, ends[i]), true));
            if (i + 1 < ends.Count) TakeOutBlocksLocked(live, ends[i] + 1, ends[i + 1] - 1, between, gaps);
        }
        parts.AddRange(RangeReplacedLocked(live, last + 1, DocxParagraphReplaceRange.DocumentEdge, endBlock, endOffset, [""], null, new DocxRangePlaces(null, places.End), isPart: true, taken: between, takenGaps: gaps));
        return parts;
    }

    /// <summary>
    /// The next paragraph joined to <paramref name="blockIndex"/>, markup between the two (a bookmark or comment range end, a proofing mark: blocks of their own, kind Other) kept, after the joined paragraph.
    /// Over the end of a control nothing is joined, but a control round the one paragraph alone goes into the text of the paragraph made, whole.
    /// </summary>
    private DocxEditOutcome JoinNextLocked(DocxLiveBody live, int blockIndex, int typedBefore)
    {
        int next = blockIndex + 1;
        var gap = new StringBuilder();
        for (; next < _blocks.BlockCount && _blocks.BlockKindOf(next).DrawsNothing(); next++)
        {
            if (_blocks.BlockKindOf(next).IsControlEdge()) continue;
            string markup = CurrentBlockXmlLocked(next);
            // only empty markup is passed over: a block of its own with content stays between
            if (DocxEditXmlTags.Read(markup).Any(tag => tag.LocalName is "p" or "t" or "tbl" or "drawing" or "pict" or "object"))
                throw new DocxEditRefusedException("Content lies between the two paragraphs: they are not joined.");
            if (!string.IsNullOrWhiteSpace(markup)) gap.Append(LiveBlockLocked(live, next));
        }
        ThrowUnlessParagraph(next);
        int from = blockIndex, to = next;
        string first = CurrentBlockXmlLocked(blockIndex), second = CurrentBlockXmlLocked(next);
        List<int> ends = UnpairedControlEndsLocked(blockIndex + 1, next - 1);
        if (ends.Count > 0)
        {
            bool isStart = _blocks.BlockKindOf(ends[0]) == WordDocumentBlockKind.ContentControlStart;
            // (one control's end and another's start: both would be cut)
            if (isStart != (_blocks.BlockKindOf(ends[ends.Count - 1]) == WordDocumentBlockKind.ContentControlStart)) return new DocxEditOutcome(false);
            int other = isStart ? next : blockIndex;
            for (int i = 0; i < ends.Count; i++)
            {
                do other += isStart ? 1 : -1; while (other >= 0 && other < _blocks.BlockCount && _blocks.BlockKindOf(other) == WordDocumentBlockKind.Other);
                if (!IsControlEdgeLocked(other) || (_blocks.BlockKindOf(other) == WordDocumentBlockKind.ContentControlStart) == isStart) return new DocxEditOutcome(false);      // more in it than the one paragraph
            }
            if (isStart) (second, to, gap) = (InTextLocked(live, ends[0], next, other), other, new StringBuilder());
            else (first, from, gap) = (InTextLocked(live, other, blockIndex, ends[ends.Count - 1]), other, new StringBuilder());
        }
        int joinedAt = DocxParagraphEditor.Text(first, keepsCodes: true).Length;
        string joined = DirectedLocked(DocxParagraphEditor.Join(first, second), joinedAt, "", typedBefore);
        SpliceBlocksLocked(live, from, to, joined + gap);
        // the paragraph end taken out comes back: the caret past it, at the next one's start (SwUndRng::SetPaM: the range's end)
        var outcome = new DocxEditOutcome(true) { Carets = new(new(next, 0, 0), new(from, joinedAt, DocxRangeContent.PlaceCount(first, joinedAt))) };
        return from == blockIndex ? outcome : outcome with { CaretBlock = from, CaretOffset = joinedAt };
    }

    /// <summary>Paragraph <paramref name="paragraph"/> with the controls round it (blocks <paramref name="first"/>..<paramref name="last"/>: their ends, and markup between them) in its text.</summary>
    private string InTextLocked(DocxLiveBody live, int first, int paragraph, int last)
    {
        string Markup(int from, int to) => string.Concat(Enumerable.Range(from, to - from).Select(block => LiveBlockLocked(live, block).Trim()));
        return DocxParagraphEditor.WithContent(CurrentBlockXmlLocked(paragraph), content => Markup(first, paragraph) + content + Markup(paragraph + 1, last + 1));
    }

    /// <summary>The content controls round the blocks an edit of many places comes by, in block order: each end is passed once.</summary>
    private sealed class ControlWalk(DocxWindowedDocument document)
    {
        private readonly DocxRandomAccessIndex? _index = document._index is { } index && index.ControlEdgesBefore(int.MaxValue) > 0 ? index : null;
        private readonly List<(int Start, bool? IsLocked)> _around = [];
        private IEnumerator<(int Block, bool IsStart)>? _ends;
        private (int Block, bool IsStart) _next;
        private int _at;

        /// <summary>The document has none.</summary>
        public bool IsEmpty => _index is null;

        private void To(int block)
        {
            if (_ends is null || block < _at)
            {
                _around.Clear();
                foreach (int start in _index!.ControlsAround(block)) _around.Add((start, null));
                _ends = _index.ControlEdgesIn(block, int.MaxValue).GetEnumerator();
                Next();
            }
            for (; _next.Block < block; Next())
                if (_next.IsStart) _around.Add((_next.Block, null));
                else _around.RemoveAt(_around.Count - 1);
            _at = block;
            void Next() { if (_ends!.MoveNext()) _next = _ends.Current; else _next = (int.MaxValue, false); }
        }

        /// <summary>Their first blocks, the outermost first.</summary>
        public int[] Around(int block)
        {
            if (IsEmpty) return [];
            To(block);
            return _around.Select(control => control.Start).ToArray();
        }

        /// <summary>The block is in a control whose text a replace leaves as it is (<see cref="DocxTableText.KeepsItsText(string)"/>).</summary>
        public bool IsLocked(int block)
        {
            if (IsEmpty) return false;
            To(block);
            for (int i = 0; i < _around.Count; i++)
            {
                (int start, bool? isLocked) = _around[i];
                if (isLocked is null) _around[i] = (start, isLocked = DocxTableText.KeepsItsText(document.LiveBlockLocked(document._live!, start)));
                if (isLocked == true) return true;
            }
            return false;
        }

        public bool HasEnds(int first, int last) => !IsEmpty && _index!.ControlEdgesBefore(last + 1) > _index.ControlEdgesBefore(first);
    }
}
