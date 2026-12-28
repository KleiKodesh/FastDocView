using System.Text;
using FastDocView.Docx;

namespace FastDocView.Tests;

/// <summary>
/// What a key costs in a document read from its file: the paragraph it changes, whatever the document's length. The table's buffers and what they hold go over an edit
/// (<see cref="DocxCompactBlockTable.TakeBuffersOf"/>); before, every key made them anew (about 750 KB) and read the paragraphs around it again from the file.
/// </summary>
internal static class DocxTypingCostTest
{
    public static void Run(int paragraphs)
    {
        TestReport.Step($"A key's cost: 1,000 and {paragraphs:N0} paragraphs");
        RunRing();
        bool verified = DocxWindowedDocument.VerifiesTreeBoundsForTest;
        var costs = new List<(int Paragraphs, long Letter, long LetterMost, long EnterMost, long Made)>();
        foreach (int count in new[] { 1000, paragraphs })
        {
            var body = new StringBuilder();
            for (int i = 0; i < count; i++) body.Append($"<w:p><w:r><w:t>paragraph {i % 1000:000} with some ordinary text to fill the line {i * 7919 % 1009}</w:t></w:r></w:p>");
            string path = Path.Combine(TestReport.OutputDirectory, $"typing-cost-{count}.docx");
            DocxFindReplaceTest.WritePackage(path, body.ToString());
            using DocxWindowedDocument document = DocxWindowedDocument.Open(path, new WordIndexPolicy { ForcedMode = WordIndexMode.Sidecar, CacheDirectory = Path.Combine(TestReport.OutputDirectory, "typing-cost") });
            document.ScanAhead(int.MaxValue);
            // each edit checked first: what is kept over it is what the body holds
            DocxWindowedDocument.VerifiesTreeBoundsForTest = true;
            try
            {
                var random = new Random(count);
                for (int i = 0; i < 300; i++)
                {
                    int at = count / 2 + random.Next(-30, 30), offset = random.Next(Math.Min(5, TextLength(document, at) + 1)), last = at + 1 + random.Next(3);
                    switch (random.Next(6))
                    {
                        case 0: document.ApplyParagraphEdit(at, new DocxParagraphReplaceRange(offset, at, offset, ["", ""])); break;
                        case 1: document.ApplyParagraphEdit(at, new DocxParagraphReplaceRange(offset, last, Math.Min(1, TextLength(document, last)), [""])); break;
                        case 2: document.Undo(); break;
                        case 3: document.Redo(); break;
                        case 4: document.RenderBlocks(at + random.Next(-200, 200), 40); break;
                        default: document.ApplyParagraphEdit(at, new DocxParagraphReplaceText(offset, 0, "ab")); break;
                    }
                }
                // (a difference throws in the edit itself)
                TestReport.Check(true, $"{count:N0} paragraphs: 300 edits, undos, redos and windows, what is kept is what the body holds after each");
            }
            finally { DocxWindowedDocument.VerifiesTreeBoundsForTest = false; }
            try
            {
                int block = document.BlockCount / 2, offset = 0;
                for (int i = 0; i < 20; i++) document.ApplyParagraphEdit(block, new DocxParagraphReplaceText(offset++, 0, "x"));
                long total = 0, letterMost = 0, enterMost = 0, made = 0;
                for (int key = 1; key <= 500; key++)
                {
                    bool isEnter = key % 50 == 0;
                    long read = DocxCompactBlockTable.ReadBytesForTest, bytes = GC.GetAllocatedBytesForCurrentThread();
                    document.ApplyParagraphEdit(block, isEnter ? new DocxParagraphReplaceRange(offset, block, offset, ["", ""]) : new DocxParagraphReplaceText(offset, 0, "x"));
                    made += GC.GetAllocatedBytesForCurrentThread() - bytes;
                    read = DocxCompactBlockTable.ReadBytesForTest - read;
                    if (isEnter) enterMost = Math.Max(enterMost, read); else { total += read; letterMost = Math.Max(letterMost, read); }
                    (block, offset) = isEnter ? (block + 1, 0) : (block, offset + 1);
                }
                costs.Add((count, total / 490, letterMost, enterMost, made / 500));
            }
            finally { DocxWindowedDocument.VerifiesTreeBoundsForTest = verified; }
        }
        string said = string.Join("; ", costs.Select(cost => $"{cost.Paragraphs:N0} paragraphs: a letter reads {cost.Letter:N0} bytes of the body ({cost.LetterMost:N0} at most), an Enter {cost.EnterMost:N0} at most, a key makes {cost.Made / 1024:N0} KB"));
        TestReport.Check(costs.All(cost => cost.Letter <= 4096 && cost.LetterMost <= 1 << 17 && cost.EnterMost <= 1 << 17), $"what a key reads does not follow the document: {said}");
        TestReport.Check(costs.All(cost => cost.Made <= 200 * 1024), "a key makes no buffer anew (they alone were 750 KB)");
    }

    /// <summary>What is held, followed over random changes before, in, over and after it, against the bytes themselves; and most of it is still held.</summary>
    private static void RunRing()
    {
        const int Capacity = 64;
        var random = new Random(7);
        var part = new List<byte>(Enumerable.Range(0, 400).Select(_ => (byte)random.Next(256)));
        var ring = new WordIndexByteRing(Capacity, Capacity);
        string? wrong = null;
        int before = 0, inside = 0, overStart = 0, overEnd = 0, after = 0, keptAll = 0;
        for (int i = 0; i < 20000 && wrong is null; i++)
        {
            if (ring.IsEmpty || random.Next(3) == 0)
            {
                var read = new byte[random.Next(1, Capacity)];
                ring.Fill(new MemoryStream(part.ToArray()), random.Next(part.Count - read.Length), read, 0);
            }
            int at = random.Next(part.Count + 1), removed = Math.Min(random.Next(40), part.Count - at), added = part.Count > 500 ? 0 : random.Next(40);
            long start = ring.Start, end = ring.End;
            part.RemoveRange(at, removed);
            part.InsertRange(at, Enumerable.Range(0, added).Select(_ => (byte)random.Next(256)));
            while (part.Count < 200) part.Add((byte)random.Next(256));      // (past the end: of no reader here)
            ring.Follow(at, removed, added, new MemoryStream(part.ToArray()));
            if (at >= end) after++; else if (at + removed <= start) before++; else if (at < start) overStart++; else if (at + removed >= end) overEnd++; else inside++;
            // a change that does not touch what is held keeps all of it
            if (at >= end && (ring.Start, ring.End) != (start, end) || at < end && at + removed <= start && (ring.Start, ring.End) != (start + added - removed, end + added - removed)) wrong = "not kept where it stood";
            else if (at >= end || at + removed <= start) keptAll++;
            if (ring.IsEmpty) continue;
            var held = new byte[ring.End - ring.Start];
            if (ring.End > part.Count || ring.CopyFrom(ring.Start, held, 0, held.Length) != held.Length || !held.AsSpan().SequenceEqual(part.GetRange((int)ring.Start, held.Length).ToArray())) wrong = "other bytes than the part's";
            if (wrong is not null) wrong += $": [{start}, {end}) held, {removed} bytes at {at} became {added}, now [{ring.Start}, {ring.End})";
        }
        TestReport.Check(wrong is null && before > 100 && inside > 100 && overStart > 100 && overEnd > 100 && after > 100,
                         wrong ?? $"what is held follows a change: {before:N0} before it, {inside:N0} in it, {overStart:N0} over its start, {overEnd:N0} over its end, {after:N0} after it");
    }

    private static int TextLength(DocxWindowedDocument document, int block) => document.FindTexts(block, 1).Texts[0]?.Length ?? 0;
}
