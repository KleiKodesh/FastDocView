using System.Collections.Generic;

namespace FastDocView;

/// <summary>
/// A search over listed blocks only: a query typed on from a finished search can match only inside the previous
/// query's hit blocks, wherever they are. Each run of adjacent blocks is searched in the document (windowed, nothing kept).
/// </summary>
public static class WordDocumentBlockListSearch
{
    /// <summary>The hits among <paramref name="blocks"/> (ascending, distinct; others are skipped); <see cref="WordDocumentSearchBatch.ReachedEnd"/> true.</summary>
    public static WordDocumentSearchBatch SearchBlocks(this IWordWindowedDocument document, string query, WordDocumentSearchOptions options, IReadOnlyList<int> blocks)
    {
        if (new WordDocumentSearchMatcher(query, options).IsEmpty) return WordDocumentSearchBatch.Nothing;
        int count = document.BlockCount;
        var listed = new List<int>(blocks.Count);
        foreach (int block in blocks)
            if (block >= 0 && block < count && (listed.Count == 0 || block > listed[listed.Count - 1])) listed.Add(block);
        var hits = new List<int>();
        var counts = new List<int>();
        var provisional = new List<int>();
        for (int i = 0; i < listed.Count;)
        {
            int end = i + 1;
            while (end < listed.Count && listed[end] == listed[end - 1] + 1) end++;
            WordDocumentSearchBatch run = document.Search(query, options, listed[i], end - i);
            for (int h = 0; h < run.HitBlocks.Length; h++)
                if (run.HitBlocks[h] >= listed[i] && run.HitBlocks[h] <= listed[end - 1]) { hits.Add(run.HitBlocks[h]); counts.Add(run.HitCounts[h]); }
            provisional.AddRange(run.ProvisionalBlocks);
            i = end;
        }
        return new WordDocumentSearchBatch(hits.ToArray(), counts.ToArray(), -1, true) { ProvisionalBlocks = provisional.ToArray() };
    }
}
