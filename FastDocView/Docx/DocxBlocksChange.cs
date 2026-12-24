namespace FastDocView.Docx;

/// <summary>What an undo or a redo changed. A step of several changes tells each, in the order they were made.</summary>
/// <param name="Blocks">The block ranges, each by the numbering the ones before it left (empty: no body block).</param>
/// <param name="Parts">The names of the parts of the package changed beside the body and the notes (a header's text); empty: none.</param>
public sealed record DocxUndoneChange(DocxBlocksChange[] Blocks, string[] Parts)
{
    /// <summary>This one, then <paramref name="next"/> (several steps undone at once).</summary>
    public DocxUndoneChange Then(DocxUndoneChange next)
    {
        var blocks = new List<DocxBlocksChange>(Blocks);
        foreach (DocxBlocksChange change in next.Blocks) DocxBlocksChange.Add(blocks, change);
        return new DocxUndoneChange(blocks.ToArray(), Parts.Union(next.Parts).ToArray());
    }
}

/// <summary>
/// What an undo or a redo changed, in blocks: [<see cref="First"/>, <see cref="OldLast"/>] as they were numbered before it are
/// [<see cref="First"/>, <see cref="NewLast"/>] now, every block after them only moved. VS Code tells an undo by the same content
/// change events as an edit (textModel.ts _applyUndo / _applyRedo -> _applyUndoRedoEdits -> _doApplyEdits: one ModelRawLineChanged
/// a line edited, ModelRawLinesDeleted / ModelRawLinesInserted for the rest), so the view shifts its lines and draws only those
/// (viewModelImpl.ts onDidChangeContentOrInjectedText, viewLayer.ts onLinesChanged / onLinesDeleted / onLinesInserted).
/// </summary>
/// <param name="First">The first block changed.</param>
/// <param name="OldLast">The last one, by the numbering before.</param>
/// <param name="NewLast">The last one, by the numbering after.</param>
public readonly record struct DocxBlocksChange(int First, int OldLast, int NewLast)
{
    /// <summary>Blocks from this one on (numbered as after the change) read otherwise too, at their own place; null: none. A list item, a
    /// counted note or a counted field came, went or changed, so the numbers after it follow (VS Code has no such text: a line's text is its own).</summary>
    public int? RenumbersFrom { get; init; }

    /// <summary>The later blocks that read otherwise, where they are known one by one: [first, last] pairs ascending, numbered as after the change, all
    /// before <see cref="RenumbersFrom"/> when that is told too; null: none.</summary>
    public int[]? Renumbered { get; init; }

    /// <summary>Blocks anywhere may look otherwise: a style that others are in, or a section's properties (page size, columns,
    /// headers, how notes count - of the blocks before its end). The range is then the document's.</summary>
    public bool IsWhole { get; init; }

    /// <summary>The blocks really changed inside the range, [first, last] pairs ascending (the count is kept); null: the whole range.</summary>
    public int[]? ChangedBlocks { get; init; }

    private int Added => NewLast - OldLast;

    /// <summary>How many changes <see cref="Add"/> keeps apart.</summary>
    internal const int MostApart = 16;

    /// <summary>
    /// <paramref name="next"/> made after the ones in <paramref name="changes"/> (several steps undone at once). In place both:
    /// one change with the blocks of both; touching: one range; else kept as a change of its own, told in order - each by the
    /// numbering the ones before it left, as VS Code's events are.
    /// </summary>
    public static void Add(List<DocxBlocksChange> changes, DocxBlocksChange next)
    {
        if (changes.Count == 0) { changes.Add(next); return; }
        DocxBlocksChange last = changes[changes.Count - 1];
        bool inPlace = last.Added == 0 && next.Added == 0;
        bool touches = next.First <= last.NewLast + 1 && next.OldLast >= last.First - 1;
        if (!inPlace && !touches && !last.IsWhole && !next.IsWhole && changes.Count < MostApart) { changes.Add(next); return; }
        changes[changes.Count - 1] = last.Then(next, inPlace);
    }

    private DocxBlocksChange Then(DocxBlocksChange next, bool inPlace)
    {
        int[] first = next.Moved(Renumbered ?? []), second = next.Renumbered ?? [];
        int[]? renumbered = Union(first, second);
        int? from = Earlier(RenumbersFrom is not { } earlier ? null : earlier > next.OldLast ? earlier + next.Added : Math.Min(earlier, next.First), next.RenumbersFrom);
        if (renumbered is null) from = Earlier(from, Earlier(first.Length > 0 ? first[0] : null, second.Length > 0 ? second[0] : null));
        return new(Math.Min(First, next.First),
            next.OldLast > NewLast ? next.OldLast - Added : OldLast,
            NewLast > next.OldLast ? NewLast + next.Added : next.NewLast)
        {
            RenumbersFrom = from,
            Renumbered = renumbered is { Length: > 0 } ? renumbered : null,
            IsWhole = IsWhole || next.IsWhole,
            ChangedBlocks = inPlace ? Union(ChangedBlocks ?? [First, OldLast], next.ChangedBlocks ?? [next.First, next.OldLast]) : null,
        };
    }

    /// <summary>Blocks numbered as before this change, as after it; those in its own range are told by the range when the count changed.</summary>
    private int[] Moved(int[] pairs)
    {
        if (Added == 0) return pairs;
        var moved = new List<int>(pairs.Length);
        for (int k = 0; k < pairs.Length; k += 2)
        {
            if (pairs[k] < First) moved.AddRange([pairs[k], Math.Min(pairs[k + 1], First - 1)]);
            if (pairs[k + 1] > OldLast) moved.AddRange([Math.Max(pairs[k], OldLast + 1) + Added, pairs[k + 1] + Added]);
        }
        return moved.ToArray();
    }

    private static int? Earlier(int? one, int? other) => one is { } a && other is { } b ? Math.Min(a, b) : one ?? other;

    /// <summary>Two ascending [first, last] lists as one; null past <see cref="DocxEditOutcome.MaxChangedBlockRanges"/> pairs.</summary>
    internal static int[]? Union(int[] one, int[] other)
    {
        var pairs = new List<int>();
        for (int i = 0, j = 0; i < one.Length || j < other.Length;)
        {
            bool takesOne = j >= other.Length || i < one.Length && one[i] <= other[j];
            int from = takesOne ? one[i] : other[j], to = takesOne ? one[i + 1] : other[j + 1];
            if (takesOne) i += 2; else j += 2;
            if (pairs.Count > 0 && from <= pairs[pairs.Count - 1] + 1) { pairs[pairs.Count - 1] = Math.Max(pairs[pairs.Count - 1], to); continue; }
            if (pairs.Count >= 2 * DocxEditOutcome.MaxChangedBlockRanges) return null;
            pairs.Add(from);
            pairs.Add(to);
        }
        return pairs.ToArray();
    }
}
