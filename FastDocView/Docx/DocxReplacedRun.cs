namespace FastDocView.Docx;

/// <summary>
/// What a Replace All that put blocks in or took some out did to the index, by the blocks' numbers before it: those that changed in their texts only (<see cref="DocxTextOnlyChanges"/>), the blank
/// paragraphs that went, and the others in groups, whose blocks are scanned. Each kind follows after the one before it; taken back, in the order turned round.
/// </summary>
/// <param name="Blank">Paragraphs with nothing in them that anything counts or lists but themselves; their records go, and come back as they were (<see cref="DocxBlockRecordTree.TakeBlank"/>).</param>
internal sealed record DocxReplacedRun(DocxTextOnlyChanges Texts, DocxReplacedRun.BlankOnes[] Blank, DocxReplacedRun.Group[] Groups)
{
    /// <summary><paramref name="Count"/> blocks from <paramref name="First"/> on, a block before them. In order.</summary>
    /// <param name="ListItems">One of them may be an item of a list.</param>
    internal readonly record struct BlankOnes(int First, int Count, bool ListItems);

    /// <summary><paramref name="Removed"/> blocks from <paramref name="First"/> on that became <paramref name="Added"/> others: one of either at least. In order, none in another.</summary>
    internal readonly record struct Group(int First, int Removed, int Added);

    /// <summary>What the edit knows of the blocks before it is made, so that the records of a file's own need not read them from its body; not kept.</summary>
    /// <param name="Blank">What stands before each of <see cref="DocxReplacedRun.Blank"/>, <paramref name="Groups"/>: before each of the groups (null: not known), once the texts are changed.</param>
    internal sealed record Known(DocxBlockRecordTree.SumsBefore[] Blank, KnownGroup?[] Groups);

    /// <param name="TextBefore">The text of the blocks before the group, <paramref name="Text"/> and <paramref name="Length"/>: the text and bytes of those it takes.</param>
    /// <param name="ListItems">One of them may be a list item; none holds a field or a section's end.</param>
    internal readonly record struct KnownGroup(long TextBefore, long Text, long Length, bool ListItems);

    /// <summary>How many blocks more there are after it.</summary>
    public int BlockDelta => Groups.Sum(group => group.Added - group.Removed) - Blank.Sum(blank => blank.Count);

    /// <summary>Where the block <paramref name="block"/> stands after it (one of a group: where the group does; none that goes).</summary>
    public int PlaceAfter(int block)
    {
        int place = block;
        foreach (BlankOnes these in Blank)
        {
            if (these.First > block) break;
            place -= these.Count;
        }
        foreach (Group group in Groups)
        {
            if (group.First > block) break;
            if (block < group.First + group.Removed) return place - (block - group.First);
            place += group.Added - group.Removed;
        }
        return place;
    }

    /// <summary>
    /// The groups in the order of the document: how many blocks each has now and gets; where it begins now, and where when the change is made or taken back; and where in the index when those before it
    /// are changed there and the blank ones are out of it.
    /// </summary>
    public IEnumerable<(int Now, int Then, int InIndex, int Removed, int Added)> Steps(bool isUndone)
    {
        int delta = 0, gone = 0, blank = 0;      // by which the change moves a block here: the groups before it, the blank ones before it
        foreach (Group group in Groups)
        {
            for (; blank < Blank.Length && Blank[blank].First < group.First; blank++) gone += Blank[blank].Count;
            int before = group.First, after = group.First + delta - gone;
            yield return isUndone ? (after, before, before - gone, group.Added, group.Removed) : (before, after, after, group.Removed, group.Added);
            delta += group.Added - group.Removed;
        }
    }
}
