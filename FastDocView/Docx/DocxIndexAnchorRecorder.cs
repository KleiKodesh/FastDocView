using SeekableDeflate;

namespace FastDocView.Docx;

/// <summary>
/// Records, during the index pass, what the compact index keeps per span anchor: at the first body block that
/// starts past every <see cref="DocxRandomAccessIndex.AnchorSpanBytes"/> of output, the block's index and how many
/// list paragraphs came before it. Anchors are independent
/// of the deflate checkpoints (a rescan seeks to the nearest checkpoint anyway); they are dense (~256 KB) so a
/// random block costs one short scan on top of the inflate. <see cref="Build"/> fills in each anchor's previous
/// block from the scanner's lists and what its span's paragraphs do to their lists (<see cref="DocxHtml.DocxListRun"/>).
/// </summary>
internal sealed class DocxIndexAnchorRecorder
{
    private readonly DocxBodyBlockScanner _scanner;
    private readonly List<(int Block, int FirstLabel)> _anchors = new();
    private long _nextAnchorAt;

    public DocxIndexAnchorRecorder(DocxBodyBlockScanner scanner)
    {
        _scanner = scanner;
        scanner.BlockStarted += OnBlockStarted;
    }

    private void OnBlockStarted(int blockIndex, long offset)
    {
        if (blockIndex != 0 && offset < _nextAnchorAt) return;
        _anchors.Add((blockIndex, _scanner.ListLabels.End));
        _nextAnchorAt = offset + DocxRandomAccessIndex.AnchorSpanBytes;
    }

    /// <summary>The anchors of the finished index (block order).</summary>
    public DocxIndexAnchor[] Build()
    {
        var anchors = new DocxIndexAnchor[_anchors.Count];
        for (int i = 0; i < anchors.Length; i++)
        {
            (int block, int firstLabel) = _anchors[i];
            long previousOffset = block > 0 ? _scanner.BlockStartOffsets[block - 1] : -1;
            WordDocumentBlockKind previousKind = block > 0 ? _scanner.BlockKinds[block - 1] : WordDocumentBlockKind.Other;
            string? previousStyle = null;
            if (block > 0 && _scanner.BlockStyleIds[block - 1] is var styleIndex and >= 0) previousStyle = _scanner.StyleIdTable[styleIndex];
            anchors[i] = new DocxIndexAnchor(block, _scanner.BlockStartOffsets[block], previousOffset, previousKind, previousStyle,
                                             _scanner.ListLabels.RunOf(firstLabel, i + 1 < anchors.Length ? _anchors[i + 1].FirstLabel : _scanner.ListLabels.End));
        }
        return anchors;
    }
}
