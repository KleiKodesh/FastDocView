namespace FastDocView.DocBinary;

/// <summary>
/// A paragraph's pagination properties ([MS-DOC] 2.6.2 Paragraph Properties): sprmPFKeep 0x2405 (keep the lines on one page),
/// sprmPFKeepFollow 0x2406 (keep with the next paragraph), sprmPFPageBreakBefore 0x2407, sprmPFWidowControl 0x2431 - Bool8
/// operands, bit 0 read as LibreOffice does (ww8par6.cxx:5415-5433 Read_WidowControl, 5482-5505 Read_KeepLines / Read_KeepParas /
/// Read_BreakBefore). Resolved like the other paragraph properties: the style chain (STSH), a list level's grpprlPapx, the PAPX,
/// a fast-saved piece's Prm. Widow control is on by default ([MS-DOC]: "By default, widow and orphan control is enabled";
/// LibreOffice gives a base style without sprmPFWidowControl widows / orphans 2, ww8par2.cxx:3760-3764 from PostStyle :3868-3872).
/// The paged view reads them as data attributes (docs/paged-view/PAGINATION-CONTRACT.md §3).
/// </summary>
[Flags]
internal enum DocBinaryParagraphPagination : byte
{
    None = 0,
    KeepWithNext = 1,
    KeepLines = 2,
    WidowControl = 4,
    PageBreakBefore = 8,
}

internal static class DocBinaryParagraphPaginationSprms
{
    public const DocBinaryParagraphPagination Default = DocBinaryParagraphPagination.WidowControl;

    /// <summary>The flags after a grpprl's pagination sprms.</summary>
    public static DocBinaryParagraphPagination Apply(DocBinaryParagraphPagination flags, byte[] grpprl, int start, int length)
    {
        foreach ((ushort opcode, int at, int operandLength) in DocBinaryPropertyModifiers.Sprms(grpprl, start, length))
        {
            DocBinaryParagraphPagination flag = opcode switch
            {
                0x2405 => DocBinaryParagraphPagination.KeepLines,          // sprmPFKeep
                0x2406 => DocBinaryParagraphPagination.KeepWithNext,       // sprmPFKeepFollow
                0x2407 => DocBinaryParagraphPagination.PageBreakBefore,    // sprmPFPageBreakBefore
                0x2431 => DocBinaryParagraphPagination.WidowControl,       // sprmPFWidowControl
                _ => DocBinaryParagraphPagination.None,
            };
            if (flag == DocBinaryParagraphPagination.None || operandLength < 1) continue;
            flags = (grpprl[at] & 1) != 0 ? flags | flag : flags & ~flag;
        }
        return flags;
    }

    /// <summary>The paragraph tag's pagination attributes (PAGINATION-CONTRACT.md §3); null when none applies.</summary>
    public static string? Attributes(DocBinaryParagraphPagination flags)
    {
        if (flags == Default) return null;
        var attributes = new List<string>(4);
        if ((flags & DocBinaryParagraphPagination.KeepWithNext) != 0) attributes.Add("data-keep-next");
        if ((flags & DocBinaryParagraphPagination.KeepLines) != 0) attributes.Add("data-keep-lines");
        if ((flags & DocBinaryParagraphPagination.WidowControl) == 0) attributes.Add("data-widow-control=\"0\"");
        if ((flags & DocBinaryParagraphPagination.PageBreakBefore) != 0) attributes.Add("data-page-break-before");
        return string.Join(" ", attributes);
    }
}
