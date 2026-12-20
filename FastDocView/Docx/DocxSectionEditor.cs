using System.Globalization;
using System.Text;

namespace FastDocView.Docx;

/// <summary>
/// Word's Layout tab, Page Setup group - Margins, Orientation, Size (and the Page Setup dialog's Margins and Paper pages, "Apply to:
/// This section"): section <paramref name="Section"/> (index order, before <see cref="DocxWindowedDocument.Sections"/> merges equal
/// neighbours - <see cref="DocxWindowedDocument.SectionOfBlock"/>) gets this paper and these margins, one undo step (one splice of the
/// block holding its w:sectPr). The block given with it is not used. All values in twips (1/1440 inch).
/// <para>
/// Several sections at once (Word's "Selected sections" / "Whole document") need one undo step over several splices - VS Code's
/// SingleModelEditStackElement holding several TextChanges (editStack.ts); the live body's undo stack holds one splice per step
/// today, so that is not offered yet.
/// </para>
/// <para>
/// Written as Word and LibreOffice write them (ECMA-376 Part 1 §17.6.13 pgSz, §17.6.11 pgMar; LibreOffice
/// sw/source/filter/ww8/docxattributeoutput.cxx DocxAttributeOutput::FormatFrameSize writes w:orient="landscape" only for a landscape
/// page, then w:w and w:h as laid out - the turned size; StartSection's aOrder puts w:pgSz and w:pgMar after w:type). An old w:pgSz's
/// w:code (the printer's paper code, §17.6.13) stays only while the paper keeps its size.
/// </para>
/// </summary>
public sealed record DocxSetPageSetup(int Section, int PageWidth, int PageHeight, bool IsLandscape,
                                      int Top, int Right, int Bottom, int Left, int Header, int Footer, int Gutter) : DocxParagraphEdit
{
    /// <summary>
    /// The largest paper side Word writes: [MS-OI29500] 2.1.220 (Part 1 §17.6.13) says Word limits w:w and w:h to 31680 twips (22 in);
    /// LibreOffice cites the same note (docxattributeoutput.cxx FormatFrameSize) and writes at most 65500.
    /// </summary>
    public const int MaxPageSide = 31680;

    /// <summary>
    /// The least text area left between the margins: LibreOffice's MINBODY, sw/source/uibase/sidebar/PageMarginControl.hxx
    /// <c>constexpr tools::Long MINBODY = o3tl::toTwips(1, o3tl::Length::mm); // 1mm in twips rounded</c> = 57 twips, used by
    /// PageMarginControl::SetMetricFieldMaxValues and PageOrientationControl::ExecuteOrientationChange.
    /// </summary>
    public const int MinBody = 57;

    /// <summary>
    /// The setup with margins that leave at least <see cref="MinBody"/>: as PageOrientationControl::ExecuteOrientationChange, the
    /// larger margin of a pair (right when equal) shrinks by what is missing; the other one stays.
    /// </summary>
    public DocxSetPageSetup Fitted()
    {
        DocxSetPageSetup fitted = this;
        int overWidth = Left + Right + Gutter + MinBody - PageWidth;
        if (overWidth > 0)
            fitted = Left <= Right ? fitted with { Right = Right - overWidth } : fitted with { Left = Left - overWidth };
        int overHeight = Math.Abs(Top) + Math.Abs(Bottom) + MinBody - PageHeight;
        if (overHeight > 0)
            fitted = Math.Abs(Top) <= Math.Abs(Bottom)
                ? fitted with { Bottom = Math.Sign(Bottom == 0 ? 1 : Bottom) * (Math.Abs(Bottom) - overHeight) }
                : fitted with { Top = Math.Sign(Top == 0 ? 1 : Top) * (Math.Abs(Top) - overHeight) };
        return fitted;
    }

    public void ThrowIfInvalid()
    {
        if (Section < 0) throw new DocxEditRefusedException("The document has no such section.");
        if (PageWidth < 1 || PageHeight < 1 || PageWidth > MaxPageSide || PageHeight > MaxPageSide)
            throw new DocxEditRefusedException($"A paper side is from 1 to {MaxPageSide} twips.");
        if (Right < 0 || Left < 0 || Header < 0 || Footer < 0 || Gutter < 0)
            throw new DocxEditRefusedException("The left, right, header, footer and gutter margins are not negative (ECMA-376 ST_TwipsMeasure).");
        // w:top / w:bottom are signed (ST_SignedTwipsMeasure: a negative one keeps the text from moving for a header); the text
        // area counts their size
        // too little room is fitted (Fitted, as LibreOffice shrinks a margin); refused only when shrinking cannot make it
        DocxSetPageSetup fitted = Fitted();
        if (fitted.Left < 0 || fitted.Right < 0 || fitted.PageWidth - fitted.Left - fitted.Right - fitted.Gutter < MinBody
            || (Math.Abs(Top) + Math.Abs(Bottom) + MinBody - PageHeight > Math.Max(Math.Abs(Top), Math.Abs(Bottom))))
            throw new DocxEditRefusedException("The margins leave no room for the text.");
        if (IsLandscape != PageWidth > PageHeight && PageWidth != PageHeight)
            throw new DocxEditRefusedException("A landscape page is wider than it is high (Word writes the turned size).");
    }
}

/// <summary>A section's page setup as its w:sectPr has it (Word's Page Setup dialog opens on it); twips.</summary>
public sealed record DocxPageSetup(int PageWidth, int PageHeight, bool IsLandscape, int Top, int Right, int Bottom, int Left, int Header, int Footer, int Gutter)
{
    /// <summary>
    /// What a w:sectPr that leaves something out means: LibreOffice's writerfilter defaults (DomainMapper.cxx: Letter paper when w:pgSz
    /// is absent; ECMA-376 §17.6.11 gives no pgMar default, Word's own new document has 1440 all round and 720 header / footer).
    /// </summary>
    public static readonly DocxPageSetup Default = new(12240, 15840, false, 1440, 1440, 1440, 1440, 720, 720, 0);
}

/// <summary>Reads and writes a section's w:pgSz / w:pgMar inside the block holding its w:sectPr (text edits, any prefix).</summary>
internal static class DocxSectionEditor
{
    /// <summary>The children of CT_SectPr that come before w:pgSz (ECMA-376 §17.6.17 order; docxattributeoutput.cxx StartSection aOrder).</summary>
    private static readonly string[] BeforePageSize = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type"];

    /// <summary>The block's w:sectPr with <paramref name="setup"/>'s w:pgSz and w:pgMar; null when the block holds no w:sectPr.</summary>
    public static string? WithPageSetup(string blockXml, DocxSetPageSetup setup)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        int section = tags.FindIndex(t => t.LocalName == "sectPr" && t.Kind != DocxEditXmlTagKind.Close);
        if (section < 0) return null;
        DocxEditXmlTag sectPr = tags[section];
        string p = sectPr.Prefix;
        if (sectPr.Kind == DocxEditXmlTagKind.Empty)
        {
            int slash = blockXml.LastIndexOf('/', sectPr.End - 1);
            return blockXml.Substring(0, slash) + ">" + PageSizeXml(p, setup, null) + PageMarginsXml(p, setup) + $"</{sectPr.Name}>" + blockXml.Substring(sectPr.End);
        }
        // the old elements out (end first, so the earlier offsets hold), the new ones where the order puts them
        (int Start, int End)? oldSize = null, oldMargins = null;
        string? code = null;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
        {
            int close = DocxEditXmlTags.CloseOf(tags, child);
            if (tags[child].LocalName == "pgSz")
            {
                oldSize = (tags[child].Start, tags[close].End);
                string old = blockXml.Substring(tags[child].Start, tags[child].End - tags[child].Start);
                if (AttributeOf(old, "w") == setup.PageWidth && AttributeOf(old, "h") == setup.PageHeight) code = AttributeTextOf(old, "code");
            }
            else if (tags[child].LocalName == "pgMar") oldMargins = (tags[child].Start, tags[close].End);
        }
        var xml = new StringBuilder(blockXml);
        foreach ((int Start, int End) old in new[] { oldSize, oldMargins }.Where(range => range is not null).Select(range => range!.Value).OrderByDescending(range => range.Start))
            xml.Remove(old.Start, old.End - old.Start);
        string without = xml.ToString();
        tags = DocxEditXmlTags.Read(without);
        section = tags.FindIndex(t => t.LocalName == "sectPr" && t.Kind != DocxEditXmlTagKind.Close);
        int insertAt = tags[section].End;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
            if (BeforePageSize.Contains(tags[child].LocalName)) insertAt = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
        return without.Substring(0, insertAt) + PageSizeXml(p, setup, code) + PageMarginsXml(p, setup) + without.Substring(insertAt);
    }

    /// <summary>The page setup a block's w:sectPr holds (<see cref="DocxPageSetup.Default"/> for what it leaves out); null without a w:sectPr.</summary>
    public static DocxPageSetup? PageSetupOf(string blockXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        int section = tags.FindIndex(t => t.LocalName == "sectPr" && t.Kind != DocxEditXmlTagKind.Close);
        if (section < 0) return null;
        DocxPageSetup setup = DocxPageSetup.Default;
        if (tags[section].Kind == DocxEditXmlTagKind.Empty) return setup;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
        {
            string element = blockXml.Substring(tags[child].Start, tags[child].End - tags[child].Start);
            if (tags[child].LocalName == "pgSz")
            {
                int width = AttributeOf(element, "w") ?? setup.PageWidth, height = AttributeOf(element, "h") ?? setup.PageHeight;
                // landscape = wider than high: Word lays the page out by w:w / w:h and ignores w:orient for that (ECMA-376 §17.6.13: orient
                // only says how to feed the paper); a w:orient="landscape" on a taller page reads as portrait, so it stays editable
                setup = setup with { PageWidth = width, PageHeight = height, IsLandscape = width > height };
            }
            else if (tags[child].LocalName == "pgMar")
                setup = setup with
                {
                    Top = AttributeOf(element, "top") ?? setup.Top, Right = AttributeOf(element, "right") ?? AttributeOf(element, "end") ?? setup.Right,
                    Bottom = AttributeOf(element, "bottom") ?? setup.Bottom, Left = AttributeOf(element, "left") ?? AttributeOf(element, "start") ?? setup.Left,
                    Header = AttributeOf(element, "header") ?? setup.Header, Footer = AttributeOf(element, "footer") ?? setup.Footer,
                    Gutter = AttributeOf(element, "gutter") ?? setup.Gutter,
                };
        }
        return setup;
    }

    /// <summary>A w:sectPr's XML without the children a page setup edit writes (w:pgSz, w:pgMar): two sections that differ only there compare equal.</summary>
    internal static string WithoutPageSetup(string sectPrXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(sectPrXml);
        int section = tags.FindIndex(t => t.LocalName == "sectPr" && t.Kind != DocxEditXmlTagKind.Close);
        if (section < 0) return sectPrXml;
        var result = new StringBuilder(sectPrXml);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section).AsEnumerable().Reverse())
            if (tags[child].LocalName is "pgSz" or "pgMar")
                result.Remove(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
        return result.ToString();
    }

    private static string Twips(int value) => value.ToString(CultureInfo.InvariantCulture);

    private static string PageSizeXml(string p, DocxSetPageSetup setup, string? code)
        => $"<{p}pgSz {p}w=\"{Twips(setup.PageWidth)}\" {p}h=\"{Twips(setup.PageHeight)}\"{(setup.IsLandscape ? $" {p}orient=\"landscape\"" : "")}{(code is null ? "" : $" {p}code=\"{code}\"")}/>";

    // every attribute of CT_PageMar is required (ECMA-376 §17.6.11)
    private static string PageMarginsXml(string p, DocxSetPageSetup setup)
        => $"<{p}pgMar {p}top=\"{Twips(setup.Top)}\" {p}right=\"{Twips(setup.Right)}\" {p}bottom=\"{Twips(setup.Bottom)}\" {p}left=\"{Twips(setup.Left)}\" "
           + $"{p}header=\"{Twips(setup.Header)}\" {p}footer=\"{Twips(setup.Footer)}\" {p}gutter=\"{Twips(setup.Gutter)}\"/>";

    /// <summary>An attribute's text by local name (any prefix) in one start tag; null when absent.</summary>
    private static string? AttributeTextOf(string startTag, string localName)
    {
        // XML allows either quote (XML 1.0 §3.1 AttValue) and spaces around '='
        int at = 0;
        while ((at = startTag.IndexOf(localName, at, StringComparison.Ordinal)) > 0)
        {
            char before = startTag[at - 1];
            int after = at + localName.Length;
            while (after < startTag.Length && startTag[after] is ' ' or '\t' or '\n' or '\r') after++;
            if (before is ':' or ' ' or '\t' or '\n' or '\r' && after < startTag.Length && startTag[after] == '=')
            {
                int quoteAt = after + 1;
                while (quoteAt < startTag.Length && startTag[quoteAt] is ' ' or '\t' or '\n' or '\r') quoteAt++;
                if (quoteAt < startTag.Length && startTag[quoteAt] is '"' or '\'')
                {
                    int from = quoteAt + 1, to = startTag.IndexOf(startTag[quoteAt], from);
                    return to < 0 ? null : startTag.Substring(from, to - from);
                }
            }
            at += localName.Length;
        }
        return null;
    }

    /// <summary>A twips attribute (ST_TwipsMeasure may carry a unit, §22.9.2.14: "1in", "2.54cm", "72pt", "20mm" ...); null when absent or unreadable.</summary>
    private static int? AttributeOf(string startTag, string localName)
    {
        if (AttributeTextOf(startTag, localName) is not { } text) return null;
        if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips)) return twips;
        double perUnit = text.EndsWith("in", StringComparison.Ordinal) ? 1440 : text.EndsWith("cm", StringComparison.Ordinal) ? 1440 / 2.54
                       : text.EndsWith("mm", StringComparison.Ordinal) ? 1440 / 25.4 : text.EndsWith("pt", StringComparison.Ordinal) ? 20
                       : text.EndsWith("pc", StringComparison.Ordinal) ? 240 : text.EndsWith("pi", StringComparison.Ordinal) ? 240 : 0;
        if (perUnit == 0 || !double.TryParse(text.Substring(0, text.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out double amount)) return null;
        return (int)Math.Round(amount * perUnit);
    }
}
