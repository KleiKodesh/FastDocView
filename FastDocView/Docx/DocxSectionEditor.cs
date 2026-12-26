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

    /// <summary>settings.xml w:gutterAtTop (the document's; the edit's caller does not give it): the gutter takes from the height, not the width.</summary>
    internal bool IsGutterAtTop { get; init; }

    private int WidthGutter => WordDocumentPageSetup.GutterPlacement(Gutter, false, IsGutterAtTop).WidthGutter;
    private int OverHeight => Math.Abs(Top) + Math.Abs(Bottom) + WordDocumentPageSetup.TopGutter(Gutter, IsGutterAtTop) + MinBody - PageHeight;
    private bool ChangesWidth(DocxPageSetup now) => (PageWidth, Left, Right, Gutter) != (now.PageWidth, now.Left, now.Right, now.Gutter);
    private bool ChangesHeight(DocxPageSetup now) => (PageHeight, Top, Bottom, Gutter) != (now.PageHeight, now.Top, now.Bottom, now.Gutter);

    /// <summary>
    /// The setup with margins that leave at least <see cref="MinBody"/>, in the direction the edit changes: as PageOrientationControl::ExecuteOrientationChange, the
    /// larger margin of a pair (right when equal) shrinks by what is missing; the other one stays. LibreOffice does this for its orientation command
    /// only (PageSizeControl::ExecuteSizeChange and PageMarginControl::SelectMarginHdl pass their values on); here for size and margins too, so that no
    /// command leaves a page without room for its text (NOTES.md names it).
    /// </summary>
    public DocxSetPageSetup Fitted(DocxPageSetup now)
    {
        DocxSetPageSetup fitted = this;
        int overWidth = ChangesWidth(now) ? Left + Right + WidthGutter + MinBody - PageWidth : 0;
        if (overWidth > 0)
            fitted = Left <= Right ? fitted with { Right = Right - overWidth } : fitted with { Left = Left - overWidth };
        int overHeight = ChangesHeight(now) ? OverHeight : 0;
        if (overHeight > 0)
            fitted = Math.Abs(Top) <= Math.Abs(Bottom)
                ? fitted with { Bottom = Math.Sign(Bottom == 0 ? 1 : Bottom) * (Math.Abs(Bottom) - overHeight) }
                : fitted with { Top = Math.Sign(Top == 0 ? 1 : Top) * (Math.Abs(Top) - overHeight) };
        return fitted;
    }

    /// <summary>Refuses what Word would not write, of what the edit changes: a value the section has already (<paramref name="now"/>) is the file's own and stays.</summary>
    public void ThrowIfInvalid(DocxPageSetup now)
    {
        if (Section < 0) throw new DocxEditRefusedException("The document has no such section.");
        // the paper turned: its sides are the ones it has
        bool IsSide(int side) => side is >= 1 and <= MaxPageSide || side == now.PageWidth || side == now.PageHeight;
        if (!IsSide(PageWidth) || !IsSide(PageHeight)) throw new DocxEditRefusedException($"A paper side is from 1 to {MaxPageSide} twips.");
        static bool IsMargin(int value, int had) => value >= 0 || value == had;
        if (!IsMargin(Right, now.Right) || !IsMargin(Left, now.Left) || !IsMargin(Header, now.Header) || !IsMargin(Footer, now.Footer) || !IsMargin(Gutter, now.Gutter))
            throw new DocxEditRefusedException("The left, right, header, footer and gutter margins are not negative (ECMA-376 ST_TwipsMeasure).");
        // w:top / w:bottom are signed (ST_SignedTwipsMeasure: a negative one keeps the text from moving for a header); the text
        // area counts their size
        // too little room is fitted (Fitted, as LibreOffice shrinks a margin); refused only when shrinking cannot make it
        DocxSetPageSetup fitted = Fitted(now);
        if (ChangesWidth(now) && (!IsMargin(fitted.Left, now.Left) || !IsMargin(fitted.Right, now.Right) || fitted.PageWidth - fitted.Left - fitted.Right - WidthGutter < MinBody)
            || ChangesHeight(now) && OverHeight > Math.Max(Math.Abs(Top), Math.Abs(Bottom)))
            throw new DocxEditRefusedException("The margins leave no room for the text.");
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

/// <summary>One column of a section with columns of their own widths (ECMA-376 Part 1 §17.6.3 col): its width and the space after it; twips.</summary>
public readonly record struct DocxColumn(int Width, int Space);

/// <summary>
/// Word's Layout tab, Columns (One, Two, Three, Left, Right and the Columns dialog, "Apply to: This section"): section
/// <paramref name="Section"/> (index order, as <see cref="DocxSetPageSetup"/>) gets <paramref name="Count"/> text columns, one undo step (one
/// splice of the block holding its w:sectPr). <paramref name="Widths"/> null: equal columns <paramref name="Space"/> apart (w:equalWidth
/// left out, Word's default); otherwise one entry per column, each with its own width and the space after it (w:equalWidth="0"). Twips.
/// <para>
/// Written as Word and LibreOffice write w:cols (ECMA-376 Part 1 §17.6.4 cols; LibreOffice sw/source/filter/ww8/docxattributeoutput.cxx
/// DocxAttributeOutput::FormatColumns_Impl: w:num, w:space for equal columns, w:equalWidth, w:sep, then a w:col w:w / w:space per column
/// when they are not equal, no w:space on the last one), in CT_SectPr's place (§17.6.17: after w:pgNumType, before w:formProt).
/// </para>
/// </summary>
public sealed record DocxSetColumns(int Section, int Count, int Space, bool HasSeparator, DocxColumn[]? Widths = null) : DocxParagraphEdit
{
    /// <summary>
    /// The most columns: LibreOffice's Columns dialog allows 99 (sw/source/uibase/inc/column.hxx nMaxCols) and fewer when the text area
    /// is too narrow (column.cxx SwColumnPage::Init: GetActualSize() / (gutter + MINLAY)); Word's own limit (45 in its Columns dialog) is
    /// what Word writes, so no more is written here.
    /// </summary>
    public const int MaxColumns = 45;

    /// <summary>The least column width: LibreOffice's MINLAY (sw/inc/swtypes.hxx, 23 twips), column.cxx g_nMinWidth.</summary>
    public const int MinColumnWidth = 23;

    /// <summary>Twips the widths plus spaces may pass the text width by: rounding of values typed in cm or inches (one per column).</summary>
    public const int WidthTolerance = MaxColumns;

    /// <summary>Whether only the line between the columns may differ from <paramref name="now"/>.</summary>
    internal bool IsSameButSeparator(DocxColumns now) => new DocxColumns(Count, Space, now.HasSeparator, Widths).Equals(now);

    /// <summary>Refuses what Word would not write; <paramref name="textWidth"/> is the section's text area (page width less margins and gutter),
    /// <paramref name="now"/> its columns: the file's own stay, whatever they are (LibreOffice scales widths that do not fill the text area,
    /// PropertyMap.cxx SectionPropertyMap::ApplyColumnProperties, fRel).</summary>
    public void ThrowIfInvalid(int textWidth, DocxColumns now)
    {
        if (Section < 0) throw new DocxEditRefusedException("The document has no such section.");
        if (IsSameButSeparator(now)) return;
        if (Count < 1 || Count > MaxColumns) throw new DocxEditRefusedException($"A section has from 1 to {MaxColumns} columns.");
        if (Space != now.Space && Space is < 0 or > DocxSetPageSetup.MaxPageSide) throw new DocxEditRefusedException("The space between columns is from 0 to the paper's width.");
        if (Widths is null)
        {
            if (Count > 1 && (textWidth - (long)Space * (Count - 1)) / Count < MinColumnWidth)
                throw new DocxEditRefusedException("The columns do not fit in the text area.");
            return;
        }
        if (Count < 2 || Widths.Length != Count) throw new DocxEditRefusedException("Columns of their own widths: one width for each of at least two columns.");
        if (Widths.Any(column => column.Width < MinColumnWidth || column.Width > DocxSetPageSetup.MaxPageSide || column.Space < 0 || column.Space > DocxSetPageSetup.MaxPageSide))
            throw new DocxEditRefusedException($"A column is at least {MinColumnWidth} twips wide, and the space after it is not negative.");
        // the widths and the spaces between them fill the text area (Word's Columns dialog keeps their sum at the text width); a few twips
        // over are rounding from cm / in in the dialog
        if (Widths.Sum(column => (long)column.Width) + Widths.Take(Widths.Length - 1).Sum(column => (long)column.Space) > textWidth + WidthTolerance)
            throw new DocxEditRefusedException("The columns and the spaces between them are wider than the text area.");
    }
}

/// <summary>A section's text columns as its w:cols has it (Word's Columns dialog opens on it); twips. <see cref="Widths"/> null: equal columns.</summary>
public sealed record DocxColumns(int Count, int Space, bool HasSeparator, DocxColumn[]? Widths)
{
    /// <summary>A w:sectPr without w:cols: one column, Word's 0.5 in spacing (LibreOffice SectionColumnHandler's m_nSpace default, 720 twips).</summary>
    public static readonly DocxColumns Default = new(1, 720, false, null);

    public bool Equals(DocxColumns? other) => other is not null && Count == other.Count && Space == other.Space && HasSeparator == other.HasSeparator
        && (Widths is null ? other.Widths is null : other.Widths is not null && Widths.SequenceEqual(other.Widths));

    public override int GetHashCode() => (Count, Space, HasSeparator, Widths?.Length ?? -1).GetHashCode();

    public override string ToString() => $"{Count} columns, space {Space}, separator {HasSeparator}" + (Widths is null ? "" : ", widths " + string.Join(" ", Widths.Select(column => $"{column.Width}+{column.Space}")));
}

/// <summary>Reads and writes a section's w:pgSz / w:pgMar inside the block holding its w:sectPr (text edits, any prefix).</summary>
internal static class DocxSectionEditor
{
    /// <summary>The children of CT_SectPr that come before w:pgSz (ECMA-376 §17.6.17 order; docxattributeoutput.cxx StartSection aOrder).</summary>
    private static readonly string[] BeforePageSize = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type"];

    /// <summary>The children of CT_SectPr that come before w:cols (ECMA-376 §17.6.17 order; docxattributeoutput.cxx StartSection aOrder).</summary>
    private static readonly string[] BeforeColumns = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType"];

    /// <summary>
    /// The w:sectPr of a block that ends its section, -1 when it has none: the last one, as the index holds the last of several in one block (a content
    /// control around two section breaks; DocxBodyBlockScanner.OnSectionPropertiesClosed). Not one in a table or a text box (no section ends there),
    /// nor the old one inside a w:sectPrChange.
    /// </summary>
    internal static int SectionAt(List<DocxEditXmlTag> tags)
    {
        int found = -1;
        for (int i = 0; i < tags.Count; i++)
        {
            if (tags[i].Kind == DocxEditXmlTagKind.Close || tags[i].LocalName is not ("sectPr" or "tbl" or "txbxContent")) continue;
            if (tags[i].LocalName == "sectPr") found = i;
            if (tags[i].Kind == DocxEditXmlTagKind.Open) i = DocxEditXmlTags.CloseOf(tags, i);
        }
        return found;
    }

    /// <summary>The block's w:sectPr with <paramref name="columns"/>'s w:cols in place of its own; null when the block holds no w:sectPr.</summary>
    public static string? WithColumns(string blockXml, DocxSetColumns columns)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        int section = SectionAt(tags);
        if (section < 0) return null;
        DocxEditXmlTag sectPr = tags[section];
        string p = sectPr.Prefix;
        if (sectPr.Kind == DocxEditXmlTagKind.Empty)
        {
            int slash = blockXml.LastIndexOf('/', sectPr.End - 1);
            return blockXml.Substring(0, slash) + ">" + ColumnsXml(p, columns) + $"</{sectPr.Name}>" + blockXml.Substring(sectPr.End);
        }
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
            if (tags[child].LocalName == "cols")
            {
                // only what is modelled is rewritten (dogma 10: what Word wrote is kept): w:num / w:space / w:sep / w:equalWidth and the
                // w:col children; any other attribute or child of the old w:cols (another namespace's, a later schema's) stays as it was
                string start = blockXml.Substring(tags[child].Start, tags[child].End - tags[child].Start);
                // the line alone: one attribute
                if (ColumnsOf(blockXml) is { } now && columns.IsSameButSeparator(now))
                    return now.HasSeparator == columns.HasSeparator ? blockXml
                        : blockXml.Substring(0, tags[child].Start) + WithAttribute(start, p, columns.HasSeparator ? "1" : null, "sep") + blockXml.Substring(tags[child].End);
                // w:col by namespace, not by spelling: each tag's prefix resolved in its own element's scope (WordNamespaces)
                bool[] isWord = WordNamespaces(tags, blockXml, p);
                var kept = new StringBuilder();
                if (tags[child].Kind == DocxEditXmlTagKind.Open)
                    foreach (int inner in DocxEditXmlTags.ChildrenOf(tags, child))
                    {
                        int innerClose = DocxEditXmlTags.CloseOf(tags, inner);
                        // a w:col anywhere inside (an mc:AlternateContent choice holding the columns) is replaced by the new
                        // w:col list: kept, it would give Word a second set of widths that does not match w:num
                        bool holdsColumns = false;
                        for (int k = inner; k <= innerClose && !holdsColumns; k++) holdsColumns = tags[k].LocalName == "col" && isWord[k];
                        if (!holdsColumns) kept.Append(blockXml, tags[inner].Start, tags[innerClose].End - tags[inner].Start);
                    }
                int end = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
                return blockXml.Substring(0, tags[child].Start) + ColumnsXml(p, columns, OtherAttributes(start, p), kept.ToString()) + blockXml.Substring(end);
            }
        string without = blockXml;
        tags = DocxEditXmlTags.Read(without);
        section = SectionAt(tags);
        int insertAt = tags[section].End;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
            if (BeforeColumns.Contains(tags[child].LocalName)) insertAt = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
        return without.Substring(0, insertAt) + ColumnsXml(p, columns) + without.Substring(insertAt);
    }

    /// <summary>The columns a block's w:sectPr holds (<see cref="DocxColumns.Default"/> without w:cols); null without a w:sectPr.</summary>
    public static DocxColumns? ColumnsOf(string blockXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        int section = SectionAt(tags);
        if (section < 0) return null;
        if (tags[section].Kind == DocxEditXmlTagKind.Empty) return DocxColumns.Default;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
        {
            if (tags[child].LocalName != "cols") continue;
            string element = blockXml.Substring(tags[child].Start, tags[child].End - tags[child].Start);
            // as LibreOffice's DomainMapper (LN_EG_SectPrContents_cols with SectionColumnHandler: m_bEqualWidth false when absent) and this
            // library's scanner read it: w:num (1 when absent), w:space (720 when absent); columns of their own widths when w:equalWidth is
            // not on and w:col are given (one w:col: one column)
            int count = AttributeTextOf(element, "num") is { } num && int.TryParse(num, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) && n > 0 ? n : 1;
            int space = AttributeOf(element, "space") is >= 0 and int s ? s : DocxColumns.Default.Space;
            bool separator = IsOn(AttributeTextOf(element, "sep")), equal = IsOn(AttributeTextOf(element, "equalWidth"));
            var widths = new List<DocxColumn>();
            if (tags[child].Kind == DocxEditXmlTagKind.Open)
                foreach (int column in DocxEditXmlTags.ChildrenOf(tags, child))
                    if (tags[column].LocalName == "col")
                    {
                        string col = blockXml.Substring(tags[column].Start, tags[column].End - tags[column].Start);
                        widths.Add(new DocxColumn(AttributeOf(col, "w") ?? 0, AttributeOf(col, "space") ?? 0));
                    }
            if (!equal && widths.Count > 1) return new DocxColumns(widths.Count, space, separator, widths.ToArray());
            // one w:col with w:equalWidth off: one column, as LibreOffice reads it (DomainMapper.cxx LN_EG_SectPrContents_cols: not equal
            // and w:col given -> SetColumnCount(size == 1 ? 0 : size), w:num ignored); no w:col at all -> w:num even columns (below)
            if (!equal && widths.Count == 1) return new DocxColumns(1, space, separator, null);

            return new DocxColumns(count, space, separator, null);
        }
        return DocxColumns.Default;
    }

    /// <summary>ST_OnOff (§22.9.2.7) given and not 0 / false / off, as the scanner reads it (DocxBodyBlockScanner.IsOnAttribute); absent: off.</summary>
    private static bool IsOn(string? value) => value is not null and not ("0" or "false" or "off");

    private static string ColumnsXml(string p, DocxSetColumns columns, string otherAttributes = "", string otherChildren = "")
    {
        string close = $"</{p}cols>";
        string End(string start, string children) => children.Length == 0 ? start + otherAttributes + "/>" : start + otherAttributes + ">" + children + close;
        string separator = columns.HasSeparator ? $" {p}sep=\"1\"" : "";
        // one column: Word keeps the spacing (its new document writes <w:cols w:space="720"/>) and the line, which shows again with a second
        // column (word-layout-probe.ps1, "columns: two with a line, one, two"; LibreOffice keeps SwFormatCol::m_eAdj the same way)
        if (columns.Count <= 1) return End($"<{p}cols {p}space=\"{Twips(columns.Space)}\"{separator}", otherChildren);
        if (columns.Widths is null) return End($"<{p}cols {p}num=\"{Twips(columns.Count)}\" {p}space=\"{Twips(columns.Space)}\"{separator}", otherChildren);
        // no w:space on w:cols for columns of their own widths: each w:col carries its own (FormatColumns_Impl writes w:space only when even)
        var xml = new StringBuilder();
        for (int i = 0; i < columns.Widths.Length; i++)
            xml.Append($"<{p}col {p}w=\"{Twips(columns.Widths[i].Width)}\"" + (i + 1 < columns.Widths.Length ? $" {p}space=\"{Twips(columns.Widths[i].Space)}\"" : "") + "/>");
        return End($"<{p}cols {p}num=\"{Twips(columns.Count)}\" {p}equalWidth=\"0\"{separator}", xml.Append(otherChildren).ToString());
    }

    private static readonly string[] ColumnsAttributes = ["num", "space", "sep", "equalWidth"];

    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>
    /// One attribute of a start tag, matched from the tag's name on, one after another: a value is consumed whole, so text that looks
    /// like a declaration inside a value (a="x xmlns:y='z'") is never taken for one.
    /// </summary>
    private static readonly System.Text.RegularExpressions.Regex Attribute =
        new("\\G\\s+([^\\s=/>]+)\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>
    /// For each tag of the block: whether its element is in WordprocessingML's namespace, its prefix (or the default namespace, when
    /// it has none) resolved in its own scope - the declarations of its own start tag and of every open ancestor in the block, nearest
    /// first (Namespaces in XML 1.0 §6.1-6.2), then the document root's, which the block does not carry: only the w:sectPr's own prefix
    /// is known there to be WordprocessingML's (and the default namespace when the w:sectPr is unprefixed). Not XmlReader: a block is a
    /// fragment whose other prefixes (mc:, w14:) are declared on the document root, outside it, and a reader refuses an undeclared prefix.
    /// Tags that do not nest (a close tag that is not the open element's) leave scopes unknown: then by prefix only, the w:sectPr's.
    /// </summary>
    private static bool[] WordNamespaces(List<DocxEditXmlTag> tags, string blockXml, string sectPrPrefix)
    {
        var scopes = new List<(string Name, Dictionary<string, string> Declared)>();
        var root = new Dictionary<string, string> { [sectPrPrefix.TrimEnd(':')] = WordNamespace };
        var result = new bool[tags.Count];
        for (int i = 0; i < tags.Count; i++)
        {
            DocxEditXmlTag tag = tags[i];
            if (tag.Kind == DocxEditXmlTagKind.Close)
            {
                if (scopes.Count == 0 || scopes[scopes.Count - 1].Name != tag.Name) return ByPrefix();
                result[i] = Resolve(tag.Prefix.TrimEnd(':')) == WordNamespace;   // in the scope of the element it closes
                scopes.RemoveAt(scopes.Count - 1);
                continue;
            }
            var own = new Dictionary<string, string>();
            int at = tag.Start + 1 + tag.Name.Length, scanned = at;
            for (System.Text.RegularExpressions.Match attribute = Attribute.Match(blockXml, at, tag.End - at); attribute.Success;
                 attribute = Attribute.Match(blockXml, attribute.Index + attribute.Length, tag.End - attribute.Index - attribute.Length))
            {
                scanned = attribute.Index + attribute.Length;
                string name = attribute.Groups[1].Value, value = attribute.Groups[2].Success ? attribute.Groups[2].Value : attribute.Groups[3].Value;
                if (name == "xmlns") own[""] = value;
                else if (name.StartsWith("xmlns:", StringComparison.Ordinal)) own[name.Substring(6)] = value;
            }
            scopes.Add((tag.Name, own));
            // the scan stopped before the tag's end (an attribute it cannot read): this tag's own declarations are not known - by
            // prefix only, the w:sectPr's
            bool isWhole = blockXml.Substring(scanned, tag.End - scanned).Trim().TrimEnd('>').TrimEnd('/').Trim().Length == 0;
            result[i] = isWhole ? Resolve(tag.Prefix.TrimEnd(':')) == WordNamespace : tag.Prefix == sectPrPrefix;
            if (tag.Kind == DocxEditXmlTagKind.Empty) scopes.RemoveAt(scopes.Count - 1);
        }
        return result;

        bool[] ByPrefix() => tags.Select(t => t.Prefix == sectPrPrefix).ToArray();

        string? Resolve(string prefix)
        {
            for (int s = scopes.Count - 1; s >= 0; s--)
                if (scopes[s].Declared.TryGetValue(prefix, out string? uri)) return uri;
            return root.TryGetValue(prefix, out string? rooted) ? rooted : null;
        }
    }

    /// <summary>A start tag's attributes (each with its leading space) other than the w:cols attributes this editor writes (prefix <paramref name="p"/>).</summary>
    private static string OtherAttributes(string startTag, string p)
    {
        var kept = new StringBuilder();
        foreach (System.Text.RegularExpressions.Match attribute in System.Text.RegularExpressions.Regex.Matches(startTag, "\\s+([^\\s=/>]+)\\s*=\\s*(\"[^\"]*\"|'[^']*')"))
        {
            string name = attribute.Groups[1].Value;
            int colon = name.IndexOf(':');
            string prefix = colon < 0 ? "" : name.Substring(0, colon + 1), local = colon < 0 ? name : name.Substring(colon + 1);
            if (prefix == p && ColumnsAttributes.Contains(local)) continue;
            kept.Append(' ').Append(name).Append('=').Append(attribute.Groups[2].Value);
        }
        return kept.ToString();
    }

    /// <summary>
    /// The block's w:sectPr with <paramref name="setup"/>'s w:pgSz and w:pgMar; null when the block holds no w:sectPr. Only what differs from the
    /// section's own setup is written: an element without a change stays byte for byte, and in a changed one every other attribute (dogma 10: what Word wrote is kept).
    /// </summary>
    public static string? WithPageSetup(string blockXml, DocxSetPageSetup setup)
    {
        if (PageSetupOf(blockXml) is not { } now) return null;
        // the printer's paper code (§17.6.13 w:code) goes with the size
        bool isSized = (setup.PageWidth, setup.PageHeight) != (now.PageWidth, now.PageHeight);
        string sized = WithChild(blockXml, "pgSz", BeforePageSize, p => PageSizeXml(p, setup), (tag, p) =>
        {
            tag = WithAttribute(tag, p, setup.PageWidth, now.PageWidth, "w");
            tag = WithAttribute(tag, p, setup.PageHeight, now.PageHeight, "h");
            if (setup.IsLandscape != now.IsLandscape) tag = WithAttribute(tag, p, setup.IsLandscape ? "landscape" : null, "orient");
            return isSized ? WithAttribute(tag, p, null, "code") : tag;
        });
        return WithChild(sized, "pgMar", [.. BeforePageSize, "pgSz"], p => PageMarginsXml(p, setup), (had, p) =>
        {
            string tag = had;
            tag = WithAttribute(tag, p, setup.Top, now.Top, "top");
            tag = WithAttribute(tag, p, setup.Right, now.Right, "right", "end");
            tag = WithAttribute(tag, p, setup.Bottom, now.Bottom, "bottom");
            tag = WithAttribute(tag, p, setup.Left, now.Left, "left", "start");
            tag = WithAttribute(tag, p, setup.Header, now.Header, "header");
            tag = WithAttribute(tag, p, setup.Footer, now.Footer, "footer");
            tag = WithAttribute(tag, p, setup.Gutter, now.Gutter, "gutter");
            if (tag == had) return had;
            // every attribute of CT_PageMar is required (§17.6.11): one the file left out is written with the others
            foreach ((int value, string[] names) in new (int, string[])[] { (setup.Top, ["top"]), (setup.Right, ["right", "end"]), (setup.Bottom, ["bottom"]), (setup.Left, ["left", "start"]),
                                                                            (setup.Header, ["header"]), (setup.Footer, ["footer"]), (setup.Gutter, ["gutter"]) })
                if (names.All(name => AttributeTextOf(tag, name) is null)) tag = WithAttribute(tag, p, Twips(value), names);
            return tag;
        });
    }

    /// <summary>The block with its w:sectPr's child <paramref name="name"/> changed (its start tag and the w:sectPr's prefix given), or made and put after the children <paramref name="before"/> it.</summary>
    private static string WithChild(string blockXml, string name, string[] before, Func<string, string> made, Func<string, string, string> changed)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        int section = SectionAt(tags);
        DocxEditXmlTag sectPr = tags[section];
        if (sectPr.Kind == DocxEditXmlTagKind.Empty)
        {
            int slash = blockXml.LastIndexOf('/', sectPr.End - 1);
            return blockXml.Substring(0, slash) + ">" + made(sectPr.Prefix) + $"</{sectPr.Name}>" + blockXml.Substring(sectPr.End);
        }
        int insertAt = sectPr.End;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
        {
            DocxEditXmlTag tag = tags[child];
            if (tag.LocalName == name) return blockXml.Substring(0, tag.Start) + changed(blockXml.Substring(tag.Start, tag.End - tag.Start), sectPr.Prefix) + blockXml.Substring(tag.End);
            if (before.Contains(tag.LocalName)) insertAt = tags[DocxEditXmlTags.CloseOf(tags, child)].End;
        }
        return blockXml.Substring(0, insertAt) + made(sectPr.Prefix) + blockXml.Substring(insertAt);
    }

    /// <summary>The start tag with a length changed (<paramref name="names"/>: its name and the other one it may have); as it is while the length is what it <paramref name="had"/>.</summary>
    private static string WithAttribute(string startTag, string p, int value, int had, params string[] names) => value == had ? startTag : WithAttribute(startTag, p, Twips(value), names);

    /// <summary>The start tag with an attribute (the first of <paramref name="names"/> it has, as <see cref="PageSetupOf"/> reads them, else the first name) given another
    /// value, or taken out (null); every other one as it was.</summary>
    private static string WithAttribute(string startTag, string p, string? value, params string[] names)
    {
        int at = 1;
        while (at < startTag.Length && startTag[at] is not (' ' or '\t' or '\n' or '\r' or '/' or '>')) at++;
        System.Text.RegularExpressions.Match? found = null;
        int rank = names.Length;
        for (System.Text.RegularExpressions.Match attribute = Attribute.Match(startTag, at); attribute.Success; attribute = attribute.NextMatch())
        {
            string name = attribute.Groups[1].Value;
            at = attribute.Index + attribute.Length;
            int one = name.StartsWith(p, StringComparison.Ordinal) ? Array.IndexOf(names, name.Substring(p.Length)) : -1;
            if (one >= 0 && one < rank) (found, rank) = (attribute, one);
        }
        if (found is not null)
            return startTag.Substring(0, found.Index) + (value is null ? "" : $" {found.Groups[1].Value}=\"{value}\"") + startTag.Substring(found.Index + found.Length);
        return value is null ? startTag : startTag.Substring(0, at) + $" {p}{names[0]}=\"{value}\"" + startTag.Substring(at);
    }

    /// <summary>The page setup a block's w:sectPr holds (<see cref="DocxPageSetup.Default"/> for what it leaves out); null without a w:sectPr.</summary>
    public static DocxPageSetup? PageSetupOf(string blockXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(blockXml);
        int section = SectionAt(tags);
        if (section < 0) return null;
        DocxPageSetup setup = DocxPageSetup.Default;
        if (tags[section].Kind == DocxEditXmlTagKind.Empty) return setup;
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section))
        {
            string element = blockXml.Substring(tags[child].Start, tags[child].End - tags[child].Start);
            if (tags[child].LocalName == "pgSz")
            {
                int width = AttributeOf(element, "w") ?? setup.PageWidth, height = AttributeOf(element, "h") ?? setup.PageHeight;
                // the file's own flag, which may disagree with the sides (LibreOffice DomainMapper.cxx LN_CT_PageSz_orient -> PROP_IS_LANDSCAPE): the
                // page is laid out by w:w / w:h, and other margins leave the flag as it was, in Word too (word-layout-probe.ps1, "orient: left margin")
                setup = setup with { PageWidth = width, PageHeight = height, IsLandscape = AttributeTextOf(element, "orient") == "landscape" };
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

    /// <summary>A w:sectPr's XML without the children a page setup or columns edit writes (w:pgSz, w:pgMar, w:cols): two sections that differ only there compare equal,
    /// an empty element (<c>&lt;w:sectPr/&gt;</c>) and one with nothing left in it too.</summary>
    internal static string WithoutPageSetup(string sectPrXml)
    {
        List<DocxEditXmlTag> tags = DocxEditXmlTags.Read(sectPrXml);
        int section = SectionAt(tags);
        if (section < 0) return sectPrXml;
        int tagEnd = tags[section].End;
        if (tags[section].Kind == DocxEditXmlTagKind.Empty)
            return sectPrXml.Substring(0, sectPrXml.LastIndexOf('/', tagEnd - 1)).TrimEnd() + $"></{tags[section].Name}>" + sectPrXml.Substring(tagEnd);
        // (an empty one opened by an edit keeps the space before its slash)
        sectPrXml = sectPrXml.Substring(0, tagEnd - 1).TrimEnd() + sectPrXml.Substring(tagEnd - 1);
        tags = DocxEditXmlTags.Read(sectPrXml);
        var result = new StringBuilder(sectPrXml);
        foreach (int child in DocxEditXmlTags.ChildrenOf(tags, section).AsEnumerable().Reverse())
            if (tags[child].LocalName is "pgSz" or "pgMar" or "cols")
                result.Remove(tags[child].Start, tags[DocxEditXmlTags.CloseOf(tags, child)].End - tags[child].Start);
        return result.ToString();
    }

    private static string Twips(int value) => value.ToString(CultureInfo.InvariantCulture);

    private static string PageSizeXml(string p, DocxSetPageSetup setup)
        => $"<{p}pgSz {p}w=\"{Twips(setup.PageWidth)}\" {p}h=\"{Twips(setup.PageHeight)}\"{(setup.IsLandscape ? $" {p}orient=\"landscape\"" : "")}/>";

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
