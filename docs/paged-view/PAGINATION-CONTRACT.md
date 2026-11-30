# Paged view: what the library gives the paginator

This is the contract between the library (index plus block HTML) and the paginator in
`paged-view/`. The flow view ignores all of it: data attributes have no effect without the paged
view's measurer stylesheet. The design behind it is in [PAGED-VIEW-DESIGN.md](PAGED-VIEW-DESIGN.md).

## 1. Sections (`IWordWindowedDocument.Sections`, index-time)

`WordDocumentSection` (FastDocView/WordDocumentSection.cs) gives each section, in block order:

| Field | Meaning | Not known |
|---|---|---|
| `TextWidthTwips`, `ColumnLeftTwips`, `TopMarginTwips`, `BottomMarginTwips` | as before | -1 |
| `PageWidthTwips`, `PageHeightTwips` | paper size as laid out (a landscape section stores its turned size) | -1 → Letter |
| `ColumnCount`, `ColumnSpacingTwips`, `HasColumnSeparator`, `IsColumnBalanceOff` | text columns | 1 / -1 → 720 (0.5 in) |
| `Start` | `NextPage`, `Continuous`, `EvenPage`, `OddPage`, `NextColumn`; `Unknown` = the format does not record it (laid out as `NextPage`) | `Unknown` |
| `IsRightToLeft` | section direction (columns run from the right) | false |
| `HasTitlePage`, `HeaderDistanceTwips`, `FooterDistanceTwips`, `PageNumberStart` | for headers, footers and page numbers | false / -1 |

Sections are only merged when the later one is `Continuous` (or `Unknown`) and has the same
layout. A section that starts a new page therefore always stays in the list, and its
`FirstBlockIndex` is a forced page start.

## 2. Saved page breaks (`IWordDocumentWithPageAnchors.PageAnchors`, index-time, .docx and .odt)

`WordDocumentPageAnchor(BlockIndex, IsAtBlockStart, PageIndex)` describes one page start that Word
(`w:lastRenderedPageBreak`) or LibreOffice (`text:soft-page-break`) saved. `PageIndex` is the
saved page's zero-based number. These are hints for starting measurement far into the document,
never rules.

## 3. Block HTML

Block-level elements (`p`, heading elements, `table`, `tr`) may carry these attributes:

| Attribute | Source | Measurer CSS |
|---|---|---|
| `data-keep-next` | .docx `w:keepNext`, .doc sprmPFKeepFollow, RTF `\keepn`, ODF `fo:keep-with-next="always"` (style cascade applied) | `break-after: avoid; break-inside: avoid` (LO widorp.cxx:76-77: keep-with-next also keeps the paragraph whole) |
| `data-keep-lines` | `w:keepLines`, sprmPFKeep, `\keep`, `fo:keep-together="always"` | `break-inside: avoid` |
| `data-widow-control="0"` | widow control off: `w:widowControl w:val=0`, sprmPFWidowControl 0, no `\widctlpar` (RTF's default is off), `fo:widows`/`fo:orphans` = 0 | `orphans: 1; widows: 1` (on is the CSS default, 2) |
| `data-page-break-before` | `w:pageBreakBefore`, sprmPFPageBreakBefore, `\pagebb`, `fo:break-before="page"` | `break-before: column` |
| `data-cant-split` (on `tr`) | `w:cantSplit`, sprmTFCantSplit, `\trkeep`, `style:may-break-between-rows`/`fo:keep-together` on rows | `break-inside: avoid` |
| `data-header-row` (on `tr`) | `w:tblHeader`, sprmTTableHeader, `\trhdr`, `table:table-header-rows` | repeated by the paginator |

Inline markers inside a block:

| Marker | Meaning | Measurer CSS |
|---|---|---|
| `<span class="page-break"></span>` | a page break inside the text (.docx `w:br w:type="page"`, RTF `\page`, .doc 0x0C) | `display: block; break-before: column` |
| `<span class="column-break"></span>` | a column break (.docx `w:br w:type="column"`, RTF `\column`, .doc 0x0E, ODF `fo:break-before="column"`) | `display: block; break-before: column` in a columned section; a page break otherwise (LO `TREAT_SINGLE_COLUMN_BREAK_AS_PAGE_BREAK`) |

The flow view's stylesheet already draws `.page-break` as a dashed rule. `.column-break` draws
nothing in the flow view.
