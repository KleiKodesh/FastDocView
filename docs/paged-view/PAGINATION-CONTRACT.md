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
saved page's zero-based number. They are hints, never rules. The paged view does not read them: it lays the document out from
its first block (PAGED-VIEW-DESIGN.md 2.5).

## 3. Block HTML

Block-level elements (`p`, heading elements, `table`, `tr`) may carry these attributes:

| Attribute | Source | Measurer CSS |
|---|---|---|
| `data-keep-next` | .docx `w:keepNext`, .doc sprmPFKeepFollow, RTF `\keepn`, ODF `fo:keep-with-next="always"` (style cascade applied) | `break-after: avoid; break-inside: avoid` (LO widorp.cxx:76-77: keep-with-next also keeps the paragraph whole) |
| `data-column-span` | host markup (the book Pages view: an h1 / h2 line in two columns) | in a section with columns: the columns before it end there, balanced; the block stands at the full width; the blocks after it open new columns (CSS `column-span: all`) |
| `data-keep-lines` | `w:keepLines`, sprmPFKeep, `\keep`, `fo:keep-together="always"` | `break-inside: avoid` |
| `data-widow-control="0"` | widow control off: `w:widowControl w:val=0`, sprmPFWidowControl 0, no `\widctlpar` (RTF's default is off), `fo:widows`/`fo:orphans` = 0 | `orphans: 1; widows: 1` (on is the CSS default, 2) |
| `data-page-break-before` | `w:pageBreakBefore`, sprmPFPageBreakBefore, `\pagebb`, `fo:break-before="page"` | `break-before: column` |
| `data-enter-pagination`, `data-enter-space`, `data-enter-read` | .docx: what the second half of the paragraph has otherwise after an Enter (`DocxBlockHtmlRenderer.AfterEnterAttributes`) | none: for a host that draws the Enter before the file has it |
| `data-cant-split` (on `tr`) | `w:cantSplit`, sprmTFCantSplit, `\trkeep`, `style:may-break-between-rows`/`fo:keep-together` on rows; a row of a fixed height (`w:hRule="exact"`, a negative sprmTDyaRowHeight or `\trrh`, `style:row-height`) | `break-inside: avoid` |
| `data-row-keep` (on `tr`) | the first paragraph of the row's first cell keeps with the next (an empty one and a merged cell's hidden one count, a nested table's does not); tables of the body text only. Value `style`: the keep comes from the paragraph's style, not from itself (.docx, .doc). .odt: only where settings.xml has TableRowKeep true | `break-after: avoid` and `break-inside: avoid` on the row; a table of at most 64 rows every one of which below the header rows keeps by itself: as `data-keep-next` on the table, its rows without. The same in every compatibility mode: NOTES.md, keep-with-next chains and tables |
| `data-section-end` (on `table`) | .odt: a text:section opens or closes after the table; where one opens, no `data-keep-next` on the block before it (OdtBodyBlockScanner.SectionEdges) | the table's last row does not keep with the next text |
| `data-header-row` (on `tr`) | `w:tblHeader`, sprmTTableHeader, `\trhdr`, `table:table-header-rows` | repeated by the paginator |

Inline markers inside a block:

| Marker | Meaning | Measurer CSS |
|---|---|---|
| `<span class="page-break"></span>` | a page break inside the text (.docx `w:br w:type="page"`, RTF `\page`, .doc 0x0C) | `display: block; break-before: column` |
| `<span class="column-break"></span>` | a column break (.docx `w:br w:type="column"`, RTF `\column`, .doc 0x0E, ODF `fo:break-before="column"`) | `display: block; break-before: column` in a columned section; a page break otherwise (LO `TREAT_SINGLE_COLUMN_BREAK_AS_PAGE_BREAK`) |

Break edge cases (paged-view, PAGED_LAYOUT_VERSION 2; checked with `paged-view/playwright/breaksCheck.mjs` on
`test-data/paged-breaks/*-v1.docx`, and on LibreOffice's .odt / .rtf / .doc copies, which page as LibreOffice does):

- A paragraph holding only a break starts no page itself; the columns its breaks leave empty are empty pages
  (`PageStart.blanksBefore`), as Word prints two breaks in a row.
- Its line before the break stays on the page (`.paged-break-only::before`, 1px with -1px margin): a page break at a page's
  top - the document's start included - leaves that page empty, as in Word. Chromium drops a forced break at a column's start.
- Breaks inside a table cell are ignored (`IsPageBreak`: not in tables, flowfrm.cxx:1306-1307).
- A break as the last content leaves the final empty paragraph on its own page (Word's paragraph mark after the break).
- Odd / even section starts add a blank page by parity; next-page sections change paper size and orientation per page.

Footnote room (PAGED_LAYOUT_VERSION 15; NOTES.md 2026-12-03): `breaksCheck.mjs test-data/paged-notes/<name>-v1.docx
"Body line 1 Body line 2 Body line 3 Bod|Body line 21 Body line 22 Body line 23 B"` passes for two-refs-one-line, one-ref and
two-refs-two-lines (Word keeps the reference line and cuts its note).

The flow view's stylesheet already draws `.page-break` as a dashed rule. `.column-break` draws
nothing in the flow view.

## 4. Headers and footers (`IWordDocumentWithHeadersFooters`, all four formats)

- `WordDocumentSection.Headers` gives six story ids per section: header and footer, each for default, first and even
  pages. 0 means none. Linked-to-previous is resolved at index time (LibreOffice copies a linked header from the
  previous section: dmapper PropertyMap.cxx:1050-1147), so every id is final. Sections with different stories do not
  merge.
- `HasEvenAndOddHeaders` is a document setting: .docx `w:evenAndOddHeaders`, .doc Dop fFacingPages, RTF `\facingp`, ODF
  `style:header-left`.
- `RenderHeaderFooter(id)` renders a story: its paragraphs and tables as block HTML. Page fields are placeholders that
  the paged view fills per page. A story is small and is read on its own when asked for.
- Choosing the story for a page (ECMA-376 17.10.5, 17.10.6, 17.15.1.35): the section's first page uses First if the
  section has a title page. With even-and-odd headers on, even pages use Even. Every other page uses Default.
- `WordDocumentSection.PageNumberFormat` holds the section's number format, as an ST_NumberFormat name (`decimal`,
  `upperRoman`, `lowerRoman`, `upperLetter`, `lowerLetter`, `hebrew1`, `hebrew2`, …). null means decimal.

## 5. Page fields

`<span class="field-page-placeholder" data-field="PAGE|NUMPAGES|SECTION|SECTIONPAGES|PAGEREF" …>#</span>` may also carry:

| Attribute | Meaning |
|---|---|
| `data-bookmark` | the bookmark of a PAGEREF (`FindBookmark` gives its block) |
| `data-block` | the target block of a TOC, index or TOA line: the page that holds it |
| `data-format` | the `\*` format switch (`roman`, `ROMAN`, `alphabetic`, `Hebrew1`, …; ECMA-376 17.16.4.3) |
| `data-relative` | PAGEREF `\p`: "above" or "below" instead of a number |

The paged view fills them from its page index: an estimated number (shown with ≈) where pages before it are not measured.
