# FastDocView: unsupported and partial features

Audited 2026-11-10 against the code. Companion of [SUPPORTED-FEATURES.md](SUPPORTED-FEATURES.md) (same areas, same
format names). Status: **planned** (on the roadmap in NOTES.md / CLAUDE.md), **deferred** (wanted, not scheduled),
**won't do** (impossible in a browser, or out of scope on purpose).

How to verify: `FastDocView.Tests -- --audit <files>` lists what a file uses that the renderers ignore (the
ignored-by-design set is printed with reasons); `--corpus ../test-data` checks the error paths.

## Character formatting

| Feature | Formats | Reason | Status |
|---|---|---|---|
| Underline words only (skip spaces) | docx, doc, rtf, odt | No CSS equivalent; drawn as a plain underline (LibreOffice does the same) | won't do |
| w14 shadow scale / skew (sx, sy, kx, ky), perspective shadows | docx | CSS text-shadow can only offset and blur; a transformed copy needs a second text layer per line, which breaks wrapping and windowing | won't do |
| w14 3-D text (props3d / scene3d): bevel, extrusion, contour, material, lighting, camera | docx | Word 16 draws 3-D text as a lit raster picture of the run (XPS output). With Word's front camera the extrusion is hidden behind the letters and the bevel only shades their face; CSS has no lighting or bevel for text, so the plain letters in the run colour are shown. .doc / RTF do not store it | won't do |
| w14 reflection blur, scale / skew (sx, sy, kx, ky), fade direction | docx | box-reflect mirrors a box as it is: it can fade but not blur or transform the mirror image (Word's presets blur 0.5-10 pt and keep sx 100 %, sy -100 %) | won't do |
| Kerning | docx, doc, rtf, odt | Ignored by design (audit set); the browser's own kerning applies | won't do |
| Web archive sheet: a later-sibling pseudo-class outside the selector's last compound; counter() / counters() values in generated content (counter-reset / counter-increment are not kept: the counter draws nothing, its declaration still wins); markup that relies on implied end tags (the renderer nests what the browser would close) | mhtml | Later-sibling pseudo-classes in the subject compound resolve across blocks (the index pass records the ends of elements that span blocks); in an earlier compound they would need every ancestor's end at each element | won't do |
| Bullet whose symbol font is set only for complex script | doc | Shows no glyph (LibreOffice also reads the Latin font) | won't do |
| Blinking / animated text | all | Not drawn | won't do |

## Paragraphs

| Feature | Formats | Reason | Status |
|---|---|---|---|
| Keep with next, keep lines, widow / orphan control, page break before | docx, doc, rtf, odt | Pagination: belongs to the paged view. .docx: read now (style cascade applied) and written as data-keep-next / data-keep-lines / data-widow-control / data-page-break-before, which the Pages view follows; the flow view ignores them. RTF already passes them as `data-*` attributes, SUPPORTED-FEATURES.md P1. .doc: read and written as data attributes (data-keep-next, data-keep-lines, data-widow-control, data-page-break-before) for the Pages view | flow view: by design; Pages view: drawn |
| Frames (framePr) other than drop caps: absolute position, wrap | docx, doc, rtf | Frames flow as paragraphs; positioning is page-bound | planned (paged view) |
| Hebrew hyphenation | all | Chromium has no Hebrew hyphenation dictionary | won't do |
| Indents in character units (w:leftChars, w:rightChars, w:firstLineChars, w:hangingChars) where the twips beside them are missing or differ | docx | The twips are drawn; Word draws the units, and writes both alike. Editing an indent writes twips and turns the units off (NOTES.md "Character-unit indents") | planned |
| Line numbering, snap to grid, document grid | docx, doc, rtf, odt | Page-bound / East-Asian layout | planned (paged view) |

## Lists

| Feature | Formats | Reason | Status |
|---|---|---|---|
| ApplyParagraphMarkFormatToNumbering setting | docx | Not read (LibreOffice writes it only for Word imports) | won't do |

## Tables

| Feature | Formats | Reason | Status |
|---|---|---|---|
| Floating table position (tblpPr) and text wrap around tables; the Pages view lays such a table out in the text, with the row keep and split rules of any other (LibreOffice leaves the row keep out in a floating table and keeps widow control in its cells) | docx, doc, rtf | Ignored by design (frame / table positioning) | planned (paged view) |
| Editing tables: cells with content controls, text boxes or one end only of a field in their text | docx | The same limit as in the body: such text is not modelled by the editor. Typing, run formatting and a table in a cell are refused in ANY cell of such a table (the page checks the whole block's text); Tab, a new row, delete table, paragraph formatting and copy work (a copy that starts or ends in such a cell takes that whole paragraph). The same in a file stating Word 2003-2010 compatibility when a cell's text ends in a space (the page does not draw it). A table with a framed paragraph or a tracked paragraph mark is not edited at all | planned |
| Editing tables: lists and notes in cells | docx | List labels are not drawn in cells, so a list made there would not show: refused. Notes work on body paragraphs only | planned |
| Find / replace: notes, headers, footers, text boxes; inline content controls, tracked changes, formulas; a paragraph holding one end of a field that ends in another | docx | The editor does not read these texts yet; what stands inside a paragraph stays when a match runs over its place | planned |
| Editing tables: big tables | docx | An edit in cells and its undo read the rows they are about (column commands: all). The page draws the whole table again after each, so that grows with the table, not with the document | to do: the page draws the changed rows |
| Editing beside a link that holds a field's code (a table of contents' entry with its page number) | docx | In the page, typing in such a paragraph, or deleting from or to it, is refused (told; select all and Ctrl+Shift+Home / End to that edge delete it): the link has no length in the text's offsets, so the caret's side of it is not known to the edit. Formatting, copying and deleting a whole range over such a paragraph work | planned |
| Editing the body: a paragraph with only one end of a field (the first and last of a table of contents), and Enter inside a field that is a range of text (ADDIN, FORMTEXT) | docx | Refused, and the user told (NOTES.md "Fields in an edited paragraph") | planned |
| Typing at the end of a field that is a range of text (FORMTEXT, ADDIN) | docx | The text goes after the field; LibreOffice and Word type into a form field there. Between two of its letters the text is in it | next |
| Copy and paste of a field inside the editor | docx | Pasted as its text; LibreOffice keeps the field | next |
| Editing a note: a paragraph where a field ends that began in a paragraph before, when the field is not a range of text (an IF over two paragraphs) | docx | LibreOffice has such a field as one character of one paragraph; the file has two paragraphs. Only those paragraphs are locked (NOTES.md "Fields in an edited note") | planned |
| Stacked cell text (style:direction ttb) | odt | LibreOffice Writer does not read it on cells either (the reference print is horizontal) | won't do |
| Cells merged down drawn as one cell | rtf, doc | An outer row is one block (windowed): a cell merged down is cells without the line between them, not one rowspan cell (a nested table gets a real rowspan) | won't do (windowed rule) |
| Repeat header row, row "can't split" | all | Page-bound. .docx: read now (data-header-row, data-cant-split on the row) for the paged view. RTF already passes `\trhdr` / `\trkeep` as `data-header-row` / `data-cant-split`. .doc: read (sprmTTableHeader, sprmTFCantSplit) as data-header-row / data-cant-split on the row for the Pages view | flow view: by design; Pages view: drawn |
| Paged view: "can't split" rows joined by a merged cell | all | Chromium moves the whole merged group to the next page (LibreOffice splits it between rows, tabfrm.cxx:1517-1539; NOTES.md 2026-12-01) | planned (paged view) |
| Margins below -1 in, negative padding, very large sizes, calc() in web archive CSS | mhtml | Clamped to safe bounds (WebArchiveCssLength) so text stays in the document area; a page that relies on them lays out a little differently | won't do |
| Row heights in .mhtml | mhtml | The page's own HTML heights are kept as written; no Word row-height rule is applied | won't do |
| Exact row heights as Word measures | all | Row heights are drawn (at least / exact), but text heights are the browser's, not Word's metrics | won't do |

## Sections and pages

| Feature | Formats | Reason | Status |
|---|---|---|---|
| Headers and footers (and their pictures / shapes) | docx, doc, rtf, odt | Flow view has no pages; .doc header shapes are already read for the paged view. .docx: story ids per section, the even-and-odd setting and the page-number format are in the index, and each story renders on its own for the paged view (`RenderHeaderFooter`, SUPPORTED-FEATURES.md note 17) RTF: every header / footer story is read for the paged view (section ids, `\facingp`, rendered on demand; SUPPORTED-FEATURES.md P1)  .doc: each section's header / footer stories, the even-and-odd setting and the page number format are read, and each story renders on its own, for the Pages view; a list-numbered paragraph in a .doc header shows no label (lists are counted for the body only), and STYLEREF in a .doc header looks from the section's start, not the page | flow view: by design; Pages view: drawn |
| Header / footer gaps (.docx): STYLEREF and other page-dependent fields in a header show their saved result (the paged view fills only PAGE / NUMPAGES / SECTION / SECTIONPAGES / PAGEREF); a list in a header counts within that story only; a field that spans two of a header's paragraphs is not carried across; a w:headerReference without w:type is ignored (as LibreOffice does); a reference whose r:id names no part is a blank story; Word 2003 XML (w:hdr / w:ftr inside w:sectPr) has none | docx | Not in the contract / rare; LibreOffice ignores a reference without a type (ooxml Handler.cxx) | deferred |
| RTF header / footer gaps: page number formats beyond the RTF 1.5 five (`\pgnhindia`-`d`, `\pgnthaia`-`c`, `\pgnbidia` / `b`, `\pgnvieta`, `\pgnganada`, `\pgnchosung`, `\pgndbnum*`, `\pgnzodiac*`, ... are decimal: LibreOffice tokenizes them but applies none, rtfdispatchflag.cxx:868-870, and the 1.9.1 spec that defines them is not readable here); RTF has no Hebrew page-number word; heading-number prefixes (`\pgnhn*`); a story is laid out at the first section's column width; STYLEREF in a header searches from the document start (no page); a second group of one kind in a section is ignored (LibreOffice keeps the first `\header` / `\footer` / `\headerf` / `\footerf`) | rtf | Paged-view data limits | deferred |
| Page layout, page breaks drawn as pages, page size on screen | all | Flow view by design. .docx: every section's paper size, break type, direction, title page, header / footer distance and page-number start, and Word's saved page breaks (w:lastRenderedPageBreak), are read into the index now (NOTES.md 2026-11-30). .doc: each section's page layout (paper size, break type, header / footer distances, page number restart, title page, direction) is read into the index, and page / column breaks are marked in the HTML | flow view: by design; Pages view: drawn |
| Multiple columns | docx, doc, rtf, odt | The flow view's text is one column; the Pages view draws the columns, all of one width. .docx: column count, spacing (unequal widths: the average spacing), separator and balancing are read into the index; a column break is a span.column-break. RTF already passes count, spacing, separator and column breaks. .doc: column count, spacing and separator read per section | flow view: by design; Pages view: drawn |
| Per-column widths (`\colno` / `\colw` / `\colsr`), the document-level `\pgnstart` | rtf | Not stored for the paged view: the section data has no per-column widths; `\pgnstart` is not read (LibreOffice reads neither `\pgnstart` nor `\pgnstarts`) | planned (paged view) |
| Pages view, tables, where our pages differ from Word's (pinned in test-data/paged-tables/word-pages.txt): tables are laid out by LibreOffice's rules in every compatibility mode (a table of more than 64 keeping rows does not move whole; a row that does not fit under the repeated header rows goes on on the next page, where Word before mode 15 draws it off the paper). The keep of a style in .rtf / .odt counts as the paragraph's own | docx, doc, rtf, odt | The layout is LibreOffice's; Word loses text in the last | by choice; the style's keep in .rtf / .odt planned |
| Pages view: endnotes "at the end of the section" stand at the end of the document | docx, doc, rtf | Not laid out per section | planned |
| Pages view: footnotes under columns that are not balanced stand across the page; in LibreOffice each at the foot of its own column (findfrm.cxx:573 on) | all | One footnote area a page | planned |
| Pages view: table rows of .doc / .rtf are 13.5 pt and of .odt 12.2 pt where Word's are 11.5 (the stylesheet's cell padding above and below) | doc, rtf, odt | Found with the table fixtures; moves page starts (NOTES.md, keep-with-next chains and tables) | planned (paged view) |
| Pages view, while margins / orientation / size are being laid out again: a page scrolled to before its turn holds what the old page held (text twice, or cut off at its foot) until the idle steps reach it | all | The pages in view at the change and those a jump lands on are laid out at once (NOTES.md, layOutLandedOn); on scrolling, laying out each mounted page walked up the document (run 50604075338) | open |
| Pages view: w:pageBreakBefore on the first paragraph of a table's first cell | all | Word starts the table on a new page (break-starts-mode-14-split-v1.docx, run 51119827715); a break inside a cell is left out here. Other rows: Word not checked | open |
| Pages view: the line of the mark after a page break (.doc, .rtf, .docx with w:splitPgBreakAndParaMark) is as high as the paragraph's last text, not as the mark | docx, doc, rtf | The mark's own size is not in a paragraph's HTML (NOTES.md, the mark after a page break) | open |
| Pages view, a section of columns: rows that keep and do not fit in a column go to the next column, in Word (mode 15) to the next page (table-keep-columns-v2.docx, Word run 50976564674) | all | A keep inside the box of a section's columns reaches the next column | by choice (LibreOffice's) |
| Pages view: Word leaves the first row of a table with a page break before (fo:break-before on the table's style) on the page before the break; ours starts the table after it (break-mark-v2.word.odt, case BreakTable, Word run 51083933017) | odt | One case, in a file Word itself saved from a table that started its page whole; ODF puts the break before the table (AloneTable, the same table after an empty paragraph, starts whole in Word too) | by choice |
| Pages view: a column break on a page without columns starts a page in Word; ours breaks nothing there (break-mark-v2.word.odt, cases ColumnText and ColumnTable) | odt | LibreOffice breaks a column only inside a column frame (flowfrm.cxx SwFlowFrame::IsColBreak); its PDF of the file has our 18 pages, Word 20 | by choice (LibreOffice's) |
| Table cells inside a content control of their own (w:tr/w:sdt/w:sdtContent/w:tc; rows inside one: w:tbl/w:sdt) | docx | Not drawn: the renderer and the editor read a row's own w:tc only (tdf158349_SDTstreamStateStack.docx loses 9 checkbox cells) | open |
| Cell margins of a table without w:tblStyle: the default table style's | docx | The stylesheet's are used: 4 pt at the sides, Word's 5.4 | open |
| Columns of their own widths (sprmSFEvenlySpaced 0: sprmSDxaColWidth / sprmSDxaColSpacing per column) | doc | The section data has one spacing for all columns (PAGINATION-CONTRACT.md §1): laid out evenly spaced | deferred |
| Saved page breaks (where Word last started each page) | doc | The format keeps none Word reads: the page layout caches (FibRgFcLcb97 fcPgdMotherOldOld / fcBkdMotherOldOld and the footnote / endnote ones) are deprecated, written only by Word 97 and ignored by Word 2000 and later ([MS-DOC] 2.5.6, notes 29-38); LibreOffice does not read them | won't do |
| Page-number fields (PAGE, PAGEREF, NUMPAGES, SECTION, SECTIONPAGES) | docx, doc, rtf | `#` placeholder until there are pages | planned (paged view) |
| Mirrored margins, right-to-left gutter on the right | odt | Width only; no page sides. .docx w:mirrorMargins, .doc Dop fMirrorMargins and RTF \margmirror are drawn by the paged view (SUPPORTED-FEATURES.md, NOTES.md 2026-12-02) | planned (paged view) |
| Vertical alignment on the page: justified on a page with text columns; ODT vertical alignment | docx, doc, rtf (columns), odt | The paged view centres, bottom-aligns and justifies .docx, .doc and RTF sections (NOTES.md 2026-12-02) (NOTES.md 2026-12-02); justified spreads paragraphs, drawn at the top | planned (paged view) |
| Paged view: a paragraph of three lines with widow control where two have room | Chromium leaves two lines and sends one alone (it gives up the widows rule for the orphans one); LibreOffice, by the same two rules, moves the paragraph whole. NOTES.md, "a footnote with no room for its first piece" |
| Paged view: keep with next before a paragraph whose drawing covers the page without wrap | LibreOffice drops the keep (flowfrm.cxx IsNextContentFullPage); ours holds it |
| Paged view data, ODF gaps: a header / footer taller than its fo:min-height (the body top uses the minimum); unequal column widths (style:column style:rel-width: count and gap only); style:page-number without a master page; blank pages of even / odd page starts and LibreOffice's TREAT_SINGLE_COLUMN_BREAK_AS_PAGE_BREAK in the saved page numbers; only one of fo:widows / fo:orphans off (the attribute has one switch: both stay on); headers / footers: pictures stored inline (office:binary-data) in a .fodt's header, a master page's style:next-style-name (a "First Page" style followed by another: the section keeps the first one's stories and layout), style:page-usage, style:is-first-page-header-enabled false, numbered list labels in a story, stories of a master page without a page layout name, fields other than page fields in a story (saved text); page numbers of another page (text:select-page previous / next, text:page-adjust: saved text, no placeholder) | odt/fodt | The contract carries one value per field / switch; saved page numbers are hints | deferred |
| Page borders (done: .docx, .doc, RTF, ODT), page background, watermarks | all | Page-bound | planned (paged view) |

## Notes

| Feature | Formats | Reason | Status |
|---|---|---|---|
| Notes at the page bottom / end of section | all | Draft-view model on purpose: notes pane and tooltip | won't do (flow view) |
| Notes-only render (a note's block body is built and dropped) | docx, odt | Speed item, not correctness | deferred |
| Restart note numbering per page | rtf, odt (docx, doc: Pages view only) | Page-bound. The flow view counts it like each section (right on a section's first page, continues on later pages). The Pages view numbers footnotes per page for .docx / .doc (IWordDocumentWithNoteNumbering); .rtf / .odt do not expose the rule yet; odt shows the citation LibreOffice wrote | partly (Pages view: docx, doc) |
| Note mark inside Fontwork text, a dimension label or a shape left out of the drawing | odt/fodt | Drawn as plain text or not drawn; the note is in the pane only | won't do |

## Fields

| Feature | Formats | Reason | Status |
|---|---|---|---|
| INCLUDETEXT, INCLUDEPICTURE | docx, doc, rtf | Never fetched: a document must not read other files | won't do |
| USERNAME / USERINITIALS / USERADDRESS without an argument | docx, doc, rtf | Word's user settings, not the document's | won't do |
| STYLEREF page-relative search and \l | docx, doc, rtf | Flow view has no page | planned (paged view) |
| Lookups during the first open (REF to a bookmark not indexed yet, TOC, INDEX) | docx, doc, rtf | Show nothing until the index completes, instead of Word's "not found" | won't do (by design) |
| Saved formatting of a recomputed field with \* MERGEFORMAT (Word prints the new text in the saved result's first run format) | docx, doc, rtf | The computed text takes the field's own run format | planned |
| Fields Word's print recomputes only with "update fields before printing" on (IF over a saved result: its branch would lose links / pictures; =, DOCPROPERTY, TITLE, AUTHOR, NUMWORDS, FILENAME, CREATEDATE, QUOTE, MERGEFIELD, TOC ...) | docx, doc, rtf | Word's default keeps their saved result; so does the reader | won't do (Word's default) |
| Fields | txt, mhtml | Format has none | n.a. |

## Links, bookmarks, TOC

| Feature | Formats | Reason | Status |
|---|---|---|---|
| TOC page numbers | docx, doc, rtf | Placeholders until pages exist | planned (paged view) |

## Pictures

| Feature | Formats | Reason | Status |
|---|---|---|---|
| Through wrap (text over holes) | all | Holes cannot be laid out in CSS; drawn as tight | won't do |
| Page / margin-relative vertical position | all | No page in the flow view. The paged view draws .doc objects the text runs through (wr 3) at their page / margin place (NOTES.md 2026-12-02); other formats, alignments and wraps not yet | planned (paged view) |
| Picture effects: a preset camera's own rotation (used without a:rot), the light rig across a perspective picture (a few levels) and with both axes turned past 45 degrees (the grid's edge is used), other a:blip children (alphaBiLevel, alphaCeiling / Floor, alphaRepl, blur, clrRepl, fillOverlay, hsl, tint) | docx | Preset rotations not known here (drawn flat); Word's two-axis lighting is measured on a grid up to 45 degrees (LibreOffice draws an orthographic picture flat, unlit); Word's UI does not write the other blip children | deferred |
| Picture effects: duotone, colour change, transparency, soft edges, 3-D rotation (DrawingML-only effects) | doc, rtf | Word keeps them only in the .docx; its .doc / RTF save drops them (grey, black and white, brightness / contrast are drawn) | won't do |
| Picture colour effects on pictures inside a drawing group and on picture bullets | doc, rtf | Not read there (single inline / floating pictures are) | deferred |

## Shapes, WordArt, text boxes

| Feature | Formats | Reason | Status |
|---|---|---|---|
| Connector routing (glue points) | docx, doc, rtf | Drawn as their saved geometry only | won't do |
| Half-transparent picture fill in a darken / lighten path | docx | The darkening layer is scaled by the picture's opacity (exact only for an opaque picture) | won't do |
| Shapes in web archives: the VML drawing itself | mhtml | Shown as a browser shows the archive: Word's HTML fallback (table cells and pictures of the shapes); the fallback is what a browser prints | won't do |

## Charts, SmartArt, objects

| Feature | Formats | Reason | Status |
|---|---|---|---|
| Exact chart layout for Word-made .doc / RTF charts | doc, rtf | Each .doc / RTF chart now draws as its .docx twin does (same text positions within 0.25 pt on every chart whose data match). Medians from Word's PDF: word-charts-binary-v3 1.03 / 0.34 pt (x / y; .docx 0.94 / 0.29, the gap is only the line chart Word saved as a picture), 3d-rows 0.24 / 0.52 (.docx 0.29 / 0.54), right-angled 0.29 / 0.34, seraxis 0.91 / 0.47, theme-text 0.93 / 0.50. Left: what the shared renderer still misses against Word on the .docx too (deep 3-D perspective placement, 3-D value labels); the saved plot / legend positions (CHFRAMEPOS) are read, not applied | deferred |
| Exact 3-D perspective scene placement (Word layout) | docx, doc, rtf, odt | Word's own placement of a perspective scene was not found, so Word's camera is placed as LibreOffice places its scene (projected box scaled and centred, VDiagram.cxx:409-423), and where Word's eye would come nearer than the box's diagonal LibreOffice's whole pipeline is used (2026-11-24). Residual vs Word (walls, word-charts-scene-grid / -scene-types): median 2.5 / 5.7 / 25 pt rms at perspective 30 / 60 / 120 (p90 13 / 24 / 46); labels on the perspective fixtures 0.2-3.7 pt median, but perspective category labels spread about 3 % narrower than Word's (max 6.6-13 pt; Word magnifies the front rows of deep scenes more, 2026-11-24 series probes: up to 34 pt at perspective 60, no rule found) and Line3D Deep 14.9 / 10.7 pt. 3-D pies not compared with Word | deferred |
| Exact right-angled 3-D scenes at rotX 25 or more | docx, doc, rtf | Series axis names are drawn (2026-11-17) and the scene is fitted with them as Word does (median 0.5 pt on word-charts-seraxis-v1; rotX up to 20 within 3 pt). At rotX 25-30 or rotY 45 Word's right-angled scene is 3-5 pt narrower than ours even without a series axis (word-charts-right-angled-v1, R 30 20 and the 2026-11-17 probes), so its names sit up to 10 pt off there. 2026-11-24 probes: the oblique is exactly sinY across / sinX up and the front fits as if the depth were 4 % larger, but that rule regresses other fixtures, so it is not applied | deferred |
| Trend line legend names in other interface languages | docx, doc, rtf | Office writes no name; Word shows one in its interface language. Hebrew and English are rendered from the reader's interface language (both sets read from Word's PDFs); any other interface language gets the English names | deferred |
| Exact chart layout for Word-made charts | docx | Text widths come from the fonts' own advance widths (Calibri, Cambria, Times New Roman, Arial); measured: Word-made charts median 0.3 pt (x) / 0.6 pt (y) from Word's PDF (right-to-left names 0.9 / 0.6 pt), LibreOffice-written .docx 1.0 / 0.9 pt, ODT vs LibreOffice 0.4 / 0.3 pt | deferred |
| chartex region map without a geography cache | docx | No map data; the saved fallback picture is shown | won't do |
| Exact SmartArt font size without a saved drawing part in rarer font cases | docx | Text is measured in the font Word uses for each character (Latin, complex-script and East Asian slots of the theme; bold / italic faces; kern table or GPOS kerning; GSUB shaping for complex scripts; East Asian line breaks and line height) and every tested layout gets Word's size (test-data/smartart-layouts). GSUB reverse chaining (Nastaliq) and the Indic shaping engine (Devanagari ... Malayalam: reordering, reph / half / below-base / pre-base forms, GPOS 'dist') are applied and match HarfBuzz on Nirmala UI. Still approximate: a style a family doesn't ship is measured in the nearest face, advances unchanged, as Word measures a synthesized bold / italic (Word 16 fixtures from scripts/make-smartart-shaping-fixtures.py: Sylfaen and Impact bold, Gabriola italic and bold, Devanagari, Kannada and Telugu get Word's size; a synthesized bold of a face whose instructions may change advances and that has no hdmx table is narrowed by 1 / 1.02, as GDI does); no Nastaliq font is installed to check one against Word; Southeast Asian / USE scripts (Khmer, Myanmar, Sinhala, Tibetan ...) are not reordered; Japanese line breaking follows Word's default kinsoku characters only; a font that is not installed or cached by Office (or no font folder, as in WASM) falls back to built-in tables for Calibri / Cambria / Times New Roman / Arial (ASCII, Arial's Hebrew), other characters at the font's average width | deferred |
| Exact SmartArt cycle node ring (other node counts) | docx | The cycle's node size follows Word's 1/2048 scale steps, but the ring's radius does not: Word's nodes are up to 0.35 pt off ours (cycle-8-nodes: Word's node is 485/4096 of the stated width where the steps give 484/4096; the radius is 0.01-0.2 % larger than one node width plus sibSp along the chord, with no rule found in five Word drawings - not the 1/2048 steps, EMU truncation or an iterative fit as LibreOffice does it, oox/source/drawingml/diagram/diagramlayoutatoms.cxx:10178-10190, which has no steps and is further from Word); matched within 4 pt | deferred |
| OLE objects as live content (embedded sheets, media; MathType / Equation 3.0 equations) | all | Only the saved preview picture is shown (Office Math and LibreOffice formulas are drawn as MathML, see the supported list) | won't do |

## Tracked changes, comments, ruby, math

| Feature | Formats | Reason | Status |
|---|---|---|---|
| Show markup / original view toggle for tracked changes | docx, doc, rtf, odt | Only Word's final view is shown, as it prints; markup does not print | won't do (not printed) |
| Comments | docx, doc, rtf, odt | Comments do not print (references skipped) | won't do (not printed) |
| Equations: a host without font files falls back to tables for Cambria Math and DejaVu Math TeX Gyre; heights of single-line equations read ~0.85 of Word's PDF by the measuring method; matrix rows sit 0.99 x Word's pitch (1.166 em for Word's 1.18 in Cambria Math, 1.194 for DejaVu's 1.2: the library's line height and pixel rounding) | docx, doc, rtf | Ink is read from the browser's text metrics, not Word's own layout | deferred |
| Equations in .doc saved without equationXML (Word 2003 and older) | doc | No OMML in the file; the saved picture is shown | won't do |

## Document level

| Feature | Formats | Reason | Status |
|---|---|---|---|
| Encrypted files | docx, doc, odt | Rejected with a clear "encrypted" error (no password support) | won't do |
| Word 6.0 / 95 drawing objects (DO records, PlcfdoaMom); Word 6 / Word 2 metafile pictures drawn (their box is shown) | doc | No OfficeArt in a Word 6 file. A metafile picture keeps its box at its size, as a WMF does in every format (a browser cannot draw one; bitmaps after the PIC are shown). No public Word 6 file with pictures or drawing objects to check against (2026-11-18: LibreOffice's and Apache POI's test data hold only the fuzz file ofz21385-1 with drawing objects and none with pictures; neither Word 16 nor LibreOffice can save Word 6/95) | deferred |
| Flat OPC or Word 2003 XML in UTF-16 or a legacy code page | docx | Rejected with a clear message: Word writes both in UTF-8, and their blocks are read in place by byte offsets as UTF-8 | won't do |
| Word 2003 XML files over 1 GB | docx | Rejected with a clear message: note ids are made from the note's block offset (an int); Word itself opens documents up to 512 MB | won't do |
| HTML files and HTML saved as .doc | html | Deliberately out of scope (FastDocView has no HTML support) | won't do |
| Malformed XML recovery before office:text in a .fodt | fodt | The file's first fatal error comes before the body, so nothing is left to keep: a clear "not well-formed" error, as LibreOffice's parser stops there too | won't do |
| Exact Word layout metrics | all | Flow view on purpose | won't do |
| Loading a whole document at once | all | Breaks the windowed paradigm | won't do |

## Document properties (2026-11-26)

- Word 2003 XML (o:DocumentProperties): not read - its translated package carries no docProps parts yet.
- Web archives: the HTML head's title / meta tags are not read.
- Custom (user-defined) properties are not listed in the properties model (fields still read them).

## Torat Emet interleave files (2026-11-29)

- Columns: the original program can show the sources side by side ("FilesNumber ... columns"); we always show one stream.
- Reshape=1 ("Remove Old Text"), Protected: parsed, no effect (meaning not documented).
- FONTn / COLORn placeholders in Prefix / Suffix: dropped (the original's user fonts / colours); font-size under 50% dropped.
- A source's own headings and text before its first verse label in a chapter are not shown (the base book gives the structure).
