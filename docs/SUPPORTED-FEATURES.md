# FastDocView: supported features

Audited 2026-11-10 against the code (readers, cascades and renderers under `FastDocView/`), not only NOTES.md.
Cells: **yes** = read and rendered; **partial** = rendered with a limit (numbered note under the table);
**no** = not rendered (see [UNSUPPORTED-FEATURES.md](UNSUPPORTED-FEATURES.md)); **n.a.** = the format has no such thing.

The view is a **flow view** (Word's draft / continuous view): no pages. Anything page-bound waits for the
separate paged view, which is not built yet.

- MHTML = Word web archives: the HTML Word saved is passed through block by block; the `<style>` sheet is parsed and
  checked, and its rules are resolved into each element's inline style (it never reaches the page as written). Pictures are read from their archive part on request (the `<img>` Word writes; its VML copy is skipped).
- .txt = one block per line (encoding detection identical to Notepad++), plus the Torat Emet book markup.
- Torat Emet interleave files ("combined view", MixedDisplay + INI of [FileN] sources): one stream, each base verse followed by the same verse of every source, framed by its sanitized Prefix / Suffix; contents from the base book; search and text = what is shown; a missing source shows a note.

**How to verify:** in `FastDocView.Tests`, `dotnet run -c Release -- --audit <files>` (unhandled constructs per file, keep at 0),
`--corpus ../test-data` (about 5,000 third-party files: 0 crashes, clear errors), `--real <files>`, `--odt N`, `--rtf N`,
`--rtf-audit`, `--text N`, `--mhtml N`, `--notes-streaming N`; live: `vue-demo` `npm run dev`, then
`node playwright/appCheck.mjs <file>` (and `playwright/textEffectsCheck.mjs`).

## Character formatting

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Fonts (Latin and complex-script sets, per-run script) | yes | yes | yes | yes (1) | n.a. | yes (2) |
| Theme fonts (minorBidi / majorBidi, themeFontLang) | yes | n.a. | n.a. | n.a. | n.a. | n.a. |
| East Asian font slot per character (rFonts eastAsia / eastAsiaTheme, w:hint="eastAsia"; .doc sprmCRgFtc1 / sprmCIdctHint / STSHI ftcFE; RTF \dbch\af / \stshfdbch; ODT style:font-name-asian) | yes | yes | yes (6) | yes | n.a. | n.a. |
| East Asian size / bold / italic per character (ODT style:font-size-asian / -weight-asian / -style-asian; in right-to-left / complex-script runs the Latin size / bold / italic, as Word draws them) | yes | yes | yes | yes | n.a. | n.a. |
| Two lines in one, horizontal in vertical, vertCompress (w:eastAsianLayout, sprmCFELayout), fit text (w:fitText, sprmCFitText): plain text, as Word 16 prints them (6) | yes | yes | n.a. | n.a. | n.a. | n.a. |
| Sizes (Latin and complex) | yes | yes | yes | yes | n.a. | yes (2) |
| Colours, auto colour | yes | yes | yes | yes | n.a. | yes (2) |
| Theme colours with tint / shade | yes | n.a. | n.a. | n.a. | n.a. | n.a. |
| Highlight | yes | yes | yes | yes | n.a. | yes (2) |
| Character shading (patterns mixed to one colour) | yes | yes | yes | yes | n.a. | yes (2) |
| Character borders | yes | yes | yes | yes | n.a. | yes (2) |
| Bold, italic (complex-script variants too) | yes | yes | yes | yes | n.a. | yes (2) |
| Underline styles (double, dotted, dashed, wavy, thick / heavy) | yes | yes | yes | yes | n.a. | yes (2) |
| Underline colour | yes | yes | yes | yes | n.a. | yes (2) |
| Underline words only | partial (3) | partial (3) | partial (3) | partial (3) | n.a. | n.a. |
| Strike, double strike | yes | yes | yes | yes | n.a. | yes (2) |
| Caps, small caps | yes | yes | yes | yes | n.a. | yes (2) |
| Superscript / subscript (a paragraph style's too) | yes | yes | yes | yes | n.a. | yes (2) |
| Raised / lowered position | yes | yes | yes | yes | n.a. | yes (2) |
| Character spacing | yes | yes | yes | yes | n.a. | yes (2) |
| Character scale (per-word scaleX boxes) | yes | yes | yes | yes | n.a. | n.a. |
| Emphasis marks | yes | yes | yes | yes | n.a. | n.a. |
| Legacy effects: outline, shadow, emboss, imprint / engrave | yes | yes | yes | yes | n.a. | n.a. |
| w14 text effects: textFill solid / gradient, glow, shadow, textOutline, reflection | partial (4) | n.a. | n.a. | n.a. | n.a. | n.a. |
| OpenType typography: ligatures, number forms and spacing, contextual alternates, stylistic sets (w14; Word's default of no ligatures and no contextual alternates) | yes (5) | default only (5) | default only (5) | yes (5) | n.a. | yes (5) |
| Hidden text (vanish) kept hidden; webHidden | yes | yes | yes | yes | n.a. | n.a. |
| RTL runs and bidi embedding inside LTR paragraphs | yes | yes | yes | yes | yes | yes |
| Symbol characters (w:sym, sprmCSymbol, symbol fonts to Unicode) | yes | yes | yes | yes | n.a. | n.a. |
| Embedded fonts (fontTable.xml w:embedRegular / Bold / Italic / BoldItalic, de-obfuscated with w:fontKey per ECMA-376 17.8.1; the installed font first, the embedded face read only when the font is missing) | yes (7) | no | no | no | n.a. | n.a. |
| Language ids (for hyphenation) | yes | yes | yes | yes | n.a. | n.a. |

1. ODT has no per-run script flag; the script split runs over the whole paragraph text, as LibreOffice's SwScriptInfo does, so a run broken by a span stays one run.
2. MHTML: the head sheet's rules (type, class, id, attribute selectors with every operator and the i flag, descendant / child / adjacent / general sibling combinators, :link, :root, :first-child, :last-child, :only-child, :nth-child(), :nth-last-child(), the -of-type forms, :empty, :not() of simple selectors; @media rules as Edge prints them) are resolved per element into checked inline styles with the element's own style last; only print properties pass (no url(), expression, behavior, @import or position), and lengths are kept in bounds (margins down to -1 in, as Word's table margin-left:-5.4pt needs; no negative padding; indents at most 1.5 in outwards; sizes at most 20 in, fonts 1-400 pt; calc() is dropped). Pseudo-elements ::before / ::after (content: strings, quote keywords and attr(name); counter(), counters() and image functions keep the declaration winning, as in Edge, but draw nothing), ::first-letter and ::first-line are drawn from the page stylesheet on the elements that take them (::before where the element starts, ::after where it ends); search and GetText read the generated text and skip what the sheet hides (display:none, and visibility:hidden / collapse - inherited, a visible child shown again - whose box keeps its room), as the page shows it and as Edge's Find skips it. Word's own print ignores all of these beyond type / class / id (test-data/word-mhtml/css-selectors-v1.pdf) and its archives never use them; a browser's archive follows Edge's print (css-selectors-v1-edge.pdf). The selector state crosses blocks through the index (open elements' state per block, kept at anchors and rebuilt by span rescans). Later-sibling pseudo-classes (:last-child, :nth-last-*, :last-of-type, :only-of-type, :empty) resolve when the parent or the element itself goes on into blocks a window does not read: the index pass records each spanning element's end (children, per type, content; test-data/word-mhtml/css-crossblock-v1.mht against Edge's print). On a first open a block drawn before such an end is indexed is provisional and is drawn again, in place, once the index completes. Search reads the outcome of these rules as drawn (display:none, generated text), and a block searched before such an end is reported provisional and searched again once the index completes.
3. Drawn as a plain underline: CSS has no skip-the-spaces underline (LibreOffice does the same).
4. Shadow / glow offset and blur are drawn; shadow scale and skew (sx, sy, kx, ky) are not (CSS text-shadow cannot transform). Reflection: a mirror image under each line from the baseline, its fade and distance as Word draws them; its blur is not drawn. 3-D text (props3d / scene3d) shows as its plain letters (see UNSUPPORTED-FEATURES.md).
5. The settings apply to Latin runs only: Word ignores all of them on complex-script runs and draws Hebrew without ligatures or contextual alternates and Arabic with its ligatures (Word 16 XPS glyphs, test-data/word-text-effects/w14-scripts-v1.docx). .doc and RTF cannot store the settings (Word drops them on save); they get the same default: no ligatures or contextual alternates, Arabic with ligatures. Word picks the shaping by the letters' script, not the run's flags: Hebrew letters in a run without w:rtl / w:cs are set back to Hebrew's shaping, and Arabic letters keep their ligatures even where the run's feature list turns liga off. Arabic contextual alternates are always on in Word (Calibri's calt glyphs with w14:cntxtAlts off and on, test-data/word-text-effects/w14-arabic-calt-v1.docx). ODT follows LibreOffice: the font's own defaults (HarfBuzz: liga, clig, calt on = the browser's), plus the features a font name carries ("Gabriola:-liga&ss05", vcl FeatureParser). Web archives follow the browser: their ligature, number and feature CSS is kept.
6. Han, kana, Hangul, CJK punctuation and full-width forms draw in the East Asian face in every run (right-to-left and complex-script runs too), w:hint="eastAsia" also moves the punctuation, symbols, Greek and Cyrillic both scripts share (not in right-to-left / complex-script runs), as Word 16's PDF (test-data/word-east-asian, `--east-asian-font`). RTF: \dbch\afN (and \dbch\fN) name the run's East Asian face, else the document's \stshfdbch; Word's own RTF writes none in a right-to-left / complex-script run, and Word reopening it draws those characters in \stshfdbch (test-data/rtf-east-asian). East Asian characters in a right-to-left / complex-script run take the Latin size / bold / italic, not the complex-script ones (Word 16, test-data/rtf-east-asian/rtf-east-asian-runs-v1). ODT: the Asian size / bold / italic (LibreOffice 25's PDF of test-data/odt-east-asian; while a chain sets no Asian weight / posture the Western one applies). Two lines in one / horizontal in vertical / fit text: Word 16 (no East Asian editing language enabled, as here) prints the runs as plain text in one line (test-data/word-east-asian-layout); LibreOffice draws two lines in one and rotated text (ww8par6.cxx:3660 Read_DoubleLine_Rotate). ODT has no hint attribute (Word's ODT export drops it).
7. The faces reach the page as @font-face rules of the document stylesheet (src: local(full name), then the face by picture id); the app registers a face with the FontFace API only when local() fails, after the text is shown, and reads its bytes then (Docx/DocxEmbeddedFonts.cs; LibreOffice: sw/source/writerfilter/dmapper/FontTable.cxx:106-118, 272-299, vcl/source/gdi/embeddedfontsmanager.cxx:283-296). Word 2003 XML has no font data: Word writes w:embedTrueTypeFonts but no font bytes (test-data/word2003-fonts/embedded-font-v1.xml).

## Paragraphs

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Alignment (justified with manual-break rule) | yes | yes | yes | yes | n.a. | yes (2) |
| Direction (RTL / LTR) | yes | yes | yes | yes | yes | yes |
| Indents (start, end, first line, hanging) | yes | yes | yes | yes | n.a. | yes (2) |
| Spacing before / after | yes | yes | yes | yes | n.a. | yes (2) |
| Contextual spacing (no space between paragraphs of one style) | yes | yes | no | no | n.a. | not checked |
| Line spacing (auto, exact, at least) | yes | yes | yes | yes | n.a. | yes (2) |
| Paragraph borders | yes | yes | yes (5) | yes | n.a. | yes (2) |
| Paragraph shading | yes | yes | yes | yes | n.a. | yes (2) |
| Tab stops: left / centre / right / decimal / bar stops, leaders, default interval, stops from styles and clears, hanging indent, right-to-left (6) | yes | yes | yes | yes (no bar stops in ODF) | n.a. | n.a. |
| Absolute position tabs (w:ptab: left / centre / right of the margin or indent, with leader) | yes (6) | n.a. | n.a. | n.a. | n.a. | n.a. |
| Drop caps | yes | yes | yes | yes (7) | n.a. | n.a. |
| Automatic hyphenation (by language; Hebrew has no dictionary) | yes | yes | yes | yes | n.a. | n.a. |
| Headings as h1-h6 and the navigation tree | yes | yes | yes | yes | partial (8) | yes |
| Frames (framePr) | partial (9) | partial (9) | partial (9) | n.a. | n.a. | n.a. |

5. RTF: `\brsp` spacing, the border shadow (`\brdrsh`), the line between (`\brdrbtw`) and border groups (adjacent body
   paragraphs with the same borders and indents share one box, as Word draws them; found at index time) are drawn; inside table cells,
   text boxes and notes the block itself joins them.
6. The library writes each paragraph's stops as data (`data-tabs`); the page lays the tabs out after a block renders, with the
   browser's text metrics and LibreOffice's rules (sw/source/core/text/txttab.cxx): the next custom stop, else the next default
   stop (from the margin; from the indent in ODT unless settings.xml TabsRelativeToIndent is false), the start indent as a stop
   inside a hanging indent, right / centre / decimal text against the stop, a non-left stop past the line's end at the end.
   A decimal stop aligns on the system's decimal symbol, as Word does (not the document's language nor w:decimalSymbol); an
   OpenDocument stop on its own style:char. A tab in an underlined run is underlined across its width, leaders included (not
   with w:u words), as Word draws it (test-data/tab-stops/tab-stops-decimal-v1, vue-demo/playwright/tabDecimalUnderlineCheck.mjs).
   Leaders are drawn as dots, hyphens, underscores (heavy: bold), middle dots; bar stops as a vertical line (Word; LibreOffice
   drops them). Checked against Word's and LibreOffice's PDFs within 2 pt (vue-demo/playwright/tabStopsCheck.mjs). The text
   keeps its tab characters (search, copy, document text). List label tabs keep their own layout (WordListLabelHtml).
7. ODT: the initial is the paragraph's first `style:length` characters (or its first word) wherever they run, across
   text nodes and spans, each piece in its span's look; a tab, a line break or a note ends it, as LibreOffice does.
8. Torat Emet markup gives headings; plain .txt has none.
9. Drop-cap frames are drawn. Other frames in headers and footers stand at their place, turned text too; the text goes round those at the left
   or right in a .docx of compatibility mode 15 and runs under them in every other file, as in Word (NOTES.md "Framed paragraphs"). A frame in
   the body is a paragraph in the text with the frame's width and side, no text beside it.

## Lists

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Number formats (decimal, letters, roman, hebrew1 / hebrew2, ordinal and more, Word-verified) | yes | yes | yes | yes | n.a. | yes (10) |
| Script number formats: Japanese / Chinese / Korean / Thai / Vietnamese / Hindi counting, kana (aiueo, iroha), Korean letters and digits, Word's custom formats (Greek, Turkish, Bulgarian, 001), Word-verified | yes | yes (14) | yes (14) | yes (15) | n.a. | yes (10) |
| Start value | yes | yes | yes | yes | n.a. | yes (10) |
| Restart after a higher level / never | yes | yes | yes (11) | yes | n.a. | n.a. |
| Overrides (startOverride, LFOLVL, lfolevel, start-value; a whole level replaced) | yes | yes | yes (11) | yes | n.a. | n.a. |
| Legal numbering (isLgl) | yes | yes | yes | n.a. | n.a. | n.a. |
| Suffix (tab / space / nothing) and label alignment | yes | yes | yes | yes | n.a. | n.a. |
| Label styling (paragraph-mark formatting, complex-script set) | yes | yes | yes | yes | n.a. | n.a. |
| Style-linked numbering | yes | yes | yes (11) | n.a. | n.a. | n.a. |
| Bullets, symbol bullets (Symbol / Wingdings mapped to Unicode; ODT style:font-name resolved through the font-face declarations) | yes | yes | yes | yes | yes (12) | yes (10) |
| Picture bullets | yes | yes | yes | yes | n.a. | n.a. |
| Bullet colour and size | yes | yes | yes (13) | yes (13) | n.a. | n.a. |
| List items in table cells (also a table in a cell) and in content controls: numbered with the body's, in document order; made, changed and removed there (.docx: NOTES.md "Lists in table cells and content controls", `--cell-lists`; the others not checked) | yes | not checked | not checked | not checked | n.a. | not checked |
| Paragraph naming a list or a style the document has not: no number, the default look, its id kept; a new list or style never takes the id (Word shows "1."; NOTES.md "Lists and styles named but not there", `--named-ids`) | yes | not checked | not checked | not checked | n.a. | not checked |
| List paragraph that only ends a section, nothing in it: no number, not counted (as Word) | yes | yes | yes | n.a. | n.a. | n.a. |
| Legacy numbering (Word 6 levels, \pn, w:legacy) | yes | yes | yes | n.a. | n.a. | n.a. |

10. Word writes the label into the HTML; it is shown as written.
11. RTF, as Word 16 prints it: `\levelnorestart` never restarts (RTF has no restart-limit level: Word saves a limit as `\levelnorestart` and prints the .rtf that way); an `\lfolevel` holding a whole `\listlevel` replaces that level; a list with `\liststyleid` and no levels of its own draws the list style's levels and counts on its own. Every list paragraph Word can count shows the re-counted label, as Word prints it (its saved `{\listtext}` copy is used only for a paragraph without a list Word can resolve, and for a picture bullet).
12. Torat Emet line marks.
13. RTF: counted labels take the level's own `\cf` / `\fs` over the mark's formatting, as Word prints them. ODT: a level's `fo:color`, `fo:font-size` percentage and `text:bullet-relative-size` are ignored, as LibreOffice Writer prints them (the label is the paragraph's font plus the level's character style).
14. Word saves its custom formats (Greek, Turkish, Bulgarian, 001) in .doc and RTF as decimal and shows them so itself.
15. ODT / FODT: every LibreOffice number style (CJK, Korean, Japanese, Greek, Cyrillic bg / ru / sr / uk, Hebrew, Arabic, Persian, Thai, Indic, Old Hungarian, ordinal and text numbers, num-letter-sync) as LibreOffice prints it, checked label by label against soffice; Native Numbering, full-width digits and the text numbers follow the paragraph's language (75 locales checked, Hebrew and Arabic included).

NOTES.md "List numbering" holds the audit of list number formats.

## Tables

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Borders (table, cell; theme colours in docx) | yes | yes (T3) | yes | yes | n.a. | yes (2) |
| Shading | yes | yes | yes | yes | n.a. | yes (2) |
| Conditional table styles (first / last row and column, banding) | yes | n.a. | n.a. | n.a. | n.a. | n.a. |
| Merged cells (horizontal and vertical) | yes | yes (T2) | yes (T2) | yes | n.a. | yes |
| Nested tables | yes | yes | yes | yes | n.a. | yes |
| Widths (grid, cell, indent, cell margins) | yes | yes | yes | yes | n.a. | yes (2) |
| Direction (bidiVisual / RTL rows) | yes | yes | yes | yes | n.a. | yes |
| Vertical alignment in cells | yes | yes | yes | yes | n.a. | yes (2) |
| Row height (at least / exact, exact clips the cell) | yes | yes | yes | yes | n.a. | no |
| Cell text direction (vertical text) | yes | yes | yes | yes (T4) | n.a. | n.a. |
| Big tables split into row blocks (windowed) | yes | yes | yes | yes | n.a. | yes |
| Tracked row deletion hidden (a cell merged over it as high as the rows drawn) | yes | n.a. | n.a. | n.a. | n.a. | n.a. |
| Rows and cells in content controls and custom XML, typed in as any (commands on rows and columns there: refused) | yes | n.a. | n.a. | n.a. | n.a. | n.a. |

T2. RTF and .doc: an outer row is one block, so a cell merged down (\clvmgf / \clvmrg; .doc TC fVertRestart / fVertMerge) is
    drawn as cells without the line between them (which cells go on below is found at index time), not as one rowspan cell;
    inside a nested table it is a rowspan. While the index is still building, the last row known is drawn provisionally and
    drawn again once the next row is indexed.
T3. Borders and colours as Word 16 shows them: a cell's explicit "no border" (brcNil) hides the table's line; .doc border
    colours outside the 16-colour palette come from sprmTBrcTopCv / LeftCv / BottomCv / RightCv (LibreOffice ignores them);
    two tables Word joined (no paragraph between) are one table: inside lines where they meet.
T4. ODT: style:writing-mode / loext:writing-mode on the cell (tb-rl, bt-lr, tb-rl90, tb-lr), as LibreOffice reads them;
    style:direction ttb (stacked letters) is not read by Writer for cells and is not drawn either. .doc reads sprmTTextFlow,
    else the cell's TC bits; RTF \cltx*. All draw through the .docx w:textDirection mapping.

## Sections and pages

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Text column width = page width minus margins and gutter, per section | yes | yes | yes | yes | yes (14) | yes (14) |
| Section breaks as section boundaries | yes | yes | yes | yes | n.a. | n.a. |
| Page-number fields as a `#` placeholder | yes | yes | yes | partial (15) | n.a. | n.a. |
| Paged-view data (16): mirrored margins (settings w:mirrorMargins: even pages swap left / right); vertical alignment (w:vAlign center / bottom); each section's paper size, columns, break type, direction, title page, header / footer distance, page-number start; saved page breaks; keep / widow / page-break-before / header-row / can't-split attributes; column-break marker | yes | planned | planned | planned | n.a. | n.a. |
| Paged-view section data: page size, columns (count, spacing, line between), break type, direction, title page, header / footer distance, page-number restart | - | - | yes (P1) | - | n.a. | n.a. |
| Paged-view headers / footers (17): story ids per section (default / first / even, linked to previous resolved), even-and-odd setting, page-number format; each story rendered on its own (`RenderHeaderFooter`) with page fields as placeholders and pictures through the story's own relationships; first, odd and even pages each hold the text their own header and footer leave room for | yes | - | - | - | n.a. | n.a. |
| Pages view: a footnote that does not fit below its reference's line is cut (at least its first two lines on the page) or moved whole, the line staying, as in Word (NOTES.md 2026-12-03) | yes | yes | yes | yes | n.a. | n.a. |
| Editing (small .docx): insert a footnote, edit its text (plain lines), delete it with its reference; numbers counted again locally; saved into footnotes.xml (NOTES.md "Editing footnotes") | yes | - | - | - | n.a. | n.a. |
| Editing (.docx): the text of a note that holds fields - PAGE, REF, NOTEREF and the like as one character, HYPERLINK and unknown fields (ADDIN) as text, each kept with its code (NOTES.md "Fields in an edited note"; harness `--note-edit`) | yes | - | - | - | n.a. | n.a. |
| Editing (.docx): the text of a body or cell paragraph that holds fields, a caption with its number too; Backspace right after a field that is text, or Delete right before it, takes the field and leaves the text (NOTES.md "Fields in an edited paragraph"; harness `--field-typing`) | yes | - | - | - | n.a. | n.a. |
| Editing (.docx): insert an endnote; the Footnote and Endnote dialog (location, number format incl. hebrew1 / hebrew2, start at, numbering) saved to every w:sectPr and settings.xml (NOTES.md "Editing endnotes and note properties") | yes | - | - | - | n.a. | n.a. |
| Editing (.docx): the text of a header or footer that is there (default, first, even), also in its tables and content controls: typing, Enter, joins, character and paragraph format, a style of the document, lists, text over several cells or over a content control's edge, fields (page number, number of pages, date, time) put in (NOTES.md "The text of headers and footers edited", `--header-edit`) | yes | - | - | - | n.a. | n.a. |
| Editing (.docx): a header or footer put on or taken out, different first page, different odd and even pages, linked to the previous section or not, in one section or all; what the other sections show stays; one undo step; the Pages view draws it (`PagedView.headersChanged`) (NOTES.md "Headers and footers on and off", `--header-edit`) | yes | - | - | - | n.a. | n.a. |
| Editing (.docx): Home > Paragraph - alignment, direction, indents (+ Increase / Decrease; character units such as w:leftChars, which would win in Word, taken or turned off), line and paragraph spacing, shading, borders, bullets / numbering (incl. hebrew1 / hebrew2) / multilevel lists (also from a marker typed as text: `DeleteTextStart`, "new=N:"), sort (NOTES.md "Editing paragraph properties") | yes | - | - | - | n.a. | n.a. |
| Editing (.docx): Home > Styles - the Quick Style gallery (w:qFormat paragraph styles, not hidden, by w:uiPriority, each in its look), the paragraph's style, apply over the selection (NOTES.md "Home > Styles") | yes | - | - | - | n.a. | n.a. |
| Pages view footnotes area: every note's lines and space after, the last note's included, as in Word (NOTES.md 2026-12-03 correction) | yes | yes | yes | yes | n.a. | n.a. |
| Auto (multiple) line heights written to 4 decimals of an em, so lines keep Word's pitch down a page (NOTES.md 2026-12-04) | yes | yes | yes | yes | n.a. | n.a. |
| Pages view: a footnote page's last line needs only its text above the notes, its multiple-spacing gap below them, as in Word (NOTES.md 2026-12-04) | yes | yes | yes | yes | n.a. | n.a. |
| Pages view: a cut note's reference line that would stand alone keeps its paragraph's next line, the note cut shorter, as in Word (NOTES.md 2026-12-05) | yes | yes | yes | yes | n.a. | n.a. |
| Paged-view attributes: keep with next, keep lines, widow control off, page break before; rows can't split / header row; column-break marker | - | - | yes (P1) | - | n.a. | n.a. |
| Paged-view headers / footers: each section's header / footer stories (default, first, even; linked to previous), even-and-odd setting, page number format; a story rendered alone with PAGE / NUMPAGES / `\chpgn` as placeholders | - | - | yes (P1) | - | n.a. | n.a. |

14. Letter with 1 inch margins (LibreOffice's Word-import default).
15. ODT shows the saved text of page fields (page number, page count, references by page) until there are pages.
16. Data only, for the paged view being built on branch paged-view (docs/paged-view/PAGINATION-CONTRACT.md); the flow view
    does not use it. .docx: w:sectPr read in the index pass, w:lastRenderedPageBreak kept as page anchors in the index, the
    attributes on the block HTML (`--paged-docx`).

17. .docx (`--headers-docx`): w:headerReference / w:footerReference per w:sectPr (a type left out is the previous section's,
    none in the first; [MS-OI29500] 2.1.294-2.1.299), settings w:evenAndOddHeaders, w:pgNumType w:fmt. A story is its part
    (header1.xml …), read and rendered alone when asked for, cached (bounded): paragraphs, tables, list labels (counted within
    the story), fields (PAGE / NUMPAGES / SECTIONPAGES as `field-page-placeholder` spans with `data-field` / `data-format`),
    hyperlinks, pictures (`x:word/header1.xml#rId…`, read by `ReadPicture`), text boxes and shapes as in the body. The flow
    view does not show them.

P1. Data for the paged view only (docs/paged-view/PAGINATION-CONTRACT.md); the flow view draws none of it. RTF: `\paperh` /
    `\pghsxn`, `\cols` / `\colsx` / `\linebetcol`, `\nocolbal`, `\sbknone` / `\sbkcol` / `\sbkpage` (the default) / `\sbkeven` / `\sbkodd`,
    `\rtlsect`, `\titlepg`, `\headery` / `\footery` (default 720), `\pgnrestart` + `\pgnstarts` in the index; `\landscape` /
    `\lndscpsxn` only flag the orientation (the sizes come turned, as LibreOffice reads them). `\keepn` / `\keep` / `\pagebb` and
    widow control (`\widctlpar` / `\nowidctlpar`, else the document's `\widowctrl`, else off) on body paragraphs, `\trkeep` /
    `\trhdr` on rows, `\column` as `span.column-break`. A `\pagebb` paragraph no longer gets a dashed rule in the flow view
    (as .docx / .doc never did). Headers / footers (`IWordDocumentWithHeadersFooters`): `{\header}` `{\headerl}` `{\headerr}`
    `{\headerf}` and the four footers as stories (byte range + parser snapshot in the index; a story parses only its own group),
    `\facingp`, `\pgndec` / `\pgnucrm` / `\pgnlcrm` / `\pgnucltr` / `\pgnlcltr` as the section's page number format; `\chpgn` is a
    PAGE placeholder in the body too (`--headers-rtf`). Other formats: their own commits.

Paged-view data (read now, for the paged view in progress on branch paged-view; docs/paged-view/PAGINATION-CONTRACT.md).
The flow view does not use it, except that a page break draws its dashed rule:

| Data | docx | doc | rtf | odt/fodt |
|---|---|---|---|---|
| Section page layout: paper width and height, columns (count, spacing, separator), break type, direction, title page, header / footer distances, page number restart (`Sections`, kept in the index) | - | yes (P1) | - | - |
| Paragraph data-keep-next / data-keep-lines / data-widow-control="0" / data-page-break-before (style chain applied) | - | yes (P2) | - | - |
| Row data-cant-split / data-header-row | - | yes (P2) | - | - |
| Page break marker (span.page-break), column break marker (span.column-break) | - | yes (P3) | - | - |
| Header / footer stories per section (first / even / default, linked-to-previous resolved, kept in the index), even-and-odd setting, each story rendered on its own (`IWordDocumentWithHeadersFooters`); page number format per section | - | yes (P4) | - | - |
| Page background / watermark in a header or footer (an object its text runs through): drawn on the page under the text, takes no room in the story (.rtf / .odt: at its anchor, not its exact place) | yes | yes | partial | partial |

P1. .doc Sepx: sprmSYaPage, sprmSCcolumns, sprmSDxaColumns, sprmSLBetween, sprmSBkc, sprmSFBiDi, sprmSFTitlePage, sprmSDyaHdrTop /
    Bottom, sprmSFPgnRestart + sprmSPgnStart97 / sprmSPgnStart. Columns of their own widths are laid out evenly (UNSUPPORTED-FEATURES.md).
P2. sprmPFKeepFollow, sprmPFKeep, sprmPFWidowControl, sprmPFPageBreakBefore; sprmTFCantSplit, sprmTTableHeader. Not on paragraphs
    inside table rows or text boxes.
P3. A 0x0C that is not a section mark, a 0x0E; none inside table rows (Word ignores them there).
P4. Plcfhdd stories ([MS-DOC] 2.3.3: six per section in Word 97+, only the ones sprmSGprfIhdt names in Word 6/95 / 1/2), an
    empty story inheriting the previous section's; Dop fFacingPages; sprmSNfcPgn as an ST_NumberFormat name. A story renders
    its paragraphs, tables, pictures, header shapes / text boxes and fields (PAGE / NUMPAGES as placeholders) - `--headers-doc`.

Headers / footers, columns and page layout are not shown (flow view): see UNSUPPORTED-FEATURES.md.

### Paged view data, .odt / .fodt (docs/paged-view/PAGINATION-CONTRACT.md; the paged view itself is not built yet)

| Data | odt/fodt |
|---|---|
| Section page layout: page size (landscape as its turned size), margins, columns (count, gap, separator; page columns unbalanced), direction, first-page header, header / footer distance (body top / bottom below the header / footer frame's minimum height) | yes |
| Section starts: a master page change = new page, with style:page-number = page number restart; a text:section with its own columns / direction / indents = continuous section (and back after it) | yes |
| Saved page starts (text:soft-page-break between blocks, in a paragraph, in a table), numbered with the hard page starts | yes |
| `data-keep-next`, `data-keep-lines`, `data-widow-control="0"`, `data-page-break-before` through the style cascade (paragraphs; tables: keep with next, may-break-between-rows false) | yes |
| Column break before (`span.column-break` ahead), page / column break after (`span.page-break` / `span.column-break` after the element) | yes |
| Rows: `data-cant-split` (fo:keep-together), `data-header-row` (table:table-header-rows) | yes |
| Headers / footers (`IWordDocumentWithHeadersFooters`): every master page's style:header / -left / -first and style:footer / -left / -first (loext:header-first too) as story ids per section, as LibreOffice applies them (an empty header is off, -left / -first only after their header, display="false" on -left / -first = shared); `HasEvenAndOddHeaders`; `RenderHeaderFooter` renders a story through the styles.xml styles, read on first use (index format 29) | yes |
| Section page number format: the page layout's style:num-format / num-letter-sync as an ST_NumberFormat name (lowerRoman, upperRoman, lowerLetter, upperLetter, hebrew1, hebrew2, none, ...) | yes |
| Page fields as placeholders (body and stories): text:page-number (PAGE, own style:num-format as data-format), text:page-count (NUMPAGES), bookmark / reference references by page (PAGEREF data-bookmark), sequence / note references by page (PAGEREF data-block); the placeholder shows the saved text | yes |

The flow view still draws a page break before as its dashed rule (a `::before` on the paragraph). Details in NOTES.md
(2026-11-30, "Paged view data: .odt / .fodt" and "Headers, footers and page fields: .odt / .fodt"; `--paged-odt`, `--headers-odt`).

## Notes

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Footnotes and endnotes, read on demand with their block | yes | yes | yes | yes | partial (16) | partial (17) |
| Numbering counted at index time, custom marks | yes | yes | yes | yes | n.a. | n.a. |
| Number format, start value and restart per section, as printed | yes (N1) | yes (N1) | yes (N1) | yes (N2) | n.a. | n.a. |
| Separator notes dropped (.docx separator / continuationSeparator / continuationNotice notes; Word 2003 XML w:docPr footnotePr / endnotePr separators, custom text included: Word's notes pane shows only the notes) | yes | yes | yes | n.a. | n.a. | n.a. |
| Search inside notes (own notes search, apart from the main text) | yes | yes | yes | yes | n.a. | n.a. |
| Notes inside table cells | yes | yes | yes | yes | n.a. | n.a. |
| Notes inside fields: in a field's result (in a result Word's print recomputes, e.g. DATE, the note goes with it: no mark, not numbered or listed), in an EQ field's code (mark in place), in another field's code (no mark, as Word; the note keeps its number); a note before or touching the field's keyword, an empty code, or a code that starts with a switch shows no result (as Word); search and GetText read the same | yes (N5) | yes (N5) | yes (N5) | n.a. | n.a. | n.a. |
| Notes inside text boxes, nested frames and shape text (mark in the body, pane, search, numbered in document order) | yes (N3) | n.a. (N3) | n.a. (N3) | yes (N4) | n.a. | n.a. |
| Notes pane (app: one windowed scroller of all notes, click lands the note), hover tooltip (book view's link tooltip) | yes | yes | yes | yes | yes | partial (17) |

N1. Each section's own format, start and restart (continuous / each section), checked against Word 16's PDF (test-data/word-notes).
    Word ignores the .docx settings.xml footnotePr / endnotePr for numbering, and so do we. Restart each page: in the Pages view for .docx / .doc (the page's footnotes numbered from the section's start,
    a continued note keeps its number; matches Word 16's PDF of note-numbering-v1); the flow view: see UNSUPPORTED-FEATURES.md.
N3. Word does not allow notes in text boxes: checked in Word 16 through COM (2026-11-10, test-data/word-tables/make-tables-fixtures.ps1):
    Footnotes.Add and Endnotes.Add on a text box's range both fail (0x800A172F), as the Insert Footnote command is off there.
    A .docx written by another tool can still hold them (w:txbxContent, DrawingML or VML): shown like any other note.
N4. LibreOffice drops a note in a text frame (sw thints.cxx SwTextNode::InsertHint, RES_TXTATR_FTN: only body text and split
    frames keep footnotes) and will not load a file with one in a shape's text; we show what the file holds, numbered in
    document order. A note in Fontwork text, a dimension label or a shape the drawing leaves out (no geometry, a frame inside a group) is in
    the pane, in document order, but has no mark.
N5. RTF: test-data/word-ruby/note-in-field-v1.rtf (hand-written, `--ruby`); LibreOffice also keeps a {\footnote} inside
    \fldinst (rtfdispatchdestination.cxx:265-317). Word 16's PDFs of it and of note-in-field-code-v1.rtf / Word's .docx of it draw no
    mark for a note in a non-EQ field's code (the note is still numbered and listed). test-data/word-ruby/note-in-field-keyword-v1 (.rtf from
    scripts/make-note-in-field-keyword-fixture.py; Word 16's .docx / .doc and PDFs of all three): a note before or touching the keyword leaves
    the field without a type and Word shows nothing, locked or not; "=" is a keyword by itself; .doc checked too. test-data/word-ruby/field-leading-switch-v1:
    a code starting with a switch, or a backslash before a non-keyword, has no type either (DocumentTextTest).
N2. The citation text LibreOffice wrote is shown; without one, num-format, start-value and start-numbering-at="chapter" are followed.
16. Torat Emet note lines only.
17. Word's own HTML note links and texts are passed through.

## Fields

One engine (`Fields/`) for docx, doc and rtf. A cached result shows once; a field with no result or an empty one (as Word prints
it; a locked one stays empty), a dirty unlocked one and the fields Word draws from their code are computed. What Word prints wins over a stale saved result:
an unlocked REF (and a bare { bookmark }), NOTEREF, STYLEREF, SEQ, DATE, TIME, PRINTDATE or SAVEDATE is computed over its
saved result, as Word's print / PDF export does with its default options (test-data/word-fields/field-stale-result-v1); every other
field, a locked one, and one that cannot be computed here keep the saved result. Computed: SEQ (\c \r \s \h, and the number at a bookmark), REF (\n \r \w \h), NOTEREF, STYLEREF (block-relative),
TOC (from the index's headings), INDEX / TOA, LISTNUM, AUTONUM*, = formulas, IF, COMPARE, date / time and document
properties, SYMBOL, EQ (as MathML Core), MACROBUTTON, GOTOBUTTON, HYPERLINK, form fields (text, check box, drop-down),
ADVANCE, and the `\*` number / case switches. Page placeholders: PAGE, PAGEREF (\h still links), NUMPAGES, SECTION,
SECTIONPAGES. Show nothing: XE, TC, TA, RD, SET, ASK, PRIVATE, NEXT, NEXTIF, SKIPIF, PRINT.

ODT / FODT (`Odt/OdtFieldComputer`): what LibreOffice recomputes when it prints. Sequences (formula, number format, restart per
chapter), variables (set / get, string and number), user fields, expressions, conditional and hidden text, references to
bookmarks, reference marks, sequences and notes (text, number, category and value, caption, direction, chapter), chapter
fields, dates and times that are not fixed (data styles: day, month, year, weekday, hours, minutes, seconds, AM / PM), and
the document information (title, subject, description, keywords, creator, creation / modification date, custom
properties, file name), statistics (the document's saved meta:document-statistic, as LibreOffice prints them), heading
numbering (text:outline-style) in headings, chapter fields, chapter-numbered sequences and chapter references, and
paragraphs hidden by a true text:hidden-paragraph (also inside table cells). Search and document text read the shown values
and skip hidden paragraphs. Kept as saved, as
LibreOffice keeps them: author, sender, text input, placeholder. Sequence and
variable values are recorded per block at index time; a reference reads its target block. During the first open a target
not indexed yet shows nothing and the block is fetched again once the index is complete (the .docx rule).

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Field results and computation | yes | yes | yes | yes | n.a. | n.a. |

## Links, bookmarks, TOC

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| External hyperlinks | yes | yes | yes | yes | n.a. | yes |
| Bookmarks and internal links (jump to the block) | yes | yes | yes | yes | n.a. | yes |
| Library-app links (Otzaria, Zayit, KitveiHakodesh: otzaria://, book://, zayit://, seforim://, kitveihakodeshapp://, seforimapp://) marked for the host to open inside the app | yes | yes | yes | yes | yes (a tags in the text) | yes |
| TOC (field or index body) | yes | yes | yes | yes | n.a. | yes |

## Pictures

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Inline pictures (by id through the host's picture endpoint) | yes | yes | yes | yes | n.a. | yes |
| Floating pictures: square, tight, top-and-bottom wrap, offsets | yes | yes | yes | yes | n.a. | n.a. |
| Contour wrap from the wrap polygon | yes | yes | yes | yes | n.a. | n.a. |
| Two-sided wrap (floats flush to its nearer edge; contour as shape-outside) | yes (18) | yes (18) | yes (18) | yes (18) | n.a. | n.a. |
| A word wider than the gap beside an object goes below it, whole (one longer than the line, and in a table cell: cut in the gap) | yes | yes | yes | yes | n.a. | n.a. |
| Vertical offset from the anchor's paragraph or line, alignment to the anchor's line (top / centre / bottom) | yes (18a) | yes (18a) | yes (18a) | no | n.a. | n.a. |
| Cropping, negative crop (padding) included (19) | yes | yes | yes | yes | n.a. | n.a. |
| Picture effects: grey, black and white, brightness / contrast (washout) (19a, 19d) | yes | yes (19d) | yes (19d) | n.a. | n.a. | yes (19b) |
| Picture effects: duotone, colour change, transparency, soft edges, 3-D rotation, artistic effects (19a) | yes | no | no | n.a. | n.a. | yes (19b) |

18. CSS cannot put text on both sides of one float, so the object floats flush to the nearer edge of its section's text width (page / right-margin offsets converted first) and wraps one side, as a contour where it has one.
18a. The object moves down (or up) by its top margin from its paragraph's first line (lifted there wherever its anchor sits) or from its anchor's line and the text wraps around it where it lands (DrawingML positionV paragraph / line, VML margin-top; .doc FSPA yaTop with by / posrelv 2-3, posv; RTF \shptop with \shpbypara / posrelv, posv). Aligned to a line: .docx against the line's box, .doc / RTF against its top edge, as Word 16 prints them. Page- and margin-relative positions wait for the paged view.
19. a:srcRect and VML croptop..., OfficeArt cropFrom* (and the PICF crop fields), \piccrop*, fo:clip: the box keeps the shown size and hides what overflows; the whole picture inside is scaled and offset, as Word 16 draws it in its PDF.
19a. DrawingML a:blip a:grayscl, a:biLevel, a:lum, a:duotone, a:clrChange, a:alphaModFix in document order as one SVG filter (sRGB), pic:spPr a:softEdge as a mask and a:scene3d a:camera a:rot as a CSS rotation, matched on Word 16's PDF (test-data/word-picture-effects): grey = Rec. 709 luminance; black and white = that luminance against the threshold; brightness / contrast with half the brightness before the contrast and half after (washout = bright 70 % contrast -70 %); duotone mixes the luminance between its two colours; colour change takes the exact colour only (as Word does for a PNG); exact to 1-2 levels. Soft edges follow Word's Gaussian fall-off (sigma 0.33 radius, half way 0.85-0.93 radius by the radius; a few levels, Word's own edges differ by up to 0.3 pt). A duotone colour's satMod is not clipped before the colour is clipped to RGB, as in Word. 3-D rotation: orthographic cameras as a plain rotation, perspective cameras at Word's camera distance (645 pt / tan(fov / 2) across, 452 pt up and down; fov 45 unless a:camera fov says otherwise): the picture's outline within 0.5 pt of Word's PDF (fov 90: 1.5 pt). Word's light rig is drawn as its measured gain (1.043) and lift by the angle (within 1 level for one axis turned; both axes turned: Word's lifts on a lat x lon grid, -45 .. 45 by 15, read bilinearly, within 1 level at the grid points). A soft edge keeps its radius on a small picture, as Word does: both edges overlap and the picture stays faint. A preset camera's own rotation without a:rot is not drawn. Word 2010 artistic effects need nothing: Word saves the picture with the effect drawn in as the a:blip, and that is the picture shown (its a14:imgLayer original is for editing).
19b. Word writes the effects into its web archive's pictures (the `<img>` a browser shows); VML copies are skipped.
19c. As a browser and its print show a Word web archive: it has no VML, so the page shows what Word wrote for it in `<![if !vml]>`: the shapes laid out in a table (filled, bordered cells holding the shapes' text) and Word's pictures of the shapes it cannot write as HTML (ovals, lines). The VML itself is skipped.
19d. .doc / RTF: the OfficeArt picture properties pictureContrast (VML gain), pictureBrightness (VML blacklevel), pictureGray and pictureBiLevel - .doc from the picture shape's FOPT (inline: the PICF's SpContainer; floating: the drawing's SpContainer), RTF from {\*\picprop} and a picture shape's {\sp} - read as LibreOffice does (msdffimp.cxx:3906-3962, rtfsdrimport.cxx:892-910) and drawn by the .docx filter: Word 16 prints one picture saved as .docx, .doc and RTF with the same pixels (test-data/word-picture-effects/effects-com-v1*, effects-float-v1*). Pictures inside a drawing group and picture bullets are drawn without them.

## Shapes, WordArt, text boxes

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Preset / custom shapes as SVG (geometry, fills, lines, line ends) | yes | yes | yes | yes | n.a. | n.a. |
| VML shapes | yes | n.a. | n.a. | n.a. | n.a. | yes (19c) |
| Groups, drawing canvas | yes | yes (20) | yes (20) | yes | n.a. | n.a. |
| Text boxes (linked chains shown in the first box) | yes | yes (21) | yes (21) | yes | n.a. | n.a. |
| WordArt / Fontwork (text on outlines, its line round the letters; trimmed, not trimmed and not stretched as Word) | yes | yes | yes | yes | n.a. | n.a. |
| Connectors | partial (22) | partial (22) | partial (22) | yes | n.a. | n.a. |
| 3-D extrusion | yes (23a) | yes (23b) | yes (23b) | yes (23) | n.a. | n.a. |

20. A .doc / RTF group, or a shape holding a text box, floats as one object where Word puts it, as .docx drawings do: its wrap (square, tight, top and bottom, none), its gap to the text (dxWrapDist*, 9 pt left / right when the file gives none, as Word reports) and its horizontal position (posh alignment, or the offset from the column / margin, page or character: posrelh over the FSPA's bx / \shpbx*); rotated and flipped groups turn as one. A page- or margin-relative vertical position waits for the paged view, as for .docx.
21. Positioned as in 20: a plain text box is a box with its line and fill, any other one is its shape with the text over it.
22. Drawn as the line / preset geometry saved; no connection routing.
23. ODT `draw:extrusion` is projected and lit as LibreOffice draws it (OdtExtrusion: faces back to front, parallel / perspective, lights).
23a. .docx a:scene3d / a:sp3d on shapes: the camera presets (legacy oblique / perspective, isometric, oblique, perspective; a:rot; fov), extrusion depth and z, the extrusion colour, the contour (contourW / contourClr: a rim round the shape and its back), bevels on the front and back (a:bevelT / a:bevelB: width, height, all 12 preset profiles as measured from Word, drawn as lit bands shaded along the profile's own slope, along every outline and hole - on a curved outline of many edges each edge's band is shaded step by step across its width (a gradient through the lit colour of every profile step it covers; ovals of all 12 presets: median 4 levels, 90th percentile 11 against Word, was 6 / 26 with one flat shade per band) - the front bevel's top on the shape's plane), contours round every part and hole of a shape and the material and light rig, by the same projection as ODT extrusions with Word's rig lights (each light's level times its cosine in the shape's frame, a Phong highlight seen from the camera, half the rig's ambient as white). Against Word 16's PDF (test-data/word-shapes-3d): all 12 outlines within 1 pt (median 0.25-0.5), centre colours within 1-6 levels.
23b. .doc / RTF OfficeArt 3-D properties (f3D on; depth, rotation, rotation centre, skew, view point, origin, parallel, lights, metal, wireframe, extrusion colour; RTF by their property names; booleans only with their use bits, else [MS-ODRAW]'s defaults: parallel, key light harsh, fill light soft) drawn as LibreOffice reads them (msdffimp.cxx) and lit as Word prints them (ambient plus a harsh light's cosine or a soft light's (1 + cosine) / 2). Word itself saves a modern 3-D shape to .doc / RTF with f3D off and prints it flat, as we do. With f3D on: all 12 outlines within 0.75 pt of Word's print, colours within 1-2 levels.

## Charts, SmartArt, objects

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Charts (as SVG: .docx c:chart from cached values; ODT chart:chart from its embedded sub-document; .doc / RTF embedded Excel chart objects from their BIFF8 chart records) | yes (28) | partial (26) | partial (26) | yes (27, 28) | n.a. | n.a. |
| chartex (waterfall, treemap, sunburst, histogram, box, funnel, region map) | partial (24) | n.a. | n.a. | n.a. | n.a. | n.a. |
| SmartArt (from its saved drawing part; without one laid out from its data + layout parts) | partial (25) | n.a. | n.a. | n.a. | n.a. | n.a. |
| OLE objects (their saved preview picture) | partial | partial | partial | partial | n.a. | n.a. |
| Equations as MathML (Office Math / OMML; LibreOffice Math formulas), shown and searched, also in notes, tables and text boxes | yes (29) | yes (30) | yes (29) | yes (31) | n.a. | n.a. |

24. A region map without a saved geography cache falls back to the saved picture.
25. Without a drawing part the diagram is laid out from its data model and layout definition (DocxDiagramLayout, LibreOffice's algorithms; snake / lin / pyra follow Word): basic block list, basic process, basic chevron process, basic pyramid, vertical bullet list, basic cycle, hierarchy and organization chart horizontal bullet list and stacked list match Word's drawing within 4 pt; hierarchy and organization chart connector lines are drawn as Word's elbows; text is measured in the fonts Word draws it with (the theme's minor Latin font, Hebrew and other complex scripts in the theme's script font, niqqud without width, East Asian text in the theme's East Asian font with Japanese / Chinese line breaks between characters and Word's 1.3x East Asian line; bold / italic in their own font files; kerning from the kern table or GPOS pair adjustments, Hebrew kerned too; Arabic shaped through the font's GSUB - positional forms and ligatures; read from the installed font files and Office's cloud fonts), and every one of these layouts gets Word's autofit font size (also a 4-level pyramid, and Hebrew, Hebrew with niqqud, mixed Hebrew / English, Times New Roman theme, bold, italic, bold italic, GPOS-kerned Latin and Hebrew, Arabic, Japanese, Chinese and Korean fixtures; Devanagari / Kannada / Telugu in Nirmala UI; families with no bold / italic face (Gabriola, Sylfaen, Impact); the snake layout's scale in Word's 1/2048 steps, checked in seven frames). Search and document text find the diagram's text in data-model order.
26. Word's embedded Excel 97-2003 chart objects ("Excel.Chart.8": .doc ObjectPool, RTF \objdata) are drawn by the same SVG renderer from their BIFF8 chart records and cached values (DocxHtml/ExcelBinaryChart.cs): column / bar (clustered, stacked, percent; gap, overlap), line, area, pie, doughnut, scatter, bubble, radar, 3-D (rotation, elevation), titles, axis titles, scales, gridlines, legend, series and point colours, value labels; chart text is found by search. Read only when the block is rendered or searched. Also read: axis number formats (CHFORMAT + FORMAT), one point's own data label, trend lines and error bars (their child series; each direction on its own, custom amounts from their cached values), the title's, axis labels' and legend's text colours (exact, from Office's DrawingML text records - TextPropsStream / RichTextStream - over the BIFF8 nearest palette colour, theme colours resolved against the chart's theme override zipped in its CrtMlFrt record or the workbook's Theme record; palette index as LibreOffice reads it when the RGB is empty), 3-D columns with one row per series and the series axis with its labels (CHCHART3D without the cluster flag, the third AXIS block), the chart language (kept as c:lang), points on the category ticks (CHLABELRANGE), trend line legend entries, error bar ends in the automatic axis range (Word layout), 3-D tick labels in their axis colour, and axes with their labels turned off (also .docx c:tickLblPos none and ODT chart:display-label false). Since 2026-11-25 also: the chart laid out at its own saved size (CHCHART, the size Word gives the same chart in a .docx) centred in its slightly larger object box, the 3-D depth (CHCHART3D pcDepth as c:depthPercent), hidden axes (axis line format without SHOWAXIS: Word's hidden series axis), text x values of a scatter chart kept as text, and custom x error amounts from the category cache. Any other RTF object shows its saved preview picture (\result). The saved plot / legend positions are not applied (see UNSUPPORTED).
27. Bar / column, line, area, pie, donut, scatter, radar, stock, bubble; stacked and percent; gap and overlap; titles, subtitle, axis titles, scales, legend, value / percent / category / series labels, wall fill, series and point colours. Value labels sit 8.2 pt from the plot without tick marks, 6.2 pt with them (as Word); right-to-left (Hebrew) names are drawn right to left with Arial's Hebrew widths. Read only when the block is rendered or searched; chart text is found by search.
28. Both formats (one renderer): logarithmic value axes, secondary value axis (labelled on the right), error bars (fixed, percent, standard deviation / error, custom, from cell ranges; y and scatter x), trend lines (linear, exponential, logarithmic, power, polynomial, moving average; unnamed ones titled in the legend as Word does in a Hebrew or English interface) with equation and R squared (shown unless turned off, as Word), forward / backward extrapolation and a forced intercept, stock high-low lines and open-close boxes, 3-D column and horizontal bar charts as projected, flat-shaded boxes, 3-D lines as ribbons and areas as slabs, 3-D columns in one depth row per series (c:grouping standard, laid out as Word lays out 3-D lines) with the series axis's names beside the rows (c:serAx) (c:view3D rotX / rotY / perspective / rAngAx; ODT dr3d:scene with its first light) and 3-D pies as LibreOffice's 1 x 1 x 0.1 pie volume; every 3-D scene seen through Word's camera and placed as LibreOffice places it (projected box scaled and centred, VDiagram.cxx:409-423; LibreOffice's own camera where Word's eye would come nearer than the box's diagonal; residual vs Word in UNSUPPORTED-FEATURES.md), Word's bare plot rectangle for 3-D charts with nothing around them (11 pt in, box 5.4 / 3.3 pt inside), stacked 3-D areas in one depth row, the saved plot-area and legend positions (.docx c:manualLayout inner / outer; ODT chart:coordinate-region, chart:plot-area, legend svg:x / svg:y). Text sizes come from the file; the automatic value scale, label gaps and title spacing follow LibreOffice (ODT) or Word (.docx). Crowded category labels wrap, stagger, turn 45 degrees or thin out as LibreOffice / Word do. ODT 3-D scenes with dr3d:shade-mode gouraud shade pie rims smoothly; .docx auto layout sizes the plot and legend from the chart font. Axis crossings: c:crosses (autoZero / min / max) and c:crossesAt on the category and value axes (ODT chart:axis-position, BIFF8 CHVALUERANGE / CHLABELRANGE): the axis line and its labels move there (above an axis at the top, right of one at the right), bars and areas grow from the category axis; scatter and bubble axes cross at x / y values too (x axis scaled as Word with headroom, bubble charts' axes widened for the bubbles); Word's 3-D line / area scene (its height, depth and perspective; labels median 0.3 / 0.6 pt from Word's PDFs, perspective charts about 2-3 pt).
29. Every OMML element (ECMA-376 22.1): fractions (bar, skewed, linear, no bar), radicals, scripts and pre-scripts, n-ary operators with limit placement and hidden limits, delimiters (begin / separator / end characters), functions, lower / upper limits, accents, bars, boxes and border boxes, equation arrays (aligned at '&'), matrices with column alignment, group characters, phantoms, m:rPr (sty, scr, nor, lit), run colour and font, display equations (m:oMathPara) with their justification, m:argSz (argument size), m:grow (delimiters and n-ary operators growing with their content), manual breaks (m:brk) and long display equations breaking at their operators, w:sym in math runs; the document's math settings (m:mathPr in .docx, {\mmathPr} in RTF): mathFont, brkBin before / after / repeat (with brkBinSub), smallFrac, dispDef, lMargin / rMargin, defJc, wrapIndent / wrapRight (finished by the page once the lines are known), intLim / naryLim; stretched delimiters and growing n-ary operators at the width of the size variant or assembly Word picks from the installed font's OpenType MATH table, read at run time for any math font (tables for Cambria Math and DejaVu Math TeX Gyre when no font file can be read), chosen by TeX's delimiter rule on the content's ink as Word does; matrix rows one math-font line apart; '&' inside nested elements of an equation array is text and a nested array aligns at its own marks, as Word does. Search reads exactly what is drawn (the '&' alignment marks of an equation array are not text). MathML Core has no mathvariant other than normal: styled letters use the Mathematical Alphanumeric Symbols. RTF {\mmath} groups are rebuilt as OMML first.
30. Word saves an equation in a .doc as a picture carrying its OMML (OfficeArt equationXML, MS-ODRAW 2.3.2.10); that OMML is drawn. Without it (Word 2003 and older) the picture shows.
31. The MathML of the formula object (Object N/content.xml, or inline in .fodt) instead of its preview picture; the StarMath annotation is not shown; mstyle variants and colours mapped.

## Tracked changes, ruby, math

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Tracked changes as Word's final view (deletions hidden) | yes | yes | yes | yes | n.a. | n.a. |
| Ruby (as HTML ruby: guide font, size and alignment; search reads guide then base, as Word's Find, and the app marks such a match) | yes | yes (14) | yes (14) | yes | n.a. | n.a. |
| EQ field equations (MathML Core; every switch, with the spacing options \a \vsN \hsN and \s \aiN \diN; checked against Word 16: \o centred by default, \al / \ar left / right, \i limits above and below unless \in, \b with only \lc or \rc one bracket) | yes | yes | yes | n.a. | n.a. | n.a. |

14. Word saves a phonetic guide to .doc and RTF as an EQ field; it is drawn as HTML ruby and search / GetText read it as Word's Find does: guide then base, one run with the text around it (test-data/word-fields/eq-search-text-v1); a guide with a comma is read as written ("g,3" over "3,base" finds "g,3", never its base), in .docx too. The app's search marks a match across guide and base (vue-demo/playwright/rubySearchCheck.mjs). A .docx guide takes w:hps as its size where its runs state none. Every other EQ drawing has no search text, as in Word (Range.Text, Find and the plain-text save skip it). A field nested in another field's code is read as a field in RTF too (its own code and notes, its result part of the outer code), as in .docx / .doc.

## Document level

| Feature | docx | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Windowed loading, streaming index, sidecar cache | yes | yes | yes | yes | yes | yes |
| First open shows text from the partial index | yes | yes | yes | yes | yes | yes |
| In-document search (byte-level; fields, notes, hidden text aware) | yes | yes | yes | yes | yes | yes |
| Search during the first open: blocks whose text needs the final index (fields reading it, later-sibling sheet rules) are reported provisional and searched again once it completes - the counts settle to the final text | yes | yes | yes | yes | n.a. | yes |
| Notes during the first open: a footnote / endnote whose text needs the final index (a field reading it, a numbering format stored at a section's end) is marked provisional on its own; the notes pane draws it again and the notes search searches it again once the index completes | yes | yes | yes | yes | n.a. | n.a. |
| Plain-text API, C# only: `WordDocumentText.GetText` / `GetNotes` / `GetTextWithNotes`, per block / note `ReadBlocks` / `ReadNotes` / `NoteText` (exactly the search's text; footnotes and endnotes as one list; cancellable) | yes | yes | yes | yes | yes | yes |
| Index + text in one read, C# only: `WordDocumentIndexing.IndexWithText` builds the index (sidecar kept) and hands every block's and note's text in bounded batches from the same read; notes read directly as text (`WordDocumentText.ReadNoteText`, no HTML); only blocks whose fields need the final index are read again (NOTES.md 2026-12-09) | yes | yes | yes | yes | yes | yes |
| Dark theme (colour rewrite incl. shapes, text boxes, charts, SmartArt; pictures unchanged) | yes | yes | yes | yes | yes | yes |
| Clear errors: encrypted, corrupt, online-only, not found, unsupported, access denied | yes | yes | yes | yes | yes | yes |
| Malformed XML: content before the first error kept | yes | n.a. | n.a. | yes (1) | n.a. | n.a. |
| A block that fails becomes a placeholder, reported once | yes | yes | yes | yes | yes | yes |
| Word coexistence: shared read while Word holds or saves the file; changed file reopens | yes | yes | yes | yes | yes | yes |
| Variants: .docm / .dotx / .dotm, .ott, RTF saved as .doc | yes | n.a. | yes | yes | n.a. | n.a. |
| Word XML Document (Flat OPC, `pkg:package`): read by the .docx reader through its parts, windowed (2) | yes | n.a. | n.a. | n.a. | n.a. | n.a. |
| Word 2003 XML Document (`w:wordDocument`): read by the .docx reader, each block translated when it is read, windowed (3) | yes | n.a. | n.a. | n.a. | n.a. | n.a. |
| Word 6.0 / 95 .doc (nFib 101-105): read by the .doc reader's version branches, windowed (4) | n.a. | partial | n.a. | n.a. | n.a. | n.a. |
| Word for Windows 1.x / 2.0 .doc (wIdent 0xA59B / 0xA59C / 0xA5DB, no compound file): the same reader, windowed (5) | n.a. | partial | n.a. | n.a. | n.a. | n.a. |

1. ODT / FODT: a body cut short or broken by a mismatched end tag (the first fatal XML error) keeps every block complete
   before it, followed by one "[this part of the document could not be read]" block; a malformed styles.xml keeps the styles
   before its error; an error the block scan does not see (an illegal character, a duplicate attribute) costs only the block
   that holds it, as in .docx. A .fodt broken before office:text fails with a clear "not well-formed" error.
2. Detected by content (any extension). One pass at open records where each pkg:part's bytes are; XML parts are read in
   place, base64 parts (pictures) decoded when first asked for. UTF-8 only (Word writes UTF-8).
3. Detected by content (Tika's sample is named .doc). Styles, default fonts, lists (w:listDef / w:list), footnotes and
   endnotes (inline in the run), hyperlinks, bookmarks, tables, VML pictures (w:binData), sections; tracked insertions kept,
   deletions and comments dropped. Nothing is translated whole: one byte pass at open finds the body, the pictures,
   the link targets and whether notes exist; the header parts (styles, lists, settings) are translated at open; body and
   notes blocks are translated as the index pass and the windows reach them (checkpoints every 64 KB of translated text
   in the sidecar). UTF-8 only (Word writes UTF-8).
4. Word 6.0 / 95: the shorter FIB, the WordDocument stream as table stream, 8-bit text decoded run by run in the code
   page of the run's font character set (else its paragraph style's font, else its language - LibreOffice's per-run rule) (Hebrew cp1255, Cyrillic, Central European, Greek, Turkish, Baltic, Arabic, Thai, Vietnamese; an Asian font's 8-bit text as double-byte cp932 / 936 / 949 / 950, each character on its lead byte) or, when
   the FIB says so (Far East builds), 16-bit units - one at or above 0x3000 a double-byte Japanese / Korean / Chinese
   character, any other its low byte in the run's code page (LibreOffice ww8par.cxx ReadPlainChars), the one-byte sprms (translated to their Word 97 form as LibreOffice's ww8scan.cxx / ww8par6.cxx Word 6
   tables read them: character, paragraph, section and table properties, the right-to-left paragraph sprm and the
   right-to-left bold / italic / font / size sprms 111-116), the Word 6 style sheet (8-bit names), font table, FKPs (2-byte bin
   table entries, incomplete bin tables rebuilt), fast-saved piece tables, footnotes, endnotes, fields and tables (10-byte
   Word 6 TCs and 2-byte borders). Text matches LibreOffice's text export word for word on the test-data files compared (Word95, 57843, Word6_sections2, Bug50955).
   Word 6 numbering: numbered, bulleted and outline paragraphs (sprmPNLvlAnm, the ANLD, the section's OLST) counted at index
   time, outline levels nested under a numbering; each label drawn in its ANLV's formatting (fSetBold / fBold, italic, small
   caps, caps, strike, underline, colour, font, size; fPrevSpace) and spacing (dxaIndent, dxaSpace, fHang). Pictures: a
   bitmap after the PIC (mm 99, one plane, 1 or 24 bits per pixel) is shown; a Windows metafile keeps its box at its size.
   Not yet: drawing objects (UNSUPPORTED-FEATURES.md, Document level).
5. Word for Windows 1.x / 2.0, as LibreOffice's eWW1 / eWW2 branches read them: the file itself is the WordDocument stream;
   the FIB's 2-byte lcbs (Word 1 without fcPrDrvr / fcPrEnvLand), the 2-byte Pcdt length, one-byte-offset PAPX entries
   (style code + PHE in the PAPX), CHPX runs that are a CHP prefix (Word2CHPX: bold .. vanish as toggles, font, size,
   underline, colour, position, language), the Word 2 sprm ids (paragraph, section and table properties), the old-format
   style sheet (names, CHPXs and PAPXs by style code; 254 .. 246 = Heading 1 .. 9), the short font entries, 6-byte section
   descriptors with a one-byte Sepx length. Text matches LibreOffice's text export word for word on word2.doc,
   ooo2535-1-WW2.doc and ooo40683-1-WW1.doc; their bold and italic runs match its .fodt. Right-to-left (Hebrew / Arabic)
   Word 2: the CHPX's fBiDi, fBoldBi, fItalicBi, ftcBi, hpsBi, lidBi, icoBi and sprms 80-86, the right-to-left paragraph
   (sprm 50), each right-to-left run's 8-bit text decoded in its ftcBi font's code page (else lidBi's). Line spacing (sprm 20:
   dyaLine in twips, positive at least, negative exactly). Pictures as for Word 6 (4). Checked on fixtures built from
   word2.doc (OldWordFormattingTest): no public Hebrew Word 2 file exists and Word 16 opens no Word 2 file here.

## Document properties (IWordWindowedDocument.ReadProperties, 2026-11-26)

Read only when asked, from the small property part (never the body). Absent = not stored by the file.

| Property | docx / Flat OPC | doc | rtf | odt/fodt | txt | mhtml |
|---|---|---|---|---|---|---|
| Title, subject, author, last modified by, keywords, comments | yes | yes | yes | yes (author = initial-creator, last = dc:creator) | n.a. | no |
| Category, company, manager | yes | yes | yes | n.a. (not in ODF) | n.a. | no |
| Status (contentStatus) | yes | yes | n.a. | n.a. | n.a. | no |
| Created, modified, last printed | yes | yes | yes (wall-clock time) | yes | n.a. | no |
| Pages, words, characters, characters with spaces | yes | yes | yes | yes | n.a. | no |
| Lines, paragraphs | yes | yes | n.a. | yes (row-count, paragraph-count) | n.a. | no |
| Total editing time, revision | yes | yes | yes | yes (editing-duration, editing-cycles) | n.a. | no |
| Application, template | yes | yes | n.a. | yes (generator, meta:template) | n.a. | no |

## Editing: formatting (.docx, small documents; docs/EDITING-PLAN.md step 7)

| Edit | Written | Source |
|---|---|---|
| Bold / italic on a range (also across paragraphs) | `w:b` + `w:bCs` / `w:i` + `w:iCs`; off = `w:val="0"` | ECMA-376 Part 1 §17.3.2.1/.2/.16/.17, §17.7.3; LibreOffice DomainMapper.cxx:2268-2274, 2333-2340 |
| Underline | `w:u w:val="single"` / `"none"` | §17.3.2.40 |
| Text color | `w:color` RRGGBB or auto | §17.3.2.6 |
| Highlight | `w:highlight`, Word's 16 named colors (none removes) | §17.3.2.15; LibreOffice model.xml:10978 ST_HighlightColor |
| Font size | `w:sz` + `w:szCs`, half-points 2..3277 | [MS-OI29500] §17.3.2.38, §17.18.42 |
| Paragraph style (Normal, headings) | `w:pStyle` first in `w:pPr`; a missing style that comes with a definition is added to styles.xml by the save | §17.3.1.27 |
| A style updated to match the selection, renamed, deleted (the last two: the user's own, w:customStyle) | `DocxParagraphUpdateStyle` / `DocxRenameStyle` / `DocxDeleteStyle`: the definition on its undo step with the body change, journal records 41-43; the save writes it over the styles part's | Word's style menu (rules from memory) |
| Paragraph marks and properties at Enter, joins and formats, as Word | Text typed in an empty line has the mark's look; Enter gives the new mark the look of the place and, at a heading's end, the style's next one; a range from a paragraph's start leaves the last one's properties; a mark is formatted with its paragraph's text. Compared with real Word's own edits: `docs/EDIT-FIDELITY.md` |
| One undo step over several places and the parts beside the body (settings, headers, comments): ready for the commands that need it, none uses it yet | `DocxWindowedDocument.PartSteps.cs`: undone, redone, saved over and recovered from the journal as one; a part no step touched stays byte for byte | LibreOffice docundo.cxx `StartUndo` / `EndUndo`, undo.cxx `SfxListUndoAction` |
| Rich paste (Keep Source / Merge Formatting) | `DocxParagraphReplaceRangeFormatted`: the lines as a plain paste, then each run's format (as above; font, size, bold and italic of the Latin and the right-to-left letters each for itself, `DocxRunFormat.SetsApart`) and each pasted paragraph mark's style, one change / one undo step / journal record 14 | Word's paste options (run: scripts/word-merged-letters-probe.ps1; from memory: the last pasted paragraph keeps the destination's mark); VS Code postEditWidget.ts applyEditAndShowIfNeeded (an option switch = undo + the other edit) |

Tables (NOTES.md "Editing tables"; harness `--table-edit`, in `--editing`):

| Edit | Written | Source |
|---|---|---|
| Insert a table (rows x columns, 1..500 x 1..63) at a place in a paragraph, or in a cell (a table in it) | `DocxInsertTable`: `w:tbl` with the document's "Table Grid" style (added when missing), `w:bidiVisual` in a right-to-left paragraph, equal columns over the text width | element order: CT_TblPrBase / CT_Tbl (wml.xsd); bidiVisual = RL_TB: LibreOffice DomainMapperTableManager.cxx:418-423 |
| Typing, Enter, Backspace, paste, run and paragraph formatting, styles in the cells | the cell's own paragraphs, as in the body | - |
| Cells selected (both ends in different cells of one table): deleted, typed over, Enter, paste of text and of copied cells, run and paragraph formats, styles, copied as a table, find and Replace All in them alone; the host shows and makes such a selection (the Kitvei HaKodesh notebook does, by mouse and keys) | every cell between the two, whole: one empty paragraph with the first one's properties; typed text in one cell, pasted text, with a table in it too, in each (that and cells pasted over them: refused past 100,000 paragraphs). Bookmarks, permissions and the marks of tracked moves whose other end stands outside stay, in the order they stood, never an end before its start (any deletion, join or replacement). The edit says what it did to each cell's text (`DocxEditOutcome.TextChanges`), so that another view's caret and letters stay in their cells | LibreOffice swnewtable.cxx CreateSelection, eddel.cxx DeleteSel, wrtsh1.cxx Insert; NOTES.md "Selecting table cells", "Find in selected cells", harness `--cell-selection` |
| Copied cells pasted in a table, in headers and footers too (copied in the document, or a table of another program's HTML) | from the caret's cell right and down, rows added, never columns; over selected cells again and again or cut; from a later paragraph of a cell a table of its own there. Refused whole over a content control that may not be deleted (`sdtLocked`, `sdtContentLocked`), as Word | LibreOffice fecopy.cxx SwFEShell::Paste, tblcpy.cxx InsNewTable; test-data/cell-selection/libreoffice-pasted-cells.txt; NOTES.md "Selecting table cells", harness `--cell-selection` |
| Copied text on the clipboard for Word and other programs (`SelectionHtml`; in a note, a header and a footer `NoteSelection`, `HeaderFooterSelection`) | a part of one paragraph: its letters alone, which go into the line they are pasted in; more: an HTML page with a sheet of the styles used, as Word writes: headings, own styles by name, indents, line spacing, alignment, lists by level, letters of both kinds of script (font, size, bold and italic each for itself, on styles and runs), what character styles look like, links, blanks and tabs | Word pastes it as the file has it (scripts/word-paste-ours-check.ps1); test: `--cell-selection`; NOTES.md "Selecting table cells" |
| A copied table pasted into the text (copied in the document, or of another program's HTML), text before and after it too; in a header, a footer or a note as paragraphs | a table where the place is, with its style, widths, borders, shading, heights and header rows; an empty paragraph between it and a table right before it; at most 63 columns, the rest joined into the last as Word; 32 tables deep. The notebook pastes a copy of over 100,000 cells (covered ones too) as text and says so | LibreOffice DocumentContentOperationsManager.cxx CopyImplImpl; Word read the saved file (scripts/word-cell-selection-check.ps1); Word pastes our copy with everything but the table style's name (scripts/word-paste-ours-check.ps1); test-data/cell-selection/body-pastes.txt; NOTES.md "Selecting table cells" |
| New row below (Tab in the last cell) | `DocxTableEdit` InsertRowBelow: an empty row with the row's cell widths, spans and properties | LibreOffice edtwin.cxx:2798-2806, trvltbl.cxx:39-98 |
| Rows above / below, columns before / after (as many as are selected; merged cells and skipped columns kept) | `DocxTableEdit` InsertRowsAbove / Below, InsertColumnsBefore / After: cells like those beside them; new columns keep the table's width | LibreOffice swnewtable.cxx:655, 1391, 1708 |
| Delete rows / columns (all of them: the table goes) | `DocxTableEdit` DeleteRows / DeleteColumns: a merge whose first row goes starts in the next | LibreOffice swnewtable.cxx:1588, 1708 |
| Merge cells | `DocxTableEdit` MergeCells: `w:gridSpan` / `w:vMerge`, the texts in order in the first cell, rows left empty go | LibreOffice swnewtable.cxx:829-1060 |
| Split a cell into rows x columns (several cells: merged first) | `DocxSplitCell`: covered rows and existing column edges used first, then new ones | LibreOffice swnewtable.cxx:1127, 1191, 1429 |
| Delete the table | `DocxTableEdit` DeleteTable | - |

Runs are split at the range's ends and never merged; `w:rPr` children go in EG_RPrBase order (LibreOffice model.xml:13784).
Text inside links (`w:hyperlink`, HYPERLINK fields) is formatted as any other, whole or in part, the link staying one with its address and character style; in
`w:hyperlink` and simple HYPERLINK fields it is typed in, split and replaced too (NOTES.md "Text inside links"; harness `--link-edit`).
A link that holds a field's code (a table of contents' entry) is left whole: copied, and deleted with the text around it; the text beside it is formatted and copied at its place.
Not yet: big (sidecar) documents; runs inside content controls and tracked insertions. Harness `--editing` (DocxFormatEditTest).

## Find and Replace All (.docx)

| Feature | Where | Source |
|---|---|---|
| Plain text, match case, whole word, expressions (groups, `$1`, `\u \l \U \L`), preserve case: one pass, one undo step, journaled | `DocxPlainFind`, `DocxExpressionFind`, `DocxReplaceText` | VS Code textModelSearch.ts, replacePattern.ts |
| In paragraphs, links' texts, tables and block-level content controls; a locked control's matches are counted and left | `DocxTableText`, `ReplaceInTable` | - |
| A match over paragraphs' ends (`\n` in an expression), in and beside content controls, with bookmarks and comments kept; none at a cell's end or right before a table; one over a section's end or a part of a control is left and counted; one that takes a page or column break is no match | `DocxJoinedText`, `ReplaceInParagraphs`, `ReplaceInTable` | NOTES.md "What a match over paragraphs' ends meets"; harness `--replace-line-ends` |
| A match over a note's mark or a one-character field: it goes with the match, undo brings it back | `DocxTextFind.Matches` | LibreOffice findtxt.cxx `lcl_CleanStr`, ndtxt.cxx `SwTextNode::ReplaceText` |

Harness `--find-replace`.
