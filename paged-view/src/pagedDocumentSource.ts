// What the paged view needs from a document - the same windowed block API the flow view uses, plus the page facts of
// docs/paged-view/PAGINATION-CONTRACT.md. Everything here is index data (counts, positions, per-block weights) or a
// window of rendered blocks; nothing reads or holds the whole document.

/** How a section starts (FastDocView.WordDocumentSectionStart). `Unknown` = the format does not record it: a new page. */
export type PagedSectionStart = 'Unknown' | 'NextPage' | 'Continuous' | 'EvenPage' | 'OddPage' | 'NextColumn'

/** One section's page setup (FastDocView.WordDocumentSection), in twips; -1 = not known. */
export interface PagedSection {
  firstBlockIndex: number
  textWidthTwips: number
  columnLeftTwips: number
  topMarginTwips: number
  bottomMarginTwips: number
  pageWidthTwips: number
  pageHeightTwips: number
  columnCount: number
  columnSpacingTwips: number
  hasColumnSeparator: boolean
  /** The columns are the page style's own (.odt): their line runs down the whole page body. */
  areColumnsOfPage?: boolean
  start: PagedSectionStart
  isRightToLeft: boolean
  hasTitlePage: boolean
  isColumnBalanceOff: boolean
  headerDistanceTwips: number
  footerDistanceTwips: number
  pageNumberStart: number
  /** ST_NumberFormat name of the section's page numbers (decimal when absent). */
  pageNumberFormat?: string | null
  /** Header / footer story ids (0 = none), linked-to-previous resolved (PAGINATION-CONTRACT.md §4). */
  headers?: PagedHeaderFooterIds
  /** Even pages use their own header / footer (a document setting, repeated on every section). */
  hasEvenAndOddHeaders?: boolean
  /**
   * Mirrored margins (.docx settings w:mirrorMargins, a document setting repeated on every section): on even pages the left
   * and right margins change places (LibreOffice PageStyleLayout_MIRRORED, writerfilter PropertyMap.cxx:1919-1921, 1558-1571).
   */
  hasMirrorMargins?: boolean
  /**
   * Two paragraphs are the larger of the first's space after and the second's space before apart, not their sum (a document
   * setting repeated on every section: Word does so unless the .docx has w:doNotUseHTMLParagraphAutoSpacing - word-pdf.yml
   * paragraphInfo of test-data/paged-spacing; LibreOffice PARA_SPACE_MAX, flowfrm.cxx:1652-1670).
   */
  usesLargerParagraphSpacing?: boolean
  /**
   * The Word version the document is laid out for (a document setting repeated on every section: 11, 12, 14, 15). The layout asks
   * nothing of it: LibreOffice lays tables out alike in every mode (pagedFlow.ts markRowKeeps, tablesApartFromTitles).
   */
  wordCompatibilityMode?: number | null
  /**
   * The mark of a paragraph that ends with a page break has a line of its own after it (a document setting repeated on every section:
   * .doc, .rtf without \spltpgpar, and .docx with w:splitPgBreakAndParaMark). Absent: what follows starts at the page's top, as Word has it.
   */
  hasMarkLineAfterPageBreak?: boolean
  /** Where the text sits between the margins (.docx w:vAlign): 'Top' (absent), 'Center', 'Bottom', 'Justified' (drawn at the top). */
  verticalAlignment?: string
  /**
   * The page border (.docx w:pgBorders): each side's line style (ST_Border), width in eighths of a point, colour (RRGGBB, null =
   * auto) and distance in points, from the page edge or from the text; null / absent = none.
   */
  pageBorders?: {
    top?: PagedBorderSide | null; left?: PagedBorderSide | null; bottom?: PagedBorderSide | null; right?: PagedBorderSide | null
    isFromPageEdge: boolean
    /** w:display: 'AllPages' (absent), 'FirstPage', 'NotFirstPage' - which of the section's pages show it. */
    display?: string
  } | null
  /**
   * Footnotes numbered again on every page (w:numRestart="eachPage", .doc sprmSRncFtn 2): their number format and first
   * number; absent or null = the numbers the library drew (continuous or per section).
   */
  pageFootnotes?: { format: string; start: number } | null
}

export interface PagedHeaderFooterIds {
  headerDefault: number
  headerFirst: number
  headerEven: number
  footerDefault: number
  footerFirst: number
  footerEven: number
}

/** A footnote or endnote body a block references (WordDocumentNoteHtml): rendered with the block, in reference order. */
export interface PagedNote {
  kind: 'footnote' | 'endnote'
  number: number
  label: string
  html: string
}

/** One rendered block, as RenderBlocksForDisplay returns it, with the notes it references. */
export interface PagedBlock {
  index: number
  html: string
  notes?: PagedNote[]
  /** The list its label is counted in, and the levels (a bit each) whose numbers the label shows; absent: no number. */
  list?: number | null
  levels?: number
  /** A field in it read other blocks: another one's number or text, the headings, the block a page reference points at. */
  readsOtherBlocks?: boolean
  /** A counted field (SEQ, AUTONUM, LISTNUM) in it. */
  showsCounter?: boolean
}

/**
 * What an edit, an undo or a redo changed outside the blocks it changed (FastDocView.Docx.DocxBlocksChange, block numbers as after it): named, never
 * listed block by block. `{}`: nothing. A cached block it reaches (pagedBlockCache.ts isReached) is read again, every other one is kept and moved.
 */
export interface PagedEditReach {
  /** Items of a list (null: of any) in [first, end) whose label shows one of `levels` (a bit each). */
  renumbered?: readonly { list: number | null; levels: number; first: number; end: number }[] | null
  /** The notes of blocks from this one on have another number. */
  notesFrom?: number | null
  /** The counted fields (SEQ, AUTONUM, LISTNUM) of blocks in [first, end) may show another number. */
  counted?: { first: number; end: number } | null
  /** Blocks from this one on read otherwise (a field open over the range's end). */
  renumbersFrom?: number | null
  /** What a field elsewhere may read of the changed blocks is another now (a number, a heading, a bookmark's block). */
  isReadElsewhere?: boolean
  /** Blocks beside the range that draw otherwise too, [first, last, ...]: a host that tells an edit by the exact blocks it made has the rest of the file's
   * wider range (DocxBlocksChange.First to NewLast) here. */
  beside?: readonly number[]
}

/**
 * The document behind a paged view. The host implements it over its transport (the app's service, the dev server).
 * Every call is windowed: `renderBlocks` asks for a short run of blocks, never the document.
 */
export interface PagedDocumentSource {
  /** Blocks known so far (grows while an on-demand index builds). */
  knownBlockCount(): number
  isIndexComplete(): boolean
  /**
   * While the index builds, blocks [0, settledBlockCount()) have their final section (.docx reads a section's page setup at its
   * end); the layout lays out no block past it until the index is complete, so no page takes a provisional page setup.
   * Absent: every known block's section is final.
   */
  settledBlockCount?(): number
  /** Extends an on-demand index (no rendering); resolves to the new known count. */
  scan(blocks: number): Promise<number>
  /** CSS the block HTML relies on (scoped to .word-document). */
  stylesheet: string
  isRightToLeft: boolean
  sections: PagedSection[]
  /**
   * Estimated text length per block (index data: the scrollbar's weights). Blocks past its length weigh `weightPast`, or the average. Read whole when it is
   * another array only (the index read again); the edits the view is told of after that move its own weights with the blocks, and the changed ones are weighed as they are read (PagedLayout.blocksEdited).
   */
  weights: Int32Array
  /** What each block past the weights' length weighs (the endnotes after the text). */
  weightPast?: number
  /** How many blocks `weights` is about once the index is complete (the text's, not the endnotes after it); absent: all of them. */
  weighedBlockCount?(): number
  /**
   * The least share of the page body the text keeps when footnotes grow (LibreOffice ftnfrm.cxx:2721-2724): 0.05 for .docx
   * (TAB_OVER_SPACING, set by the .docx import only), 0.2 for the other formats. Default 0.2.
   */
  footnoteBodyMinimum?: number
  /** Rendered blocks [first, first + count) - at most a few hundred per call. */
  renderBlocks(first: number, count: number): Promise<PagedBlock[]>
  /**
   * Marks a block's HTML for display (search matches): applied when a page is drawn, never when it is measured, so a mark never
   * moves a page start (marks only wrap text). Absent = the HTML as it is.
   */
  markForDisplay?(block: number, html: string): string
  /** A header / footer story's HTML (ids from PagedSection.headers); null when the format has none. */
  renderHeaderFooter?(id: number): Promise<string | null>
  /**
   * The document's own footnote separator story's HTML; null when it has none (the default height then). Word draws that story
   * above a page's notes, so its paragraph sets the room it takes (.doc header story 0: hon-yosef.doc's is 28.25 pt).
   */
  renderFootnoteSeparator?(): Promise<string | null>
  /** The block a bookmark marks (PAGEREF); null when not found. */
  findBookmark?(name: string): Promise<number | null>
}

/** One side of a page border (PagedSection.pageBorders). */
export interface PagedBorderSide { style: string; widthEighths: number; color?: string | null; spacePoints: number }
