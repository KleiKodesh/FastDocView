import type { PagedSection } from './pagedDocumentSource'

/** CSS pixels per twip at 96 dpi (1 in = 1440 twips = 96 px). */
export const PIXELS_PER_TWIP = 96 / 1440

// Word's defaults where a format gives nothing: Letter, 1 in margins (WordDocumentPageSetup), 0.5 in between columns
// (ECMA-376 17.6.4 cols w:space default 720).
const LETTER_WIDTH_TWIPS = 12240
const LETTER_HEIGHT_TWIPS = 15840
const DEFAULT_MARGIN_TWIPS = 1440
/** The least height of a page's body, 1 mm: what LibreOffice leaves between the margins (PageMarginControl.hxx MINBODY). A page holds a line all the same. */
export const MIN_BODY_TWIPS = 57
const DEFAULT_COLUMN_SPACING_TWIPS = 720

/** A page's size and text area in CSS pixels. */
export interface PageGeometry {
  /** Identity: two sections with the same key lay out pages the same way. */
  key: string
  pageWidth: number
  pageHeight: number
  bodyLeft: number
  bodyTop: number
  bodyWidth: number
  bodyHeight: number
}

/** The text columns of a section, in CSS pixels; count 1 = none. */
export interface SectionColumns {
  count: number
  gap: number
  hasSeparator: boolean
  /** The page style's own columns: the line runs down the whole page body. */
  areOfPage: boolean
  isBalanced: boolean
  isRightToLeft: boolean
}

const px = (twips: number) => Math.round(twips * PIXELS_PER_TWIP * 100) / 100

export function pageGeometry(section: PagedSection): PageGeometry {
  const pageWidthTwips = section.pageWidthTwips > 0 ? section.pageWidthTwips : LETTER_WIDTH_TWIPS
  const pageHeightTwips = section.pageHeightTwips > 0 ? section.pageHeightTwips : LETTER_HEIGHT_TWIPS
  const top = section.topMarginTwips >= 0 ? section.topMarginTwips : DEFAULT_MARGIN_TWIPS
  const bottom = section.bottomMarginTwips >= 0 ? section.bottomMarginTwips : DEFAULT_MARGIN_TWIPS
  const textWidth = section.textWidthTwips > 0 ? section.textWidthTwips : pageWidthTwips - 2 * DEFAULT_MARGIN_TWIPS
  const left = section.columnLeftTwips >= 0 ? section.columnLeftTwips : Math.max(0, (pageWidthTwips - textWidth) / 2)
  const bodyHeightTwips = Math.max(MIN_BODY_TWIPS, pageHeightTwips - top - bottom)
  const geometry = {
    pageWidth: px(pageWidthTwips), pageHeight: px(pageHeightTwips),
    bodyLeft: px(left), bodyTop: px(top), bodyWidth: px(textWidth), bodyHeight: px(bodyHeightTwips),
  }
  return { key: `${geometry.pageWidth}x${geometry.pageHeight}:${geometry.bodyLeft},${geometry.bodyTop},${geometry.bodyWidth}x${geometry.bodyHeight}`, ...geometry }
}

/**
 * A section's columns. Balanced at the section's end as in LibreOffice (dmapper PropertyMap.cxx:901-904), unless the document says otherwise
 * (isColumnBalanceOff: w:noColumnBalance, a section before one that starts a new page) or it is the document's last section.
 */
export function sectionColumns(section: PagedSection, isLastSection = false): SectionColumns {
  return {
    count: Math.max(1, section.columnCount),
    gap: px(section.columnSpacingTwips >= 0 ? section.columnSpacingTwips : DEFAULT_COLUMN_SPACING_TWIPS),
    hasSeparator: section.hasColumnSeparator,
    areOfPage: section.areColumnsOfPage ?? false,
    isBalanced: !section.isColumnBalanceOff && !isLastSection,
    isRightToLeft: section.isRightToLeft,
  }
}

/** True when the section starts a new page (anything but continuous; an unknown start is Word's default, a new page). */
export function startsNewPage(section: PagedSection): boolean {
  return section.start !== 'Continuous' && section.start !== 'NextColumn'
}

/** The section holding `block` (sections are in block order). */
export function sectionIndexAt(sections: PagedSection[], block: number): number {
  let low = 0, high = sections.length - 1, found = 0
  while (low <= high) {
    const middle = (low + high) >> 1
    if (sections[middle]!.firstBlockIndex <= block) { found = middle; low = middle + 1 } else high = middle - 1
  }
  return found
}

/** The default section of a document without page setup. */
export const DEFAULT_SECTION: PagedSection = {
  firstBlockIndex: 0, textWidthTwips: LETTER_WIDTH_TWIPS - 2 * DEFAULT_MARGIN_TWIPS, columnLeftTwips: DEFAULT_MARGIN_TWIPS,
  topMarginTwips: DEFAULT_MARGIN_TWIPS, bottomMarginTwips: DEFAULT_MARGIN_TWIPS, pageWidthTwips: LETTER_WIDTH_TWIPS,
  pageHeightTwips: LETTER_HEIGHT_TWIPS, columnCount: 1, columnSpacingTwips: -1, hasColumnSeparator: false, start: 'NextPage',
  isRightToLeft: false, hasTitlePage: false, isColumnBalanceOff: false, headerDistanceTwips: -1, footerDistanceTwips: -1,
  pageNumberStart: -1,
}
