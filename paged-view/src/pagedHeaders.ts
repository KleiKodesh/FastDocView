import { moveAcross } from './pagedFloats'
import type { PagedDocumentSource, PagedSection } from './pagedDocumentSource'
import { pageGeometry, PIXELS_PER_TWIP, type PageGeometry } from './pagedGeometry'
import type { PagedMeasurer } from './pagedMeasurer'

/** Which header / footer a page uses (ECMA-376 17.10.5 headerReference, 17.10.6 titlePg, 17.15.1.35 evenAndOddHeaders). */
export type PageKind = 'first' | 'even' | 'default'

/** Word's default header / footer distance from the paper edge (0.5 in) where the format gives none. */
const DEFAULT_HEADER_DISTANCE_TWIPS = 720

/**
 * Puts the objects a header's / footer's text runs through (--text-through: a page background, a watermark) at their place on
 * the page, inside the story box, whose top is `storyTop` and whose sides are the body's. The areas are DrawingML's
 * (ECMA-376 20.4.3.4 ST_RelFromH, 20.4.3.5 ST_RelFromV); "margin" is the page's body, as a tall header moved it. An object
 * placed from its paragraph, line or character (and from the column, inside a table cell) stays at its anchor.
 */
export function placeStoryObjects(story: HTMLElement, geometry: PageGeometry, storyTop: number, isEvenPage: boolean): void {
  const selector = '[style*="--text-through:"]'
  const right = geometry.bodyLeft + geometry.bodyWidth, across = areasAcross(geometry, isEvenPage), down = areasDown(geometry)
  for (const object of story.querySelectorAll<HTMLElement>(selector)) {
    if (object.parentElement!.closest(selector)) continue                            // inside another object: placed with it
    const style = object.style
    let shiftX = '0', shiftY = '0'
    const [originX = '', valueX = ''] = read(object, '--story-left')
    const areaX = originX === 'column' && object.closest('td, th') ? undefined : across[originX]
    if (areaX) {
      const isEnd = valueX === 'right' || valueX === (isEvenPage ? 'inside' : 'outside')
      style.marginLeft = style.marginRight = '0'
      style.right = isEnd ? `${right - areaX[1]}px` : 'auto'
      style.left = isEnd ? 'auto' : `${(valueX === 'center' ? (areaX[0] + areaX[1]) / 2 : areaX[0] + (parseFloat(valueX) || 0) * 4 / 3) - geometry.bodyLeft}px`
      if (valueX === 'center') shiftX = '-50%'
    }
    const [originY = '', valueY = ''] = read(object, '--story-top')
    const areaY = down[originY]
    if (areaY) {
      const isCenter = valueY === 'center', isEnd = valueY === 'bottom' || valueY === 'outside'
      style.marginTop = style.marginBottom = '0'
      style.top = `${(isCenter ? (areaY[0] + areaY[1]) / 2 : isEnd ? areaY[1] : areaY[0] + (parseFloat(valueY) || 0) * 4 / 3) - storyTop}px`
      if (isCenter) shiftY = '-50%'
      else if (isEnd) shiftY = '-100%'
    }
    if (shiftX !== '0' || shiftY !== '0') style.translate = `${shiftX} ${shiftY}`
  }
}

/** An object's --story-left or --story-top: the area, then its alignment there or its points from the area's start. */
export const read = (object: HTMLElement, property: string) => object.style.getPropertyValue(property).trim().split(' ')

/** The page's areas an object is placed down from, by Word's names: from and to, of the paper. */
export function areasDown(geometry: PageGeometry): Record<string, [number, number]> {
  const bottom = geometry.bodyTop + geometry.bodyHeight
  return { page: [0, geometry.pageHeight], margin: [geometry.bodyTop, bottom], topMargin: [0, geometry.bodyTop], bottomMargin: [bottom, geometry.pageHeight] }
}

/** The page's areas an object is placed across from, by Word's names: from and to, of the paper. */
export function areasAcross(geometry: PageGeometry, isEvenPage: boolean): Record<string, [number, number]> {
  const right = geometry.bodyLeft + geometry.bodyWidth, left: [number, number] = [0, geometry.bodyLeft], rest: [number, number] = [right, geometry.pageWidth]
  return {
    page: [0, geometry.pageWidth], margin: [geometry.bodyLeft, right], column: [geometry.bodyLeft, right],
    leftMargin: left, rightMargin: rest, insideMargin: isEvenPage ? rest : left, outsideMargin: isEvenPage ? left : rest,
  }
}

/**
 * The objects in a line of their own that are placed across from the page or its margin (WordPictureHtml.AppendPlacement --story-left), at that place: the flow has them from the column of
 * their text, so in a page's second newspaper column they stood off the paper. LibreOffice takes the page's areas there too (anchoredobjectposition.cxx `GetHoriAlignmentValues`,
 * text::RelOrientation::PAGE_PRINT_AREA). Sideways alone: no line and no page end moves, so the measurer needs none of it. Not in a table's cell, whose place is the cell's.
 */
export function placeAcross(page: HTMLElement, body: HTMLElement, geometry: PageGeometry, isEvenPage: boolean): void {
  let areas: Record<string, [number, number]> | null = null
  for (const object of body.querySelectorAll<HTMLElement>('[style*="--story-left:"]:not([style*="--text-through:"])')) {
    if (object.closest('td, th')) continue
    areas ??= areasAcross(geometry, isEvenPage)
    const [origin = '', value = ''] = read(object, '--story-left'), area = areas[origin], shown = object.getClientRects()[0], paper = page.getBoundingClientRect()
    if (!area || !shown || !(paper.width > 0)) continue
    // (one that stands on the page after it: the flow's next column, further off than this page is wide)
    if (shown.left > paper.right + paper.width / 2) continue
    const perPixel = paper.width / geometry.pageWidth, width = shown.width / perPixel, isEnd = value === 'right' || value === (isEvenPage ? 'inside' : 'outside')
    const left = value === 'center' ? (area[0] + area[1] - width) / 2 : isEnd ? area[1] - width : area[0] + (parseFloat(value) || 0) * 4 / 3
    const by = left - (shown.left - paper.left) / perPixel
    if (Math.abs(by) > 0.5) moveAcross(object, by)
  }
}

const storyIds = ({ headers }: PagedSection): number[] => headers
  ? [headers.headerDefault, headers.headerFirst, headers.headerEven, headers.footerDefault, headers.footerFirst, headers.footerEven].filter(id => id > 0) : []

/**
 * Header and footer stories: their HTML (fetched once per story, a story is small), their height at the page's text width,
 * and what they do to the page body. A header taller than the space above the body pushes the body down: body top =
 * max(top margin, header distance + header height), and the same at the foot (Word; LibreOffice grows the header into the
 * body likewise, hffrm.cxx:114-218 - the exact Word rule is from memory, PAGED-VIEW-DESIGN.md Q6).
 * The text of a page is measured at the body its own header and footer leave, by its kind: first, even or default. As LibreOffice, whose page frame takes the
 * header of its own format and that header's height (hffrm.cxx SwPageFrame::PrepareHeader / PrepareFooter, SwHeadFootFrame::FormatSize). A page that
 * comes to the other side is laid out again (PagedLayout.isRightBody), as pagechg.cxx SwFrame::CheckPageDescs gives it the other format.
 */
export class PagedHeaderFooters {
  private readonly html = new Map<number, string>()
  private readonly heights = new Map<string, number>()
  private readonly pending = new Map<number, Promise<void>>()
  /** Counts the changes that may give a page another body: a story read, one of another height, sections that show others (PagedStripBuilder.firstWrongBody). */
  version = 0

  constructor(private readonly source: PagedDocumentSource, private readonly measurer: PagedMeasurer) {}

  /** Fetches and measures every story of `section` (once). */
  async prepare(section: PagedSection): Promise<void> {
    if (!section.headers || !this.source.renderHeaderFooter) return
    await Promise.all(storyIds(section).map(id => {
      if (this.html.has(id)) return undefined
      let request = this.pending.get(id)
      if (!request) {
        // a failed fetch is not "no story": it is asked for again by the next prepare (the pass fails and is retried), so a
        // page never takes a body height that depends on whether a request happened to fail
        request = this.source.renderHeaderFooter!(id).then(html => { if (!this.html.has(id)) { this.html.set(id, html ?? ''); this.version++ } }, (error: unknown) => { this.pending.delete(id); throw error })
        this.pending.set(id, request)
      }
      return request
    }))
  }

  /** The last time each story was asked for again: an answer to an earlier one is not taken. */
  private readonly asked = new Map<number, number>()
  private turns = 0
  /** Stories are being read again: the sections may show others already, so no page is judged by the ones known. */
  isReading = false

  /**
   * The stories `ids` as they are now, or with null all that `sections` show. `isSetup`: the sections may show others than before (a command, an undo): of `ids` those shown are read, and those shown that
   * were not read yet. `take` puts them in use, all at once.
   */
  async readAgain(ids: readonly number[] | null, sections: readonly PagedSection[], isSetup: boolean): Promise<() => void> {
    const shown = isSetup || ids === null ? new Set(sections.flatMap(storyIds)) : null, changed = ids === null ? null : new Set(ids)
    const wanted = shown ? [...shown].filter(id => !changed || changed.has(id) || !this.html.has(id)) : [...changed!], turn = ++this.turns
    for (const id of wanted) this.asked.set(id, turn)
    this.isReading = true
    const read = await Promise.all(wanted.map(async id => [id, await this.source.renderHeaderFooter?.(id) ?? ''] as const))
      .finally(() => { if (this.turns === turn) this.isReading = false })
    return () => {
      if (shown) {
        this.version++
        for (const id of [...this.html.keys()]) if (!shown.has(id) && changed?.has(id) !== false) this.forget(id)       // read when a section shows it
      }
      for (const [id, html] of read) if (this.asked.get(id) === turn) this.replace(id, html)
    }
  }

  /** A story's new text; pages may have another body only where its height is another one (hffrm.cxx SwHeadFootFrame::FormatSize: only then GrowFrame / ShrinkFrame). */
  private replace(id: number, html: string): void {
    if (this.html.get(id) === html) return
    const isNew = !this.html.has(id), before = [...this.heights].filter(([key]) => key.startsWith(`${id}:`))
    this.forget(id)
    this.html.set(id, html)
    if (isNew || before.some(([key, height]) => { const [, width, pageHeight] = key.split(':').map(Number); return this.height(id, width!, pageHeight!) !== height })) this.version++
  }

  private forget(id: number): void {
    this.html.delete(id)
    this.pending.delete(id)
    for (const key of [...this.heights.keys()]) if (key.startsWith(`${id}:`)) this.heights.delete(key)
  }

  /** The story HTML (after prepare), '' when none. */
  storyHtml(id: number): string { return id > 0 ? this.html.get(id) ?? '' : '' }

  /** The header and footer of a page of `kind` in `section`. */
  stories(section: PagedSection, kind: PageKind): { header: number; footer: number } {
    const ids = section.headers
    if (!ids) return { header: 0, footer: 0 }
    if (kind === 'first' && section.hasTitlePage) return { header: ids.headerFirst, footer: ids.footerFirst }
    if (kind === 'even' && section.hasEvenAndOddHeaders) return { header: ids.headerEven, footer: ids.footerEven }
    return { header: ids.headerDefault, footer: ids.footerDefault }
  }

  /** A story's height at `width` on paper `pageHeight` high (CSS px), measured once. */
  height(id: number, width: number, pageHeight: number): number {
    if (id <= 0) return 0
    const key = `${id}:${width}:${pageHeight}`
    let height = this.heights.get(key)
    if (height === undefined) {
      if (!this.html.has(id)) return 0                                              // not read yet: no height to keep
      const html = this.storyHtml(id)
      height = html ? this.measurer.storyHeight(html, width, pageHeight) : 0
      this.heights.set(key, height)
    }
    return height
  }

  /** Every story of the section was read (prepare): its pages' bodies are known. */
  isReady(section: PagedSection): boolean {
    return !this.source.renderHeaderFooter || storyIds(section).every(id => this.html.has(id))
  }

  /** A page laid out with `geometry` has a body the section's headers and footers leave a page of its kind, on whichever side it is. */
  isKnownBody(section: PagedSection, isSectionFirst: boolean, geometry: PageGeometry): boolean {
    return !this.isReady(section) || [false, true].some(isEven => this.bodyGeometry(section, isSectionFirst, isEven).key === geometry.key)
  }

  /** The section's odd and even pages have bodies of different heights: a page's number decides how much text it holds. */
  hasOwnHeightsByKind(section: PagedSection): boolean {
    return section.hasEvenAndOddHeaders === true && this.bodyGeometry(section, false, false).key !== this.bodyGeometry(section, false, true).key
  }

  /**
   * Whether page `number` (not its section's first with a title page) shows the even header. Where the two leave different bodies, the one it was laid out for (`geometry`): an estimated number, or one
   * an edit just changed, puts no header over the text; the page is laid out again on its other side.
   */
  isEvenPage(section: PagedSection, number: number, geometry: PageGeometry): boolean {
    if (section.hasEvenAndOddHeaders) {
      const odd = this.bodyGeometry(section, false, false).key, even = this.bodyGeometry(section, false, true).key
      if (odd !== even && (geometry.key === odd || geometry.key === even)) return geometry.key === even
    }
    return number % 2 === 0
  }

  /** The page geometry with the body moved by the header and footer of the page: the section's first or not, on an even number or not. */
  bodyGeometry(section: PagedSection, isSectionFirst: boolean, isEven: boolean): PageGeometry {
    const base = pageGeometry(section)
    if (!section.headers) return base
    const ids = this.stories(section, isSectionFirst && section.hasTitlePage ? 'first' : isEven ? 'even' : 'default')
    const header = this.height(ids.header, base.bodyWidth, base.pageHeight), footer = this.height(ids.footer, base.bodyWidth, base.pageHeight)
    const headerDistance = (section.headerDistanceTwips >= 0 ? section.headerDistanceTwips : DEFAULT_HEADER_DISTANCE_TWIPS) * PIXELS_PER_TWIP
    const footerDistance = (section.footerDistanceTwips >= 0 ? section.footerDistanceTwips : DEFAULT_HEADER_DISTANCE_TWIPS) * PIXELS_PER_TWIP
    const bottomMargin = base.pageHeight - base.bodyTop - base.bodyHeight
    const top = header > 0 ? Math.max(base.bodyTop, headerDistance + header) : base.bodyTop
    const bottom = footer > 0 ? Math.max(bottomMargin, footerDistance + footer) : bottomMargin
    const bodyHeight = Math.max(48, base.pageHeight - top - bottom)
    if (top === base.bodyTop && bodyHeight === base.bodyHeight) return base
    return { ...base, key: `${base.key}|${Math.round(top * 100)}/${Math.round(bodyHeight * 100)}`, bodyTop: top, bodyHeight }
  }

  /** Where a page's header and footer sit (CSS px from the paper's top / bottom edge). */
  placement(section: PagedSection): { headerTop: number; footerBottom: number } {
    return {
      headerTop: (section.headerDistanceTwips >= 0 ? section.headerDistanceTwips : DEFAULT_HEADER_DISTANCE_TWIPS) * PIXELS_PER_TWIP,
      footerBottom: (section.footerDistanceTwips >= 0 ? section.footerDistanceTwips : DEFAULT_HEADER_DISTANCE_TWIPS) * PIXELS_PER_TWIP,
    }
  }
}
