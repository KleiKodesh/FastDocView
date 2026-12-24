import type { PagedDocumentSource, PagedSection } from './pagedDocumentSource'
import { MIN_BODY_TWIPS, pageGeometry, PIXELS_PER_TWIP, type PageGeometry } from './pagedGeometry'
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
  const right = geometry.bodyLeft + geometry.bodyWidth, bottom = geometry.bodyTop + geometry.bodyHeight
  const across: Record<string, [number, number]> = {
    page: [0, geometry.pageWidth], margin: [geometry.bodyLeft, right], column: [geometry.bodyLeft, right],
    leftMargin: [0, geometry.bodyLeft], rightMargin: [right, geometry.pageWidth],
  }
  across.insideMargin = isEvenPage ? across.rightMargin! : across.leftMargin!
  across.outsideMargin = isEvenPage ? across.leftMargin! : across.rightMargin!
  const down: Record<string, [number, number]> = {
    page: [0, geometry.pageHeight], margin: [geometry.bodyTop, bottom],
    topMargin: [0, geometry.bodyTop], bottomMargin: [bottom, geometry.pageHeight],
  }
  const read = (object: HTMLElement, property: string) => object.style.getPropertyValue(property).trim().split(' ')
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

const storyIds = ({ headers }: PagedSection): number[] => headers
  ? [headers.headerDefault, headers.headerFirst, headers.headerEven, headers.footerDefault, headers.footerFirst, headers.footerEven] : [0, 0, 0, 0, 0, 0]

/**
 * Header and footer stories: their HTML (fetched once per story, a story is small), their height at the page's text width,
 * and what they do to the page body. A header taller than the space above the body pushes the body down: body top =
 * max(top margin, header distance + header height), and the same at the foot (Word; LibreOffice grows the header into the
 * body likewise, hffrm.cxx:114-218 - the exact Word rule is from memory, PAGED-VIEW-DESIGN.md Q6).
 * The text of a page is measured at the body of its own kind: 'first' for a section's first page with a title page, else 'even'
 * or 'default' by its number, as LibreOffice gives every page frame the header of its own page format and so its own height
 * (SwPageFrame::PrepareHeader, hffrm.cxx:684; which format: SwFrame::CheckPageDescs, pagechg.cxx:1274, by WannaRightPage).
 * Where the two heights are the same nothing depends on the number (hasOwnHeightsByKind).
 */
export class PagedHeaderFooters {
  private readonly html = new Map<number, string>()
  private readonly heights = new Map<string, number>()
  private readonly pending = new Map<number, Promise<void>>()

  constructor(private readonly source: PagedDocumentSource, private readonly measurer: PagedMeasurer) {}

  /** Fetches and measures every story of `section` (once). */
  async prepare(section: PagedSection): Promise<void> {
    const ids = section.headers
    if (!ids || !this.source.renderHeaderFooter) return
    const wanted = storyIds(section).filter(id => id > 0)
    await Promise.all(wanted.map(id => {
      if (this.html.has(id)) return undefined
      let request = this.pending.get(id)
      if (!request) {
        // a failed fetch is not "no story": it is asked for again by the next prepare (the pass fails and is retried), so a
        // page never takes a body height that depends on whether a request happened to fail
        const asked: Promise<void> = this.source.renderHeaderFooter!(id).then(html => {
          // (one read again meanwhile is the newer: take)
          if (this.pending.get(id) === asked) this.html.set(id, html ?? '')
        }, (error: unknown) => { if (this.pending.get(id) === asked) this.pending.delete(id); throw error })
        this.pending.set(id, request = asked)
      }
      return request
    }))
  }

  /**
   * The stories as they are now, read again: `ids`, or null for every one known (a command or an undo may have changed any of them, and
   * which one a section shows). Of a section whose stories are others than `before`'s, also the ones not read yet: its pages are laid out
   * already, by the heights of the ones it had. Nothing is used until `take`.
   */
  async readAgain(ids: readonly number[] | null, before: readonly PagedSection[], sections: readonly PagedSection[]): Promise<Map<number, string>> {
    const read = new Map<number, string>()
    if (!this.source.renderHeaderFooter) return read
    const wanted = new Set<number>(ids ?? [])
    if (ids === null) sections.forEach((section, i) => {
      const now = storyIds(section), were = before[i] ? storyIds(before[i]!) : []
      const isOther = now.some((id, k) => id !== were[k]) && were.some(id => id <= 0 || this.html.has(id) || this.pending.has(id))
      for (const id of now) if (id > 0 && (isOther || this.html.has(id) || this.pending.has(id))) wanted.add(id)
    })
    await Promise.all([...wanted].map(async id => { read.set(id, await this.source.renderHeaderFooter!(id) ?? '') }))
    return read
  }

  /** From here on the stories are the ones read (`readAgain`; `isAll`: no other is known any more). The ones changed are measured again. */
  take(read: ReadonlyMap<number, string>, isAll: boolean): void {
    if (isAll) for (const id of new Set([...this.html.keys(), ...this.pending.keys()])) if (!read.has(id)) this.forget(id)
    for (const [id, html] of read) {
      if (this.html.get(id) === html) continue
      this.forget(id)
      this.html.set(id, html)
      this.pending.set(id, Promise.resolve())
    }
  }

  private forget(id: number): void {
    this.html.delete(id)
    this.pending.delete(id)
    for (const key of [...this.heights.keys()]) if (key.startsWith(`${id}:`)) this.heights.delete(key)
  }

  /** The bodies the section's stories leave its first, even and other pages, as one key: where it is the same, no page is laid out again. */
  bodiesKey(section: PagedSection): string {
    return [this.bodyGeometry(section, true, false), this.bodyGeometry(section, true, true), this.bodyGeometry(section, false, true), this.bodyGeometry(section, false, false)]
      .map(({ bodyTop, bodyHeight }) => `${Math.round(bodyTop * 100)}/${Math.round(bodyHeight * 100)}`).join()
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
      const html = this.html.get(id)
      if (html === undefined) return 0                           // not fetched yet (prepare): its height is not known to be none
      height = html ? this.measurer.storyHeight(html, width, pageHeight) : 0
      this.heights.set(key, height)
    }
    return height
  }

  /**
   * The page geometry with the body moved by the header and footer of a page that is (or is not) the section's first, on an even
   * page or an odd one: the measuring geometry, shared by every page it applies to.
   */
  bodyGeometry(section: PagedSection, isSectionFirst: boolean, isEvenPage: boolean): PageGeometry {
    const base = pageGeometry(section)
    if (!section.headers) return base
    const width = base.bodyWidth
    const ids = this.stories(section, isSectionFirst && section.hasTitlePage ? 'first' : isEvenPage ? 'even' : 'default')
    const header = this.height(ids.header, width, base.pageHeight), footer = this.height(ids.footer, width, base.pageHeight)
    const headerDistance = (section.headerDistanceTwips >= 0 ? section.headerDistanceTwips : DEFAULT_HEADER_DISTANCE_TWIPS) * PIXELS_PER_TWIP
    const footerDistance = (section.footerDistanceTwips >= 0 ? section.footerDistanceTwips : DEFAULT_HEADER_DISTANCE_TWIPS) * PIXELS_PER_TWIP
    const bottomMargin = base.pageHeight - base.bodyTop - base.bodyHeight
    const top = header > 0 ? Math.max(base.bodyTop, headerDistance + header) : base.bodyTop
    const bottom = footer > 0 ? Math.max(bottomMargin, footerDistance + footer) : bottomMargin
    const bodyHeight = Math.max(MIN_BODY_TWIPS * PIXELS_PER_TWIP, base.pageHeight - top - bottom)
    if (top === base.bodyTop && bodyHeight === base.bodyHeight) return base
    return { ...base, key: `${base.key}|${Math.round(top * 100)}/${Math.round(bodyHeight * 100)}`, bodyTop: top, bodyHeight }
  }

  /**
   * The body of the section's even pages is not its odd pages': where its pages break then depends on their numbers. (False until the
   * section's stories are known, prepare.)
   */
  hasOwnHeightsByKind(section: PagedSection): boolean {
    return section.hasEvenAndOddHeaders === true && !!section.headers
      && this.bodyGeometry(section, false, true).key !== this.bodyGeometry(section, false, false).key
  }

  /**
   * Whether a page of `section` laid out at `geometry` takes the even stories: by the number it was laid out for where the heights
   * differ (its text would lie under the other header until it is laid out again), else by `number`.
   */
  isEvenPage(section: PagedSection, number: number, geometry: PageGeometry): boolean {
    if (this.hasOwnHeightsByKind(section)) {
      if (geometry.key === this.bodyGeometry(section, false, true).key) return true
      if (geometry.key === this.bodyGeometry(section, false, false).key) return false
    }
    return number % 2 === 0
  }

  /** Where a page's header and footer sit (CSS px from the paper's top / bottom edge). */
  placement(section: PagedSection): { headerTop: number; footerBottom: number } {
    return {
      headerTop: (section.headerDistanceTwips >= 0 ? section.headerDistanceTwips : DEFAULT_HEADER_DISTANCE_TWIPS) * PIXELS_PER_TWIP,
      footerBottom: (section.footerDistanceTwips >= 0 ? section.footerDistanceTwips : DEFAULT_HEADER_DISTANCE_TWIPS) * PIXELS_PER_TWIP,
    }
  }
}
