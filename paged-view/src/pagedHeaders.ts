import type { PagedDocumentSource, PagedSection } from './pagedDocumentSource'
import { pageGeometry, PIXELS_PER_TWIP, type PageGeometry } from './pagedGeometry'
import type { PagedMeasurer } from './pagedMeasurer'

/** Which header / footer a page uses (ECMA-376 17.10.5 headerReference, 17.10.6 titlePg, 17.15.1.35 evenAndOddHeaders). */
export type PageKind = 'first' | 'even' | 'default'

/** Word's default header / footer distance from the paper edge (0.5 in) where the format gives none. */
const DEFAULT_HEADER_DISTANCE_TWIPS = 720

/**
 * Header and footer stories: their HTML (fetched once per story, a story is small), their height at the page's text width,
 * and what they do to the page body. A header taller than the space above the body pushes the body down: body top =
 * max(top margin, header distance + header height), and the same at the foot (Word; LibreOffice grows the header into the
 * body likewise, hffrm.cxx:114-218 - the exact Word rule is from memory, PAGED-VIEW-DESIGN.md Q6).
 * The text of a page is measured at the body of its kind before it is laid out: 'first' for a section's first page with a
 * title page, otherwise the taller of the default and even headers (a page's parity is known only once the pages before it
 * are), so every non-first page of a section lays out alike.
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
    const wanted = [ids.headerDefault, ids.headerFirst, ids.headerEven, ids.footerDefault, ids.footerFirst, ids.footerEven].filter(id => id > 0)
    await Promise.all(wanted.map(id => {
      if (this.html.has(id)) return undefined
      let request = this.pending.get(id)
      if (!request) {
        // a failed fetch is not "no story": it is asked for again by the next prepare (the pass fails and is retried), so a
        // page never takes a body height that depends on whether a request happened to fail
        request = this.source.renderHeaderFooter!(id).then(html => { this.html.set(id, html ?? '') }, (error: unknown) => { this.pending.delete(id); throw error })
        this.pending.set(id, request)
      }
      return request
    }))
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

  /** A story's height at `width` (CSS px), measured once. */
  height(id: number, width: number): number {
    if (id <= 0) return 0
    const key = `${id}:${width}`
    let height = this.heights.get(key)
    if (height === undefined) {
      const html = this.storyHtml(id)
      height = html ? this.measurer.noteHeight(html, width) : 0
      this.heights.set(key, height)
    }
    return height
  }

  /**
   * The page geometry with the body moved by the header and footer of a page that is (or is not) the section's first:
   * the measuring geometry, shared by every page it applies to.
   */
  bodyGeometry(section: PagedSection, isSectionFirst: boolean): PageGeometry {
    const base = pageGeometry(section)
    if (!section.headers) return base
    const width = base.bodyWidth
    const kinds: PageKind[] = isSectionFirst && section.hasTitlePage ? ['first'] : section.hasEvenAndOddHeaders ? ['default', 'even'] : ['default']
    let header = 0, footer = 0
    for (const kind of kinds) {
      const ids = this.stories(section, kind)
      header = Math.max(header, this.height(ids.header, width))
      footer = Math.max(footer, this.height(ids.footer, width))
    }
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
