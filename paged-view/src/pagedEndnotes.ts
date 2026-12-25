import type { PagedBlock, PagedDocumentSource } from './pagedDocumentSource'

/** The endnotes of a document, in body order, rendered a window at a time (WordDocumentNoteHtml of kind endnote). */
export interface PagedEndnotes {
  count(): number
  render(first: number, count: number): Promise<{ label: string; html: string }[]>
}

/** An endnote's estimated weight (text length) before it is measured. */
const ENDNOTE_WEIGHT = 240

/**
 * The document with its endnotes after the last block, where Word prints them by default (w:endnotePr w:pos docEnd,
 * ECMA-376 17.11.22; LibreOffice CONTINUOUS_ENDNOTES lays them out right after the text): endnote k is block
 * bodyBlocks + k, so the paginator measures and windows them like text. The first one starts with the separator line.
 * Only once the body's index is complete (before that the body's end is not known).
 */
export function withEndnotes(source: PagedDocumentSource, endnotes: PagedEndnotes): PagedDocumentSource {
  let weights: Int32Array | null = null
  let weightsFor: Int32Array | null = null
  let weightsCount = -1
  const bodyCount = () => source.knownBlockCount()
  const noteCount = () => source.isIndexComplete() ? endnotes.count() : 0
  return {
    get stylesheet() { return source.stylesheet },
    get isRightToLeft() { return source.isRightToLeft },
    get sections() { return source.sections },
    get footnoteBodyMinimum() { return source.footnoteBodyMinimum },
    get weights() {
      const notes = noteCount()
      if (weights === null || weightsFor !== source.weights || weightsCount !== notes) {
        weights = new Int32Array(source.weights.length + notes)
        weights.set(source.weights)
        weights.fill(ENDNOTE_WEIGHT, source.weights.length)
        weightsFor = source.weights
        weightsCount = notes
      }
      return weights
    },
    knownBlockCount: () => bodyCount() + noteCount(),
    isIndexComplete: () => source.isIndexComplete(),
    // blocks past it have no final section yet: the layout stops there (without it a page could take the columns of the section before)
    settledBlockCount: source.settledBlockCount ? () => source.isIndexComplete() ? bodyCount() + noteCount() : source.settledBlockCount!() : undefined,
    scan: async blocks => { await source.scan(blocks); return bodyCount() + noteCount() },
    renderHeaderFooter: source.renderHeaderFooter?.bind(source),
    renderFootnoteSeparator: source.renderFootnoteSeparator?.bind(source),
    findBookmark: source.findBookmark?.bind(source),
    markForDisplay: source.markForDisplay ? (block, html) => block < bodyCount() ? source.markForDisplay!(block, html) : html : undefined,
    async renderBlocks(first: number, count: number): Promise<PagedBlock[]> {
      const body = bodyCount()
      const result: PagedBlock[] = []
      if (first < body) result.push(...await source.renderBlocks(first, Math.min(count, body - first)))
      const noteFirst = Math.max(0, first - body)
      const noteEnd = Math.min(noteCount(), first + count - body)
      if (noteEnd > noteFirst) {
        const notes = await endnotes.render(noteFirst, noteEnd - noteFirst)
        notes.forEach((note, i) => {
          const separator = noteFirst + i === 0 ? '<div class="paged-endnotes-separator"></div>' : ''
          result.push({ index: body + noteFirst + i, html: `${separator}<div class="paged-endnote" dir="${source.isRightToLeft ? 'rtl' : 'ltr'}">${note.html}</div>`, readsOtherBlocks: true })   // its number and which note it is: by the notes in the body
        })
      }
      return result
    },
  }
}
