import type { PagedBlock, PagedDocumentSource, PagedSection, PagedEndnotes } from '../src'

interface DocumentSummary { id: string; blockCount: number; isRightToLeft: boolean; stylesheet: string; knownBlockCount: number; isIndexComplete: boolean; settledBlockCount: number }

/**
 * The library marks what has a place in the text but no length there, for an edited page (DocxBlockHtmlRenderer.cs PlaceAttribute). The app takes the
 * marks out of what it shows unedited (fastDocViewPlaceMarks.ts, the same pattern), so the demo and the checks that run in it draw what the app draws.
 */
const PLACE_MARK = /<\/?fdv-place>| data-place(?=>)/g
// (?marks: kept, as an edited page has them, for playwright/placeMarksCheck.mjs)
const keepsPlaceMarks = new URLSearchParams(location.search).has('marks')
const withoutPlaceMarks = (html: string) => !keepsPlaceMarks && html.includes('-place') ? html.replace(PLACE_MARK, '') : html
const withoutMarksIn = <T extends { html: string }>(drawn: T): T => ({ ...drawn, html: withoutPlaceMarks(drawn.html) })

/** The paged view's source over the dev server's HTTP API (FastDocView.DevServer): the same calls the app's service makes. */
export async function openDevServerSource(path: string): Promise<PagedDocumentSource & { id: string; close(): Promise<void> }> {
  const response = await fetch('/api/documents', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ path }) })
  if (!response.ok) throw new Error(`open failed: ${response.status} ${await response.text()}`)
  const summary = await response.json() as DocumentSummary
  const base = `/api/documents/${summary.id}`
  let knownBlockCount = summary.knownBlockCount
  let isIndexComplete = summary.isIndexComplete
  let settledBlockCount = summary.settledBlockCount
  const readWeights = async () => new Int32Array(await (await fetch(`${base}/weights`)).arrayBuffer())
  const [sections, weights] = await Promise.all([
    fetch(`${base}/page-sections`).then(r => r.json() as Promise<PagedSection[]>),
    readWeights(),
  ])
  const source = {
    id: summary.id,
    stylesheet: summary.stylesheet,
    isRightToLeft: summary.isRightToLeft,
    // LibreOffice keeps 5 % of the body for the text under footnotes in .docx (TAB_OVER_SPACING), 20 % elsewhere
    footnoteBodyMinimum: /\.(docx|docm|dotx|dotm)$/i.test(path) ? 0.05 : 0.2,
    sections,
    weights,
    knownBlockCount: () => knownBlockCount,
    isIndexComplete: () => isIndexComplete,
    settledBlockCount: () => settledBlockCount,
    async scan(blocks: number) {
      const body = await (await fetch(`${base}/scan?blocks=${blocks}`, { method: 'POST' })).json() as { knownBlockCount: number; isIndexComplete: boolean; settledBlockCount: number }
      // the sections grow with the index, as in the app's source: a block past the sections read at open is laid out
      // with its own section, not with whatever the index had reached when the page was measured
      const [weights, sections] = await Promise.all([
        readWeights(),
        fetch(`${base}/page-sections`).then(r => r.json() as Promise<PagedSection[]>),
      ])
      Object.assign(source, { weights, sections })
      knownBlockCount = body.knownBlockCount
      isIndexComplete = body.isIndexComplete
      settledBlockCount = body.settledBlockCount
      return knownBlockCount
    },
    async renderBlocks(first: number, count: number): Promise<PagedBlock[]> {
      const reply = await fetch(`${base}/blocks?first=${first}&count=${count}`)
      // the known count and completeness move only in scan, together with the sections they need (a render may index further)
      return (await reply.json() as PagedBlock[]).map(({ index, html, notes, list, levels, readsOtherBlocks, showsCounter, provisional }) => ({ index, html: withoutPlaceMarks(html), notes: notes?.map(withoutMarksIn), list, levels, readsOtherBlocks, showsCounter, provisional }))
    },
    async renderHeaderFooter(story: number) {
      const reply = await fetch(`${base}/header-footer?story=${story}`)
      if (reply.status === 404) return null                    // the document has no such story
      if (!reply.ok) throw new Error(`header-footer ${story}: ${reply.status}`)
      return withoutPlaceMarks((await reply.json() as { html: string }).html)
    },
    async renderFootnoteSeparator() {
      const reply = await fetch(`${base}/footnote-separator`)
      const html = reply.ok ? (await reply.json() as { html: string | null }).html : null
      return html && withoutPlaceMarks(html)
    },
    async findBookmark(name: string) {
      const reply = await fetch(`${base}/bookmark?name=${encodeURIComponent(name)}`)
      return reply.ok ? (await reply.json() as { blockIndex: number | null }).blockIndex : null
    },
    async close() { await fetch(base, { method: 'DELETE' }) },
  }
  return source
}

/** The document's endnotes over the dev server: note-references (index data) gives each endnote's place among all notes. */
export function devServerEndnotes(id: string): PagedEndnotes {
  let positions: number[] | null = null
  let loading: Promise<void> | null = null
  const load = () => loading ??= fetch(`/api/documents/${id}/note-references`).then(r => r.json()).then((references: { kind: string }[]) => {
    positions = references.map((reference, index) => reference.kind === 'endnote' ? index : -1).filter(index => index >= 0)
  })
  void load()
  return {
    count: () => positions?.length ?? 0,
    async render(first: number, count: number) {
      await load()
      const wanted = positions!.slice(first, first + count)
      const result: { label: string; html: string }[] = []
      // contiguous runs of note positions in one call each
      for (let i = 0; i < wanted.length;) {
        let j = i + 1
        while (j < wanted.length && wanted[j] === wanted[j - 1]! + 1) j++
        const notes = await (await fetch(`/api/documents/${id}/notes?first=${wanted[i]}&count=${j - i}`)).json() as { label: string; html: string }[]
        result.push(...notes.map(withoutMarksIn))
        i = j
      }
      return result
    },
  }
}
