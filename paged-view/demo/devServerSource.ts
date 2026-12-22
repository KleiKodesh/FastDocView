import type { PagedAnchor, PagedBlock, PagedDocumentSource, PagedSection, PagedEndnotes } from '../src'

interface DocumentSummary { id: string; blockCount: number; isRightToLeft: boolean; stylesheet: string; knownBlockCount: number; isIndexComplete: boolean; settledBlockCount: number }

/** `edited`: blocks given with other HTML than the file's, for checks of an edit's relayout (tableKeepCheck.mjs).
 * The paged view's source over the dev server's HTTP API (FastDocView.DevServer): the same calls the app's service makes. */
export async function openDevServerSource(path: string, edited: Map<number, string> = new Map()): Promise<PagedDocumentSource & { id: string; onProvisionalStale: ((blocks: number[]) => void) | null; close(): Promise<void> }> {
  const response = await fetch('/api/documents', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ path }) })
  if (!response.ok) throw new Error(`open failed: ${response.status} ${await response.text()}`)
  const summary = await response.json() as DocumentSummary
  const base = `/api/documents/${summary.id}`
  let knownBlockCount = summary.knownBlockCount
  let isIndexComplete = summary.isIndexComplete
  let settledBlockCount = summary.settledBlockCount
  const readWeights = async () => new Int32Array(await (await fetch(`${base}/weights`)).arrayBuffer())
  const [sections, anchors, weights] = await Promise.all([
    fetch(`${base}/page-sections`).then(r => r.json() as Promise<PagedSection[]>),
    fetch(`${base}/page-anchors`).then(r => r.json() as Promise<PagedAnchor[]>),
    readWeights(),
  ])
  // blocks drawn from an index not complete yet (a link's or a field's text may still change): given again once it is, as the app's
  // useFastDocViewDocument.refetchProvisionalBlocks does
  const provisional = new Set<number>()
  const tellStale = () => {
    if (!isIndexComplete || provisional.size === 0 || !source.onProvisionalStale) return
    const blocks = [...provisional].sort((a, b) => a - b)
    provisional.clear()
    source.onProvisionalStale(blocks)
  }
  const source = {
    id: summary.id,
    onProvisionalStale: null as ((blocks: number[]) => void) | null,
    stylesheet: summary.stylesheet,
    isRightToLeft: summary.isRightToLeft,
    // LibreOffice keeps 5 % of the body for the text under footnotes in .docx (TAB_OVER_SPACING), 20 % elsewhere
    footnoteBodyMinimum: /\.(docx|docm|dotx|dotm)$/i.test(path) ? 0.05 : 0.2,
    sections,
    anchors,
    weights,
    knownBlockCount: () => knownBlockCount,
    isIndexComplete: () => isIndexComplete,
    settledBlockCount: () => settledBlockCount,
    async scan(blocks: number) {
      const body = await (await fetch(`${base}/scan?blocks=${blocks}`, { method: 'POST' })).json() as { knownBlockCount: number; isIndexComplete: boolean; settledBlockCount: number }
      // the sections and anchors grow with the index, as in the app's source: a block past the sections read at open is laid out
      // with its own section, not with whatever the index had reached when the page was measured
      const [weights, sections, anchors] = await Promise.all([
        readWeights(),
        fetch(`${base}/page-sections`).then(r => r.json() as Promise<PagedSection[]>),
        fetch(`${base}/page-anchors`).then(r => r.json() as Promise<PagedAnchor[]>),
      ])
      Object.assign(source, { weights, sections, anchors })
      knownBlockCount = body.knownBlockCount
      isIndexComplete = body.isIndexComplete
      settledBlockCount = body.settledBlockCount
      tellStale()
      return knownBlockCount
    },
    async renderBlocks(first: number, count: number): Promise<PagedBlock[]> {
      const reply = await fetch(`${base}/blocks?first=${first}&count=${count}`)
      // the known count and completeness move only in scan, together with the sections they need (a render may index further)
      const blocks = await reply.json() as (PagedBlock & { provisional?: boolean })[]
      for (const block of blocks) if (block.provisional) provisional.add(block.index)
      // (a read begun before the index was complete can come back after it: once the view has these)
      if (isIndexComplete && provisional.size > 0) setTimeout(tellStale)
      return blocks.map(block => ({ index: block.index, html: edited.get(block.index) ?? block.html, notes: block.notes }))
    },
    async renderHeaderFooter(story: number) {
      const reply = await fetch(`${base}/header-footer?story=${story}`)
      if (reply.status === 404) return null                    // the document has no such story
      if (!reply.ok) throw new Error(`header-footer ${story}: ${reply.status}`)
      return (await reply.json() as { html: string }).html
    },
    async renderFootnoteSeparator() {
      const reply = await fetch(`${base}/footnote-separator`)
      return reply.ok ? (await reply.json() as { html: string | null }).html : null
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
        result.push(...notes)
        i = j
      }
      return result
    },
  }
}
