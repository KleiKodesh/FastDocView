import type { PagedAnchor, PagedBlock, PagedDocumentSource, PagedSection, PagedEndnotes } from '../src'

interface DocumentSummary { id: string; blockCount: number; isRightToLeft: boolean; stylesheet: string; knownBlockCount: number; isIndexComplete: boolean; settledBlockCount: number }

/** The paged view's source over the dev server's HTTP API (FastDocView.DevServer): the same calls the app's service makes. */
export async function openDevServerSource(path: string): Promise<PagedDocumentSource & { id: string; takeProvisional(): number[]; close(): Promise<void> }> {
  const response = await fetch('/api/documents', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ path }) })
  if (!response.ok) throw new Error(`open failed: ${response.status} ${await response.text()}`)
  const summary = await response.json() as DocumentSummary
  const base = `/api/documents/${summary.id}`
  let knownBlockCount = summary.knownBlockCount
  let isIndexComplete = summary.isIndexComplete
  let settledBlockCount = summary.settledBlockCount
  // blocks drawn before the index was complete with something only the whole index knows (a table of contents' entries), as the app marks them
  const provisional = new Set<number>()
  const readWeights = async () => new Int32Array(await (await fetch(`${base}/weights`)).arrayBuffer())
  const [sections, anchors, weights] = await Promise.all([
    fetch(`${base}/page-sections`).then(r => r.json() as Promise<PagedSection[]>),
    fetch(`${base}/page-anchors`).then(r => r.json() as Promise<PagedAnchor[]>),
    readWeights(),
  ])
  const source = {
    id: summary.id,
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
      return knownBlockCount
    },
    async renderBlocks(first: number, count: number): Promise<PagedBlock[]> {
      const reply = await fetch(`${base}/blocks?first=${first}&count=${count}`)
      // the known count and completeness move only in scan, together with the sections they need (a render may index further)
      return (await reply.json() as (PagedBlock & { provisional?: boolean })[]).map(block => {
        if (block.provisional) provisional.add(block.index)
        return { index: block.index, html: block.html, notes: block.notes }
      })
    },
    /** The provisional blocks, once the index is complete: to be read again (none before that, none twice). */
    takeProvisional() {
      const blocks = isIndexComplete ? [...provisional].sort((a, b) => a - b) : []
      if (isIndexComplete) provisional.clear()
      return blocks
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
