import type { PagedAnchor, PagedBlock, PagedDocumentSource, PagedSection, PagedEndnotes } from '../src'

interface DocumentSummary { id: string; blockCount: number; isRightToLeft: boolean; stylesheet: string; knownBlockCount: number; isIndexComplete: boolean }

/** The paged view's source over the dev server's HTTP API (FastDocView.DevServer): the same calls the app's service makes. */
export async function openDevServerSource(path: string): Promise<PagedDocumentSource & { id: string; close(): Promise<void> }> {
  const response = await fetch('/api/documents', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ path }) })
  if (!response.ok) throw new Error(`open failed: ${response.status} ${await response.text()}`)
  const summary = await response.json() as DocumentSummary
  const base = `/api/documents/${summary.id}`
  let knownBlockCount = summary.knownBlockCount
  let isIndexComplete = summary.isIndexComplete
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
    async scan(blocks: number) {
      const body = await (await fetch(`${base}/scan?blocks=${blocks}`, { method: 'POST' })).json() as { knownBlockCount: number; isIndexComplete: boolean }
      knownBlockCount = body.knownBlockCount
      isIndexComplete = body.isIndexComplete
      source.weights = await readWeights()
      if (isIndexComplete) {
        source.sections = await (await fetch(`${base}/page-sections`)).json() as PagedSection[]
        source.anchors = await (await fetch(`${base}/page-anchors`)).json() as PagedAnchor[]
      }
      return knownBlockCount
    },
    async renderBlocks(first: number, count: number): Promise<PagedBlock[]> {
      const reply = await fetch(`${base}/blocks?first=${first}&count=${count}`)
      knownBlockCount = Number(reply.headers.get('X-Known-Block-Count') ?? knownBlockCount)
      isIndexComplete = reply.headers.get('X-Index-Complete') === 'true' || isIndexComplete
      return (await reply.json() as PagedBlock[]).map(block => ({ index: block.index, html: block.html, notes: block.notes }))
    },
    async renderHeaderFooter(story: number) {
      const reply = await fetch(`${base}/header-footer?story=${story}`)
      return reply.ok ? (await reply.json() as { html: string }).html : null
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
