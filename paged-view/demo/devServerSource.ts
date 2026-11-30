import type { PagedAnchor, PagedBlock, PagedDocumentSource, PagedSection } from '../src'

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
    async close() { await fetch(base, { method: 'DELETE' }) },
  }
  return source
}
