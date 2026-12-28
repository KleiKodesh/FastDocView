// Stands in for the app's `@/webview-host/fastDocViewApi` (vite.config.ts aliases that module here),
// so the app's own FastDocView page runs unchanged against this repo's C# dev server. Everything else
// the module exports (types, the source-changed marker, the weights decoder) is the app's own code.
import { reactive } from 'vue'
import { FAST_DOC_VIEW_SOURCE_CHANGED, decodeFastDocViewWeights } from '@app-webview-host/fastDocViewApi'
import type {
  FastDocViewApi, FastDocViewBlock, FastDocViewHeading, FastDocViewPageSection, FastDocViewScanState, FastDocViewSection, FastDocViewSummary,
} from '@app-webview-host/fastDocViewApi'

export * from '@app-webview-host/fastDocViewApi'

/** The dev server answers 409 when the file changed on disk: the page reopens on this marker, as with the service. */
async function readJson<T>(response: Response): Promise<T> {
  if (response.status === 409) throw new Error(FAST_DOC_VIEW_SOURCE_CHANGED)
  if (!response.ok) {
    let message = `${response.status} ${response.statusText}`
    try { message = ((await response.json()) as { error?: string }).error ?? message } catch { /* not json */ }
    throw new Error(message)
  }
  return (await response.json()) as T
}

/** WordDocumentBlockKind values -> the names the app's Core sends (FastDocViewOpenDocuments.BlockKindName). */
const BLOCK_KIND_NAMES: Record<number, string> = { 0: 'paragraph', 1: 'table', 2: 'contentControl', 3: 'other', 4: 'tableRow' }

interface DevServerSummary {
  id: number; blockCount: number; knownBlockCount: number; isIndexComplete: boolean; isRightToLeft: boolean
  stylesheet: string; headingCount: number; footnoteCount: number; endnoteCount: number; title?: string | null
  openMilliseconds: number; mode: string; hasCachedIndex: boolean; readerType: string; reason: string
}

/** What the demo host shows beside the app page: the last open's server-side facts (not part of the app's API). */
/** Demo-only open options for the next open (the Playwright checks force a cold first open): consumed by open(). */
export const demoOpenOptions: { rebuildIndex?: boolean; forceSidecar?: boolean } = {}

export const demoDiagnostics = reactive({ lastOpen: null as null | { fileName: string; openMilliseconds: number; mode: string; hasCachedIndex: boolean; readerType: string; reason: string } })

export const fastDocViewApi: FastDocViewApi = {
  async open(path, openId) {
    const summary = await readJson<DevServerSummary>(await fetch('/api/documents', {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ path, rebuildIndex: demoOpenOptions.rebuildIndex, forceSidecar: demoOpenOptions.forceSidecar, openId }),
    }))
    if ((summary as unknown as { cancelled?: boolean }).cancelled) throw new Error('Cancelled.')   // cancelOpen stopped it
    demoOpenOptions.rebuildIndex = demoOpenOptions.forceSidecar = undefined   // once
    demoDiagnostics.lastOpen = { fileName: path.split(/[\/]/).pop() ?? path, openMilliseconds: summary.openMilliseconds, mode: summary.mode,
                                 hasCachedIndex: summary.hasCachedIndex, readerType: summary.readerType, reason: summary.reason }
    const result: FastDocViewSummary = {
      documentId: String(summary.id), blockCount: summary.blockCount, knownBlockCount: summary.knownBlockCount,
      isIndexComplete: summary.isIndexComplete, isRightToLeft: summary.isRightToLeft, stylesheet: summary.stylesheet,
      headingCount: summary.headingCount, footnoteCount: summary.footnoteCount, endnoteCount: summary.endnoteCount,
      title: summary.title, version: 0,
      // the app's service sends the known sections with the open; the dev server serves them on their own
      sections: await readJson<FastDocViewSection[]>(await fetch(`/api/documents/${summary.id}/sections`)),
    }
    return result
  },
  async cancelOpen(openId) {
    await fetch(`/api/open-cancel?openId=${encodeURIComponent(openId)}`, { method: 'POST' })
  },
  async blocks(documentId, first, count) {
    const response = await fetch(`/api/documents/${documentId}/blocks?first=${first}&count=${count}`)
    const blockCount = Number(response.headers.get('X-Known-Block-Count'))
    const blocks = await readJson<{ index: number; kind: number; html: string; notes: FastDocViewBlock['notes']; provisional: boolean }[]>(response)
    // nothing is edited here: always the copy's first version
    return { version: 0, blockCount, blocks: blocks.map(block => ({ index: block.index, kind: BLOCK_KIND_NAMES[block.kind] ?? 'other', html: block.html, notes: block.notes, ...(block.provisional ? { provisional: true } : {}) })) }
  },
  async sections(documentId) {
    return readJson<FastDocViewSection[]>(await fetch(`/api/documents/${documentId}/sections`))
  },
  async search(documentId, query, matchCase, fromBlock, maxBlocks) {
    return readJson<{ hitBlocks: number[]; hitCounts: number[]; nextBlock: number; reachedEnd: boolean; provisionalBlocks?: number[] }>(await fetch(
      `/api/documents/${documentId}/search?query=${encodeURIComponent(query)}&matchCase=${matchCase}&fromBlock=${fromBlock}&maxBlocks=${maxBlocks}`))
  },
  async searchNotes(documentId, query, matchCase, fromNote, maxNotes) {
    return readJson<{ hitBlocks: number[]; hitCounts: number[]; nextBlock: number; reachedEnd: boolean; provisionalBlocks?: number[] }>(await fetch(
      `/api/documents/${documentId}/search-notes?query=${encodeURIComponent(query)}&matchCase=${matchCase}&fromNote=${fromNote}&maxNotes=${maxNotes}`))
  },
  async bookmark(documentId, name) {
    const reply = await readJson<{ blockIndex: number | null }>(await fetch(`/api/documents/${documentId}/bookmark?name=${encodeURIComponent(name)}`))
    return reply.blockIndex
  },
  async notes(documentId, first, count) {
    return readJson<FastDocViewBlock['notes']>(await fetch(`/api/documents/${documentId}/notes?first=${first}&count=${Math.min(count, 100)}`))
  },
  async noteBlocks(documentId, first = 0) {
    // The service sends raw Int32s from note `first` on; the dev server has the same data as JSON note references (all of them).
    const references = await readJson<{ blockIndex: number }[]>(await fetch(`/api/documents/${documentId}/note-references`))
    return Int32Array.from(references.slice(first), reference => reference.blockIndex)
  },
  async pictureSource(documentId, pictureId) {
    // a plain GET the <img> makes itself (lazily) - as the service's picture endpoint in the app
    return `/api/documents/${documentId}/pictures?pictureId=${encodeURIComponent(pictureId)}`
  },
  async headings(documentId) {
    return readJson<FastDocViewHeading[]>(await fetch(`/api/documents/${documentId}/headings`))
  },
  async weights(documentId) {
    const response = await fetch(`/api/documents/${documentId}/weights`)
    if (response.status === 409) throw new Error(FAST_DOC_VIEW_SOURCE_CHANGED)
    if (!response.ok) throw new Error(`${response.status} ${response.statusText}`)
    return decodeFastDocViewWeights(new Uint8Array(await response.arrayBuffer()))
  },
  async scan(documentId, blocks) {
    return readJson<FastDocViewScanState>(await fetch(`/api/documents/${documentId}/scan?blocks=${blocks}`, { method: 'POST' }))
  },
  async close(documentId) {
    await fetch(`/api/documents/${documentId}`, { method: 'DELETE' })
  },
  // the paged view's calls (FastDocViewPagedView)
  async pageSections(documentId) {
    return readJson<FastDocViewPageSection[]>(await fetch(`/api/documents/${documentId}/page-sections`))
  },
  async headerFooter(documentId, story) {
    // story -1 is the footnote separator (the app's service: FastDocViewOpenDocuments.FootnoteSeparatorStory); the dev server serves it apart
    if (story === -1) return (await readJson<{ html?: string | null }>(await fetch(`/api/documents/${documentId}/footnote-separator`))).html ?? ''
    const response = await fetch(`/api/documents/${documentId}/header-footer?story=${story}`)
    return response.ok ? (await response.json() as { html: string }).html : ''
  },
  async noteKinds(documentId) {
    const references = await readJson<{ kind: string }[]>(await fetch(`/api/documents/${documentId}/note-references`))
    return Uint8Array.from(references, reference => reference.kind === 'endnote' ? 1 : 0)
  },
}
