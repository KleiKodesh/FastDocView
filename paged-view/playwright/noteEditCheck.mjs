// An edit in place under a footnote that goes on: the page the note goes on on begins with a long paragraph, which is made one line. The pass over that
// page took the same blocks again without end (PagedLayout.layOutPass, isFirstTry), and the page never answered again.
//   node playwright/noteEditCheck.mjs
import { chromium } from 'playwright'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import { createServer } from 'vite'

const LIMIT = 60_000
const folder = path.join(path.dirname(fileURLToPath(import.meta.url)), '..')
const vite = await createServer({ configFile: path.join(folder, 'demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const base = vite.resolvedUrls.local[0], source = `/@fs/${path.join(folder, 'src/index.ts').replaceAll('\\', '/').replace(/^\//, '')}`
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
let failures = 0
for (const [noteLines, paragraphLines] of [[60, 300], [90, 400]]) {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const edited = page.evaluate(async ([source, noteLines, paragraphLines]) => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
    const lines = count => `<p>${Array.from({ length: count }, (_, i) => `line ${i}`).join('<br>')}</p>`
    const blocks = [{ html: lines(38) }, { html: '<p>one<sup class="note-reference" data-note-kind="footnote">1</sup></p>', notes: [{ kind: 'footnote', number: 1, html: lines(noteLines) }] },
      { html: lines(paragraphLines) }, ...Array.from({ length: 300 }, (_, i) => ({ html: `<p>after ${i}</p>` }))]
    // (the same array until a block changes: another one is another document to the view)
    const weigh = () => Int32Array.from(blocks, ({ html }) => html.replace(/<[^>]*>/g, '').length)
    let weights = weigh()
    const host = document.getElementById('pages')
    let view = null
    view = new PagedView(host, {
      knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: 'p { margin: 0; font: 16px/20px Arial; }', isRightToLeft: false,
      sections: [DEFAULT_SECTION], anchors: [], get weights() { return weights },
      renderBlocks: async (first, count) => blocks.slice(first, first + count).map((block, i) => ({ index: first + i, ...block })),
    }, { viewport: createDemoViewport(host, () => view) })
    const settled = async () => { while (!view.state().isComplete) await new Promise(resolve => setTimeout(resolve, 10)) }
    await settled()
    const before = view.state().measuredPages
    blocks[2] = { html: '<p>short</p>' }
    weights = weigh()
    await view.blocksChanged(2, 2, 2)
    await settled()
    return { before, after: view.state().measuredPages, error: view.state().lastError }
  }, [source, noteLines, paragraphLines]).catch(error => ({ error: String(error).slice(0, 300) }))
  const result = await Promise.race([edited, new Promise(resolve => setTimeout(() => resolve({ error: `no answer in ${LIMIT / 1000} s` }), LIMIT))])
  const isRight = !result.error && result.after < result.before
  if (!isRight) failures++
  console.log(`${isRight ? 'PASS' : 'FAIL'} a note of ${noteLines} lines, the paragraph under it from ${paragraphLines} lines to one: ${result.error ?? `${result.before} pages, then ${result.after}`}`)
}
console.log(failures === 0 ? 'every check passed' : `${failures} failed`)
process.exit(failures === 0 ? 0 : 1)                      // (a page that never answers cannot be closed)
