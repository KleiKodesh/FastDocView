// Blocks changed while the background layout reads them: the host gives its fetch up (staleFetch: the app's FastDocViewStaleFetchError). The pass is
// made again and the whole document laid out, and that is no error. Before, it stopped the layout and stayed as the view's lastError.
//   node playwright/overtakenPassCheck.mjs
import { chromium } from 'playwright'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import { createServer } from 'vite'

const folder = path.join(path.dirname(fileURLToPath(import.meta.url)), '..')
const vite = await createServer({ configFile: path.join(folder, 'demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const base = vite.resolvedUrls.local[0], source = `/@fs/${path.join(folder, 'src/index.ts').replaceAll('\\', '/').replace(/^\//, '')}`
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
let failures = 0
// a fetch given up is asked again; one that truly fails still stops the layout and is told
for (const isStale of [true, false]) {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const result = await page.evaluate(async ([source, isStale]) => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
    const COUNT = 3000, weights = new Int32Array(COUNT).fill(20), host = document.getElementById('pages')
    let view = null, isRefusing = true, refused = 0
    view = new PagedView(host, {
      knownBlockCount: () => COUNT, isIndexComplete: () => true, scan: async () => COUNT, stylesheet: 'p { margin: 0; font: 16px/20px Arial; }', isRightToLeft: false,
      sections: [DEFAULT_SECTION], anchors: [], weights,
      renderBlocks: async (first, count) => {
        await new Promise(resolve => setTimeout(resolve, 2))
        // every fetch past block 1000, until three were refused
        if (isRefusing && first + count > 1000) {
          if (++refused >= 3 && isStale) isRefusing = false
          throw Object.assign(new Error('refused'), isStale ? { staleFetch: true } : {})
        }
        return Array.from({ length: count }, (_, i) => ({ index: first + i, html: `<p>line ${first + i}</p>` }))
      },
    }, { viewport: createDemoViewport(host, () => view) })
    for (const until = performance.now() + 10_000; !view.state().isComplete && performance.now() < until;) await new Promise(resolve => setTimeout(resolve, 10))
    return { refused, isComplete: view.state().isComplete, error: view.state().lastError }
  }, [source, isStale])
  const isRight = result.refused > 0 && (isStale ? result.isComplete && result.error === null : !result.isComplete && result.error !== null)
  if (!isRight) failures++
  console.log(`${isRight ? 'PASS' : 'FAIL'} ${isStale ? 'fetches given up by the host: laid out to the end, no error' : 'fetches that fail: the layout stops and tells it'}: ${JSON.stringify(result)}`)
  await page.close()
}
await browser.close()
await vite.close()
process.exit(failures === 0 ? 0 : 1)
