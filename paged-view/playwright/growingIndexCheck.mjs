// A document whose index is still building while the Pages view lays it out.
// - The settled count stands while the known count grows (a .doc's partial index is made again every half second): the layout waits for it. Before, it asked
//   once, got no page and stopped for good (golden run 52257367549: 808 of 3,704 pages).
// - A block drawn from a part of the index (a table of contents with the headings found so far) is read and laid out again once the index is complete: the
//   pages are those of the document opened with its index whole. Before, they kept what came first.
//   node playwright/growingIndexCheck.mjs
import { chromium } from 'playwright'
import './endless.mjs'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import { createServer } from 'vite'

const folder = path.join(path.dirname(fileURLToPath(import.meta.url)), '..')
const vite = await createServer({ configFile: path.join(folder, 'demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const base = vite.resolvedUrls.local[0], source = `/@fs/${path.join(folder, 'src/index.ts').replaceAll('\\', '/').replace(/^\//, '')}`
const channel = process.env.PAGED_VIEW_BROWSER
const browser = await chromium.launch(channel ? { executablePath: channel, args: ['--no-sandbox'] } : {})
let failures = 0
const check = (name, isRight, told) => { if (!isRight) failures++; console.log(`${isRight ? 'PASS' : 'FAIL'} ${name}: ${JSON.stringify(told)}`) }
/** `settledEvery`: scans between two moves of the settled count (0: the index is whole at open); `restsAt`: it stands at 1,000 blocks for so many scans (a slow disk); `hasTwoHeights`: odd and even pages with headers of two heights (each page a pass of its own). */
async function laidOut(settledEvery, restsAt = 0, hasTwoHeights = false) {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const result = await page.evaluate(async ([source, settledEvery, restsAt, hasTwoHeights]) => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
    const COUNT = 3000, CONTENTS = 5, weights = new Int32Array(COUNT).fill(20), host = document.getElementById('pages')
    let view = null, known = settledEvery ? 100 : COUNT, settled = known, scans = 0, contentsRead = 0, rested = 0
    view = new PagedView(host, {
      knownBlockCount: () => known, isIndexComplete: () => known === COUNT, settledBlockCount: () => settled,
      scan: async () => {
        await new Promise(resolve => setTimeout(resolve, 1))
        if (known < 1000 || rested++ >= restsAt) known = Math.min(COUNT, known + 25)
        if (++scans % settledEvery === 0 || known === COUNT) settled = known
        return known
      },
      stylesheet: 'p { margin: 0; font: 16px/20px Arial; }', isRightToLeft: false, sections: [hasTwoHeights ? { ...DEFAULT_SECTION, hasEvenAndOddHeaders: true, headers: { headerDefault: 1, headerFirst: 0, headerEven: 9, footerDefault: 0, footerFirst: 0, footerEven: 0 } } : DEFAULT_SECTION], weights,
      renderHeaderFooter: async id => '<p>head</p>'.repeat(id),
      renderBlocks: async (first, count) => {
        const isWhole = known === COUNT, entries = isWhole ? 90 : 1
        await new Promise(resolve => setTimeout(resolve, 2))
        if (first <= CONTENTS && first + count > CONTENTS) contentsRead++
        return Array.from({ length: count }, (_, i) => first + i === CONTENTS
          ? { index: CONTENTS, html: `<p>${Array.from({ length: entries }, (_, k) => `<span style="display:block">entry ${k}</span>`).join('')}</p>`, provisional: !isWhole }
          : { index: first + i, html: `<p>line ${first + i}</p>` })
      },
    }, { viewport: createDemoViewport(host, () => view) })
    const isDone = () => { const state = view.state(); return state.isComplete && state.dirtyBlocks === 0 && state.editsPending === 0 }
    for (const until = performance.now() + 20_000; !isDone() && performance.now() < until;) await new Promise(resolve => setTimeout(resolve, 10))
    const state = view.state(), starts = view.layout.regions.flatMap(region => region.run ? Array.from({ length: region.run.pages.length }, (_, i) => { const { block, offset } = region.run.pages.startAt(i); return `${block}:${offset}` }) : [])
    return { isDone: isDone(), isStalled: state.isStalled, error: state.lastError, pages: starts.length, starts: starts.join(' '), contentsRead, scans }
  }, [source, settledEvery, restsAt, hasTwoHeights])
  await page.close()
  return result
}
const told = ({ starts, ...rest }) => ({ ...rest, first: starts.split(' ').slice(0, 5) })
const whole = await laidOut(0)
check('the index whole at open', whole.isDone && whole.contentsRead === 1, told(whole))
for (const every of [1, 7, 30]) {
  const grown = await laidOut(every)
  check(`the settled count moves every ${every} scans: laid out to the end, the same pages`, grown.isDone && grown.error === null && grown.starts === whole.starts, told(grown))
}
const rested = await laidOut(7, 40)
check('the index stands for a while: the layout goes on when it does', rested.isDone && rested.error === null && rested.starts === whole.starts, told(rested))
const wholeOfTwo = await laidOut(0, 0, true)
check('headers of two heights, the index whole at open: other pages than without', wholeOfTwo.isDone && wholeOfTwo.starts !== whole.starts, told(wholeOfTwo))
for (const [every, rests] of [[7, 0], [7, 40]]) {
  const grown = await laidOut(every, rests, true)
  check(`headers of two heights, the settled count moves every ${every} scans${rests ? ', the index stands for a while' : ''}: the same pages`, grown.isDone && grown.error === null && grown.starts === wholeOfTwo.starts, told(grown))
}
await browser.close()
await vite.close()
process.exit(failures === 0 ? 0 : 1)
