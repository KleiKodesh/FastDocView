// How long a jump takes past a table of 2,000 rows (plain, with a header row, rows that keep with the next, a picture in every row, or a page break in every 100th), past 6,000 paragraphs, the layout of a whole document of 500 pages and more ("whole"), and the longest frame, in this tree and in another one, turn about in one browser.
//   node playwright/jumpSpeed.mjs --base <the other tree's paged-view folder> [--rounds <n>] [--only <regular expression>]        numbers only, nothing judged
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.join(path.dirname(fileURLToPath(import.meta.url)), '..'), option = (name, value) => { const i = process.argv.indexOf(name); return i >= 0 ? process.argv[i + 1] : value }
const base = option('--base'), rounds = Number(option('--rounds', 6)), only = new RegExp(option('--only', '')), channel = process.env.PAGED_VIEW_BROWSER
const trees = [['base', path.resolve(base)], ['now', here]]
const vite = await createServer({ configFile: path.join(here, 'demo/vite.config.ts'), logLevel: 'error', server: { fs: { strict: false } } })
await vite.listen()
const browser = await chromium.launch(channel ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : {})
const page = await browser.newPage({ viewport: { width: 1000, height: 800 } })
await page.goto(vite.resolvedUrls.local[0])
const headers = lines => ({ hasEvenAndOddHeaders: true, headers: { headerDefault: 1, headerFirst: 0, headerEven: lines, footerDefault: 0, footerFirst: 0, footerEven: 0 } })
const kinds = { 'no headers': {}, 'odd and even headers of one height': headers(1), 'odd and even headers of two heights': headers(9) }
const median = list => list.sort((a, b) => a - b)[list.length >> 1]
for (const content of ['table', 'table with a header row', 'table of rows that keep', 'table of pictures', 'table with page breaks', 'paragraphs', 'whole']) for (const [name, setup] of Object.entries(kinds)) {
  if (!only.test(`${content}, ${name}`)) continue
  const seen = { base: [], now: [] }
  for (let round = 0; round <= rounds; round++) for (const [tree, folder] of round % 2 ? trees : [...trees].reverse()) {
    const one = await page.evaluate(async ([source, content, setup]) => {
      const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
      const host = document.getElementById('pages'), wait = milliseconds => new Promise(resolve => setTimeout(resolve, milliseconds))
      host.replaceChildren()
      const picture = '<img width="60" height="30" src="data:image/gif;base64,R0lGODlhAQABAAAAACwAAAAAAQABAAA=">'
      const beside = i => content === 'table of pictures' ? picture : content === 'table with page breaks' && i % 100 === 50 ? `<p data-page-break-before>row ${i}</p>` : content === 'table of rows that keep' && i % 5 ? `<p data-keep-next>row ${i}</p>` : `row ${i}`
      const table = `<table style="width:100%;border-collapse:collapse">${content === 'table with a header row' ? '<tr data-header-row><td>head</td><td>of the table</td></tr>' : ''}${Array.from({ length: 2000 }, (_, i) => `<tr><td>${beside(i)}</td><td>some words in the second cell of it</td></tr>`).join('')}</table>`
      const blocks = content.startsWith('table') ? [...Array.from({ length: 20 }, (_, i) => `<p>line ${i}</p>`), table, ...Array.from({ length: 200 }, (_, i) => `<p>line ${i}</p>`)] : content === 'whole' ? Array.from({ length: 9000 }, (_, i) => `<p>${'some words of a paragraph '.repeat(1 + i * 7 % 13)}</p>`) : Array.from({ length: 6000 }, (_, i) => `<p>line ${i} of the paragraphs</p>`)
      let view = null
      view = new PagedView(host, {
        sections: [{ ...DEFAULT_SECTION, ...setup }], knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length,
        stylesheet: 'p { margin: 0; } p, td { font: 16px/20px Arial; padding: 0 }', isRightToLeft: false, anchors: [], weights: Int32Array.from(blocks, html => html.length),
        renderHeaderFooter: async id => '<p>head</p>'.repeat(id), renderBlocks: async (first, count) => blocks.slice(first, first + count).map((html, i) => ({ index: first + i, html })),
      }, { viewport: createDemoViewport(host, () => view), quietMs: 0 })
      await view.ready
      const began = performance.now(), passes = view.layout.passes
      let longest = 0, last = began, isDone = false
      const frame = () => { const now = performance.now(); longest = Math.max(longest, now - last); last = now; if (!isDone) requestAnimationFrame(frame) }
      requestAnimationFrame(frame)
      if (content === 'whole') while (!view.state().isComplete) await wait(5)
      else await view.jumpToBlock(blocks.length - 20)
      isDone = true
      const result = { jump: performance.now() - began, longest, passes: view.layout.passes - passes, pages: view.pageInfo().pageCount ?? view.laidOutPageCount() }
      if (view.lastError) throw view.lastError
      view.dispose()
      await wait(100)
      return result
    }, [`/@fs${folder}/src/index.ts`, content, setup])
    if (round > 0) seen[tree].push(one)                    // the first one warms up
  }
  const told = tree => `${tree} ${Math.round(median(seen[tree].map(one => one.jump)))} ms, longest frame ${Math.round(median(seen[tree].map(one => one.longest)))} ms, ${seen[tree][0].passes} passes, ${seen[tree][0].pages} pages`
  console.log(`${content}, ${name}: ${told('base')}; ${told('now')}`)
}
await browser.close()
await vite.close()
