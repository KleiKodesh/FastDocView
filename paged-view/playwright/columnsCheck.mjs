// Columns that end at a heading across all of them, which starts the next page: drawn as long as each other, as measured. The documents are made
// here (no file, no DevServer).
//   node playwright/columnsCheck.mjs
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url)), channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : { channel })
let failures = 0
const report = (name, isRight, facts) => { if (!isRight) failures++; console.log(`${isRight ? 'PASS' : 'FAIL'}  ${name} ${facts}`) }
try {
  // Two columns that end at a heading across both of them, as in the app's book pages. The heading keeps with a paragraph that does not
  // fit, so it starts the next page; the columns before it are as long as each other (Chromium's balancing, which the measurer's flow has)
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.goto(vite.resolvedUrls.local[0])
  const columnCases = await page.evaluate(async source => {
    const { PagedView, DEFAULT_SECTION } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
    const host = document.getElementById('pages'), wait = ms => new Promise(r => setTimeout(r, ms)), found = []
    const line = (name, attributes = '') => `<p${attributes} style="margin:0;font:16px/20px Arial">${name}</p>`
    for (const isRightToLeft of [false, true]) for (const levelColumnEnds of [false, true]) for (const headings of [1, 2]) for (const count of [60, 76]) {
      const blocks = Array.from({ length: count }, (_, i) => line(`before ${i + 1}`))
      for (let i = 1; i <= headings; i++) blocks.push(line(`heading ${i}`, ' data-column-span data-keep-next'))
      const text = blocks.length
      blocks.push(`<p data-keep-lines style="margin:0;font:16px/20px Arial">${Array.from({ length: 40 }, (_, i) => `text ${i + 1}`).join('<br>')}</p>`)
      let view = null
      const viewport = createDemoViewport(host, () => view)
      view = new PagedView(host, { knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: '', isRightToLeft, anchors: [],
        sections: [{ ...DEFAULT_SECTION, isRightToLeft, columnCount: 2, columnSpacingTwips: 720, textWidthTwips: 9360, columnLeftTwips: 1440 }], weights: Int32Array.from(blocks, () => 10),
        renderBlocks: async (first, n) => blocks.slice(first, first + n).map((html, i) => ({ index: first + i, html })) }, { viewport, levelColumnEnds })
      for (let k = 0; k < 400 && !view.pageInfo().isExact; k++) await wait(20)
      view.goToPage(1)
      const find = () => host.querySelector('.paged-page[data-block="0"][data-offset="0"]:not(.paged-page-loading) .paged-page-body')
      for (let k = 0; k < 200 && !find(); k++) await wait(20)
      await wait(100)
      const box = find().getBoundingClientRect(), columns = {}
      for (const block of find().querySelectorAll('.paged-block')) {
        const at = block.getBoundingClientRect(); if (at.left > box.right || at.right < box.left) continue
        const side = at.left + at.width / 2 < box.left + box.width / 2 ? 'left' : 'right'
        columns[Number(block.dataset.block) < count ? side : 'after'] = (columns[Number(block.dataset.block) < count ? side : 'after'] ?? 0) + 1
      }
      const second = view.layout.regions[0].run.pages.startAt(1)
      found.push({ name: `${count} lines, ${headings} heading(s)${isRightToLeft ? ', right to left' : ''}${levelColumnEnds ? ', level ends' : ''}`, columns, second: `${second.block}:${second.offset}`, isRight: columns.left === count / 2 && columns.right === count / 2 && !columns.after && second.block === count && second.offset === 0 && text > count })
      view.dispose(); viewport.dispose()
    }
    return found
  }, `/@fs/${path.join(here, '../src/index.ts').replaceAll('\\', '/')}`)
  for (const { name, isRight, ...facts } of columnCases) report(`columns before a heading across them: ${name}`, isRight, JSON.stringify(facts))
} finally { await browser.close(); await vite.close() }
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exit(failures === 0 ? 0 : 1)
