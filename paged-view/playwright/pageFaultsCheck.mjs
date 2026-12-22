// Every line of a document is seen on one page only, the one Word has it on (NOTES.md "Text shown on two pages"): the documents of
// test-data/paged-faults and test-data/paged-tables/tall-headers-split-v1.docx, where every line has its own text. Needs the built FastDocView.DevServer.
//   node playwright/pageFaultsCheck.mjs
import { chromium } from 'playwright'
import { spawn } from 'node:child_process'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import http from 'node:http'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url)), repository = path.resolve(here, '../..')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
// the page of each line in Word (word-pdf.yml paragraphInfo, run 51187494100); a line not named here is only looked for once
const lines = (name, from, to, page) => Object.fromEntries(Array.from({ length: to - from + 1 }, (_, i) => [`${name} ${from + i}`, page]))
const documents = {
  'test-data/paged-faults/keep-chain-v1.docx': { ...lines('before', 1, 29, 1), heading: 2, subheading: 2, text: 2, 'line 4': 2, ...lines('after', 1, 5, 2) },
  'test-data/paged-faults/header-cut-row-v1.docx': { ...lines('before', 1, 10, 1), ...lines('first', 1, 20, 1), ...lines('second', 1, 10, 2), ...lines('long', 1, 21, 2), ...lines('long', 22, 40, 3), ...lines('last', 1, 3, 3), ...lines('after', 1, 3, 3) },
  // Word cuts off what does not fit of tall header rows; ours shows it (NOTES.md): only that no line is lost or shown twice
  'test-data/paged-tables/tall-headers-split-v1.docx': {},
}
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore', env: { ...process.env, FASTDOCVIEW_DEV_URL: devUrl } })
  for (let i = 0; i < 150 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
}
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : { channel })
let failures = 0
const report = (name, isRight, facts) => { if (!isRight) failures++; console.log(`${isRight ? 'PASS' : 'FAIL'}  ${name} ${facts}`) }
try {
  for (const [file, word] of Object.entries(documents)) {
    const page = await browser.newPage({ viewport: { width: 1200, height: 900 } })
    await page.goto(vite.resolvedUrls.local[0])
    const found = await page.evaluate(async file => {
      const test = window.__pagedViewTest, wait = ms => new Promise(r => setTimeout(r, ms))
      await test.open(file)
      for (let k = 0; k < 400 && !test.state().isComplete && test.pageStarts().length < 60; k++) await wait(50)
      if (!test.state().isComplete) return { pages: `no end after ${test.pageStarts().length}`, seen: {} }
      const seen = {}, pages = test.pageStarts().length, all = new Set()
      for (let number = 1; number <= pages; number++) {
        test.goToPage(number)
        const start = test.pageStarts()[number - 1], find = () => document.querySelector(`.paged-page[data-block="${start.block}"][data-offset="${start.offset}"]:not(.paged-page-loading) .paged-page-body`)
        for (let k = 0; k < 200 && !find(); k++) await wait(25)
        const body = find()
        if (!body) { seen[`page ${number}`] = ['not drawn']; continue }
        const box = body.getBoundingClientRect(), walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), range = document.createRange()
        for (let node = walker.nextNode(); node; node = walker.nextNode()) {
          const text = node.data.trim(); if (!text) continue
          all.add(text); range.selectNodeContents(node)
          const rect = range.getBoundingClientRect(), middle = rect.top + rect.height / 2
          const rest = node.parentElement.closest('.paged-cut-rest')
          if (rect.height === 0 || rect.left < box.left - 1 || rect.left > box.right || middle < box.top || middle > box.bottom || (rest && middle < rest.getClientRects()[0].top)) continue
          const isHeader = node.parentElement.closest('tr[data-header-row]') !== null
          if (!(isHeader && seen[text])) (seen[text] ??= []).push(number)
        }
      }
      for (const text of all) seen[text] ??= []
      return { pages, seen }
    }, file)
    const wrong = Object.entries(found.seen).filter(([, on]) => on.length !== 1), elsewhere = Object.entries(word).filter(([text, on]) => found.seen[text]?.[0] !== on)
    report(`${file}: every line on one page`, typeof found.pages === 'number' && wrong.length === 0, `${found.pages} pages, ${Object.keys(found.seen).length} lines ${JSON.stringify(wrong.slice(0, 8))}`)
    if (Object.keys(word).length > 0) report(`${file}: each line on Word's page`, elsewhere.length === 0, JSON.stringify(elsewhere.slice(0, 8).map(([text, on]) => ({ text, word: on, ours: found.seen[text] }))))
    await page.close()
  }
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
} finally { await browser.close(); await vite.close(); devServer?.kill() }
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exit(failures === 0 ? 0 : 1)
