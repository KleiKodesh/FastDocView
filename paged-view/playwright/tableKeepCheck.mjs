// Kept tables in the view itself (test-data/paged-tables/table-keep-*): the pages drawn, the pass size, an edit and the saved page index
// must all give the pages the layout found (which pages those are, wordPagesCheck.mjs checks against Word).
//   node playwright/tableKeepCheck.mjs
import { chromium } from 'playwright'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const here = path.dirname(fileURLToPath(import.meta.url))
const repository = path.resolve(here, '../..')
const fixtures = ['table-keep-rules-mode-15-v2.docx', 'table-keep-rules-no-mode-v2.docx', 'table-keep-more-rules-v1.docx', 'table-keep-more-rules-no-mode-v1.docx',
  'table-keep-formats-no-mode-word-v1.doc', 'table-keep-formats-no-mode-word-v1.odt'].map(name => path.join(repository, 'test-data/paged-tables', name))
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore' })
  for (let i = 0; i < 150 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
}
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const base = vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
let failures = 0
const check = (name, ok, detail = '') => { if (!ok) failures++; console.log(`${ok ? 'PASS' : 'FAIL'} ${name}${ok ? '' : ` - ${detail}`}`) }

async function open(page, file, query = '', edits = {}) {
  await page.goto(`${base}${query}`)
  await page.evaluate(([f, e]) => window.__pagedViewTest.open(f, e), [file, edits])
  await settled(page)
}
const settled = page => page.waitForFunction(() => { const state = window.__pagedViewTest.state(); if (state?.lastError || state?.isStalled) throw new Error(state.lastError ?? 'stalled'); return state?.isComplete }, null, { timeout: 60_000 })
const starts = page => page.evaluate(() => window.__pagedViewTest.pageStarts().map(s => `${s.block}:${s.offset}${s.endsPageBefore ? ' ends the page before' : ''}`))
/** The first difference of two lists, in words. */
const difference = (a, b) => { const i = a.findIndex((one, k) => one !== b[k]); return i < 0 && a.length === b.length ? '' : `page ${(i < 0 ? a.length : i) + 1}: ${a[i]} / ${b[i]}` }

try {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  for (const file of fixtures) {
    const name = path.basename(file)
    await open(page, file)
    const found = await starts(page)
    const saved = await page.evaluate(() => window.__pagedViewTest.savedPageStarts().map(s => `${s.block}:${s.offset}${s.endsPageBefore ? ' ends the page before' : ''}`))
    check(`${name}: the saved page index gives the same page starts`, difference(found, saved) === '', difference(found, saved))
    // every paragraph's first line in one drawn page's text area, that of the page the layout put it on
    const wrong = await page.evaluate(async () => {
      const test = window.__pagedViewTest, starts = test.pageStarts(), blocks = []
      for (let more = null; !more || more.length > 0; blocks.push(...more))
        more = await (await fetch(`/api/documents/${test.documentId()}/blocks?first=${blocks.length}&count=500`)).json()
      const expected = new Map(), drawn = new Map()
      for (const { index, html } of blocks) {
        const root = document.createElement('div'); root.innerHTML = html
        const range = document.createRange(); range.setStart(root, 0)
        for (const paragraph of root.querySelectorAll('p')) {
          const text = paragraph.textContent.trim()
          if (!text || expected.has(text)) continue
          range.setEndBefore(paragraph)
          const offset = range.toString().length
          expected.set(text, starts.filter(s => s.block < index || (s.block === index && s.offset <= offset)).length)
        }
      }
      for (let number = 1; number <= starts.length; number++) {
        await test.goToPage(number)
        const { block, offset } = starts[number - 1]
        const find = () => document.querySelector(`.paged-page[data-block="${block}"][data-offset="${offset}"]:not(.paged-page-loading)`)
        for (let i = 0; i < 200 && !find(); i++) await new Promise(r => setTimeout(r, 10))
        const body = find()?.querySelector('.paged-page-body')
        if (!body) return [`page ${number} is not drawn`]
        const area = body.getBoundingClientRect()
        for (const paragraph of body.querySelectorAll('p')) {
          const rect = [...paragraph.getClientRects()].find(r => r.width > 0 && r.height > 0)
          if (!rect || rect.left >= area.right || rect.right <= area.left || rect.top >= area.bottom - 1 || rect.top < area.top - 1) continue      // (above: it began on the page before)
          const text = paragraph.textContent.replace(/\u200b/g, '').trim()     // the mark's line after a break (buildFlow)
          // a repeated header row is on every page of its table: the first counts
          if (text && drawn.get(text)?.at(-1) !== number && !(drawn.has(text) && paragraph.closest('tr[data-header-row]'))) drawn.set(text, [...drawn.get(text) ?? [], number])
        }
      }
      return [...expected].filter(([text, number]) => (drawn.get(text) ?? []).join() !== String(number)).map(([text, number]) => `"${text}" is laid out on page ${number}, drawn on ${drawn.get(text) ?? 'none'}`)
    })
    check(`${name}: the pages drawn hold what the layout put on them`, wrong.length === 0, `${wrong.length} texts: ${wrong.slice(0, 3).join('; ')}`)
    for (const size of [1, 2, 20]) {
      await open(page, file, `?pagesPerPass=${size}`)
      const other = await starts(page)
      check(`${name}: the same page starts in passes of ${size}`, difference(found, other) === '', difference(found, other))
    }
  }
  // an edit gives the pages the edited document has when it is opened, and its undo the pages there were
  for (const [file, title] of [[fixtures[0], 'TitleTall'], [fixtures[0], 'TitleFull'], [fixtures[0], 'TwoTitlesTall'], [fixtures[1], 'TitleTall'], [fixtures[1], 'TwoTitlesTall'], [fixtures[2], 'TitleHeaderFull']]) {
    await open(page, file)
    const before = await starts(page)
    const { block, full, short, titleHtml, free } = await page.evaluate(async title => {
      const blocks = await (await fetch(`/api/documents/${window.__pagedViewTest.documentId()}/blocks?first=0&count=500`)).json()
        , { index } = blocks.find(one => one.html.includes(`${title} title 0`))
      let block = index + 1
      while (!blocks[block].html.startsWith('<table')) block++
      const root = document.createElement('div'); root.innerHTML = blocks[block].html
      for (const row of [...root.querySelector('table').rows].slice(6)) row.remove()
      return { block, full: blocks[block].html, short: root.innerHTML, titleHtml: blocks[block - 1].html, free: blocks[block - 1].html.replace(' data-keep-next', '') }
    }, title)
    const edits = [['rows deleted until the table fits', block, short, full], ['the title no longer keeps', block - 1, free, titleHtml]]
    for (const [what, at, html] of edits) {
      await open(page, file, '', { [at]: html })
      const fresh = await starts(page)
      await open(page, file)
      await page.evaluate(block => window.__pagedViewTest.jumpToBlock(block), block)
      await page.evaluate(([at, html]) => window.__pagedViewTest.editBlock(at, html), [at, html])
      await settled(page)
      const after = await starts(page)
      const name = `${path.basename(file)} ${title}, ${what}`
      check(`${name}: it changed the pages`, difference(before, fresh) !== '')
      check(`${name}: the pages of the edited document`, difference(after, fresh) === '', difference(after, fresh))
      const problems = await page.evaluate(() => window.__pagedViewTest.verify())
      check(`${name}: the drawn pages end where the next begins`, problems.length === 0, JSON.stringify(problems.slice(0, 2)))
      await page.evaluate(at => window.__pagedViewTest.editBlock(at, null), at)
      await settled(page)
      const undone = await starts(page)
      check(`${name}, undone: the pages there were`, difference(undone, before) === '', difference(undone, before))
    }
  }
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exitCode = failures === 0 ? 0 : 1
