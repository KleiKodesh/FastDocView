// Live check of page / section breaks in the paged view (no app): opens a file, shows every page at a small zoom, prints each
// page's first words (or "(blank)"), and compares them with the expected list when one is given.
//   node playwright/breaksCheck.mjs <file> ["first words of page 1|second|..."]
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const here = path.dirname(fileURLToPath(import.meta.url))
const repository = path.resolve(here, '../..')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const [file, expected] = process.argv.slice(2)
const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore' })
  for (let i = 0; i < 100 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
}
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch()
let failed = false
try {
  const page = await browser.newPage({ viewport: { width: 1000, height: process.env.PAGED_GO_TO ? 700 : 3000 } })
  // PAGED_CONSOLE=<prefix>: the page's console lines starting with it
  if (process.env.PAGED_CONSOLE) page.on('console', m => { if (m.text().startsWith(process.env.PAGED_CONSOLE)) console.log(m.text()) })
  page.on('pageerror', error => { console.log('page error', error.message); failed = true })
  await page.goto((vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`))
  await page.evaluate(f => window.__pagedViewTest.open(f), file)
  await page.evaluate(() => window.__pagedViewTest.setZoom(0.25))
  // PAGED_ARRANGEMENT="wrapped:odd" etc.: the same pages in rows (two-page spreads, wrapped)
  if (process.env.PAGED_ARRANGEMENT) await page.evaluate(([mode, spread]) => window.__pagedViewTest.setArrangement(mode, spread), process.env.PAGED_ARRANGEMENT.split(':'))
  await page.waitForTimeout(2500)
  // PAGED_SHOW_STORIES=1: each page also shows its header and footer text, "[header | footer]"; PAGED_FULL_TEXT=1: all of a page's text
  // PAGED_SHOW_NOTES=1: each page also shows its footnotes' text, "{notes}"
  const pages = await page.evaluate(([showStories, limit, showNotes]) => [...document.querySelectorAll('.paged-page')]
    .sort((a, b) => { const x = a.getBoundingClientRect(), y = b.getBoundingClientRect(); return x.top - y.top || x.left - y.left })
    .map(p => {
      const stories = showStories ? ` [${(p.querySelector('.paged-page-header')?.textContent ?? '').trim()} | ${(p.querySelector('.paged-page-footer')?.textContent ?? '').trim()}]` : ''
      if (p.classList.contains('paged-page-blank')) return '(blank)' + stories
      // only the text drawn on the page: the body's later columns (the next pages' content) sit outside the page box
      const box = p.getBoundingClientRect(), body = p.querySelector('.paged-page-body')
      if (!body) return ''
      // lines above the body's top (the part of a cut block shown on the page before) are clipped by the body, not the paper
      const clip = body.getBoundingClientRect()
      // a page repeating a table's header over a cut row clips the row's part from the page before (.paged-cut-rest)
      const hiddenAboveCut = (node, r) => {
        const rest = node.parentElement.closest('.paged-cut-rest')
        if (!rest) return false
        // the clip's piece on this page (it runs on into the next pages' columns, so its bounding box starts higher)
        const piece = [...rest.getClientRects()].find(c => r.left >= c.left - 1 && r.right <= c.right + 1)
        return piece !== undefined && r.bottom <= piece.top + 1
      }
      const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), range = document.createRange()
      let text = ''
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        range.selectNodeContents(node)
        const r = range.getBoundingClientRect()
        if (r.width > 0 && r.left >= box.left - 1 && r.right <= box.right + 1 && r.top < clip.bottom && r.bottom > clip.top + 1 && !hiddenAboveCut(node, r)) text += node.data + (node.parentElement.closest('p, td') ? ' ' : '')
      }
      return text.trim().replace(/\s+/g, ' ').slice(0, limit) + stories + (showNotes && p.querySelector('.paged-page-notes') ? ` {${[...p.querySelectorAll('.paged-note p')].map(note => note.textContent.trim()).join(', ')}}` : '')
    }), [!!process.env.PAGED_SHOW_STORIES, process.env.PAGED_FULL_TEXT ? 100000 : 40, !!process.env.PAGED_SHOW_NOTES])
  pages.forEach((text, i) => console.log(`  page ${i + 1}: ${text}`))
  // PAGED_SCREENSHOT=<file.png>: a picture of the pages, for a look by hand
  if (process.env.PAGED_SCREENSHOT) await page.screenshot({ path: process.env.PAGED_SCREENSHOT, fullPage: false })
  // PAGED_TOTAL=1: wait until the whole document is laid out and print the page count and timing (PAGED_TOTAL_SECONDS: the limit, 600)
  if (process.env.PAGED_TOTAL) {
    const began = Date.now()
    let state
    while (Date.now() - began < Number(process.env.PAGED_TOTAL_SECONDS ?? 600) * 1000) { state = await page.evaluate(() => window.__pagedViewTest.state()); if (state?.isComplete) break; await page.evaluate(() => window.__pagedViewTest.scrollBy(4000)); await page.waitForTimeout(250) }
    console.log('total', JSON.stringify({ pages: state?.estimatedTotalPages, isComplete: state?.isComplete, measuredPages: state?.measuredPages, pagesWithNotes: state?.pagesWithNotes, seconds: (Date.now() - began) / 1000 }))
  }
  // PAGED_PAGE_TEXTS=1 (with PAGED_TOTAL): every page's first words, one line each, "page n: words", by going to each page
  if (process.env.PAGED_PAGE_TEXTS) {
    await page.evaluate(() => window.__pagedViewTest.setZoom(1))
    // the total is re-read at every page: each page gone to is laid out, so the estimate settles into the count
    for (let n = 1; n <= (await page.evaluate(() => window.__pagedViewTest.pageInfo())).total; n++) {
      await page.evaluate(k => window.__pagedViewTest.goToPage(k), n)
      await page.waitForTimeout(150)
      const words = await page.evaluate(() => {
        // the page at the top of the view: its body text in reading order, as drawn on the page
        const top = [...document.querySelectorAll('.paged-page')].map(p => ({ p, r: p.getBoundingClientRect() }))
          .filter(x => x.r.bottom > 80).sort((a, b) => a.r.top - b.r.top)[0]
        if (!top) return ''
        if (top.p.classList.contains('paged-page-blank')) return '(blank)'
        const body = top.p.querySelector('.paged-page-body'), clip = body?.getBoundingClientRect()
        if (!body) return ''
        // the first line's first character: probed along the line from the reading start (right in right-to-left pages);
        // a paragraph's text node can run over several pages, so the caret position, not the node, gives the page's start
        const isRightToLeft = getComputedStyle(body).direction === 'rtl' || body.querySelector('[dir=rtl]') !== null
        let text = ''
        for (let dy = 4; dy < 60 && !text; dy += 6) {
          for (let step = 2; step < top.r.width - 2 && !text; step += 6) {
            const x = isRightToLeft ? top.r.right - step : top.r.left + step
            const caret = document.caretRangeFromPoint(x, clip.top + dy)
            if (!caret || caret.startContainer.nodeType !== Node.TEXT_NODE || !body.contains(caret.startContainer)) continue
            const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT)
            walker.currentNode = caret.startContainer
            text = caret.startContainer.data.slice(caret.startOffset)
            for (let node = walker.nextNode(); node && text.length < 60; node = walker.nextNode()) text += ' ' + node.data
          }
        }
        return text.replace(/\s+/g, ' ').trim().slice(0, 50)
      })
      console.log(`page ${n}: ${words}`)
    }
    console.log('pages', JSON.stringify(await page.evaluate(() => window.__pagedViewTest.pageInfo())))
  }
  // PAGED_PAGE_LINES=<n>[,<n>...]: each page's lines (words grouped by their line's top, in reading order), and the body's width
  for (const pageNumber of (process.env.PAGED_PAGE_LINES ?? '').split(',').map(Number).filter(n => n > 0)) {
    console.log('page lines', pageNumber)
    await page.evaluate(() => window.__pagedViewTest.setZoom(1))
    await page.evaluate(k => window.__pagedViewTest.goToPage(k), pageNumber)
    await page.waitForTimeout(1500)
    const lines = await page.evaluate(() => {
      const top = [...document.querySelectorAll('.paged-page')].map(p => ({ p, r: p.getBoundingClientRect() }))
        .filter(x => x.r.bottom > 80).sort((a, b) => a.r.top - b.r.top)[0]
      if (!top) return []
      const body = top.p.querySelector('.paged-page-body'), clip = body.getBoundingClientRect(), range = document.createRange()
      const rows = new Map()
      const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT)
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        for (const m of node.data.matchAll(/\S+/g)) {
          range.setStart(node, m.index); range.setEnd(node, m.index + m[0].length)
          const r = range.getBoundingClientRect()
          if (r.width === 0 || r.left < top.r.left || r.right > top.r.right || r.bottom <= clip.top + 1 || r.top >= clip.bottom) continue
          const key = Math.round(r.top)
          if (!rows.has(key)) rows.set(key, [])
          rows.get(key).push({ x: r.right, w: m[0] })
        }
      }
      return [`body width ${Math.round(clip.width)}px`, ...[...rows.entries()].sort((a, b) => a[0] - b[0])
        .map(([y, words]) => `${y - Math.round(top.r.top)}: ` + words.sort((a, b) => b.x - a.x).map(w => w.w).join(' '))]
    })
    for (const line of lines) console.log('line', line)
  }
  // PAGED_GO_TO=<n>: go to page n at full size and print the page shown at the top
  if (process.env.PAGED_GO_TO) {
    await page.evaluate(() => window.__pagedViewTest.setZoom(1))
    await page.evaluate(n => window.__pagedViewTest.goToPage(n), Number(process.env.PAGED_GO_TO))
    await page.waitForTimeout(800)
    console.log('go to page', process.env.PAGED_GO_TO, '->', JSON.stringify(await page.evaluate(() => window.__pagedViewTest.pageInfo())))
  }
  // PAGED_EVAL=<js expression>: printed as JSON, for a one-off look at the DOM
  if (process.env.PAGED_EVAL) console.log('eval', JSON.stringify(await page.evaluate(process.env.PAGED_EVAL)))
  // PAGED_SHOW_STARTS=1: where each measured page starts (block, offset, y0, ...)
  if (process.env.PAGED_SHOW_STARTS) console.log(JSON.stringify(await page.evaluate(() => window.__pagedViewTest.pageStarts())))
  if (expected) {
    const wanted = expected.split('|')
    const ok = wanted.length === pages.length && wanted.every((w, i) => pages[i].startsWith(w))
    console.log(ok ? 'ALL PASSED' : `FAIL: expected ${JSON.stringify(wanted)}`)
    if (!ok) failed = true
  }
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
process.exit(failed ? 1 : 0)
