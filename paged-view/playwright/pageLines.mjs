// Where the Pages view puts the lines of documents: for the question why it has more pages than Word (NOTES.md "Why more pages than Word").
//   node playwright/pageLines.mjs <docx>...        (a DevServer is up; PAGED_CHROMIUM: another browser)
// PAGES <file> <pages>;  PAGE <file> <page> body <top> <height> header <bottom of its text> footer <top of its text>;  LINE <file> <block> <letter> <page> <top> <height>, all in points from
// the paper's top; a line's top is its first letter's box, not the line's. An empty paragraph: letter -1.
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
const here = path.dirname(fileURLToPath(import.meta.url))
const server = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), root: path.join(here, '../demo'), logLevel: 'error' })
await server.listen()
const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})
const page = await browser.newPage({ viewport: { width: 1000, height: 1300 } })
await page.goto(server.resolvedUrls.local[0])
for (const file of process.argv.slice(2)) {
  const name = path.basename(file, '.docx')
  await page.evaluate((f) => window.__pagedViewTest.open(f), path.resolve(file))
  await page.evaluate(() => window.__pagedViewTest.setZoom(1))
  for (let i = 0; i < 400 && !(await page.evaluate(() => window.__pagedViewTest.state()?.isComplete)); i++) await page.waitForTimeout(50)
  const count = (await page.evaluate(() => window.__pagedViewTest.pageStarts())).length
  console.log(`PAGES ${name} ${count}`)
  for (let n = 1; n <= count; n++) {
    await page.evaluate((k) => window.__pagedViewTest.goToPage(k), n)
    await page.waitForTimeout(250)
    const found = await page.evaluate((n) => {
      const start = window.__pagedViewTest.pageStarts()[n - 1]
      const paper = [...document.querySelectorAll('.paged-page')].find((one) => Number(one.dataset.block) === start.block && Number(one.dataset.offset) === start.offset)
      if (!paper) return null
      const at = paper.getBoundingClientRect(), pt = (px) => (px * 0.75).toFixed(2)
      const body = paper.querySelector('.paged-page-body').getBoundingClientRect()
      const textOf = (selector) => { const all = [...paper.querySelectorAll(selector)].flatMap((one) => { const r = document.createRange(); r.selectNodeContents(one); return [...r.getClientRects()] }).filter((r) => r.height > 0); return all }
      const header = textOf('.paged-page-header'), footer = textOf('.paged-page-footer')
      const lines = []
      for (const block of paper.querySelectorAll('.paged-page-body .paged-block')) {
        const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT), range = document.createRange()
        let letter = 0, last = null
        const index = block.dataset.block ?? block.dataset.index, before = lines.length
        for (let node = walker.nextNode(); node; node = walker.nextNode()) for (let i = 0; i < node.data.length; i++, letter++) {
          range.setStart(node, i); range.setEnd(node, i + 1)
          const r = range.getClientRects()[0]
          if (!r || !r.width || r.top < body.top - 2 || r.bottom > body.bottom + 4 || (r.left + r.right) / 2 < body.left || (r.left + r.right) / 2 > body.right) continue      // (the paragraph's part on another page lies beside this one)
          const middle = (r.top + r.bottom) / 2
          if (last === null || middle > last + 6) { lines.push([index, letter, n, pt(r.top - at.top), pt(r.height)]); last = middle }
        }
        if (lines.length === before) { const r = block.getBoundingClientRect(); if (!letter && (r.left + r.right) / 2 > body.left && (r.left + r.right) / 2 < body.right) lines.push([index, -1, n, pt(r.top - at.top), pt(r.height)]) }
      }
      return { body: [pt(body.top - at.top), pt(body.height)], header: header.length ? pt(Math.max(...header.map((r) => r.bottom)) - at.top) : '-', footer: footer.length ? pt(Math.min(...footer.map((r) => r.top)) - at.top) : '-', paper: pt(at.height), lines }
    }, n)
    if (!found) { console.log(`PAGE ${name} ${n} not drawn`); continue }
    console.log(`PAGE ${name} ${n} of ${found.paper} body ${found.body.join(' ')} header ${found.header} footer ${found.footer}`)
    for (const line of found.lines) console.log(`LINE ${name} ${line.join(' ')}`)
  }
}
await browser.close()
await server.close()
