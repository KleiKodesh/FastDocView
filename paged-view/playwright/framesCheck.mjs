// Framed paragraphs (w:framePr) in headers and footers stand where Word puts them, and the body begins where Word has it: scripts/make-frame-cases.py against
// frames-word.json (Word's own print of the same files; scripts/word-frame-places.py). Within a pixel.
//   node playwright/framesCheck.mjs <folder of make-frame-cases.py> [case]        (a DevServer is up)
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { existsSync, readFileSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
const here = path.dirname(fileURLToPath(import.meta.url)), [folder, only] = process.argv.slice(2)
// Not as Word, on purpose: what differs, and why
const DIFFERS = JSON.parse(readFileSync(path.join(here, 'frames-differ.json'), 'utf8'))
const PDF_TOP = 2.7                                                                    // a word's top in the PDF, below its line's
const server = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), root: path.join(here, '../demo'), logLevel: 'error' })
await server.listen()
const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})
const page = await browser.newPage({ viewport: { width: 1000, height: 1300 } })
await page.goto(server.resolvedUrls.local[0])
let failed = 0, passed = 0, known = 0
for (const [name, word] of Object.entries(JSON.parse(readFileSync(path.join(here, 'frames-word.json'), 'utf8')))) {
  if (name.startsWith('b-') || only && name !== only) continue
  const file = path.resolve(folder, `${name}.docx`)
  if (!existsSync(file)) { console.log(`MISSING ${name}`); failed++; continue }
  await page.evaluate((f) => window.__pagedViewTest.open(f), file)
  await page.evaluate(() => window.__pagedViewTest.setZoom(1))
  for (let i = 0; i < 400 && !(await page.evaluate(() => window.__pagedViewTest.state()?.isComplete)); i++) await page.waitForTimeout(25)
  await page.waitForTimeout(100)
  const ours = await page.evaluate(() => {
    const paper = document.querySelector('.paged-page'), at = paper.getBoundingClientRect(), found = {}
    const walker = document.createTreeWalker(paper, NodeFilter.SHOW_TEXT), range = document.createRange(), frames = []
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const word = /^\s*(FRAME\d|text|BODY)/.exec(node.data)?.[1]
      if (!word || found[word]) continue
      range.selectNodeContents(node)
      const all = [...range.getClientRects()].filter((r) => r.width > 1), line = all.filter((r) => Math.abs(r.top - all[0].top) < 3)
      found[word] = [(Math.min(...line.map((r) => r.left)) - at.left) * 0.75, (all[0].top - at.top) * 0.75, (Math.max(...line.map((r) => r.right)) - at.left) * 0.75]
      if (word.startsWith('FRAME')) frames.push(node, ...line)
    }
    // text drawn over a frame's
    const under = document.createTreeWalker(paper, NodeFilter.SHOW_TEXT)
    for (let node = under.nextNode(); node; node = under.nextNode()) {
      if (frames.includes(node)) continue
      range.selectNodeContents(node)
      for (const r of range.getClientRects()) for (const f of frames) if (f.right && r.width > 1 && Math.min(f.right, r.right) - Math.max(f.left, r.left) > 1 && Math.min(f.bottom, r.bottom) - Math.max(f.top, r.top) > 3) found.over = true
    }
    return found
  })
  const wrong = []
  if (ours.over && !name.endsWith('wrap-none')) wrong.push('text runs under the frame')
  for (const [what, left, top, right] of word) {
    const mine = ours[what]
    if (!mine) { wrong.push(`${what} is not there`); continue }
    const dx = mine[0] - left, dy = mine[1] - (top - PDF_TOP), width = right ? mine[2] - mine[0] - (right - left) : 0
    if (Math.abs(dx) > 0.8 || Math.abs(dy) > 0.8 || Math.abs(width) > 1 && name !== 'h-same-three-wide') wrong.push(`${what} ${dx.toFixed(1)}, ${dy.toFixed(1)} pt off Word's ${left}, ${top}`)
  }
  // a page number that grows when the fields are filled: still one line, at its side
  if (['h-around', 'h-around-right', 'h-around-center', 'rb-page-right'].includes(name)) {
    const grown = await page.evaluate(() => {
      const paper = document.querySelector('.paged-page'), walker = document.createTreeWalker(paper, NodeFilter.SHOW_TEXT), range = document.createRange(), at = paper.getBoundingClientRect().left
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (!node.data.includes('FRAME1')) continue
        range.selectNodeContents(node)
        const before = range.getBoundingClientRect()
        node.data = 'FRAME1000'
        range.selectNodeContents(node)
        const after = range.getBoundingClientRect()
        return [before.left, before.right, before.height, after.left, after.right, after.height].map((v, i) => (i % 3 === 2 ? v : v - at))
      }
    })
    const still = { 'h-around': grown[3] - grown[0], 'h-around-right': grown[4] - grown[1], 'h-around-center': grown[3] + grown[4] - grown[0] - grown[1], 'rb-page-right': grown[3] - grown[0] }[name]
    if (Math.abs(still) > 0.6 || Math.abs(grown[5] - grown[2]) > 0.6 || grown[4] - grown[3] < grown[1] - grown[0] + 10) wrong.push(`a longer number: ${grown.map((v) => v.toFixed(1)).join(' ')}`)
  }
  const reason = DIFFERS[name]
  if (wrong.length === 0 && !reason) passed++
  else if (wrong.length > 0 && reason) { known++; console.log(`differs ${name}: ${wrong.join('; ')} - ${reason}`) }
  else { failed++; console.log(wrong.length ? `FAILED ${name}: ${wrong.join('; ')}` : `FAILED ${name}: as Word now, but frames-differ.json says: ${reason}`) }
}
console.log(`framesCheck: ${passed} as Word, ${known} differ as told, ${failed} failed`)
await browser.close()
await server.close()
process.exit(failed ? 1 : 0)
