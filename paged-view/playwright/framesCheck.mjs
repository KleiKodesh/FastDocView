// Framed paragraphs (w:framePr) in headers and footers stand where Word puts them, and the body begins where Word has it: scripts/make-frame-cases.py against
// frames-word.json (Word's own print of the same files; scripts/word-frame-places.py). Within a pixel.
//   node playwright/framesCheck.mjs <folder of make-frame-cases.py> [case]        (a DevServer is up)
//   node playwright/framesCheck.mjs <folder of .doc or .rtf> <table>              the same documents as Word saved them (scripts/word-frame-formats-probe.ps1)
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import { existsSync, readFileSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
const here = path.dirname(fileURLToPath(import.meta.url)), [folder, argument] = process.argv.slice(2)
const table = argument?.endsWith('.json') ? path.resolve(argument) : path.join(here, 'frames-word.json'), only = argument?.endsWith('.json') ? undefined : argument, extension = /frames-word-(\w+)\.json$/.exec(table)?.[1] ?? 'docx'
// Not as Word, on purpose: what differs, and why
const DIFFERS = Object.fromEntries(Object.entries(JSON.parse(readFileSync(path.join(here, 'frames-differ.json'), 'utf8'))).flatMap(([why, names]) => names.map((name) => [name, why])))
const PDF_TOP = 2.7                                                                    // a word's top in the PDF, below its line's
const server = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), root: path.join(here, '../demo'), logLevel: 'error' })
await server.listen()
const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})
const page = await browser.newPage({ viewport: { width: 1000, height: 1300 } })
await page.goto(server.resolvedUrls.local[0])
let failed = 0, passed = 0, known = 0, absent = 0
for (const [name, word] of Object.entries(JSON.parse(readFileSync(table, 'utf8')))) {
  if (only && name !== only) continue
  const [document, number] = name.split('#'), file = path.resolve(folder, `${document}.${extension}`)
  if (!existsSync(file)) { if (extension === 'docx') { console.log(`MISSING ${name}`); failed++ } else absent++; continue }      // (test-data/word-frames holds some of the .doc and .rtf)
  await page.evaluate((f) => window.__pagedViewTest.open(f), file)
  await page.evaluate(() => window.__pagedViewTest.setZoom(1))
  for (let i = 0; i < 400 && !(await page.evaluate(() => window.__pagedViewTest.state()?.isComplete)); i++) await page.waitForTimeout(25)
  await page.waitForTimeout(100)
  if (number) { await page.evaluate(() => window.__pagedViewTest.goToPage(1)); await page.waitForTimeout(300) }
  const ours = await page.evaluate((nth) => {
    const papers = [...document.querySelectorAll('.paged-page')].sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top)
    const paper = papers.find((p) => !nth || parseInt(p.dataset.number) === nth) ?? papers[0], at = paper.getBoundingClientRect(), found = {}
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
  }, Number(number ?? 0))
  const wrong = []
  if (/^v-/.test(name) && !(ours.FRAME1?.[1] > 0 && ours.FRAME1[1] < 260 && ours.FRAME1[2] < 610)) wrong.push('the turned text is not at its place')
  if (name.startsWith('b-')) {      // in the body a frame is a block of its own in the text: its side and its width alone are Word's
    for (const [what, left, , right] of word.filter(([what]) => what.startsWith('FRAME'))) {
      const mine = ours[what]
      if (!mine) wrong.push(`${what} is not there`)
      else if (Math.abs(mine[0] - left) > 0.8 || Math.abs(mine[2] - right) > 1.5 && name !== 'b-same-three-wide') wrong.push(`${what} ${(mine[0] - left).toFixed(1)}, ${(mine[2] - right).toFixed(1)} pt off Word's ${left} - ${right}`)
    }
    word.length = 0
  }
  if (ours.over && !name.endsWith('wrap-none') && extension === 'docx' && !/^(m|e14|fm14|t14|u14)/.test(name))      // (before mode 15 it does in Word too)
    wrong.push('text runs under the frame')
  for (const [what, left, top, right] of word) {
    const mine = ours[what]
    if (!mine) { wrong.push(`${what} is not there`); continue }
    const dx = mine[0] - left, dy = mine[1] - (top - PDF_TOP), width = right ? mine[2] - mine[0] - (right - left) : 0
    if (/^v-(up|down)/.test(name) && !(name === 'v-down-left' && extension === 'rtf') && what.startsWith('FRAME')) {      // turned text: its line box stands higher than the PDF's across the line, up to 1.6 pt otherwise than Word's lines, which are 0.4 pt apart from ours
      const across = name.startsWith('v-up') ? mine[0] - (left - PDF_TOP) : mine[2] - (right + PDF_TOP), along = mine[1] - top
      if (Math.abs(across) > 1.6 || Math.abs(along) > 0.8) wrong.push(`${what} ${across.toFixed(1)}, ${along.toFixed(1)} pt off Word's ${left}, ${top}`)
      continue
    }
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
  const reason = DIFFERS[name] ?? DIFFERS[`${extension}:${name}`] ?? (name === 'v-up-high' && parseInt(browser.version()) < 132 ? 'upward text (writing-mode: sideways-lr) needs Chromium 132' : undefined)
  if (wrong.length === 0 && !reason) passed++
  else if (wrong.length > 0 && reason) { known++; console.log(`differs ${name}: ${wrong.join('; ')} - ${reason}`) }
  else { failed++; console.log(wrong.length ? `FAILED ${name}: ${wrong.join('; ')}` : `FAILED ${name}: as Word now, but frames-differ.json says: ${reason}`) }
}
console.log(`framesCheck: ${passed} as Word, ${known} differ as told, ${failed} failed${absent ? `, ${absent} not in the folder` : ''}`)
await browser.close()
await server.close()
process.exit(failed || passed === 0 ? 1 : 0)
