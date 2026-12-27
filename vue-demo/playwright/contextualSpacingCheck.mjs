// The space between paragraphs under contextual spacing in the app's FastDocView page, measured in the DOM:
//   node playwright/contextualSpacingCheck.mjs [--write <folder>]
// (npm run dev first). test-data/paged-spacing/contextual-spacing-v1.docx and -add-v1.docx (make-contextual-spacing-fixture.py): every line is 20 pt,
// so the space between two is the distance of their lines less 20 pt. Checked: no line lies over the one before it, and between two paragraphs of a
// style that both have the setting there is no space (LibreOffice: flowfrm.cxx SwFlowFrame::CalcUpperSpace). --write: [word, 1, points down the page] of each file as JSON.
import { chromium } from 'playwright'
import { writeFileSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const DEMO_URL = process.env.FASTDOCVIEW_DEMO_URL ?? `http://localhost:${process.env.FASTDOCVIEW_DEMO_PORT ?? 5189}/`
const samples = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../../test-data/paged-spacing')
const folder = process.argv[2] === '--write' ? process.argv[3] : null
const together = ['samesmallboth', 'samelargeboth', 'unequalzero', 'unequalmore', 'unequalless', 'three', 'lastout', 'bystyle', 'bystylespaced', 'nostyle', 'normalnamed',
  'autoboth', 'list', 'listauto', 'box', 'cellboth']
let failures = 0
const check = (ok, what) => { console.log(`${ok ? 'PASS' : 'FAIL'}  ${what}`); if (!ok) failures++ }
const browser = await chromium.launch()
const page = await browser.newPage({ viewport: { width: 1100, height: 14000 } })
await page.goto(DEMO_URL, { waitUntil: 'domcontentloaded' })
await page.waitForFunction(() => !!window.__fastDocViewDemo, null, { timeout: 60_000 })
for (const name of ['contextual-spacing-v1', 'contextual-spacing-add-v1']) {
  await page.evaluate(p => window.__fastDocViewDemo.open(p, { rebuildIndex: true }), path.join(samples, name + '.docx'))
  // the page opens in its Pages view: the continuous one is asked for
  await page.waitForFunction(name => document.body.innerText.includes(name + '.docx:') && window.__fastDocViewTest?.state?.()?.isIndexComplete, name, { timeout: 15_000 })
  await page.evaluate(() => window.__fastDocViewTest.setPagesView(false))
  await page.waitForFunction(() => [...document.querySelectorAll('.windowed-scroller-viewport .word-document')].some(e => e.textContent.trim() === 'emptyT'), null, { timeout: 15_000 })
  const lines = await page.evaluate(() => {
    const viewport = document.querySelector('.windowed-scroller-viewport')
    const walker = document.createTreeWalker(viewport, NodeFilter.SHOW_TEXT), range = document.createRange(), found = []
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (!/^[a-z]+[A-Z]$/.test(node.data)) continue
      range.selectNodeContents(node)
      const r = range.getBoundingClientRect()
      found.push([node.data, 1, (r.top + r.bottom) / 2])
    }
    const first = [...viewport.querySelectorAll('p')].find(p => p.textContent === found[0][0])
    const scale = 20 / first.getBoundingClientRect().height      // the page's zoom
    return found.map(([text, sheet, y]) => [text, sheet, y * scale])
  })
  if (folder) writeFileSync(path.join(folder, name + '.ours.json'), JSON.stringify(lines))
  // (the two cells of a row stand side by side)
  const over = lines.slice(1).map(([word, , y], i) => [word, y - lines[i][2] - 20]).filter(([word, space]) => space < -0.5 && !/^across.*B$/.test(word))
  check(lines.length > 250 && over.length === 0, `${name}: ${lines.length} lines, none over the one before it ${over.map(([word, space]) => `${word} ${space.toFixed(1)}`).join(', ')}`)
  const at = new Map(lines.map(([word, , y]) => [word, y]))
  const apart = together.map(one => [one, at.get(one + 'B') - at.get(one + 'A') - 20]).filter(([, space]) => !(Math.abs(space) < 0.6))
  check(apart.length === 0, `${name}: ${together.length} pairs with no space between them ${apart.map(([one, space]) => `${one} ${space.toFixed(1)}`).join(', ')}`)
}
await browser.close()
process.exit(failures ? 1 : 0)
