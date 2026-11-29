// Live check: a tab's per-file view state (block position, the TOC's search / expanded headings / scroll) belongs to its file.
// The same file reopened in the tab - under another spelling of its path (case, slashes, . and ..) - comes back where it was
// left; another file opened in the tab starts fresh (top, no TOC state), and the first file opened after it starts fresh too
// (the tab holds one file's state). Per-tab state (zoom) is kept across files. DOM + the DEV hook, no screenshots.
//   node playwright/tabSwitchCheck.mjs <output folder>
import { chromium } from 'playwright'
import fs from 'node:fs'
import path from 'node:path'

const DEMO_URL = process.env.FASTDOCVIEW_DEMO_URL ?? `http://localhost:${process.env.FASTDOCVIEW_DEMO_PORT ?? 5189}/`
const folder = process.argv[2]
if (!folder) { console.error('usage: node playwright/tabSwitchCheck.mjs <output folder>'); process.exit(2) }

/** A web archive of `count` headed sections (enough blocks to scroll far from the top). */
function writeArchive(name, count) {
  const boundary = '----=_NextPart_01DB0000.00000006'
  const body = []
  for (let i = 0; i < count; i++) body.push(`<h2>Section ${name} ${i}</h2>`, `<p>${`Paragraph ${i} of ${name}. `.repeat(12)}</p>`)
  const file = path.resolve(folder, `tab-switch-${name}-v1.mht`)
  fs.writeFileSync(file, [`MIME-Version: 1.0`, `Content-Type: multipart/related; boundary="${boundary}"`, ``, `--${boundary}`,
    `Content-Location: file:///C:/tab-switch-${name}.htm`, `Content-Transfer-Encoding: 8bit`, `Content-Type: text/html; charset="us-ascii"`, ``,
    `<html>`, `<body>`, ...body, `</body>`, `</html>`, ``, `--${boundary}--`, ``].join('\r\n'))
  return file
}
const fileA = writeArchive('alpha', 150)
const fileB = writeArchive('beta', 150)
// fileA spelled another way: upper case, forward slashes, a "." and a "dir/.." segment
// (Windows resolves "." and ".." by the text, so the "dir/.." segment need not exist)
const fileAOther = `${path.dirname(fileA)}/./elsewhere/../${path.basename(fileA).toUpperCase()}`.replace(/\\/g, '/')

let failures = 0
const check = (ok, what) => { console.log(`  ${ok ? 'PASS' : 'FAIL'}  ${what}`); if (!ok) failures++ }
const step = text => console.log(`[${new Date().toLocaleTimeString()}] ${text}`)
const browser = await chromium.launch()
const page = await browser.newPage({ viewport: { width: 1200, height: 900 } })
const errors = []
page.on('console', m => { if (m.type() === 'error') errors.push(m.text().slice(0, 200)) })
page.on('pageerror', e => errors.push(String(e).slice(0, 200)))
const waitFor = (predicate, argument, timeout = 60_000) => page.waitForFunction(predicate, argument, { timeout, polling: 100 })
const state = () => page.evaluate(() => window.__fastDocViewTest.state())

async function open(file) {
  await page.evaluate(() => { window.__fastDocViewTestOld = window.__fastDocViewTest })
  await page.evaluate(p => window.__fastDocViewDemo.open(p), file)
  await waitFor(() => window.__fastDocViewTest && window.__fastDocViewTest !== window.__fastDocViewTestOld && !!window.__fastDocViewTest.state().documentId
    && window.__fastDocViewTest.state().isIndexComplete && !!window.__fastDocViewTest.state().firstVisible, null, 120_000)
  await page.waitForTimeout(500)
}

step(`open ${DEMO_URL}`)
await page.goto(DEMO_URL, { waitUntil: 'domcontentloaded' })
await waitFor(() => !!window.__fastDocViewDemo, null, 180_000)

step('file A: scroll to block 120, set the TOC state and the zoom')
await open(fileA)
await page.evaluate(() => window.__fastDocViewTest.scrollToBlock(120))
await waitFor(() => (window.__fastDocViewTest.state().firstVisible?.index ?? 0) >= 100, null, 20_000)
await page.evaluate(() => window.__fastDocViewTest.saveTocState({ searchQuery: 'Section alpha 7', scrollTop: 40 }))
await page.evaluate(() => window.__fastDocViewTest.setZoom(130))
// the position is saved when the scroller stops moving (a reader scroll fires moveend); give it time to land
await page.waitForTimeout(1500)
const leftAt = (await state()).firstVisible.index
console.log(`  A left at block ${leftAt}`)

step(`file A again, spelled ${fileAOther}`)
await open(fileAOther)
let s = await state()
check(Math.abs(s.firstVisible.index - leftAt) <= 1, `the same file under another spelling comes back at its block (${s.firstVisible.index}, left at ${leftAt})`)
check(s.tocState?.searchQuery === 'Section alpha 7', `the same file keeps its TOC state (${JSON.stringify(s.tocState)})`)

step('file B in the same tab: starts fresh')
await open(fileB)
s = await state()
check(s.firstVisible.index === 0 && s.firstVisible.offsetWithinRow === 0, `another file opens at its top (${JSON.stringify(s.firstVisible)})`)
check(s.tocState == null, `another file has no TOC state (${JSON.stringify(s.tocState)})`)
check(s.zoom === 130, `the zoom (per tab) is kept across files (${s.zoom})`)
await page.waitForTimeout(1500)

step('file A after B: the tab now holds B\'s state, so A starts fresh (B\'s stale fields never adopted)')
await open(fileA)
s = await state()
check(s.firstVisible.index === 0 && s.tocState == null, `A after B opens at its top with no TOC state (${JSON.stringify(s.firstVisible)}, ${JSON.stringify(s.tocState)})`)

check(errors.length === 0, `no console errors${errors.length ? ': ' + errors.slice(0, 3).join(' | ') : ''}`)
await browser.close()
for (const f of [fileA, fileB]) fs.rmSync(f, { force: true })
console.log(failures ? `${failures} FAILURE(S)` : 'ALL PASSED')
process.exit(failures ? 1 : 0)
