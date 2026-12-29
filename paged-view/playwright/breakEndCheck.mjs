// Page and column breaks at a paragraph's end, alone in it, two in a row, in a table cell: every line on exactly one page, and
// on the page LibreOffice has it on (its own PDF of each file; how a file is shown follows LibreOffice, NOTES.md). Files: test-data/paged-breaks/break-end-* (make-break-end-fixtures.py; every line is "L01"...).
//   node playwright/breakEndCheck.mjs [--tree <repository>] [name filter]
// --tree: the repository whose DevServer and paged view are run (a baseline checkout); the files are this repository's.
// A page's lines are read twice: as the view draws them one after the other from the top, and each page gone to on its own
// (laid out from its own start, no pass before it).
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import http from 'node:http'
import { createServer } from 'vite'

const here = path.dirname(fileURLToPath(import.meta.url))
const repository = path.resolve(here, '../..')
const argv = process.argv.slice(2)
const treeAt = argv.indexOf('--tree')
const tree = path.resolve(treeAt >= 0 ? argv.splice(treeAt, 2)[1] : repository)
const filter = argv[0] ?? ''
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'

// LibreOffice's pages (24.2, --convert-to pdf), and Word's the same (word-pdf.yml) but where DOCX says otherwise: its .doc and .rtf import counts every
// break, its .docx import only those with something between them (joinWaitingBreaks)
const PAGES = {
  one: 'L01 L02|L03 L04', alone: 'L01|L02 L03', two: 'L01 L02||L03 L04||L05||L06', cell: 'L01 L02 L03 L04 L05 L06|L07',
  column: 'L01 L02|L03 L04', columns: 'L01 L02|L03 L04', unstyled: 'L01 L02|L03 L04|L05', 'picture-first': '|L01 L02|L03', picture: 'L01|L02|L03 L04|L05', 'table-after': 'L01|L02 L03 L04', long: null, middle: 'L01|L02|L03',
  space: 'L01|L02|L03 L04|L05 L06', nikud: 'L01|L02 L03|L04 L05', tab: 'L01|L02|L03 L04', indent: 'L01|L02 L03|L04 L05',
  'two-start': '||L01 L02', 'two-middle': 'L01||L02 L03', mixed: 'L01||L02 L03||L04 L05||L06', leading: '|L01 L02||L03||L04',
  'start-one': '|L01 L02', 'section-start': 'L01|||L02 L03', field: 'L01 L02|L03 L04',
  blanks: 'L01|L02', 'rtl-space': 'L01|L02 L03', 'columns-page': 'L01|L02 L03|L04',
}
/** .docx in LibreOffice, where it differs from Word: PAGES has Word's (7, 3, 3, 7, 6 and 4 pages). */
const DOCX = {
  two: 'L01 L02|L03 L04|L05||L06', 'two-start': '|L01 L02', 'two-middle': 'L01|L02 L03', mixed: 'L01|L02 L03|L04 L05|L06', leading: '|L01 L02|L03|L04',
  'section-start': 'L01||L02 L03',
}
// an .odt column break where the page has one column: nothing (LibreOffice SwFlowFrame::IsColBreak, and its own PDF)
const EXCEPTIONS = {
  // a page break beside a column break: one in LibreOffice's .docx and .rtf; each counts in Word, and here in .doc and .rtf (LibreOffice's .doc: 'L01 L02 L03||L04 L05')
  // LibreOffice loses this one: after a table's last row its .rtf reader still takes the next paragraph for a table's (rtfdispatchsymbol.cxx
  // RTFKeyword::PAGE; the buffer is let go at that paragraph's end only), so L07 stays on page 1 there. Ours keeps the break, as Word and its .doc and .docx
  'break-end-cell-v1.rtf': 'L01 L02 L03 L04 L05 L06|L07',
  'break-end-columns-mixed-v1.docx': 'L01|L02 L03|L04 L05', 'break-end-columns-mixed-v1.doc': 'L01|L02 L03||L04 L05', 'break-end-columns-mixed-v1.rtf': 'L01|L02 L03||L04 L05',
  'break-end-column-v1.odt': 'L01 L02 L03 L04', 'break-end-space-v1.odt': 'L01|L02|L03 L04 L05 L06' }

const folder = path.join(repository, 'test-data/paged-breaks')
const files = fs.readdirSync(folder).filter(file => /^break-end-.*-v1\.(docx?|rtf|odt)$/.test(file) && file.includes(filter)).sort()
// the space over a page's first paragraph, in points under the top margin. .doc: hon-yosef.doc's heading, 16.8 before it less the 10 after the break's
// paragraph (LibreOffice frmtool.cxx lcl_PartiallyCollapseUpper; Word draws it 6.75 down)
const spaces = [
  ...['14', '15'].map(mode => ({ file: `break-space-${mode}-v1.docx`, first: '^S0[1-9]$', want: { S01: 0, S02: 0, S03: 0, S04: 0 } })),
  ...['14', '15'].map(mode => ({ file: `break-space-before-${mode}-v1.docx`, first: '^S0[1-9]$', want: { S01: 0, S02: 0, S03: 0, S04: 0, S05: 0 } })),
  { file: '../paged-real/hon-yosef.doc', first: '^אגב:$', want: { 'אגב:': 6.8 } },
].filter(one => one.file.includes(filter))
const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(tree, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(tree, 'FastDocView.DevServer'), stdio: 'ignore' })
  for (let i = 0; i < 100 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
}
const vite = await createServer({ configFile: path.join(tree, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})

/** The pages drawn now, top to bottom: the "Lnn" lines seen on each (inside its body's box). */
const drawnPages = () => [...document.querySelectorAll('.paged-page')].map(page => ({ page, top: page.getBoundingClientRect().top })).sort((a, b) => a.top - b.top).map(({ page, top }) => {
  const body = page.querySelector('.paged-page-body'), clip = body?.getBoundingClientRect(), paper = page.getBoundingClientRect(), lines = []
  if (body) {
    const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), range = document.createRange()
    for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const match of node.data.matchAll(/L\d\d/g)) {
      range.setStart(node, match.index); range.setEnd(node, match.index + 3)
      const box = range.getBoundingClientRect(), x = (box.left + box.right) / 2, y = (box.top + box.bottom) / 2
      if (box.width > 0 && x > paper.left && x < paper.right && y > clip.top && y < clip.bottom) lines.push(match[0])
    }
  }
  return { top, lines: lines.sort().join(' ') }
})

/**
 * The app also has the document's stylesheet in an @scope around its page (FastDocViewPage.vue scopedStylesheet), where it wins
 * over the view's own rules of the same specificity: the same is done here, before the view measures anything.
 */
const asTheApp = () => new MutationObserver((_, observer) => {
  const own = document.querySelector('#pages .paged-view > style')
  if (!own) return
  observer.disconnect()
  const style = document.createElement('style')
  style.textContent = `@scope (#pages) {\n${own.textContent.slice(0, own.textContent.indexOf('.paged-block { display: flow-root; }'))}\n}`
  document.head.append(style)
}).observe(document, { childList: true, subtree: true })

let failures = 0
try {
  for (const file of files) {
    const page = await browser.newPage({ viewport: { width: 1000, height: 3200 } })
    const errors = []
    page.on('pageerror', error => errors.push(error.message))
    await page.addInitScript(asTheApp)
    await page.goto(vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`)
    await page.evaluate(f => window.__pagedViewTest.open(f), path.join(folder, file))
    await page.evaluate(() => window.__pagedViewTest.setZoom(0.25))
    // laid out to its end; a layout that repeats a page without end is caught by the count
    let state
    for (let i = 0; i < 100; i++) { state = await page.evaluate(() => window.__pagedViewTest.state()); if (state?.isComplete || state?.isStalled || state?.estimatedTotalPages > 50) break; await page.waitForTimeout(100) }
    // drawn and still: the same twice
    let shown = null
    for (let i = 0; i < 40; i++) { const now = await page.evaluate(drawnPages); if (JSON.stringify(now) === JSON.stringify(shown)) break; shown = now; await page.waitForTimeout(150) }
    const pages = shown.map(one => one.lines)
    // each page on its own, at full size
    await page.setViewportSize({ width: 1000, height: 700 })
    await page.evaluate(() => window.__pagedViewTest.setZoom(1))
    const alone = []
    for (let n = 1; n <= pages.length; n++) {
      await page.evaluate(k => window.__pagedViewTest.goToPage(k), n)
      await page.waitForTimeout(250)
      const drawn = await page.evaluate(drawnPages), at = drawn.reduce((best, one, i) => Math.abs(one.top) < Math.abs(drawn[best].top) ? i : best, 0)
      alone.push(drawn[at]?.lines ?? '')
    }
    const name = /^break-end-(.*)-v1/.exec(file)[1]
    // right to left, the space that begins the text after the break stands at the line's start, its right end (as after a break with
    // no run around it), not left of the word
    let space = null
    if (name === 'rtl-space') {
      await page.evaluate(() => window.__pagedViewTest.goToPage(2)); await page.waitForTimeout(250)
      space = await page.evaluate(() => { for (const body of document.querySelectorAll('.paged-page-body')) {
        const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), range = document.createRange(), clip = body.getBoundingClientRect()
        for (let node = walker.nextNode(); node; node = walker.nextNode()) { const at = node.data.indexOf('L02'); if (at < 0) continue
          range.setStart(node, at); range.setEnd(node, at + 3); const box = range.getBoundingClientRect()
          if (box.left > clip.left - 1 && box.right < clip.right + 1 && box.top > clip.top - 1 && box.top < clip.bottom) return clip.right - box.right }
      } return null })
    }
    const want = EXCEPTIONS[file] ?? (file.endsWith('.docx') ? DOCX[name] : undefined) ?? PAGES[name]
    if (want === undefined) { failures++; console.log(`FAIL ${file}: no pages to compare with (null in PAGES: not compared on purpose)`); await page.close(); continue }
    const all = pages.join(' ').split(' ').filter(Boolean), once = new Set(all)
    const last = Math.max(...(want ?? 'L04').match(/\d\d/g).map(Number))
    const missing = Array.from({ length: last }, (_, i) => `L${String(i + 1).padStart(2, '0')}`).filter(line => !once.has(line))
    const twice = [...once].filter(line => all.filter(one => one === line).length > 1)
    const problems = [
      missing.length > 0 && `on no page: ${missing.join(' ')}`, twice.length > 0 && `on more than one page: ${twice.join(' ')}`,
      state?.isComplete !== true && `not laid out to its end (${state?.estimatedTotalPages} pages)`,
      state?.isComplete === true && state.estimatedTotalPages !== pages.length && `the page count says ${state.estimatedTotalPages}`,
      want != null && pages.join('|') !== want && `want ${want}`,
      alone.join('|') !== pages.join('|') && `gone to one by one: ${alone.join('|')}`, errors.length > 0 && errors[0],
      name === 'rtl-space' && !(space > 2 && space < 10) && `the space before L02 is not at the line's start: ${space} px`,
    ].filter(Boolean)
    if (problems.length > 0) failures++
    console.log(`${problems.length > 0 ? 'FAIL' : 'ok  '} ${file}: ${pages.join('|')}${problems.map(problem => `\n       ${problem}`).join('')}`)
    await page.close()
  }
  // the space a page's first paragraph has over it, after a paragraph of a break alone (break-space-*, make-break-space-fixtures.py): none in a .docx,
  // whatever its own space before and the space after the break's (LibreOffice DomainMapper.cxx lcl_startParagraphGroup, and its own PDF)
  for (const { file, first, want } of spaces) {
    const page = await browser.newPage({ viewport: { width: 1000, height: 6000 } })
    await page.addInitScript(asTheApp)
    await page.goto(vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`)
    await page.evaluate(f => window.__pagedViewTest.open(f), path.join(folder, file))
    await page.evaluate(() => window.__pagedViewTest.setZoom(1))
    const read = () => page.evaluate(first => Object.fromEntries([...document.querySelectorAll('.paged-page-body')].flatMap(body => [...body.querySelectorAll('.paged-block > *')].filter(p => new RegExp(first).test(p.textContent.trim()))
      .map(p => [p.textContent.trim(), (p.getBoundingClientRect().top - body.getBoundingClientRect().top) * 0.75])).sort((a, b) => a[0] < b[0] ? -1 : 1)), first)
    let shown = {}
    for (let i = 0; i < 80; i++) { const now = await read(); if (JSON.stringify(now) === JSON.stringify(shown) && Object.keys(now).length === Object.keys(want).length) break; shown = now; await page.waitForTimeout(250) }
    const isRight = Object.keys(shown).length === Object.keys(want).length && Object.entries(want).every(([name, points]) => Math.abs(shown[name] - points) < 0.2)
    if (!isRight) failures++
    console.log(`${isRight ? 'ok  ' : 'FAIL'} ${path.basename(file)}: points under the top margin ${Object.values(shown).map(points => points.toFixed(2)).join(', ')}; want ${Object.values(want).join(', ')}`)
    await page.close()
  }
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
console.log(failures === 0 && files.length + spaces.length > 0 ? `ALL PASSED (${files.length + spaces.length} files)` : `${failures} of ${files.length + spaces.length} FAILED`)
process.exit(failures === 0 && files.length + spaces.length > 0 ? 0 : 1)
