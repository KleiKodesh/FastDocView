/* Objects the text runs through and objects placed by the page's areas (pagedView.ts placeOnPage, pagedHeaders.ts placeAcross), in .odt, .rtf, .doc and .docx files:
 *  - each that the text runs through is drawn on one page, once, and takes no room in the text; its corner is where the file puts it: from the page, its margins, the column or the paragraph. The corners
 *    are LibreOffice's: soffice 24.2.7's PDF has the picture, or the first word of the object, within 5 pt of ours (an empty shape: by the file alone);
 *  - the caret at the beginning of the text after a page break, with such an object at the break: Home (from the letter, and from the paragraph right behind the break, as the app's editor sets it), End and Home, Up or Down onto that line and Home leave it behind the break, on the page and in the
 *    block's own HTML (the continuous view's);
 *  - those in lines of their own, placed across from the page, its margin or their column, in a page's second newspaper column: their left sides are LibreOffice's.
 * node playwright/objectPlacesCheck.mjs [--only <part of a name>]; PAGED_VIEW_BROWSER: another Chromium. */
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { spawn } from 'node:child_process'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const repository = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..'), data = path.join(repository, 'test-data'), writer = 'libreoffice/sw/qa/'
const at = process.argv.indexOf('--only'), only = at < 0 ? '' : process.argv[at + 1]
const BESIDE_BREAK = 'paged-float/through-beside-break-v1.docx'
/** `count`: how many the file has; `corners`: [page, left, top] in pt of the paper, of those whose place does not go by the text's letters. */
const PLACED = [
  { file: 'apache-tika/testWORD_2006ml.doc', count: 6, corners: [[1, 269.3, 19.8], [1, 278.4, 19.8], [1, 278.4, 546.5]] },
  { file: writer + 'extras/layout/data/tdf117187.odt', count: 1, corners: [[1, 346, 147.5]] },
  { file: writer + 'extras/layout/data/tdf122607_leerzeile.odt', count: 4, corners: [[1, 68.1, 48.2], [1, 68.1, 134.7], [1, 132.4, 65.2], [1, 414.6, 62.4]] },
  { file: writer + 'extras/layout/data/tdf137185.odt', count: 1, corners: [[1, 97.8, 169.3]] },
  { file: writer + 'writerfilter/filters-test/data/pass/TCI-TN65GP-DDRHDLL-partial.rtf', count: 6, corners: [[1, 64.1, 118.1], [1, 64, 165.6], [1, 64, 461.5], [1, 253, 165.6]] },
  // from the paragraph, over its space before (56.7 pt), aligned in the column or not; behind a page break that opens the paragraph
  { file: writer + 'extras/ooxmlexport/data/tdf160049_anchorMargin15.docx', count: 5, corners: [[1, 72, 89.8], [2, 229.7, 89.8], [3, 150.8, 89.8], [4, 72, 89.8], [5, 72, 89.8]] },
  { file: writer + 'extras/ww8export/data/tdf160049_anchorMargin.doc', count: 1, corners: [[1, 72, 89.8]] },
  // behind the page break that opens the paragraph, and before one: on the page of the text after it, as in LibreOffice (scripts/make-object-behind-break-fixture.py)
  { file: BESIDE_BREAK, count: 3, corners: [[2, 272, 72], [3, 272, 72], [4, 272, 72]] },
  // past the paper's edge: moved onto it (.odt)
  { file: writer + 'extras/odfimport/data/tdf116195.odt', count: 1, corners: [[1, 0, 0]] },
  // one from the paragraph and one from the character, over the whole page
  { file: writer + 'extras/ww8export/data/tdf132094_transparentPageImage.doc', count: 2, corners: [[1, 35.5, 35.5], [1, 35.5, 35.5]] },
  { file: writer + 'uitest/data/tdf122449.odt', count: 1, corners: [[1, 120.3, 89.7]] },
  // 285 lines, 18 of them upright and 0 wide
  { file: writer + 'extras/rtfexport/data/tdf133437.rtf', count: 285 },
]
// margin + 60, margin + 300, page + 300, margin right, page centre, column + 40, left margin + 5 (pt; soffice 24.2.7's PDF, to half a point)
const ACROSS = { file: 'paged-float/across-from-page-v1.docx', lefts: [110, 350, 300, 465.5, 258, 348, 5] }

const port = Number(process.env.PAGED_VIEW_DEMO_PORT ?? 6056), devUrl = process.env.FASTDOCVIEW_DEV_URL ?? `http://127.0.0.1:${port - 100}`
Object.assign(process.env, { FASTDOCVIEW_DEV_URL: devUrl, PAGED_VIEW_DEMO_PORT: String(port) })
const server = spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore', env: process.env })
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
let failed = 0
const tell = (name, fault) => { if (fault) failed++; console.log(`${fault ? 'FAIL' : 'PASS'} ${name}${fault ? ': ' + fault : ''}`) }

/** The objects placed on the pages, page after page: [page, left, top] in pt of the paper. */
const readPlaced = async () => {
  const pages = window.__pagedViewTest.pageStarts().length, seen = new Set(), found = []
  for (let n = 1; n <= pages; n++) {
    window.__pagedViewTest.goToPage(n)
    let was = ''
    for (let i = 0; i < 80; i++) {
      await new Promise(resolve => setTimeout(resolve, 25))
      const now = [...document.querySelectorAll('.paged-page')].map(page => page.dataset.pageKey + page.className).join('|')
      if (now === was && !now.includes('paged-page-loading')) break
      was = now
    }
    for (const page of [...document.querySelectorAll('.paged-page:not(.paged-page-loading)')].sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top)) {
      if (seen.has(page.dataset.pageKey)) continue
      seen.add(page.dataset.pageKey)
      const paper = page.getBoundingClientRect(), pt = paper.width / (page.offsetWidth * 0.75)
      for (const object of page.querySelectorAll('.paged-on-page')) { const box = object.getBoundingClientRect(); found.push([seen.size, (box.left - paper.left) / pt, (box.top - paper.top) / pt]) }
    }
  }
  return { found, pages, seen: seen.size }
}

try {
  await vite.listen()
  for (let tries = 0; tries < 100; tries++) { try { await fetch(devUrl); break } catch { await new Promise(resolve => setTimeout(resolve, 100)) } }
  const browser = await chromium.launch({ executablePath: process.env.PAGED_VIEW_BROWSER, args: ['--no-sandbox'] }), page = await browser.newPage({ viewport: { width: 1000, height: 1300 } })
  await page.goto(vite.resolvedUrls.local[0])
  const open = async file => { await page.evaluate(file => window.__pagedViewTest.open(file), path.join(data, file)); await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete); await page.waitForTimeout(250) }
  for (const { file, count, corners } of PLACED.filter(one => one.file.includes(only))) {
    await open(file)
    const { found, pages, seen } = await page.evaluate(readPlaced)
    const text = list => list.map(one => one.map(value => Math.round(value * 10) / 10).join(' ')).join(', ')
    const left = [...found], isOff = corners?.some(corner => { const at = left.findIndex(one => one[0] === corner[0] && Math.abs(one[1] - corner[1]) <= 1 && Math.abs(one[2] - corner[2]) <= 1); if (at >= 0) left.splice(at, 1); return at < 0 })
    tell(path.basename(file), seen !== pages ? `${seen} pages drawn of ${pages}` : found.length !== count ? `${found.length} objects drawn, ${count} in the file` : isOff ? `they stand at ${text(found)}, not ${text(corners)}` : null)
  }
  if (ACROSS.file.includes(only)) {
    await open(ACROSS.file)
    const lefts = await page.evaluate(() => { const paper = document.querySelector('.paged-page').getBoundingClientRect(); return [...document.querySelectorAll('.paged-page .word-picture')].map(one => Math.round((one.getBoundingClientRect().left - paper.left) / paper.width * 5950) / 10) })
    tell(path.basename(ACROSS.file), lefts.length === ACROSS.lefts.length && lefts.every((left, i) => Math.abs(left - ACROSS.lefts[i]) <= 1) ? null : `left sides ${lefts}, LibreOffice's ${ACROSS.lefts}`)
  }
  if (BESIDE_BREAK.includes(only)) {
    await open(BESIDE_BREAK)
    const opened = await (await fetch(devUrl + '/api/documents', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ path: path.join(data, BESIDE_BREAK) }) })).json()
    const html = (await (await fetch(`${devUrl}/api/documents/${opened.id}/blocks?first=0&count=50`)).json()).map(block => block.html)
    const pages = await page.evaluate(() => window.__pagedViewTest.pageStarts().length), faults = []
    /** What stands wrong after each way to the line's beginning: the caret before the break. `root`: the paragraphs' container. */
    const move = async (where, root) => {
      const texts = await page.evaluate(root => [...document.querySelectorAll(root + ' p')].filter(p => p.querySelector('[data-break-waits]') && /front/.test(p.textContent)).map(p => p.textContent), root)
      for (const text of texts) for (const way of ['click, Home', 'told, Home', 'End, Home', 'Up, Home', 'Down, Home']) {
        const at = await page.evaluate(([root, text, way]) => {
          const container = document.querySelector(root), all = [...document.querySelectorAll(root + ' p')], paragraph = all.find(p => p.textContent === text), walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT, node => /front/.test(node.data) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP)
          const node = walker.nextNode(), range = document.createRange(), other = all[all.indexOf(paragraph) + (way === 'Down, Home' ? -1 : 1)]
          container.contentEditable = 'true'
          container.focus({ preventScroll: true })
          range.setStart(node, node.data.indexOf('front')); range.setEnd(node, node.data.indexOf('front') + 1)
          const box = range.getBoundingClientRect()
          if (/^(Up|Down)/.test(way) && other) { const last = document.createTreeWalker(other, NodeFilter.SHOW_TEXT).nextNode(); getSelection().collapse(last, 2) }
          // (as the app's editor tells a caret: at the paragraph, right behind the break)
          if (way === 'told, Home') { const mark = paragraph.querySelector('[data-break-waits]'); getSelection().collapse(mark.parentNode, [...mark.parentNode.childNodes].indexOf(mark) + 1) }
          return { x: box.left + 1, y: (box.top + box.bottom) / 2, isThere: other !== undefined }
        }, [root, text, way])
        if (/^(Up|Down)/.test(way)) { if (!at.isThere || (way === 'Down, Home' && where === 'page')) continue; await page.keyboard.press(way === 'Up, Home' ? 'ArrowUp' : 'ArrowDown') }
        else if (way !== 'told, Home') await page.mouse.click(at.x, at.y)
        if (way === 'End, Home') await page.keyboard.press('End')
        await page.keyboard.press('Home')
        const found = await page.evaluate(([root, text]) => {
          const paragraph = [...document.querySelectorAll(root + ' p')].find(p => p.textContent === text), { anchorNode, anchorOffset } = getSelection(), range = document.createRange()
          if (!paragraph.contains(anchorNode)) return `not on the line (${anchorNode?.parentElement?.closest('p')?.textContent.slice(0, 12)})`
          range.setStart(paragraph, 0); range.setEnd(anchorNode, anchorOffset)
          return range.cloneContents().querySelector('[data-break-waits]') ? range.toString() === '' ? '' : `behind "${range.toString()}"` : 'before the break'
        }, [root, text])
        if (found) faults.push(`${where}, "${text.slice(0, 24)}", ${way}: ${found}`)
      }
      return texts.length
    }
    let lines = 0
    for (let n = 2; n <= pages; n++) { await page.evaluate(n => window.__pagedViewTest.goToPage(n), n); await page.waitForTimeout(150); await page.evaluate(n => { for (const one of document.querySelectorAll('#shown')) one.id = ''; const start = window.__pagedViewTest.pageStarts()[n - 1]; [...document.querySelectorAll('.paged-page')].find(one => Number(one.dataset.block) === start.block).querySelector('.paged-page-body').id = 'shown' }, n); lines += await move('page', '#shown') }
    await page.evaluate(([html, style]) => { const holder = document.createElement('div'); holder.style.cssText = 'position:fixed;inset:0;z-index:99999;background:#fff;overflow:auto'; holder.innerHTML = `<style>${style}</style><div id="flow" class="word-document" style="width:600px">${html.join('')}</div>`; document.body.append(holder) }, [html, opened.stylesheet])
    lines += await move('continuous', '#flow')
    tell('the caret at a break with an object', faults.length > 0 ? faults.join('; ') : lines !== 8 ? `${lines} lines after a break found, not 8` : null)
  }
  await browser.close()
  console.log(failed === 0 ? 'ALL PASSED' : `${failed} FAILED`)
} finally { await vite.close(); server.kill() }
process.exitCode = failed === 0 ? 0 : 1
