/* Objects placed by the page's areas (pagedView.ts placeOnPage, pagedHeaders.ts placeAcross), in .odt, .rtf, .doc and .docx files:
 *  - each that the text runs through and that is placed on the page is drawn on one page, once, its corner where the file puts it. The corners are LibreOffice's: soffice 24.2.7's PDF has the first
 *    word of each within 5 pt of ours (objects without text: by the file alone);
 *  - those in lines of their own, placed across from the page, its margin or their column, in a page's second newspaper column: their left sides are LibreOffice's.
 * node playwright/objectPlacesCheck.mjs [--only <part of a name>]; PAGED_VIEW_BROWSER: another Chromium. */
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { spawn } from 'node:child_process'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const repository = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..'), data = path.join(repository, 'test-data'), writer = 'libreoffice/sw/qa/'
const at = process.argv.indexOf('--only'), only = at < 0 ? '' : process.argv[at + 1]
/** `corners`: [page, left, top] in pt of the paper, in the order of the pages; `count`: how many the file has. */
const PLACED = [
  { file: 'apache-tika/testWORD_2006ml.doc', count: 3, corners: [[1, 269.3, 19.8], [1, 278.4, 19.8], [1, 278.4, 546.5]] },
  { file: writer + 'extras/layout/data/tdf117187.odt', count: 1, corners: [[1, 346, 147.5]] },
  { file: writer + 'extras/layout/data/tdf122607_leerzeile.odt', count: 4, corners: [[1, 68.1, 48.2], [1, 68.1, 134.7], [1, 132.4, 65.2], [1, 414.6, 62.4]] },
  { file: writer + 'extras/layout/data/tdf137185.odt', count: 1, corners: [[1, 97.8, 169.3]] },
  { file: writer + 'writerfilter/filters-test/data/pass/TCI-TN65GP-DDRHDLL-partial.rtf', count: 4, corners: [[1, 64.1, 118.1], [1, 64, 165.6], [1, 64, 461.5], [1, 253, 165.6]] },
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
    found.sort((a, b) => a[0] - b[0] || Math.round(a[1]) - Math.round(b[1]) || a[2] - b[2])
    const text = list => list.map(one => one.map(value => Math.round(value * 10) / 10).join(' ')).join(', ')
    const isOff = corners?.some((corner, i) => !found[i] || corner[0] !== found[i][0] || Math.abs(corner[1] - found[i][1]) > 1 || Math.abs(corner[2] - found[i][2]) > 1)
    tell(path.basename(file), seen !== pages ? `${seen} pages drawn of ${pages}` : found.length !== count ? `${found.length} objects drawn, ${count} in the file` : isOff ? `they stand at ${text(found)}, not ${text(corners)}` : null)
  }
  if (ACROSS.file.includes(only)) {
    await open(ACROSS.file)
    const lefts = await page.evaluate(() => { const paper = document.querySelector('.paged-page').getBoundingClientRect(); return [...document.querySelectorAll('.paged-page .word-picture')].map(one => Math.round((one.getBoundingClientRect().left - paper.left) / paper.width * 5950) / 10) })
    tell(path.basename(ACROSS.file), lefts.length === ACROSS.lefts.length && lefts.every((left, i) => Math.abs(left - ACROSS.lefts[i]) <= 1) ? null : `left sides ${lefts}, LibreOffice's ${ACROSS.lefts}`)
  }
  await browser.close()
  console.log(failed === 0 ? 'ALL PASSED' : `${failed} FAILED`)
} finally { await vite.close(); server.kill() }
process.exitCode = failed === 0 ? 0 : 1
