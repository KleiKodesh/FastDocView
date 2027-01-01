// Rows tied by a cell over them that may not be split over two pages (\trkeep, w:cantSplit, an exact height): the page ends between two of them, each is on one page whole, and the cell over them goes on
// (LibreOffice tabfrm.cxx SwTabFrame::Split). Chromium kept such rows on one page all together. test-data/merged-rows/tied-rows-*.rtf and merged-beside-*.docx; each line is looked for where it is painted, for Chromium 131 tells
// one it moved to the next page on this one too.   node playwright/tiedRowsCheck.mjs
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import http from 'node:http'
import { createServer } from 'vite'

const repository = path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'), folder = path.join(repository, 'test-data')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', channel = process.env.PAGED_VIEW_BROWSER
// rows on each page. LibreOffice's are the same but for "keep-long" (53, 37) and "groups" (53, 53, 6), whose lines are 11.5 pt high there and here a little more, and "higher-than-page": a row higher than a page by its
// own text begins on a page of its own, as in Word 16 (scripts/word-high-rows-probe.ps1). "long-text": the last row, a low one, is so high only by what is left of the cell over it, and is split under the one before
const cases = [['keep-after', [15, 15]], ['keep-long', [52, 38]], ['exact', [31, 32, 27]], ['groups', [52, 52, 8]], ['tall-rows', [3, 9]], ['first-low', [0, 6]], ['higher-than-page', [0, 1, 1, 1, 1, 1, 1]], ['long-text', [4, 0]], ['beside-text', [3, 3]], ['notes', [3, 3]],
  // (cells merged side by side that begin and end in different rows: make-merged-beside-fixtures.py, rows and lines of LibreOffice's pages)
  ['begins', [4, 2], 62], ['ends', [4, 2], 62], ['both', [3, 5], 59], ['three', [6, 7, 5, 0], 250], ['goes-past', [13, 9], 172]]
const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(repository, `FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer${process.platform === 'win32' ? '.exe' : ''}`), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore', env: { ...process.env, FASTDOCVIEW_DEV_URL: devUrl } })
  for (let i = 0; i < 150 && !(await isUp()); i++) await new Promise(resolve => setTimeout(resolve, 200))
}
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(channel ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : {})
let failures = 0
try {
  const page = await browser.newPage({ viewport: { width: 1000, height: 9000 } })
  await page.goto(vite.resolvedUrls.local[0])
  const open = async file => { await page.evaluate(file => window.__pagedViewTest.open(file), path.join(folder, file)); await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 60_000 }) }
  for (const [name, wanted, count] of cases) {
    const file = `merged-rows/${count ? `merged-beside-${name}-v1.docx` : `tied-rows-${name}-v1.rtf`}`
    await open(file)
    await page.waitForFunction(() => { const pages = [...document.querySelectorAll('.paged-page')]; return pages.length === window.__pagedViewTest.pageStarts().length && pages.every(one => !one.classList.contains('paged-page-loading')) }, null, { timeout: 20_000 }).catch(() => {})
    const { rows, lines, twice, split, below, told, wantedLines } = await page.evaluate(async file => {
      const seen = new Map(), pagesOf = new Map(), feet = []
      let told = 0
      const rows = [...document.querySelectorAll('.paged-page')].map((paper, number) => {
        const body = paper.querySelector('.paged-page-body'), box = body.getBoundingClientRect(), here = new Set(), walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), range = document.createRange()
        for (let node = walker.nextNode(); node; node = walker.nextNode()) {
          const line = /^([a-h]\d*x?[rM]\d+)(l\d+)?$/.exec(node.data.trim())
          if (!line) continue
          range.selectNodeContents(node)
          const rect = range.getClientRects()[0], x = rect && rect.left + rect.width / 2, y = rect && rect.top + rect.height / 2
          if (!rect || y < box.top || y > box.bottom || x < box.left || x > box.right) continue
          if (document.caretRangeFromPoint(x, y)?.startContainer !== node) { told++; continue }
          seen.set(line[0], (seen.get(line[0]) ?? 0) + 1)
          const foot = feet[number] ??= { row: 0, over: 0 }, kind = /r/.test(line[1]) ? 'row' : 'over'
          // (a row's own foot: the last one under a merged cell is higher than its text)
          foot[kind] = Math.max(foot[kind], ...kind === 'over' ? [rect.bottom] : [...node.parentElement.closest('tr').getClientRects()].filter(piece => piece.left < box.right && piece.right > box.left).map(piece => piece.bottom))
          if (kind === 'over') continue
          here.add(line[1])
          pagesOf.set(line[1], new Set([...pagesOf.get(line[1]) ?? [], number]))
        }
        return here.size
      })
      // (the cell over the rows ends with the last of them, but where no row comes after)
      const below = feet.filter((foot, i) => foot && foot.row > 0 && feet.slice(i + 1).some(later => later?.row > 0) && foot.over > foot.row + 4).length
      return { rows, below, told, lines: seen.size, twice: [...seen.values()].filter(count => count > 1).length, split: [...pagesOf.values()].filter(pages => pages.size > 1).length, wantedLines: file }
    }, count ?? new Set(fs.readFileSync(path.join(folder, file), 'latin1').match(/\b[a-h]\d*x?[rM]\d+(l\d+)?\b/g)).size)
    // (one higher than a page is cut, whatever it says)
    const isRight = JSON.stringify(rows) === JSON.stringify(wanted) && twice === 0 && lines === wantedLines && (split === 0 || name === 'higher-than-page') && below === 0 && told === 0
    if (!isRight) failures++
    console.log(`${isRight ? 'PASS' : 'FAIL'} ${name}: rows a page ${rows.join(', ')}; ${lines} lines, ${twice} twice, ${split} rows on two pages, ${below} pages with the merged cell's text under their rows, ${told} lines told where they are not${isRight ? '' : `; wanted ${wanted.join(', ')} and ${wantedLines} lines, each once`}`)
  }
} finally {
  await browser.close()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
