// The lines that close a table where a page's end cuts it, at the foot of the page and at the head of the next: as LibreOffice and Word 16 draw them (scripts/word-cut-tables-probe.ps1; paintfrm.cxx SwTabFramePainter; pagedCutLines.ts). Each line by its cell:
// its width, kind and colour, how far from the text's top or under the last line of text it stands, and whether the sides of the cells end there. test-data/paged-tables/cut-lines-*.docx.   node playwright/cutLinesCheck.mjs
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const repository = path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'), folder = path.join(repository, 'test-data/paged-tables')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', channel = process.env.PAGED_VIEW_BROWSER
const thin = '0.5pt solid black', thick = '2.25pt solid black', dotted = '0.5pt dotted black', red = '1.5pt solid red', blue = '1.5pt solid blue', fat = '6pt dashed red', wide = '4.5pt solid blue', crimson = '4.5pt solid crimson'
// the lines drawn at each page's [head, foot], a cell after the other; those of rows that end or begin there whole the browser draws itself. "long": Word closes each page, LibreOffice its first and last alone
const cases = {
  single: [[[], [thin, thin]], [[thin, thin], []]], inside: [[[], [dotted, dotted]], [[dotted, dotted], []]], outer: [[[], [thick, thick]], [[thick, thick], []]],
  bottom: [[[], [red, thin]], [[blue, thin], []]], none: [[[], []], [[], []]], merged: [[[], [red]], [[blue], []]], rows: [[[], [thick, thick]], [[thick, thick], []]],
  long: [[[], [thick, thick]], [[thick, thick], [thick, thick]], [[thick, thick], []]], rtl: [[[], [thick, thick]], [[thick, thick], []]], header: [[[], [dotted, dotted]], [[], []]],
  thick: [[[], [fat, fat]], [[fat, fat], []]], 'thick-over': [[[], [fat, fat]], [[fat, fat], []]],
  // (of a table in a cell: after those of the one around it at the foot, before them at the head)
  'inner-cut': [[[], [red, red, blue, blue]], [[blue, blue, red, red], []]], 'inner-rows': [[[], [red, red, blue, blue]], [[blue, blue, red, red], []]], 'inner-deep': [[[], [red, red, blue, blue, thin]], [[thin, blue, blue, red, red], []]],
  // (a cell over several rows with text lower than the last row there: that row reaches down to it)
  low: [[[], [red, red]], [[red, red], []]], 'inner-low': [[[], [red, red, blue, blue]], [[blue, blue, red, red], []]],
  'inner-stair': [[[], [red, red, blue, blue, blue]], [[blue, blue, blue, red, red], []]], 'inner-wide': [[[], [crimson, crimson, wide, wide]], [[wide, wide, crimson, crimson], []]],
}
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
  const page = await browser.newPage({ viewport: { width: 1000, height: 5000 } })
  await page.goto(vite.resolvedUrls.local[0])
  for (const [name, wanted] of Object.entries(cases)) {
    await page.evaluate(file => window.__pagedViewTest.open(file), path.join(folder, `cut-lines-${name}-v1.docx`))
    await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete && document.querySelectorAll('.paged-page').length === window.__pagedViewTest.pageStarts().length && !document.querySelector('.paged-page-loading'), null, { timeout: 60_000 })
    const { pages, off } = await page.evaluate(async ([url, hasLowerText]) => {
      const { closingLayerOver } = await import(url)
      const names = { 'rgb(0, 0, 0)': 'black', 'rgb(255, 0, 0)': 'red', 'rgb(0, 0, 255)': 'blue', 'rgb(192, 0, 0)': 'crimson' }, off = []
      const pages = [...document.querySelectorAll('.paged-page')].map((paper, number) => {
        const body = paper.querySelector('.paged-page-body'), box = body.getBoundingClientRect(), perPixel = paper.getBoundingClientRect().width / paper.offsetWidth, clip = parseFloat(/inset\(\S+ \S+ ([\d.]+)px/.exec(body.style.clipPath)?.[1] ?? 0)
        // (the last line of text on the page: its glyphs')
        const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), range = document.createRange()
        let last = 0
        for (let node = walker.nextNode(); node; node = walker.nextNode()) { range.selectNodeContents(node); for (const rect of range.getClientRects()) if (rect.left < box.right && rect.right > box.left && rect.bottom < box.bottom + 2) last = Math.max(last, rect.bottom) }
        // (and no text under what closes the table)
        const texts = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), isUnder = closingLayerOver(paper)
        for (let node = texts.nextNode(); node; node = texts.nextNode()) { range.selectNodeContents(node); for (const rect of range.getClientRects()) if (rect.width > 0 && rect.left < box.right && (rect.top + rect.bottom) / 2 > box.top - 2 && (rect.top + rect.bottom) / 2 < box.bottom + 2 && isUnder(rect)) off.push(`page ${number + 1}: "${node.data}" is covered`) }
        // (the sides of a cell over several rows go on beside all its text: the browser ends them with the last row)
        const sides = [...paper.querySelectorAll('.paged-cut-lines > div')].filter(one => parseFloat(getComputedStyle(one).borderLeftWidth) > 0).map(one => one.getBoundingClientRect())
        for (const cell of body.querySelectorAll('td td[rowspan]')) {
          const piece = [...cell.getClientRects()].find(rect => rect.height > 0 && rect.left < box.right && rect.right > box.left), rows = [...cell.closest('table').rows].map(row => [...row.cells].at(-1).getClientRects()[0]).filter(rect => rect && rect.left < box.right && rect.bottom < box.bottom - 1), from = Math.max(...rows.map(rect => rect.bottom))
          if (piece && number === 0 && !sides.some(one => Math.abs(one.left - piece.left) < 5 && one.top < from + 2 && one.bottom > last - 14)) off.push(`page ${number + 1}: a merged cell without its side`)
        }
        const ends = [[], []], end = Math.max(box.bottom - clip * perPixel, ...[...paper.querySelectorAll('.paged-cut-lines > div')].filter(one => !one.style.borderTop && !one.style.background).map(one => one.getBoundingClientRect().bottom))
        for (const line of paper.querySelectorAll('.paged-cut-lines > div')) {
          if (!line.style.borderTop) continue                                    // (sides that go on, or are hidden)
          const rect = line.getBoundingClientRect(), isHead = rect.top < box.top + 4 * perPixel, covers = line.style.background !== '', style = getComputedStyle(line)
          ends[isHead ? 0 : 1].push(`${/^[\d.]+pt/.exec(line.style.borderTop)[0]} ${style.borderTopStyle} ${names[style.borderTopColor] ?? style.borderTopColor}`)
          // (at the head over the text, and over the lines of the tables in it; the whole line of a row that ends or begins there stands half in it)
          const thick = parseFloat(style.borderTopWidth), far = isHead ? (box.top - rect.top) / perPixel - thick : (rect.top - last) / perPixel, sides = (end - rect.bottom) / perPixel
          if (hasLowerText) continue                                             // (the text of the cell beside is the page's last, under the inner table's line)
          if (far < -2 - (covers ? thick / 2 : 0) || far > 6) off.push(`page ${number + 1}: ${far.toFixed(1)} px from the ${isHead ? "text's top" : 'last line'}`)
          if (!isHead && !covers && (sides > (end > box.bottom + 0.5 ? 4 : 1.5) || sides < -rect.height / perPixel - 0.5)) off.push(`page ${number + 1}: the cells' sides end ${sides.toFixed(1)} px under it`)
        }
        return ends
      })
      return { pages, off }
    }, [`/@fs${new URL('./coveredWords.mjs', import.meta.url).pathname}`, name === 'inner-wide'])
    // (known, in master too: Chromium 131 tells an unsplittable row of a table in a cell on both pages and paints it moved, its first twelve lines b4l0 to b4l11 on no page: so the merged cell's sides and the line b4l12 are not where they are looked for)
    if (/^inner-(low|stair|wide)$/.test(name) && browser.version().startsWith('131.') && off.every(one => /a merged cell without its side$|"b4l12" is covered$/.test(one))) for (const one of off.splice(0)) console.log(`known: ${name}, Chromium 131: ${one}`)
    const isRight = JSON.stringify(pages) === JSON.stringify(wanted) && off.length === 0
    if (!isRight) failures++
    console.log(`${isRight ? 'PASS' : 'FAIL'} ${name}: ${pages.map(([head, foot]) => `[${head.join(', ')}] to [${foot.join(', ')}]`).join('; ')}${off.length > 0 ? `; ${off.join('; ')}` : ''}${isRight ? '' : `; wanted ${JSON.stringify(wanted)}`}`)
  }
} finally {
  await browser.close()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
