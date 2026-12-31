// Two rows of a .rtf (.doc) table share the line between them, as wide as the wider of the two, on a page and in its header; a row that begins or ends a page keeps its own there (pagedRowLines.ts).
// How far each row's text is under the one before, against LibreOffice 24.2. test-data/paged-tables/row-lines-v1.rtf (make-row-lines-fixture.py).
//   node playwright/rowLinesCheck.mjs
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const repository = path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'), folder = path.join(repository, 'test-data')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', channel = process.env.PAGED_VIEW_BROWSER
// LibreOffice's, pt: from a row to the next (ours 0.75 for its line of 0.5 pt)
const cases = [['head1', 'head2', 14.3], ['head2', 'head3', 14.3], ['wide1', 'wide2', 16.8], ['wide2', 'wide3', 16.8], ['unlike1', 'unlike2', 16.8], ['long1', 'long2', 14.3], ['long2', 'long3', 14.3], ['long59', 'long60', 14.3]]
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
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.goto(vite.resolvedUrls.local[0])
  const open = async file => { await page.evaluate(file => window.__pagedViewTest.open(file), path.join(folder, file)); await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 60_000 }) }
  await open('paged-tables/row-lines-v1.rtf')
  const seen = {}, tell = (isSame, text) => { if (!isSame) failures++; console.log(`${isSame ? 'PASS' : 'FAIL'} ${text}`) }
  for (const number of [1, 2]) {
    await page.evaluate(number => window.__pagedViewTest.goToPage(number), number)
    await page.waitForFunction(number => { const one = document.querySelector(`.paged-page[data-number="${number}true"]:not(.paged-page-loading)`); return one && one.style.visibility !== 'hidden' }, number, { timeout: 20_000 })
    const rows = await page.evaluate(number => {
      const paper = document.querySelector(`.paged-page[data-number="${number}true"]`), zoom = paper.getBoundingClientRect().width / paper.offsetWidth, points = y => y / zoom * 0.75
      const body = paper.querySelector('.paged-page-body').getBoundingClientRect()
      return [...paper.querySelectorAll('table.table-row')].map(table => {
        const box = table.getClientRects()[0], top = points(table.rows[0].cells[0].querySelector('p').getBoundingClientRect().top)
        return { name: table.rows[0].cells[0].textContent.trim(), top, begins: points(box.top - body.top), over: parseFloat(getComputedStyle(table.rows[0].cells[0]).borderTopWidth), under: parseFloat(getComputedStyle(table.rows[0].cells[0]).borderBottomWidth), margin: table.style.marginBottom }
      })
    }, number)
    const long = rows.filter(row => row.name.startsWith('long'))
    if (number === 2) tell(long[0].over > 0 && Math.abs(long[0].begins) < 0.1, `${long[0].name} begins page 2 with its own line: ${long[0].begins.toFixed(2)} pt under the body's top`)
    else tell(long[long.length - 1].under > 0 && !long[long.length - 1].margin, `${long[long.length - 1].name} ends page 1 with its own line`)
    for (const row of rows) seen[row.name] ??= row.top
  }
  for (const [above, below, wanted] of cases) {
    const ours = seen[below] - seen[above]
    tell(Math.abs(ours - wanted) <= 0.5, `${above} to ${below}: ${ours.toFixed(2)} pt, LibreOffice's ${wanted}`)
  }
} finally {
  await browser.close()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
