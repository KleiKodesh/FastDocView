// Where the text of a table's cells begins and how high the row is, by the margins its row and cells state or do not (.rtf \trgaph, \trpadd*, \clpad*; .doc sprmTDxaGapHalf, sprmTCellPaddingDefault,
// sprmTCellPadding), against LibreOffice 24.2's places (Word 16 has the same ones, told in steps of 0.75 pt: scripts/word-cell-margins-probe.ps1). test-data/cell-margins: the .rtf by hand, the .doc is Word's own copy of it.
// And tdf158978.rtf, which has one page in both.
//   node playwright/cellMarginsCheck.mjs
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const repository = path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'), folder = path.join(repository, 'test-data')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', channel = process.env.PAGED_VIEW_BROWSER
// LibreOffice's places, pt: the text of the first and the second cell from the paper's left, and the row's height
const cases = [['says nothing', 72.6, 272.6, 14.3], ['gap half 108', 77.75, 277.75, 14.3], ['gap half 300', 87.35, 287.35, 14.3], ['row left 400 right 200', 92.35, 292.35, 14.3],
  ['row top 200 bottom 100', 77.75, 277.75, 29.3], ['cell clpadl 400', 77.75, 277.75, 34.3], ['cell clpadt 400', 92.35, 277.75, 14.3], ['cell clpadr 400 clpadb 300', 77.75, 277.75, 29.3], ['row left 400, cell clpadt 100', 77.35, 292.35, 14.3]]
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
  for (const file of ['cell-margins-v1.rtf', 'cell-margins-word-v1.doc']) {
    await open(`cell-margins/${file}`)
    await page.waitForFunction(() => document.querySelectorAll('.paged-page:not(.paged-page-loading) .paged-page-body table').length > 8, null, { timeout: 20_000 })
    const rows = await page.evaluate(() => {
      const paper = document.querySelector('.paged-page'), zoom = paper.getBoundingClientRect().width / paper.offsetWidth, points = length => length / zoom * 0.75
      return [...paper.querySelectorAll('.paged-page-body tr')].map(row => {
        const cells = [...row.cells].map(cell => { const text = document.createRange(); text.selectNodeContents(cell.querySelector('p') ?? cell); return points(text.getClientRects()[0].left - paper.getBoundingClientRect().left) })
        return { name: row.cells[0].textContent.trim(), first: cells[0], second: cells[1], height: points(row.getBoundingClientRect().height) }
      })
    })
    for (const [index, [name, first, second, height]] of cases.entries()) {
      const ours = rows[index], isSame = ours?.name === name && [[ours.first, first], [ours.second, second], [ours.height, height]].every(([one, wanted]) => Math.abs(one - wanted) <= 0.6)
      if (!isSame) failures++
      console.log(`${isSame ? 'PASS' : 'FAIL'} ${file}, ${name}: text at ${ours?.first.toFixed(2)} and ${ours?.second.toFixed(2)}, row ${ours?.height.toFixed(2)} pt; LibreOffice's ${first}, ${second}, ${height}`)
    }
  }
  await open('libreoffice/sw/qa/extras/rtfexport/data/tdf158978.rtf')
  const pages = await page.evaluate(() => window.__pagedViewTest.pageStarts().length)
  if (pages !== 1) failures++
  console.log(`${pages === 1 ? 'PASS' : 'FAIL'} tdf158978.rtf: ${pages} pages, Word's and LibreOffice's 1`)
} finally {
  await browser.close()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
