// How high a line that holds only a picture is: the picture's height, whatever the size of the paragraph's mark (Word 16: scripts/word-picture-line-probe.ps1; LibreOffice 24.2 the same); beside text and before a break too.
// test-data/line-height/picture-lines-v1.docx (make-picture-lines-fixture.py), and FDO78292.docx, which has one page in both.
//   node playwright/pictureLinesCheck.mjs
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const repository = path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'), folder = path.join(repository, 'test-data')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', channel = process.env.PAGED_VIEW_BROWSER
// LibreOffice's heights, pt: every second paragraph, behind one of 11 pt. The text beside the picture is ours within 1 pt (its font's own metrics)
const cases = [['picture alone, 11 pt mark', 100, 0.5], ['picture alone, 24 pt mark', 100, 0.5], ['picture alone, 48 pt mark', 100, 0.5], ['picture and 24 pt text, 11 pt mark', 105.05, 1],
  ['picture, a break, 11 pt text', 112.65, 0.5], ['24 pt text', 27.6, 0.5]]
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
  await open('line-height/picture-lines-v1.docx')
  await page.waitForFunction(() => document.querySelectorAll('.paged-page:not(.paged-page-loading) .paged-page-body .paged-block').length > 12, null, { timeout: 20_000 })
  const heights = await page.evaluate(() => { const paper = document.querySelector('.paged-page'), zoom = paper.getBoundingClientRect().width / paper.offsetWidth; return [...paper.querySelectorAll('.paged-page-body .paged-block')].map(one => one.getBoundingClientRect().height / zoom * 0.75) })
  for (const [index, [name, wanted, room]] of cases.entries()) {
    const ours = heights[2 * index + 1], isSame = Math.abs(ours - wanted) <= room
    if (!isSame) failures++
    console.log(`${isSame ? 'PASS' : 'FAIL'} ${name}: ${ours?.toFixed(2)} pt, LibreOffice's ${wanted}`)
  }
  await open('libreoffice/sw/qa/extras/ooxmlexport/data/FDO78292.docx')
  const pages = await page.evaluate(() => window.__pagedViewTest.pageStarts().length)
  if (pages !== 1) failures++
  console.log(`${pages === 1 ? 'PASS' : 'FAIL'} FDO78292.docx: ${pages} pages, Word's and LibreOffice's 1`)
} finally {
  await browser.close()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
