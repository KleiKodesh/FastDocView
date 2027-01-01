// The pages of tables whose header row repeats, over rows without a letter and rows too high to stand under it, against LibreOffice's
// (test-data/paged-tables/libreoffice-header-rows.txt, make-header-row-fixtures.py): as DRAWN, which pages show the header row and which numbered rows.
//   node playwright/headerRowPagesCheck.mjs
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import http from 'node:http'
import { createServer } from 'vite'

const repository = path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'), folder = path.join(repository, 'test-data/paged-tables')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', channel = process.env.PAGED_VIEW_BROWSER
const cases = fs.readFileSync(path.join(folder, 'libreoffice-header-rows.txt'), 'utf8').split(/\r?\n/).filter(line => line && !line.startsWith('#')).map(line => { const [file, told] = line.split('\t'); return { file, told: told.split(' | ') } })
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
  for (const { file, told } of cases) {
    await page.evaluate(file => window.__pagedViewTest.open(file), path.join(folder, file))
    await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 60_000 })
    const ours = []
    const count = await page.evaluate(() => window.__pagedViewTest.pageStarts().length)
    for (let number = 1; number <= count; number++) {
      await page.evaluate(number => window.__pagedViewTest.goToPage(number), number)
      await page.waitForFunction(number => { const one = document.querySelector(`.paged-page[data-number="${number}true"]:not(.paged-page-loading)`); return one && one.style.visibility !== 'hidden' }, number, { timeout: 20_000 })
      ours.push(await page.evaluate(number => {
        const paper = document.querySelector(`.paged-page[data-number="${number}true"]`), body = paper.querySelector('.paged-page-body').getBoundingClientRect(), shown = []
        const walker = document.createTreeWalker(paper.querySelector('.paged-page-body'), NodeFilter.SHOW_TEXT), range = document.createRange()
        for (let node = walker.nextNode(); node; node = walker.nextNode()) {
          const text = /^(HEAD|H0|r(?:ow)?(\d+))$/.exec(node.data)
          if (!text || !node.parentElement.checkVisibility({ visibilityProperty: true })) continue
          range.selectNodeContents(node)
          const { left, right, top, bottom } = range.getBoundingClientRect(), middle = (top + bottom) / 2, clip = [...node.parentElement.closest('.paged-cut-rest')?.getClientRects() ?? []].find(piece => piece.left <= left && piece.right >= left)
          if (bottom > top && middle > body.top && middle < body.bottom && right > body.left && left < body.right && !(clip && middle < clip.top)) shown.push(text[2] ?? 'H')
        }
        return shown.join(' ') || '-'
      }, number))
    }
    const at = Math.max(told.length, ours.length) - 1, wrong = Array.from({ length: at + 1 }, (_, i) => i).find(i => told[i] !== ours[i])
    if (wrong !== undefined) failures++
    console.log(wrong === undefined ? `PASS ${file}: ${ours.length} pages` : `FAIL ${file}: page ${wrong + 1} of ${ours.length} shows ${ours[wrong]}, LibreOffice's (of ${told.length}) ${told[wrong]}`)
  }
} finally {
  await browser.close()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
