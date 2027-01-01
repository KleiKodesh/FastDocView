// Which of its rows a merged cell higher than them makes higher: the last, each other one as high as its own text or height (Word 16: scripts/word-merged-heights-probe.ps1; LibreOffice the same:
// tabfrm.cxx lcl_CalcMinRowHeight). test-data/merged-rows: a .docx, and the .doc and .rtf Word makes of it.   node playwright/mergedHeightsCheck.mjs
// Not in it: a last row of an exact height, which cuts the merged cell's text in Word and LibreOffice and grows here (NOTES.md "Rows tied by a cell merged down"),
// and one merge inside or beside another: there the browser shares it.
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const repository = path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'), folder = path.join(repository, 'test-data')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', channel = process.env.PAGED_VIEW_BROWSER
// how far below the first row's top the second and the third stand, pt: LibreOffice's of the .docx, Word's of the .doc and .rtf (whose paragraphs have room under them)
const places = { docx: { auto: [12, 24], last: [12, 24], mid: [12, 42], first: [30, 42], all: [20, 40], exact: [20, 32], exactlast: [12, 24], middle: [12, 24], step: [12, 58] },
  word: { auto: [21.8, 43.6], last: [21.8, 43.6], mid: [21.8, 52.4], first: [30.5, 52.3], exact: [20, 41.9], step: [21.8, 107.2] } }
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
  const page = await browser.newPage({ viewport: { width: 1000, height: 4600 } })
  await page.goto(vite.resolvedUrls.local[0])
  const open = async file => { await page.evaluate(file => window.__pagedViewTest.open(file), path.join(folder, file)); await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 60_000 }) }
  for (const [file, wanted] of [['merged-heights-v1.docx', places.docx], ['merged-heights-word-v1.doc', places.word], ['merged-heights-word-v1.rtf', places.word]]) {
    await open(`merged-rows/${file}`)
    for (const [name, rows] of Object.entries(wanted)) {
      await page.waitForFunction(name => [...document.querySelectorAll('.paged-page:not(.paged-page-loading) .paged-page-body td')].some(cell => [`${name}1`, `${name}a`].includes(cell.textContent.trim())), name, { timeout: 20_000 }).catch(() => {})
      const ours = await page.evaluate(name => {
        const first = [...document.querySelectorAll('.paged-page:not(.paged-page-loading) .paged-page-body td')].find(cell => [`${name}1`, `${name}a`].includes(cell.textContent.trim()))?.closest('tr')
        if (!first) return null
        const paper = first.closest('.paged-page'), zoom = paper.getBoundingClientRect().width / paper.offsetWidth, top = row => row.getBoundingClientRect().top / zoom * 0.75
        const rows = [...first.parentElement.rows], at = rows.indexOf(first)
        return [1, 2].map(k => top(rows[at + k]) - top(first))
      }, name)
      const isSame = ours !== null && rows.every((row, k) => Math.abs(row - ours[k]) <= 1)
      if (!isSame) failures++
      console.log(`${isSame ? 'PASS' : 'FAIL'} ${file}, ${name}: the rows ${ours?.map(row => row.toFixed(1)).join(' and ') ?? 'not drawn'} pt below the first; wanted ${rows.join(' and ')}`)
    }
  }
} finally {
  await browser.close()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
