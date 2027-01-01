// How high a table's row is by the paragraph its cell ends with, against real Word's (scripts/word-cell-ends-probe.ps1; LibreOffice's are the same): an empty one has the line of its own mark, alone and
// after text. Also the rows of a numbered line smaller than the document's text. In test-data/paged-tables/cell-ends-word.txt: file, then each row's name and height (pt).   node playwright/cellEndsCheck.mjs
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
const cases = fs.readFileSync(path.join(folder, 'paged-tables/cell-ends-word.txt'), 'utf8').split(/\r?\n/).filter(line => line && !line.startsWith('#')).map(line => { const [file, told] = line.split('\t'); return { file, told: told.split(' ').map(one => one.split('=')) } })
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
    // from the text that names a row in its second cell to that of the next row
    const tops = await page.evaluate(() => {
      const body = document.querySelector('.paged-page .paged-page-body'), walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), range = document.createRange(), found = []
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const name = /^x(\w+)$|^end$/.exec(node.data.trim())
        if (!name) continue
        range.selectNodeContents(node)
        found.push([name[1] ?? 'end', range.getClientRects()[0].top * 0.75])
      }
      return found.sort((a, b) => a[1] - b[1])
    })
    const wrong = told.map(([name, height]) => { const at = tops.findIndex(([one]) => one === name), ours = at >= 0 && at + 1 < tops.length ? tops[at + 1][1] - tops[at][1] : NaN; return { name, height: Number(height), ours } }).filter(({ height, ours }) => !(Math.abs(ours - height) < 1))
    if (wrong.length > 0) failures++
    console.log(`${wrong.length === 0 ? 'PASS' : 'FAIL'} ${file}: ${told.length} rows${wrong.map(({ name, height, ours }) => `; ${name} ${ours.toFixed(1)}, Word ${height}`).join('')}`)
  }
} finally {
  await browser.close()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
