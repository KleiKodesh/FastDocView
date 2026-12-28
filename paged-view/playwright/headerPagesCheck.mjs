// The pages of documents whose first, odd and even pages have headers and footers of different heights, against LibreOffice's own
// (test-data/paged-headers/libreoffice-pages.txt: the first and last line of each page; make-header-height-fixtures.py asks soffice). Block n is line n; of a document with a table
// ("table <its first line> <its rows>") its rows are lines, the text of row n "<name> line <n>".
//   node playwright/headerPagesCheck.mjs
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import http from 'node:http'
import { createServer } from 'vite'

const repository = path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'), folder = path.join(repository, 'test-data/paged-headers')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', channel = process.env.PAGED_VIEW_BROWSER
const cases = fs.readFileSync(path.join(folder, 'libreoffice-pages.txt'), 'utf8').split(/\r?\n/).filter(line => line && !line.startsWith('#')).map(line => {
  const parts = line.split('\t'), [file, name] = parts, told = parts.at(-1), starts = [], [first, rows] = parts.length > 3 ? parts[2].split(' ').slice(1).map(Number) : [Infinity, 0]
  for (const text of told.split(' ')) { const [, n, page] = /^line(\d+):(\d+)$/.exec(text); starts[page] ??= Number(n) }
  const lineOf = ({ block, offset }) => {
    if (block !== first) return block < first ? block : block + rows - 1
    let line = first
    for (let left = offset; left > 0; line++) left -= `${name} line ${line}`.length
    return line
  }
  return { file: path.join(folder, file), name, starts, lineOf }
})
// Named differences, reckoned from the room of the pages (36 or 28 lines), not read from our output: the first lines of our pages; one that is LibreOffice's after all fails too. An object that does not fit below its line goes to the next page with it, as in Word's compatibility mode 15; LibreOffice moves it up (NOTES.md "Text beside objects").
const DIFFERENCES = {
  'object-goes-on-to-even': [0, 33, 61, 97, 125, 161, 189],
  'object-goes-on-to-odd': [0, 25, 60, 88, 124, 152, 188],
  'object-goes-on-before-table': [0, 33, 56, 92, 120, 156, 184],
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
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.goto(vite.resolvedUrls.local[0])
  for (const { file, name, starts, lineOf } of cases) {
    await page.evaluate(file => window.__pagedViewTest.open(file), file)
    await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 60_000 })
    const ours = (await page.evaluate(() => window.__pagedViewTest.pageStarts().map(({ block, offset }) => ({ block, offset })))).map(lineOf)
    const firstWrong = told => { const at = Array.from({ length: Math.max(told.length, ours.length) }, (_, i) => i).find(i => told[i] !== ours[i]); return at === undefined ? null : `page ${at + 1} starts at line ${ours[at]}, not ${told[at]}` }
    const named = DIFFERENCES[name], wrong = firstWrong(starts), fault = !named ? wrong && `${wrong} as LibreOffice's` : wrong === null ? 'LibreOffice\'s pages: the named difference is none any more' : firstWrong(named)
    if (fault) failures++
    console.log(fault ? `DIFF ${name}: ${fault} (${ours.length} pages, ${starts.length})` : `${named ? 'NAMED' : 'SAME'} ${name}: ${ours.length} pages`)
  }
} finally {
  await browser.close()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
