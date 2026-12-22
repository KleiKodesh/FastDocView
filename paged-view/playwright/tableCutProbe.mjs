// Where a browser cuts a table between columns: through a row (as it cuts a picture) or before the row (moved on whole).
//   node playwright/tableCutProbe.mjs [<browser channel or path> ...]     (default: the Playwright headless shell and msedge)
// 1: twelve 15 px rows in 100 px columns; row 6 does not fit in the first. 2: the paged view's page starts inside the tables of
// test-data/paged-tables/table-keep-sources-v2.docx. Prints facts only (what the golden check's browser does, and the app's).
import { chromium } from 'playwright'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const repository = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore' })
  for (let i = 0; i < 150 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
}
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
try {
  for (const name of process.argv.length > 2 ? process.argv.slice(2) : ['headless-shell', 'msedge']) {
    const browser = await chromium.launch(name === 'headless-shell' ? {} : name.includes('/') ? { executablePath: name, args: ['--no-sandbox'] } : { channel: name })
    const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
    const rows = Array.from({ length: 12 }, (_, i) => `<tr><td><p>row ${i}</p></td></tr>`).join('')
    await page.setContent('<!doctype html><style>*{margin:0;padding:0}div{height:100px;width:300px;column-width:300px;column-gap:20px;column-fill:auto;font:13px/15px Arial}'
      + `table{border-collapse:collapse}</style><div><table>${rows}</table></div>`)
    const pieces = await page.evaluate(() => [...document.querySelectorAll('p')[6].getClientRects()].map(rect => `${rect.height} px in column ${Math.round(rect.left / 320)}`))
    console.log(`TABLECUT ${name} ${browser.version()}: row 6 is ${pieces.join(' and ')}`)
    await page.goto(vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`)
    await page.evaluate(f => window.__pagedViewTest.open(f), path.join(repository, 'test-data/paged-tables/table-keep-sources-v2.docx'))
    await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 120_000 })
    const starts = await page.evaluate(() => window.__pagedViewTest.pageStarts().filter(start => start.offset > 0).map(start => `${start.block},${start.offset},${start.y0}`))
    console.log(`TABLECUT ${name} page starts inside a table (block,offset,y0): ${starts.join(' ')}`)
    await browser.close()
  }
} finally { await vite.close(); devServer?.kill() }
