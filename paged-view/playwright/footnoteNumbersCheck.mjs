// Live check of footnote numbers in the paged view (no app): opens a file, shows every page at a small zoom, prints each
// page's footnote reference labels and note-body marks ("refs 1,2 / notes 1,2"), and compares with the expected list.
//   node playwright/footnoteNumbersCheck.mjs <file> ["1,2/1,2|1,2/1,2|..."]
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const here = path.dirname(fileURLToPath(import.meta.url))
const repository = path.resolve(here, '../..')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const [file, expected] = process.argv.slice(2)
if (!file) { console.error('footnoteNumbersCheck.mjs <file> ["1,2/1,2|..."]: no file given'); process.exit(2) }
const channel = process.env.PAGED_VIEW_BROWSER
const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer'), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore' })
  for (let i = 0; i < 100 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
}
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(channel ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : {})
let failed = false
try {
  const page = await browser.newPage({ viewport: { width: 1000, height: 3000 } })
  page.on('pageerror', error => { console.log('page error', error.message); failed = true })
  await page.goto((vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`))
  await page.evaluate(f => window.__pagedViewTest.open(f), file)
  await page.evaluate(() => window.__pagedViewTest.setZoom(0.25))
  // PAGED_ARRANGEMENT="wrapped:odd" etc.: the same pages in rows (two-page spreads, wrapped)
  if (process.env.PAGED_ARRANGEMENT) await page.evaluate(([mode, spread]) => window.__pagedViewTest.setArrangement(mode, spread), process.env.PAGED_ARRANGEMENT.split(':'))
  await page.waitForTimeout(2500)
  const pages = await page.evaluate(() => [...document.querySelectorAll('.paged-page')]
    .sort((a, b) => { const x = a.getBoundingClientRect(), y = b.getBoundingClientRect(); return x.top - y.top || x.left - y.left })
    .map(p => {
      if (p.classList.contains('paged-page-blank')) return '(blank)'
      // the references drawn on the page (the body's later columns hold the next pages) and the page's note marks
      const box = p.getBoundingClientRect()
      const refs = [...p.querySelectorAll('.paged-page-body .note-reference[data-note-kind="footnote"]')].filter(r => {
        const b = r.getBoundingClientRect(); return b.width > 0 && b.left >= box.left - 1 && b.right <= box.right + 1 && b.top >= box.top && b.bottom <= box.bottom
      }).map(r => r.textContent.trim())
      const marks = [...p.querySelectorAll('.paged-page-notes .note-mark')].map(m => m.textContent.trim())
      return `${refs.join(',')}/${marks.join(',')}`
    }))
  pages.forEach((text, i) => console.log(`  page ${i + 1}: ${text}`))
  if (expected) {
    const wanted = expected.split('|')
    const ok = wanted.length === pages.length && wanted.every((w, i) => pages[i] === w)
    console.log(ok ? 'ALL PASSED' : `FAIL: expected ${JSON.stringify(wanted)}`)
    if (!ok) failed = true
  }
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
process.exit(failed ? 1 : 0)
