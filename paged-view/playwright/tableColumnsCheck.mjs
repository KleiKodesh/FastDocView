// The columns of tables as DRAWN on their pages against LibreOffice's (test-data/paged-tables/libreoffice-columns.txt): a cell's stated width holds its side margins, and a table that states no width is as
// wide as its columns, past the text area too (FDO78292.docx: 478.8 pt in 468). A cell's end counts as LibreOffice's within 1 pt (a collapsed border's half).
// In a footnote too; and where on the paper a table begins, by Word (scripts/word-rtl-tables-probe.ps1): right-to-left tables stand on the right, LibreOffice puts them on the left.
//   node playwright/tableColumnsCheck.mjs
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
const cases = fs.readFileSync(path.join(folder, 'paged-tables/libreoffice-columns.txt'), 'utf8').split(/\r?\n/).filter(line => line && !line.startsWith('#')).map(line => { const [file, table, ends, left] = line.split('\t'); return { file, table, ends: ends.split(' ').map(Number), left: left ? Number(left) : null } })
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
  for (const { file, table, ends, left: wantedLeft } of cases) {
    await page.evaluate(file => window.__pagedViewTest.open(file), path.join(folder, file))
    await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 60_000 })
    const count = await page.evaluate(() => window.__pagedViewTest.pageStarts().length), [block, which] = [table.split('.')[0], Number(table.split('.')[1])]
    let ours = null, left = null
    for (let number = 1; number <= count && !ours; number++) {
      await page.evaluate(number => window.__pagedViewTest.goToPage(number), number)
      await page.waitForFunction(number => { const one = document.querySelector(`.paged-page[data-number="${number}true"]:not(.paged-page-loading)`); return one && one.style.visibility !== 'hidden' }, number, { timeout: 20_000 })
      const drawn = await page.evaluate(([number, block, which]) => {
        const paper = document.querySelector(`.paged-page[data-number="${number}true"]`), zoom = paper.getBoundingClientRect().width / paper.offsetWidth
        const drawn = [...paper.querySelectorAll(block === 'note' ? '.paged-note table' : `.paged-page-body .paged-block[data-block="${block}"] table`)].filter(one => !one.parentElement.closest('table'))[which]
        if (!drawn) return null
        const box = drawn.getClientRects()[0], isRight = getComputedStyle(drawn).direction === 'rtl', ends = new Set()
        for (const cell of drawn.querySelectorAll('td')) { const { left, right } = cell.getClientRects()[0] ?? {}; if (right > left) ends.add(Math.round((isRight ? box.right - left : right - box.left) / zoom * 7.5) / 10) }
        return { ends: [...ends].sort((a, b) => a - b), left: Math.round((box.left - paper.getBoundingClientRect().left) / zoom * 7.5) / 10 }
      }, [number, block, which])
      if (drawn) ({ ends: ours, left } = drawn)
    }
    const isSame = ours?.length > 0 && ours.every(one => ends.some(end => Math.abs(end - one) <= 1)) && ends.every(end => ours.some(one => Math.abs(end - one) <= 1)) && (wantedLeft === null || Math.abs(left - wantedLeft) <= 1)
    if (!isSame) failures++
    console.log(`${isSame ? 'PASS' : 'FAIL'} ${file}, table ${table}: columns end at ${ours?.join(' ') ?? 'not drawn'}${wantedLeft === null ? '' : `, it begins at ${left}`}${isSame ? '' : `; wanted ${ends.join(' ')}${wantedLeft === null ? '' : `, beginning at ${wantedLeft}`}`}`)
  }
} finally {
  await browser.close()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
