// A page break inside a run is taken out of the run's element (pagedFlow.ts liftBreak, for Chromium 131). In a current Chromium both
// break at the same place, so the lift must move nothing: every letter of test-data/paged-breaks/break-in-run-v1.docx is read with it and
// without it. One difference is wanted: right to left, a space that begins the text after the break stands at the line's start.
//   node playwright/breakLiftCheck.mjs        (PAGED_CHROMIUM: another browser; not 131, which is wrong without the lift)
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { spawn } from 'node:child_process'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const repository = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const isUp = () => fetch(`${devUrl}/api/memory`).then(response => response.ok, () => false)
const devServer = await isUp() ? null : spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore' })
for (let i = 0; i < 100 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})

/** The letters seen on the drawn pages: each page's start -> [letter, left, top] from its body's corner, and whether its line is right to left. */
const letters = () => Object.fromEntries([...document.querySelectorAll('.paged-page')].filter(page => page.querySelector('.paged-page-body')).map(page => {
  const body = page.querySelector('.paged-page-body'), corner = body.getBoundingClientRect(), range = document.createRange(), seen = []
  const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT)
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const isRtl = getComputedStyle(node.parentElement.closest('p') ?? body).direction === 'rtl'
    for (let i = 0; i < node.data.length; i++) {
      if (!/[^\s\u200B]/.test(node.data[i])) continue
      range.setStart(node, i); range.setEnd(node, i + 1)
      const box = range.getBoundingClientRect()
      if (box.width > 0 && box.right > corner.left && box.left < corner.right && box.bottom > corner.top && box.top < corner.bottom) seen.push([node.data[i], box.left - corner.left, box.top - corner.top, isRtl])
    }
  }
  return [`${page.dataset.block}:${page.dataset.offset}`, seen]
}))

let failures = 0
const fail = text => { failures++; console.log(`FAIL ${text}`) }
try {
  const read = async isLifted => {
    const page = await browser.newPage({ viewport: { width: 1000, height: 1300 } })
    let removed = 0
    if (!isLifted) await page.route('**/pagedFlow.ts*', async route => {
      const response = await route.fetch(), code = (await response.text()).replace(/^\s*liftBreak\(mark, root\);?$/m, () => { removed++; return '' })
      await route.fulfill({ response, body: code })
    })
    await page.goto(vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`)
    await page.evaluate(file => window.__pagedViewTest.open(file), path.join(repository, 'test-data/paged-breaks/break-in-run-v1.docx'))
    for (let i = 0; i < 150 && !(await page.evaluate(() => window.__pagedViewTest.state()?.isComplete)); i++) await page.waitForTimeout(100)
    if (!isLifted && removed !== 1) fail('liftBreak is not called where this check looks for it')
    const pages = {}, count = await page.evaluate(() => window.__pagedViewTest.pageStarts().length)
    for (let n = 1; n <= count; n++) { await page.evaluate(k => window.__pagedViewTest.goToPage(k), n); await page.waitForTimeout(200); Object.assign(pages, await page.evaluate(letters)) }
    await page.close()
    return pages
  }
  const before = await read(false), after = await read(true)
  let count = 0
  for (const start of new Set([...Object.keys(before), ...Object.keys(after)])) {
    const a = before[start], b = after[start]
    if (!a || !b) { fail(`page ${start} only ${a ? 'without' : 'with'} the lift`); continue }
    if (a.map(one => one[0]).join('') !== b.map(one => one[0]).join('')) { fail(`page ${start}: other letters`); continue }
    count += a.length
    // (a space at 14 pt is 4.7 px)
    const moved = a.findIndex(([, left, top, isRtl], i) => Math.abs(top - b[i][2]) > 0.2 || Math.abs(left - b[i][1]) > (isRtl ? 5 : 0.2))
    if (moved >= 0) fail(`page ${start}: "${a[moved][0]}" at ${a[moved].slice(1, 3)} without the lift, ${b[moved].slice(1, 3)} with it`)
  }
  if (Object.keys(after).length !== 57) fail(`${Object.keys(after).length} pages, not 57`)
  console.log(failures === 0 ? `ALL PASSED (${count} letters on ${Object.keys(after).length} pages)` : `${failures} FAILED`)
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
process.exitCode = failures === 0 ? 0 : 1
