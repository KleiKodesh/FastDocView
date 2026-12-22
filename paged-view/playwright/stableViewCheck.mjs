// The reader's place while the pages are laid out again (Layout > Margins): the first block in view stays where it is, in every frame
// painted, through the relayout of the shown pages and the idle steps over all the others, and a jump made meanwhile stays where it landed.
//   node playwright/stableViewCheck.mjs [<file>]      (path relative to the repository root); exit code 1 on a problem
// The dev server must be up (FASTDOCVIEW_DEV_URL), or is started as pagedViewCheck.mjs does. PAGED_VIEW_BROWSER: as there.
import { chromium } from 'playwright'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import { createServer } from 'vite'

const here = path.dirname(fileURLToPath(import.meta.url)), repository = path.resolve(here, '../..')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', file = process.argv[2] ?? 'samples/dor-hamelaktim-shabbat.docx'
const isUp = () => fetch(`${devUrl}/api/memory`).then(response => response.ok, () => false)
let devServer = null
if (!(await isUp())) {
  const binary = path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : ''))
  devServer = spawn(binary, [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore', env: { ...process.env, FASTDOCVIEW_DEV_URL: devUrl } })
  for (let i = 0; i < 100 && !(await isUp()); i++) await new Promise(resolve => setTimeout(resolve, 200))
}
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const channel = process.env.PAGED_VIEW_BROWSER
const browser = await chromium.launch(!channel ? {} : channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
const problems = []
try {
  const page = await browser.newPage({ viewport: { width: 1200, height: 900 } })
  page.on('pageerror', error => problems.push(`page error: ${error.message}`))
  await page.goto(vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`)
  await page.evaluate(name => window.__pagedViewTest.open(name), file)
  await page.waitForFunction(() => window.__pagedViewTest.pageInfo()?.isExact, null, { timeout: 180_000, polling: 200 })
  for (const { part, twips, jumps } of [{ part: 0.5, twips: 700 }, { part: 0.9, twips: -700 }, { part: 0.2, twips: 700, jumps: true }]) {
    const result = await page.evaluate(async ({ part, twips, jumps }) => {
      const test = window.__pagedViewTest, host = document.getElementById('pages')
      const starts = test.pageStarts(), last = starts[starts.length - 1].block
// what a frame paints: a resize observer runs after every animation callback of the frame and its layout, before it is painted
      const probe = document.body.appendChild(document.createElement('div'))
      probe.style.cssText = 'position: fixed; height: 1px; left: 0; top: 0; visibility: hidden'
      let resolvePainted = () => {}
      new ResizeObserver(() => resolvePainted()).observe(probe)
      const painted = () => new Promise(resolve => requestAnimationFrame(() => { resolvePainted = resolve; probe.style.width = probe.style.width === '1px' ? '2px' : '1px' }))
      const topOf = block => {
        const element = [...document.querySelectorAll(`.paged-page .paged-block[data-block="${block}"]`)].find(one => one.getBoundingClientRect().height > 0)
        return element ? element.getBoundingClientRect().top - host.getBoundingClientRect().top : null
      }
      const firstInView = () => [...document.querySelectorAll('.paged-page .paged-block[data-block]')].map(one => ({ block: Number(one.dataset.block), y: topOf(Number(one.dataset.block)), height: one.getBoundingClientRect().height }))
        .filter(one => one.height > 0 && one.y >= 0).sort((a, b) => a.y - b.y)[0]
      await test.jumpToBlock(Math.floor(last * part))
      test.scrollBy(300)
      for (let i = 0; i < 30; i++) await painted()
      const pagesBefore = starts.length, frames = [], places = []
      let kept = firstInView()
      void test.widenText(twips)
      const began = performance.now()
      if (jumps) {                                                      // a jump in the middle of it: from where it lands on, the same
        for (let i = 0; i < 10; i++) await painted()
        await test.jumpToBlock(Math.floor(last * 0.7))
        for (let i = 0; i < 3; i++) await painted()
        kept = firstInView()
      }
      for (let done = 0; done < 5 && performance.now() - began < 120_000; done = test.pageInfo().isExact ? done + 1 : 0) {
        await painted()
        const y = topOf(kept.block)
        frames.push(y === null ? null : Math.round((y - kept.y) * 10) / 10)
        if (frames.length === 1 || frames[frames.length - 1] !== frames[frames.length - 2]) places.push(`${frames.length}: ${y === null ? 'none, ' + document.querySelectorAll('.paged-page-loading').length + ' loading of ' + document.querySelectorAll('.paged-page').length : frames[frames.length - 1]}`)
      }
      return { kept, pagesBefore, pages: test.pageStarts().length, isExact: test.pageInfo().isExact, frames: frames.length, places: places.slice(0, 20), gone: frames.filter(y => y === null).length,
        most: Math.max(...frames.map(y => Math.abs(y ?? 0))), moved: frames.filter(y => y !== null && Math.abs(y) > 2).length }
    }, { part, twips, jumps })
    console.log(`${part} ${twips}${jumps ? ' with a jump' : ''}: ${JSON.stringify(result)}`)
    if (!result.isExact || result.pages === result.pagesBefore) problems.push(`${part}: the pages were not laid out again`)
    if (result.gone > 0 || result.moved > 0) problems.push(`${part}: block ${result.kept.block} left its place in ${result.gone + result.moved} of ${result.frames} frames (at most ${result.most} px, ${result.gone} without it)`)
  }
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
for (const problem of problems) console.log('PROBLEM', problem)
console.log(problems.length === 0 ? 'the view stays in its place' : `${problems.length} problems`)
process.exit(problems.length === 0 ? 0 : 1)
