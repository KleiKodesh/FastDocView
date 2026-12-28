// Live check of the paged view (no app): starts the C# dev server (built Release) and the demo's Vite server, opens a file,
// scrolls, jumps, zooms, and reads window.__pagedViewTest. Prints timings and every problem; exit code 1 on a problem.
//   node playwright/pagedViewCheck.mjs <file> [<file> ...]      (paths relative to the repository root work)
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
const files = process.argv.slice(2)
if (files.length === 0) { console.error('usage: pagedViewCheck.mjs <file> [...]'); process.exit(2) }

const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  const binary = path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : ''))
  devServer = spawn(binary, [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore', env: { ...process.env, FASTDOCVIEW_DEV_URL: devUrl } })
  for (let i = 0; i < 100 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
}
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const demoUrl = (vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`)

const problems = []
const browser = await chromium.launch()
try {
  const tries = files.map(file => ({ file, isAgain: false }))
  for (const { file, isAgain } of tries) {
    const problemsBefore = problems.length
    let isUnanswered = false
    const page = await browser.newPage({ viewport: { width: 1200, height: 900 } })
    page.on('console', message => { if (message.type() === 'error') problems.push(`${file}: console: ${message.text()}`) })
    page.on('requestfailed', request => { if (request.failure()?.errorText === 'net::ERR_CONNECTION_REFUSED') { isUnanswered = true; console.log(`  no connection for ${new URL(request.url()).pathname}`) } })
    page.on('pageerror', error => problems.push(`${file}: page error: ${error.message}`))
    await page.goto(demoUrl)
    const t = expression => page.evaluate(expression)
    const settle = async () => { for (let i = 0; i < 200; i++) { await page.waitForTimeout(50); const s = await t('window.__pagedViewTest.state()'); if (s && s.visiblePages.length > 0 && !(await t('document.querySelector(".paged-page-loading")'))) { await page.waitForTimeout(150); return s } } problems.push('settle timed out: ' + JSON.stringify((await t('window.__pagedViewTest.state()'))?.nextTask)); return t('window.__pagedViewTest.state()') }
    const check = async label => {
      const bad = await t('window.__pagedViewTest.verify()')
      for (const b of bad) problems.push(`${file} ${label}: page at block ${b.block}/${b.offset}: ${b.problem}`)
      return bad.length
    }
    const opened = await page.evaluate(f => window.__pagedViewTest.open(f), file)
    let state = await settle()
    console.log(`${file}: first page ${opened.firstPageMilliseconds.toFixed(0)} ms; visible ${JSON.stringify(state.visiblePages.map(p => p.ordinal))}; measured ${state.measuredPages} pages in ${state.measureMilliseconds} ms (${state.passes} passes); ≈${state.estimatedTotalPages} pages`)
    if (!state.visiblePages.length || state.visiblePages[0].ordinal !== 1 || !state.visiblePages[0].isExact) problems.push(`${file}: page 1 not shown exactly`)
    await check('start')

    await page.screenshot({ path: path.join(here, `pagedViewCheck-${path.basename(file)}-first.png`) })
    // scroll through 30 screens: pages measured as they come, the DOM stays small
    const before = state.measureMilliseconds, passesBefore = state.passes
    const scrollStart = Date.now()
    for (let i = 0; i < 30; i++) { await t('window.__pagedViewTest.scrollBy(850)'); await page.waitForTimeout(30) }
    state = await settle()
    console.log(`  scrolled 30 screens in ${Date.now() - scrollStart} ms: visible ${JSON.stringify(state.visiblePages.map(p => p.ordinal))}; measured ${state.measuredPages} pages, ${(state.measureMilliseconds - before).toFixed(1)} ms in ${state.passes - passesBefore} passes; mounted ${state.mountedPages}`)
    if (state.mountedPages > 12) problems.push(`${file}: ${state.mountedPages} pages in the DOM after scrolling`)
    if (state.regions.length !== 2 && state.regions.length !== 1) problems.push(`${file}: after scrolling from the start expected one run (+ gap), got ${JSON.stringify(state.regions.map(r => r.kind))}`)
    await check('scrolled')

    // real wheel input past the laid-out end: wheel input holds back only the background layout, never the pages scrolled to
    // (PagedView.isBackgroundLayout: a gap in view keeps the layout going) - they must show well inside the 1.5 s quiet time
    await page.mouse.move(600, 450)
    for (let i = 0; i < 20; i++) { await page.mouse.wheel(0, 850); await page.waitForTimeout(30) }
    const wheeled = Date.now()
    state = await settle()
    const wheelMs = Date.now() - wheeled
    console.log(`  wheel 20 screens: pages shown ${wheelMs} ms after the last wheel; visible ${JSON.stringify(state.visiblePages.map(p => (p.isExact ? '' : '≈') + p.ordinal))}`)
    if (wheelMs > 1000) problems.push(`${file}: pages scrolled to by the wheel showed ${wheelMs} ms after the last wheel (the background layout waited for quiet input)`)
    await check('wheel')

    // a far jump: the middle of the pages laid out so far (only those are rows)
    const jumpStart = Date.now()
    await t('window.__pagedViewTest.scrollToFraction(0.5)')
    state = await settle()
    console.log(`  jump to the middle: pages shown in ${Date.now() - jumpStart} ms; visible ${JSON.stringify(state.visiblePages.map(p => (p.isExact ? '' : '≈') + p.ordinal))}; regions ${state.regions.length}`)
    if (!state.visiblePages.length) problems.push(`${file}: nothing shown after a jump`)
    await check('jump')
    // scroll up from there: every page above is laid out already
    for (let i = 0; i < 8; i++) { await t('window.__pagedViewTest.scrollBy(-850)'); await page.waitForTimeout(30) }
    state = await settle()
    console.log(`  scrolled up 8 screens: visible ${JSON.stringify(state.visiblePages.map(p => (p.isExact ? '' : '≈') + p.ordinal))}; regions ${JSON.stringify(state.regions.map(r => r.kind === 'run' ? `run ${r.pages}` : `gap ≈${r.estimatedPages}`))}`)
    await check('up')
    for (let i = 0; i + 1 < state.regions.length; i++) if (state.regions[i].kind === 'run' && state.regions[i + 1].kind === 'run') problems.push(`${file}: two runs left beside each other with nothing edited (only an edit leaves pages after a place not laid out yet): ${JSON.stringify(state.regions)}`)

    // zoom by transform: same first page, fast
    const firstBefore = state.visiblePages[0]?.start
    const zoomStart = await t('performance.now()')
    await t('window.__pagedViewTest.setZoom(1.6)')
    const zoomMs = (await t('performance.now()')) - zoomStart
    state = await settle()
    console.log(`  zoom 1.6: ${zoomMs.toFixed(1)} ms; first visible ${JSON.stringify(state.visiblePages[0]?.start)} (was ${JSON.stringify(firstBefore)})`)
    if (zoomMs > 50) problems.push(`${file}: zoom took ${zoomMs.toFixed(0)} ms`)
    await check('zoom')
    const empty = await t(`[...document.querySelectorAll('.paged-page')].filter(p => !p.classList.contains('paged-page-loading') && !p.querySelector('.paged-block')).length`)
    if (empty) problems.push(`${file}: ${empty} shown pages without text`)
    console.log(`  pages with footnotes measured: ${state.pagesWithNotes}; visible notes ${JSON.stringify(state.visiblePages.map(p => p.notes))}`)
    // footnotes: jump to a block holding one; its page shows the separator and the note below the text
    const references = await t(`fetch('/api/documents/' + window.__pagedViewTest.documentId() + '/note-references').then(r => r.json())`)
    const footnote = references.filter(r => r.kind === 'footnote')[Math.floor(references.length / 3)]
    if (footnote) {
      await t(`window.__pagedViewTest.jumpToBlock(${footnote.blockIndex})`)
      state = await settle()
      const shown = await t(`[...document.querySelectorAll('.paged-page')].filter(p => p.querySelector('.paged-block[data-block="${footnote.blockIndex}"]') && p.querySelector('.paged-page-notes .paged-note')).map(p => {
        const notes = p.querySelector('.paged-page-notes').getBoundingClientRect(), body = p.querySelector('.paged-page-body').getBoundingClientRect()
        return { notes: p.querySelectorAll('.paged-page-notes .paged-note').length, overlap: notes.top < body.bottom - 1, text: p.querySelector('.paged-page-notes').textContent.trim().slice(0, 40) }
      })`)
      await t('window.__pagedViewTest.setZoom(0.75)'); await settle()
      await page.screenshot({ path: path.join(here, `pagedViewCheck-${path.basename(file)}-footnote.png`) })
      console.log(`  footnote at block ${footnote.blockIndex}: pages showing it with notes ${JSON.stringify(shown)}; measured with notes ${state.pagesWithNotes}`)
      if (!shown.length) problems.push(`${file}: the page of block ${footnote.blockIndex} shows no footnote`)
      for (const s of shown) if (s.overlap) problems.push(`${file}: footnotes overlap the text on the page of block ${footnote.blockIndex}`)
      await check('footnote')
    }
    const heap = await t('performance.memory ? Math.round(performance.memory.usedJSHeapSize / 1048576) : -1')
    console.log(`  JS heap ${heap} MB; weight/page ${state.weightPerPage}`)
    await page.screenshot({ path: path.join(here, `pagedViewCheck-${path.basename(file)}.png`) })
    await page.close()
    // no connection for one request to the demo's own web server (Windows runners, run 52270365700; layoutGolden.mjs does the same): the file once more, only that time counts
    if (isUnanswered && !isAgain) { console.log('  AGAIN'); problems.length = problemsBefore; tries.splice(tries.findIndex(one => one.file === file) + 1, 0, { file, isAgain: true }) }
  }
} finally {
  await browser.close()
  await vite.close()
  if (devServer) devServer.kill()
}
if (problems.length) { console.log(`PROBLEMS (${problems.length}):`); for (const p of problems.slice(0, 40)) console.log('  ' + p); process.exit(1) }
console.log('ALL PASSED')
