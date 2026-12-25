// Live check of the paged view (no app): starts the C# dev server (built Release) and the demo's Vite server, opens a file,
// scrolls, jumps, zooms, and reads window.__pagedViewTest. Prints timings and every problem; exit code 1 on a problem.
//   node playwright/pagedViewCheck.mjs [--places <n>] <file> [<file> ...]      (paths relative to the repository root work)
// --places: only <n> places through the document, each opened afresh, jumped to, scrolled up from and zoomed, then the first
// PAGES_IN_TURN pages one after the other; a page that shows the next page's first character is printed with its blocks' boxes.
// PAGED_VIEW_BROWSER: a browser channel or executable (default: Playwright's own Chromium)
import { chromium } from 'playwright'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const here = path.dirname(fileURLToPath(import.meta.url))
const repository = path.resolve(here, '../..')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const args = process.argv.slice(2)
const places = args[0] === '--places' ? Number(args.splice(0, 2)[1]) : 0
const files = args
const PAGES_IN_TURN = 200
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
const channel = process.env.PAGED_VIEW_BROWSER
const browser = await chromium.launch(!channel ? {} : channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
try {
  for (const file of files) {
    const page = await browser.newPage({ viewport: { width: 1200, height: 900 } })
    // opening a document again while its blocks are read gives those reads up (409, DevServer Program.cs): the one message expected
    const isGivenUpRead = message => places > 0 && message.text() === 'Failed to load resource: the server responded with a status of 409 (Conflict)'
      && new URL(message.location().url).pathname.startsWith('/api/documents/')
    page.on('console', message => { if (message.type() === 'error' && !isGivenUpRead(message)) problems.push(`${file}: console: ${message.text()} ${message.location().url}`) })
    page.on('pageerror', error => problems.push(`${file}: page error: ${error.message}`))
    await page.goto(demoUrl)
    const t = expression => page.evaluate(expression)
    const settle = async () => { for (let i = 0; i < 200; i++) { await page.waitForTimeout(50); const s = await t('window.__pagedViewTest.state()'); if (s && s.visiblePages.length > 0 && !(await t('document.querySelector(".paged-page-loading")'))) { await page.waitForTimeout(150); return s } } problems.push('settle timed out: ' + JSON.stringify((await t('window.__pagedViewTest.state()'))?.nextTask)); return t('window.__pagedViewTest.state()') }
    const check = async label => {
      const bad = await t('window.__pagedViewTest.verify()')
      for (const b of bad) problems.push(`${file} ${label}: page at block ${b.block}/${b.offset}: ${b.problem}`)
      return bad.length
    }
    if (places > 0) {
      let checked = 0
      const checkPlace = async label => {
        checked++
        for (const bad of await t('window.__pagedViewTest.verify()')) {
          problems.push(`${file} ${label}: page at block ${bad.block}/${bad.offset}: ${bad.problem}`)
          console.log(`  ${label}: ${JSON.stringify(await page.evaluate(start => {
            const body = [...document.querySelectorAll('.paged-page')].find(p => p.dataset.block == start.block && p.dataset.offset == start.offset)?.querySelector('.paged-page-body')
            const box = r => [r.left, r.top, r.right, r.bottom].map(v => Math.round(v * 100) / 100)
            return body && { bodyHeight: body.style.height, body: box(body.getBoundingClientRect()), blocks: [...body.querySelectorAll('.paged-block')].map(b => [b.dataset.block, ...[...b.getClientRects()].map(box)]) }
          }, bad))}`)
        }
      }
      for (let place = 0; place < places; place++) {
        const fraction = (place + 0.5) / places
        await page.evaluate(f => window.__pagedViewTest.open(f), file); await settle()
        await t(`window.__pagedViewTest.scrollToFraction(${fraction})`); await settle(); await checkPlace(`jump ${fraction.toFixed(3)}`)
        for (let i = 0; i < 8; i++) { await t('window.__pagedViewTest.scrollBy(-850)'); await page.waitForTimeout(30) }
        await settle(); await checkPlace(`up ${fraction.toFixed(3)}`)
        await t('window.__pagedViewTest.setZoom(1.6)'); await settle(); await checkPlace(`zoom ${fraction.toFixed(3)}`)
        await t('window.__pagedViewTest.setZoom(1)')
      }
      await page.evaluate(f => window.__pagedViewTest.open(f), file); await settle()
      const seen = new Set()
      for (let screen = 0; screen < PAGES_IN_TURN * 3 && seen.size < PAGES_IN_TURN; screen++) {
        await checkPlace(`page ${seen.size + 1}`)
        const before = seen.size
        for (const start of await t(`[...document.querySelectorAll('.paged-page:not(.paged-page-loading)')].map(p => p.dataset.block + '/' + p.dataset.offset)`)) seen.add(start)
        if (seen.size === before && screen > 0 && (await t('window.__pagedViewTest.state().isComplete'))) break
        await t('window.__pagedViewTest.scrollBy(1000)'); await settle()
      }
      console.log(`${file}: ${seen.size} pages checked one after the other`)
      console.log(`${file}: ${checked} checks at ${places} places, ${problems.length} problem(s)`)
      await page.close()
      continue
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
    console.log(`  scrolled 30 screens in ${Date.now() - scrollStart} ms: visible ${JSON.stringify(state.visiblePages.map(p => p.ordinal))}; measured ${state.measuredPages} pages, ${(state.measureMilliseconds - before).toFixed(1)} ms in ${state.passes - passesBefore} passes; mounted ${state.mountedPages}; index ${state.isIndexComplete ? 'complete' : 'being built'}, next ${state.nextTask}`)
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
  }
} finally {
  await browser.close()
  await vite.close()
  if (devServer) devServer.kill()
}
if (problems.length) { console.log(`PROBLEMS (${problems.length}):`); for (const p of problems.slice(0, 40)) console.log('  ' + p); process.exit(1) }
console.log('ALL PASSED')
