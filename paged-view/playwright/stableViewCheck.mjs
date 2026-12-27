// The reader's place while the pages are laid out again (Layout > Margins): the first block in view stays where it is, in every frame
// painted, through the relayout of the shown pages and the idle steps over all the others, and a jump made meanwhile stays where it landed.
// The pages they end with are those of the paper, wherever the reader was: on the first margins again, the first page starts again.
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
  // what the page starting at `start` holds, and what does not fit its layout
  const pageAt = (page, start) => page.evaluate(async start => {
    const test = window.__pagedViewTest, [block, offset] = start.split(':').map(Number)
    await test.jumpToBlock(block)
    let shown = null
    for (let i = 0; i < 100 && !shown; i++) {
      await new Promise(resolve => setTimeout(resolve, 50))
      test.scrollBy(i % 20 === 19 ? 600 : 0)
      shown = document.querySelector(`.paged-page[data-block="${block}"][data-offset="${offset}"]:not(.paged-page-loading)`)
    }
    if (!shown) return 'not shown'
    const body = shown.querySelector('.paged-page-body').getBoundingClientRect()
    return JSON.stringify({ height: Math.round(body.height * 10) / 10, notes: Math.round(shown.querySelector('.paged-page-notes')?.getBoundingClientRect().height ?? 0),
      blocks: [...shown.querySelectorAll('.paged-page-body .paged-block[data-block]')].map(one => [Number(one.dataset.block), ...[...one.getClientRects()].map(r => `${Math.round(r.left - body.left)},${Math.round((r.top - body.top) * 10) / 10}..${Math.round((r.bottom - body.top) * 10) / 10}`)].join(' ')),
      problems: test.verify() })
  }, start)
  const pageStarts = () => page.evaluate(() => window.__pagedViewTest.pageStarts().map(start => `${start.block}:${start.offset}`))
  let width = 0
  const startsAt = new Map([[width, await pageStarts()]])                // (the first: laid out as the document opened)
  for (const { part, twips, jumps } of [{ part: 0.5, twips: 700 }, { part: 0.9, twips: -700 }, { part: 0.2, twips: 700, jumps: 0.7 }, { part: 0.2, twips: -700, jumps: 0.33 }, { part: 0.6, twips: 700, jumps: 0.55 }, { part: 0.35, twips: -700 }]) {
    const result = await page.evaluate(async ({ part, twips, jumps }) => {
      const test = window.__pagedViewTest, host = document.getElementById('pages')
      const starts = test.pageStarts(), last = starts[starts.length - 1].block
// what a frame paints: a resize observer runs after every animation callback of the frame and its layout, before it is painted
      const probe = document.body.appendChild(document.createElement('div'))
      probe.style.cssText = 'position: fixed; height: 1px; left: 0; top: 0; visibility: hidden'
      let resolvePainted = () => {}
      new ResizeObserver(() => resolvePainted()).observe(probe)
      const painted = () => new Promise(resolve => requestAnimationFrame(() => { resolvePainted = resolve; probe.style.width = probe.style.width === '1px' ? '2px' : '1px' }))
      // where a block begins on the pages, as seen: a page holds the first blocks of the next one too, cut off past its column or below its
      // body, and a block may run on from the page before (data-block / data-offset: where the page starts)
      const topIn = (page, element) => {
        if (page.dataset.block === element.dataset.block && Number(page.dataset.offset) > 0) return null
        const box = page.querySelector('.paged-page-body').getBoundingClientRect()
        const rect = [...element.getClientRects()].find(one => one.height > 0 && one.left + one.width / 2 > box.left && one.left + one.width / 2 < box.right && one.top < box.bottom - 1 && one.bottom > box.top)
        return rect ? rect.top - host.getBoundingClientRect().top : null
      }
      const shown = selector => [...document.querySelectorAll('.paged-page')].flatMap(page => [...page.querySelectorAll('.paged-page-body ' + selector)].map(one => ({ block: Number(one.dataset.block), y: topIn(page, one) }))).filter(one => one.y !== null)
      // (the frame a jump lands in can show it twice: the page above, not laid out on the new paper yet, runs on into it. The one at its place counts)
      const topOf = (block, near) => shown(`.paged-block[data-block="${block}"]`).sort((a, b) => Math.abs(a.y - near) - Math.abs(b.y - near))[0]?.y ?? null
      const firstInView = () => shown('.paged-block[data-block]').filter(one => one.y >= 0 && one.y < host.clientHeight).sort((a, b) => a.y - b.y)[0]
      await test.jumpToBlock(Math.floor(last * part))
      test.scrollBy(300)
      for (let i = 0; i < 30; i++) await painted()
      const pagesBefore = starts.length, frames = [], places = []
      let loading = 0
      let kept = firstInView()
      void test.widenText(twips)
      const began = performance.now()
      if (jumps) {                                                      // a jump in the middle of it: from where it lands on, the same
        for (let i = 0; i < 10; i++) await painted()
        await test.jumpToBlock(Math.floor(last * jumps))
        // its blocks are read from the server first (.paged-page-loading): the place counts from the frame that shows them
        for (let i = 0; i < 300 && (i < 3 || !firstInView() || document.querySelector('.paged-page-loading')); i++) { await painted(); if (document.querySelector('.paged-page-loading')) loading++ }
        kept = firstInView()
        if (!kept) throw new Error(`nothing in view after the jump: ${document.querySelectorAll('.paged-page').length} pages, ${loading} frames loading`)
      }
      for (let done = 0; done < 5 && performance.now() - began < 120_000; done = test.pageInfo().isExact ? done + 1 : 0) {
        await painted()
        const y = topOf(kept.block, kept.y)
        frames.push(y === null ? null : Math.round((y - kept.y) * 10) / 10)
        if (frames.length === 1 || frames[frames.length - 1] !== frames[frames.length - 2]) places.push(`${frames.length}: ${y === null ? 'none, ' + document.querySelectorAll('.paged-page-loading').length + ' loading of ' + document.querySelectorAll('.paged-page').length : frames[frames.length - 1]}`)
      }
      return { kept, pagesBefore, pages: test.pageStarts().length, isExact: test.pageInfo().isExact, frames: frames.length, loading, places: places.slice(0, 20), gone: frames.filter(y => y === null).length,
        most: Math.max(...frames.map(y => Math.abs(y ?? 0))), moved: frames.filter(y => y !== null && Math.abs(y) > 2).length }
    }, { part, twips, jumps })
    console.log(`${part} ${twips}${jumps ? ' with a jump' : ''}: ${JSON.stringify(result)}`)
    if (!result.isExact || result.pages === result.pagesBefore) problems.push(`${part}: the pages were not laid out again`)
    width += twips
    const starts = await pageStarts(), expected = startsAt.get(width) ?? starts, only = (some, others) => { const known = new Set(others); return some.filter(start => !known.has(start)) }
    const wrong = only(starts, expected).length
    startsAt.set(width, expected)
    if (wrong > 0 && width === 0) {                                 // which of the two is right: the page before the first one that differs, both ways
      const at = starts[starts.indexOf(only(starts, expected)[0]) - 1]
      console.log(`  page ${at} laid out again: ${await pageAt(page, at)}`)
      const other = await browser.newPage({ viewport: { width: 1200, height: 900 } })
      await other.goto(page.url())
      await other.evaluate(name => window.__pagedViewTest.open(name), file)
      await other.waitForFunction(() => window.__pagedViewTest.pageInfo()?.isExact, null, { timeout: 180_000, polling: 200 })
      console.log(`  page ${at} opened again: ${await pageAt(other, at)}`)
      await other.close()
    }
    if (wrong > 0 || starts.length !== expected.length) problems.push(`${part}: ${starts.length} pages, ${wrong} of them starting where none did on this paper before (${expected.length} pages): ${only(starts, expected).slice(0, 5)} for ${only(expected, starts).slice(0, 5)}, then ${starts.slice(starts.indexOf(only(starts, expected)[0]) - 2).slice(0, 5)}`)
    if (result.gone > 0 || result.moved > 0) problems.push(`${part}: block ${result.kept.block} left its place in ${result.gone + result.moved} of ${result.frames} frames (at most ${result.most} px, ${result.gone} without it)`)
  }
  // The reader scrolls while the pages are laid out again (Page Down, the wheel: the browser's own scroll): the view stays where they went, no
  // step brings it back to where it was before
  {
    const scrolls = await page.evaluate(async () => {
      const test = window.__pagedViewTest, host = document.getElementById('pages'), wrong = []
      let seen = 0
      const frame = () => new Promise(resolve => requestAnimationFrame(() => setTimeout(resolve)))
      await test.jumpToBlock(Math.floor(test.pageStarts().at(-1).block * 0.4))
      for (let i = 0; i < 30; i++) await frame()
      // (a block can stand twice for a frame or two: on the page from before, and on a row that came in below it, drawn by the new layout. The one nearest `near` counts)
      const tops = near => { const found = new Map(); for (const [block, top] of allTops()) if (!found.has(block) || (near?.has(block) && Math.abs(top - near.get(block)) < Math.abs(found.get(block) - near.get(block)))) found.set(block, top); return found }
      const allTops = () => ([...document.querySelectorAll('.paged-page:not(.paged-page-loading)')].flatMap(page => { const body = page.querySelector('.paged-page-body').getBoundingClientRect()
        return [...page.querySelectorAll('.paged-page-body .paged-block[data-block]')].filter(one => page.dataset.block !== one.dataset.block || !(Number(page.dataset.offset) > 0)).flatMap(one => {
          const rect = [...one.getClientRects()].find(one => one.height > 0 && one.left + one.width / 2 > body.left && one.left + one.width / 2 < body.right && one.top < body.bottom - 1 && one.bottom > body.top)
          return rect ? [[Number(one.dataset.block), Math.round(rect.top)]] : [] }) }))
      let count = 0, scrolled = 0, waiting = null
      // the scroll in the time the scroller takes for the rows told to it, where the view is known only after it
      window.__whileRowsSettle = () => {
        if (waiting || count >= 40) return
        const before = tops()
        host.scrollTop += 300
        waiting = { before, after: tops(new Map([...before].map(([block, top]) => [block, top - 300]))) }
        count++
      }
      // (turned until ten scrolls were followed: the code before took back 4 of 11)
      for (let turns = 0; turns < 12 && seen < 10; turns++) {
        count = 0
        void test.turnPaper()
        for (let i = 0; i < 40 || (!test.pageInfo().isExact && i < 4000); i++) {
          await frame()
          if (!waiting) continue
          for (let k = 0; k < 8; k++) await frame()                 // (the redraw of the step it came in is over)
          // a block seen in all three: 300 px up, and there it stays
          const { before, after } = waiting, now = tops(after)
          const one = [...after.keys()].find(block => before.has(block) && now.has(block) && after.get(block) >= host.getBoundingClientRect().top && after.get(block) < host.getBoundingClientRect().bottom && Math.abs(before.get(block) - after.get(block) - 300) <= 1)
          if (one !== undefined && now.get(one) - after.get(one) > 100) wrong.push(`block ${one}: ${before.get(one)}, scrolled to ${after.get(one)}, then ${now.get(one)}`)
          if (one !== undefined) seen++
          waiting = null
        }
        scrolled += count
      }
      window.__whileRowsSettle = undefined
      void test.turnPaper()
      for (let done = 0, i = 0; done < 8 && i < 4000; i++) { await frame(); done = test.pageInfo().isExact ? done + 1 : 0 }
      return { count: scrolled, seen, wrong }
    })
    console.log(`scrolled ${scrolls.count} times while the pages were laid out again (${scrolls.seen} followed), brought back ${scrolls.wrong.length} times`)
    if (scrolls.seen < 10) problems.push(`only ${scrolls.seen} scrolls in the time the scroller takes were followed`)
    if (scrolls.wrong.length > 0) problems.push(`a scroll of the reader's taken back: ${scrolls.wrong.slice(0, 5).join('; ')}`)
  }
  // The paper turned and turned back, five times over, in every arrangement: what the reader sees first is there after each change, and
  // the view is where it began at the end (nothing adds up). In rows of pages down: the first block in view, at its place. Sideways: the
  // page it is on, at its place along the row.
  // In the long document one page beside none, in a shorter one (hon-yosef, its notes with it) every arrangement.
  const isShort = process.argv[2] !== undefined, turned = [[file, 'vertical', 'none', isShort ? [0.45, 0.8] : [0.45]]]
  for (const [mode, spread] of [['vertical', 'none'], ['vertical', 'pair-first'], ['vertical', 'single-first'], ['horizontal-rtl', 'none'], ['horizontal-ltr', 'none']])
    if (!isShort || spread !== 'none' || mode !== 'vertical') turned.push([isShort ? file : 'test-data/paged-real/hon-yosef-libreoffice.docx', mode, spread, [0.45, 0.8]])
  let opened = file
  for (const [name, mode, spread, parts] of turned) for (const part of parts) {
    if (name !== opened) {
      await page.evaluate(name => window.__pagedViewTest.open(name), name)
      await page.waitForFunction(() => window.__pagedViewTest.pageInfo()?.isExact, null, { timeout: 180_000, polling: 200 })
      opened = name
    }
    const steps = await page.evaluate(async ({ mode, spread, part }) => {
      const test = window.__pagedViewTest, host = document.getElementById('pages'), isSideways = mode !== 'vertical'
      const frame = () => new Promise(resolve => requestAnimationFrame(() => setTimeout(resolve)))
      const settled = async () => {
        const began = performance.now()
        for (let done = 0; done < 8 && performance.now() - began < 120_000; done = test.pageInfo().isExact && !document.querySelector('.paged-page-loading') ? done + 1 : 0) await frame()
      }
      const onPages = () => {
        const view = host.getBoundingClientRect(), found = []
        for (const page of document.querySelectorAll('.paged-page')) {
          const body = page.querySelector('.paged-page-body').getBoundingClientRect(), sheet = page.getBoundingClientRect()
          const along = isSideways ? (mode === 'horizontal-rtl' ? view.right - sheet.right : sheet.left - view.left) : 0
          if (isSideways && (along >= view.width || along + sheet.width <= 0)) continue
          for (const element of page.querySelectorAll('.paged-page-body .paged-block[data-block]')) {
            if (page.dataset.block === element.dataset.block && Number(page.dataset.offset) > 0) continue
            const rect = [...element.getClientRects()].find(one => one.height > 0 && one.left + one.width / 2 > body.left && one.left + one.width / 2 < body.right && one.top < body.bottom - 1 && one.bottom > body.top)
            if (rect) found.push({ block: Number(element.dataset.block), at: Math.round(isSideways ? along : rect.top - view.top) })
          }
        }
        return found
      }
      const length = isSideways ? host.clientWidth : host.clientHeight
      const firstInView = () => onPages().filter(one => one.at >= 0 && one.at < length).sort((a, b) => a.block - b.block)[0]
      await test.setArrangement(mode, spread)
      await settled()
      await test.jumpToBlock(Math.floor(test.pageStarts().at(-1).block * part))
      if (!isSideways) test.scrollBy(300)
      await settled()
      if (document.querySelector('.paged-page-loading')) throw new Error('the pages in view are not drawn')
      const kept = firstInView(), steps = [`block ${kept.block} at ${kept.at}`]
      for (let change = 0; change < 10; change++) {
        void test.turnPaper()
        await settled()
        const now = onPages().filter(one => one.block === kept.block).sort((a, b) => Math.abs(a.at - kept.at) - Math.abs(b.at - kept.at))[0], first = firstInView()
        steps.push({ moved: now ? now.at - kept.at : null, first: first ? first.block - kept.block : null })
      }
      return steps
    }, { mode, spread, part })
    const changes = steps.slice(1), wrong = changes.filter(one => one.moved === null || Math.abs(one.moved) > 2).length
    console.log(`${mode} ${spread} ${part}: ${steps[0]}; after each turn, px moved / blocks to the first in view: ${changes.map(one => `${one.moved ?? 'gone'}/${one.first}`).join(' ')}`)
    if (wrong > 0) problems.push(`${mode} ${spread} ${part}: the reader's place left in ${wrong} of ${changes.length} changes`)
  }
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
for (const problem of problems) console.log('PROBLEM', problem)
console.log(problems.length === 0 ? 'the view stays in its place' : `${problems.length} problems`)
process.exit(problems.length === 0 ? 0 : 1)
