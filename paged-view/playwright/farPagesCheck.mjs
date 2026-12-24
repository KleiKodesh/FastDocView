// Blocks read again or changed in place while the page holding the caret stays in the DOM at the top and the reader is at the end: only the
// pages shown are laid out at once, the page count and the end stay, the pages between read right when shown, and are laid out when idle.
// LibreOffice does: SwLayAction::InternalAction skips every page outside the visible area (layact.cxx IsShortCut), SwLayIdle lays out the rest.
//   node playwright/farPagesCheck.mjs            exit code 1 on a problem; the document is made here (no file, no DevServer)
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url))
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : { channel })
let failures = 0
try {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  page.on('pageerror', error => { console.log('page error', error.message); failures++ })
  page.on('console', message => { if (message.type() === 'error' && !message.location().url.endsWith('/favicon.ico')) { console.log('console', message.text().slice(0, 300)); failures++ } })
  await page.goto(vite.resolvedUrls.local[0])
  for (const how of ['blocksRefetched', 'blocksChangedInPlace']) {
    const { problems, ...seen } = await page.evaluate(async ([source, how]) => {
      const { PagedView } = await import(source)
      const { createDemoViewport } = await import('/demoViewport.ts')
      const BLOCKS = 6000, host = document.getElementById('pages'), problems = []
      const pause = (ms = 10) => new Promise(resolve => setTimeout(resolve, ms))
      const until = async (what, holds) => { for (let i = 0; i < 3000; i++) { if (holds()) return; await pause() } throw new Error(`${what}: not in 30 s`) }
      const section = { firstBlockIndex: 0, textWidthTwips: 9000, columnLeftTwips: 1440, topMarginTwips: 1440, bottomMarginTwips: 1440, pageWidthTwips: 11906,
        pageHeightTwips: 8000, columnCount: 1, columnSpacingTwips: 720, hasColumnSeparator: false, start: 'NextPage', isRightToLeft: false, hasTitlePage: false,
        isColumnBalanceOff: false, headerDistanceTwips: 700, footerDistanceTwips: 700, pageNumberStart: -1 }
      // each block names the version of the text it was read from
      let version = 1, view = null
      const documentSource = { knownBlockCount: () => BLOCKS, isIndexComplete: () => true, scan: async () => BLOCKS, stylesheet: '', isRightToLeft: false, sections: [section],
        anchors: [], weights: new Int32Array(BLOCKS).fill(60),
        renderBlocks: async (first, count) => {
          const asked = version
          await pause(5)
          return Array.from({ length: Math.min(count, BLOCKS - first) }, (_, i) => ({ index: first + i, html: `<p style="margin:0;font:16px/20px Arial">v${asked} ${first + i} text</p>` }))
        } }
      const viewport = createDemoViewport(host, () => view)
      view = new PagedView(host, documentSource, { viewport })
      await view.ready
      await until('the whole layout', () => view.pageInfo().isExact)
      const startsNow = () => view.layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => `${run.pages.blockAt(i)}:${run.pages.offsetAt(i)}`) : ['gap'])
      const starts = startsNow(), pages = starts.length
      // the caret's row stays in the DOM, as a host keeps the rows of the selection (the app's pinnedRows)
      const caretRow = [...view.attached].find(([, row]) => row === 0)[0], detachRow = view.detachRow
      view.detachRow = function (row) { if (row !== caretRow) detachRow.call(view, row) }
      await view.goToPage(pages)
      const mounted = () => [...host.querySelectorAll('.paged-page:not(.paged-page-loading)')].map(one => Number(one.dataset.block)).sort((a, b) => a - b)
      await until('the first page and the last', () => { const all = mounted(); return all[0] === 0 && all[1] > BLOCKS / 2 && !host.querySelector('.paged-page-loading') })
      const inView = () => {
        const box = host.getBoundingClientRect()
        return [...host.querySelectorAll('.paged-page:not(.paged-page-loading) .paged-page-body .paged-block')].filter(one => { const { top, bottom } = one.getBoundingClientRect(); return bottom > box.top && top < box.bottom })
          .map(one => ({ block: Number(one.dataset.block), version: /v(\d+) /.exec(one.textContent)?.[1] }))
      }
      const lastInView = () => Math.max(-1, ...inView().map(one => one.block))
      if (lastInView() < BLOCKS - 30) problems.push(`the end is not in view to begin with: ${lastInView()}`)

      // what is laid out before the idle steps: those are held back
      const laidOut = new Set(), { measurer } = view, measure = measurer.measure
      measurer.measure = function (...given) { for (const item of given[3]) laidOut.add(item.index); return measure.apply(measurer, given) }
      view.scheduleIdleLayout = () => {}
      version = 2
      let fewest = pages, most = pages, watching = true
      const watch = (async () => { while (watching) { const count = view.totalPages(); fewest = Math.min(fewest, count); most = Math.max(most, count); await pause(0) } })()
      await (how === 'blocksRefetched' ? view.blocksRefetched(1, BLOCKS - 1) : view.blocksChangedInPlace([1, BLOCKS - 1]))
      await pause(300)
      const atOnce = laidOut.size, between = [...laidOut].filter(block => block > 400 && block < BLOCKS - 400).length, end = lastInView(), stale = inView().filter(one => one.version !== '2').length
      watching = false; await watch
      if (between > 0) problems.push(`${between} blocks between the shown pages were laid out at once (of ${atOnce})`)
      if (fewest !== pages || most !== pages) problems.push(`the page count went from ${pages} to ${fewest}..${most}`)
      if (end < BLOCKS - 30) problems.push(`the end left the view: the last block in view is ${end}`)
      if (stale > 0) problems.push(`${stale} blocks in view still show the old text`)
      const waiting = view.state().dirtyBlocks
      if (waiting < BLOCKS / 2) problems.push(`the blocks between are not waiting for the idle steps: ${waiting}`)

      // the reader comes to the middle before the idle steps: never the old text, in any frame
      let old = 0, isShown = false
      watching = true
      const frames = (async () => { while (watching) { old += inView().filter(one => one.block > 0 && one.version !== '2').length; await new Promise(requestAnimationFrame) } })()
      await view.goToPage(pages >> 1)
      await until('the middle', () => { const now = inView(); return isShown = now.some(one => Math.abs(one.block - BLOCKS / 2) < 200) })
      await pause(300)
      watching = false; await frames
      if (old > 0 || !isShown) problems.push(`the middle showed the old text (${old} blocks over its frames)`)

      // then the idle steps
      delete view.scheduleIdleLayout
      measurer.measure = measure
      view.scheduleIdleLayout()
      await until('the idle steps', () => view.state().dirtyBlocks === 0 && view.pageInfo().isExact)
      if (startsNow().join() !== starts.join()) problems.push('the pages start elsewhere in the end')
      const now = { pages, atOnce, between, fewest, most, end, waiting }
      view.dispose(); viewport.dispose()
      return { ...now, problems }
    }, [`/@fs/${path.join(here, '../src/index.ts').replaceAll('\\', '/')}`, how])
    failures += problems.length
    console.log(`${problems.length > 0 ? 'FAIL' : 'PASS'}  ${how}, the caret's page at the top and the end in view: ${JSON.stringify(seen)}${problems.map(problem => `\n      ${problem}`).join('')}`)
  }
  // An Enter at the top while the reader has been at the end: every page after it waits to be laid out, the list numbers after it are told at
  // once, and the reader jumps to the middle. The middle is shown soon and stays, and no page row between is lost.
  {
    const { problems, ...seen } = await page.evaluate(async (source) => {
      const { PagedView } = await import(source)
      const { createDemoViewport } = await import('/demoViewport.ts')
      const host = document.getElementById('pages'), problems = []
      let blocks = 20000, version = 1, view = null
      const pause = (ms = 10) => new Promise(resolve => setTimeout(resolve, ms))
      const until = async (what, holds, ms = 60000) => { const began = performance.now(); while (performance.now() - began < ms) { if (holds()) return Math.round(performance.now() - began); await pause() } problems.push(`${what}: not in ${ms} ms`); return -1 }
      const section = { firstBlockIndex: 0, textWidthTwips: 9000, columnLeftTwips: 1440, topMarginTwips: 1440, bottomMarginTwips: 1440, pageWidthTwips: 11906,
        pageHeightTwips: 8000, columnCount: 1, columnSpacingTwips: 720, hasColumnSeparator: false, start: 'NextPage', isRightToLeft: false, hasTitlePage: false,
        isColumnBalanceOff: false, headerDistanceTwips: 700, footerDistanceTwips: 700, pageNumberStart: -1 }
      const documentSource = { knownBlockCount: () => blocks, isIndexComplete: () => true, scan: async () => blocks, stylesheet: '', isRightToLeft: false, sections: [section],
        anchors: [], weights: new Int32Array(blocks).fill(60),
        renderBlocks: async (first, count) => {
          const asked = version, known = blocks
          await pause(5)
          return Array.from({ length: Math.min(count, known - first) }, (_, i) => ({ index: first + i, html: `<p style="margin:0;font:16px/20px Arial">v${asked} ${first + i} text</p>` }))
        } }
      const viewport = createDemoViewport(host, () => view)
      view = new PagedView(host, documentSource, { viewport })
      await view.ready
      await until('the whole layout', () => view.pageInfo().isExact)
      const pages = view.totalPages()
      const caretRow = [...view.attached].find(([, row]) => row === 0)[0], detachRow = view.detachRow
      view.detachRow = function (row) { if (row !== caretRow) detachRow.call(view, row) }
      const isShown = block => {
        const box = host.getBoundingClientRect()
        return [...host.querySelectorAll('.paged-page:not(.paged-page-loading) .paged-page-body .paged-block')].some(one => {
          const { top, bottom } = one.getBoundingClientRect()
          return bottom > box.top && top < box.bottom && Math.abs(Number(one.dataset.block) - block) < 40
        })
      }
      await view.goToPage(pages)
      await until('the end', () => isShown(blocks - 1))
      await view.goToPage(1)
      await until('the top', () => isShown(0))
      let fewest = pages, watching = true
      const watch = (async () => { while (watching) { fewest = Math.min(fewest, view.totalPages()); await pause(0) } })()
      // the Enter; the numbers after it, told in steps while its pages are laid out
      blocks++; version = 2
      const entered = view.blocksChanged(0, 0, 1)
      const told = (async () => { for (let from = 2; from < blocks; from += 4000) { await pause(5); await Promise.race([view.blocksRefetched(from, Math.min(blocks, from + 4000) - 1), pause(50)]) } })()
      await Promise.race([entered, pause(300)])
      await told
      const middle = blocks >> 1
      void view.jumpToBlock(middle)
      const shownAfter = await until(`block ${middle} shown`, () => isShown(middle), 5000)
      await until('everything laid out', () => view.state().dirtyBlocks === 0 && view.pageInfo().isExact)
      if (!isShown(middle)) problems.push(`block ${middle} is not in view any more in the end`)
      watching = false; await watch
      if (fewest < pages - 2) problems.push(`page rows were lost: ${pages} pages, ${fewest} at the fewest`)
      if (view.layout.regions.some(({ run }) => !run)) problems.push('a hole is left between the pages')
      view.dispose(); viewport.dispose()
      return { pages, fewest, shownAfter, problems }
    }, `/@fs/${path.join(here, '../src/index.ts').replaceAll('\\', '/')}`)
    failures += problems.length
    console.log(`${problems.length > 0 ? 'FAIL' : 'PASS'}  an Enter at the top, the numbers after it told, a jump to the middle: ${JSON.stringify(seen)}${problems.map(problem => `\n      ${problem}`).join('')}`)
  }
} finally { await browser.close(); await vite.close() }
process.exit(failures === 0 ? 0 : 1)
