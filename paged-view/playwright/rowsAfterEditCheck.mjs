// The page rows after an edit stay while the layout is on its way to them: no row goes that the edit did not take, the regions never
// overlap and no gap stands before pages laid out; a jump to the middle right after stays there; and in the end the pages are those of a
// layout from nothing. LibreOffice does: the pages below an edit stay in the layout, invalid, until they are formatted (sw/source/core/
// layout/layact.cxx SwLayAction::InternalAction from the first visible page, IsShortCut below the visible area, SwLayIdle the rest).
//   node playwright/rowsAfterEditCheck.mjs [--rounds <n>] [--seed <n>]
// exit code 1 on a problem; the document is made here (no file, no DevServer)
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url))
const argv = process.argv.slice(2)
const option = (name, value) => { const i = argv.indexOf(name); return i >= 0 ? Number(argv[i + 1]) : value }
const rounds = option('--rounds', 25), firstSeed = option('--seed', 1)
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
  await page.evaluate(async source => {
    const { PagedView } = await import(source)
    const { createDemoViewport } = await import('/demoViewport.ts')
    const host = document.getElementById('pages')
    window.pause = (ms = 10) => new Promise(resolve => setTimeout(resolve, ms))
    const section = { firstBlockIndex: 0, textWidthTwips: 9000, columnLeftTwips: 1440, topMarginTwips: 1440, bottomMarginTwips: 1440, pageWidthTwips: 11906,
      pageHeightTwips: 8000, columnCount: 1, columnSpacingTwips: 720, hasColumnSeparator: false, start: 'NextPage', isRightToLeft: false, hasTitlePage: false,
      isColumnBalanceOff: false, headerDistanceTwips: 700, footerDistanceTwips: 700, pageNumberStart: -1 }
    const htmlOf = ({ lines, text }) => `<p style="margin:0;font:16px/20px Arial;orphans:2;widows:2">${Array.from({ length: lines }, (_, i) => `${text} ${i}`).join('<br>')}</p>`
    /** A document of `blocks` in a view; every change of its layout is looked at: `problems`, `fewestRows`. */
    window.open = async blocks => {
      const doc = { blocks: blocks.slice(), problems: [], fewestRows: Infinity, replaced: 0, view: null }
      const source = { knownBlockCount: () => doc.blocks.length, isIndexComplete: () => true, scan: async () => doc.blocks.length, stylesheet: '', isRightToLeft: false,
        sections: [section], anchors: [], weights: null,
        renderBlocks: async (first, count) => { await pause(2); return doc.blocks.slice(first, first + count).map((block, i) => ({ index: first + i, html: htmlOf(block) })) } }
      const weigh = () => { source.weights = Int32Array.from(doc.blocks, block => block.lines * 60) }
      weigh()
      const viewport = createDemoViewport(host, () => doc.view)
      const view = doc.view = new PagedView(host, source, { viewport })
      await view.ready
      doc.settled = async () => {
        for (let quiet = 0, k = 0; quiet < 3; k++) {
          if (k > 6000) throw new Error('not settled: ' + JSON.stringify(view.state()))
          await pause()
          quiet = view.pageInfo().isExact && view.editsPending === 0 ? quiet + 1 : 0
        }
      }
      await doc.settled()
      // the rows the scroller is told are others: `replaced` counts them
      const rowsChanged = viewport.rowsChanged
      viewport.rowsChanged = change => { doc.replaced += change.removed; rowsChanged(change) }
      const apply = view.apply
      view.apply = function (change) {
        const changed = apply.call(view, change), { regions } = view.layout
        doc.fewestRows = Math.min(doc.fewestRows, view.rowCount)
        let reached = 0
        regions.forEach((region, i) => {
          const from = region.kind === 'gap' ? region.gap.first : region.run.pages.length > 0 ? region.run.pages.blockAt(0) : reached
          const trail = () => JSON.stringify(view.regionsTrail().regions).slice(0, 400)
          if (from < reached) doc.problems.push(`region ${i} starts at ${from}, the one before reaches ${reached}: ${trail()}`)
          if (region.kind === 'gap' && regions[i + 1]?.kind === 'run') doc.problems.push(`a gap before pages laid out: ${trail()}`)
          reached = region.kind === 'gap' ? region.gap.end : region.run.next === null ? doc.blocks.length : region.run.next.block
        })
        return changed
      }
      doc.starts = () => view.layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => `${run.pages.blockAt(i)}:${run.pages.offsetAt(i)}`) : ['gap'])
      doc.inView = () => {
        const box = host.getBoundingClientRect()
        return [...host.querySelectorAll('.paged-page:not(.paged-page-loading) .paged-page-body .paged-block')].filter(one => { const { top, bottom } = one.getBoundingClientRect(); return bottom > box.top && top < box.bottom })
          .map(one => Number(one.dataset.block))
      }
      /** Blocks [first, last] become `added`. */
      doc.edit = (first, last, added) => {
        doc.blocks.splice(first, last - first + 1, ...added)
        weigh()
        doc.fewestRows = Infinity
        return view.blocksChanged(first, last, first + added.length - 1)
      }
      doc.changedInPlace = (first, last, how) => {
        for (let i = first; i <= last; i++) doc.blocks[i] = { ...doc.blocks[i], text: `${i} read` }
        doc.fewestRows = Infinity
        return how === 'one edit' ? view.blocksChanged(first, last, last) : view.blocksChangedInPlace([first, last])
      }
      doc.dispose = () => { view.dispose(); viewport.dispose() }
      return doc
    }
  }, `/@fs/${path.join(here, '../src/index.ts').replaceAll('\\', '/')}`)
  const report = (name, { problems, ...seen }) => {
    if (problems.length > 0) failures++
    console.log(`${problems.length > 0 ? 'FAIL' : 'PASS'}  ${name}: ${JSON.stringify(seen)}${problems.slice(0, 5).map(problem => `\n      ${problem}`).join('')}`)
  }

  // every page is cut one line later after an Enter at the top, to the end: the pages after it never meet the old ones
  for (const how of ['blocksChangedInPlace', 'one edit']) report(`an Enter at the top, every paragraph read again (${how}), a jump to the middle`, await page.evaluate(async how => {
    const BLOCKS = 6000, doc = await open(Array.from({ length: BLOCKS }, (_, i) => ({ lines: 1, text: `${i} text` }))), { view } = doc
    const rows = view.rowCount
    // the pages the edit laid out, and those a pass of the background layout went on with meanwhile: the first run's
    doc.replaced = 0
    const [laidOut, replaced] = await (async () => {
      let seen = null
      const layOut = view.apply
      view.apply = change => { const changed = layOut(change); seen ??= [view.layout.regions[0].run?.pages.length ?? 0, doc.replaced]; return changed }
      await doc.edit(3, 3, [{ lines: 1, text: '3 te' }, { lines: 1, text: 'xt' }])
      view.apply = layOut
      return seen
    })()
    const afterEnter = Math.min(doc.fewestRows, view.rowCount)
    // rows after the edit's pages only move: nothing past what was laid out is replaced
    if (replaced > laidOut) doc.problems.push(`${replaced} rows replaced for ${laidOut} pages laid out`)
    const read = doc.changedInPlace(4, BLOCKS, how)
    await read
    const afterRead = Math.min(doc.fewestRows, view.rowCount)
    const middle = Math.floor(view.totalPages() / 2)
    await view.goToPage(middle)
    await pause(300)
    const wanted = Number(doc.starts()[middle - 1].split(':')[0])
    const shown = doc.inView(), afterJump = Math.min(doc.fewestRows, view.rowCount)
    await doc.settled()
    const later = doc.inView(), fewest = Math.min(doc.fewestRows, view.rowCount)
    if (fewest < rows || afterEnter < rows || afterRead < rows) doc.problems.push(`rows went: ${rows} before`)
    if (!shown.some(block => Math.abs(block - wanted) < 40)) doc.problems.push(`the middle (block ${wanted}) is not shown after the jump: ${shown[0]}-${shown.at(-1)}`)
    if (!later.some(block => Math.abs(block - wanted) < 60)) doc.problems.push(`the reader's place was lost: ${later[0]}-${later.at(-1)}, was ${shown[0]}`)
    const fresh = await (async () => { const starts = doc.starts(), blocks = doc.blocks; doc.dispose(); const other = await open(blocks); const same = other.starts().join() === starts.join(); other.dispose(); return same })()
    if (!fresh) doc.problems.push('the pages are not those of a layout from nothing')
    return { rows, laidOut, replaced, afterEnter, afterRead, afterJump, fewest, wanted, shown: [shown[0], shown.at(-1)], later: [later[0], later.at(-1)], problems: doc.problems }
  }, how))

  // random edits, one on the other before the layout has met the old pages, the reader anywhere
  report(`random edits, ${rounds} rounds from seed ${firstSeed}`, await page.evaluate(async ({ rounds, firstSeed }) => {
    const problems = []
    let edits = 0, seams = 0
    for (let seed = firstSeed; seed < firstSeed + rounds; seed++) {
      let state = seed * 2654435761 >>> 0
      const random = n => { state = (Math.imul(state, 1664525) + 1013904223) >>> 0; return Math.floor(state / 4294967296 * n) }
      // some documents of even lines (nothing meets), some of long and short paragraphs (pages start inside them)
      const longest = [1, 3, 30][seed % 3], block = i => ({ lines: 1 + random(longest), text: `${i} text` })
      const doc = await open(Array.from({ length: 300 + random(500) }, (_, i) => block(i))), { view } = doc
      const log = []
      for (let k = 0; k < 8; k++) {
        const count = doc.blocks.length, first = random(count), kind = random(5)
        if (random(3) === 0) void view.goToPage(1 + random(view.totalPages()))
        let done
        if (kind === 0) { const last = Math.min(count - 1, first + random(count)); log.push(`in place ${first}-${last}`); done = doc.changedInPlace(first, last, random(2) ? 'one edit' : '') }
        else if (kind === 1) { const last = Math.min(count - 2, first + random(4)); if (last < first) continue; log.push(`delete ${first}-${last}`); done = doc.edit(Math.max(0, first - 1), last, [block(first)]) }
        else if (kind === 2) { const added = Array.from({ length: 2 + random(60) }, (_, i) => block(first + i)); log.push(`paste ${added.length} at ${first}`); done = doc.edit(first, first, added) }
        else { log.push(`Enter at ${first}`); done = doc.edit(first, first, [block(first), block(first + 1)]) }
        edits++
        if (random(2)) await done
        if (random(3) === 0) await pause(random(40))
        if (view.layout.regions.length > 1) seams++
        if (random(3) === 0) await doc.settled()
      }
      await doc.settled()
      const starts = doc.starts(), blocks = doc.blocks
      problems.push(...doc.problems.slice(0, 2).map(problem => `seed ${seed}: ${problem}; ${log.join(', ')}`))
      doc.dispose()
      const fresh = await open(blocks), wanted = fresh.starts()
      fresh.dispose()
      const at = wanted.findIndex((start, i) => start !== starts[i])
      if (at >= 0 || wanted.length !== starts.length) problems.push(`seed ${seed}: page ${at + 1} starts at ${starts[at]}, from nothing at ${wanted[at]} (${starts.length} and ${wanted.length} pages); ${log.join(', ')}`)
    }
    return { edits, seams, problems }
  }, { rounds, firstSeed }))
} finally { await browser.close(); await vite.close() }
process.exit(failures === 0 ? 0 : 1)
