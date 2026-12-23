// Edits over long ranges and edits one after the other, in the Pages view: what is laid out first, and once the layout has settled the pages
// a fresh layout of the same text gives.
//   node playwright/editsCheck.mjs [--rounds <n>] [--seed <n>]
// The document is made here (no file, no DevServer).
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url))
const argv = process.argv.slice(2)
const option = (name, value) => { const i = argv.indexOf(name); return i >= 0 ? Number(argv[i + 1]) : value }
const rounds = option('--rounds', 40), firstSeed = option('--seed', 1)
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : { channel })
let failures = 0
try {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  page.on('pageerror', error => { console.log('page error', error.message); failures++ })
  page.on('console', message => { if (message.type() === 'error') console.log('console', message.text().slice(0, 300)) })
  await page.goto(vite.resolvedUrls.local[0])
  await page.evaluate(async source => {
    const { PagedView } = await import(source)
    const { createDemoViewport } = await import('/demoViewport.ts')
    const host = document.getElementById('pages')
    const section = { firstBlockIndex: 0, textWidthTwips: 9000, columnLeftTwips: 1440, topMarginTwips: 1440, bottomMarginTwips: 1440, pageWidthTwips: 11906,
      pageHeightTwips: 8000, columnCount: 1, columnSpacingTwips: 720, hasColumnSeparator: false, start: 'NextPage', isRightToLeft: false, hasTitlePage: false,
      isColumnBalanceOff: false, headerDistanceTwips: 700, footerDistanceTwips: 700, pageNumberStart: -1 }
    // `note`: a footnote of that many lines
    const note = (block, i) => ({ kind: 'footnote', number: i + 1, html: `<p style="margin:0;font:16px/20px Arial">${Array.from({ length: block.note }, (_, n) => `line ${n}`).join('<br>')}</p>` })
    const html = (block, i) => `<p style="margin:0 0 8px;font:16px/20px Arial;orphans:2;widows:2"${block.breaks ? ' data-page-break-before' : ''}>${block.name ?? ''}${'lorem ipsum '.repeat(block.words)}${block.note ? `<sup class="note-reference" data-note-kind="footnote">${i + 1}</sup>` : ''}</p>`
    window.openText = async (blocks, pagesPerPass) => {
      let viewport
      const text = { blocks: blocks.slice() }, trips = []
      const weigh = () => Int32Array.from(text.blocks, block => block.words * 12)
      const documentSource = { knownBlockCount: () => text.blocks.length, isIndexComplete: () => true, scan: async () => text.blocks.length, stylesheet: '',
        isRightToLeft: false, sections: [section], anchors: [], weights: weigh(),
        renderBlocks: async (first, count) => {
          const trip = { first, count, asked: performance.now(), answered: Infinity }
          trips.push(trip)
          await new Promise(resolve => setTimeout(resolve, 5))
          trip.answered = performance.now()
          return text.blocks.slice(first, first + count).map((block, i) => ({ index: first + i, html: html(block, first + i), ...(block.note ? { notes: [note(block, first + i)] } : {}) }))
        } }
      const view = new PagedView(host, documentSource, { viewport: viewport = createDemoViewport(host, () => view), pagesPerPass })
      await view.ready
      return { view, text, trips, dispose: () => { view.dispose(); viewport.dispose() },
        // blocks from `first` on replaced by as many others, told as an edit is (blocksChanged), and laid out
        change(first, count, blocks) {
          text.blocks.splice(first, count, ...blocks)
          documentSource.weights = weigh()
          return view.blocksChanged(first, first + count - 1, first + count - 1)
        },
        // blocks [first, first + removed) replaced by `added`; the edit that takes it back is returned
        edit(first, removed, added, inPlace = false) {
          const old = text.blocks.splice(first, removed, ...added)
          documentSource.weights = weigh()
          void (inPlace ? view.blocksChangedInPlace([first, first + removed - 1]) : view.blocksChanged(first, first + removed - 1, first + added.length - 1))
          view.lastRealEditAt = -Infinity                    // no quiet time in the check
          return () => this.edit(first, added.length, old, inPlace)
        } }
    }
    window.settled = async (view, limit = 40) => {
      for (let quiet = 0, k = 0; quiet < 3; k++) {
        if (k > limit * 100) throw new Error('not settled: ' + JSON.stringify(view.state()))
        await new Promise(resolve => setTimeout(resolve, 10))
        quiet = view.pageInfo().isExact && view.editsPending === 0 ? quiet + 1 : 0
      }
      return view.layout.regions.flatMap(region => Array.from({ length: region.run.pages.length }, (_, i) => `${region.run.pages.blockAt(i)}:${region.run.pages.offsetAt(i)}` + (region.run.pages.carryAt(i) ?? []).map(one => ` note ${one.block} from ${Math.round(one.shown)}`).join('')))
    }
    // the settled pages against a fresh layout of the same text: null when equal
    window.compare = async (doc, limit) => {
      const now = await settled(doc.view, limit), blocks = doc.text.blocks
      doc.dispose()
      const fresh = await openText(blocks), wanted = await settled(fresh.view, limit)
      fresh.dispose()
      const at = now.findIndex((start, i) => start !== wanted[i])
      return at < 0 && now.length === wanted.length ? null : { pages: [now.length, wanted.length], page: at + 1, now: now.slice(Math.max(0, at - 1), at + 3), fresh: wanted.slice(Math.max(0, at - 1), at + 3) }
    }
  }, `/@fs/${path.join(here, '../src/index.ts').replaceAll('\\', '/')}`)

  const report = (name, wrong) => { if (wrong) failures++; console.log(`${wrong ? 'FAIL' : 'PASS'}  ${name}${wrong ? ' ' + JSON.stringify(wrong) : ''}`) }

  // Every block changed in place (a Replace All over the book), the reader in the middle: the shown pages come first, the others when idle
  report('a whole-range edit read at page 100: the shown pages first', await page.evaluate(async () => {
    const doc = await openText(Array.from({ length: 3000 }, (_, i) => ({ words: 12 + i * 7 % 23, breaks: i > 0 && i % 100 === 0 })))
    await settled(doc.view)
    await doc.view.goToPage(100)
    for (let i = 0; i < 200 && doc.view.shownSpan().from === 0; i++) await new Promise(resolve => setTimeout(resolve, 10))      // the rows left behind go
    const from = doc.view.shownSpan().from, passes = [], { measurer } = doc.view, measure = measurer.measure
    measurer.measure = function (...given) { passes.push(given[2].block); return measure.apply(measurer, given) }
    await doc.change(0, 3000, doc.text.blocks.map(block => ({ ...block, words: block.words + 3 })))
    delete measurer.measure
    const wrong = await compare(doc)
    return from === 0 || passes.length === 0 || passes.some(block => block < from - 20) || wrong ? { from, passes, wrong } : null
  }))

  // The same, the changed blocks all above the shown pages: nothing is laid out before the edit is done, the pages above when idle
  report('an edit that ends above the shown pages: laid out when idle', await page.evaluate(async () => {
    const doc = await openText(Array.from({ length: 3000 }, (_, i) => ({ words: 12 + i * 7 % 23, breaks: i > 0 && i % 100 === 0 })))
    await settled(doc.view)
    await doc.view.goToPage(100)
    for (let i = 0; i < 200 && doc.view.shownSpan().from === 0; i++) await new Promise(resolve => setTimeout(resolve, 10))
    const from = doc.view.shownSpan().from, { measurer } = doc.view, measure = measurer.measure
    let passes = 0
    measurer.measure = function (...given) { passes++; return measure.apply(measurer, given) }
    await doc.change(0, 200, doc.text.blocks.slice(0, 200).map(block => ({ ...block, words: block.words + 3 })))
    const atOnce = passes
    await settled(doc.view)
    delete measurer.measure
    const wrong = await compare(doc)
    return from <= 200 || atOnce > 0 || passes === 0 || wrong ? { from, atOnce, passes, wrong } : null
  }))

  // The pages above are laid out after the shown ones and get more: the text in view stays where it is, its page number and the notes going on into it
  // are in the end those of a fresh layout, and until then the page count is not called exact
  report('the pages above get more after the shown ones are laid out: the reader stays, numbers and notes come right', await page.evaluate(async () => {
    const doc = await openText(Array.from({ length: 2000 }, (_, i) => ({ name: `#${i} `, words: 20 + i * 7 % 23, note: i % 5 === 0 ? 30 : 0 })))
    const before = (await settled(doc.view, 120)).length
    const host = document.getElementById('pages'), box = host.getBoundingClientRect()
    // the number of the block in the middle of the view, and how far its top stands from the view's
    const inView = () => {
      for (let y = box.top + box.height / 2; y > box.top; y -= 10) {
        const name = document.elementFromPoint(box.left + box.width / 2, y)?.closest('p')?.textContent.match(/^#(\d+) /)
        if (name) return Number(name[1])
      }
      return -1
    }
    const topOf = block => { const p = [...document.querySelectorAll('#pages p')].find(one => one.textContent.startsWith(`#${block} `)); return p ? Math.round(p.getBoundingClientRect().top - box.top) : null }
    // a page a note goes on on, in the middle of the document
    const starts = doc.view.layout.regions[0].run.pages
    let at = before >> 1
    while (!starts.carryAt(at)?.length) at++
    await doc.view.goToPage(at + 1)
    for (let i = 0; i < 200 && doc.view.shownSpan().from === 0; i++) await new Promise(resolve => setTimeout(resolve, 10))
    await doc.change(0, 2000, doc.text.blocks.map((block, i) => ({ ...block, words: block.words + (i < 700 ? 9 : 1) })))
    await new Promise(resolve => requestAnimationFrame(() => setTimeout(resolve)))
    const block = inView(), top = topOf(block), moved = [], wrongExact = []
    for (let quiet = 0, k = 0; quiet < 20 && k < 12000; k++) {
      await new Promise(resolve => requestAnimationFrame(() => setTimeout(resolve)))
      const now = topOf(block), { isExact } = doc.view.pageInfo()
      if (now === null || Math.abs(now - top) > 2) moved.push([k, now])
      if (isExact && (doc.view.dirty.length > 0 || doc.view.layout.regions.some(region => region.kind === 'gap'))) wrongExact.push(k)
      quiet = isExact && doc.view.editsPending === 0 ? quiet + 1 : 0
    }
    const shown = doc.view.pageInfo().page, notes = [...document.querySelectorAll('#pages .paged-page')].length
    const now = await settled(doc.view, 120), wrong = await compare(doc, 120)
    return wrong || moved.length > 0 || wrongExact.length > 0 || now.length <= before || block < 0 || parseInt(now[shown - 1]) > block || parseInt(now[shown] ?? 1e9) < block
      ? { wrong, block, top, moved: moved.slice(0, 6), count: moved.length, wrongExact: wrongExact.length, pages: [before, now.length], shown, start: now[shown - 1], notes } : null
  }))

  // From the first page on: the blocks of the shown pages in one request, and no pass of several pages past them
  for (const pagesPerPass of [1, 8]) report(`a whole-range edit read at page 1, passes of ${pagesPerPass}: one round trip, short passes past the shown pages`, await page.evaluate(async pagesPerPass => {
    const doc = await openText(Array.from({ length: 3000 }, (_, i) => ({ words: 12 + i * 7 % 23 })), pagesPerPass)
    await settled(doc.view)
    await doc.view.goToPage(1)
    const shownEnd = doc.view.shownSpan().end, passes = [], { measurer } = doc.view, measure = measurer.measure
    measurer.measure = function (...given) { const pass = measure.apply(measurer, given); passes.push({ from: given[2].block, pages: pass.starts.length }); return pass }
    doc.trips.length = 0
    await doc.change(0, 3000, doc.text.blocks.map(block => ({ ...block, words: block.words + 3 })))
    const trips = doc.trips.filter(({ first }) => first < shownEnd), late = trips.filter(({ asked }) => asked >= trips[0].answered)
    delete measurer.measure
    const long = passes.filter(({ from, pages }) => from >= shownEnd && pages > 3)
    const wrong = await compare(doc)
    return late.length > 0 || long.length > 0 || wrong ? { shownEnd, late, long, passes, wrong } : null
  }, pagesPerPass))

  // One whole-range edit after the other before the layout settles: no block stands in two gaps
  report('five whole-range edits at once: no gap over another', await page.evaluate(async () => {
    const doc = await openText(Array.from({ length: 3000 }, (_, i) => ({ words: 12 + i * 7 % 23 })))
    await settled(doc.view)
    await doc.view.goToPage(1)
    let most = 0, over = 0
    for (let i = 0; i < 5; i++) {
      await doc.change(0, 3000, doc.text.blocks.map(block => ({ ...block, words: block.words + 1 })))
      let end = 0
      const gaps = doc.view.layout.regions.flatMap(region => region.kind === 'gap' ? [region.gap] : [])
      for (const gap of gaps) { if (gap.first < end) over++; end = Math.max(end, gap.end) }
      most = Math.max(most, gaps.length)
    }
    const wrong = await compare(doc)
    return over > 0 || wrong ? { over, most, wrong } : null
  }))

  // A document without a block has one empty page, as Word shows it, also when its last block is deleted; blocks put in are laid out
  report('no blocks: one empty page', await page.evaluate(async () => {
    const pagesOf = doc => ({ total: doc.view.pageInfo().total, isExact: doc.view.pageInfo().isExact, drawn: document.querySelectorAll('#pages .paged-page').length })
    const doc = await openText([])
    for (let i = 0; i < 100 && pagesOf(doc).drawn === 0; i++) await new Promise(resolve => setTimeout(resolve, 10))
    const empty = pagesOf(doc)
    doc.edit(0, 0, Array.from({ length: 200 }, () => ({ words: 40 })))
    await settled(doc.view)
    const filled = pagesOf(doc)
    doc.edit(0, 200, [])
    await settled(doc.view)
    for (let i = 0; i < 100 && pagesOf(doc).drawn !== 1; i++) await new Promise(resolve => setTimeout(resolve, 10))
    const emptied = pagesOf(doc)
    const back = doc.edit(0, 0, [{ words: 40 }, { words: 900 }])
    const wrong = await compare(doc)
    const isOne = pages => pages.total === 1 && pages.isExact && pages.drawn === 1
    return isOne(empty) && isOne(emptied) && filled.total > 5 && !wrong ? null : { empty, filled, emptied, wrong }
  }))

  // Footnotes that go on from page to page to the document's end: a note among the first 300 blocks gets longer, and no page after it carries what
  // it carried before. The passes go on past the changed blocks to the end, and stop there (a page may be laid out again where a step begins)
  report('a note carried on that never is as before: laid out to the end, once', await page.evaluate(async () => {
    const doc = await openText(Array.from({ length: 900 }, (_, i) => ({ words: 40, note: i % 2 === 0 && i < 860 ? 10 : 0 })))
    const before = new Set((await settled(doc.view, 120)).filter(start => start.includes('note')))
    const measured = [], { measurer } = doc.view, measure = measurer.measure
    measurer.measure = function (...given) { measured.push(given[2].block); return measure.apply(measurer, given) }
    doc.edit(0, 300, doc.text.blocks.slice(0, 300).map((block, i) => i === 100 ? { ...block, note: 13 } : { ...block }), true)
    const after = await settled(doc.view, 120)
    delete measurer.measure
    const carried = after.filter(start => start.includes('note') && parseInt(start) > 300), same = carried.filter(start => before.has(start)).length
    const wrong = await compare(doc, 120)
    return wrong || carried.length < 20 || same > 0 || measured.length > after.length * 5 ? { wrong, pages: after.length, carried: carried.length, same, passes: measured.length } : null
  }))

  // Blocks deleted near the start while the layout goes on further down, where a note goes on to the next page: that note is another block by its
  // number now (PagedLayout.planBlocksChanged: the run's `next` and its carry are renumbered together)
  report('blocks deleted while the page laid out next carries a note on: as a fresh layout', await page.evaluate(async () => {
    const doc = await openText(Array.from({ length: 1500 }, (_, i) => ({ words: 30 + i * 7 % 23, note: i % 5 === 0 ? 30 : 0 })))
    let next = null
    await new Promise(resolve => {
      const { layout } = doc.view, plan = layout.planExtend
      layout.planExtend = async function (run) {
        const change = await plan.call(layout, run)
        return change && (() => {
          const changed = change()
          if (!next && run.next?.block > 200 && run.next.carry?.length > 0) { next = structuredClone(run.next); delete layout.planExtend; queueMicrotask(resolve) }
          return changed
        })
      }
      setTimeout(resolve, 60000)
    })
    doc.edit(100, 27, [{ words: 5 }])
    const wrong = await compare(doc, 120)
    return !next || wrong ? { next, wrong } : null
  }))

  // A carried note that changed itself, to the same place on its next page
  report('a note going on that changed itself: as a fresh layout', await page.evaluate(async () => {
    const doc = await openText(Array.from({ length: 900 }, (_, i) => ({ words: 12 + i * 7 % 23, note: i % 50 === 20 ? 40 : 0 })))
    await settled(doc.view)
    doc.edit(0, 900, doc.text.blocks.map(block => block.note ? { ...block, note: 44 } : { ...block }), true)
    return compare(doc)
  }))

  let wrongRounds = 0
  for (let seed = firstSeed; seed < firstSeed + rounds; seed++) {
    const { wrong, log } = await page.evaluate(async seed => {
      let state = seed * 2654435761 >>> 0
      const random = n => { state = (Math.imul(state ^ state >>> 15, 0x2c1b3c6d) + 0x9e3779b9) >>> 0; return Math.floor(state / 2 ** 32 * n) }
      const block = () => ({ words: random(9) === 0 ? 0 : random(60) + (random(20) === 0 ? 700 : 0), breaks: random(60) === 0, note: hasNotes && random(12) === 0 ? 1 + random(40) : 0 }), hasNotes = seed % 2 === 0
      const doc = await openText(Array.from({ length: 900 + random(900) }, block))
      if (random(3) > 0) await settled(doc.view)
      const log = [], undo = []
      for (let step = 0; step < 8; step++) {
        const count = doc.text.blocks.length, first = random(count)
        const kind = random(6)
        log.push(`${kind}@${first}`)
        if (kind === 0) undo.push(doc.edit(0, count, doc.text.blocks.map(b => ({ ...b, words: Math.max(0, b.words + random(3) - 1) })), true))
        else if (kind === 1) { const n = Math.min(count - first, 1 + random(500)); undo.push(doc.edit(first, n, doc.text.blocks.slice(first, first + n).map(b => ({ ...b, words: b.words + 2 })), true)) }
        else if (kind === 2) undo.push(doc.edit(first, 1, [doc.text.blocks[first], ...Array.from({ length: 1 + random(4) }, block)]))
        else if (kind === 3) { const n = Math.min(count - first, 2 + random(30)); undo.push(doc.edit(first, n, [block()])) }
        else if (kind === 4) undo.push(doc.edit(first, 1, [block()]))
        else if (undo.length > 0) { const back = undo.pop()(); if (random(2) === 0) back(); else undo.push(back) }      // undone, and here and there made again
        if (random(3) === 0) void doc.view.goToPage(1 + random(200))
        // on to a random moment: at once, some time, or once the edit is laid out
        const wait = random(3)
        if (wait === 1) await new Promise(resolve => setTimeout(resolve, random(60)))
        else if (wait === 2) await doc.view.edits
      }
      return { wrong: await compare(doc), log: log.join(' ') }
    }, seed)
    if (wrong) { wrongRounds++; console.log(`seed ${seed}: ${log}\n  ${JSON.stringify(wrong)}`) }
  }
  report(`random edits, ${rounds} rounds from seed ${firstSeed}`, wrongRounds > 0 ? { rounds: wrongRounds } : null)
} finally { await browser.close(); await vite.close() }
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exit(failures === 0 ? 0 : 1)
