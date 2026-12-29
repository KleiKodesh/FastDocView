// The page rows after an edit stay while the layout is on its way to them: no row goes that the edit did not take, the regions never
// overlap and no gap stands before pages laid out; a jump to the middle right after stays there; and in the end the pages are those of a
// layout from nothing. Until then the blocks between the two are counted as estimated pages, and a jump to a page number after them waits. LibreOffice does: the pages below an edit stay in the layout, invalid, until they are formatted (sw/source/core/
// layout/layact.cxx SwLayAction::InternalAction from the first visible page, IsShortCut below the visible area, SwLayIdle the rest).
//   node playwright/rowsAfterEditCheck.mjs [--rounds <n>] [--seed <n>]
// exit code 1 on a problem; the document is made here (no file, no DevServer)
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url))
const argv = process.argv.slice(2)
const option = (name, value) => { const i = argv.indexOf(name); return i >= 0 ? Number(argv[i + 1]) : value }
const rounds = option('--rounds', 30), firstSeed = option('--seed', 1)
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const channel = process.env.PAGED_VIEW_BROWSER
const browser = await chromium.launch(channel ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : {})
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
    window.numberedAnew = first => ({ ...section, firstBlockIndex: first, pageNumberStart: 1 })
    window.otherSection = first => ({ ...section, firstBlockIndex: first, pageWidthTwips: 9000, textWidthTwips: 6120, pageHeightTwips: 11000 })
    const linesOf = (lines, text) => Array.from({ length: lines }, (_, i) => `${text} ${i}`).join('<br>')
    /** `pageOf`: the page a bookmark is on, by its name. */
    const pageField = name => `<span class="field-page-placeholder" data-field="PAGEREF" data-bookmark="${name}">#</span>`
    /** `rows`: a table of so many lines a row, `headers` header rows over them, those of `keeps` with a paragraph that keeps, those of `whole` that may not split. */
    const tableOf = ({ rows, headers = 0, keeps = [], whole = [], text }) => `<table style="border-collapse:collapse;width:100%"><tbody>${rows.map((lines, i) => `<tr${i < headers ? ' data-header-row=""' : ''}${whole.includes(i) ? ' data-cant-split=""' : ''}>`
      + `<td style="border:1px solid;padding:0;font:16px/20px Arial"><p${keeps.includes(i) ? ' data-keep-next=""' : ''} style="margin:0">${text}, row ${i}</p></td><td style="border:1px solid;padding:0;font:16px/20px Arial">${linesOf(lines, 'line')}</td></tr>`).join('')}</tbody></table>`
    const htmlOf = ({ lines, text, note, pageOf, ...table }) => table.rows ? tableOf({ ...table, text }) : `<p style="margin:0;font:16px/20px Arial;orphans:2;widows:2">${linesOf(lines, text)}${pageOf ? pageField(pageOf) : ''}${note ? '<sup class="note-reference" data-note-kind="footnote" style="font-size:10px;line-height:0">1</sup>' : ''}</p>`
    const notesOf = ({ note, text }) => note ? [{ kind: 'footnote', number: 1, label: '1', html: `<p style="margin:0;font:12px/15px Arial">${linesOf(note, `note of ${text}`)}</p>` }] : undefined
    /**
     * A document of `blocks` in a view; every change of its layout is looked at: `problems`, `fewestRows`. `sectionAt`: another paper from that
     * block on; `spread`: pages side by side; `known`: only so many blocks are in the index yet, more with each scan.
     */
    window.open = async (blocks, { sectionAt = 0, spread = 'none', known = Infinity, pagesPerPass } = {}) => {
      const doc = { blocks: blocks.slice(), problems: [], fewestRows: Infinity, replaced: 0, view: null, sectionAt, known: () => Math.min(known, doc.blocks.length) }
      const source = { knownBlockCount: doc.known, isIndexComplete: () => known >= doc.blocks.length, stylesheet: '', isRightToLeft: false,
        scan: async () => { await pause(3); known += 60; weigh(); return doc.known() },
        sections: [], weights: null, findBookmark: async name => { await pause(2); return doc.blocks.findIndex(block => block.bookmark === name) },
        renderBlocks: async (first, count) => { await pause(2); return doc.blocks.slice(first, first + count).map((block, i) => { doc.fetched?.add(first + i); return { index: first + i, html: htmlOf({ ...block, text: doc.textAt(first + i) }), notes: notesOf(block), ...tagsOf(block) } }) } }
      const tagsOf = ({ list, pointsAt }) => ({ list, levels: list === undefined ? 0 : 1, readsOtherBlocks: pointsAt !== undefined })
      /** A block's text as the document stands: `list` - an item, its number in it first; `pointsAt` - the block that holds that text. */
      doc.textAt = index => {
        const { text, list, pointsAt } = doc.blocks[index]
        const number = list === undefined ? '' : `(${doc.blocks.slice(0, index + 1).filter(one => one.list === list).length}) `
        return number + text + (pointsAt === undefined ? '' : ` at ${doc.blocks.findIndex(one => one.text === pointsAt)}`)
      }
      const weigh = () => { source.weights = Int32Array.from(doc.blocks.slice(0, doc.known()), block => block.lines * 60) }
      const setSections = () => { source.sections = doc.sectionAt > 0 && doc.sectionAt < doc.blocks.length ? [section, (doc.sectionOf ?? otherSection)(doc.sectionAt)] : [section] }
      weigh()
      setSections()
      const viewport = doc.viewport = createDemoViewport(host, () => doc.view)
      const view = doc.view = new PagedView(host, source, { viewport, spread, quietMs: 0, pagesPerPass })
      await view.ready
      doc.settled = async () => {
        for (let quiet = 0, k = 0; quiet < 3; k++) {
          if (k > 6000) throw new Error('not settled: ' + JSON.stringify(view.state()))
          await pause()
          quiet = view.pageInfo().isExact && view.editsPending === 0 ? quiet + 1 : 0
        }
      }
      if (known >= blocks.length) await doc.settled()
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
          reached = region.kind === 'gap' ? region.gap.end : region.run.next === null ? doc.known() : region.run.next.block
        })
        return changed
      }
      doc.starts = () => view.layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => `${run.pages.blockAt(i)}:${run.pages.offsetAt(i)}`) : ['gap'])
      /** Every page as laid out: where it starts, its paper, the text's height and its footnotes (with the part shown). */
      doc.pages = () => view.layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => {
        const { block, offset, carry } = run.pages.startAt(i), notes = run.pages.notesAt(i)
        return [`${block}:${offset}`, run.pages.geometryAt(i).pageHeight.toFixed(0), run.pages.bodyHeightAt(i).toFixed(0), ...(carry ?? []).map(note => `from ${note.block}.${note.ordinal} ${note.shown.toFixed(0)}`),
          ...notes.map(note => `${note.block}.${note.ordinal} ${(note.from ?? 0).toFixed(0)}-${note.to?.toFixed(0) ?? ''}`)].join(' ')
      }) : ['gap'])
      doc.inView = () => {
        const box = host.getBoundingClientRect()
        return [...host.querySelectorAll('.paged-page:not(.paged-page-loading) .paged-page-body .paged-block')].filter(one => { const { top, bottom } = one.getBoundingClientRect(); return bottom > box.top && top < box.bottom })
          .map(one => Number(one.dataset.block))
      }
      /** Blocks [first, last] become `added`; `reach`: what that does to the others; `addedSection`: a section starting among them (where, and what it is). */
      doc.edit = (first, last, added, reach = {}, addedSection = null) => {
        doc.blocks.splice(first, last - first + 1, ...added)
        known += added.length - (last - first + 1)
        const newLast = first + added.length - 1
        if (doc.sectionAt > first) doc.sectionAt = doc.sectionAt > last ? doc.sectionAt + newLast - last : Math.min(doc.sectionAt, Math.max(first + 1, newLast))
        if (addedSection) { doc.sectionAt = addedSection.at; doc.sectionOf = addedSection.of }
        setSections()
        doc.fewestRows = Infinity
        return view.blocksChanged(first, last, newLast, reach)
      }
      /** `edit`, and what it did in its first change: the pages of the first run then, the rows told as others. */
      doc.firstChange = async edit => {
        let seen = null
        const layOut = view.apply
        doc.replaced = 0
        view.apply = change => { const changed = layOut(change); seen ??= [view.layout.regions[0].run?.pages.length ?? 0, doc.replaced]; return changed }
        await edit()
        view.apply = layOut
        return seen
      }
      doc.changedInPlace = (first, last, how) => {
        for (let i = first; i <= last; i++) doc.blocks[i] = { ...doc.blocks[i], text: `${i} read` }
        doc.fewestRows = Infinity
        return how === 'one edit' ? view.blocksChanged(first, last, last, {}) : view.blocksChangedInPlace([first, last], {})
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
    const [laidOut, replaced] = await doc.firstChange(() => doc.edit(3, 3, [{ lines: 1, text: '3 te' }, { lines: 1, text: 'xt' }]))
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

  // what was pasted is on no page yet when the edit is in: it counts in every total and number, and a jump past it waits for the layout
  report('a paste of 10,000 paragraphs at the top, a jump to a page after them', await page.evaluate(async () => {
    const line = i => ({ lines: 1, text: `${i} text` }), pasted = 10000
    const doc = await open(Array.from({ length: 6000 }, (_, i) => line(i))), { view } = doc
    const before = view.totalPages()
    await doc.edit(3, 3, Array.from({ length: pasted }, (_, i) => line(i)))
    const last = doc.blocks.length - 1, middle = pasted / 2
    const numbers = () => ({ total: view.pageInfo().total, all: view.totalPages(), section: view.sectionPages(0), last: view.numberAtBlock(last).number, middle: view.numberAtBlock(middle).number })
    const right = { ...numbers(), isExact: view.pageInfo().isExact, seams: view.layout.regions.filter(region => region.kind === 'run').length - 1 }
    const wanted = right.total - 40
    await view.goToPage(wanted)
    const at = view.pageInfo().page
    await pause(300)
    const shown = doc.inView()
    await doc.settled()
    const settled = numbers(), first = Number(doc.starts()[wanted - 1].split(':')[0])
    if (right.seams < 1 || right.isExact) doc.problems.push('the pasted blocks were all laid out with the edit: nothing was tested')
    for (const key of Object.keys(settled)) if (Math.abs(right[key] - settled[key]) > settled[key] * 0.02 + 1) doc.problems.push(`${key}: ${right[key]} right after the paste, ${settled[key]} in the end`)
    if (Math.abs(at - wanted) > 1) doc.problems.push(`page ${wanted} was asked, page ${at} shown`)
    if (!shown.includes(first)) doc.problems.push(`page ${wanted} starts at block ${first}, shown were ${shown[0]}-${shown.at(-1)}`)
    doc.dispose()
    return { before, right, settled, wanted, at, problems: doc.problems }
  }))

  // a section among them that numbers its pages anew: the numbers after it, on no page yet, count from it
  report('a paste of 10,000 paragraphs, a section in it starting again at page 1', await page.evaluate(async () => {
    const line = i => ({ lines: 1, text: `${i} text` }), asked = [3000, 6000, 9000, 12000]
    const doc = await open(Array.from({ length: 6000 }, (_, i) => line(i))), { view } = doc
    await doc.edit(3, 3, Array.from({ length: 10000 }, (_, i) => line(i)), {}, { at: 5000, of: numberedAnew })
    const numbers = () => asked.map(block => view.numberAtBlock(block).number)
    const right = numbers(), exact = asked.map(block => view.numberAtBlock(block).isExact)
    await doc.settled()
    const settled = numbers()
    // (3000, before the section, may be on its page already: the edit lays pages out until they pass the shown ones, pagedLayout.ts MAX_MORE_EDIT_PASSES)
    if (exact[2]) doc.problems.push(`block ${asked[2]}, after the section, was on its page already: nothing was tested`)
    asked.forEach((block, i) => { if (Math.abs(right[i] - settled[i]) > settled[i] * 0.02 + 1) doc.problems.push(`block ${block}: page ${right[i]} right after the paste, ${settled[i]} in the end`) })
    if (!(settled[1] < settled[0])) doc.problems.push(`the section does not number its pages anew: ${settled}`)
    doc.dispose()
    return { right, exact, settled, problems: doc.problems }
  }))

  // the rows of deleted pages are told as gone, though blocks after them have their numbers now; those after the deletion are not
  report('a deletion of whole pages', await page.evaluate(async () => {
    const problems = [], seen = []
    for (const [first, last] of [[100, 400], [101, 397], [5, 1200], [0, 700]]) {
      const doc = await open(Array.from({ length: 2000 }, (_, i) => ({ lines: 1, text: `${i} text` }))), { view } = doc
      const gone = doc.starts().filter(start => { const block = Number(start.split(':')[0]); return block > first && block <= last }).length
      const [laidOut, replaced] = await doc.firstChange(() => doc.edit(first, last, [{ lines: 1, text: 'one' }]))
      seen.push({ deleted: [first, last], gone, laidOut, replaced })
      if (replaced < gone) problems.push(`blocks ${first}-${last}: ${gone} pages started in the deleted blocks, ${replaced} rows told as others`)
      if (replaced > gone + laidOut + 1) problems.push(`blocks ${first}-${last}: ${replaced} rows replaced for ${gone} pages deleted and ${laidOut} laid out`)
      await doc.settled()
      problems.push(...doc.problems)
      const pages = doc.pages().join(), { blocks } = doc
      doc.dispose()
      const fresh = await open(blocks)
      if (fresh.pages().join() !== pages) problems.push(`blocks ${first}-${last}: the pages are not those of a layout from nothing`)
      fresh.dispose()
    }
    return { seen, problems }
  }))

  // two pages side by side: the place where the pages have not met is seen in the second page of the last row in view too
  report('two pages side by side, the place not laid out yet in the last row', await page.evaluate(async () => {
    const problems = []
    let second = 0
    for (let at = 3; at < 120 && second < 2; at += 17) {
      const doc = await open(Array.from({ length: 1500 }, (_, i) => ({ lines: 1, text: `${i} text` })), { spread: 'pair-first', pagesPerPass: 3 }), { view } = doc
      await doc.edit(at, at, [{ lines: 1, text: 'one' }, { lines: 1, text: 'two' }])
      // (all in one task: the layout does not go on meanwhile)
      const seam = view.strip.seams[0]?.entry ?? -1
      if (seam > 0 && view.strip.yAt(seam) === view.strip.yAt(seam - 1)) {
        second++
        const row = view.strip.rowAt(view.strip.yAt(seam))
        // the row above it at the top: its own row is the last in view
        void doc.viewport.showRow(row - 1, 0)
        if (view.shownSeam() !== seam) problems.push(`an Enter at ${at}: page ${seam + 1}, the second of its row, is not seen as the place not laid out yet (${view.shownSeam()})`)
      }
      await doc.settled()
      problems.push(...doc.problems)
      doc.dispose()
    }
    if (second === 0) problems.push('no edit left the place in the second page of a row: nothing was tested')
    return { second, problems }
  }))

  // typing in a paragraph the first page kept starts inside, its beginning on no page yet: the page typed in stays in view
  report('typing in a page that starts inside a paragraph not laid out from its start', await page.evaluate(async () => {
    const line = i => ({ lines: 1, text: `${i} text` })
    const doc = await open([...Array.from({ length: 200 }, (_, i) => line(i)), { lines: 60, text: 'long' }, ...Array.from({ length: 400 }, (_, i) => line(i))]), { view } = doc
    await doc.edit(3, 3, Array.from({ length: 10000 }, (_, i) => line(i)))
    const long = 200 + 9999
    await view.jumpToBlock(long + 1)
    const from = view.layout.regions.findIndex((region, i) => i > 0 && region.kind === 'run')
    const pages = view.layout.regions[from]?.run.pages
    const seen = { from, first: pages && `${pages.blockAt(0)}:${pages.offsetAt(0)}` }
    // (the pages between dropped by hand, as the layout drops those it passes: it is then between two pages of the long paragraph)
    while (pages?.length > 0 && !(pages.blockAt(0) === long && pages.offsetAt(0) > 0) && pages.blockAt(0) <= long) pages.dropFirst()
    if (!pages || pages.blockAt(0) !== long) doc.problems.push('no page starts inside the paragraph: nothing was tested')
    view.layout.version++
    view.rebuildStrip()
    doc.blocks[long] = { lines: 61, text: 'long' }
    const before = view.layout.passes
    await view.blocksChanged(long, long, long, {})
    const passes = view.layout.passes - before
    const holds = view.layout.regions.some(region => region.kind === 'run' && region.run.pages.length > 0 && region.run.pages.blockAt(0) <= long && (region.run.next === null || region.run.next.block > long))
    if (!holds) doc.problems.push('the paragraph typed in is on no page')
    await doc.settled()
    const now = doc.pages().join(), { blocks } = doc
    doc.dispose()
    const fresh = await open(blocks)
    if (fresh.pages().join() !== now) doc.problems.push('the pages are not those of a layout from nothing')
    fresh.dispose()
    return { ...seen, passes, problems: doc.problems }
  }))

  // a list's items after an edit have other numbers up to where it is told, every other block is kept: it is not asked for again
  report('kept blocks after an edit', await page.evaluate(async () => {
    const problems = [], seen = [], COUNT = 600, END = 300
    // items of two lists and plain ones; list 1 stops at END (from there on another), block 0 says where "text 400" is
    const doc = await open(Array.from({ length: COUNT }, (_, i) => ({ lines: 1, text: `text ${i}`, list: i % 3 === 0 ? undefined : i % 3 === 1 ? (i < END ? 1 : 3) : 2, pointsAt: i === 0 ? 'text 400' : undefined }))), { view, viewport } = doc
    const look = async (step, changed, isReached, edit) => {
      const cached = new Set([...view.cache.heldBlocks().keys()].map(block => doc.blocks[block]))
      doc.fetched = new Set()
      await edit()
      await doc.settled()
      const wrong = [...doc.fetched].filter(block => cached.has(doc.blocks[block]) && !changed.includes(block) && !isReached(doc.blocks[block], block))
      if (cached.size < COUNT / 2) problems.push(`${step}: ${cached.size} blocks were cached, nothing was tested`)
      if (wrong.length > 0) problems.push(`${step}: ${wrong.length} blocks asked for again that nothing reached: ${wrong.slice(0, 8)}`)
      for (const [block, { html }] of view.cache.heldBlocks()) if (!html.includes(`>${doc.textAt(block)} 0`)) { problems.push(`${step}: block ${block} is kept as ${html.slice(0, 80)}, it reads ${doc.textAt(block)}`); break }
      const drawn = [...document.querySelectorAll('.paged-page:not(.paged-page-loading) .paged-page-body .paged-block')]
      const stale = drawn.find(one => !one.textContent.trim().startsWith(`${doc.textAt(Number(one.dataset.block))} 0`))
      if (drawn.length === 0 || stale) problems.push(`${step}: block ${stale?.dataset.block} is drawn as ${stale?.textContent}, it reads ${stale && doc.textAt(Number(stale.dataset.block))}`)
      seen.push(`${step}: ${doc.fetched.size} asked for`)
    }
    const renumbered = (first, end) => ({ renumbered: [{ list: 1, levels: 1, first, end }] })
    const isItem = (first, end) => ({ list, pointsAt }, block) => pointsAt !== undefined || (list === 1 && block >= first && block < end)
    await look('an Enter in an item', [4, 5], isItem(6, END + 1), () => doc.edit(4, 4, [{ lines: 1, text: 'text', list: 1 }, { lines: 1, text: '4', list: 1 }], renumbered(6, END + 1)))
    await look('its undo', [4], isItem(5, END), () => doc.edit(4, 5, [{ lines: 1, text: 'text 4', list: 1 }], renumbered(5, END)))
    await look('an item made plain', [7], isItem(8, END), () => { doc.blocks[7] = { lines: 1, text: 'text 7' }; return view.blocksChanged(7, 7, 7, renumbered(8, END)) })
    await look('two items made plain in place', [10, 13], isItem(11, END), () => { for (const at of [10, 13]) doc.blocks[at] = { lines: 1, text: `text ${at}` }; return view.blocksChangedInPlace([10, 10, 13, 13], renumbered(11, END)) })
    await look('an item made plain, what it reaches told after it', [16], isItem(17, END), async () => { doc.blocks[16] = { lines: 1, text: 'text 16' }; await view.blocksChanged(16, 16, 16, {}); await view.blocksChangedInPlace([], renumbered(17, END)) })
    await look('an edit that has the blocks beside it draw otherwise', [20, 21, 22, 23], ({ pointsAt }) => pointsAt !== undefined, () => { for (const at of [20, 22]) doc.blocks[at] = { ...doc.blocks[at], text: `other ${at}` }; return doc.edit(21, 21, [{ lines: 1, text: 'ot' }, { lines: 1, text: 'her' }], { beside: [20, 20, 23, 23] }) })
    await view.jumpToBlock(200)
    await look('an Enter before the pages shown', [20, 21], ({ pointsAt }) => pointsAt !== undefined, () => doc.edit(20, 20, [{ lines: 1, text: 'te', list: 2 }, { lines: 1, text: 'xt' }]))
    problems.push(...doc.problems)
    doc.dispose()
    return { seen, problems }
  }))

  // a page reference drawn before the edit gives the page its bookmark is on after it
  report('a page reference after an edit before its bookmark', await page.evaluate(async () => {
    const doc = await open(Array.from({ length: 600 }, (_, i) => ({ lines: 1, text: `text ${i}`, pageOf: i === 0 ? 'there' : undefined, bookmark: i === 400 ? 'there' : undefined }))), { view } = doc
    const seen = []
    const look = async (step, edit) => {
      await edit()
      await doc.settled()
      await pause(100)
      const shown = document.querySelector('.paged-page [data-bookmark="there"]')?.textContent, right = String(view.numberAtBlock(doc.blocks.findIndex(block => block.bookmark === 'there')).number)
      if (shown !== right) doc.problems.push(`${step}: page ${shown} is shown, the bookmark is on page ${right}`)
      if (seen.includes(right)) doc.problems.push(`${step}: the bookmark stayed on its page, nothing was tested`)
      seen.push(right)
    }
    await look('opened', async () => {})
    await look('a paste', () => doc.edit(20, 20, Array.from({ length: 200 }, (_, i) => ({ lines: 1, text: `pasted ${i}` }))))
    await look('a deletion', () => doc.edit(100, 380, [{ lines: 1, text: 'one' }]))
    doc.dispose()
    return { seen, problems: doc.problems }
  }))

  // an edit inside a table of many pages with header rows, one above it and one behind it: the pages are those of a layout from nothing, and so many are laid out as what changed reaches, however long the
  // table is
  for (const size of [400, 2000]) report(`edits in, above and behind a table of ${size} rows under header rows`, await page.evaluate(async size => {
    const laidOut = [], problems = [], table = { lines: size, text: 'long', headers: 2, rows: Array.from({ length: size }, (_, i) => 1 + i % 4) }
    const blocks = [...Array.from({ length: 30 }, (_, i) => ({ lines: 1 + i % 3, text: `${i} before` })), table, ...Array.from({ length: 300 }, (_, i) => ({ lines: 1 + i % 3, text: `${i} after` }))]
    const at = Math.floor(size / 2), changed = (index, lines) => ({ ...table, rows: table.rows.map((one, i) => i === index ? lines : one) })
    for (const [name, first, last, added] of [
      ['a line more in the middle row', 30, 30, [changed(at, table.rows[at] + 1)]],
      ['the same height, other words', 30, 30, [{ ...table, text: 'lonG' }]],
      ['a header row a line higher', 30, 30, [changed(1, table.rows[1] + 1)]],
      ['a row taken out', 30, 30, [{ ...table, rows: table.rows.filter((_, i) => i !== at) }]],
      ['a line more above', 20, 20, [{ lines: 4, text: '20 before' }]],
      ['a paragraph less above', 20, 21, [{ lines: 1, text: 'one of two' }]],
      ['a line more behind', 31, 31, [{ lines: 2, text: '0 after' }]],
    ]) {
      const doc = await open(blocks), [, replaced] = await doc.firstChange(() => doc.edit(first, last, added))
      laidOut.push(`${name} ${replaced}`)
      await doc.settled()
      const starts = doc.pages(), { blocks: now } = doc
      problems.push(...doc.problems.slice(0, 2).map(problem => `${name}: ${problem}`))
      doc.dispose()
      const fresh = await open(now), wanted = fresh.pages(), off = wanted.findIndex((start, i) => start !== starts[i])
      fresh.dispose()
      if (off >= 0 || wanted.length !== starts.length) problems.push(`${name}: page ${off + 1} is ${starts[off]}, from nothing ${wanted[off]} (${starts.length} and ${wanted.length} pages)`)
    }
    return { laidOut, problems }
  }, size))

  // random edits, one on the other before the layout has met the old pages, the reader anywhere
  report(`random edits, ${rounds} rounds from seed ${firstSeed}`, await page.evaluate(async ({ rounds, firstSeed }) => {
    const problems = []
    let edits = 0, seams = 0
    for (let seed = firstSeed; seed < firstSeed + rounds; seed++) {
      let state = seed * 2654435761 >>> 0
      const random = n => { state = (Math.imul(state, 1664525) + 1013904223) >>> 0; return Math.floor(state / 4294967296 * n) }
      // some documents of even lines (nothing meets), some of long and short paragraphs (pages start inside them)
      // - and of each: plain, two pages side by side, two papers, footnotes (some longer than a page), an index still growing, tables (some of many pages) with header rows, rows that keep and rows that may not split
      const kindOf = ['plain', 'spread', 'sections', 'notes', 'growing', 'tables', 'tables'][seed % 7]
      const longest = [1, 3, 30][seed % 3]
      const table = i => {
        const count = 2 + random(random(3) === 0 ? 200 : 20), some = share => Array.from({ length: count }, (_, k) => k).filter(() => random(100) < share)
        return { lines: count, text: `${i} table`, headers: Math.min(random(3), count - 1), rows: Array.from({ length: count }, () => 1 + random(longest)), keeps: some([0, 10, 100][random(3)]), whole: some([0, 30, 100][random(3)]) }
      }
      const block = i => kindOf === 'tables' && random(25) === 0 ? table(i) : ({ lines: 1 + random(longest), text: `${i} text`, note: kindOf === 'notes' && random(12) === 0 ? 1 + random(random(4) === 0 ? 40 : 4) : 0 })
      const made = Array.from({ length: 300 + random(500) }, (_, i) => block(i))
      const doc = await open(made, { sectionAt: kindOf === 'sections' ? 1 + random(made.length - 1) : 0, spread: kindOf === 'spread' ? ['pair-first', 'single-first'][random(2)] : 'none',
        known: kindOf === 'growing' ? 60 + random(made.length) : Infinity }), { view } = doc
      const log = [kindOf]
      for (let k = 0; k < 8; k++) {
        const count = doc.known(), first = random(count), kind = random(5)
        if (random(3) === 0) void view.goToPage(1 + random(view.totalPages()))
        let done
        if (kind === 0) { const last = Math.min(count - 1, first + random(count)); log.push(`in place ${first}-${last}`); done = doc.changedInPlace(first, last, random(2) ? 'one edit' : '') }
        else if (kind === 1) { const last = Math.min(count - 2, first + random(4)); if (last < first) continue; log.push(`delete ${first}-${last}`); done = doc.edit(Math.max(0, first - 1), last, [block(first)]) }
        else if (kind === 2) { const added = Array.from({ length: 2 + random(60) }, (_, i) => block(first + i)); log.push(`paste ${added.length} at ${first}`); done = doc.edit(first, first, added) }
        else if (kindOf === 'tables' && kind === 3 && doc.blocks.slice(first, count).some(one => one.rows)) {
          // inside a table: other lines in a row, a row more or a row less
          const place = doc.blocks.findIndex((one, i) => i >= first && one.rows), old = doc.blocks[place], row = random(old.rows.length), rows = old.rows.slice(), how = rows.length < 5 ? 0 : random(3)
          if (how === 0) rows[row] = 1 + random(longest)
          else if (how === 1) rows.splice(row, 0, 1 + random(longest))
          else rows.splice(row, 1)
          log.push(`row ${row} of ${rows.length} in table ${place}`)
          done = doc.edit(place, place, [{ ...old, lines: rows.length, rows }])
        } else { log.push(`Enter at ${first}`); done = doc.edit(first, first, [block(first), block(first + 1)]) }
        edits++
        if (random(2)) await done
        if (random(3) === 0) await pause(random(40))
        if (view.layout.regions.length > 1) seams++
        if (random(3) === 0) await doc.settled()
      }
      await doc.settled()
      const starts = doc.pages(), { blocks, sectionAt } = doc
      problems.push(...doc.problems.slice(0, 2).map(problem => `seed ${seed}: ${problem}; ${log.join(', ')}`))
      doc.dispose()
      const fresh = await open(blocks, { sectionAt }), wanted = fresh.pages()
      fresh.dispose()
      const at = wanted.findIndex((start, i) => start !== starts[i])
      if (at >= 0 || wanted.length !== starts.length) problems.push(`seed ${seed}: page ${at + 1} is ${starts[at]}, from nothing ${wanted[at]} (${starts.length} and ${wanted.length} pages); ${log.join(', ')}`)
    }
    return { edits, seams, problems }
  }, { rounds, firstSeed }))
} finally { await browser.close(); await vite.close() }
process.exit(failures === 0 ? 0 : 1)
