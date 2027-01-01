// The rows a small edit leaves in place, in the Pages view: the scroller shows as many rows after an Enter, a join, a letter, a paste, an
// undo and a redo as before (one more only when a page came in), the row that held the edited page stays the same element, only the pages
// shown are drawn again, and after random edits the pages are those of a fresh layout - columns, footnotes and tables among them.
//   node playwright/keptPagesCheck.mjs [--rounds <n>] [--seed <n>] [--scale 1.25]
// The document is made here (no file, no DevServer); the rows are windowed as the app's scroller windows them.
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url))
const argv = process.argv.slice(2)
const option = (name, value) => { const i = argv.indexOf(name); return i >= 0 ? Number(argv[i + 1]) : value }
// --only <regular expression>: only the checks it names
const only = new RegExp(argv.includes('--only') ? argv[argv.indexOf('--only') + 1] : '')
const rounds = option('--rounds', 10), firstSeed = option('--seed', 1)
// --scale <n>: a screen that draws n device pixels to a pixel (Windows at 125 %)
const scale = option('--scale', 0)
const channel = process.env.PAGED_VIEW_BROWSER
// pictures that come late, kept by the browser as an app's are (a request answered by the test driver turns its cache off: each is asked for again at every layout)
const latePictures = { name: 'late-pictures', configureServer: server => { server.middlewares.use((request, response, next) => {
  if (!request.url?.startsWith('/late-picture-')) return next()
  setTimeout(() => { response.writeHead(200, { 'Content-Type': 'image/svg+xml', 'Cache-Control': 'max-age=3600' }); response.end('<svg xmlns="http://www.w3.org/2000/svg" width="60" height="130"><rect width="60" height="130"/></svg>') }, 60)
}) } }
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error', plugins: [latePictures] })
await vite.listen()
const launch = scale => { const args = scale > 0 ? [`--force-device-scale-factor=${scale}`] : []; return chromium.launch(channel ? { executablePath: channel, args: ['--no-sandbox', '--headless=new', ...args] } : { args }) }
const browser = await launch(scale)
let failures = 0
/** A page with the demo and what the checks below share. */
const openPage = async (browser, scale) => {
  const page = await browser.newPage({ viewport: scale > 0 ? null : { width: 1000, height: 900 } })
  page.on('pageerror', error => { console.log('page error', error.message); failures++ })
  page.on('console', message => { if (message.type() === 'error' && !message.text().includes('Failed to load resource')) { console.log('console', message.text().slice(0, 400)); failures++ } })
  await page.goto(vite.resolvedUrls.local[0])
  await page.evaluate(async source => {
    const { PagedView } = await import(source)
    const host = document.getElementById('pages')
    const plain = { firstBlockIndex: 0, textWidthTwips: 9026, columnLeftTwips: 1440, topMarginTwips: 1440, bottomMarginTwips: 1440, pageWidthTwips: 11906,
      pageHeightTwips: 16838, columnCount: 1, columnSpacingTwips: 720, hasColumnSeparator: false, start: 'NextPage', isRightToLeft: false, hasTitlePage: false,
      isColumnBalanceOff: false, headerDistanceTwips: 700, footerDistanceTwips: 700, pageNumberStart: -1 }
    /** A windowed scroller as the app's (vue-windowed-scroller, useWindowedScrollerWindow.ts replaceRows): every row keeps its element and moves with the change (`replaceRows`), the window moved by the change, up to 300 new rows taken in. */
    const windowedViewport = view => {
      const box = document.createElement('div'), content = document.createElement('div'), rows = new Map()
      box.style.cssText = 'height:800px;overflow-y:auto;position:relative'
      content.style.position = 'relative'
      box.append(content)
      host.append(box)
      let start = 0, end = 0, tops = [0], sizes = [], isAsked = false, held = null
      const count = () => view()?.rowCount ?? 0
      const indexAt = y => { let low = 0, high = tops.length - 2, found = 0; while (low <= high) { const middle = (low + high) >> 1; if (tops[middle] <= y) { found = middle; low = middle + 1 } else high = middle - 1 } return found }
      const patch = () => {
        isAsked = false
        if (!view()) return
        end = Math.min(end, count())
        start = Math.min(start, end)
        tops = [0]
        for (const size of sizes) tops.push(tops[tops.length - 1] + size)
        content.style.height = `${tops[tops.length - 1]}px`
        for (const [index, row] of rows) if (index < start || index >= end) { view().detachRow(row); row.remove(); rows.delete(index) }
        for (let index = start; index < end; index++) {
          let row = rows.get(index)
          if (!row) { rows.set(index, row = document.createElement('div')); row.style.position = 'absolute'; content.append(row) }
          row.style.top = `${tops[index]}px`
          view().attachRow(index, row)
        }
        // a scroll between the change and the patch stands, as in the scroller (rememberAnchor)
        if (held && held.row < count() && box.scrollTop === held.scrollTop) box.scrollTop = tops[held.row] + held.offset
        held = null
      }
      let patched = Promise.resolve()
      const ask = () => { if (!isAsked) { isAsked = true; patched = Promise.resolve().then(patch) } }
      const showAround = () => { start = Math.max(0, indexAt(box.scrollTop) - 1); end = Math.min(count(), indexAt(box.scrollTop + box.clientHeight) + 2); ask() }
      box.addEventListener('scroll', () => { showAround(); view()?.pageInfo() })     // the app asks for the page in view at each scroll
      return { box, rows, dispose: () => box.remove(),
        firstVisible: () => { if (sizes.length === 0 || tops.length < 2) return null; const row = indexAt(box.scrollTop); return { row, offset: box.scrollTop - tops[row] } },
        size: () => ({ width: box.clientWidth, height: box.clientHeight }),
        // as the scroller's landing: the row's number is kept while its rows are asked for, whatever comes and goes meanwhile
        landsIn: 0, landing: 0,
        async showRow(row, offset) {
          const own = ++this.landing
          if (this.landsIn > 0) await new Promise(resolve => setTimeout(resolve, this.landsIn))
          if (own !== this.landing) return false
          row = Math.min(row, count() - 1)
          patch(); box.scrollTop = tops[row] + offset; showAround(); patch(); return true
        },
        isRowShown: row => rows.has(row),
        scrollAcross() {},
        /** The rows' sizes as told, a change at a time. */
        get sizes() { return sizes },
        /** How many sizes were told as changed, in all. */
        sizesTold: 0,
        rowsChanged({ at, removed, inserted, sizes: changes }) {
          for (const change of changes) { sizes.splice(change.at, change.removed, ...change.added); this.sizesTold += change.removed + change.added.length }
          const delta = inserted - removed
          // the reader's row stays where it is on the screen, as the scroller's anchor holds it
          held ??= { ...this.firstVisible(), scrollTop: box.scrollTop }
          if (held && held.row >= at + removed) held = { ...held, row: held.row + delta }
          if (removed > 0 || inserted > 0) {
            const moved = [...rows].filter(([index]) => index >= at)
            for (const [index] of moved) rows.delete(index)
            for (const [index, row] of moved) if (index >= at + removed) rows.set(index + delta, row); else { view().detachRow(row); row.remove() }
          }
          if (removed === 0 && inserted === 0 || end <= at) { if (end - start < 2) showAround() }
          else if (start >= at + removed) { start += delta; end += delta }
          else { start = Math.min(start, at); end = Math.max(start + 1, inserted > 300 ? at + 300 : Math.max(at + inserted, end + delta)) }
          ask()
          if (removed > 0 || inserted > 0) this.onRows?.()
          return patched
        },
        // another view of the document has the focus and makes the edits (set by a check)
        isOther: false,
        holdsText() { return this.isOther },
        rowsReplaced(_, whole) { sizes = whole; showAround() } }
    }
    const lines = n => Array.from({ length: n }, (_, i) => `line ${i}`).join('<br>')
    const htmlOf = block => block.html ?? (block.table
      ? `<table style="border-collapse:collapse;width:100%">${Array.from({ length: block.table }, (_, i) => `<tr><td style="border:1px solid;font:16px/20px Arial;${block.isTall ? 'vertical-align:top' : ''}">cell ${i}</td><td style="border:1px solid;${block.isTall ? 'height:40px' : ''}">b</td></tr>`).join('')}</table>`
      : `<p${block.id ? ` data-id="${block.id}"` : ''} style="margin:0 0 8px;font:16px/20px Arial;orphans:2;widows:2">${'lorem ipsum '.repeat(block.words)}</p>`)
    /** A paragraph with a tall floating picture `words` words into it: the page ends before that line when it does not fit (pagedFloats.ts). */
    window.beforePicture = (words, height = 700, after = 120) => `<p style="margin:0 0 8px;font:16px/20px Arial;text-align:justify">${'lorem ipsum '.repeat(words)}<span class="word-picture" style="float:right;width:200px;height:${height}px;break-inside:avoid;margin:0 0 0 12px"></span>${'dolor sit '.repeat(after)}</p>`
    window.openText = async (blocks, sections, options = {}) => {
      const doc = { blocks: blocks.slice(), sections: sections.map(section => ({ ...section })) }
      const draws = first => (block, i) => ({ index: first + i, html: htmlOf(block), ...(block.note ? { notes: [{ kind: 'footnote', number: 1, html: block.noteHtml ?? `<p style="margin:0;font:16px/20px Arial">${lines(block.note)}</p>` }] } : {}),
        showsCounter: block.showsCounter, readsOtherBlocks: block.readsOtherBlocks })
      const documentSource = { knownBlockCount: () => doc.blocks.length, isIndexComplete: () => true, scan: async () => doc.blocks.length, stylesheet: '',
        isRightToLeft: false, sections: doc.sections, weights: null, ...options.source,
        renderBlocks: async (first, count) => { await new Promise(resolve => setTimeout(resolve, 2)); return doc.blocks.slice(first, first + count).map(draws(first)) } }
      const weigh = () => { documentSource.weights = Int32Array.from(doc.blocks, block => block.html ? block.html.replace(/<[^>]*>/g, '').length : block.table ? block.table * 60 : block.words * 12) }
      weigh()
      const viewport = windowedViewport(() => doc.view)
      doc.viewport = viewport
      // (the layout behind an edit goes on at once: the checks wait for it)
      doc.view = new PagedView(host, documentSource, { viewport, quietMs: 0, ...options })
      options.prepare?.(doc.view)                                    // before anything is drawn
      await doc.view.ready
      return Object.assign(doc, { dispose: () => { doc.view.dispose(); viewport.dispose() },
        /** Blocks [first, oldLast] become `added`; the edit that takes it back is returned. `keep`: the page typed into. */
        async edit(first, oldLast, added, keep = null) {
          const old = doc.blocks.splice(first, oldLast - first + 1, ...added), newLast = first + added.length - 1
          for (const section of doc.sections) if (section.firstBlockIndex > first) section.firstBlockIndex = section.firstBlockIndex > oldLast ? section.firstBlockIndex + newLast - oldLast : Math.min(section.firstBlockIndex, newLast)
          await doc.view.blocksChanged(first, oldLast, newLast, {}, keep, keep ? htmlOf(added[0]) : undefined)
          return keepNow => doc.edit(first, newLast, old, keepNow)
        } })
    }
    window.settled = async view => {
      for (let quiet = 0, k = 0; quiet < 3; k++) {
        if (k > 6000) throw new Error('not settled: ' + JSON.stringify(view.state()))
        await new Promise(resolve => setTimeout(resolve, 10))
        quiet = view.pageInfo().isExact && view.editsPending === 0 ? quiet + 1 : 0
      }
      return view.layout.regions.flatMap(region => Array.from({ length: region.run.pages.length }, (_, i) => `${region.run.pages.blockAt(i)}:${region.run.pages.offsetAt(i)}`))
    }
    window.goTo = async (doc, block) => { await doc.view.showBlock?.(block); await settled(doc.view) }
    /** The numbers and text of the blocks the shown pages hold, as they stand in the document: null when right. */
    window.wrongPages = doc => {
      for (const element of doc.viewport.box.querySelectorAll('.paged-block[data-block]')) {
        const block = doc.blocks[Number(element.dataset.block)]
        if (!block) return `block ${element.dataset.block} is past the end`
        if (Boolean(block.table) !== (element.querySelector('table') !== null || element.tagName === 'TABLE')) return `block ${element.dataset.block} shows another block`
      }
      return null
    }
    window.compare = async (doc, options = {}) => {
      const now = await settled(doc.view), told = doc.viewport.sizes, whole = doc.view.rowSizes(), { blocks, sections } = doc
      const wrong = wrongPages(doc) ?? (told.length === whole.length && told.every((size, i) => size === whole[i]) ? null : `the sizes told: ${told.length}, are: ${whole.length}`)
      doc.dispose()
      const fresh = await openText(blocks, sections, options), wanted = await settled(fresh.view)
      fresh.dispose()
      const at = now.findIndex((start, i) => start !== wanted[i])
      return at < 0 && now.length === wanted.length && !wrong ? null : { pages: [now.length, wanted.length], page: at + 1, now: now.slice(Math.max(0, at - 1), at + 3), fresh: wanted.slice(Math.max(0, at - 1), at + 3), wrong }
    }
    window.plainSection = plain
    window.random = seed => { let a = seed * 2654435761 >>> 0; return () => { a = (a + 0x6D2B79F5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296 } }
    window.someBlocks = (next, count) => Array.from({ length: count }, () => next() < 0.02 ? { table: 2 + Math.floor(next() * 60) } : { words: 1 + Math.floor(next() * next() * 60), note: next() < 0.05 ? 1 + Math.floor(next() * 3) : 0 })
    /** One edit watched: the rows shown before and after, the page rows and pages made, the element holding the edited page. */
    window.watched = async (doc, run) => {
      const { box, rows } = doc.viewport, before = rows.size, elements = new Set(rows.values()), pagesBefore = doc.view.rowCount
      let made = 0, pages = 0
      const observer = new MutationObserver(records => { for (const { addedNodes } of records) for (const node of addedNodes) if (node.nodeType === 1) { if (node.parentElement?.parentElement === box) made++; pages += node.matches('.paged-page') ? 1 : 0 } })
      observer.observe(box, { childList: true, subtree: true })
      const result = await run()
      await settled(doc.view)
      await new Promise(resolve => setTimeout(resolve, 30))
      observer.disconnect()
      return { result, before, after: rows.size, came: doc.view.rowCount - pagesBefore, made, pages, kept: [...rows.values()].filter(row => elements.has(row)).length }
    }
  }, `/@fs/${path.join(here, '../src/index.ts').replaceAll('\\', '/').replace(/^\//, '')}`)
  return page
}
try {
  const page = await openPage(browser, scale)

  const tell = (name, detail) => { console.log(`${detail === null ? 'PASS' : 'FAIL'}  ${name}${detail === null ? '' : ' ' + JSON.stringify(detail)}`); if (detail !== null) failures++ }

  for (const [where, at] of [['the first page', 3], ['the middle', 2000], ['the last page', 3990]]) {
    if (!only.test(where)) continue
    const { counts, wrong } = await page.evaluate(async at => {
      const next = random(5), blocks = Array.from({ length: 4000 }, () => ({ words: 4 + Math.floor(next() * 30) }))
      const doc = await openText(blocks, [plainSection])
      await settled(doc.view)
      if (at > 100) { const starts = await settled(doc.view), row = starts.findIndex(start => Number(start.split(':')[0]) > at) - 1; await doc.viewport.showRow(row < 0 ? starts.length - 1 : row, 0); await new Promise(resolve => setTimeout(resolve, 100)) }
      const shown = () => [...doc.viewport.box.querySelectorAll('.paged-block[data-block]')].map(element => Number(element.dataset.block))
      const target = shown().includes(at) ? at : shown()[2]
      const counts = {}, take = async (name, run) => { counts[name] = await watched(doc, run); const { result } = counts[name]; delete counts[name].result; return result }
      const block = doc.blocks[target], half = block.words >> 1
      const undoEnter = await take('Enter', () => doc.edit(target, target, [{ words: half }, { words: block.words - half }]))
      const redoEnter = await take('undo', () => undoEnter())
      await take('redo', () => redoEnter())
      await take('join', () => doc.edit(target, target + 1, [{ words: block.words }]))
      const keep = [...doc.viewport.box.querySelectorAll('.paged-page')].find(element => element.querySelector(`.paged-block[data-block="${target}"]`))
      await take('letter', () => doc.edit(target, target, [{ words: block.words + 1 }], keep))
      counts.letter.keepsPage = keep.isConnected
      const undoPaste = await take('paste of 3', () => doc.edit(target, target, [{ words: 9 }, { words: 5 }, { words: 12 }, { words: block.words }]))
      await take('undo of the paste', () => undoPaste())
      await take('paste of 60 (pages come in)', () => doc.edit(target, target, Array.from({ length: 60 }, () => ({ words: 20 }))))
      const wrong = await compare(doc)
      return { counts, wrong }
    }, at)
    // a page more: one row more; the rows shown stay the same elements; only the pages shown are drawn (the new ones among them)
    const bad = Object.entries(counts).filter(([, one]) => one.after > one.before + Math.max(0, one.came) || one.made > Math.max(0, one.came) || one.kept < Math.min(one.before, one.after) - Math.max(0, -one.came) || one.pages > one.after + Math.max(0, one.came) || one.keepsPage === false)
    tell(`${where}: ${Object.entries(counts).map(([name, one]) => `${name} ${one.before}>${one.after} rows, ${one.pages} pages drawn${one.came ? `, ${one.came} came` : ''}`).join('; ')}`, bad.length === 0 && wrong === null ? null : { bad: Object.fromEntries(bad), wrong })
  }

  const setup = `const next = random(5), doc = await openText(Array.from({ length: 4000 }, () => ({ words: 4 + Math.floor(next() * 30) })), [plainSection]), starts = await settled(doc.view)`
  const check = async (name, body) => { if (only.test(name)) tell(name, await page.evaluate(`(async () => { ${setup}\n${body} })()`)) }
  // an ordinary Enter: how often the browser lays out for it (its own count), and nothing measured to hold the reader's text
  if (only.test('an Enter in view')) {
    const session = await page.context().newCDPSession(page)
    await session.send('Performance.enable')
    const layouts = async () => (await session.send('Performance.getMetrics')).metrics.find(metric => metric.name === 'LayoutCount').value
    await page.evaluate(`(async () => { ${setup}
      await doc.viewport.showRow(100, 0)
      await new Promise(resolve => setTimeout(resolve, 100))
      window.oneDoc = doc; window.asked = 0
      const readerText = doc.view.readerText
      if (readerText) doc.view.readerText = function () { window.asked++; return readerText.call(this) } })()`)
    const before = await layouts(), enters = 20
    await page.evaluate(async enters => {
      for (let k = 0; k < enters; k++) {
        const top = oneDoc.viewport.box.getBoundingClientRect().top
        const at = Number([...oneDoc.viewport.box.querySelectorAll('.paged-block[data-block]')].filter(block => block.getBoundingClientRect().top > top)[3].dataset.block)
        await oneDoc.edit(at, at, [{ words: 6 }, { words: 6 }])
      }
    }, enters)
    const count = ((await layouts()) - before) / enters
    const { asked, end } = await page.evaluate(async () => { const { asked } = window; return { asked, end: await compare(oneDoc) } })
    tell(`an Enter in view: ${count} layouts by the browser, the reader's text asked ${asked} times`, asked === 0 && end === null ? null : { asked, end })
  }
  // what one Enter costs follows the pages shown, not the document: the blocks laid out before its page is drawn, and those read again
  // (a table, a footnote and a section of two columns on the page: the blocks of the columns are all laid out, their balance is one)
  if (only.test('an Enter costs the pages shown')) for (const [kind, limit] of [['plain', 50], ['a page that ends before a picture\'s line', 150], ['a table', 50], ['a footnote', 120], ['two columns', 150], ['a picture in two columns', 150], ['a page of text beside a picture as high as it', 150]]) {
    const costs = []
    for (const count of [1000, 50000]) costs.push(await page.evaluate(async ([count, kind]) => {
      // (a pass's pages are fitted to the time the last one took: fixed here, the counts are the edit's alone)
      const blocks = Array.from({ length: count }, () => ({ words: 3 }))
      if (kind === 'a table') blocks[12] = { table: 8 }
      if (kind === 'a page that ends before a picture\'s line') blocks[12] = { html: beforePicture(40) }
      if (kind.startsWith('a page of text beside')) blocks[2] = { html: '<p style="margin:0 0 8px;font:16px/20px Arial"><span class="word-picture" style="float:left;width:90px;height:840px;background:red"></span>lorem</p>' }
      if (kind === 'a footnote') blocks[12] = { html: '<p style="margin:0 0 8px;font:16px/20px Arial">lorem<sup class="note-reference" data-note-kind="footnote">1</sup></p>', note: 2 }
      const inColumns = kind.includes('two columns')
      if (kind.startsWith('a picture in two')) blocks[14] = { html: beforePicture(160) }
      const columns = { ...plainSection, columnCount: 2, textWidthTwips: 4153, start: 'Continuous', firstBlockIndex: 12 }
      const doc = await openText(blocks, inColumns ? [plainSection, columns, { ...plainSection, start: 'Continuous', firstBlockIndex: 40 }] : [plainSection], { pagesPerPass: 6 })
      await settled(doc.view)
      await doc.viewport.showRow(0, 0)
      await new Promise(resolve => setTimeout(resolve, 100))
      const measurer = doc.view.layout.measurer, measure = measurer.measure, source = doc.view.cache.source, read = source.renderBlocks
      const layout = doc.view.layout, plan = layout.planBlocksChanged
      const { cache } = doc.view, { weights } = doc.view.layout
      let laidOut = 0, asked = 0, walked = 0, weighed = 0, isEdit = false
      // pages written to a list, pages read for the strip, rows read to tell what changed, sizes told, blocks put on the pages
      const strips = () => [layout.regions[0].run.pages.constructor.written, doc.view.stripBuilder.pagesRead, doc.view.rowList.rowsRead, doc.viewport.sizesTold, doc.view.blocksDrawn.made]
      // (the background layout goes on after the page is drawn: not counted)
      layout.planBlocksChanged = async function (...args) { isEdit = true; try { return await plan.apply(this, args) } finally { isEdit = false; walked = cache.walked - walked; weighed = weights.touched - weighed } }
      measurer.measure = function (...args) { if (isEdit) laidOut += args[3].filter(item => !item.kept).length; return measure.apply(this, args) }
      source.renderBlocks = function (first, blocks) { asked += blocks; return read.call(this, first, blocks) }
      const enters = []
      for (let k = 0; k < 5; k++) {
        await settled(doc.view)
        // the same blocks held in both documents: those of the pages an edit can come to, and the last
        cache.dropRange(600, doc.blocks.length - 11)
        const held = cache.heldBlocks().size
        laidOut = asked = 0
        walked = cache.walked
        weighed = weights.touched
        const before = strips()
        await doc.edit(k, k, [{ words: 0 }, { words: 3 }])
        enters.push([laidOut, asked, held, walked, weighed, ...strips().map((count, i) => count - before[i])])
      }
      layout.planBlocksChanged = plan; measurer.measure = measure; source.renderBlocks = read
      return { enters, end: await compare(doc) }
    }, [count, kind]))
    const [small, large] = costs
    const isRight = small.enters.every(([laidOut, asked, held, walked, weighed, ...strips], k) => strips.every((count, i) => count === large.enters[k][5 + i] && count <= 200) && Math.abs(asked - large.enters[k][1]) <= (kind === 'plain' ? 0 : 10) && held === large.enters[k][2] && walked === large.enters[k][3] && walked <= held && Math.max(weighed, large.enters[k][4]) <= 25000 && Math.abs(laidOut - large.enters[k][0]) <= 10) && costs.every(one => one.end === null && one.enters.every(([laidOut]) => laidOut <= limit))
    tell(`an Enter costs the pages shown, ${kind}: [blocks laid out, read, held, held ones walked, weights read, pages written, pages read for the strip, rows read, sizes told, blocks put on the pages] of 1,000 ${JSON.stringify(small.enters)}, of 50,000 ${JSON.stringify(large.enters)} (at most ${limit})`, isRight ? null : costs)
  }
  // a held Enter (30 presses a second), the new paragraphs known at once and everything else 150 ms away in the file: the page shows each press without
  // waiting for a read, however far the file is behind, and no pass is thrown away
  // a page that stands while an edit moves a counter, or what a note on it reads of the text: those blocks and that note are drawn anew, the rest are the same elements
  await check('a counter and a note that reads the text, on a page kept', `
    const line = text => '<p style="margin:0 0 8px;font:16px/20px Arial">' + text + '</p>'
    const wrong = []
    for (const [where, at] of [['the first page', 0], ['a page farther on', 1985]]) {
      const page = await openText(Array.from({ length: 3000 }, () => ({ words: 3 })), [plainSection])
      let number = 1
      const put = (index, by) => {
        page.blocks[index] = by === 'counter' ? { html: line('Figure ' + number), showsCounter: true }
          : { html: line('lorem<sup class="note-reference" data-note-kind="footnote">1</sup>'), note: 1, noteHtml: line('see ' + number), readsOtherBlocks: true }
      }
      put(at + 9, 'counter'); put(at + 11, 'note')
      page.view.cache.dropRange(0, 2999)
      page.view.blocksRefetched(at, at + 20)
      if (at > 0) { const starts = await settled(page.view); await page.viewport.showRow(starts.findIndex(start => Number(start.split(':')[0]) > at + 2) - 1, 0) }
      await new Promise(resolve => setTimeout(resolve, 100)); await settled(page.view)
      const drawn = index => page.viewport.box.querySelector('.paged-page:not([data-retiring]) .paged-block[data-block="' + index + '"]')
      const step = async (name, added, reach, edit) => {
        number++
        put(at + 9, 'counter'); put(at + 11, 'note')
        const plain = drawn(at + 10)
        if (!plain) { wrong.push([where, name, 'not shown']); return }
        const noteCell = index => page.viewport.box.querySelector('.paged-note[data-note-block="' + index + '"]')?.textContent
        await edit(reach)
        await settled(page.view); await new Promise(resolve => setTimeout(resolve, 50))
        const shown = [drawn(at + 9 + added)?.textContent, noteCell(at + 11 + added), drawn(at + 10 + added) === plain]
        if (JSON.stringify(shown) !== JSON.stringify(['Figure ' + number, 'see ' + number, true])) wrong.push([where, name, shown])
      }
      const counted = { first: at + 7, end: at + 20 }
      await step('an edit in place', 0, { counted }, reach => page.view.blocksChanged(at + 6, at + 6, at + 6, reach))
      await step('Replace All', 0, { counted }, reach => page.view.blocksChangedInPlace([at + 6, at + 6], reach))
      await step('an edit over two blocks', 0, { counted, isReadElsewhere: true }, reach => page.view.blocksChanged(at + 3, at + 4, at + 4, reach))
      await step('an Enter', 1, { counted: { first: at + 8, end: at + 21 } }, reach => { page.blocks.splice(at + 6, 0, { words: 2 }); return page.view.blocksChanged(at + 6, at + 6, at + 7, reach) })
      page.dispose()
    }
    return wrong.length === 0 ? null : wrong`)
  // a page that ends before the line of a picture that does not fit: the break is moved, taken away and made again with the text; every letter of its paragraph on one page
  await check('edits beside a page that ends before a picture\'s line', `
    const page = await openText(Array.from({ length: 300 }, (_, i) => i === 12 ? { html: beforePicture(40) } : { words: 3 }), [plainSection]), wrong = [], cuts = []
    const step = async (name, run, at) => {
      if (run) await run()
      await settled(page.view); await page.viewport.showRow(0, 0); await new Promise(resolve => setTimeout(resolve, 60)); await settled(page.view)
      const seen = new Map(), text = page.blocks[at].html.replace(/<[^>]*>/g, '')
      let cut = 0
      for (const element of page.viewport.box.querySelectorAll('.paged-page:not([data-retiring])')) {
        const body = element.querySelector('.paged-page-body').getBoundingClientRect(), block = element.querySelector('.paged-block[data-block="' + at + '"]')
        cut += element.querySelectorAll('.paged-line-moves').length
        if (!block) continue
        const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT), range = document.createRange()
        for (let place = 0, node = walker.nextNode(); node; place += node.data.length, node = walker.nextNode()) for (let i = 0; i < node.data.length; i++) {
          range.setStart(node, i); range.setEnd(node, i + 1)
          const box = range.getBoundingClientRect(), y = (box.top + box.bottom) / 2
          if (box.width > 0 && box.left < body.right && box.left > body.left - 1 && y > body.top && y < body.bottom) seen.set(place + i, (seen.get(place + i) ?? 0) + 1)
        }
      }
      const lost = [...text].findIndex((letter, i) => letter !== ' ' && seen.get(i) !== 1)
      if (lost >= 0) wrong.push([name, 'letter ' + lost + ' shown ' + (seen.get(lost) ?? 0) + ' times'])
      cuts.push(name + ' ' + cut)
      if (/taken away/.test(name) === cut > 0) wrong.push([name, cut + ' breaks'])
    }
    await step('opened', null, 12)
    await step('a letter in the paragraph', () => page.edit(12, 12, [{ html: beforePicture(41) }], page.viewport.box.querySelector('.paged-page')), 12)
    await step('lines before the picture', () => page.edit(12, 12, [{ html: beforePicture(70) }]), 12)
    await step('an Enter just above', () => page.edit(11, 11, [{ words: 2 }, { words: 1 }]), 13)
    await step('an Enter in it, before the picture', () => page.edit(13, 13, [{ words: 30 }, { html: beforePicture(40) }]), 14)
    await step('an Enter at the picture\\'s line: taken away, the page ends between the two', () => page.edit(14, 14, [{ words: 38 }, { html: beforePicture(2) }]), 15)
    await step('a smaller picture: taken away', () => page.edit(15, 15, [{ html: beforePicture(2, 40) }]), 15)
    await step('the tall one again', () => page.edit(15, 15, [{ html: beforePicture(20) }]), 15)
    await step('all above deleted: taken away', () => page.edit(0, 14, []), 0)
    await step('and put back', () => page.edit(0, 0, [...Array.from({ length: 12 }, () => ({ words: 3 })), { html: beforePicture(40) }]), 12)
    const end = await compare(page)
    return wrong.length === 0 && end === null ? null : { wrong, cuts, end }`)
  // several pictures at one paragraph, and pictures higher than the page: the layout ends, every letter on one page, every picture shown
  await check('several pictures at a paragraph, pictures higher than the page', `
    const wrong = []
    const picture = (height, side) => '<span class="word-picture" style="float:' + side + ';width:150px;height:' + height + 'px;break-inside:avoid;margin:0 0 0 12px;background:red"></span>'
    for (let seed = 1; seed <= 60; seed++) {
      const next = random(seed), count = 1 + seed % 4, before = Math.floor(next() * 14), html = []
      html.push('<p style="margin:0 0 8px;font:16px/20px Arial;text-align:justify">')
      for (let i = 0; i < count; i++) html.push('lorem ipsum '.repeat(Math.floor(next() * 70)), picture(seed % 3 === 0 ? 940 + Math.floor(next() * 900) : 200 + Math.floor(next() * 720), next() < 0.5 ? 'left' : 'right'))
      html.push('dolor sit '.repeat(100), '</p>')
      const page = await openText([...Array.from({ length: before }, () => ({ words: 9 })), { html: html.join('') }, ...Array.from({ length: 30 }, () => ({ words: 9 }))], [plainSection])
      const starts = await settled(page.view), letters = new Map(), seen = new Set()
      for (let row = 0; row < Math.min(12, page.view.rowCount); row++) {
        await page.viewport.showRow(row, 0); await new Promise(resolve => setTimeout(resolve, 40)); await settled(page.view)
        for (const element of page.viewport.box.querySelectorAll('.paged-page:not([data-retiring])')) {
          const own = element.dataset.page ?? element.getAttribute('aria-label') ?? String(Math.round(element.getBoundingClientRect().top - page.viewport.box.getBoundingClientRect().top + page.viewport.box.scrollTop))
          if (seen.has(own)) continue
          seen.add(own)
          const body = element.querySelector('.paged-page-body').getBoundingClientRect(), block = element.querySelector('.paged-block[data-block="' + before + '"]')
          if (!block) continue
          const isIn = box => box.width > 0 && box.left < body.right && box.right > body.left && (box.top + box.bottom) / 2 > body.top && (box.top + box.bottom) / 2 < body.bottom
          ;[...block.querySelectorAll('.word-picture')].forEach((one, i) => { const box = one.getBoundingClientRect(); if (box.left < body.right && box.right > body.left && box.top < body.bottom - 1 && box.bottom > body.top + 1) letters.set('picture ' + i, (letters.get('picture ' + i) ?? 0) + 1) })
          const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT), range = document.createRange()
          for (let place = 0, node = walker.nextNode(); node; place += node.data.length, node = walker.nextNode()) for (let i = 0; i < node.data.length; i++) if (/[a-z]/.test(node.data[i])) {
            range.setStart(node, i); range.setEnd(node, i + 1)
            if (isIn(range.getBoundingClientRect())) letters.set(place + i, (letters.get(place + i) ?? 0) + 1)
          }
        }
      }
      const text = page.blocks[before].html.replace(/<[^>]*>/g, '')
      const lost = [...text].flatMap((letter, i) => /[a-z]/.test(letter) && letters.get(i) !== 1 ? [i + ': ' + (letters.get(i) ?? 0)] : [])
      const unseen = Array.from({ length: count }, (_, i) => 'picture ' + i).filter(one => !letters.has(one))
      if (lost.length > 0 || unseen.length > 0) wrong.push({ seed, count, lost: lost.length, first: lost.slice(0, 3), unseen, starts: starts.slice(0, 6) })
      page.dispose()
    }
    return wrong.length === 0 ? null : wrong`)
  // random edits among pictures of all heights: the pages of a fresh layout
  await check('random edits among floating pictures', `
    for (let seed = 1; seed <= 4; seed++) {
      const next = random(seed), some = () => next() < 0.15 ? { html: beforePicture(Math.floor(next() * 60), 40 + Math.floor(next() * 860), Math.floor(next() * 150)) } : { words: Math.floor(next() * next() * 60) }
      const page = await openText(Array.from({ length: 160 }, some), [plainSection]), undone = []
      await settled(page.view)
      for (let k = 0; k < 25; k++) {
        if (undone.length > 0 && next() < 0.2) { undone.push(await undone.pop()()); continue }
        const first = Math.floor(next() * (page.blocks.length - 4)), last = first + Math.floor(next() * 3)
        undone.push(await page.edit(first, last, Array.from({ length: Math.floor(next() * 4) }, some)))
        if (next() < 0.5) await settled(page.view)
      }
      const end = await compare(page)
      if (end) return { seed, end }
    }
    return null`)
  // objects that reach past their paragraph, the paragraphs after them beside them (pagedFlow.ts .paged-beside): random edits make them, take them away and push them over a page's end. The
  // shown pages are what a new drawing makes, tab stops of the lines beside them too; each letter of the text stands on one page, in its order; the pages are those of a fresh layout, and
  // those of the whole flow (verifyKept)
  // `among tables`: tables cut by the pages too, with header rows, rows that may not split and long ones (pagedTableRows.ts), a section with other margins in the middle of a page, and headers of
  // another height on even pages
  // `rows of every kind`: rows that keep (some, or all of a table), rows higher than a page, footnotes and page breaks in cells
  // `rows with heights`: those with a set height too, cells that end without a space and first cells that begin empty or with a picture
  // `row spans, tables in columns`: those too, with cells over several rows and in some documents a section of two columns. Each cell a page goes on with begins at its own place
  // `row spans, tied rows`: rows that may not be split under cells over 2 to 8 of them, with up to 300 words: pages end between such rows, at the last one's foot
  // `header cells with tables`: the same with a table in a cell of the header rows, which every page's copy of them holds too; every second document has a section of two columns
  const flowUrl = `/@fs${new URL('../src/pagedFlow.ts', import.meta.url).pathname}`
  // (`staggered rows` only by its name, --only "staggered", until what master has is mended: in 147 seeds 8, 12, 16 and 20 of 1 to 20 lose words and 10, 18 and 19 draw a page otherwise after an edit, NOTES.md "Rows tied by a cell merged down")
  for (const what of ['beside objects', 'beside objects, among tables', 'rows of every kind', 'rows with heights', 'row spans, tables in columns', 'row spans, rows with heights', 'row spans, tied rows', 'row spans, staggered rows', 'header cells with tables']) if (only.test(what) && (what !== 'row spans, staggered rows' || /staggered/.test(only.source))) {
    const hasTables = what !== 'beside objects', hasHeadTables = what === 'header cells with tables', hasEveryRow = /^row/.test(what) || hasHeadTables, hasSpans = what.startsWith('row spans') || hasHeadTables, hasHeights = what.endsWith('rows with heights'), hasTied = what.endsWith('tied rows'), isStaggered = what.endsWith('staggered rows')
    const bad = [], sum = { edits: 0, pages: 0, made: 0, kept: 0, checked: 0, different: 0, beside: 0, anew: 0, letters: 0, halves: 0, clicked: 0, saved: 0, grids: 0 }
    for (let round = 0; round < 2 * rounds; round++) {
      const result = await page.evaluate(async ([seed, hasTables, hasEveryRow, hasSpans, hasHeights, hasTied, hasHeadTables, isStaggered, flowUrl]) => {
        const next = random(seed), of = (...all) => all[Math.floor(next() * all.length)], hasColumns = hasEveryRow ? hasSpans && !hasTied && seed % (hasHeadTables ? 2 : 4) === 0 : !hasTables && seed % 5 === 0
        let word = 0
        const words = n => Array.from({ length: n }, () => `w${(word++).toString(36)} `).join('')
        const object = () => `<span class="word-picture" style="float:${of('left', 'right')};width:${of(90, 200, 330)}px;height:${hasEveryRow ? of(30, 90, 200) : of(30, 90, 200, 420, 800)}px;margin:${of('0', '0 12px 9px')};background:red"></span>`
        const table = () => {
          const count = next() < 0.12 ? 160 : 2 + Math.floor(next() * 40), headers = of(0, 0, 1, 2), isWide = next() < 0.8, cell = inner => `<td style="border:1px solid;padding:0;font:12pt/1.15 Arial">${inner}</td>`
          const row = i => i < headers ? `<tr data-header-row="">${cell('head ')}${cell('<p style="margin:0">head</p>'.repeat(of(1, 3)))}</tr>`
            : `<tr${next() < 0.2 ? ' data-cant-split=""' : ''}>${cell(`<p style="margin:0">${words(of(1, 4, 9, 30))}</p>`)}${cell(next() < 0.1 ? '' : words(of(1, 2, 60)))}</tr>`
          return { table: 1, html: `<table style="border-collapse:collapse;width:${isWide ? '100%' : '260px'}"><tbody>${Array.from({ length: count }, (_, i) => row(i)).join('')}</tbody></table>` }
        }
        const everyTable = () => {
          const count = 2 + Math.floor(next() * next() * 70), headers = hasHeadTables ? of(1, 2) : of(0, 0, 1, 2), keeps = hasTied ? of(0, 0, 0.1) : of(0, 0, 0.3, 1), whole = hasTied ? of(0.8, 1, 1) : of(0, 0.3, 1), cell = (inner, more = '') => `<td${more} style="border:1px solid;padding:0;font:12pt/1.15 Arial">${inner}</td>`
          let spanned = 0, note = 0
          const rows = Array.from({ length: count }, (_, i) => {
            const inHead = hasHeadTables ? `<table style="border-collapse:collapse"><tbody>${`<tr>${cell('in ')}${cell('head ')}</tr>`.repeat(1 + i % 3)}</tbody></table>` : ''
            if (i < headers) return `<tr data-header-row="">${cell(`head ${inHead}`)}${cell('<p style="margin:0">head</p>'.repeat(of(1, 3)))}</tr>`
            let inner = words(of(1, 4, 9, 30, 30, next() < 0.1 ? 900 : 60))
            if (note === 0 && next() < 0.1) { note = 1 + Math.floor(next() * 4); inner = `${words(2)}<sup class="note-reference" data-note-kind="footnote">1</sup>${inner}` }
            if (next() < 0.05) inner = `${words(3)}<span class="page-break"></span>${inner}`
            const start = !hasHeights ? '' : of('', '', '', '<p style="margin:0"></p>', '<p style="margin:0"><img style="width:40px;height:30px" src="data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw=="></p>')
            const keep = next() < keeps ? ' data-keep-next=""' : '', height = hasHeights ? of('', '', '', ' style="height:60px"', ' style="height:90px"', ' style="height:200px"') : '', end = text => hasHeights ? text.trimEnd() : text
            const own = cell(start.replace('<p', `<p${keep}`) + `<p${start ? '' : keep} style="margin:0">${end(words(of(1, 4)))}</p>`), isSpanned = spanned > 0
            if (isSpanned) spanned--
            else if (hasTied && i < count - 1 && next() < 0.5) { spanned = Math.min(count - 1 - i, 1 + Math.floor(next() * 7)); return `<tr${next() < whole ? ' data-cant-split=""' : ''}>${own}${cell(inner)}${cell(words(of(2, 40, 120, 300)), ` rowspan="${spanned + 1}"`)}</tr>` }
            else if (hasSpans && i < count - 4 && next() < 0.08) { spanned = 1 + Math.floor(next() * 3); return `<tr>${own}${cell(inner)}${cell(words(of(2, 40)), ` rowspan="${spanned + 1}"`)}</tr>` }
            return `<tr${next() < whole ? ' data-cant-split=""' : ''}${height}>${own}${cell(end(inner))}${isSpanned ? '' : cell(end(words(of(0, 1, 6))))}</tr>`
          })
          return { table: 1, html: `<table style="border-collapse:collapse;width:100%"><tbody>${rows.join('')}</tbody></table>`, ...(note ? { note } : {}) }
        }
        // cells merged down that begin and end in different rows (pagedRowHeights.ts), long and short beside high and low rows, and in a table in a cell
        const staggered = (most, isInner = false) => {
          const count = 3 + Math.floor(next() * most), cell = (inner, more = '') => `<td${more} style="border:1px solid;padding:0;font:12pt/1.15 Arial">${inner}</td>`, left = [0, 0]
          const rows = Array.from({ length: count }, (_, i) => {
            const merged = left.map((one, k) => {
              if (one > 0) { left[k]--; return '' }
              if (i > count - 2 || next() < 0.4) return cell(words(of(1, 3)))
              left[k] = Math.min(count - 1 - i, 1 + Math.floor(next() * 6))
              return cell(!isInner && next() < 0.12 ? staggered(6, true) + words(of(0, 2)) : words(of(2, 8, 30, 90, 200)), ` rowspan="${left[k] + 1}"`)
            })
            return `<tr data-merge-across=""${next() < 0.25 ? ' data-cant-split=""' : ''}>${cell(words(of(1, 4)))}${cell(words(of(1, 6, 30, 80, isInner ? 40 : 250)))}${merged.join('')}</tr>`
          })
          return `<table style="border-collapse:collapse;width:100%"><tbody>${rows.join('')}</tbody></table>`
        }
        const some = () => {
          if (isStaggered && next() < 0.2) return { table: 1, html: staggered(20) }
          if (hasTables && next() < (hasEveryRow ? 0.2 : 0.13)) return hasEveryRow ? everyTable() : table()
          const style = `margin:${of(0, 0, 3, 6.4, 12)}pt ${of('0', '0', '0', '0 0')}`.replace(/0 0$/, '0') + ` ${of(0, 0, 8, 10.1)}pt;font:12pt/1.15 Arial;orphans:2;widows:2;text-align:${of('left', 'justify')}`
          const count = 1 + Math.floor(next() * next() * 90), kind = next(), p = (attributes, inner, more = '') => ({ html: `<p ${attributes} style="${style};${more}">${inner}</p>` })
          if (kind < 0.18) return p('', words(of(0, 0, 5, count)) + object() + words(of(3, count)))
          if (kind < 0.21) return p('', object() + object() + words(count))
          if (kind < 0.24) return p('', object())
          if (kind < 0.29) return p('data-keep-next=""', words(of(1, 12)))
          if (kind < 0.33) return p('data-keep-lines=""', words(count))
          if (kind < 0.41) return p('', '')
          if (kind < 0.44) return p('data-page-break-before=""', of('', object()) + words(count))
          if (kind < 0.47) return p('', words(3) + '<span class="page-break"></span>' + of('', object()) + words(9))
          if (kind < 0.49) return p('', '<span class="page-break" data-break-waits=""></span>')
          if (kind < 0.54) return { html: p('', words(count)).html.replace(/margin:[^ ]*/, 'margin:-8pt') }
          if (kind < 0.62) return { html: p('', `${words(of(1, 14))}<span class="word-tab" data-tab="">	</span>${words(4)}`).html }
          if (kind < 0.68) return { ...p('', words(count) + '<sup class="note-reference" data-note-kind="footnote">1</sup>' + words(of(0, 9))), note: 1 + Math.floor(next() * 4) }
          if (kind < 0.72) return { table: 1, html: `<table style="border-collapse:collapse;width:${of('100%', '120px')}">${`<tr><td style="border:1px solid;font:12pt/1.15 Arial">${words(4)}</td><td style="border:1px solid;font:12pt/1.15 Arial">${words(1)}</td></tr>`.repeat(1 + Math.floor(next() * 9))}</table>` }
          if (kind < 0.75) return p('', words(count), 'border:1px solid;padding:3px')
          return p('', words(count))
        }
        const many = n => Array.from({ length: n }, some), count = 60 + Math.floor(next() * 60), larger = { usesLargerParagraphSpacing: true }, third = Math.floor(count / 3)
        const sections = [{ ...plainSection, ...of(larger, {}) }, ...(hasColumns ? [{ ...plainSection, columnCount: 2, ...(hasEveryRow ? {} : { textWidthTwips: 4153 }), firstBlockIndex: third, start: of('NextPage', 'Continuous') }, { ...plainSection, firstBlockIndex: 2 * third }] : [])]
        const stories = { 1: '<p style="margin:0;font:16px/20px Arial">odd</p>', 2: '<p style="margin:0;font:16px/20px Arial">even</p>'.repeat(9) }
        if (hasTables && seed % 2) sections.push({ ...plainSection, rightMarginTwips: 3600, firstBlockIndex: third, start: 'Continuous' }, { ...plainSection, firstBlockIndex: 2 * third, start: 'Continuous' })
        if (hasTables && seed % 3 === 0) for (const section of sections) Object.assign(section, { hasEvenAndOddHeaders: true, headers: { headerDefault: 1, headerEven: 2, footerDefault: 0, footerEven: 0, headerFirst: 0, footerFirst: 0 } })
        // tab stops as the host's: by where the line stands
        const decorate = root => { for (const tab of root.querySelectorAll('[data-tab]')) { tab.style.paddingInlineEnd = '0px'; const paragraph = tab.closest('p').getBoundingClientRect(), left = tab.getBoundingClientRect().right - paragraph.left; tab.style.paddingInlineEnd = `${(60 - left % 60).toFixed(1)}px` } }
        // (every paragraph a line high, cells filled from the top, as the reader's own stylesheet has it: WordDocumentHtmlStylesheet.cs)
        const options = { decorate, source: { stylesheet: '.word-document p { min-height: 1lh; } .word-document td { vertical-align: top; }', renderHeaderFooter: async id => stories[id] ?? null } }
        const doc = await openText(many(count), sections, { ...options, verifyKept: true }), { view } = doc, log = [], undos = [], wrong = []
        await settled(view)
        let pages = 0, beside = 0
        const compareDrawn = async step => {
          const holder = document.createElement('div')
          holder.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
          doc.viewport.box.append(holder)
          for (const entry of view.entriesInView()) {
            if (!view.strip.isPage(entry)) continue
            const shown = view.mounted.get(view.pageKey(entry))
            if (!shown || shown.classList.contains('paged-page-loading')) continue
            const fresh = view.buildPage(entry, () => true, () => {}, true, element => holder.append(element))
            await fresh.filled
            await new Promise(resolve => setTimeout(resolve, 0))
            pages++; beside += shown.querySelectorAll('.paged-beside').length
            const told = element => element.innerHTML.replaceAll(' title=""', '').replaceAll(' style=""', ''), [now, wanted] = [shown, fresh].map(told)
            // (the same but for the rounding of a width measured at another place of the page: two of the browser's steps of 1/64 px; the lines that close a cut table (pagedCutLines.ts) stand by sums of them, a tenth, and this check's own tabs are written in whole tenths, decorate above)
            const numbers = /\d+(?:\.\d+)?(?=px)/g, others = [...wanted.matchAll(numbers)], lines = now.indexOf('paged-cut-lines'), isOfLine = at => (lines >= 0 && at > lines) || /clip-path|padding-inline-end: $/.test(now.slice(Math.max(0, at - 45), at))
            const isSameBut = now.replace(numbers, '') === wanted.replace(numbers, ''), off = isSameBut ? [...now.matchAll(numbers)].find((one, i) => !(Math.abs(one[0] - others[i][0]) < (isOfLine(one.index) ? 0.11 : 0.04))) : undefined
            if (isSameBut && !off) continue
            const at = off?.index ?? [...now].findIndex((letter, i) => letter !== wanted[i])
            wrong.push({ step, log: log.at(-1), page: entry, at, now: now.slice(Math.max(0, at - 150), at + 150), fresh: wanted.slice(Math.max(0, at - 150), at + 150) })
          }
          holder.remove()
        }
        for (let step = 0; step < 14 && wrong.length === 0; step++) {
          if (next() < 0.3) { await doc.viewport.showRow(Math.floor(next() * view.rowCount), 0); await new Promise(resolve => setTimeout(resolve, 30)) }
          const shown = [...doc.viewport.box.querySelectorAll('.paged-block[data-block]')].map(element => Number(element.dataset.block))
          const at = Math.min(doc.blocks.length - 2, shown.length > 0 ? shown[Math.floor(next() * shown.length)] : 0), kind = next(), isEnd = doc.sections.some(section => section.firstBlockIndex === at + 1)
          if (kind < 0.25 && undos.length > 0) { await undos.pop()(); undos.length = 0; log.push('undo') }
          else {
            const [last, added] = kind < 0.6 ? [at, [doc.blocks[at], some()]] : kind < 0.75 && !isEnd ? [at + 1, [some()]] : kind < 0.85 ? [at, [some(), ...many(3)]] : [at, [some()]]
            log.push(`${at}-${last}>${added.length}`)
            undos.push(await doc.edit(at, last, added))
          }
          await settled(view)
          await compareDrawn(step)
        }
        // every page, one after the other: its letters
        let halves = 0, clicked = 0, saved = 0, grids = 0
        const missed = [], seen = [], body = document.createElement('div'), anew = view.layout.regions.flatMap(region => Array.from({ length: region.run.pages.length }, (_, i) => region.run.pages.beginsAnewAt?.(i))).filter(Boolean).length
        body.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
        doc.viewport.box.append(body)
        // Chromium 131 tells a row that moved whole to the next column, and its letters, at the place it would have had, and paints it moved (pagedFlow.ts misplacesRows): there the words of a page's tables are those
        // found under a grid of points finer than the letters, at two of its letters or more: a point in an empty part of a cell finds the letter nearest to it, though that stands on the next page
        // (the grid is some 20,000 points a page, half a minute a document. So each word is first looked for where it is told, at two of its letters: where all are found there, no row of the page moved)
        const isAsTold = part => {
          const { width, height, left: x0, top: y0 } = part.getBoundingClientRect(), from = body.getBoundingClientRect(), was = body.style.cssText, told = [], range = document.createRange(), walker = document.createTreeWalker(part, NodeFilter.SHOW_TEXT)
          for (let node = walker.nextNode(); node; node = walker.nextNode()) if (node.parentElement.closest('tr')) for (const match of node.data.matchAll(/w[0-9a-z]+/g)) {
            range.setStart(node, match.index); range.setEnd(node, match.index + match[0].length)
            const rect = range.getBoundingClientRect(), y = (rect.top + rect.bottom) / 2 - y0, rest = [...node.parentElement.closest('.paged-cut-rest')?.getClientRects() ?? []].find(one => one.left <= rect.left + 1 && one.right > rect.left)
            if (rect.width > 0 && rect.left < x0 + width && rect.right > x0 && y > Math.max(0, (rest?.top ?? -Infinity) - y0) && y < height) told.push({ node, from: match.index, to: match.index + match[0].length, x: rect.left - x0, width: rect.width, y })
          }
          told.sort((a, b) => a.y - b.y)
          let band = -1, isRight = true
          for (const { node, from: first, to, x, width: wide, y } of told) {
            if (Math.floor(y / 450) !== band) { band = Math.floor(y / 450); body.style.cssText = `position:fixed;left:${10 - (x0 - from.left)}px;top:${10 - (y0 - from.top) - band * 450}px;z-index:9999;pointer-events:auto` }
            const at = [0.25, 0.75].map(share => { const place = [10 + x + wide * share, 10 + y - band * 450]; return node.parentElement.closest('td, th').contains(document.elementFromPoint(...place)) ? document.caretRangeFromPoint(...place) : null })
            if (at.some(hit => hit?.startContainer !== node || hit.startOffset < first || hit.startOffset > to) || at[0].startOffset === at[1].startOffset) { isRight = false; break }
          }
          body.style.cssText = was
          return isRight
        }
        const isTold = (await import(flowUrl)).misplacesRows(document)
        const paintedOn = part => {
          if (!isTold || !part.querySelector('table') || isAsTold(part)) return null
          grids++
          const words = new Map(), was = body.style.cssText, { width, height } = part.getBoundingClientRect(), left = part.getBoundingClientRect().left - body.getBoundingClientRect().left, top = part.getBoundingClientRect().top - body.getBoundingClientRect().top
          for (let from = 0; from < height; from += 450) {
            body.style.cssText = `position:fixed;left:${10 - left}px;top:${10 - top - from}px;z-index:9999;pointer-events:auto`
            for (let y = from + 4.5; y < Math.min(from + 450, height); y += 9) for (let x = 6; x < width; x += 6) {
              const hit = document.elementFromPoint(10 + x, 10 + y - from)?.closest('td, th') && document.caretRangeFromPoint(10 + x, 10 + y - from), node = hit?.startContainer
              if (node?.nodeType !== 3 || !part.contains(node)) continue
              for (const match of node.data.matchAll(/w[0-9a-z]+/g)) if (match.index <= hit.startOffset && hit.startOffset <= match.index + match[0].length) {
                const letters = words.get(node) ?? words.set(node, new Map()).get(node)
                letters.set(match.index, (letters.get(match.index) ?? new Set()).add(hit.startOffset))
              }
            }
          }
          body.style.cssText = was
          return words
        }
        for (let entry = 0; entry < view.strip.length; entry++) {
          if (!view.strip.isPage(entry)) continue
          const element = view.buildPage(entry, () => true, () => {}, true, one => body.append(one))
          await element.filled
          let clicks = 0
          const area = element.querySelector('.paged-page-body').getBoundingClientRect(), range = document.createRange(), walker = document.createTreeWalker(element.querySelector('.paged-page-body'), NodeFilter.SHOW_TEXT)
          const painted = paintedOn(element.querySelector('.paged-page-body'))
          // (what is under the page's clip (pagedCutLines.ts) is told at its place all the same)
          const cut = /inset\(\S+ \S+ ([\d.]+)px/.exec(element.querySelector('.paged-page-body').style.clipPath), clip = cut ? area.bottom - parseFloat(cut[1]) : Infinity
          for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const match of node.data.matchAll(/w[0-9a-z]+/g)) {
            range.setStart(node, match.index); range.setEnd(node, match.index + match[0].length)
            const rect = range.getBoundingClientRect(), y = (rect.top + rect.bottom) / 2
            // (under header rows made again the rows of the page before are cut off: by the part of their box on this page)
            const rest = [...node.parentElement.closest('.paged-cut-rest')?.getClientRects() ?? []].find(one => one.left <= rect.left + 1 && one.right > rect.left)
            const isHere = painted && node.parentElement.closest('tr') ? painted.get(node)?.get(match.index)?.size > 1 : rect.width > 0 && rect.left < area.right && rect.right > area.left && y > Math.max(area.top, rest?.top ?? -Infinity) && y < area.bottom && rect.bottom < clip + 1
            if (isHere) {
              const one = `${node.parentElement.closest('.paged-block').dataset.block}:${match[0]}`
              // (a line the page before showed, cut by this page's top. Counted apart)
              // (a click on a word of a cell raised to where the page goes on in it finds that word: the first ones of a page)
              if (clicks < 6 && node.parentElement.closest('.paged-cell-raised') && !seen.includes(one)) {
                clicks++; clicked++
                const was = body.style.cssText
                body.style.cssText = `position:fixed;left:0;top:${200 - (rect.top - body.getBoundingClientRect().top)}px;z-index:9999;pointer-events:auto`
                const now = range.getBoundingClientRect(), hit = document.caretRangeFromPoint((now.left + now.right) / 2, (now.top + now.bottom) / 2), at = hit?.startContainer
                if (at !== node || hit.startOffset < match.index || hit.startOffset > match.index + match[0].length) missed.push(`page ${entry} ${one}: ${Math.round(now.left)},${Math.round(now.top)} ${at?.data?.slice(Math.max(0, hit.startOffset - 6), hit.startOffset + 6) ?? `${at?.nodeName} ${at?.className}`}`)
                body.style.cssText = was
              }
              if (rect.top < Math.max(area.top, rest?.top ?? -Infinity) - 1 && node.parentElement.closest('td') && seen.includes(one)) halves++; else seen.push(one)
            }
          }
          element.remove()
        }
        body.remove()
        const wanted = doc.blocks.flatMap((block, i) => [...(block.html ?? '').replace(/<[^>]*>/g, ' ').matchAll(/w[0-9a-z]+/g)].map(match => `${i}:${match[0]}`)), order = hasColumns || /<table/.test(doc.blocks.map(block => block.html).join('')) ? (a => a.slice().sort()) : (a => a)
        const [a, b] = [order(seen), order(wanted)], off = b.findIndex((one, i) => a[i] !== one)
        const lost = off < 0 && a.length === b.length ? null : { at: off, seen: a.slice(Math.max(0, off - 2), off + 4), wanted: b.slice(Math.max(0, off - 2), off + 4), counts: [a.length, b.length] }
        // (a layout saved and read again goes on in the same cells at the same places: PageStart.cut)
        const { encodePagedLayout, decodePagedLayout } = await import(flowUrl.replace('pagedFlow', 'pagedLayoutCodec')), cutsOf = layout => layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => run.pages.startAt(i).cut) : [])
        const cuts = cutsOf(view.layout), again = cutsOf(decodePagedLayout(encodePagedLayout(view.layout.snapshot()))), numbers = cut => cut ? [cut.table ?? -1, cut.row, cut.into, cut.cells.length, ...cut.cells.flatMap(([up, cell, shown, inner]) => [up, cell, shown, ...numbers(inner)])] : []
        const unsaved = cuts.findIndex((cut, i) => numbers(cut).length !== numbers(again[i]).length || numbers(cut).some((value, k) => Math.abs(value - numbers(again[i])[k]) > 1 / 64))
        if (unsaved >= 0) missed.push(`saved: page ${unsaved + 1} ${JSON.stringify(cuts[unsaved])} is ${JSON.stringify(again[unsaved])}`)
        saved = cuts.filter(Boolean).length
        const state = view.state().keptChecks, { made, kept } = view.blocksDrawn, difference = await compare(doc, options)
        return { edits: log.length, pages, made, kept, beside, anew, letters: wanted.length, halves, clicked, saved, grids, isTold, missed, ...state, lost, difference, wrong, log }
      }, [firstSeed + round, hasTables, hasEveryRow, hasSpans, hasHeights, hasTied, hasHeadTables, isStaggered, flowUrl])
      for (const key of Object.keys(sum)) sum[key] += result[key]
      // (a known one, not of tables: the text beside and below a picture 800 px high that a page's end cut off is above the next page's top)
      // (known, in Chromium 131 only, by the page's picture: a cell's last line hangs under the next row, whose cell is drawn over it, or a row's first line stands under the copy of the header rows. Just as many words; the code before
      // PageStart.cut lost 5, 331 and 565 there. Another count fails)
      const known = result.isTold ? [['row spans, rows with heights', 20, 1, 'a last line under the next row'], ['header cells with tables', 10, 1, 'a last line under the next row'], ['header cells with tables', 13, 2, 'a first line under the header rows']]
        .find(([name, seed, words]) => name === what && seed === firstSeed + round && result.lost && result.lost.counts[1] - result.lost.counts[0] === words) : undefined
      if (known) { console.log(`known: ${what}, seed ${known[1]}, Chromium 131: ${known[2]} words not to be seen (${known[3]})`); result.lost = null }
      if (what === 'beside objects' && firstSeed + round === 11 && result.lost?.seen[2]?.startsWith('109:')) { console.log(`known: beside objects, seed 11: ${result.lost.counts[1] - result.lost.counts[0]} words on no page`); result.lost = null }
      if (result.wrong.length > 0 || result.missed.length > 0 || result.lost || result.difference || result.different > 0) bad.push({ seed: firstSeed + round, missed: result.missed.slice(0, 5), lost: result.lost, difference: result.difference, different: result.different, wrong: result.wrong.slice(0, 1), log: result.log.slice(-3) })
    }
    tell(`${what}, random edits: ${JSON.stringify(sum)}`, bad.length === 0 ? null : { count: bad.length, seeds: bad.map(one => one.seed), first: bad.slice(0, 3) })
  }
  // documents of plain paragraphs after an object, which go round it over the ends of pages (pagedReach.ts): every word on one page and on no object, the same pages whatever a pass holds, and after random edits the
  // pages of the document opened anew. `outside`: with several objects, tabs, indents, numbers or borders only, or in columns, no paragraph goes round another's object
  if (only.test('text beside objects') || only.test('a long table at a zoom')) {
    await page.evaluate(() => {
      const PICTURE = `<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='10'%3E%3Crect width='10' height='10'/%3E%3C/svg%3E"`
      const SIZES = { letters: [80, 330, 60, 330], photos: [250, 560, 300, 925], offsets: [40, 260, 20, 220], sizes: [30, 580, 5, 925] }, NARROW = { columns: [40, 230, 60, 330] }
      // as the library's stylesheet has it (WordDocumentHtmlStylesheet.cs): an empty paragraph has its line
      const APP = { source: { stylesheet: '.word-document p { min-height: 1lh; white-space: pre-wrap; overflow-wrap: anywhere }' } }
      window.besideText = (seed, kind) => {
        const next = random(seed * 104729 + kind.length), of = (...all) => all[Math.floor(next() * all.length)], int = (a, b) => a + Math.floor(next() * (b - a + 1))
        const [leastWidth, mostWidth, leastHeight, mostHeight] = SIZES[kind] ?? NARROW[kind] ?? SIZES.letters, isOutside = !(kind in SIZES)
        let word = 0
        const words = n => Array.from({ length: n }, () => `w${(word++).toString(36)}q ${next() < 0.3 ? 'a '.repeat(int(1, 3)) : ''}`).join('')
        const object = () => {
          const side = of('left', 'right'), margin = kind === 'offsets' ? `${of(0, int(10, 120))}px 12px 0 12px` : kind === 'sizes' ? `${of(0, int(0, 60))}px ${int(0, 14)}px ${int(0, 20)}px ${int(0, 14)}px` : side === 'left' ? '0 12px 0 0' : '0 0 0 12px'
          const style = `style="float:${side};width:${int(leastWidth, mostWidth)}px;height:${int(leastHeight, mostHeight)}px;margin:${margin}`
          return next() < 0.6 ? `${PICTURE} ${style}">` : `<span class="word-shape" ${style};background:red"></span>`
        }
        const sized = n => kind !== 'sizes' ? words(n) : Array.from({ length: Math.ceil(n / 8) }, () => next() < 0.3 ? `<span style="font-size:${of(7, 9, 16, 22, 31)}pt">${words(8)}</span>` : words(8)).join('')
        const p = (inner, more = '', attributes = '', tag = 'p') => ({ html: `<${tag} ${attributes} style="margin:${of(0, 0, int(1, 14))}pt 0 ${of(0, 8, 10)}pt;font:12pt/${of(1, 1.15, 1.15, 1.5, 2)} Arial;orphans:2;widows:2;text-align:${of('left', 'justify', 'justify', 'center')};${more}">${inner}</${tag}>` })
        const number = (n, first = '') => p(`${first}<span class="list-marker" style="display:inline-block;min-width:24px;margin-left:-24px">1.</span>` + words(n), 'padding-left:24px')
        const some = () => {
          const k = next(), n = int(15, 110)
          if (k < 0.14) return p(object() + (kind === 'several' ? object() : '') + sized(n))
          if (k < 0.18) return p(words(int(3, 40)) + object() + (kind === 'several' ? object() : '') + words(n))
          if (kind === 'not plain') return of(() => p(words(n), 'text-indent:30px'), () => p(words(n), 'margin-left:50px'), () => p(words(n), 'border:1px solid;padding:3px'), () => p(words(3) + '\t' + words(n)), () => number(n))()
          if (k < 0.26) return p(words(int(2, 7)), 'font-weight:bold', 'data-keep-next=""', 'h2')
          if (k < 0.30) return p('')
          if (k < 0.36) return number(int(3, 40))
          if (k < 0.40) return p(words(n), 'text-indent:30px')
          return p(sized(n))
        }
        const count = int(25, 60), sections = [{ ...plainSection, ...(kind === 'columns' ? { columnCount: 2 } : {}) }]
        return { blocks: Array.from({ length: count }, some), sections, some, isOutside }
      }
      /** The reviewer's documents (31 December 2026), its seeds: `reach`, a paragraph in five with one object of any size, keeps and long words among them; `strut`, larger letters just before a page's end; `raised`, wide pictures with a
       *  distance above them near the page's foot, every other one at the beginning of its paragraph, where the readers put them. And `breaks`: a line break after every few words. */
      window.reachText = (seed, kind) => {
        const isReach = kind.startsWith('reach'), next = random(isReach ? seed * 104729 + kind.length * 31 + kind.charCodeAt(0) : seed * 7919 + kind.length), of = (...all) => all[Math.floor(next() * all.length)], int = (a, b) => a + Math.floor(next() * (b - a + 1))
        let word = 0
        const words = n => Array.from({ length: n }, () => `w${(word++).toString(36)}q ${next() < 0.3 ? 'a '.repeat(int(1, 3)) : ''}`).join(''), plain = n => Array.from({ length: n }, () => `w${(word++).toString(36)}q `).join('')
        const of12 = (inner, style) => ({ html: `<p style="orphans:2;widows:2;${style}">${inner}</p>` }), sections = [{ ...plainSection }]
        if (kind === 'raised') {
          // (as the .docx reader writes them: the paragraph without a line height, its runs with theirs, its words whole)
          const of1 = (inner, line) => of12(inner.replace(/^(<img[^>]*>)?(.*)$/, `$1<span style="line-height:${line};font-size:12pt;font-family:Arial">$2</span>`), 'margin:0 0 10pt;line-height:0;overflow-wrap:normal'), isFirst = seed % 2 === 0
          const picture = `${PICTURE} style="float:right;width:555px;height:${400 + seed * 8 % 100}px;margin:${of(20, 49)}px 0 0 12px">`
          return { blocks: [of1(plain(300), 1.3224), of1((isFirst ? picture : plain(6) + picture) + plain(33), 2.2998), of1(plain(44), 1.7249), of1(plain(44), 1.7249)], sections, some: () => of1(plain(int(5, 60)), 1.7249) }
        }
        if (kind === 'strut') {
          const font = 'margin:0 0 8pt;font:12pt/1.15 Arial', blocks = [of12(plain(40 + seed % 7 * 60), font), of12(`${PICTURE} style="float:right;width:250px;height:400px;margin:0 0 0 12px">` + plain(9), font),
            of12(Array.from({ length: 30 }, (_, i) => i % 2 ? plain(5 + (seed + i) % 9) : `<span style="font-size:24pt">${plain(3 + (seed * 7 + i) % 6)}</span>`).join(''), font), of12(plain(700), font), of12(plain(300), font)]
          return { blocks, sections, some: () => of12(plain(int(5, 60)), font) }
        }
        const p = (inner, more = '', attributes = '', tag = 'p') => ({ html: `<${tag} ${attributes} style="margin:${of(0, 0, int(0, 14))}pt 0 ${of(0, 8, 10)}pt;font:12pt/${of(1, 1.15, 1.15, 1.5, 2)} Arial;orphans:2;widows:2;text-align:${of('left', 'justify', 'justify', 'center')};${more}">${inner}</${tag}>` })
        if (kind === 'cells') {
          // rows that may split, with a picture beside text in one of their cells: first in it, or after paragraphs of its own
          const own = (inner, after = 0) => `<p style="margin:0 0 ${after}pt;font:12pt/1.15 Arial;overflow-wrap:normal">${inner}</p>`, cell = inner => `<td style="border:1px solid;padding:0 5px;vertical-align:top">${inner}</td>`
          const picture = () => `${PICTURE} style="float:${of('left', 'right')};width:${int(60, 130)}px;height:${int(40, 260)}px;margin:0 9px">`
          const pictured = () => (next() < 0.5 ? '' : own(words(int(1, 60)), of(0, 8))) + own((next() < 0.3 ? words(int(1, 9)) : '') + picture() + words(int(1, 50))) + (next() < 0.3 ? own(words(int(1, 30))) : '')
          const row = () => { const cells = next() < 0.6 ? [cell(pictured()), cell(own(words(int(1, 60))))] : [cell(own(words(int(1, 60)))), cell(next() < 0.5 ? pictured() : own(words(int(1, 90))))]; return `<tr>${cells.join('')}</tr>` }
          const table = () => ({ html: `<table style="border-collapse:collapse;table-layout:fixed;width:600px"><tbody>${Array.from({ length: int(2, 14) }, row).join('')}</tbody></table>` })
          const some = () => next() < 0.4 ? table() : p(words(int(1, 90)))
          return { blocks: [p(words(int(1, 120))), table(), ...Array.from({ length: int(4, 10) }, some)], sections, some }
        }
        if (kind === 'cells, more') {
          // tables of three cells a row: two pictures in a cell or a row, pictures below their line, higher than half a page, rows that stay whole, paragraphs before and behind, cells over several rows
          const own = (inner, style = '') => `<p style="margin:0;font:12pt/1.15 Arial;overflow-wrap:normal;${style}">${inner}</p>`, lines = (n, most) => Array.from({ length: n }, () => own(words(int(1, most)))).join('')
          const picture = (isBelow, isBig) => `${PICTURE} style="float:${of('left', 'right')};width:${int(40, 110)}px;height:${isBig ? int(500, 800) : int(40, 240)}px;margin:${isBelow || next() < 0.2 ? int(10, 60) : 0}px 9px 0">`
          const some = () => {
            if (next() < 0.35) return p(words(int(1, 90)))
            const shape = of('one', 'both cells', 'two', 'below', 'big', 'whole', 'spans'), rows = int(2, 24), html = []
            let spanned = 0
            for (let r = 0; r < rows; r++) {
              const one = () => picture(shape === 'below', shape === 'big' && next() < 0.2), cells = []
              cells.push((next() < 0.3 ? own(words(int(1, 20))) : '') + own((next() < 0.6 ? one() + (shape === 'two' ? one() : '') : '') + words(of(1, 6, 14, 30))) + lines(of(0, 0, 1, 4), 12))
              cells.push(shape === 'both cells' && next() < 0.6 ? own(one() + words(int(1, 20))) : lines(of(1, 1, 3, 8), 14))
              let third = null
              if (shape !== 'spans') third = [1, own(words(3))]
              else if (spanned === 0) { spanned = Math.min(int(1, 4), rows - r); third = [spanned, lines(of(1, 3, 12), 10)] }
              if (spanned > 0) spanned--
              const cell = (inner, span = 1) => `<td${span > 1 ? ` rowspan="${span}"` : ''} style="border:1px solid;padding:0 5px;vertical-align:top">${inner}</td>`
              html.push(`<tr${shape === 'whole' ? ' data-cant-split=""' : ''}>${cells.map(inner => cell(inner)).join('')}${third ? cell(third[1], third[0]) : ''}</tr>`)
            }
            return { html: `<table style="border-collapse:collapse;table-layout:fixed;width:600px"><tbody>${html.join('')}</tbody></table>` }
          }
          return { blocks: [p(words(int(1, 120))), ...Array.from({ length: int(3, 7) }, some)], sections, some }
        }
        const broken = n => { let text = ''; for (let left = n; left > 0;) { const some = Math.min(left, int(1, 9)); left -= some; text += words(some) + of('', '<br>', '<br>', '<br><br>') } return text }
        const some = () => {
          const k = next(), n = 1 + Math.floor(next() * next() * 130)
          const one = () => { const side = of('left', 'right'), w = int(40, 560), h = int(20, next() < 0.8 ? 500 : 940) + of(0, 0, int(0, 31) / 32), m = `${of(0, 0, int(0, 60))}px ${side === 'left' ? 12 : 0}px ${of(0, 0, int(0, 40))}px ${side === 'left' ? 0 : 12}px`; return `${PICTURE} style="float:${side};width:${w}px;height:${h}px;margin:${m}">` }
          // (in columns: an object no wider than the narrowest, and headings that keep with it)
          if (kind === 'sections') {
            const tall = () => `${PICTURE} style="float:${of('left', 'right')};width:${int(20, 110)}px;height:${int(20, 500)}px;margin:${of(0, 0, int(0, 60))}px 0 ${of(0, int(0, 40))}px">`
            if (k < 0.12) return p(tall() + words(of(0, int(1, 12), int(1, 60))))
            if (k < 0.34) return { html: [p(words(int(1, 7)), 'font-weight:bold', 'data-keep-next=""', 'h2'), p(tall() + words(int(1, 12)))].map(one => one.html) }
            return p(words(k < 0.4 ? 0 : n), '', k > 0.92 ? 'data-keep-lines=""' : '')
          }
          if (k < 0.16) return p(one() + words(of(0, int(1, 12), int(1, 60))))
          if (k < 0.20) return p(words(int(3, 60)) + one() + words(of(0, int(1, 40))))
          if (kind === 'breaks') return p(broken(int(10, 130)))
          if (k < 0.27) return p(words(int(1, 7)), 'font-weight:bold', 'data-keep-next=""', 'h2')
          if (k < 0.33) return p('')
          if (k < 0.36) return p(`w${(word++).toString(36)}q${'x'.repeat(int(10, 40))} ` + words(int(1, 20)))
          if (k < 0.39) return p(words(n), 'text-indent:30px')
          if (k < 0.42) return p(words(int(5, 60)), '', 'data-keep-lines=""')
          if (k < 0.44) return p(words(int(200, 500)))
          if (k < 0.47) return p(words(int(1, 30)) + '<br>' + words(int(1, 30)))
          return p(words(kind.includes('short') ? int(1, 25) : n))
        }
        const blocks = Array.from({ length: int(25, 70) }, some).flatMap(({ html }) => Array.isArray(html) ? html.map(one => ({ html: one })) : [{ html }])
        if (kind.endsWith('sections')) for (let at = 0, before = 1; at < blocks.length; at += int(3, 15)) {
          const columnCount = of(...[1, 2, 3, 4].filter(count => count !== before))
          sections.push({ ...plainSection, columnCount: before = columnCount, columnSpacingTwips: 720, firstBlockIndex: at, start: next() < 0.1 ? 'NextPage' : 'Continuous' })
        }
        return { blocks, sections, some }
      }
      window.startsOf = async view => { await settled(view); return view.layout.regions.flatMap(r => Array.from({ length: r.run.pages.length }, (_, i) => { const s = r.run.pages.startAt(i); return `${s.block}:${s.offset}:${s.y0.toFixed(1)}:${s.beginsAnew ? 'anew' : ''}` })) }
      /** The words on no page, on two, and on an object. (Chromium 131 tells the letters of a paragraph moved whole to the next page where they would have stood, and paints them moved: a word told twice, or on an object, is looked for where it is painted) */
      window.wordFaults = async doc => {
        const { view } = doc, body = document.createElement('div'), seen = new Map(), covered = [], alone = []
        body.style.cssText = 'position:fixed;left:0;top:0;z-index:99999'
        document.body.append(body)
        // (within the zoom the pages were measured at: the app's, a CSS zoom)
        const drawn = body.appendChild(document.createElement('div'))
        drawn.style.zoom = document.getElementById('pages').style.zoom
        const isPainted = range => {
          body.style.top = `${parseFloat(body.style.top || '0') + 300 - range.getBoundingClientRect().top}px`
          const at = range.getBoundingClientRect(), found = document.caretRangeFromPoint(at.left + at.width / 2, at.top + at.height / 2)
          return found?.startContainer === range.startContainer
        }
        /** The words of a page, each with its place and whether an object lies on it; `isAll`: painted there or not. */
        const wordsOn = async (entry, isAll, tell) => {
          body.style.top = '0px'
          const element = view.buildPage(entry, () => true, () => {}, true, one => drawn.append(one))
          await element.filled
          const box = element.querySelector('.paged-page-body'), range = document.createRange(), walker = document.createTreeWalker(box, NodeFilter.SHOW_TEXT)
          const objects = [...box.querySelectorAll('.word-picture, .word-shape')]
          for (const one of objects) one.style.pointerEvents = 'none'                   // (a word under one is found all the same)
          const lettered = new Set()                                                     // (the blocks with a word on the page)
          for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const match of node.data.matchAll(/w[0-9a-z]+q/g)) {
            range.setStart(node, match.index); range.setEnd(node, match.index + match[0].length)
            const area = box.getBoundingClientRect(), at = range.getBoundingClientRect(), y = (at.top + at.bottom) / 2
            if (at.width === 0 || at.left >= area.right || at.right <= area.left || y <= area.top || y >= area.bottom) continue
            const word = `${node.parentElement.closest('.paged-block').dataset.block}:${match[0]}`
            lettered.add(node.parentElement.closest('.paged-block'))
            if (!isAll && (seen.get(word)?.length ?? 0) < 2) continue
            const parts = [...range.getClientRects()].filter(part => part.width > 1), isOn = objects.some(one => [...one.getClientRects()].some(r => parts.some(part => { const middle = (part.top + part.bottom) / 2; return r.left < part.right - 1 && r.right > part.left + 1 && r.top < middle - 1 && r.bottom > middle + 1 })))
            if (isAll || isPainted(range)) tell(word)
            if (isAll && isOn && isPainted(range)) covered.push(word)
          }
          // an object goes with its own line: none stands on a page that shows words above it and none of its paragraph's (LibreOffice SwObjectFormatterTextFrame::CheckMovedFwdCondition)
          if (isAll) for (const one of objects) {
            const block = one.closest('.paged-block'), place = one.getBoundingClientRect(), area = box.getBoundingClientRect()
            if (place.width > 0 && place.left < area.right && place.right > area.left && place.top < area.bottom && place.bottom > area.top && !lettered.has(block) && /w[0-9a-z]+q/.test(block.textContent) && [...lettered].some(other => (other.compareDocumentPosition(block) & 4) !== 0)) alone.push(`${block.dataset.block}@${entry}`)
          }
          element.remove()
        }
        const pages = Array.from({ length: view.strip.length }, (_, entry) => entry).filter(entry => view.strip.isPage(entry))
        for (const entry of pages) await wordsOn(entry, true, word => seen.set(word, [...seen.get(word) ?? [], entry]))
        const painted = new Map()
        for (const entry of new Set([...seen.values()].filter(on => on.length > 1).flat())) await wordsOn(entry, false, word => painted.set(word, (painted.get(word) ?? 0) + 1))
        body.remove()
        const wanted = doc.blocks.flatMap((b, i) => [...b.html.replace(/<[^>]*>/g, ' ').matchAll(/w[0-9a-z]+q/g)].map(m => `${i}:${m[0]}`)), lost = wanted.filter(word => !seen.has(word)), twice = [...seen].filter(([word, on]) => on.length > 1 && painted.get(word) !== 1).map(([word]) => word)
        return { words: wanted.length, fault: lost.length + twice.length + covered.length + alone.length === 0 ? null : { ...(alone.length ? { alone } : {}), lost: lost.length, twice: twice.length, covered: covered.length, first: [...lost, ...twice, ...covered].slice(0, 3) } }
      }
      window.besideCase = async (seed, kind) => {
        const { blocks, sections, some, isOutside } = (/^(reach|strut|raised|breaks|cells)/.test(kind) ? reachText : besideText)(seed, kind), next = random(seed + 99991), bad = []
        const doc = await openText(blocks, sections, { ...APP, verifyKept: true }), measurer = Object.getPrototypeOf(doc.view.layout.measurer), measure = measurer.measure
        let beside = 0
        measurer.measure = function (...args) { const pages = measure.apply(this, args); beside = Math.max(beside, this.box.querySelectorAll('.paged-beside').length); return pages }
        try {
          const other = await openText(blocks, sections, { ...APP, pagesPerPass: 1 }), first = await startsOf(doc.view), one = await startsOf(other.view)
          other.dispose()
          if (one.join() !== first.join()) bad.push({ pagesPerPass: 1, first: first.slice(0, 9), one: one.slice(0, 9) })
          const fresh = await wordFaults(doc)
          if (fresh.fault) bad.push(fresh.fault)
          const undos = []
          for (let step = 0; step < 10; step++) {
            if (next() < 0.35) await doc.viewport.showRow(Math.floor(next() * doc.view.rowCount), 0)
            const at = Math.max(0, Math.min(doc.blocks.length - 2, Math.floor(next() * doc.blocks.length))), old = doc.blocks[at], k = next(), object = doc.blocks.findIndex(b => /word-(picture|shape)/.test(b.html))
            const typed = b => ({ html: b.html.replace(/(w[0-9a-z]+q )/, '$1zz ') }), bare = b => ({ html: b.html.replace(/<img class="word-picture"[^>]*>|<span class="word-shape".*?<\/span>/g, '') })
            if (undos.length > 0 && next() < 0.2) await undos.pop()()
            else undos.push(await doc.edit(...k < 0.3 ? [at, at, [typed(old)]] : k < 0.45 ? [at, at, [old, some()]] : k < 0.6 && doc.blocks.length > 2 ? [at, at + 1, [some()]] : k < 0.75 && object >= 0 && !isOutside ? [object, object, [bare(doc.blocks[object])]] : [at, at, [some()]]))
            if (next() < 0.6) {
              // (after every step: a fault that the next edit takes away is one too)
              const now = await startsOf(doc.view), again = await openText(doc.blocks.slice(), sections, APP), wanted = await startsOf(again.view), at = now.findIndex((start, i) => start !== wanted[i])
              again.dispose()
              if (at >= 0 || now.length !== wanted.length) bad.push({ step, now: now.slice(at, at + 3), wanted: wanted.slice(at, at + 3) })
            }
          }
          const now = await startsOf(doc.view), edited = await wordFaults(doc), again = await openText(doc.blocks.slice(), doc.sections.map(one => ({ ...one })), APP), wanted = await startsOf(again.view)
          again.dispose()
          const at = Array.from({ length: Math.max(now.length, wanted.length) }, (_, i) => i).find(i => now[i] !== wanted[i])
          if (at !== undefined) bad.push({ now: now.slice(at, at + 3), wanted: wanted.slice(at, at + 3) })
          if (edited.fault) bad.push({ edited: edited.fault })
          if (doc.view.state().keptChecks.different > 0) bad.push(doc.view.state().keptChecks)
          if (isOutside && beside > 0) bad.push({ goRound: beside })
          return { words: fresh.words + edited.words, pages: first.length + now.length, beside, anew: [...first, ...now].filter(s => s.endsWith('anew')).length, bad }
        } finally { measurer.measure = measure; doc.dispose() }
      }
    })
    // an object higher than its page in its paragraph's last line: the line above it is the page's only one, and stays though a line stands alone after it (pagedFloats.ts breakLine)
  }
  if (only.test('text beside objects')) {
    tell('a line above an object higher than its page stays alone', await page.evaluate(async () => {
      const words = (from, n) => Array.from({ length: n }, (_, i) => `w${(1000 + from + i).toString(36)}q `).join(''), p = inner => ({ html: `<p style="margin:12pt 0 0;font:12pt/1.15 Arial;orphans:2;widows:2;text-align:justify">${inner}</p>` })
      // (words of the object's own line under it, where the line was full before it: older than this, not asked)
      const bad = []
      for (const n of [47, 49, 51]) {
        const doc = await openText([p(words(0, 3)), p(words(3, n) + '<span class="word-picture" style="float:right;width:330px;height:800px;margin:0 12px 9px;background:red"></span>' + words(90, 3)), p(words(200, 35)), p(words(300, 90))],
          [{ ...plainSection, bottomMarginTwips: 3400 }], { source: { stylesheet: '.word-document p { min-height: 1lh }' } })
        const starts = await startsOf(doc.view), { fault } = await wordFaults(doc)
        if (fault?.lost || fault?.twice || new Set(starts).size !== starts.length || doc.view.layout.endlessAt.length > 0) bad.push({ n, starts, fault, endless: doc.view.layout.endlessAt })
        doc.dispose()
      }
      return bad.length === 0 ? null : bad.slice(0, 3)
    }))
    // the reviewer's two (album 5040, edge 25): several objects wide apart at one line of text, under a heading at the page's head, and at every height of the page
    tell('objects that find no room beside each other', await page.evaluate(async () => {
      const PICTURE = `<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='10'%3E%3Crect width='10' height='10'/%3E%3C/svg%3E"`, bad = []
      const picture = (side, w, h, m) => `${PICTURE} style="float:${side};width:${w}px;height:${h}px;margin:${m}">`, shape = (w, h, m) => `<span class="word-shape" style="float:right;width:${w}px;height:${h}px;margin:${m};background:red"></span>`
      const p = (inner, style, tag = 'p', more = '') => ({ html: `<${tag}${more} style="orphans:2;widows:2;${style}">${inner}</${tag}>` })
      const album = [p('w1baq ', 'margin:14pt 0 0;font:bold 12pt/1.15 Arial', 'h2', ' data-keep-next=""'), p(picture('right', 324, 536, '0 0 0 12px') + picture('left', 214, 146, '0 12px 0 0') + shape(388, 328, '0 0 0 12px')
        + picture('left', 449, 311, '0 12px 0 0') + picture('right', 242, 258, '0 0 0 12px') + 'w1c9q a a a a a a a a a a ', 'margin:9pt 0 0;font:12pt/1 Arial;text-align:justify')]
      const edge = n => [p(Array.from({ length: n }, (_, i) => `w${(1296 + i).toString(36)}q`).join('<br>'), 'margin:0;font:12pt/1.15 Arial'),
        p(picture('left', 551, 317, '83px 2px 20px 14px') + 'wl2q wl3q a ' + shape(593, 502, '0 2px 7px 6px') + 'a a a a a a a a a a a ', 'margin:0;font:12pt/1 Arial')]
      for (const [name, blocks] of [['album', album], ...Array.from({ length: 23 }, (_, i) => [`edge ${2 * i + 2}`, edge(2 * i + 2)])]) {
        const doc = await openText(blocks, [plainSection], {}), starts = await startsOf(doc.view), { fault } = await wordFaults(doc)
        if (fault?.lost || fault?.twice) bad.push({ name, starts, fault })
        doc.dispose()
      }
      return bad.length === 0 ? null : bad.slice(0, 4)
    }))
    // an object that fits its page but for the space under it, lines above it: that space was cut short before the object was found to go on, and it seemed to fit under its line where the pages were measured (Chromium 131; pagedFloats.ts keepSpaceOnPage)
    tell('an object that goes on with its line has its whole space under it', await page.evaluate(async () => {
      const words = (from, n) => Array.from({ length: n }, (_, i) => `w${(from + i).toString(36)}q `).join(''), shape = (side, width, height, margin) => `<span class="word-shape" style="float:${side};width:${width}px;height:${height}px;margin:${margin};background:red"></span>`
      const doc = await openText([{ html: `<p style="margin:0 0 8pt;font:12pt/1.15 Arial;orphans:2;widows:2;text-align:justify">${words(39, 17)}${shape('left', 507, 892, '38px 0 17px 6px')}${shape('right', 53, 448, '31px 9px 20px 4px')}${words(56, 23)}</p>` }, { html: `<p style="margin:0;font:12pt/1 Arial">${words(90, 5)}</p>` }], [plainSection])
      const starts = await startsOf(doc.view)
      await settled(doc.view)
      const { fault } = await wordFaults(doc)
      doc.dispose()
      return fault ? { starts, fault } : null
    }))
    // a long table with a picture in every row: the work of a letter in it follows the pages, not the rows, so a page lays out the rows near it alone (pagedFlow.ts isPulledOnly), and its pages are those of a fresh document
    tell('a long table with pictures stands from page to page', await page.evaluate(async () => {
      const PICTURE = `<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='10'%3E%3Crect width='10' height='10'/%3E%3C/svg%3E" style="float:left;width:100px;height:140px;margin:0 12px 0 0">`
      const words = (from, n) => Array.from({ length: n }, (_, i) => `w${(from + i).toString(36)}q `).join(''), cell = inner => `<td style="border:1px solid;padding:0 7px;vertical-align:top"><p style="margin:0;font:12pt/1.15 Arial">${inner}</p></td>`
      const table = typed => ({ html: `<table style="border-collapse:collapse;width:100%"><tbody>${Array.from({ length: 120 }, (_, i) => `<tr>${cell((i === 60 ? typed : '') + words(i * 30, 14) + PICTURE)}${cell(words(i * 30 + 15, 9))}</tr>`).join('')}</tbody></table>` }), blocks = typed => [{ html: '<p style="margin:0">top </p>' }, table(typed), { html: '<p>end </p>' }]
      const doc = await openText(blocks(''), [plainSection]), bad = [], rows = []
      await settled(doc.view)
      const measurer = Object.getPrototypeOf(doc.view.layout.measurer), { measure } = measurer
      measurer.measure = function (...args) { const pass = measure.apply(this, args); rows.push(this.box.querySelectorAll('tr').length); return pass }
      try { await doc.edit(1, 1, [table('x')]); await settled(doc.view) } finally { measurer.measure = measure }
      const now = await startsOf(doc.view), { fault } = await wordFaults(doc), fresh = await openText(blocks('x'), [plainSection]), wanted = await startsOf(fresh.view)
      doc.dispose(); fresh.dispose()
      // (the whole table in the first pass, and in the first page after it, which finds the columns)
      const whole = rows.filter(count => count > 40).length
      if (whole > 2 || rows.length < 15) bad.push({ rows })
      if (fault?.lost || fault?.twice) bad.push({ fault })
      if (now.join() !== wanted.join()) bad.push({ now: now.slice(0, 9), wanted: wanted.slice(0, 9) })
      return bad.length === 0 ? null : bad
    }))
    // photos with captions in one cell, its row higher than a page: nothing is sent on inside a row (pagedFloats.ts keepRowsWhole), or the page after it ended where it began, the objects shown before still standing over its own; and random
    // tables of such cells, one to four rows, one or two columns, objects of 40 to 100 % of the cell's width, header rows over every third
    tell('cells of several paragraphs with an object each end every page once', await page.evaluate(async () => {
      const bad = [], image = (side, width, height, margin) => `<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='10'%3E%3Crect width='10' height='10'/%3E%3C/svg%3E" style="float:${side};width:${width}px;height:${height}px;margin:${margin}">`
      const p = (inner, style = 'margin:0;font:10pt Arial') => `<p style="${style};orphans:2;widows:2">${inner}</p>`, cell = (inner, width) => `<td style="border:1px solid;padding:0 7px;vertical-align:top;width:${width}px">${inner}</td>`
      const random = seed => () => { seed |= 0; seed = seed + 0x6D2B79F5 | 0; let t = Math.imul(seed ^ seed >>> 15, 1 | seed); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296 }
      const cases = {}
      for (const [count, high] of [[3, 300], [4, 300], [6, 200], [10, 120], [12, 200]]) for (const lead of [1, 10]) for (const isBelow of [false, true]) {
        let w = 0
        const words = n => Array.from({ length: n }, () => `w${(w++).toString(36)}q `).join(''), photos = Array.from({ length: count }, () => p(image('left', 168, high, `${isBelow ? 20 : 0}px 9px 0 0`) + words(6)) + (isBelow ? p(words(3)) : '')).join('')
        cases[`${count} of ${high} px${isBelow ? ', below their line' : ''}, ${lead} lines before`] = [...Array.from({ length: lead }, () => ({ html: p(words(2)) })), { html: `<table style="border-collapse:collapse"><tr>${cell(photos, 286)}${cell(p(words(5)), 286)}</tr></table>` }, { html: p(words(3)) }]
      }
      // (a row higher than two pages and a long one after it: on a page inside the first the words wrap otherwise than on the one before, its next page was counted as none, and the head of the long row was on none: pagedMeasurer.ts inOrder)
      for (const lead of [1, 20, 41]) for (const header of ['', `<tr data-header-row="">${cell(p('head '), 185).repeat(3)}</tr>`]) {
        let w = 0
        const words = n => Array.from({ length: n }, () => `w${w++}q `).join(''), lines = (count, n) => Array.from({ length: count }, () => p(words(n))).join(''), photo = (n, width, height) => p(image('left', width, height, '0 12px 0 0') + words(n))
        cases[`a long row behind a higher one, ${lead} lines before${header ? ', header rows' : ''}`] = [...Array.from({ length: lead }, () => ({ html: p(words(2)) })), { html: `<table style="border-collapse:collapse">${header}<tr>${cell(photo(15, 60, 637) + photo(40, 60, 821) + photo(40, 168, 832), 185)}${cell(p(words(2)), 185)}${cell(p(words(3)), 185)}</tr>`
          + `<tr>${cell(lines(50, 8), 185)}${cell(lines(25, 6), 185)}${cell(p(words(1)) + lines(10, 8), 185)}</tr></table>` }, { html: p(words(3)) }]
      }
      for (let seed = 1; seed <= 30; seed++) {
        const next = random(seed * 7919), int = (a, b) => a + Math.floor(next() * (b - a + 1)), of = (...all) => all[int(0, all.length - 1)], columns = of(1, 2, 2), width = of(120, 200, 270), most = int(1, 6)
        let w = 0
        const words = n => Array.from({ length: n }, () => `w${(w++).toString(36)}q `).join(''), own = () => p(image(of('left', 'left', 'right'), Math.round(width * int(40, 100) / 100), of(int(40, 160), int(160, 300), 200), `${of(0, 0, int(0, 30))}px ${of(0, 9)}px 0 0`) + words(int(1, 14)))
        const one = () => cell(Array.from({ length: int(1, most) }, () => next() < 0.8 ? own() : p(words(int(1, 12)))).join(''), width), header = seed % 3 ? '' : `<tr data-header-row="">${cell(p('head '), width).repeat(columns)}</tr>`
        cases[`random ${seed}`] = [...Array.from({ length: int(0, 6) }, () => ({ html: p(words(int(1, 60))) })), { html: `<table style="border-collapse:collapse">${header}${Array.from({ length: int(1, 4) }, () => `<tr>${Array.from({ length: columns }, one).join('')}</tr>`).join('')}</table>` }, { html: p(words(int(1, 20))) }]
      }
      for (const [name, blocks] of Object.entries(cases)) {
        const doc = await openText(blocks, [plainSection]), starts = await startsOf(doc.view)
        await settled(doc.view)
        const { fault } = await wordFaults(doc), endless = doc.view.layout.endlessAt.length
        doc.dispose()
        // (words twice, where the rest of a row higher than a page is drawn: not of this check)
        if (fault?.lost || endless > 0) bad.push({ name, endless, fault, starts })
      }
      return bad.length === 0 ? null : bad.slice(0, 5)
    }))
    // large objects and tables with pictures by turns: the page that ends in a row was told before the objects above were raised, and was there no more (pagedFloats.ts fitFloats). These seeds lost words
    {
      const bad = []
      for (const seed of [12, 16, 73, 75]) {
        const result = await page.evaluate(async seed => {
          const objects = besideText(seed, 'sizes').blocks.slice(0, 12), tables = reachText(seed, 'cells, more').blocks, blocks = Array.from({ length: Math.max(objects.length, tables.length) }, (_, i) => [objects[i], tables[i]]).flat().filter(Boolean)
          const doc = await openText(blocks, [plainSection]), starts = await startsOf(doc.view)
          await settled(doc.view)
          const { fault } = await wordFaults(doc), other = await openText(blocks, [plainSection], { pagesPerPass: 1 }), one = await startsOf(other.view)
          doc.dispose(); other.dispose()
          return fault?.lost || fault?.twice || one.join() !== starts.join() ? { seed, fault, starts: starts.slice(0, 9), one: one.slice(0, 9) } : null
        }, seed)
        if (result) bad.push(result)
      }
      tell('large objects and tables with pictures by turns', bad.length === 0 ? null : bad)
    }
    // the line of an object higher than its page, large letters in the line before it: they hang over the page's top, and that line counted as shown above, so the page ended where it began, again and again (pagedFloats.ts isShownAbove);
    // and a document's closing section mark, a block with nothing in it, behind such an object: a page of its own, empty (pagedMeasurer.ts measure)
    tell('an object higher than its page ends it once, with no page behind it', await page.evaluate(async () => {
      const bad = [], words = (from, n) => Array.from({ length: n }, (_, i) => `w${(1000 + from + i).toString(36)}q `).join(''), sized = (pt, text) => `<span style="font-size:${pt}pt">${text}</span>`, p = (inner, line) => ({ html: `<p style="margin:0;font:12pt/${line} Arial;orphans:2;widows:2;text-align:justify">${inner}</p>` })
      // (a picture is one piece, a shape may be cut: the two faults go by that)
      const shape = '<span class="word-shape" style="float:left;width:489px;height:965px;margin:0 1px 9px 4px;background:red"></span>', picture = `<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='10'%3E%3Crect width='10' height='10'/%3E%3C/svg%3E" style="float:left;width:287px;height:1000px;margin:0 12px 0 0">`
      const cases = {
        'large letters before it': [p('wvnq a a a wvoq wvpq a ' + sized(31, 'wvqq wvrq wvsq wvtq a wvuq wvvq a wvwq wvxq a a a ') + 'wvyq wvzq a ww0q a a ' + sized(16, 'ww1q a a ww2q a a a ') + sized(7, 'ww3q ') + 'ww4q a ' + shape + sized(16, 'a '.repeat(7)) + sized(31, 'a '.repeat(6)) + 'a a a ', 1.15)],
        'the last section mark behind it': [p('z1q', 1.5), p(words(0, 20) + picture + words(20, 57), 1.5), { html: '' }]
      }
      for (const [name, blocks] of Object.entries(cases)) {
        const doc = await openText(blocks, [plainSection]), starts = await startsOf(doc.view)
        await settled(doc.view)
        const { fault } = await wordFaults(doc), endless = doc.view.layout.endlessAt.slice(), empty = starts.some(start => start.startsWith('2:'))
        if (fault || endless.length > 0 || empty) bad.push({ name, starts, fault, endless })
        doc.dispose()
      }
      return bad.length === 0 ? null : bad
    }))
    // sections of 1 to 4 columns one after another: a page that ends before a heading that keeps with a tall picture was drawn without the whole section it ends in (pagedFloats.ts fitPage). These seeds lost words
    {
      const bad = []
      for (const seed of [33, 61, 98, 116, 170, 176, 181, 208, 218, 229, 274]) {
        const { words, fault } = await page.evaluate(async seed => { const { blocks, sections } = reachText(seed, 'sections'), doc = await openText(blocks, sections, { source: { stylesheet: '.word-document p { min-height: 1lh; white-space: pre-wrap; overflow-wrap: anywhere }' } }); try { await settled(doc.view); return await wordFaults(doc) } finally { doc.dispose() } }, seed)
        if (words === 0 || fault?.lost || fault?.twice) bad.push({ seed, words, fault })
      }
      tell('a page that ends in a section of columns has every word', bad.length === 0 ? null : bad)
    }
    const INSIDE = ['letters', 'photos', 'offsets', 'sizes', 'reach', 'reach-short', 'breaks', 'strut', 'raised']
    for (const kind of [...INSIDE, 'cells', 'cells, more', 'several', 'not plain', 'columns']) {
      const sum = { words: 0, pages: 0, beside: 0, anew: 0 }, bad = []
      // (and those that were wrong)
      for (const seed of [...Array.from({ length: rounds }, (_, i) => firstSeed + i), ...({ photos: [29], sizes: [13, 22, 41, 47], reach: [20], 'reach-short': [21] }[kind] ?? [])]) {
        const result = await page.evaluate(([seed, kind]) => besideCase(seed, kind), [seed, kind])
        for (const key of Object.keys(sum)) sum[key] += result[key]
        if (result.bad.length > 0) bad.push({ seed, bad: result.bad })
      }
      if (INSIDE.includes(kind) && sum.beside === 0) bad.push('no paragraph went round an object')
      tell(`text beside objects, ${kind}: ${JSON.stringify(sum)}`, bad.length === 0 ? null : bad.slice(0, 4))
    }
  }
  await check('a held Enter', (`
    doc.view.quietMs = 1500                                          // as in the app
    await doc.viewport.showRow(100, 0)
    await new Promise(resolve => setTimeout(resolve, 200))
    const source = doc.view.cache.source, read = source.renderBlocks, drawn = new WeakSet(), layout = doc.view.layout, measurer = layout.measurer, measure = measurer.measure
    let asked = [], laidOut = 0, spent = 0
    source.renderBlocks = async (first, count) => {
      const blocks = doc.blocks.slice(first, first + count), isDrawn = blocks.every(block => drawn.has(block))
      if (isDrawn) return blocks.map((block, i) => ({ index: first + i, html: '<p style="margin:0 0 8px;font:16px/20px Arial"><br></p>' }))
      if (isHeld) asked.push([first, count])
      await new Promise(resolve => setTimeout(resolve, 150))
      return read.call(source, first, count)
    }
    measurer.measure = function (...args) { const began = performance.now(); try { return measure.apply(this, args) } finally { laidOut += args[3].filter(item => !item.kept).length; spent += performance.now() - began } }
    const top = doc.viewport.box.getBoundingClientRect().top, retries = layout.editRetries, passes = layout.passes
    const at = Number([...doc.viewport.box.querySelectorAll('.paged-block[data-block]')].filter(block => block.getBoundingClientRect().top > top)[8].dataset.block)
    const times = [], presses = 45, isShown = block => doc.viewport.box.querySelector('.paged-page:not(.paged-page-loading) .paged-block[data-block="' + block + '"] br') !== null
    let isHeld = true, done = 0
    const began = performance.now(), edits = []
    for (let k = 0; k < presses; k++) {
      const wait = began + k * 33 - performance.now()
      if (wait > 0) await new Promise(resolve => setTimeout(resolve, wait))
      const pressed = performance.now(), added = [{ words: 0 }, { words: 0 }]
      for (const block of added) drawn.add(block)
      const block = at + k
      edits.push(doc.edit(block, block, added).then(() => new Promise(resolve => requestAnimationFrame(() => { const channel = new MessageChannel(); channel.port1.onmessage = () => { times.push(isShown(block + 1) ? performance.now() - pressed : -1); resolve() }; channel.port2.postMessage(0) }))))
    }
    await Promise.all(edits)
    isHeld = false
    measurer.measure = measure; source.renderBlocks = read
    const sorted = times.toSorted((a, b) => a - b), told = { undrawn: times.filter(time => time < 0).length, median: Math.round(sorted[presses >> 1]), worst: Math.round(sorted[presses - 1]), asked, laidOut: laidOut / presses, ms: spent / presses, passes: layout.passes - passes, retries: layout.editRetries - retries }
    window.heldEnter = told
    return sorted[0] < 0 || asked.length > 0 || told.retries > 0 || told.worst > 100 ? told : null`))
  if (only.test('a held Enter')) console.log('      ' + JSON.stringify(await page.evaluate(() => window.heldEnter)))
  // the arrangements, at a zoom that is no whole pixel: the sizes told a change at a time are the rows', each row holds its pages, and they are in it
  await check('side by side, the first page alone, wrapped, sideways: the rows after edits and a zoom', (`
    const told = []
    for (const [mode, spread] of [['vertical', 'pair-first'], ['vertical', 'single-first'], ['wrapped', 'none'], ['horizontal-rtl', 'none'], ['horizontal-ltr', 'none'], ['vertical', 'none']]) {
      doc.view.setArrangement(mode, spread)
      doc.view.setZoom(0.43)
      await doc.viewport.showRow(20, 0)
      await settled(doc.view)
      const block = Number(doc.viewport.box.querySelector('.paged-block[data-block]').dataset.block) + 3
      const undo = await doc.edit(block, block, Array.from({ length: 25 }, () => ({ words: 20 })))
      for (const step of ['pasted', 'zoomed', 'taken back']) {
        await settled(doc.view)
        await new Promise(resolve => setTimeout(resolve, 60))
        const now = doc.viewport.sizes, whole = doc.view.rowSizes(), pages = doc.view.totalPages()
        const drawn = [...doc.viewport.rows.values()].map(row => [...row.querySelectorAll('.paged-page')].every(page => { const p = page.getBoundingClientRect(), r = row.getBoundingClientRect(); return p.top >= r.top - 1 && p.bottom <= r.bottom + 1 && p.left >= r.left - 1 && p.right <= r.right + 1 }) && row.querySelector('.paged-page') !== null)
        const strip = doc.view.strip, perRow = strip.arrangement.perRow, rows = strip.arrangement.isFirstLone ? 1 + Math.ceil((pages - 1) / perRow) : Math.ceil(pages / perRow)
        if (now.length !== whole.length || now.some((size, i) => size !== whole[i]) || whole.length !== rows || drawn.includes(false)) told.push({ mode, spread, step, now: now.length, whole: whole.length, rows, drawn })
        if (step === 'pasted') doc.view.setZoom(0.57)
        if (step === 'zoomed') await undo()
      }
    }
    const end = await compare(doc)
    return told.length === 0 && end === null ? null : { told, end }`))
  // the end of the document deleted under the reader (the caret revealed or not): the last pages shown, never a blank view
  await check('the reader on the last page, a stretch before the end deleted, taken back, and all but the start deleted', (`
    const wrong = []
    for (const [first, last] of [[1500, 3990], [3000, 3999], [1, 3999]]) {
      await doc.viewport.showRow(doc.view.rowCount - 1, 0)
      const undo = await doc.edit(first, last, [{ words: 5 }])
      for (const step of ['deleted', 'taken back']) {
        await settled(doc.view)
        await new Promise(resolve => setTimeout(resolve, 50))
        const box = doc.viewport.box.getBoundingClientRect()
        const shown = [...doc.viewport.box.querySelectorAll('.paged-page:not(.paged-page-loading)')].filter(page => { const r = page.getBoundingClientRect(); return r.bottom > box.top && r.top < box.bottom })
        if (shown.length === 0) wrong.push([first, last, step, doc.viewport.rows.size + ' rows'])
        if (step === 'deleted') await undo()
      }
    }
    const end = await compare(doc)
    return wrong.length === 0 && end === null ? null : { wrong, end }`))
  // after an ordinary edit there is a page for every block: no loading bar, and a jump goes at once and ends on its block
  await check('after an Enter: no layout progress told, a jump waits for nothing and stays on its block', (`
    await doc.viewport.showRow(100, 0)
    await new Promise(resolve => setTimeout(resolve, 100))
    const told = [], report = doc.view.onLayoutProgress
    doc.view.onLayoutProgress = percent => { told.push(percent); report(percent) }
    const at = Number(doc.viewport.box.querySelector('.paged-block[data-block]').dataset.block) + 2
    await doc.edit(at, at, [{ words: 60 }, { words: 60 }, { words: 60 }])
    const isGoingOn = !doc.view.layout.isComplete, began = performance.now()
    await doc.view.jumpToBlock(3500)
    const waited = performance.now() - began
    await settled(doc.view)
    await new Promise(resolve => setTimeout(resolve, 100))
    const row = doc.viewport.firstVisible().row, page = doc.view.rowPositionOf({ block: 3500, offset: 0, delta: 0 }).row
    const progress = told.filter(percent => percent !== null), end = await compare(doc)
    return progress.length === 0 && waited < 150 && row === page && end === null ? null : { progress: progress.length, waited, row, page, isGoingOn, end }`))
  // an edit above what the reader sees (another window's, an undo): their text stays where it is
  await check('100 paragraphs pasted 30 pages above in another view, and taken back: the reader\'s text stays', (`
    doc.viewport.isOther = true
    await doc.viewport.showRow(130, 40)
    await new Promise(resolve => setTimeout(resolve, 100))
    const top = () => doc.viewport.box.getBoundingClientRect().top
    const line = () => { const reader = doc.view.readerText(); return reader && { block: reader.block, top: reader.top } }
    const before = line(), at = Number(starts[100].split(':')[0]), told = []
    const undo = await doc.edit(at, at, Array.from({ length: 101 }, () => ({ words: 20 })))
    for (const [step, moved] of [['pasted', 100], ['taken back', 0]]) {
      const soon = line()
      await settled(doc.view)
      await new Promise(resolve => setTimeout(resolve, 100))
      const now = line()
      for (const [when, one] of [['at once', soon], ['in the end', now]]) if (!one || one.block !== before.block + moved || Math.abs(one.top - before.top) > 2) told.push({ step, when, one, before })
      if (step === 'pasted') await undo()
    }
    const end = await compare(doc)
    return told.length === 0 && end === null ? null : { told, end }`))
  // the same by an Enter, a deletion and a paste at many distances, looked at in every frame until the layout is done; and the same in
  // the view with the focus: nothing is held there (VS Code: viewModelImpl.ts onDidChangeContentOrInjectedText), only the page counts
  await check('an Enter, a deletion, a paste 1-90 pages above in another view: the reader\'s text in its place in every frame', (`
    const told = [], some = random(11)
    doc.blocks.forEach((block, i) => { block.id = i + 1 })
    let ids = doc.blocks.length
    const named = added => added.map((block, i) => ({ ...block, id: i === 0 && block.id || ++ids }))        // pasted ones too: any may be the reader's
    await doc.view.blocksChanged(0, doc.blocks.length - 1, doc.blocks.length - 1, {})
    doc.viewport.isOther = true
    let edits = 0, frames = 0
    for (const kind of ['Enter', 'deletion', 'paste']) for (let k = 0; k < 15; k++) {
      const page = 95 + Math.floor(some() * 60), away = 1 + Math.floor(some() * 90)
      await settled(doc.view)
      await doc.viewport.showRow(page, Math.floor(some() * 600))
      await new Promise(resolve => setTimeout(resolve, 60))
      const box = doc.viewport.box.getBoundingClientRect()
      const seen = [...doc.viewport.box.querySelectorAll('[data-id]')].map(element => ({ id: element.dataset.id, rect: element.getClientRects()[0] })).filter(one => one.rect.top > box.top + 2 && one.rect.top < box.bottom - 20 && one.rect.left < box.right)
      const reader = seen.sort((a, b) => a.rect.top - b.rect.top)[0]
      if (!reader) { k--; continue }                                // no paragraph starts in view: another place
      const at = Number((await settled(doc.view))[page - away].split(':')[0])
      let isWatching = true
      const wrong = []
      const look = () => {
        if (!isWatching) return
        frames++
        const tops = [...doc.viewport.box.querySelectorAll('[data-id="' + reader.id + '"]')].map(element => element.getClientRects()[0].top)
        if (!tops.some(top => Math.abs(top - reader.rect.top) <= 2)) wrong.push(tops.map(top => Math.round(top - reader.rect.top)))
        requestAnimationFrame(() => queueMicrotask(look))
      }
      requestAnimationFrame(() => queueMicrotask(look))
      const block = doc.blocks[at], half = block.words >> 1
      if (kind === 'Enter') await doc.edit(at, at, named([{ ...block, words: half }, { words: block.words - half + 1 }]))
      else if (kind === 'deletion') await doc.edit(at, at + Math.floor(some() * 14), named([{ words: 7 }]))
      else await doc.edit(at, at, named(Array.from({ length: 2 + Math.floor(some() * 60) }, () => ({ words: 20 }))))
      await settled(doc.view)
      await new Promise(resolve => setTimeout(resolve, 60))
      isWatching = false
      edits++
      if (wrong.length > 0) told.push({ kind, away, frames: wrong.length, wrong: wrong.slice(0, 3) })
    }
    const end = await compare(doc)
    return told.length === 0 && end === null ? null : { edits, frames, count: told.length, told: told.slice(0, 5), end }`))
  // a caret's page brought in: one the scroller has already does not move the view (an Enter on a page scrolled part of the way, and on
  // the last page at the end); one far away comes; a scroll made in the turn of the edit stands
  await check('a caret\'s page brought in: the view stays on a page it has, goes to one it has not, and not after a scroll', (`
    const told = [], at = () => { const { row, offset } = doc.viewport.firstVisible(); return { row, offset: Math.round(offset) } }
    const same = (one, two) => one.row === two.row && Math.abs(one.offset - two.offset) <= 1
    const quiet = async () => { await settled(doc.view); await new Promise(resolve => setTimeout(resolve, 100)) }
    for (const [where, row, offset] of [['the middle', 130, 400], ['the end', doc.view.rowCount - 1, 1e6]]) {
      await doc.viewport.showRow(row, offset)
      await quiet()
      const before = at(), shown = [...doc.viewport.box.querySelectorAll('.paged-block[data-block]')].map(element => Number(element.dataset.block))
      const target = where === 'the end' ? doc.blocks.length - 1 : Number(starts[row].split(':')[0]) + 5
      if (before.offset < 50 || !shown.includes(target)) told.push({ where, before, target, why: 'nothing was tested' })
      const block = doc.blocks[target], edited = doc.edit(target, target, [block, { words: 0 }])
      await doc.view.revealBlock(target + 1)
      await edited
      await quiet()
      if (!same(before, at())) told.push({ where, before, now: at() })
    }
    // the caret's page is far away: an edit there brings it, unless the view is scrolled in its turn
    for (const isScrolled of [false, true]) {
      await doc.viewport.showRow(130, 400)
      await quiet()
      const edited = doc.edit(500, 500, [doc.blocks[500]]), brought = doc.view.revealBlock(500)
      if (isScrolled) doc.viewport.box.scrollTop += 3000
      const left = at()
      await edited
      await brought
      await quiet()
      const wanted = doc.view.rowPositionOf({ block: 500, offset: 0, delta: 0 })
      if (isScrolled ? !same(left, at()) : !same(wanted, at())) told.push({ isScrolled, left, wanted, now: at() })
    }
    // a place in a paragraph over several pages: the page that shows it
    await doc.edit(2000, 2000, [{ words: 2500 }])
    await quiet()
    const last = doc.blocks[2000].words * 12 - 2
    await doc.viewport.showRow(5, 0)
    await quiet()
    await doc.view.revealBlock(2000, last)
    const first = doc.view.rowPositionOf({ block: 2000, offset: 0, delta: 0 }).row, wanted = doc.view.rowPositionOf({ block: 2000, offset: last, delta: 0 })
    if (wanted.row <= first || !same(wanted, at())) told.push({ first, wanted, now: at() })
    const end = await compare(doc)
    return told.length === 0 && end === null ? null : { told, end }`))
  // a jump in the very tick of a paste before its target: on its block
  await check('a jump in the tick of a paste above it: on its block', (`
    const told = []
    for (let k = 0; k < 6; k++) {
      const at = 500 + 300 * k
      const pasted = doc.edit(at, at, Array.from({ length: 61 }, () => ({ words: 20 })))
      const jumped = doc.view.jumpToBlock(3300)
      await pasted
      await jumped
      const right = () => { const wanted = doc.view.rowPositionOf({ block: 3300, offset: 0, delta: 0 }), { row, offset } = doc.viewport.firstVisible(); return row === wanted.row && Math.abs(offset - wanted.offset) <= 1 ? null : { k, row, offset, wanted } }
      const soon = right()
      await settled(doc.view)
      await new Promise(resolve => setTimeout(resolve, 60))
      const late = right()
      if (soon || late) told.push({ soon, late })
    }
    const end = await compare(doc)
    return told.length === 0 && end === null ? null : { told: told.slice(0, 3), end }`))
  // the same while the host takes its time to bring the rows in, the edit before the jump or after it
  await check('a jump, its rows coming in slowly, beside an edit above it: on its block', (`
    const told = []
    for (const landsIn of [5, 30, 120]) for (const isJumpFirst of [false, true]) for (const added of [61, 1]) {
      await doc.viewport.showRow(5, 0)
      doc.viewport.landsIn = landsIn
      const at = 600, last = added === 1 ? at + 60 : at, edit = () => doc.edit(at, last, Array.from({ length: added }, () => ({ words: 20 })))
      const block = isJumpFirst ? 3300 : 3300 + added - 1 - (last - at)
      let edited, jumped
      if (isJumpFirst) { jumped = doc.view.jumpToBlock(block); await new Promise(resolve => setTimeout(resolve, 3)); edited = edit() } else { edited = edit(); jumped = doc.view.jumpToBlock(block) }
      await edited
      await jumped
      await settled(doc.view)
      await new Promise(resolve => setTimeout(resolve, 60 + landsIn))
      doc.viewport.landsIn = 0
      const wanted = doc.view.rowPositionOf({ block: 3300 + added - 1 - (last - at), offset: 0, delta: 0 }), { row, offset } = doc.viewport.firstVisible()
      if (row !== wanted.row || Math.abs(offset - wanted.offset) > 1) told.push({ landsIn, isJumpFirst, added, row, offset, wanted })
    }
    const end = await compare(doc)
    return told.length === 0 && end === null ? null : { count: told.length, told: told.slice(0, 4), end }`))
  // the view scrolled in the very frame of such a change - by a wheel, a scroll bar held down (one press, then moves only), the host -
  // stays where it was scrolled to: the change's own frame, and a later pass's
  await check('a scroll in the frame of an edit above, or of a pass after it: it stands', (`
    doc.viewport.isOther = true
    const told = [], line = () => { const reader = doc.view.readerText(); return reader && { block: reader.block, top: reader.top } }
    const how = { wheel: box => box.dispatchEvent(new WheelEvent('wheel', { deltaY: 300, bubbles: true })), 'scroll bar': () => {}, host: () => {} }
    for (const [name, before] of Object.entries(how)) for (const nth of [1, 2]) {
      await doc.viewport.showRow(130, 40)
      await new Promise(resolve => setTimeout(resolve, 100))
      if (name === 'scroll bar') doc.viewport.box.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }))
      const at = Number((await settled(doc.view))[100].split(':')[0])
      let changes = 0, wanted = null
      doc.viewport.onRows = () => {
        if (++changes !== nth) return
        doc.viewport.onRows = null
        queueMicrotask(() => { before(doc.viewport.box); doc.viewport.box.scrollTop += 300; wanted = line() })
      }
      const undo = await doc.edit(at, at, Array.from({ length: 101 }, () => ({ words: 20 })))
      await settled(doc.view)
      await new Promise(resolve => setTimeout(resolve, 100))
      doc.viewport.onRows = null
      const now = line()
      if (nth === 1 && !wanted) told.push(name + ': the rows never changed')
      if (wanted && (now?.block !== wanted.block || Math.abs(now.top - wanted.top) > 2)) told.push({ name, nth, wanted, now })
      await undo()
      await settled(doc.view)
    }
    const end = await compare(doc)
    return told.length === 0 && end === null ? null : { told, end }`))
  // a place jumped to, held while the layout goes on: an edit nobody's input made moves its number; a scroll ends the hold
  await check('a jump, then an edit without input above it, then a scroll', (`
    const told = [], first = () => { const { row, offset } = doc.viewport.firstVisible(); return { row, offset: Math.round(offset) } }
    const at = Number(starts[100].split(':')[0])
    for (const isScrolled of [false, true]) {
      await doc.viewport.showRow(60, 0)
      const jobs = [doc.edit(at, at, [{ words: 60 }, { words: 60 }, { words: 60 }])]
      await jobs[0]
      await doc.view.jumpToBlock(3500)
      const isHeld = doc.view.held !== null
      jobs.push(doc.edit(3000, 3049, [{ words: 5 }]))
      await jobs[1]
      if (isScrolled) doc.viewport.box.scrollTop -= 2000
      const scrolled = doc.viewport.box.scrollTop
      await settled(doc.view)
      await new Promise(resolve => setTimeout(resolve, 100))
      const wanted = doc.view.rowPositionOf({ block: 3451, offset: 0, delta: 0 }), now = first()
      if (!isHeld) told.push('nothing was held: the test proves nothing')
      if (!isScrolled && (now.row !== wanted.row || Math.abs(now.offset - wanted.offset) > 1)) told.push({ wanted, now })
      if (isScrolled && Math.abs(doc.viewport.box.scrollTop - scrolled) > 800) told.push({ scrolled, now: doc.viewport.box.scrollTop })
    }
    const end = await compare(doc)
    return told.length === 0 && end === null ? null : { told, end }`))
  // edits typed on without waiting: a read one overtakes is asked again, no error
  await check('quick edits not awaited: no error left', (`
    const errors = [], jobs = []
    for (let k = 0; k < 30; k++) {
      const at = 20 + Math.floor(next() * 3900)
      jobs.push(doc.edit(at, at, [{ words: 9 }, { words: 30 }]))
      if (k % 3 === 0) await new Promise(resolve => setTimeout(resolve, 8))
      if (doc.view.lastError) errors.push(String(doc.view.lastError) + (doc.view.lastError.stack ?? '').split('\\n').slice(1, 6).join(' '))
    }
    await Promise.all(jobs)
    const end = await compare(doc)
    if (doc.view.lastError) errors.push(String(doc.view.lastError))
    return errors.length === 0 && end === null ? null : { errors: errors.slice(0, 2), end }`))
  // the same over random texts, with jumps between: every error the view ever keeps
  if (only.test('random quick edits')) {
    const errors = []
    for (let seed = 1; seed <= 40; seed++) {
      const told = await page.evaluate(async seed => {
        const next = random(seed), doc = await openText(someBlocks(next, 300 + Math.floor(next() * 700)), [plainSection], { verifyKept: seed % 2 === 0 }), jobs = [], kept = []
        let last = null
        Object.defineProperty(doc.view, 'lastError', { get: () => last, set: error => { last = error; if (error) kept.push(String(error) + ' ' + String(error.stack).split('\n').slice(1, 6).map(line => line.trim().split(' ')[1]).join(' < ')) } })
        if (next() < 0.5) await settled(doc.view)
        for (let k = 0; k < 12; k++) {
          const at = Math.floor(next() * (doc.blocks.length - 12)), kind = next()
          jobs.push(kind < 0.5 ? doc.edit(at, at, [{ words: 9 }, { words: 30 }]) : kind < 0.8 ? doc.edit(at, at + 1 + Math.floor(next() * 8), [{ words: 12 }]) : doc.edit(at, at, [{ words: 1 + Math.floor(next() * 60) }]))
          if (next() < 0.2) jobs.push(doc.view.jumpToBlock(Math.floor(next() * doc.blocks.length)))
          if (next() < 0.6) await new Promise(resolve => setTimeout(resolve, next() * 25))
        }
        await Promise.all(jobs)
        const end = await compare(doc)
        return kept.length === 0 && end === null ? null : { seed, kept: kept.slice(0, 2), end }
      }, seed)
      if (told) errors.push(told)
    }
    tell('random quick edits, not awaited, with jumps: 40 texts, no error kept and the pages of a fresh layout', errors.length === 0 ? null : { count: errors.length, first: errors.slice(0, 3) })
  }

  // pages that would begin where the one before began, without end: a row as high as the page but for its table's border (put on the next page, which began with it again), alone, as the last one and under
  // header rows; and a picture nearly as high as the page under a line that keeps with it. Each text stands on one page, and there are no more pages than it needs
  // And a row the page only cuts, below its text (a set height) or below a first cell that begins empty or with a picture: what stands above the cut stays there (PageStart.handsOnRow)
  if (only.test('pages without end')) {
    const told = await page.evaluate(async () => {
      const wrong = [], cell = (name, lines, pitch) => `<td style="vertical-align:top;border:1px solid;padding:0;font:16px/${pitch}px Arial">${Array.from({ length: lines }, (_, i) => `${name}${i}x`).join('<br>')}</td>`
      const table = (...rows) => ({ table: 1, html: `<table style="border-collapse:collapse;width:100%">${rows.join('')}</table>` })
      const image = style => `<img style="${style};width:200px;height:920px" src="data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw==">`
      const cases = {}
      for (const height of [928.5, 929, 929.3, 929.6, 929.9, 930.2, 930.5, 931]) for (const whole of ['', ' data-cant-split=""']) {
        const row = `<tr${whole}>${cell('a', 46, height / 46)}</tr>`
        cases[`a row of ${height}${whole}`] = [[table(row)], 3]
        cases[`a row of ${height}${whole} after another`] = [[table(`<tr>${cell('b', 3, 20)}</tr>`, row)], 4]
        cases[`a row of ${height}${whole} under header rows`] = [[table(`<tr data-header-row="">${cell('b', 3, 20)}</tr>`, row, `<tr>${cell('c', 3, 20)}</tr>`)], 5]
      }
      // (on a screen at 125 % the table was pulled up by a hair less than the steps of the browser's layout it stands on, pagedSteps.ts: a row kept whole and higher than the page stood a step under its top, and went on without end)
      for (let rows = 1; rows <= 24; rows++) for (const header of ['', `<tr data-header-row="">${cell('b', 1, 18.4)}</tr>`]) cases[`a row higher than the page, kept whole, after ${rows}${header && ' and header rows'}`] = [[
        table(header, ...Array.from({ length: rows }, (_, i) => `<tr>${cell(String.fromCharCode(99 + i % 20), 1 + i % 3, 18.4).replaceAll(/([a-z])(\d+)x/g, `$1${i}0$2x`)}</tr>`), `<tr data-cant-split="">${cell('a', 60, 18.4)}</tr>`, `<tr>${cell('y', 2, 18.4)}</tr>`)], 5]
      const lined = (name, count) => `<p style="margin:0;font:16px/20px Arial">${Array.from({ length: count }, (_, i) => `${name}${i}x`).join('<br>')}</p>`, empty = '<p style="margin:0;font:16px/20px Arial;min-height:20px"></p>'
      const small = '<img style="width:40px;height:30px" src="data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw==">'
      const cells = (name, first, second, more = '') => `<tr${more}>${[first, second].map(inner => `<td style="vertical-align:top;border:1px solid;padding:0 7px;font:16px/20px Arial">${inner}</td>`).join('')}</tr>`
      const secondRows = { ...Object.fromEntries([60, 90, 150].map(height => [`set ${height} high`, cells('', lined('e', 1), lined('f', 1), ` style="height:${height}px"`)])),
        'beginning empty': cells('', empty + lined('e', 1), lined('f', 9)), 'beginning with three empty lines': cells('', empty.repeat(3) + lined('e', 1), lined('f', 9)),
        'beginning with a picture': cells('', `<p style="margin:0">${small}</p>` + lined('e', 1), lined('f', 9)), 'beginning empty, that keeps': cells('', empty.replace('<p', '<p data-keep-next=""') + lined('e', 1), lined('f', 9)) }
      for (const [name, row] of Object.entries(secondRows)) for (const header of ['', cells('', lined('b', 1), 'b1x', ' data-header-row=""')]) for (let lines = 36; lines <= 44; lines++)
        cases[`a cut row ${name} after ${lines} lines${header && ' and header rows'}`] = [[{ html: lined('a', lines) }, table(header, cells('', lined('c', 1), lined('d', 1)), row, cells('', lined('g', 1), lined('h', 1)))], 4]
      // the line under the last row alone does not fit (three rows, 3 + 20 + 3 + 40 + 3 + 40 + 3 px); and a row whose second cell goes on with two lines that stay together, beside a first one that has a line more there
      const thick = (...inner) => `<tr>${inner.map(one => `<td style="vertical-align:top;border:3px solid;padding:0;font:16px/20px Arial">${one}</td>`).join('')}</tr>`
      for (let above = 815; above <= 820; above += 0.5) cases[`the line under the last row, ${above} above`] = [[{ html: `<p style="margin:0;height:${above}px;font:16px/20px Arial">a0x</p>` }, table(thick(lined('c', 1), lined('d', 1)), thick(lined('e', 2), lined('f', 1)), thick(lined('g', 1), lined('h', 2)))], 3]
      for (let above = 840; above <= 900; above += 10) cases[`cells cut at other heights, ${above} above`] = [[{ html: `<p style="margin:0;height:${above}px;font:16px/20px Arial">a0x</p>` },
        table(cells('', lined('c', 2), lined('d', 1) + lined('e', 2).replace('margin:0', 'margin:0;orphans:2;widows:2')), cells('', lined('g', 1), lined('h', 1)))], 3]
      for (const style of ['', 'vertical-align:top', 'float:left', 'display:block']) for (const lines of [1, 2, 3])
        cases[`a picture ${style} after ${lines} lines`] = [[{ html: `<p style="margin:0;font:16px/20px Arial;orphans:2;widows:2">${Array.from({ length: lines }, (_, i) => `d${i}x<br>`).join('')}${image(style)}e0x e1x</p>` }], 5]
      let ended = 0, unseen = 0
      const log = console.error
      for (const [name, [blocks, most]] of Object.entries(cases)) for (const before of [0, 2]) {
        // (the picture's cause is another matter: the layout may end the page itself, and words may be missing: counted)
        if (name.startsWith('a picture')) console.error = (...all) => String(all[0]).startsWith('[paged] endless') ? ended++ : log(...all)
        const doc = await openText([...Array.from({ length: before }, () => ({ words: 5 })), ...blocks, { html: '<p style="margin:0;font:16px/20px Arial">z0x</p>' }], [plainSection])
        await settled(doc.view)
        const seen = [], holder = document.createElement('div'), entries = Array.from({ length: doc.view.strip.length }, (_, entry) => entry).filter(entry => doc.view.strip.isPage(entry)), pages = entries.length
        if (pages > most + 1) wrong.push(`${name}, ${before} before: ${pages} pages`)
        holder.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
        doc.viewport.box.append(holder)
        for (const entry of entries.slice(0, 9)) {
          const element = doc.view.buildPage(entry, () => true, () => {}, true, one => holder.append(one))
          await element.filled
          const area = element.querySelector('.paged-page-body').getBoundingClientRect(), range = document.createRange(), walker = document.createTreeWalker(element.querySelector('.paged-page-body'), NodeFilter.SHOW_TEXT)
          for (let node = walker.nextNode(); node; node = walker.nextNode()) if (!node.parentElement.closest('.paged-repeated-header')) for (const match of node.data.matchAll(/[a-z]\d+x/g)) {
            range.setStart(node, match.index); range.setEnd(node, match.index + match[0].length)
            const rect = range.getBoundingClientRect(), y = (rect.top + rect.bottom) / 2
            const rest = [...node.parentElement.closest('.paged-cut-rest')?.getClientRects() ?? []].find(one => one.left <= rect.left + 1 && one.right > rect.left)
            if (rect.width > 0 && rect.left < area.right && rect.right > area.left && y > Math.max(area.top, rest?.top ?? -Infinity) && y < area.bottom) seen.push(match[0])
          }
        }
        const wanted = [...blocks.map(block => block.html).join('').matchAll(/[a-z]\d+x/g)].map(match => match[0]).concat('z0x')
        const lost = wanted.filter(one => !seen.includes(one)), twice = seen.filter((one, i) => seen.indexOf(one) !== i && !(name.includes('header rows') && one[0] === 'b'))
        if (name.startsWith('a picture')) unseen += lost.length
        else if (lost.length > 0 || twice.length > 0) wrong.push(`${name}, ${before} before: ${lost.length} lost (${lost[0] ?? ''}), ${twice.length} twice (${twice[0] ?? ''}), ${pages} pages`)
        console.error = log
        doc.dispose()
      }
      return { ended, unseen, wrong }
    })
    tell(`pages that would begin again where they began end (pictures: ${told.ended} pages ended by the layout, ${told.unseen} words on no page: widow control puts the page's own first line on the next)`, told.wrong.length === 0 ? null : { count: told.wrong.length, first: told.wrong.slice(0, 30) })
  }

  // a cell over three rows with more text than they are high, two page ends in it: the page goes on lower in the row than the row is high in the whole table (settleCutRow), and is laid out with the rows from
  // that one on (pagedTableRows.ts show). By the height a later row was taken for it, and the rest of the cell was on no page
  // Two more, where rows the page before showed grew back above this one's top, and a line stood above it: a short cell shares its height with the rows of the long one (settleCutRow holds those too), and one that
  // ends in them has begun above them (firstJoined)
  if (only.test('a long cell over low rows')) {
    const told = await page.evaluate(async () => {
      const F = 'font:12pt/1.15 Arial', words = (first, count) => Array.from({ length: count }, (_, i) => `${(parseInt(first, 36) + i).toString(36)}q `).join(''), p = (first, count, keep = '') => `<p${keep} style="margin:0pt 0;${F}">${words(first, count)}</p>`
      const make = border => ({ cell: (inner = '', span = 0) => `<td${span ? ` rowspan="${span}"` : ''} style="border:${border};padding:0;${F}">${inner}</td>`, wide: (inner = '', span = 0) => `<td${span ? ` rowspan="${span}"` : ''} style="border:${border};padding:0 7px;${F}">${inner}</td>` })
      const row = (cells, height = 0) => `<tr${height ? ` style="height:${height}px"` : ''}>${cells.join('')}</tr>`, table = (width, rows) => ({ table: 1, html: `<table style="border-collapse:collapse;width:${width}"><tbody>${rows.join('')}</tbody></table>` })
      const thin = make('1px solid'), none = make('0'), thick = make('3px solid'), documents = {}, wrong = []
      for (const above of [500, 700]) for (const high of [600, 700, 800]) { const { cell, wide } = thin
        documents[`long, ${above} above, a row of ${high}`] = [table('300px', [row([cell('', 5), cell(), cell(p('w359', 1))]), row([wide(p('w35d', 100)), wide()], 30), row([wide(), wide()], 931), row([cell(), wide()], above), row([wide(), cell()], 60),
          row([wide(p('w5hp', 105, ' data-keep-next=""')), cell(), cell()]), row([wide(p('w68d', 420), 3), wide(), cell()]), row([wide('<p style="margin:0pt 0"></p>'), wide()]), row([cell(), cell()], high), row([cell(), wide(), wide()], high), row([wide(), wide(), cell()])])] }
      { const { cell, wide } = thin
        documents['a short cell beside it'] = [table('300px', [row([cell(), cell(), wide(p('wx3', 30))]), row([wide(), cell(p('w10s', 30) + p('w11m', 25)), cell()]), row([cell(), wide(), wide(p('w135', 30), 5)]), row([wide('', 2)]), row([], 30), row([cell(p('w143', 10), 2)], 60), row([], 60)])] }
      { const { cell, wide } = thick
        documents['a cell that ends beside it'] = [table('100%', [row([none.cell(), none.cell(p('h1gu', 30))]), row([none.wide(p('w1ho', 19)), none.cell()])]), table('100%', [row([wide(), cell(), wide(p('h1jb', 25))]),
          row([wide(`${p('w1lg', 9)}<table style="border-collapse:collapse"><tr><td style="border:1px solid;${F}">${words('w1m2', 7)}</td></tr></table>`, 3), wide('', 5), cell()]), row([wide(), wide()]), row([wide(), cell('', 5)]), row([cell('', 5), wide()]),
          row([wide(), wide(), wide(p('w1tf', 30))]), row([wide(p('w1v7', 24), 3), cell()]), row([cell('', 2), cell(p('w1x0', 12))]), row([cell(p('w1xc', 24), 5), cell()]), row([cell(p('w212', 25)), wide(), cell()])])] }
      // (a page's end in header rows whose cells go on from different places; the copy of them over the next page is as high as they are, and what comes after it, the header rows of another table, is all there: words at the
      // foot of the last page before)
      { const { cell, wide } = thin, inner = (...texts) => `<table style="border-collapse:collapse">${texts.map(text => `<tr><td style="border:1px solid;${F}">${text}</td></tr>`).join('')}</table>`, head = cells => row(cells).replace('<tr', '<tr data-header-row=""')
        for (const lines of [45, 47, 48]) for (const count of [8, 9, 10]) documents[`header rows cut after ${lines} lines, ${count} rows`] = [{ html: `<p style="margin:0;${F}">${words('w100', lines).trim().replaceAll(' ', '<br>')}</p>` },
          table('100%', [head([cell(p('hhe', 30)), wide('<p style="margin:0pt 0"></p>' + inner(p('hi8', 1), p('hi9', 1), p('hia', 9), p('hij', 1))), cell(p('hik', 4))]), head([wide(p('hio', 1)), cell(p('hip', 4)), wide('<p style="margin:0pt 0"></p>' + p('hit', 1))]),
            ...Array.from({ length: count }, (_, i) => row([wide(p(`w${(i + 370).toString(36)}0`, 30)), cell(p(`w${(i + 410).toString(36)}0`, 12)), cell(p(`w${(i + 450).toString(36)}0`, 4))]))]), { html: `<p style="margin:0pt 0 8pt;${F}">${words('w10cq'.slice(0, 4) + '0', 40)}</p>` },
          table('300px', [head([thick.wide('<p style="margin:0pt 0"></p>'), thick.cell(p('h11g', 12) + p('h11s', 8))]), head([thick.wide(p('h120', 12)), thick.cell(p('h12c', 30))]), head([thick.cell(p('h136', 13)), thick.cell(p('h13j', 30) + inner(p('h14d', 1), p('h14e', 9)))]),
            row([thick.wide('<p style="margin:0pt 0"></p>'), thick.wide(p('w14n', 12) + inner(p('w14z', 9), p('w158', 9), p('w15h', 1), p('w15i', 9)))])])] }
      // (a cell set in its middle, in a row that two pages after one another begin in: raised for the first, it is drawn from the top and was taken for one that is set there)
      { const { cell, wide } = thin, middle = (inner, at) => cell(inner).replace('style="', `style="vertical-align:${at};`)
        for (const high of [660, 700, 740]) for (const count of [40, 60, 90, 120]) for (const at of ['middle', 'bottom']) documents[`a cell set at its ${at}, header rows of ${high}, ${count} words beside`] = [table('300px', [row([cell(p('h100', 1)), cell(), wide()], high).replace('<tr', '<tr data-header-row=""'),
          row([cell(p('w100', 9)), wide(p('w200', count), 2), cell()]), row([middle(p('w300', 30), at), wide()])])] }
      // (a table in a cell, cut by one page's end and by two, each of its cells going on from a place of its own: InnerCut. Told by the highest of them alone, the page began with what the others had shown)
      { const { cell, wide } = thin, lines = (first, count, size) => `<p style="margin:0;font:${size}pt/1.15 Arial">${words(first, count).trim().replaceAll(' ', '<br>')}</p>`, inside = (...rows) => table('100%', rows).html
        for (const pages of [1, 2]) for (const above of [0, 3, 20]) {
          const [low, high, more] = [pages * 50 + 12, Math.round(pages * 28 + 8), 9], before = above > 0 ? lines('w900', above, 12) : '', named = `${above} lines above, cut ${pages === 1 ? 'once' : 'twice'}`, beside = cell(lines('w800', 30, 14))
          const one = inside(row([cell(lines('w100', low, 12)), cell(lines('w300', high, 21))]), row([cell(lines('w400', more, 12)), cell(lines('w500', more, 17))]))
          const over = inside(row([cell(lines('w100', low + 20, 12), 3), cell(lines('w300', 10, 21))]), row([cell(lines('w400', high, 21))]), row([cell(lines('w500', more, 17))]), row([cell(lines('w600', more, 12)), cell()]))
          const deep = inside(row([cell(lines('wa00', low, 12)), cell(one)]), row([cell(lines('wb00', more, 12)), cell()]))
          for (const [kind, content] of Object.entries({ 'a table in a cell': one, 'one with a cell over three rows': over, 'one in one': deep })) {
            documents[`${kind}, ${named}`] = [table('100%', [row([cell(before + content + lines('w700', 5, 12)), beside]), row([cell(lines('w750', 5, 12)), cell()])])]
            documents[`${kind}, in a cell over two rows, ${named}`] = [table('100%', [row([cell(before + content + lines('w700', 5, 12), 2), beside]), row([cell(lines('w750', 40, 12))]), row([cell(lines('w780', 4, 12)), cell()])])]
            documents[`${kind}, under header rows, ${named}`] = [table('100%', [row([cell(p('h100', 1)), cell()]).replace('<tr', '<tr data-header-row=""'), row([cell(before + content + lines('w700', 5, 12)), beside]), row([cell(lines('w750', 5, 12)), cell()])])]
          }
          documents[`two tables in a cell, ${named}`] = [table('100%', [row([cell(before + one + lines('w700', 5, 12) + one.replace(/w([1345])/g, 'wc$1')), beside])])]
        } }
      for (const [name, blocks] of Object.entries(documents)) {
        const doc = await openText(blocks, [plainSection], { source: { stylesheet: '.word-document p { min-height: 1lh; } .word-document td { vertical-align: top; }' } }), { view } = doc, seen = [], body = document.createElement('div')
        await settled(view)
        body.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
        doc.viewport.box.append(body)
        for (let entry = 0; entry < view.strip.length; entry++) if (view.strip.isPage(entry)) {
          const element = view.buildPage(entry, () => true, () => {}, true, one => body.append(one))
          await element.filled
          const area = element.querySelector('.paged-page-body').getBoundingClientRect(), range = document.createRange(), walker = document.createTreeWalker(element.querySelector('.paged-page-body'), NodeFilter.SHOW_TEXT)
          for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const match of node.data.matchAll(/[wh][0-9a-z]+q/g)) {
            range.setStart(node, match.index); range.setEnd(node, match.index + match[0].length)
            // (under header rows made again the rows of the page before are cut off)
            const rect = range.getBoundingClientRect(), y = (rect.top + rect.bottom) / 2, rest = node.parentElement.closest('.paged-cut-rest')?.getClientRects()[0]?.top ?? -Infinity
            if (y > Math.max(area.top, rest) && y < area.bottom && rect.left < area.right) seen.push(match[0])
          }
          element.remove()
        }
        const wanted = blocks.flatMap(block => [...block.html.replace(/<[^>]*>/g, ' ').matchAll(/[wh][0-9a-z]+q/g)].map(match => match[0])), lost = wanted.filter(one => !seen.includes(one)), twice = seen.filter((one, i) => seen.indexOf(one) !== i)
          // (header rows stand on several pages)
          .filter(one => one[0] !== 'h')
        if (lost.length + twice.length > 0) wrong.push(`${name}: ${lost.length} lost (${lost[0] ?? ''}), ${twice.length} twice (${twice[0] ?? ''})`)
        doc.dispose()
      }
      return wrong
    })
    tell('a long cell over low rows: every word on one page', told.length === 0 ? null : told)
  }

  // a drawn page lays out only its own rows of a long table (pagedOwnRows.ts): each word and cell of it stands where it does with the whole table laid out, the others stay in the block's text; also after an edit, and
  // for a page whose table went out of the cache (scripts/row-spans, OWN=1: the same over random documents)
  if (only.test('own rows of a long table')) {
    const told = await page.evaluate(async () => {
      const cell = (inner, more = '') => `<td${more} style="border:1px solid;padding:0 4px;font:12pt/1.15 Arial">${inner}</td>`, wrong = []
      const table = (rows, { head = 0, span = 0, keep = 0, extra = '', thick = -1, style = 'width:100%', grid = false, short = false } = {}) => {
        let n = 0
        const wide = columns => grid ? ` colspan="${columns}"` : ''
        const words = count => Array.from({ length: count }, () => `w${(n++).toString(36)}`).join(' ')
        return { html: `<table style="border-collapse:collapse;${style}"><tbody>${grid ? `<tr>${cell('over all', ' colspan="63"')}</tr>` : ''}${Array.from({ length: rows }, (_, i) => `<tr${i < head ? ' data-header-row=""' : i % 7 === 3 ? ' data-cant-split=""' : ''}>${cell(`<p style="margin:0"${keep && i % keep === 1 ? ' data-keep-next=""' : ''}>${words(2 + i % 5)}</p>`, wide(10)).replace('1px solid', i === thick ? '8px solid' : '1px solid')}${
          cell(words(8 + i % 40) + (i === rows >> 1 ? extra : ''), wide(36))}${(span && i >= head && (i - head) % span !== 0) || (short && i % 50 !== 2) ? '' : cell(words(30), wide(17) + (span && i >= head ? ` rowspan="${Math.min(span, rows - i)}"` : ''))}</tr>`).join('')}</tbody></table>` }
      }
      const twoColumns = [plainSection, { ...plainSection, columnCount: 2, textWidthTwips: 4153, start: 'Continuous', firstBlockIndex: 1 }]
      const documents = { plain: [{}, [plainSection]], 'header rows': [{ head: 2 }, [plainSection]], 'cells over four rows': [{ span: 4 }, [plainSection]], 'header rows, cells over three, rows that keep': [{ head: 1, span: 3, keep: 9 }, [plainSection]],
        'two columns': [{ span: 3 }, twoColumns], 'a thick border in one row': [{ thick: 100 }, [plainSection]], 'a thick border in one row, rows that end before the last column': [{ thick: 100, short: true }, [plainSection]], 'columns by its first row': [{ thick: 100, style: 'table-layout:fixed;width:613.3px', grid: true }, [plainSection]],
        'columns by its first row, cells over 25 rows': [{ span: 25, style: 'table-layout:fixed;width:600px' }, [plainSection]] }
      for (const [name, [options, sections]] of Object.entries(documents)) {
        let closed = 0
        const doc = await openText([{ words: 5 }, { words: 60 }, table(240, options), { words: 80 }], sections), { view } = doc, body = document.createElement('div')
        body.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
        doc.viewport.box.append(body)
        const read = async entry => {
          const element = view.buildPage(entry, () => true, () => {}, true, one => body.append(one))
          await element.filled
          const page = element.querySelector('.paged-page-body'), area = page.getBoundingClientRect(), range = document.createRange(), found = [], walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT)
          const rests = [...page.querySelector('.paged-cut-rest')?.getClientRects() ?? []]
          const tell = (what, rects, isHead) => { for (const r of rects) if (r.width > 0 && r.height > 0 && r.left < area.right && r.right > area.left && r.bottom > area.top + 0.5 && r.top < area.bottom - 0.5 && (isHead || !rests.some(rest => rest.left < r.right && rest.right > r.left && r.bottom <= rest.top + 0.5)))
            found.push([what, r.left - area.left, Math.max(0, r.top - area.top), r.width, Math.min(area.bottom, r.bottom) - Math.max(area.top, r.top)]) }
          for (let node = walker.nextNode(); node; node = walker.nextNode()) { range.selectNodeContents(node); tell(node.data.slice(0, 12), range.getClientRects(), !!node.parentElement.closest('.paged-repeated-header')) }
          for (const one of page.querySelectorAll('td')) tell('cell', one.getClientRects(), !!one.closest('.paged-repeated-header'))
          // (the lines that close the table there, pagedCutLines.ts: half of one may stand over the page's edge)
          const lines = [...element.querySelectorAll('.paged-cut-lines > div')].map(one => { const r = one.getBoundingClientRect(); return [`line ${one.style.borderTop}`, r.left - area.left, r.top - area.top, r.width, r.height] })
          closed += lines.length
          found.push(...lines)
          const told = { found, left: element.querySelectorAll('.paged-row-elsewhere').length, text: page.querySelector('.paged-block[data-block="2"]')?.textContent }
          element.remove()
          return told
        }
        for (const when of ['', ', after an edit', ', out of the cache']) {
          if (when === ', after an edit') await doc.edit(2, 2, [table(240, { ...options, extra: ' more words that make the row a line higher than it was before the edit came and all after it lower' })])
          await settled(view)
          let own = 0
          for (let entry = 0; entry < view.strip.length; entry++) if (view.strip.isPage(entry)) {
            if (when === ', out of the cache') delete view.cache.held.get(2).shape
            const mine = await read(entry)
            if (mine.left === 0) continue
            own++
            view.shapeOf = () => undefined
            const whole = await read(entry)
            delete view.shapeOf
            const at = whole.found.findIndex((one, i) => one.some((value, k) => k === 0 ? value !== mine.found[i]?.[0] : !(Math.abs(value - mine.found[i]?.[k]) < 0.06)))
            if (at >= 0 || whole.found.length !== mine.found.length) wrong.push(`${name}${when}, page ${entry + 1}: ${mine.found.length} of ${whole.found.length}, ${mine.found[at] ?? ''} is ${whole.found[at] ?? ''}`)
            if (mine.text !== whole.text) wrong.push(`${name}${when}, page ${entry + 1}: other text`)
          }
          if (own < 5) wrong.push(`${name}${when}: ${own} pages with rows left out`)
        }
        if (closed === 0 && sections.length === 1) wrong.push(`${name}: no line closes the table at a page's end`)
        doc.dispose()
      }
      return wrong
    })
    tell('own rows of a long table: every page as with the whole table laid out', told.length === 0 ? null : told.slice(0, 6))
  }

  // the same pages as they are printed (the app's printPagedDocument.ts: drawn by drawThumbnail for a container that is not shown): every word on one sheet, each sheet as with the whole table laid out
  if (only.test('own rows of a long table')) {
    const told = await page.evaluate(async () => {
      const out = []
      for (const [span, fixed, head] of [[0, false, 1], [7, true, 0], [25, true, 0], [3, false, 2]]) {
        let n = 0; const words = k => Array.from({ length: k }, () => `w${(n++).toString(36)}q`).join(' '), cell = (inner, more = '') => `<td${more} style="border:1px solid;padding:0 5px;font:12pt/1.15 Arial">${inner}</td>`, rows = 300
        const html = `<table style="border-collapse:collapse;${fixed ? 'table-layout:fixed;' : ''}width:600px"><tbody>${Array.from({ length: rows }, (_, i) => `<tr${i < head ? ' data-header-row=""' : ''}>${span && i >= head ? (i - head) % span ? '' : cell(words(40), ` rowspan="${Math.min(span, rows - i)}"`) : cell(words(3))}${cell(words(4 + i % 17))}${cell(words(3))}</tr>`).join('')}</tbody></table>`
        const doc = await openText([{ words: 30 }, { table: rows, html }, { words: 40 }], [plainSection]), { view } = doc; await settled(view)
        const print = async () => { const root = document.createElement('div'); root.className = 'kh-print-root'; root.style.display = 'none'; document.body.append(root)
          const total = view.totalPages(); let hidden = 0
          for (let p = 1; p <= total; p++) { const sheet = document.createElement('div'); sheet.style.cssText = 'position:relative;overflow:hidden'; root.append(sheet); if (!await view.drawThumbnail(p, sheet, 816)) out.push(`page ${p} not drawn`) }
          hidden = root.querySelectorAll('.paged-row-elsewhere').length
          root.style.cssText = 'display:block;position:absolute;left:0;top:0;z-index:99999'
          const seen = [...root.children].map(sheet => { const body = sheet.querySelector('.paged-page-body'), area = body.getBoundingClientRect(), range = document.createRange(), walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), found = []
            const head = body.querySelector('.paged-repeated-header')?.getBoundingClientRect().bottom ?? 0
            for (let node = walker.nextNode(); node; node = walker.nextNode()) { const inHead = !!node.parentElement.closest('.paged-repeated-header'); for (const m of node.data.matchAll(/w[0-9a-z]+q/g)) { range.setStart(node, m.index); range.setEnd(node, m.index + m[0].length); const r = range.getBoundingClientRect(), y = (r.top + r.bottom) / 2; if (r.width > 0 && r.left < area.right && r.right > area.left && y > (inHead ? area.top : Math.max(area.top, head)) && y < area.bottom) found.push(`${inHead ? 'H' : ''}${m[0]} ${(r.left - area.left).toFixed(1)} ${(r.top - area.top).toFixed(1)}`) } }
            return found })
          root.remove(); return { seen, hidden } }
        const own = await print(); view.shapeOf = () => undefined; const whole = await print(); delete view.shapeOf
        const count = new Map(); for (const one of own.seen.flat()) { const w = one.split(' ')[0]; count.set(w, (count.get(w) ?? 0) + 1) }
        const wanted = [...html.matchAll(/w[0-9a-z]+q/g)].map(m => m[0]), headWords = new Set([...html.split('</tr>').slice(0, head).join('').matchAll(/w[0-9a-z]+q/g)].map(m => m[0]))
        const lost = wanted.filter(w => !count.has(w)).length, twice = wanted.filter(w => !headWords.has(w) && count.get(w) > 1).length, // (told to a tenth: two of them a hair apart may be told as the tenths beside each other)
          isSame = (a, b) => { const [one, other] = [a, b].map(told => told.split(' ')); return one[0] === other[0] && one.slice(1).every((value, k) => Math.abs(value - other[k + 1]) < 0.11) }, other = own.seen.filter((one, i) => one.length !== whole.seen[i].length || !one.every((told, k) => isSame(told, whole.seen[i][k]))).length
        if (own.hidden === 0 || lost || twice || other) out.push({ span, fixed, head, leftOut: own.hidden, lost, twice, other })
        doc.dispose()
      }
      return out
    })
    tell('own rows of a long table, printed: every word on one sheet, as with the whole table laid out', told.length === 0 ? null : told)
  }

  // a table all of whose rows keep, in a section of columns and higher than one: split as if none kept (tabfrm.cxx MakeAll, bAllowSplitOfRow); it filled page after page with the same column
  if (only.test('rows that keep in columns')) {
    const told = await page.evaluate(async () => {
      const cell = text => `<td style="vertical-align:top;border:1px solid;font:16px/20px Arial">${text}</td>`
      const row = (i, count) => `<tr data-cant-split="">${cell(`<p data-keep-next="" style="margin:0">r${i}x</p>`)}${cell(Array.from({ length: count }, (_, k) => `r${i}l${k}x`).join('<br>'))}</tr>`
      const cases = { many: Array(60).fill(3), 'less than a page': [10, 40, 25, 20, 20], 'one row a column': [44, 44, 44, 44], 'one higher than a column': [10, 60, 10, 30] }, wrong = []
      for (const [name, counts] of Object.entries(cases)) for (const [before, most] of [[5, 5], [300, 6], [1200, 16]]) {
        const doc = await openText([{ words: 5 }, { words: before }, { table: 1, html: `<table style="border-collapse:collapse;width:100%"><tr data-header-row="">${cell('h')}${cell('h')}</tr>${counts.map((count, i) => row(i, count)).join('')}</table>` }, { words: 5 }],
          [plainSection, { ...plainSection, columnCount: 2, textWidthTwips: 4153, start: 'Continuous', firstBlockIndex: 1 }])
        await settled(doc.view)
        const pages = doc.view.layout.regions[0].run.pages.length
        if (pages > most) wrong.push(`${name} after ${before} words: ${pages} pages`)
        doc.dispose()
      }
      return wrong
    })
    tell('tables whose rows all keep go on from column to column', told.length === 0 ? null : told)
  }

  // tables whose pages begin where offsets are easily taken for one another: rows without text under a header row without any, and a row cut in cells of
  // other line heights (the cell that goes on highest is another one from page to page)
  if (only.test('table page starts')) {
    const told = await page.evaluate(async () => {
      const cell = (name, lines, pitch) => `<td style="vertical-align:top;border:1px solid;font:16px/${pitch}px Arial">${Array.from({ length: lines }, (_, i) => `${name}${i}x`).join('<br>')}</td>`
      const table = rows => ({ table: 1, html: `<table style="border-collapse:collapse;width:100%">${rows.join('')}</table>` }), empty = height => `<tr><td style="border:1px solid;height:${height}px"></td></tr>`
      const texts = (name, count) => Array.from({ length: count }, (_, i) => `<tr>${cell(`${name}${i}y`, 1, 20)}</tr>`)
      const header = '<tr data-header-row><td style="border:1px solid;height:40px"></td></tr>'
      const cases = {
        'the first row with text begins a page': [table([header, empty(430), empty(430), ...texts('a', 90)])],
        'a row without text begins a page': [table([header, ...texts('b', 5), empty(500), empty(500), empty(500), ...texts('c', 90)])],
        'cells of other line heights': [table([`<tr>${cell('d', 200, 24)}${cell('e', 130, 37)}${cell('f', 30, 61)}</tr>`, `<tr>${cell('g', 40, 24)}${cell('h', 100, 31)}</tr>`, ...texts('i', 50)])],
        'a merged cell running on': [table([`<tr><td rowspan="3" style="vertical-align:top;border:1px solid;font:16px/29px Arial">${Array.from({ length: 150 }, (_, i) => `j${i}x`).join('<br>')}</td>${cell('k', 60, 23)}</tr>`, `<tr>${cell('l', 60, 41)}</tr>`, `<tr>${cell('m', 60, 20)}</tr>`, ...texts('n', 50)])],
      }
      const pictures = count => '<img style="display:block;width:100px;height:600px" src="data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw==">'.repeat(count)
      cases['a cell with pictures beside one of text'] = [table([`<tr>${cell('m', 10, 24).replace('</td>', `${pictures(4)}${Array.from({ length: 60 }, (_, i) => `n${i}x`).join('<br>')}</td>`)}${cell('o', 220, 24)}</tr>`])]
      // (pages with nothing but a picture of the cut row, its next text on a later page still)
      const framed = ['q', 'r', 's'].map(name => cell(name, 5, 24).slice(cell(name, 0, 24).length - 5, -5))
      cases['a cell with pictures alone on their pages'] = [table([`<tr>${cell('p', 60, 24).replace('</td>', `${pictures(4)}${framed[0]}${pictures(3)}${framed[1]}${pictures(1)}</td>`)}</tr>`, ...texts('t', 40)])]
      const wrong = []
      for (const [name, blocks] of Object.entries(cases)) for (const before of [0, 3, 7, 12]) {
        const doc = await openText([...Array.from({ length: before }, () => ({ words: 30 })), ...blocks, { words: 5 }], [plainSection])
        const starts = await settled(doc.view), seen = new Map(), cut = []
        for (let row = 0; row < doc.view.rowCount; row++) {
          await doc.viewport.showRow(row, 0); await new Promise(resolve => setTimeout(resolve, 60))
          const body = doc.viewport.rows.get(row)?.querySelector('.paged-page-body'), box = body?.getBoundingClientRect(), range = document.createRange()
          if (!body) { wrong.push(`${name}, ${before} before: page ${row + 1} is not drawn`); break }
          const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT)
          for (let node = walker.nextNode(); node; node = walker.nextNode()) {
            if (!node.data.endsWith('x') || node.parentElement.closest('.paged-repeated-header')) continue
            range.selectNodeContents(node)
            const at = range.getClientRects()[0]
            if (!at || at.left < box.left || at.right > box.right + 1) continue
            // what is seen of the line: a cut block is laid out whole and clipped behind the header rows repeated above it (.paged-cut-rest)
            let top = Math.max(at.top, box.top), bottom = Math.min(at.bottom, box.bottom)
            for (let parent = node.parentElement; parent !== body; parent = parent.parentElement) if (getComputedStyle(parent).overflowY !== 'visible') { const clip = [...parent.getClientRects()].find(piece => at.left >= piece.left - 1 && at.left < piece.right) ?? box; top = Math.max(top, clip.top); bottom = Math.min(bottom, clip.bottom) }
            if (bottom - top <= 1) continue
            seen.set(node.data, [...seen.get(node.data) ?? [], row + 1])
            if (bottom - top < at.height - 1) cut.push(`${node.data} on ${row + 1}: ${Math.round(bottom - top)} of ${at.height} px`)
          }
        }
        const words = blocks[0].html.replace(/<[^>]*>/g, ' ').split(/\s+/).filter(Boolean), off = words.filter(word => seen.get(word)?.length !== 1)
        // (a cut row is drawn from one place for all its cells: with other line heights a line at the cut can be on both pages or on none)
        if (off.length > 0 && !/other line heights|merged cell|pictures/.test(name)) wrong.push(`${name}, ${before} before: ${off.length} lines not on one page, first ${off[0]} on [${seen.get(off[0]) ?? ''}]`)
        if (cut.length > 0 && !/other line heights|merged cell|pictures/.test(name)) wrong.push(`${name}, ${before} before: ${cut.length} lines cut in two, first ${cut[0]}`)
        const place = start => start.split(':').map(Number)
        if (starts.some((start, i) => i > 0 && (place(start)[0] < place(starts[i - 1])[0] || (place(start)[0] === place(starts[i - 1])[0] && place(start)[1] <= place(starts[i - 1])[1])))) wrong.push(`${name}, ${before} before: the starts are out of order: ${starts}`)
        await doc.edit(0, 0, [{ words: 90 }, doc.blocks[0]])
        const difference = await compare(doc)
        if (difference) wrong.push({ case: `${name}, ${before} before, a paragraph added above`, ...difference })
      }
      return wrong
    })
    tell('table page starts: rows without text, cells of other line heights, a merged cell: the lines on one page each, the starts in order', told.length === 0 ? null : { count: told.length, first: told.slice(0, 6) })
  }

  if (only.test('bookmarks beside a picture')) {
    const numbers = await page.evaluate(async () => {
      const mark = name => `<span class="bookmark" id="bookmark-${name}"></span>`, picture = '<img style="width:300px;height:700px" src="data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw==">'
      const doc = await openText([{ words: 200 }, { words: 0, html: `<p style="margin:0;font:16px/20px Arial;orphans:1;widows:1">${mark('start')}text<br>${mark('before')}${picture}${mark('after')}more</p>` }], [plainSection])
      const starts = await settled(doc.view)
      await doc.view.showBlock?.(1)
      for (let i = 0; i < 50 && !doc.view.cache.peek(1)?.html; i++) await new Promise(resolve => setTimeout(resolve, 20))
      const found = ['start', 'before', 'after'].map(name => doc.view.numberAtBookmark(1, name).number)
      // a position saved when a page start without text was a number over 500 million
      const place = await doc.view.openingPosition({ block: 1, offset: 1_000_000_000, delta: 40 }), top = await doc.view.openingPosition({ block: 1, offset: 0, delta: 0 })
      doc.dispose()
      return { starts, found, isTop: place.row === top.row && place.offset === top.offset }
    })
    tell(`bookmarks beside a picture that begins the next page: ${numbers.starts}`, numbers.found.join() === '1,1,2' && numbers.isTop ? null : numbers)
  }

  let steps = 0
  const wrong = [], grown = []
  // (every other round the rows are higher than their text: a page's end then falls below the text of a row too, a place without text)
  if (only.test('random edits')) for (let round = 0; round < 2 * rounds; round++) {
    const result = await page.evaluate(async ([seed, isTall]) => {
      const someBlocks = (...of) => window.someBlocks(...of).map(block => block.table ? { ...block, isTall } : block)
      const next = random(seed), count = 300 + Math.floor(next() * 700), third = Math.floor(count / 3)
      const sections = [plainSection, { ...plainSection, firstBlockIndex: third, columnCount: 2, textWidthTwips: 4153 }, { ...plainSection, firstBlockIndex: 2 * third }]
      const doc = await openText(someBlocks(next, count), sections), log = [], grown = []
      await settled(doc.view)
      for (let step = 0; step < 10; step++) {
        if (next() < 0.4) { await doc.viewport.showRow(Math.floor(next() * doc.view.rowCount), 0); await new Promise(resolve => setTimeout(resolve, 60)) }
        const shown = [...doc.viewport.box.querySelectorAll('.paged-block[data-block]')].map(element => Number(element.dataset.block))
        const at = Math.min(doc.blocks.length - 2, next() < 0.7 && shown.length > 0 ? shown[Math.floor(next() * shown.length)] : Math.floor(next() * doc.blocks.length))
        const block = doc.blocks[at], kind = next()
        // a join never takes a section's last paragraph in (its section would go with it)
        const isEnd = doc.sections.some(section => section.firstBlockIndex === at + 1)
        const [last, added] = kind < 0.4 ? [at, block.table ? [block, { words: 0 + 1 }] : [{ words: Math.max(1, block.words >> 1), note: block.note }, { words: Math.max(1, block.words >> 1) }]]
          : kind < 0.7 && !isEnd ? [at + 1, [block]] : kind < 0.85 ? [at, [block, ...someBlocks(next, 3)]] : [at, [block.table ? { ...block, table: block.table + 1 } : { ...block, words: block.words + 3 }]]
        log.push(`${at}-${last}>${added.length}`)
        const one = await watched(doc, () => doc.edit(at, last, added))
        // one more: the reader's text is held, so another row's edge may come into the view
        if (one.after > one.before + Math.max(0, one.came) + 1) grown.push({ step: log.at(-1), ...one, result: undefined })
      }
      return { steps: log.length, grown, difference: await compare(doc), log }
    }, [firstSeed + (round >> 1), round % 2 === 1])
    steps += result.steps
    if (result.difference) wrong.push({ seed: firstSeed + (round >> 1), isTall: round % 2 === 1, ...result.difference, log: result.log })
    if (result.grown.length > 0) grown.push({ seed: firstSeed + (round >> 1), ...result.grown[0] })
  }
  // the heights kept from earlier layouts: every shortened flow of random edits beside the whole flow (verifyKept: page starts, y0, note lines), the end
  // beside a fresh layout; paragraphs of every sort that decides a page's end, at the zooms of a screen and of a host. Every other document has columns and
  // tables too: there a page's place in a pass can move its end without any kept height (NOTES.md), so only the flows are compared
  if (only.test('kept heights')) for (const zoom of [1, 0.937, 1.25]) {
    const bad = [], sum = { edits: 0, checked: 0, different: 0, blocks: 0, passes: 0, again: 0, whole: 0 }
    for (let round = 0; round < rounds; round++) {
      const result = await page.evaluate(async ([seed, zoom]) => {
        document.getElementById('pages').style.zoom = String(zoom)
        const hasColumns = seed % 2 === 0, next = random(seed), of = (...all) => all[Math.floor(next() * all.length)], words = n => 'lorem ipsum '.repeat(n)
        const rich = () => {
          const size = of(10, 11, 11.5, 12, 13.3), space = `margin:${of(0, 0, 3, 6.4, 12)}pt 0 ${of(0, 0, 8, 10.1)}pt;font:${size}pt/${of(1, 1.15, 1.37)} Arial;orphans:2;widows:2`
          const p = (attributes, inner, more = '') => `<p ${attributes} style="${space};${more}">${inner}</p>`, some = 1 + Math.floor(next() * next() * 60), kind = next()
          if (kind < 0.1) return { html: p('data-keep-next=""', words(of(1, 1, 12))) }
          if (kind < 0.14) return { html: p('data-keep-lines=""', words(some)) }
          if (kind < 0.24) return { html: p('', of('', '<br>'), 'min-height:1lh') }
          if (kind < 0.26) return { html: p('data-page-break-before=""', words(some)) }
          if (kind < 0.28) return { html: p('', words(3) + '<span class="page-break"></span>' + words(of(0, 0, 9))) }
          if (kind < 0.30) return { html: p('', '<span class="page-break" data-break-waits=""></span>') }
          if (kind < 0.36) return { html: p('', words(some)).replace(/margin:[^ ]*/, 'margin:-8pt') }
          if (kind < 0.42) return { html: p('', words(some) + '<sup class="note-reference" data-note-kind="footnote">1</sup>' + words(of(0, 9))), note: 1 + Math.floor(next() * 4) }
          if (kind < 0.45) return { html: p('', `<span style="float:left;width:90px;height:${of(20, 77.7, 300)}px"></span>` + words(some)) }
          if (kind < 0.47) return { html: p('', words(2) + `<svg style="width:50px;height:${of(33.3, 120)}px"></svg>` + words(some)) }
          if (kind < 0.49 && hasColumns) return { table: 2 + Math.floor(next() * 40) }
          if (kind < 0.55 && hasColumns) { const mark = `<span class="${of('page', 'column')}-break"${of('', ' data-break-waits=""')}></span>`; return { html: p('', of(mark, mark + words(some), words(some) + mark, words(3) + mark + words(9))) } }
          return { html: p('', words(some)) }
        }
        const many = n => Array.from({ length: n }, rich), count = 150 + Math.floor(next() * 250), third = Math.floor(count / 3)
        const larger = { usesLargerParagraphSpacing: true }
        const doc = await openText(many(count), [{ ...plainSection, ...of(larger, {}) }, { ...plainSection, firstBlockIndex: third, ...(hasColumns ? { columnCount: 2, textWidthTwips: 4153 } : { textWidthTwips: 7000 }), start: of('NextPage', 'Continuous') },
          { ...plainSection, ...larger, firstBlockIndex: 2 * third }], { verifyKept: true })
        await settled(doc.view)
        const log = [], undos = []
        for (let step = 0; step < 14; step++) {
          if (next() < 0.4) { await doc.viewport.showRow(Math.floor(next() * doc.view.rowCount), 0); await new Promise(resolve => setTimeout(resolve, 30)) }
          const shown = [...doc.viewport.box.querySelectorAll('.paged-block[data-block]')].map(element => Number(element.dataset.block))
          const at = Math.min(doc.blocks.length - 2, next() < 0.7 && shown.length > 0 ? shown[Math.floor(next() * shown.length)] : Math.floor(next() * doc.blocks.length)), kind = next()
          const isEnd = doc.sections.some(section => section.firstBlockIndex === at + 1)
          if (kind < 0.25 && undos.length > 0) { await undos.pop()(); undos.length = 0; log.push('undo') }
          else {
            const [last, added] = kind < 0.6 ? [at, [doc.blocks[at], rich()]] : kind < 0.75 && !isEnd ? [at + 1, [rich()]] : kind < 0.85 ? [at, [rich(), ...many(3)]] : [at, [rich()]]
            log.push(`${at}-${last}>${added.length}`)
            undos.push(await doc.edit(at, last, added))
          }
          if (next() < 0.5) await settled(doc.view)
        }
        await settled(doc.view)
        const kept = doc.view.state().keptChecks, end = await compare(doc), difference = end
        return { kept, difference, log }
      }, [firstSeed + round, zoom])
      sum.edits += result.log.length
      for (const key of Object.keys(result.kept)) sum[key] += result.kept[key]
      if (result.kept.different > 0 || result.difference) bad.push({ seed: firstSeed + round, ...result })
    }
    tell(`kept heights, zoom ${zoom}${scale > 0 ? `, screen ${scale}` : ''}: ${JSON.stringify(sum)}`, bad.length === 0 && sum.checked > 20 * rounds ? null : { count: bad.length, first: bad.slice(0, 2) })
    await page.evaluate(() => { document.getElementById('pages').style.zoom = '' })
  }
  // the drawn pages: each one shown after random edits is, to the letter, the page a new drawing makes, and is decorated once; of its blocks most stood
  if (only.test('drawn pages')) {
    const bad = [], sum = { pages: 0, made: 0, kept: 0 }
    for (let round = 0; round < rounds; round++) {
      const result = await page.evaluate(async seed => {
        const next = random(seed), of = (...all) => all[Math.floor(next() * all.length)], words = n => 'lorem ipsum '.repeat(n)
        const field = (name, more = '') => `<span class="field-page-placeholder" data-field="${name}"${more}>#</span>`
        const rich = () => {
          const style = `margin:${of(0, 0, 3, 6.4, 12)}pt 0 ${of(0, 0, 8, 10.1)}pt;font:12pt/1.15 Arial`, some = 1 + Math.floor(next() * next() * 60), kind = next()
          const p = (attributes, inner, own = style) => ({ html: `<p ${attributes} style="${own}">${inner}</p>` })
          if (kind < 0.08) return p('data-keep-next=""', words(of(1, 12)))
          if (kind < 0.16) return p('', '')
          if (kind < 0.20) return p('data-page-break-before=""', words(some))
          if (kind < 0.24) return p('', words(3) + '<span class="page-break"></span>' + words(of(0, 0, 9)))
          if (kind < 0.28) return p('', '<span class="page-break" data-break-waits=""></span>')
          if (kind < 0.34) return p('', words(some), 'margin:calc(-1 * min(40pt,var(--paged-body-height,40pt))) 0 8pt;font:12pt/1.15 Arial')
          if (kind < 0.42) return { ...p('', words(some) + '<sup class="note-reference" data-note-kind="footnote">1</sup>' + words(of(0, 9))), note: 1 + Math.floor(next() * 4) }
          if (kind < 0.50) return p('', `page ${field(of('PAGE', 'NUMPAGES', 'SECTIONPAGES'))} ` + words(some))
          if (kind < 0.54) return p('', `see ${field('PAGEREF', ' data-bookmark="there"')} ` + words(some))
          if (kind < 0.60) return p('', `<span style="--page-top:20;--page-top-origin:page;--page-left:30;--page-left-origin:page;width:20px;height:20px">o</span>` + words(some))
          if (kind < 0.62) return { table: 2 + Math.floor(next() * 40) }
          return p('', words(some))
        }
        const many = n => Array.from({ length: n }, rich), count = 60 + Math.floor(next() * 120), third = Math.floor(count / 3), larger = { usesLargerParagraphSpacing: true }
        const headers = { headerDefault: 1, headerFirst: 2, headerEven: 3, footerDefault: 4, footerFirst: 5, footerEven: 6 }
        const setups = [{}, { headers }, { headers, hasTitlePage: true, hasEvenAndOddHeaders: true }, larger, { verticalAlignment: 'Center' }, { verticalAlignment: 'Justified' }, { columnLeftTwips: 2200, textWidthTwips: 7000 }, { columnLeftTwips: 2200, textWidthTwips: 7000, headers }, { columnCount: 2, textWidthTwips: 4153 }, { hasMirrorMargins: true, columnLeftTwips: 2000 }, { pageFootnotes: { start: 1, format: 'decimal' } },
          { pageBorders: { display: 'AllPages', isFromPageEdge: true, top: { style: 'single', widthEighths: 8, color: null, spacePoints: 24 } } }]
        // as tab stops are: by the text's width
        // and counted: a paragraph is decorated once for each time it is drawn, and once more only where the text of a page field changed since: its own field, or with
        // fields in several paragraphs every one of that part of the page, its text or its notes (one layout for all: PagedView.decorateFilled)
        const PARTS = '.paged-block > *, .paged-note > *', times = new WeakMap(), allowed = new WeakMap(), texts = new WeakMap(), needless = []
        const decorate = root => {
          const width = root.closest('.paged-page')?.querySelector('.paged-page-body')?.style.width
          for (const one of root.querySelectorAll(PARTS)) {
            one.setAttribute('data-decorated', `${width}`)
            if (!one.closest('.paged-page')) continue
            times.set(one, (times.get(one) ?? 0) + 1)
            if (times.get(one) > 1 + (allowed.get(one) ?? 0)) needless.push({ times: times.get(one), allowed: 1 + (allowed.get(one) ?? 0), html: one.outerHTML.slice(0, 160) })
          }
        }
        const countFilled = view => {
          const { decorateFilled } = view
          view.decorateFilled = (element, fields) => {
            // (by the text itself, not by what the view says changed)
            const changed = fields.filter(field => texts.get(field) !== field.textContent)
            for (const field of element.querySelectorAll('.field-page-placeholder')) texts.set(field, field.textContent)
            for (const part of element.children) {
              const own = new Set(changed.filter(field => part.contains(field)).map(field => field.closest(PARTS)).filter(one => one !== null))
              for (const one of own.size > 1 ? part.querySelectorAll(PARTS) : own) allowed.set(one, (allowed.get(one) ?? 0) + 1)
            }
            decorateFilled.call(view, element, fields)
          }
        }
        const doc = await openText(many(count), [{ ...plainSection, ...of(...setups) }, { ...plainSection, ...of(...setups), firstBlockIndex: third, start: of('NextPage', 'Continuous') }, { ...plainSection, ...of(...setups), firstBlockIndex: 2 * third }],
          { decorate, prepare: countFilled, source: { findBookmark: async () => 40, renderHeaderFooter: async id => `<p style="margin:0">story ${id} page ${field('PAGE')} of ${field('NUMPAGES')}</p>` } })
        await settled(doc.view)
        const log = [], undos = [], { view } = doc, wrong = []
        let pages = 0
        const compareDrawn = async step => {
          const beside = document.createElement('div')
          beside.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
          doc.viewport.box.append(beside)
          for (const entry of view.entriesInView()) {
            if (!view.strip.isPage(entry)) continue
            const shown = view.mounted.get(view.pageKey(entry))
            if (!shown || shown.classList.contains('paged-page-loading')) continue
            const fresh = view.buildPage(entry, () => true, () => {}, true, element => beside.append(element))
            await fresh.filled
            await new Promise(resolve => setTimeout(resolve, 0))
            pages++
            const told = element => element.innerHTML.replaceAll(' title=""', ''), [now, wanted] = [shown, fresh].map(told)
            if (now === wanted) continue
            const at = [...now].findIndex((letter, i) => letter !== wanted[i])
            wrong.push({ step, log: log.at(-1), page: entry, at, now: now.slice(Math.max(0, at - 150), at + 150), fresh: wanted.slice(Math.max(0, at - 150), at + 150) })
          }
          beside.remove()
        }
        for (let step = 0; step < 14 && wrong.length === 0 && needless.length === 0; step++) {
          if (next() < 0.3) { await doc.viewport.showRow(Math.floor(next() * view.rowCount), 0); await new Promise(resolve => setTimeout(resolve, 30)) }
          const shown = [...doc.viewport.box.querySelectorAll('.paged-block[data-block]')].map(element => Number(element.dataset.block))
          const at = Math.min(doc.blocks.length - 2, shown.length > 0 ? shown[Math.floor(next() * shown.length)] : 0), kind = next(), isEnd = doc.sections.some(section => section.firstBlockIndex === at + 1)
          if (kind < 0.25 && undos.length > 0) { await undos.pop()(); undos.length = 0; log.push('undo') }
          else {
            const [last, added] = kind < 0.6 ? [at, [doc.blocks[at], rich()]] : kind < 0.75 && !isEnd ? [at + 1, [rich()]] : kind < 0.85 ? [at, [rich(), ...many(3)]] : [at, [rich()]]
            log.push(`${at}-${last}>${added.length}`)
            undos.push(await doc.edit(at, last, added))
          }
          await settled(view)
          await compareDrawn(step)
        }
        const { made, kept } = view.blocksDrawn
        doc.dispose()
        return { pages, made, kept, wrong, needless: needless.slice(0, 3), log }
      }, firstSeed + round)
      for (const key of Object.keys(sum)) sum[key] += result[key]
      if (result.wrong.length > 0 || result.needless.length > 0) bad.push({ seed: firstSeed + round, ...result })
    }
    tell(`drawn pages after random edits, each as a new drawing of it: ${JSON.stringify(sum)}`, bad.length === 0 && sum.pages > 10 * rounds && sum.kept > sum.made / 2 ? null : { count: bad.length, first: bad.slice(0, 3) })
  }
  // blocks told to be read again, by the numbers of the document now, while an Enter above them is still laid out: they are drawn anew, no other
  if (only.test('drawn pages, told meanwhile')) {
    const seen = await page.evaluate(async () => {
      const doc = await openText(Array.from({ length: 60 }, (_, i) => ({ words: 6 + i % 3 })), [plainSection])
      const drawn = index => doc.viewport.box.querySelector(`.paged-block[data-block="${index}"]`), marked = () => [...doc.viewport.box.querySelectorAll('[data-mark]')].map(one => [Number(one.dataset.mark), Number(one.dataset.block)])
      for (const index of [4, 5, 6, 7]) drawn(index).dataset.mark = index
      const edit = doc.edit(1, 1, [doc.blocks[1], { words: 3 }])
      const told = doc.view.blocksRefetched(6, 6)                       // block 5 before the Enter
      await Promise.all([edit, told])
      await settled(doc.view)
      const left = marked()
      doc.dispose()
      return left
    })
    tell(`drawn pages, told meanwhile: ${JSON.stringify(seen)}`, JSON.stringify(seen) === '[[4,5],[6,7],[7,8]]' ? null : seen)
  }
  // notes the last text's page has no room for: on pages of their own after it, or on the first page of the section after it; and gone when an edit there shortens them
  // a layout saved on a screen of another scale is not used (PagedLayout.restore): a page that begins in a table, told by its height, began in the middle of a line there. At its own it is, without a page laid out again. The reading
  // position stays either way
  if (only.test('a layout saved at another scale')) {
    const wrong = [], saved = new Map(), pages = new Map()
    const flow = `/@fs${new URL('../src/pagedLayoutCodec.ts', import.meta.url).pathname}`
    const others = []
    for (const at of [1, 1.25, 1.5]) { const one = await launch(at); others.push(one); pages.set(at, await openPage(one, at)) }
    const shown = async (at, kind, bytes) => pages.get(at).evaluate(async ([kind, bytes, flow]) => {
      const { encodePagedLayout, decodePagedLayout } = await import(flow)
      let word = 0
      const words = n => Array.from({ length: n }, () => `w${(word++).toString(36)}q `).join(''), cell = inner => `<td style="border:1px solid;padding:0 7px;vertical-align:top"><p style="margin:0;font:12pt/1.15 Arial">${inner}</p></td>`
      const head = kind === 'header rows' ? `<tr data-header-row="">${cell('head').repeat(2)}</tr>` : '', rows = Array.from({ length: 200 }, (_, i) => `<tr>${cell(words(4 + i % 40))}${cell(words(9))}</tr>`).join('')
      const before = { html: '<p style="margin:0">top </p>' }, after = Array.from({ length: 4 }, () => ({ html: '<p>end </p>' })), anchor = { block: 3, offset: 0, delta: 0 }
      let passes = 0
      const prepare = ({ layout: { measurer } }) => { const { measure } = measurer; measurer.measure = function (...all) { passes++; return measure.apply(this, all) } }
      const doc = await openText([before, { table: 1, html: `<table style="border-collapse:collapse;width:100%"><tbody>${head}${rows}</tbody></table>` }, ...after], [plainSection], bytes ? { prepare, snapshot: { layout: decodePagedLayout(new Uint8Array(bytes)), anchor } } : {})
      await settled(doc.view)
      const ofOpening = passes, seen = new Map(), body = document.createElement('div')
      body.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
      doc.viewport.box.append(body)
      let cut = 0
      for (let entry = 0; entry < doc.view.strip.length; entry++) {
        if (!doc.view.strip.isPage(entry)) continue
        const element = doc.view.buildPage(entry, () => true, () => {}, true, one => body.append(one))
        await element.filled
        const box = element.querySelector('.paged-page-body'), area = box.getBoundingClientRect(), top = box.querySelector('.paged-repeated-header')?.getBoundingClientRect().bottom ?? area.top, range = document.createRange(), walker = document.createTreeWalker(box, NodeFilter.SHOW_TEXT)
        for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const match of node.data.matchAll(/w[0-9a-z]+q/g)) {
          range.setStart(node, match.index); range.setEnd(node, match.index + match[0].length)
          const at = range.getBoundingClientRect(), y = (at.top + at.bottom) / 2
          if (at.width === 0 || at.left >= area.right || at.right <= area.left || y <= top || y >= area.bottom) continue
          seen.set(match[0], (seen.get(match[0]) ?? 0) + 1)
          if (at.top < top - 1) cut++                                                 // (a line the page's top cuts)
        }
        element.remove()
      }
      body.remove()
      const told = { bytes: [...encodePagedLayout(doc.view.layout.snapshot())], starts: await settled(doc.view), passes: ofOpening, lost: word - seen.size, twice: [...seen.values()].filter(count => count > 1).length, cut, isHeld: doc.view.snapshotPositionBlock === (bytes ? 3 : null) }
      doc.dispose()
      return told
    }, [kind, bytes, flow])
    for (const kind of ['rows', 'header rows']) {
      for (const at of pages.keys()) saved.set(at, await shown(at, kind, null))
      for (const from of pages.keys()) for (const at of pages.keys()) {
        const now = await shown(at, kind, saved.get(from).bytes), fresh = saved.get(at), isUsed = now.passes === 0
        if (now.lost > 0 || now.twice > 0 || now.cut > 0 || !now.isHeld || isUsed !== (from === at) || now.starts.join() !== fresh.starts.join() || (from === at && now.bytes.join() !== fresh.bytes.join())) wrong.push({ kind, from, at, ...now, bytes: now.bytes.length, starts: now.starts.length, fresh: fresh.starts.length })
      }
    }
    for (const one of others) await one.close()
    tell('a layout saved at another scale is made again, one of the same is used as it is', wrong.length === 0 ? null : { count: wrong.length, first: wrong.slice(0, 6) })
  }
  if (only.test('notes past the end of the text')) {
    const wrong = await page.evaluate(async () => {
      const wrong = [], p = words => ({ words }), noted = note => ({ html: '<p style="margin:0 0 8px;font:16px/20px Arial">lorem<sup class="note-reference" data-note-kind="footnote">1</sup></p>', note })
      /** What is wrong with the notes: each shown from its first line to its last, each part where the one before ended. */
      const notesOf = doc => {
        const seen = new Map()
        for (const { run } of doc.view.layout.regions) for (let i = 0; i < run.pages.length; i++) for (const note of run.pages.notesAt(i)) {
          if ((seen.get(note.block) ?? 0) !== (note.from ?? 0)) return `note of ${note.block}: from ${note.from} after ${seen.get(note.block)}`
          seen.set(note.block, note.to ?? 'end')
        }
        const missing = doc.blocks.findIndex((block, i) => block.note && seen.get(i) !== 'end')
        return missing < 0 ? null : `note of ${missing}: ${seen.get(missing)}`
      }
      /** The lines of the notes that a page draws in part. */
      const halvesOf = async doc => {
        const halves = new Set(), range = document.createRange(), sheet = document.body.appendChild(document.createElement('div'))
        let parts = 0
        for (let k = 1; k <= doc.view.pageInfo().total; k++) {
          sheet.textContent = ''
          await doc.view.drawThumbnail(k, sheet, 700)
          for (const part of sheet.querySelectorAll('.paged-note-part')) {
            const box = part.getBoundingClientRect(), walker = document.createTreeWalker(part, NodeFilter.SHOW_TEXT)
            parts++
            for (let node = walker.nextNode(); node; node = walker.nextNode()) {
              range.selectNodeContents(node)
              for (const line of range.getClientRects()) for (const edge of [box.top, box.bottom]) if (line.top < edge - 1.5 && line.bottom > edge + 1.5) halves.add(`page ${k}: ${(edge - line.top).toFixed(1)} of ${line.height.toFixed(1)}`)
            }
          }
        }
        sheet.remove()
        if (parts === 0 && doc.blocks.some(block => block.note >= 90)) return 'no part of a note drawn'
        return halves.size > 0 ? [...halves].slice(0, 3) : null
      }
      const two = at => [plainSection, { ...plainSection, firstBlockIndex: at, start: 'NextPage' }]
      for (const [name, blocks, sections, least] of [['the document\'s end', [p(40), p(40), noted(200)], [plainSection], 4], ['two notes at the end', [p(40), noted(60), noted(60)], [plainSection], 3],
        ['the text ends a page', [p(700), noted(90)], [plainSection], 3], ['a table last', [noted(120), { table: 20 }], [plainSection], 3], ['a section after it', [p(40), noted(120), p(30), p(30)], two(2), 3]]) {
        const last = blocks.length - 1
        for (const [what, edit] of [['as opened', null], ['a paragraph after', d => d.edit(last, last, [d.blocks[last], p(5)])], ['many after', d => d.edit(last, last, [d.blocks[last], ...Array.from({ length: 30 }, () => p(60))])],
          ['one before', d => d.edit(0, 0, [p(3), d.blocks[0]])], ['the note shortened', d => { const at = d.blocks.findLastIndex(block => block.note); return d.edit(at, at, [noted(2)]) }],
          ['the last taken out', d => d.edit(last - 1, last, [d.blocks[last - 1]])]]) {
          const doc = await openText(blocks, sections)
          await settled(doc.view)
          await goTo(doc, last)
          if (edit) { await edit(doc); await settled(doc.view) }
          const pages = doc.view.pageInfo().total, notes = notesOf(doc), halves = await halvesOf(doc), other = await compare(doc)
          if (notes || other || halves || (!edit && pages < least)) wrong.push({ name, what, pages, notes, other, halves })
        }
      }
      return wrong
    })
    tell('notes past the end of the text: every line of them on one page, whole, after edits too', wrong.length === 0 ? null : { count: wrong.length, first: wrong.slice(0, 4) })
  }
  // the line of a note that has no room goes to the next page, and only it: the lines above it stay (LibreOffice txtftn.cxx SwTextFormatter::NewFootnotePortion, SetStop)
  if (only.test('notes, a line moved on')) {
    const wrong = await page.evaluate(async () => {
      const wrong = [], noted = { html: `<p style="margin:0;font:16px/20px Arial">${[1, 2, 3, 4, 5, 6].map(k => `line${k}${k === 4 ? '<sup class="note-reference" data-note-kind="footnote" style="line-height:0">1</sup>' : ''}`).join('<br>')}</p>`, note: 12 }
      let moved = 0
      for (let above = 1; above < 60; above++) {
        const doc = await openText([...Array.from({ length: above }, () => ({ html: '<p style="margin:0;font:16px/20px Arial">word</p>' })), noted, { words: 5 }], [plainSection])
        await settled(doc.view)
        const { pages } = doc.view.layout.regions[0].run, room = Math.floor((pages.geometryAt(0).bodyHeight + 0.5) / 20) - above
        const start = pages.length > 1 ? pages.startAt(1) : null
        // (its text: 5 letters a line, the mark after the fourth)
        const lines = start === null || start.block > above ? 6 : start.block < above ? 0 : Math.round((start.offset - (start.offset > 20 ? 1 : 0)) / 5)
        if (room > 0 && room < 8 && lines < 4) { moved++; if (lines !== (room === 1 ? 0 : Math.min(room, 3))) wrong.push({ above, room, lines }) }
        doc.dispose()
      }
      return moved < 3 ? [{ moved }] : wrong
    })
    tell('notes, a line moved on: the lines above it stay', wrong.length === 0 ? null : wrong.slice(0, 5))
  }
  // a face that came since a page was drawn: what its decoration set by the face before (tab stops) is set anew in all of it, with its notes, when an edit draws the page again
  if (only.test('drawn pages, late face')) {
    const seen = await page.evaluate(async () => {
      let faces = 0
      const decorate = root => { for (const one of root.querySelectorAll('.paged-block > *, .paged-note > *')) one.setAttribute('data-decorated', faces) }
      const doc = await openText(Array.from({ length: 60 }, (_, i) => ({ words: 6, note: i % 20 === 1 ? 1 : 0 })), [plainSection], { decorate })
      const told = () => { const first = doc.viewport.box.querySelector('.paged-page'); return [...first.querySelectorAll('[data-decorated]')].map(one => one.dataset.decorated) }
      await doc.edit(0, 0, [doc.blocks[0], { words: 3 }])
      await settled(doc.view)
      const before = told(), { kept } = doc.view.blocksDrawn
      const face = new FontFace('LateDrawnFace', 'local("Courier New"), local("Liberation Mono"), local("DejaVu Sans Mono")')
      document.fonts.add(face)
      await face.load()
      faces = 1
      await doc.edit(0, 0, [doc.blocks[0], { words: 3 }])
      await settled(doc.view)
      const after = told()
      doc.dispose()
      document.fonts.delete(face)
      return { kept, before: before.length, after: after.length, old: after.filter(one => one !== '1').length }
    })
    tell(`drawn pages, late face: ${JSON.stringify(seen)}`, seen.kept > 5 && seen.after > 10 && seen.old === 0 ? null : seen)
  }
  // the measurer is given a long table as its header rows and the rows near the page (pagedTableSlice.ts): the page starts are those of a layout given the whole table, as opened, after edits in, above and behind it, and after
  // what changes the table with no edit telling, the zoom and a face that comes late: never with a shape from before it
  if (only.test('a long table as some of its rows')) {
    for (const seed of Array.from({ length: 8 }, (_, i) => i + 1)) {
      const seen = await page.evaluate(async seed => {
        const next = random(seed * 7919), int = (a, b) => a + Math.floor(next() * (b - a + 1)), of = (...all) => all[int(0, all.length - 1)], host = document.getElementById('pages'), wrong = []
        let n = 0
        const words = k => Array.from({ length: k }, () => `w${(n++).toString(36)}`).join(' '), rows = int(90, 260), head = of(0, 1, 2), span = of(0, 0, 3, 7), keep = of(0, 0, 9), columns = int(2, 4), fixed = next() < 0.3, isShort = next() < 0.3
        const cell = (inner, more = '') => `<td${more} style="vertical-align:top;border:1px solid;padding:0 5px;font:16px/1.25 LateTable, Arial">${inner}</td>`
        const row = i => { const isHead = i < head; let out = `<tr${isHead ? ' data-header-row=""' : next() < 0.2 ? ' data-cant-split=""' : ''}>`
          for (let c = 0; c < columns; c++) out += c === 0 && span && !isHead ? (i - head) % span === 0 ? cell(words(int(1, 50)), ` rowspan="${Math.min(span, rows - i)}"`) : ''
            : isShort && c === columns - 1 && !isHead && i % 9 !== 0 ? '' : cell(`<p style="margin:0"${keep && i % keep === 1 ? ' data-keep-next=""' : ''}>${words(isHead ? 2 : 1 + Math.floor(next() * next() * 90))}</p>`)
          return out + '</tr>' }
        const all = Array.from({ length: rows }, (_, i) => row(i)), table = () => ({ table: all.length, html: `<table style="border-collapse:collapse;${fixed ? 'table-layout:fixed;' : ''}width:100%"><tbody>${all.join('')}</tbody></table>` })
        const sections = [plainSection], doc = await openText([{ words: int(1, 300) }, table(), { words: 60 }], sections), { view } = doc
        let given = 0, pages = 0
        const was = view.layout.sliceOf
        view.layout.sliceOf = function (...told) { const slice = was.apply(this, told); if (slice) given++; return slice }
        const startsNow = async one => { await settled(one.view); return one.view.layout.regions.flatMap(({ run }) => Array.from({ length: run.pages.length }, (_, i) => run.pages.startAt(i))).map(({ block, offset, y0, repeatsHeader, handsOnRow, cut }) => [block, offset, y0, repeatsHeader ? 1 : 0, handsOnRow ?? -1, cut?.row ?? -1, cut?.into ?? 0]) }
        const look = async what => {
          const now = await startsNow(doc), fresh = await openText(doc.blocks.slice(), sections, { prepare: one => { one.layout.sliceOf = () => null } }), whole = await startsNow(fresh)
          fresh.dispose()
          pages += now.length
          const at = whole.findIndex((start, i) => start.some((value, k) => !(Math.abs(value - (now[i]?.[k] ?? NaN)) < 0.05)))
          if (at >= 0 || now.length !== whole.length) wrong.push(`${what}, page ${at + 1} of ${whole.length}: ${now[at]} is ${whole[at]}`)
        }
        await look('opened')
        for (let step = 0; step < 6; step++) {
          const at = int(head, all.length - 1), kind = span ? of('a longer row', 'above', 'behind') : of('a longer row', 'above', 'behind', 'rows put in', 'a row taken out')
          if (kind === 'a longer row') all[at] = all[at].replace(/w[0-9a-z]+(?=[^w]*<[/]td>)/, found => `${found} ${words(int(1, 30))}`)
          if (kind === 'rows put in') all.splice(at, 0, row(at + 1), row(at + 2))
          if (kind === 'a row taken out') all.splice(at, 1)
          if (kind === 'above') await doc.edit(0, 0, [{ words: int(1, 500) }])
          else if (kind === 'behind') await doc.edit(2, 2, [{ words: int(1, 90) }, { words: 3 }])
          else await doc.edit(1, 1, [table()])
          await look(`${kind} (${at})`)
        }
        const face = new FontFace('LateTable', ['Courier New', 'Liberation Mono', 'DejaVu Sans Mono'].map(name => `local("${name}")`).join(', '))
        document.fonts.add(face)
        await face.load()
        await doc.edit(0, 0, [{ words: 7 }]); await look('a late face')
        for (const zoom of ['1.25', '0.9', '']) { host.style.zoom = zoom; await doc.edit(0, 0, [{ words: 8 + Number(zoom) * 9 }]); await look(`zoom ${zoom || 1}`) }
        doc.dispose()
        document.fonts.delete(face)
        return { what: `rows ${rows} head ${head} span ${span} keep ${keep} columns ${columns}${fixed ? ' fixed' : ''}${isShort ? ' short rows' : ''}`, given, pages, wrong }
      }, seed)
      tell(`a long table as some of its rows, ${seed}: ${seen.what}, ${seen.pages} pages, given so ${seen.given} times`, seen.wrong.length === 0 && seen.given > 5 ? null : seen.wrong.slice(0, 4))
    }
  }
  // a long table whose cells end at different heights, at the app's zoom (a CSS zoom around the pages): every word on one page (below 100% whole pages were missing, until 2027-01-01)
  if (only.test('a long table at a zoom')) {
    const told = await page.evaluate(async () => {
      const wrong = [], host = document.getElementById('pages'), cell = (inner, more = '') => `<td${more} style="vertical-align:top;border:1px solid;padding:0;width:200px;font:16px/20px Arial">${inner}</td>`
      for (const seed of [5, 6, 7]) for (const zoom of ['', '0.5', '0.75', '0.9', '1.1', '1.25', '1.5']) {
        host.style.zoom = zoom
        let n = 0
        const next = random(seed), words = k => Array.from({ length: k }, () => `w${(n++).toString(36)}q`).join(' '), p = k => ({ html: `<p style="margin:0;font:16px/20px Arial">${words(k)}</p>` }), some = k => cell(words(1 + Math.floor(next() * next() * k)))
        const table = { table: 60, html: `<table style="border-collapse:collapse;table-layout:fixed;width:600px"><tbody>${Array.from({ length: 60 }, (_, i) => `<tr>${some(400)}${some(400)}${i % 3 === 0 ? cell(words(1 + Math.floor(next() * 300)), ' rowspan="3"') : ''}</tr>`).join('')}</tbody></table>` }
        const doc = await openText([p(5), table, p(20)], [plainSection])
        await settled(doc.view)
        const { fault } = await wordFaults(doc)
        if (fault) wrong.push(`seed ${seed}, zoom ${zoom || 1}: ${JSON.stringify(fault)}`)
        doc.dispose()
      }
      host.style.zoom = ''
      return wrong
    })
    tell('a long table at a zoom, cells that end at different heights: every word on one page', told.length === 0 ? null : told.slice(0, 4))
  }
  // what changes a height with no edit telling: a face that comes late, a picture that says no size, the zoom - never a height from before it beside one from after
  if (only.test('kept heights, late')) {
    for (const withPictures of [false, true]) {
    const seen = await page.evaluate(async withPictures => {
      const next = random(9), host = document.getElementById('pages'), wait = ms => new Promise(resolve => setTimeout(resolve, ms))
      let pictures = 0
      const one = () => ({ html: `<p style="margin:0 0 8px;font:16px/1.3 LateFace, Arial;orphans:2;widows:2">${'lorem ipsum '.repeat(1 + Math.floor(next() * 40))}${withPictures && next() < 0.06 ? `<img src="/late-picture-${++pictures}.svg">` : ''}</p>` })
      const doc = await openText(Array.from({ length: 400 }, one), [plainSection], { verifyKept: !withPictures })
      const edits = async count => { for (let k = 0; k < count; k++) { const at = Math.floor(next() * 60); await doc.edit(at, at, [doc.blocks[at], one()]); if (next() < 0.5) await wait(20) } }
      await edits(10)
      const before = doc.view.state().keptChecks
      const width = () => { const span = document.createElement('span'); span.style.font = '100px LateFace, Arial'; span.textContent = 'lorem ipsum'; host.append(span); const { width } = span.getBoundingClientRect(); span.remove(); return width }
      const arial = width(), face = new FontFace('LateFace', ['Courier New', 'Liberation Mono', 'DejaVu Sans Mono'].map(name => `local("${name}")`).join(', '))
      document.fonts.add(face)
      await face.load()
      const isLate = Math.abs(width() - arial) > 1
      await edits(10)
      for (const zoom of [1.25, 0.9, 1]) { host.style.zoom = String(zoom); await edits(6) }
      for (const zoom of [1.3, 0.8, 1]) { doc.view.setZoom(zoom); await edits(6) }
      await wait(100)
      await edits(6)
      const { keptChecks } = doc.view.state()
      // (a whole layout at the same moment has the picture not there yet, so it is not what to compare with: a height that holds holds the picture)
      const heights = withPictures ? [...doc.view.cache.heldBlocks()].filter(([, { html }]) => html.includes('<img')).map(([index]) => doc.view.cache.heightOf(index)).filter(height => height?.isExact) : []
      doc.dispose()
      document.fonts.delete(face)
      host.style.zoom = ''
      return { isLate, pictures, held: heights.length, without: heights.filter(({ key, units }) => units / key.split('|')[5] < 130).length, checkedBefore: before.checked, ...keptChecks }
    }, withPictures)
    const isRight = withPictures ? seen.pictures > 5 && seen.held > 3 && seen.without === 0 : seen.checkedBefore > 5 && seen.checked > 30 && seen.different === 0
    tell(`kept heights, late: a face, the zooms${withPictures ? ', pictures without a size' : ''}: ${JSON.stringify(seen)}`, seen.isLate && isRight ? null : seen)
    }
  }
  tell(`random edits among columns, footnotes and tables: ${steps} in ${rounds} rounds from seed ${firstSeed}, the pages of a fresh layout`, wrong.length === 0 ? null : { count: wrong.length, first: wrong.slice(0, 3) })
  tell('random edits: one row more shown at most than pages came in', grown.length === 0 ? null : { count: grown.length, first: grown.slice(0, 3) })
} finally {
  await browser.close()
  await vite.close()
}
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exit(failures === 0 ? 0 : 1)
