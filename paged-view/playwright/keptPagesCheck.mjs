// The rows a small edit leaves in place, in the Pages view: the scroller shows as many rows after an Enter, a join, a letter, a paste, an
// undo and a redo as before (one more only when a page came in), the row that held the edited page stays the same element, only the pages
// shown are drawn again, and after random edits the pages are those of a fresh layout - columns, footnotes and tables among them.
//   node playwright/keptPagesCheck.mjs [--rounds <n>] [--seed <n>] [--scale 1.25]
// The document is made here (no file, no DevServer); the rows are windowed as the app's scroller windows them.
import { chromium } from 'playwright'
import './endless.mjs'
import { appStylesheet } from './appForm.mjs'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url))
const argv = process.argv.slice(2)
const option = (name, value) => { const i = argv.indexOf(name); return i >= 0 ? Number(argv[i + 1]) : value }
// --only <regular expression>: only the checks it names
const only = new RegExp(argv.includes('--only') ? argv[argv.indexOf('--only') + 1] : '')
/** Words on an object of their own paragraph in the hard documents 2000-2003: may not grow. */
const OWN_WORDS = 290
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
const args = scale > 0 ? [`--force-device-scale-factor=${scale}`] : []
const browser = await chromium.launch(channel ? { executablePath: channel, args: ['--no-sandbox', '--headless=new', ...args] } : { args })
let failures = 0
try {
  const page = await browser.newPage({ viewport: scale > 0 ? null : { width: 1000, height: 900 } })
  page.on('pageerror', error => { console.log('page error', error.message); failures++ })
  page.on('console', message => { if (message.type() === 'error' && !message.text().includes('Failed to load resource')) { console.log('console', message.text().slice(0, 400)); failures++ } })
  await page.goto(vite.resolvedUrls.local[0])
  await page.evaluate(async ({ source, appStylesheet }) => {
    const { PagedView, placeTabs, encodePagedLayout, decodePagedLayout } = await import(source)
    window.savedAndRead = view => decodePagedLayout(encodePagedLayout(view.layout.snapshot()))
    // (appForm.mjs; a paragraph with tabs: a stop every 45 pt)
    window.placeTabs = placeTabs
    window.TAB_STOPS = ' data-tabs="45 0 0 0"'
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
    // in a block that holds an object the library marks the paragraphs whose words all fit their line: beside it a word goes below, whole (WordWholeWords.cs Mark). No line here is narrower than 20 letters
    const markWholeWords = html => !/float:(left|right)/.test(html) || /<table/.test(html) ? html
      : html.replace(/<p\b((?:[^>"]|"[^"]*")*)>([\s\S]*?)<\/p>/g, (all, attributes, inner) => /[^\s<>]{21}/.test(inner.replace(/<[^>]*>/g, '')) ? all : `<p${attributes} data-whole-words>${inner}</p>`)
    const htmlOf = block => block.html !== undefined ? markWholeWords(block.html) : (block.table
      ? `<table style="border-collapse:collapse;width:100%">${Array.from({ length: block.table }, (_, i) => `<tr><td style="border:1px solid;font:16px/20px Arial;${block.isTall ? 'vertical-align:top' : ''}">cell ${i}</td><td style="border:1px solid;${block.isTall ? 'height:40px' : ''}">b</td></tr>`).join('')}</table>`
      : `<p${block.id ? ` data-id="${block.id}"` : ''} style="margin:0 0 8px;font:16px/20px Arial;orphans:2;widows:2">${'lorem ipsum '.repeat(block.words)}</p>`)
    /** A paragraph with a tall floating picture `words` words into it: the page ends before that line when it does not fit (pagedFloats.ts). */
    window.beforePicture = (words, height = 700, after = 120) => `<p style="margin:0 0 8px;font:16px/20px Arial;text-align:justify">${'lorem ipsum '.repeat(words)}<span class="word-picture" style="float:right;width:200px;height:${height}px;break-inside:avoid;margin:0 0 0 12px"></span>${'dolor sit '.repeat(after)}</p>`
    window.openText = async (blocks, sections, options = {}) => {
      const doc = { blocks: blocks.slice(), sections: sections.map(section => ({ ...section })) }
      const draws = first => (block, i) => ({ index: first + i, html: htmlOf(block), ...(block.note ? { notes: [{ kind: 'footnote', number: 1, html: block.noteHtml ?? `<p style="margin:0;font:16px/20px Arial">${lines(block.note)}</p>` }] } : {}),
        showsCounter: block.showsCounter, readsOtherBlocks: block.readsOtherBlocks })
      const documentSource = { knownBlockCount: () => doc.blocks.length, isIndexComplete: () => true, scan: async () => doc.blocks.length, stylesheet: appStylesheet,
        isRightToLeft: false, sections: doc.sections, weights: null, ...options.source,
        renderBlocks: async (first, count) => { await new Promise(resolve => setTimeout(resolve, 2)); return doc.blocks.slice(first, first + count).map(draws(first)) } }
      const weigh = () => { documentSource.weights = Int32Array.from(doc.blocks, block => block.html ? block.html.replace(/<[^>]*>/g, '').length : block.table ? block.table * 60 : block.words * 12) }
      weigh()
      const viewport = windowedViewport(() => doc.view)
      doc.viewport = viewport
      // (the layout behind an edit goes on at once: the checks wait for it)
      doc.view = new PagedView(host, documentSource, { viewport, quietMs: 0, decorate: placeTabs, ...options })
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
    /** The words (w…) of a document that are not on its pages once and in order: every page is drawn, one after the other. Null: all are. `inAnyOrder`: with columns or tables. */
    window.wordsAstray = async (doc, inAnyOrder, cut = { halves: 0 }) => {
      const { view } = doc, seen = [], body = document.createElement('div')
      body.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
      doc.viewport.box.append(body)
      for (let entry = 0; entry < view.strip.length; entry++) {
        if (!view.strip.isPage(entry)) continue
        const element = view.buildPage(entry, () => true, () => {}, true, one => body.append(one))
        await element.filled
        const area = element.querySelector('.paged-page-body').getBoundingClientRect(), range = document.createRange(), walker = document.createTreeWalker(element.querySelector('.paged-page-body'), NodeFilter.SHOW_TEXT)
        for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const match of node.data.matchAll(/w[0-9a-z]+/g)) {
          range.setStart(node, match.index); range.setEnd(node, match.index + match[0].length)
          const rect = range.getBoundingClientRect(), y = (rect.top + rect.bottom) / 2
          // (under header rows made again the rows of the page before are cut off: by the part of their box on this page)
          const rest = [...node.parentElement.closest('.paged-cut-rest')?.getClientRects() ?? []].find(one => one.left < area.right && one.right > area.left)
          if (rect.width > 0 && rect.left < area.right && rect.right > area.left && y > Math.max(area.top, rest?.top ?? -Infinity) && y < area.bottom) {
            const one = `${node.parentElement.closest('.paged-block').dataset.block}:${match[0]}`
            // (a page has one top for all cells of a row: where their lines do not stand level, a line shown on the page before is cut by it. Counted apart)
            if (rect.top < Math.max(area.top, rest?.top ?? -Infinity) - 1 && node.parentElement.closest('td') && seen.includes(one)) cut.halves++; else seen.push(one)
          }
        }
        element.remove()
      }
      body.remove()
      const wanted = doc.blocks.flatMap((block, i) => [...(block.html ?? '').replace(/<[^>]*>/g, ' ').matchAll(/w[0-9a-z]+/g)].map(match => `${i}:${match[0]}`)), order = inAnyOrder ? (a => a.slice().sort()) : (a => a)
      const [a, b] = [order(seen), order(wanted)], off = b.findIndex((one, i) => a[i] !== one)
      return off < 0 && a.length === b.length ? null : { at: off, seen: a.slice(Math.max(0, off - 2), off + 4), wanted: b.slice(Math.max(0, off - 2), off + 4), counts: [a.length, b.length] }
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
  }, { source: `/@fs/${path.join(here, '../src/index.ts').replaceAll('\\', '/').replace(/^\//, '')}`, appStylesheet })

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
  // The proof is that the counts at 1,000 and 50,000 blocks are the same. The limits are guards of our own, no known app's: the most measured (118 beside a picture as high as its page, 109 in two columns) and some room.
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
      const columns = { ...plainSection, columnCount: 2, textWidthTwips: 9026, start: 'Continuous', firstBlockIndex: 12 }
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
  // `row spans, tables in columns`: those too, with cells over several rows and in some documents a section of two columns. Known not to be right (NOTES.md "The end of a page in a table"): run only when --only names it
  for (const what of ['beside objects', 'beside high objects', 'beside objects, among tables', 'rows of every kind', 'rows with heights', ...(only.source.includes('spans') ? ['row spans, tables in columns'] : [])]) if (only.test(what)) {
    const isHigh = what === 'beside high objects', hasTables = what !== 'beside objects' && !isHigh, hasEveryRow = /^row/.test(what), hasSpans = what.startsWith('row spans'), hasHeights = what === 'rows with heights'
    const bad = [], sum = { edits: 0, pages: 0, made: 0, kept: 0, checked: 0, different: 0, beside: 0, anew: 0, letters: 0, halves: 0 }
    for (let round = 0; round < 2 * rounds; round++) {
      const result = await page.evaluate(async ([seed, hasTables, hasEveryRow, hasSpans, isHigh, hasHeights]) => {
        const next = random(seed), of = (...all) => all[Math.floor(next() * all.length)], hasColumns = hasEveryRow ? hasSpans && seed % 4 === 0 : !hasTables && seed % 5 === 0
        let word = 0
        const words = n => Array.from({ length: n }, () => `w${(word++).toString(36)} `).join(''), dot = "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='9' height='9'/%3E"
        // a picture or a shape, as the reader writes them: some nearly as high as the page (930.5 px), and a shape higher than it
        const object = () => {
          if (hasEveryRow) return `<span class="word-picture" style="float:${of('left', 'right')};width:${of(90, 200, 330)}px;height:${of(30, 90, 200)}px;margin:${of('0', '0 12px 9px')};background:red"></span>`
          const isPicture = next() < 0.5, style = `float:${of('left', 'right')};width:${of(90, 200, 330, 560)}px;height:${isHigh ? of(30, 90, 200, 300, 420, 700, 900, 916, 925, 930, 940, 1000, 1900) : of(30, 90, 90, 200, 200, 420, 420, 700, 800, 880, 925, isPicture ? 925 : 1000)}px;margin:${of('0', '0 12px 9px', '40px 8px 6px 0')};background:red`
          return isPicture ? `<img class="word-picture" src="${dot}" style="${style}">` : `<span class="word-shape" style="${style}"></span>`
        }
        const table = () => {
          const count = next() < 0.12 ? 160 : 2 + Math.floor(next() * 40), headers = of(0, 0, 1, 2), isWide = next() < 0.8, cell = inner => `<td style="border:1px solid;padding:0;font:12pt/1.15 Arial">${inner}</td>`
          const row = i => i < headers ? `<tr data-header-row="">${cell('head ')}${cell('<p style="margin:0">head</p>'.repeat(of(1, 3)))}</tr>`
            : `<tr${next() < 0.2 ? ' data-cant-split=""' : ''}>${cell(`<p style="margin:0">${words(of(1, 4, 9, 30))}</p>`)}${cell(next() < 0.1 ? '' : words(of(1, 2, 60)))}</tr>`
          return { table: 1, html: `<table style="border-collapse:collapse;width:${isWide ? '100%' : '260px'}"><tbody>${Array.from({ length: count }, (_, i) => row(i)).join('')}</tbody></table>` }
        }
        const everyTable = () => {
          const count = 2 + Math.floor(next() * next() * 70), headers = of(0, 0, 1, 2), keeps = of(0, 0, 0.3, 1), whole = of(0, 0.3, 1), cell = (inner, more = '') => `<td${more} style="border:1px solid;padding:0;font:12pt/1.15 Arial">${inner}</td>`
          let spanned = 0, note = 0
          const rows = Array.from({ length: count }, (_, i) => {
            if (i < headers) return `<tr data-header-row="">${cell('head ')}${cell('<p style="margin:0">head</p>'.repeat(of(1, 3)))}</tr>`
            let inner = words(of(1, 4, 9, 30, 30, next() < 0.1 ? 900 : 60))
            if (note === 0 && next() < 0.1) { note = 1 + Math.floor(next() * 4); inner = `${words(2)}<sup class="note-reference" data-note-kind="footnote">1</sup>${inner}` }
            if (next() < 0.05) inner = `${words(3)}<span class="page-break"></span>${inner}`
            const start = !hasHeights ? '' : of('', '', '', '<p style="margin:0"></p>', '<p style="margin:0"><img style="width:40px;height:30px" src="data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw=="></p>')
            const keep = next() < keeps ? ' data-keep-next=""' : '', height = hasHeights ? of('', '', '', ' style="height:60px"', ' style="height:90px"', ' style="height:200px"') : '', end = text => hasHeights ? text.trimEnd() : text
            const own = cell(start.replace('<p', `<p${keep}`) + `<p${start ? '' : keep} style="margin:0">${end(words(of(1, 4)))}</p>`), isSpanned = spanned > 0
            if (isSpanned) spanned--
            else if (hasSpans && i < count - 4 && next() < 0.08) { spanned = 1 + Math.floor(next() * 3); return `<tr>${own}${cell(inner)}${cell(words(of(2, 40)), ` rowspan="${spanned + 1}"`)}</tr>` }
            return `<tr${next() < whole ? ' data-cant-split=""' : ''}${height}>${own}${cell(end(inner))}${isSpanned ? '' : cell(end(words(of(0, 1, 6))))}</tr>`
          })
          return { table: 1, html: `<table style="border-collapse:collapse;width:100%"><tbody>${rows.join('')}</tbody></table>`, ...(note ? { note } : {}) }
        }
        const some = () => {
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
          if (kind < 0.62) return { html: p('', `${words(of(1, 14))}\t${words(4)}`).html.replace('<p', `<p${TAB_STOPS}`) }
          if (kind < 0.68) return { ...p('', words(count) + '<sup class="note-reference" data-note-kind="footnote">1</sup>' + words(of(0, 9))), note: 1 + Math.floor(next() * 4) }
          if (kind < 0.72) return { table: 1, html: `<table style="border-collapse:collapse;width:${of('100%', '120px')}">${`<tr><td style="border:1px solid;font:12pt/1.15 Arial">${words(4)}</td><td style="border:1px solid;font:12pt/1.15 Arial">${words(1)}</td></tr>`.repeat(1 + Math.floor(next() * 9))}</table>` }
          if (kind < 0.75) return p('', words(count), 'border:1px solid;padding:3px')
          return p('', words(count))
        }
        const many = n => Array.from({ length: n }, some), count = 60 + Math.floor(next() * 60), larger = { usesLargerParagraphSpacing: true }, third = Math.floor(count / 3)
        const sections = [{ ...plainSection, ...of(larger, {}) }, ...(hasColumns ? [{ ...plainSection, columnCount: 2, textWidthTwips: 9026, firstBlockIndex: third, start: of('NextPage', 'Continuous') }, { ...plainSection, firstBlockIndex: 2 * third }] : [])]
        const stories = { 1: '<p style="margin:0;font:16px/20px Arial">odd</p>', 2: '<p style="margin:0;font:16px/20px Arial">even</p>'.repeat(9) }
        if (hasTables ? seed % 2 : seed % 5 === 1) sections.push({ ...plainSection, rightMarginTwips: 3600, firstBlockIndex: third, start: 'Continuous' }, { ...plainSection, firstBlockIndex: 2 * third, start: 'Continuous' })
        if (hasTables && seed % 3 === 0) for (const section of sections) Object.assign(section, { hasEvenAndOddHeaders: true, headers: { headerDefault: 1, headerEven: 2, footerDefault: 0, footerEven: 0, headerFirst: 0, footerFirst: 0 } })
        const options = { source: { renderHeaderFooter: async id => stories[id] ?? null } }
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
            // (the same but for a thousandth of a pixel: a scaled page's lengths)
            const lengths = /-?\d+(?:\.\d+)?(?=px)/g, isLike = (a, b) => a.replace(lengths, '') === b.replace(lengths, '') && (ours => ours.every((one, i) => Math.abs(one - (b.match(lengths) ?? [])[i]) < 0.005))(a.match(lengths) ?? [])
            if (now === wanted || isLike(now, wanted)) continue
            const at = [...now].findIndex((letter, i) => letter !== wanted[i])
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
        const anew = view.layout.regions.flatMap(region => Array.from({ length: region.run.pages.length }, (_, i) => region.run.pages.beginsAnewAt?.(i))).filter(Boolean).length
        const cut = { halves: 0 }, lost = await wordsAstray(doc, hasColumns || /<table/.test(doc.blocks.map(block => block.html).join('')), cut)
        const state = view.state().keptChecks, { made, kept } = view.blocksDrawn, difference = await compare(doc, options)
        return { edits: log.length, pages, made, kept, beside, anew, letters: doc.blocks.reduce((n, block) => n + (block.html ?? '').replace(/<[^>]*>/g, ' ').split(/\bw[0-9a-z]+/).length - 1, 0), ...cut, ...state, lost, difference, wrong, log }
      }, [firstSeed + round, hasTables, hasEveryRow, hasSpans, isHigh, hasHeights])
      for (const key of Object.keys(sum)) sum[key] += result[key]
      if (result.wrong.length > 0 || result.lost || result.difference || result.different > 0) bad.push({ seed: firstSeed + round, lost: result.lost, difference: result.difference, different: result.different, wrong: result.wrong.slice(0, 1), log: result.log.slice(-3) })
    }
    tell(`${what}, random edits: ${JSON.stringify(sum)}`, bad.length === 0 && (hasEveryRow || (sum.beside > 0 && sum.anew > 0)) ? null : { count: bad.length, seeds: bad.map(one => one.seed), first: bad.slice(0, 3) })
  }
  // objects nearly as high as the page, and higher: what random edits found, made small. Every word on one page, whether a pass lays out one page or as many as it does
  await check('objects near the page\'s height', `
    const p = (inner, style = '', at = '') => ({ html: '<p ' + at + ' style="margin:0;font:12pt/1.15 Arial;orphans:1;widows:1;' + style + '">' + inner + '</p>' }), wrong = [], counts = {}
    const object = (side, width, height, margin = '0 12px 9px') => '<span class="word-shape" style="float:' + side + ';width:' + width + 'px;height:' + height + 'px;margin:' + margin + ';background:red"></span>'
    const table = rows => ({ html: '<table style="border-collapse:collapse;width:300px">' + rows.map(cells => '<tr>' + cells.map(words => '<td style="border:1px solid;font:12pt/1.15 Arial">' + words + '</td>').join('') + '</tr>').join('') + '</table>' })
    let word = 0
    const w = n => Array.from({ length: n }, () => 'w' + (word++).toString(36) + ' ').join(''), pageBreak = '<span class="page-break"></span>', two = 'orphans:2;widows:2'
    const cases = {
      'higher than the page, alone after a break': [p(w(1) + pageBreak + object('right', 560, 1000) + w(1)), p(w(30))],
      'higher than the page, at the beginning': [p(object('right', 560, 1000) + w(1)), p(w(30))],
      'two higher than the page, words between them': [p(w(5) + object('right', 560, 1000) + w(40) + object('right', 560, 1000) + w(20)), p(w(30))],
      'two higher than the page, a page of words between them': [p(w(5) + object('right', 560, 1000) + w(900) + object('right', 560, 1000) + w(20)), p(w(30))],
      'twice the page': [p(w(5) + object('right', 560, 2000) + w(40) + object('right', 200, 1000) + w(20)), p(w(30))],
      'the line that goes begins with it': [p(w(300), two), p(w(66) + object('right', 560, 925, '0') + w(4), two), p(w(4) + object('right', 560, 90) + w(3), two), p(w(60))],
      'the lines above go along with it': [p(w(200), two), p(object('left', 330, 800, '0') + w(5), two), p(w(61) + object('right', 560, 925, '0') + w(3), 'text-align:justify;' + two), p(w(30))],
      'words between, another at its side': [p(w(30)), p(''), table(Array.from({ length: 12 }, () => [w(1), w(1)])), p(w(9)), p(w(21), 'line-height:1.5'), p(object('right', 330, 800, '40px 8px 6px 0') + object('right', 330, 90) + w(35)),
        table(Array.from({ length: 13 }, () => [w(1), w(1)])), p(object('right', 330, 420, '0') + w(18), '', 'data-page-break-before=""'), p(w(63), 'line-height:1.5'), p(object('left', 200, 700) + object('right', 200, 90) + w(37)), p(w(49))],
      'its paragraph breaks before': [p(w(20)), p(object('right', 90, 925) + w(60), two, 'data-page-break-before=""'), table(Array.from({ length: 7 }, () => [w(4), w(1)])), p(w(12)), p(w(200))],
      'a break and it, the next beside it': [p(w(6)), p(object('left', 90, 925) + w(15), two, 'data-page-break-before=""'), p(object('left', 560, 420) + object('right', 90, 700) + w(24), 'margin:16px 0 13px'), p(w(10)), p(w(90))],
      'alone in its paragraph': [p(w(12), '', 'data-keep-next=""'), p(object('right', 90, 925, '40px 8px 6px 0')), p(w(5)), p(w(3) + pageBreak + w(9)), p(object('left', 200, 1000)), p(w(13)), p(object('left', 330, 700) + w(3)), p(w(60))],
    }
    for (const [name, blocks] of Object.entries(cases)) for (const pagesPerPass of [undefined, 1]) {
      const doc = await openText(blocks, [plainSection], pagesPerPass ? { pagesPerPass } : {})
      const starts = await settled(doc.view), astray = await wordsAstray(doc, true)
      ;(counts[name] ??= []).push(starts.length)
      if (astray) wrong.push([name, pagesPerPass, astray, starts])
      doc.dispose()
    }
    const uneven = Object.entries(counts).filter(([, [a, b]]) => a !== b)
    return wrong.length === 0 && uneven.length === 0 ? null : { wrong, uneven }`)
  // what random edits and the corpus found beside them, made small
  // a section of columns beside an object that ends on a page: its height is found once, by the measurer. The page has it, the saved layout keeps it, an edit far above it renumbers it
  if (only.test('columns beside an object, their height')) tell('columns beside an object, their height', await page.evaluate(async () => {
    const p = (inner, css = '') => ({ html: `<p style="margin:0 0 8pt;font:12pt/1.15 Arial;${css}">${inner}</p>` }), w = n => Array.from({ length: n }, (_, i) => `word${i}`).join(' ')
    const object = `<span class="word-shape" style="float:left;width:120px;height:420px;margin:0 12px 0 0;background:red"></span>`
    const blocks = Array.from({ length: 200 }, (_, i) => p(i === 20 || i === 150 ? object + w(12) : w(40)))
    const columns = first => ({ ...plainSection, columnCount: 2, textWidthTwips: 9026, start: 'Continuous', firstBlockIndex: first }), one = first => ({ ...plainSection, start: 'Continuous', firstBlockIndex: first })
    const doc = await openText(blocks, [plainSection, columns(20), one(23), columns(150), one(153)]), wrong = []
    /** Of every page: its start and the sections that end on it. */
    const told = regions => regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => ({ ...run.pages.startAt(i), columns: run.pages.columnsAt(i) })) : [])
    const pages = async (what, view) => {
      await settled(view)
      const now = told(view.layout.regions), read = told(window.savedAndRead(view).regions)
      if (now.length !== read.length || now.some((page, i) => JSON.stringify(page.columns) !== JSON.stringify(read[i].columns) || page.block !== read[i].block)) wrong.push({ what, saved: 'another', now: now.flatMap(one => one.columns), read: read.flatMap(one => one.columns) })
      return now.flatMap(page => page.columns)
    }
    const drawn = async (what, view, ends) => {
      const body = document.createElement('div')
      body.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
      doc.viewport.box.append(body)
      const heights = []
      for (let entry = 0; entry < view.strip.length; entry++) if (view.strip.isPage(entry)) {
        const element = view.buildPage(entry, () => true, () => {}, true, one => body.append(one))
        await element.filled
        for (const wrapper of element.querySelectorAll('.paged-columns')) if (wrapper.style.height) {
          heights.push(wrapper.style.height)
          const foot = wrapper.getBoundingClientRect().bottom, float = wrapper.querySelector('.word-shape')?.getBoundingClientRect()
          if (float && float.bottom > foot + 1) wrong.push({ what, clipped: [float.bottom, foot] })
        }
        element.remove()
      }
      body.remove()
      // (the browser tells a length to a thousandth)
      if (heights.length !== ends.length || heights.some((height, i) => Math.abs(parseFloat(height) - ends[i].height) > 0.001)) wrong.push({ what, heights, ends })
    }
    const first = await pages('opened', doc.view)
    if (first.length !== 2 || String(first.map(one => one.block)) !== '22,152') wrong.push({ first })
    await drawn('opened', doc.view, first)
    const undo = await doc.edit(3, 3, [blocks[3], p(w(3)), p(w(5))]), after = await pages('edited', doc.view)
    if (String(after.map(one => one.block)) !== '24,154') wrong.push({ after })
    await drawn('edited', doc.view, after)
    const fresh = await openText(doc.blocks.slice(), doc.sections.map(one => ({ ...one }))), want = await pages('fresh', fresh.view)
    if (JSON.stringify(want) !== JSON.stringify(after)) wrong.push({ after, want })
    fresh.dispose()
    await undo()
    const back = await pages('taken back', doc.view)
    if (JSON.stringify(back) !== JSON.stringify(first)) wrong.push({ back, first })
    doc.dispose()
    return wrong.length === 0 ? null : wrong
  }))
  await check('objects at a page\'s end and beside columns', `
    let word = 0
    const w = n => Array.from({ length: n }, () => 'w' + (word++).toString(36) + ' ').join(''), p = (inner, at = '') => ({ html: '<p ' + at + ' style="margin:0;font:12pt/1.15 Arial;orphans:1;widows:1">' + inner + '</p>' })
    const object = (side, width, height, margin) => '<span class="word-shape" style="float:' + side + ';width:' + width + 'px;height:' + height + 'px;margin:' + margin + ';background:red"></span>', wrong = {}
    // two columns that begin beside an object with no room for them: below it, every word on one page
    const columns = await openText([p(w(30)), p(object('left', 560, 400, '0 12px 0 0') + w(3)), p(w(40)), p(w(40)), p(w(40)), p(w(30))],
      [plainSection, { ...plainSection, columnCount: 2, textWidthTwips: 9026, firstBlockIndex: 2, start: 'Continuous' }, { ...plainSection, firstBlockIndex: 5, start: 'Continuous' }])
    await settled(columns.view)
    wrong.columns = await wordsAstray(columns, true)
    columns.dispose()
    // an object placed on the page (--page-top), its place between the last line of one page and the first of the next: drawn on one of them, with a letter in it or without
    for (const inner of ['', 'box']) for (const [end, length] of [['<br>', 0], ['', 50], ['', 65]]) for (const lines of [49, 50, 51]) {
      const placed = '<span class="word-shape" style="width:90px;height:40px;display:block;--page-left:300;--page-left-origin:page;--page-top:20;--page-top-origin:page;--text-through:front">' + inner + '</span>'
      const doc = await openText([p(Array.from({ length: lines }, () => w(1)).join('<br>') + placed + end + (end ? '' : 'w' + 'x'.repeat(length) + ' ') + w(20)), p(w(200))], [plainSection])
      await settled(doc.view)
      let drawn = 0
      for (let entry = 0; entry < doc.view.strip.length; entry++) if (doc.view.strip.isPage(entry)) { const page = doc.view.buildPage(entry, () => true, () => {}, true, one => doc.viewport.box.append(one)); await page.filled; drawn += page.querySelectorAll(':scope > .paged-on-page').length; page.remove() }
      if (drawn !== 1) wrong['placed ' + lines + inner + end + length] = drawn
      doc.dispose()
    }
    // tabs beside an object that is moved up into its page: by where their line stands then
    const tabs = await openText([p(w(5)), p(w(2) + '<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns=%27http://www.w3.org/2000/svg%27 width=%279%27 height=%279%27/%3E" style="float:right;width:200px;height:900px;margin:40px 8px 6px 0">' + w(20), 'data-page-break-before=""'), ...[3, 11, 14, 17].map(n => p(w(n) + '\\t' + w(4), TAB_STOPS))], [plainSection])
    await settled(tabs.view)
    for (let entry = 0; entry < tabs.view.strip.length; entry++) if (tabs.view.strip.isPage(entry)) {
      const page = tabs.view.buildPage(entry, () => true, () => {}, true, one => tabs.viewport.box.append(one))
      await page.filled
      // (not one its line ends after: its space takes no room there)
      const ends = [...page.querySelectorAll('.tab-space')].filter(tab => { const range = document.createRange(); range.setStart(tab.nextSibling, 0); range.setEnd(tab.nextSibling, 1); return Math.abs(range.getBoundingClientRect().top - tab.getBoundingClientRect().top) < 5 }).map(tab => tab.getBoundingClientRect().right - tab.closest('p').getBoundingClientRect().left)
      if (ends.some(end => Math.abs(end / 60 - Math.round(end / 60)) > 0.02)) wrong.tabs = ends
      page.remove()
    }
    tabs.dispose()
    // a paragraph of objects alone, its places marked (an edited page): it stands where it does without them (below an object that leaves no line room)
    const heights = []
    for (const [open, end] of [['', ''], ['<fdv-place>', '</fdv-place>']]) {
      const bare = '<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns=%27http://www.w3.org/2000/svg%27 width=%279%27 height=%279%27/%3E" style="float:left;width:90px;height:30px">'
      const doc = await openText([p(object('left', 511, 300, '0') + 'a'), p(open + bare + end + open + end), p('b b')], [plainSection])
      await settled(doc.view)
      const page = doc.view.buildPage(0, () => true, () => {}, true, one => doc.viewport.box.append(one))
      await page.filled
      heights.push([...page.querySelectorAll('.paged-block')].map(block => { const { top, height } = block.getBoundingClientRect(); return [Math.round(top - page.getBoundingClientRect().top), Math.round(height)] }).join(' '))
      page.remove(); doc.dispose()
    }
    if (heights[0] !== heights[1]) wrong.marked = heights
    return Object.values(wrong).some(Boolean) ? wrong : null`)
  // objects about as high as the page, as a review found them: every word on one page, also after an edit (what an edit lays out ends as a fresh opening does)
  await check('objects of a page\'s height', `
    let word = 0
    const w = n => Array.from({ length: n }, () => 'w' + (word++).toString(36) + 'q ').join(''), p = (inner, more = '') => ({ html: '<p style="margin:0;font:12pt/1.15 Arial;' + more + '">' + inner + '</p>' })
    const o = (side, width, height, margin = '0') => '<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns=%27http://www.w3.org/2000/svg%27 width=%279%27 height=%279%27/%3E" style="float:' + side + ';width:' + width + 'px;height:' + height + 'px;margin:' + margin + '">'
    const low = '40px 8px 6px 0', wide = '0 12px 9px', wrong = {}
    const columnsFrom = first => [plainSection, { ...plainSection, columnCount: 2, textWidthTwips: 9026, firstBlockIndex: first, start: 'Continuous' }], narrow = [{ ...plainSection, textWidthTwips: 7000 }]
    const cases = {
      lowered: [[p(o('left', 560, 916) + w(1) + o('right', 200, 200) + w(20), 'margin-top:12pt')]],
      lowerSpaceless: [[p(o('left', 560, 940) + w(1) + o('right', 200, 200) + w(20))]],
      wordBetween: [[p(o('right', 200, 1000, low)), p(''), p(w(25)), p(o('left', 200, 700, low) + w(1) + o('right', 330, 940) + w(6))], narrow],
      columnsBelow: [[p(o('left', 560, 940, low)), p(w(2))], columnsFrom(1)],
      columnsRight: [[p(''), p(w(8) + o('right', 200, 930) + w(3), 'line-height:1.5')], columnsFrom(1)],
      columnsLeft: [[p(o('left', 90, 930, low)), p(w(1) + o('left', 200, 940) + w(3))], columnsFrom(1)],
      columnsBoth: [[p(o('right', 560, 930) + o('left', 90, 925) + w(14)), p(w(84))], columnsFrom(0).slice(1)],
      twoOnOne: [[p(o('left', 560, 925, low) + o('left', 330, 90) + w(2))]],
      // (two that take the page's height and one lifted by all of its own: the browser never ended laying it out)
      endless: [[p('', 'margin-top:3pt;line-height:1.5;orphans:1;widows:1').html.replace('</p>', o('right', 560, 916, low) + o('left', 200, 930) + '</p>'), p(o('left', 560, 940) + w(14) + o('left', 330, 700, low) + '<span class="page-break"></span>' + w(25))].map(one => one.html ? one : { html: one }), [{ ...plainSection, columnCount: 2, textWidthTwips: 9026 }]],
      twoOnOneHigh: [[p(o('left', 560, 1900, low) + o('left', 90, 940) + w(14))]],
    }
    const begun = doc => Array.from({ length: doc.view.strip.length }, (_, entry) => doc.view.strip.isPage(entry) ? doc.view.pageContent(entry).page.start : null).filter(Boolean).map(start => start.block + ':' + Math.round(start.offset * 10) / 10 + (start.y0 ? ' y' + Math.round(start.y0) : ''))
    for (const [name, [blocks, sections = [plainSection]]] of Object.entries(cases)) {
      const doc = await openText(blocks, sections)
      await settled(doc.view)
      const astray = await wordsAstray(doc, true)
      if (astray) wrong[name] = { counts: astray.counts, seen: astray.seen, wanted: astray.wanted, starts: begun(doc) }
      doc.dispose()
    }
    // an Enter after an object higher than the page
    const edited = await openText([p(w(4) + o('left', 90, 300, wide) + w(3)), p(w(3) + '<span class="page-break"></span>' + o('right', 560, 1000, wide) + w(9)), p(w(14))], [plainSection])
    await settled(edited.view)
    await edited.edit(2, 2, [p(w(8)), p(w(6))])
    await settled(edited.view)
    const fresh = await openText(edited.blocks, edited.sections)
    await settled(fresh.view)
    const astray = await wordsAstray(edited, true)
    if (astray || String(begun(edited)) !== String(begun(fresh))) wrong.edited = { counts: astray?.counts, kept: begun(edited), fresh: begun(fresh) }
    edited.dispose(); fresh.dispose()
    return Object.keys(wrong).length ? wrong : null`)
  // documents made to be hard: objects about as high as the page, and higher, in one and two columns, beside other widths, notes and right-to-left text. Every word on one page, the same pages whatever
  // a pass holds, and after an edit the pages of the document opened anew. The cases are what they found, made small
  if (only.test('hard documents beside objects')) {
    await page.evaluate(() => {
      const IMG = `<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='10'%3E%3Crect width='10' height='10' fill='red'/%3E%3C/svg%3E"`
      const TAB = '\t'
      let objectNo = 0
      const real = html => ++objectNo % 3 ? html.replace('<span class="word-picture"', IMG).replace('</span>', '') : html.replace('class="word-picture"', 'class="word-shape"')
      window.make = (seed, kind) => { objectNo = 0
        const next = random(seed * 7919 + kind.length), of = (...all) => all[Math.floor(next() * all.length)], has = k => kind.includes(k)
        let word = 0
        // (with tabs: one after each seventh word)
        const words = n => Array.from({ length: n }, () => `w${(word++).toString(36)}q${has('tabs') && word % 7 === 0 ? TAB : ' '}`).join('')
        const object = (o = {}) => real(`<span class="word-picture" style="float:${o.side ?? of('left', 'right')};width:${of(90, 200, 330, 560)}px;height:${of(...has('low') ? [30, 90, 200, 420] : [30, 90, 420, 700, 880, 925, 930, 931, 940, 1000, 1900])}px;margin:${of('0', '0 12px 9px', '40px 8px 6px 0')};background:red"></span>`)
        const some = () => {
          const style = `margin:${of(0, 0, 3, 12)}pt 0 ${of(0, 0, 8, 10.1)}pt;font:12pt/${of(1.15, 1.15, 1.5)} Arial;orphans:2;widows:2;text-align:${of('left', 'justify')}`
          const count = 1 + Math.floor(next() * next() * 110), k = next(), tag = next() < 0.08 ? 'h2' : 'p', p = (attributes, inner, more = '') => ({ html: `<${tag} ${attributes}${inner.includes(TAB) ? TAB_STOPS : ''} style="${style};${more}"${has('rtl') && next() < 0.5 ? ' dir="rtl"' : ''}>${inner}</${tag}>` })
          if (k < 0.16) return p('', words(of(0, 0, 5, count)) + object() + words(of(3, count)))
          if (k < 0.21) return p('', object() + object() + words(count))
          if (k < 0.23) return p('', object({ side: 'left' }) + words(4) + object({ side: 'right' }) + words(count))
          if (k < 0.25) return p('', object())
          if (k < 0.29) return p('data-keep-next=""', words(of(1, 12)))
          if (k < 0.32) return p('data-keep-lines=""', words(count))
          if (k < 0.38) return p('', '')
          if (k < 0.40) return p('data-page-break-before=""', of('', object()) + words(count))
          if (k < 0.43) return p('', words(3) + '<br>' + words(9) + '<br><br>' + words(count))
          if (k < 0.45) return p('', words(of(0, 3)) + '<span class="page-break"></span>' + of('', object()) + words(9))
          if (k < 0.47 && has('low')) return p('', words(count), 'margin-left:50px;text-indent:-30px')
          if (k < 0.49) return p('', `<span class="list-marker" style="display:inline-block;width:24px;margin-left:-24px">1.</span>` + words(count), 'padding-left:24px')
          if (k < 0.55 && has('note')) return { ...p('', words(count) + '<sup class="note-reference" data-note-kind="footnote">1</sup>' + words(of(0, 9))), note: 1 + Math.floor(next() * 6) }
          if (k < 0.62 && has('table')) return { table: 1, html: `<table style="border-collapse:collapse;width:${of('100%', '120px', '300px')}">${Array.from({ length: 1 + Math.floor(next() * 14) }, () => `<tr><td style="border:1px solid;font:12pt/1.15 Arial">${words(1)}</td><td style="border:1px solid;font:12pt/1.15 Arial">${words(1)}</td></tr>`).join('')}</table>` }
          if (k < 0.65) return p('', words(count), 'border:1px solid;padding:3px')
          if (k < 0.68) return p('', words(count), 'text-indent:30px;margin-left:50px;margin-right:20px')
          if (k < 0.70) return p('', words(count), 'text-indent:-30px;margin-left:50px')
          if (k < 0.72) return p('', words(2) + 'x'.repeat(of(30, 70)) + ' ' + words(count))
          return p('', words(count))
        }
        const count = 30 + Math.floor(next() * 50), third = Math.floor(count / 3), rtl = has('rtl') ? { isRightToLeft: true } : {}
        const sections = [{ ...plainSection, ...rtl }], wide = of([5000, 1440], [11000, 453], [7000, 1440])
        if (has('margins')) sections.push({ ...plainSection, ...rtl, firstBlockIndex: third, start: 'Continuous', textWidthTwips: wide[0], columnLeftTwips: wide[1] }, { ...plainSection, ...rtl, firstBlockIndex: 2 * third, start: 'Continuous' })
        if (has('columns')) sections.push({ ...plainSection, ...rtl, columnCount: has('columns3') ? 3 : 2, textWidthTwips: 9026, firstBlockIndex: third, start: of('NextPage', 'Continuous') }, { ...plainSection, ...rtl, firstBlockIndex: 2 * third, start: of('NextPage', 'Continuous') })
        // (every other document: no space after a paragraph's last word)
        const one = () => { const block = some(); return seed % 2 ? { ...block, html: block.html.replace(/ (<\/(?:p|h2)>)$/, '$1') } : block }
        return { blocks: Array.from({ length: count }, one), sections, some: one }
      }
      const OPT = {}
      window.starts = async view => { await settled(view); return view.layout.regions.flatMap(r => Array.from({ length: r.run.pages.length }, (_, i) => { const s = r.run.pages.startAt(i); return `${s.block}:${s.offset}:${s.y0.toFixed(1)}:${s.beginsAnew ? 'A' : ''}` })) }
      /** Every word: on how many pages; and those, and the lists' numbers, that lie on an object of another paragraph. (Known, NOTES.md: the words of the object's own paragraph, `own`: counted, no more than
       *  OWN_WORDS; and in columns an object wider than its column.) */
      // (one wider than its column lies on its neighbour's text: there the words are not asked)
      const isWiderThanColumn = one => {
        const wrapper = one.closest('.paged-columns'), count = Number(wrapper?.style.columnCount) || 1
        return wrapper !== null && one.getBoundingClientRect().width > (wrapper.getClientRects()[0].width - (parseFloat(wrapper.style.columnGap) || 0) * (count - 1)) / count + 1
      }
      window.lettersOf = async doc => {
        const { view } = doc, map = new Map(), covered = [], own = [], numbers = [], body = document.createElement('div')
        await settled(view)
        body.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
        doc.viewport.box.append(body)
        let pages = 0
        for (let entry = 0; entry < view.strip.length; entry++) {
          if (!view.strip.isPage(entry)) continue
          pages++
          const element = view.buildPage(entry, () => true, () => {}, true, one => body.append(one))
          await element.filled
          const box = element.querySelector('.paged-page-body'), area = box.getBoundingClientRect(), range = document.createRange(), walker = document.createTreeWalker(box, NodeFilter.SHOW_TEXT)
          const objects = [...box.querySelectorAll('.word-picture, .word-shape')].filter(one => !isWiderThanColumn(one)).flatMap(one => [...one.getClientRects()].map(rect => ({ rect, block: one.closest('.paged-block') })))
          // (any part of the word across the object: a hanging first line, or a list's number, stands on it by its beginning)
          const on = at => { const y = (at.top + at.bottom) / 2; return objects.filter(({ rect }) => rect.left < at.right - 1 && rect.right > at.left + 1 && rect.top < y - 1 && rect.bottom > y + 1) }
          for (const marker of box.querySelectorAll('.list-marker')) { const at = marker.getBoundingClientRect(), block = marker.closest('.paged-block'); if (at.width > 0 && at.left >= area.left - 100 && at.right < area.right && at.top > area.top && at.bottom < area.bottom && on(at).some(one => one.block !== block)) numbers.push(`${block.dataset.block}:number@${pages}`) }
          /** How far the word at `at` may stand out in the page's margin: by its line's hang, where that is the first of a paragraph that hangs; no other word (one cut off at the edge is lost). */
          const hangOut = (node, at) => {
            const p = node.parentElement.closest('p, h1, h2, h3, h4, h5, h6'), hang = p ? -parseFloat(getComputedStyle(p).textIndent) || 0 : 0
            if (hang <= 0) return 0
            const place = index => { range.setStart(node, index); range.setEnd(node, index + 1); return range.getBoundingClientRect() }, own = place(at)
            range.selectNodeContents(p)
            const first = [...range.getClientRects()].find(r => r.width > 0 && r.height > 0)
            range.setStart(node, at); range.setEnd(node, at + /^w[0-9a-z]+q/.exec(node.data.slice(at))[0].length)
            return first && Math.abs(first.top - own.top) < 3 && Math.abs(first.left - own.left) < area.width * 2 ? hang + 1 : 0
          }
          for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const match of node.data.matchAll(/w[0-9a-z]+q/g)) {
            range.setStart(node, match.index); range.setEnd(node, match.index + match[0].length)
            const out = hangOut(node, match.index)
            if (![...range.getClientRects()].some(r => r.width > 0 && r.left < area.right + out && r.right > area.left - out && (r.top + r.bottom) / 2 > area.top && (r.top + r.bottom) / 2 < area.bottom)) continue
            const w = `${node.parentElement.closest('.paged-block').dataset.block}:${match[0]}`
            map.set(w, [...map.get(w) ?? [], pages])
            const at = range.getBoundingClientRect(), block = node.parentElement.closest('.paged-block'), over = on(at)
            if (over.some(one => one.block === block)) own.push(w); else if (over.length > 0) covered.push(w + '@' + pages)
          }
          element.remove()
        }
        body.remove()
        // (Chromium 131 tells the letters of a paragraph that moved whole to the next page at the place it would have had, and paints them moved, as with a table's rows (misplacesRows): a word told twice,
        // or on an object, is looked for where it is painted)
        /** The pages of `on` where the word is painted. */
        const paintedOn = async (w, on) => {
          const painted = []
          for (let entry = 0, page = 0; entry < view.strip.length; entry++) if (view.strip.isPage(entry) && on.includes(++page)) {
            const element = view.buildPage(entry, () => true, () => {}, true, one => document.body.append(one))
            await element.filled
            element.style.cssText += ';position:fixed;left:0;top:0;z-index:99999'
            const [, block, word] = /^(\d+):(.*)$/.exec(w), walker = document.createTreeWalker(element.querySelector(`.paged-block[data-block="${block}"]`), NodeFilter.SHOW_TEXT)
            for (let node = walker.nextNode(); node; node = walker.nextNode()) {
              const at = node.data.search(new RegExp(`\\b${word}\\b`))
              if (at < 0) continue
              const range = document.createRange()
              range.setStart(node, at); range.setEnd(node, at + word.length)
              element.style.top = `${300 - range.getBoundingClientRect().top}px`
              const rect = range.getBoundingClientRect()
              if (document.caretRangeFromPoint(rect.left + rect.width / 2, rect.top + rect.height / 2)?.startContainer === node) painted.push(page)
            }
            element.remove()
          }
          return painted
        }
        for (const [w, on] of map) if (on.length > 1) map.set(w, await paintedOn(w, on))
        const lying = []
        for (const one of covered) { const [w, page] = one.split('@'); if ((await paintedOn(w, [Number(page)])).length > 0) lying.push(one) }
        const wanted = doc.blocks.flatMap((b, i) => [...(b.html ?? '').replace(/<[^>]*>/g, ' ').matchAll(/w[0-9a-z]+q/g)].map(m => `${i}:${m[0]}`))
        return { words: wanted.length, lost: wanted.filter(w => !map.get(w)?.length), twice: [...map].filter(([, p]) => p.length > 1).map(([w, p]) => w + '@' + p), covered: [...lying, ...numbers], own, pages }
      }
      window.staticFault = async (blocks, sections) => {
        let doc
        try {
          doc = await openText(blocks, sections, OPT)
          const l = await lettersOf(doc), one = await starts(doc.view); doc.dispose()
          window.ownWords = (window.ownWords ?? 0) + l.own.length
          if (l.lost.length || l.twice.length || l.covered.length) return { lost: l.lost.length, twice: l.twice.length, covered: l.covered.length, first: [...l.lost, ...l.twice, ...l.covered].slice(0, 3), starts: one.slice(0, 12) }
          for (const pagesPerPass of [1, 3, 12]) {
            const other = await openText(blocks, sections, { ...OPT, pagesPerPass }), s = await starts(other.view); other.dispose()
            if (s.join() !== one.join()) return { pagesPerPass, one: one.slice(0, 12), other: s.slice(0, 12) }
          }
          return null
        } catch (e) { try { doc?.dispose() } catch {} return { threw: String(e.message).slice(0, 300) } }
      }
      window.replay = async d => {
        const doc = await openText(d.blocks, d.sections, { ...OPT, verifyKept: true }), { view } = doc, undos = []
        try {
          await settled(view)
          for (const s of d.steps) {
            if (s.show !== undefined) { await doc.viewport.showRow(Math.floor(s.show * view.rowCount), 0); await new Promise(r => setTimeout(r, 20)) }
            if (s.undo) { await undos.pop()(); undos.length = 0 } else undos.push(await doc.edit(s.first, s.last, s.added))
            if (s.wait) await settled(view)
          }
          const now = await starts(view), a = await lettersOf(doc), blocks = doc.blocks.slice(), sections = doc.sections.map(x => ({ ...x }))
          doc.dispose()
          const f = await openText(blocks, sections, OPT), want = await starts(f.view), b = await lettersOf(f); f.dispose()
          const at = Array.from({ length: Math.max(now.length, want.length) }, (_, i) => i).find(i => now[i] !== want[i])
          return at === undefined ? null : { pages: [now.length, want.length], now: now.slice(Math.max(0, at - 1), at + 3), fresh: want.slice(Math.max(0, at - 1), at + 3), lost: [a.lost.length, b.lost.length], twice: [a.twice.length, b.twice.length] }
        } catch (e) { try { doc.dispose() } catch {} return { threw: String(e.message).slice(0, 200) } }
      }
      window.record = (seed, kind) => {
        const { blocks, sections, some } = make(seed, kind), next = random(seed + 99991), steps = [], now = blocks.slice(), secs = sections.map(s => ({ ...s })), undos = []
        const apply = (first, last, added) => { const old = now.splice(first, last - first + 1, ...added), nl = first + added.length - 1
          for (const s of secs) if (s.firstBlockIndex > first) s.firstBlockIndex = s.firstBlockIndex > last ? s.firstBlockIndex + nl - last : Math.min(s.firstBlockIndex, nl); return [first, nl, old] }
        for (let step = 0; step < 10; step++) {
          const o = {}
          if (next() < 0.35) o.show = next()
          const at = Math.min(now.length - 2, Math.floor(next() * now.length)), k = next(), isEnd = secs.some(s => s.firstBlockIndex === at + 1), old = now[at]
          const type = b => ({ ...b, html: b.html.replace(/(w[0-9a-z]+q )/, '$1zz ') }), noObject = b => ({ ...b, html: b.html.replace(/<img class="word-picture"[^>]*>|<span class="word-shape".*?<\/span>/g, '') })
          const w = now.findIndex(b => /word-(picture|shape)/.test(b.html))
          const [first, last, added] = k < 0.2 ? [at, at, [type(old)]] : k < 0.35 ? [at, at, [old, some()]] : k < 0.5 && !isEnd ? [at, at + 1, [some()]] : k < 0.65 && w >= 0 ? [w, w, [noObject(now[w])]] : k < 0.8 ? [0, 0, [now[0], some()]] : [at, at, [some()]]
          if (undos.length && next() < 0.2) { o.undo = true; apply(...undos.pop()); undos.length = 0 } else { Object.assign(o, { first, last, added }); undos.push(apply(first, last, added)) }
          o.wait = next() < 0.6
          steps.push(o)
        }
        return { blocks, sections, steps }
      }
      // The cases. W(a, n): n words from number a. O(side, width, height, margin, isShape). P(inner, space before, after, line, widows, more css)
      const W = (a, n) => Array.from({ length: n }, (_, i) => `w${(a + i).toString(36)}q `).join('')
      const T = (a, n) => W(a, n).trim()
      const M = '40px 8px 6px 0', N = '0 12px 9px', BR = '<span class="page-break"></span>'
      const O = (side, w, h, m = 0, isShape = false) => { const css = ` style="float:${side};width:${w}px;height:${h}px;margin:${m};background:red">`; return isShape ? `<span class="word-shape"${css}</span>` : IMG + css }
      const P = (inner = '', before = 0, after = 0, line = 1.15, ow = 1, css = '') => ({ html: `<p${inner.includes(TAB) ? TAB_STOPS : ''} style="margin:${before}pt 0 ${after}pt;font:12pt/${line} Arial;orphans:${ow};widows:${ow};${css}">${inner}</p>` })
      const S = (...all) => [plainSection, ...all.map(([firstBlockIndex, start, two]) => ({ ...plainSection, firstBlockIndex, start, ...(two === 2 || two === 3 ? { columnCount: two, textWidthTwips: 9026 } : two ? { textWidthTwips: two } : {}) }))]
      const C = 'Continuous', X = 'NextPage', J = 'text-align:justify'
      const one = [P(W(0, 4) + O('left', 90, 300, N, true) + W(4, 3), 0, 0, 1.15, 2), P(W(7, 3) + BR + O('right', 560, 1000, N, true) + W(10, 9), 3, 0, 1.15, 2), P(W(19, 14), 0, 0, 1.15, 2)]
      const four = [P('<span class="list-marker" style="display:inline-block;width:24px;margin-left:-24px">1.</span>' + W(0, 35), 3, 10.1, 1.5, 2, J + ';padding-left:24px'), P(W(730, 15), 12, 0, 1.15, 2, J + ';text-indent:30px;margin-left:50px;margin-right:20px'), P(W(691, 39), 3, 8, 1.15, 2),
        P(W(280, 5) + O('right', 330, 930, M, true) + W(285, 1), 0, 8, 1.15, 2, J), P(O('right', 200, 931, N) + O('left', 560, 30) + W(286, 30), 0, 0, 1.15, 2), P(W(316, 52), 0, 8, 1.5, 2, J), P(W(374, 5) + O('left', 560, 1000, N, true) + W(379, 45), 0, 8, 1.5, 2),
        { html: P(W(424, 40), 3, 10.1, 1.15, 2, J).html.replace('<p', '<p data-keep-lines=""') }, P(O('right', 560, 1000, N, true) + O('left', 200, 931) + W(662, 26), 3, 0, 1.15, 2, J)]
      window.CASES = {
        '1': { blocks: one, sections: S(), steps: [{ first: 2, last: 2, added: [one[2], P(W(40, 1), 0, 0, 1.15, 2)], wait: true }] },
        '2a': { blocks: [P(O('left', 560, 916) + W(0, 1) + O('right', 200, 200) + W(1, 30), 12, 0, 1.15, 2)], sections: S() },
        '2b': { blocks: [P(W(36, 1)), P(O('right', 200, 1000, M)), P(), P(W(481, 25), 12), P(O('left', 200, 700, M) + W(521, 1) + O('right', 330, 940) + W(522, 6)), P()], sections: S([1, C, 7000], [5, C]) },
        '3a': { blocks: [P(O('left', 560, 940, M, true)), P(W(836, 2)), P('', 0, 0, 1.5)], sections: S([1, C, 2], [2, C]) },
        '3b': { blocks: [P(), P(W(211, 8) + O('right', 200, 930, N) + W(219, 3), 0, 0, 1.5), P(), P(), P(O('left', 560, 30, M, true)), { html: P().html.replace('<p', '<p data-page-break-before=""') }, P()], sections: S([1, C, 2], [6, C]) },
        '3c': { blocks: [P(), P(W(265, 1), 0, 0, 1.5), P(O('left', 90, 930, M), 0, 0, 1.5), P(W(324, 1) + O('left', 200, 940, 0, true) + W(325, 3)), P(), P(), P(), P('', 0, 0, 1.5)], sections: S([1, X, 2], [7, C]) },
        '4b': { blocks: four, sections: S([3, C, 2], [8, C]), steps: [{ first: 3, last: 3, added: [{ html: four[3].html.replace(/(w[0-9a-z]+q )/, '$1zz ') }], wait: true }] },
        '5': { blocks: [P(), P(), P('', 0, 0, 1.5), P(O('right', 330, 940, 0, true) + O('right', 330, 1900, N), 0, 0, 1.5), P(O('right', 560, 930, N) + O('left', 90, 925, 0, true) + W(408, 14)), P(W(439, 88), 12), P()], sections: S([3, X, 2], [6, C]) },
        '6': { blocks: [P(O('left', 560, 925, M) + O('left', 330, 90) + W(21, 2)), P(), P()], sections: S([1, C, 2], [2, X]) },
        '6 more': { blocks: [P(O('left', 560, 1900, M) + O('right', 90, 940, M) + W(21, 16)), P('', 0, 0, 1.5), P()], sections: S([1, X, 2], [2, X]) },
        // (their last words without a space after them)
        'columns beside an object': { blocks: [P('<br><br><br>' + T(0, 1)), P(O('left', 200, 420, M) + T(1, 48), 3, 10.1), P(T(49, 51)), P(T(100, 1) + ' ' + 'x'.repeat(70) + ' ' + T(101, 49), 0, 0, 1.5), P(T(150, 92), 3, 0, 1.15, 1, 'border:1px solid;padding:3px'), P(T(242, 1) + ' ' + 'x'.repeat(30) + ' ' + T(243, 39), 3),
          P(T(282, 16), 3, 0, 1.15, 1, 'text-indent:30px;margin-left:50px;margin-right:20px')], sections: S([2, C, 2], [7, X]) },
        'two that take the page, narrow': { blocks: [P(), P(O('right', 90, 1000, M) + O('right', 560, 1000, N)), P(T(0, 1))], sections: S([1, C, 7000], [2, C]) },
        'two that take the page': { blocks: [P(O('left', 90, 925) + O('left', 560, 925) + W(0, 20)), P(W(20, 5))], sections: S() },
        'one that takes the page': { blocks: [P(O('left', 602, 1000) + W(0, 20)), P(W(20, 5))], sections: S() },
        'one that takes the page, words before': { blocks: [P(W(0, 5) + O('left', 602, 1000) + W(5, 20)), P(W(25, 5))], sections: S() },
        'two that take the page, words before': { blocks: [P(W(0, 5) + O('left', 200, 1000) + O('right', 560, 1000, M) + W(5, 20)), P(W(25, 5))], sections: S() },
        'tabs beside an object': { blocks: [P(O('left', 90, 700, N, true) + O('right', 560, 90, M)), P(W(1084, 53).replace(/(ujq|uqq|uxq|v4q|vbq|viq) /g, `$1${TAB}`) + O('left', 90, 420, N) + T(1137, 3), 0, 0, 1.15, 2)], sections: S() },
        // (Chromium never ended laying these out: an object that leaves less than a line's room at a column's foot, one that fits in there, and a line after both)
        ...Object.fromEntries([[904, 1], [908, 1], [912, 14], [916, 1], [920, 1], [924, 3]].map(([high, thin]) => [`${thin} px under ${high} px in columns`, { blocks: [P(W(0, 5)), P(O('left', 560, high) + O('right', 200, thin, 0, true) + W(5, 30)), P(W(35, 200)), P(W(235, 5))], sections: S([1, X, 2], [3, C]) }])),
        // (a word that a tab sends down to the next tab's line moved that one along it, and it kept the width of its old place: tabs.ts)
        'tabs, a random document': make(2002, 'plain-tabs'),
        'tabs, the paragraph taken along': { blocks: [P(O('left', 560, 420, N)), P('w45q'), P(O('right', 330, 700), 0, 8), P('w4aq w4bq w4cq w4dq w4eq w4fq w4gq', 0, 0, 1.5), P(O('right', 200, 700, M, true), 12, 8),
          P('w4iq w4jq|w4oq w4pq w4qq|w4vq w4wq w4xq|w4yq w4zq w50q w51q w52q w53q w54q|w55q w56q w57q w58q w59q w5aq w5bq|w5cq w5dq w5eq w5fq w5gq w5hq w5iq|w5jq w5kq w5lq w5mq w5nq w5oq w5pq|w5qq w5rq w5sq w5tq w5uq w5vq w5wq|w5xq w5yq w5zq w60q w61q w62q w63q|w64q w65q w66q'.replaceAll('|', TAB), 0, 0, 1.15, 1, J)], sections: S() },
        'words after two columns, 1': { blocks: [{ html: `<p style="margin:3pt 0 10.1pt;font:12pt/1.15 Arial;orphans:1;widows:1;text-align:left;text-indent:-30px;margin-left:50px">${W(385, 79)}</p>` },
          { html: `<p style="margin:0pt 0 8pt;font:12pt/1.15 Arial;orphans:1;widows:1;padding-left:24px"><span class="list-marker" style="display:inline-block;width:24px;margin-left:-24px">1.</span></p>` },
          { html: `<p style="margin:3pt 0 10.1pt;font:12pt/1.5 Arial;orphans:1;widows:1;text-align:left;">${W(558, 15)}</p>` },
          { html: `<p style="margin:0pt 0 10.1pt;font:12pt/1.5 Arial;orphans:1;widows:1;">${O('left', 90, 200, '40px 8px 6px 0')}${O('left', 200, 420, '40px 8px 6px 0', true)}${W(573, 86)}</p>` },
          { html: `<p style="margin:0pt 0 0pt;font:12pt/1.5 Arial;orphans:2;widows:2;text-align:justify;">${O('right', 90, 30, '40px 8px 6px 0', true)}${O('right', 560, 200, '0 12px 9px')}${W(816, 10)}</p>` },
          { html: `<p style="margin:0pt 0 8pt;font:12pt/1.5 Arial;orphans:2;widows:2;text-align:left;border:1px solid;padding:3px">${W(826, 22)}</p>` },
          { html: `<p style="margin:12pt 0 8pt;font:12pt/1.5 Arial;orphans:2;widows:2;text-align:left;border:1px solid;padding:3px">wnkq wnlq </p>` },
          { html: `<p style="margin:12pt 0 10.1pt;font:12pt/1.15 Arial;orphans:2;widows:2;text-align:left;border:1px solid;padding:3px">${W(850, 89)}</p>` },
          { html: `<p style="margin:12pt 0 8pt;font:12pt/1.15 Arial;orphans:2;widows:2;text-align:left;">${W(939, 26)}</p>` },
          { html: `<p style="margin:0pt 0 0pt;font:12pt/1.5 Arial;orphans:2;widows:2;text-align:justify;">${W(965, 24)}</p>` },
          { html: `<p style="margin:3pt 0 0pt;font:12pt/1.15 Arial;orphans:2;widows:2;text-align:justify;">${O('left', 200, 30, '40px 8px 6px 0')}${O('left', 330, 90, '40px 8px 6px 0', true)}${W(989, 18)}</p>` },
          { html: `<p style="margin:3pt 0 10.1pt;font:12pt/1.15 Arial;orphans:2;widows:2;text-align:left;">${W(1007, 37)}</p>` },
          { html: `<h2 style="margin:0pt 0 10.1pt;font:12pt/1.15 Arial;orphans:2;widows:2;text-align:left;">${W(1044, 5)}${O('right', 200, 200, '40px 8px 6px 0')}${W(1049, 3)}</h2>` },
          { html: `<p style="margin:3pt 0 0pt;font:12pt/1.15 Arial;orphans:2;widows:2;text-align:justify;">wtcq wtdq </p>` },
          { html: `<p style="margin:0pt 0 0pt;font:12pt/1.15 Arial;orphans:2;widows:2;text-align:justify;">${W(1058, 16)}</p>` }], sections: S([2, C, 2], [13, C]) },
        'words after two columns, 2': { blocks: [{ html: `<p style="margin:0;font:12pt/1.15 Arial;orphans:1;widows:1;text-align:left;padding-left:24px"><span class="list-marker" style="display:inline-block;width:24px;margin-left:-24px">1.</span></p>` },
          { html: `<p style="margin:3pt 0 10.1pt;font:12pt/1.15 Arial;orphans:1;widows:1;">${W(409, 31)}</p>` },
          { html: `<p style="margin:12pt 0 0pt;font:12pt/1.15 Arial;orphans:1;widows:1;text-align:left;">${W(441, 50)}</p>` },
          { html: `<p style="margin:3pt 0 8pt;font:12pt/1.15 Arial;orphans:1;widows:1;">${W(496, 7)}</p>` },
          { html: `<p style="margin:0;font:12pt/1.5 Arial;orphans:2;widows:2;text-indent:30px;margin-left:50px;margin-right:20px">${W(504, 62)}</p>` },
          { html: `<p style="margin:0pt 0 10.1pt;font:12pt/1.15 Arial;orphans:1;widows:1;">${W(568, 62)}</p>` },
          { html: `<p style="margin:3pt 0 10.1pt;font:12pt/1.5 Arial;orphans:1;widows:1;text-align:left;">${W(631, 4)}${O('right', 330, 200, '0')}${W(635, 3)}</p>` },
          { html: `<p style="margin:0;font:12pt/1.5 Arial;orphans:1;widows:1;">${W(638, 42)}</p>` },
          { html: `<p style="margin:0;font:12pt/1.15 Arial;orphans:1;widows:1;"></p>` },
          { html: `<h2 style="margin:12pt 0 0pt;font:12pt/1.15 Arial;orphans:1;widows:1;text-align:left;">${O('right', 90, 200, '40px 8px 6px 0', true)}wklq </h2>` }], sections: S([1, X, 2], [8, C]) },
        'three columns, then two high ones': { blocks: [{ html: `<p style="margin:0;font:12pt/1.15 Arial;orphans:1;widows:1;"></p>` },
          { html: `<p style="margin:0;font:12pt/1.15 Arial;orphans:1;widows:1;"></p>` },
          { html: `<p style="margin:0;font:12pt/1.15 Arial;orphans:1;widows:1;text-align:left;">wxsq ${O('right', 560, 931, '40px 8px 6px 0', true)}wxvq</p>` },
          { html: `<p style="margin:0;font:12pt/1.15 Arial;orphans:1;widows:1;">${O('left', 560, 925, '0 12px 9px')}wxzq ${O('right', 90, 30, '40px 8px 6px 0')}wy0q</p>` }], sections: S([1, C, 3], [2, C]) },
        'a hanging indent beside a picture': { blocks: [P(O('left', 200, 200, '0 12px 9px 0') + W(0, 6)), { html: `<p style="margin:0 0 0 48px;text-indent:-24px;font:12pt/1.15 Arial">${W(6, 60)}</p>` }, P(W(70, 40))], sections: S() },
        'a list number beside a picture': { blocks: [P(O('left', 200, 200, '0 12px 9px 0') + W(0, 6)), { html: `<p style="margin:0;padding-left:48px;font:12pt/1.15 Arial"><span class="list-marker" style="display:inline-block;width:24px;margin-left:-24px">1.</span>${W(6, 60)}</p>` }, P(W(70, 40))], sections: S() },
        'kept with a line that a high object covers': { blocks: [P(), { html: `<p data-keep-next="" style="margin:0;font:12pt/1.15 Arial;orphans:1;widows:1">${W(0, 1)}</p>` }, P(W(1, 1) + O('left', 560, 920, N))], sections: S() },
        'four words between two objects': { blocks: [P(O('left', 560, 200, N) + 'w91q w92q w93q w94q ' + O('right', 560, 700, M) + 'w9dq w9eq w9fq', 0, 0, 1.15, 2)], sections: S() },
        'two that take the page, in the middle': { blocks: [P(W(0, 5)), P(W(5, 60) + O('left', 200, 1000) + O('right', 560, 1000, M) + W(65, 90)), P(W(155, 5))], sections: S() },
        // (the shape fills the page's first column, the page's first letter stands in the second: the page was drawn pulled up by a column)
        'a shape after a page break in columns': { blocks: [P(), P(W(0, 1) + BR + O('left', 560, 931, M, true) + W(1, 1)), P(O('left', 200, 940, N)), P(T(300, 1)), P()], sections: S([1, C, 2], [4, X]) },
        'the same on a page of its own, more words': { blocks: [P(), P(T(0, 1) + BR + O('right', 560, 931, M, true) + T(1, 60)), P(O('left', 200, 940, N)), P(T(300, 1)), P()], sections: S([1, X, 2], [4, C]) },
        // (words and a list's number under a picture lifted beside another: what it takes under that one was not counted)
        'a hanging line and a number under a lifted picture': make(2015, 'columns'),
        "a tab goes by its line in the trial of an object's place": make(2004, 'margins-note-tabs'),
        'columns whose height goes by all of their text': make(2007, 'columns3'),
        'a paragraph begins where its own object stands': make(2007, 'plain-low'),
        'the same in columns': make(2008, 'columns3'),
        'tabs of a paragraph that came up onto the page as an object was lifted': make(2022, 'plain-tabs'),
        'a hanging line beside two objects, one laid over the other': make(2025, 'rtl-margins'),
        'columns that grow for an object that found no height at its line': make(2016, 'columns'),
        'the same with a note': make(2018, 'columns-note'),
        'a picture that fills its column, more lines of its own paragraph': make(2020, 'columns'),
        'a picture twice as high as the page in columns': make(2025, 'columns'),
        'shapes cut in pieces by the columns': make(2005, 'columns'),
        'the same in three columns': make(2044, 'columns3'),
        'a hanging line whose first word has no room between two objects': make(2030, 'margins-note-tabs'),
        'the same without tabs': make(2030, 'columns3-low-note'),
        'a hanging line sent below an object as high as its page': make(2037, 'columns'),
        'a number sent below an object': make(2041, 'margins-note-tabs'),
        'three columns': { blocks: [P(), P(T(0, 1) + BR + O('right', 560, 931, M) + T(1, 1)), P(O('left', 200, 940, N)), P(T(2, 1)), P()], sections: S([1, C, 3], [4, X]) },
      }
    })
    const wrong = {}
    for (const name of await page.evaluate(() => Object.keys(CASES))) {
      const fault = await page.evaluate(name => { const { blocks, sections, steps } = CASES[name]; return steps ? replay({ blocks, sections, steps }) : staticFault(blocks, sections) }, name)
      if (fault) wrong[name] = fault
    }
    tell('hard documents beside objects, cases', Object.keys(wrong).length ? wrong : null)
    const bad = {}
    let count = 0, ownOfFour = 0
    await page.evaluate(() => { window.ownWords = 0 })
    for (let seed = firstSeed === 1 ? 2000 : firstSeed, last = seed + Math.max(4, rounds); seed < last; seed++) for (const kind of ['plain', 'margins', 'columns', 'columns3', 'columns-note', 'rtl-margins', 'plain-tabs', 'margins-note-tabs', 'plain-low', 'columns-low', 'columns3-low-note']) {
      count++
      const fault = await page.evaluate(([seed, kind]) => { const { blocks, sections } = make(seed, kind); return staticFault(blocks, sections) }, [seed, kind])
      if (fault) bad[`${seed} ${kind}`] = fault
      if (seed < 2004) ownOfFour = await page.evaluate(() => window.ownWords)
    }
    // (of the first four seeds; the same documents each time)
    console.log(`      ${await page.evaluate(() => window.ownWords)} words on an object of their own paragraph`)
    if (firstSeed === 1 && ownOfFour > OWN_WORDS) bad.own = ownOfFour
    tell(`hard documents beside objects, ${count} random`, Object.keys(bad).length ? bad : null)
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
      const lined = (name, count) => `<p style="margin:0;font:16px/20px Arial">${Array.from({ length: count }, (_, i) => `${name}${i}x`).join('<br>')}</p>`, empty = '<p style="margin:0;font:16px/20px Arial;min-height:20px"></p>'
      const small = '<img style="width:40px;height:30px" src="data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw==">'
      const cells = (name, first, second, more = '') => `<tr${more}>${[first, second].map(inner => `<td style="vertical-align:top;border:1px solid;padding:0 7px;font:16px/20px Arial">${inner}</td>`).join('')}</tr>`
      const secondRows = { ...Object.fromEntries([60, 90, 150].map(height => [`set ${height} high`, cells('', lined('e', 1), lined('f', 1), ` style="height:${height}px"`)])),
        'beginning empty': cells('', empty + lined('e', 1), lined('f', 9)), 'beginning with three empty lines': cells('', empty.repeat(3) + lined('e', 1), lined('f', 9)),
        'beginning with a picture': cells('', `<p style="margin:0">${small}</p>` + lined('e', 1), lined('f', 9)), 'beginning empty, that keeps': cells('', empty.replace('<p', '<p data-keep-next=""') + lined('e', 1), lined('f', 9)) }
      for (const [name, row] of Object.entries(secondRows)) for (const header of ['', cells('', lined('b', 1), 'b1x', ' data-header-row=""')]) for (let lines = 36; lines <= 44; lines++)
        cases[`a cut row ${name} after ${lines} lines${header && ' and header rows'}`] = [[{ html: lined('a', lines) }, table(header, cells('', lined('c', 1), lined('d', 1)), row, cells('', lined('g', 1), lined('h', 1)))], 4]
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
            const rest = [...node.parentElement.closest('.paged-cut-rest')?.getClientRects() ?? []].find(one => one.left < area.right && one.right > area.left)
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

  // a table all of whose rows keep, in a section of columns and higher than one: split as if none kept (tabfrm.cxx MakeAll, bAllowSplitOfRow); it filled page after page with the same column
  if (only.test('rows that keep in columns')) {
    const told = await page.evaluate(async () => {
      const cell = text => `<td style="vertical-align:top;border:1px solid;font:16px/20px Arial">${text}</td>`
      const row = (i, count) => `<tr data-cant-split="">${cell(`<p data-keep-next="" style="margin:0">r${i}x</p>`)}${cell(Array.from({ length: count }, (_, k) => `r${i}l${k}x`).join('<br>'))}</tr>`
      const cases = { many: Array(60).fill(3), 'less than a page': [10, 40, 25, 20, 20], 'one row a column': [44, 44, 44, 44], 'one higher than a column': [10, 60, 10, 30] }, wrong = []
      for (const [name, counts] of Object.entries(cases)) for (const [before, most] of [[5, 5], [300, 6], [1200, 16]]) {
        const doc = await openText([{ words: 5 }, { words: before }, { table: 1, html: `<table style="border-collapse:collapse;width:100%"><tr data-header-row="">${cell('h')}${cell('h')}</tr>${counts.map((count, i) => row(i, count)).join('')}</table>` }, { words: 5 }],
          [plainSection, { ...plainSection, columnCount: 2, textWidthTwips: 9026, start: 'Continuous', firstBlockIndex: 1 }])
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
      const sections = [plainSection, { ...plainSection, firstBlockIndex: third, columnCount: 2, textWidthTwips: 9026 }, { ...plainSection, firstBlockIndex: 2 * third }]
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
        const doc = await openText(many(count), [{ ...plainSection, ...of(larger, {}) }, { ...plainSection, firstBlockIndex: third, ...(hasColumns ? { columnCount: 2, textWidthTwips: 9026 } : { textWidthTwips: 7000 }), start: of('NextPage', 'Continuous') },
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
        const setups = [{}, { headers }, { headers, hasTitlePage: true, hasEvenAndOddHeaders: true }, larger, { verticalAlignment: 'Center' }, { verticalAlignment: 'Justified' }, { columnLeftTwips: 2200, textWidthTwips: 7000 }, { columnLeftTwips: 2200, textWidthTwips: 7000, headers }, { columnCount: 2, textWidthTwips: 9026 }, { hasMirrorMargins: true, columnLeftTwips: 2000 }, { pageFootnotes: { start: 1, format: 'decimal' } },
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
