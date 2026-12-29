// noteLinesCheck.mjs [--seed <first>] [--count <n>] [--only <seed>]: random documents with footnotes, most of them on pages of three to twelve lines: long notes, notes of one paragraph and of many, lines
// and pictures higher than the page's room, two columns, tables, separators of several heights. Every line of the text and of the notes is drawn once and whole; only one higher than the room of the page
// it stands on, beside the three lines of the text that widow control may hold together, may be cut, and then its parts make it up; and the layout ends (NOTES.md "Every page takes something").
// Known: seed 390, in both browsers: two columns of 80 px, a note in the later one; columns have one height here (LibreOffice gives each its own notes), and the page ends at 24 px without a note.
// Env: PAGED_CHROMIUM, PAGED_VIEW_DEMO_PORT. The documents are made here (no DevServer).
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const argv = process.argv.slice(2), option = (name, value) => argv.includes(name) ? Number(argv[argv.indexOf(name) + 1]) : value
const only = option('--only', null), first = only ?? option('--seed', 1), count = only !== null ? 1 : option('--count', 150)
process.env.PAGED_VIEW_DEMO_PORT ??= '5589'
const folder = path.join(path.dirname(fileURLToPath(import.meta.url)), '..')
const vite = await createServer({ configFile: path.join(folder, 'demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const base = vite.resolvedUrls.local[0], source = `/@fs/${path.join(folder, 'src/index.ts').replaceAll('\\', '/').replace(/^\//, '')}`
const browser = await chromium.launch({ executablePath: process.env.PAGED_CHROMIUM })
let failures = 0, pages = 0, notes = 0, cuts = 0
const openPage = async () => {
  const page = await browser.newPage({ viewport: { width: 900, height: 700 } })
  page.on('pageerror', error => { console.log('page error', error.message.slice(0, 300)); failures++ })
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><div id="pages" style="height:700px;overflow:auto;position:relative"></div><div id="sheet" style="position:fixed;left:0;top:0;background:#fff;z-index:9"></div>' }))
  await page.goto(`${base}empty.html`)
  await page.evaluate(async source => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
    window.makeDocument = seed => {
      let state = seed * 2654435761 >>> 0
      const random = () => { state = (state + 0x6D2B79F5) >>> 0; let t = Math.imul(state ^ state >>> 15, 1 | state); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296 }
      const whole = (from, to) => from + Math.floor(random() * (to - from + 1)), chance = share => random() < share
      let word = 0
      const isTiny = chance(0.75), room = isTiny ? whole(3, 12) * 16 : whole(20, 50) * 16, hasHighLines = chance(0.4), columnCount = chance(0.2) ? 2 : 1
      const line = letter => `<span data-word="${letter}${word++}">${letter}${word}</span>`
      /** A paragraph of `lines` lines, some of them high (a big letter or a picture in the line). */
      const paragraph = (lines, letter, mark = '') => {
        const at = mark ? whole(0, lines - 1) : -1
        const made = Array.from({ length: lines }, (_, i) => {
          const high = hasHighLines && chance(0.12) ? whole(letter === 'T' ? 5 : 20, Math.min(400, Math.round(letter === 'T' ? room / 4 : room * 1.6))) : 0
          return (high ? `<img alt="" data-word="${letter}${word++}" style="width:20px;height:${high}px;vertical-align:bottom" src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg'/%3E">` : '') + line(letter) + (i === at ? mark : '')
        }).join('<br>')
        return `<p style="margin:0 0 ${chance(0.3) ? whole(1, 20) : 0}px;${chance(0.7) ? 'orphans:2;widows:2' : 'orphans:1;widows:1" data-widow-control="0'}">${made}</p>`
      }
      const share = random(), blocks = Array.from({ length: whole(1, isTiny ? 14 : 40) }, () => {
        const own = [], mark = () => {
          own.push({ kind: 'footnote', number: 1, label: '1', html: Array.from({ length: chance(0.6) ? 1 : whole(1, 6) }, () => paragraph(chance(0.7) ? whole(1, 3) : whole(1, isTiny ? 14 : 60), 'N')).join('') })
          return '<sup class="note-reference" data-note-kind="footnote">1</sup>'
        }
        const html = chance(0.15) ? `<table style="border-collapse:collapse;width:100%">${Array.from({ length: whole(1, 5) }, () => `<tr><td>${paragraph(whole(1, 3), 'T', chance(share) ? mark() : '')}</td></tr>`).join('')}</table>`
          : paragraph(whole(1, 6), 'T', chance(share) ? mark() : '')
        return own.length ? { html, notes: own } : { html }
      })
      // (a header as high as it must be for the room asked for: pages smaller than a margin alone can make them)
      const isShort = room < 96, header = isShort ? `<p style="margin:0;height:${16 + 96 - room}px"></p>` : null
      const section = { ...DEFAULT_SECTION, pageWidthTwips: 9000, textWidthTwips: 7000, columnLeftTwips: 1000, topMarginTwips: isShort ? 240 : 720, bottomMarginTwips: 720, headerDistanceTwips: 0, footerDistanceTwips: 0,
        pageHeightTwips: isShort ? 240 + 720 + 1440 : Math.round(room * 15) + 1440, columnCount, ...(isShort ? { headers: { headerDefault: 1, headerFirst: 1, headerEven: 1, footerDefault: -1, footerFirst: -1, footerEven: -1 } } : {}) }
      const separator = chance(0.4) ? `<p style="margin:0 0 ${whole(0, 30)}px"><span style="display:inline-block;width:100px;border-top:1px solid"></span></p>` : null
      return { blocks, room, section, header, separator, minimum: chance(0.5) ? 0.05 : 0.2 }
    }
    // pages of 100 px without a note: a picture alone in its line, the text after it on the page after that (it was on no page)
    const alone = [80, 95].map(height => `<p>${['A', 'P', 'B', 'C'].map(word => word === 'P' ? `<img alt="" data-word="P" style="width:20px;height:${height}px;vertical-align:bottom" src="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg'/%3E">` : `<span data-word="${word}">${word}</span>`).join('<br>')}</p>`)
    const aloneDocument = html => ({ blocks: [{ html }, { html: '<p><span data-word="Z">Z</span></p>' }], room: 100, header: null, separator: null, minimum: 0.2, section: { ...DEFAULT_SECTION, pageWidthTwips: 9000, textWidthTwips: 7000,
      columnLeftTwips: 1000, topMarginTwips: 720, bottomMarginTwips: 720, headerDistanceTwips: 0, footerDistanceTwips: 0, pageHeightTwips: 1500 + 1440 } })
    let view = null
    window.checkDocument = async seed => {
      view?.dispose()
      const host = document.getElementById('pages'), sheet = document.getElementById('sheet'), made = seed <= 0 ? aloneDocument(alone[-seed]) : makeDocument(seed), { blocks } = made
      host.replaceChildren()
      const weights = Int32Array.from(blocks, ({ html }) => html.replace(/<[^>]*>/g, '').length)
      view = new PagedView(host, {
        knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: 'p { margin: 0; font: 13px/16px Arial; } table { font: 13px/16px Arial; } td { padding: 0; } sup { font-size: 8px; line-height: 0; }', isRightToLeft: false,
        sections: [made.section], weights, footnoteBodyMinimum: made.minimum,
        renderBlocks: async (first, count) => blocks.slice(first, first + count).map((block, i) => ({ index: first + i, ...block })),
        ...(made.header ? { renderHeaderFooter: async () => made.header } : {}), ...(made.separator ? { renderFootnoteSeparator: async () => made.separator } : {}),
      }, { viewport: createDemoViewport(host, () => view) })
      const lines = blocks.reduce((sum, block) => sum + (block.html + (block.notes ?? []).map(note => note.html).join('')).split('data-word').length - 1, 0)
      // (more pages than lines, and than the parts of the high ones, is a layout that does not end)
      const most = 20 + lines * 8, from = performance.now()
      while (!view.state().isComplete) {
        if (view.state().measuredPages > most || performance.now() - from > 20000) return { wrong: [`does not end: ${view.state().measuredPages} pages of ${lines} lines, room ${made.room}`], pages: 0, notes: 0, cuts: 0 }
        if (view.state().lastError) return { wrong: [String(view.state().lastError)], pages: 0, notes: 0, cuts: 0 }
        await new Promise(resolve => setTimeout(resolve, 5))
      }
      const total = view.state().measuredPages, seen = new Map(), wrong = []
// a page ends with more than two thirds of it empty and no note only where the line that went on brings a note: of which no line had room above the page's foot, or behind a note that waits for the
      // next page already, or in a paragraph that began lower on the page and may not leave one line (LibreOffice's widow and orphan control, NOTES.md "Every page takes something")
      const pages = view.layout.regions.flatMap(({ run }) => Array.from({ length: run.pages.length }, (_, i) => ({ start: run.pages.startAt(i), body: run.pages.bodyHeightAt(i), notes: run.pages.notesAt(i).length, carry: run.pages.carryAt(i) })))
      const goesOnWithNote = (here, next) => {
        const element = document.createElement('div'); element.innerHTML = blocks[next.start.block]?.html ?? ''
        const walker = document.createTreeWalker(element, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT)
        let offset = 0, lines = 0, ordinal = -1
        while (walker.nextNode() && lines < 2) {
          const node = walker.currentNode
          if (node.nodeType === 3) { offset += node.data.length; continue }
          if (node.matches('.note-reference')) ordinal++
          if (offset < next.start.offset) continue
          if (node.tagName === 'BR') lines++
          if (!node.matches('.note-reference')) continue
          if (next.carry?.length || next.start.offset > 0 && here.start.block !== next.start.block || lines === 1 && (next.start.offset > 0 || here.start.block !== next.start.block)) return true
          const least = [...view.layout.noteLines].find(([key]) => key.startsWith(`${next.start.block}:${ordinal}:`))?.[1].find(line => !line.isAlone)?.end
          return least === undefined || here.body + 16 + 16 + least > made.room - 3
        }
        return false
      }
      pages.forEach((here, i) => { const next = pages[i + 1]; if (next && here.notes === 0 && here.body < made.room / 3 && !goesOnWithNote(here, next)) wrong.push(`page ${i + 1} of ${total} holds ${Math.round(here.body)} px of text and no note`) })
      for (let p = 1; p <= total; p++) {
        await view.drawThumbnail(p, sheet, 600)
        const body = sheet.querySelector('.paged-page-body').getBoundingClientRect(), area = sheet.querySelector('.paged-page-notes')?.getBoundingClientRect()
        const separator = sheet.querySelector('.paged-notes-separator')?.getBoundingClientRect().height ?? 0, tops = []
        let used = 0
        for (const element of sheet.querySelectorAll('.paged-page-body [data-word], .paged-page-notes [data-word]')) {
          const isNote = element.closest('.paged-page-notes') !== null, part = element.closest('.paged-note-part')?.getBoundingClientRect(), box = element.getBoundingClientRect(), high = element.previousElementSibling?.matches('img') ? element.previousElementSibling.getBoundingClientRect().height : 0
          const limits = isNote ? [area, ...(part ? [part] : [])] : [body]
          const top = Math.max(box.top, ...limits.map(limit => limit.top)), bottom = Math.min(box.bottom, ...limits.map(limit => limit.bottom))
          const isInside = box.right > limits[0].left - 1 && box.left < limits[0].right + 1, shown = isInside ? Math.max(0, bottom - top) / box.height : 0
          if (shown < 0.02) continue
          used++
          if (!isNote) tops.push([box.top, box.bottom])
          const one = seen.get(element.dataset.word) ?? { shown: 0, height: Math.max(box.height, high), pages: [] }
          one.shown += shown; one.pages.push([p, Math.round(shown * 100)]); one.separator = separator; one.beside = Math.max(one.beside ?? 0, separator + (tops.length ? Math.max(16, ...tops.filter(([top]) => top < tops[0][1] - 2).map(([, bottom]) => bottom - body.top)) : 0))
          seen.set(element.dataset.word, one)
        }
        // (the last pixels of a picture higher than the page are a part of it)
        if (used === 0 && !sheet.querySelector('.paged-note-part')) wrong.push(`page ${p} of ${total} is blank`)
      }
      let cuts = 0
      for (const block of blocks) for (const html of [block.html, ...(block.notes ?? []).map(note => note.html)]) for (const [, word] of html.matchAll(/data-word="(\w+)"/g)) {
        const one = seen.get(word)
        if (!one) { wrong.push(`${word} on no page`); continue }
        if (one.pages.length > 1) cuts++
        if (Math.abs(one.shown - 1) > 0.12 || (one.pages.length > 1 && one.height + Math.max(one.beside, one.separator + 48) < made.room - 3)) wrong.push(`${word}, ${Math.round(one.height)} px high (beside it ${Math.round(one.beside)}), on ${one.pages.map(([page, part]) => `page ${page} ${part}%`).join(', ')}`)
      }
      return { wrong, pages: total, notes: blocks.reduce((sum, block) => sum + (block.notes?.length ?? 0), 0), cuts, room: made.room }
    }
  }, source)
  return page
}
try {
  let page = await openPage()
  for (const seed of [...(only === null ? [0, -1] : []), ...Array.from({ length: count }, (_, i) => first + i)]) {
    // (a layout that never answers cannot be closed: a new page goes on)
    const seen = await Promise.race([page.evaluate(seed => window.checkDocument(seed), seed).catch(error => ({ wrong: [String(error).slice(0, 200)], pages: 0, notes: 0, cuts: 0 })), new Promise(resolve => setTimeout(() => resolve(null), 40000))])
    pages += seen?.pages ?? 0; notes += seen?.notes ?? 0; cuts += seen?.cuts ?? 0
    if (!seen || seen.wrong.length) { failures++; console.log(`FAIL seed ${seed}${seen ? ` (room ${seen.room}): ${seen.wrong.length}: ${seen.wrong.slice(0, 4).join('; ')}` : ': no answer in 40 s'}`) }
    if (!seen) page = await openPage()
  }
} finally { console.log(`${count} documents from seed ${first}: ${pages} pages, ${notes} notes, ${cuts} lines higher than their room in parts; ${failures === 0 ? 'ALL PASSED' : `${failures} FAILED`}`) }
process.exit(failures === 0 ? 0 : 1)
