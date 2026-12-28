// Odd and even pages with headers (or footers) of different heights while the document is edited: a page break put in, taken out, put in far above
// the pages shown. Every page has the header of its own number and the body that header leaves, the pages are those of a document opened that way,
// and pages whose number kept its side are not laid out again.
//   node playwright/headerHeightsCheck.mjs [--only <regular expression>] [--table <regular expression>: of the tables of "a table"]
import { chromium } from 'playwright'
import './endless.mjs'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import { createServer } from 'vite'

const LIMIT = 90_000
const folder = path.join(path.dirname(fileURLToPath(import.meta.url)), '..')
const vite = await createServer({ configFile: path.join(folder, 'demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const base = vite.resolvedUrls.local[0], source = `/@fs/${path.join(folder, 'src/index.ts').replaceAll('\\', '/').replace(/^\//, '')}`
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
let failures = 0

// story: [odd header, even header, odd footer, even footer], in lines; sections: [first block, stories, more of the section]
const TALL_EVEN = [1, 10, 0, 0]
const CASES = {
  'an even header of ten lines': { lines: 1200, sections: [[0, TALL_EVEN]] },
  'an odd header of ten lines': { lines: 1200, sections: [[0, [10, 1, 0, 0]]] },
  'an even footer of eight lines': { lines: 1200, sections: [[0, [1, 1, 1, 8]]] },
  'the same heights': { lines: 1200, sections: [[0, [1, 1, 0, 0]]] },
  'in the second section only': { lines: 1200, sections: [[0, [1, 1, 0, 0]], [300, TALL_EVEN]] },
  // (the pages of the second section are met again before the third one's change sides: only the walk over the numbers finds those)
  'in the third section only': { lines: 1200, sections: [[0, [1, 1, 0, 0]], [300, [1, 1, 0, 0]], [600, TALL_EVEN]] },
  'a first page of its own': { lines: 1200, sections: [[0, TALL_EVEN, { hasTitlePage: true }]] },
  'numbered from 1 again in the second section': { lines: 1200, sections: [[0, TALL_EVEN], [300, TALL_EVEN, { pageNumberStart: 1 }]], keptFrom: 300 },
}
const table = process.argv.includes('--table') ? process.argv[process.argv.indexOf('--table') + 1] : ''
const only = new RegExp(process.argv.includes('--only') ? process.argv[process.argv.indexOf('--only') + 1] : '')
const waiting = Object.entries(CASES).flatMap(([name, one]) => [['shown at the top', 0], ['shown in the middle', 0.5]].map(([where, scrolled]) => ({ name, one, where, scrolled }))).filter(({ name }) => only.test(name))
// four side by side: nothing here is timed
await Promise.all(Array.from({ length: 4 }, async () => { for (let next; (next = waiting.shift());) await check(next) }))
async function check({ name, one, where, scrolled }) {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } }), told = []
  page.on('console', message => { if (message.type() === 'error') told.push(message.text().slice(0, 200)) })
  page.on('response', response => { if (response.status() >= 400) told.push(`${response.status()} ${response.url()}`) })
  page.on('pageerror', error => told.push(String(error).slice(0, 200)))
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><link rel="icon" href="data:,"><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const checked = page.evaluate(async ([source, one, scrolled]) => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
    const plain = i => ({ html: `<p>line ${i}</p>` }), broken = i => ({ html: `<p data-page-break-before>line ${i}</p>` })
    const stories = new Map()
    const sections = one.sections.map(([firstBlockIndex, heights, more], s) => {
      const ids = heights.map((lines, k) => { if (!lines) return 0; const id = 10 * s + k + 1; stories.set(id, Array.from({ length: lines }, () => `<p>${k % 2 ? 'even' : 'odd'}</p>`).join('')); return id })
      if (more?.hasTitlePage) stories.set(10 * s + 9, '<p>first</p>')
      return { ...DEFAULT_SECTION, firstBlockIndex, hasEvenAndOddHeaders: true, ...more,
        headers: { headerDefault: ids[0], headerEven: ids[1], footerDefault: ids[2], footerEven: ids[3], headerFirst: more?.hasTitlePage ? 10 * s + 9 : 0, footerFirst: 0 } }
    })
    const open = (blocks, pagesPerPass) => {
      const host = document.getElementById('pages')
      host.replaceChildren()
      const weights = Int32Array.from(blocks, () => 8)
      let view = null
      return view = new PagedView(host, {
        knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: 'p { margin: 0; font: 16px/20px Arial; }', isRightToLeft: false,
        sections, anchors: [], weights, renderHeaderFooter: async id => stories.get(id) ?? null,
        renderBlocks: async (first, count) => blocks.slice(first, first + count).map((block, i) => ({ index: first + i, ...block })),
      }, { viewport: createDemoViewport(host, () => view), pagesPerPass })
    }
    const wait = milliseconds => new Promise(resolve => setTimeout(resolve, milliseconds))
    const settled = async view => { do await wait(60); while (!(view.pageInfo().isExact && view.state().isComplete)); await wait(300) }
    const pagesOf = view => view.layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => `${run.pages.blockAt(i)}.${run.pages.offsetAt(i)} ${run.pages.geometryAt(i).key}`) : [])
    // the pages in the DOM: the header (or footer) of the page's number, and no text of the body under it
    const wrongShown = () => [...document.querySelectorAll('.paged-page')].filter(element => element.style.visibility !== 'hidden' && element.dataset.number).flatMap(element => {
      const number = parseInt(element.dataset.number, 10), section = sections.length > 1 && element.querySelector('.paged-block') && Number(element.querySelector('.paged-block').dataset.block) >= sections[1].firstBlockIndex ? 1 : 0
      const header = element.querySelector('.paged-page-header'), footer = element.querySelector('.paged-page-footer'), body = element.querySelector('.paged-page-body').getBoundingClientRect()
      const isFirst = sections[section].hasTitlePage && header?.textContent === 'first'
      const wrong = []
      if (!header && !footer) wrong.push(`page ${number} has no header`)
      if (!isFirst && header && !header.textContent.startsWith(number % 2 ? 'odd' : 'even')) wrong.push(`page ${number} has the header "${header.textContent.slice(0, 8)}"`)
      if (header && header.getBoundingClientRect().bottom > body.top + 1) wrong.push(`the header of page ${number} lies over its text`)
      if (footer && footer.getBoundingClientRect().top < body.bottom - 1) wrong.push(`the footer of page ${number} lies over its text`)
      // the room its own header and footer leave: no more, no less
      const paper = element.getBoundingClientRect(), of = (story, distance, margin) => Math.max(margin, story ? distance + story.getBoundingClientRect().height : 0)
      const { headerDistanceTwips, footerDistanceTwips, topMarginTwips, bottomMarginTwips } = sections[0], px = twips => (twips < 0 ? 720 : twips) / 15
      const top = of(header, px(headerDistanceTwips), px(topMarginTwips)), bottom = of(footer, px(footerDistanceTwips), px(bottomMarginTwips))
      if (Math.abs(body.top - paper.top - top) > 1) wrong.push(`the text of page ${number} begins at ${Math.round(body.top - paper.top)}, its header leaves it ${Math.round(top)}`)
      if (Math.abs(paper.bottom - body.bottom - bottom) > 1) wrong.push(`the text of page ${number} ends ${Math.round(paper.bottom - body.bottom)} above the edge, its footer leaves it ${Math.round(bottom)}`)
      return wrong
    })
    const problems = [], blocks = Array.from({ length: one.lines }, (_, i) => plain(i))
    const compare = (what, view, expected) => {
      const pages = pagesOf(view), at = expected.findIndex((start, i) => pages[i] !== start)
      if (at >= 0 || pages.length !== expected.length) problems.push(`${what}: page ${at + 1} is ${pages[at]}, opened that way ${expected[at]} (${pages.length} pages, ${expected.length})`)
      problems.push(...wrongShown().map(wrong => `${what}: ${wrong}`))
    }
    const opened = async (blocks, pagesPerPass) => { const view = open(blocks, pagesPerPass); await settled(view); const pages = pagesOf(view); view.dispose(); return pages }
    const before = await opened(blocks), with5 = blocks.with(5, broken(5)), after = await opened(with5)
    for (const pagesPerPass of [1, 3]) if (JSON.stringify(await opened(with5, pagesPerPass)) !== JSON.stringify(after)) problems.push(`${pagesPerPass} pages a pass: other pages`)
    const view = open(blocks)
    await settled(view)
    const host = document.getElementById('pages')
    host.scrollTop = scrolled * (host.scrollHeight - host.clientHeight)
    await wait(400)
    compare('opened', view, before)
    const laid = []
    for (const [what, block, expected] of [['break put in', broken(5), after], ['break taken out', plain(5), before], ['break put in again', broken(5), after]]) {
      const passes = view.layout.passes
      blocks[5] = block
      await view.blocksChanged(5, 5, 5)
      await settled(view)
      laid.push(view.layout.passes - passes)
      compare(what, view, expected)
    }
    // (the section numbered from 1 again: its pages keep their sides, none is laid out again)
    const keptPages = one.keptFrom ? before.filter(start => parseInt(start, 10) >= one.keptFrom).length : 0
    if (keptPages > 0 && Math.max(...laid) > before.length - keptPages + 12) problems.push(`${Math.max(...laid)} passes for ${before.length - keptPages} pages that changed sides`)
    return { pages: [before.length, after.length], laid, problems }
  }, [source, one, scrolled]).catch(error => ({ problems: [String(error).slice(0, 400)] }))
  const result = await Promise.race([checked, new Promise(resolve => setTimeout(() => resolve({ problems: [`no answer in ${LIMIT / 1000} s`] }), LIMIT))])
  const problems = [...result.problems, ...told]
  if (problems.length > 0) failures++
  console.log(`${problems.length === 0 ? 'PASS' : 'FAIL'} ${name}, ${where}: ${result.pages?.join(' pages, then ') ?? ''}, passes ${result.laid?.join(' ') ?? ''}${problems.slice(0, 6).map(problem => `\n  ${problem}`).join('')}`)
  await Promise.race([page.close(), new Promise(resolve => setTimeout(resolve, 2000))])
}
// a long table that stays in the measuring box from page to page: its pages are those of a box filled anew for each, and of passes that look for every page of it
if (only.test('a table')) await Promise.all([1, 1.25].map(async scale => {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 }, deviceScaleFactor: scale })
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><link rel="icon" href="data:,"><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const told = await page.evaluate(async ([source, wanted]) => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts'), host = document.getElementById('pages'), told = []
    const pagesOf = async (rows, how, hasTwoHeights) => {
      host.replaceChildren()
      const line = (_, i) => `<p>line ${i}</p>`, blocks = [...Array.from({ length: 20 }, line), `<table style="width:100%;border-collapse:collapse"${how === 'long' ? ` data-filler="${'x'.repeat(200_000)}"` : ''}>${Array.from({ length: 300 }, rows).join('')}</table>`, ...Array.from({ length: 60 }, line)]
      let view = null, stood = 0, leftOut = 0, givenUp = false
      view = new PagedView(host, {
        sections: [{ ...DEFAULT_SECTION, hasEvenAndOddHeaders: hasTwoHeights, headers: { headerDefault: 1, headerFirst: 0, headerEven: hasTwoHeights ? 9 : 1, footerDefault: 0, footerFirst: 0, footerEven: 0 } }],
        knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: 'p { margin: 0; } p, td { font: 16px/20px Arial; padding: 0; }', isRightToLeft: false,
        anchors: [], weights: Int32Array.from(blocks, html => html.length), renderHeaderFooter: async id => '<p>head</p>'.repeat(id), renderBlocks: async (first, count) => blocks.slice(first, first + count).map((html, i) => ({ index: first + i, html })),
      }, { viewport: createDemoViewport(host, () => view), quietMs: 0 })
      const { measurer } = view, { measure } = measurer
      measurer.measure = function (...given) {
        if (how === 'probe emptied') this.clearProbe()
        else if (how !== 'standing') this.standing = null
        else if (this.standing?.index === given[2].block && given[8]) stood++
        const pass = measure.apply(this, how === 'every page' ? given.slice(0, 8) : given)
        if (this.tableRows) leftOut++
        givenUp ||= this.wholeTable !== null
        return pass
      }
      do await new Promise(resolve => setTimeout(resolve, 20)); while (!view.state().isComplete)
      const pages = view.layout.regions.flatMap(({ run }) => Array.from({ length: run.pages.length }, (_, i) => `${run.pages.blockAt(i)}.${run.pages.offsetAt(i)} ${Math.round(run.pages.startAt(i).y0 * 100) / 100} ${run.pages.geometryAt(i).key}`))
      const repeats = view.layout.regions.reduce((sum, { run }) => sum + Array.from({ length: run.pages.length }, (_, i) => run.pages.startAt(i)).filter(start => start.repeatsHeader).length, 0)
      view.dispose()
      return { pages, repeats, stood, leftOut, givenUp }
    }
    const words = count => 'some words '.repeat(count)
    const picture = height => `<img width="60" height="${height}" src="data:image/gif;base64,R0lGODlhAQABAAAAACwAAAAAAQABAAA=">`
    const TABLES = {
      'rows of a line': (_, i) => `<tr><td>row ${i}</td><td>${words(2)}</td></tr>`,
      'rows the pages cut': (_, i) => `<tr><td style="border:1px solid">row ${i}</td><td style="border:1px solid;padding:3px">${words(1 + i * 13 % 50)}</td></tr>`,
      'cells over several rows': (_, i) => `<tr>${i % 5 === 0 ? `<td rowspan="5">${words(9)}</td>` : ''}<td>${words(1 + i * 7 % 20)}</td></tr>`,
      'a picture in every row': (_, i) => `<tr><td>${picture(30 + i * 7 % 40)}</td><td>${words(1 + i * 7 % 20)}</td></tr>`,
      'pictures higher than the text beside, and between it': (_, i) => `<tr><td style="border:1px solid">${words(i % 9)}${picture(60 + i * 31 % 240)}${words(i % 4)}</td><td>${i % 3 ? words(1 + i * 13 % 50) : ''}</td></tr>`,
      'pictures alone': (_, i) => `<tr><td>${picture(40 + i * 17 % 90)}</td><td>${i % 2 ? picture(50) : ''}</td></tr>`,
      'joined columns, one wide cell far down': (_, i) => i % 7 === 3 ? `<tr><td colspan="2">${words(1 + i % 11)}</td><td>${i === 199 ? 'averylongwordthatmakesthiscolumnwide' : i}</td></tr>` : i % 7 === 5 ? `<tr><td>${i}</td><td colspan="2">${words(1 + i % 13)}</td></tr>` : `<tr><td>row ${i}</td><td>${words(1 + i * 7 % 20)}</td><td>${i}</td></tr>`,
      'thick borders, padding, rows of a height': (_, i) => `<tr style="height:${20 + i * 11 % 50}px"><td style="border:${1 + i % 4}px solid;padding:${i % 5}px">row ${i}</td><td style="border-bottom:3px double">${words(1 + i * 7 % 30)}</td></tr>`,
      'cells over rows and columns': (_, i) => `<tr>${i % 6 === 0 ? `<td rowspan="4" colspan="2">${words(20)}</td>` : i % 6 > 3 ? '<td>a</td><td>b</td>' : ''}<td>${words(1 + i * 7 % 20)}</td></tr>`,
      'header rows': (_, i) => `<tr${i === 0 ? ' data-header-row' : ''}><td>row ${i}</td><td>${words(1 + i * 7 % 20)}</td></tr>`,
      'header rows, one wide cell far down': (_, i) => `<tr${i < 2 ? ' data-header-row' : ''}><td>${i === 199 ? 'averylongwordthatmakesthiscolumnwide' : i}</td><td>${words(1 + i * 7 % 20)}</td></tr>`,
      'header rows over rows the pages cut': (_, i) => `<tr${i < 2 ? ' data-header-row' : ''}><td style="border:1px solid">row ${i}</td><td style="border:1px solid;padding:3px">${words(1 + i * 13 % 50)}</td></tr>`,
      'header rows over rows higher than a page': (_, i) => `<tr${i === 0 ? ' data-header-row' : ''}><td>row ${i}</td><td>${i % 30 === 7 ? 'a line<br>'.repeat(110) : words(3)}</td></tr>`,
      'header rows over rows that may not be split, some higher than a page': (_, i) => `<tr${i === 0 ? ' data-header-row' : ' data-cant-split'}><td>row ${i}</td><td>${i % 30 === 7 ? 'a line<br>'.repeat(110) : i % 30 === 17 ? 'a line<br>'.repeat(43) : words(1 + i * 7 % 60)}</td></tr>`,
      'header rows almost as high as a page': (_, i) => `<tr${i === 0 ? ' data-header-row' : i % 3 ? '' : ' data-cant-split'}><td>row ${i}</td><td>${i === 0 ? 'a line<br>'.repeat(41) : words(1 + i * 7 % 40)}</td></tr>`,
      'header rows higher than a page': (_, i) => `<tr${i === 0 ? ' data-header-row' : i % 3 ? '' : ' data-cant-split'}><td>row ${i}</td><td>${i === 0 ? 'a line<br>'.repeat(60) : words(1 + i * 7 % 40)}</td></tr>`,
      'header rows over cells over several rows': (_, i) => i === 0 ? '<tr data-header-row><td>head</td><td>head</td></tr>' : `<tr>${i % 5 === 1 ? `<td rowspan="5">${words(9)}</td>` : ''}<td>${words(1 + i * 7 % 20)}</td></tr>`,
      'header rows over pictures alone': (_, i) => `<tr${i === 0 ? ' data-header-row' : ''}><td>${picture(40 + i * 17 % 90)}</td><td>${i % 2 ? picture(50) : ''}</td></tr>`,
      'header rows over empty rows': (_, i) => `<tr${i === 0 ? ' data-header-row' : ''} style="height:${20 + i * 11 % 50}px"><td>${i % 9 ? '' : i}</td><td></td></tr>`,
    }
    // (a table whose header rows repeat is laid out page by page also where all pages are of one height)
    for (const [table, rows] of Object.entries(TABLES).filter(([name]) => new RegExp(wanted).test(name))) for (const hasTwoHeights of table.startsWith('header rows') ? [true, false] : [true]) {
      const name = hasTwoHeights ? table : `${table}, one height`, standing = await pagesOf(rows, 'standing', hasTwoHeights)
      for (const how of ['filled anew', 'every page', 'probe emptied']) {
        const { pages } = await pagesOf(rows, how, hasTwoHeights), wrong = pages.findIndex((start, i) => standing.pages[i] !== start)
        const isRight = wrong < 0 && pages.length === standing.pages.length && (standing.stood > 0 || !(hasTwoHeights || standing.repeats > 1)) && standing.leftOut >= standing.stood && !standing.givenUp
        told.push(`${isRight ? 'PASS' : 'FAIL'} a table, ${name}: ${standing.pages.length} pages, ${standing.repeats} with the header rows again, ${standing.stood} with the table left standing, ${standing.leftOut} with rows left out${standing.givenUp ? ' (given up)' : ''}, as ${how}${wrong < 0 ? '' : ` - not page ${wrong + 1}: ${standing.pages[wrong]}, ${pages[wrong]}`}`)
      }
    }
    // the same table with so many characters that it is a long one (pagedTableRows.ts isLongTable): laid out page by page, never whole in the columns, and its pages are the same
    for (const [table, rows] of Object.entries(TABLES).filter(([name]) => new RegExp(wanted).test(name))) for (const hasTwoHeights of [true, false]) {
      const { pages } = await pagesOf(rows, 'standing', hasTwoHeights), long = await pagesOf(rows, 'long', hasTwoHeights), wrong = pages.findIndex((start, i) => long.pages[i] !== start)
      const isRight = wrong < 0 && pages.length === long.pages.length && long.leftOut > 1 && !long.givenUp
      told.push(`${isRight ? 'PASS' : 'FAIL'} a table, long, ${table}, ${hasTwoHeights ? 'two heights' : 'one height'}: ${pages.length} pages, ${long.leftOut} passes with rows left out${long.givenUp ? ', given up' : ''}${wrong < 0 ? '' : `; page ${wrong + 1} is ${long.pages[wrong]}, whole ${pages[wrong]}`}`)
    }
    return told
  }, [source, table])
  failures += told.filter(line => line.startsWith('FAIL')).length
  console.log(told.map(line => `${line}, at ${scale}`).join('\n'))
}))
// what a page costs that begins in a table with header rows, over whole rows and over cut ones: the rows laid out for it are as many in a long table as in a short one, and none is laid out whole again
if (only.test('rows laid out')) for (const [name, sizes, lines, heads] of [['rows of a line', [200, 20_000], 1, 1], ['rows the pages cut', [200, 2000], 8, 1], ['a long table without them, rows of a line', [6000, 20_000], 1, 0], ['a long table without them, rows the pages cut', [2000, 6000], 8, 0]]) {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } }), told = []
  await page.goto(base)
  for (const size of sizes) told.push(await page.evaluate(async ([source, size, lines, heads]) => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts'), host = document.getElementById('pages')
    const rows = Array.from({ length: size }, (_, i) => `<tr${i < heads ? ' data-header-row' : ''}><td>row ${i}</td><td>${Array(i < heads ? 1 : lines).fill('some words').join('<br>')}</td></tr>`).join('')
    const blocks = [...Array(20).fill('<p>a line</p>'), `<table style="width:100%;border-collapse:collapse">${rows}</table>`]
    let view = null
    const laidOut = [], whole = [0, 0]
    view = new PagedView(host, { sections: [{ ...DEFAULT_SECTION, headers: { headerDefault: 1, headerFirst: 0, headerEven: 0, footerDefault: 0, footerFirst: 0, footerEven: 0 } }],
      knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: 'p { margin: 0; } p, td { font: 16px/20px Arial; padding: 0; }', isRightToLeft: false, anchors: [],
      weights: Int32Array.from(blocks, html => html.length), renderHeaderFooter: async () => '<p>head</p>', renderBlocks: async (first, count) => blocks.slice(first, first + count).map((html, i) => ({ index: first + i, html })) },
    { viewport: createDemoViewport(host, () => view), quietMs: 0 })
    const { measurer } = view, { measure, probeBlock } = measurer, isLaidOut = row => row.getClientRects().length > 0
    measurer.probeBlock = function (...given) { whole[1]++; return probeBlock.apply(this, given) }
    measurer.measure = function (...given) {
      const pass = measure.apply(this, given), count = [...this.box.querySelectorAll('tr')].filter(isLaidOut).length
      if (count >= size) whole[0]++
      else if ((heads ? given[2].repeatsHeader : given[2].block === 20 && given[2].y0 > 0) && pass.starts.length > 1) laidOut.push(count)
      return pass
    }
    await view.ready
    await view.jumpToBlock(blocks.length - 1)
    while (!view.state().isComplete) await new Promise(resolve => setTimeout(resolve, 20))
    view.dispose()
    return { size, most: Math.max(...laidOut), passes: laidOut.length, whole }
  }, [source, size, lines, heads]))
  const isRight = told[0].most === told[1].most && told.every(({ whole }) => whole[0] <= heads && whole[1] <= 2) && told[1].passes > told[0].passes
  if (!isRight) failures++
  console.log(`${isRight ? 'PASS' : 'FAIL'} rows laid out for a page of a table${heads ? ' with header rows' : ''}, ${name}: ${told.map(({ size, most, passes, whole }) => `${size} rows: at most ${most} in ${passes} passes, whole ${whole[0]} times and ${whole[1]} in the probe`).join('; ')}`)
  await page.close()
}
console.log(failures === 0 ? 'every check passed' : `${failures} failed`)
process.exit(failures === 0 ? 0 : 1)
