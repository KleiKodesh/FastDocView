// Kept tables in the view itself (test-data/paged-tables/table-keep-*): the pages drawn, the pass size, an edit and the saved page index
// must all give the pages the layout found (which pages those are, wordPagesCheck.mjs checks against Word).
// Then tables written here, among them random ones: the layout ends, every page starts after the one before it, every line is on a page.
//   node playwright/tableKeepCheck.mjs [<seed> [<documents>]]
import { chromium } from 'playwright'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import http from 'node:http'
import { createServer } from 'vite'

const here = path.dirname(fileURLToPath(import.meta.url))
const repository = path.resolve(here, '../..')
const fixtures = ['table-keep-rules-mode-15-v2.docx', 'table-keep-rules-no-mode-v2.docx', 'table-keep-more-rules-v1.docx', 'table-keep-more-rules-no-mode-v1.docx',
  'table-keep-formats-no-mode-word-v1.doc', 'table-keep-formats-no-mode-word-v1.odt',
  'table-keep-tall-headers-v1.docx', 'table-keep-tall-headers-no-mode-v1.docx', 'table-keep-last-rows-word-v1.rtf', 'table-keep-last-rows-word-v1.odt'].map(name => path.join(repository, 'test-data/paged-tables', name))
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore' })
  for (let i = 0; i < 150 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
}
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const base = vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
let failures = 0
const check = (name, ok, detail = '') => { if (!ok) failures++; console.log(`${ok ? 'PASS' : 'FAIL'} ${name}${ok ? '' : ` - ${detail}`}`) }

async function open(page, file, query = '', edits = {}) {
  await page.goto(`${base}${query}`)
  await page.evaluate(([f, e]) => window.__pagedViewTest.open(f, e), [file, edits])
  await settled(page)
}
const settled = page => page.waitForFunction(() => { const state = window.__pagedViewTest.state(); if (state?.lastError || state?.isStalled) throw new Error(state.lastError ?? 'stalled'); return state?.isComplete }, null, { timeout: 60_000 })
const starts = page => page.evaluate(() => window.__pagedViewTest.pageStarts().map(s => `${s.block}:${s.offset}${s.endsPageBefore ? ' ends the page before' : ''}`))
/** The first difference of two lists, in words. */
const difference = (a, b) => { const i = a.findIndex((one, k) => one !== b[k]); return i < 0 && a.length === b.length ? '' : `page ${(i < 0 ? a.length : i) + 1}: ${a[i]} / ${b[i]}` }

/**
 * Tables written here, laid out by the Pages view alone (demo/blocks.ts; 43 lines a page), in the modes of Word 2013 on and before it and
 * in passes of several sizes. A row: H header row, K its paragraphs keep with the next, W may not split, then its lines; x3: three such rows.
 */
async function checkBlocks() {
  const rowsOf = text => text.split(' ').flatMap(one => {
    const [, flags, lines, times] = /^([HKW]*)(\d+)(?:x(\d+))?$/.exec(one)
    return Array.from({ length: Number(times ?? 1) }, () => ({ isHeader: flags.includes('H'), keeps: flags.includes('K'), isWhole: flags.includes('W'), lines: Number(lines) }))
  })
  /** [lines of text, of them (the last) that keep with the next, the table's rows] ..., then five lines. */
  const blocksOf = parts => {
    let line = 0
    const paragraph = (attributes = '') => `<p data-line="${line}"${attributes}>l${line++}</p>`
    const paragraphs = (count, attributes) => Array.from({ length: count }, () => paragraph(attributes))
    return [...parts.flatMap(([texts, titles, rows]) => [...paragraphs(texts), ...paragraphs(titles, ' data-keep-next'),
      `<table>${rowsOf(rows).map(row => `<tr${row.isHeader ? ' data-header-row' : ''}${row.keeps ? ' data-row-keep' : ''}${row.isWhole ? ' data-cant-split' : ''}><td>${paragraphs(row.lines).join('')}</td></tr>`).join('')}</table>`]), ...paragraphs(5)]
  }
  let page = null
  const layOut = async (...inputs) => {
    if (!page) { page = await browser.newPage({ viewport: { width: 1000, height: 700 } }); await page.goto(`${base}blocks.html`); await page.waitForFunction(() => window.__pagedBlocksTest) }
    const result = await page.evaluate(all => window.__pagedBlocksTest.layOut(...all), inputs)
    if (!result.isComplete) { await page.close(); page = null }                 // (still laying out)
    return result
  }
  const text = result => result.starts.map(({ block, offset, y0, repeatsHeader }) => `${block}:${offset}@${Math.round(y0)}${repeatsHeader ? 'H' : ''}`).join(' ')
  /** What is wrong with the pages of `parts`, or ''. */
  const problemsOf = async (parts, mode, sizes) => {
    const drawn = await layOut(blocksOf(parts), mode, undefined, true)
    const others = []
    for (const size of sizes) others.push([size, await layOut(blocksOf(parts), mode, size)])
    const isAfter = (a, b) => a.block > b.block || (a.block === b.block && a.offset > b.offset)
    return [
      ...[['', drawn], ...others].flatMap(([size, one]) => [one.isComplete ? '' : `not laid out to its end${size && ` in passes of ${size}`}`, one.error,
        one.starts.some(start => start.breaksAnywhere || (start.offset >= 500_000_000 && start.offset < 1_000_000_000)) ? 'the guard of PagedLayout.measurePass was needed' : '',
        one.starts.every((start, i) => i === 0 || isAfter(start, one.starts[i - 1])) ? '' : `a page starts at or before the one before it: ${text(one).slice(0, 300)}`]),
      ...others.map(([size, one]) => text(one) === text(drawn) ? '' : `passes of ${size} give other pages: ${text(drawn).slice(0, 300)} / ${text(one).slice(0, 300)}`),
      drawn.missing.length === 0 ? '' : `${drawn.missing.length} lines on no page: ${drawn.missing.slice(0, 5)}`, ...drawn.problems.slice(0, 2),
    ].filter(Boolean).join('; ')
  }
  // tables that were laid out without end: header rows that keep, as high as the page, a line less with a row that may not split
  const known = [['two header rows, all rows keep', [[0, 0, 'HK5 HK5 K1x2 K19 K1x3 K5 K1x2 K28 K1x8']]], ['the same after text', [[23, 0, 'HK5 H5 K1x2 K19 K1x3 K5 K1x2 K28 K1x18']]],
    ['a header row as high as the page', [[0, 0, 'H43 1x10']]], ['a header row higher than the page', [[0, 0, 'H50 1x60']]], ['a line left under the header row', [[0, 0, 'H42 W3 1x10']]],
    ['many tall rows under header rows', [[1, 0, 'H6 HK6 1x5 58 1x4 42 1 38 1x11 18 1x5 20 1x6 11 53 1x3 54 1x12 49 1x2 36 1']]]]
  // drawn, the first page held the last rows too: the text they keep with is not in its flow (random seed 1710036992)
  known.push(['last rows that keep with the text and the header rows after them', [[38, 0, 'K1x5 1 K1x11'], [0, 2, 'H35 H5 H33 K1x10 1x4']]])
  for (const mode of [null, 11, 14, 15]) for (const [name, parts] of known) {
    const problems = await problemsOf(parts, mode, [1, 2, 20])
    check(`mode ${mode}, ${name}: laid out to its end, every line on a page`, problems === '', problems)
  }
  // random tables: the seed (printed) gives the same ones again
  let seed = Number(process.argv[2] ?? 1)
  const documents = Number(process.argv[3] ?? 60)
  const random = below => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return (seed >> 8) % below }
  const randomRows = () => {
    const rows = [], pattern = random(4), count = 2 + random(40), at = random(count), tallEvery = 4 + random(12)
    for (let i = random(2) === 0 ? 1 + random(3) : 0; i > 0; i--) rows.push(`H${random(3) === 0 ? 'K' : ''}${random(4) === 0 ? 1 + random(46) : 1 + random(8)}`)
    // every row keeps, some do, the first ones, all but one
    for (let i = 0; i < count; i++)
      rows.push(`${pattern === 0 || (pattern === 1 && random(4) === 0) || (pattern === 2 && i < at) || (pattern === 3 && i !== at) ? 'K' : ''}${random(6) === 0 ? 'W' : ''}${random(tallEvery) === 0 ? 2 + random(60) : 1}`)
    return rows.join(' ')
  }
  let pagesWithProblems = 0
  for (let i = 0; i < documents; i++) {
    const from = seed, mode = random(2) ? 15 : null
    const parts = Array.from({ length: 1 + random(3) }, () => [random(45), random(4), randomRows()])
    const problems = await problemsOf(parts, mode, [[1, 2, 3, 20][random(4)]])
    if (problems) { pagesWithProblems++; console.log(`  seed ${from}, mode ${mode}: ${problems}\n    ${JSON.stringify(parts)}`) }
  }
  check(`${documents} random documents: laid out to their end, every line on a page`, pagesWithProblems === 0, `${pagesWithProblems} of them wrong (above)`)
}

try {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  for (const file of fixtures) {
    const name = path.basename(file)
    await open(page, file)
    const found = await starts(page)
    const saved = await page.evaluate(() => window.__pagedViewTest.savedPageStarts().map(s => `${s.block}:${s.offset}${s.endsPageBefore ? ' ends the page before' : ''}`))
    check(`${name}: the saved page index gives the same page starts`, difference(found, saved) === '', difference(found, saved))
    // every paragraph's first line in one drawn page's text area, that of the page the layout put it on
    const wrong = await page.evaluate(async () => {
      const test = window.__pagedViewTest, starts = test.pageStarts(), blocks = []
      for (let more = null; !more || more.length > 0; blocks.push(...more))
        more = await (await fetch(`/api/documents/${test.documentId()}/blocks?first=${blocks.length}&count=500`)).json()
      const expected = new Map(), drawn = new Map()
      for (const { index, html } of blocks) {
        const root = document.createElement('div'); root.innerHTML = html
        const range = document.createRange(); range.setStart(root, 0)
        for (const paragraph of root.querySelectorAll('p')) {
          const text = paragraph.textContent.trim()
          if (!text || expected.has(text)) continue
          range.setEndBefore(paragraph)
          const offset = range.toString().length
          expected.set(text, starts.filter(s => s.block < index || (s.block === index && s.offset <= offset)).length)
        }
      }
      for (let number = 1; number <= starts.length; number++) {
        await test.goToPage(number)
        const { block, offset } = starts[number - 1]
        const find = () => document.querySelector(`.paged-page[data-block="${block}"][data-offset="${offset}"]:not(.paged-page-loading)`)
        for (let i = 0; i < 200 && !find(); i++) await new Promise(r => setTimeout(r, 10))
        const body = find()?.querySelector('.paged-page-body')
        if (!body) return [`page ${number} is not drawn`]
        const area = body.getBoundingClientRect()
        for (const paragraph of body.querySelectorAll('p')) {
          const rect = [...paragraph.getClientRects()].find(r => r.width > 0 && r.height > 0)
          if (!rect || rect.left >= area.right || rect.right <= area.left || rect.top >= area.bottom - 1 || rect.top < area.top - 1) continue      // (above: it began on the page before)
          // (the part of a cut row shown on the page before is clipped away above its first box, under the repeated header rows)
          const rest = paragraph.closest('.paged-cut-rest')
          if (rest && rect.top < rest.getClientRects()[0].top - 1) continue
          const text = paragraph.textContent.replace(/\u200b/g, '').trim()     // the mark's line after a break (buildFlow)
          // a repeated header row is on every page of its table: the first counts
          if (text && drawn.get(text)?.at(-1) !== number && !(drawn.has(text) && paragraph.closest('tr[data-header-row]'))) drawn.set(text, [...drawn.get(text) ?? [], number])
        }
      }
      return [...expected].filter(([text, number]) => (drawn.get(text) ?? []).join() !== String(number)).map(([text, number]) => `"${text}" is laid out on page ${number}, drawn on ${drawn.get(text) ?? 'none'}`)
    })
    check(`${name}: the pages drawn hold what the layout put on them`, wrong.length === 0, `${wrong.length} texts: ${wrong.slice(0, 3).join('; ')}`)
    for (const size of [1, 2, 20]) {
      await open(page, file, `?pagesPerPass=${size}`)
      const other = await starts(page)
      check(`${name}: the same page starts in passes of ${size}`, difference(found, other) === '', difference(found, other))
    }
  }
  // an edit gives the pages the edited document has when it is opened, and its undo the pages there were
  for (const [file, title] of [[fixtures[0], 'TitleTall'], [fixtures[0], 'TitleFull'], [fixtures[0], 'TwoTitlesTall'], [fixtures[1], 'TitleTall'], [fixtures[1], 'TwoTitlesTall'], [fixtures[2], 'TitleHeaderFull']]) {
    await open(page, file)
    const before = await starts(page)
    const { block, full, short, titleHtml, free } = await page.evaluate(async title => {
      const blocks = await (await fetch(`/api/documents/${window.__pagedViewTest.documentId()}/blocks?first=0&count=500`)).json()
        , { index } = blocks.find(one => one.html.includes(`${title} title 0`))
      let block = index + 1
      while (!blocks[block].html.startsWith('<table')) block++
      const root = document.createElement('div'); root.innerHTML = blocks[block].html
      for (const row of [...root.querySelector('table').rows].slice(6)) row.remove()
      return { block, full: blocks[block].html, short: root.innerHTML, titleHtml: blocks[block - 1].html, free: blocks[block - 1].html.replace(' data-keep-next', '') }
    }, title)
    const edits = [['rows deleted until the table fits', block, short, full], ['the title no longer keeps', block - 1, free, titleHtml]]
    for (const [what, at, html] of edits) {
      await open(page, file, '', { [at]: html })
      const fresh = await starts(page)
      await open(page, file)
      await page.evaluate(block => window.__pagedViewTest.jumpToBlock(block), block)
      await page.evaluate(([at, html]) => window.__pagedViewTest.editBlock(at, html), [at, html])
      await settled(page)
      const after = await starts(page)
      const name = `${path.basename(file)} ${title}, ${what}`
      check(`${name}: it changed the pages`, difference(before, fresh) !== '')
      check(`${name}: the pages of the edited document`, difference(after, fresh) === '', difference(after, fresh))
      const problems = await page.evaluate(() => window.__pagedViewTest.verify())
      check(`${name}: the drawn pages end where the next begins`, problems.length === 0, JSON.stringify(problems.slice(0, 2)))
      await page.evaluate(at => window.__pagedViewTest.editBlock(at, null), at)
      await settled(page)
      const undone = await starts(page)
      check(`${name}, undone: the pages there were`, difference(undone, before) === '', difference(undone, before))
    }
  }
  await checkBlocks()
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exitCode = failures === 0 ? 0 : 1
