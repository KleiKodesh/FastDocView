// The measurer's columns stay where the browser can place them (pagedMeasurer.ts COORDINATE_LIMIT):
// 1. the browser itself: the column where places stop being told apart is the one the constant says;
// 2. a pass that reaches the limit ends there and the next goes on: the same pages as without it (a limit lowered to a few columns, as
//    a document of 15,000 pages in one block takes minutes).
// 3. a document that really passes it: a paragraph of 1,300 pages of five lines on very wide paper (88 inches), so that the
//    limit comes at about 1,320 columns, and 60 paragraphs with a page break before each, all in one pass. Without the limit
//    (--no-limit) the pages of the last paragraphs are lost.
//   node playwright/columnsCheck.mjs [--no-limit]
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url))
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : { channel })
let failures = 0
const report = (name, isRight, facts) => { if (!isRight) failures++; console.log(`${isRight ? 'PASS' : 'FAIL'}  ${name} ${JSON.stringify(facts)}`) }
try {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  page.on('console', m => { if (m.text().startsWith('Q')) console.log(m.text().slice(0,400)) }); page.on('pageerror', error => { console.log('page error', error.message); failures++ })
  await page.goto(vite.resolvedUrls.local[0])
  const limit = await page.evaluate(() => {
    const width = 600, gap = 1632, count = 24000, box = document.createElement('div'), text = document.createElement('p')
    box.style.cssText = `position:fixed;left:-100000px;top:0;width:${width}px;height:20px;column-width:${width}px;column-gap:${gap}px;column-fill:auto;contain:strict`
    text.style.cssText = 'margin:0;font:16px/20px Arial'
    text.innerHTML = 'x<br>'.repeat(count)
    box.append(text); document.body.append(box)
    const range = document.createRange(), left = box.getBoundingClientRect().left
    const at = i => { range.selectNodeContents(text.childNodes[i * 2]); return range.getBoundingClientRect().left - left }
    let low = 0, high = count
    while (low < high) { const middle = (low + high) >> 1; if (Math.abs(at(middle) - middle * (width + gap)) > 1) high = middle; else low = middle + 1 }
    const found = { firstWrongColumn: low, itsPlace: low * (width + gap), reported: at(low), lastColumn: at(count - 1) }
    box.remove()
    return found
  })
  report('the browser places nothing past 2^25 px', limit.itsPlace > 2 ** 25 && limit.itsPlace - 2232 <= 2 ** 25 && limit.reported === 2 ** 25 && limit.lastColumn === 2 ** 25, limit)

  const cut = await page.evaluate(async source => {
    const { PagedView } = await import(source)
    const { createDemoViewport } = await import('/demoViewport.ts')
    const host = document.getElementById('pages')
    const section = { firstBlockIndex: 0, textWidthTwips: 9000, columnLeftTwips: 1440, topMarginTwips: 1440, bottomMarginTwips: 1440, pageWidthTwips: 11906,
      pageHeightTwips: 8000, columnCount: 1, columnSpacingTwips: 720, hasColumnSeparator: false, start: 'NextPage', isRightToLeft: false, hasTitlePage: false,
      isColumnBalanceOff: false, headerDistanceTwips: 700, footerDistanceTwips: 700, pageNumberStart: -1 }
    const words = n => 'lorem ipsum '.repeat(n)
    const paragraph = (n, extra = '') => `<p style="margin:0 0 8px;font:16px/20px Arial;orphans:2;widows:2"${extra}>${words(n)}</p>`
    const table = `<table style="border-collapse:collapse;width:100%">${Array.from({ length: 90 }, (_, i) => `<tr><td style="border:1px solid;font:16px/20px Arial">${words(5 + i * 11 % 40)}</td><td style="border:1px solid">${i}</td></tr>`).join('')}</table>`
    const blocks = [paragraph(20), paragraph(9000), paragraph(30), table, ...Array.from({ length: 60 }, (_, i) => paragraph(10 + i * 7 % 50, i % 9 === 8 ? ' data-page-break-before' : '')), paragraph(3000)]
    const layOut = async columns => {
      let viewport
      const view = new PagedView(host, { knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: '', isRightToLeft: false,
        sections: [section], anchors: [], weights: Int32Array.from(blocks, html => html.length),
        renderBlocks: async (first, count) => blocks.slice(first, first + count).map((html, i) => ({ index: first + i, html })) }, { viewport: viewport = createDemoViewport(host, () => view) })
      if (columns) view.measurer.coordinateLimit = columns * (600 + 2 * 794) + 2 * 794
      for (let k = 0; k < 3000 && !view.pageInfo().isExact; k++) await new Promise(resolve => setTimeout(resolve, 10))
      const pages = view.layout.regions.flatMap(region => region.kind === 'gap' ? ['gap'] : Array.from({ length: region.run.pages.length }, (_, i) => { const s = region.run.pages.startAt(i); return `${s.block}:${s.offset}:${s.y0}:${s.blanksBefore ?? 0}` }))
      const passes = view.layout.passes
      view.dispose(); viewport.dispose()
      return { pages, passes }
    }
    const whole = await layOut(0)
    return [3, 7, 14].map(columns => ({ columns })).reduce(async (all, { columns }) => {
      const done = await all, got = await layOut(columns), at = got.pages.findIndex((start, i) => start !== whole.pages[i])
      return [...done, { columns, passes: [whole.passes, got.passes], pages: [whole.pages.length, got.pages.length], firstDifferent: at < 0 ? null : [whole.pages[at], got.pages[at]] }]
    }, Promise.resolve([]))
  }, `/@fs/${path.join(here, '../src/index.ts').replaceAll('\\', '/')}`)
  for (const facts of cut) report(`passes of at most ${facts.columns} columns: the same pages`, facts.firstDifferent === null && facts.pages[0] === facts.pages[1] && facts.passes[1] > facts.passes[0], facts)
  const wide = await page.evaluate(async ([source, isUnlimited]) => {
    const { PagedView } = await import(source)
    const { createDemoViewport } = await import('/demoViewport.ts')
    const host = document.getElementById('pages'), lines = 6500, breaks = 60
    const section = { firstBlockIndex: 0, textWidthTwips: 123840, columnLeftTwips: 1440, topMarginTwips: 300, bottomMarginTwips: 300, pageWidthTwips: 126720,
      pageHeightTwips: 2125, columnCount: 1, columnSpacingTwips: 720, hasColumnSeparator: false, start: 'NextPage', isRightToLeft: false, hasTitlePage: false,
      isColumnBalanceOff: false, headerDistanceTwips: 0, footerDistanceTwips: 0, pageNumberStart: -1 }
    const html = `<p style="margin:0;font:16px/20px Arial;orphans:1;widows:1">${'x<br>'.repeat(lines - 1)}x</p>`
    const blocks = [html, ...Array.from({ length: breaks }, () => '<p style="margin:0;font:16px/20px Arial;break-before:column" data-page-break-before>y</p>')]
    let viewport
    const view = new PagedView(host, { knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: '', isRightToLeft: false,
      sections: [section], anchors: [], weights: Int32Array.from(blocks, html => html.length),
      renderBlocks: async (first, count) => blocks.slice(first, first + count).map((html, i) => ({ index: first + i, html })) }, { viewport: viewport = createDemoViewport(host, () => view) })
    const m = view.measurer.measure.bind(view.measurer); view.measurer.measure = (...a) => { const t = Math.round(performance.now()); console.log('Q measure ' + t + ' from ' + a[2].block + ':' + a[2].offset + ' items ' + a[3].length); const r = m(...a); console.log('Q measured ' + Math.round(performance.now() - t) + ' starts ' + r.starts.length + ' next ' + JSON.stringify(r.starts.at(-1))); return r }
    const facts2 = () => [...host.querySelectorAll('.paged-page')].map(p => p.dataset.block + ':' + p.dataset.offset + (p.classList.contains('paged-page-loading') ? 'L' : '')).join(' ');
    (function tick() { console.log('Q frame ' + Math.round(performance.now()) + ' ' + facts2() + ' box ' + view.measurer.box.querySelectorAll('.paged-block').length); requestAnimationFrame(tick) })()
    if (isUnlimited) view.measurer.coordinateLimit = Infinity
    const until = performance.now() + 240_000
    while (!view.pageInfo().isExact && performance.now() < until) await new Promise(resolve => setTimeout(resolve, 50))
    const starts = view.layout.regions.flatMap(region => region.kind === 'gap' ? [] : Array.from({ length: region.run.pages.length }, (_, i) => region.run.pages.startAt(i)))
    const long = lines / 5, wrong = starts.findIndex((start, i) => i < long ? start.block !== 0 || Math.abs(start.y0 - i * 100) > 0.01 : start.block !== i - long + 1)
    const facts = { isExact: view.pageInfo().isExact, wanted: long + breaks, pages: starts.length, passes: view.layout.passes, firstWrongPage: wrong < 0 ? null : wrong + 1 }
    view.dispose(); viewport.dispose()
    return facts
  }, [`/@fs/${path.join(here, '../src/index.ts').replaceAll('\\', '/')}`, process.argv.includes('--no-limit')])
  report('more pages than the browser has places for', wide.isExact && wide.firstWrongPage === null && wide.pages === wide.wanted && wide.passes > 1, wide)
} finally { await browser.close(); await vite.close() }
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exit(failures === 0 ? 0 : 1)
