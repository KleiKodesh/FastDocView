// The edges of a page: every letter on one page and only one, the first line whole, every footnote on its reference's page.
//   node playwright/pageEdgesCheck.mjs [--tree <repository>] [--only <part of a file's name>]        PAGED_VIEW_BROWSER: another browser's path
// Each file once lost or doubled something there (NOTES.md "The edges of a page"). One browser for each file.
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import { createServer } from 'vite'

const argv = process.argv.slice(2), at = argv.indexOf('--tree')
const tree = path.resolve(at < 0 ? path.join(path.dirname(fileURLToPath(import.meta.url)), '../..') : argv[at + 1])
const onlyAt = argv.indexOf('--only'), only = onlyAt < 0 ? '' : argv[onlyAt + 1]
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
/** file: the blocks looked at (all when none is given: a long document's faults are on a few pages) */
const FILES = [
  ['word-lists/list-formats-v1-a.docx', 'a list whose paragraphs leave the space between them out: the first line of a page'],
  ['libreoffice/sw/qa/extras/layout/data/abi11870-2.odt', 'a table row in the last line\'s gap over footnotes'],
  ['libreoffice/sw/qa/extras/layout/data/tdf148897.odt', 'a floating picture that does not fit, beside the lines of a paragraph that began its page'],
  ['libreoffice/sw/qa/extras/ww8export/data/tdf132094_transparentPageImage.doc', 'a floating shape that does not fit, a table after it'],
  ['libreoffice/sw/qa/extras/layout/data/tdf138039.odt', 'a page-high floating picture in an empty paragraph'],
  ['libreoffice/sw/qa/core/data/ooxml/pass/fdo78904_fileHang.docx', 'a row cut by the page under repeated header rows'],
  ['apache-tika/testWORD_2006ml.doc', 'a cover with floating boxes at its foot, among objects placed on the page'],
  ['libreoffice/sw/qa/extras/ooxmlexport/data/tdf133065.odt', 'a justified paragraph cut before the line whose object does not fit'],
  ['libreoffice/sw/qa/core/doc/data/at-char-image-copy.odt', 'a picture far below its line, which Chromium moves on though it fits'],
  ['libreoffice/sw/qa/extras/layout/data/tdf135035.odt', 'a text box as wide as its text: it was a letter wide and higher than the page'],
  ['paged-spacing/contextual-spacing-v1.docx', 'paragraphs with a page break before: their first line begins at their top'],
  ['libreoffice/sw/qa/core/data/odt/fail/forcepoint-xstor-1.odt', 'a page that begins at a whole row under repeated header rows, the next one inside a row'],
  ['libreoffice/sw/qa/extras/ooxmlexport/data/FDO77715.docx', 'a table of contents: a tab gives way to the page number written after it, no line of it in two', [0, 60]],
  ['libreoffice/sw/qa/core/data/rtf/fail/forcepoint-4.rtf', 'a page that begins with the empty line after a paragraph\'s last break', [890, 925]],
  ['paged-float/kept-heading-tall-float.docx', 'a kept heading that fills the page with the next paragraph\'s tall picture'],
  ['paged-float/kept-chain-float.docx', 'kept paragraphs above the line whose picture does not fit'],
  ['paged-float/tall-float-under-space.docx', 'a picture nearly as high as the page under its paragraph\'s space before: lifted'],
  ['paged-float/several-floats.docx', 'pictures of several paragraphs on a page, one of which does not fit'],
  ['paged-float/object-higher-than-page-with-notes.docx', 'an object higher than the page its notes leave: cut at its foot, not gone on with'],
  ['paged-float/low-object-over-notes-1.docx', 'an object far below its line on a page with a note: lower than the page'],
  ['paged-float/low-object-over-notes-2.docx', 'an object far below its line on a page with a note: on the page, not over the note'],
  ['paged-float/low-object-over-notes-3.docx', 'an object far below its line on a page with a note: over the note'],
  ['paged-tables/cut-row-four-lines-beside-five.docx', 'a cut row, a cell of four lines beside one of five: both end with the last line that fits'],
  ['paged-tables/cut-row-line-left-at-foot.docx', 'a cut row whose line Chromium 131 leaves at the foot though it does not fit'],
  ['paged-tables/row-with-turned-drawing-begins-page.docx', 'a page that begins with a row whose turned drawing reaches above it'],
  ['paged-sections/narrower-next-page.docx', 'a paragraph that goes on to a page with narrower text, of its own continuous section: no line twice'],
  ['paged-sections/wider-next-page.docx', 'a paragraph that goes on to a page with wider text: no line on neither'],
  ['paged-sections/narrower-next-page-table.docx', 'a table that goes on to a page with narrower text: no row twice'],
  ['paged-sections/wider-next-page-table.docx', 'a table that goes on to a page with wider text: no row on neither'],
  ['paged-tables/many-rows-cant-split-v1.docx', 'rows that may not split: none twice after the last (Chromium 131)'],
  ['paged-tables/rows-keep-with-next-v1.docx', 'a row kept with the next that ends at the page\'s foot: painted where it is told (Chromium 131)'],
  ['paged-float/tall-floats-after-headings.docx', 'tall pictures of paragraphs after headings'],
  ...Object.entries({
    short: 'three paragraphs of a section with other margins', long: 'sixty of them', landscape: 'on another paper', columns: 'in two columns', carried: 'under a note that goes on over them',
    far: 'a flow that ends past what is read at once', 'noted-pages': 'the note on the third page',
  }).map(([name, what]) => [`paged-footnotes/section-after-notes-${name}-v1.docx`, `a footnote, the pages of the next section, a continuous one after it: ${what}`]),
  ['apache-poi/parentinvguid.doc', 'headings kept with the next page\'s text'],
  ['paged-real/hon-yosef.doc', 'a raised note mark on a page\'s first line', [545, 600]],
]
/** The letters each page shows, its first line's cut (px) and the footnotes under it. */
const look = ([from, to]) => [...document.querySelectorAll('.paged-page')].filter(page => !page.classList.contains('paged-page-loading') && page.querySelector('.paged-page-body')).map(page => {
  const paper = page.getBoundingClientRect(), element = page.querySelector('.paged-page-body'), body = element.getBoundingClientRect(), top = element.matches('.paged-page-body-open') ? paper.top : body.top
  const seen = [], outside = [], range = document.createRange()
  let cut = 0
  const isWhole = Number(page.dataset.offset) === 0             // (a page that starts inside a paragraph cuts a letter taller than its line: NOTES.md)
  // where the letter itself begins, in a box that is its font's (a raised or accented one has room above it); up to three quarters of a pixel of its soft edge is none
  const pen = document.createElement('canvas').getContext('2d')
  const inkTop = (node, i, box) => { const { fontStyle, fontWeight, fontSize, fontFamily } = getComputedStyle(node.parentElement); pen.font = `${fontStyle} ${fontWeight} ${fontSize} ${fontFamily}`; const size = pen.measureText(node.data[i]); return box.top + size.fontBoundingBoxAscent - size.actualBoundingBoxAscent }
  const isShown = box => { const x = (box.left + box.right) / 2, y = (box.top + box.bottom) / 2; return x > paper.left && x < paper.right && y > top && y < body.bottom }
  // (the rows a page hands on to the next one take no room there and are not painted; their letters keep a place)
  const isHandedOn = one => getComputedStyle(one).visibility === 'collapse'
  for (const block of element.querySelectorAll('.paged-block')) {
    if (block.dataset.block < from || block.dataset.block > to) continue
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
    let place = 0
    const rest = block.querySelector(':scope > .paged-cut-rest'), restTop = rest ? rest.getClientRects()[0].top : -Infinity     // (rows cut under repeated header rows: clipped at its top)
    // (what the page adds itself is not counted: a letter has the same place on every page)
    const isAdded = node => node.parentElement.closest('.paged-repeated-header, .paged-mark-line') !== null
    for (let node = walker.nextNode(); node; place += isAdded(node) ? 0 : node.data.length, node = walker.nextNode()) {
      if (isAdded(node) || node.parentElement.closest('style, script, tr[data-header-row]') || isHandedOn(node.parentElement)) continue
      for (let i = 0; i < node.data.length; i++) {
        if (/[\s\p{M}\p{Cf}]/u.test(node.data[i])) continue
        range.setStart(node, i); range.setEnd(node, i + 1)
        const box = range.getBoundingClientRect()
        if (box.width === 0) continue
        // (a drawing's letter is where the drawing is: Chromium 131 tells those over the top of a page's column at the foot of the one before, and paints them right)
        const drawing = node.parentElement.closest('svg')
        if (isShown(box) && (!drawing || [...drawing.getClientRects()].some(part => part.left < paper.right && part.right > paper.left)) && (box.top + box.bottom) / 2 > restTop) { seen.push(`${block.dataset.block}:${place + i}`); if (box.top < top && isWhole) cut = Math.max(cut, top - inkTop(node, i, box) - 0.75) } else outside.push(`${block.dataset.block}:${place + i}`)
      }
    }
  }
  const references = [...element.querySelectorAll('.note-reference[data-note-kind="footnote"]')].filter(one => isShown(one.getBoundingClientRect()) && one.closest('.paged-block')?.dataset.block >= from && one.closest('.paged-block')?.dataset.block <= to).map(one => one.textContent)
  // a paragraph with a page break before: how far its first line's middle stands below where a line at its top has it (px)
  let above = 0
  for (const paragraph of element.querySelectorAll('.paged-block [data-page-break-before]:not(table, td *, th *)')) {
    const text = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT, node => /\S/.test(node.data) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP).nextNode()
    if (!text || paragraph.querySelector('img, .word-shape, .text-box')) continue
    range.setStart(text, text.data.search(/\S/)); range.setEnd(text, text.data.search(/\S/) + 1)
    const box = range.getBoundingClientRect(), style = getComputedStyle(paragraph)
    if (isShown(box)) above = Math.max(above, (box.top + box.bottom) / 2 - paragraph.getBoundingClientRect().top - parseFloat(style.paddingTop) - parseFloat(style.borderTopWidth) - Math.max(box.height, parseFloat(style.lineHeight) || 0) / 2)
  }
  // the rows of a table told where they are not painted: a hit test at a row's first letter finds another row, or none (an older Chromium tells a row that moved whole at its old place)
  const elsewhere = []
  for (const row of element.querySelectorAll('.paged-block tr')) {
    const text = document.createTreeWalker(row, NodeFilter.SHOW_TEXT, node => /\S/.test(node.data) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP).nextNode()
    if (!text || text.parentElement.closest('tr') !== row || isHandedOn(row)) continue
    range.setStart(text, text.data.search(/\S/)); range.setEnd(text, text.data.search(/\S/) + 1)
    const box = range.getBoundingClientRect(), x = (box.left + box.right) / 2, y = (box.top + box.bottom) / 2, top = document.elementFromPoint(x, y)
    const rest = row.closest('.paged-cut-rest')?.getClientRects()[0].top ?? -Infinity
    if (box.width === 0 || !isShown(box) || y <= rest || !top || !element.contains(top)) continue
    if (top.closest('.word-shape, .text-box, img, svg') !== text.parentElement.closest('.word-shape, .text-box')) continue    // (an object stands over it)
    if (!row.contains(document.caretRangeFromPoint(x, y)?.startContainer ?? null)) elsewhere.push(text.data.trim().slice(0, 12))
  }
  return { key: `${page.dataset.block}:${page.dataset.offset}`, elsewhere, above, seen, outside, cut, references, marks: [...page.querySelectorAll('.paged-note .note-mark')].map(one => one.textContent) }
})

const server = spawn(path.join(tree, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(tree, 'FastDocView.DevServer'), stdio: 'ignore', env: { ...process.env, ASPNETCORE_URLS: devUrl } })
const vite = await createServer({ configFile: path.join(tree, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
let failed = 0
try {
  for (let i = 0; i < 150 && !(await fetch(`${devUrl}/api/memory`).then(r => r.ok, () => false)); i++) await new Promise(r => setTimeout(r, 200))
  await vite.listen()
  for (const [file, what, blocks = [0, 1e9]] of FILES.filter(([file]) => file.includes(only))) {
    const browser = await chromium.launch({ executablePath: process.env.PAGED_VIEW_BROWSER, args: ['--no-sandbox'] })
    try {
      const page = await browser.newPage({ viewport: { width: 1500, height: 1300 } })
      await page.goto(vite.resolvedUrls.local[0])
      await page.evaluate(name => window.__pagedViewTest.open(name), path.join(tree, 'test-data', file))
      await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 180000 })
      const starts = await page.evaluate(() => window.__pagedViewTest.pageStarts()), pagesOf = new Map(), all = new Set(), faults = new Set()
      for (const [n, start] of starts.entries()) {
        if (start.block > blocks[1] || (starts[n + 1]?.block ?? 1e9) < blocks[0]) continue
        await page.evaluate(number => window.__pagedViewTest.goToPage(number), n + 1)
        await page.waitForTimeout(80)
        await page.waitForFunction(() => !document.querySelector('.paged-page-loading'), null, { timeout: 30000 })
        for (const drawn of await page.evaluate(look, blocks)) {
          for (const letter of drawn.seen) pagesOf.set(letter, (pagesOf.get(letter) ?? new Set()).add(drawn.key))
          for (const letter of drawn.outside) all.add(letter)
          if (drawn.cut > 0) faults.add(`page ${drawn.key}: ${drawn.cut.toFixed(1)} px of its first line cut`)
          if (drawn.elsewhere.length) faults.add(`page ${drawn.key}: ${drawn.elsewhere.length} rows not painted where they are told: ${drawn.elsewhere.slice(0, 3)}`)
          if (drawn.above > 3) faults.add(`page ${drawn.key}: ${drawn.above.toFixed(1)} px over the first line of a paragraph with a page break before`)
          // (a note no line of which has room goes to the next page whole, as in Word: its carry)
          const next = starts[starts.findIndex(one => `${one.block}:${one.offset}` === drawn.key) + 1], moved = (next?.carry ?? []).filter(one => one.shown === 0).length
          const without = drawn.references.filter(mark => !drawn.marks.includes(mark))
          if (without.length > moved) faults.add(`page ${drawn.key}: no note for ${without}`)
        }
      }
      const lost = [...all].filter(letter => !pagesOf.has(letter)), twice = [...pagesOf].filter(([, on]) => on.size > 1).map(([letter]) => letter)
      if (pagesOf.size === 0) faults.add('nothing seen')
      if (lost.length) faults.add(`${lost.length} letters on no page: ${lost.slice(0, 4)}`)
      if (twice.length) faults.add(`${twice.length} letters on two pages: ${twice.slice(0, 4)}`)
      console.log(`${faults.size ? 'FAIL' : 'PASS'} ${what} (${file}): ${pagesOf.size} letters${faults.size ? '; ' + [...faults].slice(0, 6).join('; ') : ''}`)
      failed += faults.size ? 1 : 0
    } finally { await browser.close() }
  }
} finally { await vite.close(); server.kill() }
process.exitCode = failed ? 1 : 0
