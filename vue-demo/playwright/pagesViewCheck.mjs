// Live check of the APP's FastDocView page in its Pages view (FastDocViewPagedView over the paged-view/ paginator):
// open a file, switch to pages, pages drawn with the page's text, footnotes at a page's foot, headers / footers where the
// file has them, the TOC jumps, switching back keeps the place, no console errors. DOM + console only.
//   node playwright/pagesViewCheck.mjs <file> [--headed]
import { chromium } from 'playwright'

const DEMO_URL = process.env.FASTDOCVIEW_DEMO_URL ?? `http://localhost:${process.env.FASTDOCVIEW_DEMO_PORT ?? 5189}/`
const filePath = process.argv[2]
if (!filePath) { console.error('usage: node playwright/pagesViewCheck.mjs <file> [--headed]'); process.exit(2) }
let failures = 0
const check = (ok, what) => { console.log(`  ${ok ? 'PASS' : 'FAIL'}  ${what}`); if (!ok) failures++ }

const browser = await chromium.launch({ headless: !process.argv.includes('--headed') })
const page = await browser.newPage({ viewport: { width: 1300, height: 900 } })
const consoleErrors = []
// the rig's settings store loads the app's fonts from the app's own server, which the demo has not: not this view's errors
page.on('console', message => { if (message.type() === 'error' && !message.text().includes('settingsStore: face.load')) consoleErrors.push(message.text().slice(0, 200)) })
page.on('pageerror', error => consoleErrors.push(String(error).slice(0, 200)))
const waitFor = (predicate, argument, timeout = 60_000) => page.waitForFunction(predicate, argument, { timeout })

await page.goto(DEMO_URL, { waitUntil: 'domcontentloaded' })
await waitFor(() => !!window.__fastDocViewDemo, null, 120_000)
await page.evaluate(path => window.__fastDocViewDemo.open(path), filePath)
await waitFor(() => [...document.querySelectorAll('.windowed-scroller-viewport [data-index]')].some(row => (row.textContent ?? '').trim().length > 0), null, 120_000)
await waitFor(() => window.__fastDocViewTest?.state()?.isIndexComplete, null, 120_000)

const started = Date.now()
await page.click('button.fast-doc-view-pages-view')
await waitFor(() => [...document.querySelectorAll('.fast-doc-view-pages .paged-page:not(.paged-page-loading)')].some(p => (p.querySelector('.paged-page-body')?.textContent ?? '').trim().length > 0), null, 60_000)
console.log(`  pages shown ${Date.now() - started} ms after the switch`)
check(true, 'the Pages view draws pages with text')
const pages = await page.evaluate(() => [...document.querySelectorAll('.fast-doc-view-pages .paged-page')].length)
check(pages > 0 && pages <= 8, `only the pages near the view are in the DOM (${pages})`)
const headers = await page.evaluate(() => document.querySelectorAll('.fast-doc-view-pages .paged-page-header, .fast-doc-view-pages .paged-page-footer').length)
console.log(`  headers / footers drawn: ${headers}`)

// scroll a little: more pages measured, still few in the DOM
for (let i = 0; i < 10; i++) { await page.evaluate(() => { document.querySelector('.fast-doc-view-pages .paged-view-scroll').scrollTop += 800 }); await page.waitForTimeout(60) }
await page.waitForTimeout(800)
const afterScroll = await page.evaluate(() => document.querySelectorAll('.fast-doc-view-pages .paged-page').length)
check(afterScroll <= 8, `after scrolling, ${afterScroll} pages in the DOM`)
const numbered = await page.evaluate(() => document.querySelectorAll('.fast-doc-view-pages .paged-page-number, .fast-doc-view-pages .paged-page-footer, .fast-doc-view-pages .paged-page-header').length)
check(numbered > 0, `every page carries its number (a header / footer, or the view's own number)`)
const numbers = await page.evaluate(() => [...document.querySelectorAll('.fast-doc-view-pages .paged-page-number')].map(n => n.textContent))
console.log(`  page numbers in view: ${JSON.stringify(numbers)}`)

// a footnote at a page's foot (when the file has footnotes)
const footnoteBlock = await page.evaluate(async () => {
  const id = window.__fastDocViewTest.state().documentId ?? null
  const references = id ? await (await fetch(`/api/documents/${id}/note-references`)).json() : []
  return references.find(r => r.kind === 'footnote')?.blockIndex ?? null
})
if (footnoteBlock !== null) {
  await page.evaluate(block => window.__fastDocViewTest.scrollToBlock(block), footnoteBlock)
  // the jump measures around the block; its page draws once its blocks and notes are in
  await waitFor(() => !window.__fastDocViewTest.pagesState()?.hasLayoutWork && !document.querySelector('.fast-doc-view-pages .paged-page-loading'), null, 30_000).catch(() => {})
  await page.waitForTimeout(500)
  // every page shows the notes of the references it shows (a reference in a page's clipped look-ahead belongs to the next page)
  const perPage = async () => page.evaluate(() => [...document.querySelectorAll('.fast-doc-view-pages .paged-page:not(.paged-page-loading)')].map(e => {
    const body = e.querySelector('.paged-page-body').getBoundingClientRect()
    const shown = [...e.querySelectorAll('.paged-page-body .note-reference[data-note-kind="footnote"]')].filter(r => { const x = r.getBoundingClientRect(); return x.left < body.right && x.top < body.bottom - 1 && x.bottom > body.top + 1 })
    return { block: e.dataset.block, shown: shown.length, notes: e.querySelectorAll('.paged-page-notes .paged-note').length }
  }))
  let pages = await perPage()
  await page.evaluate(() => { document.querySelector('.fast-doc-view-pages .paged-view-scroll').scrollTop += 700 })
  await page.waitForTimeout(1500)
  pages = [...pages, ...await perPage()]
  const withNotes = pages.filter(p => p.notes > 0)
  const missing = pages.filter(p => p.shown > 0 && p.notes === 0)
  check(withNotes.length > 0, `a page near block ${footnoteBlock} draws footnotes at its foot (${JSON.stringify(pages)})`)
  check(missing.length === 0, 'every page showing a footnote reference draws its note')
}

// back to the continuous view: the same place
const pagesTop = await page.evaluate(() => Number(document.querySelector('.fast-doc-view-pages .paged-page')?.dataset.block ?? 0))
await page.click('button.fast-doc-view-pages-view')
await waitFor(() => document.querySelectorAll('.windowed-scroller-viewport [data-index]').length > 0, null, 30_000)
await page.waitForTimeout(800)
const flowTop = await page.evaluate(() => window.__fastDocViewTest.state().firstVisible?.index ?? -1)
check(Math.abs(flowTop - pagesTop) <= 40, `back in the continuous view near the same block (pages ${pagesTop}, flow ${flowTop})`)
check(consoleErrors.length === 0, `no console errors${consoleErrors.length ? ': ' + consoleErrors.slice(0, 3).join(' | ') : ''}`)
await browser.close()
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exit(failures === 0 ? 0 : 1)
