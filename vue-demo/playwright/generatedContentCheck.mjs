// Live check: a web archive's ::before / ::after text is drawn as real DOM text (spans), so the page's search highlighter marks it
// and Enter steps to it; it is styled as the pseudo-element was, copies as Edge copies a page with real pseudo-elements (checked
// against Chromium itself on the same markup), and ::first-letter / ::first-line still apply. DOM + the DEV hook, no screenshots.
//   node playwright/generatedContentCheck.mjs <output folder>
import { chromium } from 'playwright'
import fs from 'node:fs'
import path from 'node:path'

const DEMO_URL = process.env.FASTDOCVIEW_DEMO_URL ?? `http://localhost:${process.env.FASTDOCVIEW_DEMO_PORT ?? 5189}/`
const folder = process.argv[2]
if (!folder) { console.error('usage: node playwright/generatedContentCheck.mjs <output folder>'); process.exit(2) }
const css = [
  'p.z::before { content:"Zebra "; color:#C00000; font-weight:bold; }',
  'p.z::after { content:" [end]"; color:#0070C0; }',
  'q.k::before { content: open-quote "Q" ; } q.k::after { content: close-quote; }',
  'p.letter::before { content:"Wide "; } p.letter::first-letter { font-size:200%; color:#00B050; }',
  'p.line::first-line { text-transform:uppercase; }',
  'div.clear::after { content:""; display:block; clear:both; }',
  'tr.r::before { content:"Rowgen "; color:#7030A0; } table.t::after { content:"Tablegen"; }',
  'colgroup::before { content:"Colgen"; } optgroup::before { content:"Groupgen"; }',
  'div.sc { color:#00B0F0; }',
  'p.gp::before { content:"Ghostpre "; display:none; } p.gv::before { content:"Ghostvis "; visibility:hidden; }',
  'span.vh { visibility:hidden; } span.vv { visibility:visible; }',
  'p.at::before { content: attr(data-gen) " "; } p.cn::before { content:"Lowgen "; } p.cn.hi::before { content: counter(n) "Highgen "; }',
]
const body = [
  '<p class=z>Paragraph one of the zebra test</p>',
  '<p>plain paragraph between</p>',
  '<p class=z>Paragraph two of the zebra test</p>',
  '<p>A <q class=k>quoted</q> word</p>',
  '<p class=letter>first letter from the generated text</p>',
  '<p class=line>first line upper case</p>',
  '<div class=clear><span style="float:left">floated</span></div><p>after the clearfix</p>',
  '<table class=t border=1><colgroup><col></colgroup><tr class=r><td>rowgen cell</td></tr></table>',
  '<p>before group <optgroup label=g>grouped</optgroup></p>',
  '<p class=gp>lead <span style="display:none">ghostly</span> then ghostly</p>',
  '<p class=gv>visible after an invisible box</p>',
  '<p>see <span class=vh>vanish <span class=vv>comeback</span> again</span> then vanish</p>',
  '<p class=at data-gen=Attrgen>attribute text</p>',
  '<p class="cn hi">counter text</p>',
  '<div class="sc"/>selfclosed text<p>inside the self-closed div</p>',
]
const boundary = '----=_NextPart_01DB0000.00000005'
const archive = path.resolve(folder, 'generated-content-live-v3.mht')
fs.writeFileSync(archive, [`MIME-Version: 1.0`, `Content-Type: multipart/related; boundary="${boundary}"`, ``, `--${boundary}`,
  `Content-Location: file:///C:/generated-content-live.htm`, `Content-Transfer-Encoding: 8bit`, `Content-Type: text/html; charset="us-ascii"`, ``,
  `<html>`, `<head>`, `<style>`, `<!--`, ...css, `-->`, `</style>`, `</head>`, `<body>`, ...body, `</body>`, `</html>`, ``, `--${boundary}--`, ``].join('\r\n'))

let failures = 0
const check = (ok, what) => { console.log(`  ${ok ? 'PASS' : 'FAIL'}  ${what}`); if (!ok) failures++ }
const step = text => console.log(`[${new Date().toLocaleTimeString()}] ${text}`)
const show = t => JSON.stringify(String(t).replace(/[^\x20-\x7e\t\n\r]/g, '?'))
const browser = await chromium.launch()
const context = await browser.newContext({ viewport: { width: 1200, height: 900 } })
await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(DEMO_URL).origin })
const page = await context.newPage()
const errors = []
page.on('console', m => { if (m.type() === 'error') errors.push(m.text().slice(0, 200)) })
page.on('pageerror', e => errors.push(String(e).slice(0, 200)))
const waitFor = (predicate, argument, timeout = 60_000) => page.waitForFunction(predicate, argument, { timeout, polling: 100 })
const state = () => page.evaluate(() => window.__fastDocViewTest.state())

/** Selects the whole paragraph holding `text` and copies it with Ctrl+C; returns the clipboard text. */
async function copyParagraph(target, text) {
  await target.evaluate(t => {
    const p = [...document.querySelectorAll('p')].find(e => e.textContent.includes(t))
    const range = document.createRange()
    range.selectNodeContents(p)
    const selection = getSelection(); selection.removeAllRanges(); selection.addRange(range)
  }, text)
  await target.evaluate(() => navigator.clipboard.writeText(''))
  await target.keyboard.press('Control+C')
  return target.evaluate(() => navigator.clipboard.readText())
}

step('reference: what Chromium (Edge) copies of a page with real ::before / ::after')
await page.goto(DEMO_URL, { waitUntil: 'domcontentloaded' })
await waitFor(() => !!window.__fastDocViewDemo, null, 180_000)
const reference = await context.newPage()
await reference.goto(DEMO_URL + '__no_such_page__').catch(() => {})
await reference.setContent(`<!doctype html><style>${css.join('\n')}</style><body>${body.join('\n')}</body>`)
const referenceCopy = await copyParagraph(reference, 'Paragraph one')
const referenceQuote = await copyParagraph(reference, 'quoted')
console.log(`  Chromium copies ${show(referenceCopy)} and ${show(referenceQuote)}`)
await reference.close()

step(`open ${path.basename(archive)}`)
await page.evaluate(p => window.__fastDocViewDemo.open(p, { rebuildIndex: true }), archive)
await waitFor(() => !!window.__fastDocViewTest?.state()?.documentId && document.querySelectorAll('.word-document p').length >= 6, null, 120_000)
await waitFor(() => window.__fastDocViewTest.state().isIndexComplete, null, 120_000)

const drawn = await page.evaluate(() => {
  const z = [...document.querySelectorAll('.word-document p')].find(p => p.textContent.includes('Paragraph one'))
  const before = z.querySelector('[data-wa-gb]'), after = z.querySelector('[data-wa-ga]')
  const q = document.querySelector('.word-document q')
  const quoteSpans = [...q.querySelectorAll('[data-wa-q]')].map(s => [s.dataset.waQ, getComputedStyle(s, '::before').content])
  const letter = [...document.querySelectorAll('.word-document p')].find(p => p.textContent.includes('first letter from'))
  const line = [...document.querySelectorAll('.word-document p')].find(p => p.textContent.includes('first line upper'))
  const clearSpan = document.querySelector('.word-document div [data-wa-ga]')
  return {
    firstChild: z.firstChild === before, beforeText: before?.textContent, beforeColor: before && getComputedStyle(before).color,
    beforeWeight: before && getComputedStyle(before).fontWeight, beforeSelect: before && getComputedStyle(before).userSelect,
    pseudoContent: getComputedStyle(z, '::before').content, lastChild: z.lastChild === after, afterText: after?.textContent,
    afterColor: after && getComputedStyle(after).color, quoteSpans, quoteText: q.textContent,
    letterSize: getComputedStyle(letter, '::first-letter').fontSize, letterColor: getComputedStyle(letter, '::first-letter').color,
    letterBase: getComputedStyle(letter).fontSize, lineTransform: getComputedStyle(line, '::first-line').textTransform,
    clearDisplay: clearSpan && getComputedStyle(clearSpan).display, clearClear: clearSpan && getComputedStyle(clearSpan).clear,
  }
})
console.log(`  ${show(JSON.stringify(drawn))}`)
check(drawn.firstChild && drawn.beforeText === 'Zebra ' && drawn.pseudoContent === 'none', '::before drawn as the paragraph\'s first child, its string as DOM text (no CSS-generated text left)')
check(drawn.beforeColor === 'rgb(192, 0, 0)' && Number(drawn.beforeWeight) >= 700, '::before span styled by the pseudo-element rule (color, bold)')
check(drawn.lastChild && drawn.afterText === ' [end]' && drawn.afterColor === 'rgb(0, 112, 192)', '::after drawn as the last child, styled by its rule')
check(drawn.beforeSelect === 'none', 'the generated spans are not selectable')
check(drawn.quoteText === 'Qquoted' && drawn.quoteSpans.length === 2 && drawn.quoteSpans[0][1] === 'open-quote' && drawn.quoteSpans[1][1] === 'close-quote',
  'quote keywords stay CSS quotes around the string')
check(Math.abs(parseFloat(drawn.letterSize) - 2 * parseFloat(drawn.letterBase)) < 0.01 && drawn.letterColor === 'rgb(0, 176, 80)', '::first-letter still applies (200 %, green)')
check(drawn.lineTransform === 'uppercase', '::first-line still applies')
check(drawn.clearDisplay === 'block' && drawn.clearClear === 'both', 'an empty-string ::after box still drawn (clearfix)')
const letterRect = await page.evaluate(() => {
  // the first letter taken from the generated text: the W of "Wide" is drawn larger than the rest of its span
  const letter = [...document.querySelectorAll('.word-document p')].find(p => p.textContent.includes('first letter from'))
  const text = letter.querySelector('[data-wa-gb]').firstChild
  const r = document.createRange()
  r.setStart(text, 0); r.setEnd(text, 1); const w = r.getBoundingClientRect().height
  r.setStart(text, 1); r.setEnd(text, 2); const i = r.getBoundingClientRect().height
  return { w, i }
})
check(letterRect.w > letterRect.i * 1.5, `::first-letter takes the generated text's first letter, as with a real ::before (${letterRect.w.toFixed(1)} vs ${letterRect.i.toFixed(1)} px)`)

const copied = await copyParagraph(page, 'Paragraph one')
const copiedQuote = await copyParagraph(page, 'quoted')
console.log(`  page copies ${show(copied)} and ${show(copiedQuote)}`)
check(copied.trim() === referenceCopy.trim() && copiedQuote.trim() === referenceQuote.trim(), 'copying gives what Chromium copies from real pseudo-elements')

step('search "zebra para": marked inside the ::before span, Enter steps to each')
await page.click('.windowed-scroller-viewport')
await page.keyboard.press('Control+f')
await waitFor(() => !!document.querySelector('.search-bar input'))
await page.fill('.search-bar input', 'zebra para')
await waitFor(() => { const s = window.__fastDocViewTest.state().search; return !s.isSearching && s.matchCount > 0 }, null, 30_000)
const s0 = (await state()).search
const top0 = (await state()).firstVisible
check(top0?.index === 0 && top0.offsetWithinRow === 0 && s0.currentMatch === 0,
  `the archive opens at its top, not at the place the tab's previous file was left (${JSON.stringify(top0)}; nearest match ${s0.currentMatch})`)
check(s0.matchCount === 2, `the count is 2 (${s0.matchCount})`)
const seen = []
for (let i = 0; i < 3; i++) {
  const before = (await state()).search.currentMatch
  await page.keyboard.press('Enter')
  await waitFor(([b, first]) => { const s = window.__fastDocViewTest.state().search; return first || s.currentMatch !== b }, [before, i === 0], 10_000).catch(() => {})
  await waitFor(() => !!document.querySelector('mark.search-match.current'), null, 10_000).catch(() => {})
  seen.push(await page.evaluate(() => {
    const s = window.__fastDocViewTest.state().search
    const current = document.querySelector('mark.search-match.current')
    const part = current?.dataset.searchPart
    const continued = current ? [...document.querySelectorAll(`.windowed-scroller-viewport [data-index="${s.current.block}"] mark.search-match-continued[data-search-part="${part}"]`)].map(m => m.textContent) : []
    return { index: s.currentMatch, occurrence: s.current.occurrence, part: Number(part), head: current?.textContent, inBefore: !!current?.parentElement?.matches('[data-wa-gb]'),
             paragraph: current?.closest('p')?.textContent.slice(0, 30), continued, label: document.querySelector('.search-bar .match-count')?.textContent.trim() }
  }))
}
for (const e of seen) console.log(`  ${show(JSON.stringify(e))}`)
check(seen.every(e => e.head === 'Zebra ' && e.inBefore && e.continued.join('') === 'Para'), 'the current mark is on the ::before text, continued into the paragraph')
check(seen.map(e => e.index).join() === '0,1,0' && seen[0].paragraph.includes('one') && seen[1].paragraph.includes('two') && seen[2].paragraph.includes('one'),
  'Enter steps match by match: match 0 (one), match 1 (two), back to match 0 (one)')
check(seen.every(e => e.label === `${e.index + 1} / 2`), 'the label follows every step')
const markCount = await page.evaluate(() => document.querySelectorAll('.word-document mark.search-match').length)
check(markCount === 2, `two marks on the page = the count (${markCount})`)

step('table parts: ::before / ::after drawn in anonymous cells, as Edge draws them; none on colgroup / optgroup; <div/> opens')
const tableDrawn = await page.evaluate(() => {
  const table = document.querySelector('.word-document table')
  const cells = [...table.querySelectorAll('td[data-wa-cell]')]
  const text = [...document.querySelectorAll('.word-document')].map(e => e.textContent).join(' ')
  const self = [...document.querySelectorAll('.word-document')].flatMap(r => { const w = document.createTreeWalker(r, NodeFilter.SHOW_TEXT); const a = []; for (let n; (n = w.nextNode());) if (n.data.includes('selfclosed text')) a.push(n); return a })[0]
  const inside = [...document.querySelectorAll('.word-document p')].find(p => p.textContent.includes('inside the self-closed'))
  return { cells: cells.map(c => c.textContent), border: cells[0] && getComputedStyle(cells[0]).borderTopWidth, padding: cells[0] && getComputedStyle(cells[0]).paddingTop,
           rowColor: cells[0] && getComputedStyle(cells[0].firstChild).color, colgen: text.includes('Colgen'), groupgen: text.includes('Groupgen'),
           selfColor: self && getComputedStyle(self.parentElement).color, insideDiv: !!inside?.closest('div.sc') }
})
console.log(`  ${show(JSON.stringify(tableDrawn))}`)
check(tableDrawn.cells.join('|') === 'Rowgen |Tablegen' && tableDrawn.border === '0px' && tableDrawn.padding === '0px' && tableDrawn.rowColor === 'rgb(112, 48, 160)',
  'tr::before / table::after drawn as text in borderless anonymous cells, styled by their rules')
check(!tableDrawn.colgen && !tableDrawn.groupgen, 'no colgroup / optgroup generated text (Edge draws none)')
check(tableDrawn.selfColor === 'rgb(0, 176, 240)' && tableDrawn.insideDiv, '<div/> opens the div: its style reaches the text after it (Edge parses it so)')
await page.click('.windowed-scroller-viewport')
await page.keyboard.press('Control+f')
await waitFor(() => !!document.querySelector('.search-bar input'))
for (const [query, count] of [['rowgen', 2], ['tablegen', 1], ['colgen', 0], ['groupgen', 0]]) {
  await page.fill('.search-bar input', query)
  await page.waitForTimeout(800)
  await waitFor(() => !window.__fastDocViewTest.state().search.isSearching, null, 30_000).catch(() => {})
  await page.waitForTimeout(300)
  const r = await page.evaluate(() => ({ count: window.__fastDocViewTest.state().search.matchCount, marks: document.querySelectorAll('.word-document mark.search-match').length,
    inCell: document.querySelectorAll('.word-document td[data-wa-cell] mark.search-match').length }))
  check(r.count === count && r.marks === count && (count === 0 || r.inCell === 1), `search "${query}": count ${r.count} = marks ${r.marks} (want ${count}; in an anonymous cell ${r.inCell})`)
}

step('hidden text: neither found nor marked (display:none element, visibility:hidden element or ::before, display:none ::before), as Edge shows it; attr() drawn, counter() wins')
for (const [query, count] of [['ghostly', 1], ['ghostpre', 0], ['ghostvis', 0], ['vanish', 1], ['again', 0], ['comeback', 1], ['attrgen', 1], ['lowgen', 0], ['highgen', 1]]) {
  await page.fill('.search-bar input', query)
  await page.waitForTimeout(800)
  await waitFor(() => !window.__fastDocViewTest.state().search.isSearching, null, 30_000).catch(() => {})
  await page.waitForTimeout(300)
  const r = await page.evaluate(() => ({ count: window.__fastDocViewTest.state().search.matchCount,
    marks: [...document.querySelectorAll('.word-document mark.search-match')].map(m => ({ shown: !!m.getClientRects().length && getComputedStyle(m).visibility === 'visible' })) }))
  check(r.count === count && r.marks.length === count && r.marks.every(m => m.shown), `search "${query}": count ${r.count} = marks ${r.marks.length}, every mark shown (want ${count})`)
}
await page.fill('.search-bar input', 'ghostly')
await page.waitForTimeout(800)
await waitFor(() => { const s = window.__fastDocViewTest.state().search; return !s.isSearching && s.matchCount === 1 }, null, 30_000)
await page.keyboard.press('Enter')
await waitFor(() => !!document.querySelector('mark.search-match.current'), null, 10_000).catch(() => {})
const ghost = await page.evaluate(() => { const m = document.querySelector('.word-document mark.search-match.current'); return { index: window.__fastDocViewTest.state().search.currentMatch, text: m?.textContent, shown: !!m?.getClientRects().length, after: m?.previousSibling?.textContent ?? '' } })
check(ghost.index === 0 && ghost.text === 'ghostly' && ghost.shown && ghost.after.endsWith(' then '), `Enter lands on the shown "ghostly" (match ${ghost.index}, after ${JSON.stringify(ghost.after)})`)
const invisibleBox = await page.evaluate(() => { const s = document.querySelector('.word-document p [data-wa-gb][data-wa-hidden]'); return s ? { text: s.textContent, visibility: getComputedStyle(s).visibility } : null })
check(invisibleBox?.text === 'Ghostvis ' && invisibleBox.visibility === 'hidden', `the visibility:hidden ::before box is drawn (its room kept), hidden, marked data-wa-hidden (${JSON.stringify(invisibleBox)})`)
await page.keyboard.press('Escape')

check(errors.length === 0, `no console errors${errors.length ? ': ' + errors.slice(0, 3).join(' | ') : ''}`)
await browser.close()
fs.rmSync(archive, { force: true })
console.log(failures ? `${failures} FAILURE(S)` : 'ALL PASSED')
process.exit(failures ? 1 : 0)
