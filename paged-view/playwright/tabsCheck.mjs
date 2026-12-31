// Tab stops (src/tabs.ts placeTabs) in level and in turned text: a tab is as wide, and its line broken at the same place, whichever way the lines run, as LibreOffice turns
// the frame's coordinates and goes on as in level text (sw/source/core/text/txttab.cxx NewTabPortion). And each stop holds its text: left at its start, right at its end, centre, decimal point.
//   node playwright/tabsCheck.mjs
import { chromium } from 'playwright'
import './endless.mjs'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import { createServer } from 'vite'

const here = path.dirname(fileURLToPath(import.meta.url))
const paged = path.resolve(here, '..')
// the tabs' rules of the library's stylesheet
const css = fs.readFileSync(path.join(paged, '../FastDocView/Html/WordDocumentHtmlStylesheet.cs'), 'utf8').split('\n')
  .filter(line => /^\s*\.word-document \.tab-/.test(line)).join('\n').replace(/\{\{TabLeaders\.\w+\}\}/g, '.'.repeat(400))

const MODES = ['horizontal-tb', 'vertical-rl', 'vertical-lr', 'sideways-lr']
// data-tabs, the text ("|" a tab), the paragraph's own look; at (pt): where the text after each tab stands, by its start (s), end (e), middle (c) or decimal point (d); no at: compared only
const CASES = {
  left: { tabs: '36 0 0 0;100 l', text: 'ab|cd', at: ['s100'] },
  default: { tabs: '36 0 0 0', text: 'ab|cd|ef', at: ['s36', 's72'] },
  right: { tabs: '36 0 0 0;200 r d', text: 'ab|cdef', at: ['e200'] },
  centre: { tabs: '36 0 0 0;120 c', text: 'ab|cdefgh', at: ['c120'] },
  decimal: { tabs: '36 0 0 0;120 d', text: 'ab|12.345', at: ['d120'] },
  several: { tabs: '36 0 0 0;60 l;150 c u;290 r', text: 'a|b|cc|dd', at: ['s60', 'c150', 'e290'] },
  hanging: { tabs: '36 40 -40 0', text: 'a|bc', style: 'margin-inline-start:40pt;text-indent:-40pt', at: ['s40'] },
  'past the edge': { tabs: '36 0 0 0;500 r', text: 'a|bc', at: ['e300'] },
  'over the line': { tabs: '36 0 0 0;100 l;200 l', text: 'one two three four five six seven eight nine ten eleven twelve|x|y|z' },
  'to the next line': { tabs: '36 0 0 0;280 l;299.9 l', text: 'aa|bb bb bb|cc|dd' },
  'border and padding': { tabs: '36 0 0 0;100 l;250 r', text: 'a|b|c', style: 'border:3pt solid;padding-inline:11pt 7pt', at: ['s114', 'e264'] },
  bar: { tabs: '36 0 0 0;80 b;100 l', text: 'a|b', at: ['s100'], bar: 80 },
  'bar before a right stop': { tabs: '36 0 0 0;80 b;200 r', text: 'a|b', at: ['e200'], bar: 80 },
  'bar before a centre stop': { tabs: '36 0 0 0;150 c;250 b', text: 'a|b', at: ['c150'], bar: 250 },
  ptab: { tabs: '36 0 0 0', text: 'a^b', at: ['e300'] },
}

const server = await createServer({ configFile: path.join(paged, 'demo/vite.config.ts'), server: { port: 0, host: '127.0.0.1' }, logLevel: 'error' })
await server.listen()
const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})
let failures = 0, checks = 0
const check = (ok, what) => { checks++; if (!ok) { failures++; console.log(`FAIL ${what}`) } }
try {
  const page = await browser.newPage({ viewport: { width: 1200, height: 1200 } })
  await page.route('**/tabs-check', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><body></body>' }))
  await page.goto(`${server.resolvedUrls.local[0].replace(/\/$/, '')}/tabs-check`)
  const source = `/@fs/${path.join(paged, 'src/tabs.ts').replaceAll('\\', '/').replace(/^\//, '')}`
  // sideways-lr came with Chromium 132: an older one draws it level
  const modes = await page.evaluate(all => all.filter(mode => CSS.supports('writing-mode', mode)), MODES)
  console.log(`${browser.version()}: ${modes.join(', ')}`)
  // a page number written after the tabs were placed (a line of contents), and changed later: placed again, the line stays one and the number ends at its stop
  // a paragraph over two pages (columns): each tab goes by the part its line stands in, as in the same paragraph laid out whole
  // what the first tab of a pass may stand in: the others' widths do not follow it (null: no paragraph before)
  const FIRST = [null, 'text-align:justify', 'text-align:justify;letter-spacing:3pt', 'word-spacing:9pt;text-align:center', 'writing-mode:vertical-rl;block-size:90pt;inline-size:200pt', 'font-size:40pt', 'text-align:justify;padding-inline:20pt;border:3pt solid', 'display:none']
  for (const direction of ['ltr', 'rtl']) {
    const { numbers, beside, placed, rows, cut, whole, lapped } = await page.evaluate(async ({ source, css, direction, FIRST }) => {
      const { placeTabs } = await import(source)
      const line = 'word word word word word word word word word word word\tafter ', box = (id, style) => `<div class="word-document" id="${id}" style="inline-size:300pt;${style}">`
      document.body.innerHTML = `<style>${css} body { font: 12pt "Liberation Sans", Arial, sans-serif } p { margin: 0; white-space: pre-wrap }</style>`
        + box('contents', '') + `<p dir="${direction}" data-tabs="36 0 0 0;299.5 r d">A heading\t<span>#</span></p></div>`
        + box('hidden', '') + `<p dir="${direction}" data-tabs="36 0 0 0;299.5 r d">A heading\t<span style="display:none">\t</span><span>page 9</span></p></div>`
        + FIRST.map((style, i) => box(`after${i}`, '') + (style === null ? '' : `<p dir="${direction}" style="${style}" data-tabs="36 0 0 0;70 l ">1.1.\t${'some words of a justified line '.repeat(6)}</p>`)
          + `<p dir="${direction}" data-tabs="36 0 0 0;70 l ">1.2.\tafter</p></div>`).join('')
        + box('row', 'position:fixed;top:0') + ['35.4 0 0 0', '35.4 35.25 0 0', '36 0 0 0;35.4 l ;70.8 l ;106.2 l ;141.6 l ;177 l '].map(stops => ['', 'a', 'ab', 'abc', 'abcd', 'abcdefgh', 'il', 'mmmm'].map(text => `<p dir="${direction}" data-tabs="${stops}">${text}\t\t\tword</p>`).join('')).join('') + '</div>'
        + ['cut', 'whole'].map(id => box(id, id === 'cut' ? 'block-size:70pt;column-width:300pt;column-gap:400pt;column-fill:auto' : '') + `<p dir="${direction}" data-tabs="36 0 0 0;290 l ">${line.repeat(8)}</p></div>`).join('')
        // the same with an indent out into the gap: the parts lie over each other (100), or touch (20)
        + [100, 20].flatMap(out => ['cut', 'whole'].map(id => box(`${id}${out}`, id === 'cut' ? 'block-size:70pt;column-width:300pt;column-gap:20pt;column-fill:auto' : '')
          + `<p dir="${direction}" style="margin-inline-start:-${out}pt" data-tabs="36 -${out} 0 0;150 l ;250 l ;290 l ">${`\t${line}`.repeat(8)}</p></div>`)).join('')
      const placed = FIRST.map((_, i) => { const root = document.querySelector(`#after${i}`); placeTabs(root); return root.querySelector('p:last-child .tab-space').style.paddingInlineEnd })
      // tabs in a row, each to the next stop, wherever on the screen the paragraph stands
      const row = document.querySelector('#row'), rows = []
      for (const left of [0, 0.3, 7.77, 1234.56, -100000, -99502.4, -97013.61]) {
        row.style.left = `${left}px`; placeTabs(row)
        for (const p of row.querySelectorAll('p')) { const widths = [...p.querySelectorAll('.tab-space')].slice(1).map(span => parseFloat(span.style.paddingInlineEnd)); if (widths.some(width => Math.abs(width - 35.4) > 0.1)) rows.push(`at ${left}, ${p.textContent.trim()}: ${widths}`) }
      }
      const contents = document.querySelector('#contents'), number = contents.querySelector('p > span:last-child'), numbers = []
      placeTabs(document.body)
      for (const text of ['#', '9', '10', '1234', '8']) {
        number.textContent = text; placeTabs(contents)
        const outer = contents.getBoundingClientRect(), own = number.getBoundingClientRect()
        numbers.push({ text, lines: Math.round(contents.getBoundingClientRect().height / parseFloat(getComputedStyle(contents).fontSize) / 1.15), short: (direction === 'rtl' ? own.left - outer.left : outer.right - own.right) * 0.75 })
      }
      const [cut, whole, over, overWhole, touching, touchingWhole] = ['cut', 'whole', 'cut100', 'whole100', 'cut20', 'whole20'].map(id => [...document.querySelectorAll(`#${id} .tab-space`)].map(span => `${span.style.paddingInlineEnd}${span.previousSibling?.classList?.contains('tab-break') ? ' on the next line' : ''}`).join(', '))
      const hidden = document.querySelector('#hidden'), end = hidden.querySelector('p > span:last-child').getBoundingClientRect(), edge = hidden.getBoundingClientRect()
      const beside = { short: (direction === 'rtl' ? end.left - edge.left : edge.right - end.right) * 0.75, added: hidden.querySelectorAll('[style*="none"] .tab-break, [style*="none"] .tab-space[style]').length }
      return { numbers, beside, placed, rows, cut: document.querySelector('#cut p').getClientRects().length > 1 ? cut : 'not cut', whole, lapped: [[over, overWhole], [touching, touchingWhole]] }
    }, { source, css, direction, FIRST })
    for (const { text, lines, short } of numbers) check(lines === 1 && Math.abs(short - 0.5) < 0.2, `${direction} page number ${text} after its tab: ${lines} lines, ends ${short.toFixed(2)} pt before the line's end`)
    // a tab in text that is not shown takes no room and ends no other tab's text (LibreOffice: one hidden portion, itrform2.cxx lcl_BuildHiddenPortion)
    check(Math.abs(beside.short - 0.5) < 0.2 && beside.added === 0, `${direction} a hidden tab after a shown one: the text ends ${beside.short.toFixed(2)} pt before the line's end, ${beside.added} things added to it`)
    // (Chromium stretches a tab in a justified line: the scale of all the tabs is not read from it)
    for (const [i, width] of placed.entries()) check(width === placed[0], `${direction} a tab after a paragraph with one (${FIRST[i]}): ${width}; alone ${placed[0]}`)
    check(rows.length === 0, `${direction} three tabs in a row, each to the next stop: ${rows.length} are not; ${rows.slice(0, 3).join(' | ')}`)
    check(cut === whole, `${direction} a paragraph over two columns: ${cut}; whole ${whole}`)
    for (const [i, [columns, one]] of lapped.entries()) check(columns === one, `${direction} a paragraph whose parts in two columns ${i === 0 ? 'lie over each other' : 'touch'}: ${columns}; whole ${one}`)
  }
  // tabs on many lines: a word that an earlier tab sends down to a tab's line moves it along that line; each still ends at a stop (LibreOffice counts it from the place reached as the line is
  // formatted, txttab.cxx NewTabPortion), and the widths do not hang on those that stood before
  for (const direction of ['ltr', 'rtl']) for (const look of ['', 'text-align:justify', 'object']) {
    const { off, apart, other, all, needless } = await page.evaluate(async ({ source, css, direction, look }) => {
      const { placeTabs } = await import(source)
      let state = 7
      const next = n => (state = state * 48271 % 2147483647) % n
      const text = Array.from({ length: 60 }, () => Array.from({ length: 50 + next(60) }, () => 'wordsofalllengths'.slice(0, 1 + next(17)) + (next(6) ? ' ' : '\t')).join('') + 'end')
      const object = look === 'object' ? `<img style="float:${direction === 'rtl' ? 'right' : 'left'};width:90pt;height:40pt">` : ''
      document.body.innerHTML = `<style>${css} body { font: 12pt "Liberation Sans", Arial, sans-serif } p { margin: 0; white-space: pre-wrap; inline-size: 400pt }</style><div class="word-document">${text.map(one => `<p dir="${direction}" data-tabs="36 0 0 0" style="${look === 'object' ? 'display:flow-root' : look}">${object}${one}</p>`).join('')}</div>`
      const widths = () => [...document.querySelectorAll('.tab-space')].map(span => `${span.style.paddingInlineEnd}${span.previousSibling?.classList?.contains('tab-break') ? '!' : ''}`)
      placeTabs(document.body)
      const first = widths(), off = []
      // a justified paragraph has the tabs of the same one not justified: its lines are stretched after
      let apart = 0
      if (look === 'text-align:justify') {
        for (const p of document.querySelectorAll('p')) p.style.textAlign = 'start'
        placeTabs(document.body)
        apart = widths().filter((width, i) => width !== first[i]).length
        for (const p of document.querySelectorAll('p')) p.style.textAlign = 'justify'
      }
      for (const span of document.querySelectorAll('.tab-space')) {
        const line = span.getBoundingClientRect(), edge = span.closest('p').getBoundingClientRect()
        // (where Chromium stretches the tab itself its end tells nothing: a justified line)
        const at = (direction === 'rtl' ? edge.right - line.left : line.right - edge.left) * 0.75, away = Math.abs(at - Math.round(at / 36) * 36)
        if (away > 0.3 && at < 399) off.push(+at.toFixed(1))
      }
      // a tab goes to the next line where the one it left has no stop any more, not by a break it needed when its word still stood on another
      const needless = look === 'text-align:justify' ? 0 : [...document.querySelectorAll('.tab-break')].filter(one => {
        const at = one.getBoundingClientRect(), edge = one.closest('p').getBoundingClientRect(), x = (direction === 'rtl' ? edge.right - at.right : at.left - edge.left) * 0.75
        return (Math.floor(x / 36 + 0.01) + 1) * 36 < 400 - 0.5
      }).length
      for (const span of document.querySelectorAll('.tab-space')) span.style.paddingInlineEnd = `${next(40)}pt`
      placeTabs(document.body)
      return { off, apart, other: widths().filter((width, i) => width !== first[i]).length, all: first.length, needless }
    }, { source, css, direction, look })
    if (look !== 'text-align:justify') check(off.length === 0, `${direction} ${look} tabs on many lines: ${off.length} of ${all} end beside their stop: ${off.slice(0, 8)}`)
    if (look === 'text-align:justify') check(apart === 0, `${direction} justified tabs on many lines: ${apart} of ${all} other widths than not justified`)
    check(needless === 0, `${direction} ${look} tabs on many lines: ${needless} sent to the next line though a stop was left`)
    check(other === 0, `${direction} ${look} tabs on many lines, placed again: ${other} of ${all} other widths`)
  }
  for (const scale of [1, 1.5]) for (const direction of ['ltr', 'rtl']) for (const [name, one] of Object.entries(CASES)) {
    const shown = await page.evaluate(async ({ source, css, one, direction, modes, scale }) => {
      const { placeTabs } = await import(source)
      document.body.innerHTML = `<style>${css} .box { inline-size: 300pt; block-size: 90pt; font: 12pt "Liberation Sans", Arial, sans-serif; zoom: ${scale} } p { margin: 0; white-space: pre-wrap }</style>`
        + modes.map(mode => `<div class="word-document box" style="writing-mode:${mode}"><p dir="${direction}" data-tabs="${one.tabs}" style="${one.style ?? ''}">`
          + one.text.replaceAll('|', '\t').replace('^', '<span data-ptab="r - m">\t</span>') + '</p></div>').join('')
      placeTabs(document.body)
      placeTabs(document.body)      // again, as after a width change: nothing moves
      return [...document.querySelectorAll('.box')].map((box, i) => {
        const p = box.querySelector('p'), up = modes[i] === 'sideways-lr', isTurned = i > 0, isReversed = up !== (direction === 'rtl'), points = 96 / 72 * scale
        const outer = box.getBoundingClientRect(), from = isTurned ? (isReversed ? outer.bottom : outer.top) : isReversed ? outer.right : outer.left
        const place = rect => { const [a, b] = isTurned ? [rect.top, rect.bottom] : [rect.left, rect.right]; return isReversed ? [(from - b) / points, (from - a) / points] : [(a - from) / points, (b - from) / points] }
        const spans = [...p.querySelectorAll('.tab-space')]
        const after = spans.map((span, k) => {
          const range = document.createRange(); range.setStartAfter(span)
          if (spans[k + 1]) range.setEndBefore(spans[k + 1]); else range.setEndAfter([...p.childNodes].filter(node => !node.classList?.contains('tab-bar')).pop())
          const text = place(range.getBoundingClientRect())
          const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); walker.currentNode = span.lastChild
          const node = walker.nextNode(), dot = node?.nodeValue.indexOf('.') ?? -1
          let point = null
          if (dot >= 0) { const r = document.createRange(); r.setStart(node, dot); r.setEnd(node, dot + 1); point = place(r.getBoundingClientRect())[0] }
          return { start: text[0], end: text[1], point }
        })
        const bar = p.querySelector('.tab-bar'), line = bar && place(bar.getBoundingClientRect())
        const size = rect => isTurned ? rect.width : rect.height
        return { widths: spans.map(span => parseFloat(span.style.paddingInlineEnd)), breaks: spans.map(span => span.previousSibling?.classList?.contains('tab-break') ?? false), after,
          bar: line && line[0], barIsWhole: !bar || Math.abs(size(bar.getBoundingClientRect()) - size(p.getBoundingClientRect())) < 1, text: p.textContent }
      })
    }, { source, css, one, direction, modes, scale })
    const [level, ...turned] = shown, near = (a, b, by = 0.6) => Math.abs(a - b) <= by
    const title = `${name}, ${direction}, zoom ${scale}`
    one.at?.forEach((at, i) => {
      if (at[0] === 'd' && direction === 'rtl') return      // the digits run left to right: the point is not where the text before it ends
      const { start, end, point } = level.after[i], want = Number(at.slice(1)), is = { s: start, e: end, c: (start + end) / 2, d: point }[at[0]]
      check(near(is, want), `${title}: the text after tab ${i + 1} at ${is?.toFixed(1)}, wanted ${at}`)
    })
    if (one.bar) check(near(level.bar, one.bar), `${title}: the bar at ${level.bar}`)
    turned.forEach((one, i) => {
      const what = `${title}, ${modes[i + 1]}`
      check(one.widths.length > 0 && one.widths.every((width, k) => near(width, level.widths[k])), `${what}: tabs ${one.widths} wide, level ${level.widths}`)
      check(String(one.breaks) === String(level.breaks), `${what}: line breaks ${one.breaks}, level ${level.breaks}`)
      check(one.after.every((text, k) => near(text.start, level.after[k].start) && near(text.end, level.after[k].end)), `${what}: text at ${JSON.stringify(one.after)}, level ${JSON.stringify(level.after)}`)
      check(one.text === level.text && one.barIsWhole && (level.bar === null ? one.bar === null : near(one.bar, level.bar)), `${what}: its bar or text differs (${one.bar}, level ${level.bar})`)
    })
  }
} finally { await browser.close(); await server.close() }
console.log(`${checks - failures} of ${checks} checks pass`)
if (failures) process.exit(1)
