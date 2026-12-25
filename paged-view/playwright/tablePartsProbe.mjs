// What the design of tables drawn by rows asks of Chromium (docs/paged-view/TABLE-ROWS-DESIGN.md): answers, not a check - exit code 1 only when the probe itself fails.
//   borders: random collapsed borders; the table cut into parts, each a table of its own, beside the whole table, pixel by pixel:
//     row  : a part begins with an empty row that has the bottom borders of the row above, and draws no bottom border of its own unless it is the last
//     sides: the same, that empty row with its side borders too
//     clip : empty rows of the neighbours above and below, both cut away at the row's edge, so that each part draws its own half of the shared line
//   keep   : which row starts the second page when the row before the break asks to stay with the next in its first cell, its second, or all
//   exact  : a row of exact height over a page's end, one that fits a page and one that does not: in how many pieces
//   edge   : the lines at the end of the first page and at the start of the second, down the middle of a cell
//   node playwright/tablePartsProbe.mjs [--rounds <n>] [--seed <n>]       pictures of the first differences: probe-out/
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import { mkdirSync, writeFileSync } from 'node:fs'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url)), out = path.join(here, '../probe-out')
const argv = process.argv.slice(2)
const option = (name, value) => { const i = argv.indexOf(name); return i >= 0 ? Number(argv[i + 1]) : value }
const rounds = option('--rounds', 40), firstSeed = option('--seed', 1)
mkdirSync(out, { recursive: true })
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : { channel })
try {
  const page = await browser.newPage({ viewport: { width: 900, height: 1200 } })
  page.on('pageerror', error => { console.log('page error', error.message); process.exitCode = 1 })
  await page.goto(vite.resolvedUrls.local[0])
  await page.evaluate(async source => {
    const { PAGED_FLOW_CSS } = await import(source)
    document.body.innerHTML = '<div id="stage"></div>'
    const style = document.createElement('style')
    style.textContent = `${PAGED_FLOW_CSS}
      body { margin: 0; background: #fff } #stage { position: absolute; left: 0; top: 0; width: 700px; padding: 20px; box-sizing: border-box; background: #fff }
      table { border-collapse: collapse; margin: 0; table-layout: fixed; width: 600px } td { border: 1px solid #999; padding: 1pt 4pt; vertical-align: top; font: 14px Arial; color: #fff }
      p { margin: 0 } .part { display: flow-root } .edge td { padding: 0; height: 0; line-height: 0; font-size: 0 }`
    document.head.append(style)
    window.stage = document.getElementById('stage')

    /** A table of random borders: `rows[r]` its drawn cells { column, span, down, css: {top, bottom, start, end}, lines }. */
    window.randomTable = (seed, hasFractions) => {
      let state = seed * 7919 + 17
      const random = n => { state = (state * 1103515245 + 12345) % 2147483648; return Math.floor(state / 65536) % n }
      const colors = ['#d00', '#0a0', '#00d', '#e80', '#808']
      const line = () => random(5) === 0 ? 'none' : `${1 + random(6)}px ${['solid', 'solid', 'double', 'dashed'][random(4)]} ${colors[random(colors.length)]}`
      const columns = 4, count = 8, taken = Array.from({ length: count }, () => Array(columns).fill(false)), rows = []
      for (let r = 0; r < count; r++) {
        const cells = []
        for (let c = 0; c < columns;) {
          if (taken[r][c]) { c++; continue }
          let span = 1
          while (c + span < columns && !taken[r][c + span] && random(4) === 0) span++
          const down = r + 1 < count && random(8) === 0 ? 2 : 1
          for (let i = r; i < r + down; i++) for (let j = c; j < c + span; j++) taken[i][j] = true
          cells.push({ column: c, span, down, css: { top: line(), bottom: line(), start: line(), end: line() }, lines: 1 + random(3) })
          c += span
        }
        rows.push(cells)
      }
      return { rows, columns, isRtl: random(3) === 0, lineHeight: hasFractions ? 17.3 : 18 }
    }
    const cellHtml = ({ span, down, css, lines }, lineHeight, without = '') => `<td${span > 1 ? ` colspan="${span}"` : ''}${down > 1 ? ` rowspan="${down}"` : ''} style="border-top:${css.top};border-bottom:${without === 'bottom' ? 'none' : css.bottom};border-inline-start:${css.start};border-inline-end:${css.end}"><div style="line-height:${lineHeight}px">${Array(lines).fill('x').join('<br>')}</div></td>`
    /** The empty row that stands for row `r`: of each cell drawn in it the `side` line (a merged one's bottom only where it ends). */
    const edgeHtml = (table, r, side, hasSides) => {
      const cells = table.rows.flatMap((cells, at) => cells.filter(cell => at <= r && r < at + cell.down).map(cell => ({ ...cell, at }))).sort((a, b) => a.column - b.column)
      return `<tr class="edge">${cells.map(({ span, css }) => `<td${span > 1 ? ` colspan="${span}"` : ''} style="border-top:${side === 'top' ? css.top : 'none'};border-bottom:${side === 'bottom' ? css.bottom : 'none'};border-inline-start:${hasSides ? css.start : 'none'};border-inline-end:${hasSides ? css.end : 'none'}"></td>`).join('')}</tr>`
    }
    const tableHtml = (table, rows) => `<table${table.isRtl ? ' dir="rtl"' : ''}><colgroup>${'<col style="width:150px">'.repeat(table.columns)}</colgroup>${rows}</table>`
    window.wholeHtml = table => tableHtml(table, table.rows.map(cells => `<tr>${cells.map(cell => cellHtml(cell, table.lineHeight)).join('')}</tr>`).join(''))
    window.draw = (table, how) => {
      if (how === 'whole') { stage.innerHTML = wholeHtml(table); return }
      // parts: rows joined by a merged cell stay together
      const parts = []
      for (let r = 0; r < table.rows.length;) {
        let end = r + 1
        for (let i = r; i < end; i++) for (const cell of table.rows[i]) end = Math.max(end, i + cell.down)
        parts.push([r, end]); r = end
      }
      stage.innerHTML = parts.map(([first, end]) => {
        const isLast = end === table.rows.length
        const rows = table.rows.slice(first, end).map((cells, i) => `<tr class="own">${cells.map(cell => cellHtml(cell, table.lineHeight, how !== 'clip' && !isLast && first + i + cell.down === end ? 'bottom' : '')).join('')}</tr>`).join('')
        const above = first > 0 ? edgeHtml(table, first - 1, 'bottom', how !== 'row') : '', below = how === 'clip' && !isLast ? edgeHtml(table, end, 'top', true) : ''
        return `<div class="part">${tableHtml(table, above + rows + below)}</div>`
      }).join('')
      if (how === 'clip') for (const part of stage.querySelectorAll('.part')) {
        const own = [...part.querySelectorAll('tr.own')], top = part.getBoundingClientRect().top, bottom = part.getBoundingClientRect().bottom
        const from = part.querySelector('tr').matches('.edge') ? own[0].getBoundingClientRect().top : top, to = part.querySelector('tr:last-child').matches('.edge') ? own.at(-1).getBoundingClientRect().bottom : bottom
        part.firstElementChild.style.marginTop = `${top - from}px`
        part.style.height = `${to - from}px`
        part.style.overflow = 'clip'
        part.style.overflowClipMargin = '0px'
        // lines at the table's sides stand out of its box
        part.style.margin = '0 -10px'; part.style.padding = '0 10px'
      }
    }
    const pixels = async base64 => {
      const image = await createImageBitmap(await (await fetch(`data:image/png;base64,${base64}`)).blob()), canvas = new OffscreenCanvas(image.width, image.height), context = canvas.getContext('2d')
      context.drawImage(image, 0, 0)
      return context.getImageData(0, 0, image.width, image.height)
    }
    window.different = async (a, b) => {
      const [one, other] = [await pixels(a), await pixels(b)]
      let count = 0
      for (let i = 0; i < one.data.length; i += 4) if (one.data[i] !== other.data[i] || one.data[i + 1] !== other.data[i + 1] || one.data[i + 2] !== other.data[i + 2]) count++
      return count
    }
    /** The colours down the column of pixels `x` from `from` to `to`, as runs. */
    window.runsAt = async (base64, x, from, to) => {
      const { data, width } = await pixels(base64), runs = []
      for (let y = Math.round(from); y < to; y++) {
        const at = (y * width + Math.round(x)) * 4, color = [data[at], data[at + 1], data[at + 2]].join()
        if (runs.at(-1)?.color === color) runs.at(-1).px++
        else runs.push({ color, px: 1 })
      }
      return runs.map(({ color, px }) => `${color} x${px}`).join(' | ')
    }
    /** A paged flow of 200 px pages, 300 px wide, as the measurer's: columns, filled one after the other. */
    window.flow = html => {
      stage.innerHTML = `<div id="flow" style="width:300px;height:200px;column-width:300px;column-gap:40px;column-fill:auto"><div class="paged-block">${html}</div></div>`
      const left = document.getElementById('flow').getBoundingClientRect().left
      const pageOf = x => Math.round((x - left) / 340)
      return [...stage.querySelectorAll('tr')].map(row => [...new Set([...row.cells].flatMap(cell => [...cell.getClientRects()].map(rect => pageOf(rect.left - cell.cellIndex * 150))))])
    }
  }, `/@fs/${path.join(here, '../src/pagedFlow.ts').replaceAll('\\', '/')}`)
  const picture = async () => (await page.screenshot({ clip: { x: 0, y: 0, width: 720, height: 1100 } })).toString('base64')

  for (const hasFractions of [false, true]) {
    const answers = { row: [], sides: [], clip: [] }
    for (let seed = firstSeed; seed < firstSeed + rounds; seed++) {
      await page.evaluate(([seed, hasFractions]) => { window.table = randomTable(seed, hasFractions); draw(table, 'whole') }, [seed, hasFractions])
      const whole = await picture(), wholeHeight = await page.evaluate(() => stage.getBoundingClientRect().height)
      for (const how of Object.keys(answers)) {
        await page.evaluate(how => draw(table, how), how)
        const parts = await picture(), height = await page.evaluate(() => stage.getBoundingClientRect().height)
        const count = await page.evaluate(([a, b]) => different(a, b), [whole, parts])
        if (count > 0 || Math.abs(height - wholeHeight) > 0.02) {
          if (answers[how].length === 0) for (const [name, png] of [['whole', whole], [how, parts]]) writeFileSync(path.join(out, `${how}${hasFractions ? '-fractions' : ''}-seed-${seed}-${name}.png`), Buffer.from(png, 'base64'))
          answers[how].push(`${seed}: ${count} px, height ${(height - wholeHeight).toFixed(2)}`)
        }
      }
    }
    for (const [how, other] of Object.entries(answers)) console.log(`BORDERS ${how}${hasFractions ? ', line heights with fractions' : ''}: ${other.length} of ${rounds} tables differ${other.length ? ` (${other.slice(0, 6).join('; ')})` : ''}`)
  }

  for (const cells of ['none', 'first', 'second', 'all']) {
    const [plain, kept] = await page.evaluate(cells => {
      const rows = asks => Array.from({ length: 16 }, (_, r) => `<tr>${[0, 1].map(c => `<td><p${asks(r, c) ? ' data-keep-next' : ''} style="line-height:20px">x</p></td>`).join('')}</tr>`).join('')
      const starts = asks => flow(`<table style="width:300px">${rows(asks)}</table>`).findIndex(pages => pages[0] === 1)
      const plain = starts(() => false)
      return [plain, starts((r, c) => r === plain - 1 && (cells === 'all' || cells === ['first', 'second'][c]))]
    }, cells)
    console.log(`KEEP ${cells}: the second page starts at row ${kept} (nothing kept: ${plain})`)
  }
  for (const height of [120, 300]) {
    const pages = await page.evaluate(height => flow(`<table style="width:300px"><tr><td><p style="line-height:120px">x</p></td></tr><tr style="height:${height}px"><td><div style="max-height:${height}px;overflow:hidden">${'<p style="line-height:20px">x</p>'.repeat(30)}</div></td></tr><tr><td>x</td></tr></table>`), height)
    console.log(`EXACT ${height} px in pages of 200 px, under 120 px: the row stands on pages ${pages[1].map(page => page + 1).join(', ')}; the next on ${pages[2].map(page => page + 1).join(', ')}`)
  }
  for (const own of ['the table\'s lines', 'the row above\'s bottom only']) {
    await page.evaluate(own => flow(`<table style="width:300px">${Array.from({ length: 16 }, () => `<tr><td style="border:none;${own.startsWith('the table') ? 'border-top:3px solid #00f;' : ''}border-bottom:3px solid #f00"><p style="line-height:20px">x</p></td></tr>`).join('')}</table>`), own)
    const png = await picture(), box = await page.evaluate(() => { const { left, top } = document.getElementById('flow').getBoundingClientRect(); return { left, top } })
    writeFileSync(path.join(out, `edge-${own.startsWith('the table') ? 'both' : 'bottom'}.png`), Buffer.from(png, 'base64'))
    const runs = (x, from, to) => page.evaluate(([png, x, from, to]) => runsAt(png, x, from, to), [png, x, from, to])
    console.log(`EDGE ${own}: end of page 1 ${await runs(box.left + 150, box.top + 170, box.top + 206)}; start of page 2 ${await runs(box.left + 490, box.top - 4, box.top + 30)}`)
  }
} catch (error) { console.log(error.stack); process.exitCode = 1 } finally { await browser.close(); await vite.close() }
