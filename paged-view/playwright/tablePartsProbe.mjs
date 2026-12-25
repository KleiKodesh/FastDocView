// What the design of tables drawn by rows asks of Chromium (docs/paged-view/TABLE-ROWS-DESIGN.md): answers, not a check - exit code 1 only when the probe itself fails.
//   borders: random collapsed borders; the table cut into parts, each a table of its own, beside the whole table, pixel by pixel:
//     row  : a part begins with an empty row that has the bottom borders of the row above, and draws no bottom border of its own unless it is the last
//     sides: the same, that empty row with its side borders too
//     clip : empty rows of the neighbours above and below, both cut away at the row's edge, so that each part draws its own half of the shared line
//     lines: no CSS borders: the row under an edge owns its line (LibreOffice's rules, see `linesOf`); the whole table drawn so beside its parts drawn so, and how the
//            whole table's height drawn so differs from Chromium's collapsed borders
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
      table.lined { border-collapse: separate; border-spacing: 0 } .lined td { border: none } .lined tr { position: relative }
      .lines, .lines i { position: absolute; pointer-events: none } .lines { inset: 0 } .lines i { box-sizing: border-box; height: 0; width: 0 }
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
    // The line that wins an edge: by Word's weight ([MS-OI29500] 17.4.66: the border's number times its width; dotted and dashed 1), then the wider, then a double one; else the later
    // one, the lower or the right cell's (LibreOffice framelink.cxx Style::operator<, GetWordTableCellBorderWeight; paintfrm.cxx SwTabFramePainter::Insert: std::max(new, old)).
    const lineOf = css => { const [width, kind, color] = css.split(' '); return css === 'none' ? null : { width: parseInt(width), kind, color, weight: kind === 'dashed' ? 1 : (kind === 'double' ? 3 : 1) * parseInt(width) } }
    const stronger = (old, added) => !old ? added : !added ? old
      : old.weight !== added.weight ? (old.weight > added.weight ? old : added) : old.width !== added.width ? (old.width > added.width ? old : added) : old.kind === 'double' && added.kind !== 'double' ? old : added
    const coverAt = (table, r, c) => {
      if (r < 0 || r >= table.rows.length || c < 0 || c >= table.columns) return null
      for (let i = r; i >= 0 && i > r - 2; i--) for (const cell of table.rows[i]) if (cell.column <= c && c < cell.column + cell.span && r < i + cell.down) return cell
      return null
    }
    const verticalAt = (table, r, c) => { const left = coverAt(table, r, c - 1), right = coverAt(table, r, c); return left === right ? null : stronger(left && lineOf(left.css.end), right && lineOf(right.css.start)) }
    /** The lines on the edge above row `r` (the last row's bottom: r = the count), by columns: read from the rows beside it alone. */
    const edgeLines = (table, r) => {
      const lines = []
      for (let c = 0; c < table.columns; c++) {
        const above = coverAt(table, r - 1, c), below = coverAt(table, r, c), line = above === below ? null : stronger(above && lineOf(above.css.bottom), below && lineOf(below.css.top)), last = lines.at(-1)
        if (last && last.above === above && last.below === below) last.end = c + 1
        else lines.push({ above, below, line, from: c, end: c + 1 })
      }
      return lines.filter(one => one.line)
    }
    const thickest = lines => Math.max(0, ...lines.map(({ line }) => line.width))
    /**
     * Row `r`'s lines, drawn inside its own box: those of the edge above it, from its top down (LibreOffice draws a horizontal line from the edge down, RefMode::Begin, and
     * gives it its room in the row under it: tabfrm.cxx SwRowFrame::Format, nTopPrtMargin), and its vertical ones, each centred on its column's edge (RefMode::Centered).
     */
    const linesOf = (table, r) => {
      const at = c => `inset-inline-start:calc(${c * 100 / table.columns}% - `
      const widthAt = c => Math.max(verticalAt(table, r - 1, c)?.width ?? 0, verticalAt(table, r, c)?.width ?? 0)
      let html = ''
      if (r < table.rows.length) for (let c = 0; c <= table.columns; c++) {
        const line = verticalAt(table, r, c)
        if (line) html += `<i style="top:0;bottom:0;height:auto;${at(c)}${line.width / 2}px);border-inline-start:${line.width}px ${line.kind} ${line.color}"></i>`
      }
      for (const { line, from, end } of edgeLines(table, r))
        html += `<i style="top:0;${at(from)}${widthAt(from) / 2}px);width:calc(${(end - from) * 100 / table.columns}% + ${(widthAt(from) + widthAt(end)) / 2}px);border-top:${line.width}px ${line.kind} ${line.color}"></i>`
      return `<div class="lines">${html}</div>`
    }
    const linedRow = (table, r) => `<tr>${table.rows[r].map(({ span, down, lines }, i) => `<td${span > 1 ? ` colspan="${span}"` : ''}${down > 1 ? ` rowspan="${down}"` : ''} style="padding-top:calc(1pt + ${thickest(edgeLines(table, r))}px)">${i === 0 ? linesOf(table, r) : ''}<div style="line-height:${table.lineHeight}px">${Array(lines).fill('x').join('<br>')}</div></td>`).join('')}</tr>`
    // the last line has no row under it: its room is the table's (SwRowFrame::Format GetBottomLineSize, SwTabFrame::Format)
    const lastLine = table => `<tr><td colspan="${table.columns}" style="padding:0;height:${thickest(edgeLines(table, table.rows.length))}px">${linesOf(table, table.rows.length)}</td></tr>`
    const linedTable = window.linedTable = (table, first, end) => tableHtml(table, table.rows.slice(first, end).map((_, i) => linedRow(table, first + i)).join('') + (end === table.rows.length ? lastLine(table) : '')).replace('<table', '<table class="lined"')
    window.wholeHtml = table => tableHtml(table, table.rows.map(cells => `<tr>${cells.map(cell => cellHtml(cell, table.lineHeight)).join('')}</tr>`).join(''))
    window.draw = (table, how) => {
      if (how === 'whole') { stage.innerHTML = wholeHtml(table); return }
      if (how === 'lines whole') { stage.innerHTML = linedTable(table, 0, table.rows.length); return }
      // parts: rows joined by a merged cell stay together
      const parts = []
      for (let r = 0; r < table.rows.length;) {
        let end = r + 1
        for (let i = r; i < end; i++) for (const cell of table.rows[i]) end = Math.max(end, i + cell.down)
        parts.push([r, end]); r = end
      }
      if (how === 'lines') { stage.innerHTML = parts.map(([first, end]) => `<div class="part">${linedTable(table, first, end)}</div>`).join(''); return }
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
    const answers = { row: [], sides: [], clip: [], lines: [] }, heights = []
    for (let seed = firstSeed; seed < firstSeed + rounds; seed++) {
      await page.evaluate(([seed, hasFractions]) => { window.table = randomTable(seed, hasFractions); draw(table, 'whole') }, [seed, hasFractions])
      const heightNow = () => page.evaluate(() => stage.getBoundingClientRect().height)
      const collapsed = await picture(), collapsedHeight = await heightNow()
      await page.evaluate(() => draw(table, 'lines whole'))
      const lined = await picture(), linedHeight = await heightNow()
      heights.push(linedHeight - collapsedHeight)
      if (seed < firstSeed + 3 && !hasFractions) for (const [name, png] of [['collapsed', collapsed], ['lined', lined]]) writeFileSync(path.join(out, `drawing-${seed}-${name}.png`), Buffer.from(png, 'base64'))
      for (const how of Object.keys(answers)) {
        const [whole, wholeHeight] = how === 'lines' ? [lined, linedHeight] : [collapsed, collapsedHeight]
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
    console.log(`LINES${hasFractions ? ', line heights with fractions' : ''}: the whole table drawn by lines is ${Math.min(...heights).toFixed(1)} to ${Math.max(...heights).toFixed(1)} px higher than with collapsed borders (8 rows)`)
  }

  // one line everywhere, as nearly every table has
  for (const width of [1, 2, 3, 6]) {
    const [collapsed, lined] = await page.evaluate(width => {
      const line = `${width}px solid #000`, table = { columns: 4, isRtl: false, lineHeight: 18, rows: Array.from({ length: 20 }, () => Array.from({ length: 4 }, (_, column) => ({ column, span: 1, down: 1, lines: 1 + column % 2, css: { top: line, bottom: line, start: line, end: line } }))) }
      return ['whole', 'lines whole'].map(how => { draw(table, how); return stage.querySelector('table').getBoundingClientRect().height })
    }, width)
    console.log(`LINES the same ${width} px line everywhere, 20 rows: ${lined} px high, collapsed borders ${collapsed}`)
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
  {
    const starts = await page.evaluate(() => { const table = randomTable(3, false); for (const row of table.rows) for (const cell of row) cell.lines = 4; window.table = table; return flow(linedTable(table, 0, table.rows.length).replace('width:150px', 'width:75px')) })
    writeFileSync(path.join(out, 'lined-pages.png'), Buffer.from(await picture(), 'base64'))
    console.log(`LINES over pages (lined-pages.png): the rows stand on pages ${JSON.stringify(starts.map(pages => pages.map(page => page + 1)))}`)
  }
  for (const own of ['the table\'s lines', 'the row above\'s bottom only']) {
    await page.evaluate(own => flow(`<table style="width:300px">${Array.from({ length: 16 }, () => `<tr><td style="border:none;${own.startsWith('the table') ? 'border-top:3px solid #00f;' : ''}border-bottom:3px solid #f00"><p style="line-height:20px">x</p></td></tr>`).join('')}</table>`), own)
    const png = await picture(), box = await page.evaluate(() => { const { left, top } = document.getElementById('flow').getBoundingClientRect(); return { left, top } })
    writeFileSync(path.join(out, `edge-${own.startsWith('the table') ? 'both' : 'bottom'}.png`), Buffer.from(png, 'base64'))
    const runs = (x, from, to) => page.evaluate(([png, x, from, to]) => runsAt(png, x, from, to), [png, x, from, to])
    console.log(`EDGE ${own}: end of page 1 ${await runs(box.left + 150, box.top + 170, box.top + 206)}; start of page 2 ${await runs(box.left + 490, box.top - 4, box.top + 30)}`)
  }
} catch (error) { console.log(error.stack); process.exitCode = 1 } finally { await browser.close(); await vite.close() }
