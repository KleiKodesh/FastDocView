// A long table is laid out page by page, only the rows a page can hold in the layout (src/tableWindow.ts): every line on one page, and the same columns
// on every page - under repeated header rows too, whose pages leave rows out.
//   node playwright/tableWindowCheck.mjs [--time <another paged-view folder> | --profile]
// --time: both sources in turn in the same browser, five rounds (the other one gets this one's demo/blocks files):
//   - tables of 2,000 and 4,000 rows, and one document of nested tables: fails where this one does not end, where the other ends and this one's median is above
//     the other's slowest round or every round is slower than the other's (the nested document has an exception, with its limit and reason below),
//     and where twice the rows take more than three times as long;
//   - keys and wheel turns while 8,000 rows are laid out: fails where one waits longer than the other's longest wait or frame, or a frame is longer than the
//     other's longest (50 ms are always allowed);
//   - jumps over a finished table with repeated header rows: fails where the median is above a table's without them or the other's (50 ms are always allowed).
// --profile: where the time of a table of 2,000 rows goes, by function (its own time, and with what it calls).
import { chromium } from 'playwright'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import { createServer } from 'vite'

const here = path.join(path.dirname(fileURLToPath(import.meta.url)), '..'), timed = process.argv[2] === '--time' ? path.resolve(process.argv[3]) : null
const isProfile = process.argv[2] === '--profile'
const channel = process.env.PAGED_VIEW_BROWSER
const browser = await chromium.launch(channel ? { executablePath: channel, args: ['--no-sandbox'] } : {})
const serve = async folder => { const vite = await createServer({ configFile: path.join(folder, 'demo/vite.config.ts'), logLevel: 'error' }); await vite.listen(); return `${vite.resolvedUrls.local[0]}blocks.html` }
const layOut = async (url, blocks, mode, isDrawn, limit = 20_000) => {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  try {
    await page.goto(url)
    await page.waitForFunction(() => window.__pagedBlocksTest)
    if (!timed) return await page.evaluate(values => window.__pagedBlocksTest.layOut(...values), [blocks, mode, undefined, isDrawn, limit])
    // timed: all the work of the page's thread until the pages in view are painted. By the clock up to the last page's start the two sides did other work: one version's
    // demo viewport lays the pages drawn out within that time, the other's in a frame after it
    const session = await page.context().newCDPSession(page)
    await session.send('Performance.enable')
    const work = async () => (await session.send('Performance.getMetrics')).metrics.find(one => one.name === 'TaskDuration').value * 1000
    const before = await work()
    const result = await page.evaluate(async values => {
      const result = await window.__pagedBlocksTest.layOut(...values)
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))
      return result
    }, [blocks, mode, undefined, isDrawn, limit])
    return { ...result, milliseconds: Math.round(await work() - before) }
  }
  finally { await page.close() }
}

let line = 0
const p = (text = 'text', attributes = '') => `<p data-line="${line++}"${attributes}>${text}</p>`
const rows = (count, row) => Array.from({ length: count }, (_, i) => row(i)).join('')
const cells = (...parts) => parts.map(part => `<td>${part}</td>`).join('')
const KINDS = {
  kept: count => `<table>${rows(count, () => `<tr data-row-keep>${cells(p('one', ' data-keep-next'), p('two'))}</tr>`)}</table>`,
  merged: count => `<table>${rows(count / 5, () => `<tr><td rowspan="5">${rows(9, () => p())}</td>${cells(p())}</tr>${rows(4, () => `<tr>${cells(p())}</tr>`)}`)}</table>`,
  nested: count => `<table><tr>${cells(p(), `<table>${rows(count, () => `<tr>${cells(p(), p() + p())}</tr>`)}</table>`)}</tr></table>`,
  headers: count => `<table><tr data-header-row>${cells(p('a'), p('b'))}</tr>${rows(count, i => `<tr data-cant-split>${cells(p(), p(i === (count >> 1) ? 'a much wider line than any other of this column has' : 'text') + p())}</tr>`)}</table>`,
  plain: count => `<table>${rows(count, () => `<tr>${cells(p(), p())}</tr>`)}</table>`,
}
const own = await serve(here)
let failures = 0
const say = (isRight, text) => { if (!isRight) failures++; console.log(`${isRight ? 'PASS' : 'FAIL'} ${text}`) }

if (isProfile) for (const [name, make] of Object.entries(KINDS)) {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } }), session = await page.context().newCDPSession(page)
  await page.goto(own); await page.waitForFunction(() => window.__pagedBlocksTest)
  await session.send('Profiler.enable'); await session.send('Profiler.setSamplingInterval', { interval: 500 }); await session.send('Profiler.start')
  const result = await page.evaluate(html => window.__pagedBlocksTest.layOut([html], 15, undefined, false, 60_000), make(2000))
  const { profile } = await session.send('Profiler.stop'), nodes = new Map(profile.nodes.map(node => [node.id, node])), parents = new Map(), self = new Map(), all = new Map()
  for (const node of profile.nodes) for (const child of node.children ?? []) parents.set(child, node.id)
  profile.samples.forEach((id, i) => {
    const time = profile.timeDeltas[i] / 1000, called = new Set(), nameOf = at => nodes.get(at).callFrame.functionName || `(line ${nodes.get(at).callFrame.lineNumber + 1})`
    self.set(nameOf(id), (self.get(nameOf(id)) ?? 0) + time)
    for (let at = id; at; at = parents.get(at)) if (!called.has(nameOf(at))) { called.add(nameOf(at)); all.set(nameOf(at), (all.get(nameOf(at)) ?? 0) + time) }
  })
  const top = times => [...times].filter(([of]) => of !== '(idle)' && of !== '(root)').sort((a, b) => b[1] - a[1]).slice(0, 14).map(([of, time]) => `${of} ${Math.round(time)}`).join(', ')
  console.log(`${name}: ${result.milliseconds} ms, ${result.starts.length} pages\n    own: ${top(self)}\n    with calls: ${top(all)}`)
  await page.close()
}
else if (!timed) for (const [name, make] of Object.entries(KINDS)) for (const mode of [15, 14]) {
  line = 0
  const result = await layOut(own, ['<p>before</p>', make(300), '<p>after</p>'], mode, true, 60_000), columns = [...new Set(result.columns)]
  const problems = [...(result.isComplete ? [] : [`not laid out ${result.error}`]), ...(result.missing.length ? [`${result.missing.length} lines on no page: ${result.missing.slice(0, 5)}`] : []), ...result.problems.slice(0, 2),
    // (a merged cell's row has a cell more than the rows beside it)
    // (a page drawn without them lays the whole table out again)
    ...(result.starts.some(start => start.repeatsHeader && !start.columns) ? ['a page under repeated header rows without its columns'] : []),
    ...(name !== 'merged' && columns.length > 1 ? [`columns differ from page to page: ${columns.slice(0, 4).join(', ')}`] : [])]
  say(problems.length === 0, `${name}, mode ${mode}: ${result.starts.length} pages${problems.map(one => `\n    ${one}`).join('')}`)
}
else {
  for (const file of ['blocks.ts', 'blocks.html']) fs.copyFileSync(path.join(here, 'demo', file), path.join(timed, 'demo', file))
  process.env.PAGED_VIEW_DEMO_PORT = String(Number(process.env.PAGED_VIEW_DEMO_PORT ?? 5190) + 1)        // (vite.config.ts reads it)
  const other = await serve(timed), limit = 120_000
  const show = one => `${one.isComplete ? '' : 'NOT DONE in '}${one.milliseconds} ms${one.times ? ` (${one.times.join(' ')})` : ''}, ${(one.milliseconds / one.starts.length).toFixed(1)} a page, its pages in view drawn after ${one.drawnAfter}, ${one.starts.length} pages${one.error && ` (${one.error})`}`
  // five rounds, the two in turn: the median and every time. One that does not end is not tried again
  const rounds = async (blocks, mode, count = 5) => {
    const all = [[], []], ended = [null, null]
    for (let round = 0; round < count; round++) for (const side of round % 2 ? [1, 0] : [0, 1]) {
      if (ended[side]) continue
      const one = await layOut([own, other][side], blocks, mode, false, limit)
      if (one.isComplete) all[side].push(one); else ended[side] = one
    }
    return all.map((list, side) => {
      if (ended[side]) return ended[side]
      const middle = [...list].sort((a, b) => a.milliseconds - b.milliseconds)[list.length >> 1]
      return { ...middle, times: list.map(one => one.milliseconds) }
    })
  }
  // slower: the median above the other's slowest round, or slower in every round
  const isSlower = (mine, theirs) => theirs.isComplete && (mine.milliseconds > Math.max(...theirs.times) || mine.times.every((time, round) => time > theirs.times[round]))
  await rounds([KINDS.plain(100)], 15, 1)
  const compare = async (name, blocks, mode, exception = null) => {
    const [mine, theirs] = await rounds(blocks, mode)
    const slower = mine.isComplete && isSlower(mine, theirs), isAllowed = slower && exception !== null && mine.milliseconds <= theirs.milliseconds * exception.atMost
    say(mine.isComplete && (!slower || isAllowed), `${name}: ${show(mine)}; the other ${show(theirs)}${slower ? `\n    SLOWER ${(mine.milliseconds / theirs.milliseconds).toFixed(2)} times${isAllowed ? `, allowed: ${exception.reason}` : ''}` : ''}`)
    return mine.milliseconds
  }
  for (const [name, make] of Object.entries(KINDS)) {
    const once = await compare(`${name}, 2,000 rows`, [make(2000)], 15), twice = await compare(`${name}, 4,000 rows`, [make(4000)], 15)
    say(twice <= once * 3, `${name}: ${(twice / once).toFixed(1)} times as long for twice the rows`)
  }
  // what a reader feels while a long table is laid out: keys and wheel turns 170 ms apart from the start on, how long each waits for its event and for
  // the paint after it (Event Timing), and the longest gap between two frames
  const feel = async url => {
    const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
    await page.goto(url)
    await page.waitForFunction(() => window.__pagedBlocksTest)
    await page.evaluate(html => {
      const felt = window.__felt = { waits: [], paints: [], frames: [], isDone: false }
      for (const type of ['keydown', 'wheel']) addEventListener(type, event => { felt.waits.push(performance.now() - event.timeStamp); requestAnimationFrame(() => { const { port1, port2 } = new MessageChannel(); port1.onmessage = () => felt.paints.push(performance.now() - event.timeStamp); port2.postMessage(0) }) }, { capture: true, passive: true })
      window.__pagedBlocksTest.layOut([html], 15, undefined, false, 20_000).then(() => { felt.isDone = true })
      const began = performance.now()
      let last = began
      requestAnimationFrame(function frame() { const now = performance.now(); if (!felt.isDone) { felt.frames.push([Math.round(now - began), Math.round(now - last)]); last = now; requestAnimationFrame(frame) } })
    }, KINDS.kept(8000))
    await page.mouse.move(500, 300)
    for (let i = 0; i < 24 && !(await page.evaluate(() => window.__felt.isDone)); i++) {
      if (i % 2) await page.mouse.wheel(0, 40); else await page.keyboard.press('Shift')
      await page.waitForTimeout(170)
    }
    const felt = await page.evaluate(() => window.__felt)
    await page.close()
    const most = list => Math.round(Math.max(0, ...list)), middle = list => Math.round([...list].sort((a, b) => a - b)[list.length >> 1] ?? 0)
    const longest = felt.frames.sort((a, b) => b[1] - a[1]).slice(0, 4), frame = longest[0]?.[1] ?? 0
    return { wait: most(felt.waits), frame, text: `${felt.waits.length} keys and wheel turns, to their event ${middle(felt.waits)} ms (longest ${most(felt.waits)}), to the paint ${middle(felt.paints)} (longest ${most(felt.paints)}); longest frames ${longest.map(([at, ms]) => `${ms} at ${at}`).join(', ')}` }
  }
  await feel(own)
  const ours = await feel(own), others = await feel(other)
  say(ours.wait <= Math.max(50, others.wait, others.frame) && ours.frame <= Math.max(50, others.frame), `input while 8,000 rows are laid out: ${ours.text}; the other: ${others.text}`)
  // (text after the table: the layout ends in it, and has let the table go)
  const jumpsIn = async (url, html) => {
    const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
    try { await page.goto(url); await page.waitForFunction(() => window.__pagedBlocksTest); return await page.evaluate(([html, limit]) => window.__pagedBlocksTest.jumps([html, ...Array(2000).fill('<p>after</p>')], 9, limit), [html, limit]) }
    finally { await page.close() }
  }
  const middleOf = times => times ? [...times].sort((a, b) => a - b)[times.length >> 1] : Infinity, told = times => times ? `${middleOf(times)} ms (${times.join(' ')})` : `not laid out in ${limit / 1000} s`
  // six rounds of the same nine jumps, the three in another order each round: one page's nine jumps swing by half between runs. One that is not laid out is not tried again
  for (const count of [2000, 4000]) {
    const tables = [[own, KINDS.headers(count)], [other, KINDS.headers(count)], [own, KINDS.plain(count)]], all = [[], [], []]
    for (let round = 0; round < 6; round++) for (let turn = 0; turn < 3; turn++) {
      const which = (round + turn) % 3
      if (!all[which]) continue
      const times = await jumpsIn(...tables[which])
      if (times) all[which].push(...times); else all[which] = null
    }
    const [mine, theirs, plain] = all
    say(middleOf(mine) <= Math.max(50, middleOf(plain)) && (!theirs || middleOf(mine) <= Math.max(50, middleOf(theirs))),
      `a jump in a finished table of ${count} rows under repeated header rows: ${told(mine)}; the other ${told(theirs)}; a table without them ${told(plain)}`)
  }
  const { blocks, mode } = JSON.parse(fs.readFileSync(path.join(here, '../test-data/paged-tables/nested-7002.json'), 'utf8'))
  await compare('nested tables (the random check\'s document nested 7002)', blocks, mode, {
    // Word is no measure of the page count here: it gives nested-7002-v1.docx 47 pages, with 1,032 of the 3,585 words on none (word-pdf.yml 51295750356);
    // LibreOffice gives 58. The random check asks that every word is on one page: right in these 57, wrong in master's 65
    atMost: 1.7, reason: 'master (7d3c1309) shows 534 words on no page and 30 on two here; each page is a pass of its own, as its cells are cut at different places: its slice copied, its layout and its frame' })
}
await browser.close()
console.log(failures === 0 ? 'every check passed' : `${failures} failed`)
process.exit(failures === 0 ? 0 : 1)
