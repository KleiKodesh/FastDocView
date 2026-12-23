// A long table is laid out page by page, only the rows a page can hold in the layout (src/tableWindow.ts): every line on one page, and the same columns
// on every page - under repeated header rows too, whose pages leave rows out.
//   node playwright/tableWindowCheck.mjs [--time <another paged-view folder> | --profile]
// --time: how long both sources take to lay out the long tables, in turn in the same browser (the other one gets this one's demo/blocks files). Fails
// where this one is slower than the other by more than a tenth where the other ends, or takes more than three times as long for twice the rows.
// --profile: where the time of a table of 2,000 rows goes, by function (its own time, and with what it calls).
import { chromium } from 'playwright'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import { createServer } from 'vite'

const here = path.join(path.dirname(fileURLToPath(import.meta.url)), '..'), timed = process.argv[2] === '--time' ? path.resolve(process.argv[3]) : null
const isProfile = process.argv[2] === '--profile'
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
const serve = async folder => { const vite = await createServer({ configFile: path.join(folder, 'demo/vite.config.ts'), logLevel: 'error' }); await vite.listen(); return `${vite.resolvedUrls.local[0]}blocks.html` }
const layOut = async (url, blocks, mode, isDrawn, limit = 20_000) => {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  try { await page.goto(url); await page.waitForFunction(() => window.__pagedBlocksTest); return await page.evaluate(values => window.__pagedBlocksTest.layOut(...values), [blocks, mode, undefined, isDrawn, limit]) }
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
    ...(name !== 'merged' && columns.length > 1 ? [`columns differ from page to page: ${columns.slice(0, 4).join(', ')}`] : [])]
  say(problems.length === 0, `${name}, mode ${mode}: ${result.starts.length} pages${problems.map(one => `\n    ${one}`).join('')}`)
}
else {
  for (const file of ['blocks.ts', 'blocks.html', 'demoViewport.ts']) fs.copyFileSync(path.join(here, 'demo', file), path.join(timed, 'demo', file))
  process.env.PAGED_VIEW_DEMO_PORT = String(Number(process.env.PAGED_VIEW_DEMO_PORT ?? 5190) + 1)        // (vite.config.ts reads it)
  const other = await serve(timed), limit = 120_000
  const best = async (url, blocks, mode) => {
    let least = null
    for (let i = 0; i < 3; i++) { const one = await layOut(url, blocks, mode, false, limit); if (!one.isComplete) return one; if (!least || one.milliseconds < least.milliseconds) least = one }
    return least
  }
  const show = one => `${one.isComplete ? '' : 'NOT DONE in '}${one.milliseconds} ms (its pages in view drawn: ${one.drawnAfter}), ${one.starts.length} pages${one.error && ` (${one.error})`}`
  await best(own, [KINDS.plain(100)], 15); await best(other, [KINDS.plain(100)], 15)
  const compare = async (name, blocks, mode) => {
    const mine = await best(own, blocks, mode), theirs = await best(other, blocks, mode)
    say(mine.isComplete && (!theirs.isComplete || mine.milliseconds <= theirs.milliseconds * 1.1), `${name}: ${show(mine)}; the other ${show(theirs)}`)
    return mine.milliseconds
  }
  for (const [name, make] of Object.entries(KINDS)) {
    const once = await compare(`${name}, 2,000 rows`, [make(2000)], 15), twice = await compare(`${name}, 4,000 rows`, [make(4000)], 15)
    say(twice <= once * 3, `${name}: ${(twice / once).toFixed(1)} times as long for twice the rows`)
  }
  const { blocks, mode } = JSON.parse(fs.readFileSync(path.join(here, '../test-data/paged-tables/nested-7002.json'), 'utf8'))
  // (where the other loses or repeats words - master bf84d47a: 65 pages for these 57 -, its time is no measure: only shown)
  const mine = await best(own, blocks, mode), theirs = await best(other, blocks, mode)
  say(mine.isComplete && (mine.starts.length !== theirs.starts.length || mine.milliseconds <= theirs.milliseconds * 1.1), `nested tables (the random check's document nested 7002): ${show(mine)}; the other ${show(theirs)}`)
}
await browser.close()
console.log(failures === 0 ? 'every check passed' : `${failures} failed`)
process.exit(failures === 0 ? 0 : 1)
