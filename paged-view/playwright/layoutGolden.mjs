// Page starts of the whole layout over a corpus, recorded or compared with golden files, and the layout's speed numbers.
//   node playwright/layoutGolden.mjs <corpus list> [--shard i/n] [--record <file>] [--check <file>] [--tree <repository>]
//     [--warmup each|<file>] [--verify-y0] [--pages-per-pass <n>] [--compare <file>]
// Each document is opened in the paged view's demo (DevServer + Chromium), laid out to its end from page 1 (the canonical run,
// no scrolling), and its page starts are read. Numbers only are printed - never the document's text:
//   STATS <i> status=... pages=... firstPageMs=... layoutMs=... measureMs=... passes=... perPage=... kinds=a/b/c/d/e/f
//   GOLDEN <i> <status> <starts>            (--record: also written to the file, one line per document)
//   MATCH <i> / DIFF <i> page=<k> ... / NOT COMPARED <i> <reason>      (--check)
// A document the library refuses has no pages to compare: its status is "refused:<encrypted|corrupt|...>", printed as NOT COMPARED
// and counted apart; refused for another reason than the golden file's, or no longer refused, is a DIFF. One that takes longer than
// the time limit is in the golden file as "first": its first pages only (as many as every run reaches), and the run stops once it has
// them; a run that gives fewer, or none, is a DIFF, never a match.
// A page is "block,offset,blanksBefore,repeatsHeader" (its start: the pass condition) + ",y0,bodyHeight" + notes carried onto
// it ("|c<block>.<ordinal>.<shown>") and shown on it ("|n<block>.<ordinal>.<from>.<to>"): the rest of the layout's output.
// --tree: the repository whose DevServer and paged-view sources are run (a baseline checkout); the corpus paths are this
// repository's. <i> is the document's line in the corpus list.
import { chromium } from 'playwright'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import http from 'node:http'
import { createServer } from 'vite'

const here = path.dirname(fileURLToPath(import.meta.url))
const repository = path.resolve(here, '../..')
const argv = process.argv.slice(2)
const option = name => { const i = argv.indexOf(name); return i >= 0 ? argv[i + 1] : undefined }
const listFile = argv[0]
const tree = path.resolve(option('--tree') ?? repository)
const [shard, shards] = (option('--shard') ?? '0/1').split('/').map(Number)
const recordFile = option('--record')
// --compare <file>: as --check, but differences are only reported (the run does not fail)
const checkFile = option('--check') ?? option('--compare')
const failOnDiff = option('--check') !== undefined
const timeoutSeconds = Number(process.env.PAGED_GOLDEN_TIMEOUT ?? 900)
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'

const corpus = fs.readFileSync(listFile, 'utf8').split(/\r?\n/).map((line, i) => ({ i: i + 1, file: line.trim() })).filter(e => e.file)
const mine = corpus.filter(e => e.i % shards === shard)
const golden = new Map()
if (checkFile) for (const line of fs.readFileSync(checkFile, 'utf8').split(/\r?\n/)) {
  const [file, status, starts] = line.split('\t')
  if (file) golden.set(file, { status, starts: starts ?? '' })
}

const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(tree, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(tree, 'FastDocView.DevServer'), stdio: 'ignore' })
  for (let i = 0; i < 150 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
}
const vite = await createServer({ configFile: path.join(tree, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
// --verify-y0: every y0 the layout finds without the probe is checked against the probe (which is then used)
// --pages-per-pass <n>: layout passes of another size (page starts must not depend on where a pass starts)
const query = [argv.includes('--verify-y0') ? 'verifyY0' : '', option('--pages-per-pass') ? `pagesPerPass=${option('--pages-per-pass')}` : ''].filter(Boolean).join('&')
const url = (vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`) + (query ? `?${query}` : '')
// PAGED_VIEW_BROWSER: a browser channel (msedge: the app's WebView2 engine) or a browser's path. Never Playwright's own headless
// shell (Chromium 131): it cuts table rows in two that Edge moves whole, so its page starts are not the app's
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const launch = () => chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : { channel })
let browser = await launch()
console.log(`browser ${channel} ${browser.version()}`)
// a call into the page with a time limit: null when it did not answer in time (the page is busy for that long: a frame
// that takes minutes on a stress file), so the run's limit holds even while the page cannot be asked anything
const within = async (promise, milliseconds) => {
  let limit
  const answer = await Promise.race([promise.then(value => ({ value })), new Promise(resolve => { limit = setTimeout(() => resolve(null), Math.max(0, milliseconds)) })])
  clearTimeout(limit)
  return answer
}

const formatStart = s => [s.block, s.offset, s.blanksBefore ?? 0, s.repeatsHeader ? 1 : 0, s.y0, s.bodyHeight].join(',')
  + (s.carry ?? []).map(c => `|c${c.block}.${c.ordinal}.${c.shown}`).join('')
  + (s.notes ?? []).map(n => `|n${n.block}.${n.ordinal}.${n.from}.${n.to ?? ''}`).join('')
// the pass condition compares block, offset, blanks and header repeats; y0 and carried notes are compared and reported apart
const breakOf = start => start.split('|')[0].split(',').slice(0, 4).join(',')

const out = recordFile ? fs.createWriteStream(recordFile) : null
const totals = { editDiffs: 0, y0Checked: 0, y0Different: 0, documents: 0, matched: 0, breaksMatched: 0, notCompared: 0, diffs: 0, measured: 0, measuredColumns: 0, kept: 0 }
try {
  // --warmup <file>: laid out first in this same browser and not counted (the first document a fresh browser lays out on a
  // Windows runner measures differently; a later one in the same browser does not)
  const warmup = option('--warmup')
  // --warmup each: every file is laid out once first in this browser, uncounted (Chromium on Windows settles the fallback
  // font for characters it has not shaped before after the first layout: only a second layout of the same text repeats)
  const runs = warmup === 'each' ? mine.flatMap(entry => [{ ...entry, isWarmup: true }, entry])
    : [...(warmup ? [{ i: 'warmup', file: warmup, isWarmup: true }] : []), ...mine]
  for (const { i, file, isWarmup } of runs) {
    const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
    if (process.env.PAGED_GOLDEN_INIT) await page.addInitScript(process.env.PAGED_GOLDEN_INIT)
    let pageError = false
    page.on('pageerror', () => { pageError = true })
    // a fetch the browser gave up on: "Failed to fetch" alone does not say why
    page.on('requestfailed', request => { if (!page.isClosed()) console.log(`REQUESTFAILED ${i} ${request.failure()?.errorText} ${new URL(request.url()).pathname}${new URL(request.url()).search}`) })
    // PAGED_GOLDEN_CPU_SLOWDOWN=<n>: the page's CPU n times slower (Chromium's throttling): the layout must not depend on timing
    if (process.env.PAGED_GOLDEN_CPU_SLOWDOWN) await (await page.context().newCDPSession(page)).send('Emulation.setCPUThrottlingRate', { rate: Number(process.env.PAGED_GOLDEN_CPU_SLOWDOWN) })
    let status = 'complete', starts = [], stats = null, reason = ''
    const began = Date.now()
    try {
      await page.goto(url)
      const remaining = () => timeoutSeconds * 1000 - (Date.now() - began)
      const opened = await within(page.evaluate(f => window.__pagedViewTest.open(f), path.resolve(repository, file)), remaining())
      if (!opened) throw Object.assign(new Error('open did not return'), { isTimeout: true })
      const { firstPageMilliseconds } = opened.value
      // the view lays the canonical run out to the end by itself (a pass per frame); wait for it, or for it to stall
      let state
      const firstPages = golden.get(file)?.status === 'first' ? golden.get(file).starts.split(' ').length : 0
      for (;;) {
        const asked = await within(page.evaluate(() => window.__pagedViewTest.state()), remaining())
        if (!asked) { status = 'timeout'; break }
        state = asked.value
        if (state?.isComplete) break
        // (one page more: the last page is there once the next one is)
        if (firstPages > 0 && state?.regions?.[0]?.pages > firstPages) { status = 'first'; break }
        if (state?.isStalled || state?.lastError) { status = state.lastError ? 'error' : 'stalled'; reason = state.lastError ?? ''; break }
        if (Date.now() - began > timeoutSeconds * 1000) { status = 'timeout'; break }
        await page.waitForTimeout(50)
      }
      const layoutMs = Date.now() - began
      // a busy page is given a minute more for its pages so far (a timed-out layout is compared on those)
      starts = (await within(page.evaluate(() => window.__pagedViewTest.pageStarts()), Math.max(remaining(), 60_000)))?.value ?? []
      if (status === 'first') starts = starts.slice(0, firstPages)
      // --edit-check: the block cut by the most pages that has a table (a big table), and the block after it, each measured
      // again as after an edit that changes nothing: an edit's passes must find the same page starts as the whole layout
      if (argv.includes('--edit-check') && status === 'complete') {
        const cuts = new Map()
        for (const s of starts) if (s.offset > 0) cuts.set(s.block, (cuts.get(s.block) ?? 0) + 1)
        // one request after another: about 1,200 at once and Chromium refuses the rest ("Failed to fetch", also for the pages after it)
        const tables = new Set(await page.evaluate(async blocks => { const found = []; for (const b of blocks) if (await window.__pagedViewTest.isTableBlock(b)) found.push(b); return found }, [...cuts].filter(([, n]) => n >= 2).map(([block]) => block)))
        const table = [...cuts].filter(([block, n]) => n >= 2 && tables.has(block)).sort((a, b) => b[1] - a[1])[0]?.[0]
        if (table !== undefined) for (const block of [table, table + 1]) {
          const done = await within(page.evaluate(async b => {
            await window.__pagedViewTest.remeasureBlock(b)
            for (let k = 0; k < 6000 && !window.__pagedViewTest.state()?.isComplete; k++) await new Promise(r => setTimeout(r, 50))
            return window.__pagedViewTest.pageStarts()
          }, block), Math.max(remaining(), 60_000))
          const before = starts.map(formatStart), after = (done?.value ?? []).map(formatStart)
          const k = after.length === before.length ? before.findIndex((s, n) => breakOf(s) !== breakOf(after[n])) : Math.min(before.length, after.length)
          if (!done) { console.log(`EDITCHECK ${i} block=${block} timeout`); totals.editDiffs++ }
          else if (k < 0) console.log(`EDITCHECK ${i} block=${block} same pages=${after.length}`)
          else { console.log(`EDITCHECK ${i} block=${block} DIFF pages=${before.length}->${after.length} page=${k + 1} was=${before[k] ?? '-'} now=${after[k] ?? '-'}`); totals.editDiffs++ }
        }
      }
      if (process.env.PAGED_GOLDEN_EVAL) console.log('EVAL', i, JSON.stringify(await page.evaluate(process.env.PAGED_GOLDEN_EVAL)))
      const perPage = state?.measurementsPerPage
      stats = { pages: starts.length, firstPageMs: Math.round(firstPageMilliseconds), layoutMs, measureMs: state?.measureMilliseconds, passes: state?.passes,
        perPage: perPage?.total ?? null, perPageColumns: perPage?.columns ?? null, kinds: perPage?.byKind?.join('/') ?? null, keptHeight: state?.keptBodyHeight ?? null,
        ...(state?.y0Checks?.checked ? { y0Checked: state.y0Checks.checked, y0Different: state.y0Checks.different } : {}) }
    } catch (error) {
      status = error?.isTimeout ? 'timeout' : 'error'
      reason = String(error?.message ?? error)
      const refused = /FastDocViewOpenFailed:(\w+)/.exec(reason)?.[1]
      if (refused) status = `refused:${refused}`
    }
    if (pageError && status === 'complete') status = 'complete-pageerror'
    // a page that is still busy is not waited for: the browser goes and a new one lays out the next file
    if (!(await within(page.close().catch(() => null), 30_000))) { await within(browser.close().catch(() => null), 30_000); browser = await launch() }
    const line = starts.map(formatStart).join(' ')
    if (isWarmup) { console.log(`WARMUP ${i} status=${status} pages=${starts.length}`); continue }
    totals.documents++
    totals.y0Checked += stats?.y0Checked ?? 0; totals.y0Different += stats?.y0Different ?? 0
    if (stats?.perPage != null && stats.keptHeight) { totals.measured += stats.perPage * stats.keptHeight; totals.measuredColumns += (stats.perPageColumns ?? 0) * stats.keptHeight; totals.kept += stats.keptHeight }
    console.log(`STATS ${i} status=${status} ` + (stats ? Object.entries(stats).map(([k, v]) => `${k}=${v}`).join(' ') : '')
      // the reason in ASCII only (an exception's message can quote a document's text)
      + (reason ? ` reason=${reason.split('\n')[0].replace(/[^ -~]/g, '?').slice(0, 160)}` : ''))
    if (out) { out.write(`${file}\t${status}\t${line}\n`); console.log(`GOLDEN ${i} ${status} ${line}`) }
    if (checkFile) {
      const want = golden.get(file)
      if (!want) { console.log(`DIFF ${i} no-golden`); totals.diffs++; continue }
      let wanted = want.starts ? want.starts.split(' ') : [], got = line ? line.split(' ') : []
      if (status.startsWith('refused:') && want.status === status) { totals.notCompared++; console.log(`NOT COMPARED ${i} ${status}`); continue }
      // the first pages only (the run goes front to back: the pages it reached are final); a layout faster than before may be complete
      const isFirst = want.status === 'first' && (status === 'first' || status === 'complete')
      if (isFirst) got = got.slice(0, wanted.length)
      const statusEqual = isFirst || (want.status === status && status !== 'timeout')
      const breaksEqual = statusEqual && got.length > 0 && wanted.length === got.length && wanted.every((s, k) => breakOf(s) === breakOf(got[k]))
      if (breaksEqual && wanted.join(' ') === got.join(' ')) { totals.matched++; totals.breaksMatched++; console.log(`MATCH ${i} pages=${got.length}${isFirst ? ' (the first ones only)' : ''}`); continue }
      if (breaksEqual) totals.breaksMatched++
      else totals.diffs++
      const k = wanted.findIndex((s, n) => s !== got[n])
      const at = k < 0 ? Math.min(wanted.length, got.length) : k
      console.log(`DIFF ${i} ${breaksEqual ? 'y0-or-notes-only' : 'BREAKS'} status=${want.status}->${status} pages=${wanted.length}->${got.length} page=${at + 1} golden=${wanted[at] ?? '-'} now=${got[at] ?? '-'}`)
    }
  }
} finally {
  out?.end()
  await browser.close(); await vite.close(); devServer?.kill()
}
const perPage = totals.kept > 0 ? (totals.measured / totals.kept).toFixed(3) : 'n/a'
const perPageColumns = totals.kept > 0 ? (totals.measuredColumns / totals.kept).toFixed(3) : 'n/a'
console.log(`SUMMARY shard=${shard}/${shards} documents=${totals.documents} perPage=${perPage} perPageColumns=${perPageColumns} measured=${Math.round(totals.measured)} kept=${Math.round(totals.kept)}`
  + (argv.includes('--verify-y0') ? ` y0Checked=${totals.y0Checked} y0Different=${totals.y0Different}` : '')
  + (checkFile ? ` matched=${totals.matched} breaksMatched=${totals.breaksMatched} breakDiffs=${totals.diffs} notCompared=${totals.notCompared}` : '')
  + (argv.includes('--edit-check') ? ` editDiffs=${totals.editDiffs}` : ''))
process.exit((failOnDiff && totals.diffs > 0) || totals.editDiffs > 0 ? 1 : 0)
