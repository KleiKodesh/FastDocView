// Page starts of the whole layout over a corpus, recorded or compared with golden files, and the layout's speed numbers.
//   node playwright/layoutGolden.mjs <corpus list> [--shard i/n] [--record <file>] [--check <file>] [--tree <repository>]
// Each document is opened in the paged view's demo (DevServer + Chromium), laid out to its end from page 1 (the canonical run,
// no scrolling), and its page starts are read. Numbers only are printed - never the document's text:
//   STATS <i> status=... pages=... firstPageMs=... layoutMs=... measureMs=... passes=... perPage=... kinds=a/b/c/d/e/f
//   GOLDEN <i> <status> <starts>            (--record: also written to the file, one line per document)
//   MATCH <i> / DIFF <i> page=<k> ...       (--check)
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
const checkFile = option('--check')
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
const url = vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`
const browser = await chromium.launch()

const formatStart = s => [s.block, s.offset, s.blanksBefore ?? 0, s.repeatsHeader ? 1 : 0, s.y0, s.bodyHeight].join(',')
  + (s.carry ?? []).map(c => `|c${c.block}.${c.ordinal}.${c.shown}`).join('')
  + (s.notes ?? []).map(n => `|n${n.block}.${n.ordinal}.${n.from}.${n.to ?? ''}`).join('')
// the pass condition compares block, offset, blanks and header repeats; y0 and carried notes are compared and reported apart
const breakOf = start => start.split('|')[0].split(',').slice(0, 4).join(',')

const out = recordFile ? fs.createWriteStream(recordFile) : null
const totals = { documents: 0, matched: 0, breaksMatched: 0, diffs: 0, measured: 0, measuredColumns: 0, kept: 0 }
try {
  for (const { i, file } of mine) {
    const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
    let pageError = false
    page.on('pageerror', () => { pageError = true })
    let status = 'complete', starts = [], stats = null, reason = ''
    const began = Date.now()
    try {
      await page.goto(url)
      const { firstPageMilliseconds } = await page.evaluate(f => window.__pagedViewTest.open(f), path.resolve(repository, file))
      // the view lays the canonical run out to the end by itself (a pass per frame); wait for it, or for it to stall
      let state
      for (;;) {
        state = await page.evaluate(() => window.__pagedViewTest.state())
        if (state?.isComplete) break
        if (state?.isStalled || state?.lastError) { status = state.lastError ? 'error' : 'stalled'; reason = state.lastError ?? ''; break }
        if (Date.now() - began > timeoutSeconds * 1000) { status = 'timeout'; break }
        await page.waitForTimeout(50)
      }
      const layoutMs = Date.now() - began
      starts = (await page.evaluate(() => window.__pagedViewTest.pageStarts())) ?? []
      const perPage = state?.measurementsPerPage
      stats = { pages: starts.length, firstPageMs: Math.round(firstPageMilliseconds), layoutMs, measureMs: state?.measureMilliseconds, passes: state?.passes,
        perPage: perPage?.total ?? null, perPageColumns: perPage?.columns ?? null, kinds: perPage?.byKind?.join('/') ?? null, keptHeight: state?.keptBodyHeight ?? null }
    } catch (error) {
      status = 'error'
      reason = String(error?.message ?? error)
    }
    if (pageError && status === 'complete') status = 'complete-pageerror'
    await page.close()
    const line = starts.map(formatStart).join(' ')
    totals.documents++
    if (stats?.perPage != null && stats.keptHeight) { totals.measured += stats.perPage * stats.keptHeight; totals.measuredColumns += (stats.perPageColumns ?? 0) * stats.keptHeight; totals.kept += stats.keptHeight }
    console.log(`STATS ${i} status=${status} ` + (stats ? Object.entries(stats).map(([k, v]) => `${k}=${v}`).join(' ') : '')
      // the reason in ASCII only (an exception's message can quote a document's text)
      + (reason ? ` reason=${reason.split('\n')[0].replace(/[^ -~]/g, '?').slice(0, 160)}` : ''))
    if (out) { out.write(`${file}\t${status}\t${line}\n`); console.log(`GOLDEN ${i} ${status} ${line}`) }
    if (checkFile) {
      const want = golden.get(file)
      if (!want) { console.log(`DIFF ${i} no-golden`); totals.diffs++; continue }
      const wanted = want.starts ? want.starts.split(' ') : [], got = line ? line.split(' ') : []
      const breaksEqual = want.status === status && wanted.length === got.length && wanted.every((s, k) => breakOf(s) === breakOf(got[k]))
      if (want.status === status && want.starts === line) { totals.matched++; totals.breaksMatched++; console.log(`MATCH ${i}`); continue }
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
  + (checkFile ? ` matched=${totals.matched} breaksMatched=${totals.breaksMatched} breakDiffs=${totals.diffs}` : ''))
process.exit(checkFile && totals.diffs > 0 ? 1 : 0)
