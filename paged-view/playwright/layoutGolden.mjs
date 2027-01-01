// Page starts of the whole layout over a corpus, recorded or compared with golden files, and the layout's speed numbers.
//   node playwright/layoutGolden.mjs <corpus list> [--shard i/n] [--record <file>] [--check <file>] [--tree <repository>]
//     [--letters <record>] [--check-letters <file>] [--warmup each|<file>] [--verify-y0] [--kept] [--pages-per-pass <n>] [--compare <file>]
// Each document is opened in the paged view's demo (DevServer + Chromium), laid out to its end from page 1 (the canonical run,
// no scrolling), and its page starts are read. Numbers only are printed - never the document's text:
//   STATS <i> status=... pages=... firstPageMs=... layoutMs=... measureMs=... passes=... perPage=... kinds=a/b/c/d/e/f
//   GOLDEN <i> <status> <starts>            (--record: also written to the file, one line per document)
//   LETTERS <i> seen=<n> lost=<n> twice=<n>   (--letters: letters drawn on no page / on more than one, over the first pages;
//                          PLACE <i> block=<n> letters=<from>-<to> count=<n> on=<pages>: where they are;
//                          --check-letters: a run with more of either than the file has fails: LETTERS-WORSE <i>)
//   KEPT <i> compared=<n> different=<n> ...   (--kept: laid out twice more, from its second and its third block on, with the heights kept from the
//                          first layout: every page shifted; each flow compared with the whole one, a difference fails)
//   MATCH <i> / DIFF <i> page=<k> ...       (--check)
//   AGAIN <i> ...          (a request got no connection to the demo's own web server, Vite in this process: laid out once more; REQUEST-FAILED tells which)
//   HOLE <i> ...           (--record: a document whose result is no result, and the run fails: an error other than a file the service does not open, a stall, an
//                          error in the page, or another end than its warmup's; else a hole goes into the golden files unseen)
// A page is "block,offset,blanksBefore,repeatsHeader" (its start: the pass condition) + ",y0,bodyHeight" + notes carried onto
// it ("|c<block>.<ordinal>.<shown>") and shown on it ("|n<block>.<ordinal>.<from>.<to>"): the rest of the layout's output.
// --tree: the repository whose DevServer and paged-view sources are run (a baseline checkout); the corpus paths are this
// repository's. <i> is the document's line in the corpus list.
import { chromium } from 'playwright'
import './endless.mjs'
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
const timeoutSeconds = Number(process.env.PAGED_GOLDEN_TIMEOUT ?? 900), NEVER_OPENS_SECONDS = 120
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'

// a document's lost and repeated letters, file<TAB>lost<TAB>twice; its first pages only (long documents)
const lettersFile = option('--letters'), checkLettersFile = option('--check-letters')
const LETTER_PAGES = 60
const knownLetters = new Map()
if (checkLettersFile) for (const line of fs.readFileSync(checkLettersFile, 'utf8').split(/\r?\n/)) {
  const [file, lost, twice] = line.split('\t')
  if (file) knownLetters.set(file, { lost: Number(lost), twice: Number(twice) })
}
/** The letters of the pages drawn now: per page its key, those seen in its body and those it holds outside of it. `repeating`: the pages (block:offset) that begin inside a table under
 *  its header rows again: rows of the block itself, there on every such page. */
const drawnLetters = repeating => [...document.querySelectorAll('.paged-page')].filter(page => !page.classList.contains('paged-page-loading') && page.querySelector('.paged-page-body')).map(page => {
  const paper = page.getBoundingClientRect(), bodyElement = page.querySelector('.paged-page-body'), body = bodyElement.getBoundingClientRect()
  // (what is under the page's clip (pagedCutLines.ts) is told at its place all the same)
  const cut = /inset\(\S+ \S+ ([\d.]+)px/.exec(bodyElement.style.clipPath), clip = cut ? body.bottom - parseFloat(cut[1]) * body.height / (bodyElement.offsetHeight || body.height) : Infinity
  const seen = [], outside = [], range = document.createRange(), headed = repeating.includes(`${page.dataset.block}:${page.dataset.offset}`) ? page.dataset.block : null
  for (const block of bodyElement.querySelectorAll('.paged-block')) {
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
    let at = 0
    const rest = block.querySelector(':scope > .paged-cut-rest'), restTop = rest ? rest.getClientRects()[0].top : -Infinity     // (rows cut under repeated header rows: clipped at its top)
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (node.parentElement.closest('style, script, .paged-repeated-header, .paged-mark-line')) continue
      if (block.dataset.block === headed && node.parentElement.closest('tr[data-header-row]')) { at += node.data.length; continue }
      for (let i = 0; i < node.data.length; i++) {
        if (/[\s\p{M}\p{Cf}]/u.test(node.data[i])) continue
        range.setStart(node, i); range.setEnd(node, i + 1)
        const box = range.getBoundingClientRect(), x = (box.left + box.right) / 2, y = (box.top + box.bottom) / 2
        if (box.width > 0) (x > paper.left && x < paper.right && y > Math.max(restTop, bodyElement.matches('.paged-page-body-open') ? paper.top : body.top) && y < body.bottom && box.bottom < clip + 1 ? seen : outside).push(`${block.dataset.block}:${at + i}`)
      }
      at += node.data.length
    }
  }
  return [page.dataset.pageKey, seen, outside]
})
/** The room under the last block of the page that begins at a block (px), and the height of that page's first block when it is an empty line. */
const foot = block => {
  const page = [...document.querySelectorAll('.paged-page')].find(one => one.dataset.block === String(block)), body = page?.querySelector('.paged-page-body')
  if (!body) return null
  const box = body.getBoundingClientRect(), first = body.querySelector('.paged-block')?.firstElementChild
  // the pieces in the page's own column, their space after with them: the next paragraph's line stands under it
  const bottoms = [...body.querySelectorAll('.paged-block')].flatMap(one => [...one.getClientRects()]).filter(one => one.left < box.right && one.right > box.left && one.top < box.bottom).map(one => one.bottom)
  return { room: box.bottom - Math.max(...bottoms), line: first?.classList.contains('paged-empty-line') ? first.getBoundingClientRect().height : null }
}
async function letters(page, starts, i) {
  const pagesOf = new Map(), all = new Set(), repeating = starts.filter(start => start.repeatsHeader).map(start => `${start.block}:${start.offset}`)
  let before = null                                                 // the page before's room
  const last = Math.min(starts.length, LETTER_PAGES)
  for (let number = 1; number <= last; number++) {
    await page.evaluate(k => window.__pagedViewTest.goToPage(k), number)
    let drawn = ''
    for (let i = 0; i < 40; i++) {
      await page.waitForTimeout(40)
      const now = await page.evaluate(() => [...document.querySelectorAll('.paged-page')].map(one => `${one.dataset.pageKey}${one.className}`).join('|'))
      if (now === drawn && !now.includes('paged-page-loading')) break
      drawn = now
    }
    // a page that begins with an empty line: whether it had room at the foot of the page before
    const at = await page.evaluate(foot, starts[number - 1].block)
    if (at?.line != null && before != null) console.log(`FOOT ${i} page=${number - 1} room=${before.room.toFixed(2)} next=${starts[number - 1].block} line=${at.line.toFixed(2)}`)
    before = at
    for (const [key, seen, outside] of await page.evaluate(drawnLetters, repeating)) {
      for (const letter of seen) { if (!pagesOf.has(letter)) pagesOf.set(letter, new Set()); pagesOf.get(letter).add(key) }
      for (const letter of outside) all.add(letter)
    }
  }
  // the pages after the last one looked at hold the rest of its blocks
  const end = last < starts.length ? starts[last - 1].block : Infinity
  const isCounted = letter => Number(letter.split(':')[0]) < end
  const lost = [...all].filter(letter => !pagesOf.has(letter) && isCounted(letter)), twice = [...pagesOf].filter(([letter, on]) => on.size > 1 && isCounted(letter))
  const places = new Map()                                           // where they are: block, first to last letter, the pages
  for (const [letter, on] of [...lost.map(letter => [letter, 'no page']), ...twice.map(([letter, on]) => [letter, [...on].join(' + ')])]) {
    const [block, offset] = letter.split(':').map(Number), key = `${block} ${on}`, place = places.get(key)
    if (place) { place.from = Math.min(place.from, offset); place.to = Math.max(place.to, offset); place.count++ } else places.set(key, { block, on, from: offset, to: offset, count: 1 })
  }
  for (const { block, on, from, to, count } of [...places.values()].slice(0, 12)) console.log(`PLACE ${i} block=${block} letters=${from}-${to} count=${count} on=${on}`)
  return { seen: pagesOf.size, lost: lost.length, twice: twice.length }
}

const corpus = fs.readFileSync(listFile, 'utf8').split(/\r?\n/).map((line, i) => ({ i: i + 1, file: line.trim() })).filter(e => e.file)
// --shard: the documents that take long (layout-corpus-seconds.txt, measured on the runner) first, each to the shard with the least so far; one that is not
// there counts as a short one. The file only evens out the shards: every document of the list is in exactly one of them whatever it says
const seconds = new Map(fs.readFileSync(path.join(here, 'layout-corpus-seconds.txt'), 'utf8').split(/\r?\n/).filter(Boolean).map(line => { const [file, time] = line.split('\t'); return [file, Number(time)] }))
const secondsOf = entry => seconds.get(entry.file) ?? 0.9
const loads = Array(shards).fill(0), shardOf = new Map()
for (const entry of [...corpus].sort((a, b) => secondsOf(b) - secondsOf(a))) {
  const least = loads.indexOf(Math.min(...loads))
  loads[least] += secondsOf(entry); shardOf.set(entry.i, least)
}
const mine = corpus.filter(e => shardOf.get(e.i) === shard)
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
// PAGED_VIEW_BROWSER: another browser, for two trees beside each other in it (layoutBeside.mjs); not for the golden files
const own = process.env.PAGED_VIEW_BROWSER
let browser = await chromium.launch(own ? { executablePath: own } : {})
// a golden file is one browser's: Chromium below 143 (137 seen, 143 not) cuts a table row's first line in two at a page's foot (NOTES.md)
console.log(`BROWSER ${browser.version()}`)
if (parseInt(browser.version()) < 143 && !(own && !checkFile && !checkLettersFile)) { console.log('the golden files are of a Chromium from 143 on'); devServer?.kill(); process.exit(1) }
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
const lettersOut = lettersFile ? fs.createWriteStream(lettersFile) : null
let lettersWorse = 0, keptWrong = 0, holes = 0
/** The service's own answer to a damaged or protected file (Program.cs OpenFailedMessage): that is such a document's result. */
const isRefused = reason => /open failed: 400 .*FastDocViewOpenFailed:/.test(reason)
const totals = { y0Checked: 0, y0Different: 0, documents: 0, matched: 0, breaksMatched: 0, diffs: 0, measured: 0, measuredColumns: 0, kept: 0 }
try {
  // --warmup <file>: laid out first in this same browser and not counted (the first document a fresh browser lays out on a
  // Windows runner measures differently; a later one in the same browser does not)
  const warmup = option('--warmup')
  // --warmup each: every file is laid out once first in this browser, uncounted (Chromium on Windows settles the fallback
  // font for characters it has not shaped before after the first layout: only a second layout of the same text repeats)
  const runs = warmup === 'each' ? mine.flatMap(entry => [{ ...entry, isWarmup: true }, entry])
    : [...(warmup ? [{ i: 'warmup', file: warmup, isWarmup: true }] : []), ...mine]
  // a document that did not open in its time at the warmup is not waited for a second time: that is its result
  const neverOpened = new Set(), warmups = new Map()
  for (const [place, { i, file, isWarmup, isAgain }] of runs.entries()) {
    const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
    if (process.env.PAGED_GOLDEN_INIT) await page.addInitScript(process.env.PAGED_GOLDEN_INIT)
    let pageError = false, began = Date.now(), asked = 0, isUnanswered = false
    page.on('request', () => { asked++ })
    page.on('pageerror', () => { pageError = true })
    // a request that got no answer (the page sees only "Failed to fetch"): which one, and the browser's reason
    page.on('requestfailed', async request => {
      const why = request.failure()?.errorText, at = Date.now() - began, count = asked
      // (an embedded font's address, fdv-font:, is the host's to resolve: the app does, the demo does not)
      if (why === 'net::ERR_ABORTED' || !request.url().startsWith('http')) return
      if (/CONNECTION/.test(why ?? '')) isUnanswered = true
      console.log(`REQUEST-FAILED ${i} ${request.method()} ${new URL(request.url()).host}${new URL(request.url()).pathname} ${why} at ${at} ms, request ${count}; the service ${await isUp() ? 'answers' : 'does not answer'}`)
    })
    // PAGED_GOLDEN_CPU_SLOWDOWN=<n>: the page's CPU n times slower (Chromium's throttling): the layout must not depend on timing
    if (process.env.PAGED_GOLDEN_CPU_SLOWDOWN) await (await page.context().newCDPSession(page)).send('Emulation.setCPUThrottlingRate', { rate: Number(process.env.PAGED_GOLDEN_CPU_SLOWDOWN) })
    let status = 'complete', starts = [], stats = null, reason = ''
    // the golden file has it as never opened, and no page to compare: a shorter time says as much
    const isKnownNotToOpen = golden.get(file)?.status === 'timeout' && !golden.get(file).starts
    const limitSeconds = isKnownNotToOpen ? Math.min(NEVER_OPENS_SECONDS, timeoutSeconds) : timeoutSeconds
    began = Date.now()
    try {
      if (neverOpened.has(i)) throw Object.assign(new Error('open did not return'), { isTimeout: true })
      await page.goto(url)
      const remaining = () => limitSeconds * 1000 - (Date.now() - began)
      const opened = await within(page.evaluate(f => window.__pagedViewTest.open(f), path.resolve(repository, file)), remaining())
      if (!opened) { neverOpened.add(i); throw Object.assign(new Error('open did not return'), { isTimeout: true }) }
      const { firstPageMilliseconds } = opened.value
      // the view lays the canonical run out to the end by itself (a pass per frame); wait for it, or for it to stall
      let state
      for (;;) {
        const asked = await within(page.evaluate(() => window.__pagedViewTest.state()), remaining())
        if (!asked) { status = 'timeout'; break }
        state = asked.value
        // (blocks read again once the index was whole are laid out by then too)
        if (state?.isComplete && !state.dirtyBlocks && !state.editsPending) break
        if (state?.isStalled || state?.lastError) { status = state.lastError ? 'error' : 'stalled'; reason = state.lastError ?? ''; break }
        if (Date.now() - began > limitSeconds * 1000) { status = 'timeout'; break }
        await page.waitForTimeout(50)
      }
      const layoutMs = Date.now() - began
      // a busy page is given a minute more for its pages so far (a timed-out layout is compared on those)
      starts = (await within(page.evaluate(() => window.__pagedViewTest.pageStarts()), Math.max(remaining(), 60_000)))?.value ?? []
      if (process.env.PAGED_GOLDEN_EVAL) console.log('EVAL', i, JSON.stringify(await page.evaluate(process.env.PAGED_GOLDEN_EVAL)))
      const perPage = state?.measurementsPerPage
      stats = { pages: starts.length, firstPageMs: Math.round(firstPageMilliseconds), layoutMs, measureMs: state?.measureMilliseconds, passes: state?.passes,
        perPage: perPage?.total ?? null, perPageColumns: perPage?.columns ?? null, kinds: perPage?.byKind?.join('/') ?? null, keptHeight: state?.keptBodyHeight ?? null,
        ...(state?.y0Checks?.checked ? { y0Checked: state.y0Checks.checked, y0Different: state.y0Checks.different } : {}) }
    } catch (error) {
      status = error?.isTimeout ? 'timeout' : 'error'
      reason = String(error?.message ?? error)
    }
    if ((lettersFile || checkLettersFile) && !isWarmup && status === 'complete') {
      const found = (await within(letters(page, starts, i).catch(error => ({ error: String(error?.message ?? error).split('\n')[0].replace(/[^ -~]/g, '?').slice(0, 160) })), 300_000))?.value ?? { error: 'no answer' }
      if (found.error) { console.log(`LETTERS ${i} error=${found.error}`); if (checkLettersFile) lettersWorse++ }
      else {
        console.log(`LETTERS ${i} seen=${found.seen} lost=${found.lost} twice=${found.twice}`)
        lettersOut?.write(`${file}\t${found.lost}\t${found.twice}\n`)
        const known = knownLetters.get(file) ?? { lost: 0, twice: 0 }
        if (checkLettersFile && (found.lost > known.lost || found.twice > known.twice)) { lettersWorse++; console.log(`LETTERS-WORSE ${i} lost=${known.lost}->${found.lost} twice=${known.twice}->${found.twice}`) }
      }
    }
    if (argv.includes('--kept') && !isWarmup && status === 'complete') for (const from of [1, 2]) {
      const told = await within(page.evaluate(block => window.__pagedViewTest.layOutFrom(block), from).catch(error => ({ error: String(error?.message ?? error).split('\n')[0].replace(/[^ -~]/g, '?').slice(0, 160) })), 600_000)
      if (told?.value === null) continue                                 // fewer blocks than that
      const found = told?.value ?? { error: 'no answer' }
      console.log(`KEPT ${i} from=${from} ${Object.entries(found).map(([k, v]) => `${k}=${v}`).join(' ')}`)
      if (found.error || found.different > 0) keptWrong++
    }
    // PAGED_GOLDEN_MEMORY=1 (Linux): what the browser's page process holds after the layout, and the script heap of it
    if (process.env.PAGED_GOLDEN_MEMORY && !isWarmup) {
      const { processInfo } = await (await browser.newBrowserCDPSession()).send('SystemInfo.getProcessInfo')
      const resident = processInfo.filter(one => one.type === 'renderer').map(one => Number(/VmRSS:\s+(\d+)/.exec(fs.readFileSync(`/proc/${one.id}/status`, 'utf8'))?.[1] ?? 0))
      console.log(`MEMORY ${i} rendererMB=${Math.round(Math.max(...resident) / 1024)} heapMB=${Math.round(await page.evaluate(() => performance.memory.usedJSHeapSize) / 1048576)}`)
    }
    if (pageError && status === 'complete') status = 'complete-pageerror'
    // a page that is still busy is not waited for: the browser goes and a new one lays out the next file
    if (!(await within(page.close().catch(() => null), 30_000))) { await within(browser.close().catch(() => null), 30_000); browser = await chromium.launch(own ? { executablePath: own } : {}) }
    // no connection for one request to the demo's web server, which passes it to the service (seen twice on a Windows runner, 7 s into a long document): laid out once more
    if (status === 'error' && isUnanswered && !isAgain) { console.log(`AGAIN ${i}${isWarmup ? ' (warmup)' : ''}`); runs.splice(place + 1, 0, { i, file, isWarmup, isAgain: true }); continue }
    const line = starts.map(formatStart).join(' ')
    if (isWarmup) { warmups.set(i, status); console.log(`WARMUP ${i} status=${status} pages=${starts.length}`); continue }
    totals.documents++
    totals.y0Checked += stats?.y0Checked ?? 0; totals.y0Different += stats?.y0Different ?? 0
    if (stats?.perPage != null && stats.keptHeight) { totals.measured += stats.perPage * stats.keptHeight; totals.measuredColumns += (stats.perPageColumns ?? 0) * stats.keptHeight; totals.kept += stats.keptHeight }
    console.log(`STATS ${i} status=${status} ` + (stats ? Object.entries(stats).map(([k, v]) => `${k}=${v}`).join(' ') : '')
      // the reason in ASCII only (an exception's message can quote a document's text)
      + (reason ? ` reason=${reason.split('\n')[0].replace(/[^ -~]/g, '?').slice(0, 160)}` : ''))
    if (out && (status === 'stalled' || status === 'complete-pageerror' || (status === 'error' && !isRefused(reason)) || (warmups.get(i) ?? status) !== status)) {
      holes++
      console.log(`HOLE ${i} status=${status} warmup=${warmups.get(i) ?? '-'} pages=${starts.length}`)
    }
    if (out) { out.write(`${file}\t${status}\t${line}\n`); console.log(`GOLDEN ${i} ${status} ${line}`) }
    if (checkFile) {
      const want = golden.get(file)
      if (!want) { console.log(`DIFF ${i} no-golden`); totals.diffs++; continue }
      let wanted = want.starts ? want.starts.split(' ') : [], got = line ? line.split(' ') : []
      // a layout stopped by the time limit: the pages it reached are final (the run goes front to back), so the pages both
      // runs reached are compared; one the golden file has whole must be whole here too
      const prefix = want.status === 'timeout' || status === 'timeout'
      if (prefix) { const n = Math.min(wanted.length, got.length); wanted = wanted.slice(0, n); got = got.slice(0, n) }
      const statusEqual = want.status === status || want.status === 'timeout'
      const breaksEqual = statusEqual && wanted.length === got.length && wanted.every((s, k) => breakOf(s) === breakOf(got[k]))
      if (statusEqual && wanted.join(' ') === got.join(' ')) { totals.matched++; totals.breaksMatched++; console.log(`MATCH ${i}${prefix ? ` first-pages=${got.length}` : ''}`); continue }
      if (breaksEqual) totals.breaksMatched++
      else totals.diffs++
      const k = wanted.findIndex((s, n) => s !== got[n])
      const at = k < 0 ? Math.min(wanted.length, got.length) : k
      console.log(`DIFF ${i} ${breaksEqual ? 'y0-or-notes-only' : 'BREAKS'} status=${want.status}->${status} pages=${wanted.length}->${got.length} page=${at + 1} golden=${wanted[at] ?? '-'} now=${got[at] ?? '-'}`)
    }
  }
} finally {
  out?.end()
  lettersOut?.end()
  await browser.close(); await vite.close(); devServer?.kill()
}
const perPage = totals.kept > 0 ? (totals.measured / totals.kept).toFixed(3) : 'n/a'
const perPageColumns = totals.kept > 0 ? (totals.measuredColumns / totals.kept).toFixed(3) : 'n/a'
console.log(`SUMMARY shard=${shard}/${shards} documents=${totals.documents} perPage=${perPage} perPageColumns=${perPageColumns} measured=${Math.round(totals.measured)} kept=${Math.round(totals.kept)}`
  + (argv.includes('--verify-y0') ? ` y0Checked=${totals.y0Checked} y0Different=${totals.y0Different}` : '')
  + (checkLettersFile ? ` lettersWorse=${lettersWorse}` : '')
  + (argv.includes('--kept') ? ` keptWrong=${keptWrong}` : '')
  + (recordFile ? ` holes=${holes}` : '')
  + (checkFile ? ` matched=${totals.matched} breaksMatched=${totals.breaksMatched} breakDiffs=${totals.diffs}` : ''))
process.exit((failOnDiff && totals.diffs > 0) || lettersWorse > 0 || keptWrong > 0 || holes > 0 ? 1 : 0)
