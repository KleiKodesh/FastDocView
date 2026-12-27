// Makes the golden files (test-data/paged-golden/page-starts.txt, letters.txt) from the logs of a golden run's baseline side (paged-layout-golden.yml, sides ["base"]),
// and tells of every document whose pages change where they change and what stands there.
//   gh api repos/<owner>/<repository>/actions/jobs/<job>/logs > <folder>/base-<shard>.log       (one file per job)
//   node playwright/recordGolden.mjs <log file or folder>... [--write] [--all]
// --write: the files are written; only from a whole run (every document of the corpus once, one browser from Chromium 143 on). --all: also what changes behind a table.
// The documents that changed are opened in the DevServer (FASTDOCVIEW_DEV_URL, else this tree's Release build is started) and the blocks at each change read:
//   DOCUMENT <i> <file> pages=<before>-><after> places=<n> table=<n> other=<n>    a place = where the pages part after a start both have; they may meet again
//     row    page <n>: ...      a page starts inside a table there, now or before: a row or a table is cut
//     table  page <n>: ...      a table stands on the page that ends there, uncut
//     other  page <n>: ...      no table: to be read one by one
//   REST <i> ...                 the same page starts, another place inside the block (y0), page height or notes
//   LETTERS <i> ...              more or fewer letters on no page / on two
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'

const repository = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..')
const argv = process.argv.slice(2), isWriting = argv.includes('--write'), isTellingAll = argv.includes('--all')
const logs = argv.filter(one => !one.startsWith('--')).flatMap(one => fs.statSync(one).isDirectory() ? fs.readdirSync(one).filter(name => name.endsWith('.log')).map(name => path.join(one, name)) : [one])
if (logs.length === 0) { console.log('no logs'); process.exit(1) }
const golden = path.join(repository, 'test-data/paged-golden')
const linesOf = file => fs.readFileSync(file, 'utf8').split(/\r?\n/)
const corpus = new Map(linesOf(path.join(repository, 'paged-view/playwright/layout-corpus.txt')).map((line, i) => [i + 1, line.trim()]).filter(([, file]) => file))

// the run, from its logs (each line begins with the runner's time)
const now = new Map(), letters = new Map(), browsers = new Set(), faults = []
const START = /^\d+,[-\d.e]+,\d+,[01],[-\d.e]+,[\d.]+(\|\S*)?$/
for (const log of logs) {
  const pages = new Map(), browsersHere = new Set()
  for (const line of linesOf(log)) {
    const told = /^\S+ (BROWSER|STATS|GOLDEN|LETTERS) (.*)$/.exec(line)
    if (!told) continue
    const [, what, rest] = told, [i, ...words] = rest.split(' ')
    if (what === 'BROWSER') { if (/^\d+\./.test(i)) browsersHere.add(i) }           // (layoutGolden.mjs's own line, not the action's)
    else if (what === 'STATS') pages.set(Number(i), Number(/ pages=(\d+)/.exec(rest)?.[1] ?? 0))
    else if (what === 'LETTERS') {
      const found = /lost=(\d+) twice=(\d+)/.exec(rest)
      if (found) letters.set(Number(i), { lost: Number(found[1]), twice: Number(found[2]) })
      else faults.push(`the letters of ${i} were not read: ${words.join(' ')}`)
    } else {
      const [status, ...starts] = words.filter(Boolean)
      if (now.has(Number(i))) faults.push(`document ${i} is there twice (${path.basename(log)})`)
      if (starts.length !== pages.get(Number(i)) || starts.some(start => !START.test(start))) faults.push(`the page starts of ${i} are not whole: ${starts.length} of ${pages.get(Number(i))}`)
      now.set(Number(i), { status, starts })
    }
  }
  if (browsersHere.size !== 1) faults.push(`${path.basename(log)}: the browser's version is told ${browsersHere.size} times`)
  for (const one of browsersHere) browsers.add(one)
}
if (browsers.size > 1) faults.push(`more than one browser: ${[...browsers].join(', ')}`)
for (const one of browsers) if (parseInt(one) < 143) faults.push(`Chromium ${one}: below 143`)
const missing = [...corpus.keys()].filter(i => !now.has(i))
if (missing.length > 0) faults.push(`${missing.length} documents are missing: ${missing.slice(0, 20).join(', ')}`)
for (const i of now.keys()) if (!corpus.has(i)) faults.push(`document ${i} is not in the corpus`)

const known = new Map(linesOf(path.join(golden, 'page-starts.txt')).filter(Boolean).map(line => { const [file, status, starts] = line.split('\t'); return [file, { status, starts: starts ? starts.split(' ') : [] }] }))
const knownLetters = new Map(linesOf(path.join(golden, 'letters.txt')).filter(Boolean).map(line => { const [file, lost, twice] = line.split('\t'); return [file, { lost: Number(lost), twice: Number(twice) }] }))

// what the pass condition of layoutGolden.mjs compares (breakOf there)
const breakOf = start => start.split('|')[0].split(',').slice(0, 4).join(',')
const read = start => { const [block, offset, blanks, repeats, y0] = start.split('|')[0].split(',').map(Number); return { block, offset, blanks, repeats, y0 } }
/** The places where two lists of page starts part: from a start both have to the next one both have. */
function placesOf(before, after) {
  const places = [], pagesAfter = new Map()
  after.forEach((start, k) => { const key = breakOf(start); pagesAfter.set(key, [...pagesAfter.get(key) ?? [], k]) })
  let i = 0, j = 0
  while (i < before.length || j < after.length) {
    if (i < before.length && j < after.length && breakOf(before[i]) === breakOf(after[j])) { i++; j++; continue }
    places.push({ page: j + 1, from: after[j - 1] ?? null, was: before[i], is: after[j] })
    let next
    while (i < before.length && (next = pagesAfter.get(breakOf(before[i]))?.find(k => k >= j)) === undefined) i++
    j = next ?? after.length
  }
  return places
}

const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const isUp = () => fetch(`${devUrl}/api/memory`).then(answer => answer.ok, () => false)
let devServer = null
async function startServer() {
  if (await isUp()) return
  const folder = path.join(repository, 'FastDocView.DevServer')
  devServer = spawn(path.join(folder, 'bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: folder, stdio: 'ignore' })
  devServer.on('error', () => {})
  for (let i = 0; i < 100 && !(await isUp()); i++) await new Promise(resolve => setTimeout(resolve, 200))
  if (!(await isUp())) throw new Error(`no DevServer at ${devUrl}: build it (dotnet build FastDocView.DevServer -c Release)`)
}
/** Tells what a block is, without its text; the blocks of one document, read as they are asked for. */
async function openBlocks(file) {
  const answer = await fetch(`${devUrl}/api/documents`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ path: path.resolve(repository, file) }) })
  if (!answer.ok) throw new Error(`${file} did not open`)
  const { id } = await answer.json(), kinds = new Map()
  const kindsOf = async (first, last) => {
    for (let at = first; at <= last; at += 200) {
      const count = Math.min(200, last - at + 1)
      if (Array.from({ length: count }, (_, k) => kinds.has(at + k)).every(Boolean)) continue
      const blocks = await (await fetch(`${devUrl}/api/documents/${id}/blocks?first=${at}&count=${count}`)).json()
      for (const { index, html } of blocks) {
        const rows = html.match(/<tr[\s>]/g)?.length ?? 0
        kinds.set(index, rows > 0 ? `table of ${rows} rows` : [/^<([a-z0-9-]+)/i.exec(html)?.[1] ?? 'text', /<img/.test(html) ? 'picture' : '', /<svg/.test(html) ? 'drawing' : '', /page-break|column-break/.test(html) ? 'break' : '', /note-reference/.test(html) ? 'note' : '', /<ruby/.test(html) ? 'ruby' : ''].filter(Boolean).join('+'))
      }
    }
    return Array.from({ length: last - first + 1 }, (_, k) => [first + k, kinds.get(first + k) ?? 'none'])
  }
  return { kindsOf, close: () => fetch(`${devUrl}/api/documents/${id}`, { method: 'DELETE' }) }
}

const totals = { documents: 0, same: 0, rest: 0, changed: 0, added: 0, row: 0, table: 0, other: 0 }, toRead = []
try {
  for (const [i, { status, starts }] of [...now].sort(([a], [b]) => a - b)) {
    const file = corpus.get(i), was = known.get(file)
    if (!file) continue
    totals.documents++
    // a time limit or an error where the files have whole pages is no page start to record
    if (was?.status === 'complete' && status !== 'complete') faults.push(`document ${i} did not end: ${status} after ${starts.length} pages, the files have ${was.starts.length}`)
    if (!was) { totals.added++; console.log(`NEW ${i} ${file} status=${status} pages=${starts.length}`); continue }
    let before = was.starts, after = starts
    // a layout stopped by the time limit has the pages it reached
    if (was.status === 'timeout' || status === 'timeout') { const count = Math.min(before.length, after.length); before = before.slice(0, count); after = after.slice(0, count) }
    else if (was.status !== status) { totals.changed++; toRead.push(i); console.log(`DOCUMENT ${i} ${file} status=${was.status}->${status} pages=${was.starts.length}->${starts.length}`); continue }
    if (before.join(' ') === after.join(' ')) { totals.same++; continue }
    const places = placesOf(before, after)
    if (places.length === 0) {
      totals.rest++
      const at = before.findIndex((start, k) => start !== after[k])
      console.log(`REST ${i} ${file} pages=${after.length} differing=${before.filter((start, k) => start !== after[k]).length} first=${at + 1} was=${before[at]} is=${after[at]}`)
      continue
    }
    totals.changed++
    await startServer()
    const blocks = await openBlocks(file), told = []
    try {
      for (const place of places) {
        const ends = [place.was, place.is].filter(Boolean).map(read), first = place.from ? read(place.from).block : 0
        // the page that ends elsewhere: from the start both have to the later of the two that part. At its end the blocks that begin there; at most 400 blocks of it
        const last = ends.length > 0 ? Math.max(...ends.map(end => end.block)) : first
        const kinds = new Map(await blocks.kindsOf(Math.max(first, last - 400), last))
        const isTable = block => kinds.get(block)?.startsWith('table') ?? false
        place.kind = ends.some(end => isTable(end.block) && (end.offset !== 0 || end.y0 !== 0 || end.repeats === 1)) ? 'row' : [...kinds.keys()].some(isTable) ? 'table' : 'other'
        totals[place.kind]++
        const at = start => { if (!start) return 'no page'; const { block, offset, blanks, y0 } = read(start); return `${block}${offset || y0 ? `:${offset} y0=${y0}` : ''}${blanks ? ` after ${blanks} empty` : ''} (${kinds.get(block) ?? 'far above'})` }
        told.push([place.kind, `  ${place.kind.padEnd(6)} page ${place.page}: was ${at(place.was)}, is ${at(place.is)}; the page before starts at ${at(place.from)}`
          + (place.kind === 'other' ? `; on it ${[...new Set([...kinds.values()])].slice(0, 8).join(', ')}` : '')])
      }
    } finally { await blocks.close() }
    const count = kind => told.filter(([one]) => one === kind).length
    console.log(`DOCUMENT ${i} ${file} pages=${before.length}->${after.length} places=${places.length} row=${count('row')} table=${count('table')} other=${count('other')}`)
    if (count('other') > 0) toRead.push(i)
    // the first place, and every one that no table explains
    for (const [k, [kind, line]] of told.entries()) if (k === 0 || kind === 'other' || isTellingAll) console.log(line)
  }
} finally { devServer?.kill() }

for (const [i, found] of [...letters].sort(([a], [b]) => a - b)) {
  const was = knownLetters.get(corpus.get(i)) ?? { lost: 0, twice: 0 }
  if (found.lost !== was.lost || found.twice !== was.twice) console.log(`LETTERS ${i} ${corpus.get(i)} ${found.lost > was.lost || found.twice > was.twice ? 'WORSE' : 'fewer'} lost=${was.lost}->${found.lost} twice=${was.twice}->${found.twice}`)
}
console.log(`SUMMARY browser=${[...browsers].join('+') || 'not told'} ${Object.entries(totals).map(([name, count]) => `${name}=${count}`).join(' ')}`)
console.log(`TO READ ${toRead.length}: ${toRead.join(' ')}`)
for (const fault of faults) console.log(`FAULT ${fault}`)
if (isWriting) {
  if (faults.length > 0) { console.log('nothing written'); process.exit(1) }
  const ordered = [...corpus].map(([i, file]) => [file, now.get(i), letters.get(i)])
  fs.writeFileSync(path.join(golden, 'page-starts.txt'), ordered.map(([file, { status, starts }]) => `${file}\t${status}\t${starts.join(' ')}\n`).join(''))
  fs.writeFileSync(path.join(golden, 'letters.txt'), ordered.filter(([, , found]) => found && (found.lost > 0 || found.twice > 0)).map(([file, , found]) => `${file}\t${found.lost}\t${found.twice}\n`).join(''))
  console.log('written')
}
