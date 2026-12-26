// Random documents and random edits in the Pages view (demo/randomPages.ts): every word whole on exactly one page, the one the layout put it
// on, whatever the size of a pass, every footnote's too; after edits, undo, paper changes and jumps the pages of a fresh layout.
// What is still being laid out at the time limit is counted on its own, TIME-OUT: not wrong, and not right either (exit code 2 when nothing is
// wrong). A failure listed in random-known.json is counted as KNOWN; one that is right now, or wrong in another way, fails the
// check, and so does every other failure, also when the base has it too: the list holds what this tree is known to do wrong.
//   node playwright/randomPagesCheck.mjs <kind,... | all | sequences | sequences-small-passes | written | reduced> <count of each> [<first seed> | new] [<pages at once>]
// RANDOM_PAGES_RESULTS: a file each document's result is written to. RANDOM_PAGES_BESIDE: such a file of another tree (random-pages.yml's base):
// only its documents that are not right are laid out here, nothing is judged, and the two trees' results are printed side by side.
// The first seed is printed; with it the same documents come again. A document that fails is made smaller block by block and printed, and with
// RANDOM_PAGES_FOLDER written there whole; one of those files in place of the kinds checks that document again.
// `reduced`: every document of random-reduced, each one that was wrong once.
import { chromium } from 'playwright'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import { createServer } from 'vite'
import { compare } from './randomPagesCompare.mjs'

const KINDS = ['tables', 'merged', 'headers', 'nested', 'breaks', 'breaks-mark-line', 'columns', 'doc', 'rtf', 'odt', 'notes', 'mixed', 'first-page', 'pictures', 'cell-notes']
// Documents that were laid out or drawn wrong once (written as writtenDocument in demo/randomPages.ts says), in Word modes 15 and 11.
const x = (count, text) => Array(count).fill(text).join(' ')
const WRITTEN = [
  // the page starts were right, but 43 lines were missing from the drawn page
  'T{2 K2 W43 1}', 'T{20 K20 K20 K20 1}',
  // kept rows longer than a page together, under a header row that does not keep, one that does, and alone: pages without end
  `p3 T{${x(60, 'K1/1')}} p3`, `p3 T{H1 ${x(60, 'K1/1')}} p3`, `p3 T{HK1 ${x(130, 'K1/1')}} p3`, `p30 T{HK1 ${x(20, 'K1/1')}} p3`, `p30 T{HK1 ${x(60, 'K1/2')}} p3`,
  'p3 T{H1 K50/1 1} p3', 'p3 T{H1 K1/1 K50/1 1} p3', 'p3 T{K50/1 1} p3', 'p3 T{1 K50/50 1} p3', 'p3 T{H20 K30/1 5} p3', `p3 T{H2 ${x(12, 'KW4/3')}} p3`,
  // cells cut on one page, each at a line of its own; a table in a cell beside merged cells
  'p10 T{60/3 3/60 45/45}', 'p5 T{rs3*70/2 1 50 1/1}', 'p5 T{T{30 K20 30}/rs2*50 4 1/1}', 'p5 T{H1/1 rs2*T{H2 40/3 W20/1}/60 5}',
  // a page under repeated header rows ends in a row of a fixed height below its text: the next page showed that text again, cut at its top
  'T{H38 3 W3 F1/1}',
]
/**
 * Kind -> seed (or written document and mode) -> { problem: the first one it is known to have, cause }. Empty when all is right.
 * The random edits without paper changes are other edits: "sequences without paper changes".
 */
const known = JSON.parse(fs.readFileSync(new URL('./random-known.json', import.meta.url), 'utf8'))
const [kindsText = 'all', countText = '100', seedText = '1', workersText = '4'] = process.argv.slice(2)
const isFile = kindsText.endsWith('.json'), folder = process.env.RANDOM_PAGES_FOLDER
const kinds = isFile ? [] : kindsText === 'all' ? KINDS : kindsText.split(','), count = Number(countText), first = seedText === 'new' ? Math.floor(Math.random() * 2 ** 30) : Number(seedText)
const reducedFolder = new URL('./random-reduced/', import.meta.url), reduced = fs.readdirSync(reducedFolder).filter(name => name.endsWith('.json')).sort()
const vite = await createServer({ configFile: path.join(path.dirname(fileURLToPath(import.meta.url)), '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const base = vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
const open = async () => {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.goto(`${base}blocks.html`)
  await page.waitForFunction(() => window.__randomPages)
  return page
}
const resultsFile = process.env.RANDOM_PAGES_RESULTS, beside = process.env.RANDOM_PAGES_BESIDE ? JSON.parse(fs.readFileSync(process.env.RANDOM_PAGES_BESIDE, 'utf8')) : null
const results = {}, hasPaperChanges = process.env.RANDOM_PAGES_NO_PAPER !== '1'
// (nine mixed documents of 74 to 209 pages took 16 to 110 s a layout, and a check makes several of each: slow, not endless)
const LIMIT = 900_000
/** Runs one check in a page of its own, closed after it: kept from document to document, a page came to 2.3 GB in the mixed ones. */
async function run(name, ...values) {
  const page = await open()
  let timer
  try {
    return await Promise.race([page.evaluate(([name, values]) => window.__randomPages[name](...values), [name, values]),
      new Promise((_, reject) => { timer = setTimeout(() => reject(new Error(`no answer in ${LIMIT / 1000} s`)), LIMIT) })])
  } catch (error) {
    const text = String(error).slice(0, 300), isLate = /no answer in/.test(text)
    return { problems: isLate ? [] : [text], timedOut: isLate ? [text] : [], pages: 0 }
  } finally { clearTimeout(timer); await page.close().catch(() => {}) }
}
/** The document without every block (then every row) it fails without. */
async function smaller(kind, seed, document, until) {
  const fails = async blocks => Date.now() < until && blocks.length > 0 && (await run('checkDocument', kind, seed, { ...document, blocks })).problems.length > 0
  let blocks = document.blocks
  if (document.sections.length > 1) return blocks
  for (let size = blocks.length >> 1; size >= 1; size >>= 1) for (let i = blocks.length - size; i >= 0; i -= size) {
    const less = blocks.filter((_, k) => k < i || k >= i + size)
    if (await fails(less)) blocks = less
  }
  for (let b = 0; b < blocks.length; b++) if (!blocks[b].notes && !/rowspan|<td>[^]*<table/.test(blocks[b].html)) for (let rows = blocks[b].html.match(/<tr[^]*?<\/tr>/g) ?? [], i = rows.length - 1; i >= 0 && rows.length > 1; i--) {
    const less = rows.filter((_, k) => k !== i), changed = blocks.map((block, k) => k === b ? { ...block, html: `<table>${less.join('')}</table>` } : block)
    if (await fails(changed)) { blocks = changed; rows = less }
  }
  return blocks
}
const knownOf = (kind, name) => known[kind.startsWith('sequences') && !hasPaperChanges ? `${kind} without paper changes` : kind]?.[name]
let failures = 0, late = 0
if (isFile) {
  const { problems, starts } = await run('checkDocument', 'tables', 1, JSON.parse(fs.readFileSync(kindsText, 'utf8')))
  console.log(`${problems.length === 0 ? 'PASS' : 'FAIL'} ${kindsText}: ${problems.join('\n  ')}\n  ${starts?.join(' ')}`)
  failures = problems.length
}
for (const kind of kinds) {
  const isSmall = kind === 'sequences-small-passes', isSequence = kind === 'sequences' || isSmall, isWritten = kind === 'written', isReduced = kind === 'reduced', began = Date.now(), total = isWritten ? 2 * WRITTEN.length : isReduced ? reduced.length : count
  let next = 0, wrong = 0, asKnown = 0, timedOut = 0, pages = 0
  await Promise.all(Array.from({ length: Number(workersText) }, async () => {
    while (next < total) {
      const place = next++, seed = isWritten || isReduced ? 0 : first + place, mode = place % 2 ? 11 : 15, name = isWritten ? `${WRITTEN[place >> 1]} mode ${mode}` : isReduced ? reduced[place] : `${seed}`
      if (beside && !(beside[kind]?.[name]?.state !== 'right')) continue
      const result = await run(...isWritten ? ['checkWritten', WRITTEN[place >> 1], mode] : isReduced ? ['checkDocument', 'tables', 1, JSON.parse(fs.readFileSync(new URL(name, reducedFolder), 'utf8'))] : isSequence ? ['checkSequence', seed * 7919 + 13, hasPaperChanges, isSmall ? (place % 2 ? 3 : 1) : undefined] : ['checkDocument', kind, seed * 7919 + 13])
      const { problems } = result, expected = knownOf(kind, name)?.problem
      pages += result.pages;
      (results[kind] ??= {})[name] = { state: problems.length > 0 ? 'wrong' : result.timedOut.length > 0 ? 'timed out' : 'right', first: problems[0] ?? result.timedOut[0] ?? '' }
      if (beside) continue
      if (problems.length === 0 && result.timedOut.length > 0) { timedOut++; console.log(`  TIME-OUT ${kind} ${name}: ${result.timedOut.join('\n      ')}`); continue }
      if (expected !== undefined && problems[0] === expected) { asKnown++; console.log(`  KNOWN ${kind} ${name}: ${expected}`); continue }
      if (expected !== undefined) problems.push(`random-known.json has it as: ${expected}`)
      if (problems.length === 0) continue
      const shown = ++wrong <= 12, blocks = shown && wrong <= 5 && !isWritten && !isReduced && result.document ? await smaller(kind, seed * 7919 + 13, result.document, Date.now() + 60_000) : null
      if (blocks && folder) fs.writeFileSync(path.join(folder, `${kind}-${seed}.json`), JSON.stringify({ ...result.document, blocks }, null, 1))
      if (shown) console.log(`  ${kind} ${name}: ${problems.join('\n      ')}${result.steps ? `\n    ${result.steps.join(' | ')}` : ''}`
        + (blocks ? `\n    mode ${result.document.sections[0].wordCompatibilityMode}, smaller: ${blocks.map(block => block.html).join('').replace(/(w\d+)( w\d+){6,}/g, match => `[${match.split(' ').length} words]`).slice(0, 1800)}` : ''))
      else console.log(`  ${kind} ${name}: ${problems[0]}`)
    }
  }))
  if (beside) continue
  if (wrong > 0) failures++
  if (timedOut > 0) late++
  console.log(`${wrong > 0 ? 'FAIL' : timedOut > 0 ? 'TIME-OUT' : asKnown > 0 ? 'ONLY KNOWN FAILURES' : 'PASS'} ${kind}${isWritten || isReduced ? '' : `, seeds ${first} to ${first + count - 1}`}: ${total - wrong - asKnown - timedOut} right, ${wrong} wrong, ${asKnown} known wrong, ${timedOut} timed out, of ${total} (${pages} pages, ${Math.round((Date.now() - began) / 1000)} s)`)
}
if (resultsFile) fs.writeFileSync(resultsFile, JSON.stringify(results))
if (beside) { compare(beside, results, (kind, name) => knownOf(kind, name) !== undefined); failures = late = 0 }
await browser.close()
await vite.close()
process.exit(failures > 0 ? 1 : late > 0 ? 2 : 0)
