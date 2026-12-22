// Random documents and random edits in the Pages view (demo/randomPages.ts): every word whole on exactly one page, the one the layout put it
// on, whatever the size of a pass; after edits, undo, paper changes and jumps the pages of a fresh layout.
//   node playwright/randomPagesCheck.mjs <kind,... | all | sequences> <count of each> [<first seed> | new] [<pages at once>]
// The first seed is printed; with it the same documents come again. A document that fails is made smaller block by block and printed, and with
// RANDOM_PAGES_FOLDER written there whole; one of those files in place of the kinds checks that document again.
import { chromium } from 'playwright'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import { createServer } from 'vite'

const KINDS = ['tables', 'merged', 'headers', 'nested', 'breaks', 'breaks-mark-line', 'columns', 'doc', 'rtf', 'odt', 'notes']
const [kindsText = 'all', countText = '100', seedText = '1', workersText = '4'] = process.argv.slice(2)
const isFile = kindsText.endsWith('.json'), folder = process.env.RANDOM_PAGES_FOLDER
const kinds = isFile ? [] : kindsText === 'all' ? KINDS : kindsText.split(','), count = Number(countText), first = seedText === 'new' ? Math.floor(Math.random() * 2 ** 30) : Number(seedText)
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
const LIMIT = 240_000
/** Runs one check in `slot`'s page, a new page after one that failed. */
async function run(slot, name, ...values) {
  slot.page ??= await open()
  let timer
  try {
    const result = await Promise.race([slot.page.evaluate(([name, values]) => window.__randomPages[name](...values), [name, values]),
      new Promise((_, reject) => { timer = setTimeout(() => reject(new Error(`no answer in ${LIMIT / 1000} s`)), LIMIT) })])
    if (result.problems.length === 0) return result
    await slot.page.close(); slot.page = null
    return result
  } catch (error) {
    await slot.page?.close().catch(() => {}); slot.page = null
    return { problems: [String(error).slice(0, 300)], pages: 0 }
  } finally { clearTimeout(timer) }
}
/** The document without every block (then every row) it fails without. */
async function smaller(slot, kind, seed, document, until) {
  const fails = async blocks => Date.now() < until && blocks.length > 0 && (await run(slot, 'checkDocument', kind, seed, { ...document, blocks })).problems.length > 0
  let blocks = document.blocks
  if (document.sections.length > 1) return blocks
  for (let size = blocks.length >> 1; size >= 1; size >>= 1) for (let i = blocks.length - size; i >= 0; i -= size) {
    const less = blocks.filter((_, k) => k < i || k >= i + size)
    if (await fails(less)) blocks = less
  }
  for (let b = 0; b < blocks.length; b++) if (!/rowspan|<td>[^]*<table/.test(blocks[b].html)) for (let rows = blocks[b].html.match(/<tr[^]*?<\/tr>/g) ?? [], i = rows.length - 1; i >= 0 && rows.length > 1; i--) {
    const less = rows.filter((_, k) => k !== i), changed = blocks.map((block, k) => k === b ? { ...block, html: `<table>${less.join('')}</table>` } : block)
    if (await fails(changed)) { blocks = changed; rows = less }
  }
  return blocks
}
let failures = 0
if (isFile) {
  const { problems, starts } = await run({ page: null }, 'checkDocument', 'tables', 1, JSON.parse(fs.readFileSync(kindsText, 'utf8')))
  console.log(`${problems.length === 0 ? 'PASS' : 'FAIL'} ${kindsText}: ${problems.join('\n  ')}\n  ${starts?.join(' ')}`)
  failures = problems.length
}
for (const kind of kinds) {
  const isSequence = kind === 'sequences', began = Date.now()
  let next = 0, wrong = 0, pages = 0
  await Promise.all(Array.from({ length: Number(workersText) }, async () => {
    const slot = { page: null }
    while (next < count) {
      const seed = first + next++, result = await run(slot, ...isSequence ? ['checkSequence', seed * 7919 + 13] : ['checkDocument', kind, seed * 7919 + 13])
      pages += result.pages
      if (result.problems.length === 0) continue
      const shown = ++wrong <= 12, blocks = shown && wrong <= 5 && result.document ? await smaller(slot, kind, seed * 7919 + 13, result.document, Date.now() + 60_000) : null
      if (blocks && folder) fs.writeFileSync(path.join(folder, `${kind}-${seed}.json`), JSON.stringify({ ...result.document, blocks }, null, 1))
      if (shown) console.log(`  ${kind} seed ${seed}: ${result.problems.join('\n      ')}${result.steps ? `\n    ${result.steps.join(' | ')}` : ''}`
        + (blocks ? `\n    mode ${result.document.sections[0].wordCompatibilityMode}, smaller: ${blocks.map(block => block.html).join('').replace(/(w\d+)( w\d+){6,}/g, match => `[${match.split(' ').length} words]`).slice(0, 1800)}` : ''))
    }
    await slot.page?.close()
  }))
  if (wrong > 0) failures++
  console.log(`${wrong === 0 ? 'PASS' : 'FAIL'} ${kind}, seeds ${first} to ${first + count - 1}: ${wrong} of ${count} wrong (${pages} pages, ${Math.round((Date.now() - began) / 1000)} s)`)
}
await browser.close()
await vite.close()
process.exit(failures === 0 ? 0 : 1)
