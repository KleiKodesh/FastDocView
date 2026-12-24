// An Enter, a join or a delete the host draws itself, in the Pages view: its pages are drawn before any block is read; once the file holds
// it, only the blocks the file draws otherwise (list numbers) are laid out again; and in the end the pages, and what they show, are those
// of a fresh layout of the same text. Random edits, with list items, footnotes, page breaks and keep-with-next among them.
//   node playwright/enterCheck.mjs [--rounds <n>] [--seed <n>]
// The document is made here (no file, no DevServer).
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url))
const argv = process.argv.slice(2)
const option = (name, value) => { const i = argv.indexOf(name); return i >= 0 ? Number(argv[i + 1]) : value }
const rounds = option('--rounds', 30), firstSeed = option('--seed', 1)
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : { channel })
let failures = 0
try {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  page.on('pageerror', error => { console.log('page error', error.message); failures++ })
  page.on('console', message => { if (message.type() === 'error' && !message.text().includes('Failed to load resource')) { console.log('console', message.text().slice(0, 400)); failures++ } })
  await page.goto(vite.resolvedUrls.local[0])
  await page.evaluate(async source => {
    const { PagedView } = await import(source)
    const { createDemoViewport } = await import('/demoViewport.ts')
    const host = document.getElementById('pages')
    const section = { firstBlockIndex: 0, textWidthTwips: 9000, columnLeftTwips: 1440, topMarginTwips: 1440, bottomMarginTwips: 1440, pageWidthTwips: 11906,
      pageHeightTwips: 8000, columnCount: 1, columnSpacingTwips: 720, hasColumnSeparator: false, start: 'NextPage', isRightToLeft: false, hasTitlePage: false,
      isColumnBalanceOff: false, headerDistanceTwips: 700, footerDistanceTwips: 700, pageNumberStart: -1 }
    const note = (block, number) => ({ kind: 'footnote', number, html: `<p style="margin:0;font:16px/20px Arial">${Array.from({ length: block.note }, (_, n) => `line ${n}`).join('<br>')}</p>` })
    // a list item's number has a fixed width: it changes what the block shows, never its lines
    const label = item => item === null ? '' : `<span class="item" style="display:inline-block;width:40px">${item}.</span>`
    const htmlOf = (block, item) => `<p style="margin:0 0 8px;font:16px/20px Arial;orphans:2;widows:2${block.keeps ? ';break-after:avoid' : ''}"${block.breaks ? ' data-page-break-before' : ''}>${label(item)}${'lorem ipsum '.repeat(block.words)}</p>`
    /** The text as the file draws it: list items and notes numbered through. */
    const fileDraws = blocks => {
      let items = 0, notes = 0
      return blocks.map((block, index) => ({ index, html: htmlOf(block, block.item ? ++items : null), ...(block.note ? { notes: [note(block, ++notes)] } : {}) }))
    }
    window.openText = async blocks => {
      let viewport
      const doc = { blocks: blocks.slice(), reads: 0, isInFile: true, drawn: fileDraws(blocks), own: null }
      const weigh = () => Int32Array.from(doc.blocks, block => block.words * 12)
      const stale = () => Object.assign(new Error('numbered before an edit drawn here'), { staleFetch: true })
      const documentSource = { knownBlockCount: () => doc.blocks.length, isIndexComplete: () => true, scan: async () => doc.blocks.length, stylesheet: '',
        isRightToLeft: false, sections: [section], anchors: [], weights: weigh(),
        renderBlocks: async (first, count) => {
          // the blocks drawn here are at hand; any other is a read of the file, refused until the file holds the edit
          const own = doc.own
          if (own && first >= own.first && first + count - 1 <= own.last) return doc.drawn.slice(first, first + count)
          doc.reads++
          const isRefused = !doc.isInFile
          const answer = fileDraws(doc.blocks).slice(first, first + count)
          await new Promise(resolve => setTimeout(resolve, 5))
          if (isRefused || !doc.isInFile) throw stale()
          return answer
        } }
      const view = new PagedView(host, documentSource, { viewport: viewport = createDemoViewport(host, () => view) })
      await view.ready
      return Object.assign(doc, { view, dispose: () => { view.dispose(); viewport.dispose() },
        /** Blocks [first, oldLast] become `added`, drawn by the host: told at once, in the file after `takes` ms. The reads its pages waited for. */
        async edit(first, oldLast, added, takes) {
          const reads = doc.reads
          doc.isInFile = false
          const item = /class="item"[^>]*>(\d+)/.exec(doc.drawn[first].html)?.[1] ?? null
          doc.blocks.splice(first, oldLast - first + 1, ...added)
          // the first keeps its number, a new list item has none until the file draws it
          doc.drawn.splice(first, oldLast - first + 1, ...added.map((block, i) => ({ index: first + i, html: htmlOf(block, i === 0 && block.item ? item : null), ...(block.note ? { notes: [note(block, 1)] } : {}) })))
          doc.drawn.forEach((block, index) => { block.index = index })
          doc.own = { first, last: first + added.length - 1 }
          documentSource.weights = weigh()
          const shown = view.blocksChanged(first, oldLast, first + added.length - 1)
          view.lastRealEditAt = -Infinity
          const inFile = new Promise(resolve => setTimeout(resolve, takes)).then(() => {
            doc.isInFile = true
            doc.own = null
            doc.drawn = fileDraws(doc.blocks)
            return view.blocksReadAgain(Math.max(0, first - 1))
          })
          await shown
          const waitedFor = doc.reads - reads
          await inFile
          return waitedFor
        } })
    }
    window.settled = async view => {
      for (let quiet = 0, k = 0; quiet < 3; k++) {
        if (k > 4000) throw new Error('not settled: ' + JSON.stringify(view.state()))
        await new Promise(resolve => setTimeout(resolve, 10))
        quiet = view.pageInfo().isExact && view.editsPending === 0 ? quiet + 1 : 0
      }
      return view.layout.regions.flatMap(region => Array.from({ length: region.run.pages.length }, (_, i) => `${region.run.pages.blockAt(i)}:${region.run.pages.offsetAt(i)}`))
    }
    const shownBlocks = () => [...document.querySelectorAll('#pages .paged-block[data-block]')]
    /** Shown list numbers that differ from the file's, by block; and how many blocks were looked at (none would prove nothing). */
    window.wrongShown = doc => {
      const file = fileDraws(doc.blocks), wrong = new Set(), elements = shownBlocks()
      for (const element of elements) {
        const at = Number(element.dataset.block), item = element.querySelector('.item')?.textContent ?? ''
        const wanted = /class="item"[^>]*>(\d+\.)/.exec(file[at]?.html ?? '')?.[1] ?? ''
        if (item !== wanted) wrong.add(`${at}: "${item}" for "${wanted}"`)
      }
      if (elements.length === 0) wrong.add('no block shown')
      return [...wrong]
    }
    window.compare = async doc => {
      const now = await settled(doc.view), wrong = wrongShown(doc), blocks = doc.blocks
      doc.dispose()
      const fresh = await openText(blocks), wanted = await settled(fresh.view)
      fresh.dispose()
      const at = now.findIndex((start, i) => start !== wanted[i])
      return at < 0 && now.length === wanted.length && wrong.length === 0 ? null
        : { pages: [now.length, wanted.length], page: at + 1, now: now.slice(Math.max(0, at - 1), at + 3), fresh: wanted.slice(Math.max(0, at - 1), at + 3), wrong: wrong.slice(0, 5) }
    }
    window.shownNumbers = () => shownBlocks().map(element => Number(element.dataset.block))
    window.random = seed => { let a = seed * 2654435761 >>> 0; return () => { a = (a + 0x6D2B79F5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296 } }
    window.someBlock = next => ({ words: 1 + Math.floor(next() * next() * 60), item: next() < 0.4, note: next() < 0.06 ? 1 + Math.floor(next() * 3) : 0, breaks: next() < 0.02, keeps: next() < 0.06 })
  }, '/@fs' + path.join(here, '../src/index.ts'))

  const tell = (name, detail) => { console.log(`${detail === null ? 'PASS' : 'FAIL'}  ${name}${detail === null ? '' : ' ' + JSON.stringify(detail)}`); if (detail !== null) failures++ }

  tell('an Enter on the shown page: drawn before any read, its list numbers right once the file holds it', await page.evaluate(async () => {
    const doc = await openText(Array.from({ length: 1500 }, () => ({ words: 12, item: true })))
    await settled(doc.view)
    const told = []
    for (const nth of [1, 5]) {
      const at = shownNumbers()[nth]
      const waitedFor = await doc.edit(at, at, [{ words: 5, item: true }, { words: 7, item: true }], 60)
      const wrong = wrongShown(doc)
      if (waitedFor !== 0 || wrong.length > 0) told.push({ at, waitedFor, wrong: wrong.slice(0, 3) })
    }
    const end = await compare(doc)
    return told.length === 0 && end === null ? null : { told, end }
  }))

  let steps = 0, waited = 0
  const wrong = []
  for (let round = 0; round < rounds; round++) {
    const result = await page.evaluate(async seed => {
      const next = random(seed), doc = await openText(Array.from({ length: 60 + Math.floor(next() * 500) }, () => someBlock(next)))
      const log = []
      let waited = 0
      if (next() < 0.8) await settled(doc.view)
      for (let step = 0; step < 6; step++) {
        const shown = shownNumbers()
        const at = next() < 0.75 && shown.length > 0 ? Math.min(doc.blocks.length - 1, shown[Math.floor(next() * shown.length)]) : Math.floor(next() * doc.blocks.length)
        const block = doc.blocks[at], kind = next(), takes = Math.floor(next() * 80)
        if (kind < 0.5) {
          const cut = Math.floor(next() * (block.words + 1))
          log.push(`enter ${at}`)
          waited += await doc.edit(at, at, [{ ...block, words: cut, note: 0 }, { ...block, words: block.words - cut, breaks: false }], takes)
        } else {
          const last = Math.min(doc.blocks.length - 1, at + (kind < 0.8 ? 1 : 1 + Math.floor(next() * 12)))
          if (last === at) continue
          log.push(`join ${at}-${last}`)
          waited += await doc.edit(at, last, [{ ...block, words: block.words + doc.blocks[last].words }], takes)
        }
        if (next() < 0.4) await settled(doc.view)
      }
      const difference = await compare(doc)
      return { steps: log.length, waited, difference: difference && { ...difference, log } }
    }, firstSeed + round)
    steps += result.steps
    waited += result.waited
    if (result.difference) wrong.push({ seed: firstSeed + round, ...result.difference })
  }
  tell(`random Enters, joins and deletes: ${steps} in ${rounds} rounds from seed ${firstSeed}, ${waited} reads under way while their pages were drawn`, wrong.length === 0 ? null : { count: wrong.length, first: wrong.slice(0, 3) })
} finally {
  await browser.close()
  await vite.close()
}
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exit(failures === 0 ? 0 : 1)
