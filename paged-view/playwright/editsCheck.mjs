// Edits made between the idle layout's passes: once the layout has settled, its pages must be the ones a fresh layout of the same text gives.
//   node playwright/editsCheck.mjs [--rounds <n>] [--seed <n>]
// The document is made here (no file, no DevServer). First the case that failed: every block of 3,000 changed in place (a Replace All), a
// paragraph inserted before the place the first idle pass ended at, before the next pass. Then random ones: blocks changed, inserted,
// deleted, each also taken back (undo) and made again (redo), at random moments between passes, the reader at random places.
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const here = path.dirname(fileURLToPath(import.meta.url))
const argv = process.argv.slice(2)
const option = (name, value) => { const i = argv.indexOf(name); return i >= 0 ? Number(argv[i + 1]) : value }
const rounds = option('--rounds', 40), firstSeed = option('--seed', 1)
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const vite = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : { channel })
let failures = 0
try {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  page.on('pageerror', error => { console.log('page error', error.message); failures++ })
  page.on('console', message => { if (message.type() === 'error') console.log('console', message.text().slice(0, 300)) })
  await page.goto(vite.resolvedUrls.local[0])
  await page.evaluate(async source => {
    const { PagedView } = await import(source)
    const { createDemoViewport } = await import('/demoViewport.ts')
    const host = document.getElementById('pages')
    const section = { firstBlockIndex: 0, textWidthTwips: 9000, columnLeftTwips: 1440, topMarginTwips: 1440, bottomMarginTwips: 1440, pageWidthTwips: 11906,
      pageHeightTwips: 8000, columnCount: 1, columnSpacingTwips: 720, hasColumnSeparator: false, start: 'NextPage', isRightToLeft: false, hasTitlePage: false,
      isColumnBalanceOff: false, headerDistanceTwips: 700, footerDistanceTwips: 700, pageNumberStart: -1 }
    const html = block => `<p style="margin:0 0 8px;font:16px/20px Arial;orphans:2;widows:2"${block.breaks ? ' data-page-break-before' : ''}>${'lorem ipsum '.repeat(block.words)}</p>`
    window.openText = async blocks => {
      let viewport
      const text = { blocks: blocks.slice() }
      const weigh = () => Int32Array.from(text.blocks, block => block.words * 12)
      const documentSource = { knownBlockCount: () => text.blocks.length, isIndexComplete: () => true, scan: async () => text.blocks.length, stylesheet: '',
        isRightToLeft: false, sections: [section], anchors: [], weights: weigh(),
        renderBlocks: async (first, count) => { await new Promise(resolve => setTimeout(resolve)); return text.blocks.slice(first, first + count).map((block, i) => ({ index: first + i, html: html(block) })) } }
      const view = new PagedView(host, documentSource, { viewport: viewport = createDemoViewport(host, () => view) })
      await view.ready
      return { view, text, dispose: () => { view.dispose(); viewport.dispose() },
        // blocks [first, first + removed) replaced by `added`; the edit that takes it back is returned
        edit(first, removed, added, inPlace = false) {
          const old = text.blocks.splice(first, removed, ...added)
          documentSource.weights = weigh()
          void (inPlace ? view.blocksChangedInPlace([first, first + removed - 1]) : view.blocksChanged(first, first + removed - 1, first + added.length - 1))
          view.lastRealEditAt = -Infinity                    // no quiet time in the check
          return () => this.edit(first, added.length, old, inPlace)
        } }
    }
    window.settled = async view => {
      for (let quiet = 0, k = 0; quiet < 3; k++) {
        if (k > 4000) throw new Error('not settled: ' + JSON.stringify(view.state()))
        await new Promise(resolve => setTimeout(resolve, 10))
        quiet = view.pageInfo().isExact && view.editsPending === 0 ? quiet + 1 : 0
      }
      return view.layout.regions.flatMap(region => Array.from({ length: region.run.pages.length }, (_, i) => `${region.run.pages.blockAt(i)}:${region.run.pages.offsetAt(i)}`))
    }
    // the settled pages against a fresh layout of the same text: null when equal
    window.compare = async doc => {
      const now = await settled(doc.view), blocks = doc.text.blocks
      doc.dispose()
      const fresh = await openText(blocks), wanted = await settled(fresh.view)
      fresh.dispose()
      const at = now.findIndex((start, i) => start !== wanted[i])
      return at < 0 && now.length === wanted.length ? null : { pages: [now.length, wanted.length], page: at + 1, now: now.slice(Math.max(0, at - 1), at + 3), fresh: wanted.slice(Math.max(0, at - 1), at + 3) }
    }
    // `then` runs after the change of the first idle pass from now that `isWanted` takes is applied, before the next pass
    window.afterStalePass = (view, isWanted, then) => {
      const layout = view.layout, plan = Object.getPrototypeOf(layout).planStalePass
      layout.planStalePass = async (...given) => {
        const pass = await plan.apply(layout, given)
        if (!pass) return pass
        return { ...pass, change: () => {
          const changed = pass.change()
          if (isWanted(pass)) { delete layout.planStalePass; queueMicrotask(() => then(pass)) }
          return changed
        } }
      }
    }
  }, `/@fs/${path.join(here, '../src/index.ts').replaceAll('\\', '/')}`)

  const report = (name, wrong) => { if (wrong) failures++; console.log(`${wrong ? 'FAIL' : 'PASS'}  ${name}${wrong ? ' ' + JSON.stringify(wrong) : ''}`) }

  for (const before of [83, 10, 3, 400]) for (const kind of ['insert', 'delete', 'insert and undo']) report(`${kind} ${before} blocks before the end of the first idle pass`, await page.evaluate(async ([before, kind]) => {
    const blocks = Array.from({ length: 3000 }, (_, i) => ({ words: 12 + i * 7 % 23, breaks: i > 0 && i % 100 === 0 }))
    const doc = await openText(blocks)
    await settled(doc.view)
    await doc.view.goToPage(100)
    let isEdited = false
    // a pass that ended well past a page break after the shown pages: the edit's own layout and the shown pages' stop at the break
    const shownEnd = () => doc.view.shownSpan()?.end ?? 0
    afterStalePass(doc.view, pass => pass.next % 100 > 12 && pass.next % 100 < 70 && pass.next - pass.next % 100 > shownEnd() + 100, pass => {
      const at = Math.max(0, pass.next - before)
      isEdited = pass.next > 0
      if (kind === 'delete') { doc.edit(at, 2, [{ words: 5 }]); return }
      const undo = doc.edit(at, 1, [doc.text.blocks[at], { words: 40 }])
      if (kind === 'insert and undo') afterStalePass(doc.view, () => true, undo)
    })
    doc.edit(0, 3000, blocks.map(block => ({ ...block, words: block.words + 3 })), true)
    const wrong = await compare(doc)
    return isEdited ? wrong : { wrong, reason: 'no idle pass ran' }
  }, [before, kind]))

  let wrongRounds = 0, passesSeen = 0
  for (let seed = firstSeed; seed < firstSeed + rounds; seed++) {
    const { wrong, log, passes } = await page.evaluate(async seed => {
      let state = seed * 2654435761 >>> 0
      const random = n => { state = (Math.imul(state ^ state >>> 15, 0x2c1b3c6d) + 0x9e3779b9) >>> 0; return Math.floor(state / 2 ** 32 * n) }
      const block = () => ({ words: random(9) === 0 ? 0 : random(60) + (random(20) === 0 ? 700 : 0), breaks: random(60) === 0 })
      const doc = await openText(Array.from({ length: 900 + random(900) }, block))
      if (random(3) > 0) await settled(doc.view)
      const log = [], undo = []
      let passes = 0
      for (let step = 0; step < 8; step++) {
        const count = doc.text.blocks.length, first = random(count)
        const kind = random(6)
        log.push(`${kind}@${first}`)
        if (kind === 0) undo.push(doc.edit(0, count, doc.text.blocks.map(b => ({ ...b, words: Math.max(0, b.words + random(3) - 1) })), true))
        else if (kind === 1) { const n = Math.min(count - first, 1 + random(500)); undo.push(doc.edit(first, n, doc.text.blocks.slice(first, first + n).map(b => ({ ...b, words: b.words + 2 })), true)) }
        else if (kind === 2) undo.push(doc.edit(first, 1, [doc.text.blocks[first], ...Array.from({ length: 1 + random(4) }, block)]))
        else if (kind === 3) { const n = Math.min(count - first, 2 + random(30)); undo.push(doc.edit(first, n, [block()])) }
        else if (kind === 4) undo.push(doc.edit(first, 1, [block()]))
        else if (undo.length > 0) { const back = undo.pop()(); if (random(2) === 0) back(); else undo.push(back) }      // undone, and here and there made again
        if (random(3) === 0) void doc.view.goToPage(1 + random(200))
        // on to a random moment: at once, some time, or right after an idle pass (none within a second: on)
        const wait = random(3)
        if (wait === 1) await new Promise(resolve => setTimeout(resolve, random(60)))
        else if (wait === 2) await Promise.race([new Promise(resolve => { let n = 1 + random(3); afterStalePass(doc.view, () => --n === 0, () => { passes++; resolve() }) }), new Promise(resolve => setTimeout(resolve, 1000))])
      }
      return { wrong: await compare(doc), log: log.join(' '), passes }
    }, seed)
    passesSeen += passes
    if (wrong) { wrongRounds++; console.log(`seed ${seed}: ${log}\n  ${JSON.stringify(wrong)}`) }
  }
  report(`random edits, ${rounds} rounds from seed ${firstSeed} (${passesSeen} edits right after an idle pass)`, wrongRounds > 0 ? { rounds: wrongRounds } : null)
} finally { await browser.close(); await vite.close() }
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exit(failures === 0 ? 0 : 1)
