// 1. A footnote higher than the room for notes, all of it one picture or one row: it goes on in pieces, on pages with an end.
// 2. An edit in place under a footnote that goes on: the page the note goes on on begins with a long paragraph, which is made one line. The pass over that
// page took the same blocks again without end (PagedLayout.layOutPass, isFirstTry), and the page never answered again.
//   node playwright/noteEditCheck.mjs
import { chromium } from 'playwright'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import { createServer } from 'vite'

const LIMIT = 60_000
const folder = path.join(path.dirname(fileURLToPath(import.meta.url)), '..')
const vite = await createServer({ configFile: path.join(folder, 'demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const base = vite.resolvedUrls.local[0], source = `/@fs/${path.join(folder, 'src/index.ts').replaceAll('\\', '/').replace(/^\//, '')}`
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
let failures = 0
/** The pages of `html` under a paragraph with a note, and how much of the note each shows. */
const TALL = { 'a picture 900 px high': '<p><img style="width:20px;height:900px"></p>', 'a picture 2,000 px high': '<p><img style="width:20px;height:2000px"></p>',
  'a row 900 px high': '<table><tr style="height:900px"><td>text</td></tr></table>', 'a line 900 px high': '<p style="line-height:900px">text</p>',
  'text over a picture 900 px high': '<p>one</p><p>two</p><p>three</p><p><img style="width:20px;height:900px"></p>' }
for (const [name, noteHtml] of Object.entries(TALL)) for (const linesBefore of [0, 30, 42, -1]) {
  // (-1: a layout that leaves the note out of every page that goes on with it: found, told, and every piece shown all the same)
  const isBroken = linesBefore < 0, told = []
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  page.on('console', message => { if (message.type() === 'error' && message.text().startsWith('Paged')) told.push(message.text()) })
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const result = await page.evaluate(async ([source, noteHtml, linesBefore, isBroken]) => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
    const reference = '<sup class="note-reference" data-note-kind="footnote">1</sup>'
    const blocks = [...Array.from({ length: linesBefore }, (_, i) => ({ html: `<p>before ${i}</p>` })), { html: `<p>one${reference}</p>`, notes: [{ kind: 'footnote', number: 1, html: noteHtml }] }, ...Array.from({ length: 60 }, (_, i) => ({ html: `<p>after ${i}</p>` }))]
    const weights = Int32Array.from(blocks, () => 8), host = document.getElementById('pages')
    let view = null
    view = new PagedView(host, {
      knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: 'p { margin: 0; font: 16px/20px Arial; } td { padding: 0; }', isRightToLeft: false,
      sections: [DEFAULT_SECTION], anchors: [], weights, renderBlocks: async (first, count) => blocks.slice(first, first + count).map((block, i) => ({ index: first + i, ...block })),
    }, { viewport: createDemoViewport(host, () => view) })
    if (isBroken) {
      const layout = view.layout, fixpoint = layout.footnoteFixpoint
      layout.footnoteFixpoint = function (...all) {
        const found = fixpoint.apply(this, all), from = found?.page?.start.carry
        return from && found.carry.length ? { page: { ...found.page, notes: [] }, next: found.next && { ...found.next, carry: from }, carry: from } : found
      }
    }
    const pages = () => view.layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => run.pages.notesAt(i)) : [])
    for (const began = performance.now(); !view.state().isComplete && !view.state().lastError && pages().length < 40 && performance.now() - began < 20_000;) await new Promise(resolve => setTimeout(resolve, 10))
    const { isComplete, lastError } = view.state(), pieces = pages().flat().map(({ from, to }) => [from, to ?? null])
    return { error: lastError && String(lastError), isComplete, count: pages().length, pieces }
  }, [source, noteHtml, Math.max(0, linesBefore), isBroken]).catch(error => ({ error: String(error).slice(0, 300), pieces: [] }))
  // the pieces follow each other from the note's top to its end
  const isWhole = result.pieces.length > 0 && result.pieces.every(([from], i) => from === (i === 0 ? 0 : result.pieces[i - 1][1])) && result.pieces.at(-1)[1] === null
  const isRight = !result.error && result.isComplete && isWhole && result.count <= 6 && told.length <= (isBroken ? 6 : 0)
  if (!isRight) failures++
  console.log(`${isRight ? 'PASS' : 'FAIL'} a note holding ${name}, ${isBroken ? `left out of ${told.length} pages by the layout` : `${linesBefore} lines before its reference`}: ${result.error ?? `${result.isComplete ? '' : 'no end, '}${result.count} pages, its pieces ${result.pieces.map(([from, to]) => `${Math.round(from)}-${to === null ? 'end' : Math.round(to)}`).join(' ')}`}`)
  await page.close()
}
for (const [noteLines, paragraphLines] of [[60, 300], [90, 400]]) {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const edited = page.evaluate(async ([source, noteLines, paragraphLines]) => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
    const lines = count => `<p>${Array.from({ length: count }, (_, i) => `line ${i}`).join('<br>')}</p>`
    const blocks = [{ html: lines(38) }, { html: '<p>one<sup class="note-reference" data-note-kind="footnote">1</sup></p>', notes: [{ kind: 'footnote', number: 1, html: lines(noteLines) }] },
      { html: lines(paragraphLines) }, ...Array.from({ length: 300 }, (_, i) => ({ html: `<p>after ${i}</p>` }))]
    // (the same array until a block changes: another one is another document to the view)
    const weigh = () => Int32Array.from(blocks, ({ html }) => html.replace(/<[^>]*>/g, '').length)
    let weights = weigh()
    const host = document.getElementById('pages')
    let view = null
    view = new PagedView(host, {
      knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: 'p { margin: 0; font: 16px/20px Arial; }', isRightToLeft: false,
      sections: [DEFAULT_SECTION], anchors: [], get weights() { return weights },
      renderBlocks: async (first, count) => blocks.slice(first, first + count).map((block, i) => ({ index: first + i, ...block })),
    }, { viewport: createDemoViewport(host, () => view) })
    const settled = async () => { while (!view.state().isComplete) await new Promise(resolve => setTimeout(resolve, 10)) }
    await settled()
    const before = view.state().measuredPages
    blocks[2] = { html: '<p>short</p>' }
    weights = weigh()
    await view.blocksChanged(2, 2, 2)
    await settled()
    return { before, after: view.state().measuredPages, error: view.state().lastError }
  }, [source, noteLines, paragraphLines]).catch(error => ({ error: String(error).slice(0, 300) }))
  const result = await Promise.race([edited, new Promise(resolve => setTimeout(() => resolve({ error: `no answer in ${LIMIT / 1000} s` }), LIMIT))])
  const isRight = !result.error && result.after < result.before
  if (!isRight) failures++
  console.log(`${isRight ? 'PASS' : 'FAIL'} a note of ${noteLines} lines, the paragraph under it from ${paragraphLines} lines to one: ${result.error ?? `${result.before} pages, then ${result.after}`}`)
}
console.log(failures === 0 ? 'every check passed' : `${failures} failed`)
process.exit(failures === 0 ? 0 : 1)                      // (a page that never answers cannot be closed)
