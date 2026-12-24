// Odd and even pages with headers (or footers) of different heights while the document is edited: a page break put in, taken out, put in far above
// the pages shown. Every page has the header of its own number and the body that header leaves, the pages are those of a document opened that way,
// and pages whose number kept its side are not laid out again.
//   node playwright/headerHeightsCheck.mjs
import { chromium } from 'playwright'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import { createServer } from 'vite'

const LIMIT = 90_000
const folder = path.join(path.dirname(fileURLToPath(import.meta.url)), '..')
const vite = await createServer({ configFile: path.join(folder, 'demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const base = vite.resolvedUrls.local[0], source = `/@fs/${path.join(folder, 'src/index.ts').replaceAll('\\', '/').replace(/^\//, '')}`
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
let failures = 0

// story: [odd header, even header, odd footer, even footer], in lines; sections: [first block, stories, more of the section]
const TALL_EVEN = [1, 10, 0, 0]
const CASES = {
  'an even header of ten lines': { lines: 1200, sections: [[0, TALL_EVEN]] },
  'an odd header of ten lines': { lines: 1200, sections: [[0, [10, 1, 0, 0]]] },
  'an even footer of eight lines': { lines: 1200, sections: [[0, [1, 1, 1, 8]]] },
  'the same heights': { lines: 1200, sections: [[0, [1, 1, 0, 0]]] },
  'in the second section only': { lines: 1200, sections: [[0, [1, 1, 0, 0]], [300, TALL_EVEN]] },
  // (the pages of the second section are met again before the third one's change sides: only the walk over the numbers finds those)
  'in the third section only': { lines: 1200, sections: [[0, [1, 1, 0, 0]], [300, [1, 1, 0, 0]], [600, TALL_EVEN]] },
  'a first page of its own': { lines: 1200, sections: [[0, TALL_EVEN, { hasTitlePage: true }]] },
  'numbered from 1 again in the second section': { lines: 1200, sections: [[0, TALL_EVEN], [300, TALL_EVEN, { pageNumberStart: 1 }]], keptFrom: 300 },
}
for (const [name, one] of Object.entries(CASES)) for (const [where, scrolled] of [['shown at the top', 0], ['shown in the middle', 0.5]]) {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } }), told = []
  page.on('console', message => { if (message.type() === 'error') told.push(message.text().slice(0, 200)) })
  page.on('response', response => { if (response.status() >= 400) told.push(`${response.status()} ${response.url()}`) })
  page.on('pageerror', error => told.push(String(error).slice(0, 200)))
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><link rel="icon" href="data:,"><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const checked = page.evaluate(async ([source, one, scrolled]) => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
    const plain = i => ({ html: `<p>line ${i}</p>` }), broken = i => ({ html: `<p data-page-break-before>line ${i}</p>` })
    const stories = new Map()
    const sections = one.sections.map(([firstBlockIndex, heights, more], s) => {
      const ids = heights.map((lines, k) => { if (!lines) return 0; const id = 10 * s + k + 1; stories.set(id, Array.from({ length: lines }, () => `<p>${k % 2 ? 'even' : 'odd'}</p>`).join('')); return id })
      if (more?.hasTitlePage) stories.set(10 * s + 9, '<p>first</p>')
      return { ...DEFAULT_SECTION, firstBlockIndex, hasEvenAndOddHeaders: true, ...more,
        headers: { headerDefault: ids[0], headerEven: ids[1], footerDefault: ids[2], footerEven: ids[3], headerFirst: more?.hasTitlePage ? 10 * s + 9 : 0, footerFirst: 0 } }
    })
    const open = (blocks, pagesPerPass) => {
      const host = document.getElementById('pages')
      host.replaceChildren()
      const weights = Int32Array.from(blocks, () => 8)
      let view = null
      return view = new PagedView(host, {
        knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: 'p { margin: 0; font: 16px/20px Arial; }', isRightToLeft: false,
        sections, anchors: [], weights, renderHeaderFooter: async id => stories.get(id) ?? null,
        renderBlocks: async (first, count) => blocks.slice(first, first + count).map((block, i) => ({ index: first + i, ...block })),
      }, { viewport: createDemoViewport(host, () => view), pagesPerPass })
    }
    const wait = milliseconds => new Promise(resolve => setTimeout(resolve, milliseconds))
    const settled = async view => { do await wait(60); while (!(view.pageInfo().isExact && view.state().isComplete)); await wait(300) }
    const pagesOf = view => view.layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => `${run.pages.blockAt(i)}.${run.pages.offsetAt(i)} ${run.pages.geometryAt(i).key}`) : [])
    // the pages in the DOM: the header (or footer) of the page's number, and no text of the body under it
    const wrongShown = () => [...document.querySelectorAll('.paged-page')].filter(element => element.style.visibility !== 'hidden' && element.dataset.number).flatMap(element => {
      const number = parseInt(element.dataset.number, 10), section = sections.length > 1 && element.querySelector('.paged-block') && Number(element.querySelector('.paged-block').dataset.block) >= sections[1].firstBlockIndex ? 1 : 0
      const header = element.querySelector('.paged-page-header'), footer = element.querySelector('.paged-page-footer'), body = element.querySelector('.paged-page-body').getBoundingClientRect()
      const isFirst = sections[section].hasTitlePage && header?.textContent === 'first'
      const wrong = []
      if (!header && !footer) wrong.push(`page ${number} has no header`)
      if (!isFirst && header && !header.textContent.startsWith(number % 2 ? 'odd' : 'even')) wrong.push(`page ${number} has the header "${header.textContent.slice(0, 8)}"`)
      if (header && header.getBoundingClientRect().bottom > body.top + 1) wrong.push(`the header of page ${number} lies over its text`)
      if (footer && footer.getBoundingClientRect().top < body.bottom - 1) wrong.push(`the footer of page ${number} lies over its text`)
      return wrong
    })
    const problems = [], blocks = Array.from({ length: one.lines }, (_, i) => plain(i))
    const compare = (what, view, expected) => {
      const pages = pagesOf(view), at = expected.findIndex((start, i) => pages[i] !== start)
      if (at >= 0 || pages.length !== expected.length) problems.push(`${what}: page ${at + 1} is ${pages[at]}, opened that way ${expected[at]} (${pages.length} pages, ${expected.length})`)
      problems.push(...wrongShown().map(wrong => `${what}: ${wrong}`))
    }
    const opened = async (blocks, pagesPerPass) => { const view = open(blocks, pagesPerPass); await settled(view); const pages = pagesOf(view); view.dispose(); return pages }
    const before = await opened(blocks), with5 = blocks.with(5, broken(5)), after = await opened(with5)
    for (const pagesPerPass of [1, 3]) if (JSON.stringify(await opened(with5, pagesPerPass)) !== JSON.stringify(after)) problems.push(`${pagesPerPass} pages a pass: other pages`)
    const view = open(blocks)
    await settled(view)
    const host = document.getElementById('pages')
    host.scrollTop = scrolled * (host.scrollHeight - host.clientHeight)
    await wait(400)
    compare('opened', view, before)
    const laid = []
    for (const [what, block, expected] of [['break put in', broken(5), after], ['break taken out', plain(5), before], ['break put in again', broken(5), after]]) {
      const passes = view.layout.passes
      blocks[5] = block
      await view.blocksChanged(5, 5, 5)
      await settled(view)
      laid.push(view.layout.passes - passes)
      compare(what, view, expected)
    }
    // (the section numbered from 1 again: its pages keep their sides, none is laid out again)
    const keptPages = one.keptFrom ? before.filter(start => parseInt(start, 10) >= one.keptFrom).length : 0
    if (keptPages > 0 && Math.max(...laid) > before.length - keptPages + 12) problems.push(`${Math.max(...laid)} passes for ${before.length - keptPages} pages that changed sides`)
    return { pages: [before.length, after.length], laid, problems }
  }, [source, one, scrolled]).catch(error => ({ problems: [String(error).slice(0, 400)] }))
  const result = await Promise.race([checked, new Promise(resolve => setTimeout(() => resolve({ problems: [`no answer in ${LIMIT / 1000} s`] }), LIMIT))])
  const problems = [...result.problems, ...told]
  if (problems.length > 0) failures++
  console.log(`${problems.length === 0 ? 'PASS' : 'FAIL'} ${name}, ${where}: ${result.pages?.join(' pages, then ') ?? ''}, passes ${result.laid?.join(' ') ?? ''}${problems.slice(0, 6).map(problem => `\n  ${problem}`).join('')}`)
  await Promise.race([page.close(), new Promise(resolve => setTimeout(resolve, 2000))])
}
console.log(failures === 0 ? 'every check passed' : `${failures} failed`)
process.exit(failures === 0 ? 0 : 1)
