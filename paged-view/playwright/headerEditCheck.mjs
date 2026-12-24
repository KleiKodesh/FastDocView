// Headers and footers edited while the pages are shown: their text (the same height, a taller one, back), one put on or taken out, a different
// first page, different odd and even pages, in every section or one. Every page shown has the header it should, the pages are those of a
// document opened that way, and no page is laid out again where the body stays the same.
//   node playwright/headerEditCheck.mjs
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

// a step: [what, stories' texts ([word, lines] by id), each section's six story ids and flags, the stories told (null: any), pages laid out again].
// ids: [header, first header, even header, footer, first footer, even footer]
const NONE = [0, 0, 0, 0, 0, 0], ONE = { 1: ['one', 1] }
const CASES = {
  'typing in a header': { sections: [0], start: [ONE, [{ ids: [1, 0, 0, 0, 0, 0] }]], steps: [
    ['another word', { 1: ['two', 1] }, null, [1], false],
    ['ten lines', { 1: ['two', 10] }, null, [1], true],
    ['one line again', { 1: ['one', 1] }, null, [1], true],
    ['undone', { 1: ['two', 1] }, null, null, false],
  ] },
  'a header both sections show': { sections: [0, 300], start: [ONE, [{ ids: [1, 0, 0, 0, 0, 0] }, { ids: [1, 0, 0, 0, 0, 0] }]], steps: [
    ['ten lines', { 1: ['two', 10] }, null, [1], true],
    ['one line again', { 1: ['one', 1] }, null, [1], true],
  ] },
  'a header and a footer on and off': { sections: [0], start: [{}, [{ ids: NONE }]], steps: [
    ['header on', ONE, [{ ids: [1, 0, 0, 0, 0, 0] }], null, false],
    ['tall footer on', { 1: ['one', 1], 2: ['foot', 9] }, [{ ids: [1, 0, 0, 2, 0, 0] }], null, true],
    ['footer off', ONE, [{ ids: [1, 0, 0, 0, 0, 0] }], null, true],
    ['header off', {}, [{ ids: NONE }], null, false],
  ] },
  'a different first page, odd and even pages': { sections: [0], start: [ONE, [{ ids: [1, 0, 0, 0, 0, 0] }]], steps: [
    ['first page', { 1: ['one', 1], 2: ['first', 1] }, [{ ids: [1, 2, 0, 0, 0, 0], hasTitlePage: true }], null, false],
    ['odd and even', { 1: ['one', 1], 2: ['first', 1], 3: ['even', 1] }, [{ ids: [1, 2, 3, 0, 0, 0], hasTitlePage: true, hasEvenAndOddHeaders: true }], null, false],
    ['a tall even one', { 1: ['one', 1], 2: ['first', 1], 3: ['even', 10] }, null, [3], true],
    ['no odd and even', { 1: ['one', 1], 2: ['first', 1], 3: ['even', 10] }, [{ ids: [1, 2, 3, 0, 0, 0], hasTitlePage: true }], null, true],
  ] },
  'the second section only': { sections: [0, 300], start: [ONE, [{ ids: [1, 0, 0, 0, 0, 0] }, { ids: [1, 0, 0, 0, 0, 0] }]], keptBefore: 300, steps: [
    ['its own tall header', { 1: ['one', 1], 2: ['own', 10] }, [{ ids: [1, 0, 0, 0, 0, 0] }, { ids: [2, 0, 0, 0, 0, 0] }], null, true],
    ['the ids changed places', { 1: ['own', 10], 2: ['one', 1] }, [{ ids: [2, 0, 0, 0, 0, 0] }, { ids: [1, 0, 0, 0, 0, 0] }], null, false],
    ['none', { 2: ['one', 1] }, [{ ids: [2, 0, 0, 0, 0, 0] }, { ids: NONE }], null, true],
  ] },
}
for (const [name, one] of Object.entries(CASES)) for (const [where, scrolled] of [['shown at the top', 0], ['shown in the middle', 0.5], ['shown at the end', 1]]) {
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } }), told = []
  page.on('console', message => { if (message.type() === 'error') told.push(message.text().slice(0, 200)) })
  page.on('pageerror', error => told.push(String(error).slice(0, 200)))
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><link rel="icon" href="data:,"><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const checked = page.evaluate(async ([source, one, scrolled]) => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts')
    const blocks = Array.from({ length: 700 }, (_, i) => ({ html: `<p>line ${i}</p>` }))
    const sectionsOf = given => given.map(({ ids, ...more }, s) => ({ ...DEFAULT_SECTION, firstBlockIndex: one.sections[s], ...more,
      headers: { headerDefault: ids[0], headerFirst: ids[1], headerEven: ids[2], footerDefault: ids[3], footerFirst: ids[4], footerEven: ids[5] } }))
    let [texts, given] = one.start, reads = 0
    const open = () => {
      const host = document.getElementById('pages')
      host.replaceChildren()
      const own = { sections: sectionsOf(given) }
      let view = null
      view = new PagedView(host, Object.assign(own, {
        knownBlockCount: () => blocks.length, isIndexComplete: () => true, scan: async () => blocks.length, stylesheet: 'p { margin: 0; font: 16px/20px Arial; }', isRightToLeft: false,
        anchors: [], weights: Int32Array.from(blocks, () => 8),
        renderHeaderFooter: async id => { reads++; const text = texts[id]; return text ? Array.from({ length: text[1] }, () => `<p>${text[0]}</p>`).join('') : null },
        renderBlocks: async (first, count) => blocks.slice(first, first + count).map((block, i) => ({ index: first + i, ...block })),
      }), { viewport: createDemoViewport(host, () => view), pagesPerPass: 3 })
      return [view, own]
    }
    const wait = milliseconds => new Promise(resolve => setTimeout(resolve, milliseconds))
    const settled = async view => { do await wait(60); while (!(view.pageInfo().isExact && view.state().isComplete)); await wait(300) }
    const pagesOf = view => view.layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => `${run.pages.blockAt(i)}.${run.pages.offsetAt(i)} ${run.pages.geometryAt(i).key}`) : [])
    const wrongShown = () => [...document.querySelectorAll('.paged-page')].filter(element => element.style.visibility !== 'hidden' && element.dataset.number).flatMap(element => {
      const number = parseInt(element.dataset.number, 10), block = Number(element.querySelector('.paged-block').dataset.block), wrong = []
      const s = one.sections.length > 1 && block >= one.sections[1] ? 1 : 0, { ids, hasTitlePage, hasEvenAndOddHeaders } = given[s]
      const kind = hasTitlePage && block === one.sections[s] ? 1 : hasEvenAndOddHeaders && number % 2 === 0 ? 2 : 0
      const body = element.querySelector('.paged-page-body').getBoundingClientRect()
      for (const [k, part] of [[0, 'header'], [3, 'footer']]) {
        const drawn = element.querySelectorAll(`.paged-page-${part}`), text = texts[ids[kind + k]], expected = text ? text[0].repeat(text[1]) : ''
        if (drawn.length !== (text ? 1 : 0) || (text && drawn[0].textContent !== expected)) wrong.push(`page ${number} has ${drawn.length} ${part}s, "${drawn[0]?.textContent.slice(0, 20) ?? ''}", not "${expected.slice(0, 20)}"`)
        else if (text && drawn[0].dataset.story !== String(ids[kind + k])) wrong.push(`the ${part} of page ${number} is told as ${drawn[0].dataset.story}`)
      }
      const markers = element.querySelectorAll('.paged-page-number').length, isBare = !ids[kind] && !ids[kind + 3]
      if (markers !== (isBare ? 1 : 0)) wrong.push(`page ${number} has ${markers} page numbers of the view's own`)
      const header = element.querySelector('.paged-page-header'), footer = element.querySelector('.paged-page-footer')
      if (header && header.getBoundingClientRect().bottom > body.top + 1) wrong.push(`the header of page ${number} lies over its text`)
      if (footer && footer.getBoundingClientRect().top < body.bottom - 1) wrong.push(`the footer of page ${number} lies over its text`)
      return wrong
    })
    const problems = [], laid = [], host = document.getElementById('pages')
    let [view, own] = open()
    await settled(view)
    host.scrollTop = scrolled * (host.scrollHeight - host.clientHeight)
    await wait(400)
    for (const [what, newTexts, newGiven, stories, isLaidOut] of one.steps) {
      const passes = view.layout.passes, kept = [...document.querySelectorAll('.paged-page')], was = pagesOf(view)
      texts = newTexts
      reads = 0
      if (newGiven) given = newGiven
      await view.headersChanged(stories, stories ? null : async () => { own.sections = sectionsOf(given) })
      if (stories && reads !== stories.length) problems.push(`${what}: ${reads} headers read, ${stories.length} changed`)
      await settled(view)
      laid.push(view.layout.passes - passes)
      if (!isLaidOut && laid.at(-1) !== 0) problems.push(`${what}: ${laid.at(-1)} passes, though no body changed`)
      if (isLaidOut && laid.at(-1) === 0) problems.push(`${what}: nothing laid out again`)
      if (!isLaidOut && stories && kept.some(element => !element.isConnected)) problems.push(`${what}: a page shown was drawn again whole`)
      problems.push(...wrongShown().map(wrong => `${what}: ${wrong}`))
      const pages = pagesOf(view)
      if (one.keptBefore) {
        const until = was.findIndex(start => parseInt(start, 10) >= one.keptBefore)
        if (JSON.stringify(was.slice(0, until)) !== JSON.stringify(pages.slice(0, until))) problems.push(`${what}: the first section's pages changed`)
      }
      // a document opened that way, in the same place
      const at = host.scrollTop
      view.dispose()
      ;[view, own] = open()
      await settled(view)
      const expected = pagesOf(view), wrong = expected.findIndex((start, i) => pages[i] !== start)
      if (wrong >= 0 || pages.length !== expected.length) problems.push(`${what}: page ${wrong + 1} is ${pages[wrong]}, opened that way ${expected[wrong]} (${pages.length} pages, ${expected.length})`)
      host.scrollTop = at
      await wait(400)
    }
    view.dispose()
    return { laid, problems }
  }, [source, one, scrolled]).catch(error => ({ problems: [String(error).slice(0, 400)] }))
  const result = await Promise.race([checked, new Promise(resolve => setTimeout(() => resolve({ problems: [`no answer in ${LIMIT / 1000} s`] }), LIMIT))])
  const problems = [...result.problems, ...told]
  if (problems.length > 0) failures++
  console.log(`${problems.length === 0 ? 'PASS' : 'FAIL'} ${name}, ${where}: passes ${result.laid?.join(' ') ?? ''}${problems.slice(0, 6).map(problem => `\n  ${problem}`).join('')}`)
  await Promise.race([page.close(), new Promise(resolve => setTimeout(resolve, 2000))])
}
console.log(failures === 0 ? 'every check passed' : `${failures} failed`)
process.exit(failures === 0 ? 0 : 1)
