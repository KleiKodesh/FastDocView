// Headers and footers edited while the pages are shown: their text (the same height, a taller one, back), one put on or taken out, a different
// first page, different odd and even pages, in every section or one. Every page shown has the header it should, the pages are those of a
// document opened that way, and no page is laid out again where the body stays the same.
//   node playwright/headerEditCheck.mjs
import { chromium } from 'playwright'
import './endless.mjs'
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

// a step: [what, stories' texts ([word, lines] by id), each section's six story ids and flags, the stories told (null: those whose text differs, with the sections read again), pages laid out again].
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
  // the document numbers its pages: its bare pages get no number of the view's own
  'a bare title page and a bare first section': { sections: [0, 300], start: [{}, [{ ids: NONE }, { ids: NONE }]], steps: [
    ['a footer in the second section', { 1: ['foot', 1] }, [{ ids: NONE }, { ids: [0, 0, 0, 1, 0, 0], hasTitlePage: true }], null, false],
    ['none again', {}, [{ ids: NONE }, { ids: NONE }], null, false],
  ] },
}
const waiting = Object.entries(CASES).flatMap(([name, one]) => [['shown at the top', 0], ['shown in the middle', 0.5], ['shown at the end', 1]].map(([where, scrolled]) => ({ name, one, where, scrolled })))
// four side by side: nothing here is timed
await Promise.all(Array.from({ length: 4 }, async () => { for (let next; (next = waiting.shift());) await check(next) }))
async function check({ name, one, where, scrolled }) {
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
      const markers = element.querySelectorAll('.paged-page-number').length, isBare = given.every(section => section.ids.every(id => !id))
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
      const before = texts, wasShown = new Set(given.flatMap(({ ids }) => ids))
      texts = newTexts
      reads = 0
      if (newGiven) given = newGiven
      const changed = stories ?? [...new Set([...Object.keys(before), ...Object.keys(texts)])].filter(id => String(before[id]) !== String(texts[id])).map(Number), shown = new Set(given.flatMap(({ ids }) => ids).filter(id => id > 0))
      await view.headersChanged(changed, stories ? null : async () => { own.sections = sectionsOf(given) })
      const expectedReads = stories ? stories.length : [...shown].filter(id => changed.includes(id) || !wasShown.has(id)).length
      if (reads !== expectedReads) problems.push(`${what}: ${reads} headers read, not ${expectedReads}`)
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
// the view's own number: in the section's format, the host's only where it names none, and gone from the pages shown once the growing index comes to the first header
{
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><link rel="icon" href="data:,"><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const shown = await page.evaluate(async source => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts'), wait = milliseconds => new Promise(resolve => setTimeout(resolve, milliseconds))
    const host = document.getElementById('pages'), numbers = () => document.querySelector('.paged-page-number')?.textContent ?? null
    const none = { headerDefault: 0, headerFirst: 0, headerEven: 0, footerDefault: 0, footerFirst: 0, footerEven: 0 }, results = {}
    const open = more => {
      host.replaceChildren()
      let view = null
      const own = Object.assign({ sections: [], knownBlockCount: () => 200, isIndexComplete: () => true, scan: async () => 200, stylesheet: 'p { margin: 0; font: 16px/20px Arial; }', isRightToLeft: false,
        anchors: [], weights: new Int32Array(200).fill(8), renderHeaderFooter: async () => '<p>foot</p>',
        renderBlocks: async (first, length) => Array.from({ length }, (_, i) => ({ index: first + i, html: `<p>line ${first + i}</p>` })) }, more)
      view = new PagedView(host, own, { viewport: createDemoViewport(host, () => view), markerNumberFormat: 'hebrew1' })
      return [view, own]
    }
    for (const format of ['lowerRoman', null]) {
      const [view] = open({ sections: [{ ...DEFAULT_SECTION, pageNumberStart: 4, pageNumberFormat: format, headers: none }] })
      do await wait(50); while (!view.state().isComplete)
      results[format ?? 'none named'] = numbers()
      view.dispose()
    }
    let isWhole = false, end = null
    const whole = new Promise(resolve => { end = resolve })
    const [view, own] = open({ sections: [{ ...DEFAULT_SECTION, headers: none }], knownBlockCount: () => 2000, weights: new Int32Array(2000).fill(8), isIndexComplete: () => isWhole, scan: () => whole })
    for (let i = 0; i < 100 && numbers() === null; i++) await wait(50)
    results.growing = numbers()
    own.sections = [own.sections[0], { ...DEFAULT_SECTION, firstBlockIndex: 1500, headers: { ...none, footerDefault: 1 } }]
    isWhole = true
    end(2000)
    do await wait(50); while (!view.state().isComplete)
    results.whole = numbers()
    view.dispose()
    return results
  }, source)
  const isRight = JSON.stringify(shown) === JSON.stringify({ lowerRoman: 'iv', 'none named': 'ד', growing: 'א', whole: null })
  if (!isRight) failures++
  console.log(`${isRight ? 'PASS' : 'FAIL'} the view's own number: ${JSON.stringify(shown)}`)
  await page.close()
}
// what a header's edit costs: typing in it reads, lays out and draws no text; one that grows lays out the pages shown at once, however long the document
{
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><link rel="icon" href="data:,"><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const costs = await page.evaluate(async source => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts'), costs = {}
    const wait = milliseconds => new Promise(resolve => setTimeout(resolve, milliseconds))
    for (const count of [1000, 50000]) {
      const host = document.getElementById('pages')
      host.replaceChildren()
      let text = '<p>one</p>', blocksRead = 0, view = null
      view = new PagedView(host, {
        sections: [{ ...DEFAULT_SECTION, headers: { headerDefault: 1, headerFirst: 0, headerEven: 0, footerDefault: 0, footerFirst: 0, footerEven: 0 } }],
        knownBlockCount: () => count, isIndexComplete: () => true, scan: async () => count, stylesheet: 'p { margin: 0; font: 16px/20px Arial; }', isRightToLeft: false,
        anchors: [], weights: new Int32Array(count).fill(8), renderHeaderFooter: async () => text,
        renderBlocks: async (first, length) => { blocksRead += length; return Array.from({ length }, (_, i) => ({ index: first + i, html: `<p>line ${first + i}</p>` })) },
      }, { viewport: createDemoViewport(host, () => view) })
      do await wait(50); while (!view.state().isComplete)
      const middle = view.jumpToBlock(count / 2)
      await middle
      await wait(400)
      const counts = () => [view.layout.passes, blocksRead, view.stripBuilder.pagesRead, view.blocksDrawn.made]
      const since = before => counts().map((n, i) => n - before[i])
      let before = counts()
      text = '<p>two</p>'
      await view.headersChanged([1])
      const typed = since(before), isTyped = [...document.querySelectorAll('.paged-page-header')].every(header => header.textContent === 'two')
      before = counts()
      text = '<p>two</p>'.repeat(10)
      await view.headersChanged([1])
      // (the background layout is under way from the first page on: what stands on the pages shown now is this call's)
      const isShown = [...document.querySelectorAll('.paged-page')].every(element => element.querySelector('.paged-page-header').getBoundingClientRect().bottom <= element.querySelector('.paged-page-body').getBoundingClientRect().top + 1)
      costs[count] = { typed, isTyped, isShown, grown: since(before), isComplete: view.state().isComplete }
      view.dispose()
    }
    return costs
  }, source)
  const [small, large] = [costs[1000], costs[50000]]
  const isRight = [small, large].every(({ typed, isTyped, isShown }) => typed.every(n => n === 0) && isTyped && isShown) && large.grown[0] <= small.grown[0] + 3 && large.grown[1] <= small.grown[1] * 1.5 && large.grown[3] <= small.grown[3] * 1.5
  if (!isRight) failures++
  console.log(`${isRight ? 'PASS' : 'FAIL'} [passes, blocks read, pages read for the strip, blocks drawn] of a word typed and of nine lines more, 1,000 and 50,000 paragraphs: ${JSON.stringify(costs)}`)
}
// a page break put in just before a section deep in the document, whose odd and even pages have different room: the section's first page comes to the other side.
// No page is kept with the other side's room, the pages shown are right when the edit is answered, and that costs the same however long the document
{
  const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
  await page.route('**/empty.html', route => route.fulfill({ contentType: 'text/html', body: '<!doctype html><link rel="icon" href="data:,"><div id="pages" style="height:700px;overflow:auto;position:relative"></div>' }))
  await page.goto(`${base}empty.html`)
  const told = await page.evaluate(async source => {
    const { DEFAULT_SECTION, PagedView } = await import(source), { createDemoViewport } = await import('/demoViewport.ts'), told = {}
    const wait = milliseconds => new Promise(resolve => setTimeout(resolve, milliseconds)), host = document.getElementById('pages')
    for (const count of [1000, 50000]) {
      const middle = count / 2, broken = new Set()
      let blocksRead = 0
      const open = () => {
        host.replaceChildren()
        const headers = { headerDefault: 1, headerFirst: 0, headerEven: 9, footerDefault: 0, footerFirst: 0, footerEven: 0 }
        let view = null
        return view = new PagedView(host, {
          sections: [{ ...DEFAULT_SECTION, hasEvenAndOddHeaders: true, headers: { ...headers, headerEven: 1 } }, { ...DEFAULT_SECTION, firstBlockIndex: middle, hasEvenAndOddHeaders: true, headers }],
          knownBlockCount: () => count, isIndexComplete: () => true, scan: async () => count, stylesheet: 'p { margin: 0; font: 16px/20px Arial; }', isRightToLeft: false,
          anchors: [], weights: new Int32Array(count).fill(8), renderHeaderFooter: async id => '<p>head</p>'.repeat(id),
          renderBlocks: async (first, length) => { blocksRead += length; return Array.from({ length }, (_, i) => ({ index: first + i, html: `<p${broken.has(first + i) ? ' data-page-break-before' : ''}>line ${first + i}</p>` })) },
        }, { viewport: createDemoViewport(host, () => view) })
      }
      const settled = async view => { do await wait(50); while (!(view.pageInfo().isExact && view.state().isComplete)) }
      const pagesOf = view => view.layout.regions.flatMap(({ run }) => run ? Array.from({ length: run.pages.length }, (_, i) => `${run.pages.blockAt(i)}.${run.pages.offsetAt(i)} ${run.pages.geometryAt(i).bodyHeight}`) : ['a gap'])
      const wrongShown = () => [...document.querySelectorAll('.paged-page')].filter(element => element.style.visibility !== 'hidden' && element.dataset.number && element.querySelector('.paged-page-header')).filter(element => {
        const header = element.querySelector('.paged-page-header'), isSecond = Number(element.querySelector('.paged-block')?.dataset.block) >= middle, gap = element.querySelector('.paged-page-body').getBoundingClientRect().top - header.getBoundingClientRect().bottom
        return header.querySelectorAll('p').length !== (isSecond && parseInt(element.dataset.number, 10) % 2 === 0 ? 9 : 1) || gap < -1
      }).map(element => `page ${element.dataset.number}: ${element.querySelector('.paged-page-header').querySelectorAll('p').length} lines, ${element.querySelector('.paged-page-header').innerHTML.slice(0, 80)}`)
      const view = open()
      await settled(view)
      await view.jumpToBlock(middle)
      await wait(400)
      const before = pagesOf(view), first = before.findIndex(start => parseInt(start, 10) >= middle)
      const counts = () => [view.layout.passes, blocksRead, view.stripBuilder.pagesRead, view.blocksDrawn.made], was = counts()
      broken.add(middle - 2)
      await view.blocksChanged(middle - 2, middle - 2, middle - 2)
      const cost = counts().map((n, i) => n - was[i]), shown = wrongShown()
      await settled(view)
      const after = pagesOf(view), later = wrongShown()
      view.dispose()
      const fresh = open()
      await settled(fresh)
      const expected = pagesOf(fresh), wrong = expected.findIndex((start, i) => after[i] !== start)
      fresh.dispose()
      told[count] = { cost, shown, later, sides: [first + 1, after.findIndex(start => parseInt(start, 10) >= middle) + 1], wrong: wrong < 0 && after.length === expected.length ? null : `page ${wrong + 1}: ${after[wrong]}, opened that way ${expected[wrong]} (${after.length} pages, ${expected.length})` }
    }
    return told
  }, source)
  const [small, large] = [told[1000], told[50000]]
  const isRight = [small, large].every(({ shown, later, sides, wrong }) => shown.length === 0 && later.length === 0 && wrong === null && sides[0] % 2 !== sides[1] % 2) && large.cost.every((n, i) => n <= small.cost[i] * 1.5 + 3)
  if (!isRight) failures++
  console.log(`${isRight ? 'PASS' : 'FAIL'} a deep section comes to the other side, [passes, blocks read, pages read for the strip, blocks drawn], 1,000 and 50,000 paragraphs: ${JSON.stringify(told)}`)
}
console.log(failures === 0 ? 'every check passed' : `${failures} failed`)
process.exit(failures === 0 ? 0 : 1)
