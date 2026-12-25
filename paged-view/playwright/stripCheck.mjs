// The Pages view's page list, strip and rows by themselves (pagedPageList.ts, pagedStrip.ts, pagedRows.ts): after random edits, joins, seams and section changes they
// are what one plain walk over all pages gives - one column, two side by side, the first page alone, wrapped, sideways -, and the sizes told a change at a time are the
// sizes; a small edit reads as many pages, rows and sizes of a long document as of a short one. No browser: the modules alone.
//   node playwright/stripCheck.mjs [--documents <n>] [--edits <n>] [--seed <n>]
import { createServer } from 'vite'
import { fileURLToPath } from 'node:url'
import path from 'node:path'

const source = path.join(path.dirname(fileURLToPath(import.meta.url)), '../src')
const option = (name, value) => { const i = process.argv.indexOf(name); return i >= 0 ? Number(process.argv[i + 1]) : value }
const vite = await createServer({ configFile: false, root: source, logLevel: 'error', appType: 'custom', server: { middlewareMode: true, hmr: false, ws: false, watch: null } })
const { PagedPageList } = await vite.ssrLoadModule('/pagedPageList.ts')
const { PagedStripBuilder } = await vite.ssrLoadModule('/pagedStrip.ts')
const { PagedRows } = await vite.ssrLoadModule('/pagedRows.ts')

const GAP = 24, PAGE = 0, ESTIMATE = 1, BLANK = 2
const ARRANGEMENTS = { 'one column': [false, 1, false], 'side by side': [false, 2, false], 'the first alone': [false, 2, true], 'three a row': [false, 3, false], 'four, the first alone': [false, 4, true], 'sideways': [true, 1, false] }
const random = seed => { let a = seed * 2654435761 >>> 0; return end => { a = (a + 0x6D2B79F5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return Math.floor(((t ^ (t >>> 14)) >>> 0) / 4294967296 * end) } }
const PAPERS = [[794, 1123], [1123, 794], [559, 794]]
const papers = PAPERS.map(([pageWidth, pageHeight], i) => ({ key: `paper ${i}`, pageWidth, pageHeight, bodyLeft: 96, bodyTop: 96, bodyWidth: pageWidth - 192, bodyHeight: pageHeight - 192 }))
const sectionAt = (firstBlockIndex, paper, start, pageNumberStart) => ({ firstBlockIndex, start, pageNumberStart, pageWidthTwips: PAPERS[paper][0] * 15, pageHeightTwips: PAPERS[paper][1] * 15, paper })
const startsPage = section => section.start !== 'Continuous' && section.start !== 'NextColumn'

/** A document as the layout holds it, in lists, and the same in plain arrays (`plain`: a run's pages). */
class Document {
  constructor(next, blocks, sections) {
    Object.assign(this, { next, blocks, sections, regions: [{ kind: 'run', run: { pages: new PagedPageList(), next: { block: 0, offset: 0, y0: 0 } }, plain: [] }] })
  }
  sectionIndex(block) { let found = 0; this.sections.forEach((section, i) => { if (section.firstBlockIndex <= block) found = i }); return found }
  geometryAt(block) { return papers[this.sections[this.sectionIndex(block)].paper] }
  isSectionFirst({ block, offset }) { const section = this.sections[this.sectionIndex(block)]; return offset === 0 && section.firstBlockIndex === block && (block === 0 || startsPage(section)) }
  pagesBetween(first, end) { return Math.round(Math.max(0, end - first) / 9) }
  estimatedPages({ first, end }) { return end <= first ? 0 : Math.max(1, this.pagesBetween(first, end)) }
  get isLaidOutToEnd() { const last = this.regions[this.regions.length - 1]; return last.kind === 'run' && last.run.next === null }
  /** The start after `start`: some blocks on, inside a block, or at a section's first page. */
  following(start) {
    const { next } = this
    const section = this.sections.find(one => one.firstBlockIndex > start.block && startsPage(one)), limit = Math.min(section?.firstBlockIndex ?? this.blocks, this.blocks)
    let at = next(6) === 0 ? { block: start.block, offset: start.offset + 1 + next(50) } : { block: start.block + 1 + next(16), offset: next(3) === 0 ? 1 + next(50) : 0 }
    if (at.block >= limit) at = { block: limit, offset: 0 }
    return at.block >= this.blocks ? null : { ...at, y0: 0 }
  }
  push(region, start) {
    const blanksBefore = this.next(25) === 0 ? 1 + this.next(2) : 0, geometry = this.geometryAt(start.block)
    // a note goes on from page to page: no page between has none of it
    const isOn = (region.plain.at(-1)?.block ?? -1) < start.block
    const notes = this.next(12) === 0 ? [{ block: start.block, ordinal: 0 }] : [], carry = this.next(20) === 0 && start.block > 0 && isOn ? [{ block: start.block - 1, ordinal: 0, from: 5 }] : undefined
    const made = { ...start, ...(blanksBefore ? { blanksBefore } : {}), ...(carry ? { carry } : {}) }
    region.run.pages.push(made, geometry, geometry.bodyHeight - notes.length * 20, notes)
    region.plain.push({ ...made, blanksBefore, geometry, notes, bodyHeight: geometry.bodyHeight - notes.length * 20 })
  }
  /** Lays out pages after the first run that has none after it: up to `count`, or until they meet the next run's. */
  layOut(count) {
    if (this.regions[this.regions.length - 1].kind === 'gap') this.regions.pop()
    const index = this.regions.findIndex((region, i) => region.run.next !== null || i === this.regions.length - 1), region = this.regions[index]
    let at = region.run.next
    while (at !== null) {
      const after = this.regions[index + 1]
      const order = after ? at.block - after.plain[0].block || at.offset - after.plain[0].offset : -1
      if (after && order > 0) {
        after.run.pages.dropFirst()
        after.plain.shift()
        if (after.plain.length === 0) { this.regions.splice(index + 1, 1); if (after.run.next === null && !this.regions[index + 1]) after.isGone = true }
        continue
      }
      if (order === 0) {
        const blanksBefore = this.next(3) === 0 ? 1 : 0
        after.run.pages.replaceStart(0, { ...after.run.pages.startAt(0), blanksBefore })
        after.plain[0] = { ...after.plain[0], blanksBefore }
        region.run.pages.pushAll(after.run.pages)
        region.plain.push(...after.plain)
        at = after.run.next
        this.regions.splice(index + 1, 1)
        break
      }
      if (count-- <= 0) break
      this.push(region, at)
      at = this.following(at)
    }
    region.run.next = at
    const last = this.regions[this.regions.length - 1]
    if (last.run.next !== null) this.regions.push({ kind: 'gap', gap: { first: last.run.next.block, end: this.blocks } })
  }
  /** Blocks [first, oldLast] become `added` ones. */
  edit(first, oldLast, added) {
    const delta = first + added - 1 - oldLast, regions = []
    this.blocks += delta
    this.sections = this.sections.filter(({ firstBlockIndex: at }) => at <= first || at > oldLast).map(section => section.firstBlockIndex > oldLast ? { ...section, firstBlockIndex: section.firstBlockIndex + delta } : section)
    const move = one => one.block > oldLast ? { ...one, block: one.block + delta } : one
    let isCut = false
    for (const { kind, run, plain } of this.regions) {
      if (kind === 'gap') continue
      const next = run.next && move(run.next)
      // the page before the edit is laid out again too, and one that starts in the block right after it (its space before goes by the edited one)
      const isAfter = one => one.block > oldLast + 1 && !one.carry?.some(({ block }) => block >= first && block <= oldLast)
      const pages = run.pages.pagesAfter(first, oldLast, delta), after = plain.filter(isAfter).map(one => ({ ...move(one), ...(one.carry ? { carry: one.carry.map(move) } : {}), notes: one.notes.map(move) }))
      const kept = Math.max(0, plain.filter(({ block }) => block < first).length - 1)
      if (kept > 0 || (!isCut && regions.length === 0)) {
        const start = plain[kept] && (plain[kept].block < first || (plain[kept].block === first && plain[kept].offset === 0)) ? { block: plain[kept].block, offset: plain[kept].offset, y0: 0 } : { block: Math.min(first, this.blocks - 1), offset: 0, y0: 0 }
        if (kept === 0 && regions.length === 0) Object.assign(start, plain[0] && plain[0].block < first ? {} : { block: 0, offset: 0 })
        run.pages.truncate(kept)
        const isWhole = kept === plain.length
        regions.push({ kind, run: { pages: run.pages, next: isWhole ? next : start }, plain: plain.slice(0, kept) })
        isCut = true
      }
      if (after.length > 0) regions.push({ kind, run: { pages, next }, plain: after })
    }
    this.regions = regions
    const last = regions[regions.length - 1]
    if (last.run.next !== null) regions.push({ kind: 'gap', gap: { first: last.run.next.block, end: this.blocks } })
  }
}

/** One plain walk over all pages: what the strip is to be. */
function wholeStrip(document, [isSideways, perRow, isFirstLone]) {
  const entries = [], { sections, regions } = document
  let ordinal = 0, number = 0, open = null
  const numberAfter = (first, end, pages) => {
    const restart = sections.findLast(({ firstBlockIndex: at, pageNumberStart }, i) => at > first && at < end && pageNumberStart >= 0 && startsPage(sections[i]))
    return restart ? restart.pageNumberStart - 1 + Math.max(1, document.pagesBetween(restart.firstBlockIndex, end)) : number + pages
  }
  const add = (kind, start, geometry, blank, own, page, region) => entries.push({ kind, block: start.block, offset: start.offset, width: geometry.pageWidth, height: geometry.pageHeight, blank, number: own, ordinal: ordinal++, page, region })
  regions.forEach(({ kind, run, gap, plain }, region) => {
    if (kind === 'gap') {
      const pages = document.estimatedPages(gap)
      if (pages > 0) { add(ESTIMATE, { block: gap.first, offset: 0 }, document.geometryAt(gap.first), -1, number + 1, -1, region); entries.at(-1).pages = pages }
      return
    }
    if (open !== null && plain.length > 0) { const between = document.pagesBetween(open.block, plain[0].block); number = numberAfter(open.block, plain[0].block, between); ordinal += between }
    if (open === null || plain.length > 0) open = run.next
    plain.forEach((page, index) => {
      const section = document.sectionIndex(page.block), isFirst = document.isSectionFirst(page), setup = sections[section]
      for (let blank = 0; blank < page.blanksBefore; blank++) add(BLANK, page, isFirst && section > 0 ? papers[sections[document.sectionIndex(setup.firstBlockIndex - 1)].paper] : document.geometryAt(page.block), blank, ++number, index, region)
      number++
      if (isFirst && setup.pageNumberStart >= 0) number = setup.pageNumberStart
      if (isFirst && ((setup.start === 'OddPage' && number % 2 === 0) || (setup.start === 'EvenPage' && number % 2 === 1))) add(BLANK, page, page.geometry, -1, number++, index, region)
      add(PAGE, page, page.geometry, -1, number, index, region)
    })
  })
  const rows = []
  let size = isFirstLone ? 1 : perRow
  for (const entry of entries) {
    const row = rows.at(-1)
    if (entry.kind === ESTIMATE || !row || row.length === size) { if (rows.length > 0) size = perRow; rows.push([entry]) } else row.push(entry)
  }
  let y = GAP, width = 0
  for (const row of rows) {
    const extents = row.map(one => (one.pages ?? 1) * ((isSideways ? one.width : one.height) + GAP) - GAP)
    row.forEach((one, i) => { one.y = y; one.extent = extents[i] })
    y += Math.max(...extents) + GAP
    width = Math.max(width, row.reduce((sum, one) => sum + one.width + GAP, -GAP) + (isFirstLone && row === rows[0] && row[0].kind !== ESTIMATE ? row[0].width + GAP : 0))
  }
  const tallest = Math.max(0, ...entries.map(one => one.height))
  return { entries, rows: rows.filter(([one]) => one.kind !== ESTIMATE), width: isSideways ? y : width + 2 * GAP, height: isSideways ? tallest + 2 * GAP : y }
}

/** The rows that came and went, by a walk over all of them. */
function wholeChange(before, after, moved) {
  const now = after.map(([one]) => [one.kind, one.blank, one.block, one.offset]), was = before.map(([one]) => [one.kind, one.blank, moved(one.block), one.offset])
  const isSame = (row, published) => now[row].every((value, i) => value === was[published][i])
  let first = 0, same = 0
  while (first < was.length && first < now.length && isSame(first, first)) first++
  while (same < was.length - first && same < now.length - first && isSame(now.length - 1 - same, was.length - 1 - same)) same++
  const removed = was.length - first - same, inserted = now.length - first - same, kept = Math.min(removed, inserted)
  const position = ([, , block, offset]) => block + offset / (offset + 1000), far = (row, published) => was[published][2] === -1 ? 1e9 : Math.abs(position(now[row]) - position(was[published]))
  let cost = 0, least = 0, best = 0
  for (let i = 0; i < kept; i++) { cost += far(first + i, first + i) - far(first + i + inserted - kept, first + i + removed - kept); if (cost <= least) { least = cost; best = i + 1 } }
  return { at: first + (removed === inserted ? kept : best), removed: removed - kept, inserted: inserted - kept }
}

let failures = 0
const tell = (name, detail) => { console.log(`${detail === null ? 'PASS' : 'FAIL'}  ${name}${detail === null ? '' : ' ' + JSON.stringify(detail)}`); if (detail !== null) failures++ }

/** A view of the document in one arrangement: what is told of its rows, checked against the plain walk. */
class View {
  constructor(document, name, zoom) { Object.assign(this, { document, name, zoom, arrangement: ARRANGEMENTS[name], builder: new PagedStripBuilder(document, GAP), rows: new PagedRows(), sizes: [], shown: [], edits: [] }) }
  update() {
    const [isSideways, perRow, isFirstLone] = this.arrangement
    const strip = this.builder.build()
    strip.arrange({ isSideways, perRow, isFirstLone }, this.document.isLaidOutToEnd)
    const change = this.rows.publish(strip, this.zoom)
    this.told = change.sizes.reduce((sum, { removed, added }) => sum + removed + added.length, 0)
    for (const { at, removed, added } of change.sizes) this.sizes.splice(at, removed, ...added)
    return { strip, change }
  }
  /** Null when all is as the plain walk has it. */
  wrong() {
    const { strip, change } = this.update(), whole = wholeStrip(this.document, this.arrangement), { zoom, rows } = this
    const differ = (what, now, wanted) => JSON.stringify(now) === JSON.stringify(wanted) ? null : { arrangement: this.name, what, now, wanted }
    let found = differ('the counts', [strip.length, strip.rowCount, rows.count, Math.round(strip.width), Math.round(strip.height)], [whole.entries.length, whole.rows.length, whole.rows.length, Math.round(whole.width), Math.round(whole.height)])
    whole.entries.forEach((one, i) => {
      found ??= differ(`entry ${i}`, [strip.kindAt(i), strip.blockAt(i), strip.offsetAt(i), strip.widthAt(i), strip.blankIndex(i), strip.numberAt(i), strip.ordinalAt(i), strip.pageIndexAt(i), strip.regionAt(i), strip.yAt(i), strip.extentAt(i)],
        [one.kind, one.block, one.offset, one.width, one.blank, one.number, one.ordinal, one.page, one.region, one.y, one.extent])
    })
    let entry = 0
    whole.rows.forEach((row, i) => {
      const isLast = i === whole.rows.length - 1 && this.document.isLaidOutToEnd, size = Math.round((Math.max(...row.map(one => one.extent)) + GAP * (isLast ? 2 : 1)) * zoom)
      found ??= differ(`row ${i}`, [strip.rowStart(i), strip.rowEnd(i), strip.rowOf(entry + row.length - 1), strip.rowAt(row[0].y), rows.sizeOf(i), this.sizes[i]], [entry, entry + row.length, i, i, size, size])
      entry += row.length
    })
    found ??= differ('the sizes told', this.sizes.length, whole.rows.length)
    const moved = block => { for (const [first, oldLast, newLast] of this.edits) { if (block > oldLast) block += newLast - oldLast; else if (block > newLast) return -1 } return block }
    const { at, removed, inserted } = change, wanted = wholeChange(this.shown, whole.rows, moved)
    // several a row and the pages after the edit in other places of their rows: the rows that come or go are looked for near the edit only
    found ??= this.arrangement[1] === 1 ? differ('the rows that came and went', [removed, inserted, removed + inserted > 0 ? at : 0], [wanted.removed, wanted.inserted, wanted.removed + wanted.inserted > 0 ? wanted.at : 0])
      : differ('the rows that came and went', [removed - inserted, at >= 0 && at + inserted <= whole.rows.length], [wanted.removed - wanted.inserted, true])
    this.shown = whole.rows
    this.edits = []
    return found
  }
}

const someSections = (next, blocks) => {
  const sections = [sectionAt(0, 0, 'NextPage', next(3) === 0 ? 5 : -1)]
  for (let at = 1 + next(blocks); at < blocks && next(5) > 0; at += 1 + next(blocks)) sections.push(sectionAt(at, next(2) * next(3), ['NextPage', 'OddPage', 'EvenPage', 'Continuous'][next(4)], next(3) === 0 ? next(9) : -1))
  for (let i = 1; i < sections.length; i++) if (sections[i].start === 'Continuous') Object.assign(sections[i], sectionAt(sections[i].firstBlockIndex, sections[i - 1].paper, 'Continuous', -1))
  return sections
}
let edits = 0, found = null
for (let seed = option('--seed', 1), end = seed + option('--documents', 60); seed < end && !found; seed++) {
  const next = random(seed), blocks = 20 + next(1200), document = new Document(next, blocks, someSections(next, blocks))
  const views = Object.keys(ARRANGEMENTS).map(name => new View(document, name, [1, 0.93, 1.37, 0.5][next(4)]))
  document.layOut(next(40))
  const look = what => { for (const view of views) found ??= view.wrong(); if (found && !found.seed) Object.assign(found, { seed, step: what }) }
  look('opened')
  for (let k = 0, count = option('--edits', 60); k < count && !found; k++) {
    const kind = next(10)
    if (kind < 6) {
      const first = next(document.blocks), oldLast = Math.min(document.blocks - 1, first + (next(3) === 0 ? next(60) : 0)), added = next(4) === 0 ? 1 + next(40) : 1 + next(2)
      document.edit(first, oldLast, added)
      for (const view of views) { view.edits.push([first, oldLast, first + added - 1]); view.rows.renumber(oldLast, first + added - 1) }
      // pages left between two runs for a while, or all laid out at once; more than one edit before a look now and then
      document.layOut(next(3) === 0 ? next(4) : 1000)
      if (next(5) === 0) continue
      edits++
    } else if (kind < 8) document.layOut(next(30))
    else if (kind === 8) { const one = document.sections[next(document.sections.length)]; if (one.start !== 'Continuous') Object.assign(one, { pageNumberStart: next(2) === 0 ? -1 : next(20), start: one.firstBlockIndex === 0 ? one.start : ['NextPage', 'OddPage', 'EvenPage'][next(3)] }) }
    else for (const view of views) view.zoom = [1, 0.93, 1.37, 0.5][next(4)]
    look(`step ${k}, kind ${kind}`)
    // many edits leave no more pieces than the pages need
    for (const { run } of document.regions) if (run && run.pages.slices().length > run.pages.length / 8 + 2) found ??= { seed, step: k, pages: run.pages.length, slices: run.pages.slices().length }
  }
}
tell(`${edits} random edits with sections, blank pages and papers of three sizes, in six arrangements: all as a plain walk gives it`, found)

// ── what a page more costs, near the start of a long document and of a short one ────────────────────────────────────────────────
/** A document of `pages` pages of ten blocks each, one paper. */
const evenDocument = (pages, sections) => {
  const document = new Document(() => 1, pages * 10, sections)
  document.following = ({ block }) => block + 10 >= document.blocks ? null : { block: block + 10, offset: 0, y0: 0 }
  document.layOut(1e9)
  return document
}
/** Two pages more (one, when `isOdd`) at page 5. */
const addPages = (document, isOdd) => {
  document.edit(50, 50, isOdd ? 11 : 21)
  const { following } = document
  document.layOut(1e9)
  document.following = following
}
for (const name of Object.keys(ARRANGEMENTS)) {
  const costs = [120, 6000].map(pages => {
    const document = evenDocument(pages, [sectionAt(0, 0, 'NextPage', -1)]), view = new View(document, name, 0.93)
    let wrong = view.wrong()
    const spent = []
    for (const isOdd of [true, false, true, true]) {
      const written = PagedPageList.written, read = view.builder.pagesRead, rows = view.rows.rowsRead
      addPages(document, isOdd)
      view.edits.push([50, 50, isOdd ? 60 : 70])
      view.rows.renumber(50, isOdd ? 60 : 70)
      const lists = PagedPageList.written - written
      const published = view.shown
      view.update()
      spent.push([lists, view.builder.pagesRead - read, view.rows.rowsRead - rows, view.told])
      // told again from the same strip: nothing changes, all is checked
      view.shown = published
      const whole = wholeStrip(document, view.arrangement).rows
      wrong ??= view.sizes.length === whole.length ? null : { sizes: view.sizes.length, rows: whole.length }
      view.shown = whole
      view.edits = []
      wrong ??= view.wrong()
    }
    return { spent, wrong }
  })
  const most = Math.max(...costs[1].spent.flat())
  tell(`${name}: pages come in at page 5 of 120: ${JSON.stringify(costs[0].spent)}, of 6,000: ${JSON.stringify(costs[1].spent)} [pages written, pages read, rows read, sizes told]`,
    JSON.stringify(costs[0].spent) === JSON.stringify(costs[1].spent) && most <= 120 && !costs[0].wrong && !costs[1].wrong ? null : costs.map(({ wrong }) => wrong))
}

// ── the three hard cases, by themselves ─────────────────────────────────────────────────────────────────────────────────────────
{ // rows of a height that is no whole pixel at the zoom: a page more above changes no other row's size, and the sizes are the pages', whatever is above
  const document = evenDocument(300, [sectionAt(0, 0, 'NextPage', -1)]), view = new View(document, 'one column', 0.937)
  let wrong = view.wrong()
  const before = view.sizes.slice()
  addPages(document, true)
  view.edits.push([50, 50, 60]); view.rows.renumber(50, 60)
  wrong ??= view.wrong()
  const { sizes } = view
  tell(`a zoom of 0.937: a page more, ${view.told} sizes told of ${sizes.length}`, !wrong && view.told <= 2 && sizes.length === before.length + 1 && new Set(sizes.slice(0, -1)).size === 1 ? null : { wrong, told: view.told, sizes: [...new Set(sizes)] })
}
{ // two side by side, a page more: every page after it changes sides; papers of two heights, so rows with one of each change size
  const document = evenDocument(400, [sectionAt(0, 0, 'NextPage', -1), sectionAt(1000, 1, 'NextPage', -1), sectionAt(2030, 0, 'NextPage', -1)]), view = new View(document, 'side by side', 0.93)
  let wrong = view.wrong()
  const told = []
  for (const isOdd of [true, true, false]) {
    addPages(document, isOdd)
    view.edits.push([50, 50, isOdd ? 60 : 70]); view.rows.renumber(50, isOdd ? 60 : 70)
    wrong ??= view.wrong()
    told.push(view.told)
  }
  tell(`two side by side, papers of two heights, a page more: ${told} sizes told of ${view.sizes.length}`, !wrong && Math.max(...told) <= 12 ? null : { wrong, told })
}
{ // sections that start on an odd or an even page: a page more puts a blank page in at the first, or takes it out; a section numbered anew stops it there
  const sections = [sectionAt(0, 0, 'NextPage', -1), sectionAt(1000, 0, 'OddPage', -1), sectionAt(2000, 0, 'EvenPage', -1), sectionAt(3000, 0, 'NextPage', 1), sectionAt(3500, 0, 'OddPage', -1)]
  const document = evenDocument(400, sections), view = new View(document, 'one column', 1)
  let wrong = view.wrong()
  const blanks = [], read = []
  for (let k = 0; k < 4; k++) {
    const pagesRead = view.builder.pagesRead
    addPages(document, true)
    view.edits.push([50, 50, 60]); view.rows.renumber(50, 60)
    wrong ??= view.wrong()
    blanks.push(view.shown.map(([one], row) => one.kind === BLANK ? one.block : null).filter(block => block !== null).length)
    read.push(view.builder.pagesRead - pagesRead)
  }
  tell(`odd and even section starts, a page more four times: ${blanks} blank pages, ${read} pages read of ${document.regions[0].plain.length}`, !wrong && new Set(blanks).size > 1 && Math.max(...read) <= 64 ? null : { wrong, blanks, read })
}
await vite.close()
console.log(failures === 0 ? 'all passed' : `${failures} failed`)
process.exit(failures === 0 ? 0 : 1)
