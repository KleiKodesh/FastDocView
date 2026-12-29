// notePagesCheck.mjs [<docx> <most pages>]...: the pages of documents with many footnotes: how many there are, every block's text and every note once and in order, a page's notes under its text, and how often a page
// with notes is laid out. Without arguments: a part of samples/dor-hamelaktim-shabbat.docx with 116 footnotes, most on short paragraphs (NOTES.md "Pages left nearly empty by footnotes").
// Env: PAGED_CHROMIUM, FASTDOCVIEW_DEV_URL, PAGED_VIEW_DEMO_PORT
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
const tree = path.resolve(process.env.TREE_UNDER_TEST ?? path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'))
const given = process.argv.slice(2), files = []
for (let i = 0; i < given.length; i += 2) files.push([given[i], Number(given[i + 1])])
if (files.length === 0) {
  files.push([`${tree}/test-data/paged-notes/many-notes-slice.docx`, 62])
  // where LibreOffice's second page begins: [block, letters of it on the first page (a mark is one)] (make-note-line-fixtures.py)
  for (const [n, second] of Object.entries({ 1: [25, 0], 2: [23, 0], 3: [33, 0], 4: [30, 0], 5: [32, 0], 6: [28, 25], 7: [29, 17] })) files.push([`${tree}/test-data/paged-notes/lines-${n}-v1.docx`, 2, second])
}
const url = process.env.FASTDOCVIEW_DEV_URL ??= 'http://127.0.0.1:5488'
process.env.PAGED_VIEW_DEMO_PORT ??= '5588'
const server = spawn(`${tree}/FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer${process.platform === 'win32' ? '.exe' : ''}`, [], { cwd: `${tree}/FastDocView.DevServer`, stdio: 'ignore', env: { ...process.env, ASPNETCORE_URLS: url } })
await new Promise(resolve => setTimeout(resolve, 1500))
const vite = await createServer({ configFile: `${tree}/paged-view/demo/vite.config.ts`, logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch({ executablePath: process.env.PAGED_CHROMIUM })
let failures = 0
try {
  const page = await browser.newPage({ viewport: { width: 1000, height: 1200 } })
  page.on('pageerror', error => { console.log('page error', error.message); failures++ })
  await page.goto(vite.resolvedUrls.local[0])
  for (const [file, most, second] of files) {
    await page.evaluate(async file => {
      const test = window.__pagedViewTest
      await test.open(file)
      if (!window.__noteLayouts) {
        // the layouts of each page with notes, by where the page starts (counted from the next opening on)
        const layout = Object.getPrototypeOf(test.view().layout), { footnoteFixpoint, layOut } = layout
        let at = null
        layout.footnoteFixpoint = function (geometry, start, ...rest) { at = `${start.block}:${start.offset}`; window.__noteLayouts.set(at, []); try { return footnoteFixpoint.call(this, geometry, start, ...rest) } finally { at = null } }
        layout.layOut = function (...given) { if (at !== null) window.__noteLayouts.get(at).push(Math.round(given[4])); return layOut.apply(this, given) }
      }
      window.__noteLayouts = new Map()
      await test.open(file)
    }, file)
    await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 180000 })
    const seen = await page.evaluate(() => {
      const starts = window.__pagedViewTest.pageStarts(), wrong = [], shown = new Map(), order = []
      starts.forEach((start, i) => {
        const before = starts[i - 1]
        if (before && (start.block < before.block || (start.block === before.block && start.offset <= before.offset && !(start.y0 > before.y0)))) wrong.push(`page ${i + 1} starts at ${start.block}:${start.offset}, the one before at ${before.block}:${before.offset}`)
        for (const note of start.notes ?? []) {
          const key = `${note.block}:${note.ordinal}`
          if ((shown.get(key) ?? 0) !== (note.from ?? 0)) wrong.push(`page ${i + 1}: note ${key} from ${note.from} after ${shown.get(key)}`)
          if (!shown.has(key)) order.push([note.block, note.ordinal])
          shown.set(key, note.to ?? 'end')
        }
      })
      for (const [key, to] of shown) if (to !== 'end') wrong.push(`note ${key} ends at ${to}`)
      if (order.some(([block, ordinal], i) => i > 0 && (block < order[i - 1][0] || (block === order[i - 1][0] && ordinal <= order[i - 1][1])))) wrong.push('the notes are not in order')
      const layouts = [...window.__noteLayouts.values()]
      return { pages: starts.length, second: starts[1] && [starts[1].block, starts[1].offset], notes: shown.size, low: starts.filter((start, i) => i + 1 < starts.length && start.bodyHeight < 300 && start.notes).length, wrong, pagesWithNotes: layouts.length,
        layouts: layouts.reduce((sum, one) => sum + one.length, 0), most: Math.max(0, ...layouts.map(one => one.length)), longest: layouts.filter(one => one.length > 3).slice(0, 3) }
    })
    const isRight = seen.pages <= most && seen.wrong.length === 0 && seen.most <= 6 && (!second || String(second) === String(seen.second))
    if (!isRight) failures++
    console.log(`${isRight ? 'PASS' : 'FAIL'}  ${path.basename(file)}: ${seen.pages} pages (at most ${most}), ${seen.notes} notes, bodies under 300 px ${seen.low}; ${seen.pagesWithNotes} pages with notes laid out ${seen.layouts} times, at most ${seen.most}`,
      isRight ? '' : JSON.stringify({ second: seen.second, expected: second, wrong: seen.wrong.slice(0, 5) }), seen.longest.length ? JSON.stringify(seen.longest) : '')
  }
} finally { await browser.close(); await vite.close(); server.kill() }
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILED`)
process.exit(failures === 0 ? 0 : 1)
