// What a page adds to the drawing of a block is not the document's: a host keeps the drawing of a block typed into and lays every page out from it,
// so removePageDrawing must take all of it off again (pagedFlow.ts). For every block of the page break samples, and some written here: a letter is
// typed into its drawing on a page (at the page's start, and at each place a page can start at), the drawing cleaned and laid out again; the flow
// must be the flow of the file's own drawing with that letter in it.
//   node playwright/pagedDrawingCheck.mjs [name filter]        (PAGED_CHROMIUM: another browser)
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import { spawn } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const repository = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const isUp = () => fetch(`${devUrl}/api/memory`).then(response => response.ok, () => false)
const devServer = await isUp() ? null : spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore' })
for (let i = 0; i < 100 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})
const flowUrl = `/@fs/${path.join(repository, 'paged-view/src/pagedFlow.ts').replaceAll('\\', '/').replace(/^\//, '')}`

/** The faults of a document's blocks, laid out three at a time (the block typed into in the middle). */
const faultsOf = async ([url, html, columnCount]) => {
  const { buildFlow, objectKept, removePageDrawing } = await import(url)
  const section = { firstBlockIndex: 0, columnCount, usesLargerParagraphSpacing: true }
  const holderOf = () => { const holder = document.createElement('div'); holder.style.setProperty('--paged-body-height', '900px'); document.body.append(holder); return holder }
  /** A letter before the first letter of `root`'s text at or after `at` (page parts passed over), or false. */
  const type = (root, at) => {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    let seen = 0
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (node.parentElement.closest('.paged-mark-line, .paged-repeated-header, style, script, [data-field], .note-reference')) continue
      if (node.data.length > 0 && seen + node.data.length >= at) { node.insertData(Math.max(0, at - seen), 'x'); return true }
      seen += node.data.length
    }
    return false
  }
  const faults = []
  for (let index = 0; index < html.length; index++) {
    const near = [index - 1, index, index + 1].filter(i => i >= 0 && i < html.length)
    const plain = document.createElement('div')
    plain.innerHTML = html[index]
    const length = [...plain.querySelectorAll('style, script')].reduce((left, one) => left - one.textContent.length, plain.textContent.length)
    // drawn from the text's start, from inside it (a page's cut), from below its top, and after its breaks
    for (const start of [{ block: near[0], offset: 0, y0: 0 }, { block: index, offset: Math.ceil(length / 2), y0: 5 }, { block: index, offset: 0, y0: 5, repeatsHeader: true }]) {
      const page = holderOf()
      buildFlow(page, near.filter(i => i >= start.block).map(i => ({ index: i, html: html[i] })), [section], start, start.block > 0 ? html[start.block - 1] : undefined)
      // (as PagedView.placeOnPage)
      for (const object of page.querySelectorAll('[style*="--page-top:"]')) { object.before(objectKept(object)); object.remove() }
      const block = page.querySelector(`[data-block="${index}"]`)
      for (const at of [0, length]) {
        const drawn = block.cloneNode(true), file = document.createElement('div')
        file.innerHTML = html[index]
        const isTyped = type(drawn, at)
        if (isTyped !== type(file, at) || (!isTyped && at > 0)) continue
        removePageDrawing(drawn)
        const flowOf = own => {
          const holder = holderOf()
          buildFlow(holder, near.map(i => ({ index: i, html: i === index ? own : html[i] })), [section], { block: near[0], offset: 0, y0: 0 }, near[0] > 0 ? html[near[0] - 1] : undefined)
          // (which space of its own a paragraph kept is a note of the page's, read by removePageDrawing alone)
          for (const one of holder.querySelectorAll('[data-paged-own-space-before], [data-paged-own-space-after]')) { one.removeAttribute('data-paged-own-space-before'); one.removeAttribute('data-paged-own-space-after') }
          holder.normalize()
          const flow = holder.innerHTML
          holder.remove()
          return flow
        }
        const was = flowOf(file.innerHTML), is = flowOf(drawn.innerHTML)
        if (was === is) continue
        let k = 0
        while (was[k] === is[k]) k++
        faults.push(`block ${index}, a page from ${start.block}:${start.offset}:${start.y0}, a letter at ${at}\n       the file's: ${was.slice(Math.max(0, k - 80), k + 160)}\n       the typed:  ${is.slice(Math.max(0, k - 80), k + 160)}`)
      }
      page.remove()
    }
  }
  return faults
}

const wait = '<span class="page-break" data-break-waits=""></span>', cut = '<span class="page-break"></span>'
const WRITTEN = {
  'a break that waits for the next text': [`<p>a${wait}</p>`, `<p>${wait}b</p>`, '<p>c</p>'],
  'two breaks in a row': ['<p>a</p>', `<p>b${wait}${wait}c</p>`, `<p>${wait}${wait}d</p>`],
  'a cut link and run': ['<p>a</p>', `<p>b<a href="#x"><span style="color:red;border:1px solid">c${cut}d</span></a>e</p>`],
  'empty elements before a break': ['<p>a</p>', `<p>b<span id="mark"></span>${cut}c</p>`],
  'an empty paragraph': ['<p>a</p>', '<p></p>', '<p>b</p>'],
  'spaces a page changes': ['<p style="margin-bottom:10pt">a</p>', '<p style="margin-top:12pt;margin-bottom:6pt">b</p>', '<p style="margin-top:8pt">c</p>', '<p style="margin-top:calc(-1 * min(2000pt, var(--paged-body-height)))">d</p>'],
  'a negative space after a break': [`<p>a${cut}</p>`, '<p style="margin-top:-10pt">b</p>'],
  'an object placed on the page': ['<p>a</p>', '<p>b<span class="word-picture" style="--page-left:10;--page-top:20"><img alt="x"></span>c</p>', '<p>d</p>'],
  'a table with a header row': ['<table><tbody><tr data-header-row=""><td><p>h</p></td></tr><tr><td><p>one</p></td></tr><tr><td><p>two</p></td></tr></tbody></table>', '<p>a</p>'],
}
let failures = 0, blocks = 0
const report = (name, faults, count) => { blocks += count; for (const fault of faults) { failures++; if (failures <= 20) console.log(`FAIL ${name}: ${fault}`) } }
try {
  const page = await browser.newPage()
  await page.goto(vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`)
  const filter = process.argv[2] ?? ''
  for (const [name, html] of Object.entries(WRITTEN)) if (name.includes(filter)) for (const columns of [1, 2]) report(name, await page.evaluate(faultsOf, [flowUrl, html, columns]), html.length)
  const folder = path.join(repository, 'test-data/paged-breaks')
  for (const file of fs.readdirSync(folder).filter(file => /\.(docx?|rtf|odt)$/.test(file) && file.includes(filter)).sort()) {
    const html = await page.evaluate(async file => {
      await window.__pagedViewTest.open(file)
      const html = [], base = `/api/documents/${encodeURIComponent(window.__pagedViewTest.documentId())}`
      for (let first = 0; first < 400; first += 100) {
        const blocks = await (await fetch(`${base}/blocks?first=${first}&count=100`)).json()
        html.push(...blocks.map(block => block.html ?? ''))
        if (blocks.length < 100) break
      }
      return html
    }, path.join(folder, file))
    report(file, await page.evaluate(faultsOf, [flowUrl, html, 1]), html.length)
  }
  console.log(failures === 0 ? `ALL PASSED (${blocks} blocks)` : `${failures} FAILED`)
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
process.exitCode = failures === 0 ? 0 : 1
