// A page drawn into a container that is not shown, as a print's pages are (display:none until the print), is the page drawn into one that is: the same markup, and every letter and
// object at the same place once the container is shown. For documents whose pages are finished by reading where things stand: floating objects, columns, objects placed on the page,
// vertical alignment, notes, repeated table headers. And its references have their page numbers.
//   node playwright/hiddenDrawingCheck.mjs [file or folder of .docx ...]        (PAGED_CHROMIUM: another browser)
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import { spawn } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const tree = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..'), data = name => path.join(tree, 'test-data', name)
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const all = folder => fs.readdirSync(folder).filter(name => /\.(docx?|odt|rtf)$/.test(name)).sort().map(name => path.join(folder, name))
const given = process.argv.slice(2).map(name => path.resolve(name))
const files = given.length > 0 ? given.flatMap(name => fs.statSync(name).isDirectory() ? all(name) : [name]) : [
  ...all(data('paged-float')), ...all(data('paged-sides')), data('apache-tika/testWORD_2006ml.doc'), data('libreoffice/sw/qa/extras/layout/data/tdf148897.odt'),
  data('libreoffice/sw/qa/core/data/ooxml/pass/fdo78904_fileHang.docx'), data('libreoffice/sw/qa/extras/ooxmlexport/data/tdf133065.odt'),
]
const server = spawn(path.join(tree, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(tree, 'FastDocView.DevServer'), stdio: 'ignore', env: { ...process.env, ASPNETCORE_URLS: devUrl } })
const vite = await createServer({ configFile: path.join(tree, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
/** Every page drawn into a container of its own, hidden or not while it is drawn: its markup, and where its letters and objects stand when it is shown. */
const draw = async isHidden => {
  const view = window.__pagedViewTest.view(), find = view.source.findBookmark, root = document.createElement('div'), width = 794, pages = []
  root.style.cssText = `position:absolute;left:0;top:0;z-index:99;background:#fff;display:${isHidden ? 'none' : 'block'}`
  document.body.append(root)
  // where a bookmark is, asked anew and answered late: a page is drawn when its references' numbers are in
  view.bookmarks.clear()
  if (find) view.source.findBookmark = async name => { await new Promise(done => setTimeout(done, 100)); return find.call(view.source, name) }
  for (let page = 1; page <= view.pageInfo().total; page++) {
    const sheet = document.createElement('div')
    root.append(sheet)
    if (!await view.drawThumbnail(page, sheet, width)) pages.push(null)
  }
  if (find) view.source.findBookmark = find
  root.style.display = 'block'
  const range = document.createRange()
  for (const sheet of root.children) {
    const { left, top } = sheet.getBoundingClientRect(), places = [], walker = document.createTreeWalker(sheet, NodeFilter.SHOW_TEXT)
    for (let node = walker.nextNode(); node; node = walker.nextNode()) for (let i = 0; i < node.data.length; i += 7) {
      range.setStart(node, i); range.setEnd(node, i + 1)
      const box = range.getBoundingClientRect()
      if (box.width > 0) places.push([node.data.slice(i, i + 12), box.left - left, box.top - top])
    }
    for (const object of sheet.querySelectorAll('img, svg, table, .text-box, .word-shape')) { const box = object.getBoundingClientRect(); places.push([object.tagName, box.left - left, box.top - top, box.height]) }
    // (a page's own attributes come in another order when it is filled at once)
    for (const page of sheet.querySelectorAll('.paged-page')) for (const name of page.getAttributeNames().sort()) { const value = page.getAttribute(name); page.removeAttribute(name); page.setAttribute(name, value) }
    pages.push({ html: sheet.innerHTML, places, unnumbered: sheet.querySelectorAll('.field-page-placeholder[data-bookmark]:not(.paged-field)').length })
  }
  root.remove()
  return pages
}
/** The same markup but for the rounding of a length measured at another place of the window: thousandths of a pixel. */
const isSame = (a, b) => {
  const lengths = /-?\d+\.\d+(?=px)/g, others = b.match(lengths) ?? []
  return a.replace(lengths, '') === b.replace(lengths, '') && (a.match(lengths) ?? []).every((one, i) => Math.abs(one - others[i]) < 0.005)
}
let failed = 0, pagesSeen = 0
try {
  for (let i = 0; i < 150 && !(await fetch(`${devUrl}/api/memory`).then(r => r.ok, () => false)); i++) await new Promise(r => setTimeout(r, 200))
  await vite.listen()
  const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})
  for (const file of files) {
    const page = await browser.newPage({ viewport: { width: 1500, height: 1300 } })
    await page.goto(vite.resolvedUrls.local[0])
    await page.evaluate(name => window.__pagedViewTest.open(name), file)
    await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 180000 })
    const shown = await page.evaluate(draw, false), hidden = await page.evaluate(draw, true), faults = []
    if (shown.length === 0 || shown.some(one => one === null) || hidden.some(one => one === null)) faults.push('a page was not drawn')
    else for (const [n, one] of shown.entries()) {
      const at = one.places.findIndex((place, i) => hidden[n].places.length !== one.places.length || place.some((value, k) => k === 0 ? value !== hidden[n].places[i][0] : Math.abs(value - hidden[n].places[i][k]) > 0.1))
      if (at >= 0) faults.push(`page ${n + 1}: ${JSON.stringify(one.places[at])} is at ${JSON.stringify(hidden[n].places[at])}`)
      else if (!isSame(one.html, hidden[n].html)) faults.push(`page ${n + 1}: another markup`)
    }
    for (const [n, one] of hidden.entries()) if (one?.unnumbered) faults.push(`page ${n + 1}: ${one.unnumbered} references without a page number`)
    pagesSeen += shown.length
    if (faults.length > 0) { failed++; console.log(`FAIL ${path.relative(tree, file)}: ${faults.length} of ${shown.length} pages; ${faults.slice(0, 2).join('; ')}`) }
    await page.close()
  }
  await browser.close()
} finally { await vite.close(); server.kill() }
console.log(failed === 0 ? `ALL PASSED (${files.length} documents, ${pagesSeen} pages)` : `${failed} FAILED of ${files.length} documents`)
process.exitCode = failed === 0 ? 0 : 1
