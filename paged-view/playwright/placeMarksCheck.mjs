// The marks of places (DocxBlockHtmlRenderer.cs PlaceAttribute) move nothing on a page: a file laid out as the server draws it, and with the marks
// taken out of the server's answers, has the same page starts, and on every page the same characters at the same places.
//   node playwright/placeMarksCheck.mjs <file> [<file> ...]      (PAGED_CHROMIUM: another browser)
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { spawn } from 'node:child_process'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const repository = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..')
if (process.argv.length < 3) { console.error('placeMarksCheck.mjs <file> [<file> ...]: no file given'); process.exit(2) }
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const isUp = () => fetch(`${devUrl}/api/memory`).then(response => response.ok, () => false)
const devServer = await isUp() ? null : spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore', env: { ...process.env, FASTDOCVIEW_DEV_URL: devUrl } })
for (let i = 0; i < 100 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})
let faults = 0

/** Every character drawn on the pages in the DOM now: page, character, rectangle. */
const drawn = () => {
  const range = document.createRange(), pages = {}
  for (const page of document.querySelectorAll('.paged-page')) {
    const box = page.getBoundingClientRect(), walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT), found = []
    for (let node = walker.nextNode(); node; node = walker.nextNode())
      for (let i = 0; i < node.data.length; i++) {
        range.setStart(node, i); range.setEnd(node, i + 1)
        for (const r of range.getClientRects()) found.push(`${node.data.charCodeAt(i)}@${(r.left - box.left).toFixed(1)},${(r.top - box.top).toFixed(1)},${r.width.toFixed(1)}x${r.height.toFixed(1)}`)
      }
    pages[page.querySelector('[data-block]')?.dataset.block + ':' + found.length + ':' + (box.width | 0)] = found
  }
  return pages
}

/** The file laid out to its end: its page starts, and what each page draws. */
async function layOut(file, isMarked) {
  const page = await browser.newPage({ viewport: { width: 1200, height: 900 } })
  let marks = 0
  await page.route(/\/blocks\?/, async route => {
    const reply = await route.fetch(), text = await reply.text()
    const clean = value => typeof value === 'string' ? value.replace(/<\/?fdv-place>| data-place(?=>)/g, mark => { marks++; return isMarked ? mark : '' })
      : Array.isArray(value) ? value.map(clean) : value && typeof value === 'object' ? Object.fromEntries(Object.entries(value).map(([key, one]) => [key, clean(one)])) : value
    await route.fulfill({ response: reply, body: JSON.stringify(clean(JSON.parse(text))) })
  })
  await page.goto(vite.resolvedUrls.local[0] + '?marks')
  await page.evaluate(one => window.__pagedViewTest.open(one), file)
  let starts = '', still = 0
  for (let i = 0; i < 1200 && still < 12; i++) {
    await page.waitForTimeout(100)
    const now = JSON.stringify(await page.evaluate(() => window.__pagedViewTest.pageStarts()))
    still = now === starts ? still + 1 : 0
    starts = now
  }
  const count = JSON.parse(starts).length, pages = []
  for (let at = 1; at <= count; at++) {
    await page.evaluate(one => window.__pagedViewTest.goToPage(one), at)
    await page.waitForTimeout(60)
    pages.push(await page.evaluate(drawn))
  }
  await page.close()
  return { starts: JSON.parse(starts), pages: Object.assign({}, ...pages), marks }
}

for (const file of process.argv.slice(2)) {
  const marked = await layOut(path.resolve(file), true), without = await layOut(path.resolve(file), false)
  const moved = marked.starts.findIndex((start, i) => JSON.stringify(start) !== JSON.stringify(without.starts[i]))
  const [mine, other] = [marked.pages, without.pages].map(pages => new Set(Object.values(pages).map(page => page.join(' '))))
  const different = [...mine].filter(page => !other.has(page)), characters = Object.values(marked.pages).reduce((sum, page) => sum + page.length, 0)
  const isRight = marked.marks > 0 && moved < 0 && marked.starts.length === without.starts.length && different.length === 0
  if (!isRight) faults++
  console.log(`${isRight ? 'PASS' : 'FAIL'} ${path.basename(file)}: ${marked.marks} marks, ${marked.starts.length} pages (${without.starts.length} without), first start moved: ${moved}; ${mine.size} drawn pages, ${characters} rectangles, ${different.length} pages different`)
  if (different.length > 0) {
    const page = different[0].split(' '), near = [...other].map(one => one.split(' ')).sort((a, b) => Math.abs(a.length - page.length) - Math.abs(b.length - page.length))[0]
    const at = page.findIndex((one, i) => one !== near[i])
    console.log('   ', page.slice(Math.max(0, at - 3), at + 4).join('  '), '\n   ', near.slice(Math.max(0, at - 3), at + 4).join('  '))
  }
}
await browser.close()
await vite.close()
devServer?.kill()
process.exit(faults > 0 ? 1 : 0)
