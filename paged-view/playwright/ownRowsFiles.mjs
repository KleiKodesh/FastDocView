/* Real files: every page that lays out only its own rows of a long table (pagedOwnRows.ts) drawn beside the same page with the whole table: each letter run, cell and line that closes the table at the same place, no other there.
 *   PAGED_VIEW_BROWSER=<chrome-headless-shell> node playwright/ownRowsFiles.mjs [--corpus <list>] [--shard i/n] [--only <part of a name>] [--walk] [--scale <n>: the screen's]
 * --walk: the pages as the reader sees them, gone to one after another, forward and back, in one opening with own rows and one without.
 * Prints DIFF <file> page <n>: ...; exit 1 where there is one, or a file (by its path in the repository) is not opened and compared. The DevServer has to be built (Release). About 10 minutes for the 931 in two shards. */
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { spawn } from 'node:child_process'
import path from 'node:path'
import fs from 'node:fs'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url)), repository = path.resolve(here, '../..'), argv = process.argv.slice(2)
const option = (name, other) => { const i = argv.indexOf(name); return i >= 0 ? argv[i + 1] : other }
const [shard, shards] = option('--shard', '0/1').split('/').map(Number), only = option('--only', ''), scale = Number(option('--scale', 1))
const files = fs.readFileSync(option('--corpus', path.join(here, 'layout-corpus.txt')), 'utf8').split(/\r?\n/).map(line => line.split('\t')[0]).filter((name, i) => name && name.includes(only) && (only || i % shards === shard))
const port = Number(process.env.PAGED_VIEW_DEMO_PORT ?? 6256) + shard, devUrl = `http://127.0.0.1:${port + 200}`
Object.assign(process.env, { FASTDOCVIEW_DEV_URL: devUrl, PAGED_VIEW_DEMO_PORT: String(port) })
const server = spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore', env: process.env })
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })

const compare = async isTold => {
  const view = window.__pagedViewTest.view(), wrong = [], body = document.createElement('div')
  body.style.cssText = 'position:absolute;left:0;top:0;visibility:hidden'
  document.getElementById('pages').append(body)
  const read = async entry => {
    const element = view.buildPage(entry, () => true, () => {}, true, one => body.append(one))
    await element.filled
    const page = element.querySelector('.paged-page-body'), area = page.getBoundingClientRect(), range = document.createRange(), found = [], walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT)
    const rests = [...page.querySelector('.paged-cut-rest')?.getClientRects() ?? []]
    const tell = (name, rects, isHead) => { for (const r of rects) if (r.width > 0 && r.height > 0 && r.left < area.right + 40 && r.right > area.left - 40 && r.bottom > area.top + 0.5 && r.top < area.bottom - 0.5 && (isHead || !rests.some(rest => rest.left < r.right && rest.right > r.left && r.bottom <= rest.top + 0.5)))
      found.push([name, r.left - area.left, Math.max(0, r.top - area.top), r.width, Math.min(area.bottom, r.bottom) - Math.max(area.top, r.top)]) }
    let n = 0
    for (let node = walker.nextNode(); node; node = walker.nextNode(), n++) { range.selectNodeContents(node); tell(`text ${n}`, range.getClientRects(), !!node.parentElement.closest('.paged-repeated-header')) }
    n = 0
    for (const cell of page.querySelectorAll('td, th')) tell(`cell ${n++}`, cell.getClientRects(), !!cell.closest('.paged-repeated-header'))
    n = 0
    for (const line of element.querySelectorAll('.paged-cut-lines > div')) tell(`line ${n++} ${line.style.borderTop}`, [new DOMRect(line.getBoundingClientRect().left, Math.min(area.bottom - 1, Math.max(area.top, line.getBoundingClientRect().top)), line.getBoundingClientRect().width, 1)], true)
    const left = element.querySelectorAll('.paged-row-elsewhere').length
    const boxes = isTold ? [...page.querySelectorAll('tr')].flatMap((row, i) => [...row.getClientRects()].filter(r => r.height > 0 && r.left < area.right && r.right > area.left).map(r => `${i}:${row.className}:${(r.top - area.top).toFixed(2)}+${r.height.toFixed(2)}`)) : []
    element.remove()
    return { found, left, boxes }
  }
  let own = 0, pages = 0
  for (let entry = 0; entry < view.strip.length; entry++) if (view.strip.isPage(entry)) {
    pages++
    const mine = await read(entry)
    if (mine.left === 0) continue
    own++
    view.shapeOf = () => undefined
    const whole = await read(entry)
    delete view.shapeOf
    const at = whole.found.findIndex((one, i) => !mine.found[i] || one.some((value, k) => k === 0 ? value !== mine.found[i][0] : Math.abs(value - mine.found[i][k]) > 0.05))
    if (at >= 0 || whole.found.length !== mine.found.length) wrong.push(`page ${pages}: ${mine.found.length} of ${whole.found.length}, ${JSON.stringify(mine.found[at < 0 ? whole.found.length : at])} is ${JSON.stringify(whole.found[at])}${isTold ? `\n   own   ${mine.boxes.slice(-8).join(' ')}\n   whole ${whole.boxes.slice(-8).join(' ')}` : ''}`)
  }
  body.remove()
  return { pages, own, wrong }
}

/** The words each page shows when gone to one after another, forward and back: where their own place is painted, not under something or cut off. */
const walk = async isWhole => {
  const view = window.__pagedViewTest.view(), told = []
  if (isWhole) view.shapeOf = () => undefined
  const count = view.totalPages(), order = Array.from({ length: count }, (_, i) => i + 1)
  let own = 0
  for (const number of [...order, ...order.reverse()]) {
    await window.__pagedViewTest.goToPage(number)
    for (let quiet = 0, before = '', tries = 0; quiet < 3 && tries < 100; tries++) {
      await new Promise(resolve => setTimeout(resolve, 15))
      const now = [...document.querySelectorAll('.paged-page')].map(one => `${one.className}${one.textContent.length}`).join()
      quiet = now === before && !/paged-page-loading/.test(now) ? quiet + 1 : 0
      before = now
    }
    const shown = [...document.querySelectorAll('.paged-page')].map(one => [one, one.getBoundingClientRect()]).filter(([, r]) => r.bottom > 0 && r.top < innerHeight).sort((a, b) => Math.abs(a[1].top) - Math.abs(b[1].top))[0]
    if (!shown) { told.push(['no page']); continue }
    const body = shown[0].querySelector('.paged-page-body'), area = body.getBoundingClientRect(), range = document.createRange(), walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), words = []
    if (shown[0].querySelector('.paged-row-elsewhere')) own++
    for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const word of node.data.matchAll(/\S+/g)) {
      range.setStart(node, word.index); range.setEnd(node, word.index + word[0].length)
      const r = range.getBoundingClientRect(), x = (r.left + r.right) / 2, y = (r.top + r.bottom) / 2
      if (r.width > 0 && x > area.left - 40 && x < area.right + 40 && y > area.top && y < area.bottom && document.elementFromPoint(x, y) === node.parentElement) words.push([word[0], r.left - area.left, r.top - area.top])
    }
    for (const line of shown[0].querySelectorAll('.paged-cut-lines > div')) { const r = line.getBoundingClientRect(); words.push([`line ${line.style.borderTop} ${r.width.toFixed(0)}`, r.left - area.left, r.top - area.top]) }
    told.push(words)
  }
  delete view.shapeOf
  return { told, own, count }
}

const isWalk = argv.includes('--walk')
let bad = 0, own = 0, opened = 0, refused = 0, untold = 0, isOver = false
try {
  await vite.listen()
  for (let tries = 0; tries < 100; tries++) { try { await fetch(devUrl); break } catch { await new Promise(resolve => setTimeout(resolve, 100)) } }
  const browser = await chromium.launch({ executablePath: process.env.PAGED_VIEW_BROWSER, args: ['--no-sandbox', ...(scale === 1 ? [] : [`--force-device-scale-factor=${scale}`, `--window-size=1000,${isWalk ? 1000 : 1300}`])] })
  const fresh = async () => { const page = await browser.newPage({ viewport: scale === 1 ? { width: 1000, height: isWalk ? 1000 : 1300 } : null }); await page.goto(vite.resolvedUrls.local[0]); return page }
  let page = await fresh()
  for (const file of files) {
    try {
      await page.evaluate(file => window.__pagedViewTest.open(file), path.join(repository, file))
      await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 60_000 })
      let told
      if (isWalk) {
        const open = async () => { await page.evaluate(file => window.__pagedViewTest.open(file), path.join(repository, file)); await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 60_000 }) }
        const mine = await page.evaluate(walk, false)
        await open()
        const whole = await page.evaluate(walk, true), wrong = []
        whole.told.forEach((words, i) => {
          const got = mine.told[i] ?? [], at = words.findIndex((one, k) => !got[k] || got[k][0] !== one[0] || Math.abs(got[k][1] - one[1]) > 0.1 || Math.abs(got[k][2] - one[2]) > 0.1)
          if (at >= 0 || got.length !== words.length) wrong.push(`${i < whole.count ? `page ${i + 1}` : `back on page ${2 * whole.count - i}`}: ${got.length} of ${words.length} words, ${JSON.stringify(got[at < 0 ? words.length : at])} is ${JSON.stringify(words[at])}`)
        })
        told = { own: mine.own, pages: 2 * mine.count, wrong }
      } else told = await page.evaluate(compare, only !== '')
      opened++
      own += told.own
      if (told.own > 0) console.log(`${told.wrong.length ? 'DIFF' : 'SAME'} ${file}: ${told.own} of ${told.pages} pages with rows left out${told.wrong.slice(0, 3).map(one => `\n  ${one}`).join('')}`)
      if (told.wrong.length) bad++
    } catch (error) { const isRefused = /FastDocViewOpenFailed:(corrupt|encrypted|unsupported)/.test(String(error)) && fs.existsSync(path.join(repository, file)); if (isRefused) refused++; else untold++; console.log(`${isRefused ? 'REFUSED' : 'UNTOLD'} ${file}: ${String(error).split('\n')[0].slice(0, 140)}`); await page.close().catch(() => {}); page = await fresh() }
  }
  await browser.close()
  isOver = true
} finally { server.kill(); await vite.close() }
console.log(`${files.length} files: ${opened} opened, ${refused} refused by the reader (broken files), ${untold} not told; ${own} pages with rows left out, ${bad} files with a page drawn otherwise`)
process.exit(bad || untold || opened === 0 || !isOver ? 1 : 0)
