// An object wider than its column with its margins, a low one at the other side under it, less than a line left there: Chromium lays columns out without end, and the tab never answers again (pagedFloats.ts keepInColumn).
// test-data/object-loop: a flat line, a bar and a picture 12 px high, a picture wider than the column; .docx, and what LibreOffice 24.2 writes of them as .doc and .rtf. And bare shapes in a column of 400 by 600 px.
// The time limit is here, outside the page: one that hangs costs its browser.   node playwright/objectLoopCheck.mjs [--bare: the shapes without keepInColumn, which ones hang]
import { chromium } from 'playwright'
import './endless.mjs'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import http from 'node:http'
import { createServer } from 'vite'

const repository = path.join(path.dirname(fileURLToPath(import.meta.url)), '../..'), folder = path.join(repository, 'test-data/object-loop'), isBare = process.argv.includes('--bare')
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', channel = process.env.PAGED_VIEW_BROWSER, LIMIT = isBare ? 4_000 : 15_000
const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(repository, `FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer${process.platform === 'win32' ? '.exe' : ''}`), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore', env: { ...process.env, FASTDOCVIEW_DEV_URL: devUrl } })
  for (let i = 0; i < 150 && !(await isUp()); i++) await new Promise(resolve => setTimeout(resolve, 200))
}
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const url = vite.resolvedUrls.local[0], source = '/@fs/' + path.join(repository, 'paged-view/src/pagedFloats.ts').replace(/\\/g, '/').replace(/^\//, '')
let server = null, browser = null, failures = 0
/** What `work` tells of a page of its own, or null: it did not answer in time, and its browser was ended. */
const within = async work => {
  if (!browser) { server = await chromium.launchServer(channel ? { executablePath: channel, args: ['--no-sandbox', '--headless=new'] } : {}); browser = await chromium.connect(server.wsEndpoint()) }
  const page = await browser.newPage({ viewport: { width: 1000, height: 4600 } })
  await page.goto(url)
  let clock
  const told = await Promise.race([work(page).catch(error => ({ error: String(error).slice(0, 200) })), new Promise(resolve => { clock = setTimeout(() => resolve(null), LIMIT) })])
  clearTimeout(clock)
  if (told === null) { await server.kill(); browser = null } else await page.close()
  return told
}
const tell = (name, wrong) => { if (wrong) failures++; console.log(`${wrong ? 'FAIL' : 'PASS'}  ${name}${wrong ? ` ${wrong}` : ''}`) }

const float = (side, width, height, margin = '0') => `<span style="float:${side};width:${width}px;height:${height}px;margin:${margin}"></span>`, WIDE = '0 3px 0 13px', BACK = '0 13px 0 3px', words = 'words here'
// (as WordDocumentHtmlStylesheet.cs and WordPictureHtml.cs have them: drawn no wider than what they stand in)
const LIBRARY = '.text-box{display:inline-block;vertical-align:top;max-width:100%}.word-picture{max-width:100%;height:auto;box-sizing:border-box}'
const picture = (side, width, height, margin) => `<img class="word-picture" style="float:${side};width:${width}px;height:${height}px;margin:${margin}">`, box = (side, width, height, margin) => `<span class="text-box" style="box-sizing:border-box;float:${side};width:${width}px;height:${height}px;margin:${margin};padding:3px 9px;border:1pt solid"></span>`
const growing = (side, width, height, margin) => `<span class="text-box" style="box-sizing:border-box;float:${side};width:fit-content;max-width:100%;min-width:${width}px;height:${height}px;margin:${margin};padding:3px 9px;border:0">text</span>`
const shapes = {
  'a picture wider than the column': picture('left', 426, 590, WIDE) + float('right', 300, 0) + words, 'a text box wider than the column': box('left', 426, 590, WIDE) + float('right', 300, 0) + words, 'a picture wider than the column, a host without the sheet': `<img class="word-picture" style="box-sizing:border-box;float:left;width:500px;height:590px;margin:${WIDE}">` + float('right', 300, 0) + words, 'a box that grows, at least wider than the column': growing('left', 426, 590, WIDE) + float('right', 300, 0) + words,
  'no height, the first to the foot': float('left', 400, 600, WIDE) + float('right', 300, 0) + words, 'no height, 10 px above it': float('left', 400, 590, WIDE) + float('right', 300, 0) + words,
  'a height that rounds to none': float('left', 400, 600, WIDE) + float('right', 300, 0.01) + words, 'higher than the column': float('left', 400, 900, WIDE) + float('right', 300, 0) + words,
  'a margin as high as the object, upwards': float('left', 400, 600, WIDE) + float('right', 300, 10, '-10px 0 0') + words, 'more than that': float('left', 400, 600, WIDE) + float('right', 300, 10, '-20px 0 0') + words,
  'a line break alone': float('left', 400, 600, WIDE) + float('right', 300, 0) + '<br>', 'a margin at the text side alone': float('left', 400, 600, '0 3px 0 0') + float('right', 300, 0) + words,
  'moved from its side': float('left', 400, 600, '0 0 0 13px') + float('right', 300, 0) + words, 'itself wider than the column': float('left', 500, 600) + float('right', 300, 0) + words,
  '15 px high': float('left', 400, 580, WIDE) + float('right', 300, 15) + words, '15 px high and narrow': float('left', 400, 580, WIDE) + float('right', 50, 15) + words, 'the other way round': float('right', 400, 580, BACK) + float('left', 300, 15) + words,
  'the other way round, no height': float('right', 400, 600, BACK) + float('left', 300, 0) + words, 'large letters': `${float('left', 400, 540, WIDE)}${float('right', 200, 40)}<span style="font-size:48px;line-height:72px">big</span>`,
  'a high picture in the line': `${float('left', 400, 300, WIDE)}${float('right', 200, 10)}<span style="display:inline-block;width:20px;height:350px"></span>`
}
try {
  for (const isRtl of [false, true]) for (const [name, html] of Object.entries(shapes)) {
    const told = await within(page => page.evaluate(async ([html, isRtl, isBare, source, LIBRARY]) => {
      if (!/width:500px;height:590px/.test(html)) document.head.append(Object.assign(document.createElement('style'), { textContent: LIBRARY }))
      const { keepInColumn } = await import(source), column = document.createElement('div'), whole = document.createElement('div')
      column.style.cssText = 'position:absolute;left:0;top:0;width:400px;height:600px;column-width:400px;column-fill:auto;column-gap:50px'; whole.style.cssText = 'position:absolute;left:0;top:0;width:400px'
      for (const box of [whole, column]) { box.innerHTML = `<div class="paged-block"><p dir="${isRtl ? 'rtl' : 'ltr'}" style="margin:0;font:16px/24px Arial">${html}</p></div>`; if (box === column && !isBare) keepInColumn(box.firstElementChild); document.body.append(box) }
      const left = box => box.querySelector('[style*="float:"]').getClientRects()[0].left
      return { left: left(column), wanted: left(whole) }
    }, [html, isRtl, isBare, source, LIBRARY]))
    tell(`${name}${isRtl ? ', right to left' : ''}`, told === null ? 'the page never answers' : told.error ?? (Math.abs(told.left - told.wanted) > 0.1 ? `the first object stands at ${told.left}, not at ${told.wanted}` : null))
  }
  if (!isBare) {
    // (where a cell of automatic width asks how wide its content is, 100% is nothing: the margin has to be its own then)
    const cells = await within(page => page.evaluate(async source => {
      const { keepInColumn, giveMarginsBack } = await import(source), wrong = []
      for (const [width, text] of [[600, ''], [600, 'word'], [200, 'word'], [600, 'many words that fill the cell and go on over its whole width and further on to a second line'], [100, 'word']]) {
        const box = document.createElement('div')
        box.style.width = `${width}px`
        box.innerHTML = `<div class="paged-block"><table><tr><td><p style="margin:0"><span style="float:left;width:150px;height:20px;margin:0 9px 0 4px"></span>${text}</p></td><td>other words there</td></tr></table></div>`
        document.body.append(box)
        const html = box.innerHTML, widths = () => [...box.querySelectorAll('td')].map(cell => Math.round(cell.getBoundingClientRect().width * 10) / 10).join(), own = widths()
        keepInColumn(box.firstElementChild)
        if (widths() !== own) wrong.push(`${width} px: ${widths()}, not ${own}`)
        giveMarginsBack(box)
        if (box.innerHTML !== html) wrong.push(`${width} px: not given back`)
        box.remove()
      }
      return { wrong }
    }, source))
    tell('a cell of automatic width keeps it, and an edited page gets the margins back', cells === null ? 'the page never answers' : cells.error ?? (cells.wrong.join('; ') || null))
    // one object alone never froze: every word, and the object, stands where it does without keepInColumn. Counted by the width it states, words began under the edge of one wider than its column
    for (const [name, object] of Object.entries({ 'a picture': picture, 'a text box': box, 'a box that grows': growing })) {
      const places = await within(page => page.evaluate(async ([htmls, source, LIBRARY]) => {
        const { keepInColumn } = await import(source), wrong = []
        document.head.append(Object.assign(document.createElement('style'), { textContent: LIBRARY }))
        let told = 0
        for (const [what, html] of htmls) for (const [where, style, before, after] of [['a column', 'width:400px;height:600px;column-width:400px;column-gap:50px', '', ''], ['columns of text', 'width:850px;height:600px;column-count:2;column-gap:50px', '', ''],
          ['a cell', 'width:800px', '<table style="table-layout:fixed;width:800px"><tr><td style="padding:0;width:400px">', '</td><td>b</td></tr></table>'], ['a cell of automatic width', 'width:600px', '<table><tr><td>', '</td><td>other words there</td></tr></table>']]) {
          const box = document.createElement('div')
          box.style.cssText = `position:absolute;left:0;top:0;column-fill:auto;${style}`
          box.innerHTML = `<div class="paged-block">${before}<p style="margin:0;font:16px/24px Arial">${html}</p>${after}</div>`
          document.body.append(box)
          const places = () => { const range = document.createRange(); return [...box.querySelectorAll('p')].flatMap(p => [...p.childNodes].flatMap(node => { range.selectNode(node); return [...range.getClientRects()].map(at => [at.left, at.top, at.right, at.bottom].map(one => Math.round(one)).join()) })).join(' ') }
          const own = places()
          keepInColumn(box.firstElementChild)
          told++
          if (places() !== own) wrong.push(`${where}, ${what}`)
          box.remove()
        }
        return { wrong, told }
      }, [['left', 'right'].flatMap(side => [300, 380, 395, 400, 426, 560].flatMap(width => ['0', side === 'left' ? '0 12px 0 0' : '0 0 0 12px', '5px 12px 5px 12px'].flatMap(margin => [150, 590].map(height => [`${side} ${width} x ${height}, margin ${margin}`, object(side, width, height, margin) + 'words '.repeat(120)])))), source, LIBRARY]))
      tell(`${name} alone: its words stand as without it`, places === null ? 'the page never answers' : places.error ?? (places.wrong.length ? `${places.wrong.length} of ${places.told}: ${places.wrong.slice(0, 3).join('; ')}` : null))
    }
    for (const file of fs.readdirSync(folder).sort()) {
      const told = await within(async page => {
        await page.evaluate(file => window.__pagedViewTest.open(file), path.join(folder, file))
        await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete)
        return page.evaluate(async () => { await new Promise(resolve => setTimeout(resolve, 300)); const words = [...document.querySelectorAll('.paged-page-body')].flatMap(body => { const area = body.getBoundingClientRect(), walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), found = []
          for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const match of node.data.matchAll(/w\d/g)) { const range = document.createRange(); range.setStart(node, match.index); range.setEnd(node, match.index + 2); const at = range.getBoundingClientRect(); if (at.width > 0 && at.left < area.right && at.left >= area.left && at.top >= area.top - 1 && at.top < area.bottom) found.push(match[0]) } return found })
          return { words: words.join(' '), pages: document.querySelectorAll('.paged-page').length } })
      })
      tell(file, told === null ? 'the page never answers' : told.error ?? (told.words !== 'w1 w2 w3 w4' ? `the words seen: ${told.words}, on ${told.pages} pages` : null))
    }
  }
} finally {
  await server?.kill()
  await vite.close()
  devServer?.kill()
}
process.exit(failures === 0 ? 0 : 1)
