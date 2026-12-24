// The page of chosen texts in our layout against Word's own (test-data/paged-tables/word-pages.txt, read from word-pdf.yml).
//   node playwright/wordPagesCheck.mjs [<word pages file>]
// Without a file: that one, and soffice's pages: test-data/paged-notes/libreoffice-pages.txt (where a note is cut), test-data/paged-tables/libreoffice-pages.txt, test-data/paged-headers/libreoffice-pages.txt.
// A line of the file: <fixture beside it> TAB <case> TAB <kind><n>:<page> ... TAB [ours <kind><n>:<page> ... TAB <reason>], the pages counted from the case's
// first text (so one wrong case does not move the ones after it). A text is the paragraph "<case> <kind> <n>" of the fixture (or a line of
// it, after a w:br); the case (document) with the one text pages0 is the document's page count. SAME / DIFF per case; exit 1 on a DIFF. A case where ours is known to differ gives our own pages beside
// Word's and why: exactly those pages are asked for, so any other answer (Word's too: take them out then) is a failure as well.
import { chromium } from 'playwright'
import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import path from 'node:path'
import fs from 'node:fs'
import http from 'node:http'
import { createServer } from 'vite'

const here = path.dirname(fileURLToPath(import.meta.url))
const repository = path.resolve(here, '../..')
const wordPages = path.join(repository, 'test-data/paged-tables/word-pages.txt')
const pagesFiles = process.argv[2] ? [path.resolve(process.argv[2])] : [wordPages, ...['paged-notes', 'paged-tables', 'paged-headers'].map(folder => path.join(repository, `test-data/${folder}/libreoffice-pages.txt`))]
const devUrl = process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188'
const cases = pagesFiles.flatMap(pagesFile => fs.readFileSync(pagesFile, 'utf8').split(/\r?\n/).filter(line => line && !line.startsWith('#')).map(line => {
  const [name0, name, pages, pinned, reason] = line.split('\t'), file = path.join(path.dirname(pagesFile), name0)
  if (pinned !== undefined && !(pinned.startsWith('ours ') && reason)) throw new Error(`${pagesFile}: ${file} ${name}: our pages (ours ...) and the reason are both needed`)
  return { file, name, pinned: pinned?.slice(5), reason, texts: pages.split(' ').map(text => { const [, kind, n, page] = /^([a-z]+)(\d+):(\d+)$/.exec(text); return { kind, n: Number(n), page: Number(page) } }) }
}))

const isUp = () => new Promise(resolve => {
  const request = http.get(`${devUrl}/api/memory`, response => { response.resume(); resolve(response.statusCode === 200) })
  request.on('error', () => resolve(false)); request.setTimeout(500, () => { request.destroy(); resolve(false) })
})
let devServer = null
if (!(await isUp())) {
  devServer = spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore' })
  for (let i = 0; i < 150 && !(await isUp()); i++) await new Promise(r => setTimeout(r, 200))
}
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
// PAGED_VIEW_BROWSER: a browser channel (msedge: the app's WebView2 engine). The Playwright 131 headless shell cuts every table straight
// through its rows, as it cuts a picture; full Chrome and Edge move the row (and keep its rows together), so the shell cannot answer this
const channel = process.env.PAGED_VIEW_BROWSER ?? 'msedge'
const browser = await chromium.launch(channel.includes('/') ? { executablePath: channel, args: ['--no-sandbox'] } : { channel })
console.log(`browser ${channel} ${browser.version()}`)
let failures = 0
try {
  // the dashed rule of a page break before is the flow view's (WordDocumentHtmlStylesheet.cs): shown there, never on a page
  {
    const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
    await page.goto(vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`)
    await page.evaluate(f => window.__pagedViewTest.open(f), path.join(path.dirname(wordPages), 'break-mark-v2.docx'))
    await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 120_000 })
    const rules = await page.evaluate(async () => {
      const number = window.__pagedViewTest.pageStarts().length
      const flow = document.createElement('div')
      flow.className = 'word-document'
      flow.innerHTML = '<p data-page-break-before="">text</p>'
      document.body.append(flow)
      const ruleOf = paragraph => { const style = getComputedStyle(paragraph, '::before'); return style.display === 'none' || style.content === 'none' ? 'none' : style.borderTopStyle }
      const inFlow = ruleOf(flow.firstElementChild)
      flow.remove()
      const onPages = new Set()
      for (let n = 1; n <= number; n++) {
        await window.__pagedViewTest.goToPage(n)
        await new Promise(resolve => setTimeout(resolve, 100))
        for (const paragraph of document.querySelectorAll('.paged-page [data-page-break-before]')) onPages.add(ruleOf(paragraph))
      }
      return { inFlow, onPages: [...onPages].join() }
    })
    await page.close()
    const isRight = rules.inFlow === 'dashed' && rules.onPages === 'none'
    if (!isRight) failures++
    console.log(`${isRight ? 'SAME' : 'DIFF'} the dashed rule of a page break before: ${rules.inFlow} in the flow view, ${rules.onPages} on the pages`)
  }
  // the line between a page style's own columns runs down the whole page body (paintfrm.cxx SwLayoutFrame::PaintColLines)
  {
    const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
    await page.goto(vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`)
    await page.evaluate(f => window.__pagedViewTest.open(f), path.join(path.dirname(wordPages), 'page-columns-line-v1.fodt'))
    await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete, null, { timeout: 120_000 })
    const { line, body, own } = await page.evaluate(() => {
      const columns = document.querySelector('.paged-page-body > .paged-columns'), style = getComputedStyle(columns, '::before')
      return { line: style.backgroundImage.startsWith('linear-gradient') && style.backgroundSize === '1px 100%' ? parseFloat(style.height) : 0, body: columns.parentElement.clientHeight, own: getComputedStyle(columns).backgroundSize }
    })
    await page.close()
    const isRight = body > 0 && Math.abs(line - body) < 1 && own === '0px 0px'
    if (!isRight) failures++
    console.log(`${isRight ? 'SAME' : 'DIFF'} the line between a page style's columns: ${line} px of the page body's ${body}`)
  }
  for (const file of new Set(cases.map(one => one.file))) {
    const page = await browser.newPage({ viewport: { width: 1000, height: 700 } })
    await page.goto(vite.resolvedUrls?.local[0] ?? `http://127.0.0.1:${vite.config.server.port}/`)
    await page.evaluate(f => window.__pagedViewTest.open(f), file)
    await page.waitForFunction(() => { const state = window.__pagedViewTest.state(); if (state?.lastError || state?.isStalled) throw new Error(state.lastError ?? 'stalled'); return state?.isComplete }, null, { timeout: 120_000 })
    // every paragraph's place (block, text offset in it), and the page starts: a text is on the last page that starts at or before it
    const places = await page.evaluate(async () => {
      const starts = window.__pagedViewTest.pageStarts(), places = {}
      const blocks = []
      // the server gives at most 500 blocks at a time (a table of a .doc / .rtf is a block a row)
      for (let more = null; !more || more.length > 0; blocks.push(...more))
        more = await (await fetch(`/api/documents/${window.__pagedViewTest.documentId()}/blocks?first=${blocks.length}&count=500`)).json()
      for (const { index, html } of blocks) {
        const root = document.createElement('div')
        root.innerHTML = html
        const range = document.createRange()
        range.setStart(root, 0)
        const textBefore = element => { range.setEndBefore(element); return range.toString().length }
        // (a start where no text begins is a fraction between the text offsets on its two sides: pagedFlow.ts placeOffset)
        const offsetOf = start => start.offset < 0.5 ? 0 : Math.ceil(start.offset)
        for (const paragraph of root.querySelectorAll('p')) {
          const offset = textBefore(paragraph)
          const isBefore = start => start.block < index || (start.block === index && offsetOf(start) <= offset)
          const page = starts.filter(isBefore).length
          places[paragraph.textContent.trim()] ??= page
          // without its note marks
          const plain = paragraph.cloneNode(true); for (const mark of plain.querySelectorAll('.note-reference')) mark.remove()
          places[plain.textContent.trim()] ??= page
          // a paragraph of several lines (w:br): each line, without its note marks
          const breaks = [...paragraph.querySelectorAll('br')]
          for (let at = 0; at <= breaks.length && breaks.length > 0; at++) {
            const line = document.createRange()
            line.selectNodeContents(paragraph)
            if (at > 0) line.setStartAfter(breaks[at - 1])
            if (breaks[at]) line.setEndBefore(breaks[at])
            range.setEnd(line.startContainer, line.startOffset)
            const lineOffset = range.toString().length
            const content = line.cloneContents(); for (const mark of content.querySelectorAll('.note-reference')) mark.remove()
            places[content.textContent.trim()] ??= starts.filter(start => start.block < index || (start.block === index && offsetOf(start) <= lineOffset)).length
          }
        }
      }
      places['(document)'] = window.__pagedViewTest.pageInfo().total
      return places
    })
    await page.close()
    for (const { name, texts, pinned, reason } of cases.filter(one => one.file === file)) {
      const pages = texts.map(({ kind, n }) => places[`${name} ${kind} ${n}`] ?? places[`${name} ${kind} ${n} line 0`] ?? places[`${name} ${kind}`] ?? (name === '(document)' ? places[name] : undefined))
      if (pages.includes(undefined)) { failures++; console.log(`DIFF ${path.basename(file)} ${name}: a text of the list is not in the document`); continue }
      const from = name === '(document)' ? 0 : pages[0]
      const ours = texts.map((text, i) => `${text.kind}${text.n}:${pages[i] - from}`).join(' ')
      const word = texts.map(text => `${text.kind}${text.n}:${text.page}`).join(' ')
      const isSame = ours === word
      const isAsExpected = pinned === undefined ? isSame : ours === pinned && !isSame
      if (!isAsExpected) failures++
      const verdict = isAsExpected ? (isSame ? 'SAME' : 'PINNED') : 'DIFF'
      console.log(`${verdict} ${path.basename(file)} ${name}: Word ${word}${isSame ? '' : `, ours ${ours}`}${pinned === undefined ? '' : isAsExpected ? ` - ${reason}` : `, listed as ours ${pinned}`}`)
    }
  }
} finally {
  await browser.close(); await vite.close(); devServer?.kill()
}
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exitCode = failures === 0 ? 0 : 1
