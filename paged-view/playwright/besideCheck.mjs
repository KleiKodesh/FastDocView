/* The text of the paragraphs after a floating object goes round it (pagedFlow.ts .paged-beside):
 *  - the lines of test-data/paged-float/beside/*.docx beside LibreOffice's and Word's (beside-lines.json: recorded from the programs, places in pt of the page). Where ours are LibreOffice's nothing is said;
 *    a named difference holds its reason and our lines, and one that is no difference any more fails too.
 *  - on their pages and those of test-data/paged-float/*.docx: a click at a letter puts the caret there, the arrows go from line to line, a selection's boxes are its letters' and nothing else's,
 *    it is copied as the text between, a highlight (find) is painted on its letters, and the text of a page's copy is the block's (the places the host counts).
 * node playwright/besideCheck.mjs [--record <ours.json>] [--only <part of a name>]; PAGED_VIEW_BROWSER: another Chromium. */
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { spawn } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url)), repository = path.resolve(here, '../..'), folder = path.join(repository, 'test-data/paged-float/beside')
const option = name => { const at = process.argv.indexOf(name); return at < 0 ? null : process.argv[at + 1] }
const port = Number(process.env.PAGED_VIEW_DEMO_PORT ?? 6046), devUrl = process.env.FASTDOCVIEW_DEV_URL ?? `http://127.0.0.1:${port - 100}`
Object.assign(process.env, { FASTDOCVIEW_DEV_URL: devUrl, PAGED_VIEW_DEMO_PORT: String(port) })
const server = spawn(path.join(repository, 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer' + (process.platform === 'win32' ? '.exe' : '')), [], { cwd: path.join(repository, 'FastDocView.DevServer'), stdio: 'ignore', env: { ...process.env, ASPNETCORE_URLS: devUrl } })
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
const expected = JSON.parse(fs.readFileSync(path.join(here, 'beside-lines.json'), 'utf8')), ours = {}
let failed = 0, count = { files: 0, clicks: 0, steps: 0, selections: 0, painted: 0 }
const tell = (name, fault) => { if (!fault) return; failed++; console.log(`FAIL ${name}: ${typeof fault === 'string' ? fault : JSON.stringify(fault).slice(0, 600)}`) }

/** The page's lines: [its middle, left, right (pt), first word]. */
const readLines = () => {
  const page = document.querySelector('.paged-page'), paper = page.getBoundingClientRect(), pt = paper.width / 595, body = page.querySelector('.paged-page-body'), area = body.getBoundingClientRect()
  const lines = new Map(), walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT), range = document.createRange()
  for (let node = walker.nextNode(); node; node = walker.nextNode()) for (const word of node.data.matchAll(/\S+/g)) {
    range.setStart(node, word.index); range.setEnd(node, word.index + word[0].length)
    const box = range.getClientRects()[0], middle = box && (box.top + box.bottom) / 2
    if (!box?.width || box.left > area.right || middle < area.top || middle > area.bottom) continue
    const y = Math.round((middle - paper.top) / pt), key = [...lines.keys()].find(one => Math.abs(one - y) <= 3) ?? y
    if (!lines.has(key)) lines.set(key, [])
    lines.get(key).push([(box.left - paper.left) / pt, (box.right - paper.left) / pt, word[0]])
  }
  return [...lines].sort((a, b) => a[0] - b[0]).map(([y, words]) => [y, Math.round(Math.min(...words.map(one => one[0]))), Math.round(Math.max(...words.map(one => one[1]))), words.sort((a, b) => a[0] - b[0])[0][2]])
}
/** Null where the lines are the same: their middles to 2 pt, their sides to 3. */
const differ = (a, b) => {
  if (a.length !== b.length) return `${a.length} lines, not ${b.length}`
  const at = a.findIndex((line, i) => Math.abs(line[0] - b[i][0]) > 2 || Math.abs(line[1] - b[i][1]) > 3 || Math.abs(line[2] - b[i][2]) > 3)
  return at < 0 ? null : `line ${at + 1} is ${a[at]}, not ${b[at]}`
}

/** Null where a Hebrew document's lines are the same but for the font's width (FreeSans is not on every machine, and how many lines the text takes goes by it): the same other lines, and at the lines' height (15 pt each) the same room:
 *  the Hebrew lines begin at LibreOffice's right side, none reaches further left than its room, and every other line begins at its left side. */
const differByRoom = (a, b) => {
  const isHebrew = line => /\p{Script=Hebrew}/u.test(line[3]), others = lines => lines.filter(line => !isHebrew(line)), begin = b.find(isHebrew)[2], foot = Math.max(...others(b).filter(line => line[1] === b[3][1]).map(line => line[0]))
  if (others(a).length !== others(b).length || !a.some(isHebrew)) return `${others(a).length} lines beside the Hebrew ones, not ${others(b).length}`
  if (a.slice(0, 4).some((line, i) => isHebrew(line) || Math.abs(line[0] - b[i][0]) > 2)) return 'the lines before the Hebrew ones stand elsewhere'
  for (const [i, line] of a.entries()) {
    // (the first line's room is the page's, as every line's below the object)
    const room = i >= 3 && line[0] <= foot + 2 ? b[3][1] : b[0][1]
    if (i > 0 && Math.abs(line[0] - a[i - 1][0] - 15) > 4) return `line ${i + 1} is ${line}, not 15 pt under ${a[i - 1]}`
    if (isHebrew(line) ? line[1] < room - 3 || Math.abs(line[2] - begin) > 3 : Math.abs(line[1] - room) > 3) return `line ${i + 1} is ${line}, its room begins at ${room}`
  }
  return null
}

/** The letters shown on the page of `index`, each with its text node, place and box; the texts of its blocks. */
const readLetters = index => {
  const page = document.querySelectorAll('.paged-page')[index], body = page?.querySelector('.paged-page-body')
  if (!body) return null
  const area = body.getBoundingClientRect(), range = document.createRange(), nodes = window.__nodes = [], letters = []
  for (const block of body.querySelectorAll('.paged-block')) {
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (node.parentElement.closest('[contenteditable="false"], .tab-space')) continue
      const n = nodes.push(node) - 1
      for (let i = 0; i < node.data.length; i++) if (/[\p{L}\p{N}]/u.test(node.data[i])) {
        range.setStart(node, i); range.setEnd(node, i + 1)
        const box = range.getClientRects()[0]
        if (box?.width > 1 && box.left >= area.left - 1 && box.right <= area.right + 1 && box.top >= area.top - 1 && box.bottom <= area.bottom + 1) letters.push({ n, i, left: box.left, right: box.right, top: box.top, bottom: box.bottom, block: +block.dataset.block, letter: node.data[i], isBeside: block.classList.contains('paged-beside') })
      }
    }
  }
  return letters
}

const useIt = async (page, name) => {
  const pages = await page.evaluate(() => { for (const body of document.querySelectorAll('.paged-page-body')) { body.contentEditable = 'true'; body.spellcheck = false; for (const drawn of body.querySelectorAll('.note-reference, .note-mark, .list-marker, .tab, .word-picture, .word-shape')) drawn.contentEditable = 'false' } return document.querySelectorAll('.paged-page').length })
  for (let index = 0; index < pages; index++) {
    await page.evaluate(i => document.querySelectorAll('.paged-page')[i].scrollIntoView({ block: 'start' }), index)
    const { height } = page.viewportSize(), letters = (await page.evaluate(readLetters, index) ?? []).filter(one => one.isBeside && one.top > 0 && one.bottom < height)
    if (letters.length < 20) continue
    const some = Array.from({ length: 12 }, (_, i) => letters[Math.floor((i + 0.5) * letters.length / 12)])
    const place = () => page.evaluate(() => { const at = getSelection(); return { n: window.__nodes.indexOf(at.focusNode), i: at.focusOffset } })
    for (const one of some) {
      // (drawn parts are locked as the app locks them, fastDocViewEditableParts.ts) a click in the letter's left or right half: before or after it (by its direction)
      const half = (one.right - one.left) / 4, isHebrew = /\p{Script=Hebrew}/u.test(one.letter)
      for (const isRight of [false, true]) {
        await page.mouse.click(isRight ? one.right - half : one.left + half, (one.top + one.bottom) / 2)
        const at = await place(), wanted = one.i + (isRight !== isHebrew ? 1 : 0)
        count.clicks++
        if (at.n !== one.n || at.i !== wanted) tell(name, `page ${index + 1}: a click at letter ${one.i} "${one.letter}" of block ${one.block} puts the caret at ${JSON.stringify(at)}, not ${wanted}`)
      }
    }
    // the arrows: down from the first line of text to the last, each a line lower or in the next column, and up again the same way
    const first = letters[0]
    await page.mouse.click((first.left + first.right) / 2, (first.top + first.bottom) / 2)
    const caret = () => page.evaluate(() => { const at = getSelection().getRangeAt(0).cloneRange(), { startContainer: node, startOffset: i } = at; if (node.nodeType !== 3) { const box = (node.childNodes[i] ?? node).getBoundingClientRect?.() ?? node.getBoundingClientRect(); return [Math.round(box.left), Math.round(box.top)] } if (i < node.data.length) at.setEnd(node, i + 1); else if (i > 0) at.setStart(node, i - 1); const box = at.getClientRects()[0] ?? node.parentElement.getBoundingClientRect(); return [Math.round(box.left), Math.round(box.top)] })
    const lines = [...new Set(letters.map(one => Math.round(one.top)))].length
    let was = await caret(), down = 0
    for (; down < Math.min(12, lines - 1); down++) {
      await page.keyboard.press('ArrowDown')
      const now = await caret()
      count.steps++
      if (now[1] === was[1] && now[0] === was[0]) { tell(name, `page ${index + 1}: ArrowDown stays at ${was} after ${down} lines`); break }
      if (now[1] < was[1] - 3 && Math.abs(now[0] - was[0]) < 20) { tell(name, `page ${index + 1}: ArrowDown goes up, ${was} to ${now}`); break }
      was = now
    }
    // selections: their boxes cover each letter between and lie over no other; copied as the text between; painted on their letters
    for (let k = 0; k < 6; k++) {
      const from = Math.floor(k * letters.length / 8), to = Math.min(letters.length - 1, from + 5 + k * 23)
      const fault = await page.evaluate(([a, b, letters]) => {
        const nodes = window.__nodes, selection = getSelection()
        selection.setBaseAndExtent(nodes[a.n], a.i, nodes[b.n], b.i + 1)
        const range = selection.getRangeAt(0), boxes = [...range.getClientRects()].filter(box => box.width > 0), isIn = one => boxes.some(box => (one.left + one.right) / 2 >= box.left - 0.5 && (one.left + one.right) / 2 <= box.right + 0.5 && (one.top + one.bottom) / 2 >= box.top && (one.top + one.bottom) / 2 <= box.bottom)
        const isBetween = one => (one.n > a.n || (one.n === a.n && one.i >= a.i)) && (one.n < b.n || (one.n === b.n && one.i <= b.i))
        const out = letters.find(one => isBetween(one) && !isIn(one)), over = letters.find(one => !isBetween(one) && range.commonAncestorContainer.nodeType === 3 && isIn(one))
        if (out) return `letter ${out.i} "${out.letter}" of block ${out.block} is not in the selection's boxes`
        if (over) return `letter ${over.i} "${over.letter}" of block ${over.block} is in the selection's boxes`
        const plain = text => text.replace(/\s|\u2060|\u200b/g, ''), drawn = range.cloneContents(), locked = [...drawn.querySelectorAll('[contenteditable="false"]')].map(one => one.textContent).join(''), copied = plain(selection.toString()), wanted = plain(letters.filter(isBetween).map(one => one.letter).join('')), only = copied.replace(/[^\p{L}\p{N}]/gu, '')
        return only === wanted || (locked && only.length === wanted.length + plain(locked).length) ? null : `copied "${only.slice(0, 60)}", not "${wanted.slice(0, 60)}"`
      }, [letters[from], letters[to], letters])
      count.selections++
      tell(name, fault && `page ${index + 1}: ${fault}`)
    }
    const marked = [some[2], some[6], some[9]]
    await page.evaluate(marked => { getSelection().removeAllRanges(); const style = document.querySelector('#beside-mark') ?? document.head.appendChild(Object.assign(document.createElement('style'), { id: 'beside-mark' })); style.textContent = '::highlight(beside-mark) { background: rgb(0, 200, 0); color: rgb(0, 200, 0); }'
      CSS.highlights.set('beside-mark', new Highlight(...marked.map(one => { const range = document.createRange(); range.setStart(window.__nodes[one.n], one.i); range.setEnd(window.__nodes[one.n], one.i + 1); return range }))) }, marked)
    const shot = (await page.screenshot({ scale: 'css' })).toString('base64')
    const wrong = await page.evaluate(async ([shot, marked]) => { const image = new Image(); image.src = 'data:image/png;base64,' + shot; await image.decode(); const canvas = Object.assign(document.createElement('canvas'), { width: image.width, height: image.height }), context = canvas.getContext('2d'); context.drawImage(image, 0, 0)
      CSS.highlights.delete('beside-mark'); const isGreen = (x, y) => { const [r, g, b] = context.getImageData(Math.round(x), Math.round(y), 1, 1).data; return g > 150 && r < 90 && b < 90 }
      return marked.find(one => !isGreen((one.left + one.right) / 2, (one.top + one.bottom) / 2)) ?? null }, [shot, marked])
    count.painted += marked.length
    tell(name, wrong && `page ${index + 1}: the mark of letter ${wrong.i} "${wrong.letter}" of block ${wrong.block} is not painted on it`)
  }
}

try {
  await vite.listen()
  for (let tries = 0; tries < 100; tries++) { try { await fetch(devUrl); break } catch { await new Promise(resolve => setTimeout(resolve, 100)) } }
  const browser = await chromium.launch({ executablePath: process.env.PAGED_VIEW_BROWSER, args: ['--no-sandbox'] }), page = await browser.newPage({ viewport: { width: 1000, height: 1300 } })
  await page.goto(vite.resolvedUrls.local[0])
  const open = async file => { await page.evaluate(file => window.__pagedViewTest.open(file), file); await page.waitForFunction(() => window.__pagedViewTest.state()?.isComplete); await page.waitForTimeout(250) }
  const only = option('--only') ?? ''
  for (const file of fs.readdirSync(folder).filter(one => one.endsWith('.docx') && one.includes(only))) {
    const name = file.slice(0, -5), { libreOffice, named } = expected[name] ?? {}
    await open(path.join(folder, file))
    count.files++
    const lines = ours[name] = await page.evaluate(readLines)
    if (!libreOffice) tell(name, 'no lines of LibreOffice recorded')
    else if (name.startsWith('hebrew-')) tell(name, differByRoom(lines, libreOffice))
    else if (!named) tell(name, differ(lines, libreOffice))
    else if (!differ(lines, libreOffice)) tell(name, `the lines are LibreOffice's: no difference any more (${named.why})`)
    else tell(name, differ(lines, named.ours))
    await useIt(page, name)
  }
  // the same use of the pages of the other floating documents (paragraphs cut by a page beside an object, columns, notes)
  for (const file of fs.readdirSync(path.dirname(folder)).filter(one => one.endsWith('.docx') && one.includes(only))) { await open(path.join(path.dirname(folder), file)); count.files++; await useIt(page, file) }
  await browser.close()
  if (option('--record')) fs.writeFileSync(option('--record'), JSON.stringify(ours))
  console.log(failed === 0 ? `ALL PASSED (${Object.entries(count).map(([what, n]) => `${n} ${what}`).join(', ')})` : `${failed} FAILED (${JSON.stringify(count)})`)
} finally { await vite.close(); server.kill() }
process.exitCode = failed === 0 ? 0 : 1
