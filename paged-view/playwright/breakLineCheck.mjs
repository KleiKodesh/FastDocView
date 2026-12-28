// A page that ends before a floating object's line (pagedFloats.ts breakLine, in columns moveOn): the line goes to the next page and nothing else changes. For every line of paragraphs in Hebrew (pointed too),
// joined letters, two directions and Latin, justified or not, at several widths: every letter before it stands where it stood, the line begins the next column at its own place, the text
// selected over the break has no line end more, the caret goes the same way, and removePageDrawing takes it off again.
//   node playwright/breakLineCheck.mjs        PAGED_VIEW_BROWSER: another browser's path
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const repository = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..')
const vite = await createServer({ configFile: path.join(repository, 'paged-view/demo/vite.config.ts'), logLevel: 'error' })
await vite.listen()
const source = name => `/@fs/${path.join(repository, 'paged-view/src', name).replaceAll('\\', '/').replace(/^\//, '')}`
const TEXTS = {
  hebrew: ['rtl', 'שלום לכל הקוראים את הספר הזה, ובו כמה פרקים ארוכים וקצרים; כל־אחד מהם עומד לעצמו, ואין צורך לקרוא אותם לפי הסדר שבו נכתבו. '.repeat(3)],
  pointed: ['rtl', 'שָׁלוֹם לְכָל הַקּוֹרְאִים אֶת הַסֵּפֶר הַזֶּה, וּבוֹ כַּמָּה פְּרָקִים אֲרֻכִּים וּקְצָרִים; כָּל־אֶחָד מֵהֶם עוֹמֵד לְעַצְמוֹ. '.repeat(3)],
  brackets: ['rtl', '(ספר) "חדש" [ובו] (כמה) "פרקים" - (ארוכים) וקצרים: (כל) [אחד] "מהם" (עומד) - לעצמו. '.repeat(4)],
  joined: ['rtl', 'هذا كتاب صغير فيه فصول كثيرة وكل فصل منها قائم بنفسه ولا حاجة إلى قراءتها على الترتيب. '.repeat(3)],
  mixed: ['rtl', 'בעמוד 12 של the second edition (1984) נאמר כי a line of text יכול להיגמר בכל מקום, גם אחרי 3,500 letters או לפניהם. '.repeat(3)],
  latin: ['ltr', 'A <b>line</b> of text may end any<i>where</i>, after a word-with-hyphens too, or 12 numbers, and עברית inside it. '.repeat(4)],
  'one long word': ['ltr', 'abcdefghijklmnopqrstuvwxyz'.repeat(12)],
}
const check = async ([flowUrl, floatsUrl, texts]) => {
  const { PAGED_FLOW_CSS, removePageDrawing } = await import(flowUrl), { fitPage } = await import(floatsUrl)
  const style = document.createElement('style')
  style.textContent = PAGED_FLOW_CSS
  document.head.append(style)
  const faults = [], pitch = 2000, height = 600
  let lines = 0
  for (const count of [1, 2]) for (const [name, [dir, html]] of Object.entries(texts)) for (const align of ['justify', 'start']) for (let width = 180; width < 420; width += 37) {
    const box = document.createElement('div')
    const page = count * width + (count - 1) * 30
    box.style.cssText = `position:absolute;left:0;top:0;width:${page}px;height:${height}px;column-width:${page}px;column-gap:${pitch - page}px;column-fill:auto;font:17px serif;orphans:1;widows:1`
    const make = () => {
      const block = `<div class="paged-block"><p dir="${dir}" style="margin:0;text-indent:20px;text-align:${align};overflow-wrap:anywhere${count > 1 ? ';white-space:pre-wrap' : ''}">${html}</p></div>`       // (as a document's paragraphs have it)
      box.innerHTML = count === 1 ? block : `<div class="paged-columns paged-columns-unbalanced" dir="${dir}" style="column-count:${count};column-gap:30px">${block}</div>`
      return box.querySelector('.paged-block')
    }
    document.body.append(box)
    const letters = block => {
      const found = [], walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
      let offset = 0
      for (let node = walker.nextNode(); node; node = walker.nextNode()) for (let i = 0; i < node.data.length; i++, offset++) {
        if (/[\s\p{M}]/u.test(node.data[i])) continue
        const range = document.createRange()
        range.setStart(node, i); range.setEnd(node, i + 1)
        const rect = range.getClientRects()[0]
        if (rect) found.push({ offset, left: rect.left, top: rect.top })
      }
      return found
    }
    const whole = letters(make()), starts = whole.filter((one, i) => i > 0 && one.top - whole[i - 1].top > 8)
    const selected = () => { const selection = getSelection(); selection.selectAllChildren(box); const text = selection.toString(); selection.removeAllRanges(); return text }
    /** The places the caret goes through, a letter at a time. */
    const steps = count => {
      const selection = getSelection(), first = document.createTreeWalker(box, NodeFilter.SHOW_TEXT).nextNode(), places = []
      selection.collapse(first, 0)
      for (let i = 0; i < count; i++) { selection.modify('move', 'forward', 'character'); const range = document.createRange(); range.setStart(first, 0); range.setEnd(selection.focusNode, selection.focusOffset); places.push(range.toString().length) }
      return places
    }
    const plain = selected(), route = width === 180 && align === 'start' ? steps(starts.at(-1).offset + 4) : null
    for (const start of starts) {
      const block = make(), own = block.innerHTML, at = `${name}, ${align}, ${width} px${count > 1 ? ', columns' : ''}, the line at ${start.offset}`
      lines++
      fitPage(box, height, { of: rect => Math.max(0, Math.floor((rect.left + 500) / pitch)), perPixel: 1 }, { block, offset: start.offset }, () => {})
      const now = letters(block), startTop = now.find(one => one.offset === start.offset).top
      const moved = now.findIndex((one, i) => one.offset !== whole[i].offset || (whole[i].offset < start.offset
        ? Math.abs(one.left - whole[i].left) > 0.1 || Math.abs(one.top - whole[i].top) > 0.1
        : one.left < pitch - 500 || (Math.abs(whole[i].top - start.top) < 8 && (Math.abs(one.left - pitch - whole[i].left) > 0.1 || Math.abs(one.top - startTop - whole[i].top + start.top) > 0.1))))
      if (moved >= 0) faults.push(`${at}: the letter at ${whole[moved].offset} was at ${whole[moved].left}, ${whole[moved].top} and is at ${now[moved].left}, ${now[moved].top}`)
      if (selected() !== plain) faults.push(`${at}: another text is selected`)
      if (route) { const now = steps(start.offset + 4), i = now.findIndex((place, i) => place !== route[i]); if (i >= 0) faults.push(`${at}: the caret goes to ${now.slice(Math.max(0, i - 1), i + 3)}, not ${route.slice(Math.max(0, i - 1), i + 3)}`) }
      removePageDrawing(box)
      if (block.innerHTML !== own) faults.push(`${at}: not taken off again`)
    }
    box.remove()
  }
  return { faults, lines }
}
const browser = await chromium.launch({ executablePath: process.env.PAGED_VIEW_BROWSER, args: ['--no-sandbox'] })
let failed = 1
try {
  const page = await browser.newPage()
  await page.goto(vite.resolvedUrls.local[0])
  const { faults, lines } = await page.evaluate(check, [source('pagedFlow.ts'), source('pagedFloats.ts'), TEXTS])
  for (const fault of faults.slice(0, 20)) console.log(`FAIL ${fault}`)
  failed = faults.length
  console.log(failed === 0 ? `ALL PASSED (${lines} lines)` : `${failed} FAILED of ${lines} lines`)
} finally { await browser.close(); await vite.close() }
process.exitCode = failed === 0 ? 0 : 1
