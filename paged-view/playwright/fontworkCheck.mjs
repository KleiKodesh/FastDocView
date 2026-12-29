// Text effects (WordArt) stand where Word prints them, their line is round the bent letters, and each is laid out once: scripts/make-fontwork-cases.py.
//   node playwright/fontworkCheck.mjs <the .docx, or the .doc Word saved of it>        (a DevServer is up)
import { chromium } from 'playwright'
import './endless.mjs'
import { createServer } from 'vite'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
const here = path.dirname(fileURLToPath(import.meta.url)), file = path.resolve(process.argv[2]), isDocx = file.endsWith('.docx')
// Word's print (2026-12-28, scripts/word-stamp-probe.ps1), in points from the shape's top left corner (300 x 100 pt): left, top, right, bottom of the letters; per line for the
// ones on a path. The font there was Arial, here Liberation Sans may stand in, as wide but with lower capitals: tops are held only where the letters fill the shape.
// A line's place is its baseline (page 3: the capitals' height below their top, for its g hangs lower).
// LibreOffice's, and ours, on purpose: trimmed lines are one em apart (Word: the font's line height), which moves only the lines between the first and the last.
const WORD = {
  1: { box: [3, null, 299.5, 100] }, 2: { box: [0, 0, 300, 100] }, 3: { lines: [[3, 10.5]] }, 4: { box: [9, null, 294.5, 80] }, 5: { box: [0, 0, 300, 100] }, 6: { box: [-0.5, null, 288, 79] },
  7: { box: [0, 0, 300, 100] }, 8: { box: [1.5, null, 298.5, null] }, 9: { box: [0, 0, 300, 100] }, 10: { box: [4.5, null, 297, 90.5] }, 11: { box: [0, 0, 300, 100] },
  12: { lines: [[4.5, 16.3], [33, 116.3]] }, 13: { box: [4.5, null, 297, 93.5] }, 14: { box: [0, 0, 300, 100] }, 15: { lines: [[4.5, -15.2], [33, 47.3], [66, 116]] }, 16: { box: [0, 0, 300, 100], line: true },
}
const server = await createServer({ configFile: path.join(here, '../demo/vite.config.ts'), root: path.join(here, '../demo'), logLevel: 'error' })
await server.listen()
const browser = await chromium.launch(process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM } : {})
const page = await browser.newPage({ viewport: { width: 1000, height: 1300 } })
let failed = 0
const check = (ok, what) => { if (!ok) failed++; console.log(`${ok ? 'ok  ' : 'FAIL'} ${what}`) }
page.on('pageerror', (error) => check(false, error.message))
await page.goto(server.resolvedUrls.local[0])
await page.evaluate((f) => window.__pagedViewTest.open(f), file)
await page.evaluate(() => window.__pagedViewTest.setZoom(1))
for (let i = 0; i < 400 && !(await page.evaluate(() => window.__pagedViewTest.state()?.isComplete)); i++) await page.waitForTimeout(25)
const shapeOf = async (number) => {
  await page.evaluate((k) => window.__pagedViewTest.goToPage(k), number)
  await page.waitForTimeout(250)
  return page.evaluate((k) => {
    const paper = [...document.querySelectorAll('.paged-page')].find((p) => parseInt(p.dataset.number) === k), group = paper?.querySelector('g[data-fontwork-shape]')
    if (!group) return null
    const letters = group.querySelector('.fontwork-letters'), at = (r) => [r.x, r.y, r.x + r.width, r.y + r.height]
    return {
      box: letters && at(letters.getBBox()), stroke: letters?.getAttribute('stroke'), width: letters?.getAttribute('stroke-width'), isLaidOut: group.hasAttribute('data-fontwork-done'),
      lines: [...group.querySelectorAll('text[data-fontwork="single"]')].map((t) => { const p = t.getStartPositionOfChar(0); return { x: p.x, y: p.y, size: Number(t.getAttribute('font-size')), turn: t.getRotationOfChar(0) } }),
      hidden: [...group.querySelectorAll('text[data-fontwork="pair"]')].every((t) => t.getAttribute('fill-opacity') === '0'),
    }
  }, number)
}
for (const [number, word] of Object.entries(WORD)) {
  const ours = await shapeOf(Number(number))
  if (!ours) { check(false, `page ${number}: no text effect`); continue }
  if (word.box) {
    const off = word.box.map((v, i) => (v === null || !ours.box ? 0 : ours.box[i] - v))
    check(ours.box && ours.hidden && off.every((d) => Math.abs(d) <= 2), `page ${number}: letters ${ours.box?.map((v) => v.toFixed(1))}, Word ${word.box}`)
  } else {
    // where a line's first letter begins: its side bearing is in Word's print, so only the baseline is compared to a point, the side to a letter's bearing
    const wrong = word.lines.length !== ours.lines.length || word.lines.some(([x, y], i) => Math.abs(ours.lines[i].y - y) > 1.2 || ours.lines[i].x - x > 0.5 || ours.lines[i].x - x < -6)
    check(!wrong, `page ${number}: lines begin at ${ours.lines.map((l) => `${l.x.toFixed(1)} ${l.y.toFixed(1)}`).join(', ')}, Word ${word.lines.join(' ')}`)
  }
  if (word.line) check(ours.stroke && ours.stroke !== 'none' && Math.abs(Number(ours.width) - 2) < 0.1, `page ${number}: a line of ${ours.width} pt round the letters`)
  else check(!ours.stroke, `page ${number}: no line round the letters`)
}
if (isDocx) {      // (Word saves an arch in the text as a shape of its own in .doc; LibreOffice and we draw that whole ellipse)
  const one = await shapeOf(17), two = await shapeOf(19)
  check(one?.lines.length === 1 && one.lines[0].turn < -30, 'an arch turns its letters along it')
  // two lines on one outline: one half a line outside it, one inside, at one size
  const middle = await page.evaluate(() => { const t = [...document.querySelectorAll('.paged-page g[data-fontwork-shape] text[data-fontwork-lines="2"][data-fontwork="single"]')].slice(-2); return t.map((e) => e.getStartPositionOfChar(Math.floor(e.getNumberOfChars() / 2)).y) })
  check(two?.lines.length === 2 && middle[1] - middle[0] > two.lines[0].size && middle[1] - middle[0] < 1.3 * two.lines[0].size, `two lines on an arch are a line apart (${(middle[1] - middle[0]).toFixed(1)} of ${two?.lines[0].size.toFixed(1)} pt)`)
}
// laid out once: scrolling does not make the letters again
await shapeOf(2)
await page.evaluate(() => { for (const letters of document.querySelectorAll('.fontwork-letters')) letters.isFirst = true; window.asked = 0; const get = HTMLCanvasElement.prototype.getContext; HTMLCanvasElement.prototype.getContext = function (...a) { window.asked++; return get.apply(this, a) } })
await page.mouse.move(500, 600)
await page.mouse.wheel(0, 60)
await page.waitForTimeout(300)
check(await page.evaluate(() => window.asked === 0 && [...document.querySelectorAll('.fontwork-letters')].some((letters) => letters.isFirst)), 'nothing is laid out again while the page scrolls')
await browser.close()
await server.close()
console.log(failed ? `${failed} FAILED` : 'all as Word')
process.exit(failed ? 1 : 0)
