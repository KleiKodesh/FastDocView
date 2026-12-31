// 15,000 cells in Chromium: ms for each thing asked beside the caret in the last row
import { createRequire } from 'node:module'
const V=process.argv[4]      // the app's KitveiHakodesh/vue-frontend folder, absolute
const require = createRequire(V+'/package.json')
const esbuild = require('esbuild'), { chromium } = createRequire('/usr/')('playwright')
const out = await esbuild.build({ entryPoints: [V+'/src/features/notebooks/notebookDomText.ts'], bundle: true, write: false, format: 'iife', globalName: 'D', alias: { '@': V+'/src', '@fast-doc-view-paged': process.argv[2] } })
const browser = await chromium.launch(), page = await browser.newPage()
await page.setContent('<div id=r></div>')
await page.addScriptTag({ content: out.outputFiles[0].text })
console.log(await page.evaluate((HEAD) => {
  const r = document.getElementById('r')
  r.innerHTML = '<table>' + '<tr>' .concat('<td><p>ab<img data-place>cd</p></td>'.repeat(5), '</tr>').repeat(3000) + '</table>'
  if (HEAD) r.insertAdjacentHTML('afterbegin', '<table class="paged-repeated-header"><tr><td><p>h</p></td></tr></table>')
  const text = D.domText(r), p = [...r.querySelectorAll('p')].at(-2), node = p.lastChild, at = D.domOffset(r, node, 0)
  const ms = (f) => { f(); const t = performance.now(); for (let i = 0; i < 10; i++) f(); return +((performance.now() - t) / 10).toFixed(2) }
  return { domText: ms(() => D.domText(r)), domOffset: ms(() => D.domOffset(r, node, 0)), placesBefore: ms(() => D.placesBefore(r, node, 0)), placesAt: ms(() => D.placesAt(r, at, text)), stepOverThing: ms(() => D.stepOverThing(r, at, 0, true, text)),
    thingsNear: ms(() => D.thingsNear(r, text, at, (x) => x)), placeOverThing: ms(() => D.placeOverThing(r, node, 0, false)), placeCaret: ms(() => D.placeCaret(r, at, 1)), whole: ms(() => D.thingsInText(r)) }
}, !!process.argv[3]))
await browser.close()
