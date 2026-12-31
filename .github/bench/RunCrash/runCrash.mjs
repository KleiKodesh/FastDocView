// Which browsers die when the place of the first letter of a run is asked (NOTES of wip/arabic-run-crash). Each case in a browser of its own: the crash takes the driver along.
//   node runCrash.mjs <chromium | msedge>        (run in paged-view: its Playwright)
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'
import { fileURLToPath } from 'node:url'
const { chromium } = createRequire(path.resolve('package.json'))('playwright')
process.on('uncaughtException', () => {}); process.on('unhandledRejection', () => {})
const { fonts, arabic, hebrew } = JSON.parse(fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), 'cases.json'), 'utf8')), channel = process.argv[2] === 'msedge' ? { channel: 'msedge' } : {}
const executable = process.env.PAGED_CHROMIUM ? { executablePath: process.env.PAGED_CHROMIUM, args: ['--no-sandbox'] } : {}
const wait = ms => new Promise(done => setTimeout(done, ms))
let version = '', crashes = 0, tried = 0
for (const font of fonts) for (const [first, second] of [...arabic, ...hebrew]) {
  let how = 'no answer'
  for (let again = 0; again < 2 && how === 'no answer'; again++) {
    const browser = await chromium.launch({ ...channel, ...executable }), page = await browser.newPage()
    version = browser.version()
    const crashed = new Promise(done => page.on('crash', () => done('CRASH')))
    await page.setContent(`<body style="margin:0;font:21px '${font}'"><p dir="rtl"><span>${first}</span>${second}</p>`)
    how = await Promise.race([crashed, wait(8000).then(() => 'no answer'), page.evaluate(() => { const text = document.querySelector('p').lastChild, range = document.createRange(); range.setStart(text, 0); range.setEnd(text, 1); return range.getClientRects().length }).then(n => `${n} rectangles`, () => 'CRASH')])
    await Promise.race([browser.close().catch(() => {}), wait(3000)])
  }
  tried++
  if (!how.endsWith('rectangles')) { crashes++; console.log(`${how}  ${font}  ${first}|${second}`) }
}
console.log(`RESULT ${process.argv[2]} ${version}: ${crashes} of ${tried} cases without an answer`)
process.exit(0)
