// Live check of the app page's Pages-view thumbnails (side bar tab): rows windowed, pages drawn small with text, the current
// page marked, a click goes to that page, no console errors. DOM + console only.
//   node playwright/thumbnailsCheck.mjs <file> [screenshot.png]
import { chromium } from 'playwright'

const DEMO_URL = process.env.FASTDOCVIEW_DEMO_URL ?? `http://localhost:${process.env.FASTDOCVIEW_DEMO_PORT ?? 5189}/`
const filePath = process.argv[2]
if (!filePath) { console.error('usage: node playwright/thumbnailsCheck.mjs <file> [screenshot.png]'); process.exit(2) }
let failures = 0
const check = (ok, what) => { console.log(`  ${ok ? 'PASS' : 'FAIL'}  ${what}`); if (!ok) failures++ }

const browser = await chromium.launch()
const page = await browser.newPage({ viewport: { width: 1300, height: 1300 } })
const errors = []
// the rig's settings store loads the app's fonts from the app's own server, which the demo has not: not this view's errors
page.on('console', message => { if (message.type() === 'error' && !message.text().includes('face.load')) errors.push(message.text().slice(0, 300)) })
page.on('pageerror', error => errors.push(String(error).slice(0, 300)))
const waitFor = (predicate, argument, timeout = 60_000) => page.waitForFunction(predicate, argument, { timeout })

await page.goto(DEMO_URL, { waitUntil: 'domcontentloaded' })
await waitFor(() => !!window.__fastDocViewDemo, null, 120_000)
await page.evaluate(path => window.__fastDocViewDemo.open(path), filePath)
await waitFor(() => window.__fastDocViewTest?.state()?.isIndexComplete, null, 120_000)
await page.waitForTimeout(2000)
if (!(await page.$('.fast-doc-view-pages'))) await page.click('button.fast-doc-view-pages-view')
await waitFor(() => !!document.querySelector('.fast-doc-view-pages .paged-page:not(.paged-page-loading)'), null, 60_000)
// the side bar opens from the toolbar's TOC button (its first labelled button, in either UI language)
if ((await page.$$('[aria-label="Page thumbnails"], [aria-label="תמונות עמודים"]')).length === 0) {
  await page.locator('button[title*="Table of contents"], button[title*="תוכן עניינים"]').first().click()
  await page.waitForTimeout(800)
}
await page.click('[aria-label="Page thumbnails"], [aria-label="תמונות עמודים"]')
await waitFor(() => document.querySelectorAll('.thumbs-panel .paged-thumbnail').length > 0, null, 30_000).catch(() => {})
await page.waitForTimeout(1500)
const shown = await page.evaluate(() => ({
  rows: document.querySelectorAll('.thumbs-panel .thumb').length,
  drawn: document.querySelectorAll('.thumbs-panel .paged-thumbnail').length,
  withText: [...document.querySelectorAll('.thumbs-panel .paged-thumbnail')].filter(t => (t.textContent ?? '').trim().length > 0).length,
  current: document.querySelector('.thumbs-panel .thumb.current .thumb-label')?.textContent ?? null,
}))
console.log(`  thumbnails: ${JSON.stringify(shown)}`)
check(shown.rows > 0 && shown.rows <= 40, `only the rows near the view are in the DOM (${shown.rows})`)
check(shown.withText > 0, 'thumbnails are the pages drawn small, with their text')
check(shown.current !== null, 'the current page is marked')

const buttons = await page.$$('.thumbs-panel .thumb:not(.pending)')
const target = buttons[Math.min(3, buttons.length - 1)]
const targetLabel = await target.evaluate(button => button.querySelector('.thumb-label')?.textContent)
await target.click()
await page.waitForTimeout(2500)
const current = await page.evaluate(() => document.querySelector('.thumbs-panel .thumb.current .thumb-label')?.textContent ?? null)
check(current === targetLabel, `a click goes to that page (clicked ${targetLabel}, now at ${current})`)
check(errors.length === 0, `no console errors${errors.length ? ': ' + errors.slice(0, 3).join(' | ') : ''}`)
if (process.argv[3]) {
  const box = await page.evaluate(() => { const r = document.querySelector('.thumbs-panel').getBoundingClientRect(); return { x: r.left, y: r.top, width: Math.max(r.width, 200), height: r.height } })
  await page.screenshot({ path: process.argv[3], clip: box })
}
await browser.close()
console.log(failures === 0 ? 'ALL PASSED' : `${failures} FAILURE(S)`)
process.exit(failures === 0 ? 0 : 1)
