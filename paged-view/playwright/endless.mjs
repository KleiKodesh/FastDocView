// Every check that opens the Pages view imports this: a page whose next one began no later (pagedLayout.ts movesOn) fails the check, with the document's place, whatever the check itself looks at.
//   import './endless.mjs'
import { chromium } from 'playwright'

const found = []
const watch = page => page.on('console', message => { if (message.type() === 'error' && message.text().startsWith('[paged] endless')) { found.push(message.text()); console.log(`FAIL  ${page.url().slice(0, 200)}: ${message.text()}`) } })
const launch = chromium.launch.bind(chromium)
chromium.launch = async options => {
  const browser = await launch(options), newContext = browser.newContext.bind(browser), newPage = browser.newPage.bind(browser)
  browser.newContext = async options => { const context = await newContext(options); context.on('page', watch); return context }
  browser.newPage = async options => { const page = await newPage(options); watch(page); return page }
  return browser
}
process.on('exit', () => { if (found.length > 0) { console.log(`${found.length} pages the layout had to end by itself`); process.exitCode = 1 } })
