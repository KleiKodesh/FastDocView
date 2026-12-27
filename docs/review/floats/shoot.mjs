// _shoot.mjs <docx> <out.png> [words,...] : all pages, with the words marked; states each marked word's boxes
import { chromium } from 'playwright'
import { createServer } from 'vite'
import { spawn } from 'node:child_process'
const [file, out, words = ''] = process.argv.slice(2), tree = new URL('../..', import.meta.url).pathname
const dev = spawn(tree + 'FastDocView.DevServer/bin/Release/net10.0/FastDocView.DevServer', [], { cwd: tree + 'FastDocView.DevServer', stdio: 'ignore' })
await new Promise(r => setTimeout(r, 1500))
const vite = await createServer({ configFile: tree + 'paged-view/demo/vite.config.ts', logLevel: 'error' }); await vite.listen()
const browser = await chromium.launch({ executablePath: process.env.PAGED_CHROMIUM })
const page = await browser.newPage({ viewport: { width: 1000, height: 9000 } })
await page.goto(vite.resolvedUrls.local[0]); await page.evaluate(f => window.__pagedViewTest.open(f), file); await page.evaluate(() => window.__pagedViewTest.setZoom(0.5)); await page.waitForTimeout(1500)
const info = await page.evaluate(list => {
  const told = []
  const pages = [...document.querySelectorAll('.paged-page')].sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top)
  pages.forEach((p, i) => {
    const P = p.getBoundingClientRect(), B = p.querySelector('.paged-page-body').getBoundingClientRect(), w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT), r = document.createRange()
    for (let n = w.nextNode(); n; n = w.nextNode()) for (const m of n.data.matchAll(/[WN]\d{3}/g)) if (list.includes(m[0])) {
      r.setStart(n, m.index); r.setEnd(n, m.index + 4); const b = r.getBoundingClientRect(), o = v => Math.round(v * 2)
      told.push(`page ${i + 1} ${m[0]} x ${o(b.left - P.left)}..${o(b.right - P.left)} y ${o(b.top - B.top)}..${o(b.bottom - B.top)} of body ${o(B.height)}`)
    }
  })
  return { pages: pages.length, starts: window.__pagedViewTest.pageStarts(), told }
}, words.split(','))
console.log(info.pages, 'pages', JSON.stringify(info.starts)); console.log(info.told.join('\n'))
const boxes = await page.evaluate(() => { const r = [...document.querySelectorAll('.paged-page')].map(p => p.getBoundingClientRect()); return { x: Math.min(...r.map(b => b.left)), y: Math.min(...r.map(b => b.top)), w: Math.max(...r.map(b => b.right)), h: Math.max(...r.map(b => b.bottom)) } })
await page.screenshot({ path: out, clip: { x: boxes.x, y: boxes.y, width: boxes.w - boxes.x, height: Math.min(8900, boxes.h - boxes.y) } })
await browser.close(); await vite.close(); dev.kill()
