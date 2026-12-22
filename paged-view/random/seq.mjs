import { chromium } from 'playwright'
import fs from 'node:fs'
const [bundle, from, count, optsText] = process.argv.slice(2), opts = JSON.parse(optsText ?? '{}')
const b = await chromium.launch(process.env.CHROME ? { executablePath: process.env.CHROME, args: ['--no-sandbox', '--headless=new'] } : { channel: 'chrome' })
let next = Number(from); const end = next + Number(count), stats = {}
const worker = async () => { let pg = null
  while (next < end) { const s = next++
    if (!pg) { pg = await b.newPage({ viewport: { width: 1000, height: 700 } }); await pg.setContent('<style>html,body{margin:0;height:100%}#pages{height:700px;overflow:auto;position:relative}</style><div id=pages></div>'); await pg.addScriptTag({ content: fs.readFileSync(bundle, 'utf8') }) }
    let r; try { r = await Promise.race([pg.evaluate(([s, o]) => window.seq(s, o), [s * 7919 + 13, opts]), new Promise((_, j) => setTimeout(() => j(new Error('HANG')), 120000))]) } catch (e) { r = { info: 'ERR ' + e.message.slice(0, 200), log: [] } }
    const bad = ['info', 'diff', 'passDiff', 'order', 'err'].filter(k => r[k]); if (r.ver?.length) bad.push('verify'); if (r.jumpsOk === false) bad.push('jump'); if (r.errs?.length) bad.push('console')
    if (r.any) stats.breaksAnywhere = (stats.breaksAnywhere ?? 0) + 1
    if (/is not a function|is not defined|ReferenceError|SyntaxError/.test(r.info ?? '')) { console.error('HARNESS BROKEN: ' + r.info); process.exit(3) }
    const key = bad.join('+') || 'ok'; stats[key] = (stats[key] ?? 0) + 1
    if (bad.length) { console.log(`#${s} ${key} mode ${r.mode} n=${r.n} pages=${r.pages}\n  ${bad.map(k => k + ': ' + JSON.stringify(k === 'verify' ? r.ver : k === 'console' ? r.errs : r[k]).slice(0, 700)).join('\n  ')}\n  LOG ${r.log?.join(' | ')}`); await pg.close().catch(() => {}); pg = null }
  } }
await Promise.all(Array.from({ length: opts.workers ?? 4 }, worker)); console.log(JSON.stringify(stats)); await b.close(); process.exit(0)
