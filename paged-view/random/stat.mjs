import { chromium } from 'playwright'
import fs from 'node:fs'
import { make, doc, html, show } from './gen.mjs'
const [from, count, kText, secs] = process.argv.slice(2), K = JSON.parse(kText ?? '{}'), list = process.env.SEEDS ? JSON.parse(fs.readFileSync(process.env.SEEDS)) : null, limit = Date.now() + Number(secs ?? 100) * 1000
const br = await chromium.launch(process.env.CHROME ? { executablePath: process.env.CHROME, args: ['--no-sandbox', '--headless=new'] } : { channel: 'chrome' })
const open = async v => { const pg = await br.newPage({ viewport: { width: 1000, height: 700 } }); await pg.setContent('<style>html,body{margin:0;height:100%}#pages{height:700px;overflow:auto;position:relative}</style><div id=pages></div>'); await pg.addScriptTag({ content: fs.readFileSync(`./stat-${v}.js`, 'utf8') }); return pg }
const judge = async (w, v, spec, sec, draw = true) => { const pages = w; const blocks = html(spec); const outs = []
  for (const size of [undefined, 1, 2, 20]) { pages[v] ??= await open(v); let r; try { r = await Promise.race([pages[v].evaluate(([b, s, z, d]) => window.lay(b, s, z, d), [blocks, sec, size, draw && size === undefined]), new Promise((_, j) => setTimeout(() => j(new Error('HANG')), 40000))]) } catch (e) { r = { ok: false, starts: [], err: e.message.slice(0, 80), missing: [], twice: [], ver: [], order: '' } }
    outs.push(r); if (!r.ok) { await pages[v].close().catch(() => {}); delete pages[v]; break } }
  const bad = []; const a = outs[0]
  if (outs.some(o => !o.ok)) bad.push('ENDLESS'); if (outs.some(o => o.order)) bad.push('ORDER'); if (outs.some(o => o.starts.join() !== a.starts.join())) bad.push('PASSDIFF')
  if (a.missing.length) bad.push('MISSING'); if (a.twice.length) bad.push('TWICE'); if (a.ver.length) bad.push('VERIFY'); if (outs.some(o => o.err)) bad.push('ERR')
  return { bad, outs, any: a.starts.some(s => s.includes('A')) } }
const same = (a, b) => b.some(x => a.includes(x))
const reduce = async (w, v, spec, sec, want, until) => { let cur = spec, changed = true
  const tests = async c => { if (Date.now() > until) return false; const r = await judge(w, v, c, sec, ['MISSING', 'TWICE', 'VERIFY'].some(x => want.includes(x))); return same(r.bad, want) }
  while (changed && Date.now() < until) { changed = false
    for (let size = cur.length >> 1; size >= 1; size >>= 1) for (let i = cur.length - size; i >= 0; i -= size) { const c = cur.filter((_, j) => j < i || j >= i + size); if (c.length && await tests(c)) { cur = c; changed = true } }
    for (let b = 0; b < cur.length; b++) { if (cur[b].t === 'T') { for (let i = cur[b].rows.length - 1; i >= 0; i--) { if (cur[b].rows.length < 2 || cur[b].rows.some(r => r.cells.some(c => c.rs))) break; const c = cur.map((x, j) => j === b ? { ...x, rows: x.rows.filter((_, q) => q !== i) } : x); if (await tests(c)) { cur = c; changed = true } } }
      else if (cur[b].a) { const c = cur.map((x, j) => j === b ? { ...x, a: '' } : x); if (await tests(c)) { cur = c; changed = true } } } }
  return cur }
const cleanDiffer = [], stats = { documents: 0 }, faults = []; let next = Number(from); const end = Math.min(next + Number(count), process.env.SEEDS ? list.length : 1e9), reduced = {}
const kinds = r => r.bad.join('+') || 'ok', sameStarts = (a, b) => a.outs.length === b.outs.length && a.outs.every((o, i) => { const x = o.starts, y = b.outs[i].starts, n = o.ok && b.outs[i].ok ? Math.max(x.length, y.length) : Math.min(x.length, y.length); return x.slice(0, n).join() === y.slice(0, n).join() })
await Promise.all([0, 1, 2, 3].map(async () => { const w = {}
  while (next < end && Date.now() < limit) { const [s, k] = list ? list[next++] : [next++, K], rnd = make(s * 7919 + 13); rnd(9); const sec = { all: { wordCompatibilityMode: rnd(2) ? 15 : 11, ...(k.section ?? {}) } }
    const spec = doc(rnd, k)
    const mine = await judge(w, 'mine', spec, sec), master = await judge(w, 'master', spec, sec); stats.documents++
    const cls = !mine.bad.length ? (master.bad.length ? 'fixed' : 'ok') : !master.bad.length ? 'onlyMine' : kinds(mine) === kinds(master) && sameStarts(mine, master) && mine.outs[0].on === master.outs[0].on ? 'same' : 'different'
    stats[cls] = (stats[cls] ?? 0) + 1; if (!mine.bad.length && !master.bad.length) { const k2 = !sameStarts(mine, master) ? 'both clean, page starts differ' : mine.outs[0].on !== master.outs[0].on ? 'both clean, drawn lines differ' : 'both clean, same drawing'; stats[k2] = (stats[k2] ?? 0) + 1; if (k2 !== 'both clean, same drawing') { cleanDiffer.push([s, k]); } }
    stats.mineLost = (stats.mineLost ?? 0) + mine.outs[0].missing.length; stats.mineTwice = (stats.mineTwice ?? 0) + mine.outs[0].twice.length; stats.masterLost = (stats.masterLost ?? 0) + master.outs[0].missing.length; stats.masterTwice = (stats.masterTwice ?? 0) + master.outs[0].twice.length
    if (cls === 'ok') continue
    const key = `${cls}: mine ${kinds(mine)}, master ${kinds(master)}`; stats[key] = (stats[key] ?? 0) + 1
    const fault = { seed: s, kind: k, cls, mine: kinds(mine), master: kinds(master), ml: mine.outs[0].missing, Ml: master.outs[0].missing, mm: mine.outs[0].missing.length, mt: mine.outs[0].twice.length, Mm: master.outs[0].missing.length, Mt: master.outs[0].twice.length, st: [mine.outs[0].starts, master.outs[0].starts], order: [mine.outs[0].order, master.outs[0].order], mode: sec.all.wordCompatibilityMode, spec: show(spec) }; faults.push(fault)
    if ((reduced[key] ??= 0) < (cls === 'onlyMine' ? 6 : 2) && !process.env.NOREDUCE && Date.now() < limit - 60000) { reduced[key]++
      const who = cls === 'fixed' ? 'master' : 'mine', m = await reduce(w, who, spec, sec, who === 'mine' ? mine.bad : master.bad, Date.now() + 40000)
      fault.reduced = show(m); fault.blocks = html(m)
      for (const v of ['mine', 'master']) { const q = await judge(w, v, m, sec); fault[v + 'Reduced'] = { kinds: kinds(q), starts: [...new Set(q.outs.map(o => o.starts.slice(0, 9).join(' ') + ` n=${o.n}${o.err ? ' ' + o.err : ''}`))], missing: q.outs[0].missing.length, twice: q.outs[0].twice.slice(0, 3), verify: q.outs[0].ver.slice(0, 1) } }
      console.log(`REDUCED ${key}\n  #${s} mode ${fault.mode}: ${fault.reduced.slice(0, 500)}\n  mine ${JSON.stringify(fault.mineReduced).slice(0, 700)}\n  master ${JSON.stringify(fault.masterReduced).slice(0, 700)}`) } } }))
fs.writeFileSync('faults.json', JSON.stringify(faults)); console.log('CLEAN BUT DIFFERENT ' + JSON.stringify(cleanDiffer.slice(0, 40))); console.log('TOTAL ' + (kText ?? '{}') + ' ' + JSON.stringify(stats)); await br.close(); process.exit(0)
