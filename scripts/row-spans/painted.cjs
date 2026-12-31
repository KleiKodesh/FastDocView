// painted.cjs <engine> <log of dbg rev.sh with DP> : of the words told on this page and the next, how many pixels are painted here
const { chromium } = require('playwright'), fs = require('fs'), S = process.env.ROWSPANS_WORK + '/'
;(async () => { const [,, v, log] = process.argv, text = fs.readFileSync(log, 'utf8')
  const html = JSON.parse(text.split('\n').find(l => l.startsWith('DBG HTML ')).slice(9)), words = [...new Set([...text.matchAll(/^DBG \d+:(\w+)@/gm)].map(m => m[1]))]
  const b = await chromium.launch({ executablePath: S + 'c' + v + '/chrome-headless-shell-linux64/chrome-headless-shell' }), p = await b.newPage({ viewport: { width: 900, height: 1150 } })
  await p.setContent(html); await p.addStyleTag({ content: '::highlight(w){color:rgb(255,0,0);background:rgb(255,0,0)} ::highlight(o){color:rgb(0,255,0);background:rgb(0,255,0)}' })
  const other = await p.evaluate(words => { for (const e of document.querySelectorAll('.paged-page')) e.style.cssText += ';visibility:visible;position:absolute;left:0;top:0'
    const w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT), found = []; let one = null
    for (let n = w.nextNode(); n; n = w.nextNode()) for (const m of n.data.matchAll(/[wh][0-9a-z]+q/g)) { const r = new Range(); r.setStart(n, m.index); r.setEnd(n, m.index + m[0].length); if (words.includes(m[0])) found.push(r); else if (!one && r.getBoundingClientRect().top > 100) one = r }
    CSS.highlights.set('w', new Highlight(...found)); CSS.highlights.set('o', new Highlight(one)); return found.length }, words)
  const shot = (await p.screenshot()).toString('base64')
  console.log(log.split('/').pop(), words.length, 'words,', other, 'found on the page; pixels', await p.evaluate(async s => { const i = new Image(); i.src = 'data:image/png;base64,' + s; await i.decode(); const c = new OffscreenCanvas(i.width, i.height), g = c.getContext('2d'); g.drawImage(i, 0, 0); const d = g.getImageData(0, 0, i.width, i.height).data; let red = 0, green = 0; for (let k = 0; k < d.length; k += 4) { if (d[k] > 250 && d[k + 1] < 5 && d[k + 2] < 5) red++; if (d[k + 1] > 250 && d[k] < 5 && d[k + 2] < 5) green++ } return `wrong words ${red}, one other word (proof of the method) ${green}` }, shot))
  await b.close() })()
