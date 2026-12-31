# fuzz.sh <tree> <browser> <seed> <rounds> [scale]
. /home/user/work/env.sh; cd $1/paged-view; B=C$2
python3 - $3 $4 <<'P'
import sys
s=open('/home/user/work/moved-up/paged-view/playwright/keptPagesCheck.mjs',encoding='utf8').read()
a="  await check('a held Enter'"; s=s.replace(a,open('/home/user/work/fuzz.js',encoding='utf8').read().replace('FUZZSEED',sys.argv[1]).replace('DETAIL',__import__('os').environ.get('DETAIL','0')).replace('FUZZROUNDS',sys.argv[2])+a,1)
s=s.replace("page.on('console', message => {", "page.on('console', message => { if (message.text().startsWith('NOW ')) { console.log(message.text()); return }",1); s=s.replace("args: ['--no-sandbox'", "args: ['--js-flags=--max-old-space-size=1500', '--no-sandbox'",1)
import os
if os.environ.get('STACK_AFTER'): s=s.replace("  await page.goto(vite.resolvedUrls.local[0])","  await page.goto(vite.resolvedUrls.local[0]); const cdp = await page.context().newCDPSession(page); await cdp.send('Debugger.enable'); cdp.on('Debugger.paused', async e => { const src = async f => (await cdp.send('Debugger.getScriptSource', { scriptId: f.location.scriptId })).scriptSource.split('\\n')[f.location.lineNumber].trim().slice(0, 160); for (const f of e.callFrames.slice(0, 3)) console.log('STACK  ' + await src(f)); console.log('STACK ' + e.callFrames.slice(0, 9).map(f => f.functionName + ':' + (f.location.lineNumber + 1)).join(' < ')); await cdp.send('Debugger.resume').catch(() => {}) }); setInterval(() => cdp.send('Debugger.pause').catch(() => {}), 1000*Number(process.env.STACK_AFTER))",1)
if os.environ.get('LAST_DOM'):
    s=s.replace("  await page.goto(vite.resolvedUrls.local[0])","  await page.addInitScript(() => { let last = ''; for (const [proto, name] of [[Element.prototype, 'getBoundingClientRect'], [Element.prototype, 'getClientRects'], [Range.prototype, 'getBoundingClientRect'], [Range.prototype, 'getClientRects']]) { const own = proto[name]; proto[name] = function () { const e = this.startContainer ?? this, box = (e.closest ? e : e.parentElement)?.closest?.('[style*=column-width]'), html = box ? box.outerHTML : ''; if (html && html !== last) { last = html; console.log('NOW DOM ' + html) } const got = own.call(this); if (got.length > 200) console.log('NOW MANY ' + got.length + ' of ' + e.outerHTML?.slice(0, 150)); return got } } }); await page.goto(vite.resolvedUrls.local[0])",1)
open('playwright/_fuzz.mjs','w',encoding='utf8').write(s)
P
[ -f playwright/endless.mjs ] || { cp /home/user/work/moved-up/paged-view/playwright/endless.mjs playwright/; own=1; }
FASTDOCVIEW_DEV_URL=http://127.0.0.1:5948 PAGED_VIEW_DEMO_PORT=6048 PAGED_VIEW_BROWSER=${!B} ulimit -v unlimited; timeout 200 node playwright/_fuzz.mjs --rounds 0 --only "tall fuzz" ${5:+--scale $5} 2>&1 | grep -v "^PASS  random" | sed 's/","/\n/g'
rm playwright/_fuzz.mjs
[ -n "$own" ] && rm playwright/endless.mjs; true
