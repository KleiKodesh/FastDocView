import sys,os
p=sys.argv[1]+'/playwright/keptPagesCheck.mjs'; s=open(p).read(); env=os.environ
def r(a,b,n=1):
    global s
    assert s.count(a)>=1,a; s=s.replace(a,b,n)
r("page.on('console', message => {","page.on('console', message => { if (message.text().startsWith('TRACE')) console.log(message.text());")
i=s.index("// `row spans, tables in columns`"); h,s2=s[:i],s[i:]
s=s2
if env.get('STILL','1')=='1': r("for (let step = 0; step < 14 && wrong.length === 0; step++)","for (let step = 0; step < 0; step++)")
s=s.replace("round < 2 * rounds","round < rounds",1)
if env.get('NEST'): r("            const own = cell(start.replace(","            if (word % 5 === 0) inner = `<table style=\"border-collapse:collapse;width:100%\"><tbody>${Array.from({ length: 1 + word % 7 }, () => `<tr>${cell(words(20 + word % 30))}${cell(words(3 + word % 50))}</tr>`).join('')}</tbody></table>`\n            const own = cell(start.replace(")
seen="            if (isHere && !isUnder(rect)) {"
r(seen,"            { const c=node.parentElement.closest('td'), one=`${node.parentElement.closest('.paged-block')?.dataset.block}:${match[0]}`; if (c) ((window.WHERE??=new Map()).get(one)??WHERE.set(one,[]).get(one)).push(`p${entry}${isHere?'*':''} x${Math.round(rect.left-area.left)} y${Math.round(rect.top-area.top)}/${Math.round(area.height)} r${c.parentElement.rowIndex}c${c.cellIndex}`) }\n"+seen)
r("          element.remove()\n","""          if (entry === %s) { console.warn('TRACEHTML '+JSON.stringify('<!doctype html><html dir='+(document.dir||'ltr')+'>'+[...document.styleSheets].map(c=>{try{return '<style>'+[...c.cssRules].map(r=>r.cssText).join('\\n')+'</style>'}catch{return ''}}).join('')+'<body style="margin:0">'+element.outerHTML)) }
          element.remove()
""" % env.get('PAGE','-1'))
r("        const state = view.state().keptChecks","""        { const w=new Map(),h=new Map(); for (const x of wanted) w.set(x,(w.get(x)??0)+1); for (const x of seen) h.set(x,(h.get(x)??0)+1); const L=[...w].filter(([x,n])=>n>(h.get(x)??0)).map(x=>x[0]), T=[...h].filter(([x,n])=>n>(w.get(x)??0)).map(x=>x[0])
          console.warn('TRACE seed '+seed+' pages '+view.layout.regions.reduce((n,r)=>n+r.run.pages.length,0)+' lost '+L.length+' twice '+T.length+' halves '+halves+' of '+wanted.length+(hasColumns?' columns':'')); for (const x of [...L.slice(0,4),...T.slice(0,4)]) console.warn('TRACEW '+x+' '+(window.WHERE?.get(x)??[]).filter((one,i,a)=>one.includes('*')||a[i-1]?.includes('*')||a[i+1]?.includes('*')||Math.abs(parseInt(one.split(' y')[1]))<2500&&/ x-?\\d{1,4} /.test(one)).slice(0,6).join(' ; '))
          console.warn('TRACES '+view.layout.regions.flatMap(r=>Array.from({length:r.run.pages.length},(_,i)=>{const p=r.run.pages.startAt(i);return p.block+':'+Math.round(p.offset)+'/'+p.y0.toFixed(1)+(p.repeatsHeader?'H':'')+(p.cut?'c'+JSON.stringify(p.cut):'')+(p.handsOnRow!==undefined?'>'+p.handsOnRow:'')})).map((x,i)=>i+'='+x).join(' ')) }
        const state = view.state().keptChecks""")
if env.get('PASSES'): r("        let pages = 0, beside = 0\n", '''        { const starts = view => view.layout.regions.flatMap(r => Array.from({ length: r.run.pages.length }, (_, i) => { const p = r.run.pages.startAt(i); return `${p.block}:${p.offset}/${p.y0.toFixed(1)}${p.repeatsHeader ? 'H' : ''}${p.handsOnRow !== undefined ? '>' + p.handsOnRow : ''}` }))
          let first = null
          for (const pagesPerPass of [%s]) { const one = await openText(doc.blocks, sections, { ...options, pagesPerPass }); await settled(one.view); const now = starts(one.view); one.dispose()
            const at = first ? now.findIndex((start, i) => start !== first[i]) : -1
            console.warn(`TRACE seed ${seed} per pass ${pagesPerPass} pages ${now.length} ` + (first === null ? 'the first' : at < 0 && now.length === first.length ? 'the same' : `OTHER from page ${at + 1}: ${now.slice(Math.max(0, at - 1), at + 2)} not ${first.slice(Math.max(0, at - 1), at + 2)}`)); first ??= now }
          return { edits: 0, letters: 0, wrong: [], missed: [], lost: null, difference: null, different: 0, log: [] } }
        let pages = 0, beside = 0
''' % env['PASSES'])
s=h+s; open(p,'w').write(s)
