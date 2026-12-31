  await check('tall fuzz', `
    let state = FUZZSEED
    const rnd = n => { state = (state * 1103515245 + 12345) % 2147483648; return Math.floor(state / 65536) % n }, pick = a => a[rnd(a.length)]
    let word = 0
    const w = n => Array.from({ length: n }, () => 'w' + (word++).toString(36) + 'q ').join('')
    const lows = ['0', '40px 8px 6px 0', '0 12px 9px'], options = { source: { stylesheet: '.word-document p { min-height: 1lh; }' } }, out = []
    const o = () => '<img class="word-picture" src="data:image/svg+xml,%3Csvg xmlns=%27http://www.w3.org/2000/svg%27 width=%279%27 height=%279%27/%3E" style="float:' + pick(['left', 'right']) + ';width:' + pick([90, 200, 330, 560]) + 'px;height:' + pick([30, 90, 200, 300, 700, 900, 916, 925, 930, 940, 1000, 1900]) + 'px;margin:' + pick(lows) + '">'
    const para = () => { let inner = ''; for (let k = rnd(3); k >= 0; k--) { if (rnd(3)) inner += w(pick([1, 1, 2, 3, 8, 14, 25, 60])); if (rnd(2)) inner += o(); if (rnd(12) === 0) inner += '<span class="page-break"></span>' } return { html: '<p style="margin:' + pick([0, 0, 0, 3, 12]) + 'pt 0 ' + pick([0, 0, 0, 8, 10.1]) + 'pt;font:12pt/' + pick([1.15, 1.15, 1.5]) + ' Arial' + (rnd(2) ? ';orphans:1;widows:1' : '') + '">' + inner + '</p>' } }
    const begun = doc => Array.from({ length: doc.view.strip.length }, (_, entry) => doc.view.strip.isPage(entry) ? doc.view.pageContent(entry).page.start : null).filter(Boolean).map(start => start.block + ':' + Math.round(start.offset * 10) / 10 + (start.y0 ? ' y' + Math.round(start.y0) : ''))
    const tellPages = async doc => { for (let entry = 0; entry < doc.view.strip.length; entry++) if (doc.view.strip.isPage(entry)) { const page = doc.view.buildPage(entry, () => true, () => {}, true, one => doc.viewport.box.append(one)); await page.filled
      const B = page.querySelector('.paged-page-body').getBoundingClientRect(), lines = []; const at = r => Math.round(r.left - B.left) + ',' + Math.round(r.top - B.top)
      for (const bl of page.querySelectorAll('.paged-page-body .paged-block')) { const w = document.createTreeWalker(bl, 5), here = []; for (let n = w.nextNode(); n; n = w.nextNode()) { if (n.nodeType === 1) { if (n.matches('img')) here.push('[' + at(n.getBoundingClientRect()) + ' ' + Math.round(n.getBoundingClientRect().width) + 'x' + Math.round(n.getBoundingClientRect().height) + ' ' + (n.getAttribute('style') || '').slice(0, 200) + ']'); continue } const words = [...n.data.matchAll(/w[0-9a-z]+/g)]; let last = null; for (const m of words) { const r = document.createRange(); r.setStart(n, m.index); r.setEnd(n, m.index + 1); const b = r.getBoundingClientRect(), k = at(b).split(',')[1]; if (k !== last) { here.push(m[0] + '@' + at(b)); last = k } } } lines.push(bl.dataset.block + ' ' + bl.className.replace(/paged-block|word-document/g, '').trim() + ': ' + here.join(' ')) }
      console.log('NOW PAGE ' + JSON.stringify(doc.view.pageContent(entry).page.start) + '\\n' + lines.join('\\n')); page.remove() } }
    for (let round = 0; round < FUZZROUNDS; round++) {
      word = 0; const seed = state
      const blocks = Array.from({ length: 2 + rnd(3) }, para), first = rnd(blocks.length), kind = rnd(3)
      const sections = kind === 0 ? [plainSection] : kind === 1 ? [{ ...plainSection, textWidthTwips: 7000 }] : first === 0 ? [{ ...plainSection, columnCount: 2, textWidthTwips: 4153 }] : [plainSection, { ...plainSection, columnCount: 2, textWidthTwips: 4153, firstBlockIndex: first, start: 'Continuous' }]
      const tell = blocks.map(b => b.html.replace(/<img[^>]*float:(\\w)\\w*;width:(\\d+)px;height:(\\d+)px;margin:([^"]*)">/g, '[$1 $2x$3 m$4]').replace(/<p style="margin:([^;]*);font:12pt.([\\d.]*) Arial([^"]*)">/, '($1 $2 $3)').replace('</p>', '').replace(/(w\\w+q )+/g, all => all.trim().split(' ').length + 'w ').replace('<span class="page-break"></span>', '[BREAK]')).join(' | ') + ' kind ' + kind + ' first ' + first
      let doc, fresh
      console.log('NOW ' + seed + ' ' + tell)
      try {
        if (DETAIL) { const M = (await import('/@fs/home/user/work/moved-up/paged-view/src/pagedMeasurer.ts')).PagedMeasurer, own = M.prototype.measure
          if (!M.isTold) { M.isTold = true; M.prototype.measure = function (...a) { const got = own.apply(this, a), pitch = a[0].bodyWidth + 4224, L = this.box.getBoundingClientRect(), told = []
            for (const bl of this.box.querySelectorAll('.paged-block')) { const w = document.createTreeWalker(bl, 5); let last = null; for (let n = w.nextNode(); n; n = w.nextNode()) { const at = r => { const c = Math.floor((r.left - L.left + 100) / pitch); return c + ':' + Math.round(r.left - L.left - c * pitch) + ',' + Math.round(r.top - L.top) }
              if (n.nodeType === 1) { if (n.matches('img')) told.push('[' + at(n.getBoundingClientRect()) + ' ' + Math.round(n.getBoundingClientRect().width) + 'x' + Math.round(n.getBoundingClientRect().height) + ' ' + (n.getAttribute('style') || '').replace(/box-sizing.*/, '') + ']'); continue }
              for (const m of n.data.matchAll(/w[0-9a-z]+/g)) { const r = document.createRange(); r.setStart(n, m.index); r.setEnd(n, m.index + 1); const k = at(r.getBoundingClientRect()), y = k.split(',')[1] + k.split(':')[0]; if (y !== last) { told.push(m[0] + '@' + k); last = y } } } told.push('|') }
            console.log('NOW HTML ' + a[2].block + ' ' + this.box.outerHTML); console.log('NOW PASS from ' + JSON.stringify(a[2]) + ' starts ' + got.starts.map(s => s.block + ':' + s.offset + (s.blanksBefore ? ' b' + s.blanksBefore : '')).join(' ') + ' cut ' + got.floatCut + ' ' + told.join(' ')); return got } } }
        doc = await openText(blocks, sections, options); await settled(doc.view)
        const astray = await wordsAstray(doc, true)
        if (DETAIL) await tellPages(doc)
        if (astray) out.push(seed + ' OPEN ' + astray.counts + ' {' + begun(doc).join(', ') + '} ' + tell)
        const at = rnd(blocks.length), added = para(); await doc.edit(at, at, [doc.blocks[at], added]); await settled(doc.view)
        fresh = await openText(doc.blocks, doc.sections, options); await settled(fresh.view)
        const after = await wordsAstray(doc, true), other = await wordsAstray(fresh, true)
        if ((after && !other) || String(begun(doc)) !== String(begun(fresh))) out.push(seed + ' EDIT@' + at + ' ' + after?.counts + ' {' + begun(doc).join(', ') + '} fresh {' + begun(fresh).join(', ') + '} ' + tell)
      } catch (error) { out.push(seed + ' ERROR ' + String(error).slice(0, 150) + ' ' + tell) }
      doc?.dispose(); fresh?.dispose()
    }
    return { count: out.length, open: out.filter(one => one.includes(' OPEN ')).length, out }`)
