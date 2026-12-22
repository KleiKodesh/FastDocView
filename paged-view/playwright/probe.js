(async () => {
  const layout = window.__pagedViewTest.view().layout, m = layout.measurer, out = []
  const starts = layout.regions.flatMap(r => { if (r.kind !== 'run') return []; const o = []; for (let i = 0; i < r.run.pages.length; i++) o.push(r.run.pages.startAt(i)); return o })
  for (let k = 16; k < 20; k++) {
    const start = starts[k], end = 166
    const blocks = await layout.cache.get(Math.max(0, start.block - 1), end - Math.max(0, start.block - 1)), g = layout.measuringGeometry(start)
    const pass = m.measure(g, layout.sections, start, blocks.filter(b => b.index >= start.block).map(b => ({ index: b.index, html: b.html })), false, undefined, blocks.find(b => b.index === start.block - 1)?.html)
    const bl = m.box.getBoundingClientRect(), pitch = g.bodyWidth + Math.ceil(g.pageWidth * 2)
    out.push(`from page ${k + 1} h=${g.bodyHeight}: ` + pass.starts.map(s => `${s.block},${s.offset},${s.y0}${s.cutsTable ? 'C' : ''}`).join(' '))
    const R = e => [...e.getClientRects()].map(r => `c${Math.floor((r.left - bl.left + pitch / 4) / pitch)}@${(r.top - bl.top).toFixed(4)}+${r.height.toFixed(4)}`).join(' ')
    for (const b of m.box.querySelectorAll('.paged-block')) if (+b.dataset.block >= 153 && +b.dataset.block <= 161) out.push(`  ${b.dataset.block} ${R(b)}`)
    const b154 = m.box.querySelector('[data-block="154"]')
    if (b154) { const w = document.createTreeWalker(b154, 4), rg = document.createRange(); let n = 0; for (let x = w.nextNode(); x; x = w.nextNode()) for (let i = 0; i < x.data.length; i++, n++) if (n >= 380 && n < 440) { rg.setStart(x, i); rg.setEnd(x, i + 1); out.push('  ch ' + n + ' ' + x.data.charCodeAt(i).toString(16) + ' ' + R(rg) + ' x' + Math.round(rg.getBoundingClientRect().left - bl.left)) }
      const leaf = [...b154.querySelectorAll('*')].filter(e => e.childElementCount === 0 && !e.closest('.paged-repeated-header')); for (let n = 55; n < 72; n++) if (leaf[n]) out.push('  leaf ' + n + ' ' + leaf[n].tagName + ' row ' + leaf[n].closest('tr').rowIndex + ' cell ' + leaf[n].closest('td').cellIndex + ' len ' + leaf[n].textContent.length + ' ' + R(leaf[n])) }
    const t = m.box.querySelector('[data-block="154"] table'); if (t) out.push('  rows ' + [...t.rows].slice(0, 60).map((r, n) => n + ':' + R(r)).join(' '))
  }
  return out
})()
