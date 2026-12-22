(async () => {
  const layout = window.__pagedViewTest.view().layout, m = layout.measurer, out = []
  const starts = layout.regions.flatMap(r => { if (r.kind !== 'run') return []; const o = []; for (let i = 0; i < r.run.pages.length; i++) o.push(r.run.pages.startAt(i)); return o })
  const ks = starts.length === 21 ? [13, 14, 18, 19, 20] : starts.length === 4376 ? [3352, 3353] : []
  for (const k of ks) for (let from = k - 3; from < k; from++) {
    const start = starts[from], target = starts[k], end = target.block + 4
    const blocks = await layout.cache.get(Math.max(0, start.block - 1), end - Math.max(0, start.block - 1)), g = layout.measuringGeometry(start)
    const pass = m.measure(g, layout.sections, start, blocks.filter(b => b.index >= start.block).map(b => ({ index: b.index, html: b.html })), false, undefined, blocks.find(b => b.index === start.block - 1)?.html)
    const bl = m.box.getBoundingClientRect(), pitch = g.bodyWidth + Math.ceil(g.pageWidth * 2)
    const S = s => `${s.block},${s.offset},${s.y0}${s.cutsTable ? 'C' : ''}`
    out.push(`== page ${k + 1} (${S(target)}) from page ${from + 1} h=${g.bodyHeight}: ` + pass.starts.map(S).join(' '))
    const R = e => [...e.getClientRects()].map(r => `c${Math.floor((r.left - bl.left + pitch / 4) / pitch)}@${(r.top - bl.top).toFixed(4)}+${r.height.toFixed(4)}`).join(' ')
    for (const b of m.box.querySelectorAll('.paged-block')) if (+b.dataset.block >= starts[k - 1].block && +b.dataset.block <= target.block + 1) {
      out.push(`  ${b.dataset.block} ${b.firstElementChild?.tagName} ${R(b)}`)
      const t = b.querySelector('table'); if (t) { out.push('    rows ' + [...t.rows].slice(0, 60).map((r, n) => n + ':' + R(r)).join(' ')); if (from === k - 1) for (const r of [...t.rows].slice(0, 14)) out.push('    row ' + r.rowIndex + ' ' + [...r.querySelectorAll('p')].map(p => p.textContent.length + ':' + R(p)).join(' ')) }
      else if (+b.dataset.block >= target.block - 1) { const r = document.createRange(); r.selectNodeContents(b); out.push('    lines ' + [...new Set([...r.getClientRects()].map(q => `c${Math.floor((q.left - bl.left + pitch / 4) / pitch)}@${(q.top - bl.top).toFixed(3)}+${q.height.toFixed(3)}`))].slice(0, 30).join(' ')) }
    }
  }
  return out
})()
