// spec: list of blocks: {t:'p',n,a} | {t:'T',rows:[{h,k,w,cells:[{n|T,rs}]}]} 
export const make = seed0 => { let seed = seed0; const rnd = n => { seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff; return (seed >> 8) % n }; return rnd }
export function doc(rnd, k = {}) {
  const out = [], n = 2 + rnd(k.blocks ?? 10)
  const table = depth => { const rows = [], hs = rnd(3) === 0 ? 1 + rnd(3) : 0, n = 1 + rnd(rnd(3) ? 8 : 40), pat = rnd(4), at = rnd(n)
    const cell = () => k.nested && depth === 0 && rnd(12) === 0 ? { T: table(1) } : { n: rnd(9) === 0 ? 1 + rnd(k.tall ?? 55) : 1 + rnd(2) }
    const cols = 1 + rnd(2); let span = 0
    for (let i = 0; i < hs + n; i++) { const h = i < hs, keep = pat === 0 || (pat === 1 && rnd(4) === 0) || (pat === 2 && i < at) || (pat === 3 && i !== at)
      const row = { h, k: h ? rnd(3) === 0 : keep, w: rnd(7) === 0, cells: [] }
      if (span > 0) { row.cells = [cell()]; span--; }
      else { row.cells = Array.from({ length: cols }, cell); const max = h ? hs - 1 - i : hs + n - 1 - i; if (k.spans && cols === 2 && max > 0 && rnd(6) === 0) { span = Math.min(max, 1 + rnd(3)); row.cells[0].rs = span + 1 } }
      rows.push(row) }
    return rows }
  for (let i = 0; i < n; i++) { if (rnd(3) === 0) { out.push({ t: 'T', rows: table(0) }); continue }
    for (let j = 1 + rnd(12); j > 0; j--) { const r = rnd(40); out.push({ t: 'p', n: rnd(8) === 0 ? rnd(k.tall ?? 55) : 1 + rnd(3), a: (rnd(6) === 0 ? 'K' : '') + (rnd(15) === 0 ? 'L' : '') + (k.breaks && r < 3 ? 'B' : '') + (k.breaks && r === 5 ? 'E' : '') + (k.breaks && r === 6 ? 'O' : '') + (k.breaks && r === 7 ? 'M' : '') }) } }
  for (let i = rnd(6); i > 0; i--) out.push({ t: 'p', n: 1, a: '' })
  return out }
export function html(spec) { let id = 0; const br = '<span class="page-break"></span>'
  const lines = n => Array.from({ length: n }, () => 'x' + id).join('<br>')
  const p = (b) => { id++; const a = b.a ?? ''; const at = `${a.includes('K') ? ' data-keep-next' : ''}${a.includes('L') ? ' data-keep-lines' : ''}${a.includes('B') ? ' data-page-break-before' : ''}`
    if (a.includes('O')) return `<p${at}>${br}</p>`
    return `<p data-l="${id}"${at}>${lines(Math.max(1, b.n))}${a.includes('E') ? br : ''}${a.includes('M') ? br + lines(2) : ''}</p>` }
  const T = rows => `<table>${rows.map(r => `<tr${r.h ? ' data-header-row' : ''}${r.k ? ' data-row-keep' : ''}${r.w ? ' data-cant-split' : ''}>${r.cells.map(c => `<td${c.rs ? ` rowspan="${c.rs}"` : ''}>${c.T ? T(c.T) : Array.from({ length: c.n }, () => p({ n: 1 })).join('')}</td>`).join('')}</tr>`).join('')}</table>`
  return spec.map(b => b.t === 'p' ? p(b) : T(b.rows)) }
export const show = spec => spec.map(b => b.t === 'p' ? `p${b.n}${b.a}` : `T{${b.rows.map(function r(x) { return (x.h ? 'H' : '') + (x.k ? 'K' : '') + (x.w ? 'W' : '') + x.cells.map(c => (c.rs ? `rs${c.rs}*` : '') + (c.T ? `T{${c.T.map(r).join(' ')}}` : c.n)).join('/') }).join(' ')}}`).join(' ')
