# trace-source.sh <block>: $ROWSPANS_WORK/srcT, a source that tells how splitStart sees that block; use it as SRC= with tc.sh
H=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd); S=${ROWSPANS_WORK:?a scratch folder}; F=${FDV:-$(cd "$H/../.." && pwd)}; export H S F ROWSPANS_WORK FDV=$F
rm -rf "$S/srcT"; cp -r $F/paged-view/src $S/srcT; python3 - $1 <<'P'
import sys
p=__import__('os').environ['S']+'/srcT/pagedMeasurer.ts'; s=open(p).read()
a="      let isTiedWhole = "
assert s.count(a)==1
s=s.replace(a,"""      { const f = (r: Element) => [...this.rectsOf(r)].map(q => `${Math.round(q.left - boxLeft)},${(q.top - boxTop).toFixed(1)}+${q.height.toFixed(1)}`).join('&'); if (index === %s) console.warn('TRACE at', index, 'at', at, 'row', split.placeOf(Math.max(0, at)), isTold, isHandedOn, 'col', column, 'h', bodyHeight, rows.map((r, i) => [r, i] as const).slice(Math.max(0, at - 3), at + 2).map(([r, i]) => split.placeOf(i) + (r.hasAttribute('data-cant-split') ? 'C' : '') + (split.joints[i] ? 'J' : '') + ' ' + f(r)).join(' | '), block.className, 'block', f(block)) }
"""%sys.argv[1]+a)
open(p,'w').write(s)
P
