# [KINDS=keep,head,.. FROM=n TO=n] [MODE=edits] [COLS=1: two columns, 9026 twips] [TREE=tree] [LIMIT=s] [N=lines] [PAINTED=1: words by the page's picture, not by where they are told; PW=<block>:<word>: how much of it on each page] [DP=page: that page's boxes, its html, and where each wrong word stands on each page, as DBG lines] rev.sh <engine> <port> <tag> [nospace]; no KINDS: the 84 cases
H=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd); S=${ROWSPANS_WORK:?a scratch folder}; F=${FDV:-$(cd "$H/../.." && pwd)}; export H S F ROWSPANS_WORK FDV=$F
v=$1; q=$2; tag=$3; form=$4; tree=${TREE:-$F}
d=$S/rev/$tag-$v-$q; rm -rf "${d:?}"; mkdir -p $d; cp -r $tree/paged-view/{demo,playwright,src,package.json,tsconfig.json} $d; ln -s $F/paged-view/node_modules $d/node_modules
sed -i "s/5791/$q/g;s/5792/$q/g" $d/playwright/keptPagesCheck.mjs $d/demo/vite.config.ts; cd $d/playwright
python3 - "$form" <<'P'
import sys
s=open('keptPagesCheck.mjs').read(); end="}, `/@fs/"; at=s.index('\n',s.index(end))+1
t=open(__import__('os').environ['H']+'/rev-cases.txt').read()
import os
if os.environ.get('COLS'):
    a='sections: [{ ...plainSection }]'; assert a in t; t=t.replace(a,'sections: [{ ...plainSection, columnCount: 2, textWidthTwips: 9026 }]')
q="const rest = node.parentElement.closest('.paged-cut-rest')?.getClientRects()[0]?.top ?? -1e9"; assert q in t; t=t.replace(q,"const rests = [...node.parentElement.closest('.paged-cut-rest')?.getClientRects() ?? []]")
q="Math.max(area.top, rest)"; assert q in t; t=t.replace(q,"Math.max(area.top, rests.find(one => one.left <= r.left + 1 && one.right > r.left)?.top ?? -1e9)")
t=t.replace("closest('.paged-row-handed-on')) continue","closest('.paged-row-handed-on') || getComputedStyle(node.parentElement).visibility === 'collapse') continue")
if sys.argv[1]=='nospace':
    a="q `).join('')"; assert a in t; t=t.replace(a,"q`).join(' ')")
h=s[:at]
h=h.replace("page.on('console', message => {","page.on('console', message => { if (process.env.DP && message.text().startsWith('DBG')) console.log(message.text());",1)
open('rowsRandom.mjs','w').write(h.replace("if (k > 6000)","if (k > 3000 || view.state().measuredPages > 300)")+t)
P
PAGED_VIEW_DEMO_PORT=$q PAGED_VIEW_BROWSER=$S/c$v/chrome-headless-shell-linux64/chrome-headless-shell timeout ${LIMIT:-280} node rowsRandom.mjs > $S/rev/$tag-$v-$q.txt 2>&1; echo "== $tag $v exit $?"; tail -${N:-4} $S/rev/$tag-$v-$q.txt | cut -c1-300
