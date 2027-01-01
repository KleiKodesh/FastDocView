# [PASSES=1,2,3,8,30: only the page starts, by how many pages a pass aims at] [STILL=1|0] [NEST=1] [PAGE=n] [T=tree] [SRC=folder] [TAG=x] [LIMIT=s] tc.sh <131|147> <columns|heights> <seed>: one random document of keptPagesCheck "spans, ..."
H=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd); S=${ROWSPANS_WORK:?a scratch folder}; F=${FDV:-$(cd "$H/../.." && pwd)}; export H S F ROWSPANS_WORK FDV=$F
v=$1; k=$2; s=$3; t=${T:-$F}; n=$k${NEST:+N}$( [ "${STILL:-1}" = 1 ] || echo E ); tag=${TAG:-e}; d=$S/tcw/$tag-$n-$v-$s; mkdir -p $S/tcw $S/tco
case "$d" in $S/tcw/?*) rm -rf "$d";; esac; mkdir -p $d; cp -r $t/paged-view/{demo,playwright,package.json,tsconfig.json} $d; cp -r ${SRC:-$t/paged-view/src} $d/src; ln -s $F/paged-view/node_modules $d/node_modules
python3 $H/tc.py $d || { echo "$n $v $s exit 97 tc.py does not fit keptPagesCheck.mjs: NOT RUN"; cd $S; rm -rf "$d"; exit; }
h=$(( $(printf %s "$tag$n$v$s" | cksum | cut -d' ' -f1) % 9000 + 11000 )); sed -i "s/579[12]/$h/g" $d/demo/vite.config.ts $d/playwright/keptPagesCheck.mjs
only='spans,\ tables'; [ $k = heights ] && only='spans,\ rows'; cd $d; o=$S/tco/$tag-$n-$v-$s.txt
PAGED_VIEW_DEMO_PORT=$h PAGED_VIEW_BROWSER=$S/c$v/chrome-headless-shell-linux64/chrome-headless-shell PAGED_CHROMIUM=$S/c$v/chrome-headless-shell-linux64/chrome-headless-shell timeout ${LIMIT:-280} node playwright/keptPagesCheck.mjs --only "spans,.${only##* }" --rounds 1 --seed $s > $o 2>&1; e=$?
# (a document that told no counts was not looked at, whatever the check says)
told='^TRACE seed [0-9]+ .*pages [0-9]+'; [ -n "$PASSES" ] || told="$told lost [0-9]+ "; [ $e != 0 ] || grep -qE "$told" $o || e=98
echo "$n $v $s exit $e endless $(grep -c 'endless' $o) $(grep -h '^TRACE seed' $o | cut -c7-)"
grep "^TRACEHTML" $o | tail -1 | python3 -c "import sys,json; l=sys.stdin.read(); l and open('$S/dump.html','w').write(json.loads(l[10:]))"; cd $S; rm -rf "$d"
