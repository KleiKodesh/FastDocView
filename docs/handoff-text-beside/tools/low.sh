# low.sh <147|131> [args]: the low-objects documents alone, main tree
. /home/user/work/env.sh; c=C$1; cd /home/user/fastdocview/paged-view
python3 - <<'P'
s=open('playwright/keptPagesCheck.mjs',encoding='utf8').read()
i=s.index("for (const kind of ['plain', 'margins'"); j=s.index("]) {",i)
open('playwright/_low.mjs','w',encoding='utf8').write(s[:i]+"for (const kind of ['plain-low', 'columns-low', 'columns3-low-note'"+s[j:])
P
FASTDOCVIEW_DEV_URL=http://127.0.0.1:5698 PAGED_VIEW_DEMO_PORT=5798 PAGED_VIEW_BROWSER=${!c} timeout ${T:-500} node playwright/_low.mjs --only "hard documents beside objects" ${@:2} 2>&1 | grep " random {\| random$" | sed 's/},"/},\n   "/g' | cut -c1-${W:-190}
