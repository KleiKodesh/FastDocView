# cases.sh: the named hard documents alone, both browsers (makes _cases.mjs from the check)
. /home/user/work/env.sh; cd /home/user/fastdocview/paged-view
python3 -c "
s=open('playwright/keptPagesCheck.mjs',encoding='utf8').read()
a='seed = firstSeed === 1 ? 2000 : firstSeed, last = seed + Math.max(4, rounds)'; assert s.count(a)==1
open('playwright/_cases.mjs','w',encoding='utf8').write(s.replace(a,'seed = 0, last = 0'))"
for b in ${1:-147 131}; do c=C$b; echo "== $b"; FASTDOCVIEW_DEV_URL=http://127.0.0.1:5698 PAGED_VIEW_DEMO_PORT=5798 PAGED_VIEW_BROWSER=${!c} timeout 200 node playwright/_cases.mjs --rounds 1 --only "hard documents beside objects" 2>&1 | grep "objects, cases" | sed 's/},"/},\n   "/g' | cut -c1-330; done; rm playwright/_cases.mjs
