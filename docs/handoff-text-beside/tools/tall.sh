# tall.sh <tree> <browser> [scale]: the part "objects of a page's height" alone
. /home/user/work/env.sh; cd $1/paged-view; B=C$2
python3 - <<'P'
s=open('/home/user/work/moved-up/paged-view/playwright/keptPagesCheck.mjs',encoding='utf8').read()
a="  await check('a held Enter'"; s=s if "objects of a page\\'s height" in s else s.replace(a,open('/home/user/work/tallpart.js',encoding='utf8').read()+a,1)
open('playwright/_tall.mjs','w',encoding='utf8').write(s)
P
[ -f playwright/endless.mjs ] || { cp /home/user/work/moved-up/paged-view/playwright/endless.mjs playwright/; own=1; }
FASTDOCVIEW_DEV_URL=http://127.0.0.1:5948 PAGED_VIEW_DEMO_PORT=6048 PAGED_VIEW_BROWSER=${!B} timeout 300 node playwright/_tall.mjs --rounds 0 --only "objects of a page's height" ${3:+--scale $3} 2>&1 | grep -v "^PASS  random" | sed 's/"\([a-zA-Z]*\)":{"counts"/\n   \1: {"counts"/g' | cut -c1-420
rm playwright/_tall.mjs; [ -n "$own" ] && rm playwright/endless.mjs; true
