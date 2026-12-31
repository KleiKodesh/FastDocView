. /home/user/work/env.sh; D=/home/user/work/units; mkdir -p $D; : > $D/log
export FONTCONFIG_FILE=/home/user/work/g/fonts.conf FASTDOCVIEW_DEV_URL=http://127.0.0.1:5698 PAGED_VIEW_DEMO_PORT=5798
cd /home/user/fastdocview/paged-view
r(){ n=$1; shift; timeout 1500 "$@" > $D/$n.txt 2>&1; echo "$n exit $? $(grep '^FAIL' $D/$n.txt | cut -c1-200 | tr '\n' ';')" >> $D/log; }
for b in 147 131; do c=C$b; export PAGED_VIEW_BROWSER=${!c} PAGED_CHROMIUM=${!c}
r $b-kept125 node playwright/keptPagesCheck.mjs --only 'kept heights|beside objects' --scale 1.25
r $b-kept node playwright/keptPagesCheck.mjs
r $b-beside node playwright/besideCheck.mjs
r $b-edges node playwright/pageEdgesCheck.mjs
r $b-drawing node playwright/pagedDrawingCheck.mjs
r $b-notes node playwright/notePagesCheck.mjs
r $b-breakline node playwright/breakLineCheck.mjs
r $b-notelines node playwright/noteLinesCheck.mjs
r $b-headerpages node playwright/headerPagesCheck.mjs
done; echo DONE >> $D/log
