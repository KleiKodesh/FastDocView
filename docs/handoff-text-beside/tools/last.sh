bash /home/user/work/short.sh > /home/user/work/short.txt 2>&1
bash /home/user/work/r96b.sh > /home/user/work/r96b.txt 2>&1
. /home/user/work/env.sh; cd /home/user/work/moved-up/paged-view; export FASTDOCVIEW_DEV_URL=http://127.0.0.1:5751 PAGED_VIEW_DEMO_PORT=5851
for b in 147 131; do c=C$b; for s in 1.25 0.9; do PAGED_VIEW_BROWSER=${!c} timeout 2400 node playwright/keptPagesCheck.mjs --only 'kept heights|beside objects|beside high' --scale $s > /home/user/work/short/$b-scale$s.txt 2>&1; echo "$b scale $s exit $?"; done; done > /home/user/work/scale.txt
echo LASTDONE >> /home/user/work/scale.txt
