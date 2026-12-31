. /home/user/work/env.sh; O=/home/user/work/land2; mkdir -p $O; : > $O/log; cd /home/user/fastdocview/paged-view; export FASTDOCVIEW_DEV_URL=http://127.0.0.1:5698 PAGED_VIEW_DEMO_PORT=5798
run() { v=$1; c=$2; n=$3; shift 3; s=$(date +%s); PAGED_VIEW_BROWSER=$c PAGED_CHROMIUM=$c timeout 1500 node playwright/$n.mjs "$@" > $O/$v-$n.txt 2>&1; echo "$v $n exit $? $(( $(date +%s)-s ))s: $(tail -1 $O/$v-$n.txt | cut -c1-150)" >> $O/log; }
for v in 147 131; do c=$C147; [ $v = 131 ] && c=$C131
for n in pagedDrawingCheck breakLineCheck pageEdgesCheck besideCheck notePagesCheck noteLinesCheck noteEditCheck headerPagesCheck breakWordsCheck; do run $v $c $n; done; run $v $c keptPagesCheck; done; echo DONE >> $O/log
