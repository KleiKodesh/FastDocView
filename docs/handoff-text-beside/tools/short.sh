#!/bin/bash
# the short browser checks on one tree, both browsers, one after another
. /home/user/work/env.sh; cd /home/user/work/moved-up/paged-view; export FASTDOCVIEW_DEV_URL=http://127.0.0.1:5751 PAGED_VIEW_DEMO_PORT=5851
D=/home/user/work/short; mkdir -p $D
for n in 147 131; do v=C$n; export PAGED_VIEW_BROWSER=${!v} PAGED_CHROMIUM=${!v}
for c in breakWords pageEdges breakLine pagedDrawing beside notePages noteLines headerPages placeMarks keptPages; do
  [ -f playwright/${c}Check.mjs ] || { echo "$n $c: no such check"; continue; }
  timeout 1500 node playwright/${c}Check.mjs > $D/$n-$c.txt 2>&1; echo "$n $c exit $? $(grep -c '^FAIL' $D/$n-$c.txt) FAIL"
done; done; echo SHORTDONE
