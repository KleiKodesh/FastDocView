# kpall.sh <browser no> <out> [args]: the whole keptPagesCheck of the main tree
. /home/user/work/env.sh; c=C$1; cd /home/user/fastdocview/paged-view; FASTDOCVIEW_DEV_URL=http://127.0.0.1:5698 PAGED_VIEW_DEMO_PORT=5798 PAGED_VIEW_BROWSER=${!c} node playwright/keptPagesCheck.mjs ${@:3} > $2 2>&1; echo "KPDONE $?" >> $2
