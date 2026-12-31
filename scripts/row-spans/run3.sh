# [LIM=s] run3.sh <tree> <tag> <port base> "<engine> <check> [args]"...: page checks, three at a time; logs $ROWSPANS_WORK/logs
H=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd); S=${ROWSPANS_WORK:?a scratch folder}; F=${FDV:-$(cd "$H/../.." && pwd)}; export H S F ROWSPANS_WORK FDV=$F
export DOTNET_ROOT=${DOTNET_ROOT:-$HOME/.dotnet} PATH=${DOTNET_ROOT:-$HOME/.dotnet}:$PATH; mkdir -p $S/logs; export TREE=$1 TAG=$2; base=$3; shift 3
one() { port=$1; set -- $2; v=$1; n=$2; shift 2; case $v in 159) B=/opt/pw-browsers/chromium;; *) B=$S/c$v/chrome-headless-shell-linux64/chrome-headless-shell;; esac; cd $TREE/paged-view; L=$S/logs/$TAG-$v-$n-$port.txt
 PAGED_VIEW_BROWSER=$B PAGED_CHROMIUM=$B FASTDOCVIEW_DEV_URL=http://127.0.0.1:$port PAGED_VIEW_DEMO_PORT=$((port+1000)) timeout ${LIM:-1200} node playwright/$n.mjs "$@" > $L 2>&1; echo "$TAG $v $n $* exit $? pass $(grep -c 'PASS' $L) fail $(grep -c 'FAIL' $L): $(tail -1 $L | cut -c1-140)"; }
export -f one; i=0; for c in "$@"; do i=$((i+1)); printf '%s\0%s\0' $((base+i)) "$c"; done | xargs -0 -n2 -P3 bash -c 'one "$@"' _
