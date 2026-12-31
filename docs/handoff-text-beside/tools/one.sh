# one.sh <tree> <browser> <seed> <rounds>: the fuzz, stopped where a page takes over 3 GB
bash /home/user/work/fuzz.sh "$@" > /home/user/work/one.txt 2>&1 & P=$!
while kill -0 $P 2>/dev/null; do sleep 1; m=$(ps -eo pid,rss,args | grep "type=renderer" | grep -v grep | awk '$2>3000000{print $1}' | head -1); [ -n "$m" ] && { echo "OVER 3 GB"; kill $m; break; }; done; wait $P; grep -v "^NOW" /home/user/work/one.txt | grep -v "^ \|^node\|^$" | cut -c1-700 | head -${LINES_SHOWN:-12}
