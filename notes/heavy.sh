#!/bin/bash
# At most two heavy local commands at a time for work that is not next to land; low priority. Usage: heavy.sh <command> [args]
D=/tmp/claude-0/s/404248298098/scratchpad
while :; do
  for n in heavy.lock heavy2.lock; do
    exec 9>"$D/$n"
    if flock -n 9; then exec nice -n 19 ionice -c3 "$@" 9>&9; fi
    exec 9>&-
  done
  sleep $((2 + RANDOM % 4))
done
