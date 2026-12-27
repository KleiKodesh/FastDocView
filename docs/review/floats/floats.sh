#!/bin/bash
# floats.sh <version> <firstSeed> <count> <outdir> [extra args]: 4 parts side by side, each its own server and port
V=$1; S=$2; N=$3; O=$4; shift 4; mkdir -p $O; T=${TREE:?}
export DOTNET_ROOT=${DOTNET_ROOT:?} PAGED_CHROMIUM=${PAGED_CHROMIUM:?}
B=${PORTBASE:-5300}; P=$(( (N+3)/4 ))
cd $T/paged-view
for i in 0 1 2 3; do
 ( export FASTDOCVIEW_DEV_URL=http://127.0.0.1:$((B+i)) PAGED_VIEW_DEMO_PORT=$((B+20+i))
   timeout 900 node playwright/breakWordsCheck.mjs --floats --whole --documents $P --seed $((S+P*i)) --keep $O/docs-$i "$@" > $O/$V-$S-$i.log 2>&1 ) &
done; wait; grep -h "whole:" $O/$V-$S-?.log | sed 's/, a page a pass/ PP/' | sort -u; tail -qn1 $O/$V-$S-?.log
