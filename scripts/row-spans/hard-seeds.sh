# [TAG=x] [SRC=folder] hard-seeds.sh: eight documents that were hard in 131
H=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd); S=${ROWSPANS_WORK:?a scratch folder}; F=${FDV:-$(cd "$H/../.." && pwd)}; export H S F ROWSPANS_WORK FDV=$F
cd $S;  for a in "0 131 heights 12" "0 131 heights 20" "1 131 columns 8" "1 131 columns 16" "1 131 columns 20" "1 131 columns 13" "0 131 columns 12" "1 131 columns 12"; do echo $a; done | TAG=${TAG:-C} xargs -P4 -L1 bash -c '[ $0 = 1 ] && export NEST=1; bash '$H'/tc.sh $1 $2 $3'
