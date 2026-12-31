# matrix.sh: the 368 random documents, both engines; result $ROWSPANS_WORK/matrix.out, ends with "done"
H=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd); S=${ROWSPANS_WORK:?a scratch folder}; F=${FDV:-$(cd "$H/../.." && pwd)}; export H S F ROWSPANS_WORK FDV=$F
export T=$F TAG=B; unset SRC; : > $S/matrix.out
{ for s in $(seq 1 56); do for v in 147 131; do echo "0 0 $v columns $s"; echo "0 0 $v heights $s"; done; done; for s in $(seq 1 24); do for v in 147 131; do echo "1 0 $v columns $s"; echo "1 0 $v heights $s"; echo "1 1 $v columns $s"; done; done; } | xargs -P4 -L1 bash -c 'export STILL=$0; [ $1 = 1 ] && export NEST=1; export LIMIT=500; bash $H/tc.sh $2 $3 $4' >> $S/matrix.out 2>&1; echo done >> $S/matrix.out
