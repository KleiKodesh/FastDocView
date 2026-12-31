# round.sh: every page check in both engines, then the 84 cases
H=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd); S=${ROWSPANS_WORK:?a scratch folder}; F=${FDV:-$(cd "$H/../.." && pwd)}; export H S F ROWSPANS_WORK FDV=$F
export DOTNET_ROOT=${DOTNET_ROOT:-$HOME/.dotnet} PATH=${DOTNET_ROOT:-$HOME/.dotnet}:$PATH S
L=(); for v in 147 131; do L+=("$v headerRowPagesCheck" "$v pageEdgesCheck" "$v rowsAfterEditCheck" "$v notePagesCheck" "$v growingIndexCheck" "$v keptPagesCheck" "$v headerHeightsCheck" "$v keptPagesCheck --only every.kind --rounds 8 --seed 17" "$v keptPagesCheck --only every.kind --rounds 8 --seed 33" "$v keptPagesCheck --only heights --rounds 8 --seed 17" "$v keptPagesCheck --only heights --rounds 8 --seed 33" "$v keptPagesCheck --only among.tables --rounds 8 --seed 17"); done
bash $H/run3.sh $F ${TAG:-r} 6700 "${L[@]}"
echo "## reviewer"
export TREE=$F LIMIT=900
printf '%s\n' "147 7121 t84" "131 7122 t84" | xargs -P2 -L1 bash $H/rev.sh
echo "## done"
