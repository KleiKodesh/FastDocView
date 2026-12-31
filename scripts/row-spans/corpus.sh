# OTHER=<tree of the code before, built> corpus.sh: the 931 documents beside it, both engines, about 16 minutes
H=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd); S=${ROWSPANS_WORK:?a scratch folder}; F=${FDV:-$(cd "$H/../.." && pwd)}; export H S F ROWSPANS_WORK FDV=$F
export DOTNET_ROOT=${DOTNET_ROOT:-$HOME/.dotnet} PATH=${DOTNET_ROOT:-$HOME/.dotnet}:$PATH; cd $F/paged-view
for v in 147 131; do B=$S/c$v/chrome-headless-shell-linux64/chrome-headless-shell; PAGED_VIEW_BROWSER=$B PAGED_CHROMIUM=$B node playwright/layoutBeside.mjs ${OTHER:?} $S/lb-$v > $S/lb-$v.txt 2>&1; echo "$v exit $?"; done
