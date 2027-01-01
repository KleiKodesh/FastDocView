# long-pictures.sh <chrome-headless-shell> [first] [last]: random tables of 100 to 220 rows with pictures, some text goes round, in their cells (long-pictures.txt): each page with its own rows beside the same page with the
# whole table, and the words on no page or on two, before and after a key. Some 40 s a document. "lostOwn", "twiceOwn": as the page draws it; "lostWhole", "twiceWhole": with the whole table laid out on it.
H=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd); V=${FDV:-$(cd "$H/../.." && pwd)}/paged-view; C=$V/playwright/longPictures.tmp.mjs
python3 - "$V/playwright/keptPagesCheck.mjs" "$H/long-pictures.txt" "$C" <<'P'
import sys
check, maker, made = sys.argv[1:]
s = open(check, encoding='utf8').read(); at = s.index("  // a table all of whose rows keep, in a section")
s = s[:at] + open(maker, encoding='utf8').read() + s[at:]
open(made, 'w', encoding='utf8').write(s.replace("if (only.test('text beside objects')) {", "if (only.test('text beside objects') || only.test('LOST')) {").replace("tell('a line above", "if (!only.test('LOST')) tell('a line above").replace("for (const kind of [...INSIDE, 'several'", "if (!only.test('LOST')) for (const kind of [...INSIDE, 'several'"))
P
cd "$V"; PAGED_VIEW_BROWSER=${1:?a browser} SEEDS="[${2:-1},${3:-3}]" node "$C" --only LOST; rm -f "$C"
