cd /home/user/work; rm -f tabs2.txt
for a in "147 --rounds 8" "131 --rounds 8" "147 --rounds 8 --seed 2300 --scale 1.25" "131 --rounds 8 --seed 2300 --scale 0.9"; do echo "== $a"; W=3000 T=2400 bash hard.sh /home/user/work/moved-up $a 2>&1 | cut -c1-2500; done > tabs2.txt; echo TABS2DONE >> tabs2.txt
