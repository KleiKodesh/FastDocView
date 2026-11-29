# Writes test-data/torat-emet-display-rules/torat-emet-display-rules-v1.txt (Torat Emet CosmeticsType display rules; ToratEmetDisplayRulesTest).
import os
here = os.path.dirname(os.path.abspath(__file__))
out = os.path.join(here, '..', 'test-data', 'torat-emet-display-rules')
os.makedirs(out, exist_ok=True)
cosmetics = ("#rep={{{{=BB^^}}}}=EE^^<<<<=" "#rep2={{=  _nbsp;(^^}}=)" "#rep4=DDD=<small> <script>ExpandCollapse(false, '*');</script> </small>"
             "#rep5=QQ=''" "#rep10=XX=ten" "#rep9=XX=nine" "#rep20xxx=zz=ZZ" "#rep6=CC=<span style=''color:#A83963;''>c</span>"
             "#rep7=BB=<b>(^^EE=)</b>" "#pr2=<br><hr><br><center>#su2=</center>#bs2=24#MIX1=0,1,50#nik=1")
lines = [
    "&UniqueId=9&CosmeticsType=" + cosmetics + "&PutNewLinesAsIs=0&ForcedBookName=Rules",
    "$ Rules",
    "# H {{n}}",
    "a {{word}} b",
    "c {{{{x}}}} d",
    "q<<<<-r",
    "DDD z",
    "QQ XX zz CC",
    "((p)) {{(q)}}",
    "! {{1}} t {{u}}",
]
with open(os.path.join(out, 'torat-emet-display-rules-v1.txt'), 'w', encoding='ascii', newline='') as f:
    f.write('\r\n'.join(lines) + '\r\n')
