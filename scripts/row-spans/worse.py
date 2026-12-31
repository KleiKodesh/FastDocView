import sys,re,collections
def load(p):
    d={}
    for l in open(p):
        m=re.match(r'(SAME|DIFF|PINNED) (\S+) ([^:]*)',l)
        if m: d[(m[2],m[3])]=m[1],l
    return d
a,b=load(sys.argv[1]),load(sys.argv[2]); print(collections.Counter(a[k][0]+'->'+b[k][0] for k in b if k in a))
for k in b:
    if k in a and a[k][0]!='DIFF' and b[k][0]=='DIFF': print(b[k][1][:330].strip())
