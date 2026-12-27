# Two recordings of paged-layout-golden.yml (sides ["base"]) beside one another, from their jobs' logs: every document with other page starts, status or letters, and where its pages part first.
#   gh api repos/KleiKodesh/FastDocView/actions/jobs/<job>/logs > <folder>/base-<shard>.log        (one file per job)
#   python3 -I compareRecordings.py <folder before> <folder after>
# recordGolden.mjs compares a recording with the golden files and writes them.
import re,glob,sys,os
c=[l.strip() for l in open(os.path.join(os.path.dirname(os.path.abspath(__file__)),'layout-corpus.txt'))]
def rd(d):
    g,s,l,o={}, {}, {}, []
    for f in sorted(glob.glob(d+'/*.log')):
        for x in open(f,errors='ignore'):
            m=re.match(r'\S+ (GOLDEN|STATS|LETTERS|HOLE|REQUEST-FAILED|BROWSER) ?(.*)',x)
            if not m: continue
            k,v=m[1],m[2].strip()
            if k in('HOLE','REQUEST-FAILED','BROWSER'): o.append((f[-10:],k,v[:300])); continue
            i=int(v.split()[0]); r=v.split(' ',1)[1] if ' ' in v else ''
            if k=='GOLDEN': g[i]=r.split()
            elif k=='STATS': s[i]=(re.search(r'status=(\S+)',r)or[0,'?'])[1]
            else:
                q=re.search(r'lost=(\d+) twice=(\d+)',r); l[i]=(int(q[1]),int(q[2])) if q else r
    return g,s,l,o
br=lambda s:','.join(s.split('|')[0].split(',')[:4])
a,b=rd(sys.argv[1]),rd(sys.argv[2])
print('documents',len(a[0]),len(b[0])); [print(x) for x in b[3]]
for i in sorted(b[0]):
    if i not in a[0]: print(i,'only in new',c[i-1]); continue
    x,y=a[0][i],b[0][i]; w=a[2].get(i),b[2].get(i)
    if x!=y or w[0]!=w[1] or a[1].get(i)!=b[1].get(i):
        n=sum(p not in set(map(br,x)) for p in map(br,y)); k=next((j for j in range(min(len(x),len(y))) if br(x[j])!=br(y[j])),None)
        print(i,c[i-1].split('/')[-1],a[1].get(i),b[1].get(i),len(x)-1,'->',len(y)-1,'new starts',n,'letters',*w,'' if k is None else f'p{k}: {x[k][:60]} => {y[k][:60]}')
