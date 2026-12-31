import io,os,sys,tarfile,urllib.request
from fontTools.ttLib import TTFont
sys.stdout.reconfigure(encoding='utf-8')
W=os.path.join(os.environ['WINDIR'],'Fonts')
get=lambda u: io.BytesIO(urllib.request.urlopen(u,timeout=60).read())
G='https://raw.githubusercontent.com/google/fonts/main/ofl/'
free={}
for n,u in {'David Libre':'davidlibre/DavidLibre-Regular.ttf','Frank Ruhl Libre':'frankruhllibre/FrankRuhlLibre%5Bwght%5D.ttf','Miriam Libre':'miriamlibre/MiriamLibre%5Bwght%5D.ttf','Noto Serif Hebrew':'notoserifhebrew/NotoSerifHebrew%5Bwdth,wght%5D.ttf','Alef':'alef/Alef-Regular.ttf','Tinos':'tinos/Tinos-Regular.ttf','Cousine':'cousine/Cousine-Regular.ttf'}.items():
  try: free[n]=TTFont(get(G+u))
  except Exception as e: print('PROBE not read',n,e)
try:
  t=tarfile.open(fileobj=get('https://downloads.sourceforge.net/project/culmus/culmus/0.133/culmus-0.133.tar.gz'))
  for m in t.getmembers():
    b=os.path.basename(m.name)
    if b in('DavidCLM-Medium.otf','DavidCLM-Medium.ttf','FrankRuehlCLM-Medium.ttf','MiriamCLM-Book.ttf','MiriamMonoCLM-Book.ttf','NachlieliCLM-Light.otf','NachlieliCLM-Light.ttf','AharoniCLM-Book.otf','AharoniCLM-Book.ttf','HadasimCLM-Regular.ttf','KeterYG-Medium.ttf'): free[b]=TTFont(io.BytesIO(t.extractfile(m).read()))
except Exception as e: print('PROBE culmus',e)
heb=[chr(c) for c in range(0x5d0,0x5eb)]+[' ','.',',']
def widths(f):
  c=f.getBestCmap(); u=f['head'].unitsPerEm; return {h:f['hmtx'][c[ord(h)]][0]/u for h in heb if ord(h) in c}
def line(f): h=f['hhea']; return (h.ascent-h.descent+h.lineGap)/f['head'].unitsPerEm
for w in ('david.ttf','frank.ttf','mriam.ttf','mriamc.ttf','nrkis.ttf','ahronbd.ttf','rod.ttf','lvnm.ttf'):
  p=os.path.join(W,w)
  if not os.path.exists(p): print('PROBE no',w); continue
  a=TTFont(p); wa=widths(a); r=[]
  for n,f in free.items():
    wf=widths(f); k=[h for h in wa if h in wf]
    if k: r.append((max(abs(wa[h]-wf[h]) for h in k),sum(wf[h] for h in k)/sum(wa[h] for h in k),n,line(f)))
  for d,q,n,l in sorted(r)[:4]: print(f'PROBE {w} (line {line(a):.3f}) ~ {n}: largest letter difference {d:.3f} em, all letters {q:.3f} of the width, line {l:.3f}')
