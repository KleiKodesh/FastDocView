import uno,sys,time,subprocess,os
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from mk import *
from com.sun.star.beans import PropertyValue
D=os.path.dirname(os.path.abspath(__file__))
p=subprocess.Popen(['soffice','--headless','--norestore',f'-env:UserInstallation=file://{D}/profile','--accept=socket,host=127.0.0.1,port=2093;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
ctx=uno.getComponentContext(); res=ctx.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',ctx)
for i in range(60):
  try: c=res.resolve('uno:socket,host=127.0.0.1,port=2093;urp;StarOffice.ComponentContext'); break
  except Exception: time.sleep(1)
smgr=c.ServiceManager; desk=smgr.createInstanceWithContext('com.sun.star.frame.Desktop',c); disp=smgr.createInstanceWithContext('com.sun.star.frame.DispatchHelper',c)
def run(name,body,steps):
  f=f'{D}/t.docx'; make(f,body)
  h=PropertyValue(); h.Name='Hidden'; h.Value=False
  d=desk.loadComponentFromURL('file://'+f,'_blank',0,(h,))
  ctl=d.CurrentController; fr=ctl.Frame
  def show():
    vc=ctl.ViewCursor; t=vc.Text; b=t.createTextCursorByRange(vc.Start); 
    b.gotoStartOfParagraph(True); before=''.join(por(b))
    par=t.createTextCursorByRange(vc.Start); par.gotoStartOfParagraph(False); par.gotoEndOfParagraph(True)
    return before+'|', ''.join(por(par))
  def por(cur):
    out=[]
    e=cur.createEnumeration()
    while e.hasMoreElements():
      q=e.nextElement()
      if not q.supportsService('com.sun.star.text.Paragraph'): continue
      ee=q.createEnumeration()
      while ee.hasMoreElements():
        x=ee.nextElement(); k=x.TextPortionType
        out.append(x.String if k=='Text' else '*' if k=='Frame' else '{'+k[:7]+'}')
    return out
  def go(cmd):
    disp.executeDispatch(fr,'.uno:'+cmd,'',0,())
  out=[]
  for s in steps:
    n,_,cmd=s.rpartition('*')
    for _ in range(int(n or 1)): go(cmd)
    if s!=steps[0]: out.append(f'{cmd}: {show()}')
    else: out.append(f'start {show()}')
  print(name,'||',' ; '.join(out)); d.close(True)
try:
  P=lambda x:f'<w:p>{x}</w:p>'
  for name,x in (('ab[XY] cd',P(T('ab')+SDT(T('XY'))+T(' cd'))),('ab [XY] cd',P(T('ab ')+SDT(T('XY'))+T(' cd')))):
    n=8 if name[2]=='[' else 9
    run(name+' prev from behind the space',x,['GoToEndOfPara','2*GoLeft','DelToStartOfWord','DelToStartOfWord','DelToStartOfWord'])
    run(name+' prev from behind it',x,['GoToEndOfPara','3*GoLeft','DelToStartOfWord','DelToStartOfWord','DelToStartOfWord'])
    run(name+' next from ab',x,['2*GoRight','DelToEndOfWord','DelToEndOfWord','DelToEndOfWord'])
    run(name+' walk',x,['GoToStartOfDoc']+['GoToNextWord']*5)
  e=P(T('ab')+SDT('')+T('cd'))
  run('empty control Delete at 2',e,['2*GoRight']+['Delete']*4)
finally:
  try: desk.terminate()
  except Exception: pass
  p.wait(20)
