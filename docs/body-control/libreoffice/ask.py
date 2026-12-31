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
  a=P(T('ab cd')+PIC+T('ef gh'))
  b=P(T('ab ')+PIC+T(' gh'))
  for n,body in (('cd*ef',a),('ab * gh',b),('pic pic',P(T('ab')+PIC+PIC+T('gh')))):
    run(n+' right',body,['GoToStartOfDoc']+['GoToNextWord']*5)
    run(n+' left',body,['GoToEndOfPara']+['GoToPrevWord']*5)
  for i in range(3,8):
    run(f'cd*ef delprev at {i}',a,[f'{i}*GoRight','DelToStartOfWord']); run(f'cd*ef delnext at {i}',a,[f'{i}*GoRight','DelToEndOfWord'])
  for i in range(2,6):
    run(f'ab * gh delprev at {i}',b,[f'{i}*GoRight','DelToStartOfWord']); run(f'ab * gh delnext at {i}',b,[f'{i}*GoRight','DelToEndOfWord'])
  for lock in ('','sdtLocked','contentLocked'):
    s=P(T('ab')+SDT(T('XY'),lock)+T('cd'))
    run(f'control {lock} walk',s,['GoToStartOfDoc']+['GoRight']*8)
    run(f'control {lock} BS from end-2',s,['GoToEndOfPara','2*GoLeft','SwBackspace','SwBackspace','SwBackspace','SwBackspace','SwBackspace'])
    run(f'control {lock} BS after cd',s,['GoToEndOfPara']+['SwBackspace']*7)
    run(f'control {lock} Delete at 2',s,['2*GoRight']+['Delete']*6)
    run(f'control {lock} Delete from 0',s,['GoToStartOfDoc']+['Delete']*7)
finally:
  try: desk.terminate()
  except Exception: pass
  p.wait(20)
