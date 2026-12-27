# What LibreOffice's own search finds as a paragraph's end ($) in each document of a folder: python3 rev-kinds.py <folder>
import sys,os,glob,time,tempfile,subprocess,uno
from com.sun.star.beans import PropertyValue
p=subprocess.Popen(['soffice','--headless','--norestore','-env:UserInstallation='+uno.systemPathToFileUrl(tempfile.mkdtemp())+'','--accept=pipe,name=revk;urp;'])
c=uno.getComponentContext(); r=c.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',c)
for _ in range(60):
    try: x=r.resolve('uno:pipe,name=revk;urp;StarOffice.ComponentContext'); break
    except Exception: time.sleep(.5)
desk=x.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',x)
h=PropertyValue(); h.Name='Hidden'; h.Value=True
def ends(d,q):
    s=d.createSearchDescriptor(); s.SearchRegularExpression=True; s.SearchString=q; f=d.findAll(s); out=[]
    for i in range(f.Count):
        o=f.getByIndex(i); k=o.getText().createTextCursorByRange(o.getStart()); k.gotoStartOfParagraph(True); out.append("'"+k.getString()+"'")
    return out
for f in sorted(glob.glob(sys.argv[1]+'/*.docx')):
    d=desk.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(f)),'_blank',0,(h,))
    print(os.path.basename(f)[:-5]+':  LibreOffice $:',' '.join(ends(d,'$')),'  ^$:',' '.join(ends(d,'^$')))
    d.close(True)
desk.terminate(); p.wait(20)
