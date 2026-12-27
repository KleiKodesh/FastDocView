using System.Text; using System.Text.RegularExpressions; using FastDocView.Docx; using FastDocView; using FastDocView.Tests;
static class RevCount { public static void Go(){ string dir=Path.Combine(TestReport.OutputDirectory,"revcount"); Directory.CreateDirectory(dir); string path=Path.Combine(dir,"t.docx");
  string P(string t)=>$"<w:p>{(t==""?"":$"<w:r><w:t>{t}</w:t></w:r>")}</w:p>"; string C(string c)=>$"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{c}</w:tc>";
  string T(params string[] cells)=>"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>"+$"<w:tr>{C(cells[0])}{C(cells[1])}</w:tr><w:tr>{C(cells[2])}{C(cells[3])}</w:tr></w:tbl>";
  string S(string c)=>$"<w:sdt><w:sdtPr><w:id w:val=\"7\"/></w:sdtPr><w:sdtContent>{c}</w:sdtContent></w:sdt>";
  var docs=new (string,string)[]{ ("plain table",P("before")+T(P("one")+P("two"),P("three"),P(""),P("four"))+P("after")+P("end")),
   ("nested",P("before")+T(P("one")+P("two"),P("three"),P("")+T(P("in1"),P("in2"),P("in3"),P("in4"))+P(""),P("four"))+P("after")+P("end")),
   ("blank before table",P("a")+P("")+T(P("one")+P(""),P("three"),P(""),P("four"))+P("")+P("end")),
   ("bookmark between",P("one")+"<w:bookmarkStart w:id=\"1\" w:name=\"m\"/><w:bookmarkEnd w:id=\"1\"/>"+P("two")+P("three")),
   ("control",P("one")+S(P("two")+P("three"))+P("four")),
   ("control of one",P("one")+S(P("two"))+P("three")),("two controls",P("one")+S(P("two"))+S(P("three"))+P("four")),
   ("control in a control",P("one")+S(S(P("two")))+P("three")),("control, blank",P("one")+S(P("two"))+P("")+P("three")),("control of two, blank",P("one")+S(P("two")+P("x"))+P("")+P("three")),("control with table",P("one")+S(T(P("one"),P("three"),P(""),P("four"))+P("two"))+P("three")),
   ("control in a cell",T(P("one")+S(P("two"))+P("three"),P("x"),P("y"),P("z"))+P("end")) };
  foreach(var (name,body) in docs) foreach(string e in new[]{@"\n",@"\n+",@"two\n",@"\ntwo",@"(?<=\n)two",@"\n\n"}){ DocxFindReplaceTest.WritePackage(path,body); using var d=DocxWindowedDocument.Open(path,new WordIndexPolicy{ForcedMode=WordIndexMode.InMemory}); d.ScanAhead(int.MaxValue); var f=new DocxExpressionFind(e,true,false);
    int n=d.FindPlain(f,0,0,int.MaxValue,int.MaxValue,int.MaxValue,int.MaxValue).Places.Length/2; string was=string.Join("|",d.FindTexts(0,int.MaxValue).Texts.Select(t=>t??"(none)")); var o=d.ApplyParagraphEdit(0,new DocxParagraphReplacePlain(0,d.BlockCount-1,int.MaxValue,f,new DocxReplaceText("_",true,false))); string xml=string.Concat(Enumerable.Range(0,d.BlockCount).Select(d.BlockXml)); string now=string.Join("|",d.FindTexts(0,int.MaxValue).Texts.Select(t=>t??"(none)"));
    string V(string s)=>s.Replace('\r','/').Replace('\x07','#'); if(e==@"\n") Console.WriteLine($"{name}: {V(was)}"); Console.WriteLine($"   {e,-11} found {n}, replaced {o.Replaced}, left {o.LeftOutMatches}: {V(now)}"); if(name.Contains("control")&&(e==@"\n"||e==@"\n\n")&&o.Replaced>0) Console.WriteLine("      "+xml.Replace(" w:val=\"7\"","")); } } }
