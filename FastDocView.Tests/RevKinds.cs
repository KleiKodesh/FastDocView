using FastDocView; using FastDocView.Docx;
namespace FastDocView.Tests;
/// <summary>A document for each kind of block that may stand between two paragraphs, with what a line end finds there: the files go to LibreOffice too (rev-kinds.py).</summary>
internal static class RevKinds { public static void Go(string dir){ Directory.CreateDirectory(dir);
  string P(string t,string pr="")=>$"<w:p>{(pr==""?"":$"<w:pPr>{pr}</w:pPr>")}{(t==""?"":$"<w:r><w:t>{t}</w:t></w:r>")}</w:p>"; string R(string c)=>$"<w:p><w:r>{c}</w:r></w:p>";
  string C(string c)=>$"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{c}</w:tc>"; string T(string a,string b)=>$"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr>{C(a)}{C(b)}</w:tr></w:tbl>";
  string S(string c)=>$"<w:sdt><w:sdtPr><w:id w:val=\"7\"/></w:sdtPr><w:sdtContent>{c}</w:sdtContent></w:sdt>";
  string pict="<w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:40pt;height:40pt\"/></w:pict>";
  string F(string t)=>$"<w:r><w:fldChar w:fldCharType=\"{t}\"/></w:r>";
  var docs=new (string,string)[]{ ("01 paragraphs",P("a")+P("b")+P("c")),("02 bookmark between",P("a")+"<w:bookmarkStart w:id=\"1\" w:name=\"m\"/><w:bookmarkEnd w:id=\"1\"/>"+P("b")+P("c")),
   ("03 table",P("a")+T(P("x")+P("y"),P("z"))+P("b")+P("c")),("04 nested table",P("a")+T(P("x")+T(P("p")+P("q"),P("r"))+P("y"),P("z"))+P("b")),
   ("05 control",P("a")+S(P("x")+P("y"))+P("b")),("06 control, table first",P("a")+S(T(P("x"),P("z"))+P("y"))+P("b")),
   ("07 picture alone",P("a")+R(pict)+P("b")),("08 page break alone",P("a")+R("<w:br w:type=\"page\"/>")+P("b")),("09 page break before",P("a")+P("b","<w:pageBreakBefore/>")+P("c")),
   ("10 section, next page",P("a")+P("b","<w:sectPr><w:type w:val=\"nextPage\"/><w:pgSz w:w=\"8000\" w:h=\"12000\"/></w:sectPr>")+P("c")),
   ("11 section, continuous",P("a")+P("b","<w:sectPr><w:type w:val=\"continuous\"/><w:cols w:num=\"2\"/></w:sectPr>")+P("c")),
   ("12 blank before table",P("a")+P("")+T(P("one")+P(""),P("three"))+T(P(""),P("four"))+P("")+P("end")),
   ("13 field over ends",P("a")+$"<w:p>{F("begin")}<w:r><w:instrText>TOC \\o</w:instrText></w:r>{F("separate")}<w:r><w:t>x</w:t></w:r></w:p>"+$"<w:p><w:r><w:t>y</w:t></w:r>{F("end")}</w:p>"+P("b")+P("c")),
   ("16 breaks in the text",P("a")+"<w:p><w:r><w:t>one</w:t><w:br/><w:t>two</w:t><w:br w:type=\"page\"/><w:t>three</w:t><w:br w:type=\"column\"/><w:t>four</w:t></w:r></w:p>"+P("b")),
   ("14 formula alone",P("a")+"<w:p><m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara></w:p>"+P("b")),
   ("15 altChunk-like other",P("a")+"<w:customXml w:element=\"e\">"+P("x")+P("y")+"</w:customXml>"+P("b")) };
  foreach(var (name,body) in docs){ string path=Path.Combine(dir,name+".docx"); DocxFindReplaceTest.WritePackage(path,body); using var d=DocxWindowedDocument.Open(path,new WordIndexPolicy{ForcedMode=WordIndexMode.InMemory}); d.ScanAhead(int.MaxValue); var t=d.FindTexts(0,int.MaxValue);
    string V(string? s)=>s is null?"(none)":s.Replace('\r','/').Replace('\x07','#').Replace('\n','~'); var x=d.FindPlain(new DocxExpressionFind(@"\n",true,false),0,0,d.BlockCount-1,int.MaxValue,int.MaxValue,int.MaxValue);
    var at=Enumerable.Range(0,x.Places.Length/2).Select(i=>{ string? s=t.Texts[x.Places[2*i]]; int o=x.Places[2*i+1]; int from=o==0?0:s!.LastIndexOfAny(['\r','\x07','\n'],o-1)+1; return "'"+s!.Substring(from,o-from)+"'"; });
    Console.WriteLine($"{name}: {string.Join(" | ",t.Texts.Take(d.BlockCount).Select(V))}  ours: {string.Join(" ",at)}"); if(body.Contains("w:type=\"page\"")){ var o=d.ApplyParagraphEdit(0,new DocxParagraphReplacePlain(0,d.BlockCount-1,int.MaxValue,new DocxExpressionFind(@"\n",true,false),new DocxReplaceText("_",true,false))); Console.WriteLine($"   replaced {o.Replaced}, left {o.LeftOutMatches}: {string.Concat(Enumerable.Range(0,d.BlockCount).Select(d.BlockXml))}"); } } } }
