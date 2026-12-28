using System.Text; using System.Text.Json; using System.Diagnostics; using FastDocView; using FastDocView.Docx;
namespace FastDocView.Tests;
/// <summary>The places a find tells of the documents in a folder, one JSON line each: compared between two versions of the library, and with the page's engine. With "steps": Find next, and the replace of the places one by one or together, beside Replace All.</summary>
internal static class RevPlaces {
  public static readonly string[] Lines=["^a","b$","^$","^.*$","$","^",@"\bab\b","a(?=b)","(?<=a)b","ab","x*$","a?","^(a|b)",@"\w+$","(?<!a)b","(?!a)b"];
  public static readonly string[] Ends=[@"\n",@"\n+",@"\n\n",@"\s*\n",@"(\w*)\n(\w*)",@"b\n",@"\na",@"(?<=a)\n",@"(?<=\n)a",@"a$\n^",@"\n\b",@"\b\n",@"(.*)\n",@"[ \n]+",@"\n$",@"^\n",@"(a|b)\n+(a|b)",@"a\n?",@"(?<=\n\s*)b",@"\n(?=\W*a)",@"\n*b",@"(?<!\n)a",@"b(?!\n)",@"\w(?!\n)",@"(?<!\n)\w",@"(?<=\n)\w",@"\w$(?!\n)",@"(?<!\n)^\w",@"\w\n\b",@"\w\n?$"];
  static string All(DocxWindowedDocument d)=>string.Concat(Enumerable.Range(0,d.BlockCount).Select(d.BlockXml));
  static int[] Four(DocxPlainMatches x){ var p=new int[x.Places.Length*2]; for(int i=0;i<x.Places.Length;i+=2){ p[2*i]=x.Places[i]; p[2*i+1]=x.Places[i+1]; p[2*i+2]=x.Ends is {} e?e[i]:x.Places[i]; p[2*i+3]=x.Ends is {} z?z[i+1]:x.Places[i+1]+x.Lengths![i/2]; } return p; }
  static int[] Whole(DocxWindowedDocument d,DocxTextFind f){ var p=new List<int>(); int b=0,at=0; while(true){ var x=d.FindPlain(f,b,at,d.BlockCount-1,int.MaxValue,int.MaxValue,int.MaxValue,null,false,"",new DocxFindStart(0,0,at>0)); p.AddRange(Four(x)); if(x.NextBlock<0) return p.ToArray(); b=x.NextBlock; at=Math.Max(0,x.NextOffset); } }
  public static void Go(string dir,string to,bool steps){ using var o=new StreamWriter(to); var kinds=new Dictionary<string,int>(); int bad=0,docs=0,stepped=0,ones=0,seen=0;
    foreach(string path in Directory.GetFiles(dir,"*.docx").OrderBy(p=>p,StringComparer.Ordinal)){ docs++;
      using var d=DocxWindowedDocument.Open(path,new WordIndexPolicy{ForcedMode=WordIndexMode.InMemory}); d.ScanAhead(int.MaxValue); var t=d.FindTexts(0,int.MaxValue); int bc=d.BlockCount;
      var edges=(Array?)t.GetType().GetProperty("Edges")?.GetValue(t);
      var q=new Dictionary<string,int[]>();
      foreach(string e in Lines.Concat(Ends)){ var f=new DocxExpressionFind(e,true,false); int[] p=Whole(d,f); q[e]=p;
        if(!steps) continue; void Bad(string what){ kinds[e+" "+what.Split(" ")[0]]=kinds.GetValueOrDefault(e+" "+what.Split(" ")[0])+1; if(bad++<0) Console.WriteLine($"{Path.GetFileName(path)} /{e}/ {what}"); }
        // Find next, as the page asks: from the end of the last match (past an empty one)
        var next=new List<int>(); int b=0,at=0; for(int n=0;n<=p.Length/4+3;n++){ var one=Four(d.FindPlain(f,b,at,bc-1,int.MaxValue,1,int.MaxValue,null,true,"",new DocxFindStart(0,0,false))); if(one.Length==0) break; 
          int k=0; if(next.Count>0&&one.Take(4).SequenceEqual(next.Skip(next.Count-4))){ if(one.Length<8){ // the empty one again: from the next place on
              int len=t.Texts[b]?.Length??0; if(at<len) at++; else { b++; at=0; if(b>=bc) break; } n--; continue; } k=4; }
          next.AddRange(one.Skip(k).Take(4)); b=one[k+2]; at=one[k+3]; }
        stepped++; if(p.Length>0&&!next.Where((_,i)=>i%4<2).SequenceEqual(p.Where((_,i)=>i%4<2))) { seen++; if(Ends.Contains(e)||true) Bad($"next [{string.Join(",",next)}] list [{string.Join(",",p)}]"); }
        // the places replaced as the page hands them over, and by Replace All
        if(p.Length==0) continue; string was=All(d); const string X="Q";
        string Try(DocxParagraphEdit edit,int block,out int made,out int left){ made=left=0; try{ var r=d.ApplyParagraphEdit(block,edit); (made,left)=(r.Replaced,r.LeftOutMatches); }catch(DocxEditRefusedException x){ return "refused "+x.Message; } string now=All(d); if(now!=was) d.Undo(); if(All(d)!=was) Bad("undo"); return now; }
        DocxTextChange At(int i)=>new(p[i],p[i+1],p[i+2],p[i+3],X);
        var each=Enumerable.Range(0,p.Length/4).Select(i=>At(4*i)).ToArray();
        string whole=Try(new DocxParagraphReplacePlain(0,bc-1,int.MaxValue,f,new DocxReplaceText(X,true,false)),0,out int m1,out int l1), given=Try(new DocxParagraphReplaceEach(each[^1].EndBlock,each),each[0].Block,out int m2,out int l2);
        if(whole!=given||l1!=l2||m1!=m2) Bad($"replace all {m1}/{l1}, by the places {m2}/{l2}{(whole!=given?" other text":"")}"); if(m1+l1!=each.Length) Bad($"found {each.Length}, replaced {m1}, left {l1}");
        var pick=each[(docs*7)%each.Length]; string single=Try(new DocxParagraphReplaceEach(pick.EndBlock,[pick]),pick.Block,out int m3,out int l3); ones++; if(m3+l3!=1||(m3==1)!=(single!=was)) Bad($"one {pick}: {m3}/{l3} {(single==was?"nothing changed":single.StartsWith("refused")?single:"changed")}"); }
      o.WriteLine(JsonSerializer.Serialize(new{name=Path.GetFileName(path),texts=t.Texts.Take(bc),marks=t.Marks.Take(bc),edges=edges is null?null:Enumerable.Range(0,bc).Select(i=>Convert.ToInt32(edges.GetValue(i))),q})); }
    Console.WriteLine($"{docs} documents{(steps?$", {stepped} searches stepped through ({seen} otherwise), {ones} places replaced alone, {bad} faults":"")}"); foreach(var k in kinds) Console.WriteLine($"  /{k.Key}: {k.Value}"); }
  public static void Time(string kind){ string dir=Path.Combine(TestReport.OutputDirectory,"rev-time"); Directory.CreateDirectory(dir); string path=Path.Combine(dir,"t.docx"); var b=new StringBuilder(); var r=new Random(5);
    string P()=>$"<w:p><w:r><w:t xml:space=\"preserve\">{string.Join(" ",Enumerable.Range(0,3+r.Next(12)).Select(_=>new[]{"\u05D0\u05D1\u05D2","\u05E9\u05DC\u05D5\u05DD","ab","\u05D3\u05D1\u05E8"}[r.Next(4)]))}</w:t></w:r></w:p>";
    void T(int rows){ b.Append("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>"); for(int y=0;y<rows;y++) b.Append($"<w:tr><w:tc><w:tcPr/>{P()}{P()}</w:tc><w:tc><w:tcPr/>{P()}</w:tc></w:tr>"); b.Append("</w:tbl>"); }
    if(kind=="one") { for(int i=0;i<25000;i++) b.Append(P()); T(2500); for(int i=0;i<25000;i++) b.Append(P()); } else if(kind=="many") for(int i=0;i<500;i++){ for(int k=0;k<100;k++) b.Append(P()); T(5); } else if(kind.StartsWith("controls")) for(int i=0;i<int.Parse(kind.Substring(8));i++) b.Append(i%3!=1?P():$"<w:sdt><w:sdtPr><w:id w:val=\"{i+1}\"/></w:sdtPr><w:sdtContent>{P()}</w:sdtContent></w:sdt>"); else if(kind=="empty") for(int i=0;i<57500;i++) b.Append(i%2==0?P():"<w:p/>"); else if(kind=="allempty") for(int i=0;i<57500;i++) b.Append("<w:p/>"); else for(int i=0;i<57500;i++) b.Append(P());
    DocxFindReplaceTest.WritePackage(path,b.ToString());
    foreach(string e in new[]{@"\n",@"\n\n",@"b\n(?=a)","ab$","ab"}){ var times=new List<double>(); var rep=new List<double>(); int n=0,m=0; for(int k=0;k<7;k++){ using var d=DocxWindowedDocument.Open(path,new WordIndexPolicy{ForcedMode=WordIndexMode.InMemory}); d.ScanAhead(int.MaxValue); var f=new DocxExpressionFind(e,true,false);
        var w=Stopwatch.StartNew(); n=Whole(d,f).Length/4; times.Add(w.Elapsed.TotalMilliseconds);
        w.Restart(); m=d.ApplyParagraphEdit(0,new DocxParagraphReplacePlain(0,d.BlockCount-1,int.MaxValue,f,new DocxReplaceText("x",true,false))).Replaced; rep.Add(w.Elapsed.TotalMilliseconds); }
      times.Sort(); rep.Sort(); Console.WriteLine($"{kind,-5} /{e}/ found {n}, find {times[3]:0} ms ({times[0]:0}-{times[6]:0}); replaced {m}, {rep[3]:0} ms ({rep[0]:0}-{rep[6]:0})"); } }
}
