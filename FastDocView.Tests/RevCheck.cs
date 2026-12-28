using System.Text; using System.Text.RegularExpressions; using System.Xml.Linq; using FastDocView; using FastDocView.Docx;
using DocumentFormat.OpenXml; using DocumentFormat.OpenXml.Packaging; using DocumentFormat.OpenXml.Validation;
namespace FastDocView.Tests;
internal static class RevCheck {
  const string NS="http://schemas.openxmlformats.org/wordprocessingml/2006/main", N14="http://schemas.microsoft.com/office/word/2010/wordml";
  const string Head="xmlns:w=\""+NS+"\" xmlns:w14=\""+N14+"\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\"";
  static readonly XNamespace w=NS, w14=N14;
  static Random r=new(1); static int id; static bool feat;
  static string A=" w:author=\"x\" w:date=\"2026-01-01T00:00:00Z\"";
  static readonly string[] Words=["ab","a","b","cd e","\u05D0\u05D1","\u05D2 \u05D3"," ","a b","x1",""];
  static List<int> notes=[], comments=[];
  static string Run_(string t,string p="",string tag="t")=>$"<w:r>{(p==""?"":$"<w:rPr>{p}</w:rPr>")}<w:{tag} xml:space=\"preserve\">{t}</w:{tag}></w:r>";
  static string Word()=>Words[r.Next(Words.Length)];
  static string Fmt(string t)=> t.Length>0&&t[0]>='\u05D0' ? "<w:rtl/>" : r.Next(4)==0?"<w:b/>":r.Next(6)==0?"<w:i/>":"";
  static string Para(bool sect=false,bool inCell=false){
    var b=new StringBuilder($"<w:p w14:paraId=\"{0x10000000+ ++id:X8}\" w14:textId=\"77777777\">");
    var p=new StringBuilder();
    int k=r.Next(6);
    if(k==0)p.Append("<w:pStyle w:val=\"H\"/>");
    if(k==1||r.Next(8)==0)p.Append("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>");
    if(k==2)p.Append("<w:bidi/>");
    if(k==3)p.Append($"<w:ind w:left=\"{r.Next(9)*100}\"/>");
    if(feat&&r.Next(8)==0)p.Append($"<w:rPr><w:{(r.Next(2)==0?"ins":"del")} w:id=\"{++id}\"{A}/></w:rPr>");
    if(sect)p.Append("<w:sectPr><w:pgSz w:w=\"8000\" w:h=\"12000\"/></w:sectPr>");
    if(feat&&r.Next(12)==0)p.Append($"<w:pPrChange w:id=\"{++id}\"{A}><w:pPr/></w:pPrChange>");
    if(p.Length>0)b.Append($"<w:pPr>{p}</w:pPr>");
    int n=r.Next(3)==0?0:1+r.Next(4);
    for(int i=0;i<n;i++){ string t=Word(); int f=feat?r.Next(14):99;
      switch(f){
        case 0: case 1: OpenB(b); b.Append(Run_(t,Fmt(t))); break;
        case 2: b.Append(Run_(t,Fmt(t))); CloseB(b); break;
        case 3: b.Append($"<w:ins w:id=\"{++id}\"{A}>{Run_(t,Fmt(t))}</w:ins>"); break;
        case 4: b.Append($"<w:del w:id=\"{++id}\"{A}>{Run_(t,Fmt(t),"delText")}</w:del>"); break;
        case 5: if(inCell&&false)break; int fn=1+notes.Count; notes.Add(fn); b.Append(Run_(t)+$"<w:r><w:footnoteReference w:id=\"{fn}\"/></w:r>"); break;
        case 6: int c=comments.Count; comments.Add(c); b.Append($"<w:commentRangeStart w:id=\"{c}\"/>"+Run_(t)); open.Add(c); break;
        case 7: CloseC(b); b.Append(Run_(t)); break;
        case 8: b.Append($"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{Run_("7")}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"); break;
        case 9: b.Append(Run_(t)+(r.Next(3) switch{ 0=>"<w:r><w:br/></w:r>", 1=>"<w:r><w:br w:type=\"page\"/></w:r>", _=>"<w:r><w:br w:type=\"column\"/></w:r>" })); break;
        case 10: b.Append($"<w:hyperlink w:anchor=\"q\">{Run_(t==""?"k":t)}</w:hyperlink>"); break;
        case 11: b.Append(Run_(t)+"<w:proofErr w:type=\"spellStart\"/>"); break;
        default: b.Append(Run_(t,Fmt(t))); break; } }
    if(feat&&r.Next(3)==0) CloseB(b); if(feat&&r.Next(3)==0) CloseC(b);
    return b.Append("</w:p>").ToString(); }
  static List<int> open=[], bms=[];
  static void OpenB(StringBuilder b){ int i=++id; bms.Add(i); b.Append($"<w:bookmarkStart w:id=\"{i}\" w:name=\"m{i}\"/>"); }
  static void CloseB(StringBuilder b){ foreach(int i in bms) b.Append($"<w:bookmarkEnd w:id=\"{i}\"/>"); bms.Clear(); }
  static void CloseC(StringBuilder b){ foreach(int i in open) b.Append($"<w:commentRangeEnd w:id=\"{i}\"/><w:r><w:commentReference w:id=\"{i}\"/></w:r>"); open.Clear(); }
  static string Table(int depth){ var b=new StringBuilder("<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>");
    int rows=1+r.Next(3); for(int y=0;y<rows;y++){ b.Append("<w:tr>"); bool span=r.Next(4)==0; for(int x=0;x<(span?1:2);x++){ b.Append("<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/>"+(span?"<w:gridSpan w:val=\"2\"/>":y>0&&r.Next(4)==0?"<w:vMerge/>":"")+"</w:tcPr>"); int n=1+r.Next(3); for(int i=0;i<n;i++){ if(depth<2&&r.Next(8)==0) b.Append(Table(depth+1)); if(Bare&&r.Next(10)==0) b.Append(Hollow); if(r.Next(8)==0) b.Append(Control()); else b.Append(Para(inCell:true)); if(feat&&i<n-1){ if(r.Next(4)==0) CloseB(b); if(r.Next(6)==0) OpenB(b); } } if(b.ToString().EndsWith("</w:sdt>")) b.Append(Para(inCell:true)); b.Append("</w:tc>"); } b.Append("</w:tr>"); }
    return b.Append("</w:tbl>").ToString(); }
  /// <summary>REV_LOCKS=2: some controls hold a control, or are around one paragraph only; 1: some are locked too (the model does not know a lock: its TEXT and leftout differ then).</summary>
  static readonly bool Locks=Environment.GetEnvironmentVariable("REV_LOCKS") is "1" or "2", Locked=Environment.GetEnvironmentVariable("REV_LOCKS")=="1";
  /// <summary>REV_BARE=1: some controls have no w:sdtPr, and some hold, or stand beside in a cell, one with nothing in it.</summary>
  static readonly bool Bare=Environment.GetEnvironmentVariable("REV_BARE")=="1"; const string Hollow="<w:sdt><w:sdtContent/></w:sdt>";
  static string Control(int depth=0){ string more=Locked&&r.Next(4)==0?$"<w:lock w:val=\"{(r.Next(3) switch{0=>"contentLocked",1=>"sdtContentLocked",_=>"sdtLocked"})}\"/>":""; var b=new StringBuilder(Bare&&r.Next(3)==0?"<w:sdt><w:sdtContent>":$"<w:sdt><w:sdtPr><w:id w:val=\"{++id}\"/>{more}</w:sdtPr><w:sdtContent>"); int n=Locks&&r.Next(2)==0?1:1+r.Next(5); for(int i=0;i<n;i++){ if(Bare&&r.Next(8)==0) b.Append(Hollow); b.Append(Locks&&depth<2&&r.Next(3)==0?Control(depth+1):Para(inCell:true)); if(feat&&i<n-1&&r.Next(4)==0){ if(r.Next(2)==0) CloseB(b); else OpenB(b); } } return b.Append("</w:sdtContent></w:sdt>").ToString(); }
  static string Entry(string path,string name){ using var z=System.IO.Compression.ZipFile.OpenRead(path); using var s=new StreamReader(z.GetEntry(name)!.Open()); return s.ReadToEnd(); }
  static void Write(string path,string body){ File.Delete(path); using var z=System.IO.Compression.ZipFile.Open(path,System.IO.Compression.ZipArchiveMode.Create);
    void E(string n,string t){ using var s=new StreamWriter(z.CreateEntry(n).Open(),new UTF8Encoding(false)); s.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"+t);}
    string ct="application/vnd.openxmlformats-officedocument.wordprocessingml.", rt="http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    string[] parts=["document","styles","numbering","footnotes","comments"];
    E("[Content_Types].xml","<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"+string.Concat(parts.Select(p=>$"<Override PartName=\"/word/{p}.xml\" ContentType=\"{ct}{(p=="document"?"document.main":p)}+xml\"/>"))+"</Types>");
    E("_rels/.rels",$"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{rt}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
    E("word/_rels/document.xml.rels","<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"+string.Concat(parts.Skip(1).Select((p,i)=>$"<Relationship Id=\"rId{i+1}\" Type=\"{rt}{p}\" Target=\"{p}.xml\"/>"))+"</Relationships>");
    E("word/document.xml",$"<w:document {Head}><w:body>{body}<w:sectPr/></w:body></w:document>");
    E("word/styles.xml",$"<w:styles {Head}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"N\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"H\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style></w:styles>");
    E("word/numbering.xml",$"<w:numbering {Head}><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
    E("word/footnotes.xml",$"<w:footnotes {Head}>"+"<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>"+string.Concat(notes.Select(n=>$"<w:footnote w:id=\"{n}\"><w:p><w:r><w:t>n</w:t></w:r></w:p></w:footnote>"))+"</w:footnotes>");
    E("word/comments.xml",$"<w:comments {Head}>"+string.Concat(comments.Select(n=>$"<w:comment w:id=\"{n}\"{A}><w:p><w:r><w:t>n</w:t></w:r></w:p></w:comment>"))+"</w:comments>"); }
  static HashSet<string> Valid(string path){ using var d=WordprocessingDocument.Open(path,false); return new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(d).Select(e=>$"{e.Description} [{e.Node?.LocalName}]").ToHashSet(); }
  static List<string> Faults(XDocument x){ var f=new List<string>(); var all=x.Descendants().ToList();
    string I(XElement e)=>(string?)e.Attribute(w+"id")??"";
    foreach(var (s,e) in new[]{("bookmarkStart","bookmarkEnd"),("commentRangeStart","commentRangeEnd")}){ var ss=all.Where(a=>a.Name==w+s).Select(I).ToList(); var es=all.Where(a=>a.Name==w+e).Select(I).ToList();
      if(ss.Distinct().Count()!=ss.Count||es.Distinct().Count()!=es.Count) f.Add($"{s} doubled"); foreach(var o in ss.Except(es).Concat(es.Except(ss))) f.Add($"{s} {o} unbalanced");
      foreach(var o in ss.Intersect(es)) if(all.FindIndex(a=>a.Name==w+s&&I(a)==o)>all.FindIndex(a=>a.Name==w+e&&I(a)==o)) f.Add($"{s} {o} order"); }
    foreach(var g in all.Select(a=>(string?)a.Attribute(w14+"paraId")).Where(a=>a!=null).GroupBy(a=>a).Where(g=>g.Count()>1)) f.Add("paraId doubled");
    var tr=all.Where(a=>a.Name==w+"ins"||a.Name==w+"del"||a.Name==w+"pPrChange").Select(I).ToList(); if(tr.Distinct().Count()!=tr.Count) f.Add("revision id doubled");
    foreach(var tc in all.Where(a=>a.Name==w+"tc")) if(tc.Elements().LastOrDefault(e=>!e.Name.LocalName.StartsWith("bookmark"))?.Name!=w+"p") f.Add("cell without last p");
    int d=0; foreach(var c in all.Where(a=>a.Name==w+"fldChar")){ var t=(string)c.Attribute(w+"fldCharType")!; d+=t=="begin"?1:t=="end"?-1:0; if(d<0)f.Add("field"); } if(d!=0)f.Add("field open"); return f; }
  static Dictionary<string,int> Count(XDocument x)=>new[]{"sectPr","footnoteReference","commentReference","bookmarkStart","tbl","tr","tc","fldChar","ins","del","pPrChange","hyperlink"}.ToDictionary(n=>n,n=>x.Descendants(w+n).Count(e=>e.Parent!.Name!=w+"rPr")).Concat(new[]{"ins","del"}.ToDictionary(n=>"mark "+n,n=>x.Descendants(w+n).Count(e=>e.Parent!.Name==w+"rPr"))).Concat(new[]{"page","column"}.ToDictionary(n=>"break "+n,n=>x.Descendants(w+"br").Count(e=>(string?)e.Attribute(w+"type")==n))).ToDictionary(k=>k.Key,k=>k.Value);
  static string Block(DocxWindowedDocument d)=>string.Join("|",Enumerable.Range(0,d.BlockCount).Select(d.BlockXml));
  // model
  /// <summary>A paragraph as the model reads it from the XML by itself: its text's characters with their kinds, the content controls around it, and whether the one after it is its neighbour.</summary>
  sealed class Pg{ public readonly List<(char C,char Kind,int At)> Chars=new(); public int Len; public List<XElement> Controls=new(); public bool Next,Sect,Null; public char Sep='|'; }
  static List<Pg>? Read(string[] xml,string?[] texts,int[]?[] marks){ var all=new List<Pg>(); Pg? last=null;
    void Text(Pg g,string t,int[]? mk,int start){ g.Len=t.Length; for(int c=0;c<=t.Length;c++){ bool field=false,brk=false; for(int k=0;mk is not null&&k+1<mk.Length;k+=2) if(mk[k]==c+start){ if(mk[k+1]==DocxParagraphFind.FieldMark) field=true; else if(mk[k+1]==DocxParagraphFind.BreakMark) brk=true; else if(mk[k+1]==mk[k]) g.Chars.Add((DocxTextFind.Mark,'\0',c)); } if(c<t.Length) g.Chars.Add((field?DocxTextFind.Mark:t[c],field?'\x01':brk?'\f':t[c],c)); } }
    for(int i=0;i<xml.Length;i++){ var e=XElement.Parse($"<x xmlns:w=\"{NS}\" xmlns:w14=\"{N14}\">{xml[i]}</x>").Elements().First(); string name=e.Name.LocalName;
      if(name is not("p" or "tbl" or "sdt")&&texts[i] is null){ if(name is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "proofErr") continue; all.Add(new Pg{Null=true}); last=null; continue; }
      if(texts[i] is null){ all.Add(new Pg{Null=true}); last=null; continue; }
      int from=all.Count; var cells=new List<int>();
      void Walk(XElement at,List<XElement> controls){ foreach(var c in at.Elements()) switch(c.Name.LocalName){
          case "p": var g=new Pg{Controls=controls,Sect=c.Element(w+"pPr")?.Element(w+"sectPr") is not null}; if(last is not null) last.Next=true; all.Add(g); last=g; break;
          case "tbl": last=null; foreach(var tc in c.Descendants(w+"tc").Where(q=>q.Ancestors(w+"tbl").First()==c)){ Walk(tc,new()); last=null; } break;
          case "sdt": if(!c.Descendants(w+"p").Any()) break; Walk(c.Element(w+"sdtContent")!,new(controls){c}); break; } }
      Walk(new XElement("x",e),new());
      var parts=Regex.Split(texts[i]!,"([\r\x07])"); if((parts.Length+1)/2!=all.Count-from) return null;
      for(int k=0,start=0;k<parts.Length;k+=2){ var g=all[from+k/2]; Text(g,parts[k],marks[i],start); start+=parts[k].Length+1; if(k+1<parts.Length) g.Sep=parts[k+1]=="\x07"?'#':'|'; } }
    return all; }
  /// <summary>What the text becomes: "|" a paragraph's end, "#" a cell's. Null: the document, or a change, is not in the model.</summary>
  static string? Model(string[] xml,string?[] texts,int[]?[] marks,Regex re,string with,out int left){ left=0; var ps=Read(xml,texts,marks); if(ps is null) return null;
    var made=new List<(int A,int Off,int B,int End,string Text)>();
    for(int f=0;f<ps.Count;){ int l=f; while(ps[l].Next) l++; if(ps[f].Null){ f=l+1; continue; }
      var t=new StringBuilder(); var where=new List<(int P,int Off,char Kind)>(); for(int p=f;p<=l;p++){ foreach(var c in ps[p].Chars){ t.Append(c.C); where.Add((p,c.At,c.Kind)); } where.Add((p,ps[p].Len,'B')); if(p<l) t.Append('\n'); }
      foreach(Match m in re.Matches(t.ToString())){ if(Enumerable.Range(m.Index,m.Length).Any(i=>where[i].Kind=='\f')) continue; int b=m.Index+m.Length; var z=where[b]; int end=z.Off; if(b>0&&b>m.Index&&where[b-1].P==z.P&&where[b-1].Kind=='\0') end=where[b-1].Off; 
        string text=Regex.Replace(with,@"\$(\d)",g=>{ var gr=m.Groups[int.Parse(g.Groups[1].Value)]; var q=new StringBuilder(); for(int i=gr.Index;i<gr.Index+gr.Length;i++) if(where[i].Kind>'\x01') q.Append(where[i].Kind=='\n'?'\v':where[i].Kind=='B'?'\n':where[i].Kind); return q.ToString(); });
        if(m.Length>0&&where[m.Index].P==z.P&&where[m.Index].Off==end) continue;      // a note's mark alone
        var one=(where[m.Index].P,where[m.Index].Off,z.P,end,text); if(Enumerable.Range(one.Item1,one.Item3-one.Item1).Any(p=>ps[p].Sect)){ left++; continue; } made.Add(one); }
      f=l+1; }
    static bool Lines(string q)=>q.Contains('\n'); bool Edge(int p)=>!ps[p].Controls.SequenceEqual(ps[p+1].Controls);
    if(made.Any(c=>Lines(c.Text)&&Enumerable.Range(c.A,c.B-c.A).Any(Edge))) return null;
    // a control goes whole into a paragraph with what is beside it, or its edge stays
    int[] First(){ var of=new int[ps.Count]; for(int p=0;p<ps.Count;p++) of[p]=p>0&&made.Any(c=>!Lines(c.Text)&&c.A<p&&c.B>=p)?of[p-1]:p; return of; }
    bool Whole(XElement c,int p){ var of=First(); int n=0; for(int q=0;q<ps.Count;q++) if(ps[q].Controls.Contains(c)){ n++; if(of[q]!=of[p]) return false; } return !c.Descendants(w+"tbl").Any()&&!c.Descendants(w+"sdt").Any(q=>!q.Descendants(w+"p").Any()); }
    for(bool again=true;again;){ again=false; var gone=made.Where(c=>Enumerable.Range(c.A,c.B-c.A).Any(p=>ps[p].Controls.Except(ps[p+1].Controls).Any(q=>!Whole(q,p))||ps[p+1].Controls.Except(ps[p].Controls).Any(q=>!Whole(q,p+1)))).ToList(); if(gone.Count>0){ left+=gone.Count; made=made.Except(gone).ToList(); again=true; } }
    var group=First(); bool Inline(XElement c,int p)=>Enumerable.Range(0,ps.Count).Any(q=>group[q]==group[p]&&!ps[q].Controls.Contains(c));
    var o=new StringBuilder(); int next=0,until=0,to=-1;      // until: the paragraph the last change goes to, up to its character `to`
    for(int p=0;p<ps.Count;p++){ var inline=ps[p].Controls.Where(c=>Inline(c,p)).ToList(); int done=until==p?Math.Max(0,to):until>p?int.MaxValue:0;
      for(int c=0;c<=ps[p].Len;c++){ while(next<made.Count&&made[next].A==p&&made[next].Off==c){ var m=made[next++]; bool atEnd=c==ps[p].Len;
            bool Shows(XElement q){ int l=Enumerable.Range(0,ps.Count).Last(k=>ps[k].Controls.Contains(q)),f=Enumerable.Range(0,ps.Count).First(k=>ps[k].Controls.Contains(q)); return atEnd&&l==p&&m.B>p||(f==p&&c==0&&m.B>l)&&Enumerable.Range(f,l-f+1).Any(k=>ps[k].Len>0||l>f); }
            if(inline.All(Shows)) o.Append(m.Text.Replace('\n','|')); (until,to)=(m.B,m.End); done=until==p?to:int.MaxValue; }
        if(c<ps[p].Len&&c>=done&&inline.Count==0){ char k=ps[p].Chars.First(q=>q.At==c&&q.Kind!='\0').Kind; o.Append(k=='\x01'?'\uFFFC':k is '\n' or '\f'?'\v':k); } }
      if(until<=p&&p<ps.Count-1) o.Append(ps[p].Sep); }
    return o.ToString(); }
  public static void Go(int count,int seed){ string dir=Path.Combine(TestReport.OutputDirectory,"rev",$"{Environment.ProcessId}"); Directory.CreateDirectory(dir); string path=Path.Combine(dir,"d.docx"),copy=Path.Combine(dir,"c.docx");
    string[] src=[@"\n",@"\n",@"\n+",@"\n\n",@"\s*\n",@"(\w*)\n(\w*)",@"b\n",@"\na",@"(?<=a)\n",@"(?<=\n)a",@"a$\n^",@"\n\b",@"\b\n",@"(.*)\n",@"[ \n]+",@"\n$",@"^\n",@"(a|b)\n+(a|b)",@"a\n?",@"(?<=\n\s*)b",@"\n(?=\W*a)",@"\n*b",@"a\n{0,2}"]; string[] withs=["",""," ","\n","x","x\n","\nx","\n\n","$1","$0\n","y\nz"];
    var tally=new SortedDictionary<string,(int n,string ex)>(); void T(string k,string ex){ tally[k]=tally.TryGetValue(k,out var v)?(v.n+1,v.ex.Length<=ex.Length?v.ex:ex):(1,ex); }
    int done=0,refused=0,matches=0,unmodelled=0; double saved=0;
    for(int n=only<0?0:only;n<count;n++){ r=new Random(seed+n); id=0; notes=[];comments=[];open=[];bms=[]; feat=n%3!=0; int blocks=2+r.Next(9); var b=new StringBuilder();
      for(int i=0;i<blocks;i++){ if(n%4>1&&r.Next(4)==0) b.Append(r.Next(3)==0?Control():Table(0)); else b.Append(Para(sect:n%5==0&&r.Next(5)==0)); if(feat&&r.Next(6)==0) CloseB(b); if(feat&&r.Next(8)==0) OpenB(b); }
      var e=new StringBuilder(); OpenB(e); CloseB(e); CloseC(e); b.Append($"<w:p>{e}</w:p>"); string body=b.ToString(); Write(path,body);
      string s=src[r.Next(src.Length)],wi=withs[r.Next(withs.Length)]; if(wi=="$1"&&!s.Contains("(.*")&&!s.Contains("(\\w")&&!s.Contains("(a|b")) wi="Q"; if(wi=="$0\n")wi="$&\n"; string mw=wi.Replace("$&","$0");
      string ex=$"seed {seed+n} /{s}/->{wi.Replace("\n","\\n")}"; 
      try{ var before=Valid(path); var x0=XDocument.Parse(Entry(path,"word/document.xml")); if(Faults(x0) is {Count:>0} pre){ T("GEN "+pre[0],ex); continue; }
        DocxWindowedDocument.SearchPieceBlocksForTest=n%2==0?1+r.Next(4):null; DocxWindowedDocument.ParagraphsOfOneThreadForTest=n%3==1?1+r.Next(3):null;
        using var d=DocxWindowedDocument.Open(path,new WordIndexPolicy{ForcedMode=WordIndexMode.InMemory}); d.ScanAhead(int.MaxValue);
        string was=Block(d); int bc=d.BlockCount; var ft=d.FindTexts(0,int.MaxValue); var texts=ft.Texts.Take(bc).ToArray(); var xm=Enumerable.Range(0,bc).Select(d.BlockXml).ToArray();
        string? want=Model(xm,texts,ft.Marks,new Regex(Oracle(s),RegexOptions.Multiline),mw,out int left); if(want is null) unmodelled++;
        DocxEditOutcome o; try{ o=d.ApplyParagraphEdit(0,new DocxParagraphReplacePlain(0,bc-1,int.MaxValue,new DocxExpressionFind(s,true,false),new DocxReplaceText(wi.Replace("\n","\\n"),true,false))); } catch(DocxEditRefusedException q){ refused++; if(only>=0) Console.WriteLine(q.InnerException+"\n"+q.StackTrace+"\n"+was.Replace("|","\n")); T("refused "+q.Reason+" "+q.Message,ex); if(Block(d)!=was)T("refused but changed",ex); continue; }
        if(only>=0){ Console.WriteLine($"{ex} replaced {o.Replaced} left out {o.LeftOutMatches}\nBEFORE\n{was.Replace("|","\n")}\nAFTER\n{Block(d).Replace("|","\n")}"); } done++; matches+=o.Replaced; var nt=d.FindTexts(0,int.MaxValue); string got=string.Join('|',nt.Texts.Take(d.BlockCount).Where((_,q)=>nt.Edges[q]!=DocxFindEdges.Markup).Select(q=>q?.Replace('\n','\v').Replace('\r','|').Replace('\x07','#')));
        if(want is not null&&got!=want) T(feat?"TEXT(feat)":"TEXT",ex+"\n   was  "+string.Join('¶',texts).Replace('\r','/').Replace('\x07','#')+"\n   got  "+got+"\n   want "+want);
        if(want is not null&&o.LeftOutMatches!=left) T("leftout",ex+$" {o.LeftOutMatches}/{left}");
        string now=Block(d); if(!d.LiveIndexMatchesFreshScan(out string pr)) T("index",ex+pr);
        if(now!=was){ File.Delete(copy); d.SaveEditsAsCopy(copy); XDocument x1; try{x1=XDocument.Parse(Entry(copy,"word/document.xml"));}catch(Exception q){T("XML",ex+q.Message);continue;}
          foreach(var v in Valid(copy).Except(before)) T("schema "+v,ex); foreach(var v in Faults(x1)) T("fault "+Regex.Replace(v,@"\d+","N"),ex);
          var c0=Count(x0); foreach(var kv in Count(x1)) if(kv.Value!=c0[kv.Key]) T($"count {kv.Key} {(kv.Value>c0[kv.Key]?"more":"fewer")}{(Regex.IsMatch(s,@"^(\\n[+]?|\\n\\n)$")?" (line ends only)":"")}",ex+$" {c0[kv.Key]}->{kv.Value}");
          d.Undo(); if(Block(d)!=was)T("UNDO",ex); File.Delete(copy); d.SaveEditsAsCopy(copy); if(File.Exists(copy)&&Entry(copy,"word/document.xml")!=Entry(path,"word/document.xml"))T("UNDO saved bytes",ex);
          d.Redo(); if(Block(d)!=now)T("REDO",ex); saved++; Replay(dir,path,now,new DocxParagraphReplacePlain(0,bc-1,int.MaxValue,new DocxExpressionFind(s,true,false),new DocxReplaceText(wi.Replace("\n","\\n"),true,false)),k=>T(k,ex)); }
      }catch(Exception q){ T("EXC "+q.GetType().Name+" "+q.Message.Split('\n')[0]+" "+q.StackTrace?.Split('\n').FirstOrDefault(l=>l.Contains("Docx"))?.Trim(),ex); } }
    Clean(dir); Console.WriteLine($"{count} docs, {done} done, {refused} refused, {matches} replaced, {saved} saved, {replays} journals replayed alike, {unmodelled} not in the model"); foreach(var kv in tally) Console.WriteLine($"{kv.Value.n,5} {kv.Key}\n      {kv.Value.ex}"); }
  /// <summary>\b is the finder's own (ICU's word boundaries, as the page's vsCodeFindWords.ts), not .NET's.</summary>
  static readonly string Inside=(string)typeof(DocxScriptExpression).GetField("Inside",System.Reflection.BindingFlags.NonPublic|System.Reflection.BindingFlags.Static)!.GetRawConstantValue()!;
  static string Oracle(string s)=>s.Replace(@"\b","(?!"+Inside+")");
  /// <summary>The journal of the same Replace All gives the same document, its places made in one pass (ManyChanges 1) and block by block (as many as there are).</summary>
  static int replays;
  static void Replay(string dir,string path,string now,DocxParagraphReplacePlain edit,Action<string> tell){ string own=Path.Combine(dir,"j.docx"),journals=Path.Combine(dir,"journals"); var policy=new WordIndexPolicy{ForcedMode=WordIndexMode.InMemory}; int usual=DocxWindowedDocument.ManyChanges;
    foreach(int many in new[]{1,int.MaxValue}) try{ File.Copy(path,own,true); if(Directory.Exists(journals)) Directory.Delete(journals,true); DocxWindowedDocument.ManyChanges=many;
      using(var d=DocxWindowedDocument.Open(own,policy)){ d.ScanAhead(int.MaxValue); d.AttachJournal(journals); d.ApplyParagraphEdit(0,edit); if(Block(d)!=now) tell("JOURNAL made otherwise"); }
      using(var d=DocxWindowedDocument.Open(own,policy)){ d.ScanAhead(int.MaxValue); var state=d.AttachJournal(journals); if(state!=DocxEditJournalState.Recoverable) tell($"JOURNAL {state}"); else if(Block(d)!=now) { if(only>=0) Console.WriteLine("MADE\n"+now.Replace("|","\n")+"\nREPLAYED\n"+Block(d).Replace("|","\n")); tell($"JOURNAL replayed otherwise ({(many==1?"one pass":"block by block")})"); } else replays++; if(!d.LiveIndexMatchesFreshScan(out _)) tell("JOURNAL index"); }
    } finally{ DocxWindowedDocument.ManyChanges=usual; } }
  /// <summary>One document of a run from seed 1 on, all of it told.</summary>
  static int only=-1; static string body0="";
  static void Clean(string dir){ try{ Directory.Delete(dir,true);}catch(IOException){} }
  /// <summary>The documents alone, written to a folder: for RevPlaces.</summary>
  public static void Docs(int count,int seed,string dir){ Directory.CreateDirectory(dir); for(int n=0;n<count;n++){ r=new Random(seed+n); id=0; notes=[];comments=[];open=[];bms=[]; feat=n%3!=0; int blocks=2+r.Next(9); var b=new StringBuilder();
      for(int i=0;i<blocks;i++){ if(n%4>0&&r.Next(3)==0) b.Append(r.Next(3)==0?Control():Table(0)); else b.Append(Para(sect:n%5==0&&r.Next(5)==0)); if(feat&&r.Next(6)==0) CloseB(b); if(feat&&r.Next(8)==0) OpenB(b); }
      var e=new StringBuilder(); OpenB(e); CloseB(e); CloseC(e); b.Append($"<w:p>{e}</w:p>"); Write(Path.Combine(dir,$"{seed+n:D7}.docx"),b.ToString()); } }
  public static void Show(int seed){ only=seed-1; Go(seed,1); }
}
