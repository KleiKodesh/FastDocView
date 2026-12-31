$ErrorActionPreference='Stop'
$w=New-Object -ComObject Word.Application; $w.Visible=$false
$d=$w.Documents.Add()
$d.Range().Text="Alpha`rBeta`rGamma`rDelta`rEpsilon`rZeta"
$d.Paragraphs(2).OutlineLevel=2
$d.Paragraphs(3).Style=-2
$d.Paragraphs(4).Style=-2
$d.Paragraphs(4).OutlineLevel=10
$d.Paragraphs(5).Style=-3
$d.ContentControls.Add(0,$d.Paragraphs(5).Range) | Out-Null
foreach($p in $d.Paragraphs){ "$($p.Range.Text.Trim()) level $($p.OutlineLevel)" }
$x=[regex]::Match($d.WordOpenXML,'<w:body>.*?<w:sectPr').Value
$x
$end=$d.Range(); $end.InsertParagraphAfter(); $r=$d.Range($d.Content.End-1,$d.Content.End-1)
$f=$d.Fields.Add($r,-1,'TOC \o "1-9" \u',$false)
'TOC: '+$f.Result.Text.Replace("`r",' | ')
$dir='probe-out'; New-Item -ItemType Directory -Force $dir | Out-Null
$f.Delete()
$d.SaveAs2((Join-Path (Resolve-Path $dir) 'outline-levels-v1.docx'),16)
$d.SaveAs2((Join-Path (Resolve-Path $dir) 'outline-levels-v1.doc'),0)
$d.Close(0)
# the move over a word with quote signs, by a set of characters
$heb=-join (0x05D0..0x05EA|%{[char]$_}); $pts=-join (0x0591..0x05BD+0x05BF,0x05C1,0x05C2,0x05C4,0x05C5,0x05C7|%{[char]$_})
$set=$heb+$pts+[char]34+[char]39+[char]0x05F3+[char]0x05F4+[char]0x2018+[char]0x2019+[char]0x201C+[char]0x201D
$sh=-join [char[]](0x05E9,0x05DC,0x05D5,0x05DD); 
foreach($q in 34,0x05F4,0x201D){ foreach($pt in '',[string][char]0x05B4){
  $t=$sh+' '+[char]0x05E8+$pt+[char]0x05D9+[char]$q+[char]0x05E3+', '+$sh
  $d=$w.Documents.Add(); $d.Range().Text=$t
  foreach($i in 5,6,7,8,9){ $r=$d.Range($i,$i); [void]$r.MoveStartWhile($set,-1073741823); [void]$r.MoveEndWhile($set,1073741823); "q$q i$i $($r.Start)-$($r.End) " + (($r.Text.ToCharArray()|%{'{0:X4}' -f [int]$_}) -join ' ') }
  $d.Close(0) } }
$w.Quit()
