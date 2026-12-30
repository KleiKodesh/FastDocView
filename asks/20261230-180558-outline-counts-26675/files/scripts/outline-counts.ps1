$ErrorActionPreference='Stop'
$w=New-Object -ComObject Word.Application; $w.Visible=$false
$d=$w.Documents.Add()
$d.Range().Text="Styled`ra `rDirect`rb `rc "
$d.Paragraphs(1).Style=-2; $d.Paragraphs(3).OutlineLevel=1
foreach($i in 5,4,2){ $r=$d.Paragraphs($i).Range; $r.SetRange($r.End-1,$r.End-1); [void]$d.Fields.Add($r,-1,'SEQ x \s 1',$false) }
[void]$d.Fields.Update()
'SEQ \s 1 (styled heading, field, direct level 1, field, field): '+(($d.Fields|%{$_.Result.Text}) -join ',')
$d.Range().InsertParagraphAfter()
foreach($c in 'TOC \o "1-9"','TOC \o "1-9" \u','TOC \u'){ $r=$d.Range($d.Content.End-1,$d.Content.End-1); $f=$d.Fields.Add($r,-1,$c,$false); "${c}: "+$f.Result.Text.Replace("`r",' | '); $f.Delete() }
$d.Close(0)
# files with the level written by hand, as another program does: 9 on a heading style; a level on a plain one
$q=[char]34
function Read-Levels([string]$ppr){
 $x="<?xml version=${q}1.0${q}?><?mso-application progid=${q}Word.Document${q}?><w:wordDocument xmlns:w=${q}http://schemas.microsoft.com/office/word/2003/wordml${q}></w:wordDocument>"
 $d=$w.Documents.Add(); $d.Range().Text="One"; $d.Paragraphs(1).Style=-2
 $xml=$d.WordOpenXML -replace '<w:pStyle w:val="Heading1"/>',$ppr
 $e=$w.Documents.Add(); $e.Range().InsertXML($xml)
 "$ppr -> $($e.Paragraphs(1).OutlineLevel) $($e.Paragraphs(1).Style.NameLocal)"
 $e.Close(0); $d.Close(0) }
Read-Levels '<w:pStyle w:val="Heading1"/><w:outlineLvl w:val="9"/>'
Read-Levels '<w:pStyle w:val="Heading1"/><w:outlineLvl w:val="3"/>'
Read-Levels '<w:outlineLvl w:val="3"/>'
$w.Quit()
