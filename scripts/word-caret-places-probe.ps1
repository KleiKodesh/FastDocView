# Where the caret can stand in Word round what is no letter (a picture, a mark, a control's or a tracked insertion's edge), and what a key does at each place: from behind "ab" with the
# arrow to the right (Selection.MoveRight: the API, not a key press) and from the paragraph's end to the left; at each place on a new copy X is typed (-How type), or Enter, Backspace, Delete.
#   scripts/ask-word.sh scripts/word-caret-places-probe.ps1 [-How type|enter|backspace|delete|all] [-Only <pattern of names>] --limit 15
param([ValidateSet('type', 'enter', 'backspace', 'delete', 'all')][string]$How = 'type', [string]$Only = '')
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"

function T([string]$text) { "<w:r><w:t xml:space=`"preserve`">$text</w:t></w:r>" }
function P([string]$content) { "<w:p>$content</w:p>" }
function InRun([string]$content) { "<w:r>$content</w:r>" }
$by = 'w:author="A" w:date="2026-01-01T00:00:00Z"'
$z = T 'Z'
$shape = '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="360000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>'
$inline = "<wp:inline distT=`"0`" distB=`"0`" distL=`"0`" distR=`"0`"><wp:extent cx=`"360000`" cy=`"360000`"/><wp:docPr id=`"5`" name=`"s`"/>$shape</wp:inline>"
$anchor = "<wp:anchor distT=`"0`" distB=`"0`" distL=`"0`" distR=`"0`" simplePos=`"0`" relativeHeight=`"2`" behindDoc=`"0`" locked=`"0`" layoutInCell=`"1`" allowOverlap=`"1`"><wp:simplePos x=`"0`" y=`"0`"/><wp:positionH relativeFrom=`"column`"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom=`"paragraph`"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx=`"360000`" cy=`"360000`"/><wp:wrapNone/><wp:docPr id=`"5`" name=`"s`"/>$shape</wp:anchor>"
function Alternate([string]$drawn, [string]$style) { "<mc:AlternateContent><mc:Choice Requires=`"wps`"><w:drawing>$drawn</w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect style=`"${style}width:28pt;height:28pt`"/></w:pict></mc:Fallback></mc:AlternateContent>" }
$lasts = [ordered]@{
  'text' = $z
  'hyperlink' = "<w:hyperlink w:anchor=`"q`">$z</w:hyperlink>"
  'smartTag' = "<w:smartTag w:uri=`"urn:x`" w:element=`"e`">$z</w:smartTag>"
  'customXml' = "<w:customXml w:uri=`"urn:x`" w:element=`"e`">$z</w:customXml>"
  'sdt' = "<w:sdt><w:sdtPr><w:id w:val=`"77`"/></w:sdtPr><w:sdtContent>$z</w:sdtContent></w:sdt>"
  'dir' = "<w:dir w:val=`"rtl`">$z</w:dir>"
  'bdo' = "<w:bdo w:val=`"rtl`">$z</w:bdo>"
  'fldSimple' = "<w:fldSimple w:instr=`" QUOTE Z `">$z</w:fldSimple>"
  'ins' = "<w:ins w:id=`"51`" $by>$z</w:ins>"
  'del' = "<w:del w:id=`"51`" $by><w:r><w:delText>Z</w:delText></w:r></w:del>"
  'oMath' = '<m:oMath><m:r><m:t>Z</m:t></m:r></m:oMath>'
  'ruby' = InRun '<w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="18"/><w:hpsBaseText w:val="21"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:t>r</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>Z</w:t></w:r></w:rubyBase></w:ruby>'
  'inline' = InRun (Alternate $inline '')
  'anchor' = InRun (Alternate $anchor 'position:absolute;')
  'pict in the line' = InRun '<w:pict><v:rect style="width:28pt;height:28pt"/></w:pict>'
  'pict floating' = InRun '<w:pict><v:rect style="position:absolute;width:28pt;height:28pt"/></w:pict>'
  'sym' = InRun '<w:sym w:font="Symbol" w:char="F061"/>'
  'ptab' = InRun '<w:ptab w:relativeTo="margin" w:alignment="left" w:leader="none"/>'
  'noBreakHyphen' = InRun '<w:noBreakHyphen/>'
  'softHyphen' = InRun '<w:softHyphen/>'
  'pgNum' = InRun '<w:pgNum/>'
  'comment' = '<w:commentRangeStart w:id="0"/>' + $z + '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>'
  'footnote' = InRun '<w:footnoteReference w:id="1"/>'
  'bookmark over Z' = '<w:bookmarkStart w:id="9" w:name="b"/>' + $z + '<w:bookmarkEnd w:id="9"/>'
  'tab' = InRun '<w:tab/>'
  'line break' = InRun '<w:br/>'
  'page break' = InRun '<w:br w:type="page"/>'
  'bookmark, a point' = '<w:bookmarkStart w:id="9" w:name="b"/><w:bookmarkEnd w:id="9"/>'
}


$i = $lasts['inline']; $f = $lasts['footnote']; $c = $lasts['sdt']; $a = $lasts['anchor']; $n = $lasts['ins']
$anchor2 = $a -replace 'id="5" name="s"', 'id="6" name="t"'; $inline2 = $i -replace 'id="5" name="s"', 'id="6" name="t"'
$cd = T 'cd'
# what stands behind "ab"; the paragraph ends there, but for the last ones
$asked = [ordered]@{
  'picture' = $i; 'anchor' = $a; 'note' = $f; 'control' = $c; 'inserted' = $n; 'deleted' = $lasts['del']; 'link' = $lasts['hyperlink']; 'simple field' = $lasts['fldSimple']
  'comment' = $lasts['comment']; 'bookmark over Z' = $lasts['bookmark over Z']; 'bookmark, a point' = $lasts['bookmark, a point']; 'symbol' = $lasts['sym']; 'hyphen' = $lasts['noBreakHyphen']
  'formula' = $lasts['oMath']; 'ruby' = $lasts['ruby']; 'dir' = $lasts['dir']; 'smart tag' = $lasts['smartTag']
  'picture, note, picture' = $i + $f + $inline2; 'anchor, picture' = $a + $inline2; 'picture, anchor' = $i + $anchor2; 'two controls' = $c + ($c -replace '"77"', '"78"' -replace '>Z<', '>Y<')
  'control, picture' = $c + $i; 'control of a picture' = "<w:sdt><w:sdtPr><w:id w:val=`"77`"/></w:sdtPr><w:sdtContent>$i</w:sdtContent></w:sdt>"; 'inserted picture' = "<w:ins w:id=`"51`" $by>$i</w:ins>"
  'picture, then text' = $i + $cd; 'control, then text' = $c + $cd; 'inserted, then text' = $n + $cd; 'picture, bookmark, picture' = $i + $lasts['bookmark, a point'] + $inline2
  'soft hyphen' = $lasts['softHyphen']; 'alignment tab' = $lasts['ptab']; 'page number' = $lasts['pgNum']; 'custom xml' = $lasts['customXml']; 'direction override' = $lasts['bdo']
  'moved here' = "<w:moveToRangeStart w:id=`"52`" w:name=`"m`" $by/><w:moveTo w:id=`"51`" $by>$z</w:moveTo><w:moveToRangeEnd w:id=`"52`"/>"
}

function New-Document([string]$path, [string]$body) {
  $w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
  $types = 'http://schemas.openxmlformats.org/package/2006'; $office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; $wordType = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $names = 'comments', 'footnotes', 'numbering'
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$types/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$wordType.document.main+xml`"/>" +
      (($names | ForEach-Object { "<Override PartName=`"/word/$_.xml`" ContentType=`"$wordType.$_+xml`"/>" }) -join '') + '</Types>'
    '_rels/.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$types/relationships`">" + (($names | ForEach-Object { "<Relationship Id=`"$_`" Type=`"$office/$_`" Target=`"$_.xml`"/>" }) -join '') + '</Relationships>'
    'word/document.xml' = "<w:document $w><w:body>$body<w:sectPr/></w:body></w:document>"
    'word/comments.xml' = "<w:comments $w><w:comment w:id=`"0`" $by w:initials=`"A`">$(P (T 'said'))</w:comment></w:comments>"
    'word/footnotes.xml' = "<w:footnotes $w><w:footnote w:type=`"separator`" w:id=`"-1`"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type=`"continuationSeparator`" w:id=`"0`"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id=`"1`"><w:p><w:r><w:footnoteRef/></w:r>$(T ' noted')</w:p></w:footnote></w:footnotes>"
    'word/numbering.xml' = "<w:numbering $w><w:abstractNum w:abstractNumId=`"0`"><w:lvl w:ilvl=`"0`"><w:start w:val=`"1`"/><w:numFmt w:val=`"decimal`"/><w:lvlText w:val=`"%1.`"/></w:lvl></w:abstractNum><w:num w:numId=`"1`"><w:abstractNumId w:val=`"0`"/></w:num></w:numbering>"
  }
  Remove-Item $path -ErrorAction SilentlyContinue
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($name in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding $false)); $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]); $writer.Dispose() } } finally { $zip.Dispose() }
}


$folder = Join-Path (Get-Location).Path 'probe-out'
New-Item -ItemType Directory -Force $folder | Out-Null
$path = Join-Path $folder 'asked.docx'; $saved = Join-Path $folder 'saved.docx'
function Show-Body([string]$file) {
  $zip = [IO.Compression.ZipFile]::OpenRead($file)
  try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
  $body = [regex]::Match($xml, '(?s)<w:body>(.*?)<w:sectPr').Groups[1].Value
  # (short: a picture <picture/> or <anchor/>, a run its text alone)
  $body = $body -replace '(?s)<mc:Fallback\b.*?</mc:Fallback>', '' -replace '(?s)<wp:inline\b.*?</wp:inline>', '<picture/>' -replace '(?s)<wp:anchor\b.*?</wp:anchor>', '<anchor/>' -replace '</?(mc:AlternateContent|mc:Choice|w:drawing)\b[^>]*>', ''
  $body = $body -replace '(?s)<w:(rPr|pPr|sdtPr|rubyPr)>.*?</w:\1>', '' -replace '<w:(rPr|pPr|proofErr|lastRenderedPageBreak)\b[^>]*/>', '' -replace '</?w:(r|t)( [^>]*)?>', '' -replace '</?w:sdt(Content|EndPr)[^>]*>', '' -replace '<(/?)w:(\w+)[^>]*?(/?)>', '<$1$2$3>'
  $body.Trim()
}
foreach ($name in $asked.Keys) { if ($Only -and $name -notmatch $Only) { continue }
 foreach ($key in $(if ($How -eq 'all') { 'type', 'enter', 'backspace', 'delete' } else { $How })) {
  Invoke-WordCase "$name, $key" {
    New-Document $path ((P ((T 'ab') + $asked[$name])) + (P (T 'next')))
    foreach ($way in 'right', 'left') { for ($steps = 0; $steps -le 7; $steps++) {
      $opened = $script:word.Documents.Open($path, $false, $false, $false)
      try {
        $opened.TrackRevisions = $false
        $selection = $script:word.Selection; $last = $opened.Paragraphs.Item(1).Range.End - 1
        if ($way -eq 'right') { $selection.SetRange(0, 0); [void]$selection.MoveRight(1, 2) } else { $selection.SetRange($last, $last) }
        $before = $selection.Start
        for ($k = 0; $k -lt $steps; $k++) { $before = $selection.Start; if ($way -eq 'right') { [void]$selection.MoveRight(1, 1) } else { [void]$selection.MoveLeft(1, 1) } }
        $at = "$($selection.Start)$(if ($selection.End -ne $selection.Start) { '-' + $selection.End })"
        if ($selection.Start -gt $last -or $selection.Start -lt 2) { break }
        switch ($key) { 'type' { $selection.TypeText('X') } 'enter' { $selection.TypeParagraph() } 'backspace' { $selection.TypeBackspace() } 'delete' { [void]$selection.Delete(1, 1) } }
        Remove-Item $saved -ErrorAction SilentlyContinue
        $opened.SaveAs2($saved, 12)
      }
      finally { $opened.Close(0) }
      "  $way $steps, at $at of ${last}: $(Show-Body $saved)"
    } }
  }
} }

Remove-Item $path, $saved -ErrorAction SilentlyContinue
Complete-WordCases
