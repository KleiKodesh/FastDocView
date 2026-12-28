# Where Word puts new text at a paragraph's end, by what stands last in it: typed there (Selection.EndKey, TypeText: the API, not a key press), and by Replace All of the
# paragraph's end (^p to X^p). Asked for DocxParagraphEditor.RunAtEnd.
#   scripts/ask-word.sh scripts/word-paragraph-end-probe.ps1
# -Looks: whose look (w:rPr) the new text has: "ab" is green, the run of what stands last red.
param([switch]$Looks)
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


$green = '<w:rPr><w:color w:val="00AA00"/></w:rPr>'; $red = '<w:rPr><w:color w:val="FF0000"/></w:rPr>'
$folder = Join-Path (Get-Location).Path 'probe-out'
New-Item -ItemType Directory -Force $folder | Out-Null
function Show-First([string]$file) {
  $zip = [IO.Compression.ZipFile]::OpenRead($file)
  try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
  $first = [regex]::Match($xml, '(?s)<w:body>(.*?)<w:p[ >](?:(?!<w:p[ >]).)*?next').Groups[1].Value
  $first = $first -replace '(?s)<(wp:inline|wp:anchor)\b.*?</\1>', '<$1/>' -replace '(?s)<mc:Fallback>.*?</mc:Fallback>', '' -replace ' (w:rsid\w*|w14:\w+|xml:space)="[^"]*"', '' -replace '(?s)<w:rPr>.*?</w:rPr>', '' -replace '(?s)<w:sdtPr>.*?</w:sdtPr>', '<w:sdtPr/>'
  "  $first"
}
foreach ($name in $lasts.Keys) { foreach ($how in 'typed', 'replaced') {
  Invoke-WordCase "$name, $how" {
    $path = Join-Path $folder 'asked.docx'; $saved = Join-Path $folder 'saved.docx'
    $text = T 'ab'; $last = $lasts[$name]
    if ($Looks) { $text = $text -replace '<w:r>', "<w:r>$green"; $last = $last -replace '^<w:r>', "<w:r>$red" -replace '(<w:(?:hyperlink|smartTag|customXml|dir|bdo|ins|del|fldSimple)\b[^>]*>|<w:sdtContent>|<w:commentRangeStart[^>]*>|<w:bookmarkStart[^>]*>)<w:r>', "`$1<w:r>$red" }
    New-Document $path ((P ($text + $last)) + (P (T 'next')))
    $opened = $script:word.Documents.Open($path, $false, $false, $false)
    try {
      $opened.TrackRevisions = $false
      if ($how -eq 'typed') { $end = $opened.Paragraphs.Item(1).Range; $end.SetRange($end.End - 1, $end.End - 1); $end.Select(); $script:word.Selection.TypeText('X') }
      else { $range = $opened.Paragraphs.Item(1).Range; [void]$range.Find.Execute('^p', $false, $false, $false, $false, $false, $true, 0, $false, 'X^p', 2) }
      Remove-Item $saved -ErrorAction SilentlyContinue
      $opened.SaveAs2($saved, 12)
    }
    finally { $opened.Close(0) }
    if (-not $Looks) { Show-First $saved }
    else {
      $zip = [IO.Compression.ZipFile]::OpenRead($saved)
      try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
      $runs = [regex]::Matches($xml, '(?s)<w:r[ >](?:(?!<w:r[ >]).)*?</w:r>') | Where-Object { $_.Value -match '<w:t[^>]*>[^<]*X</w:t>' } | Select-Object -First 1
      $color = [regex]::Match("$($runs.Value)", '<w:color w:val="(\w+)"').Groups[1].Value
      "  X is $(@{ '00AA00' = 'as the text before'; 'FF0000' = 'as what stands last'; '' = 'plain' }[$color])"
    }
  }
} }

Remove-Item (Join-Path $folder 'asked.docx'), (Join-Path $folder 'saved.docx') -ErrorAction SilentlyContinue
Complete-WordCases
