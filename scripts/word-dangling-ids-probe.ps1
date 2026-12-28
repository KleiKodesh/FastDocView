# A paragraph naming a list (w:numId) or a style (w:pStyle) the document has not: what Word shows and keeps, and which id the next new list or style gets.
#   scripts/ask-word.sh scripts/word-dangling-ids-probe.ps1
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.IO.Compression.FileSystem
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
$file = Join-Path $folder 'part.docx'; $saved = Join-Path $folder 'saved.docx'
$levels = '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl>'
function P([string]$text, [string]$properties = '') { "<w:p>$(if ($properties) { "<w:pPr>$properties</w:pPr>" })<w:r><w:t>$text</w:t></w:r></w:p>" }
function Num([int]$id) { "<w:numPr><w:ilvl w:val=`"0`"/><w:numId w:val=`"$id`"/></w:numPr>" }
function New-Document([string]$path, [string]$body, [int]$num = 1) {
  $w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  $types = 'http://schemas.openxmlformats.org/package/2006'; $office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; $wordType = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$types/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$wordType.document.main+xml`"/><Override PartName=`"/word/numbering.xml`" ContentType=`"$wordType.numbering+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"$wordType.styles+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/numbering`" Target=`"numbering.xml`"/><Relationship Id=`"rId2`" Type=`"$office/styles`" Target=`"styles.xml`"/></Relationships>"
    'word/document.xml' = "<w:document $w><w:body>$body<w:sectPr/></w:body></w:document>"
    'word/styles.xml' = "<w:styles $w><w:style w:type=`"paragraph`" w:default=`"1`" w:styleId=`"Normal`"><w:name w:val=`"Normal`"/></w:style></w:styles>"
    'word/numbering.xml' = "<w:numbering $w><w:abstractNum w:abstractNumId=`"0`"><w:multiLevelType w:val=`"multilevel`"/>$levels</w:abstractNum><w:num w:numId=`"$num`"><w:abstractNumId w:val=`"0`"/></w:num></w:numbering>"
  }
  Remove-Item $path -ErrorAction SilentlyContinue
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($name in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding $false)); $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]); $writer.Dispose() } } finally { $zip.Dispose() }
}

function Show-All($doc) { foreach ($p in $doc.Paragraphs) { "  [$($p.Range.ListFormat.ListString)] type $($p.Range.ListFormat.ListType) style $($p.Style.NameLocal): $($p.Range.Text.TrimEnd())" } }
function Show-Saved {
  # (Word holds the file it saved: read beside it)
  $zip = New-Object IO.Compression.ZipArchive([IO.File]::Open($saved, 'Open', 'Read', 'ReadWrite'))
  try {
    foreach ($name in 'word/document.xml', 'word/numbering.xml', 'word/styles.xml') {
      $entry = $zip.GetEntry($name); if (-not $entry) { "    $name is not there"; continue }
      $reader = New-Object IO.StreamReader($entry.Open()); $xml = $reader.ReadToEnd(); $reader.Dispose()
      if ($name -like '*document*') { [regex]::Matches($xml, '<w:p[ >].*?</w:p>') | ForEach-Object { "    " + (($_.Value -replace ' w:rsid\w*="\w*"| w14:\w+="\w*"', '')) } }
      elseif ($name -like '*numbering*') { "    nums: " + (([regex]::Matches($xml, '<w:num w:numId="(\d+)"') | ForEach-Object { $_.Groups[1].Value }) -join ' ') }
      else { "    styles: " + (([regex]::Matches($xml, 'w:styleId="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }) -join ' ') }
    }
  } finally { $zip.Dispose() }
}
$cases = [ordered]@{
  'the next num' = @(((P 'a' (Num 2)) + (P 'q')), 'number')
  'a num further on' = @(((P 'a' (Num 7)) + (P 'q')), 'number')
  'an item of the list there is, then the next num' = @(((P 'x' (Num 1)) + (P 'a' (Num 2)) + (P 'q')), 'number')
  'a list with the num 32768' = @(((P 'a' (Num 32768)) + (P 'q')), 'number', 32768)
  'a list with the highest num an int holds' = @(((P 'a' (Num 2147483647)) + (P 'q')), 'number', 2147483647)
  'a style' = @(((P 'a' '<w:pStyle w:val="ListBullet"/>') + (P 'q')), 'style')
}
foreach ($name in $cases.Keys) {
  Invoke-WordCase $name {
    param($doc)
    $doc.Close(0); New-Document $file $cases[$name][0] $(if ($cases[$name].Count -gt 2) { $cases[$name][2] } else { 1 }); Remove-Item $saved -ErrorAction SilentlyContinue
    $doc = $script:word.Documents.Open($file, $false, $false, $false)
    '  opened:'; Show-All $doc
    $doc.SaveAs2($saved, 12); '  saved as opened:'; Show-Saved
    $last = $doc.Paragraphs.Item($doc.Paragraphs.Count)
    if ($cases[$name][1] -eq 'number') { $last.Range.ListFormat.ApplyNumberDefault() } else { $last.Style = -49 }      # wdStyleListBullet
    '  after the command on the last:'; Show-All $doc
    $doc.SaveAs2($saved, 12); '  saved:'; Show-Saved
    $doc.Close(0); $doc = $script:word.Documents.Open($saved, $false, $false, $false)
    '  opened again:'; Show-All $doc
    $doc.Close(0); $script:word.Documents.Add() | Out-Null
  }
}
Complete-WordCases
