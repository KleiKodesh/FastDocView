# Text in a cell a vertically merged one covers (w:vMerge without "restart"): what Word keeps of it, and what a delete over the cells does to it.
#   scripts/ask-word.sh scripts/word-covered-cell-probe.ps1
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.IO.Compression.FileSystem
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
$file = Join-Path $folder 'part.docx'; $saved = Join-Path $folder 'saved.docx'
$levels = '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl>'
function P([string]$text, [string]$properties = '') { "<w:p>$(if ($properties) { "<w:pPr>$properties</w:pPr>" })<w:r><w:t>$text</w:t></w:r></w:p>" }
function Num([int]$id) { "<w:numPr><w:ilvl w:val=`"0`"/><w:numId w:val=`"$id`"/></w:numPr>" }
function New-Document([string]$path, [string]$body) {
  $w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  $types = 'http://schemas.openxmlformats.org/package/2006'; $office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; $wordType = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$types/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$wordType.document.main+xml`"/><Override PartName=`"/word/numbering.xml`" ContentType=`"$wordType.numbering+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"$wordType.styles+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/numbering`" Target=`"numbering.xml`"/><Relationship Id=`"rId2`" Type=`"$office/styles`" Target=`"styles.xml`"/></Relationships>"
    'word/document.xml' = "<w:document $w><w:body>$body<w:sectPr/></w:body></w:document>"
    'word/styles.xml' = "<w:styles $w><w:style w:type=`"paragraph`" w:default=`"1`" w:styleId=`"Normal`"><w:name w:val=`"Normal`"/></w:style></w:styles>"
    'word/numbering.xml' = "<w:numbering $w><w:abstractNum w:abstractNumId=`"0`"><w:multiLevelType w:val=`"multilevel`"/>$levels</w:abstractNum><w:num w:numId=`"1`"><w:abstractNumId w:val=`"0`"/></w:num></w:numbering>"
  }
  Remove-Item $path -ErrorAction SilentlyContinue
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($name in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding $false)); $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]); $writer.Dispose() } } finally { $zip.Dispose() }
}

function Cell([string]$text, [string]$merge = '') { "<w:tc><w:tcPr><w:tcW w:w=`"2000`" w:type=`"dxa`"/>$merge</w:tcPr>$(P $text)</w:tc>" }
function Row([string]$cells) { "<w:tr>$cells</w:tr>" }
$body = (P 'before') + '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
  (Row ((Cell 'a1') + (Cell 'b1' '<w:vMerge w:val="restart"/>'))) + (Row ((Cell 'a2') + (Cell 'under' '<w:vMerge/>'))) + (Row ((Cell 'a3') + (Cell 'b3'))) + '</w:tbl>' + (P 'after')
function Show-Cells($doc, [string]$what) {
  $doc.SaveAs2($saved, 12)
  $zip = New-Object IO.Compression.ZipArchive([IO.File]::Open($saved, 'Open', 'Read', 'ReadWrite'))
  try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
  $cells = [regex]::Matches($xml, '<w:tc>.*?</w:tc>') | ForEach-Object { "'" + ($_.Value -replace '<[^>]+>', '') + "'" + $(if ($_.Value -match '<w:vMerge/>|w:val="continue"') { '(covered)' }) }
  "  ${what}: " + ($cells -join ' ')
}
$cases = [ordered]@{ 'opened and saved' = $null; 'both columns' = @('a1', 'b3'); 'the row of the covered cell and the next' = @('a2', 'b3'); 'the merged cell alone' = @('b1', 'b1') }
foreach ($name in $cases.Keys) {
  Invoke-WordCase $name {
    param($doc)
    $doc.Close(0); New-Document $file $body; Remove-Item $saved -ErrorAction SilentlyContinue
    $doc = $script:word.Documents.Open($file, $false, $false, $false)
    Show-Cells $doc 'saved as opened'
    if ($cases[$name]) {
      $from = $doc.Content; [void]$from.Find.Execute($cases[$name][0]); $to = $doc.Content; [void]$to.Find.Execute($cases[$name][1])
      $doc.Range($from.Start, $to.End).Select()
      if ($name -eq 'the merged cell alone') { $script:word.Selection.Cells.Item(1).Select() }
      "  selected: type $($script:word.Selection.Type) '$($script:word.Selection.Text -replace "[\r\a]", '|')'"
      [void]$script:word.Selection.Delete()
      Show-Cells $doc 'deleted'
      [void]$doc.Undo(1); Show-Cells $doc 'undone'
    }
    $doc.Close(0); $script:word.Documents.Add() | Out-Null
  }
}
Complete-WordCases
