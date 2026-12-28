# Lists in table cells and content controls in Word: the order they are counted in, what a merged-away cell, a deleted row, a nested table and a text box
# do to the numbers, which paragraphs a list command reaches from a selection over cells, and what a selection over several cells is.
#   scripts/ask-word.sh scripts/word-cell-lists-probe.ps1 --limit 20
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
. "$PSScriptRoot/word-probe-paragraphs.ps1"
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
$file = Join-Path $folder 'part.docx'; $saved = Join-Path $folder 'saved.docx'
$levels = -join (0..2 | ForEach-Object { $text = -join (0.."$_" | ForEach-Object { '%' + ($_ + 1) + '.' }); '<w:lvl w:ilvl="' + $_ + '"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="' + $text + '"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="' + (720 * ($_ + 1)) + '" w:hanging="360"/></w:pPr></w:lvl>' })

function P([string]$text) { "<w:p><w:r><w:t xml:space=`"preserve`">$text</w:t></w:r></w:p>" }
function L([string]$text, [int]$level = 0) { $run = if ($text) { '<w:r><w:t xml:space="preserve">' + $text + '</w:t></w:r>' } else { '' }; "<w:p><w:pPr><w:numPr><w:ilvl w:val=`"$level`"/><w:numId w:val=`"1`"/></w:numPr></w:pPr>$run</w:p>" }
function Cell([string]$content, [string]$more = '') { "<w:tc><w:tcPr><w:tcW w:w=`"3000`" w:type=`"dxa`"/>$more</w:tcPr>$content</w:tc>" }
function Row([string]$cells, [string]$properties = '') { '<w:tr>' + $(if ($properties) { '<w:trPr>' + $properties + '</w:trPr>' } else { '' }) + $cells + '</w:tr>' }
function Table([string]$rows) { "<w:tbl><w:tblPr><w:tblW w:w=`"6000`" w:type=`"dxa`"/></w:tblPr><w:tblGrid><w:gridCol w:w=`"3000`"/><w:gridCol w:w=`"3000`"/></w:tblGrid>$rows</w:tbl>" }
function Control([string]$content) { "<w:sdt><w:sdtPr><w:id w:val=`"77`"/><w:tag w:val=`"T`"/></w:sdtPr><w:sdtContent>$content</w:sdtContent></w:sdt>" }
$box = '<w:p><w:r><w:t>holds a box</w:t></w:r><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;width:150pt;height:60pt"><v:textbox><w:txbxContent>' + (L 'in the box') + '</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>'

function New-Document([string]$path, [string]$body) {
  $w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  $types = 'http://schemas.openxmlformats.org/package/2006'; $office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; $wordType = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$types/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"$wordType.document.main+xml`"/><Override PartName=`"/word/numbering.xml`" ContentType=`"$wordType.numbering+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"$office/numbering`" Target=`"numbering.xml`"/></Relationships>"
    'word/document.xml' = "<w:document $w><w:body>$body<w:sectPr/></w:body></w:document>"
    'word/numbering.xml' = "<w:numbering $w><w:abstractNum w:abstractNumId=`"0`"><w:multiLevelType w:val=`"multilevel`"/>$levels</w:abstractNum><w:num w:numId=`"1`"><w:abstractNumId w:val=`"0`"/></w:num></w:numbering>"
  }
  Remove-Item $path -ErrorAction SilentlyContinue
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($name in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding $false)); $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]); $writer.Dispose() } } finally { $zip.Dispose() }
}

function Open-Body([string]$body) { New-Document $file $body; Remove-Item $saved -ErrorAction SilentlyContinue; $script:word.Documents.Open($file, $false, $false, $false) }
function Show-Lists($doc) {
  foreach ($story in $doc.StoryRanges) { foreach ($p in $story.Paragraphs) { "  story $($story.StoryType) [$($p.Range.ListFormat.ListString)] $(Shown $p.Range.Text)" } }
}

# 1. how what is in the file is counted
$counted = [ordered]@{
  'through cells' = (L 'before') + (Table ((Row ((Cell ((L 'a one') + (L 'a two'))) + (Cell (L 'b one')))) + (Row ((Cell (L 'c one')) + (Cell (P 'plain')))))) + (L 'after')
  'levels through cells' = (L 'before') + (Table (Row ((Cell (L 'a deep' 1)) + (Cell ((L 'b deep' 1) + (L 'b top')))))) + (L 'after deep' 1) + (L 'after')
  'empty items' = (L 'before') + (Table (Row ((Cell (L '')) + (Cell ((L '') + (L 'b two')))))) + (L '') + (L 'after')
  'merged down' = (L 'before') + (Table ((Row ((Cell (L 'a') '<w:vMerge w:val="restart"/>') + (Cell (L 'b')))) + (Row ((Cell (L 'hidden') '<w:vMerge/>') + (Cell (L 'd')))))) + (L 'after')
  'merged down, empty' = (L 'before') + (Table ((Row ((Cell (L 'a') '<w:vMerge w:val="restart"/>') + (Cell (L 'b')))) + (Row ((Cell (L '') '<w:vMerge/>') + (Cell (L 'd')))))) + (L 'after')
  'merged down, an empty item and one with text' = (L 'before') + (Table ((Row ((Cell (L 'a') '<w:vMerge w:val="restart"/>') + (Cell (L 'b')))) + (Row ((Cell ((L '') + (L 'hidden')) '<w:vMerge/>') + (Cell (L 'd')))))) + (L 'after')
  'merged down, text and an empty item' = (L 'before') + (Table ((Row ((Cell (L 'a') '<w:vMerge w:val="restart"/>') + (Cell (L 'b')))) + (Row ((Cell ((L 'hidden') + (L ''))  '<w:vMerge/>') + (Cell (L 'd')))))) + (L 'after')
  'merged down, two empty items' = (L 'before') + (Table ((Row ((Cell (L 'a') '<w:vMerge w:val="restart"/>') + (Cell (L 'b')))) + (Row ((Cell ((L '') + (L '')) '<w:vMerge/>') + (Cell (L 'd')))))) + (L 'after')
  'a deleted row' = (L 'before') + (Table ((Row ((Cell (L 'a')) + (Cell (L 'b')))) + (Row ((Cell (L 'c')) + (Cell (L 'd'))) '<w:del w:id="5" w:author="A" w:date="2026-01-01T00:00:00Z"/>') + (Row ((Cell (L 'e')) + (Cell (L 'f')))))) + (L 'after')
  'a table in a cell' = (L 'before') + (Table (Row ((Cell ((L 'a') + (Table (Row ((Cell (L 'in one')) + (Cell (L 'in two'))))) + (L 'a last'))) + (Cell (L 'b'))))) + (L 'after')
  'a control' = (L 'before') + (Control ((L 'k one') + (P 'k plain') + (L 'k three'))) + (L 'after')
  'a control in a cell, a table in a control' = (L 'before') + (Control ((L 'k') + (Table (Row ((Cell (Control (L 'c in k'))) + (Cell (L 'd'))))) + (P 'end'))) + (L 'after')
  'a text box' = (L 'before') + $box + (Table (Row ((Cell ($box + (L 'a'))) + (Cell (L 'b'))))) + (L 'after')
}
foreach ($name in $counted.Keys) {
  Invoke-WordCase "counted: $name" {
    param($doc)
    $doc.Close(0); $doc = Open-Body $counted[$name]; Show-Lists $doc
    if ($name -eq 'a deleted row') { $script:word.ActiveWindow.View.RevisionsFilter.Markup = 0; $script:word.ActiveWindow.View.RevisionsFilter.View = 0; '  shown as final:'; Show-Lists $doc }
    $doc.Close(0); $script:word.Documents.Add() | Out-Null
  }
}

# 2. a list made from a selection, and what the selection is
$body = (P 'first') + (Table ((Row ((Cell ((P 'a one') + (P 'a two'))) + (Cell (P 'b one')))) + (Row ((Cell (P 'c one')) + (Cell (P '')))))) + (P 'middle') + (Control ((P 'k one') + (P 'k two') + (P 'k three'))) + (P 'last')
$ranges = @(, @('inside a cell', 'a o|ne', 'a t|wo'); , @('caret in a cell', 'a o|ne', 'a o|ne'); , @('over two cells', 'a t|wo', 'b o|ne'); , @('over two rows', 'b o|ne', 'c o|ne'); , @('one column', 'a t|wo', 'c o|ne')
  , @('into the table', 'fi|rst', 'a o|ne'); , @('out of the table', 'c o|ne', 'mid|dle'); , @('over the table', 'fi|rst', 'mid|dle'); , @('in the control', 'k o|ne', 'k t|wo'); , @('into the control', 'mid|dle', 'k t|wo'); , @('all', 'fi|rst', 'la|st'))
foreach ($case in $ranges) {
  foreach ($way in 'numbered', 'bulleted') {
    if ($way -eq 'bulleted' -and $case[0] -notin 'over two cells', 'all') { continue }
    Invoke-WordCase "$($case[0]), $way" {
      param($doc)
      $doc.Close(0); $doc = Open-Body $body
      $doc.Range((Get-Place $doc $case[1]), (Get-Place $doc $case[2])).Select()
      $s = $script:word.Selection; "  selected $($s.Start)..$($s.End) type $($s.Type) cells $(try { $s.Cells.Count } catch { '-' }): $(Shown $s.Text)"
      try { if ($way -eq 'numbered') { $s.Range.ListFormat.ApplyNumberDefault() } else { $s.Range.ListFormat.ApplyBulletDefault() } } catch { "  Word refuses: $($_.Exception.Message)" }
      Show-Lists $doc
      $doc.SaveAs2($saved, 12); $doc.Close(0)
      Get-Lines $saved | ForEach-Object { "    $_" }
      $script:word.Documents.Add() | Out-Null
    }
  }
}

# 3. the same places taken by keys' own commands: Shift and an arrow over a cell's end
foreach ($step in 1, 4, 6, 9) {
  Invoke-WordCase "right by $step characters from inside a cell" {
    param($doc)
    $doc.Close(0); $doc = Open-Body $body
    $at = Get-Place $doc 'a t|wo'; $doc.Range($at, $at).Select(); $s = $script:word.Selection
    $moved = $s.MoveRight(1, $step, 1); "  moved $moved, $($s.Start)..$($s.End) type $($s.Type) cells $(try { $s.Cells.Count } catch { '-' }): $(Shown $s.Text)"
    $s.TypeText('Q'); "  all: $(Shown $doc.Content.Text)"; if ($doc.Tables.Count) { foreach ($c in $doc.Tables.Item(1).Range.Cells) { "  cell $($c.RowIndex),$($c.ColumnIndex): $(Shown $c.Range.Text)" } }
    "  caret $($s.Start)..$($s.End)"
    $doc.Close(0); $script:word.Documents.Add() | Out-Null
  }
}
Complete-WordCases
