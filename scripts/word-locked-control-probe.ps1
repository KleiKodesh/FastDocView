# What Word refuses at a content control that is locked (w:lock), beside one that is not: deleting it with the text round it, inside it, typing in it and over it, the keys at its edges,
# Enter, bold and Replace All. The control in a line ("ab", the control "hold", "cd"), round a whole paragraph between two, and in a table's cell. Selection and Range (the API, not key presses).
#   scripts/ask-word.sh scripts/word-locked-control-probe.ps1 [-Only <pattern of names>] --limit 15
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function T([string]$text) { "<w:r><w:t xml:space=`"preserve`">$text</w:t></w:r>" }
function P([string]$content) { "<w:p>$content</w:p>" }
function Held([string]$lock, [string]$content) {
  $kind = if ($lock -eq 'none') { '' } else { "<w:lock w:val=`"$lock`"/>" }
  "<w:sdt><w:sdtPr><w:id w:val=`"77`"/>$kind</w:sdtPr><w:sdtContent>$content</w:sdtContent></w:sdt>"
}
function New-Document([string]$path, [string]$body) {
  $types = 'http://schemas.openxmlformats.org/package/2006'
  $parts = [ordered]@{
    '[Content_Types].xml' = "<Types xmlns=`"$types/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Override PartName=`"/word/document.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`"/></Types>"
    '_rels/.rels' = "<Relationships xmlns=`"$types/relationships`"><Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/document.xml' = "<w:document xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`"><w:body>$body<w:sectPr/></w:body></w:document>"
  }
  Remove-Item $path -ErrorAction SilentlyContinue
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  try { foreach ($name in $parts.Keys) { $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding $false)); $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $parts[$name]); $writer.Dispose() } } finally { $zip.Dispose() }
}
function Show-Body([string]$file) {      # a run its text alone, bold as *text*
  $zip = [IO.Compression.ZipFile]::OpenRead($file)
  try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
  $body = [regex]::Match($xml, '(?s)<w:body>(.*?)<w:sectPr').Groups[1].Value
  $body = $body -replace '(?s)<w:r(?: [^>]*)?><w:rPr>(?:(?!</w:rPr>).)*<w:b/>(?:(?!</w:rPr>).)*</w:rPr><w:t[^>]*>([^<]*)</w:t></w:r>', '*$1*' -replace '(?s)<w:sdtPr>(?:(?!</w:sdtPr>).)*(<w:showingPlcHdr/>)(?:(?!</w:sdtPr>).)*</w:sdtPr>', '(prompt)'
  $body = $body -replace '(?s)<w:(rPr|pPr|sdtPr|tblPr|tblGrid|trPr|tcPr|sdtEndPr)>.*?</w:\1>', '' -replace '</?w:(r|t|sdtContent)( [^>]*)?>', '' -replace '<(/?)w:(\w+)[^>]*?(/?)>', '<$1$2$3>'
  $body.Trim()
}

$cell = { param($content) "<w:tbl><w:tblPr><w:tblW w:w=`"0`" w:type=`"auto`"/></w:tblPr><w:tblGrid><w:gridCol w:w=`"2000`"/><w:gridCol w:w=`"2000`"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=`"2000`" w:type=`"dxa`"/></w:tcPr>$(P (T 'one'))</w:tc><w:tc><w:tcPr><w:tcW w:w=`"2000`" w:type=`"dxa`"/></w:tcPr>$content</w:tc></w:tr></w:tbl>" }
$places = [ordered]@{
  'in a line' = { param($lock) (P ((T 'ab') + (Held $lock (T 'hold')) + (T 'cd'))) + (P (T 'next')) }
  'a paragraph' = { param($lock) (P (T 'ab')) + (Held $lock (P (T 'hold'))) + (P (T 'cd')) }
  'in a cell' = { param($lock) (& $cell (P ((T 'ab') + (Held $lock (T 'hold')) + (T 'cd')))) + (P (T 'next')) }
}
# $c the control's own range; what a step does
$steps = [ordered]@{
  'Range.Delete from before it to behind it' = { [void]$doc.Range($c.Start - 2, $c.End + 2).Delete() }
  'Delete, selected from before it to behind it' = { $doc.Range($c.Start - 2, $c.End + 2).Select(); [void]$s.Delete() }
  'typed over, selected from before it to behind it' = { $doc.Range($c.Start - 2, $c.End + 2).Select(); $s.TypeText('X') }
  'Delete, selected from before it into it' = { $doc.Range($c.Start - 2, $c.Start + 2).Select(); [void]$s.Delete() }
  'Delete, exactly it with its ends' = { $doc.Range($c.Start - 1, $c.End + 1).Select(); [void]$s.Delete() }
  'Delete, all its text' = { $c.Select(); [void]$s.Delete() }
  'Delete, a part of its text' = { $doc.Range($c.Start + 1, $c.Start + 3).Select(); [void]$s.Delete() }
  'typed in it' = { $s.SetRange($c.Start + 2, $c.Start + 2); $s.TypeText('X') }
  'typed over a part of its text' = { $doc.Range($c.Start + 1, $c.Start + 3).Select(); $s.TypeText('X') }
  'Enter in it' = { $s.SetRange($c.Start + 2, $c.Start + 2); $s.TypeParagraph() }
  'Backspace in it' = { $s.SetRange($c.Start + 2, $c.Start + 2); $s.TypeBackspace() }
  'Backspace behind it' = { $s.SetRange($c.End + 1, $c.End + 1); $s.TypeBackspace() }
  'Backspace behind it, twice' = { $s.SetRange($c.End + 1, $c.End + 1); $s.TypeBackspace(); $s.TypeBackspace() }
  'Delete before it' = { $s.SetRange($c.Start - 1, $c.Start - 1); [void]$s.Delete(1, 1) }
  'Delete before it, twice' = { $s.SetRange($c.Start - 1, $c.Start - 1); [void]$s.Delete(1, 1); [void]$s.Delete(1, 1) }
  'bold from before it to behind it' = { $doc.Range($c.Start - 2, $c.End + 2).Select(); $s.Font.Bold = 1 }
  'Replace All o, u' = { $find = $doc.Content.Find; [void]$find.Execute('o', $false, $false, $false, $false, $false, $true, 0, $false, 'u', 2) }
}
$cellSteps = [ordered]@{
  'the cell selected, Delete' = { $doc.Tables.Item(1).Cell(1, 2).Select(); [void]$s.Delete() }
  'the table selected, Delete' = { $doc.Tables.Item(1).Select(); [void]$s.Delete() }
  'the row deleted' = { $doc.Tables.Item(1).Rows.Item(1).Delete() }
  'the column deleted' = { $doc.Tables.Item(1).Columns.Item(2).Delete() }
}

$folder = Join-Path (Get-Location).Path 'probe-out'
New-Item -ItemType Directory -Force $folder | Out-Null
$path = Join-Path $folder 'asked.docx'; $saved = Join-Path $folder 'saved.docx'
foreach ($place in $places.Keys) { foreach ($lock in 'none', 'sdtLocked', 'contentLocked', 'sdtContentLocked') {
  if ($Only -and "$place, $lock" -notmatch $Only) { continue }
  Invoke-WordCase "$place, $lock" {
    New-Document $path (& $places[$place] $lock)
    $asked = [ordered]@{}; foreach ($name in $steps.Keys) { $asked[$name] = $steps[$name] }
    if ($place -eq 'in a cell') { foreach ($name in $cellSteps.Keys) { $asked[$name] = $cellSteps[$name] } }
    foreach ($name in $asked.Keys) {
      $doc = $script:word.Documents.Open($path, $false, $false, $false)
      try {
        $doc.TrackRevisions = $false; $script:word.Options.ReplaceSelection = $true; $script:word.Options.SmartCutPaste = $false
        $s = $script:word.Selection; $c = $doc.ContentControls.Item(1).Range; $said = ''
        try { . $asked[$name] } catch { $said = " [Word refuses: $($_.Exception.Message -replace '\s+', ' ')]" }
        Remove-Item $saved -ErrorAction SilentlyContinue
        $doc.SaveAs2($saved, 12)
      } finally { $doc.Close(0) }
      "  ${name}: $(Show-Body $saved)$said"
    }
  } -Seconds 240
} }
Remove-Item $path, $saved -ErrorAction SilentlyContinue
Complete-WordCases
