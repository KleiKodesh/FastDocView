# Questions about tables that a page's end cuts, and two more. 1. Which lines close the cells at the foot of the page and at the top of the next (cut-lines-*.docx: .pdf)? 2. On which page does each row under merged cells side by
# side stand, and how far down (merged-beside-*.docx)? 3. A letter typed in the empty paragraph that ends a cell after a table, and deleted: what does Word save of it, and where does the row below stand when that file is opened
# again (nested-caret-v1.docx)? 4. How many pages has tdf158349_SDTstreamStateStack.docx, and which paragraph begins each?
# Ask: scripts/ask-word.sh scripts/word-cut-tables-probe.ps1 --file test-data/paged-tables/cut-lines-single-v1.docx ... --out <folder>
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$files = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Include '*.docx' | Where-Object { $_.Name -match '^(cut-lines|merged-beside|nested-caret|tdf158349)' -and $_.FullName -notlike "$out*" }
foreach ($file in $files) {
  if ($file.Name -like 'nested-caret*') { continue }
  Invoke-WordCase $file.BaseName {
    $doc = $script:word.Documents.Open($file.FullName, $false, $true)
    try {
      "  pages $($doc.ComputeStatistics(2))"; $doc.ExportAsFixedFormat((Join-Path $out "$($file.BaseName).pdf"), 17)
      if ($file.Name -like 'cut-lines*') { return }
      # (the first line of each paragraph, by its page and its place down it)
      $places = foreach ($paragraph in $doc.Paragraphs) { $start = $doc.Range($paragraph.Range.Start, $paragraph.Range.Start); $text = $paragraph.Range.Text -replace '[\r\a\f]', ''; if ($text -match 'l0$|^tdf|^end$' -or $file.Name -like 'tdf*') { '{0}@{1}:{2:0.0}' -f $text.Substring(0, [Math]::Min(12, $text.Length)), $start.Information(3), $start.Information(6) } }
      "  $($places -join ' ')"
    } finally { $doc.Close(0) }
  }
}
$caret = $files | Where-Object { $_.Name -like 'nested-caret*' } | Select-Object -First 1 -ExpandProperty FullName
Invoke-WordCase 'saved' {
  function Rows($doc) { $doc.Repaginate(); (1..5 | ForEach-Object { '{0:0.0}' -f $doc.Tables(1).Cell($_, 2).Range.Paragraphs(1).Range.Information(6) }) -join ' ' }
  $doc = $script:word.Documents.Open($caret, $false, $false)
  $saved = Join-Path $out 'caret-saved.docx'
  try {
    $doc.ActiveWindow.View.Type = 3
    "  as opened: rows at $(Rows $doc)"
    $cell = $doc.Tables(1).Cell(2, 1).Range; $doc.Range($cell.End - 1, $cell.End - 1).Select(); $script:word.Selection.Collapse(1)
    $script:word.Selection.TypeText('x'); "  typed: rows at $(Rows $doc)"
    $script:word.Selection.TypeBackspace(); "  deleted: rows at $(Rows $doc)"
    $doc.SaveAs2($saved, 12); "  saved: rows at $(Rows $doc)"
  } finally { $doc.Close(0) }
  $doc = $script:word.Documents.Open($saved, $false, $true)
  try { "  opened again: rows at $(Rows $doc)" } finally { $doc.Close(0) }
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $zip = [IO.Compression.ZipFile]::OpenRead($saved)
  try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
  foreach ($found in [regex]::Matches($xml, '</w:tbl>(<w:p [^>]*?/>|<w:p[ >].*?</w:p>)')) { "  after a table: $($found.Groups[1].Value)" }
}
Complete-WordCases
