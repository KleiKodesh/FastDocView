# Which cells does Word join down when rows of an .rtf have other edges, a \clvmrg cell with none above it, one narrower, or another cell in the way; how high are the rows of a merged cell higher than them?
# Prints it (the page's words with their places are read from the PDF) and saves the .doc Word makes of it.
# Ask: scripts/ask-word.sh scripts/word-merged-rows-probe.ps1 --file test-data/merged-rows/merged-rows-v1.rtf
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
Invoke-WordCase 'merged-rows-v1.rtf' {
  $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter 'merged-rows-v1.rtf' | Select-Object -First 1 -ExpandProperty FullName
  $doc = $script:word.Documents.Open($path, $false, $true)
  try {
    foreach ($table in $doc.Tables) {
      $cells = foreach ($cell in $table.Range.Cells) { "r$($cell.RowIndex)c$($cell.ColumnIndex) $($cell.Range.Text -replace '[\r\a]+', '/') y$([math]::Round($cell.Range.Information(6), 1)) w$([math]::Round($cell.Width, 1))" }
      "  $($cells -join ' | ')"
    }
    $doc.ExportAsFixedFormat((Join-Path $out 'merged-rows-v1.pdf'), 17)
    $doc.SaveAs2((Join-Path $out 'merged-rows-word-v1.doc'), 0)
  } finally { $doc.Close(0) }
}
Complete-WordCases
