# Which of the rows of a merged cell higher than them does Word make higher? Its words with their places are read from the PDF; saves the .doc and the .rtf Word makes of it.
# Ask: scripts/ask-word.sh scripts/word-merged-heights-probe.ps1 --file test-data/merged-rows/merged-heights-v1.docx
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
Invoke-WordCase 'merged-heights-v1.docx' {
  $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter 'merged-heights-v1.docx' | Select-Object -First 1 -ExpandProperty FullName
  $doc = $script:word.Documents.Open($path, $false, $true)
  try {
    foreach ($table in $doc.Tables) {
      $cells = foreach ($cell in $table.Range.Cells) { "r$($cell.RowIndex)c$($cell.ColumnIndex) $($cell.Range.Text -replace '[\r\a]+', '/') y$([math]::Round($cell.Range.Information(6), 1)) w$([math]::Round($cell.Width, 1))" }
      "  $($cells -join ' | ')"
    }
    $doc.ExportAsFixedFormat((Join-Path $out 'merged-heights-v1.pdf'), 17)
    $doc.SaveAs2((Join-Path $out 'merged-heights-word-v1.doc'), 0)
    $doc.SaveAs2((Join-Path $out 'merged-heights-word-v1.rtf'), 6)
  } finally { $doc.Close(0) }
}
Complete-WordCases
