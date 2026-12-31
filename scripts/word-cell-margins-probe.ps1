# Where does Word put the text of a cell whose table states no margins, or half a gap, or margins of its own? For each table's first row: where each cell's text begins, from the text area's left, the
# height of the row (what comes after it less where its text begins, less one line), and the paddings Word names. The .rtf is saved as .doc too, and read again from it.
# Ask: scripts/ask-word.sh scripts/word-cell-margins-probe.ps1 --file test-data/cell-margins/cell-margins-v1.rtf --file test-data/paged-breaks/breaks-v1.docx --file test-data/apache-poi/Bug66263-table.docx --file test-data/libreoffice/sw/qa/extras/rtfexport/data/tdf158978.rtf
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
function Show-Tables($path) {
  $doc = $script:word.Documents.Open($path, $false, $true)
  try {
    "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2)), tables $($doc.Tables.Count)"
    for ($t = 1; $t -le [Math]::Min(12, $doc.Tables.Count); $t++) {
      $table = $doc.Tables($t); $cells = @()
      foreach ($c in 1, 2) {
        try { $cell = $table.Cell(1, $c) } catch { continue }
        $start = $doc.Range($cell.Range.Start, $cell.Range.Start)
        $cells += "cell $c text at $([math]::Round($start.Information(5), 2)), $([math]::Round($start.Information(6), 2)); paddings top $($cell.TopPadding) left $($cell.LeftPadding) bottom $($cell.BottomPadding) right $($cell.RightPadding)"
      }
      $after = $doc.Range($table.Range.End, $table.Range.End)
      "  table ${t} '$($table.Cell(1, 1).Range.Text -replace '[\r\a]', '')': table paddings $($table.TopPadding) $($table.LeftPadding) $($table.BottomPadding) $($table.RightPadding); $($cells -join ' | '); after it $([math]::Round($after.Information(6), 2))"
    }
  } finally { $doc.Close(0) }
}
foreach ($name in 'cell-margins-v1.rtf', 'breaks-v1.docx', 'Bug66263-table.docx', 'tdf158978.rtf') {
  Invoke-WordCase $name {
    $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter $name | Select-Object -First 1 -ExpandProperty FullName
    Show-Tables $path
  }
}
Invoke-WordCase 'cell-margins-v1.rtf saved as .doc' {
  $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter 'cell-margins-v1.rtf' | Select-Object -First 1 -ExpandProperty FullName
  $doc = $script:word.Documents.Open($path, $false, $true); $saved = Join-Path $out 'cell-margins-word-v1.doc'
  try { $doc.SaveAs2($saved, 0) } finally { $doc.Close(0) }
  Show-Tables $saved
}
Complete-WordCases
