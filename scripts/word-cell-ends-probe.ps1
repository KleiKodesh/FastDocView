# How high does Word make the last paragraph of a table cell when it is empty: alone, after text, after a table in the cell (cell-ends-v1.docx, .rtf)? The .pdf comes back, and Word's own .doc and .rtf.
# Ask: scripts/ask-word.sh scripts/word-cell-ends-probe.ps1 --file test-data/paged-tables/cell-ends-v1.docx --file test-data/paged-tables/cell-ends-v1.rtf
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
foreach ($name in 'cell-ends-v1.docx', 'cell-ends-v1.rtf') {
  Invoke-WordCase $name {
    $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter $name | Select-Object -First 1 -ExpandProperty FullName
    $doc = $script:word.Documents.Open($path, $false, $true)
    try {
      "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2))"
      $doc.ExportAsFixedFormat((Join-Path $out "$name.pdf"), 17)
      $doc.SaveAs2((Join-Path $out "$name-word.doc"), 0); $doc.SaveAs2((Join-Path $out "$name-word.rtf"), 6)
    } finally { $doc.Close(0) }
  }
}
Complete-WordCases
