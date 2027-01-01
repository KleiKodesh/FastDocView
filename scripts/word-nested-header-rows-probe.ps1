# Does Word make the header rows of a table in a cell again on each page it goes on to, and which lines does it draw round a merged cell at a page's foot? nested-header-*.docx as .pdf, and Word's own .doc and .rtf of two of them.
# Ask: scripts/ask-word.sh scripts/word-nested-header-rows-probe.ps1 --file test-data/paged-tables --out <folder>
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
foreach ($name in 'one', 'two', 'both', 'text', 'deep', 'beside', 'plain', 'merged-foot') {
  Invoke-WordCase $name {
    $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter "nested-header-$name-v1.docx" | Select-Object -First 1 -ExpandProperty FullName
    $doc = $script:word.Documents.Open($path, $false, $true)
    try {
      "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2))"
      $doc.ExportAsFixedFormat((Join-Path $out "nested-header-$name-v1.pdf"), 17)
      if ($name -in 'one', 'two') { $doc.SaveAs2((Join-Path $out "nested-header-$name-v1-word.doc"), 0); $doc.SaveAs2((Join-Path $out "nested-header-$name-v1-word.rtf"), 6) }
    } finally { $doc.Close(0) }
  }
}
Complete-WordCases
