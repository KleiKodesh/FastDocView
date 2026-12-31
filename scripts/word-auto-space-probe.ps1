# Where does Word leave out a paragraph's "auto" space before and after: how far under the page's top is each paragraph of auto-space-v1.docx and auto-space-off-v1.docx? The .pdf comes back, and Word's own .doc and .rtf.
# Ask: scripts/ask-word.sh scripts/word-auto-space-probe.ps1 --file test-data/paged-spacing/auto-space-v1.docx --file test-data/paged-spacing/auto-space-off-v1.docx
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
foreach ($name in 'auto-space-v1', 'auto-space-off-v1') {
  Invoke-WordCase $name {
    $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter "$name.docx" | Select-Object -First 1 -ExpandProperty FullName
    $doc = $script:word.Documents.Open($path, $false, $true)
    try {
      "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2))"
      $doc.ExportAsFixedFormat((Join-Path $out "$name.pdf"), 17)
      $doc.SaveAs2((Join-Path $out "$name-word.doc"), 0); $doc.SaveAs2((Join-Path $out "$name-word.rtf"), 6)
    } finally { $doc.Close(0) }
  }
}
Complete-WordCases
