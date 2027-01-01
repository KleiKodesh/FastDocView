# Which font sizes does Word give a SmartArt on this machine, whose drawing the file does not have (test-data/smartart-layouts/*-v1-nodrawing.docx)? Each is opened, exported and saved again as .docx, with the drawing Word
# made; and its .pdf, for the faces it drew in. The sizes of the fixtures were recorded on another machine, with other fonts: SmartArtLayoutFidelityTest.
# Ask: scripts/ask-word.sh scripts/word-smartart-sizes-probe.ps1 --file test-data/smartart-layouts/japanese-block-list-v1-nodrawing.docx ... --out <folder>
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
Get-ChildItem C:\Windows\Fonts -File | Where-Object Name -match '^(yu|msgothic|msmincho|meiryo|calibri|simsun|malgun)' | ForEach-Object { "FONT $($_.Name) $($_.Length)" }
foreach ($file in Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Include '*-nodrawing.docx') {
  Invoke-WordCase $file.BaseName {
    $doc = $script:word.Documents.Open($file.FullName, $false, $true)
    try {
      $doc.ExportAsFixedFormat((Join-Path $out "$($file.BaseName).pdf"), 17)
      $doc.SaveAs2((Join-Path $out "$($file.BaseName)-word.docx"), 16)
    } finally { $doc.Close(0) }
  }
}
Complete-WordCases
