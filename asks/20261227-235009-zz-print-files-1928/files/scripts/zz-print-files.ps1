$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path (Split-Path $PSScriptRoot) 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
foreach ($file in @(Get-ChildItem -Recurse -File (Split-Path $PSScriptRoot) | Where-Object { $_.Name -in 'testOuterShdw.docx','forcepoint50-rows-1.doc' })) {
  $script:path = $file.FullName; $script:pdf = Join-Path $out ($file.BaseName + '.pdf')
  Invoke-WordCase $file.BaseName { param($unused)
    $doc = $script:word.Documents.Open($script:path, $false, $true)
    $doc.ExportAsFixedFormat($script:pdf, 17, $false, 0, 3, 1, 5)
    $doc.Close(0) }
}
Complete-WordCases
