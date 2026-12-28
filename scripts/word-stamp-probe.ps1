# Has Word print the .docx files of a folder "stamps" handed over (text effects: how high the letters stand in the shape).
#   scripts/ask-word.sh scripts/word-stamp-probe.ps1 --file <folder>/stamps --limit 15 --out <folder>
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path (Split-Path $PSScriptRoot) 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$files = @(Get-ChildItem -Recurse -Filter *.docx (Split-Path $PSScriptRoot) | Where-Object { $_.Directory.Name -eq 'stamps' })
if (-not $files) { throw 'no folder stamps' }
foreach ($file in $files) {
  $script:path = $file.FullName; $script:pdf = Join-Path $out ($file.BaseName + '.pdf')
  Invoke-WordCase $file.BaseName {
    param($unused)
    $doc = $script:word.Documents.Open($script:path, $false, $true)
    if ($null -eq $doc) { throw 'Word did not open the file' }
    $doc.ExportAsFixedFormat($script:pdf, 17)
    $doc.Close(0)
  }
}
Complete-WordCases
