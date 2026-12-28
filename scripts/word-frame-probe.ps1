# Has Word print the documents of scripts/make-frame-cases.py (a folder "frames" handed over) as PDFs: where it puts framed paragraphs, the text beside them and the body.
#   scripts/ask-word.sh scripts/word-frame-probe.ps1 --file <folder>/frames --limit 15 --out <folder>
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path (Split-Path $PSScriptRoot) 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$files = @(Get-ChildItem -Recurse -Filter *.docx (Split-Path $PSScriptRoot) | Where-Object { $_.Directory.Name -eq 'frames' })
if (-not $files) { throw 'no folder frames' }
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
