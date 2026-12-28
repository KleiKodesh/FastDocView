# Where Word puts an object that does not fit its page or stands beside a paragraph's or a row's second part: prints each document of make-object-cases.py, and tells the object's page and place.
#   python scripts/make-object-cases.py cases; scripts/ask-word.sh scripts/word-object-places-probe.ps1 --file cases --limit 15
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
foreach ($file in Get-ChildItem -Recurse -Path $PSScriptRoot, $PWD -Filter '*-*.docx' | Sort-Object FullName -Unique) {
  Invoke-WordCase $file.BaseName {
    param($doc)
    $doc.Close(0); $doc = $script:word.Documents.Open($file.FullName, $false, $true, $false)
    $doc.ExportAsFixedFormat((Join-Path $out ($file.BaseName + '.pdf')), 17)
    foreach ($shape in $doc.Shapes) { "  anchor on page $($shape.Anchor.Information(3)), $($doc.ComputeStatistics(2)) pages; top $($shape.Top) from $($shape.RelativeVerticalPosition)" }
    $doc.Close(0); $script:word.Documents.Add() | Out-Null
  }
}
Complete-WordCases
