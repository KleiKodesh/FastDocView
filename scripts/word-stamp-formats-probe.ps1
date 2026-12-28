# Has Word save the .docx files of a folder "stamps" as .rtf and .doc, print each, and tell the text effect's properties (what trim, fitshape and fitpath become).
#   scripts/ask-word.sh scripts/word-stamp-formats-probe.ps1 --file <folder>/stamps --limit 15 --out <folder>
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path (Split-Path $PSScriptRoot) 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$files = @(Get-ChildItem -Recurse -Filter *.docx (Split-Path $PSScriptRoot) | Where-Object { $_.Directory.Name -eq 'stamps' })
if (-not $files) { throw 'no folder stamps' }
foreach ($file in $files) {
  $script:path = $file.FullName; $script:base = Join-Path $out $file.BaseName
  Invoke-WordCase $file.BaseName {
    param($unused)
    $doc = $script:word.Documents.Open($script:path, $false, $true)
    if ($null -eq $doc) { throw 'Word did not open the file' }
    $doc.SaveAs2("$($script:base).rtf", 6)
    $doc.SaveAs2("$($script:base).doc", 0)
    $doc.Close(0)
    $rtf = [IO.File]::ReadAllText("$($script:base).rtf")
    foreach ($m in [regex]::Matches($rtf, '\{\\sp\{\\sn ((?:gtext|fGtext|fLine|line)\w*)\}\{\\sv ([^}]*)\}\}')) { Write-Host "  $($m.Groups[1].Value) = $($m.Groups[2].Value)" }
  }
}
Complete-WordCases
