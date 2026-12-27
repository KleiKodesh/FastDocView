# Has Word save the header and footer documents of scripts/make-frame-cases.py (a folder "frames" handed over) as .doc and .rtf, and print each as it opens it again.
#   scripts/ask-word.sh scripts/word-frame-formats-probe.ps1 --file <folder>/frames --limit 30 --out <folder>
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path (Split-Path $PSScriptRoot) 'probe-out'
$files = @(Get-ChildItem -Recurse -Filter *.docx (Split-Path $PSScriptRoot) | Where-Object { $_.Directory.Name -eq 'frames' -and $_.Name -notlike 'b-*' })
if (-not $files) { throw 'no folder frames' }
foreach ($format in @(@('doc', 0), @('rtf', 6))) {
  $folder = Join-Path $out $format[0]; New-Item -ItemType Directory -Force $folder | Out-Null
  foreach ($file in $files) {
    $script:path = $file.FullName; $script:kind = $format[1]; $script:saved = Join-Path $folder ($file.BaseName + '.' + $format[0]); $script:pdf = Join-Path $folder ($file.BaseName + '.pdf')
    Invoke-WordCase "$($format[0]) $($file.BaseName)" {
      param($unused)
      $doc = $script:word.Documents.Open($script:path, $false, $true)
      if ($null -eq $doc) { throw 'Word did not open the file' }
      $doc.SaveAs2($script:saved, $script:kind)
      $doc.Close(0)
      $doc = $script:word.Documents.Open($script:saved, $false, $true)
      $doc.ExportAsFixedFormat($script:pdf, 17)
      $doc.Close(0)
    }
  }
}
Complete-WordCases
