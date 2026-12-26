# Word draws what FastDocView writes for text of two directions as it draws the right runs: the files of DocxTextDirectionTest.Drawn (--paragraph-marks), four of each case: "whole", the runs of
# word-mixed-direction-probe.ps1, and the same text typed letter by letter, pasted and replaced by the editor. Each is opened in Word and exported to PDF, and the words from left to right as
# they stand on the paper (pdf-words-left-to-right.py) must be those of "whole". Needs Word and Python.
param([string]$Folder = 'TestOutput\text-direction\drawn')
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$Folder = (Resolve-Path $Folder).Path
python -m pip install --quiet pymupdf
if ($LASTEXITCODE) { throw 'PyMuPDF was not installed' }
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$script:drawn = @{}
$names = @(Get-ChildItem $Folder -Filter '*-whole.docx' | ForEach-Object { $_.Name -replace '-whole\.docx$', '' })
if ($names.Count -lt 16) { throw "Only $($names.Count) cases in $Folder" }
foreach ($name in $names) {
  foreach ($how in 'whole', 'typed', 'pasted', 'replaced') {
    $script:file = "$name-$how"; $script:path = Join-Path $Folder "$name-$how.docx"
    Invoke-WordCase $script:file {
      param($unused)
      $opened = $script:word.Documents.Open($script:path, $false, $true, $false)
      if ($null -eq $opened) { throw 'Word did not open the file' }
      $pdf = $script:path -replace '\.docx$', '.pdf'
      $opened.ExportAsFixedFormat($pdf, 17)
      $opened.Close(0)
      $read = (python "$PSScriptRoot/pdf-words-left-to-right.py" $pdf) -join ' // '
      if ($LASTEXITCODE -or -not $read) { throw "the PDF was not read: $read" }
      $script:drawn[$script:file] = $read
      "  drawn, left to right: $read"
    }
  }
}
Complete-WordCases
$wrong = @(foreach ($name in $names) {
    foreach ($how in 'typed', 'pasted', 'replaced') {
      if ($script:drawn["$name-$how"] -cne $script:drawn["$name-whole"]) { "$name, $how`: [$($script:drawn["$name-$how"])], not [$($script:drawn["$name-whole"])]" }
    }
  })
if ($wrong) { throw "Word draws $($wrong.Count) files otherwise:`n$($wrong -join "`n")" }
"Word: PASS ($($names.Count) cases, typed, pasted and replaced, are drawn as the right runs)"
