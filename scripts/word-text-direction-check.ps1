# Word draws text of two directions as this editor saved it just as it draws the file with the runs Word itself made of the same text. The files are of DocxTextDirectionTest.AsWord
# (--paragraph-marks): "<case>-<how>-ours.docx" and "-word.docx" (the runs of word-digits-in-hebrew-probe.ps1's log). Each is opened in Word and exported to PDF, and the letters as they stand on the
# paper from left to right (pdf-words-left-to-right.py --letters) must be the same. Needs Word and Python.
param([string]$Folder = 'TestOutput\text-direction\drawn')
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$Folder = (Resolve-Path $Folder).Path
python -m pip install --quiet pymupdf
if ($LASTEXITCODE) { throw 'PyMuPDF was not installed' }
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$script:drawn = @{}
$names = @(Get-ChildItem $Folder -Filter '*-ours.docx' | ForEach-Object { $_.Name -replace '-ours\.docx$', '' })
if ($names.Count -lt 40) { throw "Only $($names.Count) cases in $Folder" }
foreach ($name in $names) {
  foreach ($whose in 'ours', 'word') {
    $script:file = "$name-$whose"; $script:path = Join-Path $Folder "$name-$whose.docx"
    Invoke-WordCase $script:file {
      param($unused)
      $opened = $script:word.Documents.Open($script:path, $false, $true, $false)
      if ($null -eq $opened) { throw 'Word did not open the file' }
      $pdf = $script:path -replace '\.docx$', '.pdf'
      $opened.ExportAsFixedFormat($pdf, 17)
      $opened.Close(0)
      $read = (python "$PSScriptRoot/pdf-words-left-to-right.py" $pdf --letters) -join ' // '
      if ($LASTEXITCODE -or -not $read) { throw "the PDF was not read: $read" }
      $script:drawn[$script:file] = $read
      "  drawn, left to right: $read"
    }
  }
}
Complete-WordCases
$wrong = @(foreach ($name in $names) {
    if ($script:drawn["$name-ours"] -cne $script:drawn["$name-word"]) { "$name`: [$($script:drawn["$name-ours"])], Word's own [$($script:drawn["$name-word"])]" }
  })
if ($wrong) { throw "Word draws $($wrong.Count) files otherwise:`n$($wrong -join "`n")" }
"Word: PASS ($($names.Count) texts, typed and pasted, are drawn as Word's own)"
