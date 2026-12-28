# What does Word do with a word in a gap beside a floating object that is narrower than the word? Opens words-beside-objects-v1.docx (its cases:
# test-data/words-beside-objects/make-words-beside-objects-fixture.py) and prints for each case its lines: how far down from the first possible line, points, how far
# from the column's left, and the text. A new line is a letter at another height, or one more than a word space from the letter before it (the other side of the object).
# Run: scripts/ask-word.sh scripts/word-words-beside-objects-probe.ps1 --file test-data/words-beside-objects/words-beside-objects-v1.docx --limit 20
$ErrorActionPreference = 'Stop'
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
$script:source = Join-Path (Split-Path $PSScriptRoot) 'test-data/words-beside-objects/words-beside-objects-v1.docx'
. "$PSScriptRoot/word-probe-cases.ps1"
if (-not (Test-Path $script:source)) { throw "$($script:source) is not there: name it with --file" }
$script:done = @{}
Invoke-WordCase 'lines' {
  param($unused)
  $opened = $script:word.Documents.Open($script:source, $false, $true)
  if ($null -eq $opened) { throw 'Word did not open the file' }
  $opened.Repaginate()
  "mode $($opened.CompatibilityMode) pages $($opened.ComputeStatistics(2)) bookmarks $($opened.Bookmarks.Count) shapes $($opened.Shapes.Count) version $($script:word.Build)"
  foreach ($paragraph in $opened.Paragraphs) {
    $whole = $paragraph.Range
    $name = $whole.Bookmarks.Item(1).Name
    if ($script:done[$name]) { continue }
    $said = @(); $line = ''; $top = $null; $left = $null; $before = $null
    $at = $opened.Range($whole.Start, $whole.Start)
    for ($i = $whole.Start; $i -lt $whole.End - 1; $i++) {
      $letter = $opened.Range($i, $i + 1).Text
      if ($null -eq $letter -or $letter.Length -ne 1 -or [int][char]$letter -lt 32) { continue }     # the object's own place
      $at.SetRange($i, $i)
      $y = $at.Information(6); $x = $at.Information(5)
      if ($null -eq $y -or $null -eq $x) { throw "Word gave no place for letter $i of $name" }
      if ($y -ne $top -or [Math]::Abs($x - $before) -gt 13) {
        if ($line) { $said += "$($top - 50) $($left - 72) [$line]" }
        $line = ''; $top = $y; $left = $x
      }
      $before = $x; $line += $letter
    }
    if ($line) { $said += "$($top - 50) $($left - 72) [$line]" }
    "CASE $name | $($said -join ' | ')"
    $script:done[$name] = $true
  }
  $opened.Close(0)
} -Seconds 1000
Complete-WordCases
