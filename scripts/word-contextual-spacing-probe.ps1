# How much space does Word leave between two paragraphs under contextual spacing (w:contextualSpacing)? Opens contextual-spacing-v1.docx and
# contextual-spacing-add-v1.docx (test-data/paged-spacing, their cases: make-contextual-spacing-fixture.py) and prints for every paragraph its text, its page
# and the place of its line down the page, points; all lines are 20 pt, so the space is the distance less 20. Saved as .doc and .rtf too, and those opened
# and asked the same (what the other formats keep of it), for our own readers' checks.
# Run: scripts/ask-word.sh scripts/word-contextual-spacing-probe.ps1 --file test-data/paged-spacing/contextual-spacing-v1.docx --file test-data/paged-spacing/contextual-spacing-add-v1.docx --limit 10
$ErrorActionPreference = 'Stop'
$folder = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $folder | Out-Null
$samples = Join-Path (Split-Path $PSScriptRoot) 'test-data/paged-spacing'
. "$PSScriptRoot/word-probe-cases.ps1"

function Measure-Lines($opened, [string]$name) {
  $opened.Repaginate()
  "mode $($opened.CompatibilityMode) pages $($opened.ComputeStatistics(2)) paragraphs $($opened.Paragraphs.Count)"
  if (-not $opened.Paragraphs.Count) { throw 'Word gave no paragraphs' }
  $asked = 0
  foreach ($paragraph in $opened.Paragraphs) {
    $range = $paragraph.Range
    $text = $range.Text -replace '[\x00-\x1f]', ''
    if ($text -notmatch '^[a-z]+[A-Z]$') { continue }          # the empty one, a row's end
    $start = $opened.Range($range.Start, $range.Start)
    $page = $start.Information(3); $top = $start.Information(6)
    if ($null -eq $page -or $null -eq $top) { throw "Word gave no place for $text" }
    "LINE $name $text $page $top before $($paragraph.SpaceBefore) after $($paragraph.SpaceAfter)"
    $asked++
  }
  "$asked lines"
}

foreach ($name in 'contextual-spacing-v1', 'contextual-spacing-add-v1') {
  $script:source = Join-Path $samples "$name.docx"
  $script:base = Join-Path $folder $name; $script:name = $name
  if (-not (Test-Path $script:source)) { throw "$($script:source) is not there: name it with --file" }
  Invoke-WordCase "$name.docx" {
    param($unused)
    $opened = $script:word.Documents.Open($script:source, $false, $true)
    if ($null -eq $opened) { throw 'Word did not open the file' }
    Measure-Lines $opened "$($script:name).docx"
    $opened.SaveAs2("$($script:base).doc", 0); $opened.SaveAs2("$($script:base).rtf", 6)
    $opened.Close(0)
  } -Seconds 170
  foreach ($kind in 'doc', 'rtf') {
    $script:kind = $kind
    Invoke-WordCase "$name.$kind" {
      param($unused)
      $opened = $script:word.Documents.Open("$($script:base).$($script:kind)", $false, $true)
      if ($null -eq $opened) { throw 'Word did not open the file' }
      Measure-Lines $opened "$($script:name).$($script:kind)"
      $opened.Close(0)
    } -Seconds 170
  }
}
Complete-WordCases
