# Where Word puts the lines of a document: for the question why the Pages view has more pages (NOTES.md). For every .docx beside this script or in its folder "slices":
#   PAGES <file> <pages> <lines>;  SECTION <file> <n> <height> <top> <bottom> <header> <footer> (points)
#   LINE <file> <paragraph> <letter in it> <page> <top on the page, points>      each line of the text, by its first letter
#   WIDTH <file> <paragraph> <left edge of its letters 1 to 12>                  the first long paragraph: whether Word drew with the font we did
# Run: scripts/ask-word.sh scripts/word-page-count-probe.ps1 --file <folder>/slices --limit 20       (the documents: make-page-count-slices.py)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$files = @(Get-ChildItem -Recurse -Filter *.docx (Split-Path $PSScriptRoot) | Where-Object { $_.Directory.Name -eq 'slices' } | Sort-Object Name)
if (-not $files) { throw 'no documents: name their folder with --file' }
foreach ($file in $files) {
  $script:path = $file.FullName; $script:name = $file.BaseName
  Invoke-WordCase $file.Name {
    param($unused)
    $doc = $script:word.Documents.Open($script:path, $false, $true)
    if ($null -eq $doc) { throw 'Word did not open the file' }
    $doc.Repaginate()
    "PAGES $($script:name) $($doc.ComputeStatistics(2)) $($doc.ComputeStatistics(1))"
    $n = 0
    foreach ($section in $doc.Sections) { $n++; $s = $section.PageSetup; "SECTION $($script:name) $n $($s.PageHeight) $($s.TopMargin) $($s.BottomMargin) $($s.HeaderDistance) $($s.FooterDistance)" }
    $selection = $script:word.Selection
    $number = 0; $isTold = $false
    foreach ($paragraph in $doc.Paragraphs) {
      $number++
      $range = $paragraph.Range; $from = $range.Start; $to = $range.End
      if (-not $isTold -and $to - $from -gt 60) {
        $isTold = $true
        "WIDTH $($script:name) $number " + ((0..11 | ForEach-Object { $doc.Range($from + $_, $from + $_).Information(5) }) -join ' ')
      }
      $at = $from
      while ($at -lt $to) {
        $selection.SetRange($at, $at)
        "LINE $($script:name) $number $($at - $from) $($selection.Information(3)) $($selection.Information(6))"
        if (-not $selection.Bookmarks.Exists('\line')) { break }      # (a last empty paragraph has none)
        $next = $selection.Bookmarks('\line').Range.End      # (Word's own line; EndKey at a line's first letter loses lines)
        if ($next -le $at) { break }
        $at = $next
      }
    }
    $doc.Close(0)
  } -Seconds 280
}
Complete-WordCases
