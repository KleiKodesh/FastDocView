# On which page Word puts each line of the text and of the footnotes of short documents (test-data/paged-notes, NOTES.md "Pages left nearly empty by footnotes"). For every .docx in its folder "slices":
#   PAGES <file> <pages>;  TEXT <file> <page>: <first word of each line that begins there>;  NOTE <file> <note> <page>: <its paragraphs that begin there>
# Run: scripts/ask-word.sh scripts/word-note-pages-probe.ps1 --file <folder>/slices --limit 10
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
    "PAGES $($script:name) $($doc.ComputeStatistics(2)) mode $($doc.CompatibilityMode)"
    $pages = [ordered]@{}
    foreach ($range in $doc.Words) {
      if ($range.Text -notmatch '^[LPZ]\d{3}') { continue }
      $page = [string]$doc.Range($range.Start, $range.Start).Information(3)
      if (-not $pages.Contains($page)) { $pages[$page] = @() }
      $pages[$page] += $range.Text.Trim()
    }
    foreach ($page in $pages.Keys) { "TEXT $($script:name) ${page}: $($pages[$page] -join ' ')" }
    foreach ($note in $doc.Footnotes) {
      $on = [ordered]@{}
      foreach ($word in $note.Range.Words) {
        if ($word.Text -notmatch '^N\d\w\w') { continue }
        $at = $word.Duplicate; $at.Collapse(1)
        $page = [string]$at.Information(3)
        if (-not $on.Contains($page)) { $on[$page] = @() }
        $on[$page] += $word.Text.Trim()
      }
      foreach ($page in $on.Keys) { "NOTE $($script:name) $($note.Index) ${page}: $($on[$page] -join ' ')" }
    }
    $doc.Close(0)
  } -Seconds 120
}
Complete-WordCases
