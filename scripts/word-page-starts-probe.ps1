# On which paragraph Word begins every page of a long document, and with which fonts (NOTES.md "Why more pages than Word").
#   FONT <name>                       of the document's fonts, those this Windows has;  NOFONT <name> the others
#   PAGES <document> <pages> after <seconds>     the whole document laid out by this Word
#   START <document> <page> <paragraph> <letter>    every -Step pages: which paragraph it begins in (from 0; every w:p counts, those in cells too), and at which letter of it
# Run: scripts/ask-word.sh scripts/word-page-starts-probe.ps1 --limit 40
#      ... -Document starts -Step 1 --file <folder>/starts      every document of a folder handed over
param([string]$Document = 'samples/dor-hamelaktim-shabbat.docx', [int]$Step = 25)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.Drawing
$here = @((New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object Name)
foreach ($font in 'Times New Roman', 'Times New (W1)', 'David', 'FrankRuehl', 'Guttman Rashi', 'HadasaNewLight', 'Arial', 'Calibri', 'SimSun') { "$(if ($font -in $here) { 'FONT' } else { 'NOFONT' }) $font" }
$file = Get-Item "$env:windir\Fonts\times.ttf" -ErrorAction SilentlyContinue
if ($file) { "times.ttf $($file.Length) bytes, version $($file.VersionInfo.FileVersion)" }
$root = Split-Path $PSScriptRoot; $script:step = $Step
$documents = if ($Document -like '*.docx') { @(Get-Item (Join-Path $root $Document)) } else { @(Get-ChildItem -Recurse -Filter *.docx $root | Where-Object { $_.Directory.Name -eq $Document }) }
if (-not $documents) { throw "no document $Document" }
foreach ($one in $documents) {
  $script:path = $one.FullName; $script:name = $one.BaseName
  Invoke-WordCase $one.Name {
    param($unused)
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $doc = $script:word.Documents.Open($script:path, $false, $true)
    if ($null -eq $doc) { throw 'Word did not open the file' }
    $doc.Repaginate()
    $pages = $doc.ComputeStatistics(2)
    "PAGES $($script:name) $pages after $([int]$clock.Elapsed.TotalSeconds) s"
    for ($page = 1; $page -le $pages; $page += $script:step) {
      $start = $doc.GoTo(1, 1, $page).Start
      $before = $doc.Range(0, $start + 1).Paragraphs
      "START $($script:name) $page $($before.Count - 1) $($start - $before.Last.Range.Start)"
    }
    $doc.Close(0)
  } -Seconds 1500
}
Complete-WordCases
