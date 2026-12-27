# On which paragraph Word begins every page of a long document, and with which fonts (NOTES.md "Why more pages than Word").
#   FONT <name>                       of the document's fonts, those this Windows has;  NOFONT <name> the others
#   PAGES <pages> after <seconds>     the whole document laid out by this Word
#   START <page> <paragraph>          every -Step pages: how many paragraphs begin before it (every w:p counts, those in cells too)
# Run: scripts/ask-word.sh scripts/word-page-starts-probe.ps1 --limit 40
param([string]$Document = 'samples/dor-hamelaktim-shabbat.docx', [int]$Step = 25)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
Add-Type -AssemblyName System.Drawing
$here = @((New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object Name)
foreach ($font in 'Times New Roman', 'Times New (W1)', 'David', 'FrankRuehl', 'Guttman Rashi', 'HadasaNewLight', 'Arial', 'Calibri', 'SimSun') { "$(if ($font -in $here) { 'FONT' } else { 'NOFONT' }) $font" }
$file = Get-Item "$env:windir\Fonts\times.ttf" -ErrorAction SilentlyContinue
if ($file) { "times.ttf $($file.Length) bytes, version $($file.VersionInfo.FileVersion)" }
$script:path = Join-Path (Split-Path $PSScriptRoot) $Document
Invoke-WordCase $Document {
  param($unused)
  $clock = [Diagnostics.Stopwatch]::StartNew()
  $doc = $script:word.Documents.Open($script:path, $false, $true)
  if ($null -eq $doc) { throw 'Word did not open the file' }
  "opened after $([int]$clock.Elapsed.TotalSeconds) s"
  $doc.Repaginate()
  $pages = $doc.ComputeStatistics(2)
  "PAGES $pages after $([int]$clock.Elapsed.TotalSeconds) s"
  for ($page = 1; $page -le $pages; $page += $Step) {
    $start = $doc.GoTo(1, 1, $page).Start
    "START $page $($doc.Range(0, [Math]::Max(1, $start)).Paragraphs.Count) $start"
  }
  $doc.Close(0)
} -Seconds 1500
Complete-WordCases
