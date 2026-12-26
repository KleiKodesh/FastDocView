# What Word writes for a section's properties when a Layout command runs over them, through its object model.
# Run: scripts/ask-word.sh scripts/word-section-probe.ps1 --file test-data/page-setup/tracked-sections-v1.docx --file test-data/page-setup/section-tail-v1.docx
#   tracked: sections that hold a w:sectPrChange already, then nothing / a margin / a turn / two columns, with tracking off and on: is the old one kept, replaced, a new one made?
#   tail   : paragraphs after the last section break with no w:sectPr of their own: how many sections Word sees, which page they have, what it writes after nothing and after a turn.
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PWD 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$files = (Resolve-Path "$PSScriptRoot/../test-data/page-setup").Path
Add-Type -AssemblyName System.IO.Compression.FileSystem

# every w:sectPr of the saved file's document.xml, the one inside a w:sectPrChange as a part of it
function SavedSections($document, [string]$name) {
  $path = Join-Path $out "$name.docx"
  $document.SaveAs2($path, 16)
  $copy = Join-Path $out "$name-read.docx"; Copy-Item $path $copy -Force
  $zip = [IO.Compression.ZipFile]::OpenRead($copy)
  try { $reader = New-Object IO.StreamReader($zip.GetEntry('word/document.xml').Open()); $xml = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
  $n = 0
  foreach ($match in [regex]::Matches($xml, '<w:sectPr\b(?!Change).*?</w:sectPr>(?:</w:sectPrChange></w:sectPr>)?', 'Singleline')) { $n++; "  saved $n $($match.Value)" }
}
function Read-Sections($document) {
  $n = 0
  foreach ($section in $document.Sections) { $n++; $s = $section.PageSetup; "  section $n of $($document.Sections.Count): $($s.PageWidth) x $($s.PageHeight) orientation $($s.Orientation) margins $($s.TopMargin) $($s.RightMargin) $($s.BottomMargin) $($s.LeftMargin) columns $($s.TextColumns.Count) text '$($section.Range.Text.Substring(0, 5))'" }
  "  revisions $($document.Revisions.Count) tracking $($document.TrackRevisions)"
}
$changes = @(@('nothing', { param($s) }), @('left-margin', { param($s) $s.LeftMargin = 36 }), @('turned', { param($s) $s.Orientation = 1 }), @('two-columns', { param($s) $s.TextColumns.SetCount(2) }))
foreach ($tracks in $false, $true) { foreach ($change in $changes) {
  Invoke-WordCase "tracked: $($change[0]), tracking $tracks" {
    $document = $script:word.Documents.Open((Join-Path $files 'tracked-sections-v1.docx'), $false, $false)
    Read-Sections $document
    $document.TrackRevisions = $tracks
    foreach ($n in 1, 2) { & $change[1] $document.Sections.Item($n).PageSetup }
    Read-Sections $document
    SavedSections $document "tracked-$($change[0])-$tracks"
  }
} }
foreach ($change in $changes[0], $changes[2]) {
  Invoke-WordCase "tail: $($change[0])" {
    $document = $script:word.Documents.Open((Join-Path $files 'section-tail-v1.docx'), $false, $false)
    Read-Sections $document
    & $change[1] $document.Sections.Item($document.Sections.Count).PageSetup
    Read-Sections $document
    SavedSections $document "tail-$($change[0])"
  }
}
Complete-WordCases
