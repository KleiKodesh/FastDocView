# How many pages has a document in Word, where does its text begin on the first page, and where are the header and the paragraphs of it?
# Ask: scripts/ask-word.sh scripts/word-page-tops-probe.ps1 --file test-data/libreoffice/sw/qa/extras/ooxmlexport/data/tdf121374_sectionHF2.doc
param([string]$Name = 'tdf121374_sectionHF2.doc')
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
Invoke-WordCase $Name {
  $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter $Name | Select-Object -First 1 -ExpandProperty FullName
  $doc = $script:word.Documents.Open($path, $false, $true)
  try {
    $page = $doc.Sections(1).PageSetup
    "  pages $($doc.ComputeStatistics(2)), top margin $($page.TopMargin), header at $($page.HeaderDistance), bottom margin $($page.BottomMargin), footer at $($page.FooterDistance), first page of its own $($page.DifferentFirstPageHeaderFooter)"
    foreach ($n in 1..[Math]::Min(6, $doc.Paragraphs.Count)) { $at = $doc.Paragraphs($n).Range; "  paragraph $n at $([math]::Round($doc.Range($at.Start, $at.Start).Information(6), 2)), page $($at.Information(3)): $(($at.Text -replace '[\r\a]', '').Trim())" }
    foreach ($kind in 1, 2) { $header = $doc.Sections(1).Headers($kind); "  header ${kind}: exists $($header.Exists)"; foreach ($one in $header.Range.Paragraphs) { "    '$(($one.Range.Text -replace '[\r\a]', '').Trim())' size $($one.Range.Font.Size), before $($one.SpaceBefore), after $($one.SpaceAfter), rule $($one.LineSpacingRule) $($one.LineSpacing)" } }
    $doc.ExportAsFixedFormat((Join-Path $out ($Name + '.pdf')), 17)
  } finally { $doc.Close(0) }
}
Complete-WordCases
