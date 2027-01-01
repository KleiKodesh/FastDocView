# How much room does a paragraph with hidden text take, by whether its mark is hidden too, in the body, a cell and a header (hidden-paragraphs-v1.docx: .pdf, hidden text neither shown nor printed)? And the .doc and .rtf Word makes of it.
# Other files given: a .pdf of each (hidden-style-paragraphs-v1.docx, hidden by a style; header-frame-v1.docx, a framed paragraph between two of a header in a document that adds two spaces up; header-contextual-v1.docx).
# Ask: scripts/ask-word.sh scripts/word-hidden-paragraphs-probe.ps1 --file test-data/paged-spacing/hidden-paragraphs-v1.docx --file test-data/paged-tables/header-frame-v1.docx --out <folder>
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$file = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter 'hidden-paragraphs-v1.docx' | Select-Object -First 1
Invoke-WordCase 'hidden' {
  $script:word.Options.PrintHiddenText = $false
  $doc = $script:word.Documents.Open($file.FullName, $false, $true)
  try {
    $view = $doc.ActiveWindow.View; $view.Type = 3; $view.ShowAll = $false; $view.ShowHiddenText = $false; $doc.Repaginate()
    $doc.ExportAsFixedFormat((Join-Path $out 'hidden-paragraphs-word.pdf'), 17)
    $doc.SaveAs2((Join-Path $out 'hidden-paragraphs-word-v1.doc'), 0); $doc.SaveAs2((Join-Path $out 'hidden-paragraphs-word-v1.rtf'), 6)
  } finally { $doc.Close(0) }
}
foreach ($other in Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Include 'header-*.docx', 'hidden-style-*.docx') {
  Invoke-WordCase $other.BaseName {
    $doc = $script:word.Documents.Open($other.FullName, $false, $true)
    try { $doc.ExportAsFixedFormat((Join-Path $out "$($other.BaseName).pdf"), 17) } finally { $doc.Close(0) }
  }
}
Complete-WordCases
