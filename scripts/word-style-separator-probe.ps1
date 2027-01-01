# How does Word lay out a style separator (shown text whose paragraph mark is hidden, w:vanish or w:specVanish) and the paragraph after it: in one line, and by which of the two paragraphs
# its alignment, indents, spaces, line height, shading, borders and number? Files test-data/style-separator/*.docx (--file), one property a case; a .pdf of each and of Word's own .doc, .rtf and .odt of it.
# Ask: scripts/ask-word.sh scripts/word-style-separator-probe.ps1 --file test-data/style-separator/style-separator-mode14-v1.docx --file test-data/style-separator/style-separator-mode15-v1.docx --out <folder>
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
function Show-AsPrinted($doc) { $script:word.Options.PrintHiddenText = $false; $view = $doc.ActiveWindow.View; $view.Type = 3; $view.ShowAll = $false; $view.ShowHiddenText = $false; $doc.Repaginate() }
$files = @(Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter 'style-separator-mode*.docx' | Sort-Object Name -Unique)
foreach ($file in $files) {
  $name = $file.BaseName
  Invoke-WordCase $name {
    $doc = $script:word.Documents.Open($file.FullName, $false, $false)
    try {
      Show-AsPrinted $doc
      foreach ($field in $doc.Fields) { $null = $field.Update() }
      "mode $($doc.CompatibilityMode) paragraphs $($doc.Paragraphs.Count)"
      $doc.ExportAsFixedFormat((Join-Path $out "$name.pdf"), 17)
      $doc.SaveAs2((Join-Path $out "$name-word.rtf"), 6); $doc.SaveAs2((Join-Path $out "$name-word.doc"), 0); $doc.SaveAs2((Join-Path $out "$name-word.odt"), 23)
    } finally { $doc.Close(0) }
  }
  foreach ($kind in 'doc', 'rtf', 'odt') {
    Invoke-WordCase "$name.$kind" {
      $doc = $script:word.Documents.Open((Join-Path $out "$name-word.$kind"), $false, $true)
      try { Show-AsPrinted $doc; $doc.ExportAsFixedFormat((Join-Path $out "$name-$kind.pdf"), 17) } finally { $doc.Close(0) }
    }
  }
}
Complete-WordCases
