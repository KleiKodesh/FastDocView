$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$file = Get-ChildItem -Path $PSScriptRoot, (Split-Path $PSScriptRoot) -Recurse -Filter 'separator.docx' | Select-Object -First 1
Invoke-WordCase 'separator' {
  $script:word.Options.PrintHiddenText = $false
  $doc = $script:word.Documents.Open($file.FullName, $false, $false)
  try {
    $view = $doc.ActiveWindow.View; $view.Type = 3; $view.ShowAll = $false; $view.ShowHiddenText = $false
    foreach ($field in $doc.Fields) { $null = $field.Update() }
    $doc.Repaginate()
    $doc.ExportAsFixedFormat((Join-Path $out 'separator.pdf'), 17)
    "paragraphs $($doc.Paragraphs.Count)"
    # a new one, as the user makes it (InsertStyleSeparator), and an Enter within the first and the second part
    $range = $doc.Content; $range.InsertAfter("`rmadeA madeB"); $last = $doc.Paragraphs($doc.Paragraphs.Count).Range
    $script:word.Selection.SetRange($last.Start + 6, $last.Start + 6); $script:word.Selection.InsertStyleSeparator()
    $doc.SaveAs2((Join-Path $out 'separator-word.docx'), 16); $doc.SaveAs2((Join-Path $out 'separator-word.rtf'), 6); $doc.SaveAs2((Join-Path $out 'separator-word.doc'), 0); $doc.SaveAs2((Join-Path $out 'separator-word.odt'), 23)
  } finally { $doc.Close(0) }
}
foreach ($kind in 'doc', 'rtf', 'odt') {
  Invoke-WordCase "separator.$kind" {
    $doc = $script:word.Documents.Open((Join-Path $out "separator-word.$kind"), $false, $true)
    try { $view = $doc.ActiveWindow.View; $view.Type = 3; $view.ShowAll = $false; $view.ShowHiddenText = $false; $doc.ExportAsFixedFormat((Join-Path $out "separator-$kind.pdf"), 17) } finally { $doc.Close(0) }
  }
}
Complete-WordCases
