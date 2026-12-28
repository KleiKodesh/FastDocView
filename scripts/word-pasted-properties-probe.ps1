# Asks Word to open the file the cell-selection harness pastes every kind of table property into (TestOutput/package-save/pasted-properties.docx).
#   scripts/ask-word.sh scripts/word-pasted-properties-probe.ps1 --file TestOutput/package-save/pasted-properties.docx
$ErrorActionPreference = 'Stop'
$file = Get-ChildItem -Recurse -Filter pasted-properties.docx | Select-Object -First 1
$word = New-Object -ComObject Word.Application
try {
  $word.DisplayAlerts = 0
  $d = $word.Documents.Open($file.FullName, $false, $false)
  "Word $($word.Version) $($word.Build): $($d.Tables.Count) tables, $($d.Paragraphs.Count) paragraphs"
  $out = Join-Path (Get-Location) 'again.docx'
  $d.SaveAs2($out, 16)
  "saved again, $((Get-Item $out).Length) bytes"
  $d.Close($false)
  # (no silent repair: Word marks a repaired document as unsaved and renames it)
  $d = $word.Documents.Open($out, $false, $true); "opened again: $($d.Tables.Count) tables"; $d.Close($false)
} finally { $word.Quit($false) }
