# REF \n \r \w to list items in table cells and content controls, and from fields in them: what Word makes of the harness's file when its fields are updated.
#   scripts/ask-word.sh scripts/word-cell-refs-probe.ps1 --file TestOutput/package-save/cell-lists-references.docx   (written by --cell-lists)
$ErrorActionPreference = 'Stop'
$path = (Get-ChildItem (Split-Path $PSScriptRoot) -Recurse -Filter cell-lists-references.docx | Select-Object -First 1).FullName
$word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0
try {
  $doc = $word.Documents.Open($path, $false, $true)
  "Word $($word.Version) $($word.Build)"
  foreach ($field in $doc.Fields) { [void]$field.Update() }
  foreach ($p in $doc.Paragraphs) { "[$($p.Range.ListFormat.ListString)] $($p.Range.Text -replace '[\r\a]', '')" }
  "FIELDS " + (($doc.Fields | ForEach-Object { $_.Code.Text.Trim() + ' = ' + $_.Result.Text }) -join ' | ')
  $doc.Close(0)
} finally { $word.Quit(0) }
