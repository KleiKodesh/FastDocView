# What Word reads in the file --cell-selection saves (edits over selected cells): each cell's text and whether it is bold ("*"). (With alerts off a repair would not be told.)
#   scripts/ask-word.sh scripts/word-cell-selection-check.ps1 --file TestOutput/package-save/cell-selection-saved.docx
param([string]$Path = 'cell-selection-saved.docx')
$ErrorActionPreference = 'Stop'
$file = (Get-ChildItem -Recurse -Filter (Split-Path $Path -Leaf) | Select-Object -First 1).FullName
$word = New-Object -ComObject Word.Application
$word.DisplayAlerts = 0
try {
  $document = $word.Documents.Open($file, $false, $true)
  foreach ($table in @($document.Tables)) {
    "table: " + (@($table.Range.Cells | ForEach-Object { "$($_.RowIndex),$($_.ColumnIndex)=" + ($_.Range.Text -replace "\r\a$", '' -replace "\r", '/') + $(if ($_.Range.Bold) { '*' }) }) -join ' | ')
  }
  "paragraphs: $($document.Paragraphs.Count)"
  $document.Close($false)
} finally { $word.Quit() }
