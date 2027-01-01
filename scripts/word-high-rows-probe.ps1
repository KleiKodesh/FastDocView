# Three questions about tables. 1. Where does a row higher than a page begin, that may not be split, or may: under the row before it or on a page of its own, with a cell merged over it and without (high-rows-*.docx, tied-rows-higher-than-page-v1.rtf, tied-rows-long-text-v1.rtf: .pdf)?
# 2. An empty paragraph that ends a cell after a table in it takes no room: with the caret in it, with a letter typed, with the letter gone, with space before and after (nested-caret-v1.docx: how far down each row stands)?
# 3. Are two spaces added up in a header too, where the document does (header-spaces-v1.docx: .pdf)?
# Ask: scripts/ask-word.sh scripts/word-high-rows-probe.ps1 --file test-data/paged-tables/high-rows-tied-v1.docx ... --out <folder>
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$files = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Include '*-v1.docx', '*-v1.rtf' | Where-Object { $_.Name -match '^(high-rows|header-spaces|nested-caret|tied-rows)' }
foreach ($file in $files) {
  Invoke-WordCase $file.BaseName {
    $doc = $script:word.Documents.Open($file.FullName, $false, $true)
    try { "  pages $($doc.ComputeStatistics(2))"; $doc.ExportAsFixedFormat((Join-Path $out "$($file.BaseName).pdf"), 17) } finally { $doc.Close(0) }
  }
}
$caret = $files | Where-Object { $_.Name -like 'nested-caret*' } | Select-Object -First 1 -ExpandProperty FullName
$script:step = 0
Invoke-WordCase 'caret' {
  $doc = $script:word.Documents.Open($caret, $false, $false)
  try {
    $doc.ActiveWindow.View.Type = 3
    $outer = $doc.Tables(1)
    function Show([string]$when) {
      $script:step++; $doc.Repaginate(); $doc.ExportAsFixedFormat((Join-Path $out "caret-$($script:step).pdf"), 17)
      $tops = foreach ($row in 1..5) { '{0:0.0}' -f $outer.Cell($row, 2).Range.Paragraphs(1).Range.Information(6) }
      "  $($script:step) ${when}: rows at $($tops -join ' '); caret at $($script:word.Selection.Start) in $($doc.Range().Text -replace '[\r\a]', '|')"
    }
    Show 'as opened'
    foreach ($row in 2, 4) {
      $cell = $outer.Cell($row, 1).Range; $end = $doc.Range($cell.End - 1, $cell.End - 1)     # (its paragraphs count the row marks of the table in it)
      $end.Select(); $script:word.Selection.Collapse(1); "  the paragraph: $($end.Start)-$($end.End) [$($end.Text -replace '[\r\a]', '|')], nesting $($script:word.Selection.Tables(1).NestingLevel)"
      "  row ${row}: caret at $('{0:0.0}' -f $script:word.Selection.Information(6)) down, in a table $($script:word.Selection.Information(12)), cell paragraphs $($outer.Cell($row, 1).Range.Paragraphs.Count)"
      Show "caret in row $row"
      $script:word.Selection.TypeText('x'); Show "x typed in row $row"
      $script:word.Selection.TypeBackspace(); Show "x gone in row $row"
      $doc.Range(0, 0).Select(); Show "caret away from row $row"
    }
  } finally { $doc.Close(0) }
}
Complete-WordCases
