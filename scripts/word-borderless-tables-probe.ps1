# Does Word draw lines in a table that names none? A Word 2003 .xml that names the style "TableGrid" but holds no styles, an .rtf and a .doc whose rows name no line, a .docx without borders: the line style of the first cell's sides (0: none).
# Ask: scripts/ask-word.sh scripts/word-borderless-tables-probe.ps1 --file test-data/apache-tika/testWORDML_tableInsideParagraph.doc --file test-data/paged-breaks/break-end-cell-v1.rtf --file test-data/paged-breaks/break-end-cell-v1.doc --file test-data/apache-poi/Bug66263-table.docx
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
foreach ($name in 'testWORDML_tableInsideParagraph.doc', 'break-end-cell-v1.rtf', 'break-end-cell-v1.doc', 'Bug66263-table.docx') {
  Invoke-WordCase $name {
    $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter $name | Select-Object -First 1 -ExpandProperty FullName
    $doc = $script:word.Documents.Open($path, $false, $true)
    try {
      "  tables $($doc.Tables.Count)"
      foreach ($table in $doc.Tables) {
        $cell = $table.Range.Cells(1)
        "  '$(($cell.Range.Text -replace '[\r\a]', ' ').Trim())': style '$($table.Style.NameLocal)', lines top left bottom right: $((-1, -2, -3, -4 | ForEach-Object { "$($cell.Borders($_).LineStyle)/$($cell.Borders($_).LineWidth)" }) -join ' ')"
      }
      $doc.ExportAsFixedFormat((Join-Path $out ($name + '.pdf')), 17)
    } finally { $doc.Close(0) }
  }
}
Complete-WordCases
