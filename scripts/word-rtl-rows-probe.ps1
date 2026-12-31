# Where does Word put a narrow right-to-left table of an .rtf, and of the .doc and .docx it saves of it: \trql, \trqr and \trleft, are they the paper's sides or the row's? The left and right edge of each table
# on the paper: where the text of its cells begins and ends. The .pdf and Word's own .doc and .docx of it come back.
# Ask: scripts/ask-word.sh scripts/word-rtl-rows-probe.ps1 --file test-data/paged-tables/rtl-rows-v1.rtf
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
$source = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter 'rtl-rows-v1.rtf' | Select-Object -First 1 -ExpandProperty FullName
Invoke-WordCase 'saved as .doc and .docx' {
  $doc = $script:word.Documents.Open($source, $false, $true)
  try { $doc.SaveAs2((Join-Path $out 'rtl-rows-word-v1.doc'), 0); $doc.SaveAs2((Join-Path $out 'rtl-rows-word-v1.docx'), 12) } finally { $doc.Close(0) }
}
foreach ($path in $source, (Join-Path $out 'rtl-rows-word-v1.doc'), (Join-Path $out 'rtl-rows-word-v1.docx')) {
  Invoke-WordCase (Split-Path $path -Leaf) {
    $doc = $script:word.Documents.Open($path, $false, $true)
    try {
      "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2))"
      foreach ($table in $doc.Tables) {
        $a = $doc.Range($table.Cell(1, 1).Range.Start, $table.Cell(1, 1).Range.Start); $b = $doc.Range($table.Cell(1, 2).Range.Start, $table.Cell(1, 2).Range.Start)
        "  $($table.Cell(1, 1).Range.Text -replace '[\r\a]', ''): direction $($table.TableDirection), alignment $($table.Rows.Alignment), indent $($table.Rows.LeftIndent), first cell's text at $([math]::Round($a.Information(5), 2)), second's $([math]::Round($b.Information(5), 2))"
      }
      $doc.ExportAsFixedFormat((Join-Path $out ((Split-Path $path -Leaf) + '.pdf')), 17)
    } finally { $doc.Close(0) }
  }
}
Complete-WordCases
