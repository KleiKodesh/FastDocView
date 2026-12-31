# Where does Word put a narrow table in a right-to-left section: right-to-left tables (w:bidiVisual) and others, with each w:jc and with an indent; and tables wider than the text area, in a footnote, in the middle, at the right?
# For each cell where its text begins and ends on the paper (the page is 612 pt wide, the text area 72 to 540).
# Ask: scripts/ask-word.sh scripts/word-rtl-tables-probe.ps1 --file test-data/paged-tables/rtl-tables-v1.docx --file test-data/paged-tables/rtl-tables-15-v1.docx --file test-data/paged-tables/footnote-tables-v1.docx --file test-data/paged-tables/wide-places-v1.docx --file test-data/paged-tables/wide-places-v1.rtf --file test-data/paged-tables/off-paper-v1.docx --file test-data/paged-tables/off-paper-rtl-v1.docx --file test-data/paged-tables/off-paper-rtl-14-v1.docx --file test-data/paged-tables/wide-rtl-v1.docx --file test-data/paged-tables/near-rtl-v1.docx
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
$out = Join-Path $PSScriptRoot 'probe-out'; New-Item -ItemType Directory -Force $out | Out-Null
foreach ($name in 'rtl-tables-v1.docx', 'rtl-tables-15-v1.docx', 'footnote-tables-v1.docx', 'wide-places-v1.docx', 'wide-places-v1.rtf', 'off-paper-v1.docx', 'off-paper-rtl-v1.docx', 'off-paper-rtl-14-v1.docx', 'wide-rtl-v1.docx', 'near-rtl-v1.docx') {
  Invoke-WordCase $name {
    $path = Get-ChildItem -Path (Split-Path $PSScriptRoot) -Recurse -Filter $name | Select-Object -First 1 -ExpandProperty FullName
    $doc = $script:word.Documents.Open($path, $false, $true)
    try {
      "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2)), direction of the section $($doc.Sections(1).PageSetup.SectionDirection)"
      $stories = @($doc.Content); if ($doc.Footnotes.Count) { $stories += $doc.StoryRanges(2) }
      foreach ($story in $stories) { foreach ($table in $story.Tables) {
        $cells = foreach ($cell in $table.Range.Cells) {
          $start = $cell.Range.Duplicate; $start.Collapse(1); $end = $cell.Range.Duplicate; [void]$end.MoveEnd(1, -1); $end.Collapse(0)
          "$($cell.Range.Text -replace '[\r\a]', '') $([math]::Round($start.Information(5), 2)) to $([math]::Round($end.Information(5), 2))"
        }
        "  direction $($table.TableDirection), alignment $($table.Rows.Alignment), indent $($table.Rows.LeftIndent): $($cells -join ' | ')"
      } }
      $doc.ExportAsFixedFormat((Join-Path $out ($name + '.pdf')), 17)
    } finally { $doc.Close(0) }
  }
}
Complete-WordCases
