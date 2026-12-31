# Does Word split a row of exact height across pages, and one of at least that height? On which page does each line of the rows stand, when a row does not fit what is left of the page?
# Ask: scripts/ask-word.sh scripts/word-exact-rows-probe.ps1
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
# the page holds 24 lines of 12 pt; 8 stand before the table, so 6 are left under the first row; each row is 10 lines high, of 9 lines of text
foreach ($rule in 2, 1) {
  Invoke-WordCase "rows of 120 pt, $(if ($rule -eq 2) { 'exact' } else { 'at least' })" {
    $doc = $script:word.Documents.Add()
    try {
      $setup = $doc.PageSetup
      $setup.PageHeight = 360; $setup.TopMargin = 36; $setup.BottomMargin = 36; $setup.HeaderDistance = 0; $setup.FooterDistance = 0
      $doc.Content.ParagraphFormat.SpaceBefore = 0; $doc.Content.ParagraphFormat.SpaceAfter = 0
      $doc.Content.ParagraphFormat.LineSpacingRule = 4; $doc.Content.ParagraphFormat.LineSpacing = 12
      $doc.Content.Font.Size = 9
      $doc.Content.InsertAfter(((1..8 | ForEach-Object { "before $_" }) -join "`r") + "`r")
      $at = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
      $table = $doc.Tables.Add($at, 3, 1)
      $table.Rows.HeightRule = $rule; $table.Rows.Height = 120
      "  may break across pages: $($table.Rows.AllowBreakAcrossPages)"
      for ($r = 1; $r -le 3; $r++) { $table.Cell($r, 1).Range.Text = (1..9 | ForEach-Object { "row $r line $_" }) -join "`r" }
      $doc.Repaginate()
      for ($r = 1; $r -le 3; $r++) {
        $places = foreach ($p in $table.Cell($r, 1).Range.Paragraphs) { $q = $doc.Range($p.Range.Start, $p.Range.Start); "$($q.Information(3)):$($q.Information(6))" }
        "  row ${r}, page:top of its lines: $($places -join ' ')"
      }
    } finally { $doc.Close(0) }
  }
}
Complete-WordCases
