# What Word's Replace All does with "^p" (and wildcards ^13) where a paragraph ends a section: a break in the text's own paragraph, and one alone in its paragraph.
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
function Show($doc, $what) {
  $texts = @(); foreach ($p in $doc.Paragraphs) { $texts += ($p.Range.Text -replace "`r", '\r' -replace "`f", '\f') }
  $sizes = @(); foreach ($s in $doc.Sections) { $sizes += [int]$s.PageSetup.PageWidth }
  Write-Host "$what | sections $($doc.Sections.Count) widths $($sizes -join ',') | $($texts -join ' | ')"
}
function Made($isAlone) {
  $doc = $word.Documents.Add()
  $doc.Content.Text = "one`rtwo`rthree`rfour`rfive"
  $doc.Paragraphs(5).Range.Style.Font.Name | Out-Null
  $at = $doc.Paragraphs(3).Range
  if ($isAlone) { $r = $doc.Range($at.Start, $at.Start) } else { $r = $doc.Range($doc.Paragraphs(2).Range.End - 1, $doc.Paragraphs(2).Range.End - 1) }
  $r.InsertBreak(2)      # next page
  $doc.Sections(1).PageSetup.PageWidth = 400
  $doc.Paragraphs(1).SpaceAfter = 33
  return $doc
}
foreach ($isAlone in $false, $true) {
  foreach ($case in @(@('^p', ' ', $false), @('^p^p', '^p', $false), @('^13', ' ', $true), @('two^p', 'X', $false), @('^b', ' ', $false), @('two^b', 'X', $false))) {
    $doc = Made $isAlone
    Show $doc "alone=$isAlone before"
    $f = $doc.Content.Find
    $f.ClearFormatting(); $f.Replacement.ClearFormatting()
    try { $done = $f.Execute($case[0], $false, $false, $case[2], $false, $false, $true, 0, $false, $case[1], 2) } catch { $done = "refused: $($_.Exception.Message)" }
    Show $doc "  '$($case[0])' -> '$($case[1])' wildcards=$($case[2]): $done"
    Write-Host "  first paragraph's space after: $($doc.Paragraphs(1).SpaceAfter); undo: $($doc.Undo(1))"
    $doc.Close(0)
  }
}
$word.Quit()
