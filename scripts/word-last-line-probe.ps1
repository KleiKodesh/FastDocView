# How high is the empty line after a manual break that ends a paragraph, when the break's run and the paragraph's mark have other sizes? Each case stands between two paragraphs
# of 11 pt; its height is the place of the one after it less that of the one before it, less one line of 11 pt.
# Ask: scripts/ask-word.sh scripts/word-last-line-probe.ps1
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot/word-probe-cases.ps1"
# name, text ("`v": a manual break), size of the text and its breaks, size of the mark
$cases = @(@('one line of 11', 'abcd', 11, 11), @('one line of 20', 'abcd', 20, 20), @('one line of 30', 'abcd', 30, 30),
  @('20 pt break, 11 pt mark', "abcd`v", 20, 11), @('11 pt break, 20 pt mark', "abcd`v", 11, 20), @('11 pt break, 30 pt mark', "abcd`v", 11, 30), @('20 pt break, 20 pt mark', "abcd`v", 20, 20),
  @('a break alone, 20 pt, 11 pt mark', "`v", 20, 11), @('a break and a blank, 20 pt, 11 pt mark', "abcd`v ", 20, 11), @('a break and a blank, 11 pt, 20 pt mark', "abcd`v ", 11, 20))
Invoke-WordCase 'heights of the last line' {
  $doc = $script:word.Documents.Add()
  try {
    $doc.Content.Text = (($cases | ForEach-Object { "before`r" + $_[1] + "`r" }) -join '') + 'end'
    $doc.Content.Font.Name = 'Arial'; $doc.Content.Font.Size = 11
    $format = $doc.Content.ParagraphFormat; $format.SpaceBefore = 0; $format.SpaceAfter = 0; $format.LineSpacingRule = 0
    for ($i = 0; $i -lt $cases.Count; $i++) {
      $range = $doc.Paragraphs(2 * $i + 2).Range
      $doc.Range($range.Start, $range.End - 1).Font.Size = $cases[$i][2]; $doc.Range($range.End - 1, $range.End).Font.Size = $cases[$i][3]
    }
    $path = Join-Path $PSScriptRoot 'last-line.docx'; $doc.SaveAs2($path, 12)
  } finally { $doc.Close(0) }
  $doc = $script:word.Documents.Open($path, $false, $true)
  try {
    "  compatibility mode $($doc.CompatibilityMode), pages $($doc.ComputeStatistics(2))"
    $top = { param($n) $at = $doc.Paragraphs($n).Range; $doc.Range($at.Start, $at.Start).Information(6) }
    $eleven = (& $top 3) - (& $top 2)
    for ($i = 0; $i -lt $cases.Count; $i++) {
      $range = $doc.Paragraphs(2 * $i + 2).Range
      $height = (& $top (2 * $i + 3)) - (& $top (2 * $i + 1)) - $eleven
      "  $($cases[$i][0]): $([math]::Round($height, 2)) pt; sizes read back: text $($doc.Range($range.Start, $range.Start + 1).Font.Size), mark $($doc.Range($range.End - 1, $range.End).Font.Size)"
    }
  } finally { $doc.Close(0) }
}
Complete-WordCases
