# Whose properties the paragraphs have after Word's Replace All over their ends: each paragraph has an indent of its own (points: 10, 20 ...), and a style in some; "{10}one" is the paragraph "one" with that indent.
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
function Show($doc) {
  $texts = @()
  foreach ($p in $doc.Paragraphs) {
    $style = if ($p.Style.NameLocal -eq 'Normal') { '' } else { ':' + $p.Style.NameLocal }
    $bold = if ($p.Range.Characters.Last.Font.Bold) { ':markBold' } else { '' }
    $texts += "{$([int]$p.LeftIndent)$style$bold}" + ($p.Range.Text -replace "`r", '' -replace "`v", '\v')
  }
  return ($texts -join ' | ')
}
$cases = @(
  @('^p', '^p', $false), @('^p', ' ', $false), @('^p', 'x^p', $false), @('^p', '^px', $false), @('^p^p', '^p', $false), @('^p^p', ' ', $false), @('^p^p', '^p^p', $false), @('^13{2,}', '^p', $true), @('^13{1,}', '^p', $true),
  @('e^p', 'e^p', $false), @('e^p', '^p', $false), @('two^p', '^p', $false), @('two^p', '', $false), @('^pfour', '^pfour', $false), @('^pfour', '', $false), @('o^p', 'o^p^p', $false), @('o^p', 'o', $false))
foreach ($case in $cases) {
  $doc = $word.Documents.Add()
  $doc.Content.Text = "one`rtwo`r`rfour`r`r`rseven`reight`rnine"
  for ($i = 1; $i -le $doc.Paragraphs.Count; $i++) { $doc.Paragraphs($i).LeftIndent = 10 * $i }
  $doc.Paragraphs(4).Style = -2; $doc.Paragraphs(4).LeftIndent = 40       # Heading 1
  $doc.Paragraphs(7).Range.Characters.Last.Font.Bold = 1
  if ($case -eq $cases[0]) { Write-Host "before: $(Show $doc)" }
  $f = $doc.Content.Find
  $f.ClearFormatting(); $f.Replacement.ClearFormatting()
  try { $done = $f.Execute($case[0], $false, $false, $case[2], $false, $false, $true, 0, $false, $case[1], 2) } catch { $done = "refused: $($_.Exception.Message)" }
  Write-Host "'$($case[0])' -> '$($case[1])' wildcards=$($case[2]) $($done): $(Show $doc)"
  $doc.Close(0)
}
$word.Quit()
