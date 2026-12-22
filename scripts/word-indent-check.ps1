# Real Word on the harness's indent-chars-v1.docx (DocxParagraphFormatEditTest.RunCharacterUnitIndentChecks): each paragraph's text names
# the indents our edit set, in twips; Word must open the file without repair and give the same ones, in points.
param([string]$File = 'TestOutput\package-save\indent-chars-v1.docx')
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $doc = $word.Documents.Open((Resolve-Path $File).Path, $false, $true, $false)
  try {
    $wrong = 0; $checked = 0
    foreach ($p in $doc.Paragraphs) {
      if ($p.Range.Text -notmatch 'left (-?\d+) right (-?\d+) first (-?\d+)') { continue }
      $wanted = @(1, 2, 3 | ForEach-Object { [int]$Matches[$_] / 20 })
      $got = @($p.Format.LeftIndent, $p.Format.RightIndent, $p.Format.FirstLineIndent)
      $same = @(0..2 | Where-Object { [math]::Abs($wanted[$_] - $got[$_]) -gt 0.06 }).Count -eq 0      # counted: a lone index 0 is false
      $checked++; if (-not $same) { $wrong++ }
      "$(if ($same) { 'PASS' } else { 'FAIL' })  $($p.Range.Text.Trim()) twips: Word gives $($got -join ' / ') pt"
    }
    if ($checked -eq 0 -or $wrong) { throw "Word: $wrong of $checked paragraphs have other indents than the edit set" }
    "Word: PASS ($checked paragraphs' indents as set, opened without repair)"
  } finally { $doc.Close(0) }
} finally { $word.Quit(0) }
