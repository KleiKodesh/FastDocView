# Real Word on the harness's indent-chars-*.docx (DocxParagraphFormatEditTest.RunCharacterUnitIndentChecks): each paragraph's text names
# the indents our edit set, in twips; Word must open the file without repair and give the same ones, in points.
# Each file must hold as many such paragraphs as the harness has cases: one Word dropped, or a file not written, fails.
param([hashtable]$Files = @{ 'indent-chars-v1.docx' = 59; 'indent-chars-rows-v1.docx' = 26; 'paragraph-level-indents-v1.docx' = 9; 'paragraph-level-units-v1.docx' = 6; 'indent-chars-default-v1.docx' = 6; 'indent-chars-table-TL-v1.docx' = 6; 'indent-chars-table-TR-v1.docx' = 6; 'list-level-styles-v1.docx' = 33; 'list-level-normal-v1.docx' = 2; 'list-level-bands-0-v1.docx' = 18; 'list-level-bands-1-v1.docx' = 18; 'list-level-bands-2-v1.docx' = 18; 'list-level-bands-3-v1.docx' = 18; 'list-level-bands-4-v1.docx' = 18; 'list-level-bands-5-v1.docx' = 18; 'list-level-bands-6-v1.docx' = 18; 'list-level-bands-7-v1.docx' = 18; 'list-level-bands-8-v1.docx' = 18 }, [string]$Folder = 'TestOutput\package-save')
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $failed = @()
  foreach ($file in $Files.Keys | Sort-Object) {
    $doc = $word.Documents.Open((Resolve-Path (Join-Path $Folder $file)).Path, $false, $true, $false)
    try {
      # laid out first: asked before, Word gives 0 for a table's last row that starts a page, and the part's indent when asked again
      $doc.Repaginate()
      $wrong = 0; $checked = 0
      foreach ($p in $doc.Paragraphs) {
        if ($p.Range.Text -notmatch 'left (-?\d+) right (-?\d+) first (-?\d+)') { continue }
        $wanted = @(1, 2, 3 | ForEach-Object { [int]$Matches[$_] / 20 })
        $got = @($p.Format.LeftIndent, $p.Format.RightIndent, $p.Format.FirstLineIndent)
        $same = @(0..2 | Where-Object { [math]::Abs($wanted[$_] - $got[$_]) -gt 0.06 }).Count -eq 0      # counted: a lone index 0 is false
        $checked++; if (-not $same) { $wrong++ }
        "$(if ($same) { 'PASS' } else { 'FAIL' })  $($file): $($p.Range.Text.Trim()) twips: Word gives $($got -join ' / ') pt"
      }
      if ($checked -ne $Files[$file] -or $wrong) { $failed += "$($file): $wrong of $checked paragraphs have other indents than the edit set ($($Files[$file]) paragraphs expected)" }
      else { "Word: PASS ($($file): $checked paragraphs' indents as set, opened without repair)" }
    } finally { $doc.Close(0) }
  }
  if ($failed) { throw "Word: $($failed -join '; ')" }
} finally { $word.Quit(0) }
